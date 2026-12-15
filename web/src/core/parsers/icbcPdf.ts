// 工商银行借记账户历史明细 PDF：横向 + /Rotate 90，文字在页面空间里竖排。
// 用 pdfjs 的 transform 还原：axis = t[4]（行方向），cross = t[5] + width/2（列方向）。
// 每页独立分组，避免不同页相同 axis 被拼成一行；斜向水印因方向不符被过滤。
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs'
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url'
import {
  computeFingerprint,
  isRefundRow,
  shouldIgnore,
  type ParsedRow,
} from './spec'
import { parseFundingFromAccount } from '../funding'
import type { BalanceCheck, BalanceIssue } from './abcPdf'

pdfjsLib.GlobalWorkerOptions.workerSrc = workerUrl

export const ICBC_SOURCE = 'icbc'
export const ICBC_LABEL = '工商银行'

interface TextItem {
  axis: number
  cross: number
  str: string
}

type RawRow = Record<string, string>

interface PdfMeta {
  holder: string
  account: string
  period: string
}

export interface IcbcPdfResult {
  rows: ParsedRow[]
  meta: PdfMeta
  balanceCheck: BalanceCheck
}

// 表头文字 → 字段；表头位于每行最前（axis 最小），同名字段取最靠前者。
const HEADER_KEYS: Record<string, string> = {
  '交易日期': 'date',
  '账号': 'account',
  '储种': 'type',
  '序号': 'seq',
  '币种': 'currency',
  '钞汇': 'note',
  '摘要': 'summary',
  '地区': 'region',
  '收入/支出金额': 'amount',
  '余额': 'balance',
  '对方户名': 'party',
  '对方账号': 'partyAccount',
  '渠道': 'channel',
}

function readHeader(items: TextItem[]): Map<string, number> {
  // 表头 axis ≈ 63，数据从 ≈ 77 开始；同名取最靠前的表头，列位置用 cross。
  const cols = new Map<string, number>()
  for (const it of items) {
    const key = HEADER_KEYS[it.str.trim()]
    if (!key || it.axis >= 70 || cols.has(key)) continue
    cols.set(key, it.cross)
  }
  return cols
}

function columnOf(cross: number, cols: Map<string, number>): string {
  let best = ''
  let dist = Infinity
  for (const [key, c] of cols) {
    const d = Math.abs(cross - c)
    if (d < dist) { dist = d; best = key }
  }
  return best
}

function joinCell(items: TextItem[]): string {
  return items
    .sort((a, b) => a.axis - b.axis)
    .map(i => i.str.trim())
    .join('')
    .replace(/\s+/g, ' ')
    .trim()
}

function groupRows(items: TextItem[], cols: Map<string, number>): RawRow[] {
  const dateCol = cols.get('date')
  if (dateCol === undefined) return []
  // 同页逐行：日期项作为锚点；行距 18pt，同行各列 axis 偏差 ≤ 7pt。
  const anchors = items
    .filter(it => Math.abs(it.cross - dateCol) < 2 && /^\d{4}-\d{2}-\d{2}$/.test(it.str.trim()))
    .map(it => it.axis)
  const rows: RawRow[] = []
  for (const axis of anchors) {
    const buckets = new Map<string, TextItem[]>()
    for (const it of items) {
      if (Math.abs(it.axis - axis) >= 9) continue
      const key = columnOf(it.cross, cols)
      if (!key) continue
      if (!buckets.has(key)) buckets.set(key, [])
      buckets.get(key)!.push(it)
    }
    const raw: RawRow = {}
    for (const [key, list] of buckets) raw[key] = joinCell(list)
    rows.push(raw)
  }
  return rows
}

function readMeta(items: TextItem[]): PdfMeta {
  const text = items.map(i => i.str).join('\n')
  const pick = (re: RegExp) => (text.match(re)?.[1] || '').trim()
  return {
    holder: pick(/户名[：:]\s*([^\n]+)/),
    account: pick(/卡号\s*(\d+)/),
    period: pick(/起止日期[：:]\s*([^\n]+)/),
  }
}

function toOccurredAt(raw: RawRow): string {
  const date = (raw.date || '').match(/\d{4}-\d{2}-\d{2}/)?.[0] || ''
  const time = (raw.date || '').match(/\d{2}:\d{2}:\d{2}/)?.[0] || '00:00:00'
  return date ? `${date} ${time}` : ''
}

function toParsedRow(raw: RawRow, meta: PdfMeta): ParsedRow | null {
  const occurredAt = toOccurredAt(raw)
  const matched = (raw.amount || '').replace(/[,¥￥\s]/g, '').match(/^([+-]?)(\d+(?:\.\d+)?)$/)
  if (!occurredAt || !matched) return null

  const sign = matched[1]
  const amount = Number(matched[2])
  const direction: ParsedRow['direction'] = sign === '-' ? 'expense' : 'income'
  const status = raw.summary || ''
  const description = status || (raw.party === '--' ? '' : raw.party || '')
  const counterparty = raw.party === '--' ? '' : raw.party || ''
  const finalDirection = isRefundRow(status, description, status, amount)
    ? 'refund'
    : shouldIgnore(status, direction, amount)
      ? 'ignore'
      : direction

  const rawJson: Record<string, unknown> = {
    '交易日期': raw.date || '',
    '账号': raw.account || '',
    '储种': raw.type || '',
    '序号': raw.seq || '',
    '币种': raw.currency || '',
    '钞汇': raw.note || '',
    '摘要': status,
    '地区': raw.region || '',
    '收入/支出金额': raw.amount || '',
    '本次余额': raw.balance || '',
    '对方户名': counterparty,
    '对方账号': raw.partyAccount || '',
    '渠道': raw.channel || '',
    '户名': meta.holder,
    '卡号': meta.account,
    '起止日期': meta.period,
  }
  // 工行卡号 → 资金来源标记（尾号 5600），与平台账单的支付方式接头
  const funding = parseFundingFromAccount(meta.account, ICBC_SOURCE)
  if (funding) rawJson.__funding_source = funding

  const fp = computeFingerprint({
    source: ICBC_SOURCE,
    order_id: raw.seq || '',
    occurred_at: occurredAt,
    amount,
    counterparty,
    description,
    raw_json: rawJson,
  })

  return {
    occurred_at: occurredAt,
    amount,
    direction: finalDirection,
    source: ICBC_SOURCE,
    counterparty,
    description,
    raw_category: status,
    category: '',
    subcategory: '',
    payment_method: raw.channel || '',
    status,
    order_id: raw.seq || '',
    funding_source: funding,
    raw_json: rawJson,
    fingerprint: () => fp,
  }
}

function toCents(value: string): number | null {
  const s = String(value).replace(/[,¥￥\s]/g, '')
  if (!/^[+-]?\d+(?:\.\d+)?$/.test(s)) return null
  return Math.round(Number(s) * 100)
}

/**
 * 工行按时间正序打印：上一行余额 + 本行带符号金额 = 本行余额。
 * 与农行（倒序）方向相反，不能用同一个校验函数。
 * 只报告，不修改或丢弃数据。
 */
function checkBalanceChain(rows: ParsedRow[]): BalanceCheck {
  const issues: BalanceIssue[] = []
  let checked = 0
  let ok = 0
  let prev: number | null = null
  for (const row of rows) {
    const balance = toCents(String(row.raw_json['本次余额'] ?? ''))
    const amount = toCents(String(row.raw_json['收入/支出金额'] ?? ''))
    if (balance !== null && prev !== null && amount !== null) {
      checked++
      const expected = prev + amount
      if (Math.abs(expected - balance) <= 1) ok++
      else issues.push({
        occurred_at: row.occurred_at,
        balance: prev / 100,
        amount: amount / 100,
        expected: expected / 100,
        actual: balance / 100,
      })
    }
    if (balance !== null) prev = balance
  }
  return { checked, ok, issues }
}

/** 解析工商银行借记账户历史明细 PDF；不是工行格式时抛错 */
export async function parseIcbcPdf(buffer: ArrayBuffer): Promise<IcbcPdfResult> {
  const doc = await pdfjsLib.getDocument({ data: new Uint8Array(buffer) }).promise
  try {
    const pageItems: TextItem[][] = []
    for (let p = 1; p <= doc.numPages; p++) {
      const page = await doc.getPage(p)
      const content = await page.getTextContent()
      const items: TextItem[] = []
      for (const item of content.items) {
        if (!('str' in item) || !item.str.trim()) continue
        const t = item.transform
        // 工行正文基线方向 = (-1, 0)；斜向水印方向不为轴对齐，直接过滤。
        if (Math.abs(t[3]) > 0.01 || t[2] >= 0) continue
        items.push({
          axis: t[4],
          cross: t[5] + (item.width || 0) / 2,
          str: item.str,
        })
      }
      pageItems.push(items)
    }

    const allItems = pageItems.flat()
    const allText = allItems.map(i => i.str).join('\n')
    if (!allText.includes('中国工商银行')) {
      throw new Error('未识别为工商银行交易明细')
    }

    const meta = readMeta(allItems)
    const rows = pageItems
      .flatMap(items => groupRows(items, readHeader(items)))
      .map(raw => toParsedRow(raw, meta))
      .filter((r): r is ParsedRow => !!r)
    if (!rows.length) throw new Error('工商银行 PDF 里没找到可识别的交易明细')
    return { rows, meta, balanceCheck: checkBalanceChain(rows) }
  } finally {
    await doc.destroy()
  }
}
