// 农业银行活期交易明细 PDF：按坐标还原表格，不依赖固定行数
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs'
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url'
import {
  computeFingerprint,
  isRefundRow,
  shouldIgnore,
  type ParsedRow,
} from './spec'
import { parseFundingFromAccount } from '../funding'

pdfjsLib.GlobalWorkerOptions.workerSrc = workerUrl

export const ABC_SOURCE = 'abc'
export const ABC_LABEL = '农业银行'

interface TextItem {
  x: number
  y: number
  str: string
}

type RawRow = Record<string, string>

interface PdfMeta {
  holder: string
  account: string
  statementNo: string
  period: string
}

export interface BalanceIssue {
  occurred_at: string
  balance: number       // 本行余额（元）
  amount: number        // 本行带符号金额（元）
  expected: number      // 按余额链推算的下一行余额
  actual: number        // 下一行实际余额
}

export interface BalanceCheck {
  checked: number
  ok: number
  issues: BalanceIssue[]
}

export interface AbcPdfResult {
  rows: ParsedRow[]
  meta: PdfMeta
  balanceCheck: BalanceCheck
}

// PDF 里的固定列起点（A4 宽度 595）
const COLUMNS: { key: string; right: number }[] = [
  { key: 'date', right: 90 },
  { key: 'time', right: 130 },
  { key: 'summary', right: 175 },
  { key: 'amount', right: 215 },
  { key: 'balance', right: 255 },
  { key: 'counterparty', right: 308 },
  { key: 'log', right: 350 },
  { key: 'channel', right: 393 },
  { key: 'remark', right: Infinity },
]

function columnOf(x: number): string {
  for (const c of COLUMNS) if (x < c.right) return c.key
  return 'remark'
}

function joinCell(items: TextItem[]): string {
  // 同一列多行按 y、x 排序后直接拼接：中文折行处没有分隔符
  return items
    .sort((a, b) => a.y - b.y || a.x - b.x)
    .map(i => i.str.trim())
    .join('')
    .replace(/\s+/g, ' ')
    .trim()
}

function readMeta(items: TextItem[]): PdfMeta {
  const text = items.map(i => i.str).join('\n')
  const pick = (re: RegExp) => (text.match(re)?.[1] || '').trim()
  return {
    holder: pick(/户名[：:]\s*([^\n]+)/),
    account: pick(/账户[：:]\s*([^\n]+)/),
    statementNo: pick(/电子流水号[：:]\s*([^\n]+)/),
    period: pick(/起止日期[：:]\s*([^\n]+)/),
  }
}

function groupRows(items: TextItem[]): RawRow[] {
  const starts = items
    .map((it, i) => ({ it, i }))
    .filter(({ it }) => it.x >= 48 && it.x < 80 && /^\d{8}$/.test(it.str))
    .map(({ i }) => i)

  const rows: RawRow[] = []
  for (const start of starts) {
    const y0 = items[start].y
    // 行高约 15pt；同行折行在 y+5.5，下一行在 y+15
    const cell = items.filter(it => it.y >= y0 - 1 && it.y < y0 + 14.5)
    const raw: RawRow = {}
    const buckets = new Map<string, TextItem[]>()
    for (const it of cell) {
      const key = columnOf(it.x)
      if (!buckets.has(key)) buckets.set(key, [])
      buckets.get(key)!.push(it)
    }
    for (const [key, list] of buckets) raw[key] = joinCell(list)
    rows.push(raw)
  }
  return rows
}

function toOccurredAt(raw: RawRow): string {
  const date = (raw.date || '').replace(/\D/g, '')
  const time = (raw.time || '').replace(/\D/g, '').padStart(6, '0')
  if (!/^\d{8}$/.test(date)) return ''
  const hh = time.slice(0, 2) || '00'
  const mm = time.slice(2, 4) || '00'
  const ss = time.slice(4, 6) || '00'
  return `${date.slice(0, 4)}-${date.slice(4, 6)}-${date.slice(6, 8)} ${hh}:${mm}:${ss}`
}

function toParsedRow(raw: RawRow, meta: PdfMeta): ParsedRow | null {
  const occurredAt = toOccurredAt(raw)
  const matched = (raw.amount || '').replace(/[,¥￥\s]/g, '').match(/^([+-]?)(\d+(?:\.\d+)?)$/)
  if (!occurredAt || !matched) return null

  const sign = matched[1]
  const amount = Number(matched[2])
  const direction: ParsedRow['direction'] = sign === '-' ? 'expense' : 'income'
  const status = raw.summary || ''
  const description = (raw.remark || '').replace(/^[A-Z]{2}\d+[A-Za-z0-9]*/, '') || status
  const counterparty = raw.counterparty === '--' ? '' : raw.counterparty || ''
  const finalDirection = isRefundRow(status, description, status, amount)
    ? 'refund'
    : shouldIgnore(status, direction, amount)
      ? 'ignore'
      : direction

  const rawJson: Record<string, unknown> = {
    '交易日期': raw.date || '',
    '交易时间': raw.time || '',
    '交易摘要': status,
    '交易金额': raw.amount || '',
    '本次余额': raw.balance || '',
    '对手信息': counterparty,
    '日志号': raw.log || '',
    '交易渠道': raw.channel || '',
    '交易附言': raw.remark || '',
    '户名': meta.holder,
    '账户': meta.account,
    '电子流水号': meta.statementNo,
  }
  // 农行账户号 → 资金来源标记（尾号 8273），与微信/支付宝账单的支付方式接头
  const funding = parseFundingFromAccount(meta.account, ABC_SOURCE)
  if (funding) rawJson.__funding_source = funding

  const fp = computeFingerprint({
    source: ABC_SOURCE,
    order_id: raw.log || '',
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
    source: ABC_SOURCE,
    counterparty,
    description,
    raw_category: status,
    category: '',
    subcategory: '',
    payment_method: raw.channel || '',
    status,
    order_id: raw.log || '',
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
 * 银行按时间倒序打印：本行余额 - 本行带符号金额 = 下一行（更早）余额。
 * 用它校验跨行解析是否错位（如跨页拼接、列错位、符号丢失）。
 * 只报告，不修改或丢弃数据。
 */
function checkBalanceChain(rows: ParsedRow[]): BalanceCheck {
  const issues: BalanceIssue[] = []
  let checked = 0
  let ok = 0
  for (let i = 0; i < rows.length - 1; i++) {
    const cur = rows[i]
    const next = rows[i + 1]
    const balance = toCents(String(cur.raw_json['本次余额'] ?? ''))
    const nextBalance = toCents(String(next.raw_json['本次余额'] ?? ''))
    const amount = toCents(String(cur.raw_json['交易金额'] ?? ''))
    if (balance === null || nextBalance === null || amount === null) continue
    checked++
    const expected = balance - amount
    if (Math.abs(expected - nextBalance) <= 1) ok++
    else issues.push({
      occurred_at: cur.occurred_at,
      balance: balance / 100,
      amount: amount / 100,
      expected: expected / 100,
      actual: nextBalance / 100,
    })
  }
  return { checked, ok, issues }
}

/** 解析农业银行 PDF 活期交易明细；不是农行格式时抛错 */
export async function parseAbcPdf(buffer: ArrayBuffer): Promise<AbcPdfResult> {
  const doc = await pdfjsLib.getDocument({ data: new Uint8Array(buffer) }).promise
  try {
    // 必须逐页分组：不同页的行 y 坐标完全相同（143、158…），
    // 合并后按 y 抓取会把第 1 页行和第 2 页行拼成同一行，金额/日期解析失败导致整页漏单。
    const pageItems: TextItem[][] = []
    for (let p = 1; p <= doc.numPages; p++) {
      const page = await doc.getPage(p)
      const content = await page.getTextContent()
      const height = page.view[3]
      const items: TextItem[] = []
      for (const item of content.items) {
        if (!('str' in item) || !item.str.trim()) continue
        items.push({
          x: item.transform[4],
          y: height - item.transform[5],
          str: item.str,
        })
      }
      pageItems.push(items)
    }

    const allItems = pageItems.flat()
    const allText = allItems.map(i => i.str).join('\n')
    if (!allText.includes('中国农业银行')) {
      throw new Error('未识别为农业银行交易明细')
    }

    const meta = readMeta(allItems)
    const rows = pageItems
      .flatMap(items => groupRows(items))
      .map(raw => toParsedRow(raw, meta))
      .filter((r): r is ParsedRow => !!r)
    if (!rows.length) throw new Error('农业银行 PDF 里没找到可识别的交易明细')
    return { rows, meta, balanceCheck: checkBalanceChain(rows) }
  } finally {
    await doc.destroy()
  }
}
