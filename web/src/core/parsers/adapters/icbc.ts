// 工商银行借记账户历史明细 PDF：横向 /Rotate 90，文字竖排。
// axis = transform[4]（行方向），cross = transform[5] + width/2（列方向）。
// 斜向水印因方向不轴对齐被过滤；每页独立分组避免跨页拼接。
import type { Adapter, PdfTextItem, ParsedRow } from '../types'
import { computeFingerprint } from '../shared/fingerprint'
import { checkBalanceChain, isBankRefund, isRefundRow, markRefundRole, shouldIgnore } from '../shared/rules'
import { parseFundingFromAccount } from '../../funding'

type RawRow = Record<string, string>

interface PdfMeta {
  holder: string
  account: string
  period: string
}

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

function readHeader(items: PdfTextItem[]): Map<string, number> {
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

function joinCell(items: PdfTextItem[]): string {
  return items
    .sort((a, b) => a.axis - b.axis)
    .map(i => i.str.trim())
    .join('')
    .replace(/\s+/g, ' ')
    .trim()
}

function groupRows(items: PdfTextItem[], cols: Map<string, number>): RawRow[] {
  const dateCol = cols.get('date')
  if (dateCol === undefined) return []
  const anchors = items
    .filter(it => Math.abs(it.cross - dateCol) < 2 && /^\d{4}-\d{2}-\d{2}$/.test(it.str.trim()))
    .map(it => it.axis)
  const rows: RawRow[] = []
  for (const axis of anchors) {
    const buckets = new Map<string, PdfTextItem[]>()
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

function readMeta(items: PdfTextItem[]): PdfMeta {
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

  const amount = Number(matched[2])
  const direction: ParsedRow['direction'] = matched[1] === '-' ? 'expense' : 'income'
  const status = raw.summary || ''
  const description = status || (raw.party === '--' ? '' : raw.party || '')
  const counterparty = raw.party === '--' ? '' : raw.party || ''
  // 方向只表达资金流向；退款行是钱进来 → income，角色写元数据
  const isRefund = isRefundRow(status, description, status, amount) || isBankRefund(status, amount)
  const finalDirection: ParsedRow['direction'] = isRefund ? 'income' : direction
  const ignored = shouldIgnore(status, amount)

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
  const funding = parseFundingFromAccount(meta.account, 'icbc')
  if (funding) rawJson.__funding_source = funding
  if (isRefund) Object.assign(rawJson, markRefundRole(rawJson))
  if (ignored) rawJson.__not_counted = 'status'
  const scope = `${meta.holder}|${meta.account}`
  rawJson.__account_scope = scope

  const fp = computeFingerprint({
    source: 'icbc',
    order_id: raw.seq || '',
    occurred_at: occurredAt,
    amount,
    counterparty,
    description,
    scope,
    raw_json: rawJson,
  }, 'row')

  return {
    occurred_at: occurredAt, amount, direction: finalDirection, source: 'icbc',
    counterparty, description, raw_category: status, category: ignored ? 'ignore' : '', subcategory: '',
    payment_method: raw.channel || '', status, order_id: raw.seq || '',
    funding_source: funding, raw_json: rawJson, fingerprint: () => fp,
  }
}

export const icbcAdapter: Adapter = {
  key: 'icbc',
  label: '工商银行',
  kind: 'pdf',
  family: 'bank',
  fingerprintMode: 'row',
  match: async ctx => (await ctx.pdf()).text.includes('中国工商银行'),
  parse: async ctx => {
    const pdf = await ctx.pdf()
    const allItems = pdf.pages.flat()
    // 正文基线方向 (-1,0)，斜向水印不轴对齐；过滤掉避免干扰列识别
    const body = pdf.pages.map(items => items.filter(it => Math.abs(it.dirY) < 0.01 && it.dirX < 0))
    const meta = readMeta(allItems)
    const rows = body
      .flatMap(items => groupRows(items, readHeader(items)))
      .map(raw => toParsedRow(raw, meta))
      .filter((r): r is ParsedRow => !!r)
    if (!rows.length) throw new Error('工商银行 PDF 里没找到可识别的交易明细')
    return {
      columns: ['交易日期', '交易时间', '账号', '储种', '序号', '币种', '钞汇', '摘要', '地区', '收入/支出金额', '余额', '对方户名', '对方账号', '渠道'],
      skipped: 0,
      rows,
      // 银行正序打印：上一行余额 + 带符号金额 = 本行余额
      balanceCheck: checkBalanceChain(rows, 'asc', '本次余额', '收入/支出金额'),
    }
  },
}
