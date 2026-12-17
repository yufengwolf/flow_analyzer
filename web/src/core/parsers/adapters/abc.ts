// 农业银行活期交易明细 PDF：A4 正向页，按固定列 x 边界还原行。
// 逐页分组：多页行 y 相同，合并会拼出跨页假行导致漏单。
import type { Adapter, ParseOutcome, ParsedRow, PdfTextItem } from '../types'
import { computeFingerprint } from '../shared/fingerprint'
import { checkBalanceChain, isBankRefund, isRefundRow, markRefundRole, shouldIgnore } from '../shared/rules'
import { parseFundingFromAccount } from '../../funding'

type RawRow = Record<string, string>

interface PdfMeta {
  holder: string
  account: string
  statementNo: string
  period: string
}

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

function joinCell(items: PdfTextItem[]): string {
  return items
    .sort((a, b) => a.y - b.y || a.x - b.x)
    .map(i => i.str.trim())
    .join('')
    .replace(/\s+/g, ' ')
    .trim()
}

function readMeta(items: PdfTextItem[]): PdfMeta {
  const text = items.map(i => i.str).join('\n')
  const pick = (re: RegExp) => (text.match(re)?.[1] || '').trim()
  return {
    holder: pick(/户名[：:]\s*([^\n]+)/),
    account: pick(/账户[：:]\s*([^\n]+)/),
    statementNo: pick(/电子流水号[：:]\s*([^\n]+)/),
    period: pick(/起止日期[：:]\s*([^\n]+)/),
  }
}

function groupRows(items: PdfTextItem[]): RawRow[] {
  const starts = items
    .map((it, i) => ({ it, i }))
    .filter(({ it }) => it.x >= 48 && it.x < 80 && /^\d{8}$/.test(it.str))
    .map(({ i }) => i)
  const rows: RawRow[] = []
  for (const start of starts) {
    const y0 = items[start].y
    // 行高约 15pt，同行折行在 y+5.5
    const cell = items.filter(it => it.y >= y0 - 1 && it.y < y0 + 14.5)
    const buckets = new Map<string, PdfTextItem[]>()
    for (const it of cell) {
      const key = columnOf(it.x)
      if (!buckets.has(key)) buckets.set(key, [])
      buckets.get(key)!.push(it)
    }
    const raw: RawRow = {}
    for (const [key, list] of buckets) raw[key] = joinCell(list)
    rows.push(raw)
  }
  return rows
}

function toOccurredAt(raw: RawRow): string {
  const date = (raw.date || '').replace(/\D/g, '')
  const time = (raw.time || '').replace(/\D/g, '').padStart(6, '0')
  if (!/^\d{8}$/.test(date)) return ''
  return `${date.slice(0, 4)}-${date.slice(4, 6)}-${date.slice(6, 8)} ${time.slice(0, 2) || '00'}:${time.slice(2, 4) || '00'}:${time.slice(4, 6) || '00'}`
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
  // 方向只表达资金流向；退款行是钱进来 → income，角色写元数据
  const isRefund = isRefundRow(status, description, status, amount) || isBankRefund(status, amount)
  const finalDirection: ParsedRow['direction'] = isRefund ? 'income' : direction
  const ignored = shouldIgnore(status, amount)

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
  const funding = parseFundingFromAccount(meta.account, 'abc')
  if (funding) rawJson.__funding_source = funding
  if (isRefund) Object.assign(rawJson, markRefundRole(rawJson))
  if (ignored) rawJson.__not_counted = 'status'
  const scope = `${meta.holder}|${meta.account}`
  rawJson.__account_scope = scope

  const fp = computeFingerprint({
    source: 'abc',
    order_id: raw.log || '',
    occurred_at: occurredAt,
    amount,
    counterparty,
    description,
    scope,
    raw_json: rawJson,
  }, 'row')

  return {
    occurred_at: occurredAt, amount, direction: finalDirection, source: 'abc',
    counterparty, description, raw_category: status, category: ignored ? 'ignore' : '', subcategory: '',
    payment_method: raw.channel || '', status, order_id: raw.log || '',
    funding_source: funding, raw_json: rawJson, fingerprint: () => fp,
  }
}

export const abcAdapter: Adapter = {
  key: 'abc',
  label: '农业银行',
  kind: 'pdf',
  family: 'bank',
  fingerprintMode: 'row',
  match: async ctx => (await ctx.pdf()).text.includes('中国农业银行'),
  parse: async ctx => {
    const pdf = await ctx.pdf()
    const meta = readMeta(pdf.pages.flat())
    const rows = pdf.pages
      .flatMap(items => groupRows(items))
      .map(raw => toParsedRow(raw, meta))
      .filter((r): r is ParsedRow => !!r)
    if (!rows.length) throw new Error('农业银行 PDF 里没找到可识别的交易明细')
    const outcome: ParseOutcome = {
      columns: ['交易日期', '交易时间', '交易摘要', '交易金额', '本次余额', '对手信息', '日志号', '交易渠道', '交易附言'],
      skipped: 0,
      rows,
      // 银行倒序打印：本行余额 - 带符号金额 = 下一行余额
      balanceCheck: checkBalanceChain(rows, 'desc', '本次余额', '交易金额'),
    }
    return outcome
  },
}
