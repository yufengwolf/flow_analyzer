// 抖音支付「支付交易流水」PDF：横向 A4 正向页，按表头 x 坐标还原列。
// 与工行一致：只取轴对齐正文（dirX≈0, dirY>0），斜向水印/印章文字不进列；
// 每页独立分组，页脚「说明：」与页码作为行边界，避免把说明拼进最后一笔。
import type { Adapter, ParsedRow, PdfTextItem } from '../types'
import { computeFingerprint } from '../shared/fingerprint'
import {
  isRefundRow, mapDirection, markRefundRole, normalize, parseAmount,
  parseDatetime, shouldIgnore,
} from '../shared/rules'
import { parseFundingFromPayment, parseFundingSplit } from '../../funding'

type RawRow = Record<string, string>

interface PdfMeta {
  serial: string
  exportedAt: string
  holder: string
  cert: string
  period: string
  txType: string
}

const HEADER_KEYS: Record<string, string> = {
  '交易时间': 'time',
  '交易对方': 'party',
  '商品说明': 'desc',
  '收/支/其他': 'direction',
  '金额(元)': 'amount',
  '收/付款方式': 'payment',
  '交易单号': 'order',
  '商家单号': 'merchant',
}

const COLUMNS = ['交易时间', '交易对方', '商品说明', '收/支/其他', '金额（元）', '收/付款方式', '交易单号', '商家单号']

/** 正文文本方向：横向页 dirX≈0、dirY>0；斜向水印/印章文字方向不轴对齐，排除 */
function isBody(it: PdfTextItem): boolean {
  return Math.abs(it.dirX) < 0.01 && it.dirY > 0
}

function readHeader(items: PdfTextItem[]): Map<string, number> {
  const cols = new Map<string, number>()
  for (const it of items) {
    const key = HEADER_KEYS[normalize(it.str)]
    if (!key || cols.has(key)) continue
    cols.set(key, it.x)
  }
  return cols
}

function columnOf(x: number, cols: Map<string, number>): string {
  let best = ''
  let dist = Infinity
  for (const [key, cx] of cols) {
    const d = Math.abs(x - cx)
    if (d < dist) { dist = d; best = key }
  }
  return best
}

function joinCell(items: PdfTextItem[]): string {
  return normalize(items
    .sort((a, b) => a.y - b.y || a.x - b.x)
    .map(i => i.str.trim())
    .join(''))
}

function readMeta(items: PdfTextItem[]): PdfMeta {
  const text = items.map(i => i.str).join('\n')
  const pick = (re: RegExp) => normalize(text.match(re)?.[1] || '')
  return {
    serial: pick(/编号[：:]\s*(\d+)/),
    exportedAt: pick(/导出时间[：:]\s*([\d-]+\s+[\d:]+)/),
    holder: pick(/抖音支付\s+([^\s(]+)\s*\(\s*证件号码[：:]\s*\d+\s*\)/),
    cert: pick(/证件号码[：:]\s*(\d+)/),
    period: pick(/交易时间段[：:]\s*([^\n]+)/),
    txType: pick(/交易类型[：:]\s*([^\n]+)/),
  }
}

function footerY(items: PdfTextItem[]): number {
  const marks = items.filter(it => /^说明[：:]/.test(it.str) || /^\d+\s*\/\s*\d+$/.test(it.str) || it.str === '抖音支付科技有限公司')
  return marks.length ? Math.min(...marks.map(it => it.y)) : Infinity
}

function groupRows(items: PdfTextItem[], cols: Map<string, number>): RawRow[] {
  const timeCol = cols.get('time')
  if (timeCol === undefined) return []
  const anchors = items
    .filter(it => Math.abs(it.x - timeCol) < 28 && /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(it.str.trim()))
    .map(it => it.y)
    .sort((a, b) => a - b)
  const end = footerY(items)
  const rows: RawRow[] = []
  for (let i = 0; i < anchors.length; i++) {
    const y0 = anchors[i]
    const y1 = Math.min(anchors[i + 1] ?? Infinity, end) - 2
    const buckets = new Map<string, PdfTextItem[]>()
    for (const it of items) {
      if (it.y < y0 - 1 || it.y >= y1) continue
      const key = columnOf(it.x, cols)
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

function toParsedRow(raw: RawRow, meta: PdfMeta): ParsedRow | null {
  const occurredAt = parseDatetime(raw.time || '')
  const amount = parseAmount(raw.amount || '')
  if (!occurredAt || !(amount > 0)) return null

  const party = raw.party || ''
  const description = raw.desc || ''
  const dirText = normalize(raw.direction || '')
  const direction = mapDirection(dirText === '其他' ? '不计收支' : dirText)
  const payment = raw.payment || ''
  const status = dirText
  const ignored = direction === 'neutral' || shouldIgnore(status, amount)
  // 抖音把退款记成「收入 + 商品说明/收付款方式=退款」；资金方向仍按账单事实保留 income，
  // 退款角色写元数据，报表按负支出冲减，绝不当成收入。
  const refund = direction === 'income' && (/退款/.test(description) || /退款/.test(payment))
    || isRefundRow(status, description, party, amount)

  const rawJson: Record<string, unknown> = {
    '交易时间': raw.time || '',
    '交易对方': party,
    '商品说明': description,
    '收/支/其他': dirText,
    '金额（元）': raw.amount || '',
    '收/付款方式': payment,
    '交易单号': raw.order || '',
    '商家单号': raw.merchant || '',
    '编号': meta.serial,
    '导出时间': meta.exportedAt,
    '交易时间段': meta.period,
    '交易类型': meta.txType,
    '户名': meta.holder,
  }
  const scope = `${meta.holder}|${meta.cert}`
  rawJson.__account_scope = scope
  const funding = parseFundingFromPayment(normalize(payment))
  if (funding) rawJson.__funding_source = funding
  const split = parseFundingSplit(normalize(payment))
  if (split) rawJson.__funding_split = split
  if (refund) Object.assign(rawJson, markRefundRole(rawJson))
  if (ignored) rawJson.__not_counted = direction === 'neutral' ? 'direction' : 'status'

  const fp = computeFingerprint({
    source: 'douyin',
    order_id: raw.order || '',
    occurred_at: occurredAt,
    amount,
    counterparty: party,
    description,
    scope,
    raw_json: rawJson,
  }, 'auto')

  return {
    occurred_at: occurredAt, amount, direction, source: 'douyin',
    counterparty: party, description, raw_category: party,
    category: ignored ? 'ignore' : '', subcategory: '',
    payment_method: payment, status, order_id: raw.order || '',
    funding_source: funding, raw_json: rawJson, fingerprint: () => fp,
  }
}

export const douyinAdapter: Adapter = {
  key: 'douyin',
  label: '抖音',
  kind: 'pdf',
  family: 'platform',
  fingerprintMode: 'auto',
  match: async ctx => {
    const text = (await ctx.pdf()).text
    return text.includes('支付交易流水') && text.includes('抖音支付') && text.includes('商家单号')
  },
  parse: async ctx => {
    const pdf = await ctx.pdf()
    const meta = readMeta(pdf.pages.flat())
    const body = pdf.pages.map(items => items.filter(isBody))
    const parsed = body
      .flatMap(items => groupRows(items, readHeader(items)))
      .map(raw => toParsedRow(raw, meta))
      .filter((r): r is ParsedRow => !!r)
    if (!parsed.length) throw new Error('抖音支付 PDF 里没找到可识别的交易明细')
    const anchors = body.reduce((n, items) => n + groupRows(items, readHeader(items)).length, 0)
    return { columns: COLUMNS, skipped: Math.max(0, anchors - parsed.length), rows: parsed }
  },
}
