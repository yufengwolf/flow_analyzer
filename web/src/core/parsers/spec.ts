// 平台解析器 —— 和 Python core/parsers 1:1 对齐
// match: 所有 required 列都精确命中才算（Python 的 "交易时间" in columns）
// parse: 用 Python 同款逻辑
// 统一 Parser 接口

import crypto from 'crypto-js'
import { parseFundingFromPayment, type FundingSource } from '../funding'

export interface ParsedRow {
  occurred_at: string
  amount: number
  direction: 'expense' | 'income' | 'transfer' | 'ignore' | 'refund'
  source: string
  counterparty: string
  description: string
  raw_category: string
  category: string
  subcategory: string
  payment_method: string
  status: string
  order_id: string
  funding_source: FundingSource | null
  raw_json: Record<string, unknown>
  fingerprint(): string
}

export interface PlatformSpec {
  key: string
  label: string
  required: string[]          // 必须全部精确命中
  fields: Record<string, string[]>
}

// ===== 严格匹配列名 =====
export const PLATFORMS: PlatformSpec[] = [
  {
    key: 'alipay',
    label: '支付宝',
    required: ['交易时间', '交易对方', '商品说明', '金额'],
    fields: {
      occurred: ['交易时间'],
      counterparty: ['交易对方'],
      description: ['商品说明'],
      amount: ['金额'],
      rawCategory: ['交易分类'],
      paymentMethod: ['收/付款方式'],
      status: ['交易状态'],
      orderId: ['交易订单号', '商家订单号'],
      rawDir: ['收/支'],
    },
  },
  {
    key: 'wechat',
    label: '微信',
    required: ['交易时间', '交易对方', '金额(元)'],
    fields: {
      occurred: ['交易时间'],
      counterparty: ['交易对方'],
      description: ['商品'],
      amount: ['金额(元)'],
      rawCategory: ['交易类型'],
      paymentMethod: ['支付方式'],
      status: ['当前状态'],
      orderId: ['交易单号', '商户单号'],
      rawDir: ['收/支'],
    },
  },
  {
    key: 'jd',
    label: '京东',
    required: ['交易时间', '商户名称', '交易说明'],
    fields: {
      occurred: ['交易时间'],
      counterparty: ['商户名称'],
      description: ['交易说明'],
      amount: ['金额'],
      rawCategory: ['交易分类'],
      paymentMethod: ['收/付款方式'],
      status: ['交易状态'],
      orderId: ['交易订单号', '商户订单号'],
      rawDir: ['收/支'],
    },
  },
]

// ===== 工具（和 Python 版对齐）=====

// 全角转半角 + 去不可见字符 —— 让列名匹配更鲁棒
function normalize(v: any): string {
  if (v === null || v === undefined) return ''
  // 注意：不能删 '*' —— 支付宝退款单号是「原单号*退款后缀」，删掉后无法配对原订单。
  let s = String(v).replace(/[\t\ufeff]/g, '').trim()
  // 全角括号 → 半角
  s = s.replace(/（/g, '(').replace(/）/g, ')')
  return s
}

/** 把 raw_json 归一化成稳定字符串：key 排序、值 normalize、排除内部对账字段 */
export function canonicalRaw(raw: Record<string, unknown>): string {
  return JSON.stringify(
    Object.keys(raw || {})
      .filter(k => !k.startsWith('__'))
      .sort()
      .map(k => [normalize(k), normalize(raw[k])]),
  )
}

export interface FingerprintInput {
  source: string
  order_id: string
  occurred_at: string
  amount: number
  counterparty: string
  description: string
  raw_json: Record<string, unknown>
}

/**
 * 指纹 v2：
 * - 京东同一订单号可对应多行商品/分期，必须按整行内容区分；
 * - 其他平台订单号唯一，加入金额/时间/对方/说明防止碰撞；
 * - 无订单号时按整行内容区分。
 * 不保留旧算法，升级时直接覆盖库内 fingerprint。
 */
export function computeFingerprint(input: FingerprintInput): string {
  const source = normalize(input.source)
  const orderId = normalize(input.order_id)
  const time = normalize(input.occurred_at)
  const amount = (Number(input.amount) || 0).toFixed(2)
  const party = normalize(input.counterparty)
  const desc = normalize(input.description)
  // 京东同订单多行、农行日志号重复（结息/利息税行都是 0000000001）都按整行区分
  if (source === 'jd' || source === 'abc' || source === 'icbc') {
    return crypto.SHA256(`v2|${source}|${orderId}|${canonicalRaw(input.raw_json)}`).toString()
  }
  if (orderId) {
    return crypto.SHA256(`v2|${source}|${orderId}|${amount}|${time}|${party}|${desc}`).toString()
  }
  return crypto.SHA256(`v2|${source}|${canonicalRaw(input.raw_json)}`).toString()
}

function rowMap(columns: string[], row: string[]): Record<string, string> {
  const m: Record<string, string> = {}
  for (let i = 0; i < columns.length; i++) {
    m[normalize(columns[i])] = i < row.length ? normalize(row[i]) : ''
  }
  return m
}

// Python: map_direction
export function mapDirection(raw: string): ParsedRow['direction'] {
  if (raw === '支出') return 'expense'
  if (raw === '收入') return 'income'
  if (raw === '不计收支' || raw === '/' || raw === '转账') return 'transfer'
  // 空或其他：微信账单里"收/支"可能是空 → 默认 expense
  return 'expense'
}

// Python: AMOUNT_RE + parse_amount + refund_in_status
function parseAmount(raw: string, status: string): number {
  let text = normalize(raw).replace(/[¥￥, ]/g, '')
  if (!text) return 0
  // 主金额 + 金额字段自带的退款后缀：
  //   京东「343.60(已退款166.18)」→ 净额 177.42
  //   京东「7499.00(已全额退款)」 → 净额 0（此前不认这个写法，导致全额退款行虚增）
  const m = text.match(/(-?\d+(?:\.\d+)?)(?:\s*\((已全额退款|已退款\s*\d+(?:\.\d+)?)\))?/)
  if (!m) {
    // 简化：直接 parseFloat
    const n = parseFloat(text)
    return Number.isFinite(n) ? n : 0
  }
  let amt = parseFloat(m[1])
  if (m[2]) {
    amt = /已全额退款/.test(m[2]) ? 0 : amt - parseFloat(m[2].replace(/已退款\s*/, ''))
  }
  // status 里的退款
  const refundM = status.match(/(?:已退款|退款)[^\d]*(\d+(?:\.\d+)?)/)
  if (refundM) {
    const rf = parseFloat(refundM[1])
    if (rf && rf <= amt) amt -= rf
  }
  return Math.abs(amt)
}

// Python: parse_datetime + DATETIME_RE
function parseDatetime(raw: string): string {
  const text = normalize(raw)
  if (!text) return ''
  const m = text.match(/(\d{4}[-/]\d{1,2}[-/]\d{1,2}(?:[ T]\d{1,2}:\d{1,2}(?::\d{1,2})?)?)/)
  if (!m) return ''
  let dt = m[1].replace(/\//g, '-').replace('T', ' ')
  // 补齐秒
  if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(dt)) dt += ' 00:00:00'
  return dt
}

// Python: should_ignore —— 0 元、unknown/转账、关闭/退款
export function shouldIgnore(status: string, direction: string, amount: number): boolean {
  if (amount === 0) return true
  if (direction === 'transfer') return true
  if (direction === 'unknown') return true
  return /交易关闭|对方已退还|已全额退款|已关闭/.test(status)
}

/**
 * 独立退款行识别：状态必须是「退款成功」（支付宝/京东的独立退款流水），金额 > 0。
 * - 支付宝「交易分类=退款」但状态「交易成功」的是理财买入退款，不算；「退款-」前缀只是展示格式
 * - 微信「已退款¥X」不是独立退款行：它附在原支出行上（金额已由 parseAmount 净额化），
 *   或附在「收入」退款入账行上（金额会被扣成 0 → ignore）。若把它当 refund 会二次扣减。
 *   所以微信的「已退款」一律不进 refund 池。
 */
export function isRefundRow(status: string, _description: string, _rawCategory: string, amount: number): boolean {
  if (amount <= 0) return false
  return /退款成功|退款退/.test(status)
}

// ===== 核心 =====

// 宽松匹配：每个 required 关键词都能在某列里找到（includes 子串）
// 这样全角半角、尾部空格、后缀（"金额(元)" 包含 "金额"）都能兜住
function matchParser(columns: string[], sourceHint = ''): PlatformSpec | null {
  const normCols = columns.map(normalize).filter(Boolean)

  const requiredHit = (required: string[]) =>
    required.every(req => normCols.some(col => col.includes(normalize(req))))

  if (sourceHint) {
    const hit = PLATFORMS.find(p => p.key === sourceHint)
    if (hit && requiredHit(hit.required)) return hit
    return null
  }
  // 优先级：required 更多的先检查（更具体的匹配优先，避免互相吞）
  const sorted = [...PLATFORMS].sort((a, b) => b.required.length - a.required.length)
  for (const p of sorted) {
    if (requiredHit(p.required)) return p
  }
  return null
}

// 从 rowMap 里按关键词找字段 —— 同样用 includes 子串匹配
function getField(mapped: Record<string, string>, names: string[]): string {
  for (const n of names) {
    const norm = normalize(n)
    // 精确优先
    if (mapped[norm]) return mapped[norm]
    // 子串匹配
    for (const key of Object.keys(mapped)) {
      if (key.includes(norm) && mapped[key]) return mapped[key]
    }
  }
  return ''
}

export function parseRows(spec: PlatformSpec, columns: string[], rows: string[][]): ParsedRow[] {
  const out: ParsedRow[] = []
  for (const row of rows) {
    const mapped = rowMap(columns, row)
    const occurredAt = parseDatetime(getField(mapped, spec.fields.occurred))
    if (!occurredAt) continue
    const status = getField(mapped, spec.fields.status)
    const refundAdj = parseAmount(getField(mapped, spec.fields.amount), status) // amount 再用 status 里的退款修正
    const rawDir = getField(mapped, spec.fields.rawDir)
    const direction = mapDirection(rawDir)
    const description = getField(mapped, spec.fields.description)
    const rawCategory = getField(mapped, spec.fields.rawCategory)
    const refund = isRefundRow(status, description, rawCategory, refundAdj)
    // 退款行保留为独立 refund 方向，不再被 shouldIgnore 丢弃
    const finalDir = refund ? 'refund'
      : (shouldIgnore(status, direction, refundAdj) ? 'ignore' : direction)
    const orderId = getField(mapped, spec.fields.orderId)

    const source = spec.key
    const amountAbs = refundAdj
    const paymentMethod = getField(mapped, spec.fields.paymentMethod)
    const funding = parseFundingFromPayment(paymentMethod)

    const fp = computeFingerprint({
      source,
      order_id: orderId,
      occurred_at: occurredAt,
      amount: amountAbs,
      counterparty: getField(mapped, spec.fields.counterparty),
      description,
      raw_json: mapped,
    })

    // __funding_source 以 __ 开头，canonicalRaw 会过滤，故不影响指纹；仅供去重接头/展示
    const rawForDb: Record<string, unknown> = funding ? { ...mapped, __funding_source: funding } : mapped
    out.push({
      occurred_at: occurredAt,
      amount: amountAbs,
      direction: finalDir,
      source,
      counterparty: getField(mapped, spec.fields.counterparty),
      description,
      raw_category: rawCategory,
      category: '',
      subcategory: '',
      payment_method: paymentMethod,
      status,
      order_id: orderId,
      funding_source: funding,
      raw_json: rawForDb,
      fingerprint: () => fp,
    })
  }
  return out
}

export { matchParser }
