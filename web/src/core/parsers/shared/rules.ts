// 各平台共用的账务规则：方向、金额、时间、退款/忽略判定、余额链校验。
// 平台特有规则放在 adapters/<key>.ts，不要往这里堆。

import type { BalanceCheck, BalanceIssue, ParsedRow } from '../types'

export function normalize(v: any): string {
  if (v === null || v === undefined) return ''
  // 不能删 '*'：支付宝退款单号「原单号*退款后缀」靠它配对原订单
  let s = String(v).replace(/[\t\ufeff]/g, '').trim()
  return s.replace(/（/g, '(').replace(/）/g, ')')
}

export function mapDirection(raw: string): ParsedRow['direction'] {
  if (raw === '支出') return 'expense'
  if (raw === '收入') return 'income'
  if (raw === '不计收支' || raw === '/' || raw === '转账') return 'transfer'
  return 'expense'
}

/** 金额字段自带的退款后缀（京东「7499.00(已全额退款)」→ 0），以及状态里的退款扣减 */
export function parseAmount(raw: string, status = ''): number {
  const text = normalize(raw).replace(/[¥￥, ]/g, '')
  if (!text) return 0
  const m = text.match(/(-?\d+(?:\.\d+)?)(?:\s*\((已全额退款|已退款\s*\d+(?:\.\d+)?)\))?/)
  if (!m) {
    const n = parseFloat(text)
    return Number.isFinite(n) ? n : 0
  }
  let amt = parseFloat(m[1])
  if (m[2]) {
    amt = /已全额退款/.test(m[2]) ? 0 : amt - parseFloat(m[2].replace(/已退款\s*/, ''))
  }
  const refundM = status.match(/(?:已退款|退款)[^\d]*(\d+(?:\.\d+)?)/)
  if (refundM) {
    const rf = parseFloat(refundM[1])
    if (rf && rf <= amt) amt -= rf
  }
  return Math.abs(amt)
}

export function parseDatetime(raw: string): string {
  const text = normalize(raw)
  if (!text) return ''
  const m = text.match(/(\d{4}[-/]\d{1,2}[-/]\d{1,2}(?:[ T]\d{1,2}:\d{1,2}(?::\d{1,2})?)?)/)
  if (!m) return ''
  const dt = m[1].replace(/\//g, '-').replace('T', ' ')
  return /^\d{4}-\d{1,2}-\d{1,2}$/.test(dt) ? `${dt} 00:00:00` : dt
}

/** 零金额（含全额退款净额化后的 0）直接不入库；半分以内按零处理 */
export function isZeroAmount(amount: number | string): boolean {
  return Math.abs(Number(amount) || 0) < 0.005
}

export function shouldIgnore(status: string, direction: string, amount: number): boolean {
  if (isZeroAmount(amount)) return true
  if (direction === 'transfer' || direction === 'unknown') return true
  return /交易关闭|对方已退还|已全额退款|已关闭/.test(status)
}

/** 独立退款行：只认明确的退款成功状态，微信「已退款¥X」不进 refund 池 */
export function isRefundRow(status: string, _description = '', _rawCategory = '', amount = 0): boolean {
  if (amount <= 0) return false
  return /退款成功|退款退/.test(status)
}

/** 银行退款：工行摘要就是「退款」，没有平台那种「退款成功」状态 */
export function isBankRefund(status: string, amount = 0): boolean {
  if (amount <= 0) return false
  const s = String(status || '')
  return /退款/.test(s) && !/退款失败|退款未成功/.test(s)
}

export function toCents(value: string): number | null {
  const s = String(value).replace(/[,¥￥\s]/g, '')
  if (!/^[+-]?\d+(?:\.\d+)?$/.test(s)) return null
  return Math.round(Number(s) * 100)
}

/**
 * 宽松时间解析：兼容 2026-04-25T17:30:16 与 2026-4-25 17:30。
 * Date.parse 对非补零的 ISO 串返回 NaN，会让金额+时间窗配对整段失效。
 * 只用于同库内的时间差比较，统一按 UTC 消除时区影响。
 */
export function toEpoch(value: string): number {
  const m = String(value || '').trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/)
  if (!m) return NaN
  return Date.UTC(
    Number(m[1]), Number(m[2]) - 1, Number(m[3]),
    Number(m[4] ?? 0), Number(m[5] ?? 0), Number(m[6] ?? 0),
  )
}

/**
 * 银行余额链校验。方向由适配器声明：
 * - desc（农行）：本行余额 - 带符号金额 = 下一行余额
 * - asc（工行）：上一行余额 + 带符号金额 = 本行余额
 * 只报告，不修改数据。
 */
export function checkBalanceChain(
  rows: ParsedRow[],
  order: 'asc' | 'desc',
  balanceKey: string,
  amountKey: string,
): BalanceCheck {
  const issues: BalanceIssue[] = []
  let checked = 0
  let ok = 0
  const balanceAt = (row?: ParsedRow) => row ? toCents(String(row.raw_json[balanceKey] ?? '')) : null
  // asc 每行都与上一行余额比（含末行）；desc 只能比到倒数第二行
  const limit = order === 'asc' ? rows.length : rows.length - 1
  for (let i = 0; i < limit; i++) {
    const cur = rows[i]
    // asc: 上一行余额 + 本行金额 = 本行余额；desc: 本行余额 - 本行金额 = 下一行余额
    const base = balanceAt(order === 'asc' ? rows[i - 1] : cur)
    const actual = balanceAt(order === 'asc' ? cur : rows[i + 1])
    const amount = toCents(String(cur.raw_json[amountKey] ?? ''))
    if (base === null || actual === null || amount === null) continue
    checked++
    const expected = order === 'asc' ? base + amount : base - amount
    if (Math.abs(expected - actual) <= 1) ok++
    else issues.push({
      occurred_at: cur.occurred_at,
      balance: base / 100,
      amount: amount / 100,
      expected: expected / 100,
      actual: actual / 100,
    })
  }
  return { checked, ok, issues }
}
