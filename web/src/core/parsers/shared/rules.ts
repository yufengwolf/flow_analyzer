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
  if (raw === '收入') return 'income'
  if (raw === '不计收支' || raw === '/' || raw === '转账') return 'neutral'
  return 'expense'
}

/** 退款行的资金流向始终是「钱进来」；退款角色由 raw_json.__refund_role 标记。 */
export const REFUND_ROLE = 'refund'
export function markRefundRole(raw: Record<string, unknown>): Record<string, unknown> {
  return { ...raw, __refund_role: REFUND_ROLE }
}
export function isRefundRole(raw: Record<string, unknown>): boolean {
  return raw.__refund_role === REFUND_ROLE
}

export interface RefundSnapshot {
  original: number               // 账单原金额（退款前）
  refunded: number               // 已退金额
  kind: 'full' | 'partial'
  note: string                   // 写入 raw_json，供流水页追溯
}

/**
 * 平台快照行自带的退款信息：京东「7499.00(已全额退款)」「343.60(已退款166.18)」、
 * 微信状态「已退款¥X」。只取一处，避免金额后缀与状态同时命中导致重复扣减。
 */
export function refundSnapshot(raw: string, status = ''): RefundSnapshot | null {
  const text = normalize(raw).replace(/[¥￥, ]/g, '')
  const m = text.match(/(-?\d+(?:\.\d+)?)(?:\s*\((已全额退款|已退款\s*\d+(?:\.\d+)?)\))?/)
  if (!m) return null
  const original = Math.abs(parseFloat(m[1]))
  if (!Number.isFinite(original) || original <= 0) return null

  let refunded = 0
  let kind: 'full' | 'partial' = 'partial'
  if (m[2]) {
    if (/已全额退款/.test(m[2])) {
      refunded = original
      kind = 'full'
    } else {
      refunded = parseFloat(m[2].replace(/已退款\s*/, ''))
    }
  } else {
    const sm = String(status || '').match(/(?:已退款|退款)[^\d]*(\d+(?:\.\d+)?)/)
    if (sm) {
      const rf = parseFloat(sm[1])
      if (rf > 0 && rf <= original) {
        refunded = rf
        kind = rf >= original - 0.005 ? 'full' : 'partial'
      }
    }
  }
  if (!(refunded > 0)) return null
  if (kind === 'full') refunded = original
  const net = Math.max(0, Math.round((original - refunded) * 100) / 100)
  const note = kind === 'full'
    ? `原 ¥${original.toFixed(2)}，已全额退款，保留原金额并忽略`
    : `原 ¥${original.toFixed(2)}，已退款 ¥${refunded.toFixed(2)}，净额 ¥${net.toFixed(2)}`
  return { original, refunded, kind, note }
}

/** 指纹沿用旧口径：全额快照仍按 0 算，避免老库重导指纹漂移 */
export function parseAmount(raw: string, status = ''): number {
  const snap = refundSnapshot(raw, status)
  if (snap) return snap.kind === 'full' ? 0 : Math.round(Math.abs(snap.original - snap.refunded) * 100) / 100
  const text = normalize(raw).replace(/[¥￥, ]/g, '')
  if (!text) return 0
  const n = parseFloat(text)
  return Number.isFinite(n) ? Math.abs(n) : 0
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

/** 是否因交易状态无效而不计入。方向类不计收支（neutral）由 direction 本身表达，不在这里重复。 */
export function shouldIgnore(status: string, amount: number): boolean {
  if (isZeroAmount(amount)) return true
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
