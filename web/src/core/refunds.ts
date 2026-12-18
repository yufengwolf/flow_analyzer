// 退款对账 —— 从「退款成功」行出发，找到它实际对应的原订单
//
// 规则（用户定案）：
//   1. 只有交易状态「退款成功」且金额 > 0 的行才是真实退款；「交易分类=退款」但状态
//      「交易成功」的理财买入退款不算，「说明以退款-开头」只是展示格式也不算
//   2. 「交易关闭」分两类：原单 收/支=支出 且同订单号退款凑齐原金额 → 支付宝全额退款
//      把原单改成交易关闭，按全额抵消处理（一正一负、都不计收支）；无退款或
//      收/支≠支出（购物金充值等）才是真无效订单，两边都忽略，绝不转成支出
//   3. 每笔退款靠 交易订单号主单号 / 商家订单号 找到实际原单，不做商品说明模糊配对
//   4. 原单是有效支出（交易成功/支付成功/代付成功）→ 部分退款净额化原单；全额退款则
//      原单与退款行都保留原始一正一负金额，靠 raw_json 标记「不计收支」直接抵消；
//      原单无效（交易关闭且无全额退款/不计收支的购物金充值）→ 退款也标记忽略；
//      找不到原单 → 独立退款行扣减
//
// direction 只表达资金流向（支出 / 退款入账），任何处理动作都不改写它；
// 是否计入收支统一由 counting.ts 读 raw_json 元数据判定。
// 幂等：靠 raw_json.__refund_applied，重复执行不二次扣减。

import { getDB, type FlowDB } from './storage'
import { logChange } from './audit'
import { isBankSource } from './parsers/registry'
import { isBankRefund, normalize, toEpoch } from './parsers/shared/rules'
import type { LedgerEntry } from './types'

/** 银行退款回看窗口：24 小时绝对时间（可跨自然日），窗口过大会误配同金额交易 */
export const BANK_REFUND_WINDOW_SECONDS = 24 * 3600

/**
 * 抖音退款窗口：
 * - 平台侧退款多为月付订单原路退回，账单里没有可对应的订单号，只能按同对方 + 同金额 + 时间窗配对；
 *   24 小时足够覆盖当日订单，且比 7 天更能避免同额误配。
 * - 银行侧抖音退款存在「隔日分两笔退齐原单」的真实样本（455.18 → 215.57 + 239.61），
 *   因此放宽到 7 天；仍被 同对方 + 同账户 + 金额不超过原单 + 累计不超额 四道约束锁死。
 */
export const DOUYIN_PLATFORM_REFUND_WINDOW_SECONDS = 24 * 3600
export const DOUYIN_BANK_REFUND_WINDOW_SECONDS = 7 * 24 * 3600

interface RawRefundMeta {
  applied?: boolean            // 已处理，跳过
  action?: 'net' | 'ignore' | 'standalone'
  targetId?: number            // 被净额化的支出 id
  originalAmount?: number      // 原支出原始金额
  refundAmount?: number        // 本笔退款金额
  totalRefunded?: number       // 累计已退（同一原单多笔退款）
  note?: string                // 追加在原支出上的备注
  reason?: string              // 忽略/独立的原因
  refundId?: number            // 被净额化原单对应的退款 id
  matchedBy?: 'order' | 'merchant' | 'window' | 'douyin-window'
  offset?: boolean            // 全额退款：原单与退款行一正一负均忽略，直接抵消
  closedOrder?: boolean       // 支付宝「交易关闭」原单：因全额退款而关闭，非无效订单
}

export interface RefundPairResult {
  scanned: number              // 扫描到的「退款成功且金额>0」行数
  paired: number               // 净额化的有效支出笔数
  ignored: number              // 原单无效、两边都忽略的退款笔数
  unmatched: number            // 找不到原单、保留为独立退款行的笔数
  alreadyApplied: number       // 之前已处理、本次跳过的笔数
  retried: number              // 本次从 standalone 重新尝试配对的笔数
  totalDeducted: number        // 本次从支出扣减的总额
  details: RefundDetail[]
}

export interface RefundDetail {
  refundId: number
  refundTime: string
  refundAmount: number
  description: string
  matched: boolean
  action?: 'net' | 'ignore' | 'standalone'
  targetId?: number
  targetBefore?: number
  targetAfter?: number
  note?: string
  reason?: string
}

/** 去空白/制表符，再按 _ 或 * 取主单号（支付宝退款单 = 原单号_退款后缀） */
function mainOrder(raw: string): string {
  return (raw || '').replace(/[\t\s]/g, '').split(/[_*]/)[0].trim()
}

/** 商家订单号：去 T200P/T10000P 前缀、空白，再取主单号 */
function mainMerchant(raw: string): string {
  return (raw || '').replace(/T(?:10000)?P/gi, '').replace(/[\t\s]/g, '').split(/[_*]/)[0].trim()
}

/** 从 raw_json 取退款元数据 */
function refundMeta(entry: LedgerEntry): RawRefundMeta {
  try {
    const raw = JSON.parse(entry.raw_json || '{}')
    const m = raw?.__refund_applied
    return m && typeof m === 'object' ? m : {}
  } catch { return {} }
}

/** 写回退款元数据到 raw_json；退款行统一打 __refund_role 标记 */
function setRefundMeta(db: FlowDB, entry: LedgerEntry, meta: RawRefundMeta): void {
  let raw: Record<string, unknown> = {}
  try {
    const p = JSON.parse(entry.raw_json || '{}')
    if (p && typeof p === 'object' && !Array.isArray(p)) raw = p
  } catch { /* 坏数据用空对象 */ }
  raw.__refund_applied = meta
  raw.__refund_role = 'refund'
  db.run('UPDATE ledger_entries SET raw_json = ? WHERE id = ?', [JSON.stringify(raw), entry.id])
  entry.raw_json = JSON.stringify(raw)
}

/** 原单是否真实有效的支出（可被退款冲减） */
function isValidExpense(entry: LedgerEntry, raw: Record<string, unknown>): boolean {
  if (!(Number(entry.amount) > 0)) return false
  // 抖音 PDF 的「收/支/其他」就是方向，状态列没有「交易成功」这种写法。
  if (entry.source === 'douyin') {
    return String(raw['收/支/其他'] ?? '') === '支出' && !raw.__not_counted
  }
  const dir = String(raw['收/支'] ?? '')
  const status = String(raw['交易状态'] ?? entry.status ?? '')
  return dir === '支出' && /^(交易成功|支付成功|代付成功)$/.test(status)
}

interface TargetHit { entry: LedgerEntry; how: 'order' | 'merchant' | 'window' | 'douyin-window' }

/** 同订单号退款是否已凑齐「交易关闭」原单：支付宝全额退款会把原单状态改成交易关闭 */
type ClosedFullCheck = (e: LedgerEntry, raw: Record<string, unknown>) => boolean

/**
 * 找退款实际对应的原订单，只用订单号，不用商品说明猜。
 * 候选里优先有效支出；同号下「交易关闭且退款凑齐」按全额抵消处理，
 * 其余交易关闭/不计收支的无效订单另作一类。
 */
function findTarget(
  refund: LedgerEntry,
  candidates: LedgerEntry[],
  rawOf: (e: LedgerEntry) => Record<string, unknown>,
  isClosedFull?: ClosedFullCheck,
): { valid: TargetHit | null; closed: TargetHit | null; invalid: TargetHit | null } {
  const rraw = rawOf(refund)
  const rOrder = mainOrder(refund.order_id || String(rraw['交易订单号'] || ''))
  const rMerchant = mainMerchant(String(rraw['商家订单号'] || ''))

  let valid: TargetHit | null = null
  let closed: TargetHit | null = null
  let invalid: TargetHit | null = null

  for (const e of candidates) {
    const er = rawOf(e)
    const orderHit = !!rOrder && mainOrder(e.order_id || String(er['交易订单号'] || '')) === rOrder
    const merchantHit = !!rMerchant && mainMerchant(String(er['商家订单号'] || '')) === rMerchant
    if (!orderHit && !merchantHit) continue

    const hit: TargetHit = { entry: e, how: orderHit ? 'order' : 'merchant' }
    if (isValidExpense(e, er)) {
      if (!valid || (valid.how !== 'order' && hit.how === 'order')) valid = hit
    } else if (isClosedFull?.(e, er)) {
      if (!closed || (closed.how !== 'order' && hit.how === 'order')) closed = hit
    } else if (!invalid) {
      invalid = hit
    }
  }
  return { valid, closed, invalid }
}

/**
 * 银行退款兜底：银行没有订单号，按同金额（分）+ 同对方 + 同账户 + 退款前 24 小时内找原支出。
 * 窗口按绝对时间计算，允许跨自然日；只在银行退款、且订单号没命中时使用；同金额同对方的具体原单只取最近一笔，避免误伤。
 */
function findBankWindowTarget(
  refund: LedgerEntry,
  candidates: LedgerEntry[],
  rawOf: (e: LedgerEntry) => Record<string, unknown>,
): TargetHit | null {
  if (!isBankSource(refund.source)) return null
  const cents = Math.round(Number(refund.amount) * 100)
  const refundTime = toEpoch(refund.occurred_at)
  if (!Number.isFinite(refundTime)) return null
  const refundRaw = rawOf(refund)
  const cp = normalize(refund.counterparty || String(refundRaw['对方户名'] ?? refundRaw['对手信息'] ?? ''))
  const scope = String(refundRaw.__account_scope ?? refundRaw['卡号'] ?? refundRaw['账户'] ?? '')
  let best: TargetHit | null = null
  let bestDiff = Infinity
  for (const e of candidates) {
    if (e.id === refund.id || !isBankSource(e.source)) continue
    if (e.direction !== 'expense' || !(Number(e.amount) > 0)) continue
    if (Math.round(Number(e.amount) * 100) !== cents) continue
    // 已被别的退款净额化（amount 已扣减、meta 带 refundId）的原单不再重复配对
    const used = rawOf(e).__refund_applied as RawRefundMeta | undefined
    if (used?.applied && typeof used.refundId === 'number') continue
    const t = toEpoch(e.occurred_at)
    const diff = (refundTime - t) / 1000
    if (!Number.isFinite(diff) || diff < 0 || diff > BANK_REFUND_WINDOW_SECONDS) continue
    const er = rawOf(e)
    const ecp = normalize(e.counterparty || String(er['对方户名'] ?? er['对手信息'] ?? ''))
    if (cp && ecp && cp !== ecp) continue
    const escope = String(er.__account_scope ?? er['卡号'] ?? er['账户'] ?? '')
    if (scope && escope && scope !== escope) continue
    if (diff < bestDiff) { best = { entry: e, how: 'window' }; bestDiff = diff }
  }
  return best
}

/** 抖音平台退款行：退款角色标记 / 商品说明 / 收付款方式任一命中即可 */
function isDouyinRefundRow(entry: LedgerEntry, raw: Record<string, unknown>): boolean {
  if (entry.source !== 'douyin') return false
  return raw.__refund_role === 'refund'
    || /退款/.test(String(raw['商品说明'] ?? ''))
    || /退款/.test(String(raw['收/付款方式'] ?? entry.payment_method ?? ''))
}

/** 银行侧抖音退款：摘要或对方含抖音，且是真实退款入账 */
function isDouyinBankRefundRow(entry: LedgerEntry, raw: Record<string, unknown>): boolean {
  if (!isBankSource(entry.source)) return false
  const status = String(raw['摘要'] ?? raw['交易摘要'] ?? entry.description ?? '')
  if (!isBankRefund(status, Number(entry.amount))) return false
  const text = [raw['对方户名'], raw['对手信息'], raw['交易附言'], entry.counterparty]
    .map(v => String(v ?? '')).join(' ')
  return /抖音/.test(text)
}

/**
 * 抖音平台退款兜底：账单里的退款单号与原单号不是同一个号，按
 * 同来源 + 同对方 + 同金额（不超过原单）+ 退款前 24 小时最近一笔支出配对。
 */
function findDouyinWindowTarget(
  refund: LedgerEntry,
  candidates: LedgerEntry[],
  rawOf: (e: LedgerEntry) => Record<string, unknown>,
): TargetHit | null {
  if (refund.source !== 'douyin') return null
  const cents = Math.round(Number(refund.amount) * 100)
  if (!(cents > 0)) return null
  const refundTime = toEpoch(refund.occurred_at)
  if (!Number.isFinite(refundTime)) return null
  const rraw = rawOf(refund)
  const cp = normalize(refund.counterparty || String(rraw['交易对方'] ?? ''))

  let best: TargetHit | null = null
  let bestDiff = Infinity
  for (const e of candidates) {
    if (e.id === refund.id || e.source !== 'douyin') continue
    if (e.direction !== 'expense' || !(Number(e.amount) > 0)) continue
    const er = rawOf(e)
    if (String(er['收/支/其他'] ?? '') !== '支出') continue
    if (Math.round(Number(e.amount) * 100) < cents) continue
    const used = er.__refund_applied as RawRefundMeta | undefined
    if (used?.offset && typeof used.refundId === 'number') continue
    const ecp = normalize(e.counterparty || String(er['交易对方'] ?? ''))
    if (cp && ecp && cp !== ecp) continue
    const t = toEpoch(e.occurred_at)
    const diff = (refundTime - t) / 1000
    if (!Number.isFinite(diff) || diff < 0 || diff > DOUYIN_PLATFORM_REFUND_WINDOW_SECONDS) continue
    if (diff < bestDiff) { best = { entry: e, how: 'douyin-window' }; bestDiff = diff }
  }
  return best
}

/**
 * 银行侧抖音退款配对：同对方 + 同账户 + 退款金额不超过原单 + 退款前 7 天。
 * 与 findBankWindowTarget 的区别：允许多笔部分退款逐笔退齐同一原单（真实样本隔日两笔）。
 */
function findDouyinBankWindowTarget(
  refund: LedgerEntry,
  candidates: LedgerEntry[],
  rawOf: (e: LedgerEntry) => Record<string, unknown>,
): TargetHit | null {
  if (!isBankSource(refund.source)) return null
  const cents = Math.round(Number(refund.amount) * 100)
  if (!(cents > 0)) return null
  const refundTime = toEpoch(refund.occurred_at)
  if (!Number.isFinite(refundTime)) return null
  const rraw = rawOf(refund)
  const cp = normalize(refund.counterparty || String(rraw['对方户名'] ?? rraw['对手信息'] ?? ''))
  const scope = String(rraw.__account_scope ?? rraw['卡号'] ?? rraw['账户'] ?? '')

  let best: TargetHit | null = null
  let bestDiff = Infinity
  for (const e of candidates) {
    if (e.id === refund.id || !isBankSource(e.source)) continue
    if (e.direction !== 'expense' || !(Number(e.amount) > 0)) continue
    const er = rawOf(e)
    const used = er.__refund_applied as RawRefundMeta | undefined
    // 原单可能已被前一笔部分退款改成净额；累计判断必须用原始金额
    const original = Math.round(Number(used?.originalAmount ?? e.amount) * 100)
    if (original < cents) continue
    if (used?.offset && typeof used.refundId === 'number') continue
    const refunded = Math.round(Number(used?.totalRefunded ?? 0) * 100)
    if (refunded + cents > original) continue
    const t = toEpoch(e.occurred_at)
    const diff = (refundTime - t) / 1000
    if (!Number.isFinite(diff) || diff < 0 || diff > DOUYIN_BANK_REFUND_WINDOW_SECONDS) continue
    const ecp = normalize(e.counterparty || String(er['对方户名'] ?? er['对手信息'] ?? ''))
    if (cp && ecp && cp !== ecp) continue
    const escope = String(er.__account_scope ?? er['卡号'] ?? er['账户'] ?? '')
    if (scope && escope && scope !== escope) continue
    if (diff < bestDiff) { best = { entry: e, how: 'douyin-window' }; bestDiff = diff }
  }
  return best
}

/** 生成追加到原支出的备注：部分退款写净额，全额退款写正负抵消 */
function buildNote(original: number, refunded: number, after: number, refundTime: string, fullyOffset: boolean): string {
  const d = (refundTime || '').slice(0, 16).replace('T', ' ')
  const when = d ? `（最近 ${d}）` : ''
  const o = original.toFixed(2)
  const r = refunded.toFixed(2)
  return fullyOffset
    ? `【原 ¥${o}，累计已退 ¥${r}${when}，已全额抵消，两笔均不计收支】`
    : `【原 ¥${o}，累计已退 ¥${r}${when}，净额 ¥${after.toFixed(2)}】`
}

/** 多次退款时先去掉上一次写入的备注，避免描述里堆多个【原 ¥…】 */
function withNote(description: string, note: string): string {
  return `${(description || '').replace(/\s*【原 ¥[^】]*】/g, '').trim()} ${note}`.trim()
}

/**
 * 对全部流水做退款对账（幂等）。
 * 部分退款会就地修改支出金额；全额退款保留原金额、两笔都转 ignore 直接抵消，
 * 原值与累计退款保存在各自 raw_json.__refund_applied 里。
 */
export async function reconcileRefunds(): Promise<RefundPairResult> {
  const db = await getDB()
  const all = db.exec('SELECT * FROM ledger_entries') as LedgerEntry[]
  const rawCache = new Map<number, Record<string, unknown>>()
  const rawOf = (e: LedgerEntry): Record<string, unknown> => {
    if (rawCache.has(e.id)) return rawCache.get(e.id)!
    let raw: Record<string, unknown> = {}
    try {
      const p = JSON.parse(e.raw_json || '{}')
      if (p && typeof p === 'object' && !Array.isArray(p)) raw = p
    } catch { /* 保留空 */ }
    rawCache.set(e.id, raw)
    return raw
  }

  // 全额抵消的两笔分类统一为 ignore（幂等）；方向是账单事实，对账不改写。
  let migrated = 0
  for (const e of all) {
    const meta = refundMeta(e)
    if (!meta.applied) continue
    const isOffsetOriginal = meta.offset === true && typeof meta.refundId === 'number'
    const isOffsetRefund = meta.offset === true && typeof meta.targetId === 'number'
    if ((isOffsetOriginal || isOffsetRefund) && e.category !== 'ignore') {
      db.run('UPDATE ledger_entries SET category = ?, subcategory = ? WHERE id = ?', ['ignore', '', e.id])
      e.category = 'ignore'
      e.subcategory = ''
      migrated++
    }
  }

  // 平台严格认「退款成功」；银行认摘要「退款」（老库方向可能是 income）
  // 已跨平台去重的行为平台重复流水，不再参与银行退款对账。
  const isDedupActive = (e: LedgerEntry): boolean => {
    const d = rawOf(e).__cross_dedup as { applied?: boolean; restored?: boolean } | undefined
    return !!d?.applied && !d.restored
  }
  const refundStatusOf = (e: LedgerEntry, raw: Record<string, unknown>) => {
    const status = String(raw['交易状态'] ?? e.status ?? '')
    const summary = String(raw['摘要'] ?? raw['交易摘要'] ?? '')
    return status || summary
  }
  const isRefundLike = (e: LedgerEntry, raw: Record<string, unknown>) => {
    const amt = Number(e.amount)
    if (!(amt > 0) || isDedupActive(e)) return false
    const status = refundStatusOf(e, raw)
    return /退款成功/.test(status)
      || (isBankSource(e.source) && isBankRefund(status, amt))
      || isDouyinRefundRow(e, raw)
  }

  const refunds = all.filter(e => isRefundLike(e, rawOf(e)))

  // 主单号 → 该单所有「退款成功」的金额合计（含历史已处理的行，幂等）。
  // 支付宝全额退款把原单改成「交易关闭」，不能只看状态判无效；要看同单退款是否凑齐。
  const refundTotalByOrder = new Map<string, number>()
  const refundTotalByMerchant = new Map<string, number>()
  for (const r of refunds) {
    const rr = rawOf(r)
    const o = mainOrder(r.order_id || String(rr['交易订单号'] || ''))
    const m = mainMerchant(String(rr['商家订单号'] || ''))
    if (o) refundTotalByOrder.set(o, (refundTotalByOrder.get(o) || 0) + (Number(r.amount) || 0))
    if (m) refundTotalByMerchant.set(m, (refundTotalByMerchant.get(m) || 0) + (Number(r.amount) || 0))
  }
  const isClosedFull: ClosedFullCheck = (e, er) => {
    const status = String(er['交易状态'] ?? e.status ?? '')
    if (!/交易关闭|已关闭/.test(status)) return false
    // 只有原始「支出」才是真实支付；「不计收支」的购物金充值等仍按无效处理
    if (String(er['收/支'] ?? '') !== '支出') return false
    const original = Number(e.amount) || 0
    if (!(original > 0)) return false
    const o = mainOrder(e.order_id || String(er['交易订单号'] || ''))
    const m = mainMerchant(String(er['商家订单号'] || ''))
    const total = Math.max(refundTotalByOrder.get(o) || 0, refundTotalByMerchant.get(m) || 0)
    return Math.round(total * 100) >= Math.round(original * 100)
  }

  // 原单候选：非退款行、金额 > 0、未被跨平台去重（含状态无效的交易关闭行）
  const candidates = all.filter(e =>
    Number(e.amount) > 0 && !isDedupActive(e) && !isRefundLike(e, rawOf(e)))

  const result: RefundPairResult = {
    scanned: refunds.length, paired: 0, ignored: 0, unmatched: 0, alreadyApplied: 0,
    retried: 0, totalDeducted: 0, details: [],
  }

  for (const r of refunds) {
    const amt = Number(r.amount) || 0
    const meta = refundMeta(r)
    // standalone 且 applied=false 的退款是可重试状态：之前没找到原单，
    // 后来补导了原单就要重新配对；其余已定案状态直接跳过。
    const retryableStandalone = meta.action === 'standalone' && meta.applied === false
    if ((meta.applied || meta.action) && !retryableStandalone) {
      result.alreadyApplied++
      result.details.push({
        refundId: r.id, refundTime: r.occurred_at, refundAmount: amt,
        description: r.description, matched: meta.action === 'net' || meta.action === 'ignore',
        action: meta.action, targetId: meta.targetId, note: '已处理（跳过）',
      })
      continue
    }
    if (retryableStandalone) result.retried++

    // 京东退款：金额字段已自带净额化（「343.60(已退款166.18)」→净额，「已全额退款」→0），
    // 独立「退款成功」行只是流水记录，若再扣减会重复。按定案：快照行与独立退款都忽略。
    if (r.source === 'jd') {
      setRefundMeta(db, r, {
        applied: true, action: 'ignore', refundAmount: amt,
        note: '京东快照行已自带退款标记，独立退款行忽略（原单保留可查）',
        reason: '京东金额已净额化，忽略独立退款行',
      })
      db.run('UPDATE ledger_entries SET category = ?, subcategory = ? WHERE id = ?',
        ['ignore', '', r.id])
      logChange(db, {
        action: 'refund_ignore', entry: r,
        before: { direction: r.direction, amount: Number(r.amount) },
        after: { direction: r.direction, amount: Number(r.amount) },
        reason: '京东金额已净额化，忽略独立退款行',
        detail: JSON.stringify({ source: 'jd', role: 'refund-row' }),
      })
      rawCache.delete(r.id)
      result.ignored++
      result.details.push({
        refundId: r.id, refundTime: r.occurred_at, refundAmount: amt,
        description: r.description, matched: true, action: 'ignore',
        reason: '京东金额已净额化，独立退款行忽略',
      })
      continue
    }

    // 银行流水根本没有订单号（导出的是 00000 占位符），绝不能走订单号匹配，
    // 否则会命中任意一笔同为 00000 的无关交易。银行退款只按
    // 「同金额 + 同对方 + 同账户 + 退款前 24h 窗口」配对。
    // 平台退款（支付宝/微信/京东）才有真实订单号，走订单号/商家单号匹配。
    let valid: TargetHit | null = null
    let closed: TargetHit | null = null
    let invalid: TargetHit | null = null
    if (isBankSource(r.source)) {
      valid = isDouyinBankRefundRow(r, rawOf(r))
        ? findDouyinBankWindowTarget(r, candidates, rawOf)
        : findBankWindowTarget(r, candidates, rawOf)
    } else if (r.source === 'douyin') {
      // 抖音退款单号与原单号不同，先用订单号试，落空再走同对方 + 同金额 + 时间窗
      ;({ valid, closed, invalid } = findTarget(r, candidates, rawOf, isClosedFull))
      if (!valid && !closed && !invalid) valid = findDouyinWindowTarget(r, candidates, rawOf)
    } else {
      ;({ valid, closed, invalid } = findTarget(r, candidates, rawOf, isClosedFull))
    }

    // 原单有效支出 → 部分退款净额化 / 全额一正一负抵消；
    // 原单「交易关闭但同单已退齐」→ 按全额抵消，并把被账单状态吞掉的方向还原为 expense/refund
    if (valid || closed) {
      const hit = (valid ?? closed)!
      const closedFull = !valid && !!closed
      const target = hit.entry
      const tMeta = refundMeta(target)
      const original = Number(tMeta.originalAmount ?? target.amount) || 0
      const cumulative = Math.round(((Number(tMeta.totalRefunded) || 0) + amt) * 100) / 100
      const targetRaw = rawOf(target)
      // 交易关闭的订单：退款合计已覆盖原金额，用它写备注；多笔退款逐笔进来也不会累加成超额
      const orderTotal = Math.max(
        refundTotalByOrder.get(mainOrder(target.order_id || String(targetRaw['交易订单号'] || ''))) || 0,
        refundTotalByMerchant.get(mainMerchant(String(targetRaw['商家订单号'] || ''))) || 0,
      )
      const refunded = closedFull && orderTotal > 0
        ? Math.round(orderTotal * 100) / 100
        : cumulative
      const after = Math.round(Math.max(0, original - refunded) * 100) / 100
      const fullyOffset = closedFull || Math.round(refunded * 100) >= Math.round(original * 100)
      const targetAmount = fullyOffset ? original : after
      // direction 是账单事实：原支出保持/还原为 expense，退款行保持其原始 income/refund
      const origDirection = target.direction
      const origRefundDirection = r.direction
      const targetDirection = closedFull ? 'expense' : origDirection
      // 退款行方向是「钱进来」= income；退款角色靠 __refund_role 元数据表达，不塞进 direction
      const refundDirection: LedgerEntry['direction'] = 'income'
      const note = buildNote(original, refunded, after, r.occurred_at, fullyOffset)
      const targetDescription = withNote(target.description, note)
      targetRaw.__refund_applied = {
        applied: true, originalAmount: original, refundAmount: amt,
        totalRefunded: refunded, refundId: r.id, note, matchedBy: hit.how,
        offset: fullyOffset, closedOrder: closedFull || undefined,
      }
      // refundMeta() 读 entry.raw_json，必须同步内存字段，否则同一原单的后续退款
      // 读不到 originalAmount/totalRefunded，会把净额误当原始金额二次扣减
      target.raw_json = JSON.stringify(targetRaw)
      // 全额抵消：分类改 ignore，让流水里一眼看出「这笔已被抵消、不计收支」；部分退款保留原分类。
      const origCategory = target.category
      const origSubcategory = target.subcategory
      const targetCategory = fullyOffset ? 'ignore' : origCategory
      const targetSubcategory = fullyOffset ? '' : origSubcategory
      db.run('UPDATE ledger_entries SET amount = ?, direction = ?, description = ?, raw_json = ?, category = ?, subcategory = ? WHERE id = ?',
        [targetAmount, targetDirection, targetDescription, JSON.stringify(targetRaw), targetCategory, targetSubcategory, target.id])
      target.category = targetCategory
      target.subcategory = targetSubcategory
      target.direction = targetDirection

      // 抖音退款行本身写「退款」，没有卡尾号；把原单的银行卡锚点抄过来，
      // 让跨平台去重能把「抖音退款行」和「银行退款入账」也认作同一笔。
      if (r.source === 'douyin') {
        const rraw = rawOf(r)
        if (!rraw.__funding_source && targetRaw.__funding_source) {
          rraw.__funding_source = targetRaw.__funding_source
          db.run('UPDATE ledger_entries SET raw_json = ? WHERE id = ?', [JSON.stringify(rraw), r.id])
          r.raw_json = JSON.stringify(rraw)
        }
      }

      setRefundMeta(db, r, {
        applied: true, action: 'net', targetId: target.id, originalAmount: original,
        refundAmount: amt, note, matchedBy: hit.how, offset: fullyOffset,
        closedOrder: closedFull || undefined,
      })
      db.run('UPDATE ledger_entries SET direction = ?, category = ?, subcategory = ? WHERE id = ?',
        [refundDirection, 'ignore', '', r.id])
      r.direction = refundDirection
      r.category = 'ignore'
      r.subcategory = ''

      // 台账：原单与退款行都留痕；全额退款明确记为「正负抵消、两笔均不计收支」
      logChange(db, {
        action: 'refund_net', entry: target,
        before: { direction: origDirection, amount: original, category: origCategory, subcategory: origSubcategory },
        after: { direction: targetDirection, amount: targetAmount, category: targetCategory, subcategory: targetSubcategory },
        reason: fullyOffset ? '全额退款与原支出正负抵消，两笔均不计收支' : '退款冲减原支出',
        detail: JSON.stringify({ role: 'original', refundId: r.id, note, offset: fullyOffset, closedOrder: closedFull }),
      })
      logChange(db, {
        action: 'refund_net', entry: r,
        before: { direction: origRefundDirection, amount: Number(r.amount) },
        after: { direction: refundDirection, amount: Number(r.amount) },
        reason: fullyOffset ? '全额退款与原支出正负抵消，本行不计收支' : '退款已配对并冲减原支出，本行不计收支',
        detail: JSON.stringify({ role: 'refund-row', targetId: target.id, amountBefore: original,
          amountAfter: targetAmount, offset: fullyOffset, closedOrder: closedFull }),
      })

      // 内存同步，供同一原单的后续退款继续累计
      target.amount = targetAmount
      target.description = targetDescription
      rawCache.delete(r.id)

      result.paired++
      result.totalDeducted += Math.max(0, Math.min(amt, original - (refunded - amt)))
      result.details.push({
        refundId: r.id, refundTime: r.occurred_at, refundAmount: amt,
        description: r.description, matched: true, action: 'net', targetId: target.id,
        targetBefore: original, targetAfter: targetAmount, note,
      })
      continue
    }

    // 找到原单但原单无效（交易关闭 / 不计收支购物金）→ 两边都忽略
    if (invalid) {
      setRefundMeta(db, r, {
        applied: true, action: 'ignore', targetId: invalid.entry.id,
        refundAmount: amt, reason: `原订单无效（${String(rawOf(invalid.entry)['交易状态'] || '非有效支出')}），两边忽略`,
      })
      db.run('UPDATE ledger_entries SET category = ?, subcategory = ? WHERE id = ?',
        ['ignore', '', r.id])
      logChange(db, {
        action: 'refund_ignore', entry: r,
        before: { direction: r.direction, amount: Number(r.amount) },
        after: { direction: r.direction, amount: Number(r.amount) },
        reason: '原订单无效，两边忽略',
        detail: JSON.stringify({ role: 'refund-row', targetId: invalid.entry.id }),
      })
      logChange(db, {
        action: 'refund_ignore', entry: invalid.entry,
        before: { direction: invalid.entry.direction, amount: Number(invalid.entry.amount) },
        after: { direction: invalid.entry.direction, amount: Number(invalid.entry.amount) },
        reason: '原订单无效，两边忽略',
        detail: JSON.stringify({ role: 'invalid-order', refundId: r.id }),
      })
      rawCache.delete(r.id)

      result.ignored++
      result.details.push({
        refundId: r.id, refundTime: r.occurred_at, refundAmount: amt,
        description: r.description, matched: true, action: 'ignore',
        targetId: invalid.entry.id, reason: '原订单无效，两边忽略',
      })
      continue
    }

    // 找不到原单 → 保留独立退款行，报表按 Σexpense - Σrefund 扣减
    setRefundMeta(db, r, {
      applied: false, action: 'standalone', refundAmount: amt,
      reason: '本账单内未找到对应原订单，保留独立退款行',
    })
    logChange(db, {
      action: 'refund_standalone', entry: r,
      before: { direction: r.direction, amount: Number(r.amount) },
      after: { direction: r.direction, amount: Number(r.amount) },
      reason: '未找到原订单，保留独立退款行',
      detail: JSON.stringify({ role: 'refund-row', retryable: true }),
    })
    rawCache.delete(r.id)

    result.unmatched++
    result.details.push({
      refundId: r.id, refundTime: r.occurred_at, refundAmount: amt,
      description: r.description, matched: false, action: 'standalone',
      reason: '未找到对应原订单，保留为独立退款行',
    })
  }

  if (result.paired || result.ignored || result.unmatched || migrated) await db.save()
  return result
}

/** 样式/展示辅助：某笔支出是否已被退款净额化 */
export function refundNoteOf(entry: LedgerEntry): string | null {
  const m = refundMeta(entry)
  return m.applied && m.note ? m.note : null
}
