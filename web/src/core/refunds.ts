// 退款对账 —— 从「退款成功」行出发，找到它实际对应的原订单
//
// 规则（用户定案）：
//   1. 只有交易状态「退款成功」且金额 > 0 的行才是真实退款；「交易分类=退款」但状态
//      「交易成功」的理财买入退款不算，「说明以退款-开头」只是展示格式也不算
//   2. 「交易关闭」不是有效订单 —— 它对应的退款两边都忽略，绝不净额化、绝不转成支出
//   3. 每笔退款靠 交易订单号主单号 / 商家订单号 找到实际原单，不做商品说明模糊配对
//   4. 原单是有效支出（交易成功/支付成功/代付成功）→ 净额化；原单无效（交易关闭/
//      不计收支的购物金充值）→ 退款也忽略；找不到原单 → 保留独立退款行，报表扣减
//
// 幂等：靠 raw_json.__refund_applied，重复执行不二次扣减。

import { getDB, type FlowDB } from './storage'
import { logChange } from './audit'
import { isBankSource } from './parsers/registry'
import { isBankRefund, normalize, toEpoch } from './parsers/shared/rules'
import type { LedgerEntry } from './types'

/** 银行退款回看窗口：24 小时绝对时间（可跨自然日），窗口过大会误配同金额交易 */
export const BANK_REFUND_WINDOW_SECONDS = 24 * 3600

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
  matchedBy?: 'order' | 'merchant' | 'window'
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

/** 写回退款元数据到 raw_json */
function setRefundMeta(db: FlowDB, entry: LedgerEntry, meta: RawRefundMeta): void {
  let raw: Record<string, unknown> = {}
  try {
    const p = JSON.parse(entry.raw_json || '{}')
    if (p && typeof p === 'object' && !Array.isArray(p)) raw = p
  } catch { /* 坏数据用空对象 */ }
  raw.__refund_applied = meta
  db.run('UPDATE ledger_entries SET raw_json = ? WHERE id = ?', [JSON.stringify(raw), entry.id])
}

/** 原单是否真实有效的支出（可被退款冲减） */
function isValidExpense(entry: LedgerEntry, raw: Record<string, unknown>): boolean {
  const dir = String(raw['收/支'] ?? '')
  const status = String(raw['交易状态'] ?? entry.status ?? '')
  return dir === '支出' && /^(交易成功|支付成功|代付成功)$/.test(status) && Number(entry.amount) > 0
}

interface TargetHit { entry: LedgerEntry; how: 'order' | 'merchant' | 'window' }

/**
 * 找退款实际对应的原订单，只用订单号，不用商品说明猜。
 * 候选里优先有效支出；同号下交易关闭/不计收支的无效订单另作一类。
 */
function findTarget(
  refund: LedgerEntry,
  candidates: LedgerEntry[],
  rawOf: (e: LedgerEntry) => Record<string, unknown>,
): { valid: TargetHit | null; invalid: TargetHit | null } {
  const rraw = rawOf(refund)
  const rOrder = mainOrder(refund.order_id || String(rraw['交易订单号'] || ''))
  const rMerchant = mainMerchant(String(rraw['商家订单号'] || ''))

  let valid: TargetHit | null = null
  let invalid: TargetHit | null = null

  for (const e of candidates) {
    const er = rawOf(e)
    const orderHit = !!rOrder && mainOrder(e.order_id || String(er['交易订单号'] || '')) === rOrder
    const merchantHit = !!rMerchant && mainMerchant(String(er['商家订单号'] || '')) === rMerchant
    if (!orderHit && !merchantHit) continue

    const hit: TargetHit = { entry: e, how: orderHit ? 'order' : 'merchant' }
    if (isValidExpense(e, er)) {
      if (!valid || (valid.how !== 'order' && hit.how === 'order')) valid = hit
    } else if (!invalid) {
      invalid = hit
    }
  }
  return { valid, invalid }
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

/** 生成追加到原支出的备注，说明金额已被退款修改 */
function buildNote(original: number, refunded: number, after: number, refundTime: string): string {
  const d = (refundTime || '').slice(0, 16).replace('T', ' ')
  const when = d ? `（最近 ${d}）` : ''
  return `【原 ¥${original.toFixed(2)}，累计已退 ¥${refunded.toFixed(2)}${when}，净额 ¥${after.toFixed(2)}】`
}

/**
 * 对全部流水做退款对账（幂等）。
 * 已净额化的支出金额会被就地修改，原值保存在其 raw_json.__refund_applied 里。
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
    return /退款成功/.test(status) || (isBankSource(e.source) && isBankRefund(status, amt))
  }

  const refunds = all.filter(e => isRefundLike(e, rawOf(e)))

  // 原单候选：非退款行、金额 > 0、未被跨平台去重（含被 shouldIgnore 判成 ignore 的交易关闭行）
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
        reason: '京东金额已净额化，忽略独立退款行',
      })
      db.run('UPDATE ledger_entries SET direction = ?, category = ?, subcategory = ? WHERE id = ?',
        ['ignore', 'ignore', '', r.id])
      logChange(db, {
        action: 'refund_ignore', entry: r,
        before: { direction: r.direction, amount: Number(r.amount) },
        after: { direction: 'ignore', amount: Number(r.amount) },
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

    let { valid, invalid } = findTarget(r, candidates, rawOf)
    // 银行流水没有可用订单号：按金额 + 对方 + 账户 + 退款前时间窗兜底
    if (!valid && !invalid) {
      const windowHit = findBankWindowTarget(r, candidates, rawOf)
      if (windowHit) valid = windowHit
    }

    // 原单是有效支出 → 净额化
    if (valid) {
      const target = valid.entry
      const tMeta = refundMeta(target)
      const original = Number(tMeta.originalAmount ?? target.amount) || 0
      const refunded = Math.round(((Number(tMeta.totalRefunded) || 0) + amt) * 100) / 100
      const after = Math.round(Math.max(0, original - refunded) * 100) / 100
      const note = buildNote(original, refunded, after, r.occurred_at)
      const targetRaw = rawOf(target)
      targetRaw.__refund_applied = {
        applied: true, originalAmount: original, refundAmount: amt,
        totalRefunded: refunded, refundId: r.id, note, matchedBy: valid.how,
      }
      // refundMeta() 读 entry.raw_json，必须同步内存字段，否则同一原单的后续退款
      // 读不到 originalAmount/totalRefunded，会把净额误当原始金额二次扣减
      target.raw_json = JSON.stringify(targetRaw)
      db.run('UPDATE ledger_entries SET amount = ?, direction = ?, description = ?, raw_json = ? WHERE id = ?',
        [after, 'expense', `${target.description || ''} ${note}`.trim(), JSON.stringify(targetRaw), target.id])

      setRefundMeta(db, r, {
        applied: true, action: 'net', targetId: target.id, originalAmount: original,
        refundAmount: amt, note, matchedBy: valid.how,
      })
      db.run('UPDATE ledger_entries SET direction = ?, category = ?, subcategory = ? WHERE id = ?',
        ['ignore', 'ignore', '', r.id])

      // 台账：原单金额被净额化、退款行转忽略，两侧都留痕
      logChange(db, {
        action: 'refund_net', entry: target,
        before: { direction: target.direction, amount: original, category: target.category, subcategory: target.subcategory },
        after: { direction: 'expense', amount: after, category: target.category, subcategory: target.subcategory },
        reason: '退款冲减原支出',
        detail: JSON.stringify({ role: 'original', refundId: r.id, note }),
      })
      logChange(db, {
        action: 'refund_net', entry: r,
        before: { direction: r.direction, amount: Number(r.amount) },
        after: { direction: 'ignore', amount: Number(r.amount) },
        reason: '退款已配对并冲减原支出，本行不再计入收支',
        detail: JSON.stringify({ role: 'refund-row', targetId: target.id, amountBefore: original, amountAfter: after }),
      })

      // 内存同步，供同一原单的后续退款继续累计
      target.amount = after
      target.description = `${target.description || ''} ${note}`.trim()
      rawCache.delete(r.id)

      result.paired++
      result.totalDeducted += Math.max(0, Math.min(amt, original - (refunded - amt)))
      result.details.push({
        refundId: r.id, refundTime: r.occurred_at, refundAmount: amt,
        description: r.description, matched: true, action: 'net', targetId: target.id,
        targetBefore: original, targetAfter: after, note,
      })
      continue
    }

    // 找到原单但原单无效（交易关闭 / 不计收支购物金）→ 两边都忽略
    if (invalid) {
      setRefundMeta(db, r, {
        applied: true, action: 'ignore', targetId: invalid.entry.id,
        refundAmount: amt, reason: `原订单无效（${String(rawOf(invalid.entry)['交易状态'] || '非有效支出')}），两边忽略`,
      })
      db.run('UPDATE ledger_entries SET direction = ?, category = ?, subcategory = ? WHERE id = ?',
        ['ignore', 'ignore', '', r.id])
      logChange(db, {
        action: 'refund_ignore', entry: r,
        before: { direction: r.direction, amount: Number(r.amount) },
        after: { direction: 'ignore', amount: Number(r.amount) },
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

  if (result.paired || result.ignored || result.unmatched) await db.save()
  return result
}

/** 样式/展示辅助：某笔支出是否已被退款净额化 */
export function refundNoteOf(entry: LedgerEntry): string | null {
  const m = refundMeta(entry)
  return m.applied && m.note ? m.note : null
}
