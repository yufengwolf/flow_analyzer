// 计入收支的统一判定 —— 全应用唯一口径。
//
// direction 只有三值：income（钱进来）/ expense（钱出去）/ neutral（账单原始不计收支）。
// 是否计入、退款角色、去重、内部转账都是正交状态，全部存 raw_json 元数据：
//   __refund_role    本行是退款（方向 income，报表按负支出冲减，绝不虚增收入）
//   __refund_applied 退款对账结果（offset / targetId / action）
//   __refund_snapshot 平台快照「已全额退款」
//   __cross_dedup    跨平台重复
//   __internal_transfer 家人内部往来
//   __settlement     消费信贷还款（对应消费已在平台计入，本行是清偿）
//   __not_counted    解析层判定的状态无效 / 原始不计收支
// isCounted() 是报表 / 图表 / 洞察共同过滤的单一真相来源。

import type { LedgerEntry } from './types'
import { isRefundRole } from './parsers/shared/rules'
import { isSettlementRole } from './parsers/shared/settlement'

interface RefundMeta {
  applied?: boolean
  action?: 'net' | 'ignore' | 'standalone'
  targetId?: number
  refundId?: number
  offset?: boolean
}

function rawOf(entry: LedgerEntry): Record<string, unknown> {
  try {
    const raw = JSON.parse(entry.raw_json || '{}')
    return raw && typeof raw === 'object' && !Array.isArray(raw) ? raw : {}
  } catch {
    return {}
  }
}

/** 该流水是否计入收支统计（报表 / 图表 / 洞察统一口径） */
export function isCounted(entry: LedgerEntry): boolean {
  // 账单原始不计收支（转账 / 不计收支 / 无效金额）本来就不计入
  if (entry.direction === 'neutral') return false

  const raw = rawOf(entry)
  // 解析层标记的状态无效 / 原始不计收支
  if (raw.__not_counted) return false

  // 跨平台去重：银行侧重复扣款不计入；撤销去重后恢复计入
  const dedup = raw.__cross_dedup as { applied?: boolean; restored?: boolean } | undefined
  if (dedup?.applied && !dedup.restored) return false

  // 家人内部往来：不计入；撤销后恢复
  const internal = raw.__internal_transfer as { applied?: boolean; restored?: boolean } | undefined
  if (internal?.applied && !internal.restored) return false

  // 消费信贷清偿（信用卡/花呗/白条/月付还款）：对应消费已在平台计过，本行不计入；撤销后恢复
  if (isSettlementRole(raw)) return false

  // 平台快照「已全额退款」：原金额保留仅供追溯，不计收支
  const snapshot = raw.__refund_snapshot as { kind?: string } | undefined
  if (snapshot?.kind === 'full') return false

  const refund = raw.__refund_applied as RefundMeta | undefined
  if (refund?.applied) {
    if (refund.offset) return false                        // 全额抵消：原单与退款都不计
    if (refund.action === 'ignore') return false           // 京东独立退款 / 无效原单退款
    if (typeof refund.targetId === 'number') return false  // 已配对的退款行
    // 其余是净额化后的原支出（带 refundId）：金额已是净额，正常计入
  }
  return true
}

/** 该行是否为退款行（方向是钱进来，但报表侧按负支出冲减，绝不是收入） */
export function isRefundEntry(entry: LedgerEntry): boolean {
  return isRefundRole(rawOf(entry))
}

/** 报表金额：退款行取负冲减，其余按原值 */
export function signedAmount(entry: LedgerEntry): number {
  const amt = Number(entry.amount) || 0
  return isRefundEntry(entry) ? -Math.abs(amt) : amt
}

/** 支出侧行：有效支出 + 独立退款（负向冲减）；不含已抵消 / 已去重 / 无效行 */
export function expenseSideRows(rows: LedgerEntry[]): LedgerEntry[] {
  return rows.filter(r => isCounted(r) && (r.direction === 'expense' || isRefundEntry(r)))
}

/** 收入侧行：仅有效 income，且排除退款角色行（避免收入虚高） */
export function incomeSideRows(rows: LedgerEntry[]): LedgerEntry[] {
  return rows.filter(r => isCounted(r) && r.direction === 'income' && !isRefundEntry(r))
}
