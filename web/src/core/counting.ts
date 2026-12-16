// 计入收支的统一判定 —— direction 只表达资金流向，是否计入由处理状态决定。
//
// 旧实现把「已忽略 / 已抵消」写进 direction('ignore')，导致退款行原本「钱进来」
// 的信息丢失，流水页只能按「非 income 即支出」渲染，退款就落到了支出列。
// 现在处理状态一律存 raw_json 元数据，direction 保持账单原始资金流向；
// 本模块是「是否计入统计」的单一真相来源，报表与图表都从这里过滤。

import type { LedgerEntry } from './types'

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
  const d = entry.direction
  // 转账 / 原始不计收支 / 无效订单，本来就不计入
  if (d === 'ignore' || d === 'transfer') return false

  const raw = rawOf(entry)

  // 跨平台去重：银行侧重复扣款不计入；撤销去重后恢复计入
  const dedup = raw.__cross_dedup as { applied?: boolean; restored?: boolean } | undefined
  if (dedup?.applied && !dedup.restored) return false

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

/** 支出侧行：有效支出 + 独立退款（负向冲减）；不含已抵消 / 已去重 / 无效行 */
export function expenseSideRows(rows: LedgerEntry[]): LedgerEntry[] {
  return rows.filter(r => isCounted(r) && (r.direction === 'expense' || r.direction === 'refund'))
}

/** 收入侧行：仅有效 income */
export function incomeSideRows(rows: LedgerEntry[]): LedgerEntry[] {
  return rows.filter(r => isCounted(r) && r.direction === 'income')
}
