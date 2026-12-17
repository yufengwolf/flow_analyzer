// 资金动作性质识别：消费信贷还款 vs 房贷车贷。
//
// 棱角所在：钱从银行卡出去（direction=expense 是事实），但"还款"分两类——
//   consume-repay  信用卡 / 花呗 / 白条 / 月付等消费信贷的清偿。
//                  对应消费已在平台账单计过一次支出，银行这笔只是清偿，
//                  再计一次就是重复。→ 不计收支 + 不存疑。
//   keep           房贷 / 月供 / 车贷。大额，初始支出可能也走银行卡，
//                  主体是利息，没有平台账单承载，是真实支出 → 照常计入、照常存疑。
//
// 只写元数据 __settlement，不改 direction；和退款角色 / 状态忽略同一层、同一风格。
// 词库可配置（seeds/settlements.json + 本地 settlements.user.json），不写死产品名。
// 纯函数：只认传入的 config 与文本字段，便于单测与复用，不在这里 fetch。

import type { ParsedRow } from '../types'

export interface SettlementConfig {
  /** 消费信贷还款：命中即清偿（不计收支）。产品名 + 动作词，exclude 优先 */
  consumeRepay: string[]
  /** 保留项：命中即从 consumeRepay 豁免（房贷 / 车贷），照常计入 */
  keep: string[]
}

export const SETTLEMENT_ROLE = 'consume-repay'
export const SETTLEMENT_META_KEY = '__settlement'

export interface SettlementMeta {
  kind: typeof SETTLEMENT_ROLE
  /** 命中的词，供追溯 */
  word: string
  /** 命中的字段（摘要 / 对方 / 附言） */
  field: string
  /** 原始分类，撤销时恢复 */
  original: { category: string; subcategory: string }
  applied: boolean
  restored?: boolean
  at: string
}

export function markSettlement(meta: SettlementMeta): Record<string, unknown> {
  return { [SETTLEMENT_META_KEY]: meta }
}

export function isSettlementRole(raw: Record<string, unknown>): boolean {
  const meta = raw[SETTLEMENT_META_KEY] as SettlementMeta | undefined
  return !!meta && meta.kind === SETTLEMENT_ROLE && meta.applied === true && meta.restored !== true
}

/** 收集用于判定的文本：银行 PDF 的原始列 + 归一化后的对方/说明 */
export function settlementText(row: Pick<ParsedRow, 'counterparty' | 'description' | 'raw_json'>): { field: string; value: string }[] {
  const raw = (row.raw_json || {}) as Record<string, unknown>
  const s = (v: unknown) => (typeof v === 'string' ? v : '')
  return [
    { field: '摘要', value: s(raw['交易摘要']) || s(raw['摘要']) || s(row.description) },
    { field: '对方', value: s(raw['对手信息']) || s(row.counterparty) },
    { field: '附言', value: s(raw['交易附言']) || s(raw['备注']) },
  ].filter(x => !!x.value)
}

/**
 * 该行是否为消费信贷还款。纯判定：只看文本字段与词库，不看 source / direction。
 * 顺序：keep 优先于 consumeRepay —— "房贷还款"必须整行保留，不能被"还款"误伤。
 */
export function detectConsumeRepay(
  texts: { field: string; value: string }[],
  cfg: SettlementConfig,
): { word: string; field: string } | null {
  const keep = (cfg?.keep || []).filter(Boolean)
  const repay = (cfg?.consumeRepay || []).filter(Boolean)
  if (!keep.length || !repay.length) return null
  for (const { field, value } of texts) {
    if (keep.some(w => value.includes(w))) return null
  }
  for (const { field, value } of texts) {
    const hit = repay.find(w => value.includes(w))
    if (hit) return { word: hit, field }
  }
  return null
}

/** 默认词库：配置没加载成功时的兜底，只放最稳的动作词，宁可少认不可误伤 */
export const DEFAULT_SETTLEMENT_CONFIG: SettlementConfig = {
  consumeRepay: ['还款', '代还', '偿还', '归还', '结清'],
  keep: ['房贷', '房屋贷款', '月供', '车贷', '汽车贷款', '购车贷款', '按揭'],
}

function now(): string {
  const d = new Date()
  const p = (n: number) => String(n).padStart(2, '0')
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`
}

/**
 * 阶段一对单行施加清偿标记（只动 raw_json + category，不改 direction）。
 * 前置守卫保证：人工标记 / 已撤销 / 其它已解释的不计收支（去重、内部转账、状态忽略、退款）优先，
 * 不被清偿规则覆盖。已生效且命中词相同的行幂等保留原 at。
 * 返回 meta 表示本次新标记，null 表示未处理。
 */
export function applySettlement(
  row: ParsedRow,
  cfg: SettlementConfig,
): SettlementMeta | null {
  const raw = (row.raw_json || {}) as Record<string, unknown>
  if (raw.__manual_mark) return null
  const prev = raw[SETTLEMENT_META_KEY] as SettlementMeta | undefined
  if (prev?.restored) return null
  if (prev?.applied) {
    // 已生效：重算时不刷新 at / 命中词，但要重新压住分类（重算会用空 category 重建行）
    row.category = 'ignore'
    row.subcategory = ''
    return null
  }
  // 其它机制已给出解释的，不重复标记
  const dedup = raw.__cross_dedup as { applied?: boolean; restored?: boolean } | undefined
  if (dedup?.applied && !dedup.restored) return null
  const internal = raw.__internal_transfer as { applied?: boolean; restored?: boolean } | undefined
  if (internal?.applied && !internal.restored) return null
  if (raw.__not_counted || raw.__refund_snapshot || raw.__refund_role) return null
  if (row.direction !== 'expense' || row.category === 'ignore') return null

  const hit = detectConsumeRepay(settlementText(row), cfg)
  if (!hit) return null

  const meta: SettlementMeta = {
    kind: SETTLEMENT_ROLE,
    word: hit.word,
    field: hit.field,
    original: { category: row.category || '', subcategory: row.subcategory || '' },
    applied: true,
    at: now(),
  }
  row.raw_json = { ...raw, ...markSettlement(meta) }
  row.category = 'ignore'
  row.subcategory = ''
  return meta
}

/** 读取一行的清偿元数据（供展示与撤销判定） */
export function settlementMetaOf(entry: { raw_json: string }): SettlementMeta | null {
  try {
    const raw = JSON.parse(entry.raw_json || '{}')
    const meta = raw?.[SETTLEMENT_META_KEY] as SettlementMeta | undefined
    return meta && typeof meta === 'object' ? meta : null
  } catch {
    return null
  }
}
