// 资金动作性质识别：消费信贷还款 / 资产形态转换 vs 房贷车贷。
//
// 棱角所在：钱从银行卡进出（direction 是事实），但有些动作不是真实收支——
//   consume-repay   信用卡 / 花呗 / 白条 / 月付等消费信贷的清偿。
//                   对应消费已在平台账单计过一次支出，银行这笔再计就是重复。
//   asset-transfer  基金申购 / 赎回、理财申赎、朝朝宝转入转出等资产形态转换。
//                   现金与份额互换，净资产不变；申购赎回金额不必相等、收益无法
//                   逐笔配对，故整类忽略，不做配对、不追踪盈亏。
//                   income 方向（赎回 / 转出）同样忽略，避免只忽略申购却在赎回时
//                   凭空多出一笔收入。
//   keep            房贷 / 月供 / 车贷 / 分红 / 利息。大额本金、真实收益照常计入。
//
// 只写元数据 __settlement，不改 direction；和退款角色 / 状态忽略同一层、同一风格。
// 词库可配置（seeds/settlements.json + 本地 settlements.user.json），不写死产品名。
// 纯函数：只认传入的 config 与文本字段，便于单测与复用，不在这里 fetch。

import type { ParsedRow } from '../types'

export interface SettlementConfig {
  /** 消费信贷还款：命中即清偿（不计收支）。产品名 + 动作词，keep 优先 */
  consumeRepay: string[]
  /** 资产形态转换：基金 / 理财申赎、朝朝宝转入转出，支出收入都忽略 */
  assetTransfer: string[]
  /** 保留项：命中即豁免（房贷 / 车贷 / 分红 / 利息），照常计入 */
  keep: string[]
}

export const CONSUME_REPAY_ROLE = 'consume-repay'
export const ASSET_TRANSFER_ROLE = 'asset-transfer'
/** 兼容旧数据读取；新代码请用上面两个常量 */
export const SETTLEMENT_ROLE = CONSUME_REPAY_ROLE
export const SETTLEMENT_META_KEY = '__settlement'

export type SettlementRole = typeof CONSUME_REPAY_ROLE | typeof ASSET_TRANSFER_ROLE

export interface SettlementMeta {
  kind: SettlementRole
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

/** 两种资金动作都按「不计收支」处理，供 isCounted / 存疑 / 分类共用 */
export function isSettlementRole(raw: Record<string, unknown>): boolean {
  const meta = raw[SETTLEMENT_META_KEY] as SettlementMeta | undefined
  return !!meta && meta.applied === true && meta.restored !== true
    && (meta.kind === CONSUME_REPAY_ROLE || meta.kind === ASSET_TRANSFER_ROLE)
}

export function isAssetTransferRole(raw: Record<string, unknown>): boolean {
  const meta = raw[SETTLEMENT_META_KEY] as SettlementMeta | undefined
  return !!meta && meta.kind === ASSET_TRANSFER_ROLE && meta.applied === true && meta.restored !== true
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
 * 命中判定：keep 优先于两类动作词。
 * "房贷还款"必须整行保留，不能被"还款"误伤；"基金分红"不能被"基金"类词误伤。
 */
function detectAction(
  texts: { field: string; value: string }[],
  words: string[],
  keep: string[],
): { word: string; field: string } | null {
  if (!keep.length || !words.length) return null
  for (const { value } of texts) {
    if (keep.some(w => value.includes(w))) return null
  }
  for (const { field, value } of texts) {
    const hit = words.find(w => value.includes(w))
    if (hit) return { word: hit, field }
  }
  return null
}

/** 该行是否为消费信贷还款。纯判定：只看文本字段与词库，不看 source / direction。 */
export function detectConsumeRepay(
  texts: { field: string; value: string }[],
  cfg: SettlementConfig,
): { word: string; field: string } | null {
  return detectAction(texts, (cfg?.consumeRepay || []).filter(Boolean), (cfg?.keep || []).filter(Boolean))
}

/** 该行是否为资产形态转换（基金 / 理财申赎、朝朝宝转入转出） */
export function detectAssetTransfer(
  texts: { field: string; value: string }[],
  cfg: SettlementConfig,
): { word: string; field: string } | null {
  return detectAction(texts, (cfg?.assetTransfer || []).filter(Boolean), (cfg?.keep || []).filter(Boolean))
}

/** 默认词库：配置没加载成功时的兜底，只放最稳的动作词，宁可少认不可误伤 */
export const DEFAULT_SETTLEMENT_CONFIG: SettlementConfig = {
  consumeRepay: ['还款', '代还', '偿还', '归还', '结清'],
  assetTransfer: ['基金申购', '基金认购', '基金定投', '基金赎回', '理财申购', '理财赎回', '朝朝宝转入', '朝朝宝转出'],
  keep: ['房贷', '房屋贷款', '月供', '车贷', '汽车贷款', '购车贷款', '按揭', '分红', '派息', '收益', '利息', '结息', '住房基金', '公积金'],
}

function now(): string {
  const d = new Date()
  const p = (n: number) => String(n).padStart(2, '0')
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`
}

/**
 * 阶段一对单行施加资金动作标记（只动 raw_json + category，不改 direction）。
 * 前置守卫保证：人工标记 / 已撤销 / 其它已解释的不计收支（去重、内部转账、状态忽略、退款）优先，
 * 不被资金动作规则覆盖。已生效的行幂等保留原 at。
 * 清偿仅限 expense；资产转换 expense / income 都允许（赎回是 income，必须一并忽略）。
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
  if (row.direction !== 'expense' && row.direction !== 'income') return null
  if (row.category === 'ignore') return null

  const texts = settlementText(row)
  // 资产转换优先：同样含「还款」与「基金申购」的文本按资产转换处理（更具体）
  const assetHit = detectAssetTransfer(texts, cfg)
  const hit = assetHit ?? (row.direction === 'expense' ? detectConsumeRepay(texts, cfg) : null)
  if (!hit) return null

  const meta: SettlementMeta = {
    kind: assetHit ? ASSET_TRANSFER_ROLE : CONSUME_REPAY_ROLE,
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
