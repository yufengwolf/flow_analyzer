// 消费信贷清偿：撤销动作 + 元数据读取。
// 阶段一打标在 parsers/shared/settlement.ts（applySettlement，纯函数，随分类执行）；
// 这里放阶段二/人工层的 DB 写操作，避免把 getDB 依赖带进解析层。

import { getDB } from './storage'
import { logChange } from './audit'
import type { LedgerEntry } from './types'
import {
  SETTLEMENT_META_KEY,
  ASSET_TRANSFER_ROLE,
  isSettlementRole,
  type SettlementMeta,
} from './parsers/shared/settlement'

export { isSettlementRole }
export type { SettlementMeta }

export function settlementMetaOf(entry: { raw_json: string }): SettlementMeta | null {
  try {
    const raw = JSON.parse(entry.raw_json || '{}')
    const meta = raw?.[SETTLEMENT_META_KEY] as SettlementMeta | undefined
    return meta && typeof meta === 'object' ? meta : null
  } catch {
    return null
  }
}

/** 撤销资金动作标记：恢复打标前的分类，写 restored 标记，保留原始元数据可追溯。 */
export async function restoreSettlement(id: number): Promise<boolean> {
  const db = await getDB()
  const found = db.exec('SELECT * FROM ledger_entries WHERE id = ?', [id]) as LedgerEntry[]
  if (!found.length) return false
  const row = found[0]
  let raw: Record<string, unknown> = {}
  try {
    const parsed = JSON.parse(row.raw_json || '{}')
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) raw = parsed
  } catch { /* 坏数据按空对象重建 */ }
  const meta = raw[SETTLEMENT_META_KEY] as SettlementMeta | undefined
  if (!meta || meta.restored || !isSettlementRole(raw)) return false

  const before = {
    direction: row.direction, amount: Number(row.amount), category: row.category,
    subcategory: row.subcategory,
  }
  const isAsset = meta.kind === ASSET_TRANSFER_ROLE
  raw[SETTLEMENT_META_KEY] = { ...meta, restored: true, applied: false }
  const restoreCat = meta.original?.category || ''
  const restoreSub = meta.original?.subcategory || ''
  // direction 从未被资金动作改写，撤销只恢复分类
  db.run(
    'UPDATE ledger_entries SET category=?, subcategory=?, raw_json=? WHERE id=?',
    [restoreCat, restoreSub, JSON.stringify(raw), id],
  )
  logChange(db, {
    action: isAsset ? 'asset_restore' : 'settle_restore',
    entry: row,
    before,
    after: { direction: row.direction, amount: Number(row.amount), category: restoreCat, subcategory: restoreSub },
    reason: isAsset
      ? `撤销资产划转忽略标记（命中「${meta.word}」），恢复原分类并重新计入收支`
      : `撤销消费信贷还款清偿标记（命中「${meta.word}」），恢复原分类并重新计入收支`,
    detail: JSON.stringify({ word: meta.word, field: meta.field, at: meta.at, kind: meta.kind }),
  })
  await db.save()
  return true
}
