// 处理台账：所有「被改过 / 被忽略 / 被人工处理」的流水都留痕，便于回溯真实收支。
// 与 raw_json 内部标记互补：这里记录谁、什么时候、把什么字段从什么改成什么、为什么。

import { getDB, type FlowDB } from './storage'
import type { LedgerEntry } from './types'

export type AuditAction =
  | 'manual_ignore' | 'manual_transfer' | 'manual_expense' | 'manual_income'
  | 'manual_restore'
  | 'refund_net' | 'refund_ignore' | 'refund_standalone'
  | 'cross_dedup' | 'cross_dedup_restore'
  | 'internal_transfer' | 'internal_transfer_restore'
  | 'settle_ignore' | 'settle_restore' | 'asset_ignore' | 'asset_restore'
  | 'review_resolved'
  | 'family_ignore' | 'reclassify' | 'delete' | 'batch_delete'

export interface ChangeSnapshot {
  direction?: string
  amount?: number
  category?: string
  subcategory?: string
}

export interface ChangeRecord {
  id: number
  created_at: string
  action: AuditAction
  entry_id: number | null
  counterparty: string
  occurred_at: string
  amount: number | null
  direction_before: string
  direction_after: string
  amount_before: number | null
  amount_after: number | null
  category_before: string
  category_after: string
  subcategory_before: string
  subcategory_after: string
  reason: string
  detail: string
}

export interface LogInput {
  action: AuditAction
  entry: Pick<LedgerEntry, 'id' | 'occurred_at' | 'counterparty' | 'direction' | 'amount' | 'category' | 'subcategory'>
  before?: ChangeSnapshot
  after?: ChangeSnapshot
  reason?: string
  detail?: string
  createdAt?: string
}

const ACTIONS: AuditAction[] = [
  'manual_ignore', 'manual_transfer', 'manual_expense', 'manual_income', 'manual_restore',
  'refund_net', 'refund_ignore', 'refund_standalone', 'cross_dedup', 'cross_dedup_restore',
  'internal_transfer', 'internal_transfer_restore',
  'settle_ignore', 'settle_restore', 'asset_ignore', 'asset_restore',
  'review_resolved',
  'family_ignore', 'reclassify', 'delete', 'batch_delete',
]

// 这些动作不改方向/金额/分类（存疑确认只写元数据），但仍需留痕，绕过"无字段变化"过滤
const ALWAYS_LOG_ACTIONS = new Set<AuditAction>(['delete', 'batch_delete', 'review_resolved'])

/**
 * 「有实际变化」才算一条处理记录：方向/金额/分类/子分类至少一项不同。
 * 删除类没有 after 快照，始终保留；其余如 ignore → ignore、独立退款未改动字段等一律不显示。
 * sql.js 是 SQLite，IS 可同时处理 NULL = NULL。
 */
const MEANINGFUL_CHANGE_SQL = `(action IN ('delete','batch_delete','review_resolved') OR NOT (
  direction_before = direction_after
  AND amount_before IS amount_after
  AND category_before = category_after
  AND subcategory_before = subcategory_after
))`

function now(): string {
  const d = new Date()
  const p = (n: number) => String(n).padStart(2, '0')
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`
}

/** 写一条台账。传 db 以便与调用方在同一批次内落库、只 save 一次。无实际变化时不写。 */
export function logChange(db: FlowDB, input: LogInput): boolean {
  const e = input.entry
  const before = input.before ?? {}
  const after = input.after ?? {}
  const directionBefore = before.direction ?? e.direction ?? ''
  const directionAfter = after.direction ?? e.direction ?? ''
  const amountBefore = before.amount == null ? null : Number(before.amount)
  const amountAfter = after.amount == null ? null : Number(after.amount)
  const categoryBefore = before.category ?? e.category ?? ''
  const categoryAfter = after.category ?? e.category ?? ''
  const subcategoryBefore = before.subcategory ?? e.subcategory ?? ''
  const subcategoryAfter = after.subcategory ?? e.subcategory ?? ''

  if (!ALWAYS_LOG_ACTIONS.has(input.action)
    && directionBefore === directionAfter
    && amountBefore === amountAfter
    && categoryBefore === categoryAfter
    && subcategoryBefore === subcategoryAfter) return false

  db.run(
    `INSERT INTO change_log
      (created_at, action, entry_id, counterparty, occurred_at, amount,
       direction_before, direction_after, amount_before, amount_after,
       category_before, category_after, subcategory_before, subcategory_after, reason, detail)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
    [
      input.createdAt ?? now(),
      input.action,
      e.id ?? null,
      e.counterparty || '',
      e.occurred_at || '',
      Number(e.amount) || 0,
      directionBefore,
      directionAfter,
      amountBefore,
      amountAfter,
      categoryBefore,
      categoryAfter,
      subcategoryBefore,
      subcategoryAfter,
      input.reason || '',
      input.detail || '',
    ],
  )
  return true
}

export interface ChangeFilter {
  action?: string
  keyword?: string
  counterparty?: string
  entryId?: number
  limit?: number
  offset?: number
}

export interface ChangeGroup {
  counterparty: string
  count: number
  entries: number
  last_time: string
  last_entry_time: string
  manual: number
  refund: number
  dedup: number
  family: number
  deletes: number
  actions: string
}

function changeWhere(f: ChangeFilter): { clause: string; params: any[] } {
  const where: string[] = [MEANINGFUL_CHANGE_SQL]
  const params: any[] = []
  if (f.action && ACTIONS.includes(f.action as AuditAction)) { where.push('action = ?'); params.push(f.action) }
  if (f.entryId != null) { where.push('entry_id = ?'); params.push(f.entryId) }
  if (f.counterparty != null) { where.push('counterparty = ?'); params.push(f.counterparty) }
  if (f.keyword) {
    where.push('(counterparty LIKE ? OR reason LIKE ? OR detail LIKE ? OR occurred_at LIKE ?)')
    const kw = `%${f.keyword}%`
    params.push(kw, kw, kw, kw)
  }
  return { clause: ` WHERE ${where.join(' AND ')}`, params }
}

export async function listChanges(f: ChangeFilter = {}): Promise<{ rows: ChangeRecord[]; total: number }> {
  const db = await getDB()
  const { clause, params } = changeWhere(f)
  const total = Number((db.exec(`SELECT COUNT(*) AS c FROM change_log${clause}`, params)[0] as any)?.c ?? 0)
  const limit = Math.min(Math.max(f.limit ?? 100, 1), 1000)
  const offset = Math.max(f.offset ?? 0, 0)
  const rows = db.exec(
    `SELECT * FROM change_log${clause} ORDER BY id DESC LIMIT ${limit} OFFSET ${offset}`,
    params,
  ) as ChangeRecord[]
  return { rows, total }
}

/** 按对方聚合的处理记录分组，避免平铺几十上百条。分页单位是「对方」而不是记录条数。 */
export async function listChangeGroups(f: ChangeFilter = {}, page = 1, pageSize = 30): Promise<{ groups: ChangeGroup[]; total: number }> {
  const db = await getDB()
  const { clause, params } = changeWhere(f)
  const total = Number((db.exec(
    `SELECT COUNT(*) AS c FROM (SELECT counterparty FROM change_log${clause} GROUP BY counterparty)`,
    params,
  )[0] as any)?.c ?? 0)
  const limit = Math.min(Math.max(pageSize, 1), 200)
  const offset = Math.max((page - 1) * limit, 0)
  const groups = db.exec(
    `SELECT counterparty,
            COUNT(*) AS count,
            COUNT(DISTINCT entry_id) AS entries,
            MAX(created_at) AS last_time,
            MAX(occurred_at) AS last_entry_time,
            SUM(CASE WHEN action LIKE 'manual_%' THEN 1 ELSE 0 END) AS manual,
            SUM(CASE WHEN action LIKE 'refund_%' THEN 1 ELSE 0 END) AS refund,
            SUM(CASE WHEN action LIKE 'cross_dedup%' THEN 1 ELSE 0 END) AS dedup,
            SUM(CASE WHEN action = 'family_ignore' THEN 1 ELSE 0 END) AS family,
            SUM(CASE WHEN action IN ('delete','batch_delete') THEN 1 ELSE 0 END) AS deletes,
            GROUP_CONCAT(DISTINCT action) AS actions
     FROM change_log${clause}
     GROUP BY counterparty
     ORDER BY last_time DESC
     LIMIT ${limit} OFFSET ${offset}`,
    params,
  ) as ChangeGroup[]
  return { groups, total }
}

/** 各动作条数，供处理记录页统计卡使用 */
export async function countActions(): Promise<Map<string, number>> {
  const db = await getDB()
  const rows = db.exec(
    `SELECT action, COUNT(*) AS c FROM change_log WHERE ${MEANINGFUL_CHANGE_SQL} GROUP BY action`,
  ) as { action: string; c: number }[]
  return new Map(rows.map(r => [r.action, r.c]))
}

/** 某条流水被改过几次（流水页展示用） */
export async function changeCountsByEntry(): Promise<Map<number, number>> {
  const db = await getDB()
  const rows = db.exec(
    `SELECT entry_id, COUNT(*) AS c FROM change_log WHERE entry_id IS NOT NULL AND ${MEANINGFUL_CHANGE_SQL} GROUP BY entry_id`,
  ) as { entry_id: number; c: number }[]
  return new Map(rows.map(r => [r.entry_id, r.c]))
}

function readManualMark(raw: Record<string, unknown>): { direction?: string } | null {
  const m = raw.__manual_mark
  return m && typeof m === 'object' && !Array.isArray(m) ? m as { direction?: string } : null
}

export function writeManualMark(raw: Record<string, unknown>, direction: string, reason: string): Record<string, unknown> {
  return { ...raw, __manual_mark: { direction, reason, marked_at: now() } }
}

export function clearManualMark(raw: Record<string, unknown>): Record<string, unknown> {
  const next = { ...raw }
  delete next.__manual_mark
  return next
}

export const MANUAL_DIRECTIONS = ['neutral', 'expense', 'income'] as const
export type ManualDirection = typeof MANUAL_DIRECTIONS[number]

const ACTION_OF: Record<ManualDirection, AuditAction> = {
  neutral: 'manual_ignore',
  expense: 'manual_expense',
  income: 'manual_income',
}

/** 手动标记一笔流水。标记写进 raw_json，重新应用规则也不会把它冲掉。 */
export async function markEntry(id: number, direction: ManualDirection, reason = ''): Promise<ChangeRecord | null> {
  const db = await getDB()
  const found = db.exec('SELECT * FROM ledger_entries WHERE id = ?', [id]) as LedgerEntry[]
  if (!found.length) return null
  const e = found[0]
  let raw: Record<string, unknown> = {}
  try {
    const parsed = JSON.parse(e.raw_json || '{}')
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) raw = parsed
  } catch { /* 坏数据按空对象重建 */ }

  const before: ChangeSnapshot = {
    direction: e.direction, amount: Number(e.amount), category: e.category, subcategory: e.subcategory,
  }
  const newCategory = direction === 'neutral' ? 'ignore' : e.category
  const newSub = direction === 'neutral' ? '' : e.subcategory
  // 本来就是目标方向（如 ignore → ignore）不写台账，也不算人工处理
  if (direction === e.direction && newCategory === e.category && newSub === e.subcategory) return null
  const nextRaw = writeManualMark(raw, direction, reason)
  db.run(
    'UPDATE ledger_entries SET direction = ?, category = ?, subcategory = ?, raw_json = ? WHERE id = ?',
    [direction, newCategory, newSub, JSON.stringify(nextRaw), id],
  )
  const after: ChangeSnapshot = {
    direction, amount: Number(e.amount), category: newCategory, subcategory: newSub,
  }
  logChange(db, {
    action: ACTION_OF[direction], entry: e, before, after,
    reason: reason || '手动标记',
    detail: JSON.stringify({ manual: true }),
  })
  await db.save()
  return (db.exec('SELECT * FROM change_log ORDER BY id DESC LIMIT 1')[0] as any) as ChangeRecord
}

/** 撤销手动标记：回到标记前方向/分类，并移除 raw_json 标记。 */
export async function restoreEntry(id: number): Promise<boolean> {
  const db = await getDB()
  const found = db.exec('SELECT * FROM ledger_entries WHERE id = ?', [id]) as LedgerEntry[]
  if (!found.length) return false
  const e = found[0]
  const logs = db.exec(
    `SELECT direction_before, amount_before, category_before, subcategory_before, reason FROM change_log
     WHERE entry_id = ? AND action LIKE 'manual_%' AND action != 'manual_restore'
       AND ${MEANINGFUL_CHANGE_SQL}
     ORDER BY id DESC LIMIT 1`,
    [id],
  ) as { direction_before: string; amount_before: number; category_before: string; subcategory_before: string; reason: string }[]
  let raw: Record<string, unknown> = {}
  try {
    const parsed = JSON.parse(e.raw_json || '{}')
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) raw = parsed
  } catch { /* 坏数据按空对象重建 */ }
  if (!readManualMark(raw) && !logs.length) return false

  const before: ChangeSnapshot = {
    direction: e.direction, amount: Number(e.amount), category: e.category, subcategory: e.subcategory,
  }
  const restored: ChangeSnapshot = {
    direction: (['income', 'expense', 'neutral'].includes(logs[0]?.direction_before)
      ? logs[0].direction_before : 'expense') as LedgerEntry['direction'],
    amount: logs[0]?.amount_before == null ? Number(e.amount) : Number(logs[0].amount_before),
    category: logs[0]?.category_before ?? e.category,
    subcategory: logs[0]?.subcategory_before ?? e.subcategory,
  }
  db.run(
    'UPDATE ledger_entries SET direction = ?, category = ?, subcategory = ?, raw_json = ? WHERE id = ?',
    [restored.direction!, restored.category ?? '', restored.subcategory ?? '', JSON.stringify(clearManualMark(raw)), id],
  )
  logChange(db, {
    action: 'manual_restore', entry: e, before, after: restored,
    reason: '撤销手动标记',
    detail: JSON.stringify({ restored_from: before.direction }),
  })
  await db.save()
  return true
}

/** 批量标记：每条单独留痕，返回实际处理条数。 */
export async function markEntries(ids: number[], direction: ManualDirection, reason = ''): Promise<number> {
  let n = 0
  for (const id of ids) if (await markEntry(id, direction, reason)) n++
  return n
}
