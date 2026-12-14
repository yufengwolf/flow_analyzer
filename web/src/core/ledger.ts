// DB 查询封装 —— 等价 Python core/ledger.py 的核心查询
// 供 LedgerPage / SeedPage / ReportPage 共用

import { getDB } from './storage'
import { logChange } from './audit'
import type { LedgerEntry, ImportBatch } from './types'

export interface ListFilter {
  owner?: string
  direction?: string         // expense / income / transfer / ignore
  category?: string          // 一级
  source?: string            // 平台
  keyword?: string           // 模糊匹配对方/说明
  start?: string             // 日期 >=
  end?: string               // 日期 <=
}

export interface GroupItem {
  counterparty: string
  last_time: string
  source: string
  sources: string          // 该对方涉及的全部平台（去重后逗号拼接），避免 MAX(source) 误导
  income: number
  expense: number
  transfer: number
  category: string
  raw_category: string
  owner: string
  count: number
  modified: number                 // 被退款对账改过的笔数（净额化 / 退款行处理）
}

function applyFilter(sql: string, params: any[], f?: ListFilter): string {
  if (!f) return sql
  if (f.owner) { sql += ' AND owner = ?'; params.push(f.owner) }
  if (f.direction) { sql += ' AND direction = ?'; params.push(f.direction) }
  if (f.category) { sql += ' AND category = ?'; params.push(f.category) }
  if (f.source) { sql += ' AND source = ?'; params.push(f.source) }
  if (f.start) { sql += ' AND occurred_at >= ?'; params.push(f.start) }
  if (f.end) { sql += ' AND occurred_at <= ?'; params.push(f.end) }
  if (f.keyword) { sql += ' AND (counterparty LIKE ? OR description LIKE ?)'; params.push(`%${f.keyword}%`, `%${f.keyword}%`) }
  return sql
}

export async function listEntries(f?: ListFilter, limit = 500): Promise<LedgerEntry[]> {
  const db = await getDB()
  const params: any[] = []
  let sql = 'SELECT * FROM ledger_entries WHERE 1=1'
  sql = applyFilter(sql, params, f)
  sql += ' ORDER BY occurred_at DESC, id DESC LIMIT ' + limit
  return db.exec(sql, params) as LedgerEntry[]
}

export async function listGroups(f?: ListFilter, sortBy: 'time' | 'amount' = 'time', dir: 'desc' | 'asc' = 'desc', page = 1, pageSize = 50): Promise<{ groups: GroupItem[]; total: number }> {
  const db = await getDB()
  const params: any[] = []
  let baseWhere = '1=1'
  if (f?.owner) { baseWhere += ' AND owner = ?'; params.push(f.owner) }
  if (f?.direction) { baseWhere += ' AND direction = ?'; params.push(f.direction) }
  if (f?.category) { baseWhere += ' AND category = ?'; params.push(f.category) }
  if (f?.source) { baseWhere += ' AND source = ?'; params.push(f.source) }
  if (f?.start) { baseWhere += ' AND occurred_at >= ?'; params.push(f.start) }
  if (f?.end) { baseWhere += ' AND occurred_at <= ?'; params.push(f.end) }
  if (f?.keyword) { baseWhere += ' AND (counterparty LIKE ? OR description LIKE ?)'; params.push(`%${f.keyword}%`, `%${f.keyword}%`) }

  // 总数
  const countRows = db.exec(
    `SELECT COUNT(*) as c FROM (SELECT counterparty FROM ledger_entries WHERE ${baseWhere} GROUP BY counterparty)`,
    params,
  )
  const total = Number((countRows[0] as any)?.c ?? 0)

  const orderExpr = sortBy === 'amount' ? '(income + expense + transfer)' : 'last_time'
  const orderDir = dir === 'desc' ? 'DESC' : 'ASC'
  const offset = (page - 1) * pageSize

  const groups = db.exec(
    `SELECT counterparty,
            MAX(occurred_at) as last_time,
            MAX(source) as source,
            GROUP_CONCAT(DISTINCT source) as sources,
            SUM(CASE WHEN direction = 'income'   THEN amount ELSE 0 END) as income,
            SUM(CASE WHEN direction = 'expense'  THEN amount ELSE 0 END) as expense,
            SUM(CASE WHEN direction = 'transfer' THEN amount ELSE 0 END) as transfer,
            MAX(category) as category,
            MAX(raw_category) as raw_category,
            MAX(owner) as owner,
            COUNT(*) as count,
            SUM(CASE WHEN instr(raw_json, '__refund_applied') > 0 THEN 1 ELSE 0 END) as modified
       FROM ledger_entries
       WHERE ${baseWhere}
       GROUP BY counterparty
       ORDER BY ${orderExpr} ${orderDir}
       LIMIT ${pageSize} OFFSET ${offset}`,
    params,
  ) as GroupItem[]

  return { groups, total }
}

export async function listEntriesByGroup(counterparty: string, f?: ListFilter): Promise<LedgerEntry[]> {
  const db = await getDB()
  const params: any[] = [counterparty]
  let sql = 'SELECT * FROM ledger_entries WHERE counterparty = ?'
  sql = applyFilter(sql, params, f)
  sql += ' ORDER BY occurred_at DESC, id DESC'
  return db.exec(sql, params) as LedgerEntry[]
}

export async function getEntry(id: number): Promise<LedgerEntry | null> {
  const db = await getDB()
  const rows = db.exec('SELECT * FROM ledger_entries WHERE id = ?', [id]) as LedgerEntry[]
  return rows[0] ?? null
}

export async function listOwners(): Promise<string[]> {
  const db = await getDB()
  const rows = db.exec("SELECT DISTINCT owner FROM ledger_entries WHERE owner IS NOT NULL AND owner != '' ORDER BY owner")
  return rows.map(r => r.owner as string)
}

export async function listCategories(): Promise<string[]> {
  const db = await getDB()
  const rows = db.exec("SELECT DISTINCT category FROM ledger_entries WHERE category IS NOT NULL AND category != '' ORDER BY category")
  return rows.map(r => r.category as string)
}

export async function listSources(): Promise<string[]> {
  const db = await getDB()
  const rows = db.exec("SELECT DISTINCT source FROM ledger_entries WHERE source IS NOT NULL AND source != '' ORDER BY source")
  return rows.map(r => r.source as string)
}

export async function listBatches(): Promise<ImportBatch[]> {
  const db = await getDB()
  return db.exec('SELECT * FROM import_batches ORDER BY created_at DESC') as ImportBatch[]
}

export async function listEntriesByBatch(batchId: number): Promise<LedgerEntry[]> {
  const db = await getDB()
  return db.exec(
    'SELECT * FROM ledger_entries WHERE import_batch_id = ? ORDER BY occurred_at DESC',
    [batchId],
  ) as LedgerEntry[]
}

export async function deleteEntries(ids: number[]): Promise<number> {
  if (!ids.length) return 0
  const db = await getDB()
  const placeholders = ids.map(() => '?').join(',')
  const removed = db.exec(`SELECT * FROM ledger_entries WHERE id IN (${placeholders})`, ids) as LedgerEntry[]
  for (const e of removed) {
    logChange(db, {
      action: 'delete', entry: e,
      before: { direction: e.direction, amount: Number(e.amount), category: e.category, subcategory: e.subcategory },
      reason: '手动删除流水',
    })
  }
  db.run(`DELETE FROM ledger_entries WHERE id IN (${placeholders})`, ids)
  await db.save()
  return ids.length
}

export async function deleteBatch(batchId: number): Promise<number> {
  const db = await getDB()
  // 先查这批有多少条
  const count = db.exec('SELECT COUNT(*) as c FROM ledger_entries WHERE import_batch_id = ?', [batchId])
  const n = Number((count[0] as any)?.c ?? 0)
  const removed = db.exec('SELECT * FROM ledger_entries WHERE import_batch_id = ?', [batchId]) as LedgerEntry[]
  for (const e of removed) {
    logChange(db, {
      action: 'batch_delete', entry: e,
      before: { direction: e.direction, amount: Number(e.amount), category: e.category, subcategory: e.subcategory },
      reason: '删除导入批次',
    })
  }
  db.run('DELETE FROM ledger_entries WHERE import_batch_id = ?', [batchId])
  db.run('DELETE FROM import_batches WHERE id = ?', [batchId])
  await db.save()
  return n
}

export async function clearAll(): Promise<void> {
  const db = await getDB()
  const removed = db.exec('SELECT * FROM ledger_entries') as LedgerEntry[]
  for (const e of removed) {
    logChange(db, {
      action: 'delete', entry: e,
      before: { direction: e.direction, amount: Number(e.amount), category: e.category, subcategory: e.subcategory },
      reason: '清空全部流水',
    })
  }
  db.run('DELETE FROM ledger_entries')
  db.run('DELETE FROM import_batches')
  await db.save()
}

export async function countEntries(): Promise<number> {
  const db = await getDB()
  const rows = db.exec('SELECT COUNT(*) as c FROM ledger_entries')
  return Number((rows[0] as any)?.c ?? 0)
}

// ===== 关键词 CRUD =====

export interface CategoryKeywordRow { id: number; category: string; word: string; origin: string; sort: number }

export async function listKeywords(): Promise<CategoryKeywordRow[]> {
  const db = await getDB()
  return db.exec('SELECT * FROM category_keywords ORDER BY category, sort, id') as CategoryKeywordRow[]
}

export async function addKeyword(category: string, word: string): Promise<void> {
  const db = await getDB()
  db.run('INSERT INTO category_keywords(category, word, origin, sort) VALUES (?, ?, ?, (SELECT COALESCE(MAX(sort),0)+1 FROM category_keywords WHERE category=?))',
    [category, word, 'user', category])
  await db.save()
}

export async function deleteKeyword(id: number): Promise<void> {
  const db = await getDB()
  db.run('DELETE FROM category_keywords WHERE id = ?', [id])
  await db.save()
}

export async function addFamilyAccount(name: string): Promise<void> {
  const db = await getDB()
  db.run('INSERT OR IGNORE INTO family_accounts(name) VALUES (?)', [name])
  await db.save()
}

export async function deleteFamilyAccount(id: number): Promise<void> {
  const db = await getDB()
  db.run('DELETE FROM family_accounts WHERE id = ?', [id])
  await db.save()
}

export async function listFamilyAccounts(): Promise<{ id: number; name: string }[]> {
  const db = await getDB()
  return db.exec('SELECT * FROM family_accounts ORDER BY name') as { id: number; name: string }[]
}
