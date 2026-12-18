// DB 查询封装 —— 等价 Python core/ledger.py 的核心查询
// 供 LedgerPage / SeedPage / ReportPage 共用

import { getDB, type FlowDB } from './storage'
import { logChange } from './audit'
import type { LedgerEntry, ImportBatch } from './types'

export interface ListFilter {
  owner?: string
  direction?: string         // expense / income / neutral
  category?: string          // 一级
  source?: string            // 平台
  keyword?: string           // 模糊匹配对方/说明
  start?: string             // 日期 >=
  end?: string               // 日期 <=
  minAmount?: number         // 金额 >=（按绝对值大小，与方向无关）
  maxAmount?: number         // 金额 <=
  review?: 'pending' | 'resolved'  // 存疑状态（读 raw_json.__review）
}

// 存疑筛选：__review 存在 raw_json，用 state 精确匹配状态。
// 兼容 JSON.stringify（无空格）与带空格的历史序列化（"state": "pending"）。
function reviewClause(f?: ListFilter): string {
  if (!f?.review) return ''
  const s = f.review
  return ` AND instr(raw_json, '"__review"') > 0`
    + ` AND (instr(raw_json, '"state":"${s}"') > 0 OR instr(raw_json, '"state": "${s}"') > 0)`
}

// 分组维度。'none' 表示不聚合（明细视图），由 listEntriesPage 处理。
export type GroupDim = 'counterparty' | 'year' | 'month' | 'source' | 'category' | 'owner' | 'none'
export type AggregateDim = Exclude<GroupDim, 'none'>

// 各聚合维度对应的 SQL 分组表达式（year/month 用 occurred_at 前缀，索引友好）
const DIM_EXPR: Record<AggregateDim, string> = {
  counterparty: 'counterparty',
  year: 'substr(occurred_at,1,4)',
  month: 'substr(occurred_at,1,7)',
  source: 'source',
  category: 'category',
  owner: 'owner',
}

export interface GroupItem {
  key: string              // 分组键（对方名 / 年 / 月 / 平台 / 分类 / 归属人），用于展开匹配
  label: string            // 显示名（当前等于 key，UI 层可再格式化）
  counterparties: number   // 该组涉及的对方数（对方维度下恒为 1）
  counterparty_names: string // 非对方维度下该组涉及的对方列表（截断），供表格展示
  // —— 兼容旧 UI 的字段，下一轮切换视图后可精简 ——
  counterparty: string
  last_time: string
  source: string
  sources: string          // 该组涉及的全部平台（去重后逗号拼接）
  income: number
  expense: number
  category: string
  raw_category: string
  owner: string
  count: number
  modified: number         // 被退款对账改过的笔数（净额化 / 退款行处理）
}

function applyFilter(sql: string, params: any[], f?: ListFilter): string {
  if (!f) return sql
  if (f.owner) { sql += ' AND owner = ?'; params.push(f.owner) }
  if (f.direction) { sql += ' AND direction = ?'; params.push(f.direction) }
  if (f.category) { sql += ' AND category = ?'; params.push(f.category) }
  if (f.source) { sql += ' AND source = ?'; params.push(f.source) }
  if (f.start) { sql += ' AND occurred_at >= ?'; params.push(f.start) }
  if (f.end) { sql += ' AND occurred_at <= ?'; params.push(f.end) }
  if (Number.isFinite(f.minAmount)) { sql += ' AND amount >= ?'; params.push(f.minAmount) }
  if (Number.isFinite(f.maxAmount)) { sql += ' AND amount <= ?'; params.push(f.maxAmount) }
  if (f.keyword) { sql += ' AND (counterparty LIKE ? OR description LIKE ?)'; params.push(`%${f.keyword}%`, `%${f.keyword}%`) }
  sql += reviewClause(f)
  return sql
}

// 构造 WHERE 片段（listGroups / listEntriesPage 共用）
function buildWhere(f?: ListFilter): { sql: string; params: any[] } {
  const params: any[] = []
  let sql = '1=1'
  if (!f) return { sql, params }
  if (f.owner) { sql += ' AND owner = ?'; params.push(f.owner) }
  if (f.direction) { sql += ' AND direction = ?'; params.push(f.direction) }
  if (f.category) { sql += ' AND category = ?'; params.push(f.category) }
  if (f.source) { sql += ' AND source = ?'; params.push(f.source) }
  if (f.start) { sql += ' AND occurred_at >= ?'; params.push(f.start) }
  if (f.end) { sql += ' AND occurred_at <= ?'; params.push(f.end) }
  if (Number.isFinite(f.minAmount)) { sql += ' AND amount >= ?'; params.push(f.minAmount) }
  if (Number.isFinite(f.maxAmount)) { sql += ' AND amount <= ?'; params.push(f.maxAmount) }
  if (f.keyword) { sql += ' AND (counterparty LIKE ? OR description LIKE ?)'; params.push(`%${f.keyword}%`, `%${f.keyword}%`) }
  sql += reviewClause(f)
  return { sql, params }
}

export async function listEntries(f?: ListFilter, limit = 500): Promise<LedgerEntry[]> {
  const db = await getDB()
  const params: any[] = []
  let sql = 'SELECT * FROM ledger_entries WHERE 1=1'
  sql = applyFilter(sql, params, f)
  sql += ' ORDER BY occurred_at DESC, id DESC LIMIT ' + limit
  return db.exec(sql, params) as LedgerEntry[]
}

// dim 放最后一个参数并默认 counterparty —— 保持既有调用方不变
export async function listGroups(
  f?: ListFilter,
  sortBy: 'time' | 'amount' = 'time',
  dir: 'desc' | 'asc' = 'desc',
  page = 1,
  pageSize = 50,
  dim: AggregateDim = 'counterparty',
): Promise<{ groups: GroupItem[]; total: number }> {
  const db = await getDB()
  const { sql: baseWhere, params } = buildWhere(f)
  const expr = DIM_EXPR[dim] || DIM_EXPR.counterparty

  // 总数：按同一个维度分组后的组数
  const countRows = db.exec(
    `SELECT COUNT(*) as c FROM (SELECT ${expr} AS g FROM ledger_entries WHERE ${baseWhere} GROUP BY ${expr})`,
    params,
  )
  const total = Number((countRows[0] as any)?.c ?? 0)

  const orderExpr = sortBy === 'amount' ? '(income + expense)' : 'last_time'
  const orderDir = dir === 'desc' ? 'DESC' : 'ASC'
  const offset = (page - 1) * pageSize

  // key/label = 分组表达式；counterparty 字段在对方维度下与 key 相同，兼容旧 UI
  const groups = db.exec(
    `SELECT ${expr} as key,
            ${expr} as label,
            ${expr} as counterparty,
            COUNT(DISTINCT counterparty) as counterparties,
            SUBSTR(GROUP_CONCAT(DISTINCT NULLIF(counterparty, '')), 1, 160) as counterparty_names,
            MAX(occurred_at) as last_time,
            MAX(source) as source,
            GROUP_CONCAT(DISTINCT source) as sources,
            SUM(CASE WHEN direction = 'income'   THEN amount ELSE 0 END) as income,
            SUM(CASE WHEN direction = 'expense'  THEN amount ELSE 0 END) as expense,
            MAX(category) as category,
            MAX(raw_category) as raw_category,
            MAX(owner) as owner,
            COUNT(*) as count,
            SUM(CASE WHEN instr(raw_json, '__refund_applied') > 0 THEN 1 ELSE 0 END) as modified
       FROM ledger_entries
       WHERE ${baseWhere}
       GROUP BY ${expr}
       ORDER BY ${orderExpr} ${orderDir}
       LIMIT ${pageSize} OFFSET ${offset}`,
    params,
  ) as GroupItem[]

  return { groups, total }
}

// 按任意聚合维度展开某组明细。key 是分组值（对方名 / 年 / 月 / 平台 / 分类 / 归属人）
export async function listEntriesByDim(dim: AggregateDim, key: string, f?: ListFilter): Promise<LedgerEntry[]> {
  const db = await getDB()
  const expr = DIM_EXPR[dim] || DIM_EXPR.counterparty
  const params: any[] = [key]
  let sql = `SELECT * FROM ledger_entries WHERE ${expr} = ?`
  sql = applyFilter(sql, params, f)
  sql += ' ORDER BY occurred_at DESC, id DESC'
  return db.exec(sql, params) as LedgerEntry[]
}

// 明细分页（dim='none'）—— 不聚合，按原始交易时间逐笔显示
export async function listEntriesPage(
  f?: ListFilter,
  sortBy: 'time' | 'amount' = 'time',
  dir: 'desc' | 'asc' = 'desc',
  page = 1,
  pageSize = 100,
): Promise<{ rows: LedgerEntry[]; total: number }> {
  const db = await getDB()
  const { sql: baseWhere, params } = buildWhere(f)

  const countRows = db.exec(`SELECT COUNT(*) as c FROM ledger_entries WHERE ${baseWhere}`, params)
  const total = Number((countRows[0] as any)?.c ?? 0)

  const orderCol = sortBy === 'amount' ? 'amount' : 'occurred_at'
  const orderDir = dir === 'desc' ? 'DESC' : 'ASC'
  const offset = (page - 1) * pageSize
  const rows = db.exec(
    `SELECT * FROM ledger_entries WHERE ${baseWhere}
      ORDER BY ${orderCol} ${orderDir}, id ${orderDir}
      LIMIT ${pageSize} OFFSET ${offset}`,
    params,
  ) as LedgerEntry[]
  return { rows, total }
}

// 兼容旧调用
export async function listEntriesByGroup(counterparty: string, f?: ListFilter): Promise<LedgerEntry[]> {
  return listEntriesByDim('counterparty', counterparty, f)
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

/** 流水页年度筛选选项：从已有流水反推，倒序 */
export async function listYears(): Promise<string[]> {
  const db = await getDB()
  const rows = db.exec(
    `SELECT DISTINCT substr(occurred_at, 1, 4) AS year
       FROM ledger_entries
      WHERE length(occurred_at) >= 4
      ORDER BY year DESC`,
  ) as { year: string }[]
  return rows.map(r => String(r.year)).filter(y => /^\d{4}$/.test(y))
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

/** 批量删除导入批次：一次 save，逐条保留 batch_delete 审计痕迹 */
export async function deleteBatches(ids: number[]): Promise<{ batches: number; entries: number }> {
  if (!ids.length) return { batches: 0, entries: 0 }
  const db = await getDB()
  const placeholders = ids.map(() => '?').join(',')
  const removed = db.exec(`SELECT * FROM ledger_entries WHERE import_batch_id IN (${placeholders})`, ids) as LedgerEntry[]
  for (const e of removed) {
    logChange(db, {
      action: 'batch_delete', entry: e,
      before: { direction: e.direction, amount: Number(e.amount), category: e.category, subcategory: e.subcategory },
      reason: '删除导入批次',
    })
  }
  db.run(`DELETE FROM ledger_entries WHERE import_batch_id IN (${placeholders})`, ids)
  db.run(`DELETE FROM import_batches WHERE id IN (${placeholders})`, ids)
  await db.save()
  return { batches: ids.length, entries: removed.length }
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

/** 同步清理零金额流水并写台账；不负责 save，由调用方统一落盘 */
export function purgeZeroAmountEntries(db: FlowDB): number {
  const rows = db.exec('SELECT * FROM ledger_entries WHERE ABS(amount) < 0.005') as LedgerEntry[]
  if (!rows.length) return 0
  for (const e of rows) {
    logChange(db, {
      action: 'delete',
      entry: e,
      before: { direction: e.direction, amount: Number(e.amount), category: e.category, subcategory: e.subcategory },
      reason: '金额为零，默认移除',
    })
  }
  db.run('DELETE FROM ledger_entries WHERE ABS(amount) < 0.005')
  return rows.length
}

/** 导入后 / 启动时调用：把退款净额化等过程新产生的 0 元行也清掉 */
export async function removeZeroAmountEntries(): Promise<number> {
  const db = await getDB()
  const removed = purgeZeroAmountEntries(db)
  if (removed) await db.save()
  return removed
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

// 白名单。内部表名 family_accounts 保留是为了兼容历史数据库和快照导出，不影响页面的「白名单」叫法。
export async function addWhitelistEntry(name: string): Promise<void> {
  const db = await getDB()
  db.run('INSERT OR IGNORE INTO family_accounts(name) VALUES (?)', [name])
  await db.save()
}

export async function deleteWhitelistEntry(id: number): Promise<void> {
  const db = await getDB()
  const rows = db.exec('SELECT name FROM family_accounts WHERE id = ?', [id]) as { name: string }[]
  const name = rows[0]?.name
  db.run('DELETE FROM family_accounts WHERE id = ?', [id])
  // 名字若来自 seeds 文件，标记掉，避免以后改私有种子时又被补回来
  if (name) {
    db.run("INSERT OR REPLACE INTO app_meta(key, value) VALUES (?, 'removed')", [`whitelist_seed:${name}`])
  }
  await db.save()
}

export async function listWhitelistEntries(): Promise<{ id: number; name: string }[]> {
  const db = await getDB()
  return db.exec('SELECT * FROM family_accounts ORDER BY name') as { id: number; name: string }[]
}
