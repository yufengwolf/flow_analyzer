// 一级 / 二级分类的增删改（级联更新关键词与历史流水）
// 分类来源分三层：系统文件（只读）+ 本地用户文件（只读）+ 页面自定义（可编辑）

import { getDB } from './storage'
import { loadSeeds, type KeywordTree } from './taxonomy'
import { RESERVED_SECONDARY, UNCATEGORIZED } from './constants'

export interface CategoryRow {
  id: number
  name: string
  sort: number
  origin: string
  editable: boolean
}

export interface SubcategoryRow {
  id: number
  primary_name: string
  name: string
  sort: number
  origin: string
  editable: boolean
}

function treeCategories(tree: KeywordTree, origin: 'system' | 'user'): CategoryRow[] {
  return Object.keys(tree).map((name, i) => ({
    id: -(i + 1),
    name,
    sort: i,
    origin,
    editable: false,
  }))
}

function treeSubcategories(tree: KeywordTree, origin: 'system' | 'user'): SubcategoryRow[] {
  let id = -1
  const rows: SubcategoryRow[] = []
  for (const [primary, secondaries] of Object.entries(tree)) {
    for (const name of Object.keys(secondaries)) {
      if (name === RESERVED_SECONDARY) continue
      rows.push({ id: id--, primary_name: primary, name, sort: rows.length, origin, editable: false })
    }
  }
  return rows
}

function uniqueBy<T>(rows: T[], key: (row: T) => string): T[] {
  const seen = new Set<string>()
  return rows.filter(row => {
    const k = key(row)
    if (seen.has(k)) return false
    seen.add(k)
    return true
  })
}

/** 文件里的分类没有数据库 id，用连续负数做稳定 React key；页面上的操作会拒绝负数 id */
function withSeedIds<T extends { id: number }>(rows: T[]): T[] {
  return rows.map((r, i) => ({ ...r, id: -(i + 1) }))
}

function dbCategories(db: any): CategoryRow[] {
  const rows = db.exec(
    `SELECT id, name, sort, origin FROM categories
      WHERE COALESCE(origin, 'system') = 'user' ORDER BY sort, id`,
  ) as Omit<CategoryRow, 'editable'>[]
  return rows.map(r => ({ ...r, id: Number(r.id), sort: Number(r.sort) || 0, editable: true }))
}

function dbSubcategories(db: any): SubcategoryRow[] {
  const rows = db.exec(
    `SELECT id, primary_name, name, sort, origin FROM subcategories
      WHERE COALESCE(origin, 'system') = 'user' ORDER BY primary_name, sort, id`,
  ) as Omit<SubcategoryRow, 'editable'>[]
  return rows.map(r => ({
    ...r,
    id: Number(r.id),
    sort: Number(r.sort) || 0,
    editable: true,
  }))
}

async function seedNames(): Promise<{ categories: Set<string>; subcategories: Set<string> }> {
  const seeds = await loadSeeds()
  const categories = new Set(Object.keys(seeds.keywords))
  const subcategories = new Set<string>()
  for (const [primary, secondaries] of Object.entries(seeds.keywords)) {
    for (const name of Object.keys(secondaries)) {
      if (name !== RESERVED_SECONDARY) subcategories.add(`${primary}/${name}`)
    }
  }
  return { categories, subcategories }
}

function fileManagedError(kind: string): Error {
  return new Error(`${kind}来自分类文件，请在本地用户分类文件中修改`)
}

export async function listCategories(): Promise<CategoryRow[]> {
  const db = await getDB()
  const seeds = await loadSeeds()
  return uniqueBy(
    [
      ...withSeedIds([
        ...treeCategories(seeds.systemKeywords, 'system'),
        ...treeCategories(seeds.userKeywords, 'user'),
      ]),
      ...dbCategories(db.db),
    ],
    r => r.name,
  )
}

export async function listAllSubcategories(): Promise<SubcategoryRow[]> {
  const db = await getDB()
  const seeds = await loadSeeds()
  return uniqueBy(
    [
      ...withSeedIds([
        ...treeSubcategories(seeds.systemKeywords, 'system'),
        ...treeSubcategories(seeds.userKeywords, 'user'),
      ]),
      ...dbSubcategories(db.db),
    ],
    r => `${r.primary_name}/${r.name}`,
  )
}

export async function listSubcategories(primary: string): Promise<SubcategoryRow[]> {
  return (await listAllSubcategories()).filter(r => r.primary_name === primary)
}

export async function addCategory(name: string): Promise<void> {
  const clean = String(name || '').trim()
  if (!clean || (await seedNames()).categories.has(clean)) return
  const db = await getDB()
  db.run(
    'INSERT OR IGNORE INTO categories(name, sort, origin) VALUES (?, (SELECT COALESCE(MAX(sort),0)+1 FROM categories), ?)',
    [clean, 'user'],
  )
  await db.save()
}

/** 改名：级联更新该一级下的二级、关键词路径、历史流水 */
export async function renameCategory(oldName: string, newName: string): Promise<void> {
  const clean = String(newName || '').trim()
  if (!clean || clean === oldName) return
  if ((await seedNames()).categories.has(oldName)) throw fileManagedError('一级分类')
  const db = await getDB()
  db.run('UPDATE categories SET name = ? WHERE name = ?', [clean, oldName])
  db.run('UPDATE subcategories SET primary_name = ? WHERE primary_name = ?', [clean, oldName])
  db.run(
    `UPDATE category_keywords
        SET category = ? || substr(category, instr(category, '/'))
      WHERE category = ? OR category LIKE ? || '/%'`,
    [clean, oldName, oldName],
  )
  db.run('UPDATE ledger_entries SET category = ? WHERE category = ?', [clean, oldName])
  await db.save()
}

/** 删除：关键字一并删除，历史流水归入「未分类」 */
export async function deleteCategory(name: string): Promise<void> {
  if ((await seedNames()).categories.has(name)) throw fileManagedError('一级分类')
  const db = await getDB()
  db.run('DELETE FROM categories WHERE name = ?', [name])
  db.run('DELETE FROM subcategories WHERE primary_name = ?', [name])
  db.run(`DELETE FROM category_keywords WHERE category = ? OR category LIKE ? || '/%'`, [name, name])
  db.run(`UPDATE ledger_entries SET category = ?, subcategory = '' WHERE category = ?`, [UNCATEGORIZED, name])
  await db.save()
}

export async function addSubcategory(primary: string, name: string): Promise<void> {
  const clean = String(name || '').trim()
  if (!clean || clean === RESERVED_SECONDARY) return
  if ((await seedNames()).subcategories.has(`${primary}/${clean}`)) return
  const db = await getDB()
  db.run(
    'INSERT OR IGNORE INTO subcategories(primary_name, name, sort, origin) VALUES (?, ?, (SELECT COALESCE(MAX(sort),0)+1 FROM subcategories WHERE primary_name = ?), ?)',
    [primary, clean, primary, 'user'],
  )
  await db.save()
}

/** 二级改名：级联更新关键词与历史流水 */
export async function renameSubcategory(primary: string, oldName: string, newName: string): Promise<void> {
  const clean = String(newName || '').trim()
  if (!clean || clean === oldName) return
  if ((await seedNames()).subcategories.has(`${primary}/${oldName}`)) throw fileManagedError('二级分类')
  const db = await getDB()
  db.run('UPDATE subcategories SET name = ? WHERE primary_name = ? AND name = ?', [clean, primary, oldName])
  db.run('UPDATE category_keywords SET category = ? WHERE category = ?', [
    `${primary}/${clean}`,
    `${primary}/${oldName}`,
  ])
  db.run('UPDATE ledger_entries SET subcategory = ? WHERE category = ? AND subcategory = ?', [
    clean,
    primary,
    oldName,
  ])
  await db.save()
}

/** 删除二级：关键词删除，历史流水回到该一级的「未分类」 */
export async function deleteSubcategory(primary: string, name: string): Promise<void> {
  if ((await seedNames()).subcategories.has(`${primary}/${name}`)) throw fileManagedError('二级分类')
  const db = await getDB()
  db.run('DELETE FROM subcategories WHERE primary_name = ? AND name = ?', [primary, name])
  db.run('DELETE FROM category_keywords WHERE category = ?', [`${primary}/${name}`])
  db.run('UPDATE ledger_entries SET subcategory = ? WHERE category = ? AND subcategory = ?', [
    RESERVED_SECONDARY,
    primary,
    name,
  ])
  await db.save()
}
