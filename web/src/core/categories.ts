// 一级 / 二级分类的增删改（级联更新关键词与历史流水）

import { getDB } from './storage'
import { RESERVED_SECONDARY, UNCATEGORIZED } from './constants'

export interface CategoryRow {
  id: number
  name: string
  sort: number
  origin: string
}

export interface SubcategoryRow {
  id: number
  primary_name: string
  name: string
  sort: number
  origin: string
}

export async function listCategories(): Promise<CategoryRow[]> {
  const db = await getDB()
  return db.exec('SELECT * FROM categories ORDER BY sort, id') as CategoryRow[]
}

export async function listSubcategories(primary: string): Promise<SubcategoryRow[]> {
  const db = await getDB()
  return db.exec(
    'SELECT * FROM subcategories WHERE primary_name = ? ORDER BY sort, id',
    [primary],
  ) as SubcategoryRow[]
}

export async function addCategory(name: string): Promise<void> {
  const db = await getDB()
  db.run(
    'INSERT OR IGNORE INTO categories(name, sort, origin) VALUES (?, (SELECT COALESCE(MAX(sort),0)+1 FROM categories), ?)',
    [name, 'user'],
  )
  await db.save()
}

/** 改名：级联更新该一级下的二级、关键词路径、历史流水分类 */
export async function renameCategory(oldName: string, newName: string): Promise<void> {
  const db = await getDB()
  db.run('UPDATE categories SET name = ? WHERE name = ?', [newName, oldName])
  db.run('UPDATE subcategories SET primary_name = ? WHERE primary_name = ?', [newName, oldName])
  db.run(
    `UPDATE category_keywords
        SET category = ? || substr(category, instr(category, '/'))
      WHERE category = ? OR category LIKE ? || '/%'`,
    [newName, oldName, oldName],
  )
  db.run('UPDATE ledger_entries SET category = ? WHERE category = ?', [newName, oldName])
  await db.save()
}

/** 删除：关键字一并删除，历史流水归入「未分类」 */
export async function deleteCategory(name: string): Promise<void> {
  const db = await getDB()
  db.run('DELETE FROM categories WHERE name = ?', [name])
  db.run('DELETE FROM subcategories WHERE primary_name = ?', [name])
  db.run(`DELETE FROM category_keywords WHERE category = ? OR category LIKE ? || '/%'`, [name, name])
  db.run(`UPDATE ledger_entries SET category = ?, subcategory = '' WHERE category = ?`, [UNCATEGORIZED, name])
  await db.save()
}

export async function addSubcategory(primary: string, name: string): Promise<void> {
  if (!name || name === RESERVED_SECONDARY) return
  const db = await getDB()
  db.run(
    'INSERT OR IGNORE INTO subcategories(primary_name, name, sort, origin) VALUES (?, ?, (SELECT COALESCE(MAX(sort),0)+1 FROM subcategories WHERE primary_name = ?), ?)',
    [primary, name, primary, 'user'],
  )
  await db.save()
}

/** 二级改名：级联更新关键词与历史流水 */
export async function renameSubcategory(primary: string, oldName: string, newName: string): Promise<void> {
  const db = await getDB()
  db.run('UPDATE subcategories SET name = ? WHERE primary_name = ? AND name = ?', [newName, primary, oldName])
  db.run('UPDATE category_keywords SET category = ? WHERE category = ?', [
    `${primary}/${newName}`,
    `${primary}/${oldName}`,
  ])
  db.run('UPDATE ledger_entries SET subcategory = ? WHERE category = ? AND subcategory = ?', [
    newName,
    primary,
    oldName,
  ])
  await db.save()
}

/** 删除二级：关键词删除，历史流水回到该一级的「未分类」 */
export async function deleteSubcategory(primary: string, name: string): Promise<void> {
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
