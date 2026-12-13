// 播种与迁移
// 1. 一级分类：首次播种 seeds/keywords.json 的键（顺序即显示顺序），之后完全由用户维护
// 2. 二级分类：默认只有「未分类」桶，其余由用户或 seeds 里的二级键决定
// 3. 系统关键词：按 seeds 里的「一级/二级」播种
// 4. 家庭名单：仅首次播种

import { getDB } from './storage'
import { loadSeeds } from './taxonomy'
import { RESERVED_SECONDARY } from './constants'
import { reclassifyAll } from './classify'

export async function ensureSeeded(): Promise<void> {
  const db = await getDB()
  const seeds = await loadSeeds()

  const meta = (key: string): string => {
    const rows = db.exec('SELECT value FROM app_meta WHERE key = ?', [key]) as { value: string }[]
    return rows[0]?.value ?? ''
  }
  const setMeta = (key: string, value: string) => {
    db.run('INSERT OR REPLACE INTO app_meta(key, value) VALUES (?, ?)', [key, value])
  }

  const firstRun = !meta('seeded_at')

  // 1. 一级分类：只在从未播种过时填充，来源是 keywords.json 的键，之后完全由用户维护
  const catCount = db.exec('SELECT COUNT(*) as c FROM categories')[0]?.c ?? 0
  if (!meta('categories_seeded') && catCount === 0) {
    Object.keys(seeds.keywords).forEach((name, i) => {
      db.run('INSERT OR IGNORE INTO categories(name, sort, origin) VALUES (?, ?, ?)', [name, i, 'system'])
    })
    setMeta('categories_seeded', new Date().toISOString())
  }

  // 2. 旧库一次性迁移：历史关键词路径统一到「未分类」；之后不再改写，避免冲掉自定义二级
  if (!meta('keyword_paths_migrated')) {
    db.run(
      `UPDATE category_keywords
          SET category = substr(category, 1, instr(category, '/') - 1) || '/' || ?
        WHERE origin = 'system' AND instr(category, '/') > 0`,
      [RESERVED_SECONDARY],
    )
    db.run(
      `UPDATE category_keywords SET category = category || '/' || ? WHERE instr(category, '/') = 0`,
      [RESERVED_SECONDARY],
    )
    setMeta('keyword_paths_migrated', new Date().toISOString())
  }
  // 系统关键词去重（同一路径下重复词只留一条）
  db.run(
    `DELETE FROM category_keywords
      WHERE origin = 'system'
        AND id NOT IN (SELECT MIN(id) FROM category_keywords GROUP BY category, word)`,
  )
  // 指向已不存在的一级（seeds 改名 / 删了一级）的系统关键词一并清掉
  db.run(
    `DELETE FROM category_keywords
      WHERE origin = 'system'
        AND (instr(category, '/') = 0
             OR substr(category, 1, instr(category, '/') - 1) NOT IN (SELECT name FROM categories))`,
  )

  // 3. 首次播种系统关键词（全部挂一级的未分类桶）
  if (firstRun) {
    let sort = 0
    for (const [primary, value] of Object.entries(seeds.keywords)) {
      const secondaries = Array.isArray(value) ? { [RESERVED_SECONDARY]: value } : value
      for (const [secondary, words] of Object.entries(secondaries)) {
        const sub = secondary || RESERVED_SECONDARY
        if (sub !== RESERVED_SECONDARY) {
          db.run(
            `INSERT OR IGNORE INTO subcategories(primary_name, name, sort, origin)
             VALUES (?, ?, (SELECT COALESCE(MAX(sort),0)+1 FROM subcategories WHERE primary_name = ?), 'system')`,
            [primary, sub, primary],
          )
        }
        for (const w of words) {
          sort++
          db.run('INSERT INTO category_keywords(category, word, origin, sort) VALUES (?, ?, ?, ?)', [
            `${primary}/${sub}`,
            w,
            'system',
            sort,
          ])
        }
      }
    }
  }

  // 3.5 增补迁移：seeds 新增的系统词补进已有库（只插缺失词，不覆盖用户词/排序）
  //     用版本号控制，保证每次 seeds 加词只跑一次、且老库无需手动重建就能生效
  const SYNC_VERSION = '20261213-jd-categories'
  if (meta('seed_words_sync') !== SYNC_VERSION) {
    let sort = (db.exec('SELECT COALESCE(MAX(sort),0) s FROM category_keywords')[0] as any)?.s || 0
    for (const [primary, value] of Object.entries(seeds.keywords)) {
      const secondaries = Array.isArray(value) ? { [RESERVED_SECONDARY]: value } : value
      for (const [secondary, words] of Object.entries(secondaries)) {
        const sub = secondary || RESERVED_SECONDARY
        for (const w of words) {
          const exists = db.exec('SELECT 1 FROM category_keywords WHERE category = ? AND word = ?', [`${primary}/${sub}`, w])
          if (!exists.length) {
            db.run('INSERT INTO category_keywords(category, word, origin, sort) VALUES (?, ?, ?, ?)', [`${primary}/${sub}`, w, 'system', ++sort])
          }
        }
      }
    }
    setMeta('seed_words_sync', SYNC_VERSION)
  }

  // 4. 用户自建关键词里的二级路径同步进 subcategories 表（幂等）
  db.run(
    `INSERT OR IGNORE INTO subcategories(primary_name, name, sort, origin)
     SELECT substr(category, 1, instr(category, '/') - 1),
            substr(category, instr(category, '/') + 1),
            0, 'user'
       FROM category_keywords
      WHERE instr(category, '/') > 0
        AND substr(category, instr(category, '/') + 1) <> ?`,
    [RESERVED_SECONDARY],
  )

  // 5. 家庭名单（仅首次）：种子已清空，不再预置「爸爸 / 妈妈」
  if (firstRun) {
    for (const name of seeds.familyAccounts) {
      db.run('INSERT OR IGNORE INTO family_accounts(name) VALUES (?)', [name])
    }
  }

  // 5.5 一次性迁移：移除老版本预置的默认成员；之后用户自己添加的同名成员不再被清理
  if (!meta('family_defaults_removed_v1')) {
    db.run(`DELETE FROM family_accounts WHERE name IN ('爸爸', '妈妈')`)
    setMeta('family_defaults_removed_v1', new Date().toISOString())
  }

  if (firstRun) setMeta('seeded_at', new Date().toISOString())

  await db.save()
}

/** 清空一级 / 二级 / 全部关键词，按 seeds/keywords.json 重建，并重算历史流水 */
export async function rebuildFromSeeds(): Promise<{ categories: number; reclassified: number }> {
  const db = await getDB()
  db.run('DELETE FROM category_keywords')
  db.run('DELETE FROM subcategories')
  db.run('DELETE FROM categories')
  db.run(`DELETE FROM app_meta WHERE key IN ('categories_seeded', 'seeded_at', 'keyword_paths_migrated')`)
  await db.save()
  await ensureSeeded()
  const result = await reclassifyAll()
  const rows = db.exec('SELECT COUNT(*) as c FROM categories') as { c: number }[]
  return { categories: rows[0]?.c ?? 0, reclassified: result.updated }
}
