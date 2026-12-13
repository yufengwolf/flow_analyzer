// 播种 —— 首次启动时把系统关键词 / 家庭名单写进 DB
// 等价 Python core/seed.py

import { getDB } from './storage'
import { loadSeeds } from './taxonomy'

export async function ensureSeeded(): Promise<void> {
  const db = await getDB()
  const count = db.exec('SELECT COUNT(*) as c FROM category_keywords')[0]?.c ?? 0
  if (count > 0) return // 已播种过

  const seeds = await loadSeeds()

  // 1. family_accounts
  for (const name of seeds.familyAccounts) {
    db.run('INSERT OR IGNORE INTO family_accounts(name) VALUES (?)', [name])
  }

  // 2. category_keywords —— 把 subcategories.json 展平
  let sort = 0
  for (const [primary, subs] of Object.entries(seeds.subcategories)) {
    if (Array.isArray(subs)) {
      for (const w of subs) {
        sort++
        db.run('INSERT INTO category_keywords(category, word, origin, sort) VALUES (?, ?, ?, ?)',
          [primary, w, 'system', sort])
      }
      continue
    }
    for (const [secondary, words] of Object.entries(subs)) {
      const path = `${primary}/${secondary}`
      for (const w of words) {
        sort++
        db.run('INSERT INTO category_keywords(category, word, origin, sort) VALUES (?, ?, ?, ?)',
          [path, w, 'system', sort])
      }
    }
  }

  // 3. app_meta
  db.run('INSERT OR REPLACE INTO app_meta(key, value) VALUES (?, ?)', ['seeded_at', new Date().toISOString()])

  await db.save()
}
