// 分类引擎 —— 等价 Python core/classify.py
// 规则来源：数据库 category_keywords / family_accounts（规则页维护的就是这两张表）
// 平台映射、渠道仍来自 seeds/*.json（固定体系，不需要用户维护）

import type { ParsedRow } from './parsers/detect'
import { shouldIgnore } from './parsers/spec'
import { loadSeeds } from './taxonomy'
import { FALLBACK_PRIMARY, RESERVED_SECONDARY, UNCATEGORIZED } from './constants'
import { getDB } from './storage'
import type { LedgerEntry } from './types'

export interface RuleKeyword {
  path: string                    // "一级/二级" 或 "其他"
  word: string
  origin: 'system' | 'user'
}

export interface Rules {
  keywords: RuleKeyword[]
  family: Set<string>
  channels: Set<string>
  categories: Set<string>
  platformMap: Record<string, Record<string, string>>
}

export interface ClassifyInput {
  rows: ParsedRow[]
  owner: string
}

export interface ClassifyResult {
  classified: ParsedRow[]
  summary: { total: number; skipped: number; new: number }
}

/** 从数据库加载当前生效的规则（每次调用都重新读，保证规则页改完立即生效） */
export async function loadRules(): Promise<Rules> {
  const seeds = await loadSeeds()
  const db = await getDB()
  const kw = db.exec(
    `SELECT category, word, origin FROM category_keywords
      WHERE COALESCE(origin, 'system') != 'hidden'
      ORDER BY category, sort, id`,
  ) as { category: string; word: string; origin: string }[]
  const fam = db.exec('SELECT name FROM family_accounts') as { name: string }[]
  const cats = db.exec('SELECT name FROM categories') as { name: string }[]
  return {
    keywords: kw
      .filter(r => r.word)
      .map(r => ({
        path: r.category || UNCATEGORIZED,
        word: r.word,
        origin: r.origin === 'user' ? 'user' : 'system',
      })),
    family: new Set(fam.map(r => r.name).filter(Boolean)),
    channels: seeds.channels,
    categories: new Set(cats.map(r => r.name)),
    platformMap: seeds.platformMap,
  }
}

interface KeywordHit {
  path: string
  word: string
  origin: 'system' | 'user'
  length: number
}

// Python: KeywordHit.score → (length + bonus, length)
function score(h: KeywordHit): number {
  const bonus = h.origin === 'user' ? 2 : 0
  return (h.length + bonus) * 10000 + h.length
}

/** 最长匹配决定 (一级, 二级)，二级缺省落到该一级的「未分类」桶 */
function pickTaxonomy(
  text: string,
  rules: Rules,
  mappedPrimary = '',
  channelDefault = '',
): { primary: string; secondary: string } {
  const valid = (primary: string, secondary: string) => {
    if (!primary || !rules.categories.has(primary)) return fallback(rules)
    return { primary, secondary: secondary || RESERVED_SECONDARY }
  }

  let best: KeywordHit | null = null
  for (const k of rules.keywords) {
    if (!k.word || rules.channels.has(k.word)) continue
    if (!text.includes(k.word)) continue
    const hit: KeywordHit = { path: k.path, word: k.word, origin: k.origin, length: k.word.length }
    if (!best || score(hit) > score(best)) best = hit
  }
  if (best) {
    const idx = best.path.indexOf('/')
    if (idx >= 0) return valid(best.path.slice(0, idx), best.path.slice(idx + 1))
    return valid(best.path, RESERVED_SECONDARY)
  }
  // 兜底：平台原分类 / 渠道默认 → 一级，二级为「未分类」
  const primary = mappedPrimary || channelDefault
  if (primary) return valid(primary, RESERVED_SECONDARY)
  return fallback(rules)
}

/** 未命中兜底：有「其他」一级就归到 其他/未分类，否则退回保留值「未分类」 */
function fallback(rules: Rules): { primary: string; secondary: string } {
  if (rules.categories.has(FALLBACK_PRIMARY)) {
    return { primary: FALLBACK_PRIMARY, secondary: RESERVED_SECONDARY }
  }
  return { primary: UNCATEGORIZED, secondary: '' }
}

// 与 Python core/taxonomy.py 的 CHANNEL_FALLBACKS 保持一致
const CHANNEL_FALLBACKS: [string, string][] = [
  ['拼多多', '衣食消费'], ['淘宝闪购', '衣食消费'], ['淘宝', '衣食消费'],
  ['天猫', '衣食消费'], ['闲鱼', '资债杂项'], ['京东商城', '衣食消费'],
  ['京东', '衣食消费'], ['美团', '衣食消费'], ['饿了么', '衣食消费'],
  ['大众点评', '衣食消费'],
]

/** 单条分类 —— 等价 Python classify_row */
export function classifyRow(row: ParsedRow, rules: Rules): ParsedRow {
  // 1. 方向已是 ignore
  if (row.direction === 'ignore') {
    row.category = 'ignore'
    row.subcategory = ''
    return row
  }

  // 2. 家庭名单 → ignore
  if (row.counterparty && rules.family.has(row.counterparty)) {
    row.direction = 'ignore'
    row.category = 'ignore'
    row.subcategory = ''
    return row
  }

  // 3. 平台原分类兜底
  const mappedPrimary = rules.platformMap[row.source]?.[row.raw_category] ?? ''
  const channelDefault = CHANNEL_FALLBACKS.find(([k]) => (row.counterparty || '').includes(k))?.[1] ?? ''

  // 4. 关键词扫描
  const text = `${row.counterparty}_${row.description}_${row.raw_category}`
  const { primary, secondary } = pickTaxonomy(text, rules, mappedPrimary, channelDefault)

  row.category = primary
  row.subcategory = secondary
  return row
}

/** 批量分类（导入时使用）—— 等价 Python classify_rows */
export async function classifyRows(input: ClassifyInput): Promise<ClassifyResult> {
  const rules = await loadRules()
  let skipped = 0
  let newCount = 0
  for (const row of input.rows) {
    // skip empty
    if (!row.counterparty && !row.description && !row.amount) { skipped++; continue }
    if (row.category) continue // 已分类过
    classifyRow(row, rules)
    newCount++
  }
  return { classified: input.rows, summary: { total: input.rows.length, skipped, new: newCount } }
}

// ===== 重新应用规则（历史流水重算）=====

export interface ReclassifyChange {
  id: number
  occurred_at: string
  source: string
  counterparty: string
  description: string
  old_category: string
  new_category: string
  old_subcategory: string
  new_subcategory: string
  old_direction: string
  new_direction: string
}

export interface ReclassifyResult {
  scanned: number
  updated: number
  newly_ignored: number
  restored: number
  changes: ReclassifyChange[]
}

/** 从原始列重建方向 —— 等价 Python _parsed_from_entry */
function rebuildDirection(entry: LedgerEntry, raw: Record<string, unknown>): ParsedRow['direction'] {
  const rawDir = String(raw['收/支'] ?? '')
  let direction: string
  if (rawDir === '支出') direction = 'expense'
  else if (rawDir === '收入') direction = 'income'
  else if (rawDir === '不计收支' || rawDir === '/' || rawDir === '转账') direction = 'transfer'
  else direction = 'unknown'

  if (direction === 'unknown') {
    // 原始列缺失时退回库里已有方向；原先是忽略/转账的无法判定，按支出处理
    direction = entry.direction === 'ignore' || entry.direction === 'transfer'
      ? 'expense'
      : (entry.direction || 'expense')
  }
  const status = String(raw['交易状态'] ?? raw['当前状态'] ?? entry.status ?? '')
  if (shouldIgnore(status, direction, Number(entry.amount) || 0)) return 'ignore'
  return direction as ParsedRow['direction']
}

/**
 * 一键重算：用当前规则重新分类全部历史流水，只写入真正变化的行。
 * 返回统计与变更明细，供 UI 展示。
 */
export async function reclassifyAll(): Promise<ReclassifyResult> {
  const db = await getDB()
  const rules = await loadRules()
  const entries = db.exec('SELECT * FROM ledger_entries') as LedgerEntry[]
  const changes: ReclassifyChange[] = []
  let newlyIgnored = 0
  let restored = 0

  for (const entry of entries) {
    let raw: Record<string, unknown> = {}
    try {
      const parsed = JSON.parse(entry.raw_json || '{}')
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) raw = parsed
    } catch { /* 原始列损坏时按字段重算 */ }

    const row: ParsedRow = {
      occurred_at: entry.occurred_at,
      amount: Number(entry.amount) || 0,
      direction: rebuildDirection(entry, raw),
      source: entry.source,
      counterparty: entry.counterparty || '',
      description: entry.description || '',
      raw_category: entry.raw_category || '',
      category: '',
      subcategory: '',
      payment_method: entry.payment_method || '',
      status: entry.status || '',
      order_id: entry.order_id || '',
      raw_json: raw as Record<string, unknown>,
      fingerprint: () => entry.fingerprint,
    }

    classifyRow(row, rules)

    const oldCat = entry.category || ''
    const oldSub = entry.subcategory || ''
    const oldDir = entry.direction || ''
    const newCat = row.category || ''
    const newSub = row.subcategory || ''
    const newDir = row.direction || ''

    if (oldCat === newCat && oldSub === newSub && oldDir === newDir) continue

    db.run(
      'UPDATE ledger_entries SET category = ?, subcategory = ?, direction = ? WHERE id = ?',
      [newCat, newSub, newDir, entry.id],
    )
    if (oldDir !== 'ignore' && newDir === 'ignore') newlyIgnored++
    if (oldDir === 'ignore' && newDir !== 'ignore') restored++

    changes.push({
      id: entry.id,
      occurred_at: entry.occurred_at,
      source: entry.source,
      counterparty: entry.counterparty || '',
      description: entry.description || '',
      old_category: oldCat,
      new_category: newCat,
      old_subcategory: oldSub,
      new_subcategory: newSub,
      old_direction: oldDir,
      new_direction: newDir,
    })
  }

  if (changes.length) await db.save()

  return { scanned: entries.length, updated: changes.length, newly_ignored: newlyIgnored, restored, changes }
}
