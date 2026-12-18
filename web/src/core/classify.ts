// 分类引擎 —— 等价 Python core/classify.py
// 规则来源：数据库 category_keywords / family_accounts（白名单；规则页维护的就是这两张表）
// 分类唯一来源：数据库里的关键词 + seeds/keywords.json（平台原分类已并入关键词）

import type { ParsedRow } from './parsers/detect'
import { loadSeeds, type SettlementSeeds } from './taxonomy'
import { applySettlement, isSettlementRole, DEFAULT_SETTLEMENT_CONFIG } from './parsers/shared/settlement'
import { FALLBACK_PRIMARY, RESERVED_SECONDARY, UNCATEGORIZED } from './constants'
import { getDB } from './storage'
import { logChange } from './audit'
import type { LedgerEntry } from './types'

export interface RuleKeyword {
  path: string                    // "一级/二级" 或 "其他"
  word: string                    // 已去掉 ~ 前缀的干净词
  origin: 'system' | 'user'
  weak: boolean                   // ~ 前缀：只在强关键词全都没命中时启用
  primarySort: number             // 一级分类 sort：同分时按它裁决
  secondarySort: number           // 二级分类 sort
  keywordSort: number             // 关键词在分类内的 sort
  id: number                      // 最终兜底：先播种的优先
}

function splitPath(path: string): [string, string] {
  const i = path.indexOf('/')
  return i >= 0 ? [path.slice(0, i), path.slice(i + 1)] : [path, RESERVED_SECONDARY]
}

// 弱兜底词前缀：写在 seeds/keywords.json 里，如 "~转账"
export const WEAK_PREFIX = '~'
export function isWeakKeyword(word: string): boolean {
  return word.startsWith(WEAK_PREFIX)
}
export function stripWeakKeyword(word: string): string {
  const trimmed = word.trim()
  return isWeakKeyword(trimmed) ? trimmed.slice(WEAK_PREFIX.length) : trimmed
}

export interface Rules {
  keywords: RuleKeyword[]
  whitelist: Set<string>
  channels: Set<string>
  categories: Set<string>
  settlement: SettlementSeeds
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
    `SELECT category, word, origin, sort, id FROM category_keywords
      WHERE COALESCE(origin, 'system') != 'hidden'
      ORDER BY category, sort, id`,
  ) as { category: string; word: string; origin: string; sort: number; id: number }[]
  const whitelistRows = db.exec('SELECT name FROM family_accounts') as { name: string }[]
  const catRows = db.exec('SELECT name, sort FROM categories ORDER BY sort, id') as {
    name: string; sort: number
  }[]
  const subRows = db.exec('SELECT primary_name, name, sort FROM subcategories') as {
    primary_name: string; name: string; sort: number
  }[]
  const catSort = new Map(catRows.map(r => [r.name, Number(r.sort) || 0]))
  const subSort = new Map(
    subRows.map(r => [`${r.primary_name}/${r.name}`, Number(r.sort) || 0]),
  )
  return {
    keywords: kw
      .filter(r => stripWeakKeyword(r.word))
      .map(r => {
        const path = r.category || UNCATEGORIZED
        const [primary, secondary] = splitPath(path)
        return {
          path,
          word: stripWeakKeyword(r.word),
          origin: r.origin === 'user' ? 'user' : 'system',
          weak: isWeakKeyword(r.word.trim()),
          primarySort: catSort.get(primary) ?? Number.MAX_SAFE_INTEGER,
          secondarySort: subSort.get(`${primary}/${secondary}`) ?? 0,
          keywordSort: Number(r.sort) || 0,
          id: Number(r.id) || 0,
        }
      }),
    whitelist: new Set(whitelistRows.map(r => r.name).filter(Boolean)),
    channels: seeds.channels,
    categories: new Set(catRows.map(r => r.name)),
    settlement: {
      ...(seeds.settlement?.consumeRepay?.length ? seeds.settlement : DEFAULT_SETTLEMENT_CONFIG),
      // 老用户词库可能没有 assetTransfer 列，单独兜底，避免整份词库被默认值替换
      assetTransfer: seeds.settlement?.assetTransfer?.length
        ? seeds.settlement.assetTransfer
        : DEFAULT_SETTLEMENT_CONFIG.assetTransfer,
    },
  }
}

interface KeywordHit {
  path: string
  word: string
  origin: 'system' | 'user'
  length: number
  primarySort: number
  secondarySort: number
  keywordSort: number
  id: number
}

// Python: KeywordHit.score → (length + bonus, length)
function score(h: KeywordHit): number {
  const bonus = h.origin === 'user' ? 2 : 0
  return (h.length + bonus) * 10000 + h.length
}

/** 同分时用用户维护的分类顺序裁决，而不是数据库里一级名称的字符串顺序 */
function betterHit(a: KeywordHit, b: KeywordHit | null): KeywordHit {
  if (!b) return a
  const sa = score(a)
  const sb = score(b)
  if (sa !== sb) return sa > sb ? a : b
  if (a.primarySort !== b.primarySort) return a.primarySort < b.primarySort ? a : b
  if (a.secondarySort !== b.secondarySort) return a.secondarySort < b.secondarySort ? a : b
  if (a.keywordSort !== b.keywordSort) return a.keywordSort < b.keywordSort ? a : b
  return a.id < b.id ? a : b
}

/** 在指定层级里找最长命中词；weak=false 强关键词，weak=true 兜底词 */
function findBestHit(text: string, rules: Rules, weak: boolean, major: MajorClass): KeywordHit | null {
  let best: KeywordHit | null = null
  for (const k of rules.keywords) {
    if (k.weak !== weak) continue
    // A2：候选词先按大类过滤，收入行不扫支出词，支出行不扫收入词
    if (!matchesMajor(primaryOf(k.path), major)) continue
    if (!k.word || rules.channels.has(k.word)) continue
    if (!text.includes(k.word)) continue
    const hit: KeywordHit = {
      path: k.path,
      word: k.word,
      origin: k.origin,
      length: k.word.length,
      primarySort: k.primarySort,
      secondarySort: k.secondarySort,
      keywordSort: k.keywordSort,
      id: k.id,
    }
    best = betterHit(hit, best)
  }
  return best
}

/**
 * 分层匹配：
 * ① 强关键词（具体词）先扫，命中即定分类；
 * ② 强关键词全空才扫 ~ 弱兜底词；
 * ③ 都没有才落到「其他」。
 * 二级缺省落到该一级的「未分类」桶。
 */
function pickTaxonomy(
  text: string,
  rules: Rules,
  major: MajorClass,
): { primary: string; secondary: string; hit: boolean } {
  const valid = (primary: string, secondary: string) => {
    if (!primary || !rules.categories.has(primary)) return { ...fallback(rules), hit: false }
    return { primary, secondary: secondary || RESERVED_SECONDARY, hit: true }
  }

  const best = findBestHit(text, rules, false, major) ?? findBestHit(text, rules, true, major)
  if (best) {
    const idx = best.path.indexOf('/')
    if (idx >= 0) return valid(best.path.slice(0, idx), best.path.slice(idx + 1))
    return valid(best.path, RESERVED_SECONDARY)
  }
  return { ...fallback(rules), hit: false }
}

/** 未命中兜底：有「其他」一级就归到 其他/未分类，否则退回保留值「未分类」 */
function fallback(rules: Rules): { primary: string; secondary: string } {
  if (rules.categories.has(FALLBACK_PRIMARY)) {
    return { primary: FALLBACK_PRIMARY, secondary: RESERVED_SECONDARY }
  }
  return { primary: UNCATEGORIZED, secondary: '' }
}

// ===== 大类闸门（ARCHITECTURE.md §5.2）=====
// direction 三值即资金流向；是否计入、退款角色见 counting.ts。分类层只读大类，不改方向。
export type Flow = 'income' | 'expense' | 'neutral'
export type MajorClass = 'INCOME' | 'EXPENSE' | 'IGNORE'

type FlowInput = Pick<ParsedRow, 'direction' | 'amount' | 'raw_json'>

/** 资金流向三大类。退款行方向是 income，但作为支出冲减归 EXPENSE 侧选词。 */
export function flowOf(row: FlowInput): Flow {
  const raw = (row.raw_json || {}) as Record<string, unknown>
  if (raw.__refund_role === 'refund') return 'expense'
  if (row.direction === 'neutral') return 'neutral'
  return row.direction === 'income' ? 'income' : 'expense'
}

/** 分类层唯一入口：大类定死后才允许选词 */
export function majorClassOf(row: FlowInput): MajorClass {
  const flow = flowOf(row)
  return flow === 'income' ? 'INCOME' : flow === 'expense' ? 'EXPENSE' : 'IGNORE'
}

/** A2：一级分类归哪个大类。收入所得及名称含「收入」的自定义一级都算收入侧。 */
function isIncomePrimary(primary: string): boolean {
  return primary === '收入所得' || primary.includes('收入')
}

function primaryOf(path: string): string {
  const i = path.indexOf('/')
  return i >= 0 ? path.slice(0, i) : path
}

/** 一级分类是否属于该大类。词库过滤与闸门兜底共用同一套口径。 */
function matchesMajor(primary: string, major: MajorClass): boolean {
  const income = isIncomePrimary(primary)
  if (major === 'INCOME') return income
  if (major === 'EXPENSE') return !income
  return false
}

/** 按大类兜底：收入落收入所得，支出保持日常购物 */
function fallbackForMajor(rules: Rules, major: MajorClass): { primary: string; secondary: string } {
  if (major === 'INCOME' && rules.categories.has('收入所得')) {
    return { primary: '收入所得', secondary: RESERVED_SECONDARY }
  }
  return fallback(rules)
}

/** 单条分类 —— 大类闸门 → 大类内选词（ARCHITECTURE.md §5.2 A1） */
export function classifyRow(row: ParsedRow, rules: Rules): ParsedRow {
  // 1. 大类闸门：不计收支行不参与分类。direction 写入路径保持原样（B 阶段才收敛）。
  const major = majorClassOf(row)
  if (major === 'IGNORE') {
    row.category = 'ignore'
    row.subcategory = ''
    row.raw_json.__classify_ignored_by = 'status'
    return row
  }

  // 2. 消费信贷清偿（阶段一，只看本行文本）：信用卡/花呗/白条/月付还款 → 不计收支；
  //    房贷/车贷由词库 keep 豁免，继续走正常分类照常计入。方向保持 expense 事实。
  //    首次命中或重算时已生效，都直接结束分类，不让关键词树把 ignore 改回去。
  applySettlement(row, rules.settlement)
  if (isSettlementRole(row.raw_json)) return row

  // 3. 白名单 → 不计收支（内部往来不计收支，导入时留原因）
  if (row.counterparty && rules.whitelist.has(row.counterparty)) {
    row.direction = 'neutral'
    row.category = 'ignore'
    row.subcategory = ''
    row.raw_json.__classify_ignored_by = 'family'
    return row
  }

  // 3. 关键词扫描（A2：候选词按大类限定，关键词表结构不变）
  const text = `${row.counterparty}_${row.description}_${row.raw_category}`
  const pick = pickTaxonomy(text, rules, major)
  let { primary, secondary } = pick

  // 4. 大类闸门兜底：未命中，或命中词跨大类（收入掉进支出类 / 退款掉进收入所得），
  //    一律回到本大类兜底。退款是支出冲减，绝不是收入（否则支出报表出现大额负数）。
  if (!pick.hit || !matchesMajor(primary, major)) {
    ;({ primary, secondary } = fallbackForMajor(rules, major))
  }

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

/**
 * 重算方向：三值模型下方向是账单事实，重算不改方向、只重算分类。
 * 人工标记（neutral/expense/income）为最高优先；其余沿用库内 direction。
 */
function rebuildDirection(entry: LedgerEntry, raw: Record<string, unknown>): ParsedRow['direction'] {
  const manual = raw.__manual_mark as { direction?: string } | undefined
  if (manual && typeof manual === 'object') {
    const d = String(manual.direction || '')
    if (d === 'neutral' || d === 'expense' || d === 'income') return d
  }
  return entry.direction === 'income' || entry.direction === 'neutral' ? entry.direction : 'expense'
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
      funding_source: (raw.__funding_source as import('./funding').FundingSource) ?? null,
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
    const inWhitelist = rules.whitelist.has(entry.counterparty || '')
    const nowIgnored = newCat === 'ignore'
    const wasIgnored = oldCat === 'ignore'
    logChange(db, {
      action: nowIgnored && inWhitelist ? 'family_ignore' : 'reclassify',
      entry,
      before: { direction: oldDir, amount: Number(entry.amount), category: oldCat, subcategory: oldSub },
      after: { direction: newDir, amount: Number(entry.amount), category: newCat, subcategory: newSub },
      reason: inWhitelist && nowIgnored
        ? '白名单命中，按规则忽略，不计入收支'
        : '按规则重新分类',
      detail: JSON.stringify({ source: 'reclassify' }),
    })
    if (!wasIgnored && nowIgnored) newlyIgnored++
    if (wasIgnored && !nowIgnored) restored++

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
