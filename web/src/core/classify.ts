// 分类引擎 —— classify_rows / pick_taxonomy
// 等价 Python core/classify.py + core/taxonomy.py 的 pick_taxonomy
// 后续逐行对照实现

import type { ParsedRow } from './parsers/detect'
import { loadSeeds, FALLBACK_PRIMARY, FALLBACK_SECONDARY } from './taxonomy'

export interface ClassifyInput {
  rows: ParsedRow[]
  owner: string
}

export interface ClassifyResult {
  classified: ParsedRow[]
  summary: { total: number; skipped: number; new: number }
}

/** 关键词命中 */
interface KeywordHit {
  path: string          // "一级/二级" 或 "其他"
  word: string
  origin: 'system' | 'user'
  length: number
}

function score(h: KeywordHit): [number, number] {
  const bonus = h.origin === 'user' ? 2 : 0
  return [h.length + bonus, h.length]
}

/**
 * 最长匹配决定 (一级, 二级)，等价 Python pick_taxonomy
 */
function pickTaxonomy(
  text: string,
  taxonomy: Record<string, Record<string, string[]>>,
  channels: Set<string>,
  mappedPrimary = '',
  channelDefault = '',
): { primary: string; secondary: string } {
  const hits: KeywordHit[] = []

  for (const [primary, subs] of Object.entries(taxonomy)) {
    if (Array.isArray(subs)) {
      // 其他平路径
      for (const w of subs) {
        if (w && !channels.has(w) && text.includes(w)) {
          hits.push({ path: primary, word: w, origin: 'system', length: w.length })
        }
      }
      continue
    }
    for (const [secondary, words] of Object.entries(subs)) {
      for (const w of words) {
        if (w && !channels.has(w) && text.includes(w)) {
          hits.push({ path: `${primary}/${secondary}`, word: w, origin: 'system', length: w.length })
        }
      }
    }
  }

  if (hits.length) {
    const best = hits.reduce((a, b) => score(a) > score(b) ? a : b)
    if (best.path.includes('/')) {
      const [p, s] = best.path.split('/')
      return { primary: p, secondary: s }
    }
    return { primary: best.path, secondary: '' }
  }

  // 兜底
  const primary = mappedPrimary || channelDefault
  if (primary && FALLBACK_SECONDARY[primary]) {
    return { primary, secondary: FALLBACK_SECONDARY[primary] }
  }
  return { primary: FALLBACK_PRIMARY, secondary: '' }
}

/**
 * 单条分类 —— 等价 Python classify_row
 */
export function classifyRow(
  row: ParsedRow,
  taxonomy: Record<string, Record<string, string[]>>,
  channels: Set<string>,
  platformMap: Record<string, Record<string, string>>,
  familyNames: Set<string>,
): ParsedRow {
  // 1. 方向已是 ignore → 过
  if (row.direction === 'ignore') return row

  // 2. 家庭名单 → ignore
  if (familyNames.has(row.counterparty)) {
    row.direction = 'ignore'
    row.category = 'ignore'
    return row
  }

  // 3. 平台映射兜底（先用平台原分类 → 系统一级）
  const mappedPrimary = platformMap[row.source]?.[row.raw_category] ?? ''
  const channelDefault = Object.entries({
    '拼多多': '衣食消费', '淘宝闪购': '衣食消费', '淘宝': '衣食消费',
    '天猫': '衣食消费', '京东商城': '衣食消费', '京东': '衣食消费',
  } as Record<string, string>).find(([k]) => row.counterparty.includes(k))?.[1] ?? ''

  // 4. 关键词扫描
  const text = `${row.counterparty}_${row.description}_${row.raw_category}`
  const { primary, secondary } = pickTaxonomy(text, taxonomy, channels, mappedPrimary, channelDefault)

  row.category = primary
  row.subcategory = secondary

  return row
}

/**
 * 批量分类 —— 等价 Python classify_rows
 */
export async function classifyRows(input: ClassifyInput): Promise<ClassifyResult> {
  const seeds = await loadSeeds()
  let skipped = 0
  let newCount = 0
  for (const row of input.rows) {
    // skip empty
    if (!row.counterparty && !row.description && !row.amount) { skipped++; continue }
    if (row.category) continue // 已分类过
    classifyRow(row, seeds.subcategories as any, seeds.channels, seeds.platformMap, new Set(seeds.familyAccounts))
    newCount++
  }
  return { classified: input.rows, summary: { total: input.rows.length, skipped, new: newCount } }
}
