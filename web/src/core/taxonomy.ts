// 分类种子：系统级只读 + 用户级本地私有（keywords.user.json）
// - keywords.json：仓库内系统基线，保持原有内容
// - keywords.user.json：本地私有覆盖，被 .gitignore 排除，不进仓库 / 不上传
// - 页面展示与分类匹配：两者合并，用户文件里的新增项排在系统项之后

export type KeywordTree = Record<string, Record<string, string[]>>

export interface Seeds {
  /** 系统 + 用户合并后的最终分类树（页面展示 / 分类匹配使用） */
  keywords: KeywordTree
  /** 仅系统级，保持 keywords.json 原样 */
  systemKeywords: KeywordTree
  /** 仅用户级，来自本地 keywords.user.json；不存在时为空 */
  userKeywords: KeywordTree
  channels: Set<string>
  familyAccounts: string[]
}

export interface FlatKeyword {
  category: string          // 一级/二级
  word: string              // 原样保留 ~ 弱词前缀
  origin: 'system' | 'user'
  sort: number              // 合并后的稳定顺序
}

let _cached: Seeds | null = null

/** 把旧格式（一级 -> 词数组）统一成「一级 -> 二级 -> 词数组」 */
export function normalizeKeywordTree(input: unknown): KeywordTree {
  const out: KeywordTree = {}
  if (!input || typeof input !== 'object' || Array.isArray(input)) return out
  for (const [primary, value] of Object.entries(input as Record<string, unknown>)) {
    const name = String(primary || '').trim()
    if (!name) continue
    const secondaryMap: Record<string, string[]> = {}
    if (Array.isArray(value)) {
      secondaryMap['未分类'] = value.map(String)
    } else if (value && typeof value === 'object') {
      for (const [secondary, words] of Object.entries(value as Record<string, unknown>)) {
        const sub = String(secondary || '未分类').trim() || '未分类'
        secondaryMap[sub] = Array.isArray(words) ? words.map(String) : []
      }
    }
    out[name] = secondaryMap
  }
  return out
}

/** 用户级树合并进系统级树：系统项原样保留，用户新增项追加；词按精确值去重 */
export function mergeKeywordTrees(system: KeywordTree, user: KeywordTree): KeywordTree {
  const out: KeywordTree = {}
  for (const [primary, secondaries] of Object.entries(system)) {
    out[primary] = {}
    for (const [secondary, words] of Object.entries(secondaries)) {
      out[primary][secondary] = [...new Set(words.filter(Boolean))]
    }
  }
  for (const [primary, secondaries] of Object.entries(user)) {
    if (!out[primary]) out[primary] = {}
    for (const [secondary, words] of Object.entries(secondaries)) {
      const target = out[primary][secondary] ?? (out[primary][secondary] = [])
      for (const word of words) {
        if (word && !target.includes(word)) target.push(word)
      }
    }
  }
  return out
}

/** 按树顺序展开关键词，供规则页和分类引擎共用 */
export function flattenKeywordTree(tree: KeywordTree, origin: 'system' | 'user'): FlatKeyword[] {
  const rows: FlatKeyword[] = []
  let sort = 0
  for (const [primary, secondaries] of Object.entries(tree)) {
    for (const [secondary, words] of Object.entries(secondaries)) {
      for (const word of words) {
        const clean = String(word || '').trim()
        if (!clean) continue
        rows.push({
          category: `${primary}/${secondary || '未分类'}`,
          word: clean,
          origin,
          sort: sort++,
        })
      }
    }
  }
  return rows
}

async function fetchJson(url: string): Promise<unknown | null> {
  const res = await fetch(url)
  if (res.status === 404) return null
  if (!res.ok) throw new Error(`加载 ${url} 失败：HTTP ${res.status}`)
  return res.json()
}

export async function loadSeeds(): Promise<Seeds> {
  if (_cached) return _cached
  const [kws, userKws, chans, fams] = await Promise.all([
    fetchJson('/seeds/keywords.json'),
    fetchJson('/seeds/keywords.user.json'),
    fetchJson('/seeds/channels.json'),
    fetchJson('/seeds/family_accounts.json'),
  ])
  const systemKeywords = normalizeKeywordTree(kws)
  const userKeywords = normalizeKeywordTree(userKws ?? {})
  _cached = {
    keywords: mergeKeywordTrees(systemKeywords, userKeywords),
    systemKeywords,
    userKeywords,
    channels: new Set((chans as string[] | null) ?? []),
    familyAccounts: (fams as string[] | null) ?? [],
  }
  return _cached
}
