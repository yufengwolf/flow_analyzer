// 种子数据 —— 从 /seeds/*.json 加载（Vite 会把根 seeds/ 自动拷贝到 public/seeds/）
// keywords.json 是仓库内的系统基线；keywords.user.json 是本地私有补充（被 .gitignore 排除，不进仓库 / 不上传）。
// 两者在加载时合并成同一棵分类树，之后和原来完全一样：首次运行播种进数据库，
// 运行时一律以数据库为准，页面上照常增删改，导入导出也照常包含这些分类。

type KeywordTree = Record<string, Record<string, string[]> | string[]>

interface Seeds {
  // 一级 -> 二级 -> 关键词；默认关键词在「未分类」下，键顺序即一级显示顺序
  keywords: KeywordTree
  channels: Set<string>
  familyAccounts: string[]
}

let _cached: Seeds | null = null

/** 把本地用户分类合并进系统分类：一级追加在后，同一路径下的词去重，不改写入参 */
export function mergeKeywordTrees(system: KeywordTree, user: KeywordTree): KeywordTree {
  const asMap = (v: Record<string, string[]> | string[]): Record<string, string[]> =>
    Array.isArray(v) ? { 未分类: v } : v

  const out: KeywordTree = {}
  for (const [primary, value] of Object.entries(system)) {
    const sub: Record<string, string[]> = {}
    for (const [name, words] of Object.entries(asMap(value))) sub[name] = [...words]
    out[primary] = sub
  }
  for (const [primary, value] of Object.entries(user)) {
    const target = (out[primary] ??= {}) as Record<string, string[]>
    for (const [name, words] of Object.entries(asMap(value))) {
      const list = (target[name] ??= [])
      for (const w of words) {
        if (w && !list.includes(w)) list.push(w)
      }
    }
  }
  return out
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
  _cached = {
    keywords: mergeKeywordTrees((kws ?? {}) as KeywordTree, (userKws ?? {}) as KeywordTree),
    channels: new Set((chans as string[] | null) ?? []),
    familyAccounts: (fams as string[] | null) ?? [],
  }
  return _cached
}
