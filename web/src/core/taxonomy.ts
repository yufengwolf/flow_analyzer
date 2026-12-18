// 种子数据 —— 从 /seeds/*.json 加载（Vite 会把根 seeds/ 自动拷贝到 public/seeds/）
// keywords.json / family_accounts.json 是仓库内的系统基线；对应的 *.user.json 是本地私有补充
// （被 .gitignore 排除，不进仓库 / 不上传）。加载时分别合并成同一棵分类树和同一份白名单，
// 之后和原来完全一样：播种进数据库，运行时一律以数据库为准，页面上照常增删改，导入导出照常包含。

type KeywordTree = Record<string, Record<string, string[]> | string[]>

export interface SettlementSeeds {
  consumeRepay: string[]
  assetTransfer: string[]
  keep: string[]
}

interface Seeds {
  // 一级 -> 二级 -> 关键词；默认关键词在「未分类」下，键顺序即一级显示顺序
  keywords: KeywordTree
  channels: Set<string>
  // 白名单：命中即忽略的对方名；系统基线在前，本地私有补充在后
  whitelist: string[]
  // 资金动作性质词库：消费信贷还款 / 资产形态转换 vs 房贷车贷保留项
  settlement: SettlementSeeds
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

/** 合并白名单：系统基线在前、本地补充在后，去重且不去改入参 */
export function mergeWhitelist(system: string[] | null | undefined, user: string[] | null | undefined): string[] {
  const out: string[] = []
  for (const raw of [...(system ?? []), ...(user ?? [])]) {
    const name = String(raw ?? '').trim()
    if (name && !out.includes(name)) out.push(name)
  }
  return out
}

/** 合并单个词表：系统在前、本地补充在后，去重去空 */
function mergeWords(system: unknown, user: unknown): string[] {
  return mergeWhitelist(
    Array.isArray(system) ? system as string[] : [],
    Array.isArray(user) ? user as string[] : [],
  )
}

/** 合并资金动作词库：系统基线 + 本地补充，三列各自并集 */
export function mergeSettlement(system: any, user: any): SettlementSeeds {
  return {
    consumeRepay: mergeWords(system?.consumeRepay, user?.consumeRepay),
    assetTransfer: mergeWords(system?.assetTransfer, user?.assetTransfer),
    keep: mergeWords(system?.keep, user?.keep),
  }
}

async function fetchJson(url: string): Promise<unknown | null> {
  const res = await fetch(url)
  if (res.status === 404) return null
  if (!res.ok) throw new Error(`加载 ${url} 失败：HTTP ${res.status}`)
  // 本地私有 *.user.json 未创建时，Vite dev / 多数静态托管会把缺失路径回退到 index.html
  // （HTTP 200 + text/html），此时 res.json() 会抛 Unexpected token '<'。按「未提供」处理。
  const text = await res.text()
  const trimmed = text.trim()
  if (!trimmed || trimmed.startsWith('<')) return null
  return JSON.parse(text)
}

export async function loadSeeds(): Promise<Seeds> {
  if (_cached) return _cached
  const [kws, userKws, chans, fams, userFams, stl, userStl] = await Promise.all([
    fetchJson('/seeds/keywords.json'),
    fetchJson('/seeds/keywords.user.json'),
    fetchJson('/seeds/channels.json'),
    fetchJson('/seeds/family_accounts.json'),
    fetchJson('/seeds/family_accounts.user.json'),
    fetchJson('/seeds/settlements.json'),
    fetchJson('/seeds/settlements.user.json'),
  ])
  _cached = {
    keywords: mergeKeywordTrees((kws ?? {}) as KeywordTree, (userKws ?? {}) as KeywordTree),
    channels: new Set((chans as string[] | null) ?? []),
    whitelist: mergeWhitelist(fams as string[] | null, userFams as string[] | null),
    settlement: mergeSettlement(stl, userStl),
  }
  return _cached
}
