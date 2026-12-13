// 种子数据 —— 从 /seeds/*.json 加载（Vite 会把根 seeds/ 自动拷贝到 public/seeds/）
// 注意：keywords 只作为首次播种来源；运行时分类体系以数据库为准。

interface Seeds {
  // 一级 -> 二级 -> 关键词；默认关键词都在「未分类」下，键顺序即一级显示顺序
  keywords: Record<string, Record<string, string[]> | string[]>
  platformMap: Record<string, Record<string, string>>
  channels: Set<string>
  familyAccounts: string[]
}

let _cached: Seeds | null = null

export async function loadSeeds(): Promise<Seeds> {
  if (_cached) return _cached
  const [kws, pmap, chans, fams] = await Promise.all([
    fetch('/seeds/keywords.json').then(r => r.json()),
    fetch('/seeds/platform_map.json').then(r => r.json()),
    fetch('/seeds/channels.json').then(r => r.json()),
    fetch('/seeds/family_accounts.json').then(r => r.json()),
  ])
  _cached = {
    keywords: kws as Record<string, Record<string, string[]> | string[]>,
    platformMap: pmap as Record<string, Record<string, string>>,
    channels: new Set(chans as string[]),
    familyAccounts: fams as string[],
  }
  return _cached
}
