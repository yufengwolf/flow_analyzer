// 分类体系 —— 从 /seeds/*.json 加载（Vite 会把根 seeds/ 自动拷贝到 public/seeds/）

interface Seeds {
  categories: string[]
  subcategories: Record<string, Record<string, string[]> | string[]>
  platformMap: Record<string, Record<string, string>>
  channels: Set<string>
  familyAccounts: string[]
}

let _cached: Seeds | null = null

export async function loadSeeds(): Promise<Seeds> {
  if (_cached) return _cached
  const [cats, subs, pmap, chans, fams] = await Promise.all([
    fetch('/seeds/categories.json').then(r => r.json()),
    fetch('/seeds/subcategories.json').then(r => r.json()),
    fetch('/seeds/platform_map.json').then(r => r.json()),
    fetch('/seeds/channels.json').then(r => r.json()),
    fetch('/seeds/family_accounts.json').then(r => r.json()),
  ])
  _cached = {
    categories: cats as string[],
    subcategories: subs,
    platformMap: pmap as Record<string, Record<string, string>>,
    channels: new Set(chans as string[]),
    familyAccounts: fams as string[],
  }
  return _cached
}

// 兜底二级
export const FALLBACK_SECONDARY: Record<string, string> = {
  '收入所得': '其他收入',
  '衣食消费': '其他衣食',
  '生活缴费': '其他生活缴费',
  '交通出行': '其他交通',
  '教育医疗': '其他教育医疗',
}

// 全局兜底
export const FALLBACK_PRIMARY = '其他'
