// 报表聚合 —— buildReport 等价 Python core/reports.py
// 无 owner 时额外返回 by_owner 分组对比

import type { LedgerEntry } from './types'
import { Decimal } from 'decimal.js'
import { UNCATEGORIZED } from './constants'
import { expenseSideRows, incomeSideRows } from './counting'

export type ReportKind = 'expense' | 'income'
export type ReportGrain = 'day' | 'month' | 'week' | 'year'

export interface ReportItem { key: string; amount: string }
export interface CategoryTreeItem { key: string; amount: string; children: ReportItem[] }
export interface OwnerReport {
  owner: string
  total: string
  count: number
  periods: ReportItem[]
  categories: ReportItem[]
  category_tree: CategoryTreeItem[]
  sources: ReportItem[]
}
export interface Report {
  grain: ReportGrain
  kind: ReportKind
  owner: string
  total: string
  count: number
  periods: ReportItem[]
  categories: ReportItem[]
  category_tree: CategoryTreeItem[]
  sources: ReportItem[]
  by_owner?: OwnerReport[]
}

function bucket(date: string, grain: ReportGrain): string {
  const d = new Date(date.replace(' ', 'T'))
  if (grain === 'year') return String(d.getFullYear())
  if (grain === 'day') return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
  if (grain === 'week') {
    // ISO week —— 简化用 MM-DD
    return `${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
  }
  // month
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`
}

function buildForRows(rows: LedgerEntry[], grain: ReportGrain): OwnerReport {
  const periods = new Map<string, Decimal>()
  const cats = new Map<string, Decimal>()
  const subs = new Map<string, Map<string, Decimal>>()
  const sources = new Map<string, Decimal>()
  let total = new Decimal('0')

  for (const r of rows) {
    if (r.direction !== 'expense' && r.direction !== 'income' && r.direction !== 'refund') continue
    // 退款以负数计入，冲减支出；绝不作为 income（收入不虚高）
    const amt = r.direction === 'refund'
      ? new Decimal(r.amount).abs().negated()   // 退款行正负号都按冲减处理
      : new Decimal(r.amount)
    total = total.plus(amt)
    periods.set(bucket(r.occurred_at, grain), (periods.get(bucket(r.occurred_at, grain)) ?? new Decimal('0')).plus(amt))
    const primary = r.category || UNCATEGORIZED
    cats.set(primary, (cats.get(primary) ?? new Decimal('0')).plus(amt))
    if (r.subcategory) {
      const m = subs.get(primary) ?? new Map<string, Decimal>()
      m.set(r.subcategory, (m.get(r.subcategory) ?? new Decimal('0')).plus(amt))
      subs.set(primary, m)
    }
    sources.set(r.source, (sources.get(r.source) ?? new Decimal('0')).plus(amt))
  }

  const sortAmount = (a: ReportItem, b: ReportItem) => parseFloat(b.amount) - parseFloat(a.amount)

  const periodItems: ReportItem[] = [...periods.entries()].map(([k, v]) => ({ key: k, amount: v.toFixed(2) })).sort((a, b) => a.key.localeCompare(b.key))
  const sourceItems: ReportItem[] = [...sources.entries()].map(([k, v]) => ({ key: k, amount: v.toFixed(2) })).sort(sortAmount)
  const catItems: ReportItem[] = [...cats.entries()].map(([k, v]) => ({ key: k, amount: v.toFixed(2) })).sort(sortAmount)

  const tree: CategoryTreeItem[] = [...cats.entries()].map(([k, v]) => {
    const subsMap = subs.get(k)
    const children: ReportItem[] = subsMap
      ? [...subsMap.entries()].map(([sk, sv]) => ({ key: String(sk), amount: sv.toFixed(2) })).sort(sortAmount)
      : []
    return { key: k, amount: v.toFixed(2), children }
  }).sort((a, b) => parseFloat(b.amount) - parseFloat(a.amount))

  return {
    owner: '(未指定)',
    total: total.toFixed(2),
    count: rows.filter(r => r.direction !== 'refund').length,
    periods: periodItems,
    categories: catItems,
    category_tree: tree,
    sources: sourceItems,
  }
}

export function buildReport(
  rows: LedgerEntry[],
  opts: { grain: ReportGrain; kind: ReportKind; owner?: string; start?: string; end?: string } = { grain: 'month', kind: 'expense' },
): Report {
  const { grain = 'month', kind = 'expense', owner = '', start, end } = opts
  // 支出报表带独立退款做净额扣减；已抵消/已去重的行由 counting 统一排除，
  // 无论其 direction 是 expense 还是 refund。收入报表绝不带退款。
  let filtered = kind === 'expense' ? expenseSideRows(rows) : incomeSideRows(rows)
  if (owner) filtered = filtered.filter(r => r.owner === owner)
  if (start) filtered = filtered.filter(r => r.occurred_at >= start)
  if (end) filtered = filtered.filter(r => r.occurred_at <= end)

  const base = buildForRows(filtered, grain)
  base.owner = owner || ''

  const result: Report = {
    grain, kind, owner,
    total: base.total,
    count: base.count,
    periods: base.periods,
    categories: base.categories,
    category_tree: base.category_tree,
    sources: base.sources,
  }

  // 不指定 owner → 自动拆分对比
  if (!owner) {
    const grouped = new Map<string, LedgerEntry[]>()
    for (const r of filtered) {
      const o = r.owner || '(未归属)'
      if (!grouped.has(o)) grouped.set(o, [])
      grouped.get(o)!.push(r)
    }
    result.by_owner = [...grouped.entries()]
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([name, rs]) => ({ ...buildForRows(rs, grain), owner: name }))
  }

  return result
}
