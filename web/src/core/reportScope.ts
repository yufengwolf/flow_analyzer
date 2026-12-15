// 报表统计范围 —— 年度优先：默认最近一年，可切历史年份或全部年份。
// 范围决定聚合粒度：全部年份 → 按年；单一年份 → 按月，可进一步细化到日。
// 这是报表顶层的「看哪一段时间」，和视图内部的分类/归属人维度相互独立。

import type { LedgerEntry } from './types'
import type { PeriodGrain } from './analytics'

export const ALL_YEARS = 'all'
export type DetailGrain = 'month' | 'day'

/** 有数据的年份，倒序；空库时退回当前年份，保证下拉框始终可选 */
export function yearOptions(rows: LedgerEntry[], now = new Date()): string[] {
  const years = new Set<string>()
  for (const r of rows) {
    const y = String(r.occurred_at || '').slice(0, 4)
    if (/^\d{4}$/.test(y)) years.add(y)
  }
  if (!years.size) years.add(String(now.getFullYear()))
  return [...years].sort((a, b) => b.localeCompare(a))
}

export function defaultScope(rows: LedgerEntry[], now = new Date()): string {
  return yearOptions(rows, now)[0]
}

/** 按顶层范围裁剪流水；下游视图和年度概览都用这份结果，口径一致 */
export function scopeRows(rows: LedgerEntry[], scope: string): LedgerEntry[] {
  if (scope === ALL_YEARS || !scope) return rows
  return rows.filter(r => String(r.occurred_at || '').startsWith(`${scope}-`))
}

/** 范围 → 实际聚合粒度 */
export function grainFor(scope: string, detail: DetailGrain): PeriodGrain {
  return scope === ALL_YEARS ? 'year' : detail
}

/** 卡片标题：全部年份给年份，按月给月份，按日给月-日 */
export function periodLabelFor(
  key: string,
  grain: PeriodGrain,
  yearSuffix = ' 年',
  monthSuffix = ' 月',
): string {
  if (grain === 'year') return `${key}${yearSuffix}`
  if (grain === 'day') return key.slice(5)
  return `${Number(key.slice(5, 7))}${monthSuffix}`
}
