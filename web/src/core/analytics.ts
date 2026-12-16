// 报表三视图专用聚合：收入侧 / 收支综合侧
// 口径沿用 reports.ts：refund 作为负支出冲减，绝不计入收入。

import type { LedgerEntry } from './types'
import { isCounted } from './counting'

export type PeriodGrain = 'day' | 'month' | 'year'

export interface RankItem {
  key: string
  amount: number
  count: number
  lastTime: string
}

export interface FlowPoint {
  key: string
  income: number
  expense: number
  net: number
  incomeCount: number
  expenseCount: number
  cumulative: number
}

export interface IncomeAnalytics {
  total: number
  count: number
  activeDays: number
  activeMonths: number
  avgPerEntry: number
  avgPerDay: number
  largest: (RankItem & { time: string }) | null
  byAmount: RankItem[]        // 谁给的钱最多
  byCount: RankItem[]         // 谁的笔数最多
  bySource: RankItem[]        // 平台来源
  periods: { key: string; amount: number; count: number }[]  // 按当前粒度
  monthly: { key: string; amount: number; count: number }[]
  yearly: { key: string; amount: number; count: number }[]
  stability: {
    months: number
    avgMonthly: number
    maxMonth: RankItem | null
    minMonth: RankItem | null
    cv: number                // 月收入波动系数 %
    streak: number            // 最长连续到账月数
    lastTime: string
    daysSince: number
  }
}

export interface BalanceAnalytics {
  grain: PeriodGrain          // 当前 period 的粒度，由报表顶层范围决定
  income: number
  expense: number
  net: number
  rate: number                // 结余率 = 净结余 / 总收入
  incomeCount: number
  expenseCount: number
  periods: FlowPoint[]        // 按 grain 聚合；按月时补齐空档
  years: FlowPoint[]          // 始终按年，供年度对比使用
  surplusMonths: number
  deficitMonths: number
  bestMonth: FlowPoint | null
  worstMonth: FlowPoint | null
  byOwner: FlowPoint[]
  bySource: FlowPoint[]
  byCounterparty: FlowPoint[]
}

const round2 = (n: number) => Math.round((n + Number.EPSILON) * 100) / 100
const valueOf = (r: LedgerEntry) =>
  r.direction === 'refund' ? -Math.abs(Number(r.amount) || 0) : (Number(r.amount) || 0)
const isIncome = (r: LedgerEntry) => r.direction === 'income' && isCounted(r)
const isExpenseSide = (r: LedgerEntry) =>
  (r.direction === 'expense' || r.direction === 'refund') && isCounted(r)
const nameOf = (r: LedgerEntry) => (r.counterparty || '').trim() || '(未填写)'
const keyOf = (time: string, grain: PeriodGrain) =>
  grain === 'day' ? time.slice(0, 10) : grain === 'year' ? time.slice(0, 4) : time.slice(0, 7)

function inScope(rows: LedgerEntry[], owner: string) {
  return owner ? rows.filter(r => r.owner === owner) : rows
}

function rankMap(map: Map<string, { amount: number; count: number; lastTime: string }>): RankItem[] {
  return [...map.entries()]
    .map(([key, v]) => ({ key, amount: round2(v.amount), count: v.count, lastTime: v.lastTime }))
    .sort((a, b) => b.amount - a.amount || b.count - a.count || a.key.localeCompare(b.key))
}

function bumpRank(map: Map<string, { amount: number; count: number; lastTime: string }>, key: string, amount: number, time: string) {
  const cur = map.get(key) ?? { amount: 0, count: 0, lastTime: '' }
  cur.amount += amount
  cur.count += 1
  if (time > cur.lastTime) cur.lastTime = time
  map.set(key, cur)
}

function bumpPeriod(map: Map<string, { amount: number; count: number }>, key: string, amount: number) {
  const cur = map.get(key) ?? { amount: 0, count: 0 }
  cur.amount += amount
  cur.count += 1
  map.set(key, cur)
}

function periodsOf(map: Map<string, { amount: number; count: number }>) {
  return [...map.entries()]
    .map(([key, v]) => ({ key, amount: round2(v.amount), count: v.count }))
    .sort((a, b) => a.key.localeCompare(b.key))
}

/** 最长连续到账月（按自然月相邻） */
function longestStreak(monthKeys: string[]): number {
  const months = [...new Set(monthKeys)]
    .map(k => {
      const [y, m] = k.split('-').map(Number)
      return y * 12 + (m || 1)
    })
    .sort((a, b) => a - b)
  let best = 0
  let cur = 0
  let prev = Number.NaN
  for (const m of months) {
    cur = m === prev + 1 ? cur + 1 : 1
    best = Math.max(best, cur)
    prev = m
  }
  return best
}

export function buildIncomeAnalytics(rows: LedgerEntry[], owner = '', grain: PeriodGrain = 'month'): IncomeAnalytics {
  const scoped = inScope(rows, owner).filter(isIncome)
  const byPerson = new Map<string, { amount: number; count: number; lastTime: string }>()
  const bySource = new Map<string, { amount: number; count: number; lastTime: string }>()
  const byPeriod = new Map<string, { amount: number; count: number }>()
  const byMonth = new Map<string, { amount: number; count: number }>()
  const byYear = new Map<string, { amount: number; count: number }>()
  const activeDays = new Set<string>()
  let total = 0
  let largest: (RankItem & { time: string }) | null = null
  let lastTime = ''

  for (const r of scoped) {
    const amt = valueOf(r)
    total += amt
    if (r.occurred_at > lastTime) lastTime = r.occurred_at
    bumpRank(byPerson, nameOf(r), amt, r.occurred_at)
    bumpRank(bySource, (r.source || '').trim() || '(未填写)', amt, r.occurred_at)
    bumpPeriod(byPeriod, keyOf(r.occurred_at, grain), amt)
    bumpPeriod(byMonth, r.occurred_at.slice(0, 7), amt)
    bumpPeriod(byYear, r.occurred_at.slice(0, 4), amt)
    activeDays.add(r.occurred_at.slice(0, 10))
    if (!largest || amt > largest.amount) {
      largest = { key: nameOf(r), amount: round2(amt), count: 1, lastTime: r.occurred_at, time: r.occurred_at }
    }
  }

  const monthly = periodsOf(byMonth)
  const active = monthly.filter(m => m.amount > 0)
  const avgMonthly = active.length ? total / active.length : 0
  const variance = active.length
    ? active.reduce((s, m) => s + (m.amount - avgMonthly) ** 2, 0) / active.length
    : 0
  const maxMonth = active.reduce<(typeof active)[number] | null>((best, m) => (!best || m.amount > best.amount ? m : best), null)
  const minMonth = active.reduce<(typeof active)[number] | null>((best, m) => (!best || m.amount < best.amount ? m : best), null)
  const daysSince = lastTime
    ? Math.max(0, Math.floor((Date.now() - new Date(lastTime.replace(' ', 'T')).getTime()) / 86400000))
    : 0

  return {
    total: round2(total),
    count: scoped.length,
    activeDays: activeDays.size,
    activeMonths: active.length,
    avgPerEntry: scoped.length ? total / scoped.length : 0,
    avgPerDay: activeDays.size ? total / activeDays.size : 0,
    largest: largest ? { ...largest, amount: round2(largest.amount) } : null,
    byAmount: rankMap(byPerson),
    byCount: rankMap(byPerson).sort((a, b) => b.count - a.count || b.amount - a.amount).slice(0, 10),
    bySource: rankMap(bySource),
    periods: periodsOf(byPeriod),
    monthly,
    yearly: periodsOf(byYear),
    stability: {
      months: active.length,
      avgMonthly: round2(avgMonthly),
      maxMonth: maxMonth ? { key: maxMonth.key, amount: maxMonth.amount, count: maxMonth.count, lastTime: '' } : null,
      minMonth: minMonth ? { key: minMonth.key, amount: minMonth.amount, count: minMonth.count, lastTime: '' } : null,
      cv: avgMonthly ? Math.round(Math.sqrt(variance) / avgMonthly * 1000) / 10 : 0,
      streak: longestStreak(monthly.map(m => m.key)),
      lastTime,
      daysSince,
    },
  }
}

function emptyFlow(key: string): FlowPoint {
  return { key, income: 0, expense: 0, net: 0, incomeCount: 0, expenseCount: 0, cumulative: 0 }
}

function bumpFlow(map: Map<string, FlowPoint>, key: string, amount: number, incomeRow: boolean) {
  const cur = map.get(key) ?? emptyFlow(key)
  if (incomeRow) {
    cur.income += amount
    cur.incomeCount += 1
  } else {
    cur.expense += amount
    cur.expenseCount += 1
  }
  cur.net = cur.income - cur.expense
  map.set(key, cur)
}

function flowList(map: Map<string, FlowPoint>, withCumulative = true): FlowPoint[] {
  const list = [...map.values()].sort((a, b) => a.key.localeCompare(b.key))
  let running = 0
  for (const p of list) {
    p.income = round2(p.income)
    p.expense = round2(p.expense)
    p.net = round2(p.net)
    if (withCumulative) {
      running += p.net
      p.cumulative = round2(running)
    }
  }
  return list
}

/** 月份补齐空档，保证折线连续 */
function fillMonthGaps(map: Map<string, FlowPoint>): FlowPoint[] {
  const keys = [...map.keys()].sort()
  if (!keys.length) return []
  const [sy, sm] = keys[0].split('-').map(Number)
  const [ey, em] = keys[keys.length - 1].split('-').map(Number)
  const filled = new Map(map)
  let y = sy, m = sm
  while (y < ey || (y === ey && m <= em)) {
    const key = `${y}-${String(m).padStart(2, '0')}`
    if (!filled.has(key)) filled.set(key, emptyFlow(key))
    m += 1
    if (m > 12) { m = 1; y += 1 }
  }
  return flowList(filled)
}

export function buildBalanceAnalytics(rows: LedgerEntry[], owner = '', grain: PeriodGrain = 'month'): BalanceAnalytics {
  const scoped = inScope(rows, owner).filter(r => isIncome(r) || isExpenseSide(r))
  const byPeriod = new Map<string, FlowPoint>()
  const byYear = new Map<string, FlowPoint>()
  const byOwner = new Map<string, FlowPoint>()
  const bySource = new Map<string, FlowPoint>()
  const byCounterparty = new Map<string, FlowPoint>()
  let income = 0, expense = 0, incomeCount = 0, expenseCount = 0

  for (const r of scoped) {
    const amt = valueOf(r)
    const inc = isIncome(r)
    if (inc) { income += amt; incomeCount++ } else { expense += amt; expenseCount++ }
    bumpFlow(byPeriod, keyOf(r.occurred_at, grain), amt, inc)
    bumpFlow(byYear, r.occurred_at.slice(0, 4), amt, inc)
    bumpFlow(byOwner, r.owner || '(未归属)', amt, inc)
    bumpFlow(bySource, (r.source || '').trim() || '(未填写)', amt, inc)
    bumpFlow(byCounterparty, nameOf(r), amt, inc)
  }

  const periods = grain === 'month' ? fillMonthGaps(byPeriod) : flowList(byPeriod)
  const years = flowList(byYear)
  const surplus = periods.filter(p => p.net > 0)
  const deficit = periods.filter(p => p.net < 0)
  const net = income - expense

  return {
    grain,
    income: round2(income),
    expense: round2(expense),
    net: round2(net),
    rate: income ? Math.round(net / income * 1000) / 10 : 0,
    incomeCount,
    expenseCount,
    periods,
    years,
    surplusMonths: surplus.length,
    deficitMonths: deficit.length,
    bestMonth: surplus.reduce<FlowPoint | null>((best, p) => (!best || p.net > best.net ? p : best), null),
    worstMonth: deficit.reduce<FlowPoint | null>((best, p) => (!best || p.net < best.net ? p : best), null),
    byOwner: flowList(byOwner, false).sort((a, b) => b.net - a.net),
    bySource: flowList(bySource, false).sort((a, b) => b.net - a.net),
    byCounterparty: flowList(byCounterparty, false).sort((a, b) => Math.abs(b.net) - Math.abs(a.net)),
  }
}
