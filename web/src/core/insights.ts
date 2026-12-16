// 消费习惯分析 —— 基于流水的时间/对方维度聚合
// 口径与 reports.ts 一致：支出报表带 refund 做净额扣减，退款以负数计入金额、但不计消费笔数。

import type { LedgerEntry } from './types'
import { isCounted } from './counting'

export interface Bucket { key: string; amount: number; count: number }

export interface TopEntry {
  time: string
  counterparty: string
  description: string
  amount: number
  category: string
}

export interface DayPartBucket extends Bucket { range: string }

export interface SpendingInsights {
  total: number
  expenseCount: number
  activeDays: number
  activeWorkdays: number
  activeWeekendDays: number
  weekday: Bucket[]          // 周一~周日
  hours: Bucket[]            // 0~23 时
  dayparts: DayPartBucket[]  // 时段分段（凌晨/早晨/上午/午后/下午/晚间/深夜）
  monthly: Bucket[]
  workdayWeekend: {
    workday: { amount: number; count: number; days: number; avgPerDay: number }
    weekend: { amount: number; count: number; days: number; avgPerDay: number }
  }
  topMerchants: Bucket[]
  topEntries: TopEntry[]
  highlights: {
    peakMonth: Bucket | null
    peakWeekday: Bucket | null
    peakHour: Bucket | null
    peakDaypart: DayPartBucket | null
    largestEntry: TopEntry | null
    topMerchant: Bucket | null
    busyDaypartByCount: DayPartBucket | null
  }
}

const WEEKDAYS = ['周一', '周二', '周三', '周四', '周五', '周六', '周日']

// 时段分段：符合「白天 / 晚上」的直觉
function hourToDaypart(h: number): { key: string; range: string } {
  if (h < 6) return { key: '凌晨', range: '00:00-06:00' }
  if (h < 9) return { key: '早晨', range: '06:00-09:00' }
  if (h < 12) return { key: '上午', range: '09:00-12:00' }
  if (h < 14) return { key: '午后', range: '12:00-14:00' }
  if (h < 18) return { key: '下午', range: '14:00-18:00' }
  if (h < 22) return { key: '晚间', range: '18:00-22:00' }
  return { key: '深夜', range: '22:00-24:00' }
}

function parseDate(s: string): Date | null {
  const d = new Date(s.replace(' ', 'T'))
  return Number.isNaN(d.getTime()) ? null : d
}

function bumpAmount<K>(map: Map<K, number>, key: K, amt: number) {
  map.set(key, (map.get(key) ?? 0) + amt)
}
function bumpCount<K>(map: Map<K, number>, key: K) {
  map.set(key, (map.get(key) ?? 0) + 1)
}

/**
 * 计算消费习惯。传入的 rows 应与支出报表同源（buildReport kind='expense' 的 filtered）：
 * 即只包含 direction=expense 与 direction=refund 的行；调用方负责按 owner/日期过滤。
 */
export function buildInsights(rows: LedgerEntry[]): SpendingInsights {
  // 调用方传支出侧行；这里再按统一口径剔除已抵消/已去重行，避免遗漏直接调用。
  rows = rows.filter(r => isCounted(r) && (r.direction === 'expense' || r.direction === 'refund'))
  const weekdayAmt = new Map<string, number>()
  const weekdayCnt = new Map<string, number>()
  const hourAmt = new Map<number, number>()
  const hourCnt = new Map<number, number>()
  const daypartAmt = new Map<string, number>()
  const daypartCnt = new Map<string, number>()
  const daypartRange = new Map<string, string>()
  const monthAmt = new Map<string, number>()
  const monthCnt = new Map<string, number>()
  const merchantAmt = new Map<string, number>()
  const merchantCnt = new Map<string, number>()
  const activeDates = new Set<string>()        // 有真实消费（非退款）的日期
  const workdayDates = new Set<string>()
  const weekendDates = new Set<string>()
  let workdayAmt = 0, workdayCnt = 0, weekendAmt = 0, weekendCnt = 0
  let total = 0, expenseCount = 0

  const topEntries: TopEntry[] = []

  for (const r of rows) {
    const d = parseDate(r.occurred_at)
    if (!d) continue
    const isRefund = r.direction === 'refund'
    // 退款以负数冲减金额，但不算消费笔数、不记活跃天
    const amt = isRefund ? -Math.abs(Number(r.amount) || 0) : (Number(r.amount) || 0)
    total += amt
    if (!isRefund) expenseCount++

    const wkey = WEEKDAYS[(d.getDay() + 6) % 7]
    bumpAmount(weekdayAmt, wkey, amt)
    if (!isRefund) bumpCount(weekdayCnt, wkey)

    const h = d.getHours()
    bumpAmount(hourAmt, h, amt)
    if (!isRefund) bumpCount(hourCnt, h)

    const dp = hourToDaypart(h)
    daypartRange.set(dp.key, dp.range)
    bumpAmount(daypartAmt, dp.key, amt)
    if (!isRefund) bumpCount(daypartCnt, dp.key)

    const mkey = r.occurred_at.slice(0, 7)
    bumpAmount(monthAmt, mkey, amt)
    if (!isRefund) bumpCount(monthCnt, mkey)

    const merchant = (r.counterparty || '').trim() || '(未填写)'
    bumpAmount(merchantAmt, merchant, amt)
    if (!isRefund) bumpCount(merchantCnt, merchant)

    if (!isRefund) {
      const dateKey = r.occurred_at.slice(0, 10)
      activeDates.add(dateKey)
      const isWeekend = d.getDay() === 0 || d.getDay() === 6
      if (isWeekend) { weekendDates.add(dateKey); weekendAmt += amt; weekendCnt++ }
      else { workdayDates.add(dateKey); workdayAmt += amt; workdayCnt++ }

      topEntries.push({
        time: r.occurred_at, counterparty: r.counterparty || '',
        description: r.description || '', amount: amt, category: r.category || '',
      })
    }
  }

  const weekday: Bucket[] = WEEKDAYS.map(k => ({ key: k, amount: round(weekdayAmt.get(k) ?? 0), count: weekdayCnt.get(k) ?? 0 }))
  const hours: Bucket[] = Array.from({ length: 24 }, (_, h) => ({ key: String(h), amount: round(hourAmt.get(h) ?? 0), count: hourCnt.get(h) ?? 0 }))
  const dayparts: DayPartBucket[] = ['凌晨', '早晨', '上午', '午后', '下午', '晚间', '深夜'].map(k => ({
    key: k, range: daypartRange.get(k) ?? '', amount: round(daypartAmt.get(k) ?? 0), count: daypartCnt.get(k) ?? 0,
  }))
  const monthly: Bucket[] = [...monthAmt.entries()]
    .map(([key, amount]) => ({ key, amount: round(amount), count: monthCnt.get(key) ?? 0 }))
    .sort((a, b) => a.key.localeCompare(b.key))
  const topMerchants: Bucket[] = [...merchantAmt.entries()]
    .map(([key, amount]) => ({ key, amount: round(amount), count: merchantCnt.get(key) ?? 0 }))
    .filter(b => b.amount > 0)
    .sort((a, b) => b.amount - a.amount)
  topEntries.sort((a, b) => b.amount - a.amount)

  const workdayDays = workdayDates.size
  const weekendDays = weekendDates.size
  const workdayWeekend = {
    workday: { amount: round(workdayAmt), count: workdayCnt, days: workdayDays, avgPerDay: workdayDays ? round(workdayAmt / workdayDays) : 0 },
    weekend: { amount: round(weekendAmt), count: weekendCnt, days: weekendDays, avgPerDay: weekendDays ? round(weekendAmt / weekendDays) : 0 },
  }

  const peakByAmount = (arr: Bucket[]) => arr.reduce<Bucket | null>((best, b) => (!best || b.amount > best.amount ? b : best), null)
  const peakDaypartByAmount = dayparts.reduce<DayPartBucket | null>((best, b) => (!best || b.amount > best.amount ? b : best), null)
  const busyDaypartByCount = dayparts.reduce<DayPartBucket | null>((best, b) => (!best || b.count > best.count ? b : best), null)

  return {
    total: round(total),
    expenseCount,
    activeDays: activeDates.size,
    activeWorkdays: workdayDays,
    activeWeekendDays: weekendDays,
    weekday, hours, dayparts, monthly, workdayWeekend,
    topMerchants,
    topEntries: topEntries.slice(0, 10),
    highlights: {
      peakMonth: peakByAmount(monthly),
      peakWeekday: peakByAmount(weekday),
      peakHour: peakByAmount(hours),
      peakDaypart: peakDaypartByAmount,
      largestEntry: topEntries[0] ?? null,
      topMerchant: topMerchants[0] ?? null,
      busyDaypartByCount,
    },
  }
}

function round(n: number): number {
  return Math.round((n + Number.EPSILON) * 100) / 100
}
