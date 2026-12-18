// 支出视图：回答「钱花到哪、什么时候花、花给谁」
import { useMemo } from 'react'
import type { LedgerEntry } from '@/core/types'
import { buildReport, type OwnerReport } from '@/core/reports'
import { buildInsights, type SpendingInsights } from '@/core/insights'
import { expenseSideRows } from '@/core/counting'
import type { PeriodGrain } from '@/core/analytics'
import { formatAmount } from '@/utils/format'
import { sourceLabel } from '@/core/parsers/registry'
import { useI18n } from '@/i18n'
import { TrendingUp, PieChart as PieIcon, BarChart3, Users, Flame, CalendarDays, Clock3, Store, Receipt, Sparkles } from 'lucide-react'
import {
  ReactEChartsCore, echarts, PALETTE, EXPENSE_COLOR, AXIS_COLOR,
  buildPieOption, MetricCard, CategoryTreeTable,
} from './ui'

export type ExpenseGrain = PeriodGrain

export default function ExpenseReport({ rows, owner, grain }: { rows: LedgerEntry[]; owner: string; grain: ExpenseGrain }) {
  const { t } = useI18n()
  const report = useMemo(
    () => buildReport(rows as any, { grain, kind: 'expense', owner }),
    [rows, owner, grain],
  )
  // 消费习惯：支出 + 独立退款净额扣减
  const insights: SpendingInsights = useMemo(() => {
    const filtered = expenseSideRows(rows).filter(r => !owner || r.owner === owner)
    return buildInsights(filtered as any)
  }, [rows, owner])

  const total = parseFloat(report.total || '0')
  const topCategory = report.category_tree[0]

  const trendOption = useMemo(() => ({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', formatter: (p: any) => `${p[0].axisValue}<br/>${t('支出')} ¥${formatAmount(p[0].value)}` },
    grid: { top: 20, left: 50, right: 20, bottom: 40 },
    xAxis: { type: 'category', data: report.periods.map(p => p.key), axisLabel: { color: AXIS_COLOR } },
    yAxis: { type: 'value', axisLabel: { color: AXIS_COLOR } },
    series: [{
      type: 'bar', name: t('支出'),
      data: report.periods.map(p => parseFloat(p.amount)),
      itemStyle: { color: EXPENSE_COLOR, borderRadius: [3, 3, 0, 0] },
    }],
  }), [report.periods, t])

  const sourcesOption = useMemo(() => ({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis' },
    grid: { top: 20, left: 60, right: 20, bottom: 40 },
    xAxis: { type: 'category', data: report.sources.map(s => sourceLabel(s.key)), axisLabel: { color: AXIS_COLOR } },
    yAxis: { type: 'value', axisLabel: { color: AXIS_COLOR } },
    series: [{
      type: 'bar',
      data: report.sources.map(s => parseFloat(s.amount)),
      itemStyle: { color: '#5da9ff', borderRadius: [3, 3, 0, 0] },
    }],
  }), [report.sources])

  return (
    <div>
      <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
        <MetricCard label={t('总支出')} value={`¥${formatAmount(total)}`} sub={t('已扣退款')} tone="expense" />
        <MetricCard label={t('笔数')} value={String(report.count)} />
        <MetricCard label={t('平均')} value={report.count ? `¥${formatAmount(total / report.count)}` : '-'} />
        <MetricCard label={t('最大类别')} value={topCategory?.key || '-'} sub={topCategory ? `¥${formatAmount(topCategory.amount)}` : ''} />
      </div>

      {report.by_owner && report.by_owner.length >= 2 && (
        <div className="card mb-6">
          <div className="flex items-center gap-2 mb-4">
            <Users size={16} className="text-accent" />
            <div className="font-semibold">{t('按归属人对比（支出）')}</div>
          </div>
          <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-4">
            {report.by_owner.map((o, i) => (
              <div key={o.owner} className="border border-rule rounded-md p-3">
                <div className="flex items-center gap-2">
                  <div className="w-2 h-2 rounded-full" style={{ background: PALETTE[i % PALETTE.length] }} />
                  <span className="font-semibold text-sm">{o.owner}</span>
                </div>
                <div className="text-xl font-bold mt-2 text-accent2">¥{formatAmount(o.total)}</div>
                <div className="text-xs text-muted mt-0.5">{o.count} {t('笔')} · {t('平均')} ¥{formatAmount(parseFloat(o.total) / (o.count || 1))}</div>
              </div>
            ))}
          </div>
          <OwnerBarChart owners={report.by_owner} />
        </div>
      )}

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 mb-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <TrendingUp size={16} className="text-accent" />
            <div className="font-semibold">{t('支出趋势')}（{grain === 'day' ? t('按日') : grain === 'year' ? t('按年') : t('按月')}）</div>
          </div>
          {report.periods.length ? (
            <ReactEChartsCore option={trendOption} style={{ height: 260 }} echarts={echarts} />
          ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <PieIcon size={16} className="text-accent" />
            <div className="font-semibold">{t('一级分类')}</div>
          </div>
          {report.categories.length ? (
            <ReactEChartsCore option={buildPieOption(report.categories.map(c => ({ key: c.key, amount: parseFloat(c.amount) })), PALETTE, true)} style={{ height: 260 }} echarts={echarts} />
          ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <BarChart3 size={16} className="text-accent" />
            <div className="font-semibold">{t('平台分布')}</div>
          </div>
          {report.sources.length ? (
            <ReactEChartsCore option={sourcesOption} style={{ height: 260 }} echarts={echarts} />
          ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>
        <div className="card">
          <div className="font-semibold mb-3">{t('分类明细（含二级）')}</div>
          {report.category_tree.length ? (
            <CategoryTreeTable tree={report.category_tree} total={total} />
          ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>
      </div>

      {insights.expenseCount > 0 && <SpendingHabits insights={insights} palette={PALETTE} />}
    </div>
  )
}

function OwnerBarChart({ owners }: { owners: OwnerReport[] }) {
  const { t } = useI18n()
  const total = owners.reduce((a, o) => a + parseFloat(o.total), 0) || 1
  const option = {
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', formatter: (p: any) => `${p[0].name}<br/>¥${p[0].value}` },
    grid: { top: 10, left: 60, right: 20, bottom: 40 },
    xAxis: { type: 'category', data: owners.map(o => o.owner), axisLabel: { color: AXIS_COLOR } },
    yAxis: { type: 'value', axisLabel: { color: AXIS_COLOR } },
    series: [{
      type: 'bar',
      data: owners.map((o, i) => ({ value: parseFloat(o.total), itemStyle: { color: PALETTE[i % PALETTE.length], borderRadius: [3, 3, 0, 0] } })),
      label: {
        show: true, position: 'top',
        formatter: (p: any) => `${(p.value / total * 100).toFixed(1)}%`,
        color: AXIS_COLOR, fontSize: 11,
      },
    }],
  } as any
  return <ReactEChartsCore option={option} style={{ height: 220 }} echarts={echarts} />
}

function SpendingHabits({ insights, palette }: { insights: SpendingInsights; palette: string[] }) {
  const { t } = useI18n()
  const h = insights.highlights

  const weekdayOption = {
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
    legend: { top: 0, textStyle: { color: AXIS_COLOR, fontSize: 11 }, data: [t('金额'), t('笔数')] },
    grid: { top: 34, left: 55, right: 40, bottom: 30 },
    xAxis: { type: 'category', data: insights.weekday.map(b => b.key), axisLabel: { color: AXIS_COLOR, fontSize: 11 } },
    yAxis: [
      { type: 'value', axisLabel: { color: AXIS_COLOR, formatter: (v: number) => `¥${v}` } },
      { type: 'value', axisLabel: { color: AXIS_COLOR }, splitLine: { show: false } },
    ],
    series: [
      {
        name: t('金额'), type: 'bar',
        data: insights.weekday.map(b => ({
          value: b.amount,
          itemStyle: {
            color: b.key === h.peakWeekday?.key ? '#ffb454' : palette[0],
            borderRadius: [3, 3, 0, 0],
            opacity: b.key === h.peakWeekday?.key ? 1 : 0.75,
          },
        })),
      },
      { name: t('笔数'), type: 'line', yAxisIndex: 1, data: insights.weekday.map(b => b.count), smooth: true, lineStyle: { color: '#5da9ff', width: 2 }, itemStyle: { color: '#5da9ff' }, symbolSize: 6 },
    ],
  }

  const hourOption = {
    backgroundColor: 'transparent',
    tooltip: {
      trigger: 'axis',
      formatter: (p: any) => `${String(p[0].axisValue).padStart(2, '0')}:00<br/>${t('消费')} ¥${p[0].value} · ${p[0].data.count || 0} ${t('笔')}`,
    },
    grid: { top: 20, left: 50, right: 20, bottom: 30 },
    xAxis: { type: 'category', data: insights.hours.map(b => b.key), axisLabel: { color: AXIS_COLOR, fontSize: 9, interval: 1 } },
    yAxis: { type: 'value', axisLabel: { color: AXIS_COLOR, formatter: (v: number) => `¥${v}` } },
    series: [{
      type: 'bar',
      data: insights.hours.map(b => ({
        value: b.amount, count: b.count,
        itemStyle: { color: String(b.key) === h.peakHour?.key ? '#ff6b9d' : '#5da9ff', borderRadius: [2, 2, 0, 0] },
      })),
    }],
  }

  const daypartOption = {
    backgroundColor: 'transparent',
    tooltip: { trigger: 'item', formatter: (p: any) => `${p.name} ${p.data.range}<br/>¥${p.value} (${p.percent}%)` },
    legend: { bottom: 0, textStyle: { color: AXIS_COLOR, fontSize: 11 } },
    series: [{
      type: 'pie', radius: ['38%', '62%'], center: ['50%', '42%'],
      data: insights.dayparts.filter(b => b.amount > 0 || b.count > 0).map((b, i) => ({
        name: b.key, value: b.amount, range: b.range, itemStyle: { color: palette[i % palette.length] },
      })),
      label: { show: false },
    }],
  }

  const merchantTop = insights.topMerchants.slice(0, 10)
  const merchantOption = {
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' }, formatter: (p: any) => `${p[0].name}<br/>¥${p[0].value} · ${merchantTop[p[0].dataIndex]?.count || 0} ${t('笔')}` },
    grid: { top: 10, left: 110, right: 50, bottom: 20 },
    xAxis: { type: 'value', axisLabel: { color: AXIS_COLOR, formatter: (v: number) => `¥${v}` } },
    yAxis: {
      type: 'category', inverse: true,
      data: merchantTop.map(b => b.key.length > 12 ? b.key.slice(0, 12) + '…' : b.key),
      axisLabel: { color: AXIS_COLOR, fontSize: 10 },
    },
    series: [{
      type: 'bar', data: merchantTop.map((b, i) => ({ value: b.amount, itemStyle: { color: palette[i % palette.length], borderRadius: [0, 3, 3, 0] } })),
      label: { show: true, position: 'right', color: AXIS_COLOR, fontSize: 10, formatter: (p: any) => `¥${Number(p.value).toFixed(0)}` },
    }],
  }

  const wd = insights.workdayWeekend
  const diffPerDay = wd.weekend.avgPerDay - wd.workday.avgPerDay
  const diffPct = wd.workday.avgPerDay > 0 ? Math.abs(diffPerDay / wd.workday.avgPerDay * 100).toFixed(0) : '0'

  return (
    <div className="mt-8">
      <div className="flex items-center gap-2 mb-4">
        <Sparkles size={18} className="text-accent" />
        <div className="text-lg font-bold">{t('消费习惯分析')}</div>
        <span className="text-xs text-muted ml-1">{t('基于时间 · 对方 · 单笔金额')}，{insights.expenseCount} {t('笔')} / {t('活跃')} {insights.activeDays} {t('天')}</span>
      </div>

      <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
        <InsightCard icon={<Flame size={15} />} label={t('花钱最多月份')}
          value={h.peakMonth?.key || '-'} sub={h.peakMonth ? `¥${formatAmount(h.peakMonth.amount)} · ${h.peakMonth.count} ${t('笔')}` : ''} color="text-accent2" />
        <InsightCard icon={<CalendarDays size={15} />} label={`${t('最爱在')}${h.peakWeekday?.key || '—'}${t('花钱')}`}
          value={h.peakWeekday?.key || '-'} sub={h.peakWeekday ? `¥${formatAmount(h.peakWeekday.amount)} · ${h.peakWeekday.count} ${t('笔')}` : ''} color="text-amber" />
        <InsightCard icon={<Clock3 size={15} />} label={t('消费高峰时段')}
          value={h.peakHour ? `${String(h.peakHour.key).padStart(2, '0')}:00` : '-'} sub={h.peakHour ? `¥${formatAmount(h.peakHour.amount)} · ${h.peakHour.count} ${t('笔')}` : ''} color="text-blue" />
        <InsightCard icon={<Store size={15} />} label={t('最常光顾')}
          value={h.topMerchant?.key || '-'} sub={h.topMerchant ? `¥${formatAmount(h.topMerchant.amount)} · ${h.topMerchant.count} ${t('笔')}` : ''} color="text-purple" />
      </div>

      <div className="card mb-6 border-accent/30">
        <div className="text-xs text-muted mb-1">{t('一句话看消费习惯')}</div>
        <div className="text-sm leading-relaxed text-ink">
          {t('你最常在')} <b className="text-amber">{h.peakWeekday?.key || '—'}</b> {t('花钱、')}
          <b className="text-blue">{h.busyDaypartByCount?.key || '—'}</b>（{h.busyDaypartByCount?.range}）{t('下单最频繁')}；
          <b className="text-accent2">{h.peakMonth?.key || '—'}</b> {t('是花费最高的月份')}（¥{formatAmount(h.peakMonth?.amount || 0)}）。
          {t('周末日均')} <b className={diffPerDay > 0 ? 'text-accent2' : 'text-accent'}>¥{formatAmount(wd.weekend.avgPerDay)}</b>，
          {t('比工作日日均')} ¥{formatAmount(wd.workday.avgPerDay)} {diffPerDay > 0 ? t('高') : t('低')} {diffPct}%。
          {h.largestEntry && <> {t('最大单笔是')} <b>¥{formatAmount(h.largestEntry.amount)}</b>（{h.largestEntry.counterparty || h.largestEntry.description.slice(0, 12)}）。</>}
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 mb-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <CalendarDays size={16} className="text-accent" />
            <div className="font-semibold">{t('星期分布')}</div>
            <span className="text-xs text-muted">{t('哪天花得多')}</span>
          </div>
          <ReactEChartsCore option={weekdayOption} style={{ height: 260 }} echarts={echarts} />
        </div>
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Clock3 size={16} className="text-accent" />
            <div className="font-semibold">{t('24 小时分布')}</div>
            <span className="text-xs text-muted">{t('什么时间下单')}</span>
          </div>
          <ReactEChartsCore option={hourOption} style={{ height: 260 }} echarts={echarts} />
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 mb-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Flame size={16} className="text-accent" />
            <div className="font-semibold">{t('白天 vs 晚上')}</div>
            <span className="text-xs text-muted">{t('金额占比')}</span>
          </div>
          <ReactEChartsCore option={daypartOption} style={{ height: 260 }} echarts={echarts} />
        </div>
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Store size={16} className="text-accent" />
            <div className="font-semibold">{t('最常光顾 Top 10')}</div>
            <span className="text-xs text-muted">{t('按金额')}</span>
          </div>
          {merchantTop.length ? (
            <ReactEChartsCore option={merchantOption} style={{ height: 260 }} echarts={echarts} />
          ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <CalendarDays size={16} className="text-accent" />
            <div className="font-semibold">{t('工作日 vs 周末')}</div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <DayTypeCard title={t('工作日')} amount={wd.workday.amount} count={wd.workday.count} avg={wd.workday.avgPerDay} days={wd.workday.days} color="#5da9ff" />
            <DayTypeCard title={t('周末')} amount={wd.weekend.amount} count={wd.weekend.count} avg={wd.weekend.avgPerDay} days={wd.weekend.days} color="#ff6b9d" />
          </div>
          <div className="text-xs text-muted mt-3">{t('日均口径')}：{t('工作日')} {wd.workday.days} {t('天')} · {t('周末')} {wd.weekend.days} {t('天')}（{t('仅有消费的日期计入')}）</div>
        </div>
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Receipt size={16} className="text-accent" />
            <div className="font-semibold">{t('最大单笔 Top 10')}</div>
          </div>
          <div className="table-scroll max-h-[260px] overflow-auto">
            <table>
              <thead><tr><th>#</th><th>{t('时间')}</th><th>{t('对方')}</th><th className="text-right">{t('金额')}</th></tr></thead>
              <tbody>
                {insights.topEntries.map((e, i) => (
                  <tr key={i}>
                    <td className="text-xs text-muted">{i + 1}</td>
                    <td className="text-xs">{e.time.slice(0, 10)}</td>
                    <td className="text-xs truncate max-w-[140px]" title={e.description}>{e.counterparty || e.description.slice(0, 14) || '-'}</td>
                    <td className="text-right font-mono text-xs">{formatAmount(e.amount)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  )
}

function InsightCard({ icon, label, value, sub, color }: { icon: React.ReactNode; label: string; value: string; sub: string; color: string }) {
  return (
    <div className="card">
      <div className={`flex items-center gap-1.5 text-xs mb-1 ${color}`}>{icon}<span>{label}</span></div>
      <div className="text-lg font-bold text-ink truncate" title={value}>{value}</div>
      <div className="text-xs text-muted truncate">{sub}</div>
    </div>
  )
}

function DayTypeCard({ title, amount, count, avg, days, color }: { title: string; amount: number; count: number; avg: number; days: number; color: string }) {
  const { t } = useI18n()
  return (
    <div className="border border-rule rounded-md p-3">
      <div className="flex items-center gap-2">
        <div className="w-2 h-2 rounded-full" style={{ background: color }} />
        <span className="font-semibold text-sm">{title}</span>
      </div>
      <div className="text-xl font-bold mt-2 text-ink">¥{formatAmount(avg)}<span className="text-xs text-muted font-normal"> {t('/天')}</span></div>
      <div className="text-xs text-muted mt-0.5">{t('共')} ¥{formatAmount(amount)} · {count} {t('笔')} · {days} {t('天')}</div>
    </div>
  )
}
