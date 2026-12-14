// 收入视图：回答「谁给我钱、给了多少、到账稳不稳」
import { useMemo } from 'react'
import { buildIncomeAnalytics, type PeriodGrain, type IncomeAnalytics } from '@/core/analytics'
import { buildReport } from '@/core/reports'
import type { LedgerEntry } from '@/core/types'
import { formatAmount } from '@/utils/format'
import { useI18n } from '@/i18n'
import { TrendingUp, Users, Receipt, Activity, CalendarDays, Trophy, Clock3, PieChart as PieIcon, Landmark } from 'lucide-react'
import {
  ReactEChartsCore, echarts, PALETTE, INCOME_COLOR, AXIS_COLOR,
  buildPieOption, periodLabel, MetricCard, RankBarChart,
} from './ui'

export default function IncomeReport({
  rows, owner, grain, onGrainChange,
}: {
  rows: LedgerEntry[]
  owner: string
  grain: PeriodGrain
  onGrainChange: (g: PeriodGrain) => void
}) {
  const { t } = useI18n()
  const a: IncomeAnalytics = useMemo(
    () => buildIncomeAnalytics(rows, owner, grain),
    [rows, owner, grain],
  )
  // 分类与平台分布与粒度无关，固定按月口径聚合
  const report = useMemo(
    () => buildReport(rows as any, { grain: 'month', kind: 'income', owner }),
    [rows, owner],
  )

  const trendOption = useMemo(() => ({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', formatter: (p: any) => `${p[0].axisValue}<br/>${t('收入')} ¥${formatAmount(p[0].value)} · ${a.periods[p[0].dataIndex]?.count ?? 0} ${t('笔')}` },
    grid: { top: 20, left: 56, right: 20, bottom: 36 },
    xAxis: { type: 'category', data: a.periods.map(p => periodLabel(p.key, grain)), axisLabel: { color: AXIS_COLOR } },
    yAxis: { type: 'value', axisLabel: { color: AXIS_COLOR, formatter: (v: number) => `¥${v}` } },
    series: [{
      type: 'bar',
      data: a.periods.map(p => p.amount),
      itemStyle: { color: INCOME_COLOR, borderRadius: [3, 3, 0, 0] },
    }],
  }), [a.periods, grain, t])

  const yearlyOption = useMemo(() => ({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis' },
    legend: { top: 0, textStyle: { color: AXIS_COLOR, fontSize: 11 }, data: [t('年收入'), t('笔数')] },
    grid: { top: 34, left: 56, right: 44, bottom: 30 },
    xAxis: { type: 'category', data: a.yearly.map(p => p.key), axisLabel: { color: AXIS_COLOR } },
    yAxis: [
      { type: 'value', axisLabel: { color: AXIS_COLOR, formatter: (v: number) => `¥${v}` } },
      { type: 'value', axisLabel: { color: AXIS_COLOR }, splitLine: { show: false } },
    ],
    series: [
      { name: t('年收入'), type: 'bar', data: a.yearly.map(p => p.amount), itemStyle: { color: INCOME_COLOR, borderRadius: [3, 3, 0, 0] } },
      { name: t('笔数'), type: 'line', yAxisIndex: 1, data: a.yearly.map(p => p.count), smooth: true, lineStyle: { color: '#5da9ff', width: 2 }, itemStyle: { color: '#5da9ff' } },
    ],
  }), [a.yearly, t])

  const total = a.total
  const s = a.stability

  return (
    <div>
      {/* 收入专属指标：规模 + 频率 + 单笔 */}
      <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
        <MetricCard label={t('总收入')} value={`¥${formatAmount(total)}`} sub={`${a.activeDays} ${t('个到账日')}`} tone="income" />
        <MetricCard label={t('到账笔数')} value={String(a.count)} sub={t('仅统计真实收入')} />
        <MetricCard label={t('平均每笔')} value={a.count ? `¥${formatAmount(a.avgPerEntry)}` : '-'} sub={t('单笔平均')} />
        <MetricCard label={t('最大单笔收入')} value={a.largest ? `¥${formatAmount(a.largest.amount)}` : '-'} sub={a.largest ? `${a.largest.key} · ${a.largest.time.slice(0, 10)}` : ''} tone="income" />
      </div>

      {/* 谁给钱最多：金额榜 vs 笔数榜 */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 mb-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Trophy size={16} className="text-accent" />
            <div className="font-semibold">{t('谁给钱最多（按金额）')}</div>
          </div>
          <RankBarChart items={a.byAmount} mode="amount" color={INCOME_COLOR} />
        </div>
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Receipt size={16} className="text-accent" />
            <div className="font-semibold">{t('谁给得最频繁（按笔数）')}</div>
          </div>
          <RankBarChart items={a.byCount} mode="count" color="#5da9ff" />
        </div>
      </div>

      {/* 到账节奏：日 / 月 / 年 */}
      <div className="card mb-6">
        <div className="flex items-center justify-between flex-wrap gap-3 mb-3">
          <div className="flex items-center gap-2">
            <TrendingUp size={16} className="text-accent" />
            <div className="font-semibold">{t('到账节奏')}</div>
            <span className="text-xs text-muted">{grain === 'day' ? t('每天收入多少') : grain === 'year' ? t('每年收入多少') : t('每月收入多少')}</span>
          </div>
          <div className="flex rounded-md border border-rule overflow-hidden">
            {([['day', t('按日')], ['month', t('按月')], ['year', t('按年')]] as [PeriodGrain, string][]).map(([g, label]) => (
              <button key={g}
                className={`px-3 py-1 text-xs ${grain === g ? 'bg-accent text-bg font-semibold' : 'bg-bg3 text-muted'}`}
                onClick={() => onGrainChange(g)}
              >{label}</button>
            ))}
          </div>
        </div>
        {a.periods.length ? (
          <ReactEChartsCore option={trendOption} style={{ height: 260 }} echarts={echarts} />
        ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
      </div>

      {/* 收入稳定性：只有收入侧才关心的维度 */}
      <div className="card mb-6">
        <div className="flex items-center gap-2 mb-4">
          <Activity size={16} className="text-accent" />
          <div className="font-semibold">{t('收入稳定性')}</div>
          <span className="text-xs text-muted">{t('收入不是越多越好，稳定才好用')}</span>
        </div>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
          <MetricCard label={t('有收入的月份')} value={`${s.months} ${t('个月')}`} sub={`${t('最长连续')} ${s.streak} ${t('个月')}`} />
          <MetricCard label={t('月均收入')} value={s.months ? `¥${formatAmount(s.avgMonthly)}` : '-'} sub={t('按有收入的月份计算')} />
          <MetricCard label={t('最高月 / 最低月')} value={s.maxMonth ? `¥${formatAmount(s.maxMonth.amount)}` : '-'} sub={s.maxMonth && s.minMonth ? `${s.maxMonth.key} / ${s.minMonth.key} ¥${formatAmount(s.minMonth.amount)}` : ''} />
          <MetricCard label={t('月收入波动系数')} value={`${s.cv}%`} sub={t('越小越稳定')} tone={s.cv > 60 ? 'expense' : 'plain'} />
        </div>
        <div className="text-xs text-muted mt-4 flex items-center gap-1.5">
          <Clock3 size={13} />
          {s.lastTime
            ? `${t('最近一笔到账')} ${s.lastTime.slice(0, 16)} · ${t('距今')} ${s.daysSince} ${t('天')}`
            : t('暂无到账记录')}
        </div>
      </div>

      {/* 年度汇总 + 分类来源 */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 mb-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <CalendarDays size={16} className="text-accent" />
            <div className="font-semibold">{t('年度收入汇总')}</div>
          </div>
          {a.yearly.length ? (
            <>
              <ReactEChartsCore option={yearlyOption} style={{ height: 200 }} echarts={echarts} />
              <div className="table-scroll max-h-[150px] overflow-auto mt-2">
                <table>
                  <thead><tr><th>{t('年份')}</th><th className="text-right">{t('年收入')}</th><th className="text-right">{t('月均')}</th><th className="text-right">{t('笔数')}</th></tr></thead>
                  <tbody>
                    {a.yearly.map(p => (
                      <tr key={p.key}>
                        <td>{p.key}</td>
                        <td className="text-right font-mono text-accent">{formatAmount(p.amount)}</td>
                        <td className="text-right font-mono">{formatAmount(p.amount / 12)}</td>
                        <td className="text-right text-muted">{p.count}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>

        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <PieIcon size={16} className="text-accent" />
            <div className="font-semibold">{t('收入分类')}</div>
          </div>
          {report.categories.length ? (
            <ReactEChartsCore option={buildPieOption(report.categories.map(c => ({ key: c.key, amount: parseFloat(c.amount) })), PALETTE, true)} style={{ height: 350 }} echarts={echarts} />
          ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>
      </div>

      {/* 平台来源 + 收入归属人（谁的钱进了谁账户） */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Landmark size={16} className="text-accent" />
            <div className="font-semibold">{t('收入平台来源')}</div>
          </div>
          <RankBarChart items={a.bySource} color={INCOME_COLOR} />
        </div>
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Users size={16} className="text-accent" />
            <div className="font-semibold">{t('按归属人看收入')}</div>
          </div>
          {(report.by_owner ?? []).length >= 2 ? (
            <>
              <div className="grid grid-cols-2 gap-3 mb-3">
                {report.by_owner!.map((o, i) => (
                  <div key={o.owner} className="border border-rule rounded-md p-3">
                    <div className="flex items-center gap-2">
                      <div className="w-2 h-2 rounded-full" style={{ background: PALETTE[i % PALETTE.length] }} />
                      <span className="font-semibold text-sm">{o.owner}</span>
                    </div>
                    <div className="text-lg font-bold mt-2 text-accent">¥{formatAmount(o.total)}</div>
                    <div className="text-xs text-muted">{o.count} {t('笔')} · {t('平均')} ¥{formatAmount(parseFloat(o.total) / (o.count || 1))}</div>
                  </div>
                ))}
              </div>
              <RankBarChart
                items={(report.by_owner ?? []).map(o => ({ key: o.owner, amount: parseFloat(o.total), count: o.count, lastTime: '' }))}
                color={INCOME_COLOR} height={180}
              />
            </>
          ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>
      </div>
    </div>
  )
}
