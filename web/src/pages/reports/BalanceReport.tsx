// 综合视图：回答「收支是否平衡、钱留在哪里」
import { useMemo } from 'react'
import ReactEChartsCore from 'echarts-for-react/lib/core'
import type { BalanceAnalytics, FlowPoint, PeriodGrain } from '@/core/analytics'
import { buildReport } from '@/core/reports'
import type { LedgerEntry } from '@/core/types'
import { formatAmount } from '@/utils/format'
import { sourceLabel } from '@/core/parsers/registry'
import { useI18n } from '@/i18n'
import { Scale, CalendarDays, Users, ArrowLeftRight, Landmark, PieChart as PieIcon, TrendingUp } from 'lucide-react'
import {
  echarts, EXPENSE_COLOR, INCOME_COLOR, AXIS_COLOR,
  MetricCard, CategoryTreeTable,
} from './ui'

export default function BalanceReport({
  rows, owner, grain, analytics, isAllYears,
}: {
  rows: LedgerEntry[]
  owner: string
  grain: PeriodGrain
  analytics: BalanceAnalytics
  isAllYears: boolean
}) {
  const { t } = useI18n()
  const b = analytics
  const expenseReport = useMemo(
    () => buildReport(rows as any, { grain: 'month', kind: 'expense', owner }),
    [rows, owner],
  )
  const incomeReport = useMemo(
    () => buildReport(rows as any, { grain: 'month', kind: 'income', owner }),
    [rows, owner],
  )

  const trendOption = useMemo(() => ({
    backgroundColor: 'transparent',
    tooltip: {
      trigger: 'axis',
      axisPointer: { type: 'shadow' },
      formatter: (p: any) => {
        const m = b.periods[p[0].dataIndex]
        return `${m.key}<br/>${t('收入')} ¥${formatAmount(m.income)} · ${t('支出')} ¥${formatAmount(m.expense)}<br/>${t('净结余')} ¥${formatAmount(m.net)}<br/>${t('累计结余')} ¥${formatAmount(m.cumulative)}`
      },
    },
    legend: { top: 0, textStyle: { color: AXIS_COLOR, fontSize: 11 }, data: [t('净结余'), t('累计结余')] },
    grid: { top: 34, left: 56, right: 60, bottom: 34 },
    xAxis: { type: 'category', data: b.periods.map(p => p.key.slice(2)), axisLabel: { color: AXIS_COLOR } },
    yAxis: [
      { type: 'value', axisLabel: { color: AXIS_COLOR, formatter: (v: number) => `¥${v}` } },
      { type: 'value', axisLabel: { color: AXIS_COLOR, formatter: (v: number) => `¥${v}` }, splitLine: { show: false } },
    ],
    series: [
      {
        name: t('净结余'), type: 'bar',
        data: b.periods.map(p => ({ value: p.net, itemStyle: { color: p.net >= 0 ? INCOME_COLOR : EXPENSE_COLOR, borderRadius: p.net >= 0 ? [3, 3, 0, 0] : [0, 0, 3, 3] } })),
      },
      {
        name: t('累计结余'), type: 'line', yAxisIndex: 1, data: b.periods.map(p => p.cumulative),
        smooth: true, lineStyle: { color: '#5da9ff', width: 2 }, itemStyle: { color: '#5da9ff' }, symbol: 'none',
      },
    ],
  }), [b.periods, t])

  const yearOption = useMemo(() => ({
    backgroundColor: 'transparent',
    tooltip: {
      trigger: 'axis', axisPointer: { type: 'shadow' },
      formatter: (p: any) => {
        const y = b.years[p[0].dataIndex]
        return `${y.key}<br/>${t('收入')} ¥${formatAmount(y.income)}<br/>${t('支出')} ¥${formatAmount(y.expense)}<br/>${t('净结余')} ¥${formatAmount(y.net)}（${y.income ? (y.net / y.income * 100).toFixed(1) : '0'}%）`
      },
    },
    legend: { top: 0, textStyle: { color: AXIS_COLOR, fontSize: 11 }, data: [t('收入'), t('支出'), t('净结余')] },
    grid: { top: 34, left: 56, right: 20, bottom: 30 },
    xAxis: { type: 'category', data: b.years.map(p => p.key), axisLabel: { color: AXIS_COLOR } },
    yAxis: { type: 'value', axisLabel: { color: AXIS_COLOR, formatter: (v: number) => `¥${v}` } },
    series: [
      { name: t('收入'), type: 'bar', data: b.years.map(p => p.income), itemStyle: { color: INCOME_COLOR, borderRadius: [3, 3, 0, 0] } },
      { name: t('支出'), type: 'bar', data: b.years.map(p => p.expense), itemStyle: { color: EXPENSE_COLOR, borderRadius: [3, 3, 0, 0] } },
      { name: t('净结余'), type: 'line', data: b.years.map(p => p.net), smooth: true, lineStyle: { color: '#ffb454', width: 2 }, itemStyle: { color: '#ffb454' } },
    ],
  }), [b.years, t])

  const owners = b.byOwner.slice(0, 10)
  const ownerOption = useMemo(() => ({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
    legend: { top: 0, textStyle: { color: AXIS_COLOR, fontSize: 11 }, data: [t('收入'), t('支出')] },
    grid: { top: 34, left: 70, right: 20, bottom: 24 },
    xAxis: { type: 'value', axisLabel: { color: AXIS_COLOR, formatter: (v: number) => `¥${v}` } },
    yAxis: { type: 'category', inverse: true, data: owners.map(o => o.key), axisLabel: { color: AXIS_COLOR, fontSize: 10 } },
    series: [
      { name: t('收入'), type: 'bar', data: owners.map(o => o.income), itemStyle: { color: INCOME_COLOR, borderRadius: [0, 3, 3, 0] } },
      { name: t('支出'), type: 'bar', data: owners.map(o => o.expense), itemStyle: { color: EXPENSE_COLOR, borderRadius: [0, 3, 3, 0] } },
    ],
  }), [owners, t])

  const counterparties = b.byCounterparty.slice(0, 10)
  const relationOption = useMemo(() => ({
    backgroundColor: 'transparent',
    tooltip: {
      trigger: 'axis', axisPointer: { type: 'shadow' },
      formatter: (p: any) => {
        const c = counterparties[p[0].dataIndex]
        return `${c.key}<br/>${t('收入')} ¥${formatAmount(c.income)} · ${t('支出')} ¥${formatAmount(c.expense)}<br/>${t('净往来')} ¥${formatAmount(c.net)}`
      },
    },
    grid: { top: 10, left: 110, right: 60, bottom: 24 },
    xAxis: { type: 'value', axisLabel: { color: AXIS_COLOR, formatter: (v: number) => `¥${v}` } },
    yAxis: { type: 'category', inverse: true, data: counterparties.map(o => o.key.length > 11 ? o.key.slice(0, 11) + '…' : o.key), axisLabel: { color: AXIS_COLOR, fontSize: 10 } },
    series: [{
      type: 'bar',
      data: counterparties.map(c => ({ value: Math.abs(c.net), net: c.net, itemStyle: { color: c.net >= 0 ? INCOME_COLOR : EXPENSE_COLOR, borderRadius: [0, 3, 3, 0] } })),
      label: {
        show: true, position: 'right', color: AXIS_COLOR, fontSize: 10,
        formatter: (p: any) => `${p.data.net >= 0 ? '+' : '-'}¥${formatAmount(Math.abs(p.data.net))}`,
      },
    }],
  }), [counterparties, t])

  const sources = b.bySource.slice(0, 10).sort((x, y) => y.net - x.net)
  const sourceOption = useMemo(() => ({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
    legend: { top: 0, textStyle: { color: AXIS_COLOR, fontSize: 11 }, data: [t('收入'), t('支出')] },
    grid: { top: 34, left: 64, right: 20, bottom: 24 },
    xAxis: { type: 'value', axisLabel: { color: AXIS_COLOR, formatter: (v: number) => `¥${v}` } },
    yAxis: { type: 'category', inverse: true, data: sources.map(o => sourceLabel(o.key)), axisLabel: { color: AXIS_COLOR, fontSize: 10 } },
    series: [
      { name: t('收入'), type: 'bar', data: sources.map(o => o.income), itemStyle: { color: INCOME_COLOR, borderRadius: [0, 3, 3, 0] } },
      { name: t('支出'), type: 'bar', data: sources.map(o => o.expense), itemStyle: { color: EXPENSE_COLOR, borderRadius: [0, 3, 3, 0] } },
    ],
  }), [sources, t])

  const unit = grain === 'year' ? t('个年份') : grain === 'day' ? t('天') : t('个月')
  const periodNoun = grain === 'year' ? t('年份') : grain === 'day' ? t('日期') : t('月份')
  const netTone = b.net >= 0 ? 'income' as const : 'expense' as const
  const expenseTotal = parseFloat(expenseReport.total || '0')
  const incomeTotal = parseFloat(incomeReport.total || '0')

  return (
    <div>
      <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
        <MetricCard label={t('总收入')} value={`¥${formatAmount(b.income)}`} sub={`${b.incomeCount} ${t('笔')}`} tone="income" />
        <MetricCard label={t('总支出')} value={`¥${formatAmount(b.expense)}`} sub={`${b.expenseCount} ${t('笔')}（${t('已扣退款')}）`} tone="expense" />
        <MetricCard label={t('净结余')} value={`${b.net >= 0 ? '+' : '-'}¥${formatAmount(Math.abs(b.net))}`} sub={b.net >= 0 ? t('收大于支') : t('支大于收')} tone={netTone} />
        <MetricCard label={t('结余率')} value={`${b.rate}%`} sub={t('净结余 / 总收入')} tone={b.rate >= 0 ? 'income' : 'expense'} />
      </div>

      <div className="card mb-6 border-accent/30">
        <div className="flex items-center gap-2 mb-2 text-sm font-semibold"><Scale size={16} className="text-accent" />{t('一句话看收支平衡')}</div>
        <div className="text-sm leading-relaxed text-ink">
          {b.periods.length ? (
            <>
              {t('本期收入')} <b className="text-accent">¥{formatAmount(b.income)}</b>，{t('支出')} <b className="text-accent2">¥{formatAmount(b.expense)}</b>，
              {t('净结余')} <b className={netTone === 'income' ? 'text-accent' : 'text-accent2'}>¥{formatAmount(b.net)}</b>（{b.rate}%）。
              {t('其中')} <b>{b.surplusMonths}</b> {periodNoun}{t('盈余、')}<b>{b.deficitMonths}</b> {periodNoun}{t('赤字')}；
              {b.bestMonth && <> {t('最大盈余')} {b.bestMonth.key} <b className="text-accent">¥{formatAmount(b.bestMonth.net)}</b>。</>}
              {b.worstMonth && <> {t('最大赤字')} {b.worstMonth.key} <b className="text-accent2">¥{formatAmount(Math.abs(b.worstMonth.net))}</b>。</>}
            </>
          ) : t('暂无数据')}
        </div>
      </div>

      {/* 月度净结余 + 累计结余 */}
      <div className="card mb-6">
        <div className="flex items-center gap-2 mb-3">
          <TrendingUp size={16} className="text-accent" />
          <div className="font-semibold">
            {grain === 'year' ? t('年度净结余与累计结余') : grain === 'day' ? t('每日净结余与累计结余') : t('月度净结余与累计结余')}
          </div>
          <span className="text-xs text-muted">{t('柱为当期盈亏，线为累计')}</span>
        </div>
        {b.periods.length ? (
          <ReactEChartsCore option={trendOption} style={{ height: 280 }} echarts={echarts} />
        ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
      </div>

      {/* 盈亏节奏 */}
      <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
        <MetricCard label={`${t('盈余')}${periodNoun}`} value={`${b.surplusMonths} ${unit}`} sub={t('净结余为正')} tone="income" />
        <MetricCard label={`${t('赤字')}${periodNoun}`} value={`${b.deficitMonths} ${unit}`} sub={t('净结余为负')} tone="expense" />
        <MetricCard label={`${t('最大盈余')}${periodNoun}`} value={b.bestMonth?.key || '-'} sub={b.bestMonth ? `¥${formatAmount(b.bestMonth.net)}` : ''} tone="income" />
        <MetricCard label={`${t('最大赤字')}${periodNoun}`} value={b.worstMonth?.key || '-'} sub={b.worstMonth ? `-¥${formatAmount(Math.abs(b.worstMonth.net))}` : ''} tone="expense" />
      </div>

      {/* 年度收支只在「全部年份」出现；单一年份的节奏已由顶部概览和趋势图承担 */}
      {isAllYears && (
        <div className="card mb-6">
          <div className="flex items-center gap-2 mb-3">
            <CalendarDays size={16} className="text-accent" />
            <div className="font-semibold">{t('年度收支结余')}</div>
          </div>
          {b.years.length ? (
            <>
              <ReactEChartsCore option={yearOption} style={{ height: 250 }} echarts={echarts} />
              <div className="table-scroll max-h-[220px] overflow-auto mt-2">
                <table>
                  <thead><tr>
                    <th>{t('年份')}</th><th className="text-right">{t('收入')}</th><th className="text-right">{t('支出')}</th>
                    <th className="text-right">{t('净结余')}</th><th className="text-right">{t('结余率')}</th>
                  </tr></thead>
                  <tbody>
                    {b.years.map(y => (
                      <tr key={y.key}>
                        <td>{y.key}</td>
                        <td className="text-right font-mono text-accent">{formatAmount(y.income)}</td>
                        <td className="text-right font-mono text-accent2">{formatAmount(y.expense)}</td>
                        <td className={`text-right font-mono ${y.net >= 0 ? 'text-accent' : 'text-accent2'}`}>{y.net >= 0 ? '+' : '-'}{formatAmount(Math.abs(y.net))}</td>
                        <td className="text-right text-muted">{y.income ? (y.net / y.income * 100).toFixed(1) : '0'}%</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>
      )}

      {/* 归属人 / 平台：净结余视角 */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 mb-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Users size={16} className="text-accent" />
            <div className="font-semibold">{t('按归属人看净结余')}</div>
          </div>
          {owners.length ? (
            <>
              <ReactEChartsCore option={ownerOption} style={{ height: 220 }} echarts={echarts} />
              <div className="table-scroll max-h-[120px] overflow-auto mt-2">
                <table>
                  <thead><tr><th>{t('归属人')}</th><th className="text-right">{t('收入')}</th><th className="text-right">{t('支出')}</th><th className="text-right">{t('净结余')}</th></tr></thead>
                  <tbody>
                    {b.byOwner.map(o => <FlowRow key={o.key} flow={o} />)}
                  </tbody>
                </table>
              </div>
            </>
          ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Landmark size={16} className="text-accent" />
            <div className="font-semibold">{t('平台净流入')}</div>
          </div>
          {sources.length ? <ReactEChartsCore option={sourceOption} style={{ height: 280 }} echarts={echarts} /> : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>
      </div>

      {/* 往来净额：同一个人既给钱又收钱 */}
      <div className="card mb-6">
        <div className="flex items-center gap-2 mb-3">
          <ArrowLeftRight size={16} className="text-accent" />
          <div className="font-semibold">{t('资金往来净额 Top 10')}</div>
          <span className="text-xs text-muted">{t('正数净流入，负数净流出')}</span>
        </div>
        {counterparties.length ? (
          <ReactEChartsCore option={relationOption} style={{ height: 300 }} echarts={echarts} />
        ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
      </div>

      {/* 收支分类明细并列 */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <PieIcon size={16} className="text-accent2" />
            <div className="font-semibold text-accent2">{t('支出分类明细')}</div>
          </div>
          {expenseReport.category_tree.length ? (
            <CategoryTreeTable tree={expenseReport.category_tree} total={expenseTotal} />
          ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <PieIcon size={16} className="text-accent" />
            <div className="font-semibold text-accent">{t('收入分类明细')}</div>
          </div>
          {incomeReport.category_tree.length ? (
            <CategoryTreeTable tree={incomeReport.category_tree} total={incomeTotal} />
          ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
        </div>
      </div>
    </div>
  )
}

function FlowRow({ flow }: { flow: FlowPoint }) {
  return (
    <tr>
      <td>{flow.key}</td>
      <td className="text-right font-mono text-accent">{formatAmount(flow.income)}</td>
      <td className="text-right font-mono text-accent2">{formatAmount(flow.expense)}</td>
      <td className={`text-right font-mono ${flow.net >= 0 ? 'text-accent' : 'text-accent2'}`}>
        {flow.net >= 0 ? '+' : '-'}{formatAmount(Math.abs(flow.net))}
      </td>
    </tr>
  )
}
