import { useEffect, useMemo, useState } from 'react'
import ReactEChartsCore from 'echarts-for-react/lib/core'
import * as echarts from 'echarts/core'
import { BarChart, LineChart, PieChart } from 'echarts/charts'
import {
  TitleComponent, TooltipComponent, LegendComponent, GridComponent,
  DatasetComponent,
} from 'echarts/components'
import { CanvasRenderer } from 'echarts/renderers'
import { TrendingUp, PieChart as PieIcon, BarChart3, Users, ChevronDown, ChevronRight, Flame, CalendarDays, Clock3, Store, Receipt, Sparkles } from 'lucide-react'
import { useApp } from '@/store/app'
import { listEntries, listOwners } from '@/core/ledger'
import { buildReport, type Report, type OwnerReport } from '@/core/reports'
import { buildInsights, type SpendingInsights } from '@/core/insights'
import { formatAmount } from '@/utils/format'
import { useI18n } from '@/i18n'

echarts.use([
  BarChart, LineChart, PieChart,
  TitleComponent, TooltipComponent, LegendComponent, GridComponent,
  DatasetComponent,
  CanvasRenderer,
])

type Kind = 'expense' | 'income'
type Grain = 'month' | 'year'

export default function ReportPage() {
  const { t } = useI18n()
  const { owners, setOwners, ownerFilter, setOwnerFilter } = useApp()
  const [kind, setKind] = useState<Kind>('expense')
  const [grain, setGrain] = useState<Grain>('month')
  const [rows, setRows] = useState<any[]>([])

  useEffect(() => { listOwners().then(setOwners) }, [])
  useEffect(() => {
    listEntries(undefined, 100000).then(setRows)
  }, [])

  const report: Report = useMemo(
    () => buildReport(rows as any, { grain, kind, owner: ownerFilter }),
    [rows, grain, kind, ownerFilter],
  )

  // 消费习惯：与支出报表同源（支出 + 独立退款做净额扣减），跟随归属人筛选
  const insights: SpendingInsights = useMemo(() => {
    const filtered = (rows as any[]).filter((r: any) => {
      if (kind === 'expense') return r.direction === 'expense' || r.direction === 'refund'
      return r.direction === kind
    }).filter((r: any) => !ownerFilter || r.owner === ownerFilter)
    return buildInsights(filtered as any)
  }, [rows, kind, ownerFilter])

  const palette = ['#00d4aa', '#ff6b9d', '#5da9ff', '#ffb454', '#b580ff', '#7ed957', '#ff8c42', '#6c5ce7']

  // === 时间趋势图 ===
  const periodsOption = useMemo(() => ({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', formatter: (p: any) => `${p[0].axisValue}<br/><span style="color:${palette[0]}">●</span> ${kind === 'expense' ? '支出' : '收入'} ¥${p[0].value}` },
    grid: { top: 20, left: 50, right: 20, bottom: 40 },
    xAxis: { type: 'category', data: report.periods.map(p => p.key), axisLabel: { color: '#8b93a7' } },
    yAxis: { type: 'value', axisLabel: { color: '#8b93a7' } },
    series: [{
      type: 'bar',
      data: report.periods.map(p => parseFloat(p.amount)),
      itemStyle: {
        color: kind === 'expense' ? '#ff6b9d' : '#00d4aa',
        borderRadius: [3, 3, 0, 0],
      },
    }],
  }), [report, kind])

  // === 分类饼图 ===
  const categoriesOption = useMemo(() => ({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'item', formatter: '{b}<br/>¥{c} ({d}%)' },
    legend: { bottom: 0, textStyle: { color: '#8b93a7', fontSize: 11 } },
    series: [{
      type: 'pie',
      radius: ['40%', '65%'],
      center: ['50%', '42%'],
      data: report.categories.map((c, i) => ({ name: c.key, value: parseFloat(c.amount), itemStyle: { color: palette[i % palette.length] } })),
      label: { show: false },
    }],
  }), [report])

  // === 平台柱图 ===
  const sourcesOption = useMemo(() => ({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis' },
    grid: { top: 20, left: 60, right: 20, bottom: 40 },
    xAxis: { type: 'category', data: report.sources.map(s => s.key), axisLabel: { color: '#8b93a7' } },
    yAxis: { type: 'value', axisLabel: { color: '#8b93a7' } },
    series: [{
      type: 'bar',
      data: report.sources.map(s => parseFloat(s.amount)),
      itemStyle: { color: '#5da9ff', borderRadius: [3, 3, 0, 0] },
    }],
  }), [report])

  const total = parseFloat(report.total || '0')
  const topCategory = report.category_tree[0]

  return (
    <div className="px-[5%] py-6">
      <div className="flex items-center justify-between flex-wrap gap-4 mb-6">
        <h1 className="text-2xl font-bold">{t("📊 报表")}</h1>
        <div className="flex items-center gap-3 flex-wrap">
          <select value={ownerFilter} onChange={e => setOwnerFilter(e.target.value)}>
            <option value="">{t("全部归属人（对比模式）")}</option>
            {owners.map(o => <option key={o} value={o}>{o}</option>)}
          </select>
          <div className="flex rounded-md border border-rule overflow-hidden">
            <button
              className={`px-3 py-1 text-xs ${kind === 'expense' ? 'bg-accent2/80 text-bg font-semibold' : 'bg-bg3 text-muted'}`}
              onClick={() => setKind('expense')}
            >{t("支出")}</button>
            <button
              className={`px-3 py-1 text-xs ${kind === 'income' ? 'bg-accent/80 text-bg font-semibold' : 'bg-bg3 text-muted'}`}
              onClick={() => setKind('income')}
            >{t("收入")}</button>
          </div>
          <div className="flex rounded-md border border-rule overflow-hidden">
            {(['month', 'year'] as Grain[]).map(g => (
              <button key={g}
                className={`px-3 py-1 text-xs ${grain === g ? 'bg-accent text-bg font-semibold' : 'bg-bg3 text-muted'}`}
                onClick={() => setGrain(g)}
              >{g === 'month' ? '按月' : '按年'}</button>
            ))}
          </div>
        </div>
      </div>

      {/* 顶部卡片 */}
      <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
        <div className="card">
          <div className="text-muted text-xs mb-1">{kind === 'expense' ? '总支出' : '总收入'}</div>
          <div className={`text-2xl font-bold ${kind === 'expense' ? 'text-accent2' : 'text-accent'}`}>¥{formatAmount(total)}</div>
        </div>
        <div className="card">
          <div className="text-muted text-xs mb-1">{t("笔数")}</div>
          <div className="text-2xl font-bold text-ink">{report.count}</div>
        </div>
        <div className="card">
          <div className="text-muted text-xs mb-1">{t("平均")}</div>
          <div className="text-2xl font-bold text-ink">
            {report.count ? `¥${formatAmount(total / report.count)}` : '-'}
          </div>
        </div>
        <div className="card">
          <div className="text-muted text-xs mb-1">{t("最大类别")}</div>
          <div className="text-lg font-bold text-ink truncate">{topCategory?.key || '-'}</div>
          <div className="text-xs text-muted">{topCategory ? `¥${formatAmount(topCategory.amount)}` : ''}</div>
        </div>
      </div>

      {/* by_owner 对比 */}
      {report.by_owner && report.by_owner.length >= 2 && (
        <div className="card mb-6">
          <div className="flex items-center gap-2 mb-4">
            <Users size={16} className="text-accent" />
            <div className="font-semibold">按归属人对比（{kind === 'expense' ? '支出' : '收入'}）</div>
          </div>
          <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-4">
            {report.by_owner.map((o, i) => (
              <div key={o.owner} className="border border-rule rounded-md p-3">
                <div className="flex items-center gap-2">
                  <div className="w-2 h-2 rounded-full" style={{ background: palette[i % palette.length] }} />
                  <span className="font-semibold text-sm">{o.owner}</span>
                </div>
                <div className={`text-xl font-bold mt-2 ${kind === 'expense' ? 'text-accent2' : 'text-accent'}`}>¥{formatAmount(o.total)}</div>
                <div className="text-xs text-muted mt-0.5">{o.count} 笔 · 平均 ¥{formatAmount(parseFloat(o.total) / o.count || 0)}</div>
              </div>
            ))}
          </div>
          <OwnerBarChart owners={report.by_owner} kind={kind} palette={palette} />
        </div>
      )}

      {/* 三张图 */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 mb-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <TrendingUp size={16} className="text-accent" />
            <div className="font-semibold">时间趋势（{grain === 'month' ? '按月' : '按年'}）</div>
          </div>
          {report.periods.length ? (
            <ReactEChartsCore option={periodsOption} style={{ height: 260 }} echarts={echarts} />
          ) : <div className="empty py-16 text-sm text-muted">{t("暂无数据")}</div>}
        </div>

        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <PieIcon size={16} className="text-accent" />
            <div className="font-semibold">{t("一级分类")}</div>
          </div>
          {report.categories.length ? (
            <ReactEChartsCore option={categoriesOption} style={{ height: 260 }} echarts={echarts} />
          ) : <div className="empty py-16 text-sm text-muted">{t("暂无数据")}</div>}
        </div>
      </div>

      {/* 平台 + 二级分类明细 */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <BarChart3 size={16} className="text-accent" />
            <div className="font-semibold">{t("平台分布")}</div>
          </div>
          {report.sources.length ? (
            <ReactEChartsCore option={sourcesOption} style={{ height: 260 }} echarts={echarts} />
          ) : <div className="empty py-16 text-sm text-muted">{t("暂无数据")}</div>}
        </div>

        <div className="card">
          <div className="font-semibold mb-3">{t("分类明细（含二级）")}</div>
          {report.category_tree.length ? (
            <CategoryTreeTable tree={report.category_tree} total={total} />
          ) : <div className="empty py-16 text-sm text-muted">{t("暂无数据")}</div>}
        </div>
      </div>

      {/* 消费习惯分析 */}
      {insights.expenseCount > 0 && (
        <SpendingHabits insights={insights} kind={kind} palette={palette} />
      )}
    </div>
  )
}

function SpendingHabits({ insights, kind, palette }: { insights: SpendingInsights; kind: Kind; palette: string[] }) {
  const { t } = useI18n()
  const h = insights.highlights
  const isExpense = kind === 'expense'
  const label = isExpense ? '消费' : '收入'

  // 星期分布：金额柱 + 笔数折线（双轴）
  const weekdayOption = {
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
    legend: { top: 0, textStyle: { color: '#8b93a7', fontSize: 11 }, data: ['金额', '笔数'] },
    grid: { top: 34, left: 55, right: 40, bottom: 30 },
    xAxis: { type: 'category', data: insights.weekday.map(b => b.key), axisLabel: { color: '#8b93a7', fontSize: 11 } },
    yAxis: [
      { type: 'value', axisLabel: { color: '#8b93a7', formatter: (v: number) => `¥${v}` } },
      { type: 'value', axisLabel: { color: '#8b93a7' }, splitLine: { show: false } },
    ],
    series: [
      {
        name: '金额', type: 'bar',
        data: insights.weekday.map((b, i) => ({
          value: b.amount,
          itemStyle: { color: b.key === h.peakWeekday?.key ? '#ffb454' : palette[0], borderRadius: [3, 3, 0, 0], opacity: b.key === h.peakWeekday?.key ? 1 : 0.75 },
        })),
      },
      { name: '笔数', type: 'line', yAxisIndex: 1, data: insights.weekday.map(b => b.count), smooth: true, lineStyle: { color: '#5da9ff', width: 2 }, itemStyle: { color: '#5da9ff' }, symbolSize: 6 },
    ],
  }

  // 24 小时时段柱图
  const hourOption = {
    backgroundColor: 'transparent',
    tooltip: {
      trigger: 'axis',
      formatter: (p: any) => `${String(p[0].axisValue).padStart(2, '0')}:00<br/>${label} ¥${p[0].value} · ${p[0].data.count || 0} 笔`,
    },
    grid: { top: 20, left: 50, right: 20, bottom: 30 },
    xAxis: { type: 'category', data: insights.hours.map(b => b.key), axisLabel: { color: '#8b93a7', fontSize: 9, interval: 1, formatter: (v: string) => v } },
    yAxis: { type: 'value', axisLabel: { color: '#8b93a7', formatter: (v: number) => `¥${v}` } },
    series: [{
      type: 'bar',
      data: insights.hours.map(b => ({
        value: b.amount, count: b.count,
        itemStyle: { color: String(b.key) === h.peakHour?.key ? '#ff6b9d' : '#5da9ff', borderRadius: [2, 2, 0, 0] },
      })),
    }],
  }

  // 时段分段（白天/晚上）饼图
  const daypartOption = {
    backgroundColor: 'transparent',
    tooltip: { trigger: 'item', formatter: (p: any) => `${p.name} ${p.data.range}<br/>¥${p.value} (${p.percent}%)` },
    legend: { bottom: 0, textStyle: { color: '#8b93a7', fontSize: 11 } },
    series: [{
      type: 'pie', radius: ['38%', '62%'], center: ['50%', '42%'],
      data: insights.dayparts.filter(b => b.amount > 0 || b.count > 0).map((b, i) => ({
        name: b.key, value: b.amount, range: b.range, itemStyle: { color: palette[i % palette.length] },
      })),
      label: { show: false },
    }],
  }

  // Top 商家横向柱图
  const merchantTop = insights.topMerchants.slice(0, 10)
  const merchantOption = {
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' }, formatter: (p: any) => `${p[0].name}<br/>¥${p[0].value} · ${merchantTop[p[0].dataIndex]?.count || 0} 笔` },
    grid: { top: 10, left: 110, right: 50, bottom: 20 },
    xAxis: { type: 'value', axisLabel: { color: '#8b93a7', formatter: (v: number) => `¥${v}` } },
    yAxis: {
      type: 'category', inverse: true,
      data: merchantTop.map(b => b.key.length > 12 ? b.key.slice(0, 12) + '…' : b.key),
      axisLabel: { color: '#8b93a7', fontSize: 10 },
    },
    series: [{
      type: 'bar', data: merchantTop.map((b, i) => ({ value: b.amount, itemStyle: { color: palette[i % palette.length], borderRadius: [0, 3, 3, 0] } })),
      label: { show: true, position: 'right', color: '#8b93a7', fontSize: 10, formatter: (p: any) => `¥${Number(p.value).toFixed(0)}` },
    }],
  }

  const wd = insights.workdayWeekend
  const diffPerDay = wd.weekend.avgPerDay - wd.workday.avgPerDay
  const diffPct = wd.workday.avgPerDay > 0 ? Math.abs(diffPerDay / wd.workday.avgPerDay * 100).toFixed(0) : '0'

  return (
    <div className="mt-8">
      <div className="flex items-center gap-2 mb-4">
        <Sparkles size={18} className="text-accent" />
        <div className="text-lg font-bold">{t("消费习惯分析")}</div>
        <span className="text-xs text-muted ml-1">基于时间 · 对方 · 单笔金额，{label} {insights.expenseCount} 笔 / 活跃 {insights.activeDays} 天</span>
      </div>

      {/* 关键结论卡 */}
      <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
        <InsightCard icon={<Flame size={15} />} label={`花钱最多月份`}
          value={h.peakMonth?.key || '-'} sub={h.peakMonth ? `¥${formatAmount(h.peakMonth.amount)} · ${h.peakMonth.count} 笔` : ''} color="text-accent2" />
        <InsightCard icon={<CalendarDays size={15} />} label={`最爱在${h.peakWeekday?.key || '—'}花钱`}
          value={h.peakWeekday?.key || '-'} sub={h.peakWeekday ? `¥${formatAmount(h.peakWeekday.amount)} · ${h.peakWeekday.count} 笔` : ''} color="text-amber" />
        <InsightCard icon={<Clock3 size={15} />} label="消费高峰时段"
          value={h.peakHour ? `${String(h.peakHour.key).padStart(2, '0')}:00` : '-'} sub={h.peakHour ? `¥${formatAmount(h.peakHour.amount)} · ${h.peakHour.count} 笔` : ''} color="text-blue" />
        <InsightCard icon={<Store size={15} />} label="最常光顾"
          value={h.topMerchant?.key || '-'} sub={h.topMerchant ? `¥${formatAmount(h.topMerchant.amount)} · ${h.topMerchant.count} 笔` : ''} color="text-purple" />
      </div>

      {/* 一句话结论 */}
      <div className="card mb-6 border-accent/30">
        <div className="text-xs text-muted mb-1">{t("一句话看消费习惯")}</div>
        <div className="text-sm leading-relaxed text-ink">
          {isExpense ? (
            <>
              {t("你最常在")} <b className="text-amber">{h.peakWeekday?.key || '—'}</b> {t("花钱、")}
              <b className="text-blue">{h.busyDaypartByCount?.key || '—'}</b>（{h.busyDaypartByCount?.range}）下单最频繁；
              <b className="text-accent2">{h.peakMonth?.key || '—'}</b> 是花费最高的月份（¥{formatAmount(h.peakMonth?.amount || 0)}）。
              周末日均 <b className={diffPerDay > 0 ? 'text-accent2' : 'text-accent'}>¥{formatAmount(wd.weekend.avgPerDay)}</b>，
              {diffPerDay > 0 ? '比' : '比'}工作日日均 ¥{formatAmount(wd.workday.avgPerDay)} {diffPerDay > 0 ? '高' : '低'} {diffPct}%。
              {h.largestEntry && <> {t("最大单笔是")} <b>¥{formatAmount(h.largestEntry.amount)}</b>（{h.largestEntry.counterparty || h.largestEntry.description.slice(0, 12)}）。</>}
            </>
          ) : (
            <>
              {t("收入最多在")} <b className="text-amber">{h.peakWeekday?.key || '—'}</b> {t("到账、")}
              <b className="text-blue">{h.peakHour?.key != null ? String(h.peakHour.key).padStart(2, '0') + ':00' : '—'}</b> {t("入账金额最高；")}
              <b className="text-accent">{h.peakMonth?.key || '—'}</b> 是收入最高的月份（¥{formatAmount(h.peakMonth?.amount || 0)}）。
            </>
          )}
        </div>
      </div>

      {/* 图表：星期 + 24小时 */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 mb-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <CalendarDays size={16} className="text-accent" />
            <div className="font-semibold">{t("星期分布")}</div>
            <span className="text-xs text-muted">{t("哪天花得多")}</span>
          </div>
          <ReactEChartsCore option={weekdayOption} style={{ height: 260 }} echarts={echarts} />
        </div>
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Clock3 size={16} className="text-accent" />
            <div className="font-semibold">{t("24 小时分布")}</div>
            <span className="text-xs text-muted">{t("什么时间下单")}</span>
          </div>
          <ReactEChartsCore option={hourOption} style={{ height: 260 }} echarts={echarts} />
        </div>
      </div>

      {/* 图表：时段分段 + 平台商家 */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 mb-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Flame size={16} className="text-accent" />
            <div className="font-semibold">{t("白天 vs 晚上")}</div>
            <span className="text-xs text-muted">{t("金额占比")}</span>
          </div>
          <ReactEChartsCore option={daypartOption} style={{ height: 260 }} echarts={echarts} />
        </div>
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Store size={16} className="text-accent" />
            <div className="font-semibold">{t("最常光顾 Top 10")}</div>
            <span className="text-xs text-muted">{t("按金额")}</span>
          </div>
          {merchantTop.length ? (
            <ReactEChartsCore option={merchantOption} style={{ height: 260 }} echarts={echarts} />
          ) : <div className="empty py-16 text-sm text-muted">{t("暂无数据")}</div>}
        </div>
      </div>

      {/* 工作日 vs 周末 对比 + 最大单笔榜 */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <CalendarDays size={16} className="text-accent" />
            <div className="font-semibold">{t("工作日 vs 周末")}</div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <DayTypeCard title={t("工作日")} amount={wd.workday.amount} count={wd.workday.count} avg={wd.workday.avgPerDay} days={wd.workday.days} color="#5da9ff" />
            <DayTypeCard title={t("周末")} amount={wd.weekend.amount} count={wd.weekend.count} avg={wd.weekend.avgPerDay} days={wd.weekend.days} color="#ff6b9d" />
          </div>
          <div className="text-xs text-muted mt-3">
            日均口径：工作日 {wd.workday.days} 天 · 周末 {wd.weekend.days} 天（仅有消费的日期计入）
          </div>
        </div>
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <Receipt size={16} className="text-accent" />
            <div className="font-semibold">{t("最大单笔 Top 10")}</div>
          </div>
          <div className="max-h-[260px] overflow-auto">
            <table>
              <thead><tr><th>#</th><th>{t("时间")}</th><th>{t("对方")}</th><th className="text-right">{t("金额")}</th></tr></thead>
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
      <div className="text-xl font-bold mt-2 text-ink">¥{formatAmount(avg)}<span className="text-xs text-muted font-normal"> {t("/天")}</span></div>
      <div className="text-xs text-muted mt-0.5">共 ¥{formatAmount(amount)} · {count} 笔 · {days} 天</div>
    </div>
  )
}

function OwnerBarChart({ owners, kind, palette }: { owners: OwnerReport[]; kind: Kind; palette: string[] }) {
  const total = owners.reduce((a, o) => a + parseFloat(o.total), 0) || 1
  const option = {
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', formatter: (p: any) => `${p[0].name}<br/>¥${p[0].value}` },
    grid: { top: 10, left: 60, right: 20, bottom: 40 },
    xAxis: { type: 'category', data: owners.map(o => o.owner), axisLabel: { color: '#8b93a7' } },
    yAxis: { type: 'value', axisLabel: { color: '#8b93a7' } },
    series: [{
      type: 'bar',
      data: owners.map((o, i) => ({
        value: parseFloat(o.total),
        itemStyle: { color: palette[i % palette.length], borderRadius: [3, 3, 0, 0] },
      })),
      label: {
        show: true, position: 'top',
        formatter: (p: any) => {
          const pct = ((p.value / total) * 100).toFixed(1)
          return `${pct}%`
        },
        color: '#8b93a7', fontSize: 11,
      },
    }],
  } as any
  return <ReactEChartsCore option={option} style={{ height: 220 }} echarts={echarts} />
}

function CategoryTreeTable({ tree, total }: { tree: Report['category_tree']; total: number }) {
  const { t } = useI18n()
  const [opened, setOpened] = useState<Record<string, boolean>>({})
  // 一级占比 = 本类金额 / 报表总额；二级占比 = 本二级金额 / 所属一级金额
  const pct = (part: number, whole: number) => whole > 0 ? `${((part / whole) * 100).toFixed(1)}%` : '-'
  return (
    <div className="max-h-[260px] overflow-auto">
      <table>
        <thead>
          <tr>
            <th className="w-[30px]"></th>
            <th>{t("分类")}</th>
            <th className="w-[100px] text-right">{t("金额")}</th>
            <th className="w-[80px] text-right">{t("占比")}</th>
          </tr>
        </thead>
        <tbody>
          {tree.map(c => {
            const isOpen = opened[c.key]
            const cAmt = parseFloat(c.amount)
            return (
              <>
                <tr key={c.key} className="cursor-pointer hover:bg-bg3/60" onClick={() => setOpened({ ...opened, [c.key]: !isOpen })}>
                  <td>{c.children.length ? (isOpen ? <ChevronDown size={14} /> : <ChevronRight size={14} />) : null}</td>
                  <td className="font-medium">{c.key}</td>
                  <td className="text-right font-mono">{formatAmount(c.amount)}</td>
                  <td className="text-right text-muted text-xs">{pct(cAmt, total)}</td>
                </tr>
                {isOpen && c.children.map(s => (
                  <tr key={s.key} className="text-xs bg-bg3/20">
                    <td></td>
                    <td className="pl-6 text-muted">{s.key}</td>
                    <td className="text-right font-mono">{formatAmount(s.amount)}</td>
                    <td className="text-right text-muted text-xs" title={`占 ${c.key} ${pct(parseFloat(s.amount), cAmt)}`}>
                      {pct(parseFloat(s.amount), total)}
                    </td>
                  </tr>
                ))}
              </>
            )
          })}
        </tbody>
      </table>
    </div>
  )
}
