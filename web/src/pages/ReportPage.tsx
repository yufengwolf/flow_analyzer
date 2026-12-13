import { useEffect, useMemo, useState } from 'react'
import ReactEChartsCore from 'echarts-for-react/lib/core'
import * as echarts from 'echarts/core'
import { BarChart, LineChart, PieChart } from 'echarts/charts'
import {
  TitleComponent, TooltipComponent, LegendComponent, GridComponent,
  DatasetComponent,
} from 'echarts/components'
import { CanvasRenderer } from 'echarts/renderers'
import { TrendingUp, PieChart as PieIcon, BarChart3, Users, ChevronDown, ChevronRight } from 'lucide-react'
import { useApp } from '@/store/app'
import { listEntries, listOwners } from '@/core/ledger'
import { buildReport, type Report, type OwnerReport } from '@/core/reports'
import { formatAmount } from '@/utils/format'

echarts.use([
  BarChart, LineChart, PieChart,
  TitleComponent, TooltipComponent, LegendComponent, GridComponent,
  DatasetComponent,
  CanvasRenderer,
])

type Kind = 'expense' | 'income'
type Grain = 'month' | 'year'

export default function ReportPage() {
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
    <div className="p-6 max-w-7xl">
      <div className="flex items-center justify-between flex-wrap gap-4 mb-6">
        <h1 className="text-2xl font-bold">📊 报表</h1>
        <div className="flex items-center gap-3 flex-wrap">
          <select value={ownerFilter} onChange={e => setOwnerFilter(e.target.value)}>
            <option value="">全部归属人（对比模式）</option>
            {owners.map(o => <option key={o} value={o}>{o}</option>)}
          </select>
          <div className="flex rounded-md border border-rule overflow-hidden">
            <button
              className={`px-3 py-1 text-xs ${kind === 'expense' ? 'bg-accent2/80 text-bg font-semibold' : 'bg-bg3 text-muted'}`}
              onClick={() => setKind('expense')}
            >支出</button>
            <button
              className={`px-3 py-1 text-xs ${kind === 'income' ? 'bg-accent/80 text-bg font-semibold' : 'bg-bg3 text-muted'}`}
              onClick={() => setKind('income')}
            >收入</button>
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
          <div className="text-muted text-xs mb-1">笔数</div>
          <div className="text-2xl font-bold text-ink">{report.count}</div>
        </div>
        <div className="card">
          <div className="text-muted text-xs mb-1">平均</div>
          <div className="text-2xl font-bold text-ink">
            {report.count ? `¥${formatAmount(total / report.count)}` : '-'}
          </div>
        </div>
        <div className="card">
          <div className="text-muted text-xs mb-1">最大类别</div>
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
          ) : <div className="empty py-16 text-sm text-muted">暂无数据</div>}
        </div>

        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <PieIcon size={16} className="text-accent" />
            <div className="font-semibold">一级分类</div>
          </div>
          {report.categories.length ? (
            <ReactEChartsCore option={categoriesOption} style={{ height: 260 }} echarts={echarts} />
          ) : <div className="empty py-16 text-sm text-muted">暂无数据</div>}
        </div>
      </div>

      {/* 平台 + 二级分类明细 */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="card">
          <div className="flex items-center gap-2 mb-3">
            <BarChart3 size={16} className="text-accent" />
            <div className="font-semibold">平台分布</div>
          </div>
          {report.sources.length ? (
            <ReactEChartsCore option={sourcesOption} style={{ height: 260 }} echarts={echarts} />
          ) : <div className="empty py-16 text-sm text-muted">暂无数据</div>}
        </div>

        <div className="card">
          <div className="font-semibold mb-3">分类明细（含二级）</div>
          {report.category_tree.length ? (
            <CategoryTreeTable tree={report.category_tree} total={total} />
          ) : <div className="empty py-16 text-sm text-muted">暂无数据</div>}
        </div>
      </div>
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
  const [opened, setOpened] = useState<Record<string, boolean>>({})
  // 一级占比 = 本类金额 / 报表总额；二级占比 = 本二级金额 / 所属一级金额
  const pct = (part: number, whole: number) => whole > 0 ? `${((part / whole) * 100).toFixed(1)}%` : '-'
  return (
    <div className="max-h-[260px] overflow-auto">
      <table>
        <thead>
          <tr>
            <th className="w-[30px]"></th>
            <th>分类</th>
            <th className="w-[100px] text-right">金额</th>
            <th className="w-[80px] text-right">占比</th>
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
