// 报表三视图共用图表片段
import { Fragment, useState } from 'react'
import { ChevronDown, ChevronRight } from 'lucide-react'
import ReactEChartsCore from 'echarts-for-react/lib/core'
import * as echarts from 'echarts/core'
import { BarChart, LineChart, PieChart } from 'echarts/charts'
import {
  TitleComponent, TooltipComponent, LegendComponent, GridComponent, DatasetComponent,
} from 'echarts/components'
import { CanvasRenderer } from 'echarts/renderers'
import type { RankItem } from '@/core/analytics'
import type { PeriodGrain } from '@/core/analytics'
import type { Report } from '@/core/reports'
import { formatAmount } from '@/utils/format'
import { useI18n } from '@/i18n'

echarts.use([
  BarChart, LineChart, PieChart,
  TitleComponent, TooltipComponent, LegendComponent, GridComponent, DatasetComponent,
  CanvasRenderer,
])

export { echarts, ReactEChartsCore }
export const PALETTE = ['#00d4aa', '#ff6b9d', '#5da9ff', '#ffb454', '#b580ff', '#7ed957', '#ff8c42', '#6c5ce7']
export const EXPENSE_COLOR = '#ff6b9d'
export const INCOME_COLOR = '#00d4aa'
export const AXIS_COLOR = '#8b93a7'

export function periodLabel(key: string, grain: PeriodGrain): string {
  if (grain === 'day') return key.slice(5)
  if (grain === 'year') return key
  return key.slice(2)
}

export function buildPieOption(cats: { key: string; amount: number; count?: number }[], palette = PALETTE, colorByIndex = false) {
  return {
    backgroundColor: 'transparent',
    tooltip: {
      trigger: 'item',
      formatter: (p: any) => `${p.name}<br/>¥${formatAmount(p.value)} (${p.percent}%)${p.data.count != null ? `<br/>${p.data.count} 笔` : ''}`,
    },
    legend: { bottom: 0, textStyle: { color: AXIS_COLOR, fontSize: 11 } },
    series: [{
      type: 'pie',
      radius: ['40%', '65%'],
      center: ['50%', '42%'],
      data: cats.map((c, i) => ({
        name: c.key,
        value: c.amount,
        count: c.count,
        itemStyle: colorByIndex ? { color: palette[i % palette.length] } : undefined,
      })),
      label: { show: false },
    }],
  }
}

export function MetricCard({ label, value, sub, tone }: { label: string; value: string; sub?: string; tone?: 'income' | 'expense' | 'plain' }) {
  const cls = tone === 'income' ? 'text-accent' : tone === 'expense' ? 'text-accent2' : 'text-ink'
  return (
    <div className="card">
      <div className="text-muted text-xs mb-1">{label}</div>
      <div className={`text-2xl font-bold truncate ${cls}`} title={value}>{value}</div>
      {sub && <div className="text-xs text-muted truncate" title={sub}>{sub}</div>}
    </div>
  )
}

/** 一级 + 二级分类明细表；占比分母统一为当前视图总额 */
export function CategoryTreeTable({ tree, total }: { tree: Report['category_tree']; total: number }) {
  const { t } = useI18n()
  const [opened, setOpened] = useState<Record<string, boolean>>({})
  const pct = (part: number, whole: number) => whole > 0 ? `${((part / whole) * 100).toFixed(1)}%` : '-'
  return (
    <div className="table-scroll max-h-[280px] overflow-auto">
      <table>
        <thead>
          <tr>
            <th className="w-[30px]"></th>
            <th>{t('分类')}</th>
            <th className="w-[100px] text-right">{t('金额')}</th>
            <th className="w-[80px] text-right">{t('占比')}</th>
          </tr>
        </thead>
        <tbody>
          {tree.map(c => {
            const isOpen = opened[c.key]
            const cAmt = parseFloat(c.amount)
            return (
              <Fragment key={c.key}>
                <tr className="cursor-pointer hover:bg-bg3/60" onClick={() => setOpened({ ...opened, [c.key]: !isOpen })}>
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
                    <td className="text-right text-muted text-xs" title={`${t('占')} ${c.key} ${pct(parseFloat(s.amount), cAmt)}`}>
                      {pct(parseFloat(s.amount), total)}
                    </td>
                  </tr>
                ))}
              </Fragment>
            )
          })}
        </tbody>
      </table>
    </div>
  )
}

/** 横向排行榜：金额榜 / 笔数榜共用 */
export function RankBarChart({
  items, mode = 'amount', color = INCOME_COLOR, height = 260, limit = 10,
}: {
  items: RankItem[]
  mode?: 'amount' | 'count'
  color?: string
  height?: number
  limit?: number
}) {
  const { t } = useI18n()
  const top = items.slice(0, limit)
  if (!top.length) return <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>
  const option = {
    backgroundColor: 'transparent',
    tooltip: {
      trigger: 'axis',
      axisPointer: { type: 'shadow' },
      formatter: (p: any) => {
        const item = top[p[0].dataIndex]
        return `${item.key}<br/>${t('金额')} ¥${formatAmount(item.amount)} · ${t('笔数')} ${item.count}${item.lastTime ? `<br/>${t('最近一笔')} ${item.lastTime.slice(0, 10)}` : ''}`
      },
    },
    grid: { top: 10, left: 110, right: 60, bottom: 24 },
    xAxis: { type: 'value', axisLabel: { color: AXIS_COLOR, formatter: (v: number) => mode === 'amount' ? `¥${v}` : String(v) } },
    yAxis: {
      type: 'category',
      inverse: true,
      data: top.map(b => b.key.length > 10 ? b.key.slice(0, 10) + '…' : b.key),
      axisLabel: { color: AXIS_COLOR, fontSize: 10 },
    },
    series: [{
      type: 'bar',
      data: top.map((b, i) => ({
        value: mode === 'amount' ? b.amount : b.count,
        itemStyle: { color: i === 0 ? '#ffb454' : color, borderRadius: [0, 3, 3, 0] },
      })),
      label: {
        show: true, position: 'right', color: AXIS_COLOR, fontSize: 10,
        formatter: (p: any) => mode === 'amount' ? `¥${formatAmount(p.value)}` : `${p.value} 笔`,
      },
    }],
  }
  return <ReactEChartsCore option={option} style={{ height }} echarts={echarts} />
}
