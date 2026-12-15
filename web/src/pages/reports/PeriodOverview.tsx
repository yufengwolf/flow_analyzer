// 周期概览卡片：全部年份按年、单一年份按月，进一步可细化到日。
// 所有视图共用同一组卡片，避免「总览是全年、趋势却是全部历史」的错位。

import { CalendarDays } from 'lucide-react'
import type { FlowPoint, PeriodGrain } from '@/core/analytics'
import { periodLabelFor } from '@/core/reportScope'
import { formatAmount } from '@/utils/format'
import { useI18n } from '@/i18n'

export default function PeriodOverview({
  flows, grain, isAllYears,
}: {
  flows: FlowPoint[]
  grain: PeriodGrain
  isAllYears: boolean
}) {
  const { t, lang } = useI18n()
  const title = grain === 'year' ? t('年度概览') : grain === 'day' ? t('每日概览') : t('月度概览')
  const hint = isAllYears
    ? t('全部年份按年汇总')
    : grain === 'day'
      ? t('当前年份按日拆解')
      : t('当前年份按月拆解')

  return (
    <div className="card mb-6">
      <div className="flex items-center justify-between gap-3 flex-wrap mb-4">
        <div className="flex items-center gap-2">
          <CalendarDays size={16} className="text-accent" />
          <div className="font-semibold">{title}</div>
          <span className="text-xs text-muted">{hint}</span>
        </div>
        <div className="text-xs text-muted">
          {t('共')} {flows.length} {grain === 'year' ? t('个年份') : grain === 'day' ? t('天') : t('个月')}
        </div>
      </div>
      {flows.length ? (
        <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 lg:grid-cols-6 gap-3 max-h-[420px] overflow-auto pr-1">
          {flows.map(p => {
            const netTone = p.net >= 0 ? 'text-accent' : 'text-accent2'
            return (
              <div key={p.key} className="border border-rule rounded-md p-3 bg-bg3/30" title={grain === 'day' ? p.key : undefined}>
                <div className="text-sm font-semibold text-ink mb-2">
                  {periodLabelFor(p.key, grain, lang === 'zh' ? '年' : '', lang === 'zh' ? '月' : '')}
                </div>
                <div className="text-xs text-accent">{t('收')} ¥{formatAmount(p.income)}</div>
                {p.expense < 0
                  ? <div className="text-xs text-accent">{t('退款')} ¥{formatAmount(Math.abs(p.expense))}</div>
                  : <div className="text-xs text-accent2">{t('支')} ¥{formatAmount(p.expense)}</div>}
                <div className={`text-xs font-semibold mt-0.5 ${netTone}`}>
                  {t('净')} {p.net >= 0 ? '+' : '-'}¥{formatAmount(Math.abs(p.net))}
                </div>
                <div className="text-[11px] text-muted mt-1">
                  {p.incomeCount + p.expenseCount} {t('笔')}
                </div>
              </div>
            )
          })}
        </div>
      ) : <div className="empty py-16 text-sm text-muted">{t('暂无数据')}</div>}
    </div>
  )
}
