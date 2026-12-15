// 报表入口：顶层先选统计范围（默认最近一年 / 历史年份 / 全部年份），三个视图共用同一份裁剪后的流水。
// 范围决定卡片粒度：全部年份 → 按年；单一年份 → 按月，可再切到按日。

import { useEffect, useMemo, useState } from 'react'
import { listEntries, listOwners } from '@/core/ledger'
import { buildBalanceAnalytics, type PeriodGrain } from '@/core/analytics'
import {
  ALL_YEARS, defaultScope, grainFor, scopeRows, yearOptions, type DetailGrain,
} from '@/core/reportScope'
import { useApp } from '@/store/app'
import { useI18n } from '@/i18n'
import type { LedgerEntry } from '@/core/types'
import PeriodOverview from './reports/PeriodOverview'
import IncomeReport from './reports/IncomeReport'
import ExpenseReport from './reports/ExpenseReport'
import BalanceReport from './reports/BalanceReport'

type Kind = 'expense' | 'income' | 'combined'

export default function ReportPage() {
  const { t, lang } = useI18n()
  const { owners, setOwners, ownerFilter, setOwnerFilter, dbReady } = useApp()
  const [kind, setKind] = useState<Kind>('expense')
  const [scope, setScope] = useState('')
  const [detail, setDetail] = useState<DetailGrain>('month')
  const [rows, setRows] = useState<LedgerEntry[]>([])

  // 等启动去重完成后再读库，避免存量数据首次打开时短暂显示重复金额
  useEffect(() => { if (dbReady) listOwners().then(setOwners) }, [dbReady])
  useEffect(() => { if (dbReady) listEntries(undefined, 100000).then(r => setRows(r as LedgerEntry[])) }, [dbReady])

  const years = useMemo(() => yearOptions(rows), [rows])
  const currentScope = scope || years[0] || defaultScope(rows)
  useEffect(() => {
    if (!scope || (scope !== ALL_YEARS && !years.includes(scope))) setScope(years[0])
  }, [years, scope])

  const isAllYears = currentScope === ALL_YEARS
  const grain: PeriodGrain = grainFor(currentScope, detail)
  const scopedRows = useMemo(() => scopeRows(rows, currentScope), [rows, currentScope])
  const overview = useMemo(
    () => buildBalanceAnalytics(scopedRows, ownerFilter, grain),
    [scopedRows, ownerFilter, grain],
  )

  return (
    <div className="px-[5%] py-6">
      <div className="flex items-center justify-between flex-wrap gap-4 mb-6">
        <h1 className="text-2xl font-bold">{t('📊 报表')}</h1>
        <div className="flex items-center gap-3 flex-wrap">
          <select value={ownerFilter} onChange={e => setOwnerFilter(e.target.value)} aria-label={t('归属人')}>
            <option value="">{t('全部归属人（对比模式）')}</option>
            {owners.map(o => <option key={o} value={o}>{o}</option>)}
          </select>
          <div className="flex rounded-md border border-rule overflow-hidden">
            {(['expense', 'income', 'combined'] as Kind[]).map(k => (
              <button
                key={k}
                className={`px-3 py-1 text-xs ${
                  kind === k
                    ? k === 'income' ? 'bg-accent/80 text-bg font-semibold'
                      : k === 'expense' ? 'bg-accent2/80 text-bg font-semibold'
                        : 'bg-blue/80 text-bg font-semibold'
                    : 'bg-bg3 text-muted'
                }`}
                onClick={() => setKind(k)}
              >
                {k === 'expense' ? t('支出') : k === 'income' ? t('收入') : t('综合')}
              </button>
            ))}
          </div>
        </div>
      </div>

      {/* 统计范围与明细粒度：年度报告优先，旧版的全局「按年/按月」按钮不再和范围混用 */}
      <div className="card mb-6">
        <div className="flex items-center justify-between gap-4 flex-wrap">
          <div className="flex items-center gap-2 flex-wrap">
            <span className="text-xs text-muted">{t('统计范围')}</span>
            <select value={currentScope} onChange={e => setScope(e.target.value)} aria-label={t('统计范围')}>
              {years.map((y, i) => (
                <option key={y} value={y}>
                  {y}{lang === 'zh' ? ' 年' : ''}{i === 0
                    ? lang === 'zh' ? `（${t('最近一年')}）` : ` (${t('最近一年')})`
                    : ''}
                </option>
              ))}
              <option value={ALL_YEARS}>{t('全部年份（累计）')}</option>
            </select>
            <span className="text-xs text-muted ml-2">
              {isAllYears ? t('所有年份汇总在一起，卡片按年展示') : t('当前年份单独统计，卡片按月展示')}
            </span>
          </div>
          <div className="flex items-center gap-2">
            <span className="text-xs text-muted">{t('明细粒度')}</span>
            {isAllYears ? (
              <span className="px-3 py-1 text-xs rounded-md bg-bg3 text-ink border border-rule">{t('按年汇总')}</span>
            ) : (
              <div className="flex rounded-md border border-rule overflow-hidden">
                {(['month', 'day'] as DetailGrain[]).map(g => (
                  <button
                    key={g}
                    className={`px-3 py-1 text-xs ${detail === g ? 'bg-accent text-bg font-semibold' : 'bg-bg3 text-muted'}`}
                    onClick={() => setDetail(g)}
                  >{g === 'month' ? t('按月') : t('按日')}</button>
                ))}
              </div>
            )}
          </div>
        </div>
      </div>

      <PeriodOverview flows={overview.periods} grain={grain} isAllYears={isAllYears} />

      {kind === 'income' && (
        <IncomeReport rows={scopedRows} owner={ownerFilter} grain={grain} isAllYears={isAllYears} />
      )}
      {kind === 'expense' && (
        <ExpenseReport rows={scopedRows} owner={ownerFilter} grain={grain} />
      )}
      {kind === 'combined' && (
        <BalanceReport
          rows={scopedRows}
          owner={ownerFilter}
          grain={grain}
          analytics={overview}
          isAllYears={isAllYears}
        />
      )}
    </div>
  )
}
