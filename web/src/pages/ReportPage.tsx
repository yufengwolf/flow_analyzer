// 报表入口：三个视图各自独立的分析维度
import { useEffect, useState } from 'react'
import { listEntries, listOwners } from '@/core/ledger'
import { useApp } from '@/store/app'
import { useI18n } from '@/i18n'
import type { LedgerEntry } from '@/core/types'
import type { PeriodGrain } from '@/core/analytics'
import IncomeReport from './reports/IncomeReport'
import ExpenseReport from './reports/ExpenseReport'
import BalanceReport from './reports/BalanceReport'

type Kind = 'expense' | 'income' | 'combined'

export default function ReportPage() {
  const { t } = useI18n()
  const { owners, setOwners, ownerFilter, setOwnerFilter, dbReady } = useApp()
  const [kind, setKind] = useState<Kind>('expense')
  const [grain, setGrain] = useState<PeriodGrain>('month')
  const [rows, setRows] = useState<LedgerEntry[]>([])

  // 等启动去重完成后再读库，避免存量数据首次打开时短暂显示重复金额
  useEffect(() => { if (dbReady) listOwners().then(setOwners) }, [dbReady])
  useEffect(() => { if (dbReady) listEntries(undefined, 100000).then(r => setRows(r as LedgerEntry[])) }, [dbReady])

  const switchKind = (k: Kind) => {
    setKind(k)
    if (k !== 'income' && grain === 'day') setGrain('month')
  }
  const grains: PeriodGrain[] = kind === 'income' ? ['day', 'month', 'year'] : ['month', 'year']

  return (
    <div className="px-[5%] py-6">
      <div className="flex items-center justify-between flex-wrap gap-4 mb-6">
        <h1 className="text-2xl font-bold">{t('📊 报表')}</h1>
        <div className="flex items-center gap-3 flex-wrap">
          <select value={ownerFilter} onChange={e => setOwnerFilter(e.target.value)}>
            <option value="">{t('全部归属人（对比模式）')}</option>
            {owners.map(o => <option key={o} value={o}>{o}</option>)}
          </select>
          <div className="flex rounded-md border border-rule overflow-hidden">
            <button
              className={`px-3 py-1 text-xs ${kind === 'expense' ? 'bg-accent2/80 text-bg font-semibold' : 'bg-bg3 text-muted'}`}
              onClick={() => switchKind('expense')}
            >{t('支出')}</button>
            <button
              className={`px-3 py-1 text-xs ${kind === 'income' ? 'bg-accent/80 text-bg font-semibold' : 'bg-bg3 text-muted'}`}
              onClick={() => switchKind('income')}
            >{t('收入')}</button>
            <button
              className={`px-3 py-1 text-xs ${kind === 'combined' ? 'bg-blue/80 text-bg font-semibold' : 'bg-bg3 text-muted'}`}
              onClick={() => switchKind('combined')}
            >{t('综合')}</button>
          </div>
          <div className="flex rounded-md border border-rule overflow-hidden">
            {grains.map(g => (
              <button key={g}
                className={`px-3 py-1 text-xs ${grain === g ? 'bg-accent text-bg font-semibold' : 'bg-bg3 text-muted'}`}
                onClick={() => setGrain(g)}
              >{g === 'day' ? t('按日') : g === 'month' ? t('按月') : t('按年')}</button>
            ))}
          </div>
        </div>
      </div>

      {kind === 'income' && (
        <IncomeReport rows={rows} owner={ownerFilter} grain={grain} onGrainChange={setGrain} />
      )}
      {kind === 'expense' && (
        <ExpenseReport rows={rows} owner={ownerFilter} grain={grain === 'year' ? 'year' : 'month'} />
      )}
      {kind === 'combined' && <BalanceReport rows={rows} owner={ownerFilter} />}
    </div>
  )
}
