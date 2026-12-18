// 处理记录：按对方聚合每一次真实修改 / 忽略 / 退款冲减 / 人工标记 / 删除，方便回溯真实收支
import { Fragment, useCallback, useEffect, useState } from 'react'
import { useNavigate } from 'react-router-dom'
import { RefreshCw, Undo2, ChevronDown, ChevronRight, Filter } from 'lucide-react'
import {
  listChanges, listChangeGroups, countActions, restoreEntry,
  type ChangeRecord, type ChangeGroup,
} from '@/core/audit'
import { restoreCrossDedup } from '@/core/crossDedupe'
import { restoreInternalTransfer } from '@/core/internalTransfer'
import { formatAmount, formatDateTime, formatDirection, directionColor } from '@/utils/format'
import { useI18n } from '@/i18n'

const ACTIONS = [
  'manual_ignore', 'manual_transfer', 'manual_expense', 'manual_income', 'manual_restore',
  'refund_net', 'refund_ignore', 'refund_standalone',
  'cross_dedup', 'cross_dedup_restore',
  'internal_transfer', 'internal_transfer_restore',
  'settle_ignore', 'settle_restore', 'asset_ignore', 'asset_restore',
  'review_resolved',
  'family_ignore', 'reclassify', 'delete', 'batch_delete',
]

const ACTION_LABEL: Record<string, string> = {
  manual_ignore: '手动标记忽略',
  manual_transfer: '手动标记转账',
  manual_expense: '手动标记支出',
  manual_income: '手动标记收入',
  manual_restore: '撤销手动标记',
  refund_net: '退款冲减',
  refund_ignore: '退款忽略',
  refund_standalone: '独立退款待配对',
  cross_dedup: '跨平台重复去重',
  cross_dedup_restore: '撤销去重',
  internal_transfer: '内部转账归一',
  internal_transfer_restore: '撤销内部转账归一',
  settle_ignore: '消费信贷还款·不计收支',
  settle_restore: '撤销清偿标记',
  asset_ignore: '资产划转·不计收支',
  asset_restore: '撤销资产划转标记',
  review_resolved: '存疑人工确认',
  family_ignore: '白名单命中忽略',
  reclassify: '重分类',
  delete: '删除流水',
  batch_delete: '删除批次',
}

const ACTION_TONE: Record<string, string> = {
  manual_ignore: 'text-amber', manual_transfer: 'text-blue', manual_expense: 'text-accent2',
  manual_income: 'text-accent', manual_restore: 'text-accent',
  refund_net: 'text-accent2', refund_ignore: 'text-muted', refund_standalone: 'text-amber',
  cross_dedup: 'text-blue', cross_dedup_restore: 'text-accent',
  internal_transfer: 'text-blue', internal_transfer_restore: 'text-accent',
  settle_ignore: 'text-blue', settle_restore: 'text-accent',
  asset_ignore: 'text-blue', asset_restore: 'text-accent',
  review_resolved: 'text-amber',
  family_ignore: 'text-amber', reclassify: 'text-blue', delete: 'text-accent2', batch_delete: 'text-accent2',
}

export default function AuditPage() {
  const { t } = useI18n()
  const navigate = useNavigate()
  const [groups, setGroups] = useState<ChangeGroup[]>([])
  const [groupTotal, setGroupTotal] = useState(0)
  const [counts, setCounts] = useState<Map<string, number>>(new Map())
  const [action, setAction] = useState('')
  const [keyword, setKeyword] = useState('')
  const [page, setPage] = useState(1)
  const [openedGroups, setOpenedGroups] = useState<Set<string>>(new Set())
  const [openedLogs, setOpenedLogs] = useState<Set<number>>(new Set())
  const [groupRows, setGroupRows] = useState<Map<string, ChangeRecord[]>>(new Map())
  const [msg, setMsg] = useState('')
  const pageSize = 30

  const load = useCallback(async () => {
    const [{ groups: g, total: n }, c] = await Promise.all([
      listChangeGroups({ action, keyword }, page, pageSize),
      countActions(),
    ])
    setGroups(g)
    setGroupTotal(n)
    setCounts(c)
  }, [action, keyword, page])

  const loadGroupRows = useCallback(async (counterparty: string) => {
    const { rows } = await listChanges({ action, keyword, counterparty, limit: 500 })
    setGroupRows(prev => new Map(prev).set(counterparty, rows))
  }, [action, keyword])

  useEffect(() => { load() }, [load])

  useEffect(() => {
    for (const cp of openedGroups) if (!groupRows.has(cp)) void loadGroupRows(cp)
  }, [openedGroups, groupRows, loadGroupRows])

  const resetOpen = () => {
    setOpenedGroups(new Set())
    setOpenedLogs(new Set())
    setGroupRows(new Map())
  }

  const toggleGroup = (cp: string) => {
    setOpenedGroups(prev => {
      const next = new Set(prev)
      next.has(cp) ? next.delete(cp) : next.add(cp)
      return next
    })
  }

  const toggleLog = (id: number) => {
    setOpenedLogs(prev => {
      const next = new Set(prev)
      next.has(id) ? next.delete(id) : next.add(id)
      return next
    })
  }

  const doRestore = async (id: number | null, counterparty: string, action: string) => {
    if (id == null) return
    if (action === 'cross_dedup') {
      if (!confirm(t('确定撤销这笔跨平台去重？银行扣款会恢复为支出，可能再次计入报表。'))) return
      await restoreCrossDedup(id)
      setMsg(t('已撤销去重，恢复原始交易'))
    } else if (action === 'internal_transfer') {
      if (!confirm(t('确定撤销这笔内部转账归一？对方户名和方向会恢复，可能重新计入收支。'))) return
      await restoreInternalTransfer(id)
      setMsg(t('已撤销内部转账归一'))
    } else {
      if (!confirm(t('确定撤销这笔流水的人工标记？处理记录会保留。'))) return
      await restoreEntry(id)
      setMsg(t('已撤销人工标记'))
    }
    await load()
    await loadGroupRows(counterparty)
  }

  const setFilter = (setter: (v: string) => void, value: string) => {
    setter(value)
    setPage(1)
    resetOpen()
  }

  const sum = (prefix: string) => [...counts.entries()]
    .filter(([a]) => a.startsWith(prefix))
    .reduce((n, [, c]) => n + c, 0)
  const manualCount = sum('manual_')
  const refundCount = sum('refund_')
  const pages = Math.ceil(groupTotal / pageSize)

  const summary = (g: ChangeGroup) => {
    const parts: string[] = []
    if (g.manual) parts.push(`${t('手动')} ${g.manual}`)
    if (g.refund) parts.push(`${t('退款处理')} ${g.refund}`)
    if (g.dedup) parts.push(`${t('跨平台去重')} ${g.dedup}`)
    if (g.family) parts.push(`${t('白名单命中忽略')} ${g.family}`)
    if (g.deletes) parts.push(`${t('删除')} ${g.deletes}`)
    return parts.length ? parts.join(' · ') : '-'
  }

  return (
    <div className="px-[5%] py-6">
      <div className="flex items-center justify-between flex-wrap gap-3 mb-4">
        <div>
          <h1 className="text-2xl font-bold">{t('处理记录')}</h1>
          <div className="text-xs text-muted mt-1">{t('每一次修改、忽略、人工标记都留痕；报表只统计真实收支，不把退款和白名单命中往来算成收入。')}</div>
        </div>
        <button className="btn flex items-center gap-2" onClick={() => { load(); for (const cp of openedGroups) void loadGroupRows(cp) }}>
          <RefreshCw size={14} />{t('刷新')}
        </button>
      </div>

      {msg && <div className="card mb-4 text-sm text-accent">{msg}</div>}

      <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-4 mb-6">
        <div className="card"><div className="text-muted text-xs mb-1">{t('全部处理')}</div><div className="text-2xl font-bold">{[...counts.values()].reduce((n, c) => n + c, 0)}</div></div>
        <div className="card"><div className="text-muted text-xs mb-1">{t('人工标记')}</div><div className="text-2xl font-bold text-amber">{manualCount}</div></div>
        <div className="card"><div className="text-muted text-xs mb-1">{t('退款处理')}</div><div className="text-2xl font-bold text-accent2">{refundCount}</div></div>
        <div className="card"><div className="text-muted text-xs mb-1">{t('跨平台去重')}</div><div className="text-2xl font-bold text-blue">{counts.get('cross_dedup') ?? 0}</div></div>
        <div className="card"><div className="text-muted text-xs mb-1">{t('白名单命中忽略')}</div><div className="text-2xl font-bold text-blue">{counts.get('family_ignore') ?? 0}</div></div>
        <div className="card"><div className="text-muted text-xs mb-1">{t('内部转账归一')}</div><div className="text-2xl font-bold text-blue">{counts.get('internal_transfer') ?? 0}</div></div>
      </div>

      <div className="card mb-4">
        <div className="grid grid-cols-1 md:grid-cols-3 gap-3 items-end">
          <div>
            <label className="text-xs text-muted block mb-1">{t('处理类型')}</label>
            <select className="w-full" value={action} onChange={e => setFilter(setAction, e.target.value)}>
              <option value="">{t('全部')}</option>
              {ACTIONS.map(a => <option key={a} value={a}>{t(ACTION_LABEL[a])}</option>)}
            </select>
          </div>
          <div className="md:col-span-2">
            <label className="text-xs text-muted block mb-1">{t('搜索对方 / 原因')}</label>
            <input className="w-full" value={keyword} onChange={e => setFilter(setKeyword, e.target.value)} placeholder={t('输入关键词')} />
          </div>
        </div>
      </div>

      <div className="table-scroll border border-rule rounded-md">
        <table>
          <thead>
            <tr>
              <th className="w-[30px]"></th>
              <th>{t('对方 / 说明')}</th>
              <th className="w-[100px] text-right">{t('处理条数')}</th>
              <th className="w-[100px] text-right">{t('涉及流水')}</th>
              <th className="w-[140px]">{t('处理时间')}</th>
              <th>{t('类型摘要')}</th>
            </tr>
          </thead>
          <tbody>
            {groups.map(g => {
              const isOpen = openedGroups.has(g.counterparty)
              const rows = groupRows.get(g.counterparty) ?? []
              return (
                <Fragment key={g.counterparty || '__empty__'}>
                  <tr data-group={g.counterparty} className="cursor-pointer hover:bg-bg3/60 text-xs" onClick={() => toggleGroup(g.counterparty)}>
                    <td>{isOpen ? <ChevronDown size={14} /> : <ChevronRight size={14} />}</td>
                    <td className="font-medium truncate max-w-[320px]" title={g.counterparty}>
                      {g.counterparty || '-'}
                      <span className="text-muted ml-2 font-normal">{formatDateTime(g.last_entry_time).slice(0, 10)}</span>
                    </td>
                    <td className="text-right font-mono">{g.count}</td>
                    <td className="text-right font-mono">{g.entries}</td>
                    <td className="text-muted">{formatDateTime(g.last_time).slice(0, 16)}</td>
                    <td className="text-xs text-muted">{summary(g)}</td>
                  </tr>
                  {isOpen && (
                    <tr>
                      <td colSpan={6} className="bg-bg3/20 p-2">
                        <div className="table-scroll">
                        <table>
                          <thead>
                            <tr>
                              <th className="w-[30px]"></th>
                              <th className="w-[140px]">{t('处理时间')}</th>
                              <th className="w-[140px]">{t('处理类型')}</th>
                              <th className="w-[100px] text-right">{t('金额')}</th>
                              <th className="w-[140px]">{t('方向变化')}</th>
                              <th>{t('处理原因')}</th>
                              <th className="w-[170px] text-right">{t('操作')}</th>
                            </tr>
                          </thead>
                          <tbody>
                            {rows.map(r => (
                              <AuditRow
                                key={r.id}
                                row={r}
                                showCounterparty={false}
                                isOpen={openedLogs.has(r.id)}
                                canRestore={(r.action.startsWith('manual_') && r.action !== 'manual_restore' || r.action === 'cross_dedup' || r.action === 'internal_transfer') && r.entry_id != null}
                                onToggle={() => toggleLog(r.id)}
                                onRestore={() => doRestore(r.entry_id, g.counterparty, r.action)}
                                onLocate={() => navigate(`/ledger?entry=${r.entry_id}`)}
                                actionLabel={t(ACTION_LABEL[r.action] || r.action)}
                                actionTone={ACTION_TONE[r.action] || 'text-ink'}
                                t={t}
                              />
                            ))}
                            {!rows.length && (
                              <tr><td colSpan={7} className="empty py-8 text-sm text-muted">{t('暂无处理记录')}</td></tr>
                            )}
                          </tbody>
                        </table>
                        </div>
                        {rows.length >= 500 && <div className="text-xs text-muted mt-2 px-2">{t('该对方仅显示最近 500 条处理记录')}</div>}
                      </td>
                    </tr>
                  )}
                </Fragment>
              )
            })}
            {!groups.length && (
              <tr><td colSpan={6} className="empty py-12 text-sm text-muted"><Filter size={26} className="mx-auto mb-2 opacity-50" />{t('暂无处理记录')}</td></tr>
            )}
          </tbody>
        </table>
      </div>

      {pages > 1 && (
        <div className="flex items-center justify-center gap-2 mt-6">
          <button className="btn" disabled={page === 1} onClick={() => { setPage(p => p - 1); resetOpen() }}>{t('上一页')}</button>
          <span className="text-sm text-muted">{t('第 {page} / {pages} 页（共 {total} 位对方）', { page, pages, total: groupTotal })}</span>
          <button className="btn" disabled={page === pages} onClick={() => { setPage(p => p + 1); resetOpen() }}>{t('下一页')}</button>
        </div>
      )}
    </div>
  )
}

function AuditRow({
  row, showCounterparty = true, isOpen, canRestore, onToggle, onRestore, onLocate, actionLabel, actionTone, t,
}: {
  row: ChangeRecord
  showCounterparty?: boolean
  isOpen: boolean
  canRestore: boolean
  onToggle: () => void
  onRestore: () => void
  onLocate: () => void
  actionLabel: string
  actionTone: string
  t: (s: string) => string
}) {
  const changedAmount = row.amount_before != null && row.amount_after != null && row.amount_before !== row.amount_after
  const isDelete = row.action === 'delete' || row.action === 'batch_delete'
  const detailSpan = showCounterparty ? 7 : 6
  return (
    <>
      <tr data-log-id={row.id} className="cursor-pointer hover:bg-bg3/60 text-xs" onClick={onToggle}>
        <td>{isOpen ? <ChevronDown size={14} /> : <ChevronRight size={14} />}</td>
        <td className="text-muted">{formatDateTime(row.created_at).slice(0, 16)}</td>
        <td className={`${actionTone} whitespace-nowrap`}>{actionLabel}</td>
        {showCounterparty && (
          <td className="truncate max-w-[250px]" title={row.counterparty}>
            {row.counterparty || '-'}<span className="text-muted ml-2">{formatDateTime(row.occurred_at).slice(0, 10)}</span>
          </td>
        )}
        <td className="text-right font-mono">{row.amount == null ? '-' : formatAmount(row.amount)}</td>
        <td>
          {isDelete
            ? <span className="text-accent2">{t('已删除')}</span>
            : <>
                <span className={directionColor(row.direction_before)}>{t(formatDirection(row.direction_before))}</span>
                <span className="text-muted mx-1">→</span>
                <span className={directionColor(row.direction_after)}>{t(formatDirection(row.direction_after))}</span>
              </>}
        </td>
        <td className="text-muted truncate max-w-[320px]" title={t(row.reason)}>{t(row.reason) || '-'}</td>
        <td className="text-right">
          <div className="flex justify-end gap-2 whitespace-nowrap" onClick={e => e.stopPropagation()}>
            {canRestore && <button className="text-xs text-accent hover:underline flex items-center gap-1" onClick={onRestore} title={t('撤销标记为处理前方向')}><Undo2 size={13} />{t('撤销')}</button>}
            {row.entry_id != null && <button className="text-xs text-blue hover:underline" onClick={onLocate}>{t('查看流水')}</button>}
          </div>
        </td>
      </tr>
      {isOpen && (
        <tr className="bg-bg3/30 text-xs">
          <td></td>
          <td colSpan={detailSpan}>
            <div className="grid grid-cols-2 md:grid-cols-4 gap-3 py-2">
              <div><span className="text-muted">{t('流水时间')}：</span>{formatDateTime(row.occurred_at)}</div>
              <div><span className="text-muted">{t('方向')}：</span>{isDelete ? t('已删除') : `${row.direction_before || '-'} → ${row.direction_after || '-'}`}</div>
              <div><span className="text-muted">{t('金额变化')}：</span>{changedAmount ? `${formatAmount(row.amount_before!)} → ${formatAmount(row.amount_after!)}` : t('无变化')}</div>
              <div><span className="text-muted">{t('分类变化')}：</span>{row.category_before || '-'} → {row.category_after || '-'}</div>
              <div className="col-span-2"><span className="text-muted">{t('流水 ID')}：</span>{row.entry_id ?? '-'}</div>
              <div className="col-span-2"><span className="text-muted">{t('处理原因')}：</span>{t(row.reason) || '-'}</div>
              {row.detail && <div className="col-span-4 text-muted break-all"><span className="text-muted">{t('详情')}：</span>{row.detail}</div>}
            </div>
          </td>
        </tr>
      )}
    </>
  )
}
