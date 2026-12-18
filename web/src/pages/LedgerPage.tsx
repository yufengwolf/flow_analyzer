import { Fragment, useEffect, useState, useCallback, useRef } from 'react'
import { useLocation } from 'react-router-dom'
import { ChevronDown, ChevronRight, Filter, Trash2, RefreshCw, Ban, Undo2, ArrowLeftRight, CircleCheck, CircleX } from 'lucide-react'
import { useApp } from '@/store/app'
import {
  listGroups, listEntriesByDim, listEntriesPage, listOwners, listCategories, listSources, listYears, deleteEntries,
  getEntry, type GroupItem, type GroupDim, type AggregateDim, type ListFilter,
} from '@/core/ledger'
import { markEntry, markEntries, restoreEntry } from '@/core/audit'
import { restoreCrossDedup } from '@/core/crossDedupe'
import { restoreInternalTransfer } from '@/core/internalTransfer'
import { restoreSettlement, settlementMetaOf } from '@/core/settlement'
import { ASSET_TRANSFER_ROLE } from '@/core/parsers/shared/settlement'
import { reviewOf, resolveReview } from '@/core/review'
import { fundingCandidatesOf } from '@/core/fundingCandidate'
import { isCounted } from '@/core/counting'
import { fundingSplitOf } from '@/core/funding'
import { sourceLabel } from '@/core/parsers/registry'
import type { LedgerEntry } from '@/core/types'
import { formatAmount, formatDateTime, formatDirection, directionColor } from '@/utils/format'
import { useI18n } from '@/i18n'

interface ExpandedGroup { key: string; rows: LedgerEntry[] }

const isAggregateDim = (dim: GroupDim): dim is AggregateDim => dim !== 'none'
const groupKey = (dim: AggregateDim, key: string) => `${dim}:${key}`
function entryDimKey(dim: AggregateDim, e: LedgerEntry): string {
  if (dim === 'year') return String(e.occurred_at || '').slice(0, 4)
  if (dim === 'month') return String(e.occurred_at || '').slice(0, 7)
  return String((e as unknown as Record<string, unknown>)[dim] ?? '')
}

function allSourceLabels(sources: string | undefined): string {
  if (!sources) return '-'
  return sources.split(',').map(s => sourceLabel(s.trim())).filter(Boolean).join(' / ')
}
function shortCounterparties(names: string | undefined): string {
  if (!names) return '-'
  const parts = names.split(',').map(s => s.trim()).filter(Boolean)
  return parts.slice(0, 2).join(' / ') + (parts.length > 2 ? '…' : '')
}

// 金额落在哪一列由资金流向决定：收入落收入列，支出/不计收支落支出列。
// 退款行方向是 income 且带 __refund_role，展示在收入列（灰色由 isCounted 决定）。
function isCreditSide(r: LedgerEntry): boolean {
  return r.direction === 'income'
}

// 不计收支的行（已抵消 / 去重 / 忽略等）金额与方向标记统一用灰色，
// 避免「标了 ignore 还带红/绿强调色」看起来像仍在计入。是否计入由元数据判定，
// 与 direction（资金流向）正交。
function amountClass(r: LedgerEntry, credit: boolean): string {
  if (!isCounted(r)) return 'text-muted'
  return credit ? 'text-accent' : 'text-accent2'
}
function directionClass(r: LedgerEntry): string {
  return isCounted(r) ? directionColor(r.direction) : 'text-muted'
}

// 所有「不进收支但必须保留用于对账」的行都要有可见原因标记。
// 优先级：人工 > 存疑 > 消费信贷清偿 > 内部转账归一 > 跨平台去重 > 退款对账 > 0 元 > 白名单 / 状态忽略 > 转账。
type MarkKind = 'manual' | 'review' | 'settle' | 'transfer' | 'dedup' | 'net' | 'refund' | 'zero' | 'whitelist' | 'status' | 'transfer-dir' | 'ignore'
interface RowMark { kind: MarkKind; text: string; full: string; tone: string }

function parseRaw(r: LedgerEntry): Record<string, any> {
  try {
    const p = JSON.parse(r.raw_json || '{}')
    return p && typeof p === 'object' && !Array.isArray(p) ? p : {}
  } catch { return {} }
}

/** 流水页「资金来源」列：优先 __funding_source（银行中文名+尾号），老库回退原始支付方式文本。 */
function fundingSourceView(raw: Record<string, any>): { text: string; title: string } {
  const marked = raw.__funding_source
  if (marked && typeof marked === 'object' && marked.tail) {
    const label = sourceLabel(String(marked.bankLabel || marked.bank || ''))
    return { text: `${label}(${marked.tail})`, title: `${label} · ${marked.tail}` }
  }
  const payment = String(raw['收/付款方式'] || raw['支付方式'] || raw['付款方式'] || '')
  if (payment) return { text: payment.length > 16 ? `${payment.slice(0, 16)}…` : payment, title: payment }
  return { text: '-', title: '' }
}

function getRowMark(r: LedgerEntry): RowMark | null {
  const raw = parseRaw(r)
  const manual = raw.__manual_mark
  if (manual && typeof manual === 'object') {
    return { kind: 'manual', text: `手动·${formatDirection(String(manual.direction || ''))}`, full: String(manual.reason || ''), tone: 'text-amber' }
  }
  const review = reviewOf(r)
  if (review && typeof review === 'object') {
    const reasonText: Record<string, string> = {
      'bank-unmatched': '银行账单疑似平台扣款，未找到平台对应',
      'refund-unmatched': '退款未找到原单，保留为独立退款',
    }
    const why = review.reason === 'bank-unmatched' && review.platform
      ? `银行账单疑似${sourceLabel(review.platform)}扣款，未找到平台对应`
      : (reasonText[review.reason] || review.reason)
    const cands = fundingCandidatesOf(r)?.candidates || []
    const clue = cands.length
      ? `；疑似混合支付订单 ${cands.length} 笔：` + cands.map(c => `${sourceLabel(c.source)} ¥${Number(c.amount).toFixed(2)} ${formatDateTime(c.occurred_at)}`).join('、') + '（仅查单线索，未自动抵消）'
      : ''
    if (review.state === 'resolved') {
      return { kind: 'review', text: '存疑·已核实', full: `${why}；人工确认：${review.decision === 'dismissed' ? '标记误报' : '确认属实'}${review.note ? ' · ' + review.note : ''}`, tone: 'text-muted' }
    }
    return { kind: 'review', text: cands.length ? '存疑·疑似混合支付' : '存疑·待核实', full: `${why}；存疑默认不影响计入，请人工核实${clue}`, tone: 'text-amber' }
  }
  const settle = settlementMetaOf(r)
  if (settle && settle.applied && !settle.restored) {
    return settle.kind === ASSET_TRANSFER_ROLE
      ? {
        kind: 'settle',
        text: '资产划转·已忽略',
        full: `命中「${settle.word}」（${settle.field}）：现金与投资份额互换，净资产不变，整类忽略不计收支也不存疑`,
        tone: 'text-blue',
      }
      : {
        kind: 'settle',
        text: '消费信贷还款·已忽略',
        full: `命中「${settle.word}」（${settle.field}）：对应消费已在平台计入支出，本行只是清偿，不计收支也不存疑`,
        tone: 'text-blue',
      }
  }
  const tf = raw.__internal_transfer
  if (tf && typeof tf === 'object' && (tf as any).applied) {
    return { kind: 'transfer', text: `内部转账·${String((tf as any).familyName || '')}`, full: '内部转账归一：与对面白名单账户流水配对，渠道对方名已替换', tone: 'text-blue' }
  }
  const dd = raw.__cross_dedup
  if (dd && typeof dd === 'object' && (dd as any).applied && !(dd as any).restored) {
    return { kind: 'dedup', text: `跨平台去重·${sourceLabel(String((dd as any).platform || ''))}`, full: '与平台账单重复，已忽略银行扣款', tone: 'text-blue' }
  }
  const snapshot = raw.__refund_snapshot
  if (snapshot && typeof snapshot === 'object') {
    const full = String((snapshot as any).note || '')
    const text = (snapshot as any).kind === 'full' ? '已全额退款 · 已忽略' : '已退款 · 净额记账'
    return { kind: 'refund', text, full: full || text, tone: 'text-accent2' }
  }
  const refund = raw.__refund_applied
  if (refund && typeof refund === 'object') {
    if (typeof refund.note === 'string' && refund.note) {
      const full = refund.note
      const text = full.replace(/（最近[^）]*）/, '').replace(/【|】/g, '').replace(/累计已退/g, '退')
      return { kind: 'net', text, full, tone: 'text-accent2' }
    }
    if (refund.action) {
      const labels: Record<string, string> = {
        net: '已冲减原支出',
        ignore: '无效原单 · 已忽略',
        unmatched: '未找到原单 · 独立退款',
        standalone: '未找到原单 · 独立退款',
      }
      const text = labels[String(refund.action)] || '退款已处理'
      return { kind: 'refund', text, full: text, tone: 'text-muted' }
    }
  }
  // 金额为零：兜底标记（正常导入 / 启动时会清理），不计入收支
  if (Math.abs(Number(r.amount) || 0) < 0.005) {
    return { kind: 'zero', text: '0 元 · 已忽略', full: '金额为零（含全额退款净额化），不计入收支', tone: 'text-muted' }
  }
  if (r.direction === 'neutral') {
    const by = String(raw.__classify_ignored_by || '')
    if (by === 'family') {
      return { kind: 'whitelist', text: '白名单 · 已忽略', full: '对方命中白名单，按规则忽略；保留用于对账，不计入收支', tone: 'text-amber' }
    }
    if (raw.__not_counted === 'direction') {
      return { kind: 'transfer-dir', text: '转账 · 不计收支', full: '原始账单标记为转账或不计收支，保留用于对账', tone: 'text-blue' }
    }
    return { kind: 'status', text: '交易状态 · 已忽略', full: '交易关闭 / 无效订单等，保留用于对账，不计入收支', tone: 'text-muted' }
  }
  return null
}

export default function LedgerPage() {
  const { t } = useI18n()
  const location = useLocation()
  const { owners, setOwners, ownerFilter, setOwnerFilter, dbReady } = useApp()
  const [groups, setGroups] = useState<GroupItem[]>([])
  const [entries, setEntries] = useState<LedgerEntry[]>([])
  const [total, setTotal] = useState(0)
  const [expanded, setExpanded] = useState<ExpandedGroup[]>([])
  const [selectedIds, setSelectedIds] = useState<Set<number>>(new Set())
  const [selectingPage, setSelectingPage] = useState(false)
  const [msg, setMsg] = useState('')
  const locatedRef = useRef<string | null>(null)

  // filters
  const [viewDim, setViewDim] = useState<GroupDim>('counterparty')
  const [direction, setDirection] = useState('')
  const [review, setReview] = useState('')
  const [category, setCategory] = useState('')
  const [source, setSource] = useState('')
  const [keyword, setKeyword] = useState('')
  const [year, setYear] = useState('')
  const [startDate, setStartDate] = useState('')
  const [endDate, setEndDate] = useState('')
  const [minAmount, setMinAmount] = useState('')
  const [maxAmount, setMaxAmount] = useState('')
  const [sortBy, setSortBy] = useState<'time' | 'amount'>('time')
  const [sortDir, setSortDir] = useState<'desc' | 'asc'>('desc')
  const [page, setPage] = useState(1)

  // 动态选项
  const [dynCategories, setDynCategories] = useState<string[]>([])
  const [dynSources, setDynSources] = useState<string[]>([])
  const [dynYears, setDynYears] = useState<string[]>([])

  const pageSize = 50

  // 金额区间：只取有效非负数；上下限颠倒时自动交换，避免用户输入顺序导致空结果
  const amountRange = useCallback((): { minAmount?: number; maxAmount?: number } => {
    const lo = minAmount.trim() === '' ? NaN : Number(minAmount)
    const hi = maxAmount.trim() === '' ? NaN : Number(maxAmount)
    const okLo = Number.isFinite(lo) && lo >= 0
    const okHi = Number.isFinite(hi) && hi >= 0
    if (okLo && okHi) return { minAmount: Math.min(lo, hi), maxAmount: Math.max(lo, hi) }
    if (okLo) return { minAmount: lo }
    if (okHi) return { maxAmount: hi }
    return {}
  }, [minAmount, maxAmount])

  // 年度与自定义时间段互斥：年度优先，填日期即视为自定义；金额区间与之独立叠加
  const buildFilter = useCallback((): ListFilter => {
    const range = year
      ? { start: `${year}-01-01 00:00:00`, end: `${year}-12-31 23:59:59` }
      : {
          start: startDate ? `${startDate} 00:00:00` : '',
          end: endDate ? `${endDate} 23:59:59` : '',
        }
    return { owner: ownerFilter, direction, review: review ? (review as 'pending' | 'resolved') : undefined, category, source, keyword, ...range, ...amountRange() }
  }, [ownerFilter, direction, review, category, source, keyword, year, startDate, endDate, amountRange])

  const loadLedger = useCallback(async () => {
    const f = buildFilter()
    setExpanded([])
    setSelectedIds(new Set())
    if (viewDim === 'none') {
      const { rows, total: n } = await listEntriesPage(f, sortBy, sortDir, page, pageSize)
      setEntries(rows)
      setGroups([])
      setTotal(n)
      return
    }
    const { groups: g, total: n } = await listGroups(f, sortBy, sortDir, page, pageSize, viewDim)
    setGroups(g)
    setEntries([])
    setTotal(n)
  }, [buildFilter, sortBy, sortDir, page, viewDim])

  useEffect(() => { if (dbReady) loadLedger() }, [dbReady, loadLedger])

  // 从「处理记录」点过来：按当前维度展开对应分组并滚动定位到那笔流水
  useEffect(() => {
    const id = Number(new URLSearchParams(location.search).get('entry'))
    const locateKey = `${viewDim}:${id}`
    if (!id || locatedRef.current === locateKey || (!groups.length && !entries.length)) return
    ;(async () => {
      const f = buildFilter()
      let hit = false
      if (viewDim === 'none') {
        hit = entries.some(r => r.id === id)
      } else {
        const e = await getEntry(id)
        if (!e) return
        const key = entryDimKey(viewDim, e)
        if (!groups.some(g => String(g.key ?? '') === key)) return
        const rows = await listEntriesByDim(viewDim, key, f)
        const ek = groupKey(viewDim, key)
        setExpanded(prev => prev.some(x => x.key === ek) ? prev : [...prev, { key: ek, rows }])
        hit = true
      }
      if (!hit) return
      locatedRef.current = locateKey
      setTimeout(() => document.querySelector(`[data-entry-id="${id}"]`)?.scrollIntoView({ block: 'center' }), 200)
    })()
  }, [location.search, groups, entries, viewDim, buildFilter])

  useEffect(() => {
    listOwners().then(setOwners)
    listCategories().then(setDynCategories)
    listSources().then(setDynSources)
    listYears().then(setDynYears)
  }, [])

  const changeDim = (next: GroupDim) => {
    if (next === viewDim) return
    setViewDim(next)
    setPage(1)
    setExpanded([])
    setSelectedIds(new Set())
    locatedRef.current = null
  }

  const toggleGroup = async (g: GroupItem) => {
    if (!isAggregateDim(viewDim)) return
    const dim = viewDim
    const key = String(g.key ?? '')
    const ek = groupKey(dim, key)
    const idx = expanded.findIndex(e => e.key === ek)
    if (idx >= 0) {
      setExpanded(expanded.filter((_, i) => i !== idx))
      return
    }
    const rows = await listEntriesByDim(dim, key, buildFilter())
    setExpanded([...expanded, { key: ek, rows }])
  }

  const toggleSelect = (id: number) => {
    const next = new Set(selectedIds)
    next.has(id) ? next.delete(id) : next.add(id)
    setSelectedIds(next)
  }
  const toggleSelectDetailAll = () => {
    const ids = entries.map(r => r.id)
    const allChecked = ids.length > 0 && ids.every(id => selectedIds.has(id))
    setSelectedIds(allChecked ? new Set() : new Set(ids))
  }
  const toggleSelectAllPage = async () => {
    if (selectingPage) return
    setSelectingPage(true)
    try {
      const f = buildFilter()
      let ids: number[]
      if (viewDim === 'none') {
        ids = entries.map(r => r.id)
      } else {
        const sets = await Promise.all(
          groups.map(g => listEntriesByDim(viewDim, String(g.key ?? ''), f)),
        )
        ids = [...new Set(sets.flat().map(r => r.id))]
      }
      if (!ids.length) return
      const allChecked = ids.every(id => selectedIds.has(id))
      setSelectedIds(allChecked ? new Set() : new Set(ids))
    } finally {
      setSelectingPage(false)
    }
  }

  const doDelete = async () => {
    if (!selectedIds.size) return
    if (!confirm(`确定删除选中的 ${selectedIds.size} 条记录？此操作不可恢复。`)) return
    await deleteEntries([...selectedIds])
    setSelectedIds(new Set())
    listYears().then(setDynYears)
    await loadLedger()
  }

  // loadLedger 会清空展开态；标记后按原展开列表重新载入，用户能看到刚改的那笔
  const reloadKeepingExpanded = async () => {
    if (!isAggregateDim(viewDim)) {
      await loadLedger()
      return
    }
    const dim = viewDim
    const reopen = expanded.map(e => e.key.slice(dim.length + 1))
    await loadLedger()
    if (!reopen.length) return
    const f = buildFilter()
    const fresh = await Promise.all(reopen.map(key => listEntriesByDim(dim, key, f)))
    setExpanded(reopen.map((key, i) => ({ key: groupKey(dim, key), rows: fresh[i] })))
  }

  const doMark = async (id: number, dir: 'neutral' | 'expense' | 'income') => {
    await markEntry(id, dir, t('在流水页手动标记'))
    setMsg(t('已标记，可在处理记录中回溯'))
    await reloadKeepingExpanded()
  }

  const doBatchMark = async (dir: 'neutral') => {
    if (!selectedIds.size) return
    const reason = prompt(t('批量处理原因（可留空）'), '')
    if (reason === null) return
    const n = await markEntries([...selectedIds], dir, reason.trim() || t('批量手动标记'))
    setMsg(t('已标记 {n} 条，可在处理记录中回溯', { n }))
    setSelectedIds(new Set())
    await reloadKeepingExpanded()
  }

  const totalPages = Math.ceil(total / pageSize)
  const dimOptions: { value: GroupDim; label: string }[] = [
    { value: 'counterparty', label: t('对方账户') },
    { value: 'year', label: t('年') },
    { value: 'month', label: t('月') },
    { value: 'category', label: t('分类') },
    { value: 'owner', label: t('归属人') },
    { value: 'none', label: t('不聚合（明细）') },
  ]
  const dimHeader = dimOptions.find(x => x.value === viewDim)?.label ?? t('对方账户')
  const showCounterpartyCol = viewDim !== 'counterparty'
  const showCategoryCol = viewDim !== 'category'
  const showOwnerCol = viewDim !== 'owner'

  const renderFundingSourceCell = (r: LedgerEntry) => {
    const v = fundingSourceView(parseRaw(r))
    return <td className="text-muted text-xs truncate max-w-[120px]" title={v.title}>{v.text}</td>
  }

  const renderEntryNote = (r: LedgerEntry) => {
    const mark = getRowMark(r)
    const split = fundingSplitOf(parseRaw(r))
    // 混合支付只作线索：独立显示，不与对账/存疑标记互相覆盖（一行可同时有两种）
    const splitBadge = split
      ? (() => {
          const parts = split.sources.map(p => {
            if (p.kind === 'bank') return `${sourceLabel(p.bankLabel || p.bank)}${p.tail ? '(' + p.tail + ')' : ''}`
            return p.label || p.raw
          }).join(' + ')
          return <span className="text-muted" title={`${t('收/付款方式')}: ${split.raw}　|　${t('金额不等时仅作查单线索，不自动抵消')}`}>
            {t('混合支付')}·{t('{n} 来源', { n: split.count })}：{parts}
          </span>
        })()
      : null
    if (!mark && !splitBadge) return <td></td>
    return (
      <td className="text-xs max-w-[260px]">
        {mark && <div className={`truncate ${mark.tone}`} title={t(mark.full) || ''}>{t(mark.text)}</div>}
        {splitBadge && <div className="truncate">{splitBadge}</div>}
      </td>
    )
  }

  const renderEntryActions = (r: LedgerEntry) => {
    const mark = getRowMark(r)
    return (
      <td className="text-right">
        <div className="flex justify-end gap-2">
          {mark?.kind === 'review' && reviewOf(r)?.state === 'pending' ? (
            <>
              <button className="text-accent hover:underline flex items-center gap-1" title={t('确认该存疑属实，保留人工结论')} onClick={async () => { await resolveReview(r.id, 'confirmed'); setMsg(t('已确认存疑属实')); await reloadKeepingExpanded() }}>
                <CircleCheck size={13} />{t('确认属实')}
              </button>
              <button className="text-muted hover:underline flex items-center gap-1" title={t('标记为误报，忽略该存疑提示')} onClick={async () => { await resolveReview(r.id, 'dismissed'); setMsg(t('已标记存疑误报')); await reloadKeepingExpanded() }}>
                <CircleX size={13} />{t('标记误报')}
              </button>
            </>
          ) : mark?.kind === 'manual' ? (
            <button className="text-accent hover:underline flex items-center gap-1" title={t('撤销标记为处理前方向')} onClick={async () => { await restoreEntry(r.id); setMsg(t('已撤销人工标记')); await reloadKeepingExpanded() }}>
              <Undo2 size={13} />{t('撤销')}
            </button>
          ) : mark?.kind === 'settle' ? (
            <button className="text-accent hover:underline flex items-center gap-1" title={t('撤销资金动作标记，恢复原分类并重新计入收支')} onClick={async () => {
              const isAsset = settlementMetaOf(r)?.kind === ASSET_TRANSFER_ROLE
              await restoreSettlement(r.id)
              setMsg(isAsset ? t('已撤销资产划转标记，恢复计入') : t('已撤销清偿标记，恢复计入'))
              await reloadKeepingExpanded()
            }}>
              <Undo2 size={13} />{t('撤销标记')}
            </button>
          ) : mark?.kind === 'transfer' ? (
            <button className="text-accent hover:underline flex items-center gap-1" title={t('撤销内部转账归一，恢复银行原始对方户名与方向')} onClick={async () => {
              if (!confirm(t('确定撤销这笔内部转账归一？对方户名和方向会恢复，可能重新计入收支。'))) return
              await restoreInternalTransfer(r.id)
              setMsg(t('已撤销内部转账归一'))
              await reloadKeepingExpanded()
            }}>
              <Undo2 size={13} />{t('撤销归一')}
            </button>
          ) : mark?.kind === 'dedup' ? (
            <button className="text-accent hover:underline flex items-center gap-1" title={t('撤销跨平台去重，恢复银行原始交易')} onClick={async () => { await restoreCrossDedup(r.id); setMsg(t('已撤销去重，恢复原始交易')); await reloadKeepingExpanded() }}>
              <Undo2 size={13} />{t('撤销去重')}
            </button>
          ) : (
            <>
              {r.direction !== 'neutral' && (
                <button className="text-amber hover:underline flex items-center gap-1" title={t('标记为忽略，不计入收支')} onClick={() => doMark(r.id, 'neutral')}>
                  <Ban size={13} />{t('忽略')}
                </button>
              )}
              {r.direction !== 'neutral' && (
                <button className="text-blue hover:underline flex items-center gap-1" title={t('标记为内部转账，不计入收支')} onClick={() => doMark(r.id, 'neutral')}>
                  <ArrowLeftRight size={13} />{t('转账')}
                </button>
              )}
              {r.direction === 'neutral' && (
                <button className="text-accent hover:underline" title={t('恢复为支出')} onClick={() => doMark(r.id, 'expense')}>{t('恢复')}</button>
              )}
            </>
          )}
        </div>
      </td>
    )
  }

  return (
    <div className="px-[5%] py-6" data-testid="ledger-view" data-dim={viewDim}>
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 mb-4">
        <div className="min-w-0">
          <h1 className="text-2xl font-bold">{t("📋 流水")}</h1>
          <div className="text-xs text-muted mt-1">{t("按分组展开逐笔查看；所有标记都会写入处理记录。")}</div>
        </div>
        <button className="btn self-start whitespace-nowrap" onClick={loadLedger} title={t("刷新")}>
          <RefreshCw size={14} /> {t("刷新")}
        </button>
      </div>
      {msg && <div className="card mb-4 text-sm text-accent">{msg}</div>}

      {/* 筛选栏 */}
      <div className="card mb-4">
        <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-8 gap-3 items-end">
          <div>
            <label className="text-xs text-muted block mb-1">{t("分组方式")}</label>
            <select value={viewDim} onChange={e => changeDim(e.target.value as GroupDim)} className="w-full">
              {dimOptions.map(o => <option key={o.value} value={o.value}>{o.label}</option>)}
            </select>
          </div>
          <div>
            <label className="text-xs text-muted block mb-1">{t("归属人")}</label>
            <select value={ownerFilter} onChange={e => { setOwnerFilter(e.target.value); setPage(1) }} className="w-full">
              <option value="">{t("全部")}</option>
              {owners.map(o => <option key={o} value={o}>{o}</option>)}
            </select>
          </div>
          <div>
            <label className="text-xs text-muted block mb-1">{t("方向")}</label>
            <select value={direction} onChange={e => { setDirection(e.target.value); setPage(1) }} className="w-full">
              <option value="">{t("全部")}</option>
              <option value="expense">{t("支出")}</option>
              <option value="income">{t("收入")}</option>
              <option value="neutral">{t("不计收支")}</option>
            </select>
          </div>
          <div>
            <label className="text-xs text-muted block mb-1">{t("存疑")}</label>
            <select value={review} onChange={e => { setReview(e.target.value); setPage(1) }} className="w-full">
              <option value="">{t("全部")}</option>
              <option value="pending">{t("待核实")}</option>
              <option value="resolved">{t("已核实")}</option>
            </select>
          </div>
          <div>
            <label className="text-xs text-muted block mb-1">{t("平台")}</label>
            <select value={source} onChange={e => { setSource(e.target.value); setPage(1) }} className="w-full">
              <option value="">{t("全部")}</option>
              {dynSources.map(s => <option key={s} value={s}>{sourceLabel(s)}</option>)}
            </select>
          </div>
          <div>
            <label className="text-xs text-muted block mb-1">{t("一级分类")}</label>
            <select value={category} onChange={e => { setCategory(e.target.value); setPage(1) }} className="w-full">
              <option value="">{t("全部")}</option>
              {dynCategories.map(c => <option key={c} value={c}>{c}</option>)}
            </select>
          </div>
          <div>
            <label className="text-xs text-muted block mb-1">{t("关键词")}</label>
            <input
              type="text"
              value={keyword}
              onChange={e => { setKeyword(e.target.value); setPage(1) }}
              placeholder={t("对方/说明")}
              className="w-full"
            />
          </div>
          <div className="flex gap-2">
            <div className="flex-1">
              <label className="text-xs text-muted block mb-1">{t("排序")}</label>
              <select value={`${sortBy}_${sortDir}`}
                onChange={e => {
                  const [b, d] = e.target.value.split('_') as ['time' | 'amount', 'desc' | 'asc']
                  setSortBy(b); setSortDir(d); setPage(1)
                }}
                className="w-full">
                <option value="time_desc">{t("时间 新→旧")}</option>
                <option value="time_asc">{t("时间 旧→新")}</option>
                <option value="amount_desc">{t("金额 高→低")}</option>
                <option value="amount_asc">{t("金额 低→高")}</option>
              </select>
            </div>
          </div>
        </div>

        {/* 年度与自定义时间段：选年度会清空日期，填日期则切回自定义 */}
        <div className="flex flex-col sm:flex-row sm:items-end gap-3 mt-3 pt-3 border-t border-rule">
          <div className="w-full sm:w-[180px]">
            <label className="text-xs text-muted block mb-1">{t('年度')}</label>
            <select
              value={year}
              onChange={e => { setYear(e.target.value); setStartDate(''); setEndDate(''); setPage(1) }}
              className="w-full"
            >
              <option value="">{t('全部年份')}</option>
              {dynYears.map(y => <option key={y} value={y}>{y}</option>)}
            </select>
          </div>
          <div className="flex-1 min-w-0">
            <label className="text-xs text-muted block mb-1">{t('自定义时间段')}</label>
            <div className="flex items-center gap-2">
              <input
                type="date"
                value={startDate}
                onChange={e => { setStartDate(e.target.value); setYear(''); setPage(1) }}
                aria-label={t('开始日期')}
                className="w-full min-w-0"
              />
              <span className="text-xs text-muted shrink-0">{t('至')}</span>
              <input
                type="date"
                value={endDate}
                onChange={e => { setEndDate(e.target.value); setYear(''); setPage(1) }}
                aria-label={t('结束日期')}
                className="w-full min-w-0"
              />
            </div>
          </div>
          <div className="w-full sm:w-[280px]">
            <label className="text-xs text-muted block mb-1">{t('金额区间')}</label>
            <div className="flex items-center gap-2">
              <input
                type="number"
                min="0"
                step="0.01"
                value={minAmount}
                onChange={e => { setMinAmount(e.target.value); setPage(1) }}
                placeholder={t('最低金额')}
                aria-label={t('最低金额')}
                className="w-full min-w-0"
              />
              <span className="text-xs text-muted shrink-0">{t('至')}</span>
              <input
                type="number"
                min="0"
                step="0.01"
                value={maxAmount}
                onChange={e => { setMaxAmount(e.target.value); setPage(1) }}
                placeholder={t('最高金额')}
                aria-label={t('最高金额')}
                className="w-full min-w-0"
              />
            </div>
          </div>
        </div>
      </div>

      {/* 操作栏 */}
      {(selectedIds.size > 0 || groups.length > 0 || entries.length > 0) && (
        <div className="flex items-center justify-between mb-3">
          <div className="text-sm text-muted">
            {viewDim === 'none'
              ? t("共 {total} 笔 · 当前页 {page} 笔", { total, page: entries.length })
              : t("共 {total} 组 · 当前页 {page} 组", { total, page: groups.length })}
            {selectedIds.size > 0 && <span className="ml-3 text-accent">{t("已选 {count} 条", { count: selectedIds.size })}</span>}
          </div>
          <div className="flex gap-2">
            {selectedIds.size > 0 && (
              <>
                <button className="btn flex items-center gap-1" onClick={() => doBatchMark('neutral')} title={t('批量标记为忽略')}>
                  <Ban size={14} /> {t("批量忽略")}
                </button>
                <button className="btn flex items-center gap-1" onClick={() => doBatchMark('neutral')} title={t('批量标记为转账')}>
                  <ArrowLeftRight size={14} /> {t("批量标转账")}
                </button>
                <button className="btn-danger btn flex items-center gap-2" onClick={doDelete}>
                  <Trash2 size={14} /> {t("删除选中")}
                </button>
              </>
            )}
            <button className="btn" onClick={toggleSelectAllPage} disabled={total === 0 || selectingPage}>
              {selectingPage ? t("读取中…") : t("全选本页")}
            </button>
          </div>
        </div>
      )}

      {/* 空态 */}
      {total === 0 && (
        <div className="card empty">
          <Filter size={32} className="mx-auto mb-3 opacity-50" />
          <div>{t("没有匹配的流水")}</div>
        </div>
      )}

      {/* 流水表：明细 / 聚合 */}
      {viewDim === 'none' ? (
        <div className="table-scroll border border-rule rounded-md">
          <table>
            <thead>
              <tr>
                <th className="w-[36px]">
                  <input
                    type="checkbox"
                    checked={entries.length > 0 && entries.every(r => selectedIds.has(r.id))}
                    onChange={toggleSelectDetailAll}
                    title={t('全选本页')}
                  />
                </th>
                <th className="w-[160px]">{t("对方账户")}</th>
                <th className="w-[96px]">{t("归属人")}</th>
                <th className="w-[150px]">{t("最后交易")}</th>
                <th className="w-[200px]">{t("平台 / 说明")}</th>
                <th className="w-[120px]">{t("资金来源")}</th>
                <th className="w-[96px] text-right">{t("收入")}</th>
                <th className="w-[96px] text-right">{t("支出")}</th>
                <th className="w-[110px]">{t("分类")}</th>
                <th className="w-[190px]">{t("备注")}</th>
                <th className="w-[130px] text-right">{t("操作")}</th>
              </tr>
            </thead>
            <tbody>
              {entries.map(r => {
                const amount = formatAmount(r.amount)
                return (
                <tr key={r.id} data-entry-id={r.id} className="text-xs">
                  <td>
                    <input type="checkbox" checked={selectedIds.has(r.id)} onChange={() => toggleSelect(r.id)} />
                  </td>
                  <td className="font-medium">{r.counterparty || '(未知)'}</td>
                  <td className="text-muted truncate max-w-[96px]" title={r.owner}>{r.owner || '-'}</td>
                  <td className="text-muted">{formatDateTime(r.occurred_at)}</td>
                  <td className="text-muted truncate max-w-[260px]" title={r.description}>
                    <span className="text-blue mr-1">[{sourceLabel(r.source)}]</span>
                    <span className={`mr-1 ${directionClass(r)}`}>{t(formatDirection(r.direction))}</span>
                    {r.description || r.raw_category}
                  </td>
                  {renderFundingSourceCell(r)}
                  <td data-col="income" className={`text-right font-mono ${amountClass(r, true)}`}>{isCreditSide(r) ? amount : '-'}</td>
                  <td data-col="expense" className={`text-right font-mono ${isCreditSide(r) ? 'text-muted' : amountClass(r, false)}`}>
                    {!isCreditSide(r) ? amount : '-'}
                  </td>
                  <td className="text-muted">{r.subcategory ? `${r.category}/${r.subcategory}` : r.category || '-'}</td>
                  {renderEntryNote(r)}
                  {renderEntryActions(r)}
                </tr>
                )
              })}
            </tbody>
          </table>
        </div>
      ) : (
        <div className="table-scroll border border-rule rounded-md">
          <table>
            <thead>
              <tr>
                <th className="w-[36px]"></th>
                <th className="w-[120px]">{dimHeader}</th>
                {showCounterpartyCol && <th className="w-[180px]">{t("对方账户")}</th>}
                {showOwnerCol && <th className="w-[96px]">{t("归属人")}</th>}
                <th className="w-[140px]">{t("最后交易")}</th>
                <th className="w-[180px]">{t("平台 / 说明")}</th>
                <th className="w-[120px]">{t("资金来源")}</th>
                <th className="w-[96px] text-right">{t("收入")}</th>
                <th className="w-[96px] text-right">{t("支出")}</th>
                {showCategoryCol && <th className="w-[100px]">{t("分类")}</th>}
                <th className="w-[210px]">{t("备注")}</th>
                <th className="w-[60px] text-right">{t("笔数")}</th>
                <th className="w-[130px] text-right">{t("操作")}</th>
              </tr>
            </thead>
            <tbody>
              {groups.map(g => {
                const key = String(g.key ?? '')
                const ek = groupKey(viewDim, key)
                const expandedGroup = expanded.find(e => e.key === ek)
                const label = viewDim === 'source' ? sourceLabel(key) : (key || '(未知)')
                return (
                  <Fragment key={ek}>
                    <tr
                      data-group={ek}
                      className="cursor-pointer hover:bg-bg3/60"
                      onClick={() => toggleGroup(g)}
                    >
                      <td>
                        {expandedGroup ? <ChevronDown size={16} /> : <ChevronRight size={16} />}
                      </td>
                      <td className="font-medium">{label}</td>
                      {showCounterpartyCol && (
                        <td className="text-xs text-muted truncate max-w-[180px]" title={g.counterparty_names || ''}>
                          {shortCounterparties(g.counterparty_names)}
                          {g.counterparties > 1 && <span className="ml-1">({t('{n} 位对方', { n: g.counterparties })})</span>}
                        </td>
                      )}
                      {showOwnerCol && <td className="text-xs text-muted truncate max-w-[96px]" title={g.owner}>{g.owner || '-'}</td>}
                      <td className="text-xs text-muted">{formatDateTime(g.last_time)}</td>
                      <td className="text-xs">{allSourceLabels(g.sources || g.source)}</td>
                      <td></td>
                      <td className="text-right font-mono text-accent">
                        {g.income > 0 ? formatAmount(g.income) : <span className="text-muted">-</span>}
                      </td>
                      <td className="text-right font-mono text-accent2">
                        {g.expense > 0 ? formatAmount(g.expense) : <span className="text-muted">-</span>}
                      </td>
                      {showCategoryCol && <td className="text-xs">{g.category || '-'}</td>}
                      <td className="text-xs">
                        {g.modified > 0
                          ? <span className="text-accent2" title={t("退款对账修改过的笔数")}>{t('已改 {n} 笔', { n: g.modified })}</span>
                          : <span className="text-muted">-</span>}
                      </td>
                      <td className="text-right font-mono text-sm">{g.count}</td>
                      <td></td>
                    </tr>
                    {expandedGroup && expandedGroup.rows.map(r => {
                      const amount = formatAmount(r.amount)
                      return (
                      <tr key={r.id} data-entry-id={r.id} className="bg-bg3/30 text-xs">
                        <td onClick={e => e.stopPropagation()}>
                          <input
                            type="checkbox"
                            checked={selectedIds.has(r.id)}
                            onChange={() => toggleSelect(r.id)}
                            onClick={e => e.stopPropagation()}
                          />
                        </td>
                        <td className="pl-6 text-muted">{entryDimKey(viewDim, r) || '(未知)'}</td>
                        {showCounterpartyCol && <td className="font-medium text-muted">{r.counterparty || '(未知)'}</td>}
                        {showOwnerCol && <td className="text-muted truncate max-w-[96px]" title={r.owner}>{r.owner || '-'}</td>}
                        <td className="text-muted">{formatDateTime(r.occurred_at)}</td>
                        <td className="text-muted truncate max-w-[260px]" title={r.description}>
                          <span className="text-blue mr-1">[{sourceLabel(r.source)}]</span>
                          <span className={`mr-1 ${directionClass(r)}`}>{t(formatDirection(r.direction))}</span>
                          {r.description || r.raw_category}
                        </td>
                        {renderFundingSourceCell(r)}
                        <td data-col="income" className={`text-right font-mono ${amountClass(r, true)}`}>{isCreditSide(r) ? amount : '-'}</td>
                        <td data-col="expense" className={`text-right font-mono ${isCreditSide(r) ? 'text-muted' : amountClass(r, false)}`}>
                          {!isCreditSide(r) ? amount : '-'}
                        </td>
                        {showCategoryCol && <td className="text-muted">{r.subcategory ? `${r.category}/${r.subcategory}` : r.category}</td>}
                        {renderEntryNote(r)}
                        <td></td>
                        {renderEntryActions(r)}
                      </tr>
                      )
                    })}
                  </Fragment>
                )
              })}
            </tbody>
          </table>
        </div>
      )}

      {/* 分页 */}
      {totalPages > 1 && (
        <div className="flex items-center justify-center gap-2 mt-6">
          <button className="btn" disabled={page === 1} onClick={() => setPage(p => p - 1)}>{t("上一页")}</button>
          <span className="text-sm text-muted">
            {viewDim === 'none'
              ? t("第 {page} / {pages} 页（每页 {size} 笔）", { page, pages: totalPages, size: pageSize })
              : t("第 {page} / {pages} 页（每页 {size} 组）", { page, pages: totalPages, size: pageSize })}
          </span>
          <button className="btn" disabled={page === totalPages} onClick={() => setPage(p => p + 1)}>{t("下一页")}</button>
        </div>
      )}
    </div>
  )
}
