import { useEffect, useMemo, useState } from 'react'
import { Plus, Minus, Home, RefreshCw, Pencil, Trash2, Download, Upload, Database, ChevronDown, ChevronRight, FileText, User } from 'lucide-react'
import {
  listKeywords, addKeyword, deleteKeyword,
  listWhitelistEntries, addWhitelistEntry, deleteWhitelistEntry,
  listBatches, listEntriesByBatch, deleteBatch, deleteBatches, countEntries,
  type CategoryKeywordRow,
} from '@/core/ledger'
import type { ImportBatch, LedgerEntry } from '@/core/types'
import { getDB, inspectDatabaseBytes, replaceDatabase, resetAllData, type DatabaseInfo } from '@/core/storage'
import { buildSnapshotZip, parseSnapshotFile } from '@/core/databaseSnapshot'
import {
  listCategories, listSubcategories, addCategory, renameCategory, deleteCategory,
  addSubcategory, renameSubcategory, deleteSubcategory,
  type CategoryRow, type SubcategoryRow,
} from '@/core/categories'
import {
  reclassifyAll, type ReclassifyResult,
  isWeakKeyword, stripWeakKeyword, WEAK_PREFIX,
} from '@/core/classify'
import { RESERVED_SECONDARY } from '@/core/constants'
import { formatAmount, formatDateTime, formatDirection, directionColor } from '@/utils/format'
import { sourceLabel } from '@/core/parsers/registry'
import { useI18n } from '@/i18n'

function downloadBlob(data: BlobPart, filename: string, type: string) {
  const url = URL.createObjectURL(new Blob([data], { type }))
  const a = document.createElement('a')
  a.href = url
  a.download = filename
  a.click()
  setTimeout(() => URL.revokeObjectURL(url), 1000)
}

export default function RulesPage() {
  const { t } = useI18n()
  const [cats, setCats] = useState<CategoryRow[]>([])
  const [subs, setSubs] = useState<SubcategoryRow[]>([])
  const [keywords, setKeywords] = useState<CategoryKeywordRow[]>([])
  const [whitelistEntries, setWhitelistEntries] = useState<{ id: number; name: string }[]>([])
  const [selectedPrimary, setSelectedPrimary] = useState<string | null>(null)
  const [selectedSecondary, setSelectedSecondary] = useState<string>(RESERVED_SECONDARY)
  const [newKeyword, setNewKeyword] = useState('')
  const [newKeywordWeak, setNewKeywordWeak] = useState(false)
  const [newWhitelistName, setNewWhitelistName] = useState('')
  const [applying, setApplying] = useState(false)
  const [result, setResult] = useState<ReclassifyResult | null>(null)
  const [onlyIgnored, setOnlyIgnored] = useState(false)

  // 账单数据导入导出 / 危险操作（原设置页）
  const [count, setCount] = useState(0)
  const [batchCount, setBatchCount] = useState(0)
  const [batches, setBatches] = useState<ImportBatch[]>([])
  const [showBatchDelete, setShowBatchDelete] = useState(false)
  const [expandedBatch, setExpandedBatch] = useState<number | null>(null)
  const [batchRows, setBatchRows] = useState<LedgerEntry[]>([])
  const [selectedBatchIds, setSelectedBatchIds] = useState<Set<number>>(new Set())
  const [batchMsg, setBatchMsg] = useState<string | null>(null)
  const [dbInfo, setDbInfo] = useState<DatabaseInfo | null>(null)
  const [snapshotMsg, setSnapshotMsg] = useState<string | null>(null)
  const [snapshotErrors, setSnapshotErrors] = useState<string[]>([])
  const [restoring, setRestoring] = useState(false)

  const refresh = async () => {
    const [c, k, f] = await Promise.all([listCategories(), listKeywords(), listWhitelistEntries()])
    setCats(c)
    setKeywords(k)
    setWhitelistEntries(f)
    setSelectedPrimary(prev => (prev && c.some(x => x.name === prev) ? prev : (c[0]?.name ?? null)))
    try {
      setCount(await countEntries())
      const bs = await listBatches()
      setBatches(bs)
      setBatchCount(bs.length)
      const db = await getDB()
      const q = (sql: string) => Number(Object.values(db.exec(sql)[0] ?? {})[0] ?? 0)
      setDbInfo({
        entries: q('SELECT COUNT(*) AS n FROM ledger_entries'),
        batches: q('SELECT COUNT(*) AS n FROM import_batches'),
        categories: q('SELECT COUNT(*) AS n FROM categories'),
        subcategories: q('SELECT COUNT(*) AS n FROM subcategories'),
        keywords: q('SELECT COUNT(*) AS n FROM category_keywords'),
        familyAccounts: q('SELECT COUNT(*) AS n FROM family_accounts'),
        size: db.db.export().length,
      })
    } catch {}
    return c
  }

  useEffect(() => { refresh() }, [])

  useEffect(() => {
    if (!selectedPrimary) { setSubs([]); return }
    ;(async () => {
      const s = await listSubcategories(selectedPrimary)
      setSubs(s)
      setSelectedSecondary(prev =>
        prev === RESERVED_SECONDARY || s.some(x => x.name === prev) ? prev : RESERVED_SECONDARY,
      )
    })()
  }, [selectedPrimary])

  const selectedPath = selectedPrimary ? `${selectedPrimary}/${selectedSecondary}` : ''
  const selectedKeywords = useMemo(
    () => keywords.filter(k => {
      const path = k.category.includes('/') ? k.category : `${k.category}/${RESERVED_SECONDARY}`
      return path === selectedPath
    }),
    [keywords, selectedPath],
  )
  const systemCount = selectedKeywords.filter(k => k.origin === 'system').length
  const userCount = selectedKeywords.filter(k => k.origin === 'user').length
  const weakCount = selectedKeywords.filter(k => isWeakKeyword(k.word)).length

  // ===== 关键词 =====
  const doAddKeyword = async () => {
    const clean = stripWeakKeyword(newKeyword)
    if (!clean || !selectedPath) return
    const stored = newKeywordWeak ? `${WEAK_PREFIX}${clean}` : clean
    if (selectedKeywords.some(k => k.word === stored)) {
      alert(t("该关键词已存在"))
      return
    }
    await addKeyword(selectedPath, stored)
    setNewKeyword('')
    await refresh()
  }

  const doDeleteKeyword = async (id: number, origin: string) => {
    if (origin === 'system' && !confirm(t("确定删除系统关键词？删除后需要手动加回。"))) return
    await deleteKeyword(id)
    await refresh()
  }

  // ===== 一级分类 =====
  const doAddCategory = async () => {
    const name = prompt('新的一级分类名称')?.trim()
    if (!name) return
    if (cats.some(c => c.name === name)) { alert(t("该一级分类已存在")); return }
    await addCategory(name)
    await refresh()
    setSelectedPrimary(name)
  }

  const doRenameCategory = async () => {
    if (!selectedPrimary) return
    const name = prompt('重命名一级分类（历史流水会一起更新）', selectedPrimary)?.trim()
    if (!name || name === selectedPrimary) return
    if (cats.some(c => c.name === name)) { alert(t("该一级分类已存在")); return }
    await renameCategory(selectedPrimary, name)
    await refresh()
    setSelectedPrimary(name)
  }

  const doDeleteCategory = async () => {
    if (!selectedPrimary) return
    if (!confirm(`删除一级分类「${selectedPrimary}」？\n该分类下的二级和关键词会一并删除，历史流水归入「未分类」。`)) return
    await deleteCategory(selectedPrimary)
    await refresh()
    setSelectedPrimary(null)
  }

  // ===== 二级分类 =====
  const doAddSubcategory = async () => {
    if (!selectedPrimary) return
    const name = prompt('新的二级分类名称')?.trim()
    if (!name) return
    if (name === RESERVED_SECONDARY || subs.some(s => s.name === name)) { alert(t("该二级分类已存在")); return }
    await addSubcategory(selectedPrimary, name)
    const s = await listSubcategories(selectedPrimary)
    setSubs(s)
    setSelectedSecondary(name)
  }

  const doRenameSubcategory = async () => {
    if (!selectedPrimary || selectedSecondary === RESERVED_SECONDARY) return
    const name = prompt('重命名二级分类（历史流水会一起更新）', selectedSecondary)?.trim()
    if (!name || name === selectedSecondary) return
    if (subs.some(s => s.name === name)) { alert(t("该二级分类已存在")); return }
    await renameSubcategory(selectedPrimary, selectedSecondary, name)
    const s = await listSubcategories(selectedPrimary)
    setSubs(s)
    setSelectedSecondary(name)
    await refresh()
  }

  const doDeleteSubcategory = async () => {
    if (!selectedPrimary || selectedSecondary === RESERVED_SECONDARY) return
    if (!confirm(`删除二级分类「${selectedPrimary}/${selectedSecondary}」？\n其关键词会一并删除，历史流水回到「${RESERVED_SECONDARY}」。`)) return
    await deleteSubcategory(selectedPrimary, selectedSecondary)
    const s = await listSubcategories(selectedPrimary)
    setSubs(s)
    setSelectedSecondary(RESERVED_SECONDARY)
    await refresh()
  }

  // ===== 白名单 =====
  const doAddWhitelist = async () => {
    if (!newWhitelistName.trim()) return
    await addWhitelistEntry(newWhitelistName.trim())
    setNewWhitelistName('')
    await refresh()
  }

  const doDeleteWhitelist = async (id: number) => {
    await deleteWhitelistEntry(id)
    setWhitelistEntries(prev => prev.filter(f => f.id !== id)) // 立即更新界面，不等 refresh
    await refresh()
  }

  // ===== 重新应用规则 =====
  const doReclassify = async () => {
    if (applying) return
    setApplying(true)
    try {
      const r = await reclassifyAll()
      setResult(r)
      setOnlyIgnored(false)
    } catch (e: any) {
      alert(`重算失败：${String(e?.message ?? e)}`)
    } finally {
      setApplying(false)
    }
  }

  const changeRows = useMemo(() => {
    if (!result) return []
    return onlyIgnored
      ? result.changes.filter(c => c.old_category !== 'ignore' && c.new_category === 'ignore')
      : result.changes
  }, [result, onlyIgnored])

  // ===== 账单数据导入 / 导出：一个文件带走全部数据（流水 + 分类配置 + 白名单 + 处理记录） =====
  const dateTag = () => new Date().toISOString().slice(0, 10)

  const doExport = async () => {
    setSnapshotErrors([])
    try {
      const db = await getDB()
      const bytes = db.db.export()
      const info = await inspectDatabaseBytes(bytes)
      const payload = await buildSnapshotZip(bytes, {
        entries: info.entries,
        batches: info.batches,
        categories: info.categories,
        subcategories: info.subcategories,
        keywords: info.keywords,
        family_accounts: info.familyAccounts,
      })
      downloadBlob(payload, `账单数据-${dateTag()}.zip`, 'application/zip')
      setSnapshotMsg(t("✅ 账单数据已导出：{n} 笔流水及全部分类规则，传到另一台设备导入即可", { n: info.entries }))
      setTimeout(() => setSnapshotMsg(null), 5000)
    } catch (e: any) {
      setSnapshotErrors([t("导出失败：{msg}", { msg: String(e?.message ?? e) })])
    }
  }

  const doImport = async (file: File) => {
    setSnapshotMsg(null)
    setSnapshotErrors([])
    try {
      const bytes = (await parseSnapshotFile(file)).bytes
      const info = await inspectDatabaseBytes(bytes)
      const ok = confirm(t("导入会覆盖当前设备上的全部账单数据（当前 {n} 笔流水），替换为文件中的 {m} 笔流水及分类规则，确定继续？", {
        n: count, m: info.entries,
      }))
      if (!ok) return
      setRestoring(true)
      await replaceDatabase(bytes)
      alert(t("✅ 已导入 {n} 笔流水及全部分类规则，页面即将刷新…", { n: info.entries }))
      location.reload()
    } catch (e: any) {
      setSnapshotErrors([t("导入失败：{msg}", { msg: String(e?.message ?? e) })])
    } finally {
      setRestoring(false)
    }
  }

  const doClear = async () => {
    const ok = confirm(t("⚠️ 清空后本机所有流水、分类规则和处理记录都会被删除，且无法恢复。建议先导出账单数据备份。确定继续吗？"))
    if (!ok) return
    if (!confirm(t("真的要清空吗？二次确认。"))) return
    await resetAllData()
    location.reload()
  }

  const toggleBatch = async (id: number) => {
    if (expandedBatch === id) {
      setExpandedBatch(null)
      setBatchRows([])
      return
    }
    setExpandedBatch(id)
    setBatchRows(await listEntriesByBatch(id))
  }

  const toggleBatchSelect = (id: number) => {
    setSelectedBatchIds(prev => {
      const next = new Set(prev)
      if (next.has(id)) next.delete(id)
      else next.add(id)
      return next
    })
  }
  const allBatchSelected = batches.length > 0 && selectedBatchIds.size === batches.length
  const toggleAllBatchSelect = () => {
    setSelectedBatchIds(allBatchSelected ? new Set() : new Set(batches.map(b => b.id)))
  }
  const selectedEntryCount = batches
    .filter(b => selectedBatchIds.has(b.id))
    .reduce((sum, b) => sum + (b.inserted || 0), 0)

  const clearBatchSelection = () => {
    setSelectedBatchIds(prev => {
      const next = new Set(prev)
      next.clear()
      return next
    })
  }

  const doDeleteBatch = async (b: ImportBatch) => {
    const ok = confirm(t("确定删除账单「{name}」？将同时删除它导入的 {n} 条流水，处理记录中仍保留删除痕迹。此操作不可恢复。", {
      name: b.filename, n: b.inserted,
    }))
    if (!ok) return
    const n = await deleteBatch(b.id)
    setBatchMsg(t("✅ 已删除账单「{name}」及其 {n} 条流水", { name: b.filename, n }))
    clearBatchSelection()
    setExpandedBatch(null)
    setBatchRows([])
    await refresh()
    setTimeout(() => setBatchMsg(null), 5000)
  }

  const doDeleteSelectedBatches = async () => {
    const ids = [...selectedBatchIds]
    if (!ids.length) return
    const ok = confirm(t("确定删除选中的 {n} 份账单？将同时删除它们导入的 {m} 条流水，处理记录中仍保留删除痕迹。此操作不可恢复。", {
      n: ids.length, m: selectedEntryCount,
    }))
    if (!ok) return
    const r = await deleteBatches(ids)
    setBatchMsg(t("✅ 已删除 {n} 份账单及其 {m} 条流水", { n: r.batches, m: r.entries }))
    clearBatchSelection()
    setExpandedBatch(null)
    setBatchRows([])
    await refresh()
    setTimeout(() => setBatchMsg(null), 5000)
  }

  return (
    <div className="px-[5%] py-6">
      <div className="flex flex-col sm:flex-row sm:items-start sm:justify-between gap-4 mb-6">
        <div className="min-w-0">
          <h1 className="text-2xl font-bold mb-1">{t("🔧 分类规则")}</h1>
          <p className="text-muted">
            {t("一级分类可自定义增删改；二级分类由你按需添加，未建二级的关键词归入该一级的「未分类」。")}
          </p>
        </div>
        <button
          className="btn-primary btn flex items-center gap-2 self-start whitespace-nowrap"
          onClick={doReclassify}
          disabled={applying}
          title={t("按当前关键词和白名单重新分类全部历史流水")}
        >
          <RefreshCw size={14} className={applying ? 'animate-spin' : ''} />
          {applying ? '重算中…' : '重新应用规则'}
        </button>
      </div>

      {/* 重算结果 */}
      {result && (
        <div className="card mb-6 border-accent/40">
          <div className="flex items-center justify-between mb-3">
            <div className="font-semibold">{t("重算完成")}</div>
            <button className="text-xs text-muted hover:text-ink" onClick={() => setResult(null)}>{t("关闭")}</button>
          </div>
          <div className="flex flex-wrap gap-x-8 gap-y-2 text-sm mb-4">
            <div>{t("扫描")} <strong className="text-ink">{result.scanned}</strong> {t("条")}</div>
            <div>{t("更新")} <strong className="text-accent">{result.updated}</strong> {t("条")}</div>
            <div>{t("新忽略")} <strong className="text-accent2">{result.newly_ignored}</strong> {t("条")}</div>
            <div>{t("恢复")} <strong className="text-blue">{result.restored}</strong> {t("条")}</div>
          </div>

          {result.updated === 0 ? (
            <div className="text-sm text-muted">{t("当前规则与已有数据一致，没有需要变更的流水。")}</div>
          ) : (
            <>
              <label className="flex items-center gap-2 text-xs text-muted mb-2">
                <input type="checkbox" checked={onlyIgnored} onChange={e => setOnlyIgnored(e.target.checked)} />
                仅看新忽略的记录（{result.newly_ignored} 条）
              </label>
              <div className="table-scroll max-h-[360px] overflow-auto border border-rule rounded-md">
                <table>
                  <thead>
                    <tr>
                      <th className="w-[110px]">{t("最后交易")}</th>
                      <th className="w-[120px]">{t("对方")}</th>
                      <th>{t("说明")}</th>
                      <th className="w-[150px]">{t("分类")}</th>
                      <th className="w-[110px]">{t("方向")}</th>
                    </tr>
                  </thead>
                  <tbody>
                    {changeRows.length === 0 ? (
                      <tr><td colSpan={5} className="text-center text-muted text-xs py-4">{t("（无匹配记录）")}</td></tr>
                    ) : changeRows.map(c => (
                      <tr key={c.id}>
                        <td className="text-xs text-muted">{formatDateTime(c.occurred_at)}</td>
                        <td className="text-xs">{c.counterparty || '(未知)'}</td>
                        <td className="text-xs text-muted truncate max-w-[280px]" title={c.description}>{c.description}</td>
                        <td className="text-xs">
                          <span className="text-muted">{c.old_category || '-'}</span>
                          <span className="mx-1 text-muted">→</span>
                          <span className="text-ink">{c.new_category || '-'}</span>
                          {c.new_subcategory && <span className="text-muted">/{c.new_subcategory}</span>}
                        </td>
                        <td className="text-xs">
                          <span className={directionColor(c.old_direction)}>{formatDirection(c.old_direction)}</span>
                          <span className="mx-1 text-muted">→</span>
                          <span className={directionColor(c.new_direction)}>{formatDirection(c.new_direction)}</span>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          )}
        </div>
      )}

      {/* 一级分类 */}
      <div className="card mb-4">
        <div className="flex items-center justify-between mb-3">
          <div className="text-xs text-muted">{t("一级分类")}</div>
          <div className="flex items-center gap-1.5">
            {selectedPrimary && (
              <>
                <button className="btn btn-ghost py-1 px-2 text-xs flex items-center gap-1" onClick={doRenameCategory} title={t("重命名一级")}>
                  <Pencil size={11} /> {t("改名")}
                </button>
                <button className="btn btn-ghost py-1 px-2 text-xs flex items-center gap-1 text-accent2" onClick={doDeleteCategory} title={t("删除一级")}>
                  <Trash2 size={11} /> {t("删除")}
                </button>
              </>
            )}
            <button className="btn btn-ghost py-1 px-2 text-xs flex items-center gap-1" onClick={doAddCategory}>
              <Plus size={11} /> {t("一级")}
            </button>
          </div>
        </div>
        <div className="flex flex-wrap gap-2">
          {cats.length === 0 && <span className="text-xs text-muted">{t("（暂无一级分类，点击右上角新增）")}</span>}
          {cats.map(c => (
            <button
              key={c.id}
              type="button"
              onClick={() => { setSelectedPrimary(c.name); setSelectedSecondary(RESERVED_SECONDARY) }}
              className={`px-4 py-1.5 rounded-md text-sm border transition-colors ${
                selectedPrimary === c.name
                  ? 'bg-accent on-accent border-accent font-semibold'
                  : 'bg-bg3 border-rule hover:border-accent text-ink'
              }`}
            >{c.name}</button>
          ))}
        </div>
      </div>

      {/* 二级分类 */}
      {selectedPrimary && (
        <div className="card mb-4">
          <div className="flex items-center justify-between mb-3">
            <div className="text-xs text-muted">「{selectedPrimary}」的二级分类</div>
            <div className="flex items-center gap-1.5">
              {selectedSecondary !== RESERVED_SECONDARY && (
                <>
                  <button className="btn btn-ghost py-1 px-2 text-xs flex items-center gap-1" onClick={doRenameSubcategory} title={t("重命名二级")}>
                    <Pencil size={11} /> {t("改名")}
                  </button>
                  <button className="btn btn-ghost py-1 px-2 text-xs flex items-center gap-1 text-accent2" onClick={doDeleteSubcategory} title={t("删除二级")}>
                    <Trash2 size={11} /> {t("删除")}
                  </button>
                </>
              )}
              <button className="btn btn-ghost py-1 px-2 text-xs flex items-center gap-1" onClick={doAddSubcategory}>
                <Plus size={11} /> {t("二级")}
              </button>
            </div>
          </div>
          <div className="flex flex-wrap gap-2">
            <button
              type="button"
              onClick={() => setSelectedSecondary(RESERVED_SECONDARY)}
              className={`px-3 py-1 rounded-md text-xs border transition-colors ${
                selectedSecondary === RESERVED_SECONDARY
                  ? 'bg-blue on-accent border-blue font-semibold'
                  : 'bg-bg3 border-rule hover:border-blue/60 text-muted'
              }`}
            >{RESERVED_SECONDARY}</button>
            {subs.map(s => (
              <button
                key={s.id}
                type="button"
                onClick={() => setSelectedSecondary(s.name)}
                className={`px-3 py-1 rounded-md text-xs border transition-colors ${
                  selectedSecondary === s.name
                    ? 'bg-blue on-accent border-blue font-semibold'
                    : 'bg-bg3 border-rule hover:border-blue/60 text-ink'
                }`}
              >{s.name}</button>
            ))}
          </div>
        </div>
      )}

      {/* 关键词 */}
      {selectedPath && (
        <div className="card mb-6">
          <div className="flex flex-col sm:flex-row sm:items-start sm:justify-between gap-3 mb-4">
            <div className="min-w-0 break-words">
              <div className="font-semibold">{selectedPath}</div>
              <div className="text-xs text-muted mt-0.5">
                共 {selectedKeywords.length} 个关键词（系统 {systemCount} · 自定义 {userCount}
                {weakCount > 0 && ` · 兜底 ${weakCount}`}）
              </div>
              <div className="text-xs text-muted mt-1">
                {t("「仅作兜底」的词只有具体关键词都没命中时才生效，适合放「转账」这类宽泛词。")}
              </div>
            </div>
            <div className="flex flex-wrap sm:flex-nowrap items-center gap-2 w-full sm:w-auto min-w-0">
              <input
                type="text"
                value={newKeyword}
                onChange={e => setNewKeyword(e.target.value)}
                onKeyDown={e => e.key === 'Enter' && doAddKeyword()}
                placeholder={t("添加关键词")}
                className="w-full sm:w-[160px] min-w-0"
              />
              <label className="flex items-center gap-1 text-xs text-muted whitespace-nowrap cursor-pointer">
                <input
                  type="checkbox"
                  checked={newKeywordWeak}
                  onChange={e => setNewKeywordWeak(e.target.checked)}
                />
                {t("仅作兜底")}
              </label>
              <button className="btn-primary btn" onClick={doAddKeyword} disabled={!stripWeakKeyword(newKeyword)}>
                <Plus size={14} /> {t("添加")}
              </button>
            </div>
          </div>

          <div className="flex flex-wrap gap-2">
            {selectedKeywords.length === 0 ? (
              <div className="text-sm text-muted py-2">{t("（暂无关键词）")}</div>
            ) : selectedKeywords.map(k => (
              <div
                key={k.id}
                className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md text-xs border ${
                  isWeakKeyword(k.word)
                    ? 'bg-bg3 border-amber/40 text-amber'
                    : k.origin === 'system'
                      ? 'bg-bg3 border-rule text-muted'
                      : 'bg-bg3 border-blue/40 text-blue'
                }`}
                title={isWeakKeyword(k.word) ? '兜底词：仅当没有具体关键词命中时生效' : undefined}
              >
                <span>{stripWeakKeyword(k.word)}</span>
                {isWeakKeyword(k.word) && (
                  <span className="text-[10px] px-1 rounded bg-amber/15">{t("兜底")}</span>
                )}
                <button
                  className="ml-1 text-muted hover:text-accent2 p-0.5 rounded"
                  onClick={() => doDeleteKeyword(k.id, k.origin)}
                  title={k.origin === 'system' ? '删除系统关键词' : '删除'}
                >
                  <Minus size={10} />
                </button>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* 白名单 */}
      <div className="card">
        <div className="flex items-center gap-2 mb-3">
          <Home size={16} className="text-accent" />
          <div className="font-semibold">{t("白名单（匹配即忽略）")}</div>
        </div>
        <div className="text-xs text-muted mb-4">
          {t("对方账户命中这里的名字时，该笔账单会被自动标记为「忽略」（不计收支，不参与统计）。例如账户 A 转账给账户 B，两条都要忽略。可以是家庭成员、自己的其他账户或常来往的对手，需填写对方账户全名（含别名后缀）。")}
        </div>
        <div className="flex flex-wrap gap-2 mb-4">
          {whitelistEntries.map(f => (
            <div key={f.id} className="inline-flex items-center gap-1.5 px-3 py-1 rounded-md text-xs bg-bg3 border border-rule">
              <span>{f.name}</span>
              <button className="text-muted hover:text-accent2" onClick={() => doDeleteWhitelist(f.id)} title={t("删除")}>
                <Minus size={10} />
              </button>
            </div>
          ))}
          {whitelistEntries.length === 0 && <span className="text-xs text-muted">{t("（暂无白名单）")}</span>}
        </div>
        <div className="flex flex-wrap sm:flex-nowrap items-center gap-2 w-full sm:w-auto min-w-0">
          <input
            type="text"
            value={newWhitelistName}
            onChange={e => setNewWhitelistName(e.target.value)}
            onKeyDown={e => e.key === 'Enter' && doAddWhitelist()}
            placeholder={t("添加新名称（对方账户全名）")}
            className="w-full sm:w-[200px] min-w-0"
          />
          <button className="btn-primary btn whitespace-nowrap" onClick={doAddWhitelist} disabled={!newWhitelistName.trim()}>
            <Plus size={14} /> {t("添加")}
          </button>
        </div>
      </div>

      {/* 账单数据导入 / 导出：跨设备同步 */}
      <div className="card mt-6 mb-4">
        <div className="flex items-center gap-2 mb-3">
          <Database size={16} className="text-accent" />
          <div className="font-semibold">{t("导入 / 导出账单数据")}</div>
        </div>
        <div className="text-xs text-muted mb-4">
          {t("导出为 ZIP 压缩包（自动压缩，体积更小），导入时自动解压；一个文件包含流水、批次、分类、关键词、白名单和处理记录。在另一台设备或手机浏览器打开本站导入即可全部恢复。")}
        </div>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-2 text-xs mb-4">
          <div className="bg-bg3 rounded px-2 py-1.5">{t("流水")} <strong className="text-ink">{dbInfo?.entries ?? count}</strong></div>
          <div className="bg-bg3 rounded px-2 py-1.5">{t("批次")} <strong className="text-ink">{dbInfo?.batches ?? batchCount}</strong></div>
          <div className="bg-bg3 rounded px-2 py-1.5">{t("关键词")} <strong className="text-ink">{dbInfo?.keywords ?? '-'}</strong></div>
          <div className="bg-bg3 rounded px-2 py-1.5">{t("白名单")} <strong className="text-ink">{dbInfo?.familyAccounts ?? '-'}</strong></div>
        </div>
        <div className="flex gap-2 flex-wrap">
          <button className="btn-primary btn" onClick={doExport}>
            <Download size={14} /> {t("导出账单数据")}
          </button>
          <label className={`btn cursor-pointer ${restoring ? 'opacity-60' : ''}`}>
            <Upload size={14} /> {restoring ? t("导入中...") : t("导入账单数据")}
            <input
              type="file"
              accept=".zip,.json,application/zip,application/json"
              className="hidden"
              disabled={restoring}
              onChange={e => {
                const file = e.target.files?.[0]
                e.target.value = ''
                if (file) void doImport(file)
              }}
            />
          </label>
        </div>
        {snapshotMsg && (
          <div className="mt-3 p-2.5 rounded-md border border-accent/40 bg-accent/10 text-sm">{snapshotMsg}</div>
        )}
        {snapshotErrors.length > 0 && (
          <div className="mt-3 p-3 rounded-md border border-accent2/50 bg-accent2/10 text-xs">
            <div className="font-semibold text-accent2 mb-1">{t("操作失败，请检查文件后重试：")}</div>
            <ul className="list-disc pl-5 space-y-0.5">
              {snapshotErrors.map((err, i) => <li key={i}>{err}</li>)}
            </ul>
          </div>
        )}
      </div>

      {/* 危险操作 */}
      <div className="card border-accent2/30">
        <div className="font-semibold mb-3 text-accent2">{t("危险操作")}</div>
        <div className="text-xs text-muted mb-4">
          {t("会删除本机全部流水、批次、分类规则和处理记录，无法撤销。建议先导出账单数据备份。")}
        </div>
        <div className="flex gap-2 flex-wrap">
          <button className="btn-danger btn" onClick={() => { setShowBatchDelete(v => !v); setBatchMsg(null) }}>
            <Trash2 size={14} /> {t("删除指定账单")}
          </button>
          <button className="btn-danger btn" onClick={doClear}>
            <Trash2 size={14} /> {t("清空所有数据")}
          </button>
        </div>

        {showBatchDelete && (
          <div className="mt-4 border-t border-rule pt-4">
            <div className="text-xs text-muted mb-3">
              {t("可勾选多份账单一键删除：选中批次的流水会一起清除，分类规则和白名单不受影响。")}
            </div>
            {batches.length > 0 && (
              <div className="flex items-center gap-3 flex-wrap mb-3 text-xs">
                <label className="flex items-center gap-1 cursor-pointer">
                  <input type="checkbox" checked={allBatchSelected} onChange={toggleAllBatchSelect} />
                  {t("全选")}
                </label>
                <span className="text-muted">{t("已选 {n} 份账单，共 {m} 条流水", { n: selectedBatchIds.size, m: selectedEntryCount })}</span>
                <button
                  className="btn-danger btn text-xs px-2 py-1 flex items-center gap-1"
                  disabled={!selectedBatchIds.size}
                  onClick={doDeleteSelectedBatches}
                >
                  <Trash2 size={12} /> {t("删除选中")} ({selectedBatchIds.size})
                </button>
              </div>
            )}
            {batchMsg && (
              <div className="mb-3 p-2 rounded-md border border-accent/40 bg-accent/10 text-xs">{batchMsg}</div>
            )}
            {batches.length === 0 ? (
              <div className="text-xs text-muted py-4 text-center">{t("还没有导入过任何文件")}</div>
            ) : (
              <div className="space-y-2 max-h-[420px] overflow-auto">
                {batches.map(b => {
                  const open = expandedBatch === b.id
                  return (
                    <div key={b.id} className="border border-rule rounded-md overflow-hidden">
                      <div className="flex items-center gap-2 p-2.5 hover:bg-bg3/50 cursor-pointer" onClick={() => toggleBatch(b.id)}>
                        <input
                          type="checkbox"
                          checked={selectedBatchIds.has(b.id)}
                          onClick={e => e.stopPropagation()}
                          onChange={() => toggleBatchSelect(b.id)}
                          title={b.filename}
                        />
                        {open ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
                        <FileText size={15} className="text-muted" />
                        <div className="flex-1 min-w-0">
                          <div className="flex items-center gap-2 flex-wrap">
                            <span className="font-medium text-sm truncate">{b.filename}</span>
                            {b.owner && <span className="badge bg-blue/20 text-blue flex items-center gap-1"><User size={10} />{b.owner}</span>}
                            <span className="badge bg-bg3 text-muted">{sourceLabel(b.source)}</span>
                          </div>
                          <div className="text-xs text-muted mt-1 flex items-center gap-3 flex-wrap">
                            <span>{formatDateTime(b.created_at)}</span>
                            <span>{t("入库 {n} 笔", { n: b.inserted })}</span>
                            {b.skipped > 0 && <span>{t("重复 {n} 笔", { n: b.skipped })}</span>}
                          </div>
                        </div>
                        <button
                          className="btn-danger btn text-xs px-2 py-1 flex items-center gap-1"
                          onClick={e => { e.stopPropagation(); doDeleteBatch(b) }}
                        >
                          <Trash2 size={12} /> {t("删除批次")}
                        </button>
                      </div>
                      {open && (
                        <div className="table-scroll bg-bg3/20 border-t border-rule max-h-[280px] overflow-auto">
                          {batchRows.length ? (
                            <table className="text-xs">
                              <thead>
                                <tr>
                                  <th className="w-[110px]">{t("时间")}</th>
                                  <th className="w-[70px]">{t("方向")}</th>
                                  <th className="w-[80px] text-right">{t("金额")}</th>
                                  <th>{t("对方")}</th>
                                  <th>{t("说明")}</th>
                                  <th className="w-[100px]">{t("分类")}</th>
                                </tr>
                              </thead>
                              <tbody>
                                {batchRows.map(r => (
                                  <tr key={r.id}>
                                    <td className="text-muted">{formatDateTime(r.occurred_at)}</td>
                                    <td className={directionColor(r.direction)}>{formatDirection(r.direction)}</td>
                                    <td className={`text-right font-mono ${directionColor(r.direction)}`}>{formatAmount(r.amount)}</td>
                                    <td className="truncate max-w-[160px]">{r.counterparty}</td>
                                    <td className="truncate max-w-[200px]" title={r.description}>{r.description}</td>
                                    <td>{r.subcategory ? `${r.category}/${r.subcategory}` : r.category}</td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          ) : (
                            <div className="text-muted text-xs py-3 px-4">{t("（这批流水全部被重复跳过了）")}</div>
                          )}
                        </div>
                      )}
                    </div>
                  )
                })}
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  )
}
