import { useEffect, useState } from 'react'
import { Download, Upload, Trash2, Info, Database, ChevronDown, ChevronRight, FileText, User } from 'lucide-react'
import { getDB, inspectDatabaseBytes, replaceDatabase, resetAllData, type DatabaseInfo } from '@/core/storage'
import { buildSnapshot, parseSnapshot } from '@/core/databaseSnapshot'
import { countEntries, listBatches, listEntriesByBatch, deleteBatch } from '@/core/ledger'
import type { ImportBatch, LedgerEntry } from '@/core/types'
import { formatAmount, formatDateTime, formatDirection, directionColor } from '@/utils/format'
import { useI18n } from '@/i18n'

function downloadBlob(data: BlobPart, filename: string, type: string) {
  const url = URL.createObjectURL(new Blob([data], { type }))
  const a = document.createElement('a')
  a.href = url
  a.download = filename
  a.click()
  setTimeout(() => URL.revokeObjectURL(url), 1000)
}

export default function SettingsPage() {
  const { t } = useI18n()
  const [count, setCount] = useState(0)
  const [batchCount, setBatchCount] = useState(0)
  const [batches, setBatches] = useState<ImportBatch[]>([])
  const [showBatchDelete, setShowBatchDelete] = useState(false)
  const [expandedBatch, setExpandedBatch] = useState<number | null>(null)
  const [batchRows, setBatchRows] = useState<LedgerEntry[]>([])
  const [batchMsg, setBatchMsg] = useState<string | null>(null)
  const [dbInfo, setDbInfo] = useState<DatabaseInfo | null>(null)
  const [snapshotMsg, setSnapshotMsg] = useState<string | null>(null)
  const [snapshotErrors, setSnapshotErrors] = useState<string[]>([])
  const [restoring, setRestoring] = useState(false)

  const refresh = async () => {
    setCount(await countEntries())
    const bs = await listBatches()
    setBatches(bs)
    setBatchCount(bs.length)
    try {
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
  }
  useEffect(() => { refresh() }, [])

  const dateTag = () => new Date().toISOString().slice(0, 10)

  /** 导出：一个文件带走全部数据（流水 / 批次 / 分类规则 / 家庭成员 / 处理记录） */
  const doExport = async () => {
    setSnapshotErrors([])
    try {
      const db = await getDB()
      const bytes = db.db.export()
      const info = await inspectDatabaseBytes(bytes)
      const payload = buildSnapshot(bytes, {
        entries: info.entries,
        batches: info.batches,
        categories: info.categories,
        subcategories: info.subcategories,
        keywords: info.keywords,
        family_accounts: info.familyAccounts,
      })
      downloadBlob(JSON.stringify(payload), `账单数据-${dateTag()}.json`, 'application/json')
      setSnapshotMsg(t("✅ 账单数据已导出：{n} 笔流水，传到另一台设备导入即可", { n: info.entries }))
      setTimeout(() => setSnapshotMsg(null), 5000)
    } catch (e: any) {
      setSnapshotErrors([t("导出失败：{msg}", { msg: String(e?.message ?? e) })])
    }
  }

  /** 导入：只接受本应用导出的账单数据 JSON，整体应用 */
  const doImport = async (file: File) => {
    setSnapshotMsg(null)
    setSnapshotErrors([])
    try {
      const bytes = parseSnapshot(await file.text()).bytes
      const info = await inspectDatabaseBytes(bytes)
      const ok = confirm(t("导入会覆盖当前设备上的全部账单数据（当前 {n} 笔流水），替换为文件中的 {m} 笔流水，确定继续？", {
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

  const doDeleteBatch = async (b: ImportBatch) => {
    const ok = confirm(t("确定删除账单「{name}」？将同时删除它导入的 {n} 条流水，处理记录中仍保留删除痕迹。此操作不可恢复。", {
      name: b.filename, n: b.inserted,
    }))
    if (!ok) return
    const n = await deleteBatch(b.id)
    setBatchMsg(t("✅ 已删除账单「{name}」及其 {n} 条流水", { name: b.filename, n }))
    setExpandedBatch(null)
    setBatchRows([])
    await refresh()
    setTimeout(() => setBatchMsg(null), 5000)
  }

  return (
    <div className="px-[5%] py-6">
      <h1 className="text-2xl font-bold mb-6">{t("⚙️ 设置")}</h1>

      {/* 应用信息 */}
      <div className="card mb-4">
        <div className="flex items-center gap-2 mb-3">
          <Info size={16} className="text-accent" />
          <div className="font-semibold">{t("应用信息")}</div>
        </div>
        <div className="grid grid-cols-2 gap-3 text-sm">
          <div>
            <div className="text-muted text-xs">{t("版本")}</div>
            <div className="text-ink">{t("v0.1 (静态版)")}</div>
          </div>
          <div>
            <div className="text-muted text-xs">{t("流水记录")}</div>
            <div className="text-ink font-semibold text-lg">{count}</div>
          </div>
          <div>
            <div className="text-muted text-xs">{t("导入批次")}</div>
            <div className="text-ink font-semibold text-lg">{batchCount}</div>
          </div>
        </div>
      </div>

      {/* 账单数据导入 / 导出：跨设备同步 */}
      <div className="card mb-4">
        <div className="flex items-center gap-2 mb-3">
          <Database size={16} className="text-accent" />
          <div className="font-semibold">{t("导入 / 导出账单数据")}</div>
        </div>
        <div className="text-xs text-muted mb-4">
          {t("数据保存在本机浏览器。导出一个文件即可带走全部流水、批次、分类规则和家庭成员；在另一台设备或手机浏览器打开本站，导入这个文件就能直接查看，不用逐个重新导入账单。")}
        </div>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-2 text-xs mb-4">
          <div className="bg-bg3 rounded px-2 py-1.5">{t("流水")} <strong className="text-ink">{dbInfo?.entries ?? count}</strong></div>
          <div className="bg-bg3 rounded px-2 py-1.5">{t("批次")} <strong className="text-ink">{dbInfo?.batches ?? batchCount}</strong></div>
          <div className="bg-bg3 rounded px-2 py-1.5">{t("关键词")} <strong className="text-ink">{dbInfo?.keywords ?? '-'}</strong></div>
          <div className="bg-bg3 rounded px-2 py-1.5">{t("家庭成员")} <strong className="text-ink">{dbInfo?.familyAccounts ?? '-'}</strong></div>
        </div>
        <div className="flex gap-2 flex-wrap">
          <button className="btn-primary btn" onClick={doExport}>
            <Download size={14} /> {t("导出账单数据")}
          </button>
          <label className={`btn cursor-pointer ${restoring ? 'opacity-60' : ''}`}>
            <Upload size={14} /> {restoring ? t("导入中...") : t("导入账单数据")}
            <input
              type="file"
              accept=".json,application/json"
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
              {t("选择一份已导入的账单删除：该批次的流水会一起清除，分类规则和家庭成员不受影响。")}
            </div>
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
                        {open ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
                        <FileText size={15} className="text-muted" />
                        <div className="flex-1 min-w-0">
                          <div className="flex items-center gap-2 flex-wrap">
                            <span className="font-medium text-sm truncate">{b.filename}</span>
                            {b.owner && <span className="badge bg-blue/20 text-blue flex items-center gap-1"><User size={10} />{b.owner}</span>}
                            <span className="badge bg-bg3 text-muted">{b.source}</span>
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
                        <div className="bg-bg3/20 border-t border-rule max-h-[280px] overflow-auto">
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
