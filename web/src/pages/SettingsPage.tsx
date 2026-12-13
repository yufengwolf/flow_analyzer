import { useEffect, useState } from 'react'
import { Download, Upload, Trash2, RefreshCw, Info, RotateCcw, Database } from 'lucide-react'
import { getDB, inspectDatabaseBytes, replaceDatabase, type DatabaseInfo } from '@/core/storage'
import { buildSnapshot, parseSnapshot } from '@/core/databaseSnapshot'
import { clearAll, countEntries, listBatches } from '@/core/ledger'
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
  const [seededAt, setSeededAt] = useState('')
  const [msg, setMsg] = useState<string | null>(null)
  const [dbInfo, setDbInfo] = useState<DatabaseInfo | null>(null)
  const [snapshotMsg, setSnapshotMsg] = useState<string | null>(null)
  const [snapshotErrors, setSnapshotErrors] = useState<string[]>([])
  const [restoring, setRestoring] = useState(false)

  const refresh = async () => {
    setCount(await countEntries())
    const bs = await listBatches()
    setBatchCount(bs.length)
    try {
      const db = await getDB()
      const meta = db.exec("SELECT value FROM app_meta WHERE key='seeded_at'")
      setSeededAt((meta[0] as any)?.value ?? '')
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

  const doExportSqlite = async () => {
    setSnapshotErrors([])
    try {
      const db = await getDB()
      const bytes = db.db.export()
      const info = await inspectDatabaseBytes(bytes)
      downloadBlob(bytes, `flow-analyzer-${dateTag()}.sqlite`, 'application/x-sqlite3')
      setSnapshotMsg(t("✅ 数据库文件已下载：{n} 条流水", { n: info.entries }))
      setTimeout(() => setSnapshotMsg(null), 4000)
    } catch (e: any) {
      setSnapshotErrors([t("导出失败：{msg}", { msg: String(e?.message ?? e) })])
    }
  }

  const doExportSnapshot = async () => {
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
      downloadBlob(JSON.stringify(payload), `flow-analyzer-snapshot-${dateTag()}.json`, 'application/json')
      setSnapshotMsg(t("✅ 快照已下载：{n} 条流水，传到手机导入即可", { n: info.entries }))
      setTimeout(() => setSnapshotMsg(null), 5000)
    } catch (e: any) {
      setSnapshotErrors([t("导出失败：{msg}", { msg: String(e?.message ?? e) })])
    }
  }

  const doRestoreDatabase = async (file: File) => {
    setSnapshotMsg(null)
    setSnapshotErrors([])
    try {
      let bytes: Uint8Array
      let source: string
      if (/\.json$/i.test(file.name)) {
        const parsed = parseSnapshot(await file.text())
        bytes = parsed.bytes
        source = parsed.legacy ? t("旧版备份 JSON") : t("快照 JSON")
      } else {
        bytes = new Uint8Array(await file.arrayBuffer())
        source = t("SQLite 数据库文件")
      }
      const info = await inspectDatabaseBytes(bytes)
      const ok = confirm(t("导入会覆盖当前浏览器内的全部数据（当前 {n} 条流水），替换为文件中的 {m} 条流水，确定继续？", {
        n: count, m: info.entries,
      }))
      if (!ok) return
      setRestoring(true)
      await replaceDatabase(bytes)
      alert(t("✅ {source} 导入成功（{n} 条流水），即将刷新页面…", { source, n: info.entries }))
      location.reload()
    } catch (e: any) {
      setSnapshotErrors([t("导入失败：{msg}", { msg: String(e?.message ?? e) })])
    } finally {
      setRestoring(false)
    }
  }

  const doClear = async () => {
    const ok = await confirm(
      `确定清空所有数据？\n\n当前有 ${count} 条流水，${batchCount} 个批次。\n此操作不可恢复，建议先备份。`,
    )
    if (!ok) return
    const ok2 = await confirm(t("真的要清空吗？二次确认。"))
    if (!ok2) return
    await clearAll()
    await refresh()
    setMsg(t("✅ 已清空所有流水和批次（种子保留）"))
    setTimeout(() => setMsg(null), 3000)
  }

  const doResetSeeds = async () => {
    if (!confirm(t("重建系统关键词和家庭名单？会清空自定义关键词，不影响一级分类和已有流水。"))) return
    const { getDB } = await import('@/core/storage')
    const { ensureSeeded } = await import('@/core/seed')
    const db = await getDB()
    db.run('DELETE FROM category_keywords')
    db.run('DELETE FROM family_accounts')
    db.run(`DELETE FROM app_meta WHERE key = 'seeded_at'`)
    await db.save()
    await ensureSeeded()
    setMsg(t("✅ 系统关键词和家庭名单已恢复（一级分类保留）"))
    setTimeout(() => setMsg(null), 3000)
  }

  const doReconcileRefunds = async () => {
    if (!confirm(t("对全部流水做退款对账？\\n\\n只处理「退款成功」且金额大于 0 的行：找到有效原支出则冲减并加备注；原单是「交易关闭」等无效订单则两边忽略；找不到的保留独立退款行（报表从支出净额扣减，绝不计收入）。可重复执行，不会二次扣减。"))) return
    const { reconcileRefunds } = await import('@/core/refunds')
    try {
      const r = await reconcileRefunds()
      setMsg(`✅ 退款对账完成：扫描 ${r.scanned} 笔 · 冲减 ${r.paired} 笔 ¥${r.totalDeducted.toFixed(2)} · 无效原单忽略 ${r.ignored} 笔 · 独立退款 ${r.unmatched} 笔 · 重试独立退款 ${r.retried} 笔 · 已处理跳过 ${r.alreadyApplied} 笔`)
      setTimeout(() => setMsg(null), 5000)
    } catch (e: any) {
      alert('❌ 退款对账失败：' + (e?.message ?? e))
    }
  }

  const doRebuildTaxonomy = async () => {
    if (
      !confirm(
        '按 seeds/keywords.json 重建分类？\n\n会清空当前所有一级、二级和关键词（包含你手动添加的），然后按 seeds 重新播种并重算历史流水。',
      )
    ) {
      return
    }
    const { rebuildFromSeeds } = await import('@/core/seed')
    try {
      const result = await rebuildFromSeeds()
      await refresh()
      setMsg(`✅ 已重建 ${result.categories} 个一级分类，重算 ${result.reclassified} 条流水`)
      setTimeout(() => setMsg(null), 4000)
    } catch (e: any) {
      alert('❌ 重建失败：' + (e?.message ?? e))
    }
  }

  return (
    <div className="px-[5%] py-6">
      <h1 className="text-2xl font-bold mb-6">{t("⚙️ 设置")}</h1>

      {msg && (
        <div className="mb-4 p-3 rounded-md border border-accent/40 bg-accent/10 text-sm">{msg}</div>
      )}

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
            <div className="text-muted text-xs">{t("种子最后播种")}</div>
            <div className="text-ink font-mono text-xs">{seededAt ? seededAt.replace('T', ' ').slice(0, 19) : '-'}</div>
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

      {/* 数据库快照 / 跨设备迁移 */}
      <div className="card mb-4">
        <div className="flex items-center gap-2 mb-3">
          <Database size={16} className="text-accent" />
          <div className="font-semibold">{t("数据库快照（跨设备迁移）")}</div>
        </div>
        <div className="text-xs text-muted mb-4">
          {t("数据存在本机浏览器里。电脑上导入多个账单后，导出一个快照文件；在手机浏览器打开本站，选择该文件导入即可直接查看全部流水、分类和归属人，不用重新导入每个账单。旧版备份 JSON 也兼容。")}
        </div>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-2 text-xs mb-4">
          <div className="bg-bg3 rounded px-2 py-1.5">{t("流水")} <strong className="text-ink">{dbInfo?.entries ?? count}</strong></div>
          <div className="bg-bg3 rounded px-2 py-1.5">{t("批次")} <strong className="text-ink">{dbInfo?.batches ?? batchCount}</strong></div>
          <div className="bg-bg3 rounded px-2 py-1.5">{t("关键词")} <strong className="text-ink">{dbInfo?.keywords ?? '-'}</strong></div>
          <div className="bg-bg3 rounded px-2 py-1.5">{t("数据库大小")} <strong className="text-ink">{dbInfo ? `${(dbInfo.size / 1024).toFixed(0)} KB` : '-'}</strong></div>
        </div>
        <div className="flex gap-2 flex-wrap">
          <button className="btn" onClick={doExportSqlite}>
            <Download size={14} /> {t("下载 SQLite 数据库")}
          </button>
          <button className="btn-primary btn" onClick={doExportSnapshot}>
            <Download size={14} /> {t("下载快照 JSON（推荐）")}
          </button>
          <label className={`btn cursor-pointer ${restoring ? 'opacity-60' : ''}`}>
            <Upload size={14} /> {restoring ? t("导入中...") : t("导入数据库 / 快照")}
            <input
              type="file"
              accept=".sqlite,.sqlite3,.db,.json,application/json,application/octet-stream"
              className="hidden"
              disabled={restoring}
              onChange={e => {
                const file = e.target.files?.[0]
                e.target.value = ''
                if (file) void doRestoreDatabase(file)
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

      {/* 退款对账 */}
      <div className="card mb-4">
        <div className="font-semibold mb-3">{t("退款对账")}</div>
        <div className="text-xs text-muted mb-4">
          支付宝/微信把退款记成独立的「不计收支 + 退款成功」行。点此把这些退款与原支出配对：
          能配对的直接冲减那笔支出金额并备注，配对不到的保留为独立退款行，报表按净支出 = 支出 − 退款 计算。
          退款绝不计入收入。导入新账单时会自动执行；历史数据可手动执行一次。
        </div>
        <button className="btn-primary btn" onClick={doReconcileRefunds}>
          <RefreshCw size={14} /> {t("重新对账全部流水的退款")}
        </button>
      </div>

      {/* 种子管理 */}
      <div className="card mb-4">
        <div className="font-semibold mb-3">{t("种子数据")}</div>
        <div className="text-xs text-muted mb-4">
          分类和关键词从 monorepo 根 seeds/keywords.json 播种（一级 = JSON 的键，二级 = 键下的对象，默认都在「未分类」）。
          改了 seeds 文件后，点下面「从 seeds 重建分类」才会生效。
        </div>
        <div className="flex gap-2 flex-wrap">
          <button className="btn-danger btn" onClick={doRebuildTaxonomy}>
            <RotateCcw size={14} /> {t("从 seeds 重建分类")}
          </button>
          <button className="btn" onClick={doResetSeeds}>
            <RefreshCw size={14} /> {t("重新播种（清空自定义关键词 + 恢复系统关键词）")}
          </button>
        </div>
      </div>

      {/* 危险操作 */}
      <div className="card border-accent2/30">
        <div className="font-semibold mb-3 text-accent2">{t("危险操作")}</div>
        <div className="text-xs text-muted mb-4">
          {t("清空流水和批次，但保留种子（重新分类仍可用）。")}
        </div>
        <div className="flex gap-2 flex-wrap">
          <button className="btn-danger btn" onClick={doClear}>
            <Trash2 size={14} /> {t("清空所有流水和批次")}
          </button>
          <button className="btn-danger btn" onClick={() => {
            if (!confirm(t("⚠️ 删除浏览器内所有数据（含备份记录）？"))) return
            const ok2 = confirm(t("⚠️ 彻底删除 IndexedDB 存储？页面将无任何数据。"))
            if (!ok2) return
            indexedDB.deleteDatabase('flow-analyzer')
            location.reload()
          }}>
            <RotateCcw size={14} /> {t("删除浏览器内全部数据（含 IndexedDB）")}
          </button>
        </div>
      </div>
    </div>
  )
}
