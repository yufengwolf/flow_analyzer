import { useEffect, useState } from 'react'
import { Download, Upload, Trash2, RefreshCw, Info, RotateCcw } from 'lucide-react'
import { getDB } from '@/core/storage'
import { clearAll, countEntries, listBatches } from '@/core/ledger'

function uint8ToB64(u: Uint8Array): string {
  let s = ''
  for (let i = 0; i < u.length; i++) s += String.fromCharCode(u[i])
  return btoa(s)
}
function b64ToUint8(s: string): Uint8Array {
  const bin = atob(s)
  const out = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i)
  return out
}

export default function SettingsPage() {
  const [count, setCount] = useState(0)
  const [batchCount, setBatchCount] = useState(0)
  const [seededAt, setSeededAt] = useState('')
  const [msg, setMsg] = useState<string | null>(null)

  const refresh = async () => {
    setCount(await countEntries())
    const bs = await listBatches()
    setBatchCount(bs.length)
    try {
      const db = await getDB()
      const meta = db.exec("SELECT value FROM app_meta WHERE key='seeded_at'")
      setSeededAt((meta[0] as any)?.value ?? '')
    } catch {}
  }
  useEffect(() => { refresh() }, [])

  const doBackup = async () => {
    const db = await getDB()
    const data = db.db.export()
    const b64 = uint8ToB64(data)
    const payload = {
      app: 'flow-analyzer',
      version: 1,
      exported_at: new Date().toISOString(),
      data_b64: b64,
    }
    const blob = new Blob([JSON.stringify(payload)], { type: 'application/json' })
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url
    a.download = `flow-analyzer-backup-${new Date().toISOString().slice(0, 10)}.json`
    a.click()
    URL.revokeObjectURL(url)
    setMsg('✅ 备份文件已下载')
    setTimeout(() => setMsg(null), 3000)
  }

  const doRestore = async (file: File) => {
    try {
      const text = await file.text()
      const json = JSON.parse(text)
      if (!json.data_b64) throw new Error('文件格式不对')
      const bytes = b64ToUint8(json.data_b64)
      const db = await getDB()
      db.db.close()
      // 替换成新的
      const SQL = db.db
      // sql.js 没有 openFromArrayBuffer —— 要重新 initSqlJs
      // 简单方式：直接 loadFromIndexedDB 覆盖
      // 这里用另一种：把 bytes 存进 IndexedDB 然后 reload
      const { openDB } = await import('idb')
      const idb = await openDB('flow-analyzer', 1, {
        upgrade(db) { if (!db.objectStoreNames.contains('sqlite-file')) db.createObjectStore('sqlite-file') },
      })
      await idb.put('sqlite-file', bytes, 'main')
      // 强制刷新页面
      alert('✅ 恢复成功！即将刷新页面…')
      location.reload()
    } catch (e: any) {
      alert('❌ 恢复失败：' + (e?.message ?? e))
    }
  }

  const doClear = async () => {
    const ok = await confirm(
      `确定清空所有数据？\n\n当前有 ${count} 条流水，${batchCount} 个批次。\n此操作不可恢复，建议先备份。`,
    )
    if (!ok) return
    const ok2 = await confirm('真的要清空吗？二次确认。')
    if (!ok2) return
    await clearAll()
    await refresh()
    setMsg('✅ 已清空所有流水和批次（种子保留）')
    setTimeout(() => setMsg(null), 3000)
  }

  const doResetSeeds = async () => {
    if (!confirm('重建系统关键词和家庭名单？会清空自定义关键词，不影响一级分类和已有流水。')) return
    const { getDB } = await import('@/core/storage')
    const { ensureSeeded } = await import('@/core/seed')
    const db = await getDB()
    db.run('DELETE FROM category_keywords')
    db.run('DELETE FROM family_accounts')
    db.run(`DELETE FROM app_meta WHERE key = 'seeded_at'`)
    await db.save()
    await ensureSeeded()
    setMsg('✅ 系统关键词和家庭名单已恢复（一级分类保留）')
    setTimeout(() => setMsg(null), 3000)
  }

  const doReconcileRefunds = async () => {
    if (!confirm('对全部流水做退款对账？\n\n只处理「退款成功」且金额大于 0 的行：找到有效原支出则冲减并加备注；原单是「交易关闭」等无效订单则两边忽略；找不到的保留独立退款行（报表从支出净额扣减，绝不计收入）。可重复执行，不会二次扣减。')) return
    const { reconcileRefunds } = await import('@/core/refunds')
    try {
      const r = await reconcileRefunds()
      setMsg(`✅ 退款对账完成：扫描 ${r.scanned} 笔 · 冲减 ${r.paired} 笔 ¥${r.totalDeducted.toFixed(2)} · 无效原单忽略 ${r.ignored} 笔 · 独立退款 ${r.unmatched} 笔 · 已处理跳过 ${r.alreadyApplied} 笔`)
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
    <div className="p-6 max-w-3xl">
      <h1 className="text-2xl font-bold mb-6">⚙️ 设置</h1>

      {msg && (
        <div className="mb-4 p-3 rounded-md border border-accent/40 bg-accent/10 text-sm">{msg}</div>
      )}

      {/* 应用信息 */}
      <div className="card mb-4">
        <div className="flex items-center gap-2 mb-3">
          <Info size={16} className="text-accent" />
          <div className="font-semibold">应用信息</div>
        </div>
        <div className="grid grid-cols-2 gap-3 text-sm">
          <div>
            <div className="text-muted text-xs">版本</div>
            <div className="text-ink">v0.1 (静态版)</div>
          </div>
          <div>
            <div className="text-muted text-xs">种子最后播种</div>
            <div className="text-ink font-mono text-xs">{seededAt ? seededAt.replace('T', ' ').slice(0, 19) : '-'}</div>
          </div>
          <div>
            <div className="text-muted text-xs">流水记录</div>
            <div className="text-ink font-semibold text-lg">{count}</div>
          </div>
          <div>
            <div className="text-muted text-xs">导入批次</div>
            <div className="text-ink font-semibold text-lg">{batchCount}</div>
          </div>
        </div>
      </div>

      {/* 数据备份 */}
      <div className="card mb-4">
        <div className="font-semibold mb-3">数据备份 / 恢复</div>
        <div className="text-xs text-muted mb-4">
          数据存储在浏览器 IndexedDB 中。换浏览器 / 清缓存 / 换设备前请先备份到 JSON 文件。
          备份文件包含全部流水、批次、关键词修改、归属人 —— 恢复时会整体替换。
        </div>
        <div className="flex gap-2 flex-wrap">
          <button className="btn-primary btn" onClick={doBackup}>
            <Download size={14} /> 下载备份
          </button>
          <label className="btn cursor-pointer">
            <Upload size={14} /> 从 JSON 恢复
            <input
              type="file"
              accept=".json"
              className="hidden"
              onChange={e => e.target.files?.[0] && doRestore(e.target.files[0])}
            />
          </label>
        </div>
      </div>

      {/* 退款对账 */}
      <div className="card mb-4">
        <div className="font-semibold mb-3">退款对账</div>
        <div className="text-xs text-muted mb-4">
          支付宝/微信把退款记成独立的「不计收支 + 退款成功」行。点此把这些退款与原支出配对：
          能配对的直接冲减那笔支出金额并备注，配对不到的保留为独立退款行，报表按净支出 = 支出 − 退款 计算。
          退款绝不计入收入。导入新账单时会自动执行；历史数据可手动执行一次。
        </div>
        <button className="btn-primary btn" onClick={doReconcileRefunds}>
          <RefreshCw size={14} /> 重新对账全部流水的退款
        </button>
      </div>

      {/* 种子管理 */}
      <div className="card mb-4">
        <div className="font-semibold mb-3">种子数据</div>
        <div className="text-xs text-muted mb-4">
          分类和关键词从 monorepo 根 seeds/keywords.json 播种（一级 = JSON 的键，二级 = 键下的对象，默认都在「未分类」）。
          改了 seeds 文件后，点下面「从 seeds 重建分类」才会生效。
        </div>
        <div className="flex gap-2 flex-wrap">
          <button className="btn-danger btn" onClick={doRebuildTaxonomy}>
            <RotateCcw size={14} /> 从 seeds 重建分类
          </button>
          <button className="btn" onClick={doResetSeeds}>
            <RefreshCw size={14} /> 重新播种（清空自定义关键词 + 恢复系统关键词）
          </button>
        </div>
      </div>

      {/* 危险操作 */}
      <div className="card border-accent2/30">
        <div className="font-semibold mb-3 text-accent2">危险操作</div>
        <div className="text-xs text-muted mb-4">
          清空流水和批次，但保留种子（重新分类仍可用）。
        </div>
        <div className="flex gap-2 flex-wrap">
          <button className="btn-danger btn" onClick={doClear}>
            <Trash2 size={14} /> 清空所有流水和批次
          </button>
          <button className="btn-danger btn" onClick={() => {
            if (!confirm('⚠️ 删除浏览器内所有数据（含备份记录）？')) return
            const ok2 = confirm('⚠️ 彻底删除 IndexedDB 存储？页面将无任何数据。')
            if (!ok2) return
            indexedDB.deleteDatabase('flow-analyzer')
            location.reload()
          }}>
            <RotateCcw size={14} /> 删除浏览器内全部数据（含 IndexedDB）
          </button>
        </div>
      </div>
    </div>
  )
}
