import { useEffect, useState } from 'react'
import { ChevronDown, ChevronRight, Trash2, FileText, User, Plus, Minus } from 'lucide-react'
import { listBatches, listEntriesByBatch, deleteBatch } from '@/core/ledger'
import type { ImportBatch, LedgerEntry } from '@/core/types'
import { formatAmount, formatDateTime, formatDirection, directionColor } from '@/utils/format'
import { useI18n } from '@/i18n'

export default function SeedPage() {
  const { t } = useI18n()
  const [batches, setBatches] = useState<ImportBatch[]>([])
  const [expanded, setExpanded] = useState<Record<number, LedgerEntry[]>>({})

  const load = async () => {
    setBatches(await listBatches())
  }
  useEffect(() => { load() }, [])

  const toggle = async (id: number) => {
    if (expanded[id]) {
      setExpanded({ ...expanded, [id]: null as any })
      const { [id]: _, ...rest } = expanded
      setExpanded(rest)
      return
    }
    setExpanded({ ...expanded, [id]: await listEntriesByBatch(id) })
  }

  const doDelete = async (b: ImportBatch) => {
    const ok = await confirm(
      `确定删除批次「${b.filename}」？\n` +
      `  · 归属人：${b.owner || '(未)'}\n` +
      `  · 已入库 ${b.inserted} 条\n` +
      `  · 将级联删除这 ${b.inserted} 条流水记录\n` +
      `此操作不可恢复。`,
    )
    if (!ok) return
    const n = await deleteBatch(b.id)
    alert(`已删除批次及其 ${n} 条流水`)
    await load()
    const { [b.id]: _, ...rest } = expanded
    setExpanded(rest)
  }

  const totalRows = batches.reduce((a, b) => a + (b.inserted || 0), 0)
  const totalSkipped = batches.reduce((a, b) => a + (b.skipped || 0), 0)

  return (
    <div className="px-[5%] py-6">
      <h1 className="text-2xl font-bold mb-1">{t("🧩 导入批次")}</h1>
      <p className="text-muted mb-4">{t("每一次文件导入都生成一个批次，可以单独删除某一份账单及其关联的全部流水")}</p>

      {/* 统计 */}
      <div className="grid grid-cols-3 gap-4 mb-6">
        <div className="card">
          <div className="text-muted text-xs mb-1">{t("批次总数")}</div>
          <div className="text-2xl font-bold text-ink">{batches.length}</div>
        </div>
        <div className="card">
          <div className="text-muted text-xs mb-1">{t("累计入库")}</div>
          <div className="text-2xl font-bold text-accent">{totalRows}</div>
        </div>
        <div className="card">
          <div className="text-muted text-xs mb-1">{t("累计重复")}</div>
          <div className="text-2xl font-bold text-muted">{totalSkipped}</div>
        </div>
      </div>

      {batches.length === 0 ? (
        <div className="card empty">
          <FileText size={32} className="mx-auto mb-3 opacity-50" />
          <div>{t("还没有导入过任何文件")}</div>
        </div>
      ) : (
        <div className="space-y-3">
          {batches.map(b => {
            const rows = expanded[b.id]
            return (
              <div key={b.id} className="border border-rule rounded-md overflow-hidden">
                <div className="flex items-center gap-3 p-3 hover:bg-bg3/50 cursor-pointer" onClick={() => toggle(b.id)}>
                  {rows ? <ChevronDown size={16} /> : <ChevronRight size={16} />}
                  <FileText size={18} className="text-muted" />
                  <div className="flex-1 min-w-0">
                    <div className="flex items-center gap-2">
                      <span className="font-medium truncate">{b.filename}</span>
                      {b.owner && <span className="badge bg-blue/20 text-blue flex items-center gap-1"><User size={10} />{b.owner}</span>}
                      <span className="badge bg-bg3 text-muted">{b.source}</span>
                    </div>
                    <div className="text-xs text-muted mt-1 flex items-center gap-3">
                      <span>{formatDateTime(b.created_at)}</span>
                      <span className="text-accent">入库 {b.inserted}</span>
                      <span className="text-muted">重复 {b.skipped}</span>
                      {b.row_count !== (b.inserted + b.skipped) && <span>原始 {b.row_count}</span>}
                    </div>
                  </div>
                  <button
                    className="btn-danger btn text-xs px-3 py-1 flex items-center gap-1"
                    onClick={e => { e.stopPropagation(); doDelete(b) }}
                  >
                    <Trash2 size={12} /> {t("删除批次")}
                  </button>
                </div>
                {rows && rows.length > 0 && (
                  <div className="bg-bg3/20 border-t border-rule max-h-[400px] overflow-auto">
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
                        {rows.map(r => (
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
                  </div>
                )}
                {rows && rows.length === 0 && (
                  <div className="bg-bg3/20 border-t border-rule text-muted text-xs py-3 px-4">{t("（这批流水全部被重复跳过了）")}</div>
                )}
              </div>
            )
          })}
        </div>
      )}
    </div>
  )
}
