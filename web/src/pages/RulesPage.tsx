import { useEffect, useMemo, useState } from 'react'
import { Plus, Minus, Home, RefreshCw, Pencil, Trash2, Download, Upload, SlidersHorizontal } from 'lucide-react'
import {
  listKeywords, addKeyword, deleteKeyword,
  listFamilyAccounts, addFamilyAccount, deleteFamilyAccount,
  type CategoryKeywordRow,
} from '@/core/ledger'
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
import { formatDateTime, formatDirection, directionColor } from '@/utils/format'
import { useI18n } from '@/i18n'
import { exportRuleConfig, importRuleConfig } from '@/core/ruleConfig'

export default function RulesPage() {
  const { t } = useI18n()
  const [cats, setCats] = useState<CategoryRow[]>([])
  const [subs, setSubs] = useState<SubcategoryRow[]>([])
  const [keywords, setKeywords] = useState<CategoryKeywordRow[]>([])
  const [families, setFamilies] = useState<{ id: number; name: string }[]>([])
  const [selectedPrimary, setSelectedPrimary] = useState<string | null>(null)
  const [selectedSecondary, setSelectedSecondary] = useState<string>(RESERVED_SECONDARY)
  const [newKeyword, setNewKeyword] = useState('')
  const [newKeywordWeak, setNewKeywordWeak] = useState(false)
  const [newFamily, setNewFamily] = useState('')
  const [applying, setApplying] = useState(false)
  const [result, setResult] = useState<ReclassifyResult | null>(null)
  const [onlyIgnored, setOnlyIgnored] = useState(false)
  const [configMsg, setConfigMsg] = useState<string | null>(null)
  const [configErrors, setConfigErrors] = useState<string[]>([])
  const [importingConfig, setImportingConfig] = useState(false)

  const refresh = async () => {
    const [c, k, f] = await Promise.all([listCategories(), listKeywords(), listFamilyAccounts()])
    setCats(c)
    setKeywords(k)
    setFamilies(f)
    setSelectedPrimary(prev => (prev && c.some(x => x.name === prev) ? prev : (c[0]?.name ?? null)))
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

  // ===== 家庭名单 =====
  const doAddFamily = async () => {
    if (!newFamily.trim()) return
    await addFamilyAccount(newFamily.trim())
    setNewFamily('')
    await refresh()
  }

  const doDeleteFamily = async (id: number) => {
    await deleteFamilyAccount(id)
    setFamilies(prev => prev.filter(f => f.id !== id)) // 立即更新界面，不等 refresh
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
      ? result.changes.filter(c => c.old_direction !== 'ignore' && c.new_direction === 'ignore')
      : result.changes
  }, [result, onlyIgnored])

  // ===== 配置导入 / 导出 =====
  const doExportConfig = async () => {
    setConfigErrors([])
    try {
      const payload = await exportRuleConfig()
      const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' })
      const url = URL.createObjectURL(blob)
      const a = document.createElement('a')
      a.href = url
      a.download = `flow-analyzer-rules-${new Date().toISOString().slice(0, 10)}.json`
      a.click()
      URL.revokeObjectURL(url)
      setConfigMsg(t("✅ 配置已导出"))
      setTimeout(() => setConfigMsg(null), 4000)
    } catch (e: any) {
      setConfigErrors([t("导出失败：{msg}", { msg: String(e?.message ?? e) })])
    }
  }

  const doImportConfig = async (file: File) => {
    setConfigMsg(null)
    setConfigErrors([])
    let payload: unknown
    try {
      payload = JSON.parse(await file.text())
    } catch (e: any) {
      setConfigErrors([t("JSON 解析失败：{msg}", { msg: String(e?.message ?? e) })])
      return
    }
    if (!confirm(t("导入会替换当前全部分类、关键词和家庭名单，并按新规则重算历史流水，确定继续？"))) return
    setImportingConfig(true)
    try {
      const { errors, result: imported } = await importRuleConfig(payload)
      if (errors.length || !imported) {
        setConfigErrors(errors.length ? errors : [t("导入失败：未知错误")])
        return
      }
      setResult(null)
      await refresh()
      setConfigMsg(t("✅ 已导入 {c} 个一级 / {s} 个二级 / {k} 个关键词 / {f} 个家庭成员，重算 {r} 条流水", {
        c: imported.categories, s: imported.subcategories, k: imported.keywords,
        f: imported.familyAccounts, r: imported.reclassified,
      }))
      setTimeout(() => setConfigMsg(null), 6000)
    } catch (e: any) {
      setConfigErrors([t("导入处理失败：{msg}", { msg: String(e?.message ?? e) })])
    } finally {
      setImportingConfig(false)
    }
  }

  return (
    <div className="px-[5%] py-6">
      <div className="flex items-start justify-between gap-4 mb-6">
        <div>
          <h1 className="text-2xl font-bold mb-1">{t("🔧 分类规则")}</h1>
          <p className="text-muted">
            {t("一级分类可自定义增删改；二级分类由你按需添加，未建二级的关键词归入该一级的「未分类」。")}
          </p>
        </div>
        <button
          className="btn-primary btn flex items-center gap-2 shrink-0"
          onClick={doReclassify}
          disabled={applying}
          title={t("按当前关键词和家庭名单重新分类全部历史流水")}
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
              <div className="max-h-[360px] overflow-auto border border-rule rounded-md">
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

      {/* 配置导入 / 导出 */}
      <div className="card mb-4">
        <div className="flex items-start justify-between gap-4 flex-wrap">
          <div>
            <div className="font-semibold flex items-center gap-2">
              <SlidersHorizontal size={16} className="text-accent" />
              {t("规则配置导入 / 导出")}
            </div>
            <div className="text-xs text-muted mt-1">
              {t("导出当前一级 / 二级分类、全部关键词和家庭名单为 JSON；导入会先校验格式，通过后整体替换并自动重算历史流水。")}
            </div>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button className="btn" onClick={doExportConfig}>
              <Download size={14} /> {t("导出全量配置")}
            </button>
            <label className={`btn-primary btn cursor-pointer ${importingConfig ? 'opacity-60' : ''}`}>
              <Upload size={14} /> {importingConfig ? t("导入中...") : t("导入配置")}
              <input
                type="file"
                accept=".json,application/json"
                className="hidden"
                disabled={importingConfig}
                onChange={e => {
                  const file = e.target.files?.[0]
                  e.target.value = ''
                  if (file) void doImportConfig(file)
                }}
              />
            </label>
          </div>
        </div>
        {configMsg && (
          <div className="mt-3 p-2.5 rounded-md border border-accent/40 bg-accent/10 text-sm">{configMsg}</div>
        )}
        {configErrors.length > 0 && (
          <div className="mt-3 p-3 rounded-md border border-accent2/50 bg-accent2/10 text-xs">
            <div className="font-semibold text-accent2 mb-1">{t("导入失败，请修正后重试：")}</div>
            <ul className="list-disc pl-5 space-y-0.5">
              {configErrors.map((err, i) => <li key={i}>{err}</li>)}
            </ul>
          </div>
        )}
      </div>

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
          <div className="flex items-start justify-between gap-4 mb-4">
            <div>
              <div className="font-semibold">{selectedPath}</div>
              <div className="text-xs text-muted mt-0.5">
                共 {selectedKeywords.length} 个关键词（系统 {systemCount} · 自定义 {userCount}
                {weakCount > 0 && ` · 兜底 ${weakCount}`}）
              </div>
              <div className="text-xs text-muted mt-1">
                {t("「仅作兜底」的词只有具体关键词都没命中时才生效，适合放「转账」这类宽泛词。")}
              </div>
            </div>
            <div className="flex items-center gap-2 shrink-0">
              <input
                type="text"
                value={newKeyword}
                onChange={e => setNewKeyword(e.target.value)}
                onKeyDown={e => e.key === 'Enter' && doAddKeyword()}
                placeholder={t("添加关键词")}
                className="w-[160px]"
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

      {/* 家庭名单 */}
      <div className="card">
        <div className="flex items-center gap-2 mb-3">
          <Home size={16} className="text-accent" />
          <div className="font-semibold">{t("家庭名单（匹配即忽略）")}</div>
        </div>
        <div className="text-xs text-muted mb-4">
          {t("对方账户命中这里的名字时，该笔账单会被自动标记为「忽略」（direction=ignore）。例如账户 A 转账给账户 B，两条都要忽略。需填写对方账户全名（含别名后缀）。")}
        </div>
        <div className="flex flex-wrap gap-2 mb-4">
          {families.map(f => (
            <div key={f.id} className="inline-flex items-center gap-1.5 px-3 py-1 rounded-md text-xs bg-bg3 border border-rule">
              <span>{f.name}</span>
              <button className="text-muted hover:text-accent2" onClick={() => doDeleteFamily(f.id)} title={t("删除")}>
                <Minus size={10} />
              </button>
            </div>
          ))}
          {families.length === 0 && <span className="text-xs text-muted">{t("（暂无家庭名单）")}</span>}
        </div>
        <div className="flex items-center gap-2">
          <input
            type="text"
            value={newFamily}
            onChange={e => setNewFamily(e.target.value)}
            onKeyDown={e => e.key === 'Enter' && doAddFamily()}
            placeholder={t("添加新成员（对方账户全名）")}
            className="w-[200px]"
          />
          <button className="btn-primary btn" onClick={doAddFamily} disabled={!newFamily.trim()}>
            <Plus size={14} /> {t("添加")}
          </button>
        </div>
      </div>
    </div>
  )
}
