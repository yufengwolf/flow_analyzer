import { useEffect, useMemo, useState } from 'react'
import { Plus, Minus, Home } from 'lucide-react'
import { listKeywords, addKeyword, deleteKeyword, listFamilyAccounts, addFamilyAccount, deleteFamilyAccount, type CategoryKeywordRow } from '@/core/ledger'
import { loadSeeds } from '@/core/taxonomy'

export default function RulesPage() {
  const [keywords, setKeywords] = useState<CategoryKeywordRow[]>([])
  const [families, setFamilies] = useState<{ id: number; name: string }[]>([])
  const [primaries, setPrimaries] = useState<string[]>([])
  const [secondariesByPrimary, setSecondariesByPrimary] = useState<Record<string, string[]>>({})
  const [selectedPrimary, setSelectedPrimary] = useState<string | null>(null)
  const [selectedSecondary, setSelectedSecondary] = useState<string | null>(null)
  const [newKeyword, setNewKeyword] = useState('')
  const [newFamily, setNewFamily] = useState('')

  const refresh = async () => {
    setKeywords(await listKeywords())
    setFamilies(await listFamilyAccounts())
  }
  useEffect(() => {
    refresh()
    ;(async () => {
      const seeds = await loadSeeds()
      setPrimaries(seeds.categories)
      const byP: Record<string, string[]> = {}
      for (const [p, subs] of Object.entries(seeds.subcategories)) {
        if (Array.isArray(subs)) {
          byP[p] = [] // 其他平路径
        } else {
          byP[p] = Object.keys(subs)
        }
      }
      setSecondariesByPrimary(byP)
    })()
  }, [])

  useEffect(() => {
    // 选中首个一级
    if (!selectedPrimary && primaries.length) {
      setSelectedPrimary(primaries[0])
    }
  }, [primaries, selectedPrimary])

  useEffect(() => {
    if (selectedPrimary) {
      const subs = secondariesByPrimary[selectedPrimary] || []
      if (subs.length && !subs.includes(selectedSecondary!)) {
        setSelectedSecondary(subs[0])
      } else if (!subs.length && selectedSecondary !== '') {
        setSelectedSecondary('')
      }
    }
  }, [selectedPrimary, secondariesByPrimary])

  const selectedPath = selectedPrimary && selectedSecondary ? `${selectedPrimary}/${selectedSecondary}` : selectedPrimary || ''
  const selectedKeywords = useMemo(
    () => keywords.filter(k => k.category === selectedPath),
    [keywords, selectedPath],
  )
  const systemCount = selectedKeywords.filter(k => k.origin === 'system').length
  const userCount = selectedKeywords.filter(k => k.origin === 'user').length

  const doAddKeyword = async () => {
    if (!newKeyword.trim() || !selectedPath) return
    if (selectedKeywords.some(k => k.word === newKeyword.trim())) {
      alert('该关键词已存在')
      return
    }
    await addKeyword(selectedPath, newKeyword.trim())
    setNewKeyword('')
    await refresh()
  }

  const doDeleteKeyword = async (id: number, origin: string) => {
    if (origin === 'system' && !confirm('确定删除系统关键词？恢复种子时会重新播种回来。')) return
    await deleteKeyword(id)
    await refresh()
  }

  const doAddFamily = async () => {
    if (!newFamily.trim()) return
    await addFamilyAccount(newFamily.trim())
    setNewFamily('')
    await refresh()
  }

  return (
    <div className="p-6 max-w-5xl">
      <h1 className="text-2xl font-bold mb-1">🔧 分类规则</h1>
      <p className="text-muted mb-6">固定分类体系：7 个一级，共 31 个二级。只能往二级里加关键词，不能改分类结构。</p>

      {/* 一级分类按钮行 */}
      <div className="card mb-4">
        <div className="text-xs text-muted mb-3">一级分类</div>
        <div className="flex flex-wrap gap-2">
          {primaries.map(p => (
            <button
              key={p}
              type="button"
              onClick={() => { setSelectedPrimary(p); setSelectedSecondary(null) }}
              className={`px-4 py-1.5 rounded-md text-sm border transition-colors ${
                selectedPrimary === p
                  ? 'bg-accent text-[#0f1218] border-accent font-semibold'
                  : 'bg-bg3 border-rule hover:border-accent text-ink'
              }`}
            >{p}</button>
          ))}
        </div>
      </div>

      {/* 二级分类按钮行 */}
      {selectedPrimary && secondariesByPrimary[selectedPrimary]?.length > 0 && (
        <div className="card mb-4">
          <div className="text-xs text-muted mb-3">「{selectedPrimary}」的二级分类</div>
          <div className="flex flex-wrap gap-2">
            {secondariesByPrimary[selectedPrimary].map(s => (
              <button
                key={s}
                type="button"
                onClick={() => setSelectedSecondary(s)}
                className={`px-3 py-1 rounded-md text-xs border transition-colors ${
                  selectedSecondary === s
                    ? 'bg-blue text-[#0f1218] border-blue font-semibold'
                    : 'bg-bg3 border-rule hover:border-blue/60 text-ink'
                }`}
              >{s}</button>
            ))}
          </div>
        </div>
      )}

      {/* 关键词列表 + 添加 */}
      {selectedPath && (
        <div className="card mb-6">
          <div className="flex items-center justify-between mb-4">
            <div>
              <div className="font-semibold">
                {selectedPath.includes('/') ? `${selectedPath}` : selectedPath}
              </div>
              <div className="text-xs text-muted mt-0.5">
                共 {selectedKeywords.length} 个关键词（系统 {systemCount} · 自定义 {userCount}）
              </div>
            </div>
            <div className="flex items-center gap-2">
              <input
                type="text"
                value={newKeyword}
                onChange={e => setNewKeyword(e.target.value)}
                onKeyDown={e => e.key === 'Enter' && doAddKeyword()}
                placeholder="添加关键词"
                className="w-[160px]"
              />
              <button className="btn-primary btn" onClick={doAddKeyword} disabled={!newKeyword.trim()}>
                <Plus size={14} /> 添加
              </button>
            </div>
          </div>

          <div className="flex flex-wrap gap-2">
            {selectedKeywords.length === 0 ? (
              <div className="text-sm text-muted py-2">（暂无关键词）</div>
            ) : selectedKeywords.map(k => (
              <div
                key={k.id}
                className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md text-xs border ${
                  k.origin === 'system'
                    ? 'bg-bg3 border-rule text-muted'
                    : 'bg-bg3 border-blue/40 text-blue'
                }`}
              >
                <span>{k.word}</span>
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
          <div className="font-semibold">家庭名单（匹配即忽略）</div>
        </div>
        <div className="text-xs text-muted mb-4">
          对方账户命中这里的名字时，该笔账单会被自动标记为「忽略」（direction=ignore）。
          例如「爸爸微信」转账给「妈妈」，两条都要忽略。
        </div>
        <div className="flex flex-wrap gap-2 mb-4">
          {families.map(f => (
            <div key={f.id} className="inline-flex items-center gap-1.5 px-3 py-1 rounded-md text-xs bg-bg3 border border-rule">
              <span>{f.name}</span>
              <button className="text-muted hover:text-accent2" onClick={() => deleteFamilyAccount(f.id)}>
                <Minus size={10} />
              </button>
            </div>
          ))}
          {families.length === 0 && <span className="text-xs text-muted">（暂无家庭名单）</span>}
        </div>
        <div className="flex items-center gap-2">
          <input
            type="text"
            value={newFamily}
            onChange={e => setNewFamily(e.target.value)}
            onKeyDown={e => e.key === 'Enter' && doAddFamily()}
            placeholder="添加新成员，如 爸爸 / 妈妈"
            className="w-[200px]"
          />
          <button className="btn-primary btn" onClick={doAddFamily} disabled={!newFamily.trim()}>
            <Plus size={14} /> 添加
          </button>
        </div>
      </div>
    </div>
  )
}
