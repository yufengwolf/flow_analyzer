import { useRef, useState, useCallback } from 'react'
import { useNavigate } from 'react-router-dom'
import { Upload, FolderOpen, User, Search, Check, AlertCircle, Info, FileText, X } from 'lucide-react'
import { useApp } from '@/store/app'
import { getDB } from '@/core/storage'
import { logChange } from '@/core/audit'
import { detectAndParse, isBillFile } from '@/core/parsers/detect'
import { isZeroAmount } from '@/core/parsers/shared/rules'
import { sourceLabel } from '@/core/parsers/registry'
import { removeZeroAmountEntries } from '@/core/ledger'
import { classifyRows } from '@/core/classify'
import { reconcileRefunds } from '@/core/refunds'
import { settlementMetaOf } from '@/core/settlement'
import { ASSET_TRANSFER_ROLE } from '@/core/parsers/shared/settlement'
import { reconcileCrossDedupe } from '@/core/crossDedupe'
import { reconcileInternalTransfers } from '@/core/internalTransfer'
import { reconcileReview } from '@/core/review'
import { reconcileFundingCandidates } from '@/core/fundingCandidate'
import type { ParsedRow, BalanceCheck, TotalsCheck } from '@/core/parsers/detect'
import { formatAmount, formatDateTime, formatDirection, directionColor } from '@/utils/format'
import { useI18n } from '@/i18n'

interface PreviewRow {
  row: ParsedRow
  index: number
  duplicate: boolean
}

interface FileState {
  file: File
  label: string
  path: string          // 文件夹导入时的相对路径（含子目录）
  status: 'pending' | 'parsing' | 'ready' | 'error'
  source: string
  sourceLabel: string
  message?: string
  rows: ParsedRow[]
  balanceCheck?: BalanceCheck  // 银行账单余额链校验结果
  totalsCheck?: TotalsCheck    // 银行页尾合并收支校验结果
  skippedByFilter?: boolean  // 文件夹里被过滤掉的非账单文件，仅提示不解析
  zeroFiltered?: number      // 解析后过滤掉的 0 元记录
}

export default function ImportPage() {
  const { t } = useI18n()
  const navigate = useNavigate()
  const fileInputRef = useRef<HTMLInputElement>(null)
  const dirInputRef = useRef<HTMLInputElement>(null)
  const [files, setFiles] = useState<FileState[]>([])
  const [owner, setOwner] = useState('')
  const [ownerPromptOpen, setOwnerPromptOpen] = useState(false)
  const [ownerDraft, setOwnerDraft] = useState('')
  const [activeFileIdx, setActiveFileIdx] = useState(0)
  const [preview, setPreview] = useState<PreviewRow[]>([])
  const [importing, setImporting] = useState(false)
  const [lastResult, setLastResult] = useState<string | null>(null)
  const [importResultOpen, setImportResultOpen] = useState(false)
  const { owners, setOwners, setOwnerFilter } = useApp()

  const handleFiles = async (fileList: FileList | null, fromFolder = false) => {
    if (!fileList) return
    const all = Array.from(fileList)
    if (!all.length) return

    // 文件夹导入：过滤掉非账单文件（~$ 临时锁文件、加密说明 txt、图片等）
    const billFiles = fromFolder ? all.filter(f => isBillFile(f.name)) : all
    const skippedCount = all.length - billFiles.length
    let filtered: FileState[] = billFiles.map(f => ({
      file: f,
      label: f.name,
      path: fromFolder ? ((f as any).webkitRelativePath || '') : '',
      status: 'pending',
      source: '', sourceLabel: '', rows: [],
    }))
    if (!filtered.length) {
      setLastResult(`⚠️ 文件夹里没找到账单文件（.xlsx / .xlsm / .csv / .pdf），共忽略 ${skippedCount} 个其他文件`)
      return
    }

    // 过滤提示：作为一条不可解析的占位，仅展示，不参与导入
    const skippedPlaceholder: FileState[] = skippedCount > 0 ? [{
      file: new File([], ''), label: `（已忽略 ${skippedCount} 个非账单文件）`, path: '',
      status: 'error', source: '', sourceLabel: '', rows: [], skippedByFilter: true,
      message: t("临时文件 / 说明文档等，未参与导入"),
    }] : []

    const baseIdx = files.length
    setFiles(prev => [...prev, ...filtered, ...skippedPlaceholder])

    // 解析每个：filtered 从 baseIdx 开始追加，用索引更新状态最可靠
    for (let i = 0; i < filtered.length; i++) {
      const idx = baseIdx + i
      const fs = filtered[i]
      setFiles(curr => curr.map((f, k) => k === idx ? { ...f, status: 'parsing' } : f))
      try {
        const buf = await fs.file.arrayBuffer()
        const result = await detectAndParse(fs.file.name, buf)
        if (!result.source) {
          setFiles(curr => curr.map((f, k) => k === idx
            ? { ...f, status: 'error', message: result.message || '未识别的平台格式' } : f))
          continue
        }
        // 0 元记录没有任何账务意义，导入前直接剔除（包括京东全额退款行）；其余忽略 / 已处理行照常入库，便于对账。
        const rows = result.rows.filter(r => !isZeroAmount(r.amount))
        const zeroFiltered = result.rows.length - rows.length
        // 预分类
        await classifyRows({ rows, owner: '' })
        setFiles(curr => curr.map((f, k) => k === idx
          ? { ...f, status: 'ready', source: result.source, sourceLabel: result.label, rows, balanceCheck: result.balanceCheck, totalsCheck: result.totalsCheck, zeroFiltered } : f))
      } catch (e: any) {
        setFiles(curr => curr.map((f, k) => k === idx
          ? { ...f, status: 'error', message: String(e?.message ?? e) } : f))
      }
    }
    setActiveFileIdx(baseIdx)
  }

  // 切换文件 → 更新预览
  const switchFile = useCallback((idx: number) => {
    setActiveFileIdx(idx)
    const f = files[idx]
    if (f?.rows.length) {
      buildPreview(f.rows)
    } else {
      setPreview([])
    }
  }, [files])

  const buildPreview = async (rows: ParsedRow[]) => {
    const db = await getDB()
    const existing = new Set(
      (db.exec('SELECT fingerprint FROM ledger_entries') as { fingerprint: string }[]).map(r => r.fingerprint),
    )
    // 预览要同时反映库内已有和本批内部重复，避免“预览 0 重复、导入跳过多条”
    const seen = new Set<string>()
    const prevs: PreviewRow[] = []
    for (let i = 0; i < rows.length; i++) {
      const fp = rows[i].fingerprint()
      const duplicate = existing.has(fp) || seen.has(fp)
      seen.add(fp)
      prevs.push({ row: rows[i], index: i, duplicate })
    }
    setPreview(prevs)
  }

  const removeFile = (idx: number) => {
    setFiles(curr => curr.filter((_, i) => i !== idx))
    setPreview([])
  }

  const performImport = async (ownerToUse: string) => {
    const ready = files.filter(f => f.status === 'ready')
    if (!ready.length) return
    const usedOwner = ownerToUse.trim()
    setOwner(usedOwner)
    setImporting(true)
    setLastResult(null)
    setImportResultOpen(false)
    const db = await getDB()
    let totalInserted = 0
    let totalSkipped = 0
    const zeroFiltered = ready.reduce((n, f) => n + (f.zeroFiltered || 0), 0)
    const alreadyFps = new Set<string>(db.exec('SELECT fingerprint FROM ledger_entries').map(r => r.fingerprint as string))

    for (const f of ready) {
      const batchId = db.insert(
        'INSERT INTO import_batches(filename, source, owner, created_at, row_count) VALUES (?, ?, ?, ?, ?)',
        [f.label, f.source, usedOwner, new Date().toISOString(), f.rows.length],
      )
      let inserted = 0
      let skipped = 0

      for (const row of f.rows) {
        const fp = row.fingerprint()
        if (alreadyFps.has(fp)) { skipped++; continue }
        alreadyFps.add(fp)
        const entryId = db.insert(`INSERT INTO ledger_entries
          (occurred_at, amount, direction, source, counterparty, description, raw_category, category, subcategory, owner, payment_method, status, order_id, fingerprint, import_batch_id, raw_json)
          VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)`, [
          row.occurred_at, row.amount, row.direction, row.source, row.counterparty,
          row.description, row.raw_category, row.category, row.subcategory,
          usedOwner, row.payment_method, row.status, row.order_id, fp, batchId,
          JSON.stringify(row.raw_json),
        ])
        // 导入时就不计入收支的行留痕（neutral 方向 或 category=ignore），避免「为什么没算进报表」无从回溯
        const sm = settlementMetaOf({ raw_json: JSON.stringify(row.raw_json) })
        if (sm && sm.applied && !sm.restored) {
          const isAsset = sm.kind === ASSET_TRANSFER_ROLE
          logChange(db, {
            action: isAsset ? 'asset_ignore' : 'settle_ignore',
            entry: {
              id: entryId, occurred_at: row.occurred_at, counterparty: row.counterparty,
              direction: row.direction, amount: row.amount, category: row.category, subcategory: row.subcategory,
            },
            before: { direction: row.direction, amount: row.amount, category: sm.original?.category || '', subcategory: sm.original?.subcategory || '' },
            after: { direction: row.direction, amount: row.amount, category: row.category, subcategory: row.subcategory },
            reason: isAsset
              ? `资产划转（命中「${sm.word}」）· 现金与投资份额互换，净资产不变，本行不计收支`
              : `消费信贷还款（命中「${sm.word}」）· 对应消费已在平台计入，本行清偿不计收支`,
            detail: JSON.stringify({ source: 'import', batchId, filename: f.label, word: sm.word, field: sm.field, kind: sm.kind }),
          })
        } else if (row.direction === 'neutral' || row.category === 'ignore') {
          const byWhitelist = row.raw_json.__classify_ignored_by === 'family'
          logChange(db, {
            action: byWhitelist ? 'family_ignore' : 'reclassify',
            entry: {
              id: entryId, occurred_at: row.occurred_at, counterparty: row.counterparty,
              direction: row.direction, amount: row.amount, category: row.category, subcategory: row.subcategory,
            },
            before: { direction: 'expense', amount: row.amount },
            after: { direction: row.direction, amount: row.amount, category: row.category, subcategory: row.subcategory },
            reason: byWhitelist
              ? '白名单命中，按规则忽略，不计入收支'
              : row.direction === 'neutral' ? '导入时账单标记为不计收支/转账' : '导入时按交易状态忽略，不计入收支',
            detail: JSON.stringify({ source: 'import', batchId, filename: f.label }),
          })
        }
        inserted++
      }
      db.run('UPDATE import_batches SET inserted=?, skipped=? WHERE id=?', [inserted, skipped, batchId])
      totalInserted += inserted
      totalSkipped += skipped
    }
    await db.save()

    // 跨平台重复对账先行：银行扣款若与平台账单同笔，直接去重；被去重的行不再参与退款对账。
    let dedupeMsg = ''
    try {
      const dr = await reconcileCrossDedupe()
      if (dr.deduped) {
        dedupeMsg = ` · 跨平台重复 ${dr.deduped} 笔已去重（银行扣款与平台账单同笔，¥${dr.totalAmount.toFixed(2)}）`
      }
    } catch (e) {
      dedupeMsg = ' · 跨平台去重失败（可在处理记录中查看）'
    }

    // 退款对账：平台「退款成功」+ 银行摘要「退款」；无订单号时按同金额/对方/账户/时间窗配对（幂等）
    let refundMsg = ''
    try {
      const rr = await reconcileRefunds()
      if (rr.paired || rr.ignored || rr.unmatched) {
        refundMsg = ` · 退款对账 ${rr.paired} 笔已配对抵消 ¥${rr.totalDeducted.toFixed(2)}`
        if (rr.ignored) refundMsg += `，${rr.ignored} 笔无效原单忽略`
        if (rr.unmatched) refundMsg += `，${rr.unmatched} 笔独立退款`
        if (rr.retried) refundMsg += `，重试独立退款 ${rr.retried} 笔`
      }
    } catch {
      refundMsg = ' · 退款对账失败（流水已导入，可重新导入该账单重试）'
    }

    // 内部转账配对：银行把支付渠道写成对方户名时，用对面白名单账户流水归一
    let transferMsg = ''
    try {
      const tr = await reconcileInternalTransfers()
      if (tr.matched) {
        transferMsg = ` · 内部转账 ${tr.matched} 笔已配对归一，¥${tr.totalAmount.toFixed(2)} 不再计入收支`
      }
    } catch {
      transferMsg = ' · 内部转账配对失败'
    }

    // 存疑标记（阶段二最后一步）：银行行无平台对应 / 独立退款未找到原单 → __review；
    // 只加标记，不改方向、不影响计入，供后续聚合与人工核实参考。
    try {
      await reconcileReview()
    } catch {
      // 存疑扫描失败不影响导入结果，启动时会对账重试
    }

    // 混合支付候选线索（§4.4 第二层）：bank-unmatched 银行行挂金额不等的疑似平台订单，只作查单线索
    try {
      await reconcileFundingCandidates()
    } catch {
      // 候选扫描失败不影响导入结果，启动时会对账重试
    }

    // 退款全额净额化等过程仍可能产生 0 元行，统一清理，保证库里不留零金额流水
    let zeroRemoved = 0
    try {
      zeroRemoved = await removeZeroAmountEntries()
    } catch {
      // 清理失败不回滚已导入的数据，下次启动会再试
    }
    const zeroTotal = zeroFiltered + zeroRemoved
    const zeroMsg = zeroTotal ? ` · ${t('已移除 {n} 条 0 元记录', { n: zeroTotal })}` : ''

    // 刷新 owners
    const ownersNow = db.exec("SELECT DISTINCT owner FROM ledger_entries WHERE owner IS NOT NULL AND owner != '' ORDER BY owner")
    setOwners(ownersNow.map(r => r.owner as string))

    setLastResult(`✅ 导入完成：新增 ${totalInserted} 条，重复跳过 ${totalSkipped} 条${zeroMsg}${refundMsg}${dedupeMsg}${transferMsg}`)
    setImportResultOpen(true)
    setFiles([])
    setPreview([])
    setImporting(false)
    setOwnerFilter(usedOwner)
  }

  const confirmImport = () => {
    const ready = files.filter(f => f.status === 'ready')
    if (!ready.length || importing) return
    if (!owner.trim()) {
      setOwnerDraft('')
      setOwnerPromptOpen(true)
      return
    }
    void performImport(owner)
  }

  const activeFile = files[activeFileIdx]
  // 只要有可导入文件、且没有还在解析/等待的即可；个别识别失败或过滤占位不阻塞其余导入
  const readyCount = files.filter(f => f.status === 'ready' && !f.skippedByFilter).length
  const stillWorking = files.some(f => f.status === 'parsing' || f.status === 'pending')
  const allReady = readyCount > 0 && !stillWorking

  return (
    <div className="px-[5%] py-6">
      <h1 className="text-2xl font-bold mb-1">{t("📥 导入账单")}</h1>
      <p className="text-muted mb-6">{t("支持支付宝 / 微信 / 京东导出文件（.xlsx / .csv）及农业银行 / 工商银行 / 招商银行 / 抖音支付 PDF 明细，可自动识别平台。可单文件多选，也可直接选文件夹批量导入。")}</p>

      {/* 归属人 */}
      <div className="card mb-6">
        <div className="flex items-center gap-4 flex-wrap">
          <div className="flex items-center gap-2 text-sm text-muted">
            <User size={16} />
            <span>{t("归属人")}</span>
          </div>
          <div className="flex items-center gap-2 flex-wrap">
            {owners.map(o => (
              <button
                key={o}
                type="button"
                onClick={() => setOwner(o)}
                className={`px-3 py-1 rounded-full text-xs border transition-colors ${
                  owner === o ? 'bg-accent on-accent border-accent' : 'bg-bg3 border-rule hover:border-accent'
                }`}
              >{o}</button>
            ))}
            <input
              type="text"
              value={owner}
              onChange={e => setOwner(e.target.value)}
              placeholder={t("或输入新归属人")}
              className="min-w-[200px]"
            />
          </div>
        </div>
        {owner && (
          <div className="mt-3 text-xs text-accent">
            {t("本次导入的全部账单将归属到")} <strong>{owner}</strong>{t("（留空=不归属人）")}
          </div>
        )}
      </div>

      {/* 文件选择 */}
      <div className="card mb-6">
        <div className="flex items-center justify-between mb-4 flex-wrap gap-2">
          <div className="text-sm font-semibold">{t("选择账单文件")}</div>
          <div className="flex gap-2">
            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept=".xlsx,.xlsm,.csv,.pdf,.XLSX,.CSV,.PDF"
              onChange={e => { handleFiles(e.target.files, false); e.target.value = '' }}
              className="hidden"
            />
            <input
              {...({ ref: dirInputRef, type: 'file', multiple: true, webkitdirectory: '', directory: '' } as any)}
              onChange={e => { handleFiles(e.target.files, true); e.target.value = '' }}
              className="hidden"
            />
            <button className="btn" onClick={() => dirInputRef.current?.click()}>
              <FolderOpen size={14} /> {t("选择文件夹")}
            </button>
            <button className="btn-primary btn" onClick={() => fileInputRef.current?.click()}>
              <Upload size={14} /> {t("选择文件")}
            </button>
          </div>
        </div>

        {/* 文件列表 */}
        {files.length === 0 ? (
          <div
            className="empty border-2 border-dashed border-rule rounded-lg py-12 cursor-pointer hover:border-accent transition-colors"
            onClick={() => fileInputRef.current?.click()}
          >
            <Upload size={32} className="mx-auto mb-3 opacity-50" />
            <div>{t("点击选择文件，或拖拽到此处")}</div>
            <div className="text-xs mt-2 opacity-70">{t("支持 .xlsx / .xlsm / .csv / .pdf，可多选")}</div>
          </div>
        ) : (
          <div className="space-y-2">
            {files.map((f, idx) => (
              <div
                key={idx}
                className={`flex items-center gap-3 p-3 rounded-md border transition-colors ${
                  f.skippedByFilter ? 'border-rule opacity-60'
                    : activeFileIdx === idx ? 'border-accent bg-bg3 cursor-pointer'
                    : 'border-rule hover:border-blue/50 cursor-pointer'
                }`}
                onClick={() => !f.skippedByFilter && switchFile(idx)}
              >
                <FileText size={18} className="text-muted" />
                <div className="flex-1 min-w-0">
                  <div className="truncate text-sm">{f.label}</div>
                  {f.path && <div className="text-[11px] text-muted truncate" title={f.path}>{f.path}</div>}
                  <div className="text-xs flex items-center gap-2 mt-0.5">
                    {f.status === 'parsing' && <span className="text-muted flex items-center gap-1"><Search size={12} className="animate-pulse" /> {t("解析中...")}</span>}
                    {f.status === 'ready' && <>
                      <span className="text-accent">✓ {f.sourceLabel}</span>
                      <span className="text-muted">· {f.rows.length} 行</span>
                      {!!f.zeroFiltered && <span className="text-muted">· {t('已过滤 {n} 条 0 元记录', { n: f.zeroFiltered })}</span>}
                      {f.balanceCheck?.checked ? (f.balanceCheck.issues.length > 0
                        ? <span className="text-amber flex items-center gap-1"><Info size={12} /> {t("余额跳变 {n} 行", { n: f.balanceCheck.issues.length })}</span>
                        : <span className="text-muted">· {t("余额校验通过")}</span>) : null}
                      {f.totalsCheck && (f.totalsCheck.incomeOk && f.totalsCheck.expenseOk
                        ? <span className="text-muted">· {t("合并统计校验通过")}</span>
                        : <span className="text-accent2 flex items-center gap-1"><AlertCircle size={12} /> {t("合并统计校验异常")}</span>)}
                    </>}
                    {f.status === 'error' && <span className="text-accent2 flex items-center gap-1"><AlertCircle size={12} /> {f.message}</span>}
                    {f.status === 'pending' && <span className="text-muted">{t("等待中")}</span>}
                  </div>
                </div>
                {!f.skippedByFilter && (
                  <button
                    type="button"
                    className="p-1 rounded hover:bg-bg3 text-muted hover:text-accent2"
                    onClick={e => { e.stopPropagation(); removeFile(idx) }}
                  ><X size={14} /></button>
                )}
              </div>
            ))}
          </div>
        )}
      </div>

      {/* 预览表格 */}
      {preview.length > 0 && (
        <div className="card mb-6">
          <div className="flex items-center justify-between mb-3">
            <div className="text-sm font-semibold">
              预览「{activeFile?.label}」
              <span className="ml-2 text-xs font-normal text-muted">
                {t("共 {total} 行 · 重复 {dup} 行", { total: preview.length, dup: preview.filter(p => p.duplicate).length })}
              </span>
            </div>
          </div>
          {activeFile?.balanceCheck && activeFile.balanceCheck.issues.length > 0 && (
            <div className="mb-3 p-2 rounded border border-amber/30 bg-amber/5 text-xs text-amber">
              <Info size={13} className="inline mr-1" />
              {t("余额校验发现 {n} 行跳变：{details}。差额通常来自账单未列出的结息等小额调整，不影响导入。", {
                n: activeFile.balanceCheck.issues.length,
                details: activeFile.balanceCheck.issues.slice(0, 3).map(x =>
                  t("{time} 相差 {delta} 元", {
                    time: formatDateTime(x.occurred_at),
                    delta: formatAmount(Math.abs(x.expected - x.actual)),
                  })).join('、'),
              })}
            </div>
          )}
          {activeFile?.totalsCheck && !(activeFile.totalsCheck.incomeOk && activeFile.totalsCheck.expenseOk) && (
            <div className="mb-3 p-2 rounded border border-accent2/40 bg-accent2/10 text-xs text-accent2">
              <AlertCircle size={13} className="inline mr-1" />
              {t("合并统计校验异常：账单收入 {di} / 解析 {pi}，账单支出 {de} / 解析 {pe}。请核对原始账单。", {
                di: activeFile.totalsCheck.declaredIncome ?? '-',
                pi: activeFile.totalsCheck.parsedIncome,
                de: activeFile.totalsCheck.declaredExpense ?? '-',
                pe: activeFile.totalsCheck.parsedExpense,
              })}
            </div>
          )}
          <div className="table-scroll max-h-[500px] overflow-auto rounded border border-rule">
            <table>
              <thead>
                <tr>
                  <th className="w-[120px]">{t("时间")}</th>
                  <th className="w-[80px]">{t("方向")}</th>
                  <th className="w-[90px] text-right">{t("金额")}</th>
                  <th>{t("对方")}</th>
                  <th>{t("说明")}</th>
                  <th className="w-[110px]">{t("分类")}</th>
                  <th className="w-[60px]">{t("平台")}</th>
                </tr>
              </thead>
              <tbody>
                {preview.slice(0, 500).map((p, i) => (
                  <tr key={i} className={p.duplicate ? 'opacity-50' : ''}>
                    <td className="text-xs">{formatDateTime(p.row.occurred_at)}</td>
                    <td className={directionColor(p.row.direction)}>{formatDirection(p.row.direction)}</td>
                    <td className={`text-right font-mono ${directionColor(p.row.direction)}`}>{formatAmount(p.row.amount)}</td>
                    <td className="truncate max-w-[160px]" title={p.row.counterparty}>{p.row.counterparty || '-'}</td>
                    <td className="truncate max-w-[200px]" title={p.row.description}>{p.row.description || '-'}</td>
                    <td className="text-xs">
                      {p.row.subcategory ? `${p.row.category}/${p.row.subcategory}` : p.row.category}
                      {p.duplicate && <span className="ml-1 text-xs text-muted">{t("(重)")}</span>}
                    </td>
                    <td className="text-xs">{sourceLabel(p.row.source)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            {preview.length > 500 && (
              <div className="text-center text-xs text-muted py-2">{t("仅显示前 500 行")}</div>
            )}
          </div>
        </div>
      )}

      {/* 底部操作 */}
      <div className="flex items-center justify-between gap-4">
        <div className="text-sm text-muted">
          {lastResult && <span className="text-accent">{lastResult}</span>}
        </div>
        <div className="flex gap-2">
          <button
            className="btn"
            onClick={() => { setFiles([]); setPreview([]); setLastResult(null) }}
            disabled={!files.length}
          >{t("清空")}</button>
          <button
            className="btn-primary btn flex items-center gap-2"
            disabled={!allReady || importing}
            onClick={confirmImport}
          >
            <Check size={14} /> {importing ? t("导入中...") : t("确认导入 ({count})", { count: files.filter(f => f.status === 'ready').length })}
          </button>
        </div>
      </div>

      {/* 未选归属人时的二次确认：已有备选一键选，或自定义 */}
      {ownerPromptOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4"
          data-testid="owner-prompt"
          onClick={() => setOwnerPromptOpen(false)}
        >
          <div
            className="card w-full max-w-lg shadow-xl"
            role="dialog"
            aria-modal="true"
            onClick={e => e.stopPropagation()}
          >
            <h2 className="text-lg font-semibold">{t("未设置归属人，确定继续导入吗？")}</h2>
            <p className="text-sm text-muted mt-2">{t("容易忘记：请从已有归属人中选一个，或输入新的归属人。")}</p>

            <div className="mt-4">
              <div className="text-xs text-muted mb-2">{t("已有备选归属人")}</div>
              {owners.length ? (
                <div className="flex flex-wrap gap-2">
                  {owners.map(o => (
                    <button
                      key={o}
                      type="button"
                      data-owner={o}
                      onClick={() => setOwnerDraft(o)}
                      className={`px-3 py-1 rounded-full text-xs border transition-colors ${
                        ownerDraft === o ? 'bg-accent on-accent border-accent' : 'bg-bg3 border-rule hover:border-accent'
                      }`}
                    >{o}</button>
                  ))}
                </div>
              ) : (
                <div className="text-xs text-muted">{t("暂无备选归属人，可直接输入新的归属人")}</div>
              )}
              <label htmlFor="owner-draft" className="block text-xs text-muted mt-4 mb-1">{t("自定义归属人")}</label>
              <input
                id="owner-draft"
                autoFocus
                type="text"
                value={ownerDraft}
                onChange={e => setOwnerDraft(e.target.value)}
                placeholder={t("或输入新归属人")}
                className="w-full"
              />
            </div>

            <div className="flex justify-end gap-2 mt-6 flex-wrap">
              <button className="btn" onClick={() => setOwnerPromptOpen(false)}>{t("返回选择")}</button>
              <button
                className="btn"
                onClick={() => { setOwnerPromptOpen(false); void performImport('') }}
              >{t("不设置归属人，仍要导入")}</button>
              <button
                className="btn-primary btn"
                disabled={!ownerDraft.trim()}
                onClick={() => {
                  const chosen = ownerDraft.trim()
                  setOwner(chosen)
                  setOwnerPromptOpen(false)
                  void performImport(chosen)
                }}
              >{t("选一个归属人并导入")}</button>
            </div>
          </div>
        </div>
      )}

      {/* 导入完成后的下一步引导 */}
      {importResultOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4"
          data-testid="import-result"
          onClick={() => setImportResultOpen(false)}
        >
          <div
            className="card w-full max-w-md shadow-xl"
            role="dialog"
            aria-modal="true"
            onClick={e => e.stopPropagation()}
          >
            <h2 className="text-lg font-semibold">{t("账单已导入")}</h2>
            <p className="text-sm text-accent mt-3">{lastResult}</p>
            <p className="text-sm text-muted mt-2">{t("要现在去看报表，还是继续导入其他账单？")}</p>
            <div className="flex justify-end gap-2 mt-6 flex-wrap">
              <button className="btn" onClick={() => setImportResultOpen(false)}>{t("继续导入")}</button>
              <button
                className="btn-primary btn"
                onClick={() => { setImportResultOpen(false); navigate('/report') }}
              >{t("查看报表")}</button>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}
