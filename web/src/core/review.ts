// 存疑标记 —— 阶段二全库聚合的最后一步（ARCHITECTURE.md §4.2）。
//
// 定位：银行卡是**补充通道**，平台是主通道。存疑的真实语义不是"银行行没配上平台"，
// 而是"平台侧本该有一笔，却没对上"。所以只有银行行文本明确标注了**当前已支持平台**
// （支付宝 / 微信·财付通 / 京东）才存疑；工资、线下刷卡、未支持平台
// （叮咚 / 拼多多 / 美团 / 抖音）都是唯一记录，准确，不存疑。
// 收入同样适用：真实账单里支付宝 / 财付通退款会入账到银行卡，标注了平台就没对上。
//
// 三条正交轴之外的**第四条正交轴**：只写 raw_json.__review，
// 不改 direction、不改 category/amount、不进 isCounted()。
// 即"存疑默认不影响计入"——代价只是多一次人工核实，不漏记真实收支。
//
// 幂等：pending 且 reason 一致则保留原 at；成功去重 / 配对后自动清除 pending；
// 人工 resolved 永久保留，不自动改写。
//
// 触发的两种 reason：
//   bank-unmatched    银行行文本命中已支持平台，但未找到平台对应
//   refund-unmatched  退款未找到原单（独立退款）
// 消费信贷还款（信用卡/花呗/白条/月付）自带 __settlement 解释，也不存疑。

import { getDB, type FlowDB } from './storage'
import { logChange } from './audit'
import { isBankSource, supportedPlatformOfText } from './parsers/registry'
import { isRefundRole } from './parsers/shared/rules'
import { isSettlementRole } from './parsers/shared/settlement'
import type { LedgerEntry } from './types'

export type ReviewReason = 'bank-unmatched' | 'refund-unmatched'
export type ReviewState = 'pending' | 'resolved'
export type ReviewDecision = 'confirmed' | 'dismissed'

export interface ReviewMeta {
  state: ReviewState
  reason: ReviewReason
  matchedBy?: string
  /** 银行行命中的已支持平台；bank-unmatched 专用，供 UI 精确展示 */
  platform?: string
  detail?: string
  at: string
  by?: string
  note?: string
  decision?: ReviewDecision
}

export interface ReviewResult {
  scanned: number
  marked: number
  cleared: number
  preserved: number
  details: { entryId: number; reason: ReviewReason; action: 'marked' | 'cleared' }[]
}

function rawOf(e: LedgerEntry): Record<string, unknown> {
  try {
    const p = JSON.parse(e.raw_json || '{}')
    return p && typeof p === 'object' && !Array.isArray(p) ? p : {}
  } catch {
    return {}
  }
}

function now(): string {
  const d = new Date()
  const p = (n: number) => String(n).padStart(2, '0')
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`
}

function asMeta(v: unknown): ReviewMeta | null {
  return v && typeof v === 'object' && !Array.isArray(v) ? v as ReviewMeta : null
}

/**
 * 判定该行是否存疑。返回 null 表示"已有别的解释 / 不该存疑"。
 * 顺序体现优先级：已去重 / 内部转账 / 无效 / 退款已配对 都不再存疑；
 * 独立退款优先于银行行平台标注（更具体）。
 */
function decideReason(e: LedgerEntry, raw: Record<string, unknown>): { reason: ReviewReason; detail: string; platform?: string } | null {
  const dedup = raw.__cross_dedup as { applied?: boolean; restored?: boolean } | undefined
  if (dedup?.applied && !dedup.restored) return null
  const internal = raw.__internal_transfer as { applied?: boolean; restored?: boolean } | undefined
  if (internal?.applied && !internal.restored) return null
  if (isSettlementRole(raw)) return null
  if (e.direction === 'neutral' || raw.__not_counted) return null
  if (Math.abs(Number(e.amount) || 0) < 0.005) return null
  const snapshot = raw.__refund_snapshot as { kind?: string } | undefined
  if (snapshot?.kind === 'full') return null

  // 独立退款本身就是 category=ignore，必须先于"已忽略行"判断，否则永远走不到
  const refund = raw.__refund_applied as { action?: string; applied?: boolean; reason?: string } | undefined
  if (refund?.action === 'standalone') {
    return { reason: 'refund-unmatched', detail: String(refund.reason || '未找到对应原订单，保留为独立退款行') }
  }
  if (isRefundRole(raw) && refund?.applied) return null
  // 其余已忽略行（无效原单 / 状态忽略）由各自元数据解释，不再存疑
  if (e.category === 'ignore') return null

  // 平台行自带业务语义，不参与"银行补充通道"的存疑判定
  if (!isBankSource(e.source)) return null
  // 银行行（支出或收入）只有文本明确标注了「当前已支持平台」才存疑：
  // 真实账单里支付宝 / 财付通退款也会入账，同样需要平台侧对账。
  // 未标注平台（线下刷卡 / 工资）或只提到未支持平台（叮咚 / 拼多多 / 抖音）的记录唯一，不存疑。
  const text = [
    raw['交易摘要'], raw['摘要'], raw['对手信息'], raw['交易附言'],
    e.counterparty, e.description, e.raw_category, e.status,
  ].map(v => String(v ?? '')).join(' ')
  const platform = supportedPlatformOfText(text)
  if (!platform) return null

  const detail = String(raw['交易摘要'] ?? raw['摘要'] ?? e.description ?? '')
  return { reason: 'bank-unmatched', detail, platform: platform.label }
}

/** 写回 __review 到 raw_json（只动这一个字段，原始账单列与其它元数据不变） */
function writeReview(db: FlowDB, e: LedgerEntry, raw: Record<string, unknown>, meta: ReviewMeta | null): void {
  const next = { ...raw }
  if (meta) next.__review = meta
  else delete next.__review
  db.run('UPDATE ledger_entries SET raw_json = ? WHERE id = ?', [JSON.stringify(next), e.id])
}

/**
 * 阶段二存疑扫描。全库扫描、幂等：
 *  - 新发现 → 写 pending，marked++
 *  - pending 且 reason 一致 → 保留（不刷新 at）
 *  - 不再存疑且是 pending → 清除（自动消解）
 *  - resolved → 永久保留
 */
export async function reconcileReview(): Promise<ReviewResult> {
  const db = await getDB()
  const rows = db.exec('SELECT * FROM ledger_entries') as LedgerEntry[]
  const result: ReviewResult = { scanned: 0, marked: 0, cleared: 0, preserved: 0, details: [] }

  for (const e of rows) {
    result.scanned++
    const raw = rawOf(e)
    const prev = asMeta(raw.__review)
    if (prev?.state === 'resolved') { result.preserved++; continue }

    const decided = decideReason(e, raw)
    if (decided) {
      if (prev?.state === 'pending' && prev.reason === decided.reason) {
        result.preserved++
        continue
      }
      writeReview(db, e, raw, {
        state: 'pending',
        reason: decided.reason,
        matchedBy: 'aggregate-scan',
        platform: decided.platform,
        detail: decided.detail,
        at: now(),
      })
      result.marked++
      result.details.push({ entryId: e.id, reason: decided.reason, action: 'marked' })
    } else if (prev?.state === 'pending') {
      writeReview(db, e, raw, null)
      result.cleared++
      result.details.push({ entryId: e.id, reason: prev.reason, action: 'cleared' })
    }
  }

  if (result.marked || result.cleared) await db.save()
  return result
}

/** 人工确认存疑：confirmed（属实）/ dismissed（误报）。只作用于 pending 行。 */
export async function resolveReview(
  id: number,
  decision: ReviewDecision,
  note = '',
): Promise<boolean> {
  const db = await getDB()
  const rows = db.exec('SELECT * FROM ledger_entries WHERE id = ?', [id]) as LedgerEntry[]
  const e = rows[0]
  if (!e) return false
  const raw = rawOf(e)
  const prev = asMeta(raw.__review)
  if (!prev || prev.state !== 'pending') return false

  writeReview(db, e, raw, {
    ...prev,
    state: 'resolved',
    decision,
    note,
    by: 'user',
    at: now(),
  })
  logChange(db, {
    action: 'review_resolved',
    entry: e,
    reason: `存疑人工确认：${decision === 'confirmed' ? '确认属实' : '标记误报'}（${prev.reason}）${note ? ' · ' + note : ''}`,
    detail: JSON.stringify({ reason: prev.reason, decision, note }),
  })
  await db.save()
  return true
}

/** 读取一行的存疑元数据（供展示层用，避免各处重复解析 raw_json） */
export function reviewOf(e: LedgerEntry): ReviewMeta | null {
  return asMeta(rawOf(e).__review)
}
