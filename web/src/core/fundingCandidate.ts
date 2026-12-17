// 混合支付「金额不等候选关联」—— 阶段二全库聚合（ARCHITECTURE.md §4.4 第二层）。
//
// 定位：银行只记它实际扣的那一段，平台记订单全额；混合支付（卡+余额宝+立减金）时两者金额天然不等，
// 精确金额闸门失效。本模块对已标 bank-unmatched 的银行行，用「同卡尾号 + 时间窗 + 平台金额>银行金额」
// 找疑似混合支付订单，挂 __funding_candidate 供人工查单。
//
// 纯线索：不自动抵消金额、不改 direction/category、isCounted() 不读该字段。
// 绝不反推各来源分摊额（平台规则是黑盒，硬算即构造数据）。
//
// 幂等：候选集一致不刷新 at；银行行被去重/配对成功（存疑清除）时一并删候选；resolved 行保留。

import { DEDUPE_WINDOW_SECONDS } from './crossDedupe'
import { fundingSplitKeys, fundingSplitOf, type FundingSplit } from './funding'
import { getDB, type FlowDB } from './storage'
import { reviewOf } from './review'
import type { LedgerEntry } from './types'

export interface FundingCandidate {
  id: number
  source: string
  amount: number
  occurred_at: string
  description: string
  counterparty: string
  fundingSplit: FundingSplit
  reason: string
}

export interface FundingCandidateMeta {
  candidates: FundingCandidate[]
  at: string
}

export interface FundingCandidateResult {
  scanned: number
  marked: number
  cleared: number
  preserved: number
  maxCandidates: number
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

function toEpoch(s: string): number {
  const t = Date.parse(String(s || '').replace(' ', 'T'))
  return Number.isNaN(t) ? 0 : t
}

function metaOf(raw: Record<string, unknown>): FundingCandidateMeta | null {
  const v = raw.__funding_candidate
  if (!v || typeof v !== 'object' || Array.isArray(v)) return null
  const m = v as FundingCandidateMeta
  return Array.isArray(m.candidates) ? m : null
}

/** 银行行的「银行:尾号」锚点（来自 parseFundingFromAccount 写的 __funding_source） */
function bankKeyOf(raw: Record<string, unknown>): string {
  const f = raw.__funding_source as { bank?: string; tail?: string } | undefined
  return f?.bank && f?.tail ? `${f.bank}:${f.tail}` : ''
}

/** 候选集稳定签名：只比 id + 金额，集合不变就不刷新 at */
function signatureOf(cands: FundingCandidate[]): string {
  return cands.map(c => `${c.id}:${c.amount}`).sort().join('|')
}

function writeMeta(db: FlowDB, e: LedgerEntry, raw: Record<string, unknown>, meta: FundingCandidateMeta | null): void {
  const next = { ...raw }
  if (meta) next.__funding_candidate = meta
  else delete next.__funding_candidate
  db.run('UPDATE ledger_entries SET raw_json = ? WHERE id = ?', [JSON.stringify(next), e.id])
}

/**
 * 阶段二候选扫描。对已标 bank-unmatched 的银行支出行，挂金额不等的疑似混合支付订单。
 * 全库扫描、幂等、不改金额方向；只作线索。
 */
export async function reconcileFundingCandidates(maxCandidates = 5): Promise<FundingCandidateResult> {
  const db = await getDB()
  const rows = db.exec('SELECT * FROM ledger_entries') as LedgerEntry[]
  const result: FundingCandidateResult = { scanned: 0, marked: 0, cleared: 0, preserved: 0, maxCandidates }

  // 候选池：带 __funding_split.mixed 的平台行，按银行:尾号分组
  const byKey = new Map<string, LedgerEntry[]>()
  for (const c of rows) {
    const raw = rawOf(c)
    const split = fundingSplitOf(raw)
    if (!split) continue
    for (const key of fundingSplitKeys(split)) {
      const arr = byKey.get(key) || []
      arr.push(c)
      byKey.set(key, arr)
    }
  }

  for (const e of rows) {
    result.scanned++
    const raw = rawOf(e)
    const prev = metaOf(raw)
    const review = reviewOf(e)

    // 人工已核实：保留既有候选供追溯，但不刷新
    if (review?.state === 'resolved') { result.preserved++; continue }
    // 存疑已消除（去重/配对成功）或不再是 bank-unmatched：删候选
    if (!review || review.reason !== 'bank-unmatched') {
      if (prev) { writeMeta(db, e, raw, null); result.cleared++ }
      continue
    }

    const key = bankKeyOf(raw)
    const bankAmt = Math.abs(Number(e.amount) || 0)
    const bankTime = toEpoch(e.occurred_at)
    const pool = key ? (byKey.get(key) || []) : []
    const found: FundingCandidate[] = []
    for (const c of pool) {
      const cRaw = rawOf(c)
      const cSplit = fundingSplitOf(cRaw)!
      const cAmt = Math.abs(Number(c.amount) || 0)
      // 平台金额必须大于银行金额：差额是余额宝/立减金等其它来源承担的部分
      if (!(cAmt > bankAmt + 0.005)) continue
      const dt = Math.abs(toEpoch(c.occurred_at) - bankTime)
      if (!bankTime || dt > DEDUPE_WINDOW_SECONDS * 1000) continue
      found.push({
        id: c.id,
        source: c.source,
        amount: cAmt,
        occurred_at: c.occurred_at,
        description: c.description,
        counterparty: c.counterparty,
        fundingSplit: cSplit,
        reason: `金额不等，疑似混合支付拆分：平台 ${cAmt.toFixed(2)} > 银行 ${bankAmt.toFixed(2)}，差额由其它来源承担；仅作查单线索，不自动抵消`,
      })
    }
    found.sort((a, b) =>
      Math.abs(toEpoch(a.occurred_at) - bankTime) - Math.abs(toEpoch(b.occurred_at) - bankTime))
    const next = found.slice(0, maxCandidates)

    if (next.length === 0) {
      if (prev) { writeMeta(db, e, raw, null); result.cleared++ }
      continue
    }
    if (prev && signatureOf(prev.candidates) === signatureOf(next)) {
      result.preserved++
      continue
    }
    writeMeta(db, e, raw, { candidates: next, at: now() })
    result.marked++
  }

  if (result.marked || result.cleared) await db.save()
  return result
}

/** 读取一行的候选关联元数据（供展示层用） */
export function fundingCandidatesOf(e: LedgerEntry): FundingCandidateMeta | null {
  return metaOf(rawOf(e))
}
