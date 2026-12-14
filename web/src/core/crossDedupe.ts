// 跨平台重复对账 —— 银行账单里「经第三方平台支付」的扣款，与平台账单是同一笔钱。
//
// 依据（用户实测）：农业银行流水的「交易摘要」会写明实际支付平台，例如
//   2026-11-14 23:15:48  支付宝  -5.51  拼多多
//   支付宝账单同一秒也有 5.51（收/付款方式 = 农业银行储蓄卡(8273)）
// 这是同一笔消费在银行流水与平台账单各记一次，报表若都算就会重复计入。
//
// 定案规则：
//   1. 只有银行侧 source='abc' 且「交易摘要」命中平台关键词的行才参与；
//      微信/支付宝/抖音的普通行、银行柜台消费、转账、结息都不动。
//   2. 平台侧候选：金额相同（分位相等）、方向同为 expense、时间差在阈值内（默认 ±90 秒）。
//      平台侧优先保留（信息更全、有订单号和分类），把银行侧那笔标记为重复忽略。
//   3. 幂等：被忽略的银行行写 raw_json.__cross_dedup，重复执行不二次处理。
//   4. 可撤销：用户提供 restoreCrossDedup(id)，恢复银行行为 expense 并清掉去重标记。
//   5. 不删除任何行，只改方向并留痕；撤销后下次对账不会再次命中（标记仍在，状态=restored）。

import { getDB, type FlowDB } from './storage'
import { logChange } from './audit'
import type { LedgerEntry } from './types'

/** 摘要关键词 → 平台侧 source 取值（兼容英文 key 与历史中文 source） */
const PLATFORM_BY_SUMMARY: { re: RegExp; sources: string[]; label: string }[] = [
  { re: /支付宝/, sources: ['alipay', '支付宝'], label: '支付宝' },
  { re: /微信/, sources: ['wechat', '微信'], label: '微信' },
  { re: /抖音/, sources: ['douyin', '抖音'], label: '抖音' },
]

/** 时间差阈值：真实样本最大 15 秒，留足余量但避免误伤同金额的其他交易 */
export const DEDUPE_WINDOW_SECONDS = 90

interface DedupeMeta {
  applied: true
  platform: string
  platformSource: string
  platformId: number
  diffSeconds: number
  originalDirection: string
  originalCategory: string
  originalSubcategory: string
  restored?: boolean
}

export interface CrossDedupeResult {
  scanned: number          // 扫描到的银行侧平台支付行
  deduped: number          // 本次标记为重复忽略的笔数
  already: number          // 已处理/已撤销，本次跳过
  noMatch: number          // 没找到对应平台账单，保持原样
  totalAmount: number      // 本次从支出中剔除的重复金额
  details: CrossDedupeDetail[]
}

export interface CrossDedupeDetail {
  bankId: number
  bankTime: string
  amount: number
  summary: string
  platform: string
  platformId?: number
  diffSeconds?: number
  action: 'deduped' | 'already' | 'no-match'
}

function rawOf(e: LedgerEntry): Record<string, unknown> {
  try {
    const p = JSON.parse(e.raw_json || '{}')
    return p && typeof p === 'object' && !Array.isArray(p) ? p : {}
  } catch { return {} }
}

function setMeta(db: FlowDB, entry: LedgerEntry, raw: Record<string, unknown>, meta: DedupeMeta | null): void {
  const next = { ...raw }
  if (meta) next.__cross_dedup = meta
  else delete next.__cross_dedup
  db.run('UPDATE ledger_entries SET raw_json = ? WHERE id = ?', [JSON.stringify(next), entry.id])
}

function epoch(s: string): number {
  // "YYYY-MM-DD HH:MM:SS" → 可被 Date 解析
  const t = Date.parse(String(s || '').replace(' ', 'T'))
  return Number.isFinite(t) ? t : NaN
}

/** 银行摘要命中哪个平台；命中返回平台信息，否则 null */
function platformOf(e: LedgerEntry): { sources: string[]; label: string; summary: string } | null {
  const src = String(e.source || '').toLowerCase()
  if (src !== 'abc' && src !== '农业银行' && src !== 'abc银行') return null
  const raw = rawOf(e)
  const summary = String(raw['交易摘要'] ?? e.raw_category ?? e.status ?? '')
  for (const p of PLATFORM_BY_SUMMARY) if (p.re.test(summary)) return { sources: p.sources, label: p.label, summary }
  return null
}

/**
 * 对全部流水做跨平台重复对账（幂等，可撤销）。
 * 银行侧被判定重复的行 direction → ignore，原值存 raw_json.__cross_dedup。
 */
export async function reconcileCrossDedupe(): Promise<CrossDedupeResult> {
  const db = await getDB()
  const all = db.exec('SELECT * FROM ledger_entries') as LedgerEntry[]
  const result: CrossDedupeResult = { scanned: 0, deduped: 0, already: 0, noMatch: 0, totalAmount: 0, details: [] }
  let dirty = false

  // 平台侧候选：支出、金额>0、时间可解析。按「分位金额」分桶加速匹配。
  const isPlatformSource = (s: string) => {
    const v = String(s || '').toLowerCase()
    return ['alipay', '支付宝', 'wechat', '微信', 'douyin', '抖音'].includes(v)
  }
  const bucket = new Map<number, LedgerEntry[]>()
  for (const e of all) {
    if (e.direction !== 'expense' || !(Number(e.amount) > 0) || !isPlatformSource(e.source)) continue
    const cents = Math.round(Number(e.amount) * 100)
    const arr = bucket.get(cents) ?? []
    arr.push(e)
    bucket.set(cents, arr)
  }

  const banks = all.filter(e => {
    if (e.direction !== 'expense' && e.direction !== 'ignore') return false
    return platformOf(e) !== null
  })

  for (const bank of banks) {
    const info = platformOf(bank)!
    result.scanned++
    const raw = rawOf(bank)
    const meta = raw.__cross_dedup as DedupeMeta | undefined
    if (meta?.applied && !meta.restored && bank.direction === 'ignore') {
      result.already++
      result.details.push({
        bankId: bank.id, bankTime: bank.occurred_at, amount: Number(bank.amount),
        summary: info.summary, platform: info.label, action: 'already',
      })
      continue
    }
    // 已处理过又被用户撤销 → 尊重用户选择，不再重复标记
    if (meta?.restored) {
      result.already++
      continue
    }

    const cents = Math.round(Number(bank.amount) * 100)
    const candidates = (bucket.get(cents) ?? []).filter(e =>
      info.sources.some(s => String(e.source).toLowerCase() === s.toLowerCase()))
    const bankTime = epoch(bank.occurred_at)
    let best: LedgerEntry | null = null
    let bestDiff = Infinity
    if (Number.isFinite(bankTime)) {
      for (const c of candidates) {
        const diff = Math.abs(epoch(c.occurred_at) - bankTime) / 1000
        if (diff <= DEDUPE_WINDOW_SECONDS && diff < bestDiff) { best = c; bestDiff = diff }
      }
    }

    if (!best) {
      result.noMatch++
      result.details.push({
        bankId: bank.id, bankTime: bank.occurred_at, amount: Number(bank.amount),
        summary: info.summary, platform: info.label, action: 'no-match',
      })
      continue
    }

    const newMeta: DedupeMeta = {
      applied: true, platform: info.label, platformSource: best.source, platformId: best.id,
      diffSeconds: Math.round(bestDiff), originalDirection: bank.direction,
      originalCategory: bank.category, originalSubcategory: bank.subcategory,
    }
    setMeta(db, bank, raw, newMeta)
    db.run("UPDATE ledger_entries SET direction='ignore', category='ignore', subcategory='' WHERE id = ?", [bank.id])
    logChange(db, {
      action: 'cross_dedup', entry: bank,
      before: { direction: bank.direction, amount: Number(bank.amount), category: bank.category, subcategory: bank.subcategory },
      after: { direction: 'ignore', amount: Number(bank.amount), category: 'ignore', subcategory: '' },
      reason: `${info.label}账单已有同金额交易（相差 ${Math.round(bestDiff)} 秒），银行扣款为重复记录，忽略以免重复计入支出`,
      detail: JSON.stringify({ bankId: bank.id, platformId: best.id, platformSource: best.source, diffSeconds: Math.round(bestDiff) }),
    })
    dirty = true
    result.deduped++
    result.totalAmount += Number(bank.amount)
    result.details.push({
      bankId: bank.id, bankTime: bank.occurred_at, amount: Number(bank.amount),
      summary: info.summary, platform: info.label, platformId: best.id,
      diffSeconds: Math.round(bestDiff), action: 'deduped',
    })
  }

  if (dirty) await db.save()
  return result
}

/** 撤销一笔跨平台去重：银行行恢复为原方向，标记 restored 防止下次再被自动忽略 */
export async function restoreCrossDedup(id: number): Promise<boolean> {
  const db = await getDB()
  const found = db.exec('SELECT * FROM ledger_entries WHERE id = ?', [id]) as LedgerEntry[]
  if (!found.length) return false
  const e = found[0]
  const raw = rawOf(e)
  const meta = raw.__cross_dedup as DedupeMeta | undefined
  if (!meta?.applied) return false

  const dir = (meta.originalDirection === 'ignore' ? 'expense' : meta.originalDirection) as LedgerEntry['direction']
  db.run('UPDATE ledger_entries SET direction=?, category=?, subcategory=? WHERE id=?',
    [dir, meta.originalCategory, meta.originalSubcategory, e.id])
  setMeta(db, e, raw, { ...meta, restored: true })
  logChange(db, {
    action: 'cross_dedup_restore', entry: e,
    before: { direction: e.direction, amount: Number(e.amount), category: e.category, subcategory: e.subcategory },
    after: { direction: dir, amount: Number(e.amount), category: meta.originalCategory, subcategory: meta.originalSubcategory },
    reason: '撤销跨平台重复忽略，恢复为银行原始交易',
    detail: JSON.stringify({ bankId: e.id, platformId: meta.platformId }),
  })
  await db.save()
  return true
}

/** 某条银行行是否已被跨平台对账判定为重复（流水页展示用） */
export function crossDedupeMetaOf(entry: LedgerEntry): DedupeMeta | null {
  const meta = rawOf(entry).__cross_dedup as DedupeMeta | undefined
  return meta?.applied ? meta : null
}
