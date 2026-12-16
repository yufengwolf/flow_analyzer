// 跨平台重复对账 —— 银行账单里「经第三方平台支付」的扣款，与平台账单是同一笔钱。
//
// 接头锚点（用户实测，优先于摘要关键词）：
//   农行 PDF 账户 6228480379464678273 → 尾号 8273（__funding_source）
//   微信账单 支付方式 = 农业银行储蓄卡(8273) → 尾号 8273
//   两者同金额、时间差 1 秒 = 同一笔。支付宝/京东同理（收/付款方式）。
//
// 双向：平台账单先导入时先把 __funding_source 标记写进 raw_json（不改方向）；
//       银行账单后导入、或反过来，只要两边都在库里，对账时按 尾号+金额+时间 命中。
// 摘要关键词（含财付通）作为无尾号时的兜底，覆盖老数据/摘要写法不同的情况。
//
// 定案规则：
//   1. 银行侧 expense/income/ignore/refund 行都参与（退款入账同样是重复流水）；
//      平台侧 alipay/wechat/douyin：expense 无条件参与，其余方向须带银行卡资金标记 ——
//      「不计收支」的理财买入、买入退款等也是真实银行扣款，必须一并去重。
//   2. 优先按 funding_key(银行:尾号) + 金额(分) + 时间窗(±300s) 匹配；
//      尾号不同或无尾号时回退「摘要/对方命中平台关键词 + 金额 + 时间窗」。
//      时间窗需覆盖平台记账与银行入账的分钟级延迟（实测最大 244s），见 DEDUPE_WINDOW_SECONDS。
//   3. 平台侧优先保留（信息更全、有订单号和分类），把银行侧那笔标记为重复忽略。
//   4. 幂等：被忽略的银行行写 raw_json.__cross_dedup，重复执行不二次处理。
//   5. 可撤销：restoreCrossDedup(id) 恢复银行行为原方向并写 restored 标记，不再自动命中。

import { getDB, type FlowDB } from './storage'
import { logChange } from './audit'
import { fundingKey, type FundingSource } from './funding'
import { isBankSource, isPlatformSource, PLATFORM_TEXT_HINTS, sourceLabel } from './parsers/registry'
import { toEpoch as epoch } from './parsers/shared/rules'
import type { LedgerEntry } from './types'

/**
 * 时间差阈值：平台「交易时间」与银行入账时间可能相差数分钟
 * （用户实测千岛湖酒店 2778 元：支付宝 23:27:23 / 工行 23:31:27，差 244 秒）。
 * 用真实库(12308 行)验证：300 秒能命中该笔且不误伤；600/900 秒会把一笔差 409 秒的
 * 21.98 元小额交易也匹配进来，误伤风险高，故取 300 秒。
 * 匹配仍要求「金额精确到分 + 卡尾号或平台关键词」双重约束，放宽时间不会单独促成匹配。
 */
export const DEDUPE_WINDOW_SECONDS = 300

interface DedupeMeta {
  applied: true
  platform: string
  platformSource: string
  platformId: number
  diffSeconds: number
  originalDirection: string
  originalCategory: string
  originalSubcategory: string
  matchedBy?: 'funding' | 'summary'
  fundingKey?: string
  restored?: boolean
}

export interface CrossDedupeResult {
  scanned: number
  deduped: number
  already: number
  noMatch: number
  totalAmount: number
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

/** 银行行里参与文本兜底的字段：摘要 + 对手 + 附言 + 描述 */
function bankText(e: LedgerEntry, raw: Record<string, unknown>): string {
  return [raw['交易摘要'], raw['对手信息'], raw['交易附言'], e.counterparty, e.description, e.raw_category, e.status]
    .map(v => String(v ?? '')).join(' ')
}

function platformOfText(text: string): { sources: string[]; label: string } | null {
  for (const p of PLATFORM_TEXT_HINTS) if (p.re.test(text)) return { sources: p.sources, label: p.label }
  return null
}

/**
 * 对全部流水做跨平台重复对账（幂等，可撤销）。
 */
export async function reconcileCrossDedupe(): Promise<CrossDedupeResult> {
  const db = await getDB()
  const all = db.exec('SELECT * FROM ledger_entries') as LedgerEntry[]
  const result: CrossDedupeResult = { scanned: 0, deduped: 0, already: 0, noMatch: 0, totalAmount: 0, details: [] }
  let dirty = false

  // 平台侧候选分桶：金额>0、时间可解析。按「分位金额」分桶加速匹配。
  // expense 保留原行为（无尾号也能靠平台名兜底）；其余方向必须有银行卡资金标记，
  // 否则平台内部的转账/退款会误伤无关的银行账单。
  const bucket = new Map<number, LedgerEntry[]>()
  for (const e of all) {
    if (!(Number(e.amount) > 0) || !isPlatformSource(e.source)) continue
    if (e.direction !== 'expense' && !fundingKey(rawOf(e).__funding_source as FundingSource | null)) continue
    const cents = Math.round(Number(e.amount) * 100)
    const arr = bucket.get(cents) ?? []
    arr.push(e)
    bucket.set(cents, arr)
  }

  // 银行侧所有真实资金方向都参与：支出扣款、退款入账、已忽略行、银行退款行。
  const BANK_DIRECTIONS = new Set(['expense', 'income', 'ignore', 'refund'])
  const banks = all.filter(e => isBankSource(e.source) && BANK_DIRECTIONS.has(e.direction))

  for (const bank of banks) {
    const raw = rawOf(bank)
    const meta = raw.__cross_dedup as DedupeMeta | undefined
    if (meta?.applied && !meta.restored && bank.direction === 'ignore') {
      result.scanned++; result.already++
      result.details.push({ bankId: bank.id, bankTime: bank.occurred_at, amount: Number(bank.amount), summary: String(raw['交易摘要'] ?? raw['摘要'] ?? ''), platform: meta.platform, action: 'already' })
      continue
    }
    if (meta?.restored) { continue } // 尊重用户撤销，不再自动命中

    const text = bankText(bank, raw)
    const textInfo = platformOfText(text)
    const bankFunding = fundingKey(raw.__funding_source as FundingSource | null)
    if (!bankFunding && !textInfo) continue // 既无卡尾号也无平台关键词 → 不是平台支付扣款
    result.scanned++

    const cents = Math.round(Number(bank.amount) * 100)
    const bankTime = epoch(bank.occurred_at)
    const candidates = bucket.get(cents) ?? []
    let best: LedgerEntry | null = null
    let bestDiff = Infinity
    let bestBy: 'funding' | 'summary' = 'summary'
    let bestKey = ''
    let bestPlatform = textInfo?.label ?? '平台'

    if (Number.isFinite(bankTime)) {
      // 第一轮：卡尾号 + 金额 + 时间
      if (bankFunding) {
        for (const c of candidates) {
          const cFunding = fundingKey(rawOf(c).__funding_source as FundingSource | null)
          if (!cFunding || cFunding !== bankFunding) continue
          const diff = Math.abs(epoch(c.occurred_at) - bankTime) / 1000
          if (diff <= DEDUPE_WINDOW_SECONDS && diff < bestDiff) {
            best = c; bestDiff = diff; bestBy = 'funding'; bestKey = bankFunding; bestPlatform = platformLabel(c.source)
          }
        }
      }
      // 第二轮：摘要/对手关键词 → 对应平台 + 金额 + 时间（无尾号时兜底）
      if (!best && textInfo) {
        for (const c of candidates) {
          if (!textInfo.sources.some(s => String(c.source).toLowerCase() === s.toLowerCase())) continue
          const diff = Math.abs(epoch(c.occurred_at) - bankTime) / 1000
          if (diff <= DEDUPE_WINDOW_SECONDS && diff < bestDiff) {
            best = c; bestDiff = diff; bestBy = 'summary'; bestPlatform = textInfo.label
          }
        }
      }
    }

    if (!best) {
      result.noMatch++
      result.details.push({ bankId: bank.id, bankTime: bank.occurred_at, amount: Number(bank.amount), summary: String(raw['交易摘要'] ?? raw['摘要'] ?? ''), platform: bestPlatform, action: 'no-match' })
      continue
    }

    const newMeta: DedupeMeta = {
      applied: true, platform: bestPlatform, platformSource: best.source, platformId: best.id,
      diffSeconds: Math.round(bestDiff), originalDirection: bank.direction,
      originalCategory: bank.category, originalSubcategory: bank.subcategory,
      matchedBy: bestBy, fundingKey: bestKey || undefined,
    }
    setMeta(db, bank, raw, newMeta)
    db.run("UPDATE ledger_entries SET direction='ignore', category='ignore', subcategory='' WHERE id = ?", [bank.id])
    logChange(db, {
      action: 'cross_dedup', entry: bank,
      before: { direction: bank.direction, amount: Number(bank.amount), category: bank.category, subcategory: bank.subcategory },
      after: { direction: 'ignore', amount: Number(bank.amount), category: 'ignore', subcategory: '' },
      reason: `${bestPlatform}账单已有同金额交易（相差 ${Math.round(bestDiff)} 秒${bestBy === 'funding' ? '，银行卡尾号一致' : ''}），银行流水为重复记录，忽略以免重复计入收支`,
      detail: JSON.stringify({ bankId: bank.id, platformId: best.id, platformSource: best.source, diffSeconds: Math.round(bestDiff), matchedBy: bestBy, fundingKey: bestKey }),
    })
    dirty = true
    result.deduped++
    result.totalAmount += Number(bank.amount)
    result.details.push({ bankId: bank.id, bankTime: bank.occurred_at, amount: Number(bank.amount), summary: String(raw['交易摘要'] ?? raw['摘要'] ?? ''), platform: bestPlatform, platformId: best.id, diffSeconds: Math.round(bestDiff), action: 'deduped' })
  }

  if (dirty) await db.save()
  return result
}

function platformLabel(source: string): string {
  return sourceLabel(source, '平台')
}

/** 撤销一笔跨平台去重 */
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

/** 某条银行行是否已判定为重复（流水页展示用） */
export function crossDedupeMetaOf(entry: LedgerEntry): DedupeMeta | null {
  const meta = rawOf(entry).__cross_dedup as DedupeMeta | undefined
  return meta?.applied ? meta : null
}
