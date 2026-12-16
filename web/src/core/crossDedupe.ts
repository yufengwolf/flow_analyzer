// 跨平台重复对账 —— 银行账单里「经第三方平台支付」的扣款，与平台账单是同一笔钱。
//
// 接头锚点（用户实测，优先于摘要关键词）：
//   农行 PDF 账户 6228480379464678273 → 尾号 8273（__funding_source）
//   微信账单 支付方式 = 农业银行储蓄卡(8273) → 尾号 8273
//   两者同金额、时间差 1 秒 = 同一笔。支付宝/京东同理（收/付款方式）。
//
// 金额是第一道硬门槛：候选先按「金额精确到分」分桶，银行行只在同分位桶里找候选。
//   2778.00 的分位键是 277800，21.98 是 2198 —— 两者永远不可能互为候选，
//   无论时间窗放大到多少。所以「放宽时间窗导致 2778 误配 21.98」在本算法里不会发生。
// 仅有红包/立减金造成的几元差额，才在「同一张卡尾号」强锚点下按小额容差匹配。
//
// 双向：平台账单先导入时先把 __funding_source 标记写进 raw_json（不改方向）；
//       银行账单后导入、或反过来，只要两边都在库里，对账时按 尾号+金额+时间 命中。
//       老库平台行可能没有 __funding_source 标记，但 raw 里有「收/付款方式」原文，
//       这里会即时解析出卡尾号作为等价强锚点（见 fundingKeyOf）。
// 摘要关键词（含财付通）作为无尾号时的兜底，覆盖老数据/摘要写法不同的情况。
//
// 定案规则：
//   1. 银行侧 expense/income/ignore/refund 行都参与（退款入账同样是重复流水）；
//      平台侧 alipay/wechat/douyin：expense 无条件参与，其余方向须带银行卡资金标记 ——
//      「不计收支」的理财买入、买入退款等也是真实银行扣款，必须一并去重。
//   2. 时间窗取「几个小时」（DEDUPE_WINDOW_SECONDS，默认 4 小时），覆盖平台记账与银行
//      入账间的网络/清算延迟；实测 2778 差 244s、千岛湖酒店跨分钟入账都能命中。
//      放大窗口不会单独促成匹配：金额分位桶 + （卡尾号 或 平台关键词）仍是硬约束。
//      只有同卡尾号强锚点下才额外允许几元级金额容差（红包抵扣）。
//   3. 平台侧优先保留（信息更全、有订单号和分类），把银行侧那笔标记为重复忽略。
//   4. 幂等：被忽略的银行行写 raw_json.__cross_dedup，重复执行不二次处理。
//   5. 可撤销：restoreCrossDedup(id) 恢复银行行为原方向并写 restored 标记，不再自动命中。

import { getDB, type FlowDB } from './storage'
import { logChange } from './audit'
import { fundingKey, parseFundingFromPayment, type FundingSource } from './funding'
import { isBankSource, isPlatformSource, PLATFORM_TEXT_HINTS, sourceLabel } from './parsers/registry'
import { toEpoch as epoch } from './parsers/shared/rules'
import type { LedgerEntry } from './types'

/**
 * 时间差阈值：平台「交易时间」与银行入账时间可能相差数分钟到数小时
 * （用户实测千岛湖酒店 2778 元：支付宝 23:27:23 / 工行 23:31:27，差 244 秒）。
 * 300 秒对网络/清算延迟过于严格，放宽到 4 小时；但仅放大时间不会造成误配：
 * 候选仍被「金额精确到分」分桶 + 卡尾号/平台关键词双重约束锁死。
 *
 * 真实库(12308 行)验证：
 *   4 小时内新增命中全部是「同金额 + 同卡尾号」的真实重复；
 *   1 天才出现的 20 笔全是「理财/充值」自动扣款与隔夜同额平台消费的巧合并非重复，
 *   故不取 1 天，取几个小时（4 小时）。
 */
export const DEDUPE_WINDOW_SECONDS = 4 * 3600

/**
 * 金额容差（分）：仅用于「红包/立减金抵扣导致银行实扣比平台标价少几元」的场景。
 * 必须同时满足：同卡尾号强锚点 + 差额 ≤ 5 元且 ≤ 金额的 5%。
 * 摘要关键词兜底路径绝不使用容差，避免 21.98 与 2778 之类不同金额被凑在一起。
 */
export const AMOUNT_TOLERANCE_CENTS = 500
const TOLERANCE_MAX_RATIO = 0.05

interface DedupeMeta {
  applied: true
  platform: string
  platformSource: string
  platformId: number
  diffSeconds: number
  originalDirection: string
  originalCategory: string
  originalSubcategory: string
  matchedBy?: 'funding' | 'summary' | 'funding-near'
  fundingKey?: string
  /** 金额容差匹配时，平台金额 - 银行金额（分） */
  amountDeltaCents?: number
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

/**
 * 取行的资金锚点键（银行+尾号）。
 * 优先用导入时写入的 __funding_source 标记；老库平台行没有标记时，
 * 从原文「收/付款方式」「支付方式」即时解析（如「工商银行储蓄卡(1249)」）。
 * 虚拟账户（余额宝/零钱/花呗）解析为空 → 不参与强锚点，只能走摘要兜底。
 */
function fundingKeyOf(e: LedgerEntry, raw: Record<string, unknown>): string {
  const marked = raw.__funding_source as FundingSource | null | undefined
  if (marked && marked.tail) {
    const k = fundingKey(marked)
    if (k) return k
  }
  const payment = [raw['收/付款方式'], raw['收\付款方式'], raw['支付方式'], raw['付款方式']]
    .map(v => String(v ?? '')).filter(Boolean).join(' ')
  if (!payment) return ''
  return fundingKey(parseFundingFromPayment(payment))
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

/** 在已排序的分位键数组里二分出 [min, max] 区间，供小额容差扫描使用。 */
function centsInRange(keys: number[], min: number, max: number): number[] {
  let lo = 0, hi = keys.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (keys[mid] < min) lo = mid + 1
    else hi = mid
  }
  const out: number[] = []
  for (let i = lo; i < keys.length && keys[i] <= max; i++) out.push(keys[i])
  return out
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
  // expense 保留原行为（无尾号也能靠平台名兜底）；其余方向须有银行卡资金标记，
  // 否则平台内部的转账/退款会误伤无关的银行账单。
  // 资金标记既认 __funding_source，也即时解析 raw 里的收/付款方式原文。
  const bucket = new Map<number, LedgerEntry[]>()
  for (const e of all) {
    if (!(Number(e.amount) > 0) || !isPlatformSource(e.source)) continue
    if (e.direction !== 'expense' && !fundingKeyOf(e, rawOf(e))) continue
    const cents = Math.round(Number(e.amount) * 100)
    const arr = bucket.get(cents) ?? []
    arr.push(e)
    bucket.set(cents, arr)
  }
  const centsKeys = [...bucket.keys()].sort((a, b) => a - b)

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
    const bankFunding = fundingKeyOf(bank, raw)
    if (!bankFunding && !textInfo) continue // 既无卡尾号也无平台关键词 → 不是平台支付扣款
    result.scanned++

    const cents = Math.round(Number(bank.amount) * 100)
    const bankTime = epoch(bank.occurred_at)
    let best: LedgerEntry | null = null
    let bestDiff = Infinity
    let bestBy: DedupeMeta['matchedBy'] = 'summary'
    let bestKey = ''
    let bestDelta = 0
    let bestPlatform = textInfo?.label ?? '平台'

    if (Number.isFinite(bankTime)) {
      // 第一轮：同金额(精确到分) + 卡尾号 + 时间窗
      const exact = bucket.get(cents) ?? []
      if (bankFunding) {
        for (const c of exact) {
          const cFunding = fundingKeyOf(c, rawOf(c))
          if (!cFunding || cFunding !== bankFunding) continue
          const diff = Math.abs(epoch(c.occurred_at) - bankTime) / 1000
          if (diff <= DEDUPE_WINDOW_SECONDS && diff < bestDiff) {
            best = c; bestDiff = diff; bestBy = 'funding'; bestKey = bankFunding; bestDelta = 0
            bestPlatform = platformLabel(c.source)
          }
        }
      }
      // 第二轮：同金额 + 摘要/对手关键词 → 对应平台 + 时间窗（无尾号时兜底，绝不用金额容差）
      if (!best && textInfo) {
        for (const c of exact) {
          if (!textInfo.sources.some(s => String(c.source).toLowerCase() === s.toLowerCase())) continue
          const diff = Math.abs(epoch(c.occurred_at) - bankTime) / 1000
          if (diff <= DEDUPE_WINDOW_SECONDS && diff < bestDiff) {
            best = c; bestDiff = diff; bestBy = 'summary'; bestDelta = 0
            bestPlatform = textInfo.label
          }
        }
      }
      // 第三轮：仅同卡尾号强锚点下，允许红包抵扣造成的小额金额差（≤5 元且 ≤5%）
      // 只在精确金额没命中时才跑，且候选必须与银行同尾号，摘要兜底绝不参与。
      if (!best && bankFunding) {
        const capByRatio = Math.round(cents * TOLERANCE_MAX_RATIO)
        const tol = Math.min(AMOUNT_TOLERANCE_CENTS, capByRatio)
        for (const cCents of centsInRange(centsKeys, cents - tol, cents + tol)) {
          if (cCents === cents) continue // 精确桶已扫过
          for (const c of bucket.get(cCents) ?? []) {
            const cFunding = fundingKeyOf(c, rawOf(c))
            if (!cFunding || cFunding !== bankFunding) continue
            const diff = Math.abs(epoch(c.occurred_at) - bankTime) / 1000
            if (diff <= DEDUPE_WINDOW_SECONDS && diff < bestDiff) {
              best = c; bestDiff = diff; bestBy = 'funding-near'; bestKey = bankFunding
              bestDelta = cCents - cents; bestPlatform = platformLabel(c.source)
            }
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
      amountDeltaCents: bestBy === 'funding-near' ? bestDelta : undefined,
    }
    setMeta(db, bank, raw, newMeta)
    db.run("UPDATE ledger_entries SET direction='ignore', category='ignore', subcategory='' WHERE id = ?", [bank.id])
    const amountNote = bestDelta !== 0
      ? `，金额相差 ¥${(Math.abs(bestDelta) / 100).toFixed(2)}（红包/优惠抵扣）`
      : ''
    logChange(db, {
      action: 'cross_dedup', entry: bank,
      before: { direction: bank.direction, amount: Number(bank.amount), category: bank.category, subcategory: bank.subcategory },
      after: { direction: 'ignore', amount: Number(bank.amount), category: 'ignore', subcategory: '' },
      reason: `${bestPlatform}账单已有同金额交易（相差 ${Math.round(bestDiff)} 秒${bestBy !== 'summary' ? '，银行卡尾号一致' : ''}${amountNote}），银行流水为重复记录，忽略以免重复计入收支`,
      detail: JSON.stringify({ bankId: bank.id, platformId: best.id, platformSource: best.source, diffSeconds: Math.round(bestDiff), matchedBy: bestBy, fundingKey: bestKey, amountDeltaCents: bestBy === 'funding-near' ? bestDelta : undefined }),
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
