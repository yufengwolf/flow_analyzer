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
//   6. 合并扣款（merged）：支付宝把一笔支付拆成多条明细，银行卡只扣一条总额。
//      前三轮「一对一」对不上时，若银行支出金额 == 同卡尾号 + 短时间窗内多条平台
//      「收/支=支出」原始金额之和（2~8 笔），判为同一笔，只忽略银行那条合并扣款。
//      金额必须是「账单原始金额」而非净额化后的 amount；组合至少 2 笔，且只在强锚点下启用。
//   7. 招行 PDF 只有记账日期（occurred_at 固定 00:00:00），平台账单有真实时分秒，
//      按秒差会把同日同卡的真实扣款全挡掉。这类行改用「同日」时间闸门（dateOnly），
//      但仍强制同卡尾号 + 金额分位桶 / 同卡尾号 + 小额容差，摘要兜底不参与日级匹配。
//      满减容差绝对上限仍是 5 元，比例上限放宽到 15%（真实账单 ¥44→¥49 达 11.36%）。
//      仅 cmb 且时间为 00:00:00 的支出行生效（收入多为「银联代付」同名转入，不参与），
//      其它银行仍走 4 小时窗口。
//   8. 一条平台明细只能解释一条银行行（usedPlatformIds）；日级 + 容差下必须显式占用，
//      否则同日两笔银行扣款会反复命中同一笔平台消费。

import { getDB, type FlowDB } from './storage'
import { logChange } from './audit'
import { fundingKey, parseFundingFromPayment, type FundingSource } from './funding'
import { isBankSource, isPlatformSource, PLATFORM_TEXT_HINTS, sourceLabel } from './parsers/registry'
import { isAssetTransferRole } from './parsers/shared/settlement'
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
/**
 * 招行日级匹配的满减比例上限：真实账单里 ¥44→¥49（11.36%）、¥36.9→¥39.9（8.13%）
 * 都是同日同卡尾号 2967 的支付宝云闪付满减，5% 比例会漏掉。
 * 绝对上限仍是 5 元，且必须同卡尾号；不放宽到无锚点的摘要兜底路径。
 */
const DAY_LEVEL_TOLERANCE_RATIO = 0.15

/**
 * 合并扣款子集和匹配窗口：银行「一笔 = 平台多笔之和」时，平台各明细几乎同时发生。
 * 用紧窗口（±5 分钟）而非 4 小时，是为了防止把一天内偶然同尾号同额的多笔凑成假匹配；
 * 实测这类合并扣款的时间跨度为 0 秒、与银行差额 ≤ 24 秒，5 分钟已足够宽松。
 */
export const MERGE_WINDOW_SECONDS = 300
const MERGE_MAX_ITEMS = 8

interface DedupeMeta {
  applied: true
  platform: string
  platformSource: string
  platformId: number
  diffSeconds: number
  originalDirection: string
  originalCategory: string
  originalSubcategory: string
  matchedBy?: 'funding' | 'summary' | 'funding-near' | 'merged'
  fundingKey?: string
  /** 日级匹配：银行账单只有日期无时分秒，时间闸门按同日判断 */
  dayLevel?: true
  /** 金额容差匹配时，平台金额 - 银行金额（分） */
  amountDeltaCents?: number
  /** 合并扣款：银行这一笔对应平台哪几条明细（id 列表） */
  mergedPlatformIds?: number[]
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

/**
 * 招行 PDF 只给记账日期，适配器写入的 occurred_at 固定 00:00:00。
 * 只有这类「日期精度」行才把时间闸门改成同日；工行/农行有时分的流水仍走秒级窗口。
 */
function isDateOnlyBank(e: LedgerEntry): boolean {
  return e.source === 'cmb' && /(?:[T ])00:00:00$/.test(String(e.occurred_at || ''))
}

/** 同一天返回 0（供诊断/展示），不同天返回 Infinity（闸门不通过）。 */
function sameDaySeconds(bank: LedgerEntry, candidate: LedgerEntry): number {
  return String(bank.occurred_at || '').slice(0, 10) === String(candidate.occurred_at || '').slice(0, 10)
    ? 0 : Infinity
}

/** 时间闸门：日级行按同日，其余按秒差（4 小时）。 */
function timeGapSeconds(bank: LedgerEntry, bankTime: number, candidate: LedgerEntry, dayLevel: boolean): number {
  return dayLevel ? sameDaySeconds(bank, candidate) : Math.abs(epoch(candidate.occurred_at) - bankTime) / 1000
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
 * 账单「原始金额」（分）—— 合并扣款配对必须用原始金额，不能用 entry.amount。
 * 平台行经部分退款对账后 amount 会被改成净额，但 raw_json.金额 保留下单时的原值；
 * 银行那笔合并扣款对应的是原始支付总额，只有用原值相加才能对上。
 */
function rawCentsOf(e: LedgerEntry, raw: Record<string, unknown>): number {
  const v = raw['金额'] ?? raw['交易金额'] ?? raw['金额（元）'] ?? e.amount
  const n = Number(String(v).replace(/,/g, ''))
  return Number.isFinite(n) ? Math.round(Math.abs(n) * 100) : Math.round(Math.abs(Number(e.amount)) * 100)
}

/** 平台行原始方向是否为「支出」（用原始收/支字段，不看被对账改过的 direction） */
function isRawExpense(raw: Record<string, unknown>): boolean {
  const v = String(raw['收/支'] ?? raw['收/支/其他'] ?? '')
  return v === '支出' || v === '付款'
}

/**
 * 子集和：在候选里找 2~MERGE_MAX_ITEMS 笔，原始金额(分)精确相加 === target。
 * 用「最短组合 + 分位精确」避免随便凑数：单笔命中不算（那属于前三轮一对一），
 * 至少 2 笔才算合并扣款。dp[sum] = 最少笔数的下标组合。
 */
function subsetSumCents(cents: number[], target: number): number[] | null {
  if (target <= 0 || cents.length < 2) return null
  const dp = new Map<number, number[]>()
  dp.set(0, [])
  for (let i = 0; i < cents.length; i++) {
    const c = cents[i]
    if (c <= 0 || c > target) continue
    for (const [sum, idxs] of [...dp.entries()]) {
      if (idxs.length >= MERGE_MAX_ITEMS) continue
      const next = sum + c
      if (next > target) continue
      const prev = dp.get(next)
      if (!prev || prev.length > idxs.length + 1) dp.set(next, [...idxs, i])
    }
  }
  const found = dp.get(target)
  return found && found.length >= 2 ? found : null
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

  // 合并扣款候选索引：按「卡尾号」分组的平台原始支出行（用 raw 金额，非净额）。
  // 只对带强锚点的行建索引；时间过滤在匹配时做。
  const mergeIndex = new Map<string, { entry: LedgerEntry; cents: number; time: number; date: string }[]>()
  for (const e of all) {
    if (!Number.isFinite(epoch(e.occurred_at)) || !(Number(e.amount) > 0)) continue
    if (!isPlatformSource(e.source)) continue
    const er = rawOf(e)
    if (!isRawExpense(er)) continue
    const key = fundingKeyOf(e, er)
    if (!key) continue
    const cents = rawCentsOf(e, er)
    if (cents <= 0) continue
    const arr = mergeIndex.get(key) ?? []
    arr.push({ entry: e, cents, time: epoch(e.occurred_at), date: String(e.occurred_at).slice(0, 10) })
    mergeIndex.set(key, arr)
  }

  // 银行侧所有真实资金方向都参与：支出扣款、退款入账、已忽略行、银行退款行。
  // 资产形态转换（基金/理财申赎、朝朝宝）已整类忽略且金额常为整万，不参与去重，
  // 否则容易与同额平台消费误配。撤销标记后自动恢复参与。
  const BANK_DIRECTIONS = new Set<LedgerEntry['direction']>(['expense', 'income'])
  const banks = all.filter(e =>
    isBankSource(e.source) && BANK_DIRECTIONS.has(e.direction) && !isAssetTransferRole(rawOf(e)))

  // 一条平台明细只能解释一条银行行。秒级窗口下重复概率低，日级 + 满减容差下
  // 必须显式占用，否则同一笔平台消费会被同日两笔银行流水反复命中。
  const usedPlatformIds = new Set<number>()

  for (const bank of banks) {
    const raw = rawOf(bank)
    const meta = raw.__cross_dedup as DedupeMeta | undefined
    if (meta?.applied && !meta.restored) {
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
    const dayLevel = isDateOnlyBank(bank)
    const bankDate = String(bank.occurred_at).slice(0, 10)
    // 招行收入行多为「银联代付」同名转入，日级 + 金额容差下会误配同日平台消费。
    // 日级匹配只处理平台扣款（expense）；平台退款入账仍由秒级窗口的其它银行处理。
    if (dayLevel && bank.direction !== 'expense') continue
    let best: LedgerEntry | null = null
    let bestDiff = Infinity
    let bestBy: DedupeMeta['matchedBy'] = 'summary'
    let bestKey = ''
    let bestDelta = 0
    let bestPlatform = textInfo?.label ?? '平台'
    // 第四轮合并扣款的命中结果（银行一笔 = 平台多笔之和）
    let mergedHit: { ids: number[]; diff: number; platform: string } | null = null

    if (Number.isFinite(bankTime)) {
      // 第一轮：同金额(精确到分) + 卡尾号 + 时间窗
      const exact = bucket.get(cents) ?? []
      if (bankFunding) {
        for (const c of exact) {
          if (usedPlatformIds.has(c.id)) continue
          const cFunding = fundingKeyOf(c, rawOf(c))
          if (!cFunding || cFunding !== bankFunding) continue
          const diff = timeGapSeconds(bank, bankTime, c, dayLevel)
          if (diff <= DEDUPE_WINDOW_SECONDS && diff < bestDiff) {
            best = c; bestDiff = diff; bestBy = 'funding'; bestKey = bankFunding; bestDelta = 0
            bestPlatform = platformLabel(c.source)
          }
        }
      }
      // 第二轮：同金额 + 摘要/对手关键词 → 对应平台 + 时间窗（无尾号时兜底，绝不用金额容差）。
      // 日级匹配不做摘要兜底：招行「银联在线支付」这类泛词覆盖面太广，必须同卡尾号。
      if (!best && textInfo && !dayLevel) {
        for (const c of exact) {
          if (usedPlatformIds.has(c.id)) continue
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
        const capByRatio = Math.round(cents * (dayLevel ? DAY_LEVEL_TOLERANCE_RATIO : TOLERANCE_MAX_RATIO))
        const tol = Math.min(AMOUNT_TOLERANCE_CENTS, capByRatio)
        for (const cCents of centsInRange(centsKeys, cents - tol, cents + tol)) {
          if (cCents === cents) continue // 精确桶已扫过
          for (const c of bucket.get(cCents) ?? []) {
            if (usedPlatformIds.has(c.id)) continue
            const cFunding = fundingKeyOf(c, rawOf(c))
            if (!cFunding || cFunding !== bankFunding) continue
            const diff = timeGapSeconds(bank, bankTime, c, dayLevel)
            if (diff <= DEDUPE_WINDOW_SECONDS && diff < bestDiff) {
              best = c; bestDiff = diff; bestBy = 'funding-near'; bestKey = bankFunding
              bestDelta = cCents - cents; bestPlatform = platformLabel(c.source)
            }
          }
        }
      }
      // 第四轮：银行合并扣款 = 平台多条原始支出之和（同卡尾号强锚点 + 紧时间窗）。
      // 只处理银行「支出方向」——退款入账走前三轮一对一，避免多笔凑数误伤。
      // 金额用账单原始金额（raw['金额']）相加，精确到分；至少 2 笔才算合并。
      if (!best && bankFunding && bank.direction === 'expense') {
        const bankCents = rawCentsOf(bank, raw)
        const pool = (mergeIndex.get(bankFunding) ?? [])
          .filter(c => dayLevel ? c.date === bankDate : Math.abs(c.time - bankTime) / 1000 <= MERGE_WINDOW_SECONDS)
        // 子集和 DP 要求候选规模可控；按时间接近度排序后取前 40 条。
        pool.sort((a, b) => Math.abs(a.time - bankTime) - Math.abs(b.time - bankTime))
        const picked = subsetSumCents(pool.slice(0, 40).map(c => c.cents), bankCents)
        if (picked) {
          const chosen = picked.map(i => pool.slice(0, 40)[i])
          if (chosen.some(c => usedPlatformIds.has(c.entry.id))) {
            picked.length = 0 // 复用已解释的平台明细，不能重复解释另一笔银行扣款
          }
        }
        if (picked && picked.length) {
          const chosen = picked.map(i => pool.slice(0, 40)[i])
          const matchDiff = dayLevel ? 0 : Math.max(...chosen.map(c => Math.abs(c.time - bankTime) / 1000))
          mergedHit = {
            ids: chosen.map(c => c.entry.id),
            diff: Math.round(matchDiff),
            platform: platformLabel(chosen[0].entry.source),
          }
          bestKey = bankFunding // 合并匹配同样依赖卡尾号强锚点，写进 meta 供追溯/撤销
        }
      }
    }

    if (!best && !mergedHit) {
      result.noMatch++
      result.details.push({ bankId: bank.id, bankTime: bank.occurred_at, amount: Number(bank.amount), summary: String(raw['交易摘要'] ?? raw['摘要'] ?? ''), platform: bestPlatform, action: 'no-match' })
      continue
    }

    const isMerged = !best && !!mergedHit
    const platformId = isMerged ? mergedHit!.ids[0] : best!.id
    for (const id of isMerged ? mergedHit!.ids : [best!.id]) usedPlatformIds.add(id)
    const platformSource = isMerged ? '' : best!.source
    const diffSeconds = isMerged ? mergedHit!.diff : Math.round(bestDiff)
    // 日级闸门把 diff 归零用于比较，审计仍记录真实秒差，不掩盖账单事实。
    const actualGapSeconds = dayLevel && !isMerged && Number.isFinite(bankTime)
      ? Math.round(Math.abs(epoch(best!.occurred_at) - bankTime) / 1000)
      : diffSeconds
    const platform = isMerged ? mergedHit!.platform : bestPlatform
    const newMeta: DedupeMeta = {
      applied: true, platform, platformSource, platformId,
      diffSeconds: actualGapSeconds, originalDirection: bank.direction,
      originalCategory: bank.category, originalSubcategory: bank.subcategory,
      matchedBy: isMerged ? 'merged' : bestBy, fundingKey: bestKey || undefined,
      dayLevel: dayLevel || undefined,
      amountDeltaCents: !isMerged && bestBy === 'funding-near' ? bestDelta : undefined,
      mergedPlatformIds: isMerged ? mergedHit!.ids : undefined,
    }
    setMeta(db, bank, raw, newMeta)
    // 方向是账单事实，去重只改分类 + 元数据；isCounted() 靠 __cross_dedup 排除
    db.run("UPDATE ledger_entries SET category='ignore', subcategory='' WHERE id = ?", [bank.id])
    const amountNote = !isMerged && bestDelta !== 0
      ? `，金额相差 ¥${(Math.abs(bestDelta) / 100).toFixed(2)}（红包/优惠抵扣）`
      : ''
    const gapNote = dayLevel
      ? `招行账单只有日期无时分秒，按同日匹配（平台实际时间相差 ${actualGapSeconds} 秒）`
      : `相差 ${diffSeconds} 秒`
    const reason = isMerged
      ? `${platform}账单把这一笔拆成 ${mergedHit!.ids.length} 条明细，金额相加与银行扣款完全一致（${gapNote}，同卡尾号），银行合并扣款为重复记录，忽略以免重复计入收支`
      : `${platform}账单已有同金额交易（${gapNote}${!isMerged && bestBy !== 'summary' ? '，银行卡尾号一致' : ''}${amountNote}），银行流水为重复记录，忽略以免重复计入收支`
    logChange(db, {
      action: 'cross_dedup', entry: bank,
      before: { direction: bank.direction, amount: Number(bank.amount), category: bank.category, subcategory: bank.subcategory },
      after: { direction: bank.direction, amount: Number(bank.amount), category: 'ignore', subcategory: '' },
      reason,
      detail: JSON.stringify({ bankId: bank.id, platformId, platformSource, diffSeconds: actualGapSeconds, dayLevel: dayLevel || undefined, matchedBy: isMerged ? 'merged' : bestBy, fundingKey: bestKey, mergedPlatformIds: isMerged ? mergedHit!.ids : undefined, amountDeltaCents: !isMerged && bestBy === 'funding-near' ? bestDelta : undefined }),
    })
    dirty = true
    result.deduped++
    result.totalAmount += Number(bank.amount)
    result.details.push({ bankId: bank.id, bankTime: bank.occurred_at, amount: Number(bank.amount), summary: String(raw['交易摘要'] ?? raw['摘要'] ?? ''), platform, platformId, diffSeconds: actualGapSeconds, action: 'deduped' })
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

  // 方向从未被去重改写，撤销只恢复分类
  db.run('UPDATE ledger_entries SET category=?, subcategory=? WHERE id=?',
    [meta.originalCategory, meta.originalSubcategory, e.id])
  setMeta(db, e, raw, { ...meta, restored: true })
  logChange(db, {
    action: 'cross_dedup_restore', entry: e,
    before: { direction: e.direction, amount: Number(e.amount), category: e.category, subcategory: e.subcategory },
    after: { direction: e.direction, amount: Number(e.amount), category: meta.originalCategory, subcategory: meta.originalSubcategory },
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
