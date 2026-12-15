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
//   1. 银行侧 source='abc' 的 expense/ignore 行参与；平台侧 alipay/wechat/douyin 的 expense 行参与。
//   2. 优先按 funding_key(银行:尾号) + 金额(分) + 时间窗(±90s) 匹配；
//      无尾号时回退「摘要命中平台关键词 + 金额 + 时间窗」。
//   3. 平台侧优先保留（信息更全、有订单号和分类），把银行侧那笔标记为重复忽略。
//   4. 幂等：被忽略的银行行写 raw_json.__cross_dedup，重复执行不二次处理。
//   5. 可撤销：restoreCrossDedup(id) 恢复银行行为原方向并写 restored 标记，不再自动命中。

import { getDB, type FlowDB } from './storage'
import { logChange } from './audit'
import { fundingKey, type FundingSource } from './funding'
import type { LedgerEntry } from './types'

// 摘要/对手/附文关键词 → 平台侧 source（含财付通=微信）。兼容中文历史 source。
const PLATFORM_BY_TEXT: { re: RegExp; sources: string[]; label: string }[] = [
  { re: /支付宝/, sources: ['alipay', '支付宝'], label: '支付宝' },
  { re: /微信|财付通/, sources: ['wechat', '微信'], label: '微信' },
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

function epoch(s: string): number {
  const t = Date.parse(String(s || '').replace(' ', 'T'))
  return Number.isFinite(t) ? t : NaN
}

function isBankSource(s: string): boolean {
  const v = String(s || '').toLowerCase()
  return v === 'abc' || v === '农业银行' || v === 'abc银行'
    || v === 'icbc' || v === '工商银行' || v === 'icbc银行'
}

function isPlatformSource(s: string): boolean {
  const v = String(s || '').toLowerCase()
  return ['alipay', '支付宝', 'wechat', '微信', 'douyin', '抖音', 'jd', '京东'].includes(v)
}

/** 银行行里参与文本兜底的字段：摘要 + 对手 + 附言 + 描述 */
function bankText(e: LedgerEntry, raw: Record<string, unknown>): string {
  return [raw['交易摘要'], raw['对手信息'], raw['交易附言'], e.counterparty, e.description, e.raw_category, e.status]
    .map(v => String(v ?? '')).join(' ')
}

function platformOfText(text: string): { sources: string[]; label: string } | null {
  for (const p of PLATFORM_BY_TEXT) if (p.re.test(text)) return { sources: p.sources, label: p.label }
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

  // 平台侧候选分桶：expense、金额>0、时间可解析。按「分位金额」分桶加速匹配。
  const bucket = new Map<number, LedgerEntry[]>()
  for (const e of all) {
    if (e.direction !== 'expense' || !(Number(e.amount) > 0) || !isPlatformSource(e.source)) continue
    const cents = Math.round(Number(e.amount) * 100)
    const arr = bucket.get(cents) ?? []
    arr.push(e)
    bucket.set(cents, arr)
  }

  const banks = all.filter(e => isBankSource(e.source) && (e.direction === 'expense' || e.direction === 'ignore'))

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
      reason: `${bestPlatform}账单已有同金额交易（相差 ${Math.round(bestDiff)} 秒${bestBy === 'funding' ? '，银行卡尾号一致' : ''}），银行扣款为重复记录，忽略以免重复计入支出`,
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
  const v = String(source || '').toLowerCase()
  if (v === 'alipay' || v === '支付宝') return '支付宝'
  if (v === 'wechat' || v === '微信') return '微信'
  if (v === 'douyin' || v === '抖音') return '抖音'
  if (v === 'jd' || v === '京东') return '京东'
  return '平台'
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
