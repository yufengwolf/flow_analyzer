// 内部转账配对归一化 —— 解决银行把「支付渠道」写成对方户名的问题。
//
// 典型样本：工行 2025-03-30 沈许燕账户转出 50,000，PDF 对方户名写「银联转账（云闪付）」；
// 对面徐栋良账户同金额、相差 1 秒的入账，对方户名写「沈许燕」并已被家庭名单忽略。
// 解析器读原文没错，错在两侧没有被认作同一笔内部往来：一侧忽略、一侧仍计支出。
//
// 规则：银行流水 + 金额分位相同 + 时间差 ≤90s + 原始收/支方向相反 + 一侧对方名命中家庭名单。
// 命中后把渠道型对方名归一为家庭成员，两侧统一 ignore，写处理记录，支持撤销。
// 不能全局替换「银联转账（云闪付）」：真实云闪付小额消费也用这个名字。

import { getDB } from './storage'
import { logChange } from './audit'
import { isBankSource } from './parsers/registry'
import { normalize } from './parsers/shared/rules'
import type { LedgerEntry } from './types'

export const INTERNAL_TRANSFER_WINDOW_SECONDS = 90

interface InternalTransferMeta {
  applied: true
  partnerId: number
  familyName: string
  diffSeconds: number
  counterpartyChanged: boolean
  directionChanged: boolean
  original: {
    direction: string
    category: string
    subcategory: string
    counterparty: string
    rawCounterparty: string
  }
  restored?: boolean
}

export interface InternalTransferDetail {
  rowId: number
  partnerId: number
  familyName: string
  amount: number
  diffSeconds: number
  normalized: boolean
  ignored: boolean
}

export interface InternalTransferResult {
  scanned: number
  matched: number
  normalized: number
  ignored: number
  totalAmount: number
  details: InternalTransferDetail[]
}

function rawOf(entry: LedgerEntry): Record<string, unknown> {
  try {
    const p = JSON.parse(entry.raw_json || '{}')
    return p && typeof p === 'object' && !Array.isArray(p) ? p : {}
  } catch { return {} }
}

function familyAliases(name: string): string[] {
  const full = normalize(name)
  if (!full) return []
  const inside = full.match(/\(([^()]+)\)/)?.[1]?.trim() || ''
  return inside && inside !== full ? [full, normalize(inside)] : [full]
}

/** 返回对方栏里实际命中的家人写法，而不是家庭名单里的完整别名，避免「沈许燕」被改成「秋宝妈咪(沈许燕)」 */
function familyNameOf(counterparty: string, aliases: Map<string, string>): string | null {
  const key = normalize(counterparty)
  return aliases.get(key) ?? null
}

/** 用原始带符号金额判断方向：ignore 行也保留着原始 +/-，比当前 direction 可靠 */
function signedDirection(entry: LedgerEntry, raw: Record<string, unknown>): 'income' | 'expense' | null {
  for (const key of ['收入/支出金额', '交易金额', '金额', '发生额']) {
    const text = String(raw[key] ?? '').replace(/[,¥￥\s]/g, '')
    const m = text.match(/^([+-]?)(\d+(?:\.\d+)?)$/)
    if (m) return m[1] === '-' ? 'expense' : 'income'
  }
  if (entry.direction === 'income') return 'income'
  if (entry.direction === 'expense' || entry.direction === 'refund') return 'expense'
  return null
}

function epoch(s: string): number {
  const t = Date.parse(String(s || '').replace(' ', 'T'))
  return Number.isFinite(t) ? t : NaN
}

function metaOf(entry: LedgerEntry): InternalTransferMeta | null {
  const raw = rawOf(entry)
  const m = raw.__internal_transfer as InternalTransferMeta | undefined
  return m?.applied ? m : null
}

function isTouched(entry: LedgerEntry): boolean {
  // 归一过或用户撤销过的行都不再自动配对，尊重人工决定
  return !!metaOf(entry)
}

function cents(entry: LedgerEntry): number {
  return Math.round(Number(entry.amount) * 100)
}

/**
 * 对全部流水做内部转账配对（幂等，可撤销）。
 */
export async function reconcileInternalTransfers(): Promise<InternalTransferResult> {
  const db = await getDB()
  const all = db.exec('SELECT * FROM ledger_entries') as LedgerEntry[]
  const familyRows = db.exec('SELECT name FROM family_accounts') as { name: string }[]
  const result: InternalTransferResult = { scanned: 0, matched: 0, normalized: 0, ignored: 0, totalAmount: 0, details: [] }

  const aliases = new Map<string, string>()
  for (const f of familyRows) {
    for (const alias of familyAliases(f.name || '')) {
      if (!aliases.has(alias)) aliases.set(alias, alias)
    }
  }

  const banks = all.filter(e => isBankSource(e.source) && !isTouched(e))
  const familySide = banks.filter(e => !!familyNameOf(e.counterparty, aliases))
  const otherSide = banks.filter(e => !familyNameOf(e.counterparty, aliases))
  if (!familySide.length || !otherSide.length) return result

  const byAmount = new Map<number, LedgerEntry[]>()
  for (const e of otherSide) {
    const k = cents(e)
    const arr = byAmount.get(k) ?? []
    arr.push(e)
    byAmount.set(k, arr)
  }

  const used = new Set<number>()
  for (const familyEntry of familySide) {
    if (used.has(familyEntry.id)) continue
    const familyName = familyNameOf(familyEntry.counterparty, aliases)!
    const familyRaw = rawOf(familyEntry)
    const familyDir = signedDirection(familyEntry, familyRaw)
    const familyTime = epoch(familyEntry.occurred_at)
    if (!familyDir || !Number.isFinite(familyTime)) continue

    let best: LedgerEntry | null = null
    let bestDiff = Infinity
    for (const other of byAmount.get(cents(familyEntry)) ?? []) {
      if (used.has(other.id)) continue
      const otherDir = signedDirection(other, rawOf(other))
      if (!otherDir || otherDir === familyDir) continue
      const diff = Math.abs(epoch(other.occurred_at) - familyTime) / 1000
      if (diff <= INTERNAL_TRANSFER_WINDOW_SECONDS && diff < bestDiff) { best = other; bestDiff = diff }
    }
    if (!best) continue
    used.add(familyEntry.id)
    used.add(best.id)
    result.scanned++
    result.matched++
    result.totalAmount += Number(best.amount)

    const otherRaw = rawOf(best)
    const originalCounterparty = String(best.counterparty || '')
    const originalRawCounterparty = String(otherRaw['对方户名'] ?? '')
    const counterpartyChanged = originalCounterparty !== familyName
    const directionChanged = best.direction !== 'ignore'
    const otherBefore = {
      direction: best.direction, category: best.category, subcategory: best.subcategory,
      counterparty: originalCounterparty,
    }
    const familyBefore = {
      direction: familyEntry.direction, category: familyEntry.category, subcategory: familyEntry.subcategory,
      counterparty: familyEntry.counterparty,
    }

    if (counterpartyChanged) {
      best.counterparty = familyName
      otherRaw['对方户名'] = familyName
      best.raw_json = JSON.stringify(otherRaw)
      result.normalized++
    }
    // 指纹保持原值：字段归一后重导原账单仍应命中旧指纹，而不是再插一条。
    const commonMeta = {
      applied: true as const,
      partnerId: best.id,
      familyName,
      diffSeconds: Math.round(bestDiff),
      counterpartyChanged,
      directionChanged,
    }
    const familyMeta: InternalTransferMeta = {
      ...commonMeta,
      partnerId: best.id,
      counterpartyChanged: false,
      directionChanged: familyEntry.direction !== 'ignore',
      original: {
        direction: familyEntry.direction,
        category: familyEntry.category,
        subcategory: familyEntry.subcategory,
        counterparty: familyEntry.counterparty,
        rawCounterparty: String(familyRaw['对方户名'] ?? ''),
      },
    }
    const otherMeta: InternalTransferMeta = {
      ...commonMeta,
      partnerId: familyEntry.id,
      original: {
        direction: best.direction,
        category: best.category,
        subcategory: best.subcategory,
        counterparty: originalCounterparty,
        rawCounterparty: originalRawCounterparty,
      },
    }
    familyRaw.__internal_transfer = familyMeta
    familyEntry.raw_json = JSON.stringify(familyRaw)
    otherRaw.__internal_transfer = otherMeta
    best.raw_json = JSON.stringify(otherRaw)

    const reason = `${tInternalTransferReason(familyName, Math.round(bestDiff))}`
    const targets: { row: LedgerEntry; before: typeof familyBefore; partnerId: number }[] = [
      { row: familyEntry, before: familyBefore, partnerId: best.id },
      { row: best, before: otherBefore, partnerId: familyEntry.id },
    ]
    for (const { row, before, partnerId } of targets) {
      if (row.direction !== 'ignore') result.ignored++
      db.run(
        'UPDATE ledger_entries SET direction=?, category=?, subcategory=?, counterparty=?, raw_json=? WHERE id=?',
        ['ignore', 'ignore', '', row.counterparty, row.raw_json, row.id],
      )
      logChange(db, {
        action: 'internal_transfer',
        entry: row,
        before: {
          direction: before.direction, amount: Number(row.amount), category: before.category,
          subcategory: before.subcategory,
        },
        after: {
          direction: 'ignore', amount: Number(row.amount), category: 'ignore',
          subcategory: '',
        },
        reason,
        detail: JSON.stringify({ rowId: row.id, partnerId, matchedBy: 'amount+time+family', counterpartyBefore: before.counterparty, counterpartyAfter: row.counterparty }),
      })
    }
    result.details.push({
      rowId: best.id, partnerId: familyEntry.id, familyName, amount: Number(best.amount),
      diffSeconds: Math.round(bestDiff), normalized: counterpartyChanged, ignored: directionChanged,
    })
  }

  if (result.matched) await db.save()
  return result
}

function tInternalTransferReason(familyName: string, diffSeconds: number): string {
  return `与${familyName}的内部转账已配对（相差 ${diffSeconds} 秒），渠道对方名归一并统一忽略，不计收支`
}

/** 撤销一笔内部转账归一，恢复原始对方户名与方向 */
export async function restoreInternalTransfer(id: number): Promise<boolean> {
  const db = await getDB()
  const found = db.exec('SELECT * FROM ledger_entries WHERE id = ?', [id]) as LedgerEntry[]
  if (!found.length) return false
  const row = found[0]
  const meta = metaOf(row)
  if (!meta || meta.restored) return false
  const raw = rawOf(row)
  const o = meta.original
  if (o.rawCounterparty) raw['对方户名'] = o.rawCounterparty
  else delete raw['对方户名']
  raw.__internal_transfer = { ...meta, restored: true }
  db.run(
    'UPDATE ledger_entries SET direction=?, category=?, subcategory=?, counterparty=?, raw_json=? WHERE id=?',
    [o.direction, o.category, o.subcategory, o.counterparty, JSON.stringify(raw), id],
  )
  logChange(db, {
    action: 'internal_transfer_restore',
    entry: row,
    before: { direction: row.direction, amount: Number(row.amount), category: row.category, subcategory: row.subcategory },
    after: { direction: o.direction, amount: Number(row.amount), category: o.category, subcategory: o.subcategory },
    reason: '撤销内部转账配对，恢复银行原始对方户名与方向',
    detail: JSON.stringify({ rowId: id, partnerId: meta.partnerId, counterpartyBefore: row.counterparty, counterpartyAfter: o.counterparty }),
  })
  await db.save()
  return true
}

export function internalTransferMetaOf(entry: LedgerEntry): InternalTransferMeta | null {
  const meta = metaOf(entry)
  return meta && !meta.restored ? meta : null
}
