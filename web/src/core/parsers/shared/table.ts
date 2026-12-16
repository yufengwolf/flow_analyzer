// 表格平台（微信/支付宝/京东…）通用匹配与行解析。
// 各平台的列映射写在 adapters/<key>.ts，新增平台不用改这里。

import type { FingerprintMode, ParsedRow, TableData } from '../types'
import { parseFundingFromPayment } from '../../funding'
import { computeFingerprint } from './fingerprint'
import { isRefundRow, mapDirection, normalize, parseAmount, parseDatetime, refundSnapshot, shouldIgnore } from './rules'

export interface TableSpec {
  key: string
  label: string
  required: string[]
  fields: Record<string, string[]>
  fingerprintMode: FingerprintMode
}

/** 宽松表头匹配：每个 required 都能在某列里找到 */
export function matchTable(spec: TableSpec, table: TableData | null): boolean {
  if (!table) return false
  const cols = table.columns.map(normalize).filter(Boolean)
  return spec.required.every(req => cols.some(col => col.includes(normalize(req))))
}

function rowMap(columns: string[], row: string[]): Record<string, string> {
  const m: Record<string, string> = {}
  for (let i = 0; i < columns.length; i++) {
    m[normalize(columns[i])] = i < row.length ? normalize(row[i]) : ''
  }
  return m
}

/** 精确优先，再子串匹配 */
function getField(mapped: Record<string, string>, names: string[]): string {
  for (const n of names) {
    const norm = normalize(n)
    if (mapped[norm]) return mapped[norm]
    for (const key of Object.keys(mapped)) {
      if (key.includes(norm) && mapped[key]) return mapped[key]
    }
  }
  return ''
}

export function parseTableRows(spec: TableSpec, table: TableData): ParsedRow[] {
  const out: ParsedRow[] = []
  for (const row of table.rows) {
    const mapped = rowMap(table.columns, row)
    const occurredAt = parseDatetime(getField(mapped, spec.fields.occurred))
    if (!occurredAt) continue
    const status = getField(mapped, spec.fields.status)
    const rawAmount = getField(mapped, spec.fields.amount)
    // 指纹仍用旧净额口径；全额快照的库内金额保留原值，便于查询追溯
    const fingerprintAmount = parseAmount(rawAmount, status)
    const snapshot = refundSnapshot(rawAmount, status)
    const amount = snapshot?.kind === 'full' ? snapshot.original : fingerprintAmount
    const direction = mapDirection(getField(mapped, spec.fields.rawDir))
    const description = getField(mapped, spec.fields.description)
    const rawCategory = getField(mapped, spec.fields.rawCategory)
    const finalDir = isRefundRow(status, description, rawCategory, amount)
      ? 'refund'
      : snapshot?.kind === 'full' || shouldIgnore(status, direction, amount)
        ? 'ignore'
        : direction
    const orderId = getField(mapped, spec.fields.orderId)
    const counterparty = getField(mapped, spec.fields.counterparty)
    const paymentMethod = getField(mapped, spec.fields.paymentMethod)
    const funding = parseFundingFromPayment(paymentMethod)
    const scope = normalize(table.meta?.scope || '')
    const fp = computeFingerprint({
      source: spec.key,
      order_id: orderId,
      occurred_at: occurredAt,
      amount: fingerprintAmount,
      counterparty,
      description,
      scope,
      raw_json: mapped,
    }, spec.fingerprintMode)
    const rawForDb = {
      ...mapped,
      __account_scope: scope,
      ...(funding ? { __funding_source: funding } : {}),
      ...(snapshot ? { __refund_snapshot: {
        original: snapshot.original, refunded: snapshot.refunded,
        kind: snapshot.kind, note: snapshot.note,
      } } : {}),
    }
    out.push({
      occurred_at: occurredAt,
      amount,
      direction: finalDir,
      source: spec.key,
      counterparty,
      description,
      raw_category: rawCategory,
      category: '',
      subcategory: '',
      payment_method: paymentMethod,
      status,
      order_id: orderId,
      funding_source: funding,
      raw_json: rawForDb,
      fingerprint: () => fp,
    })
  }
  return out
}
