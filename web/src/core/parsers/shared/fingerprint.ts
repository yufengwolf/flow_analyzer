// 指纹 v3：账户身份参与哈希，避免不同账号的同内容交易互相去重。
// 同一平台多行同订单（京东商品/分期、银行重复日志号）仍按整行区分。
// 使用哪种模式由适配器的 fingerprintMode 声明，核心不认识具体平台。

import crypto from 'crypto-js'
import type { FingerprintMode } from '../types'
import { normalize } from './rules'

export interface FingerprintInput {
  source: string
  order_id: string
  occurred_at: string
  amount: number
  counterparty: string
  description: string
  raw_json: Record<string, unknown>
  /** 账户身份（户名|账号），跨账号隔离；不进 canonicalRaw，避免受表格列差异影响 */
  scope?: string
}

/** 归一化 raw_json：按 key 排序、排除内部对账字段（__ 前缀） */
export function canonicalRaw(raw: Record<string, unknown>): string {
  return JSON.stringify(
    Object.keys(raw || {})
      .filter(k => !k.startsWith('__'))
      .sort()
      .map(k => [normalize(k), normalize(raw[k])]),
  )
}

export function computeFingerprint(input: FingerprintInput, mode: FingerprintMode = 'auto'): string {
  const source = normalize(input.source)
  const scope = normalize(input.scope)
  const orderId = normalize(input.order_id)
  const rowHash = () => crypto.SHA256(`v3|${source}|${scope}|${orderId}|${canonicalRaw(input.raw_json)}`).toString()
  if (mode === 'row') return rowHash()
  if (mode === 'order' && orderId) {
    return crypto.SHA256(
      `v3|${source}|${scope}|${orderId}|${(Number(input.amount) || 0).toFixed(2)}|${normalize(input.occurred_at)}|${normalize(input.counterparty)}|${normalize(input.description)}`,
    ).toString()
  }
  if (mode === 'order') return rowHash()
  return orderId
    ? crypto.SHA256(
        `v3|${source}|${scope}|${orderId}|${(Number(input.amount) || 0).toFixed(2)}|${normalize(input.occurred_at)}|${normalize(input.counterparty)}|${normalize(input.description)}`,
      ).toString()
    : rowHash()
}
