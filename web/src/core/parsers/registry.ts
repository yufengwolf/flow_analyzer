// 平台注册表 —— 唯一的事实来源。
// 新增平台：在 adapters/ 下加一个适配器文件，这里注册一行；
// 展示名、银行/平台归类、文本兜底识别也在这里维护，不再散落到各页面。

import type { Adapter } from './types'
import { alipayAdapter } from './adapters/alipay'
import { wechatAdapter } from './adapters/wechat'
import { jdAdapter } from './adapters/jd'
import { abcAdapter } from './adapters/abc'
import { icbcAdapter } from './adapters/icbc'

export const ADAPTERS: Adapter[] = [
  alipayAdapter,
  wechatAdapter,
  jdAdapter,
  abcAdapter,
  icbcAdapter,
]

export function adapterOf(key: string): Adapter | undefined {
  const v = String(key || '').toLowerCase()
  return ADAPTERS.find(a => a.key === v)
}

/** 历史库里可能存在中文 source，展示时统一归一 */
const SOURCE_ALIASES: Record<string, string> = {
  alipay: '支付宝', 支付宝: '支付宝',
  wechat: '微信', 微信: '微信',
  jd: '京东', 京东: '京东',
  douyin: '抖音', 抖音: '抖音',
  abc: '农业银行', 农业银行: '农业银行', abc银行: '农业银行',
  icbc: '工商银行', 工商银行: '工商银行', icbc银行: '工商银行',
}

export function sourceLabel(source: string, fallback = '-'): string {
  const v = String(source || '').toLowerCase()
  return SOURCE_ALIASES[v] || SOURCE_ALIASES[String(source || '')] || source || fallback
}

function inFamily(source: string, family: Adapter['family']): boolean {
  const v = String(source || '').toLowerCase()
  return ADAPTERS.some(a =>
    a.family === family && (a.key === v || a.label === source || `${a.key}银行` === v),
  )
}

export function isBankSource(source: string): boolean {
  return inFamily(source, 'bank')
}

export function isPlatformSource(source: string): boolean {
  // douyin 为历史 source：当前无解析器，但历史流水仍参与跨平台去重
  const v = String(source || '').toLowerCase()
  return inFamily(source, 'platform') || v === 'douyin' || source === '抖音'
}

/** 银行摘要里提到平台时的兜底识别（财付通=微信） */
export const PLATFORM_TEXT_HINTS: { re: RegExp; sources: string[]; label: string }[] = [
  { re: /支付宝/, sources: ['alipay', '支付宝'], label: '支付宝' },
  { re: /微信|财付通/, sources: ['wechat', '微信'], label: '微信' },
  { re: /抖音/, sources: ['douyin', '抖音'], label: '抖音' },
]
