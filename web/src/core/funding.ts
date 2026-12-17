// 资金来源识别 —— 从「支付方式 / 收付款方式 / 银行账户」提取银行与卡尾号。
// 用途：银行账单与平台账单的「接头锚点」。同一张卡、同一金额、时间相近 → 判定同一笔。
//
// 实测依据（用户账单）：
//   微信「支付方式」= 农业银行储蓄卡(8273)
//   支付宝「收/付款方式」= 工商银行储蓄卡(5600) / 农业银行信用卡(0991)&红包 / 云闪付-招商银行(3197)
//   农行 PDF「账户」= 6228480379464678273 → 尾号 8273
// 零钱 / 余额 / 余额宝 / 花呗 / 立减金 等虚拟账户不产出尾号，不参与接头。

export interface FundingSource {
  bank: string        // 归一化银行 key：abc / icbc / ccb / boc / comm / pab / cmb ...
  bankLabel: string   // 展示名：农业银行 / 工商银行 ...
  tail: string        // 卡尾号（4-6 位）；虚拟账户为空
  raw: string         // 原始文本
}

/** 银行别名 → { key, label }。顺序无关，按 includes 命中最长者更稳，这里先列全名再列简称。 */
const BANKS: { pattern: RegExp; key: string; label: string }[] = [
  { pattern: /农业银行|农行|ABC/, key: 'abc', label: '农业银行' },
  { pattern: /工商银行|工行|ICBC/, key: 'icbc', label: '工商银行' },
  { pattern: /建设银行|建行|CCB/, key: 'ccb', label: '建设银行' },
  { pattern: /中国银行|中行|BOC/, key: 'boc', label: '中国银行' },
  { pattern: /交通银行|交行|COMM/, key: 'comm', label: '交通银行' },
  { pattern: /招商银行|招行|CMB/, key: 'cmb', label: '招商银行' },
  { pattern: /邮政储蓄|邮储|PSBC/, key: 'psbc', label: '邮储银行' },
  { pattern: /平安银行|平安|PAB/, key: 'pab', label: '平安银行' },
  { pattern: /浦发银行|浦发|SPDB/, key: 'spdb', label: '浦发银行' },
  { pattern: /中信银行|中信|CITIC/, key: 'citic', label: '中信银行' },
  { pattern: /民生银行|民生|CMBC/, key: 'cmbc', label: '民生银行' },
  { pattern: /光大银行|光大|CEBB/, key: 'cebb', label: '光大银行' },
  { pattern: /兴业银行|兴业|CIB/, key: 'cib', label: '兴业银行' },
  { pattern: /广发银行|广发|CGB/, key: 'cgb', label: '广发银行' },
  { pattern: /华夏银行|华夏|HXB/, key: 'hxb', label: '华夏银行' },
]

function bankOf(text: string): { key: string; label: string } | null {
  for (const b of BANKS) if (b.pattern.test(text)) return { key: b.key, label: b.label }
  return null
}

// 虚拟账户（零钱/余额宝/花呗等）不含银行名 → bankOf 返回 null，自然不产出尾号，不参与接头。

/**
 * 从「支付方式」文本提取资金来源。如：
 *   '农业银行储蓄卡(8273)'            → abc / 8273
 *   '工商银行信用卡(9999)&工商银行立减金' → icbc / 9999
 *   '云闪付-招商银行(3197)'           → cmb / 3197
 *   '零钱' / '余额宝' / '花呗'         → null（无银行卡）
 */
export function parseFundingFromPayment(payment: string): FundingSource | null {
  const raw = String(payment || '').trim()
  if (!raw) return null
  const bank = bankOf(raw)
  if (!bank) return null
  // 尾号：优先括号里的 4-6 位数字；银行账号本身连续数字取末 4-6 位
  const paren = raw.match(/\(\s*(\d{4,6})\s*\)/)
  const plain = raw.match(/(\d{4,6})(?![\d])/)
  const tail = paren?.[1] ?? plain?.[1] ?? ''
  if (!tail) return null
  return { bank: bank.key, bankLabel: bank.label, tail, raw }
}

/**
 * 从银行账户号提取资金来源（银行账单侧）。如：
 *   '6228480379464678273' → abc / 8273
 */
export function parseFundingFromAccount(account: string, bankKey: string): FundingSource | null {
  const digits = String(account || '').replace(/\D/g, '')
  if (digits.length < 4) return null
  const bank = BANKS.find(b => b.key === bankKey)
  if (!bank) return null
  const tail = digits.slice(-4)
  return { bank: bank.key, bankLabel: bank.label, tail, raw: account }
}

/** 稳定匹配键：银行 + 尾号。虚拟账户返回空串，表示不参与接头。 */
export function fundingKey(f: FundingSource | null): string {
  return f && f.tail ? `${f.bank}:${f.tail}` : ''
}

// ---- 混合支付拆分（ARCHITECTURE.md §4.4 第一层）----
// 收/付款方式用 & 拼接多来源，如「工商银行储蓄卡(1249)&余额宝&工商银行立减金」。
// 只拆分并分类每一段，绝不拆金额：平台分摊规则是黑盒，硬算即构造数据。

export type FundingPartKind = 'bank' | 'virtual' | 'discount' | 'other'

export interface FundingPart {
  kind: FundingPartKind
  raw: string
  label?: string            // 虚拟账户 / 优惠的展示名
  bank?: string             // kind=bank 时的银行 key
  bankLabel?: string
  tail?: string             // kind=bank 时的卡尾号（候选关联的锚点）
}

export interface FundingSplit {
  raw: string               // 完整原始串
  sources: FundingPart[]
  mixed: boolean            // 恒为 true（只在多来源时产出）
  count: number
}

const VIRTUAL_WORDS = ['余额宝', '零钱通', '零钱', '余额', '花呗', '白条', '月付']
const DISCOUNT_WORDS = ['立减金', '满减', '红包', '优惠', '折扣', '返现', '补贴', '券']

function classifyPart(seg: string): FundingPart {
  // 银行段须同时有银行别名和尾号；「工商银行立减金」无尾号，落到下面的 discount。
  const bank = parseFundingFromPayment(seg)
  if (bank) {
    return { kind: 'bank', raw: seg, bank: bank.bank, bankLabel: bank.bankLabel, tail: bank.tail }
  }
  for (const w of DISCOUNT_WORDS) if (seg.includes(w)) return { kind: 'discount', raw: seg, label: seg }
  for (const w of VIRTUAL_WORDS) if (seg.includes(w)) return { kind: 'virtual', raw: seg, label: seg }
  return { kind: 'other', raw: seg, label: seg }
}

/**
 * 按 &（兼容全角 &）拆分多来源。只有拆出 ≥2 段才返回，单一来源返回 null（无需线索）。
 * 结果写入 raw_json.__funding_split，只记录来源构成，不碰金额。
 */
export function parseFundingSplit(payment: string): FundingSplit | null {
  const raw = String(payment || '').trim()
  if (!raw) return null
  const segs = raw.split(/[&＆]/).map(s => s.trim()).filter(Boolean)
  if (segs.length < 2) return null
  const sources = segs.map(classifyPart)
  return { raw, sources, mixed: true, count: sources.length }
}

/** 读取一行的 __funding_split（供展示层 / 候选关联用） */
export function fundingSplitOf(raw: Record<string, unknown>): FundingSplit | null {
  const v = raw.__funding_split
  if (!v || typeof v !== 'object' || Array.isArray(v)) return null
  const s = v as FundingSplit
  return Array.isArray(s.sources) && s.sources.length >= 2 ? s : null
}

/** 混合支付拆分里的所有「银行:尾号」锚点，供阶段二候选关联复用 */
export function fundingSplitKeys(split: FundingSplit | null): string[] {
  if (!split) return []
  const keys: string[] = []
  for (const p of split.sources) {
    if (p.kind === 'bank' && p.bank && p.tail) {
      const k = `${p.bank}:${p.tail}`
      if (!keys.includes(k)) keys.push(k)
    }
  }
  return keys
}
