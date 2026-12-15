// 表格文件读取与表头定位。编码/分隔符处理与旧实现保持一致。

import { read, utils } from 'xlsx'
import type { TableData } from '../types'
import { normalize } from './rules'

/** 浏览器 TextDecoder 不支持 utf-8-sig；有 BOM 直接按 BOM 解码，无 BOM 先 utf-8 再 gbk */
function decodeBytes(payload: ArrayBuffer): string {
  const bytes = new Uint8Array(payload)
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return new TextDecoder('utf-8').decode(bytes.slice(3))
  }
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes.slice(2))
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes.slice(2))

  const tryDecode = (enc: string): string | null => {
    try {
      const s = new TextDecoder(enc).decode(bytes)
      return (s.match(/\uFFFD/g) || []).length > s.length * 0.05 ? null : s
    } catch { return null }
  }
  return tryDecode('utf-8') ?? tryDecode('gbk') ?? tryDecode('gb18030')
}

function loadTable(filename: string, payload: ArrayBuffer): string[][] {
  const lower = filename.toLowerCase()
  if (lower.endsWith('.xlsx') || lower.endsWith('.xlsm')) {
    const wb = read(payload, { type: 'array', cellDates: false })
    const sheet = wb.Sheets[wb.SheetNames[0]]
    return (utils.sheet_to_json(sheet, { header: 1, raw: false, blankrows: false }) as unknown[][])
      .map(row => row.map(c => normalize(c)))
  }
  // 手动 split 兼容 CRLF/LF 混排；账单文件没有引号字段
  const text = decodeBytes(payload)
  const delimiters = [',', '\t', ';', '|']
  let delim = ','
  let maxCount = 0
  for (const d of delimiters) {
    const esc = d === '\t' ? '\\t' : d.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    const count = (text.match(new RegExp(esc, 'g')) || []).length
    if (count > maxCount) { maxCount = count; delim = d }
  }
  return text.split(/\r?\n/)
    .map(line => line.split(delim === '\t' ? '\t' : delim))
    .map(row => row.map(c => normalize(c)))
    .filter(r => r.some(Boolean))
}

const HEADER_HINTS = ['交易时间', '交易对方', '商户名称', '金额', '金额(元)', '收/支']

function scoreHeader(cells: string[]): number {
  const cleaned = cells.map(normalize).filter(Boolean)
  let score = 0
  const joined = cleaned.join('|')
  if (joined.includes('交易时间')) score += 3
  for (const h of HEADER_HINTS) if (joined.includes(h)) score += 1
  return score
}

/** 懒读表格；非表格文件返回 null */
export function readTable(filename: string, payload: ArrayBuffer): TableData | null {
  const table = loadTable(filename, payload)
  if (table.length === 0) return null
  let bestIdx = -1
  let bestScore = 0
  for (let i = 0; i < Math.min(40, table.length); i++) {
    const row = table[i].map(normalize)
    if (!row.some(Boolean)) continue
    const s = scoreHeader(row)
    if (s > bestScore) { bestScore = s; bestIdx = i }
  }
  if (bestIdx < 0 || bestScore < 4) return null
  // 抬头账户身份：同一交易在不同账号下必须视为不同流水。
  // 只读表头之前的说明行，避免误把交易列内容当账号。
  const preamble = table.slice(0, bestIdx).flat().filter(Boolean).join('\n')
  const pick = (re: RegExp) => normalize(preamble.match(re)?.[1] || '')
  const holder = pick(/(?:姓名|户名)[：:]\s*([^\n]+)/i)
    || pick(/微信昵称[：:]\s*([^\n]+)/i)
  const account = pick(/(?:支付宝账户|微信账号|微信号|账号|账户)[：:]\s*([^\n]+)/i)
  const scope = holder || account ? `${holder}|${account}` : ''

  return {
    columns: table[bestIdx].map(normalize),
    rows: table.slice(bestIdx + 1).map(row => row.map(normalize)).filter(r => r.some(Boolean)),
    meta: { holder, account, scope },
  }
}
