// detectAndParse —— 和 Python detect.py 1:1 对齐
// 关键：所有列名匹配都用 normalize() 先 strip + 去 BOM/tab/* + 全角转半角，然后 includes 子串匹配

import { read, utils } from 'xlsx'
import { PLATFORMS, matchParser, parseRows, type ParsedRow, type PlatformSpec } from './spec'
import { ABC_LABEL, ABC_SOURCE, parseAbcPdf, type BalanceCheck } from './abcPdf'
import { ICBC_LABEL, ICBC_SOURCE, parseIcbcPdf } from './icbcPdf'

export interface ParseResult {
  source: string | null
  label: string
  filename: string
  message?: string
  columns: string[]
  skipped: number
  rows: ParsedRow[]
  balanceCheck?: BalanceCheck
}

// 重新 export ParsedRow，让外部通过这个文件引用
export type { ParsedRow } from './spec'
export type { BalanceCheck } from './abcPdf'

/**
 * 文件夹导入时筛出「可能是账单」的文件。
 * - 排除 Excel 打开时生成的临时锁文件 ~$xxx.xlsx、隐藏文件
 * - 只保留主流表格格式；平台不靠文件名判断，交给 detectAndParse 按表头自动识别
 */
export function isBillFile(name: string): boolean {
  if (!name) return false
  if (name.startsWith('~$') || name.startsWith('.')) return false
  return /\.(xlsx|xlsm|csv|pdf)$/i.test(name)
}

// ===== normalize —— 和 spec.ts 对齐（全角转半角 + 去不可见字符）=====
export function normalize(v: any): string {
  if (v === null || v === undefined) return ''
  // 保留 '*'：支付宝退款单号「原单号*退款后缀」靠它取主单号做对账
  let s = String(v).replace(/[\t\ufeff]/g, '').trim()
  s = s.replace(/（/g, '(').replace(/）/g, ')')
  return s
}

// ===== 编码解码（Python decode_bytes）=====
// 浏览器 TextDecoder 只支持标准 label，**不支持 utf-8-sig**
// 编码检测优先级：
//   1. 有 BOM → 直接用 BOM 指定的编码（EF BB BF → utf-8，FF FE → utf-16le）
//      不走 tryDecode 链，因为 gbk 能"成功"解码 UTF-8 字节（不抛错不产 U+FFFD）
//   2. 无 BOM → 先试 utf-8（UTF-8 自描述，非法字节会产 U+FFFD），再 fallback gbk
function decodeBytes(payload: ArrayBuffer): string {
  const bytes = new Uint8Array(payload)

  // 1. BOM 判定路径
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return new TextDecoder('utf-8').decode(bytes.slice(3))
  }
  if (bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(bytes.slice(2))
  }
  if (bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder('utf-16be').decode(bytes.slice(2))
  }

  // 2. 无 BOM：先试 utf-8，再 gbk，再 gb18030
  const tryDecode = (enc: string): string | null => {
    try {
      const s = new TextDecoder(enc).decode(bytes)
      const bad = (s.match(/\uFFFD/g) || []).length
      return bad > s.length * 0.05 ? null : s
    } catch { return null }
  }
  return tryDecode('utf-8') ?? tryDecode('gbk') ?? tryDecode('gb18030')
}

// ===== 表头评分（Python _score_header）=====
const HEADER_HINTS = ['交易时间', '交易对方', '商户名称', '金额', '金额(元)', '收/支']

function scoreHeader(cells: string[]): number {
  const cleaned = cells.map(normalize).filter(Boolean)
  let score = 0
  const joined = cleaned.join('|')
  if (joined.includes('交易时间')) score += 3
  for (const h of HEADER_HINTS) {
    if (joined.includes(h)) score += 1
  }
  return score
}

// ===== 定位表头（Python find_header）=====
function findHeader(table: string[][]): [string[], string[][]] {
  let bestIdx = -1, bestScore = 0
  for (let i = 0; i < Math.min(40, table.length); i++) {
    const row = (table[i] ?? []).map(normalize)
    if (!row.some(Boolean)) continue
    const s = scoreHeader(row)
    if (s > bestScore) { bestScore = s; bestIdx = i }
  }
  if (bestIdx < 0 || bestScore < 4) return [[], []]
  const cols = (table[bestIdx] ?? []).map(normalize)
  const body = table.slice(bestIdx + 1)
    .map(row => row.map(normalize))
    .filter(r => r.some(Boolean))
  return [cols, body]
}

// ===== 读文件 =====
function loadTable(filename: string, payload: ArrayBuffer): string[][] {
  const lower = filename.toLowerCase()
  if (lower.endsWith('.xlsx') || lower.endsWith('.xlsm')) {
    const wb = read(payload, { type: 'array', cellDates: false })
    const sheet = wb.Sheets[wb.SheetNames[0]]
    return (utils.sheet_to_json(sheet, { header: 1, raw: false, blankrows: false }) as unknown[][])
      .map(row => row.map(c => normalize(c)))
  }
  // csv / txt —— 不用 PapaParse！
  // 原因：Windows 导出文件常见 CRLF + LF 混合换行，PapaParse 把 LF 合并成一行
  // 手动 split(/\r?\n/) 能正确处理所有情况
  const text = decodeBytes(payload)
  const lines = text.split(/\r?\n/)

  // 全文件扫描分隔符
  const delimiters = [',', '\t', ';', '|']
  let delim = ','
  let maxCount = 0
  for (const d of delimiters) {
    const esc = d === '\t' ? '\\t' : d.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    const count = (text.match(new RegExp(esc, 'g')) || []).length
    if (count > maxCount) { maxCount = count; delim = d }
  }

  // 简单 CSV split —— 不处理引号（账单文件没有引号字段）
  const rows = lines
    .map(line => line.split(delim === '\t' ? '\t' : delim))
    .map(row => row.map(c => normalize(c)))
    .filter(r => r.some(Boolean))

  return rows
}

// ===== 主入口 =====
export async function detectAndParse(
  filename: string,
  buffer: ArrayBuffer,
  sourceHint = '',
): Promise<ParseResult> {
  if (filename.toLowerCase().endsWith('.pdf')) {
    try {
      // pdfjs 会转移 ArrayBuffer；两次尝试必须用独立副本，否则第二次拿到 detached buffer
      const parsed = await parseAbcPdf(buffer.slice(0))
      return {
        source: ABC_SOURCE,
        label: ABC_LABEL,
        filename,
        columns: ['交易日期', '交易时间', '交易摘要', '交易金额', '本次余额', '对手信息', '日志号', '交易渠道', '交易附言'],
        skipped: 0,
        rows: parsed.rows,
        balanceCheck: parsed.balanceCheck,
      }
    } catch (abcError: any) {
      try {
        const parsed = await parseIcbcPdf(buffer.slice(0))
        return {
          source: ICBC_SOURCE,
          label: ICBC_LABEL,
          filename,
          columns: ['交易日期', '交易时间', '账号', '储种', '序号', '币种', '钞汇', '摘要', '地区', '收入/支出金额', '余额', '对方户名', '对方账号', '渠道'],
          skipped: 0,
          rows: parsed.rows,
          balanceCheck: parsed.balanceCheck,
        }
      } catch (icbcError: any) {
        return {
          source: null, label: '', filename, columns: [], skipped: 0, rows: [],
          message: `未识别为农业银行/工商银行交易明细：${String(abcError?.message ?? abcError)}；${String(icbcError?.message ?? icbcError)}`,
        }
      }
    }
  }

  let columns: string[] = []
  let rows: string[][] = []
  try {
    const table = loadTable(filename, buffer)
    if (table.length === 0) {
      return { source: null, label: '', filename, columns: [], skipped: 0, rows: [], message: '文件为空或格式不支持' }
    }
    ;[columns, rows] = findHeader(table)
    if (!columns.length) {
      const preview = table.slice(0, 5).map((r, i) => `  行${i}: [${r.map(c => `"${c}"`).join(', ')}]`).join('\n')
      return {
        source: null, label: '', filename, columns: [], skipped: table.length, rows: [],
        message: `找不到账单表头（需包含"交易时间"等列）。前 5 行预览：\n${preview}`,
      }
    }
  } catch (e: any) {
    return { source: null, label: '', filename, columns: [], skipped: 0, rows: [], message: String(e?.message ?? e) }
  }

  const parser: PlatformSpec | null = matchParser(columns, sourceHint)
  if (!parser) {
    return {
      source: null, label: '', filename, columns, skipped: rows.length, rows: [],
      message: `未识别的平台导出格式。当前 columns: ${columns.join(' | ')}`,
    }
  }

  const parsedRows = parseRows(parser, columns, rows)
  return {
    source: parser.key,
    label: parser.label,
    filename,
    columns,
    skipped: rows.length - parsedRows.length,
    rows: parsedRows,
  }
}
