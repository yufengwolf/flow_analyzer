// detectAndParse —— 注册表驱动的统一入口。
// 新增平台只需在 adapters/ 加适配器并在 registry.ts 注册，这里不需要改。

import type { DetectContext, ParseResult, PdfData, TableData } from './types'
import { ADAPTERS, adapterOf } from './registry'
import { readPdf } from './shared/pdf'
import { readTable } from './shared/text'

export type { ParsedRow, BalanceCheck, TotalsCheck, ParseResult } from './types'

/** 文件夹导入时筛出可能是账单的文件；平台不靠文件名判断 */
export function isBillFile(name: string): boolean {
  if (!name) return false
  if (name.startsWith('~$') || name.startsWith('.')) return false
  return /\.(xlsx|xlsm|csv|pdf)$/i.test(name)
}

function createContext(filename: string, buffer: ArrayBuffer, sourceHint: string): DetectContext {
  let table: TableData | null | undefined
  let pdf: Promise<PdfData> | undefined
  return {
    filename, buffer, sourceHint,
    table: () => {
      if (table === undefined) table = readTable(filename, buffer)
      return table
    },
    pdf: () => {
      if (!pdf) pdf = readPdf(buffer)
      return pdf
    },
  }
}

function failed(filename: string, message: string): ParseResult {
  return { source: null, label: '', filename, columns: [], skipped: 0, rows: [], message }
}

export async function detectAndParse(
  filename: string,
  buffer: ArrayBuffer,
  sourceHint = '',
): Promise<ParseResult> {
  const ctx = createContext(filename, buffer, sourceHint)
  const isPdf = filename.toLowerCase().endsWith('.pdf')
  const kind = isPdf ? 'pdf' : 'table'

  if (sourceHint) {
    const adapter = adapterOf(sourceHint)
    if (!adapter || adapter.kind !== kind) return failed(filename, `指定的平台不支持此文件类型：${sourceHint}`)
    if (!await adapter.match(ctx)) return failed(filename, `${adapter.label} 表头/版式不匹配：${filename}`)
    try {
      const outcome = await adapter.parse(ctx)
      return { source: adapter.key, label: adapter.label, filename, ...outcome }
    } catch (e: any) {
      return failed(filename, String(e?.message ?? e))
    }
  }

  const candidates = ADAPTERS.filter(a => a.kind === kind)
  if (!candidates.length) return failed(filename, '文件为空或格式不支持')

  const errors: string[] = []
  for (const adapter of candidates) {
    try {
      if (!await adapter.match(ctx)) continue
      const outcome = await adapter.parse(ctx)
      return { source: adapter.key, label: adapter.label, filename, ...outcome }
    } catch (e: any) {
      errors.push(`${adapter.label}：${String(e?.message ?? e)}`)
    }
  }
  if (kind === 'table' && !ctx.table()) {
    return failed(filename, '找不到账单表头（需包含「交易时间」等列）')
  }
  return failed(filename, errors.length
    ? `未识别的账单格式。${errors.join('；')}`
    : '未识别的账单格式')
}
