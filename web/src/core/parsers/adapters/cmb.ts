// 招商银行交易流水 PDF：正向 A4 页，7 列按表头 x 坐标还原。
// 水印是图形印章（电子回单专用章），不在文本层；仍过滤非轴对齐文本作防御。
// 页尾有「合并收入(+)/合并支出(-)」统计，与解析行合计对比校验。
import type { Adapter, BalanceCheck, ParsedRow, PdfTextItem, TotalsCheck } from '../types'
import { computeFingerprint } from '../shared/fingerprint'
import { checkBalanceChain, isBankRefund, isRefundRow, markRefundRole, shouldIgnore } from '../shared/rules'
import { parseFundingFromAccount } from '../../funding'

type RawRow = Record<string, string>

interface PdfMeta {
  holder: string
  account: string
  period: string
}

const HEADER_KEYS: Record<string, string> = {
  '记账日期': 'date',
  '货币': 'currency',
  '交易金额': 'amount',
  '联机余额': 'balance',
  '交易摘要': 'summary',
  '对手信息': 'party',
  '客户摘要': 'customer',
}

/** 由表头 x 坐标派生列边界；表头缺失时退回固定坐标（正向 A4） */
function readHeader(items: PdfTextItem[]): { key: string; x: number }[] | null {
  const cols = new Map<string, number>()
  for (const it of items) {
    const key = HEADER_KEYS[it.str.trim()]
    if (!key || cols.has(key)) continue
    cols.set(key, it.x)
  }
  if (!cols.has('date') || !cols.has('amount')) return null
  return [...cols].map(([key, x]) => ({ key, x })).sort((a, b) => a.x - b.x)
}

function columnOf(x: number, cols: { key: string; x: number }[]): string {
  for (let i = 0; i < cols.length - 1; i++) {
    if (x < (cols[i].x + cols[i + 1].x) / 2) return cols[i].key
  }
  return cols[cols.length - 1].key
}

function joinCell(items: PdfTextItem[]): string {
  return items
    .sort((a, b) => a.y - b.y || a.x - b.x)
    .map(i => i.str.trim())
    .join('')
    .replace(/\s+/g, ' ')
    .trim()
}

function groupRows(items: PdfTextItem[], cols: { key: string; x: number }[]): RawRow[] {
  const anchors = items
    .filter(it => /^\d{4}-\d{2}-\d{2}$/.test(it.str.trim()) && it.x < 80)
    .map(it => it.y)
    .sort((a, b) => a - b)
  const rows: RawRow[] = []
  for (const y0 of anchors) {
    const buckets = new Map<string, PdfTextItem[]>()
    for (const it of items) {
      // 折行单元格在锚点 ±13pt 内（行高约 26pt，折行偏移 12pt）
      if (Math.abs(it.y - y0) > 13) continue
      const key = columnOf(it.x, cols)
      if (!buckets.has(key)) buckets.set(key, [])
      buckets.get(key)!.push(it)
    }
    const raw: RawRow = {}
    for (const [key, list] of buckets) raw[key] = joinCell(list)
    rows.push(raw)
  }
  return rows
}

function readMeta(items: PdfTextItem[]): PdfMeta {
  const text = items.map(i => i.str).join('\n')
  const pick = (re: RegExp) => (text.match(re)?.[1] || '').trim()
  return {
    holder: pick(/(?:户\s*名|Name)[：:\s]*([^\n]+)/),
    account: pick(/账号[：:]\s*(\d+)/),
    period: pick(/(\d{4}-\d{2}-\d{2}\s*--\s*\d{4}-\d{2}-\d{2})/),
  }
}

/** 页尾合并统计：只在含标签那一页取同列下方金额，避免跨页串入余额列。
 *  声明支出为负数，取绝对值对比。 */
function readTotals(pages: PdfTextItem[][]): TotalsCheck | null {
  for (const items of pages) {
    const incomeLabel = items.find(i => /合并收入/.test(i.str))
    const expenseLabel = items.find(i => /合并支出/.test(i.str))
    if (!incomeLabel || !expenseLabel) continue
    const pick = (label: PdfTextItem): number | null => {
      const below = items
        .filter(i => Math.abs(i.x - label.x) < 12 && i.y > label.y && i.y < label.y + 80
          && /^-?[\d,]+\.\d{2}$/.test(i.str.trim()))
        .sort((a, b) => a.y - b.y)
      return below.length ? Math.abs(Number(below[0].str.replace(/,/g, ''))) : null
    }
    return {
      declaredIncome: pick(incomeLabel),
      declaredExpense: pick(expenseLabel),
      parsedIncome: 0,
      parsedExpense: 0,
      incomeOk: false,
      expenseOk: false,
    }
  }
  return null
}

function toParsedRow(raw: RawRow, meta: PdfMeta): ParsedRow | null {
  const date = (raw.date || '').match(/\d{4}-\d{2}-\d{2}/)?.[0] || ''
  const occurredAt = date ? `${date} 00:00:00` : ''
  const matched = (raw.amount || '').replace(/[,¥￥\s]/g, '').match(/^([+-]?)(\d+(?:\.\d+)?)$/)
  if (!occurredAt || !matched) return null

  const amount = Number(matched[2])
  const direction: ParsedRow['direction'] = matched[1] === '-' ? 'expense' : 'income'
  const status = raw.summary || ''
  const description = raw.customer || status
  const counterparty = raw.party || ''
  // 方向只表达资金流向；退款行是钱进来 → income，角色写元数据
  const isRefund = isRefundRow(status, description, status, amount) || isBankRefund(status, amount)
  const finalDirection: ParsedRow['direction'] = isRefund ? 'income' : direction
  const ignored = shouldIgnore(status, amount)

  const rawJson: Record<string, unknown> = {
    '记账日期': raw.date || '',
    '货币': raw.currency || '',
    '交易金额': raw.amount || '',
    '联机余额': raw.balance || '',
    '交易摘要': status,
    '对手信息': counterparty,
    '客户摘要': raw.customer || '',
    '户名': meta.holder,
    '账号': meta.account,
    '起止日期': meta.period,
  }
  const funding = parseFundingFromAccount(meta.account, 'cmb')
  if (funding) rawJson.__funding_source = funding
  if (isRefund) Object.assign(rawJson, markRefundRole(rawJson))
  if (ignored) rawJson.__not_counted = 'status'
  const scope = `${meta.holder}|${meta.account}`
  rawJson.__account_scope = scope

  const fp = computeFingerprint({
    source: 'cmb',
    order_id: '',
    occurred_at: occurredAt,
    amount,
    counterparty,
    description,
    scope,
    raw_json: rawJson,
  }, 'row')

  return {
    occurred_at: occurredAt, amount, direction: finalDirection, source: 'cmb',
    counterparty, description, raw_category: status, category: ignored ? 'ignore' : '', subcategory: '',
    payment_method: '', status, order_id: '',
    funding_source: funding, raw_json: rawJson, fingerprint: () => fp,
  }
}

export const cmbAdapter: Adapter = {
  key: 'cmb',
  label: '招商银行',
  kind: 'pdf',
  family: 'bank',
  fingerprintMode: 'row',
  match: async ctx => (await ctx.pdf()).text.includes('招商银行交易流水'),
  parse: async ctx => {
    const pdf = await ctx.pdf()
    const meta = readMeta(pdf.pages.flat())
    // 正向页正文方向 (0, +8.25)；图形印章水印不在文本层，仍过滤非轴对齐项作防御
    const body = pdf.pages.map(items =>
      items.filter(it => Math.abs(it.dirX) < 0.01 && it.dirY > 0),
    )
    const rows = body
      .flatMap(items => {
        const cols = readHeader(items)
        return cols ? groupRows(items, cols) : []
      })
      .map(raw => toParsedRow(raw, meta))
      .filter((r): r is ParsedRow => !!r)
    if (!rows.length) throw new Error('招商银行 PDF 里没找到可识别的交易明细')

    const totals = readTotals(pdf.pages)
    if (totals) {
      totals.parsedIncome = Math.round(rows.filter(r => r.direction === 'income').reduce((a, r) => a + r.amount, 0) * 100) / 100
      totals.parsedExpense = Math.round(rows.filter(r => r.direction === 'expense').reduce((a, r) => a + r.amount, 0) * 100) / 100
      totals.incomeOk = totals.declaredIncome !== null && Math.abs(totals.declaredIncome - totals.parsedIncome) < 0.01
      totals.expenseOk = totals.declaredExpense !== null && Math.abs(totals.declaredExpense - totals.parsedExpense) < 0.01
    }

    const balanceCheck: BalanceCheck = checkBalanceChain(rows, 'asc', '联机余额', '交易金额')
    return {
      columns: ['记账日期', '货币', '交易金额', '联机余额', '交易摘要', '对手信息', '客户摘要'],
      skipped: 0,
      rows,
      // 招行正序打印：上一行余额 + 带符号金额 = 本行余额
      balanceCheck,
      totalsCheck: totals ?? undefined,
    }
  },
}
