// 解析器公共类型。新增平台只需实现 Adapter 并在 registry.ts 注册。

/** 三大类资金方向；退款/去重/忽略等角色由 raw_json 元数据正交表达 */
export type Direction = 'income' | 'expense' | 'neutral'

export interface FundingSource {
  bank: string
  bankLabel: string
  tail: string
  raw: string
  cardType?: string
}

export interface ParsedRow {
  occurred_at: string
  amount: number
  direction: Direction
  source: string
  counterparty: string
  description: string
  raw_category: string
  category: string
  subcategory: string
  payment_method: string
  status: string
  order_id: string
  funding_source: FundingSource | null
  raw_json: Record<string, unknown>
  fingerprint(): string
}

export interface BalanceIssue {
  occurred_at: string
  balance: number
  amount: number
  expected: number
  actual: number
}

export interface BalanceCheck {
  checked: number
  ok: number
  issues: BalanceIssue[]
}

/** 银行页尾合并收支统计校验：声明值（账单印数）vs 解析行合计 */
export interface TotalsCheck {
  declaredIncome: number | null
  declaredExpense: number | null
  parsedIncome: number
  parsedExpense: number
  incomeOk: boolean
  expenseOk: boolean
}

export interface TableData {
  columns: string[]
  rows: string[][]
  /** 文件抬头里的账户身份，用于跨账号指纹隔离 */
  meta?: {
    holder?: string
    account?: string
    scope?: string
  }
}

/** 一次detect只创建一个 context，表格/PDF 原始内容按需读一次并缓存 */
export interface DetectContext {
  filename: string
  buffer: ArrayBuffer
  sourceHint: string
  table(): TableData | null
  pdf(): Promise<PdfData>
}

export interface ParseOutcome {
  columns: string[]
  skipped: number
  rows: ParsedRow[]
  balanceCheck?: BalanceCheck
  totalsCheck?: TotalsCheck
}

export interface ParseResult extends ParseOutcome {
  source: string | null
  label: string
  filename: string
  message?: string
}

export type AdapterKind = 'table' | 'pdf'
export type SourceFamily = 'platform' | 'bank'
export type FingerprintMode = 'auto' | 'row' | 'order'

/** 平台适配器：表格平台与 PDF 银行都实现同一接口 */
export interface Adapter {
  key: string
  label: string
  kind: AdapterKind
  family: SourceFamily
  fingerprintMode: FingerprintMode
  match(ctx: DetectContext): boolean | Promise<boolean>
  parse(ctx: DetectContext): Promise<ParseOutcome>
}

/** pdfjs 原始文本项；x/y 给农行（正向页），axis/cross 给工行（旋转页） */
export interface PdfTextItem {
  str: string
  x: number
  y: number
  axis: number
  cross: number
  dirX: number
  dirY: number
}

export interface PdfData {
  pages: PdfTextItem[][]
  text: string
}
