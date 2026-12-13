// ParsedRow —— 解析后统一行格式，等价 Python 版
// ParseResult —— detect_and_parse 返回

export type Direction = 'expense' | 'income' | 'transfer' | 'ignore'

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
  raw_json: Record<string, unknown>
  fingerprint: () => string
}

export interface ParseResult {
  source: string          // "alipay" | "wechat" | "jd" | null
  label: string           // "支付宝" / "微信" / "京东"
  filename: string
  message?: string        // 失败原因或提示
  columns: string[]
  skipped: number
  rows: ParsedRow[]
}

// 平台 parser 接口
export interface PlatformParser {
  source: string
  label: string
  match(columns: string[]): boolean
  parse(columns: string[], rows: string[][]): ParsedRow[]
}
