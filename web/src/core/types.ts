// LedgerEntry / ImportBatch / CategoryKeyword 接口 —— 和 Python 版 1:1

export interface LedgerEntry {
  id: number
  occurred_at: string          // ISO "YYYY-MM-DD HH:MM:SS"
  amount: number
  direction: 'expense' | 'income' | 'transfer' | 'ignore' | 'refund'
  source: string
  counterparty: string
  description: string
  raw_category: string
  category: string
  subcategory: string
  owner: string
  payment_method: string
  status: string
  order_id: string
  fingerprint: string
  import_batch_id: number | null
  raw_json: string
}

export interface ImportBatch {
  id: number
  filename: string
  source: string
  owner: string
  created_at: string
  row_count: number
  inserted: number
  skipped: number
}

export interface CategoryKeyword {
  id: number
  category: string
  word: string
  origin: 'system' | 'user' | 'hidden'
  sort: number
}

export interface FamilyAccount {
  id: number
  name: string
}

export interface ParsedRow {
  occurred_at: string
  amount: number
  direction: string
  source: string
  counterparty: string
  description: string
  raw_category: string
  category: string
  subcategory: string
  owner: string
  payment_method: string
  status: string
  order_id: string
  funding_source?: unknown
  raw_json: string
  fingerprint(): string
}
