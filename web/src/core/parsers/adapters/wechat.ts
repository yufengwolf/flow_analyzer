// 微信支付账单（xlsx/csv）。「已退款¥X」只在原行净额化，不生成独立退款行。
import type { Adapter } from '../types'
import { matchTable, parseTableRows, type TableSpec } from '../shared/table'

const spec: TableSpec = {
  key: 'wechat',
  label: '微信',
  required: ['交易时间', '交易对方', '金额(元)'],
  fields: {
    occurred: ['交易时间'],
    counterparty: ['交易对方'],
    description: ['商品'],
    amount: ['金额(元)'],
    rawCategory: ['交易类型'],
    paymentMethod: ['支付方式'],
    status: ['当前状态'],
    orderId: ['交易单号', '商户单号'],
    rawDir: ['收/支'],
  },
  fingerprintMode: 'auto',
}

export const wechatAdapter: Adapter = {
  key: spec.key,
  label: spec.label,
  kind: 'table',
  family: 'platform',
  fingerprintMode: spec.fingerprintMode,
  match: ctx => matchTable(spec, ctx.table()),
  parse: async ctx => {
    const table = ctx.table()!
    const rows = parseTableRows(spec, table)
    return { columns: table.columns, skipped: table.rows.length - rows.length, rows }
  },
}
