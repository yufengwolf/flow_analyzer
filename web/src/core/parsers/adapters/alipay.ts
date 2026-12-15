// 支付宝账单（xlsx/csv）。平台特有列映射只在这里维护。
import type { Adapter } from '../types'
import { matchTable, parseTableRows, type TableSpec } from '../shared/table'

const spec: TableSpec = {
  key: 'alipay',
  label: '支付宝',
  required: ['交易时间', '交易对方', '商品说明', '金额'],
  fields: {
    occurred: ['交易时间'],
    counterparty: ['交易对方'],
    description: ['商品说明'],
    amount: ['金额'],
    rawCategory: ['交易分类'],
    paymentMethod: ['收/付款方式'],
    status: ['交易状态'],
    orderId: ['交易订单号', '商家订单号'],
    rawDir: ['收/支'],
  },
  fingerprintMode: 'auto',
}

export const alipayAdapter: Adapter = {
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
