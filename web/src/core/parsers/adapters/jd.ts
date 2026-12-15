// 京东账单（xlsx/csv）。同一订单可对应多行商品/分期，指纹按整行区分。
import type { Adapter } from '../types'
import { matchTable, parseTableRows, type TableSpec } from '../shared/table'

const spec: TableSpec = {
  key: 'jd',
  label: '京东',
  required: ['交易时间', '商户名称', '交易说明'],
  fields: {
    occurred: ['交易时间'],
    counterparty: ['商户名称'],
    description: ['交易说明'],
    amount: ['金额'],
    rawCategory: ['交易分类'],
    paymentMethod: ['收/付款方式'],
    status: ['交易状态'],
    orderId: ['交易订单号', '商户订单号'],
    rawDir: ['收/支'],
  },
  fingerprintMode: 'row',
}

export const jdAdapter: Adapter = {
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
