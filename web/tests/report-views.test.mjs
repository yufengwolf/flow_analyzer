import assert from 'node:assert/strict'
import { build } from 'esbuild'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const tmp = mkdtempSync(path.join(tmpdir(), 'flow-analyzer-reports-'))

const row = (id, date, amount, direction, counterparty, owner = '本人', source = '支付宝', raw_json = '{}') => ({
  id, occurred_at: date, amount, direction, counterparty, owner, source,
  description: '', raw_category: '', category: direction === 'income' ? '收入所得' : '日常购物',
  subcategory: '', payment_method: '', status: '', order_id: '', fingerprint: '',
  import_batch_id: null, raw_json,
})

try {
  const out = path.join(tmp, 'analytics.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/analytics.ts')],
    outfile: out, bundle: true, platform: 'node', format: 'cjs', target: 'node20', logLevel: 'silent',
  })
  const { buildIncomeAnalytics, buildBalanceAnalytics } = require(out)

  const rows = [
    row(1, '2026-01-05 10:00:00', 1000, 'income', '甲公司'),
    row(2, '2026-01-06 10:00:00', 300, 'expense', '丙商店'),
    row(3, '2026-01-07 10:00:00', 100, 'income', '丙商店', '本人', '支付宝', '{"__refund_role":"refund"}'),
    row(4, '2026-02-05 10:00:00', 500, 'income', '甲公司'),
    row(5, '2026-02-06 10:00:00', 200, 'income', '乙公司'),
    row(6, '2026-02-07 10:00:00', 200, 'expense', '丙商店'),
    row(7, '2026-02-08 10:00:00', 50, 'neutral', '自家账户'),
  ]

  const inc = buildIncomeAnalytics(rows)
  assert.equal(inc.total, 1700, '收入总额应为 1700')
  assert.equal(inc.count, 3, '转账不计收入')
  assert.equal(inc.byAmount[0].key, '甲公司', '金额榜第一名应是甲公司')
  assert.equal(inc.byAmount[0].amount, 1500)
  assert.equal(inc.byCount[0].key, '甲公司', '笔数榜第一名应是甲公司')
  assert.equal(inc.byCount[0].count, 2)
  assert.equal(inc.stability.months, 2)
  assert.equal(inc.stability.streak, 2, '1、2 月连续到账')
  assert.equal(inc.stability.avgMonthly, 850)
  assert.equal(inc.stability.cv, 17.6, '1000/700 的波动系数约 17.6%')
  assert.equal(inc.largest.amount, 1000)

  const incDaily = buildIncomeAnalytics(rows, '', 'day')
  assert.equal(incDaily.periods.length, 3, '按日应聚合出 3 个到账日')
  assert.equal(incDaily.avgPerDay, 1700 / 3)

  const bal = buildBalanceAnalytics(rows)
  assert.equal(bal.income, 1700)
  assert.equal(bal.expense, 400, '退款应冲减支出：300 + 200 - 100')
  assert.equal(bal.net, 1300)
  assert.equal(bal.rate, 76.5)
  assert.equal(bal.periods.length, 2)
  assert.equal(bal.periods[0].net, 800)
  assert.equal(bal.periods[1].cumulative, 1300, '累计结余应跨月累加')
  assert.equal(bal.surplusMonths, 2)
  assert.equal(bal.deficitMonths, 0)
  assert.equal(bal.byCounterparty[0].key, '甲公司')
  assert.equal(bal.byCounterparty[0].net, 1500, '往来净额 = 收入 - 支出')
  assert.equal(bal.byCounterparty.find(c => c.key === '丙商店').net, -400)

  const ownerRows = [...rows, row(8, '2026-02-09 10:00:00', 700, 'income', '甲公司', '配偶')]
  const scoped = buildIncomeAnalytics(ownerRows, '配偶')
  assert.equal(scoped.total, 700, '归属人筛选应只统计该成员收入')

  // 综合视图按范围切换粒度：全部年份按年，单一年份按月/日
  const balYear = buildBalanceAnalytics(ownerRows, '', 'year')
  assert.equal(balYear.grain, 'year')
  assert.deepEqual(balYear.periods.map(p => p.key), ['2026'], '按年聚合只应出现一个年份')
  const balDay = buildBalanceAnalytics(rows, '', 'day')
  assert.equal(balDay.grain, 'day')
  assert.equal(balDay.periods.length, 6, '按日应聚合出 6 个有收支的日期')
  assert.equal(balDay.periods[0].key, '2026-01-05')

  // 支出页与综合页口径必须一致：退款行即使带负号也按冲减处理
  const reportsOut = path.join(tmp, 'reports.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/reports.ts')],
    outfile: reportsOut, bundle: true, platform: 'node', format: 'cjs', target: 'node20', logLevel: 'silent',
  })
  const { buildReport } = require(reportsOut)
  for (const refundAmount of [100, -100]) {
    const withRefund = rows.map(r => (r.direction === 'income' && r.raw_json?.includes('"__refund_role":"refund"')) ? { ...r, amount: refundAmount } : r)
    const expense = buildReport(withRefund, { grain: 'month', kind: 'expense' })
    assert.equal(parseFloat(expense.total), 400, `退款金额 ${refundAmount} 时支出口径应为 400`)
  }
  const dayReport = buildReport(rows, { grain: 'day', kind: 'expense' })
  assert.deepEqual(dayReport.periods.map(p => p.key), ['2026-01-06', '2026-01-07', '2026-02-07'], '日粒度支出应落在三个日期')

  // 顶层范围：默认最近一年、历史年份可切、全部年份累计
  const scopeOut = path.join(tmp, 'scope.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/reportScope.ts')],
    outfile: scopeOut, bundle: true, platform: 'node', format: 'cjs', target: 'node20', logLevel: 'silent',
  })
  const { yearOptions, defaultScope, scopeRows, grainFor, ALL_YEARS } = require(scopeOut)
  const multiYear = [...rows, row(9, '2025-06-01 10:00:00', 999, 'expense', '去年商店')]
  assert.deepEqual(yearOptions(multiYear), ['2026', '2025'], '年份倒序，最近一年在前')
  assert.equal(defaultScope(multiYear), '2026')
  assert.equal(scopeRows(multiYear, '2026').length, 7, '单一年份只保留该年的流水')
  assert.equal(scopeRows(multiYear, ALL_YEARS).length, 8, '全部年份保留所有流水')
  assert.equal(grainFor('2026', 'day'), 'day', '单一年份可细化到日')
  assert.equal(grainFor(ALL_YEARS, 'day'), 'year', '全部年份强制按年')
  assert.deepEqual(yearOptions([]).length, 1, '空库也应给出可选年份')

  console.log('Report view analytics tests passed: income ranking / stability / balance / scope / day grain / owner / refund sign')
} finally {
  rmSync(tmp, { recursive: true, force: true })
}
