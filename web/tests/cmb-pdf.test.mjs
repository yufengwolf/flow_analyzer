// 招商银行 PDF 提取：轴对齐正文、逐页分组、折行单元格、图形水印排除、页尾合并统计校验。
import assert from 'node:assert/strict'
import { build } from 'esbuild'
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'

const require = createRequire(import.meta.url)
const root = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const tmp = fs.mkdtempSync(path.join(root, 'tests', '.tmp-cmb-'))
const out = path.join(tmp, 'cmb.cjs')

const item = (str, x, y, dirX = 0, dirY = 8.25) => ({
  str, x, y, axis: x, cross: x + 5, dirX, dirY,
})

const HEADERS = [
  ['记账日期', 36], ['货币', 88.3], ['交易金额', 135.4], ['联机余额', 213.8],
  ['交易摘要', 292.2], ['对手信息', 375.8], ['客户摘要', 480.3],
]
const headerItems = y => HEADERS.map(([s, x]) => item(s, x, y))

const META = [
  item('招商银行交易流水', 264, 61),
  item('Transaction Statement of China Merchants Bank', 204, 80),
  item('2023-01-01 -- 2026-12-13', 247, 99),
  item('户名：测试用户', 36, 136),
  item('账号：6226090000000000000', 261, 136),
]

// 两页共用行 y；图形印章水印不在文本层，另加一条斜向文本验证被过滤。
const page1 = [
  ...META, ...headerItems(254.5),
  item('2023-09-26', 36, 307.8), item('CNY', 88.3, 307.8),
  item('3.92', 135.4, 307.8), item('9.34', 213.8, 307.8),
  item('朝朝宝转出', 292.2, 307.8),
  item('待清算电子汇差', 375.8, 295.8), item('-代销理财', 375.8, 307.8), item('快赎投资', 375.8, 319.8),
  item('朝朝宝', 480.3, 307.8),
  // 斜向水印文字（即便落在日期列也不能成为行锚点）
  item('2030-01-01', 36, 330, 7, 7),
  item('2023-10-12', 36, 366.3), item('CNY', 88.3, 366.3),
  item('-9.34', 135.4, 366.3), item('0.00', 213.8, 366.3),
  item('信用卡预约还款', 292.2, 366.3), item('测试用户 6225760000000000', 375.8, 366.3),
  item('1/2', 540, 811.9, 0, 8),
]
const page2 = [
  ...headerItems(52),
  item('2024-07-18', 36, 108.3), item('CNY', 88.3, 108.3),
  item('46,170.00', 135.4, 108.3), item('46,230.67', 213.8, 108.3),
  item('汇入汇款', 292.2, 108.3),
  item('浙江省住房基金', 375.8, 96.3), item('管理中心', 375.8, 108.3),
  item('单笔付款', 480.3, 108.3),
  item('2024-07-18', 36, 141.3), item('CNY', 88.3, 141.3),
  item('-46,000.00', 135.4, 141.3), item('230.67', 213.8, 141.3),
  item('转账汇款', 292.2, 141.3), item('沈许燕', 375.8, 141.3), item('转账', 480.3, 141.3),
  // 页尾合并统计（标签在表头行，金额在下方 45pt）
  item('合并统计', 88.3, 422.6), item('合并收入(+)', 192.8, 422.6), item('合并支出(-)', 349.6, 422.6),
  item('币种', 88.3, 445), item('CNY', 88.3, 467.6),
  item('46,173.92', 192.8, 467.6), item('-46,009.34', 349.6, 467.6),
  item('2/2', 540, 811.9, 0, 8),
]

try {
  await build({
    entryPoints: [path.join(root, 'src/core/parsers/adapters/cmb.ts')],
    outfile: out, bundle: true, platform: 'node', format: 'cjs',
    target: 'node20', logLevel: 'silent',
  })
  const { cmbAdapter } = require(out)
  const pages = [page1, page2]
  const pdf = { pages, text: pages.flat().map(i => i.str).join('\n') }
  const ctx = { filename: 'cmb-test.pdf', buffer: new ArrayBuffer(0), sourceHint: '', table: () => null, pdf: async () => pdf }

  assert.equal(await cmbAdapter.match(ctx), true)
  const result = await cmbAdapter.parse(ctx)
  assert.equal(result.rows.length, 4, '两页各抓各的行，斜向水印与页脚不算交易')
  assert.equal(result.skipped, 0)

  const first = result.rows[0]
  assert.equal(first.occurred_at, '2023-09-26 00:00:00')
  assert.equal(first.amount, 3.92)
  assert.equal(first.direction, 'income', '正号金额 → income')
  assert.equal(first.counterparty, '待清算电子汇差-代销理财快赎投资', '折行对手信息合并，且不留连字符前空格')
  assert.equal(first.description, '朝朝宝')
  assert.equal(first.funding_source.tail, '0000', '账户尾号来自账号')
  assert.equal(first.funding_source.bank, 'cmb')

  const second = result.rows[1]
  assert.equal(second.amount, 9.34)
  assert.equal(second.direction, 'expense', '负号金额 → expense')
  assert.equal(second.description, '信用卡预约还款')

  const third = result.rows[2]
  assert.equal(third.amount, 46170, '千分位金额解析')
  assert.equal(third.direction, 'income')
  assert.equal(third.counterparty, '浙江省住房基金管理中心', '对手折行合并')

  assert.equal(result.rows[3].amount, 46000)
  assert.equal(result.rows[3].direction, 'expense')

  // 页尾合并统计：收入 3.92 + 46170 = 46173.92；支出 9.34 + 46000 = 46009.34
  assert.deepEqual(result.totalsCheck, {
    declaredIncome: 46173.92,
    declaredExpense: 46009.34,
    parsedIncome: 46173.92,
    parsedExpense: 46009.34,
    incomeOk: true,
    expenseOk: true,
  }, '合并统计校验应对上解析行合计')

  // 正序余额链：上一余额 + 带符号金额 = 本行余额；跨页首行无上一行，不参与
  assert.equal(result.balanceCheck.checked, 3)
  assert.ok(result.balanceCheck.ok >= 1)

  console.log('CMB PDF unit test passed: 4 rows, wrapped cells, axis watermark excluded, totals check ok')
} finally {
  fs.rmSync(tmp, { recursive: true, force: true })
}
