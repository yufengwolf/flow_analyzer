// 抖音支付 PDF 提取：轴对齐正文、逐页分组、折行单元格、水印方向与页脚边界。
import assert from 'node:assert/strict'
import { build } from 'esbuild'
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'

const require = createRequire(import.meta.url)
const root = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const tmp = fs.mkdtempSync(path.join(root, 'tests', '.tmp-douyin-'))
const out = path.join(tmp, 'douyin.cjs')

const item = (str, x, y, dirX = 0, dirY = 10) => ({
  str, x, y, axis: x, cross: x + 5, dirX, dirY,
})

const HEADERS = [
  ['交易时间', 54], ['交易对方', 151.8], ['商品说明', 251], ['收/支/其他', 325.6],
  ['金额（元）', 390.9], ['收/付款方式', 475.1], ['交易单号', 599.6], ['商家单号', 728.6],
]

function headerItems(y) {
  return HEADERS.map(([s, x]) => item(s, x, y, 0, 12))
}

// 两页共用同一 y 坐标；旧实现按全库 y 抓行会拼出跨页假行。
const page1 = [
  ...headerItems(43.6),
  item('编号：TEST-001', 597, 20), item('导出时间：2026-12-18 15:00:00', 668, 30),
  item('支付交易流水', 360.9, 35),
  item('抖音支付 测试用户 ( 证件号码：330621199202073534 ) 的交易流水信息如下：', 31, 55),
  item('交易时间段：2023-01-01 00:00:00 至 2023-12-31 23:59:59', 31, 70),
  item('2023-10-04 13:06:16', 31.7, 90),
  item('抖音生活服务', 145.8, 90),
  item('折叠商品说明第一', 230, 90), item('行与结尾', 230, 100),
  item('支出', 344.3, 90), item('35.80', 408.4, 90),
  item('工商银行信用卡（5', 464.6, 90), item('600）', 494.1, 100),
  item('TP2023100413061206047826', 557, 90), item('088887', 612.5, 100),
  item('DPM23100413061090049', 694.9, 90), item('99585851072', 719.3, 100),
  // 斜向水印：方向不轴对齐，必须排除；即使 x/y 落在时间列也不能成为行锚点。
  item('2030-01-01 00:00:00', 31.7, 105, 7, 7),
  item('说明：', 31.2, 120),
  item('1. 本证明文件仅用于确认抖音支付用户在指定时间段内所产生的历史交易记录情况。', 31.2, 130),
  item('1/ 2', 414.9, 570),
]
const page2 = [
  ...headerItems(43.6),
  item('2023-09-04 12:00:00', 31.7, 90),
  item('抖音生活服务', 145.8, 90), item('退款', 265, 90),
  item('收入', 344.3, 90), item('12.50', 408.4, 90),
  item('退款', 497.4, 90),
  item('REFUND001', 557, 90), item('MERCHANT001', 694.9, 90),
  item('2023-08-04 12:00:00', 31.7, 120),
  item('抖音电商', 145.8, 120), item('测试商品', 230, 120),
  item('其他', 344.3, 120), item('1.00', 408.4, 120),
  item('抖音月付', 497.4, 120),
  item('OTHER001', 557, 120), item('MERCHANT002', 694.9, 120),
  item('说明：', 31.2, 150),
  item('2/ 2', 414.9, 570),
]

try {
  await build({
    entryPoints: [path.join(root, 'src/core/parsers/adapters/douyin.ts')],
    outfile: out, bundle: true, platform: 'node', format: 'cjs',
    target: 'node20', logLevel: 'silent',
  })
  const { douyinAdapter } = require(out)
  const pages = [page1, page2]
  const pdf = { pages, text: pages.flat().map(i => i.str).join('\n') }
  const ctx = { filename: 'douyin-test.pdf', buffer: new ArrayBuffer(0), sourceHint: '', table: () => null, pdf: async () => pdf }

  assert.equal(await douyinAdapter.match(ctx), true)
  const result = await douyinAdapter.parse(ctx)
  assert.equal(result.rows.length, 3, '两页各抓各的行，斜向水印与页脚不算交易')
  assert.equal(result.skipped, 0)

  const [first, refund, other] = result.rows
  assert.equal(first.occurred_at, '2023-10-04 13:06:16')
  assert.equal(first.amount, 35.8)
  assert.equal(first.direction, 'expense')
  assert.equal(first.counterparty, '抖音生活服务')
  assert.equal(first.description, '折叠商品说明第一行与结尾')
  assert.equal(first.order_id, 'TP2023100413061206047826088887')
  assert.equal(first.payment_method, '工商银行信用卡(5600)')
  assert.deepEqual(first.raw_json.__funding_source, {
    bank: 'icbc', bankLabel: '工商银行', tail: '5600', raw: '工商银行信用卡(5600)',
  })
  assert.equal(first.raw_json.__account_scope, '测试用户|330621199202073534')
  assert.equal(first.raw_json['商家单号'], 'DPM2310041306109004999585851072')
  assert.ok(!first.description.includes('本证明文件'), '页脚不能拼进最后一笔')
  assert.ok(!result.rows.some(r => r.description.includes('2030-01-01')), '斜向水印不能成为交易')

  assert.equal(refund.direction, 'income')
  assert.equal(refund.raw_json.__refund_role, 'refund')
  assert.equal(refund.amount, 12.5)
  assert.equal(other.direction, 'neutral')
  assert.equal(other.raw_json.__not_counted, 'direction')
  assert.equal(other.category, 'ignore')

  const again = await douyinAdapter.parse(ctx)
  assert.equal(again.rows[0].fingerprint(), first.fingerprint(), '同一行重复解析指纹稳定')
  assert.notEqual(again.rows[0].fingerprint(), refund.fingerprint(), '不同交易指纹不同')
  assert.deepEqual(result.columns, ['交易时间', '交易对方', '商品说明', '收/支/其他', '金额（元）', '收/付款方式', '交易单号', '商家单号'])

  console.log('douyin-pdf test passed: 3 rows, wrapped cells, watermark/footer excluded, refund/other marked')
} finally {
  fs.rmSync(tmp, { recursive: true, force: true })
}
