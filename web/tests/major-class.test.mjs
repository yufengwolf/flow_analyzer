// A1 大类闸门回归：flowOf / majorClassOf / classifyRow
// 验证「大类定死后再选词」：收入不落支出类，退款不落收入类，不计收支不参与分类。
import assert from 'node:assert/strict'
import { build } from 'esbuild'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const tmp = mkdtempSync(path.join(tmpdir(), 'flow-analyzer-major-class-'))

const rules = {
  keywords: [
    { path: '收入所得/未分类', word: '工资', origin: 'system', weak: false, primarySort: 0, secondarySort: 0, keywordSort: 0, id: 1 },
    { path: '日常购物/未分类', word: '超市', origin: 'system', weak: false, primarySort: 5, secondarySort: 0, keywordSort: 0, id: 2 },
    { path: '人情往来/未分类', word: '红包', origin: 'system', weak: false, primarySort: 6, secondarySort: 0, keywordSort: 0, id: 3 },
    { path: '居住缴费/房租', word: '房租', origin: 'system', weak: false, primarySort: 4, secondarySort: 0, keywordSort: 0, id: 4 },
    // 模拟真实库中的问题词：支出行被收入词库「退款」吞掉
    { path: '收入所得/未分类', word: '退款', origin: 'system', weak: false, primarySort: 0, secondarySort: 0, keywordSort: 0, id: 5 },
  ],
  whitelist: new Set(['妈妈']),
  channels: new Set(),
  categories: new Set(['收入所得', '日常购物', '人情往来', '居住缴费', '其他']),
}

const mkRow = (over = {}) => ({
  occurred_at: '2026-01-01 10:00:00', amount: 100, direction: 'expense',
  source: 'alipay', counterparty: '商家', description: '', raw_category: '',
  category: '', subcategory: '', payment_method: '', status: '', order_id: '',
  funding_source: null, raw_json: {}, fingerprint: () => 'x', ...over,
})

try {
  const out = path.join(tmp, 'classify.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/classify.ts')],
    outfile: out,
    bundle: true,
    platform: 'node',
    format: 'cjs',
    target: 'node20',
    logLevel: 'silent',
  })
  const { flowOf, majorClassOf, classifyRow } = require(out)

  // ===== flowOf：三大类 + 元数据还原 =====
  assert.equal(flowOf(mkRow({ direction: 'income' })), 'income')
  assert.equal(flowOf(mkRow({ direction: 'expense' })), 'expense')
  assert.equal(flowOf(mkRow({ direction: 'refund' })), 'expense', '退款是支出冲减，归支出侧')
  assert.equal(flowOf(mkRow({ direction: 'transfer' })), 'neutral')
  assert.equal(flowOf(mkRow({ direction: 'ignore' })), 'neutral')
  assert.equal(flowOf(mkRow({ direction: 'ignore', raw_json: { __refund_snapshot: { kind: 'full' } } })), 'neutral', '全额快照不能被对账元数据翻转')
  assert.equal(flowOf(mkRow({
    direction: 'ignore', raw_json: { __refund_applied: { applied: true, offset: true, closedOrder: true, refundId: 7 } },
  })), 'expense', '老库 ignore 可按 settled 元数据还原原支出')
  assert.equal(flowOf(mkRow({
    direction: 'ignore', amount: 200, raw_json: { __refund_applied: { applied: true, offset: true, closedOrder: true, targetId: 7 } },
  })), 'income', '交易关闭凑齐的退款行还原为收入方向')
  assert.equal(flowOf(mkRow({ direction: 'unknown', amount: -50 })), 'expense', '脏 direction 按金额符号兜底')
  assert.equal(flowOf(mkRow({ direction: 'unknown', amount: 50 })), 'income')

  assert.equal(majorClassOf(mkRow({ direction: 'income' })), 'INCOME')
  assert.equal(majorClassOf(mkRow({ direction: 'refund' })), 'EXPENSE')
  assert.equal(majorClassOf(mkRow({ direction: 'ignore' })), 'IGNORE')

  // ===== classifyRow：大类闸门 =====
  const classified = (over) => classifyRow(mkRow(over), rules)

  // 收入行：命中收入词、命中支出词、未命中，都只落收入侧
  assert.deepEqual([classified({ direction: 'income', description: '工资' }).category,
    classified({ direction: 'income', description: '工资' }).subcategory], ['收入所得', '未分类'])
  assert.equal(classified({ direction: 'income', description: '红包' }).category, '收入所得', '收入不能落人情往来')
  assert.equal(classified({ direction: 'income', description: '超市' }).category, '收入所得', '收入不能落日常购物')
  assert.equal(classified({ direction: 'income', description: '无关键词' }).category, '收入所得', '收入兜底改到收入所得')

  // 支出行：正常命中不受影响；未命中仍落日常购物；退款词不再吞支出
  assert.equal(classified({ direction: 'expense', description: '超市' }).category, '日常购物')
  assert.equal(classified({ direction: 'expense', description: '房租' }).category, '居住缴费', '正常支出分类保持不变')
  assert.equal(classified({ direction: 'expense', description: '无关键词' }).category, '日常购物')
  assert.equal(classified({ direction: 'expense', description: '退款' }).category, '日常购物', '支出不能被收入词库吞掉')
  assert.equal(classified({ direction: 'refund', description: '退款' }).category, '日常购物', '退款是支出冲减，不落收入所得')

  // 不计收支不参与分类，且 direction 写入路径保持不变（A1 不动枚举）
  const ignored = classified({ direction: 'ignore', description: '红包' })
  assert.equal(ignored.category, 'ignore')
  assert.equal(ignored.direction, 'ignore')
  assert.equal(ignored.raw_json.__classify_ignored_by, 'status')
  const transfer = classified({ direction: 'transfer', description: '红包' })
  assert.equal(transfer.category, 'ignore')
  assert.equal(transfer.direction, 'transfer', 'transfer 写入值未改')
  assert.equal(classified({ direction: 'expense', counterparty: '妈妈', description: '红包' }).direction, 'ignore', '白名单写入路径保持')
  assert.equal(classified({ direction: 'expense', counterparty: '妈妈', description: '红包' }).raw_json.__classify_ignored_by, 'family')

  // 分类不能改金额（验收用）
  assert.equal(classified({ direction: 'income', description: '红包', amount: 123.45 }).amount, 123.45)

  console.log('major-class: flowOf / majorClassOf / classifyRow 闸门与兜底通过')
} finally {
  rmSync(tmp, { recursive: true, force: true })
}
