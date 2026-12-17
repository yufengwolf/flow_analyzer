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
    // 自定义收入一级（名称含「收入」）+ 弱兜底词，验证 A2 词库按大类过滤
    { path: '兼职收入/未分类', word: '兼职', origin: 'system', weak: false, primarySort: 1, secondarySort: 0, keywordSort: 0, id: 6 },
    { path: '收入所得/未分类', word: '福利', origin: 'system', weak: true, primarySort: 0, secondarySort: 0, keywordSort: 0, id: 7 },
    { path: '日常购物/未分类', word: '杂项', origin: 'system', weak: true, primarySort: 5, secondarySort: 0, keywordSort: 0, id: 8 },
  ],
  whitelist: new Set(['妈妈']),
  channels: new Set(),
  categories: new Set(['收入所得', '兼职收入', '日常购物', '人情往来', '居住缴费', '其他']),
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

  // ===== flowOf：三值方向 + 退款角色（不再读对账元数据） =====
  assert.equal(flowOf(mkRow({ direction: 'income' })), 'income')
  assert.equal(flowOf(mkRow({ direction: 'expense' })), 'expense')
  assert.equal(flowOf(mkRow({ direction: 'income', raw_json: { __refund_role: 'refund' } })), 'expense', '退款方向 income 但归支出侧选词')
  assert.equal(flowOf(mkRow({ direction: 'neutral' })), 'neutral')
  assert.equal(flowOf(mkRow({ direction: 'neutral', raw_json: { __refund_snapshot: { kind: 'full' } } })), 'neutral', '旧 ignore/transfer 语义统一为 neutral，全额快照等元数据不再影响方向')
  assert.equal(flowOf(mkRow({ direction: 'income', raw_json: { __refund_applied: { applied: true, offset: true } } })), 'income', '不再按旧 settled 对账元数据还原方向')
  assert.equal(flowOf(mkRow({ direction: 'unknown', amount: -50 })), 'expense', '脏 direction 一律归支出，不再按金额符号兜底')
  assert.equal(flowOf(mkRow({ direction: 'unknown', amount: 50 })), 'expense', '脏 direction 不受金额符号影响')

  assert.equal(majorClassOf(mkRow({ direction: 'income' })), 'INCOME')
  assert.equal(majorClassOf(mkRow({ direction: 'income', raw_json: { __refund_role: 'refund' } })), 'EXPENSE')
  assert.equal(majorClassOf(mkRow({ direction: 'neutral' })), 'IGNORE')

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
  assert.equal(classified({ direction: 'income', raw_json: { __refund_role: 'refund' }, description: '退款' }).category, '日常购物', '退款方向 income 但归支出侧，不落收入所得')

  // ===== A2：词库按大类限定（收入行不扫支出词，支出行不扫收入词）=====
  assert.equal(classified({ direction: 'income', description: '兼职' }).category, '兼职收入', '自定义收入一级可被收入行命中')
  assert.equal(classified({ direction: 'expense', description: '兼职' }).category, '日常购物', '支出行不得命中收入词')
  assert.equal(classified({ direction: 'expense', description: '兼职_房租' }).category, '居住缴费', '收入词被过滤后仍应命中支出词')
  assert.equal(classified({ direction: 'income', description: '福利' }).category, '收入所得', '弱兜底词同样按大类限定')
  assert.equal(classified({ direction: 'expense', description: '福利' }).category, '日常购物', '支出行不扫收入弱兜底词')
  assert.equal(classified({ direction: 'expense', description: '杂项' }).category, '日常购物')

  // 不计收支统一写 neutral，不参与分类；白名单命中也写 neutral
  const ignored = classified({ direction: 'neutral', description: '红包' })
  assert.equal(ignored.category, 'ignore')
  assert.equal(ignored.direction, 'neutral')
  assert.equal(ignored.raw_json.__classify_ignored_by, 'status')
  const transfer = classified({ direction: 'neutral', description: '转账' })
  assert.equal(transfer.category, 'ignore')
  assert.equal(transfer.direction, 'neutral', '内部往来统一写 neutral')
  assert.equal(classified({ direction: 'expense', counterparty: '妈妈', description: '红包' }).direction, 'neutral', '白名单命中写 neutral')
  assert.equal(classified({ direction: 'expense', counterparty: '妈妈', description: '红包' }).raw_json.__classify_ignored_by, 'family')

  // 分类不能改金额（验收用）
  assert.equal(classified({ direction: 'income', description: '红包', amount: 123.45 }).amount, 123.45)

  console.log('major-class: flowOf / majorClassOf / classifyRow 闸门与兜底通过')
} finally {
  rmSync(tmp, { recursive: true, force: true })
}
