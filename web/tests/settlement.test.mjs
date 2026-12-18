// 消费信贷清偿识别：信用卡/花呗/白条/月付还款 → 不计收支；房贷/车贷保留。
import assert from 'node:assert/strict'
import { build } from 'esbuild'
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'

const require = createRequire(import.meta.url)
const root = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const tmp = fs.mkdtempSync(path.join(root, 'tests', '.tmp-settle-'))
const cleanup = () => fs.rmSync(tmp, { recursive: true, force: true })
process.on('exit', cleanup)

const cfg = {
  consumeRepay: ['信用卡还款', '花呗还款', '白条还款', '月付还款', '抖音月付', '还款', '代还', '偿还', '归还', '结清'],
  keep: ['房贷', '房屋贷款', '月供', '车贷', '汽车贷款', '购车贷款', '按揭'],
}

function row(over = {}) {
  return {
    occurred_at: '2026-03-01 10:00:00', amount: 500, direction: 'expense', source: 'abc',
    counterparty: '', description: '', raw_category: '', category: '日常购物', subcategory: '未分类',
    payment_method: '', status: '', order_id: '', funding_source: null,
    raw_json: {}, fingerprint: () => 'fp', ...over,
  }
}

const out = path.join(tmp, 'settlement.cjs')
await build({
  entryPoints: [path.join(root, 'src/core/parsers/shared/settlement.ts')],
  outfile: out, bundle: true, platform: 'node', format: 'cjs', target: 'node20', logLevel: 'silent',
})
const m = require(out)
{

  // —— 纯识别：命中 / 豁免 ——
  const texts = (摘要, 对方 = '', 附言 = '') => [
    { field: '摘要', value: 摘要 }, { field: '对方', value: 对方 }, { field: '附言', value: 附言 },
  ].filter(x => x.value)

  assert.equal(m.detectConsumeRepay(texts('信用卡还款'), cfg)?.word, '信用卡还款')
  assert.equal(m.detectConsumeRepay(texts('花呗还款'), cfg)?.word, '花呗还款')
  assert.equal(m.detectConsumeRepay(texts('京东白条还款'), cfg)?.word, '白条还款')
  assert.equal(m.detectConsumeRepay(texts('美团月付还款'), cfg)?.word, '月付还款')
  assert.equal(m.detectConsumeRepay(texts('消费', '抖音月付'), cfg)?.word, '抖音月付', '银行侧抖音月付还款不计收支')
  assert.equal(m.detectConsumeRepay(texts(''), cfg), null, '空文本不命中')
  assert.equal(m.detectConsumeRepay(texts('POS消费'), cfg), null, '普通消费不命中')
  // keep 优先：房贷还款含"还款"但整行保留
  assert.equal(m.detectConsumeRepay(texts('房贷还款'), cfg), null, '房贷还款应豁免')
  assert.equal(m.detectConsumeRepay(texts('本月月供'), cfg), null, '月供应豁免')
  assert.equal(m.detectConsumeRepay(texts('车贷扣款', '汽车金融'), cfg), null, '车贷应豁免')
  assert.equal(m.detectConsumeRepay(texts('房贷还款'), { consumeRepay: [], keep: [] }), null, '空词库不命中')
  // 对方/附言字段也能命中
  assert.equal(m.detectConsumeRepay(texts('转账', '', '花呗还款'), cfg)?.word, '花呗还款')
  assert.equal(m.detectConsumeRepay(texts('转账', '信用卡中心'), cfg), null, '对方机构名本身不含还款词，不命中')
}

// —— 打标：改 category 写元数据，不改 direction ——
{
  const r = row({ raw_json: { '交易摘要': '花呗还款' } })
  const meta = m.applySettlement(r, cfg)
  assert.ok(meta, '应打标')
  assert.equal(r.direction, 'expense', '方向保持资金流出事实')
  assert.equal(r.category, 'ignore', '分类归不计收支')
  assert.equal(r.raw_json.__settlement.kind, 'consume-repay')
  assert.equal(m.isSettlementRole(r.raw_json), true)
  // 幂等：重复打标不改 at
  const at = r.raw_json.__settlement.at
  assert.equal(m.applySettlement(r, cfg), null, '已生效不重复打标')
  assert.equal(r.raw_json.__settlement.at, at, 'at 不被刷新')
}

// —— 房贷不打标 ——
{
  const r = row({ raw_json: { '交易摘要': '房贷还款' } })
  assert.equal(m.applySettlement(r, cfg), null)
  assert.equal(r.category, '日常购物', '房贷保留原分类')
  assert.equal(m.isSettlementRole(r.raw_json), false)
}

// —— 守卫：收入 / 其它已解释行不覆盖 ——
{
  assert.equal(m.applySettlement(row({ direction: 'income', raw_json: { '交易摘要': '还款' } }), cfg), null)
  assert.equal(m.applySettlement(row({ raw_json: { '交易摘要': '还款', __manual_mark: { direction: 'income' } } }), cfg), null)
  assert.equal(m.applySettlement(row({ raw_json: { '交易摘要': '还款', __cross_dedup: { applied: true } } }), cfg), null)
  assert.equal(m.applySettlement(row({ raw_json: { '交易摘要': '还款', __not_counted: 'status' } }), cfg), null)
}

// —— 撤销后不再打标（重算幂等）——
{
  const r = row({ raw_json: { '交易摘要': '信用卡还款', __settlement: { kind: 'consume-repay', applied: false, restored: true } } })
  assert.equal(m.applySettlement(r, cfg), null, '撤销行不再打标')
}

console.log('settlement.test.mjs PASS | 还款识别 / 房贷豁免 / 打标幂等 / 守卫 / 撤销')
