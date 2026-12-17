// 混合支付金额不等候选关联（§4.4 第二层）：bank-unmatched 行挂同卡尾号+时间窗+金额不等的疑似订单；纯线索不抵消。
import assert from 'node:assert/strict'
import { build } from 'esbuild'
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'

const require = createRequire(import.meta.url)
const root = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const tmp = fs.mkdtempSync(path.join(root, 'tests', '.tmp-fundcand-'))
process.on('exit', () => fs.rmSync(tmp, { recursive: true, force: true }))

const stub = (name, src) => { const p = path.join(tmp, name); fs.writeFileSync(p, src); return p }
const storageStub = stub('storage.mjs', `export function getDB() { return globalThis.__FC_DB__ }`)
const reviewStub = stub('review.mjs', `export function reviewOf(e) { return globalThis.__FC_REVIEWS__?.[e.id] || null }`)
const dedupeStub = stub('dedupe.mjs', `export const DEDUPE_WINDOW_SECONDS = 4 * 3600`)

const out = path.join(tmp, 'fundcand.cjs')
await build({
  entryPoints: [path.join(root, 'src/core/fundingCandidate.ts')],
  outfile: out, bundle: true, platform: 'node', format: 'cjs', target: 'node20', logLevel: 'silent',
  plugins: [{
    name: 'fc-stubs',
    setup(b) {
      b.onResolve({ filter: /^\.\/storage$/ }, () => ({ path: storageStub }))
      b.onResolve({ filter: /^\.\/review$/ }, () => ({ path: reviewStub }))
      b.onResolve({ filter: /^\.\/crossDedupe$/ }, () => ({ path: dedupeStub }))
    },
  }],
})
const { reconcileFundingCandidates, fundingCandidatesOf } = require(out)

let passed = 0
const ok = (c, m) => { assert.ok(c, m); passed++ }
const eq = (a, b, m) => { assert.equal(a, b, m); passed++ }

function split(raw, tail) {
  return { raw, sources: [
    { kind: 'bank', raw, bank: 'icbc', bankLabel: '工商银行', tail },
    { kind: 'virtual', raw: '余额宝', label: '余额宝' },
    { kind: 'discount', raw: '工商银行立减金', label: '工商银行立减金' },
  ], mixed: true, count: 3 }
}
function row(id, opt) {
  return {
    id, occurred_at: opt.t, amount: opt.amt, direction: opt.dir || 'expense', source: opt.src,
    counterparty: opt.cp || '', description: opt.desc || '', raw_category: '', category: '日常购物', subcategory: '',
    raw_json: JSON.stringify(opt.raw || {}),
  }
}

// 银行行：金额 2649.27，bank-unmatched；平台行：3499.02 混合支付同尾号 1249，时间差 1 分钟
const bankRaw = { __funding_source: { bank: 'icbc', bankLabel: '工商银行', tail: '1249', raw: 'x' }, '交易摘要': '支付宝快捷支付' }
const rows = [
  row(1, { t: '2026-02-05 00:09:08', amt: 2649.27, src: 'icbc', cp: '支付宝', raw: bankRaw }),
  row(2, { t: '2026-02-05 00:08:00', amt: 3499.02, src: 'alipay', cp: '全棉店', desc: '购物金充值',
    raw: { __funding_split: split('工商银行储蓄卡(1249)&余额宝&工商银行立减金', '1249') } }),
  // 平台金额更小 → 不应成为候选（差额方向反了）
  row(3, { t: '2026-02-05 00:09:00', amt: 100, src: 'alipay', desc: '小额',
    raw: { __funding_split: split('工商银行储蓄卡(1249)&余额宝', '1249') } }),
  // 卡尾号不同 → 不应成为候选
  row(4, { t: '2026-02-05 00:09:00', amt: 5000, src: 'wechat', desc: '别卡',
    raw: { __funding_split: split('建设银行(8888)&零钱', '8888') } }),
  // 超出 4 小时窗 → 不应成为候选
  row(5, { t: '2026-02-05 20:00:00', amt: 5000, src: 'alipay', desc: '超时',
    raw: { __funding_split: split('工商银行储蓄卡(1249)&红包', '1249') } }),
]

globalThis.__FC_REVIEWS__ = {
  1: { state: 'pending', reason: 'bank-unmatched', at: 'x' }, // 银行行存疑
}
globalThis.__FC_DB__ = {
  exec(sql) { if (String(sql).includes('FROM ledger_entries')) return rows; return [] },
  run(sql, params) {
    if (String(sql).includes('UPDATE ledger_entries SET raw_json = ? WHERE id = ?')) {
      const r = rows.find(x => x.id === params[1]); if (r) r.raw_json = params[0]
    }
  },
  async save() {},
}

// ===== 首次扫描 =====
const r1 = await reconcileFundingCandidates()
ok(r1.marked >= 1, '银行行应挂上候选')
const meta = fundingCandidatesOf(rows[0])
ok(meta && meta.candidates.length === 1, `应恰好 1 笔候选，实际 ${meta?.candidates?.length}`)
eq(meta.candidates[0].id, 2, '候选是平台行 2（金额更大、同尾号、时间窗内）')
ok(meta.candidates[0].reason.includes('不自动抵消'), '候选说明声明不抵消')
ok(!meta.candidates[0].reason.includes('立减金占'), '不反推分摊额')

// 金额/方向未被改写
eq(rows[0].amount, 2649.27, '银行金额未被候选流程改动')
eq(rows[0].direction, 'expense', '银行方向未被候选流程改动')

// ===== 幂等：at 不刷新 =====
const at1 = meta.at
const r2 = await reconcileFundingCandidates()
eq(r2.marked, 0, '候选集一致不重复写')
eq(fundingCandidatesOf(rows[0]).at, at1, '幂等保留原 at')
ok(r2.preserved >= 1, 'preserved 计数')

// ===== 去重成功后清候选 =====
globalThis.__FC_REVIEWS__[1] = null
const r3 = await reconcileFundingCandidates()
eq(fundingCandidatesOf(rows[0]), null, '存疑消除后候选被清除')
ok(r3.cleared >= 1, 'cleared 计数')

// ===== resolved 保留候选 =====
globalThis.__FC_REVIEWS__[1] = { state: 'pending', reason: 'bank-unmatched', at: 'x' }
await reconcileFundingCandidates()
const at2 = fundingCandidatesOf(rows[0]).at
globalThis.__FC_REVIEWS__[1] = { state: 'resolved', reason: 'bank-unmatched', at: 'x', decision: 'confirmed' }
await reconcileFundingCandidates()
ok(fundingCandidatesOf(rows[0]) !== null, 'resolved 保留候选供追溯')
eq(fundingCandidatesOf(rows[0]).at, at2, 'resolved 不刷新候选 at')

// ===== 非银行存疑行不产候选 =====
globalThis.__FC_REVIEWS__[1] = null
const r4 = await reconcileFundingCandidates()
eq(r4.marked, 0, '非存疑行不产候选')

console.log(`funding-candidate: ${passed} assertions passed`)
