// 跨平台去重匹配机制回归：金额是硬门槛、卡尾号从收/付款方式即时解析、
// 几小时窗口不会跨金额误配、小额容差只在同卡尾号强锚点下生效。
import assert from 'node:assert/strict'
import { build } from 'esbuild'
import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const tmp = mkdtempSync(path.join(tmpdir(), 'fa-dedupe-mech-'))

const fakeStorage = `
export function getDB() {
  const rows = globalThis.__ROWS__
  return {
    exec(sql) { if (String(sql).includes('FROM ledger_entries')) return rows; return [] },
    run(sql, params = []) {
      const s = String(sql); if (!s.includes('UPDATE ledger_entries')) return
      const row = rows.find(r => r.id === params[params.length - 1]); if (!row) return
      const m = s.match(/SET ([\\s\\S]+?) WHERE/); if (!m) return
      let pi = 0
      m[1].split(',').forEach(assign => {
        const mm = assign.trim().match(/^([\\w]+)\\s*=\\s*(.+)$/)
        if (!mm) return
        const col = mm[1], val = mm[2].trim()
        if (val === '?') row[col] = params[pi++]
        else row[col] = val.replace(/^'(.*)'$/, '$1')
      })
    },
    async save() {},
  }
}
`
const fakePath = path.join(tmp, 'storage.mjs')
writeFileSync(fakePath, fakeStorage)
const out = path.join(tmp, 'crossDedupe.cjs')
await build({
  entryPoints: [path.join(root, 'src/core/crossDedupe.ts')],
  outfile: out, bundle: true, platform: 'node', format: 'cjs', target: 'node20', logLevel: 'silent',
  plugins: [{ name: 'fake-storage', setup(b) {
    b.onResolve({ filter: /storage$/ }, a =>
      a.path === './storage' && a.importer.endsWith('crossDedupe.ts') ? { path: fakePath } : undefined)
  } }],
})
const { reconcileCrossDedupe, DEDUPE_WINDOW_SECONDS, AMOUNT_TOLERANCE_CENTS } = require(out)

function row(id, time, amount, direction, source, raw = {}) {
  return {
    id, occurred_at: time, amount, direction, source,
    category: '', subcategory: '', counterparty: '', description: '', raw_category: '', status: '',
    raw_json: JSON.stringify(raw),
  }
}
const rawOf = r => JSON.parse(r.raw_json || '{}')
function metaOf(rows, id) { return rawOf(rows.find(r => r.id === id)).__cross_dedup || null }

// 时间窗必须是几个小时，金额容差是分位级（几元）
assert.ok(DEDUPE_WINDOW_SECONDS >= 3 * 3600, `时间窗应为几个小时，实际 ${DEDUPE_WINDOW_SECONDS}s`)
assert.equal(AMOUNT_TOLERANCE_CENTS, 500, '红包金额容差应为 500 分')

// ===== 用例 1：不同金额即使时间只差 1 秒、同卡尾号，也绝不能互配（2778 vs 21.98） =====
{
  const rows = [
    row(1, '2026-02-07 23:31:27', 2778, 'expense', 'icbc', { '摘要': '消费', '__funding_source': { bank: 'icbc', tail: '1249' } }),
    row(2, '2026-02-07 23:31:26', 21.98, 'expense', 'alipay', { '收/付款方式': '工商银行储蓄卡(1249)' }),
  ]
  globalThis.__ROWS__ = rows
  const res = await reconcileCrossDedupe()
  assert.equal(res.deduped, 0, '2778 与 21.98 即使同卡相邻也不得互配')
  assert.equal(metaOf(rows, 1), null)
}

// ===== 用例 2：平台行无 __funding_source 标记，但收/付款方式原文可即时解析出同尾号 =====
// 2778 差 244 秒应命中；且 4 小时窗口下不会额外引入误配。
{
  const rows = [
    row(10, '2026-02-07 23:27:23', 2778, 'expense', 'alipay', { '交易状态': '交易成功', '收/付款方式': '工商银行储蓄卡(1249)' }),
    row(11, '2026-02-07 23:31:27', 2778, 'expense', 'icbc', { '摘要': '消费', '__funding_source': { bank: 'icbc', tail: '1249' } }),
    // 一大一小两个不同金额的干扰行，时间都在窗口内
    row(12, '2026-02-07 23:31:30', 21.98, 'expense', 'alipay', { '收/付款方式': '工商银行储蓄卡(1249)' }),
  ]
  globalThis.__ROWS__ = rows
  const res = await reconcileCrossDedupe()
  assert.equal(res.deduped, 1, '2778 应命中一笔，21.98 不应被凑进来')
  const m = metaOf(rows, 11)
  assert.equal(m.platformId, 10, '银行 2778 应配到平台 2778')
  assert.equal(m.matchedBy, 'funding', '应从收/付款方式解析出尾号，走强锚点')
  assert.equal(m.diffSeconds, 244)
}

// ===== 用例 3：21.98 三笔同额，退款银行行应配到 1 秒差的那笔，而非几百秒外的支出 =====
{
  const rows = [
    row(20, '2026-10-03 13:22:16', 21.98, 'expense', 'alipay', { '收/付款方式': '工商银行储蓄卡(1249)' }),
    row(21, '2026-10-03 13:29:04', 21.98, 'income', 'alipay', { '收/付款方式': '工商银行储蓄卡(1249)', '交易状态': '退款成功', '__refund_role': 'refund' }),
    row(22, '2026-10-03 13:29:05', 21.98, 'income', 'icbc', { '摘要': '退款', '__funding_source': { bank: 'icbc', tail: '1249' } }),
  ]
  globalThis.__ROWS__ = rows
  const res = await reconcileCrossDedupe()
  assert.equal(res.deduped, 1, '三笔同额只应去重银行侧那一笔')
  const m = metaOf(rows, 22)
  assert.equal(m.platformId, 21, '银行退款应配到 1 秒差的平台退款行，而非 409 秒外的支出')
  assert.ok(m.diffSeconds <= 2)
}

// ===== 用例 4：小额容差只在同卡尾号强锚点下生效；无尾号摘要兜底绝不用容差 =====
{
  const rows = [
    // 同卡尾号 + 金额差 ¥0.50 + 15s → 命中容差
    row(30, '2024-01-08 10:36:48', 89.70, 'expense', 'alipay', { '收/付款方式': '工商银行储蓄卡(1249)' }),
    row(31, '2024-01-08 10:37:03', 89.20, 'expense', 'icbc', { '摘要': '消费', '__funding_source': { bank: 'icbc', tail: '1249' } }),
    // 无尾号，仅摘要关键词命中平台 + 金额差 ¥0.50 → 不得用容差
    row(32, '2024-01-09 10:00:00', 50.00, 'expense', 'alipay', { '收/付款方式': '余额宝' }),
    row(33, '2024-01-09 10:00:05', 49.50, 'expense', 'icbc', { '摘要': '消费', '对方户名': '支付宝（中国）网络技术有限公司' }),
  ]
  globalThis.__ROWS__ = rows
  const res = await reconcileCrossDedupe()
  assert.equal(res.deduped, 1, '只有同卡尾号那一笔可用金额容差')
  const near = metaOf(rows, 31)
  assert.equal(near.matchedBy, 'funding-near')
  assert.equal(near.amountDeltaCents, 50, '应记录平台比银行多 ¥0.50')
  assert.equal(metaOf(rows, 33), null, '无尾号摘要兜底不得用金额容差匹配')
}

// ===== 用例 5：银行一笔合并扣款 = 平台多条原始支出之和（支付宝拆分支付） =====
// 真实库典型：银行 ¥1063.82 = 支付宝 4 条支出之和（5 秒差，同为工行 1249）。
// 单笔金额与银行相差都远超容差，一对一三轮都不命中，必须用原始金额做子集和。
{
  const rows = [
    row(40, '2026-05-03 20:15:38', 60.00, 'expense', 'alipay', { '收/支': '支出', '金额': '60.00', '收/付款方式': '工商银行储蓄卡(1249)' }),
    row(41, '2026-05-03 20:15:38', 40.50, 'expense', 'alipay', { '收/支': '支出', '金额': '40.50', '收/付款方式': '工商银行储蓄卡(1249)' }),
    row(42, '2026-05-03 20:15:43', 100.50, 'expense', 'icbc', { '摘要': '消费', '__funding_source': { bank: 'icbc', tail: '1249' } }),
  ]
  globalThis.__ROWS__ = rows
  const res = await reconcileCrossDedupe()
  assert.equal(res.deduped, 1, '银行合并扣款应被去重一笔')
  const m = metaOf(rows, 42)
  assert.equal(m.matchedBy, 'merged', '应走合并扣款子集和匹配')
  assert.deepEqual(m.mergedPlatformIds, [40, 41], '应命中两条平台明细')
  assert.equal(m.fundingKey, 'icbc:1249', '合并匹配也应记录卡尾号强锚点')
  assert.equal(m.diffSeconds, 5)
  const deduped42 = rows.find(r => r.id === 42)
  assert.equal(deduped42.direction, 'expense', '去重不改方向，保持账单原值 expense')
  assert.equal(deduped42.category, 'ignore', '去重只把分类改为 ignore')
  assert.equal(metaOf(rows, 42).applied, true, 'raw_json 写入 __cross_dedup.applied')
}

// ===== 用例 6：合并扣款绝不能跨金额或跨卡尾号凑数 =====
{
  const rows = [
    // 同尾号但金额相加不等于银行金额（30+20=50 ≠ 60）
    row(50, '2026-04-20 17:52:07', 30.00, 'expense', 'alipay', { '收/支': '支出', '金额': '30.00', '收/付款方式': '工商银行储蓄卡(1249)' }),
    row(51, '2026-04-20 17:52:07', 20.00, 'expense', 'alipay', { '收/支': '支出', '金额': '20.00', '收/付款方式': '工商银行储蓄卡(1249)' }),
    // 另一张卡，金额能对上但尾号不同（25+35=60，跨卡不算）
    row(52, '2026-04-20 17:52:07', 25.00, 'expense', 'alipay', { '收/支': '支出', '金额': '25.00', '收/付款方式': '建设银行储蓄卡(5506)' }),
    row(53, '2026-04-20 17:52:07', 35.00, 'expense', 'alipay', { '收/支': '支出', '金额': '35.00', '收/付款方式': '建设银行储蓄卡(5506)' }),
    row(54, '2026-04-20 17:52:12', 60.00, 'expense', 'icbc', { '摘要': '消费', '__funding_source': { bank: 'icbc', tail: '1249' } }),
  ]
  globalThis.__ROWS__ = rows
  const res = await reconcileCrossDedupe()
  assert.equal(res.deduped, 0, '金额不符或跨卡尾号都不得凑成合并匹配')
  assert.equal(metaOf(rows, 54), null)
}

// ===== 用例 7：合并扣款用账单原始金额相加，不受退款净额化影响 =====
// 平台行 amount 被改成净额（如部分退款后），但 raw 金额仍是原值；银行扣款对应原值之和。
{
  const rows = [
    row(60, '2026-05-03 20:15:38', 100.00, 'expense', 'alipay', { '收/支': '支出', '金额': '278.82', '收/付款方式': '工商银行储蓄卡(1249)' }),
    row(61, '2026-05-03 20:15:38', 228.50, 'expense', 'alipay', { '收/支': '支出', '金额': '228.50', '收/付款方式': '工商银行储蓄卡(1249)' }),
    row(62, '2026-05-03 20:15:43', 507.32, 'expense', 'icbc', { '摘要': '消费', '__funding_source': { bank: 'icbc', tail: '1249' } }),
  ]
  globalThis.__ROWS__ = rows
  const res = await reconcileCrossDedupe()
  assert.equal(res.deduped, 1, '应按原始金额 278.82+228.50=507.32 命中')
  const m = metaOf(rows, 62)
  assert.equal(m.matchedBy, 'merged')
  assert.deepEqual(m.mergedPlatformIds, [60, 61])
}

console.log('Cross-dedupe mechanism tests passed: amount gate / funding-from-payment-text / best-pair / tolerance-only-under-strong-anchor / hours-window / merged-split-debit')
