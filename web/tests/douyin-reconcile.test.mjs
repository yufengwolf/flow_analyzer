// 抖音对账：平台退款配对、银行侧分笔退款退齐、银行卡尾号匹配（含退款行）。
import assert from 'node:assert/strict'
import { build } from 'esbuild'
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'

const require = createRequire(import.meta.url)
const root = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const tmp = fs.mkdtempSync(path.join(root, 'tests', '.tmp-douyin-reconcile-'))
process.on('exit', () => fs.rmSync(tmp, { recursive: true, force: true }))

const fakeStorage = `
export function getDB() {
  const rows = globalThis.__ROWS__
  return {
    exec(sql) { return String(sql).includes('FROM ledger_entries') ? rows : [] },
    run(sql, params = []) {
      const s = String(sql)
      if (!s.includes('UPDATE ledger_entries')) return
      const row = rows.find(r => r.id === params[params.length - 1])
      if (!row) return
      const m = s.match(/SET ([\\s\\S]+?) WHERE/)
      if (!m) return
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
fs.writeFileSync(fakePath, fakeStorage)

async function load(entry, name) {
  const out = path.join(tmp, `${name}.cjs`)
  await build({
    entryPoints: [path.join(root, entry)],
    outfile: out, bundle: true, platform: 'node', format: 'cjs',
    target: 'node20', logLevel: 'silent',
    plugins: [{ name: 'fake-storage', setup(b) {
      b.onResolve({ filter: /^\.\/storage$/ }, () => ({ path: fakePath }))
    } }],
  })
  return require(out)
}

const refunds = await load('src/core/refunds.ts', 'refunds')
const dedupe = await load('src/core/crossDedupe.ts', 'dedupe')

function row(id, time, amount, direction, source, raw = {}) {
  return {
    id, occurred_at: time, amount, direction, source,
    category: '', subcategory: '', counterparty: '', description: '', raw_category: '',
    payment_method: '', status: '', order_id: '', funding_source: null,
    raw_json: JSON.stringify(raw),
  }
}
const rawOf = r => JSON.parse(r.raw_json || '{}')

// ===== 1. 平台退款：同对方 + 同金额 + 24h 配对，并继承原单卡尾号 =====
{
  const rows = [
    row(1, '2026-08-19 11:35:22', 18.5, 'expense', 'douyin', {
      '收/支/其他': '支出', '交易对方': '抖音生活服务', '商品说明': '爆炒猪肝',
      '金额（元）': '18.50', '收/付款方式': '工商银行信用卡(9999)',
      '__funding_source': { bank: 'icbc', bankLabel: '工商银行', tail: '9999', raw: '工商银行信用卡(9999)' },
    }),
    row(2, '2026-08-19 11:37:23', 18.5, 'income', 'douyin', {
      '收/支/其他': '收入', '交易对方': '抖音生活服务', '商品说明': '退款',
      '金额（元）': '18.50', '收/付款方式': '退款', '交易单号': 'R1',
      '__refund_role': 'refund',
    }),
  ]
  globalThis.__ROWS__ = rows
  const res = await refunds.reconcileRefunds()
  assert.equal(res.paired, 1, '抖音退款应配对成功')
  assert.equal(res.unmatched, 0)
  const meta = rawOf(rows[1]).__refund_applied
  assert.equal(meta.action, 'net')
  assert.equal(meta.targetId, 1)
  assert.equal(meta.matchedBy, 'douyin-window')
  assert.equal(rawOf(rows[1]).__funding_source.tail, '9999', '退款行继承原单卡尾号')
  assert.equal(rows[1].category, 'ignore')
  assert.equal(meta.offset, true, '全额退款应抵消')
}

// ===== 2. 银行侧抖音退款：隔日两笔部分退款退齐同一原单 =====
{
  const rows = [
    row(10, '2025-10-06 10:39:01', 455.18, 'expense', 'icbc', {
      '摘要': '消费', '对方户名': '抖音支付科技有限公司',
      '__account_scope': '徐|1249', '__funding_source': { bank: 'icbc', tail: '1249' },
    }),
    row(11, '2025-10-07 20:17:20', 215.57, 'income', 'icbc', {
      '摘要': '退款', '对方户名': '抖音支付科技有限公司',
      '__account_scope': '徐|1249', '__funding_source': { bank: 'icbc', tail: '1249' },
    }),
    row(12, '2025-10-08 19:55:47', 239.61, 'income', 'icbc', {
      '摘要': '退款', '对方户名': '抖音支付科技有限公司',
      '__account_scope': '徐|1249', '__funding_source': { bank: 'icbc', tail: '1249' },
    }),
  ]
  globalThis.__ROWS__ = rows
  const res = await refunds.reconcileRefunds()
  assert.equal(res.paired, 2, '两笔部分退款都应配对')
  assert.equal(res.unmatched, 0)
  const m1 = rawOf(rows[1]).__refund_applied
  const m2 = rawOf(rows[2]).__refund_applied
  assert.equal(m1.targetId, 10)
  assert.equal(m2.targetId, 10)
  assert.equal(m1.offset, false)
  assert.equal(m2.offset, true, '第二笔退齐后按全额抵消')
  const target = rawOf(rows[0]).__refund_applied
  assert.equal(target.totalRefunded, 455.18)
  assert.equal(target.offset, true)
  assert.equal(rows[0].category, 'ignore')
}

// ===== 3. 银行卡匹配：抖音支出与银行扣款按卡尾号去重 =====
{
  const rows = [
    row(20, '2023-10-04 13:06:16', 35.8, 'expense', 'icbc', {
      '摘要': '消费', '对方户名': '抖音支付',
      '__funding_source': { bank: 'icbc', bankLabel: '工商银行', tail: '5600', raw: '621226...5600' },
    }),
    row(21, '2023-10-04 13:06:16', 35.8, 'expense', 'douyin', {
      '收/支/其他': '支出', '金额（元）': '35.80', '收/付款方式': '工商银行借记卡(5600)',
      '交易对方': '抖音生活服务',
    }),
  ]
  globalThis.__ROWS__ = rows
  const res = await dedupe.reconcileCrossDedupe()
  assert.equal(res.deduped, 1, '抖音平台行应与银行扣款去重')
  const m = rawOf(rows[0]).__cross_dedup
  assert.equal(m.platformId, 21)
  assert.equal(m.platform, '抖音')
  assert.equal(m.matchedBy, 'funding')
  assert.equal(rows[0].category, 'ignore')
}

// ===== 4. 银行卡匹配：退款行继承尾号后，银行退款入账也去重 =====
{
  const rows = [
    row(30, '2026-08-19 11:37:23', 18.5, 'income', 'douyin', {
      '收/支/其他': '收入', '商品说明': '退款', '金额（元）': '18.50',
      '__refund_role': 'refund',
      '__funding_source': { bank: 'icbc', bankLabel: '工商银行', tail: '9999', raw: '工商银行信用卡(9999)' },
    }),
    row(31, '2026-08-19 11:37:24', 18.5, 'income', 'icbc', {
      '摘要': '退款', '对方户名': '抖音支付科技有限公司',
      '__funding_source': { bank: 'icbc', bankLabel: '工商银行', tail: '9999', raw: '621226...9999' },
    }),
  ]
  globalThis.__ROWS__ = rows
  const res = await dedupe.reconcileCrossDedupe()
  assert.equal(res.deduped, 1, '银行退款入账应与抖音退款行去重')
  const m = rawOf(rows[1]).__cross_dedup
  assert.equal(m.platformId, 30)
  assert.equal(m.matchedBy, 'funding')
}

console.log('douyin-reconcile test passed: platform refund / bank partial refunds / card-tail dedupe for expense & refund')
