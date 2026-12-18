// 存疑标记：银行卡补充通道 / 独立退款 → __review（第四条正交轴，默认不影响计入）。
import assert from 'node:assert/strict'
import { build } from 'esbuild'
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'

const require = createRequire(import.meta.url)
const root = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const tmp = fs.mkdtempSync(path.join(root, 'tests', '.tmp-review-'))

function stub(name, source) {
  const p = path.join(tmp, name)
  fs.writeFileSync(p, source)
  return p
}

const storageStub = stub('storage.mjs', `
export function getDB() { return globalThis.__RV_DB__ }
`)
const auditStub = stub('audit.mjs', `
export function logChange(_db, args) { (globalThis.__RV_CHANGES__ ||= []).push(args) }
`)
const registryStub = stub('registry.mjs', `
export function isBankSource(source) { return source === 'icbc' || source === 'abc' }
const HINTS = [
  { re: /支付宝/, label: '支付宝' },
  { re: /微信|财付通/, label: '微信' },
  { re: /京东/, label: '京东' },
]
export function supportedPlatformOfText(text) {
  for (const h of HINTS) if (h.re.test(text)) return { key: h.label, label: h.label }
  return null
}
`)
const rulesStub = stub('rules.mjs', `
export function isRefundRole(raw) { return raw && raw.__refund_role === 'refund' }
`)

try {
  const out = path.join(tmp, 'review.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/review.ts')],
    outfile: out,
    bundle: true,
    platform: 'node',
    format: 'cjs',
    target: 'node20',
    logLevel: 'silent',
    plugins: [{
      name: 'review-stubs',
      setup(b) {
        b.onResolve({ filter: /^\.\/storage$/ }, () => ({ path: storageStub }))
        b.onResolve({ filter: /^\.\/audit$/ }, () => ({ path: auditStub }))
        b.onResolve({ filter: /^\.\/parsers\/registry$/ }, () => ({ path: registryStub }))
        b.onResolve({ filter: /^\.\/parsers\/shared\/rules$/ }, () => ({ path: rulesStub }))
      },
    }],
  })
  const { reconcileReview, resolveReview, reviewOf } = require(out)

  // 一并编译真实的 counting.ts（stub 掉 rules），验证存疑不影响计入
  const countOut = path.join(tmp, 'counting.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/counting.ts')],
    outfile: countOut,
    bundle: true, platform: 'node', format: 'cjs', target: 'node20', logLevel: 'silent',
    plugins: [{
      name: 'counting-stubs',
      setup(b) {
        b.onResolve({ filter: /^\.\/parsers\/shared\/rules$/ }, () => ({ path: rulesStub }))
      },
    }],
  })
  const { isCounted } = require(countOut)

  function row(id, source, direction, raw, category = '日常购物') {
    return {
      id, occurred_at: '2026-01-01 10:00:00', amount: 100, direction, source,
      counterparty: 'X', description: '', raw_category: '', category, subcategory: '未分类',
      raw_json: JSON.stringify(raw || {}),
    }
  }

  const rows = [
    row(1, 'icbc', 'expense', { '交易摘要': '支付宝快捷支付' }),              // 银行支出命中支付宝 → bank-unmatched
    row(2, 'abc', 'income', { '摘要': '工资' }),                             // 银行收入无平台标注 → 不存疑
    row(3, 'alipay', 'income', { __refund_role: 'refund', __refund_applied: { action: 'standalone' } }), // 独立退款 → refund-unmatched
    row(4, 'wechat', 'expense', { '商品': '便利店' }),                        // 平台行 → 不存疑
    row(5, 'icbc', 'expense', { __cross_dedup: { applied: true } }),          // 已去重 → 不存疑
    row(6, 'icbc', 'income', { __refund_role: 'refund', __refund_applied: { applied: true, action: 'net' } }), // 已配对退款 → 不存疑
    row(7, 'alipay', 'income', { __refund_role: 'refund', __refund_applied: { action: 'standalone' } }, 'ignore'), // 独立退款本身 category=ignore，仍须标 refund-unmatched
    row(8, 'icbc', 'expense', { '交易摘要': '信用卡还款', __settlement: { kind: 'consume-repay', applied: true } }, 'ignore'), // 消费信贷还款 → 不存疑
    row(9, 'icbc', 'expense', { '交易摘要': 'POS消费' }),                    // 线下刷卡无平台标注 → 不存疑
    row(10, 'abc', 'income', { '对手信息': '财付通退款' }),                   // 银行收入命中微信 → bank-unmatched
    row(11, 'icbc', 'expense', { '对手信息': '京东商城平台商户' }),           // 京东银行支出 → bank-unmatched
    row(12, 'abc', 'expense', { '交易附言': '财付通-微信支付-叮咚买菜' }),     // 叮咚买菜走微信通道 → 标注平台，存疑
    row(13, 'icbc', 'expense', { '交易摘要': '美团外卖' }),                  // 未支持平台关键词 → 不存疑
  ]

  globalThis.__RV_CHANGES__ = []
  globalThis.__RV_DB__ = {
    exec(sql, params = []) {
      const s = String(sql)
      if (s.includes('FROM ledger_entries WHERE id = ?')) return rows.filter(r => r.id === params[0])
      if (s.includes('FROM ledger_entries')) return rows
      return []
    },
    run(sql, params = []) {
      const s = String(sql)
      if (s.includes('UPDATE ledger_entries SET raw_json = ? WHERE id = ?')) {
        const r = rows.find(x => x.id === params[1])
        if (r) r.raw_json = params[0]
      }
    },
    async save() {},
  }

  // ===== 首次扫描：命中平台的银行行(4笔) + 独立退款(2笔) 共标 6 次 =====
  const first = await reconcileReview()
  assert.equal(first.marked, 6, '支付宝/微信收入/京东/微信通道 + 独立退款(2笔) 共标 6 次')
  assert.equal(first.cleared, 0)
  assert.equal(reviewOf(rows[0]).reason, 'bank-unmatched', '银行支出命中支付宝 → 存疑')
  assert.equal(reviewOf(rows[0]).platform, '支付宝', '存疑元数据带命中平台')
  assert.equal(reviewOf(rows[1]), null, '银行收入无平台标注不存疑')
  assert.equal(reviewOf(rows[2]).reason, 'refund-unmatched', '独立退款未找到原单')
  assert.equal(reviewOf(rows[6]).reason, 'refund-unmatched', 'ignore 分类的独立退款仍标存疑')
  assert.equal(reviewOf(rows[3]), null, '平台行不存疑')
  assert.equal(reviewOf(rows[4]), null, '已去重银行行不存疑')
  assert.equal(reviewOf(rows[5]), null, '已配对退款不存疑')
  assert.equal(reviewOf(rows[7]), null, '消费信贷还款自带解释，不存疑')
  assert.equal(reviewOf(rows[8]), null, '线下 POS 无平台标注不存疑')
  assert.equal(reviewOf(rows[9]).reason, 'bank-unmatched', '银行收入命中财付通 → 存疑')
  assert.equal(reviewOf(rows[9]).platform, '微信', '财付通归一为微信')
  assert.equal(reviewOf(rows[10]).reason, 'bank-unmatched', '京东支出存疑')
  assert.equal(reviewOf(rows[11]).reason, 'bank-unmatched', '叮咚买菜经微信通道 → 标注平台，存疑')
  assert.equal(reviewOf(rows[12]), null, '美团未支持平台不存疑')
  assert.equal(reviewOf(rows[0]).state, 'pending')

  // ===== 幂等：再次扫描不新增，at 不变 =====
  const at1 = reviewOf(rows[0]).at
  const second = await reconcileReview()
  assert.equal(second.marked, 0, '重复扫描不再新增标记')
  assert.equal(second.preserved, 6, '已标记行被保留')
  assert.equal(reviewOf(rows[0]).at, at1, '幂等保留原 at')

  // ===== 默认不影响计入：存疑行照常计入 =====
  assert.equal(isCounted(rows[0]), true, '银行支出存疑仍计入')
  assert.equal(isCounted(rows[1]), true, '银行收入照常计入')
  assert.equal(isCounted(rows[2]), true, '独立退款存疑仍计入（report 侧按负支出冲减）')

  // ===== 自动消解：银行行被去重后 pending 被清除 =====
  const r5raw = JSON.parse(rows[0].raw_json)
  r5raw.__cross_dedup = { applied: true }
  rows[0].raw_json = JSON.stringify(r5raw)
  const third = await reconcileReview()
  assert.equal(third.cleared, 1, '已被去重的银行行存疑自动清除')
  assert.equal(reviewOf(rows[0]), null)

  // ===== 自动消解：平台标注消失（如重导后文本变化）→ pending 清除 =====
  const r10 = JSON.parse(rows[10].raw_json)
  delete r10['对手信息']
  r10['交易摘要'] = 'POS消费'
  rows[10].raw_json = JSON.stringify(r10)
  const clearedNoPlatform = await reconcileReview()
  assert.equal(clearedNoPlatform.cleared, 1, '不再标注平台的银行行存疑自动清除')
  assert.equal(reviewOf(rows[10]), null)

  // ===== 人工确认：confirmed / dismissed 只作用于 pending =====
  const ok = await resolveReview(3, 'dismissed', '其实是已退款的重复行')
  assert.equal(ok, true)
  assert.equal(reviewOf(rows[2]).state, 'resolved')
  assert.equal(reviewOf(rows[2]).decision, 'dismissed')
  assert.equal(reviewOf(rows[2]).note, '其实是已退款的重复行')
  assert.equal(globalThis.__RV_CHANGES__.at(-1).action, 'review_resolved', '人工确认写处理记录')
  const resolvedAt = reviewOf(rows[2]).at

  // resolved 后重复扫描不改写
  const fourth = await reconcileReview()
  assert.equal(fourth.preserved >= 2, true)
  assert.equal(reviewOf(rows[2]).at, resolvedAt, 'resolved 状态不再被扫描改写')

  // 非 pending 行不能 resolve
  assert.equal(await resolveReview(3, 'confirmed'), false, '已 resolved 的行不能再次确认')
  assert.equal(await resolveReview(999, 'confirmed'), false, '不存在的行返回 false')

  console.log('review.test.mjs PASS')
} finally {
  fs.rmSync(tmp, { recursive: true, force: true })
}
