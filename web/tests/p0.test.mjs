import assert from 'node:assert/strict'
import { build } from 'esbuild'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const tmp = mkdtempSync(path.join(tmpdir(), 'flow-analyzer-p0-'))

const fakeStorage = `
export function getDB() {
  const rows = globalThis.__FAKE_ROWS__
  return {
    exec(sql) {
      if (String(sql).includes('FROM ledger_entries')) return rows
      return []
    },
    run(sql, params = []) {
      const s = String(sql)
      if (!s.includes('UPDATE ledger_entries')) return
      const row = rows.find(r => r.id === params[params.length - 1])
      if (!row) return
      // 按实际 SET 列赋值，兼容 refunds.ts 去掉 direction 后的 UPDATE。
      // 注意：本段代码在模板字符串里，正则的反斜杠必须双写。
      const setMatch = s.match(/SET ([\\s\\S]+?) WHERE/)
      if (!setMatch) return
      const cols = setMatch[1].split(',').map(c => c.trim().replace(/=\\s*\\?$/, '').trim())
      cols.forEach((col, i) => { row[col] = params[i] })
    },
    async save() {},
  }
}
`

try {
  // ===== P0-1：指纹 =====
  const tableOut = path.join(tmp, 'table.cjs')
  const fpOut = path.join(tmp, 'fingerprint.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/parsers/shared/table.ts')],
    outfile: tableOut,
    bundle: true,
    platform: 'node',
    format: 'cjs',
    target: 'node20',
    logLevel: 'silent',
    external: ['pdfjs-dist', 'xlsx'],
  })
  await build({
    entryPoints: [path.join(root, 'src/core/parsers/shared/fingerprint.ts')],
    outfile: fpOut,
    bundle: true,
    platform: 'node',
    format: 'cjs',
    target: 'node20',
    logLevel: 'silent',
  })
  const { parseTableRows } = require(tableOut)
  const { computeFingerprint } = require(fpOut)

  const jdSpec = {
    key: 'jd', label: '京东', required: [], fingerprintMode: 'row',
    fields: {
      occurred: ['交易时间'], counterparty: ['商户名称'], description: ['交易说明'],
      amount: ['金额'], rawCategory: ['交易分类'], paymentMethod: ['收/付款方式'],
      status: ['交易状态'], orderId: ['交易订单号'], rawDir: ['收/支'],
    },
  }
  const jdCols = ['交易时间', '商户名称', '交易说明', '金额', '收/付款方式', '交易状态', '收/支', '交易分类', '交易订单号']
  const jdRows = [
    ['2026-01-01 10:00:00', '京东超市', '纸巾', '25.00', '白条', '交易成功', '支出', '日用', 'JD001'],
    ['2026-01-01 10:00:00', '京东超市', '键盘', '199.00', '白条', '交易成功', '支出', '数码', 'JD001'],
  ]
  const parsed = parseTableRows(jdSpec, { columns: jdCols, rows: jdRows })
  assert.equal(parsed.length, 2, '京东两行都应解析出来')
  assert.notEqual(parsed[0].fingerprint(), parsed[1].fingerprint(), '同订单号不同商品必须不同指纹')

  const again = parseTableRows(jdSpec, { columns: jdCols, rows: [jdRows[0]] })
  assert.equal(again[0].fingerprint(), parsed[0].fingerprint(), '同一行重导必须得到同一指纹')

  // ===== P0-1b：平台快照行自带退款标记，不再清零删除且必须有备注 =====
  const snapRows = [
    ['2026-06-22 00:13:23', '京东平台商户', '手机', '7499.00(已全额退款)', '农行', '交易成功', '不计收支', '手机通讯', 'JD-FULL'],
    ['2026-06-22 00:13:23', '京东平台商户', '手机', '343.60(已退款166.18)', '农行', '交易成功', '支出', '手机通讯', 'JD-PART'],
  ]
  const snapParsed = parseTableRows(jdSpec, { columns: jdCols, rows: snapRows })
  assert.equal(snapParsed[0].amount, 7499, '京东全额快照应保留原金额，不能再变成 0')
  assert.equal(snapParsed[0].direction, 'ignore', '京东全额快照应转 ignore')
  assert.equal(snapParsed[0].raw_json.__refund_snapshot.kind, 'full')
  assert.ok(snapParsed[0].raw_json.__refund_snapshot.note.includes('已全额退款'), '全额快照必须有可追溯备注')
  assert.equal(snapParsed[1].amount, 177.42, '京东部分退款快照应存净额 343.60-166.18')
  assert.equal(snapParsed[1].raw_json.__refund_snapshot.kind, 'partial')
  assert.ok(snapParsed[1].raw_json.__refund_snapshot.note.includes('原 ¥343.60'), '部分退款必须备注原金额')
  const mappedFull = Object.fromEntries(jdCols.map((c, i) => [c, snapRows[0][i]]))
  const oldFullFp = computeFingerprint({
    source: 'jd', order_id: 'JD-FULL', occurred_at: '2026-06-22 00:13:23', amount: 0,
    counterparty: '京东平台商户', description: '手机', scope: '', raw_json: mappedFull,
  }, 'row')
  assert.equal(snapParsed[0].fingerprint(), oldFullFp, '全额快照指纹仍按旧净额口径，避免老库重导漂移')

  // 微信状态「已退款¥X」同样按净额入库并备注原金额
  const wxSpec = {
    key: 'wechat', label: '微信', required: [], fingerprintMode: 'auto',
    fields: {
      occurred: ['时间'], counterparty: ['对方'], description: ['商品'], amount: ['金额'],
      rawCategory: ['类型'], paymentMethod: ['方式'], status: ['状态'],
      orderId: ['单号'], rawDir: ['收支'],
    },
  }
  const wxCols = ['时间', '对方', '商品', '金额', '方式', '状态', '收支', '类型', '单号']
  const wxParsed = parseTableRows(wxSpec, { columns: wxCols, rows: [
    ['2026-08-01 10:00:00', '商户', '商品', '100.00', '零钱', '已退款¥30', '支出', '商户消费', 'WX-1'],
  ] })
  assert.equal(wxParsed[0].amount, 70, '微信已退款状态应按净额入库')
  assert.ok(wxParsed[0].raw_json.__refund_snapshot.note.includes('原 ¥100.00'), '微信部分退款必须备注原金额')

  const aliBase = {
    source: 'alipay', occurred_at: '2026-01-01 10:00:00', amount: 100,
    counterparty: '商家', description: '订单', raw_json: {},
  }
  const originalFp = computeFingerprint({ ...aliBase, order_id: 'ALI123' })
  const refundFp = computeFingerprint({ ...aliBase, order_id: 'ALI123*REF1' })
  assert.notEqual(originalFp, refundFp, '支付宝退款单号 * 后缀必须参与指纹')

  // ===== P0-2：standalone 退款重试 =====
  const fakePath = path.join(tmp, 'fake-storage.mjs')
  writeFileSync(fakePath, fakeStorage, 'utf8')
  const refundsOut = path.join(tmp, 'refunds.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/refunds.ts')],
    outfile: refundsOut,
    bundle: true,
    platform: 'node',
    format: 'cjs',
    target: 'node20',
    logLevel: 'silent',
    plugins: [{
      name: 'mock-storage',
      setup(b) {
        b.onResolve({ filter: /storage$/ }, args => {
          if (args.path === './storage' && args.importer.endsWith('refunds.ts')) {
            return { path: fakePath }
          }
          return undefined
        })
      },
    }],
  })
  const { reconcileRefunds } = require(refundsOut)

  const countingOut = path.join(tmp, 'counting.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/counting.ts')],
    outfile: countingOut, bundle: true, platform: 'node', format: 'cjs', target: 'node20', logLevel: 'silent',
  })
  const { isCounted } = require(countingOut)

  const refundRow = {
    id: 1, occurred_at: '2026-01-02 10:00:00', amount: 100, direction: 'refund',
    source: 'alipay', category: 'ignore', subcategory: '', description: '退款',
    order_id: 'ORDER1', raw_json: JSON.stringify({
      '交易状态': '退款成功', '交易订单号': 'ORDER1', '收/支': '不计收支',
    }),
  }
  const expenseRow = {
    id: 2, occurred_at: '2026-01-01 10:00:00', amount: 100, direction: 'expense',
    source: 'alipay', category: '日常购物', subcategory: '未分类', description: '购买',
    order_id: 'ORDER1', raw_json: JSON.stringify({
      '交易状态': '交易成功', '交易订单号': 'ORDER1', '收/支': '支出',
    }),
  }

  globalThis.__FAKE_ROWS__ = [JSON.parse(JSON.stringify(refundRow))]
  const first = await reconcileRefunds()
  assert.equal(first.unmatched, 1, '只有退款时应保留为 standalone')

  globalThis.__FAKE_ROWS__.push(JSON.parse(JSON.stringify(expenseRow)))
  const second = await reconcileRefunds()
  assert.equal(second.retried, 1, '补导原单后应重试独立退款')
  assert.equal(second.paired, 1, '重试后应成功配对')
  assert.equal(second.totalDeducted, 100, '本次应扣减 100')
  const rowsAfter = globalThis.__FAKE_ROWS__
  const platformTarget = rowsAfter.find(r => r.id === 2)
  assert.equal(platformTarget.direction, 'expense', '全额退款原单保留资金流向 expense，不改写为 ignore')
  assert.equal(platformTarget.amount, 100, '全额退款原单应保留原始金额与退款行抵消')
  assert.equal(platformTarget.category, 'ignore', '全额抵消的原支出分类应改为 ignore')
  assert.equal(rowsAfter.find(r => r.id === 1).direction, 'refund', '退款行保留资金流向 refund，不改写为 ignore')
  assert.equal(rowsAfter.find(r => r.id === 1).category, 'ignore', '已配对退款行分类应为 ignore')
  assert.equal(isCounted(platformTarget), false, '全额抵消的原支出不计入报表')
  assert.equal(isCounted(rowsAfter.find(r => r.id === 1)), false, '已配对的退款行不计入报表')

  const third = await reconcileRefunds()
  assert.equal(third.paired, 0, '第三次执行不应重复扣减')
  assert.equal(third.retried, 0, '已配对的退款不再重试')

  // ===== P0-2b：银行退款无订单号，按同金额/对方/账户/时间窗配对 =====
  // 真实银行流水的 order_id 全是 '00000' 占位符；同库还有无数同为 00000 的无关交易。
  // 下面加一笔 id=99 的 00000 干扰行，验证银行退款绝不被占位号误导，只按金额/对方/账户/窗口配对。
  const bankExpense = {
    id: 11, occurred_at: '2026-05-12 10:04:03', amount: 9991.19, direction: 'expense',
    source: 'icbc', category: '日常购物', subcategory: '未分类', description: '理财',
    counterparty: '支付宝（中国）网络技术有限公司', order_id: '00000',
    raw_json: JSON.stringify({ '摘要': '理财', '__account_scope': 'sxy|1234', '交易订单号': '00000' }),
  }
  const bankRefund = {
    id: 12, occurred_at: '2026-05-12 10:18:39', amount: 9991.19, direction: 'income',
    source: 'icbc', category: '收入所得', subcategory: '未分类', description: '退款',
    counterparty: '支付宝（中国）网络技术有限公司', order_id: '00000',
    raw_json: JSON.stringify({ '摘要': '退款', '__account_scope': 'sxy|1234', '交易订单号': '00000' }),
  }
  const bankDecoy = {
    id: 99, occurred_at: '2025-01-01 09:00:00', amount: 4, direction: 'expense',
    source: 'icbc', category: '日常购物', subcategory: '未分类', description: '无卡支付',
    counterparty: '某商户', order_id: '00000',
    raw_json: JSON.stringify({ '摘要': '消费', '__account_scope': 'sxy|1234', '交易订单号': '00000' }),
  }
  globalThis.__FAKE_ROWS__ = [bankDecoy, JSON.parse(JSON.stringify(bankExpense)), JSON.parse(JSON.stringify(bankRefund))]
  const bankFirst = await reconcileRefunds()
  assert.equal(bankFirst.paired, 1, '银行退款应按窗口配对原支出，而非被 00000 占位号误导')
  const bankTarget = globalThis.__FAKE_ROWS__.find(r => r.id === 11)
  assert.equal(bankTarget.direction, 'expense', '银行全额退款原支出保留 expense 方向')
  assert.equal(bankTarget.amount, 9991.19, '银行全额退款原支出应保留原金额与退款行抵消')
  assert.equal(bankTarget.category, 'ignore', '银行全额抵消的原支出分类应改为 ignore')
  assert.equal(globalThis.__FAKE_ROWS__.find(r => r.id === 99).raw_json.includes('__refund_applied'), false, '00000 占位号的无关交易不应被误配')
  const bankRefundRow = globalThis.__FAKE_ROWS__.find(r => r.id === 12)
  assert.equal(bankRefundRow.direction, 'income', '银行退款行保留原始入账方向 income（流水页显示收入列）')
  assert.equal(bankRefundRow.category, 'ignore', '银行全额抵消的退款行分类应为 ignore')
  assert.equal(isCounted(bankTarget), false, '银行全额抵消原支出不计入报表')
  assert.equal(isCounted(bankRefundRow), false, '银行已配对退款行不计入报表')
  const bankMeta = JSON.parse(bankRefundRow.raw_json).__refund_applied
  assert.equal(bankMeta.matchedBy, 'window', '应记录窗口配对来源')
  const bankAgain = await reconcileRefunds()
  assert.equal(bankAgain.paired, 0, '银行退款不应重复冲减')
  // 异账户同金额退款不应误伤
  globalThis.__FAKE_ROWS__ = [
    JSON.parse(JSON.stringify(bankExpense)),
    { ...JSON.parse(JSON.stringify(bankRefund)), id: 13, raw_json: JSON.stringify({ '摘要': '退款', '__account_scope': 'sxy|9999' }) },
  ]
  const bankOther = await reconcileRefunds()
  assert.equal(bankOther.paired, 0, '不同银行账户的退款不应配对')
  assert.equal(bankOther.unmatched, 1, '跨账户退款应保留为独立退款')

  // P0-2c：24 小时滚动窗口，允许跨天；超过 24 小时（仍在旧 30 天内）不再配对
  const windowExpense = {
    id: 21, occurred_at: '2026-06-01 23:30:00', amount: 88.80, direction: 'expense',
    source: 'icbc', category: '日常购物', subcategory: '未分类', description: '跨天消费',
    counterparty: '测试商户', order_id: 'SEQ-W1',
    raw_json: JSON.stringify({ '摘要': '消费', '__account_scope': 'sxy|1234' }),
  }
  const windowRefund = {
    id: 22, occurred_at: '2026-06-02 00:30:00', amount: 88.80, direction: 'income',
    source: 'icbc', category: '收入所得', subcategory: '未分类', description: '退款',
    counterparty: '测试商户', order_id: 'SEQ-W2',
    raw_json: JSON.stringify({ '摘要': '退款', '__account_scope': 'sxy|1234' }),
  }
  globalThis.__FAKE_ROWS__ = [JSON.parse(JSON.stringify(windowExpense)), JSON.parse(JSON.stringify(windowRefund))]
  const crossDay = await reconcileRefunds()
  assert.equal(crossDay.paired, 1, '跨天但间隔 1 小时的银行退款应配对')
  const crossDayMeta = JSON.parse(globalThis.__FAKE_ROWS__.find(r => r.id === 22).raw_json).__refund_applied
  assert.equal(crossDayMeta.matchedBy, 'window', '跨天配对应记录 window 来源')
  const crossDayTarget = globalThis.__FAKE_ROWS__.find(r => r.id === 21)
  assert.equal(crossDayTarget.direction, 'expense', '跨天全额退款原单保留 expense 方向')
  assert.equal(crossDayTarget.amount, 88.8, '跨天全额退款原单应保留原金额')

  globalThis.__FAKE_ROWS__ = [
    { ...JSON.parse(JSON.stringify(windowExpense)), id: 23, occurred_at: '2026-07-01 08:00:00' },
    { ...JSON.parse(JSON.stringify(windowRefund)), id: 24, occurred_at: '2026-07-02 08:00:01' },
  ]
  const tooLate = await reconcileRefunds()
  assert.equal(tooLate.paired, 0, '间隔超过 24 小时的银行退款不应配对')
  assert.equal(tooLate.unmatched, 1, '超窗退款应保留为独立退款行')

  // P0-2d：部分退款仍只净额化原单，不把整笔转 ignore
  globalThis.__FAKE_ROWS__ = [
    { id: 25, occurred_at: '2026-08-01 10:00:00', amount: 100, direction: 'expense',
      source: 'alipay', category: '日常购物', subcategory: '未分类', description: '部分退款原单',
      counterparty: '测试商户', order_id: 'ORDER-P',
      raw_json: JSON.stringify({ '交易状态': '交易成功', '交易订单号': 'ORDER-P', '收/支': '支出' }) },
    { id: 26, occurred_at: '2026-08-01 11:00:00', amount: 30, direction: 'refund',
      source: 'alipay', category: 'ignore', subcategory: '', description: '退款',
      counterparty: '测试商户', order_id: 'ORDER-P',
      raw_json: JSON.stringify({ '交易状态': '退款成功', '交易订单号': 'ORDER-P', '收/支': '不计收支' }) },
  ]
  const partial = await reconcileRefunds()
  assert.equal(partial.paired, 1, '部分退款应配对')
  const partialTarget = globalThis.__FAKE_ROWS__.find(r => r.id === 25)
  assert.equal(partialTarget.direction, 'expense', '部分退款原单仍为支出')
  assert.equal(partialTarget.amount, 70, '部分退款原单应改为净额')
  assert.equal(isCounted(partialTarget), true, '部分退款净额化后的原支出仍计入报表')
  assert.equal(isCounted(globalThis.__FAKE_ROWS__.find(r => r.id === 26)), false, '已配对退款行不计入')

  // 老库迁移：历史版本把已抵消两笔都写成 ignore，重跑对账时应还原资金流向
  globalThis.__FAKE_ROWS__ = [
    { id: 31, occurred_at: '2026-03-01 10:00:00', amount: 50, direction: 'ignore',
      source: 'alipay', category: 'ignore', subcategory: '', description: '购买',
      order_id: 'OLD-1', raw_json: JSON.stringify({
        '交易状态': '交易成功', '交易订单号': 'OLD-1', '收/支': '支出',
        __refund_applied: { applied: true, refundId: 32, offset: true },
      }) },
    { id: 32, occurred_at: '2026-03-01 11:00:00', amount: 50, direction: 'ignore',
      source: 'alipay', category: 'ignore', subcategory: '', description: '退款',
      order_id: 'OLD-1', raw_json: JSON.stringify({
        '交易状态': '退款成功', '交易订单号': 'OLD-1', '收/支': '不计收支',
        __refund_applied: { applied: true, action: 'net', targetId: 31, offset: true },
      }) },
  ]
  await reconcileRefunds()
  assert.equal(globalThis.__FAKE_ROWS__.find(r => r.id === 31).direction, 'expense', '老库抵消原单应还原为 expense')
  assert.equal(globalThis.__FAKE_ROWS__.find(r => r.id === 32).direction, 'refund', '老库已处理退款行应还原为 refund')
  assert.equal(isCounted(globalThis.__FAKE_ROWS__.find(r => r.id === 31)), false, '还原方向后仍不计入报表')

  // 老库分类迁移：已抵消但分类还是「日常购物」的原单，应补成 ignore
  globalThis.__FAKE_ROWS__ = [
    { id: 33, occurred_at: '2026-04-01 10:00:00', amount: 77, direction: 'expense',
      source: 'icbc', category: '日常购物', subcategory: '未分类', description: '消费',
      order_id: '00000', raw_json: JSON.stringify({
        '摘要': '消费', '__account_scope': 'sxy|1234',
        __refund_applied: { applied: true, refundId: 34, offset: true, matchedBy: 'window' },
      }) },
  ]
  await reconcileRefunds()
  assert.equal(globalThis.__FAKE_ROWS__.find(r => r.id === 33).category, 'ignore', '老库已抵消原单的分类应补成 ignore')

  // P0-2e：支付宝全额退款会把原单改成「交易关闭」，应按全额抵消而非无效订单
  globalThis.__FAKE_ROWS__ = [
    { id: 41, occurred_at: '2026-11-13 10:48:12', amount: 127.44, direction: 'ignore',
      source: 'alipay', category: 'ignore', subcategory: '', description: '浴巾',
      order_id: 'ALI-CLOSED-1', raw_json: JSON.stringify({
        '交易状态': '交易关闭', '交易订单号': 'ALI-CLOSED-1', '收/支': '支出',
        __classify_ignored_by: 'status',
      }) },
    { id: 42, occurred_at: '2026-11-13 10:49:07', amount: 127.44, direction: 'ignore',
      source: 'alipay', category: 'ignore', subcategory: '', description: '退款-浴巾',
      order_id: 'ALI-CLOSED-1_512787', raw_json: JSON.stringify({
        '交易状态': '退款成功', '交易订单号': 'ALI-CLOSED-1_512787', '收/支': '不计收支',
      }) },
  ]
  const closedFull = await reconcileRefunds()
  assert.equal(closedFull.paired, 1, '交易关闭且同单全额退款应按全额抵消配对')
  const closedTarget = globalThis.__FAKE_ROWS__.find(r => r.id === 41)
  const closedRefund = globalThis.__FAKE_ROWS__.find(r => r.id === 42)
  assert.equal(closedTarget.direction, 'expense', '交易关闭原单应还原资金流向 expense')
  assert.equal(closedTarget.amount, 127.44, '交易关闭原单应保留原金额一正一负抵消')
  assert.equal(closedTarget.category, 'ignore', '全额抵消原单分类应为 ignore')
  assert.equal(closedRefund.direction, 'refund', '退款行应还原资金流向 refund')
  assert.equal(closedRefund.category, 'ignore', '全额抵消退款行分类应为 ignore')
  assert.equal(isCounted(closedTarget), false, '交易关闭全额抵消原单不计入报表')
  assert.equal(isCounted(closedRefund), false, '交易关闭全额抵消退款不计入报表')
  const closedMeta = JSON.parse(closedRefund.raw_json).__refund_applied
  assert.equal(closedMeta.offset, true, '应写入 offset 标记')
  assert.equal(closedMeta.closedOrder, true, '应标记 closedOrder 来源')
  assert.ok(closedMeta.note.includes('已全额抵消'), '备注应写明全额抵消')
  const closedAgain = await reconcileRefunds()
  assert.equal(closedAgain.paired, 0, '交易关闭抵消不应重复处理')

  // 老库迁移：之前误标「原订单无效（交易关闭）」的两笔，应升级为全额抵消
  globalThis.__FAKE_ROWS__ = [
    { id: 43, occurred_at: '2026-06-11 07:32:57', amount: 329.26, direction: 'ignore',
      source: 'alipay', category: 'ignore', subcategory: '', description: '购物金',
      order_id: 'ALI-CLOSED-2', raw_json: JSON.stringify({
        '交易状态': '交易关闭', '交易订单号': 'ALI-CLOSED-2', '收/支': '支出',
      }) },
    { id: 44, occurred_at: '2026-06-11 07:36:42', amount: 329.26, direction: 'ignore',
      source: 'alipay', category: 'ignore', subcategory: '', description: '退款-购物金',
      order_id: 'ALI-CLOSED-2_123', raw_json: JSON.stringify({
        '交易状态': '退款成功', '交易订单号': 'ALI-CLOSED-2_123', '收/支': '不计收支',
        __refund_applied: { applied: true, action: 'ignore', targetId: 43,
          reason: '原订单无效（交易关闭），两边忽略' },
      }) },
  ]
  await reconcileRefunds()
  const migratedTarget = globalThis.__FAKE_ROWS__.find(r => r.id === 43)
  const migratedRefund = globalThis.__FAKE_ROWS__.find(r => r.id === 44)
  assert.equal(migratedTarget.direction, 'expense', '老库误判原单应还原 expense')
  assert.equal(migratedRefund.direction, 'refund', '老库误判退款应还原 refund')
  assert.equal(JSON.parse(migratedRefund.raw_json).__refund_applied.offset, true, '老库误判应升级为 offset')

  // 真无效订单：交易关闭但收/支不是「支出」，仍应两边忽略、不转成支出
  globalThis.__FAKE_ROWS__ = [
    { id: 45, occurred_at: '2026-07-01 08:00:00', amount: 88, direction: 'ignore',
      source: 'alipay', category: 'ignore', subcategory: '', description: '购物金充值',
      order_id: 'ALI-GOLD', raw_json: JSON.stringify({
        '交易状态': '交易关闭', '交易订单号': 'ALI-GOLD', '收/支': '不计收支',
      }) },
    { id: 46, occurred_at: '2026-07-01 08:01:00', amount: 88, direction: 'refund',
      source: 'alipay', category: 'ignore', subcategory: '', description: '退款',
      order_id: 'ALI-GOLD_1', raw_json: JSON.stringify({
        '交易状态': '退款成功', '交易订单号': 'ALI-GOLD_1', '收/支': '不计收支',
      }) },
  ]
  const stillInvalid = await reconcileRefunds()
  assert.equal(stillInvalid.ignored, 1, '不计收支的购物金充值退款仍按无效订单忽略')
  assert.equal(globalThis.__FAKE_ROWS__.find(r => r.id === 45).direction, 'ignore', '真无效订单不应转成支出')

  // 多笔退款凑齐交易关闭原单：第一笔也应识别为全额抵消，不净额化成小额支出
  globalThis.__FAKE_ROWS__ = [
    { id: 47, occurred_at: '2026-08-01 08:00:00', amount: 100, direction: 'ignore',
      source: 'alipay', category: 'ignore', subcategory: '', description: '多笔退款原单',
      order_id: 'ALI-CLOSED-3', raw_json: JSON.stringify({
        '交易状态': '交易关闭', '交易订单号': 'ALI-CLOSED-3', '收/支': '支出',
      }) },
    { id: 48, occurred_at: '2026-08-01 09:00:00', amount: 60, direction: 'refund',
      source: 'alipay', category: 'ignore', subcategory: '', description: '退款1',
      order_id: 'ALI-CLOSED-3_1', raw_json: JSON.stringify({
        '交易状态': '退款成功', '交易订单号': 'ALI-CLOSED-3_1', '收/支': '不计收支',
      }) },
    { id: 49, occurred_at: '2026-08-01 10:00:00', amount: 40, direction: 'refund',
      source: 'alipay', category: 'ignore', subcategory: '', description: '退款2',
      order_id: 'ALI-CLOSED-3_2', raw_json: JSON.stringify({
        '交易状态': '退款成功', '交易订单号': 'ALI-CLOSED-3_2', '收/支': '不计收支',
      }) },
  ]
  const multiClosed = await reconcileRefunds()
  assert.equal(multiClosed.paired, 2, '两笔退款都应配对到交易关闭原单')
  const multiTarget = globalThis.__FAKE_ROWS__.find(r => r.id === 47)
  assert.equal(multiTarget.amount, 100, '多笔退款的交易关闭原单保留原金额')
  assert.equal(multiTarget.direction, 'expense', '多笔退款原单还原 expense')
  assert.equal(isCounted(multiTarget), false, '多笔退款抵消原单不计入报表')

  // 零金额判定：导入和历史清理共用同一口径，半分以内按 0
  const rulesOut = path.join(tmp, 'rules.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/parsers/shared/rules.ts')],
    outfile: rulesOut, bundle: true, platform: 'node', format: 'cjs', target: 'node20', logLevel: 'silent',
  })
  const { isZeroAmount } = require(rulesOut)
  assert.equal(isZeroAmount(0), true, '整数 0 应判为零金额')
  assert.equal(isZeroAmount('0.00'), true, '字符串 0.00 应判为零金额')
  assert.equal(isZeroAmount(-0.001), true, '半分以内按零处理')
  assert.equal(isZeroAmount(0.01), false, '真实一分钱不应被过滤')
  assert.equal(isZeroAmount('12.30'), false, '正常金额不应被过滤')

  console.log('P0 regression tests passed: fingerprint v3 + refund retry / 24h window / direction-preserving offset + legacy migration + zero-amount filter')
} finally {
  rmSync(tmp, { recursive: true, force: true })
}
