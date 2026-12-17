// 混合支付拆分（§4.4 第一层）：收/付款方式 & 拆段 → __funding_split 元数据；只分类不拆金额。
import assert from 'node:assert/strict'
import { build } from 'esbuild'
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'

const require = createRequire(import.meta.url)
const root = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const tmp = fs.mkdtempSync(path.join(root, 'tests', '.tmp-fundsplit-'))
process.on('exit', () => fs.rmSync(tmp, { recursive: true, force: true }))

const out = path.join(tmp, 'funding.cjs')
await build({
  entryPoints: [path.join(root, 'src/core/funding.ts')],
  outfile: out, bundle: true, platform: 'node', format: 'cjs', target: 'node20', logLevel: 'silent',
})
const m = require(out)
const { parseFundingSplit, fundingSplitOf, fundingSplitKeys } = m

let passed = 0
const ok = (cond, msg) => { assert.ok(cond, msg); passed++ }

// ===== 真实账单样本：全棉时代购物金充值 / 退款 =====
const pay = '工商银行储蓄卡(1249)&余额宝&工商银行立减金'
const split = parseFundingSplit(pay)
ok(split !== null, '多来源应产出拆分')
ok(split.raw === pay, '保留完整原文')
ok(split.mixed === true && split.count === 3, 'mixed=true，3 段')
ok(split.sources.length === 3, 'sources 有 3 段')
ok(split.sources[0].kind === 'bank' && split.sources[0].bank === 'icbc' && split.sources[0].tail === '1249', '第一段=工行卡 1249')
ok(split.sources[1].kind === 'virtual' && split.sources[1].label === '余额宝', '第二段=虚拟账户余额宝')
ok(split.sources[2].kind === 'discount' && split.sources[2].raw.includes('立减金'), '第三段=优惠立减金（即使含"工商银行"也无尾号，不误判为银行段）')

const refundPay = '工商银行储蓄卡(1249)&余额宝&优惠'
const rs = parseFundingSplit(refundPay)
ok(rs && rs.count === 3 && rs.sources[2].kind === 'discount', '退款来源串同样拆出「优惠」为 discount')

// ===== 单一来源：不产出（无需线索）=====
ok(parseFundingSplit('工商银行储蓄卡(1249)') === null, '单银行卡不产出')
ok(parseFundingSplit('余额宝') === null, '单虚拟账户不产出')
ok(parseFundingSplit('') === null, '空串不产出')

// ===== 全角 & 与多余空格 =====
const full = parseFundingSplit('农业银行信用卡(0991)＆红包')
ok(full && full.count === 2 && full.sources[0].bank === 'abc' && full.sources[0].tail === '0991', '全角 & 也能拆，卡尾号 0991')
ok(full.sources[1].kind === 'discount', '红包=discount')

// ===== 多张卡同串：两个银行锚点都要给出（阶段二候选关联用）=====
const twoCards = parseFundingSplit('工商银行储蓄卡(1249)&建设银行储蓄卡(8888)&红包')
ok(twoCards && twoCards.count === 3, '多卡+优惠 3 段')
const keys = fundingSplitKeys(twoCards)
ok(keys.length === 2 && keys.includes('icbc:1249') && keys.includes('ccb:8888'), '给出两个银行:尾号锚点，不含虚拟/优惠')

// ===== 只分类不拆金额：结构里不得出现金额字段 =====
ok(!JSON.stringify(split).includes('3499') && !JSON.stringify(split).includes('amount'), '拆分元数据不含订单金额/amount')

// ===== 读取辅助：字段校验 =====
ok(fundingSplitOf({ __funding_split: split }) === split, 'fundingSplitOf 读回拆分')
ok(fundingSplitOf({ __funding_split: { sources: [{}] } }) === null, 'sources<2 视为无拆分')
ok(fundingSplitOf({}) === null, '无字段返回 null')

console.log(`funding-split: ${passed} assertions passed`)
