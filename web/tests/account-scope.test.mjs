// 账户身份参与指纹：不同账号的同内容交易不得互相去重；同账号重导仍去重。
import assert from 'node:assert/strict'
import { build } from 'esbuild'
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'

const require = createRequire(import.meta.url)
const root = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const tmp = fs.mkdtempSync(path.join(root, 'tests', '.tmp-account-scope-'))

async function load(entry, name) {
  const out = path.join(tmp, `${name}.cjs`)
  await build({
    entryPoints: [path.join(root, entry)],
    outfile: out,
    bundle: true,
    platform: 'node',
    format: 'cjs',
    target: 'node20',
    logLevel: 'silent',
    external: ['pdfjs-dist', 'xlsx'],
  })
  return require(out)
}

const { readTable } = await load('src/core/parsers/shared/text.ts', 'text')
const { alipayAdapter } = await load('src/core/parsers/adapters/alipay.ts', 'alipay')

function csv(holder, account) {
  return [
    '------------------------------------------------------------------------------------',
    '导出信息：',
    `姓名：${holder}`,
    `支付宝账户：${account}`,
    '起始时间：[2026-01-01 00:00:00]    终止时间：[2026-08-31 23:59:59]',
    '共1笔记录',
    '',
    '交易时间,交易分类,交易对方,对方账号,商品说明,收/支,金额,收/付款方式,交易状态,交易订单号,商家订单号,备注,',
    '2026-01-01 12:00:00,购物,测试商家,test@example.com,测试商品,支出,10.00,余额,交易成功,ORDER-1,MERCHANT-1,,',
  ].join('\n')
}

async function parseCsv(text) {
  const buf = Buffer.from(text, 'utf8')
  const payload = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength)
  const table = readTable('dedupe.csv', payload)
  assert.ok(table, '合成支付宝 CSV 未识别为表格')
  assert.ok(table.meta?.scope, '未提取文件抬头账户身份')
  const res = await alipayAdapter.parse({
    filename: 'dedupe.csv', buffer: payload, sourceHint: '',
    table: () => table, pdf: async () => null,
  })
  assert.equal(res.rows.length, 1, '合成交易行未解析')
  return res.rows[0]
}

try {
  const mine = await parseCsv(csv('甲', 'mine@example.com'))
  const mineAgain = await parseCsv(csv('甲', 'mine@example.com'))
  const wife = await parseCsv(csv('乙', 'wife@example.com'))

  assert.equal(mine.fingerprint(), mineAgain.fingerprint(), '同账号同交易必须仍判为重复')
  assert.notEqual(mine.fingerprint(), wife.fingerprint(), '不同账号的同内容交易被互相去重（覆盖 bug）')
  assert.equal(mine.raw_json.__account_scope, '甲|mine@example.com')
  assert.equal(wife.raw_json.__account_scope, '乙|wife@example.com')

  console.log('Account-scope regression tests passed: same account dedupes, different accounts stay separate')
} finally {
  fs.rmSync(tmp, { recursive: true, force: true })
}
