// 内部转账配对：工行把渠道写成对方户名时，用对面白名单账户流水归一。
import assert from 'node:assert/strict'
import { build } from 'esbuild'
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'

const require = createRequire(import.meta.url)
const root = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const tmp = fs.mkdtempSync(path.join(root, 'tests', '.tmp-internal-transfer-'))

function stub(name, source) {
  const p = path.join(tmp, name)
  fs.writeFileSync(p, source)
  return p
}

const storageStub = stub('storage.mjs', `
export function getDB() { return globalThis.__IT_DB__ }
`)
const auditStub = stub('audit.mjs', `
export function logChange(_db, args) { (globalThis.__IT_CHANGES__ ||= []).push(args) }
`)
const registryStub = stub('registry.mjs', `
export function isBankSource(source) { return source === 'icbc' || source === 'abc' }
`)

try {
  const out = path.join(tmp, 'internal-transfer.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/internalTransfer.ts')],
    outfile: out,
    bundle: true,
    platform: 'node',
    format: 'cjs',
    target: 'node20',
    logLevel: 'silent',
    external: ['idb', 'sql.js', 'pdfjs-dist', 'xlsx'],
    plugins: [{
      name: 'internal-transfer-stubs',
      setup(b) {
        b.onResolve({ filter: /^\.\/storage$/ }, () => ({ path: storageStub }))
        b.onResolve({ filter: /^\.\/audit$/ }, () => ({ path: auditStub }))
        b.onResolve({ filter: /^\.\/parsers\/registry$/ }, () => ({ path: registryStub }))
      },
    }],
  })
  const { reconcileInternalTransfers, restoreInternalTransfer } = require(out)

  function row(id, time, amount, direction, counterparty, rawAmount) {
    return {
      id, occurred_at: time, amount, direction, source: 'icbc', counterparty,
      description: '', raw_category: '', category: '其他', subcategory: '未分类',
      raw_json: JSON.stringify({ '收入/支出金额': rawAmount, '对方户名': counterparty }),
      fingerprint: `fp-${id}`,
    }
  }

  const rows = [
    row(1, '2025-03-30 13:41:07', 50000, 'expense', '银联转账（云闪付）', '-50,000.00'),
    row(2, '2025-03-30 13:41:08', 50000, 'income', '沈许燕', '+50,000.00'),
    row(3, '2025-03-30 17:11:28', 9.38, 'expense', '银联转账（云闪付）', '-9.38'),
  ]
  globalThis.__IT_CHANGES__ = []
  globalThis.__IT_DB__ = {
    exec(sql, params = []) {
      if (String(sql).includes('FROM family_accounts')) return [{ name: '沈许燕' }]
      if (String(sql).includes('FROM ledger_entries WHERE id = ?')) return rows.filter(r => r.id === params[0])
      if (String(sql).includes('FROM ledger_entries')) return rows
      return []
    },
    run(sql, params = []) {
      if (!String(sql).includes('UPDATE ledger_entries SET category')) return
      const r = rows.find(x => x.id === params[4])
      if (!r) return
      // 新模型：内部转账不改方向，只改 category / subcategory / counterparty / raw_json
      ;[r.category, r.subcategory, r.counterparty, r.raw_json] = params
    },
    async save() {},
  }

  const first = await reconcileInternalTransfers()
  assert.equal(first.matched, 1, '50,000 的互补流水应配成一对')
  assert.equal(first.normalized, 1, '渠道型对方户名应归一一次')
  assert.equal(rows[0].direction, 'expense', '非白名单一侧方向保持账单原值')
  assert.equal(rows[0].category, 'ignore', '非白名单一侧分类改为 ignore')
  assert.equal(JSON.parse(rows[0].raw_json).__internal_transfer?.applied, true, '非白名单一侧写入内部转账元数据')
  assert.equal(rows[0].counterparty, '沈许燕', '对方户名应改为白名单账户')
  assert.equal(rows[1].direction, 'income', '白名单一侧方向保持账单原值')
  assert.equal(rows[1].category, 'ignore', '白名单一侧分类改为 ignore')
  assert.equal(JSON.parse(rows[1].raw_json).__internal_transfer?.applied, true, '白名单一侧写入内部转账元数据')
  assert.equal(rows[1].counterparty, '沈许燕')
  assert.equal(rows[2].counterparty, '银联转账（云闪付）', '小额云闪付消费不能被误归一')
  assert.equal(rows[2].direction, 'expense', '小额云闪付消费方向不能变')
  assert.equal(globalThis.__IT_CHANGES__.length, 2, '两侧都应写入处理记录')

  const second = await reconcileInternalTransfers()
  assert.equal(second.matched, 0, '重复执行不能二次配对')

  assert.equal(await restoreInternalTransfer(1), true, '归一应可撤销')
  assert.equal(rows[0].direction, 'expense', '撤销后方向保持账单原值')
  assert.equal(rows[0].category, '其他', '撤销后分类恢复')
  assert.equal(rows[0].counterparty, '银联转账（云闪付）', '撤销后恢复原对方户名')
  assert.equal(JSON.parse(rows[0].raw_json)['对方户名'], '银联转账（云闪付）', '撤销后恢复原始 raw 字段')
  assert.equal(JSON.parse(rows[0].raw_json).__internal_transfer?.restored, true, '撤销写入 restored 标记')

  const third = await reconcileInternalTransfers()
  assert.equal(third.matched, 0, '撤销过的行不能被自动重新配对')

  console.log('Internal-transfer regression tests passed: channel counterparty normalized, small charges untouched, undo works')
} finally {
  fs.rmSync(tmp, { recursive: true, force: true })
}
