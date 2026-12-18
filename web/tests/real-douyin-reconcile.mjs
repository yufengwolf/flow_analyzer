// 真实账单端到端：抖音 PDF + 银行 PDF 的卡尾号去重与退款配对。
// 不构造数据：4 份抖音账单 + 工行 2023(xdl) + 工行 2025(sxy) 全部来自本机真实文件。
import assert from 'node:assert/strict'
import fs from 'node:fs'
import path from 'node:path'
import { createRequire } from 'node:module'
import { build } from 'esbuild'

const require = createRequire(import.meta.url)
const root = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const TMP = fs.mkdtempSync(path.join(root, 'tests', '.tmp-real-douyin-'))
process.on('exit', () => fs.rmSync(TMP, { recursive: true, force: true }))

const BILLS = 'C:/Users/99432/Desktop/个人数据/账单'
const DY_DIR = path.join(BILLS, 'xdl')
const ICBC_2024 = path.join(DY_DIR, '工商银行历史明细（申请单号：26121513053565519083）.pdf')
const ICBC_2025 = path.join(BILLS, 'sxy', '工商银行历史明细（申请单号：26121514410365527321）.pdf')
for (const [n, p] of [['抖音账单目录', DY_DIR], ['工行2024', ICBC_2024], ['工行2025', ICBC_2025]]) {
  assert.ok(fs.existsSync(p), `${n} 不存在: ${p}`)
}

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
const fakePath = path.join(TMP, 'storage.mjs')
fs.writeFileSync(fakePath, fakeStorage)

async function load(entry, name, withStorage = false) {
  const out = path.join(TMP, `${name}.cjs`)
  await build({
    entryPoints: [path.join(root, entry)],
    outfile: out, bundle: true, platform: 'node', format: 'cjs',
    target: 'node20', logLevel: 'silent',
    plugins: withStorage ? [{ name: 'fake-storage', setup(b) {
      b.onResolve({ filter: /^\.\/storage$/ }, () => ({ path: fakePath }))
    } }] : [],
  })
  return require(out)
}

const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
const { douyinAdapter } = await load('src/core/parsers/adapters/douyin.ts', 'douyin')
const { icbcAdapter } = await load('src/core/parsers/adapters/icbc.ts', 'icbc')
const { reconcileCrossDedupe } = await load('src/core/crossDedupe.ts', 'dedupe', true)
const { reconcileRefunds } = await load('src/core/refunds.ts', 'refunds', true)

async function readPdf(file) {
  const doc = await pdfjs.getDocument({ data: new Uint8Array(fs.readFileSync(file)) }).promise
  const pages = []
  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p)
    const content = await page.getTextContent()
    const height = page.view[3]
    const items = []
    for (const it of content.items) {
      if (!('str' in it) || !it.str.trim()) continue
      const t = it.transform
      items.push({
        str: it.str, x: t[4], y: height - t[5], axis: t[4],
        cross: t[5] + (it.width || 0) / 2, dirX: t[2], dirY: t[3],
      })
    }
    pages.push(items)
  }
  const text = pages.flat().map(i => i.str).join('\n')
  await doc.destroy()
  return { pages, text }
}

const rows = []
let nextId = 1
function addRows(parsed, source) {
  for (const r of parsed) {
    rows.push({
      id: nextId++, occurred_at: r.occurred_at, amount: Number(r.amount),
      direction: r.direction, source, category: r.category || '', subcategory: r.subcategory || '',
      counterparty: r.counterparty || '', description: r.description || '',
      raw_category: r.raw_category || '', owner: '', payment_method: r.payment_method || '',
      status: r.status || '', order_id: r.order_id || '', fingerprint: 'fp',
      raw_json: JSON.stringify(r.raw_json || {}),
    })
  }
}

for (const f of fs.readdirSync(DY_DIR).filter(x => /^dy_.*\.pdf$/.test(x)).sort()) {
  const pdf = await readPdf(path.join(DY_DIR, f))
  const ctx = { filename: f, buffer: new ArrayBuffer(0), sourceHint: '', table: () => null, pdf: async () => pdf }
  assert.ok(await douyinAdapter.match(ctx), `${f} 未被抖音适配器识别`)
  addRows((await douyinAdapter.parse(ctx)).rows, 'douyin')
}
for (const f of [ICBC_2024, ICBC_2025]) {
  const pdf = await readPdf(f)
  const ctx = { filename: path.basename(f), buffer: new ArrayBuffer(0), sourceHint: '', table: () => null, pdf: async () => pdf }
  addRows((await icbcAdapter.parse(ctx)).rows, 'icbc')
}
const douyinRows = rows.filter(r => r.source === 'douyin')
assert.equal(douyinRows.length, 31, '四份抖音账单应提取 31 行')

globalThis.__ROWS__ = rows
const rawOf = r => JSON.parse(r.raw_json || '{}')
const dup = await reconcileCrossDedupe()
const refund = await reconcileRefunds()

// 1. 2024-02-17 工行 5600 的 89.70（对方=武汉合众易宝）与抖音平台行同卡尾号同金额，银行行应被去重
const bankPair = rows.find(r => r.source === 'icbc' && r.occurred_at === '2024-02-17 14:08:57' && Math.abs(r.amount - 89.7) < 0.001)
assert.ok(bankPair, '未找到工行 2024-02-17 89.70 真实行')
const dedupMeta = rawOf(bankPair).__cross_dedup
assert.ok(dedupMeta?.applied, '工行 89.70 未被去重')
assert.equal(dedupMeta.matchedBy, 'funding')
assert.equal(rows.find(r => r.id === dedupMeta.platformId)?.source, 'douyin')

// 2. 抖音平台退款：账单内有原单的两笔应配对并继承卡尾号
const platformRefunds = douyinRows.filter(r => rawOf(r).__refund_role === 'refund')
assert.equal(platformRefunds.length, 5)
const paired = platformRefunds.filter(r => rawOf(r).__refund_applied?.action === 'net')
assert.equal(paired.length, 2, '18.50 / 17.70 两笔退款应配对到当月月付原单')
// 这两笔原单走抖音月付，没有银行卡尾号；继承逻辑由 douyin-reconcile.test.mjs 用银行原单覆盖
const standalone = platformRefunds.filter(r => rawOf(r).__refund_applied?.action === 'standalone')
assert.equal(standalone.length, 3, '2024 三笔 29.90 原单不在账单内，保留独立退款')

// 3. 银行侧抖音退款：455.18 原单隔日两笔 215.57 + 239.61 退齐
const bankRefundA = rows.find(r => r.source === 'icbc' && r.occurred_at === '2025-10-07 20:17:20' && Math.abs(r.amount - 215.57) < 0.001)
const bankRefundB = rows.find(r => r.source === 'icbc' && r.occurred_at === '2025-10-08 19:55:47' && Math.abs(r.amount - 239.61) < 0.001)
assert.ok(bankRefundA && bankRefundB, '未找到工行 2025 两笔抖音退款')
assert.equal(rawOf(bankRefundA).__refund_applied?.action, 'net')
assert.equal(rawOf(bankRefundB).__refund_applied?.action, 'net')
assert.equal(rawOf(bankRefundB).__refund_applied?.offset, true, '第二笔应退齐并抵消')
const original = rows.find(r => r.id === rawOf(bankRefundA).__refund_applied.targetId)
assert.ok(original && Math.abs(original.amount - 455.18) < 0.001, '原单金额应保持 455.18')

console.log(`real-douyin-reconcile passed: ${rows.length} rows, dedup ${dup.deduped}, refund paired ${refund.paired}`)
