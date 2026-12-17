// 真实 Chrome 验证混合支付拆分展示（§4.4 第一层）：元数据 → 备注列徽标 + hover 来源串；只作线索不改计入。
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-fundsplit-'))
const DB_PATH = path.join(TMP, 'test.db')
const PORT = 8156
const CDP_PORT = 9252
const CHROME = 'C:/Program Files/Google/Chrome/Application/chrome.exe'
const BLANK = '__test_blank.html'

const py = `
import sqlite3, sys, json
c = sqlite3.connect(sys.argv[1])
c.executescript("""
CREATE TABLE ledger_entries (
 id INTEGER PRIMARY KEY AUTOINCREMENT, occurred_at TEXT NOT NULL, amount REAL NOT NULL,
 direction TEXT NOT NULL, source TEXT NOT NULL, counterparty TEXT DEFAULT '',
 description TEXT DEFAULT '', raw_category TEXT DEFAULT '', category TEXT DEFAULT '',
 subcategory TEXT DEFAULT '', owner TEXT DEFAULT '', payment_method TEXT DEFAULT '',
 status TEXT DEFAULT '', order_id TEXT NOT NULL DEFAULT '', fingerprint TEXT NOT NULL UNIQUE,
 import_batch_id INTEGER, raw_json TEXT DEFAULT '{}');
CREATE TABLE change_log (
 id INTEGER PRIMARY KEY AUTOINCREMENT, created_at TEXT NOT NULL, action TEXT NOT NULL,
 entry_id INTEGER, counterparty TEXT DEFAULT '', occurred_at TEXT DEFAULT '', amount REAL,
 direction_before TEXT DEFAULT '', direction_after TEXT DEFAULT '',
 amount_before REAL, amount_after REAL, category_before TEXT DEFAULT '', category_after TEXT DEFAULT '',
 subcategory_before TEXT DEFAULT '', subcategory_after TEXT DEFAULT '',
 reason TEXT DEFAULT '', detail TEXT DEFAULT '');
CREATE TABLE app_meta (key TEXT PRIMARY KEY, value TEXT);
INSERT INTO app_meta VALUES ('fingerprint_alg','fingerprint-v2');
""")
split = {'raw':'工商银行储蓄卡(1249)&余额宝&工商银行立减金','sources':[
 {'kind':'bank','raw':'工商银行储蓄卡(1249)','bank':'icbc','bankLabel':'工商银行','tail':'1249'},
 {'kind':'virtual','raw':'余额宝','label':'余额宝'},
 {'kind':'discount','raw':'工商银行立减金','label':'工商银行立减金'}],'mixed':True,'count':3}
rows = [
 ('2026-02-05 00:08:00', 3499.02, 'expense', 'alipay', '全棉**店', '购物金充值', '日常购物', '本人',
   json.dumps({'收/付款方式':'工商银行储蓄卡(1249)&余额宝&工商银行立减金','交易摘要':'购物金充值','__funding_split':split}, ensure_ascii=False, separators=(',',':'))),
 ('2026-02-05 00:09:00', 100, 'expense', 'alipay', '全棉**店', '普通支付', '日常购物', '本人',
   json.dumps({'收/付款方式':'工商银行储蓄卡(1249)','交易摘要':'普通支付'}, ensure_ascii=False, separators=(',',':'))),
]
for i, (t, a, d, src, cp, desc, cat, owner, raw) in enumerate(rows, 1):
 c.execute('INSERT INTO ledger_entries (occurred_at,amount,direction,source,counterparty,description,category,owner,fingerprint,raw_json) VALUES (?,?,?,?,?,?,?,?,?,?)',
   (t, a, d, src, cp, desc, cat, owner, 'fp'+str(i), raw))
c.commit(); c.close()
`
const pyExe = process.env.FA_PYTHON || 'C:/Users/99432/.venv/Scripts/python.exe'
const made = spawnSync(pyExe, ['-c', py, DB_PATH], { encoding: 'utf8' })
assert.equal(made.status, 0, `生成测试库失败: ${made.stderr}`)

const server = http.createServer((req, res) => {
  let p = decodeURIComponent(new URL(req.url, 'http://x').pathname)
  if (p === '/' || !path.extname(p)) p = '/index.html'
  const file = path.join(DIST, p)
  if (!file.startsWith(DIST) || !fs.existsSync(file)) { res.writeHead(404); return res.end('not found') }
  const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.wasm': 'application/wasm', '.json': 'application/json' }
  res.writeHead(200, { 'content-type': types[path.extname(file)] || 'application/octet-stream' })
  fs.createReadStream(file).pipe(res)
})
await new Promise(resolve => server.listen(PORT, '127.0.0.1', resolve))
fs.writeFileSync(path.join(DIST, BLANK), '<!doctype html><meta charset="utf-8"><title>blank</title>')

const chrome = spawn(CHROME, [
  '--headless=new', '--disable-gpu', '--no-sandbox', '--no-first-run',
  `--remote-debugging-port=${CDP_PORT}`, `--user-data-dir=${path.join(TMP, 'profile')}`,
  '--window-size=1440,1400', 'about:blank',
], { stdio: 'ignore' })

let ws
try {
  let target
  for (let i = 0; i < 60; i++) {
    try {
      const list = await (await fetch(`http://127.0.0.1:${CDP_PORT}/json/list`)).json()
      target = list.find(t => t.type === 'page')
      if (target) break
    } catch {}
    await new Promise(r => setTimeout(r, 100))
  }
  assert.ok(target, 'Chrome CDP 未就绪')
  ws = new WebSocket(target.webSocketDebuggerUrl)
  await new Promise((resolve, reject) => { ws.onopen = resolve; ws.onerror = reject })
  let seq = 0
  const pending = new Map()
  ws.onmessage = ev => {
    const msg = JSON.parse(ev.data)
    if (msg.id && pending.has(msg.id)) { pending.get(msg.id)(msg); pending.delete(msg.id) }
  }
  const send = (method, params = {}) => new Promise(resolve => {
    const id = ++seq
    pending.set(id, resolve)
    ws.send(JSON.stringify({ id, method, params }))
  })
  const evaluate = async expression => {
    const r = await send('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true })
    if (r.result?.exceptionDetails) throw new Error(r.result.exceptionDetails.text)
    return r.result?.result?.value
  }
  const waitFor = async (expr, timeout = 8000) => {
    const until = Date.now() + timeout
    while (Date.now() < until) {
      if (await evaluate(expr)) return true
      await new Promise(r => setTimeout(r, 150))
    }
    return false
  }
  const navigate = async url => {
    await send('Page.navigate', { url: `http://127.0.0.1:${PORT}${url}` })
    assert.ok(await waitFor('document.readyState === "complete"'), `页面未加载: ${url}`)
  }
  const setSelect = async (labelText, value) => {
    const ok = await evaluate(`(() => {
      const labels = [...document.querySelectorAll('label')];
      const label = labels.find(x => x.textContent.includes(${JSON.stringify(labelText)}));
      const sel = label?.parentElement?.querySelector('select');
      if (!sel) return false;
      Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(sel, ${JSON.stringify(value)});
      sel.dispatchEvent(new Event('change', { bubbles: true }));
      return true;
    })()`)
    assert.ok(ok, `未找到下拉框: ${labelText}`)
  }

  await navigate(`/${BLANK}`)
  const b64 = fs.readFileSync(DB_PATH).toString('base64')
  const injected = await evaluate(`(async () => {
    const bytes = Uint8Array.from(atob('${b64}'), c => c.charCodeAt(0));
    const db = await new Promise((res, rej) => {
      const r = indexedDB.open('flow-analyzer', 1);
      r.onupgradeneeded = () => { if (!r.result.objectStoreNames.contains('sqlite-file')) r.result.createObjectStore('sqlite-file') };
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    });
    await new Promise((res, rej) => {
      const tx = db.transaction('sqlite-file', 'readwrite');
      tx.objectStore('sqlite-file').put(bytes, 'main');
      tx.oncomplete = res; tx.onerror = () => rej(tx.error);
    });
    return 'ok';
  })()`)
  assert.equal(injected, 'ok')

  await navigate('/ledger')
  assert.ok(await waitFor('!!document.querySelector(\'[data-testid="ledger-view"]\')'), '流水页未加载')
  await setSelect('分组方式', 'none')
  assert.ok(await waitFor('!!document.querySelector(\'[data-entry-id="1"]\')'), '明细行未加载')

  const row1 = await evaluate(`document.querySelector('[data-entry-id="1"]')?.textContent || ''`)
  assert.ok(row1.includes('混合支付·3 来源'), '混合支付行应显示「混合支付·3 来源」徽标')
  assert.ok(row1.includes('工商银行(1249)') && row1.includes('余额宝') && row1.includes('工商银行立减金'), '徽标应列出各来源')
  const row2 = await evaluate(`document.querySelector('[data-entry-id="2"]')?.textContent || ''`)
  assert.ok(!row2.includes('混合支付'), '单一来源行不应显示混合支付徽标')

  // hover title 给出完整收/付款方式串
  const title = await evaluate(`(() => {
    const tr = document.querySelector('[data-entry-id="1"]');
    const el = [...tr.querySelectorAll('span')].find(x => x.textContent.includes('混合支付'));
    return el?.getAttribute('title') || '';
  })()`)
  assert.ok(title.includes('工商银行储蓄卡(1249)&余额宝&工商银行立减金'), 'title 应含完整来源串')
  assert.ok(title.includes('不自动抵消'), 'title 应声明只作线索不抵消')

  // 混合支付行金额照常计入（不灰显）：只作线索，不改计入
  const amtCls = await evaluate(`(() => {
    const tr = document.querySelector('[data-entry-id="1"]');
    const td = [...tr.querySelectorAll('td')].find(x => x.textContent.includes('3,499.02'));
    return td ? td.className : 'no-td';
  })()`)
  assert.ok(!amtCls.includes('text-muted'), `混合支付行金额不应灰显（线索不改计入），实际 class=${amtCls}`)

  console.log('funding-split-browser-check PASS | 混合支付徽标 + 来源 hover + 不改计入')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
}
