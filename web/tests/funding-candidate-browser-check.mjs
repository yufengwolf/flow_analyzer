// 真实 Chrome 验证混合支付候选关联（§4.4 第二层）：bank-unmatched 行经启动对账挂候选 → 存疑标记 + hover 线索；金额不变。
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-fundcand-'))
const DB_PATH = path.join(TMP, 'test.db')
const PORT = 8157
const CDP_PORT = 9253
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
INSERT INTO app_meta VALUES ('seeded','1');
""")
def review():
    return {'state':'pending','reason':'bank-unmatched','matchedBy':'aggregate-scan','detail':'支付宝快捷支付','at':'2026-02-05 00:00:00'}
def fundsrc():
    return {'bank':'icbc','bankLabel':'工商银行','tail':'1249','raw':'6222...1249'}
split = {'raw':'工商银行储蓄卡(1249)&余额宝&工商银行立减金','sources':[
 {'kind':'bank','raw':'工商银行储蓄卡(1249)','bank':'icbc','bankLabel':'工商银行','tail':'1249'},
 {'kind':'virtual','raw':'余额宝','label':'余额宝'},
 {'kind':'discount','raw':'工商银行立减金','label':'工商银行立减金'}],'mixed':True,'count':3}
rows = [
 # 银行支出 2649.27，已标 bank-unmatched（存疑），带工行 1249 资金锚点
 ('2026-02-05 00:09:08', 2649.27, 'expense', 'icbc', '支付宝', '消费', '日常购物', '本人',
   json.dumps({'交易摘要':'支付宝快捷支付','__funding_source':fundsrc(),'__review':review()}, ensure_ascii=False, separators=(',',':'))),
 # 平台混合支付 3499.02，同尾号 1249，金额更大
 ('2026-02-05 00:08:00', 3499.02, 'expense', 'alipay', '全棉店', '购物金充值', '日常购物', '本人',
   json.dumps({'收/付款方式':'工商银行储蓄卡(1249)&余额宝&工商银行立减金','交易摘要':'购物金充值','__funding_split':split}, ensure_ascii=False, separators=(',',':'))),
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

  // 启动 → 触发阶段二对账（含候选关联）
  await navigate('/')
  assert.ok(await waitFor('document.body.innerText.includes("流水")', 12000), '应用未就绪')

  await navigate('/ledger')
  assert.ok(await waitFor('!!document.querySelector(\'[data-testid="ledger-view"]\')'), '流水页未加载')
  await setSelect('分组方式', 'none')
  assert.ok(await waitFor('!!document.querySelector(\'[data-entry-id="1"]\')'), '明细行未加载')

  const row1 = await evaluate(`document.querySelector('[data-entry-id="1"]')?.textContent || ''`)
  assert.ok(row1.includes('存疑·疑似混合支付'), `银行行应显示「存疑·疑似混合支付」，实际: ${row1.slice(0,120)}`)

  // hover 候选线索：平台 3499.02 + 不自动抵消
  const title = await evaluate(`(() => {
    const tr = document.querySelector('[data-entry-id="1"]');
    const el = [...tr.querySelectorAll('[title]')].find(x => x.textContent.includes('存疑·疑似混合支付'));
    return el?.getAttribute('title') || '';
  })()`)
  assert.ok(title.includes('3,499.02') || title.includes('3499.02'), `hover 应列候选金额 3499.02，实际: ${title}`)
  assert.ok(title.includes('未自动抵消'), 'hover 应声明只作线索不自动抵消')

  // 银行行金额未被候选流程改动（存疑默认计入）：行文本仍含原始金额 2649.27
  assert.ok(row1.includes('2649.27'), `银行行金额应保持 2649.27，未被候选抵消，实际: ${row1}`)

  console.log('funding-candidate-browser-check PASS | 候选标记 + hover 线索 + 金额不变')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
}
