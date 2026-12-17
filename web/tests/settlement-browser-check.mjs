// 真实 Chrome 验证消费信贷清偿：标记展示 · 不计收支 · 撤销恢复 · 处理记录留痕。
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-settle-'))
const DB_PATH = path.join(TMP, 'test.db')
const PORT = 8150
const CDP_PORT = 9246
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
def settle(word):
    return {'kind':'consume-repay','word':word,'field':'摘要','original':{'category':'日常购物','subcategory':'未分类'},'applied':True,'at':'2026-01-01 00:00:00'}
rows = [
 ('2026-01-01 10:00:00', 500, 'expense', 'abc', '花呗', '花呗还款', 'ignore', '本人',
   json.dumps({'交易摘要':'花呗还款','__settlement':settle('花呗还款')}, ensure_ascii=False, separators=(',',':'))),
 ('2026-01-02 10:00:00', 888, 'expense', 'icbc', '信用卡中心', '信用卡还款', 'ignore', '本人',
   json.dumps({'交易摘要':'信用卡还款','__settlement':settle('信用卡还款')}, ensure_ascii=False, separators=(',',':'))),
 ('2026-01-03 10:00:00', 3000, 'expense', 'abc', '房贷中心', '房贷还款', '居住缴费', '本人',
   json.dumps({'交易摘要':'房贷还款'}, ensure_ascii=False, separators=(',',':'))),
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

  // 两笔消费信贷还款显示标记；房贷行不显示
  const detailText = await evaluate('document.body.innerText')
  const markCount = (detailText.match(/消费信贷还款·已忽略/g) || []).length
  assert.equal(markCount, 2, `应有 2 笔清偿标记，实际 ${markCount}`)
  assert.ok(!detailText.includes('房贷还款 · 已忽略'), '房贷不应被标为清偿')

  // 清偿行金额灰显（不计入），房贷行不灰显
  const amtOf = async id => await evaluate(`(() => {
    const tr = document.querySelector('[data-entry-id="${id}"]');
    if (!tr) return 'no-row';
    const amt = {1:'500',2:'888',3:'3,000.00'};
    const td = [...tr.querySelectorAll('td')].find(x => x.textContent.includes(amt[${id}]));
    return td ? td.className : 'no-td';
  })()`)
  assert.ok((await amtOf(1)).includes('text-muted'), '花呗还款行金额应灰显')
  assert.ok((await amtOf(3)).includes('text-accent') || !(await amtOf(3)).includes('text-muted'), '房贷行金额不应灰显')

  // 撤销第一笔清偿 → 恢复原分类、重新计入（金额不再灰显）
  const clicked = await evaluate(`(() => {
    const tr = document.querySelector('[data-entry-id="1"]');
    if (!tr) return false;
    const btn = [...tr.querySelectorAll('button')].find(x => x.textContent.includes('撤销标记'));
    if (!btn) return false;
    btn.click(); return true;
  })()`)
  assert.ok(clicked, '未找到撤销标记按钮')
  assert.ok(await waitFor('document.body.innerText.includes("已撤销清偿标记，恢复计入")'), '撤销提示未出现')
  await new Promise(r => setTimeout(r, 350))
  assert.ok(!(await evaluate(`document.querySelector('[data-entry-id="1"]')?.textContent || ''`)).includes('消费信贷还款·已忽略'), '撤销后标记应消失')

  // 处理记录留痕
  await navigate('/audit')
  assert.ok(await waitFor('document.body.innerText.includes("撤销清偿标记")'), '处理记录缺少撤销清偿标记留痕')

  console.log('settlement-browser-check PASS | 清偿标记 + 不计收支 + 撤销恢复 + 处理记录')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
}
