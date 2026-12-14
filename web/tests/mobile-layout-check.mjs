// 真实 Chrome 移动端视口：各页面无横向溢出，关键分类文字不挤乱
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-mobile-layout-'))
const PORT = 8145
const CDP_PORT = 9241
const CHROME = 'C:/Program Files/Google/Chrome/Application/chrome.exe'
const BLANK = '__test_blank.html'

const schema = `
CREATE TABLE import_batches (id INTEGER PRIMARY KEY AUTOINCREMENT, filename TEXT NOT NULL, source TEXT DEFAULT '', owner TEXT DEFAULT '', created_at TEXT NOT NULL, row_count INTEGER DEFAULT 0, inserted INTEGER DEFAULT 0, skipped INTEGER DEFAULT 0);
CREATE TABLE ledger_entries (id INTEGER PRIMARY KEY AUTOINCREMENT, occurred_at TEXT NOT NULL, amount REAL NOT NULL, direction TEXT NOT NULL, source TEXT NOT NULL, counterparty TEXT DEFAULT '', description TEXT DEFAULT '', raw_category TEXT DEFAULT '', category TEXT DEFAULT '', subcategory TEXT DEFAULT '', owner TEXT DEFAULT '', payment_method TEXT DEFAULT '', status TEXT DEFAULT '', order_id TEXT DEFAULT '', fingerprint TEXT NOT NULL UNIQUE, import_batch_id INTEGER, raw_json TEXT DEFAULT '{}');
CREATE TABLE categories (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE NOT NULL, sort INTEGER DEFAULT 0, origin TEXT DEFAULT 'system');
CREATE TABLE subcategories (id INTEGER PRIMARY KEY AUTOINCREMENT, primary_name TEXT NOT NULL, name TEXT NOT NULL, sort INTEGER DEFAULT 0, origin TEXT DEFAULT 'system', UNIQUE(primary_name, name));
CREATE TABLE category_keywords (id INTEGER PRIMARY KEY AUTOINCREMENT, category TEXT NOT NULL, word TEXT NOT NULL, origin TEXT DEFAULT 'system', sort INTEGER DEFAULT 0);
CREATE TABLE family_accounts (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE NOT NULL);
CREATE TABLE change_log (id INTEGER PRIMARY KEY AUTOINCREMENT, created_at TEXT NOT NULL, action TEXT NOT NULL, entry_id INTEGER, counterparty TEXT DEFAULT '', occurred_at TEXT DEFAULT '', amount REAL, direction_before TEXT DEFAULT '', direction_after TEXT DEFAULT '', amount_before REAL, amount_after REAL, category_before TEXT DEFAULT '', category_after TEXT DEFAULT '', subcategory_before TEXT DEFAULT '', subcategory_after TEXT DEFAULT '', reason TEXT DEFAULT '', detail TEXT DEFAULT '');
CREATE TABLE app_meta (key TEXT PRIMARY KEY, value TEXT);
INSERT INTO app_meta VALUES ('fingerprint_alg','fingerprint-v2');
INSERT INTO categories (name, sort) VALUES ('日常购物',1),('收入所得',2),('交通出行',3),('餐饮食品',4);
INSERT INTO subcategories (primary_name, name, sort) VALUES
 ('日常购物','未分类',1),('收入所得','未分类',1),('交通出行','未分类',1),('餐饮食品','未分类',1);
INSERT INTO category_keywords (category, word, origin, sort) VALUES
 ('日常购物','超市','system',1),('收入所得','工资','system',1),('交通出行','地铁','system',1),('餐饮食品','餐厅','system',1);
INSERT INTO family_accounts (name) VALUES ('家人甲');
INSERT INTO import_batches (id, filename, source, owner, created_at, row_count, inserted, skipped) VALUES (1,'移动端测试账单.csv','支付宝','本人','2026-12-01 09:00:00',4,4,0);
INSERT INTO ledger_entries (occurred_at,amount,direction,source,counterparty,description,category,subcategory,owner,fingerprint,import_batch_id,raw_json) VALUES
 ('2026-12-01 10:00:00',5000,'income','支付宝','某公司','工资收入','收入所得','未分类','本人','mfp1',1,'{}'),
 ('2026-12-02 10:00:00',320.5,'expense','支付宝','某超市','生活用品','日常购物','未分类','本人','mfp2',1,'{}'),
 ('2026-12-03 10:00:00',26,'expense','微信','地铁公司','乘车码','交通出行','未分类','本人','mfp3',1,'{}'),
 ('2026-12-04 10:00:00',88,'expense','京东','某餐厅','晚餐','餐饮食品','未分类','本人','mfp4',1,'{}');
INSERT INTO change_log (created_at,action,counterparty,occurred_at,amount,direction_before,direction_after,amount_before,amount_after,category_before,category_after,subcategory_before,subcategory_after,reason) VALUES
 ('2026-12-05 10:00:00','manual_ignore','某超市','2026-12-02 10:00:00',320.5,'expense','ignore',320.5,320.5,'日常购物','日常购物','未分类','未分类','测试备注');
`
const dbFile = path.join(TMP, 'seed.db')
const py = `import sqlite3,sys\nc=sqlite3.connect(sys.argv[1])\nc.executescript(${JSON.stringify(schema)})\nc.commit();c.close()`
assert.equal(spawnSync('C:/Users/99432/.venv/Scripts/python.exe', ['-c', py, dbFile], { encoding: 'utf8' }).status, 0)
const seedDB = fs.readFileSync(dbFile).toString('base64')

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
  '--window-size=390,844', 'about:blank',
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
  await send('Page.enable')
  await send('Emulation.setDeviceMetricsOverride', {
    width: 390, height: 844, deviceScaleFactor: 1, mobile: true,
  })
  const evaluate = async expression => {
    const r = await send('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true })
    if (r.result?.exceptionDetails) throw new Error(r.result.exceptionDetails.text)
    return r.result?.result?.value
  }
  const waitFor = async (expr, timeout = 15000) => {
    const until = Date.now() + timeout
    while (Date.now() < until) {
      try { if (await evaluate(expr)) return true } catch {}
      await new Promise(r => setTimeout(r, 150))
    }
    return false
  }
  const navigate = async url => {
    await send('Page.navigate', { url: `http://127.0.0.1:${PORT}${url}` })
    assert.ok(await waitFor('document.readyState === "complete"'), `页面未加载: ${url}`)
  }
  const clickText = text => evaluate(`(() => {
    const el = [...document.querySelectorAll('button')].find(x => x.textContent.trim() === ${JSON.stringify(text)});
    if (!el) return false; el.click(); return true;
  })()`)
  const putDB = async b64 => evaluate(`(async () => {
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
    db.close(); return true;
  })()`)

  await navigate(`/${BLANK}`)
  await putDB(seedDB)

  const pages = [
    ['import', '选择账单文件'],
    ['ledger', '📋 流水'],
    ['report', '总支出'],
    ['audit', '处理记录'],
    ['rules', '分类规则'],
  ]
  for (const [name, marker] of pages) {
    await navigate(`/${name}`)
    assert.ok(await waitFor(`document.body.innerText.includes(${JSON.stringify(marker)})`), `${name} 页未加载`)
    await new Promise(r => setTimeout(r, 1200)) // 等图表动画
    const width = await evaluate('({ scroll: document.documentElement.scrollWidth, inner: window.innerWidth })')
    assert.ok(width.scroll <= width.inner + 1, `${name} 页横向溢出: ${JSON.stringify(width)}`)
    if (name === 'ledger') {
      const tableScroll = await evaluate(`(() => {
        const el = document.querySelector('.table-scroll');
        return el ? { client: el.clientWidth, scroll: el.scrollWidth } : null;
      })()`)
      assert.ok(tableScroll && tableScroll.scroll > tableScroll.client, '窄屏表格未进入横向滚动')
    }
    const shot = await send('Page.captureScreenshot', { format: 'png', captureBeyondViewport: true })
    fs.writeFileSync(path.join(TMP, `${name}.png`), Buffer.from(shot.result.data, 'base64'))
    if (name === 'rules' || name === 'ledger' || name === 'audit') {
      await evaluate(`(() => {
        const el = [...document.querySelectorAll('.card')].find(c => c.querySelector('table'));
        if (el) el.scrollIntoView({ block: 'start' }); return true;
      })()`)
      await new Promise(r => setTimeout(r, 300))
      const close = await send('Page.captureScreenshot', { format: 'png', captureBeyondViewport: false })
      fs.writeFileSync(path.join(TMP, `${name}-table.png`), Buffer.from(close.result.data, 'base64'))
    }
  }
  // 「收入所得/未分类」标题曾因右侧输入框挤压而竖排，显式回归
  await navigate('/rules')
  assert.ok(await waitFor('document.body.innerText.includes("一级分类")'), '规则页重载失败')
  assert.ok(await clickText('收入所得'), '未找到收入所得一级分类')
  assert.ok(await waitFor('document.body.innerText.includes("收入所得/未分类")'), '分类路径未显示')
  const titleHeight = await evaluate(`(() => {
    const el = [...document.querySelectorAll('.card .font-semibold')].find(x => x.textContent.includes('收入所得/未分类'));
    return el ? el.getBoundingClientRect().height : -1;
  })()`)
  assert.ok(titleHeight > 0 && titleHeight < 40, `分类路径标题被挤成多行: ${titleHeight}px`)
  const shot2 = await send('Page.captureScreenshot', { format: 'png', captureBeyondViewport: false })
  fs.writeFileSync(path.join(TMP, 'rules-income.png'), Buffer.from(shot2.result.data, 'base64'))

  console.log('Mobile layout check passed: no horizontal overflow at 390px')
  console.log('Screenshots:', TMP)
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
}
