// 真实 Chrome：抖音支付 PDF（4 份真实账单）识别、坐标切列、水印排除与导入落库。
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const BILLS = 'C:/Users/99432/Desktop/个人数据/账单/xdl'
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-douyin-pdf-'))
const PORT = 8151
const CDP_PORT = 9251
const CHROME = 'C:/Program Files/Google/Chrome/Application/chrome.exe'
const PY = 'C:/Users/99432/.venv/Scripts/python.exe'
const BLANK = '__test_blank.html'

const files = fs.readdirSync(BILLS).filter(x => /^dy_.*\.pdf$/.test(x)).sort()
assert.equal(files.length, 4, '抖音账单目录应有 4 份 PDF')
const uploads = files.map(name => ({ name, b64: fs.readFileSync(path.join(BILLS, name)).toString('base64') }))
const EXPECT_ROWS = { [files[0]]: 12, [files[1]]: 3, [files[2]]: 15, [files[3]]: 1 }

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
`
const dbFile = path.join(TMP, 'seed.db')
assert.equal(spawnSync(PY, ['-c', `import sqlite3,sys\nc=sqlite3.connect(sys.argv[1])\nc.executescript(${JSON.stringify(schema)})\nc.commit();c.close()`, dbFile], { encoding: 'utf8' }).status, 0)
const seedDB = fs.readFileSync(dbFile).toString('base64')

const server = http.createServer((req, res) => {
  let p = decodeURIComponent(new URL(req.url, 'http://x').pathname)
  if (p === '/' || !path.extname(p)) p = '/index.html'
  const file = path.join(DIST, p)
  if (!file.startsWith(DIST) || !fs.existsSync(file)) { res.writeHead(404); return res.end('not found') }
  const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.wasm': 'application/wasm', '.mjs': 'text/javascript', '.json': 'application/json' }
  res.writeHead(200, { 'content-type': types[path.extname(file)] || 'application/octet-stream' })
  fs.createReadStream(file).pipe(res)
})
await new Promise(r => server.listen(PORT, '127.0.0.1', r))
fs.writeFileSync(path.join(DIST, BLANK), '<!doctype html><meta charset="utf-8"><title>blank</title>')

const chrome = spawn(CHROME, [
  '--headless=new', '--disable-gpu', '--no-sandbox', '--no-first-run',
  `--remote-debugging-port=${CDP_PORT}`, `--user-data-dir=${path.join(TMP, 'profile')}`,
  '--window-size=1440,1200', 'about:blank',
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
  await new Promise((res, rej) => { ws.onopen = res; ws.onerror = rej })
  let seq = 0
  const pending = new Map()
  ws.onmessage = ev => {
    const m = JSON.parse(ev.data)
    if (m.id && pending.has(m.id)) { pending.get(m.id)(m); pending.delete(m.id) }
  }
  const send = (method, params = {}) => new Promise(res => {
    const id = ++seq
    pending.set(id, res)
    ws.send(JSON.stringify({ id, method, params }))
  })
  await send('Page.enable')
  const evaluate = async expression => {
    const r = await send('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true })
    if (r.result?.exceptionDetails) throw new Error(r.result.exceptionDetails.exception?.description || r.result.exceptionDetails.text)
    return r.result?.result?.value
  }
  const waitFor = async (expr, timeout = 30000) => {
    const until = Date.now() + timeout
    while (Date.now() < until) {
      try { if (await evaluate(expr)) return true } catch {}
      await new Promise(r => setTimeout(r, 200))
    }
    return false
  }
  const navigate = async url => {
    await send('Page.navigate', { url: `http://127.0.0.1:${PORT}${url}` })
    assert.ok(await waitFor('document.readyState === "complete"'), `页面未加载: ${url}`)
  }
  const clickText = text => evaluate(`(() => {
    const b = [...document.querySelectorAll('button')].find(x => x.textContent.includes(${JSON.stringify(text)}))
    if (!b) return false; b.click(); return true
  })()`)
  const putDB = async b64 => evaluate(`(async () => {
    const bytes = Uint8Array.from(atob('${b64}'), c => c.charCodeAt(0))
    const db = await new Promise((res, rej) => {
      const r = indexedDB.open('flow-analyzer', 1)
      r.onupgradeneeded = () => { if (!r.result.objectStoreNames.contains('sqlite-file')) r.result.createObjectStore('sqlite-file') }
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error)
    })
    await new Promise((res, rej) => {
      const tx = db.transaction('sqlite-file', 'readwrite')
      tx.objectStore('sqlite-file').put(bytes, 'main')
      tx.oncomplete = res; tx.onerror = () => rej(tx.error)
    })
    db.close(); return true
  })()`)
  const getDB = () => evaluate(`(async () => {
    const db = await new Promise((res, rej) => {
      const r = indexedDB.open('flow-analyzer', 1)
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error)
    })
    const bytes = await new Promise((res, rej) => {
      const r = db.transaction('sqlite-file', 'readonly').objectStore('sqlite-file').get('main')
      r.onsuccess = () => res(new Uint8Array(r.result)); r.onerror = () => rej(r.error)
    })
    db.close(); let s = ''; for (const b of bytes) s += String.fromCharCode(b); return btoa(s)
  })()`)

  await navigate(`/${BLANK}`)
  await putDB(seedDB)
  await navigate('/import')
  assert.ok(await waitFor('document.body.innerText.includes("选择账单文件")'), '导入页未加载')

  const uploadExpr = `(() => {
    const input = [...document.querySelectorAll('input[type=file]')].find(x => x.accept.includes('.pdf'))
    if (!input) return false
    const dt = new DataTransfer()
    for (const u of ${JSON.stringify(uploads)}) {
      const bytes = Uint8Array.from(atob(u.b64), c => c.charCodeAt(0))
      dt.items.add(new File([bytes], u.name, { type: 'application/pdf' }))
    }
    input.files = dt.files
    input.dispatchEvent(new Event('change', { bubbles: true }))
    return true
  })()`
  assert.equal(await evaluate(uploadExpr), true, '未找到 PDF 上传入口')
  assert.ok(await waitFor("[...document.querySelectorAll('span')].filter(x => x.textContent.includes('✓ 抖音')).length === 4"), '四份 PDF 未全部识别为抖音')
  const statusText = await evaluate('document.body.innerText')
  for (const [name, count] of Object.entries(EXPECT_ROWS)) {
    assert.ok(statusText.includes(`${count} 行`), `文件 ${name} 预览行数不是 ${count}`)
  }
  assert.equal(await evaluate(`(() => {
    const el = [...document.querySelectorAll('div')].find(x => x.textContent.includes(${JSON.stringify(files[0])}) && x.className.includes('rounded-md'))
    if (!el) return false; el.click(); return true
  })()`), true, '未找到首份账单文件行')
  assert.ok(await waitFor("!!document.querySelector('table tbody tr')"), '预览表格未出现')
  assert.ok(await evaluate("document.querySelector('table').innerText.includes('2026-09-08')"), '首份账单首行未出现在预览')
  assert.ok(await evaluate("document.querySelector('table').innerText.includes('douyin')"), '预览平台列不是 douyin')
  assert.ok(!(await evaluate("document.querySelector('table').innerText.includes('2030-01-01')")), '斜向水印不应成为交易')

  assert.ok(await clickText('确认导入'), '确认导入失败')
  assert.ok(await waitFor('!!document.querySelector(\'[data-testid="owner-prompt"]\')'), '未弹归属人确认')
  assert.ok(await clickText('不设置归属人，仍要导入'), '跳过归属人失败')
  assert.ok(await waitFor('document.body.innerText.includes("账单已导入")'), '导入未完成')

  const b64 = await getDB()
  const checkDb = path.join(TMP, 'check.db')
  fs.writeFileSync(checkDb, Buffer.from(b64, 'base64'))
  const query = `import sqlite3,sys,json
c=sqlite3.connect(sys.argv[1])
print(json.dumps({
 'total': c.execute("select count(*) from ledger_entries").fetchone()[0],
 'by_source': c.execute("select source,count(*) from ledger_entries group by 1").fetchall(),
 'by_direction': c.execute("select direction,count(*) from ledger_entries group by 1").fetchall(),
 'refunds': c.execute("select count(*) from ledger_entries where json_extract(raw_json,'$.__refund_role')='refund'").fetchone()[0],
 'paired_refunds': c.execute("select count(*) from ledger_entries where json_extract(raw_json,'$.__refund_applied.action')='net'").fetchone()[0],
 'standalone_refunds': c.execute("select count(*) from ledger_entries where json_extract(raw_json,'$.__refund_applied.action')='standalone'").fetchone()[0],
 'funded': c.execute("select count(*) from ledger_entries where json_extract(raw_json,'$.__funding_source.bank') is not null").fetchone()[0],
 'sample': c.execute("select occurred_at,amount,direction,counterparty,order_id,payment_method from ledger_entries where order_id=?", ('TP2023100413061206047826088887',)).fetchone(),
}, ensure_ascii=False))`
  const r = spawnSync(PY, ['-c', query, checkDb], { encoding: 'utf8' })
  assert.equal(r.status, 0, r.stderr)
  const db = JSON.parse(r.stdout)
  assert.equal(db.total, 31, '四份账单合计应为 31 行')
  assert.deepEqual(db.by_source, [['douyin', 31]])
  assert.deepEqual(db.by_direction, [['expense', 26], ['income', 5]])
  assert.equal(db.refunds, 5, '退款行应写 __refund_role')
  assert.equal(db.paired_refunds, 2, '18.50 / 17.70 两笔退款应配对到当月月付原单')
  assert.equal(db.standalone_refunds, 3, '2024 三笔 29.90 原单不在账单内，保留独立退款')
  assert.equal(db.funded, 13, '银行卡付款行应写 __funding_source')
  assert.deepEqual(db.sample, ['2023-10-04 13:06:16', 35.8, 'expense', '抖音生活服务', 'TP2023100413061206047826088887', '工商银行借记卡(5600)'])

  console.log('Douyin PDF browser check passed: 4 real statements, 31 rows, watermark excluded, refunds/funding tagged')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
}
