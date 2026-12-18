// 真实 Chrome：招商银行交易流水 PDF（真实账单）识别、坐标切列、图形水印排除、合并统计校验与导入落库。
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const BILLS = 'C:/Users/99432/Desktop/个人数据/账单/xdl'
const PDF_NAME = '招商银行交易流水(申请时间2026年12月15日19时30分19秒).pdf'
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-cmb-pdf-'))
const PORT = 8152
const CDP_PORT = 9252
const CHROME = 'C:/Program Files/Google/Chrome/Application/chrome.exe'
const PY = 'C:/Users/99432/.venv/Scripts/python.exe'
const BLANK = '__test_blank.html'

const pdfB64 = fs.readFileSync(path.join(BILLS, PDF_NAME)).toString('base64')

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
// 本地私有 *.user.json 会进 dist/seeds，把白名单/关键词带进测试，使断言依赖个人数据。
// 测试期间临时移走，结束后恢复，保证同一账单在任何机器上都得到相同结果。
const SEEDS_DIR = path.join(DIST, 'seeds')
const movedUserSeeds = []
for (const name of fs.readdirSync(SEEDS_DIR)) {
  if (!name.endsWith('.user.json')) continue
  const from = path.join(SEEDS_DIR, name)
  const to = path.join(TMP, name)
  fs.copyFileSync(from, to)
  fs.renameSync(from, `${from}.test-off`)
  movedUserSeeds.push([from, to])
}
const restoreUserSeeds = () => {
  for (const [from, to] of movedUserSeeds) {
    if (fs.existsSync(to)) fs.copyFileSync(to, from)
    fs.rmSync(`${from}.test-off`, { force: true })
  }
}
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
    const bytes = Uint8Array.from(atob('${pdfB64}'), c => c.charCodeAt(0))
    const dt = new DataTransfer()
    dt.items.add(new File([bytes], ${JSON.stringify(PDF_NAME)}, { type: 'application/pdf' }))
    input.files = dt.files
    input.dispatchEvent(new Event('change', { bubbles: true }))
    return true
  })()`
  assert.equal(await evaluate(uploadExpr), true, '未找到 PDF 上传入口')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 招商银行")'), 'PDF 未被识别为招商银行')
  const statusText = await evaluate('document.body.innerText')
  assert.ok(statusText.includes('73 行'), `预览行数不是 73: ${statusText.slice(0, 500)}`)
  assert.ok(statusText.includes('合并统计校验通过'), '页尾合并收支校验未通过')
  assert.equal(await evaluate(`(() => {
    const el = [...document.querySelectorAll('div')].find(x => x.textContent.includes(${JSON.stringify(PDF_NAME)}) && x.className.includes('rounded-md'))
    if (!el) return false; el.click(); return true
  })()`), true, '未找到招行账单文件行')
  assert.ok(await waitFor("!!document.querySelector('table tbody tr')"), '预览表格未出现')
  const preview = await evaluate("document.querySelector('table').innerText")
  assert.ok(preview.includes('2023-09-26'), '首行日期未出现在预览')
  assert.ok(preview.includes('信用卡预约还款'), '信用卡还款行未出现在预览')
  assert.ok(!preview.includes('2030-01-01'), '斜向水印文字不应成为交易')
  // 真实账单的 0.04 元余额跳变要显示具体差额，且语气是提示不是失败
  assert.ok(await waitFor('document.body.innerText.includes("余额跳变 1 行")'), '真实账单余额跳变未提示')
  assert.ok(await waitFor('document.body.innerText.includes("相差 0.04 元")'), '真实账单 0.04 差额未显示')
  assert.ok(await waitFor('document.body.innerText.includes("不影响导入")'), '余额跳变未说明不影响导入')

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
 'funded': c.execute("select count(*) from ledger_entries where json_extract(raw_json,'$.__funding_source.bank')='cmb'").fetchone()[0],
 'income_sum': round(c.execute("select coalesce(sum(amount),0) from ledger_entries where direction='income'").fetchone()[0],2),
 'expense_sum': round(c.execute("select coalesce(sum(amount),0) from ledger_entries where direction='expense'").fetchone()[0],2),
 'sample': c.execute("select occurred_at,amount,direction,counterparty,description from ledger_entries where amount=3.92").fetchone(),
 'asset_rows': c.execute("select count(*) from ledger_entries where json_extract(raw_json,'$.__settlement.kind')='asset-transfer'").fetchone()[0],
 'asset_fund': c.execute("select count(*) from ledger_entries where json_extract(raw_json,'$.__settlement.kind')='asset-transfer' and json_extract(raw_json,'$.交易摘要')='基金申购'").fetchone()[0],
 'asset_fund_sum': round(c.execute("select coalesce(sum(amount),0) from ledger_entries where json_extract(raw_json,'$.__settlement.kind')='asset-transfer' and json_extract(raw_json,'$.交易摘要')='基金申购'").fetchone()[0],2),
 'asset_ignored': c.execute("select count(*) from ledger_entries where json_extract(raw_json,'$.__settlement.kind')='asset-transfer' and category='ignore'").fetchone()[0],
 'asset_audit': c.execute("select count(*) from change_log where action='asset_ignore'").fetchone()[0],
 'housing_kept': c.execute("select count(*) from ledger_entries where counterparty like '%住房基金%' and json_extract(raw_json,'$.__settlement.kind') is not null").fetchone()[0],
}, ensure_ascii=False))`
  const r = spawnSync(PY, ['-c', query, checkDb], { encoding: 'utf8' })
  assert.equal(r.status, 0, r.stderr)
  const db = JSON.parse(r.stdout)
  assert.equal(db.total, 73, '真实招行账单应落库 73 行')
  assert.deepEqual(db.by_source, [['cmb', 73]])
  assert.equal(db.by_direction[0][0], 'expense')
  assert.equal(db.by_direction[1][0], 'income')
  assert.equal(db.funded, 73, '每行应带招商银行尾号来源')
  assert.equal(db.income_sum, 346801.12, '收入合计应与页尾合并统计一致')
  assert.equal(db.expense_sum, 346735.80, '支出合计应与页尾合并统计一致')
  // 真实账单 30 笔基金申购 -30 万整类忽略，方向仍保留 expense 事实
  assert.equal(db.asset_fund, 30, '30 笔基金申购应打资产划转标记')
  assert.equal(db.asset_fund_sum, 300000, '基金申购金额合计应为 30 万（支出方向）')
  assert.ok(db.asset_rows >= 30, '朝朝宝转出等同性质行也应忽略')
  assert.equal(db.asset_ignored, db.asset_rows, '资产划转行分类都应为 ignore')
  assert.equal(db.asset_audit, db.asset_rows, '每笔资产划转都应留处理记录')
  assert.equal(db.housing_kept, 0, '住房基金汇入是真实收入，不能被误伤')

  console.log('CMB PDF browser check passed: 73 real rows, totals verified, 30 fund purchases ignored')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
  restoreUserSeeds()
}
