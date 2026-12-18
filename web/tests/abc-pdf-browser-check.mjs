// 真实 Chrome：农业银行 PDF 明细自动识别、按坐标还原表格并导入
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-abc-pdf-'))
const PORT = 8146
const CDP_PORT = 9242
const CHROME = 'C:/Program Files/Google/Chrome/Application/chrome.exe'
const PY = 'C:/Users/99432/.venv/Scripts/python.exe'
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
`
const dbFile = path.join(TMP, 'seed.db')
assert.equal(spawnSync(PY, ['-c', `import sqlite3,sys\nc=sqlite3.connect(sys.argv[1])\nc.executescript(${JSON.stringify(schema)})\nc.commit();c.close()`, dbFile], { encoding: 'utf8' }).status, 0)
const seedDB = fs.readFileSync(dbFile).toString('base64')

// 生成不含真实账户信息的同版式 PDF：两页行 y 坐标完全相同（真实农行版式），
// 含折行对手信息与重复日志号；旧实现按全库 y 抓行会把两页拼成一行导致漏单。
const pdfFile = path.join(TMP, 'abc-statement.pdf')
const badPdfFile = path.join(TMP, 'abc-bad-balance.pdf')
const genPy = `
import pymupdf, sys
font_path = 'C:/Windows/Fonts/simhei.ttf'
HEADERS = [(52,'交易日期'),(97.2,'交易时间'),(137.6,'交易摘要'),(178,'交易金额'),(218.5,'本次余额'),(258.9,'对手信息'),(311.2,'日志号'),(356.4,'交易渠道'),(396.8,'交易附言')]
COLS = [52,97.2,137.6,178,218.5,258.9,311.2,356.4,396.8]
def build(path, bad_balance=False):
    doc = pymupdf.open()
    def make_page(rows, page_no):
        page = doc.new_page(width=595, height=842)
        page.insert_font(fontname='hei', fontfile=font_path)
        def put(x, y, s, size=8):
            page.insert_text((x, y), s, fontname='hei', fontsize=size)
        put(50, 75, '户名：测试用户', 9)
        put(432.5, 75, '账户：6228480000000000000', 9)
        put(50, 105, '起止日期：20260101-20261214', 9)
        put(401, 105, '电子流水号：ABC-TEST-001', 9)
        put(217.5, 60, '中国农业银行账户活期交易明细清单', 10)
        for x, s in HEADERS: put(x, 125.5, s)
        for y, vals in rows:
            for x, v in zip(COLS, vals): put(x, y, v)
        put(50, 210, '该交易明细因不可预测的非人控技术原因可能导致数据缺失，明细内容仅供参考')
        put(270.5, 822, '第%d页，共2页' % page_no)
    # 余额链连续：100.00 -(-12.34)=112.34, 112.34-0.01=112.33, 112.33-0=112.33, 112.33-(-5)=117.33
    make_page([
     (143, ['20261201','101010','支付宝','-12.34','100.00','测试商家甲','A000000001','电子商务','UA111测试商家甲公司']),
     (158, ['20261121','','结息','+0.01','112.34','--','0000000001','','个人活期结息']),
     (173, ['20261121','','利息税','+0.00','112.33','--','0000000001','','个人活期结息']),
     (188, ['20261101','095500','微信支付','-5.00','112.33','测试商户乙','B000000002','电子商务','NA222测试商户乙']),
    ], 1)
    # 第 2 页使用与第 1 页完全相同的 y=143/158；117.33-8.88=108.45 跨页也连续
    make_page([
     # 日志号与第 1 页结息行相同，验证重复日志号不会导致其中一行被误丢弃
     (143, ['20261006','101010','支付宝','+8.88','999.00' if bad_balance else '117.33','测试商家丁','0000000001','电子商务','NA444测试商家丁']),
     (158, ['20261005','091010','财付通','-7.77','108.45','测试商家丙','C000000003','电子商务','UA333测试商家丙']),
    ], 2)
    p = doc[0]
    p.insert_text((258.9, 143), '公司', fontname='hei', fontsize=8)
    p.insert_text((396.8, 188), '服务', fontname='hei', fontsize=8)
    doc.save(path)
build(sys.argv[1])
build(sys.argv[2], True)
`
assert.equal(spawnSync(PY, ['-c', genPy, pdfFile, badPdfFile], { encoding: 'utf8' }).status, 0)
const pdfB64 = fs.readFileSync(pdfFile).toString('base64')
const badPdfB64 = fs.readFileSync(badPdfFile).toString('base64')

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
    if (r.result?.exceptionDetails) throw new Error(r.result.exceptionDetails.text)
    return r.result?.result?.value
  }
  const waitFor = async (expr, timeout = 20000) => {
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

  const selected = await evaluate(`(() => {
    const input = [...document.querySelectorAll('input[type=file]')].find(x => x.accept.includes('.pdf'))
    if (!input) return false
    const bytes = Uint8Array.from(atob('${pdfB64}'), c => c.charCodeAt(0))
    const dt = new DataTransfer()
    dt.items.add(new File([bytes], '农行测试明细.pdf', { type: 'application/pdf' }))
    input.files = dt.files
    input.dispatchEvent(new Event('change', { bubbles: true }))
    return true
  })()`)
  assert.ok(selected, '未找到 PDF 上传入口')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 农业银行")'), 'PDF 未被识别为农业银行')
  assert.ok(await evaluate(`(() => {
    const el = [...document.querySelectorAll('div')].find(x => x.textContent.includes('农行测试明细.pdf') && x.className.includes('rounded-md'))
    if (!el) return false; el.click(); return true
  })()`), '未找到 PDF 文件行')
  // 新模型：0 元记录在导入前直接过滤，库里/预览都只保留 5 行非零流水
  assert.ok(await waitFor('document.querySelectorAll(\'tbody tr\').length === 5'), '预览行数不对（跨页漏单 / 0 元行未过滤）')
  assert.ok((await evaluate('document.body.innerText')).includes('已过滤 1 条 0 元记录'), '未提示过滤 0 元记录')
  const previewText = await evaluate('document.querySelector(\'table\').innerText')
  for (const marker of ['2026-12-01', '2026-11-21', '2026-10-05', '测试商家甲公司', '测试商家丙', '12.34']) {
    assert.ok(previewText.includes(marker), `预览缺少 ${marker}: ${previewText}`)
  }
  assert.ok(await waitFor('document.body.innerText.includes("余额校验通过")'), '余额连续未显示校验通过')

  assert.ok(await clickText('确认导入'), '确认导入失败')
  assert.ok(await waitFor('!!document.querySelector(\'[data-testid="owner-prompt"]\')'), '未弹归属人确认')
  assert.ok(await clickText('不设置归属人，仍要导入'), '跳过归属人失败')
  assert.ok(await waitFor('document.body.innerText.includes("导入完成")'), '导入未完成')

  const b64 = await getDB()
  const checkDb = path.join(TMP, 'check.db')
  fs.writeFileSync(checkDb, Buffer.from(b64, 'base64'))
  const query = `import sqlite3,sys,json
c=sqlite3.connect(sys.argv[1])
rows=c.execute("select occurred_at,amount,direction,counterparty,description,order_id,category,raw_json from ledger_entries order by occurred_at desc").fetchall()
print(json.dumps(rows,ensure_ascii=False))`
  const r = spawnSync(PY, ['-c', query, checkDb], { encoding: 'utf8' })
  assert.equal(r.status, 0, r.stderr)
  const rows = JSON.parse(r.stdout)
  assert.equal(rows.length, 5, '跨页同坐标行被拼接导致漏单 / 0 元行未过滤')
  assert.ok(!rows.some(x => x[1] === 0), '0 元行应在导入时被过滤，不应入库')
  const byOrder = Object.fromEntries(rows.map(x => [x[5], x]))
  assert.equal(byOrder['A000000001'][2], 'expense')
  assert.equal(byOrder['A000000001'][3], '测试商家甲公司')
  assert.ok(byOrder['A000000001'][4].includes('测试商家甲公司'), '附言前缀未清理')
  const interestRow = rows.find(x => x[1] === 0.01)
  const dupLogRow = rows.find(x => x[1] === 8.88)
  assert.ok(interestRow && dupLogRow, '重复日志号的两行都应保留')
  // 新模型：direction 只表达资金流向（+ 号 → income），是否计入靠 category/__not_counted，不塞进 direction
  assert.equal(interestRow[2], 'income', '结息行方向由金额符号定（+0.01 → income）')
  assert.equal(dupLogRow[2], 'income', '重复日志号另一行方向由金额符号定（+8.88 → income）')
  assert.equal(byOrder['B000000002'][3], '测试商户乙')
  assert.ok(byOrder['B000000002'][4].includes('服务'), '附言折行未合并')
  assert.equal(byOrder['C000000003'][1], 7.77, '第 2 页行金额被拼接')
  assert.equal(byOrder['C000000003'][2], 'expense')
  assert.equal(byOrder['C000000003'][3], '测试商家丙')
  assert.equal(dupLogRow[1], 8.88, '第 2 页行金额被拼接')
  assert.equal(dupLogRow[3], '测试商家丁')

  // 余额不连续的账单必须告警，且不静默丢数据
  assert.ok(await clickText('继续导入'), '关闭导入结果弹窗失败')
  assert.ok(await evaluate(`(() => {
    const input = [...document.querySelectorAll('input[type=file]')].find(x => x.accept.includes('.pdf'))
    if (!input) return false
    const bytes = Uint8Array.from(atob('${badPdfB64}'), c => c.charCodeAt(0))
    const dt = new DataTransfer()
    dt.items.add(new File([bytes], '余额异常明细.pdf', { type: 'application/pdf' }))
    input.files = dt.files
    input.dispatchEvent(new Event('change', { bubbles: true }))
    return true
  })()`), '异常余额 PDF 上传失败')
  assert.ok(await waitFor('document.body.innerText.includes("余额跳变 2 行")'), '余额不连续未提示')
  assert.ok(await evaluate(`(() => {
    const el = [...document.querySelectorAll('div')].find(x => x.textContent.includes('余额异常明细.pdf') && x.className.includes('rounded-md'))
    if (!el) return false; el.click(); return true
  })()`), '未找到异常 PDF 文件行')
  assert.ok(await waitFor('document.body.innerText.includes("不影响导入")'), '预览区未显示温和提示')
  assert.ok(await waitFor('/相差\\s+\\d+\\.\\d{2}\\s+元/.test(document.body.innerText)'), '预览区未显示具体差额')

  console.log('ABC PDF browser check passed: 5 rows across 2 pages, balance chain ok/alert, wrapped counterparty, duplicate log, zero-amount filtered')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
}
