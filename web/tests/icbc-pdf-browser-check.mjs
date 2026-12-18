// 真实 Chrome：工商银行借记账户历史明细 PDF 识别、竖排版式还原、余额校验与导入
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-icbc-pdf-'))
const PORT = 8147
const CDP_PORT = 9243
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

// 合成不含真实账户信息的工行同版式 PDF：横向 /Rotate 90 + 竖排文字；
// 两页使用完全相同的 axis（77/95），旧实现若跨页抓行会拼出错误金额。
const pdfFile = path.join(TMP, 'icbc-statement.pdf')
const badPdfFile = path.join(TMP, 'icbc-bad-balance.pdf')
const otherPdfFile = path.join(TMP, 'icbc-other-account.pdf')
const genPy = `
import pymupdf, sys
HEADERS = [
 (94.61,'交易日期'),(165.06,'账号'),(220.38,'储种'),(252.92,'序号'),(285.46,'币种'),
 (313.94,'钞汇'),(346.48,'摘要'),(383.09,'地区'),(427.54,'收入/支出金额'),(531.15,'余额'),
 (596.55,'对方户名'),(664.07,'对方账号'),(730.46,'渠道'),
]
COLS = [('account',138.81),('type',220.38),('seq',251.17),('currency',281.96),('note',317.44),
 ('summary',335.98),('region',383.09),('amount',441.54),('balance',522.40),
 ('party',584.55),('party_account',657.07),('channel',723.46)]
def build(path, bad=False, who='测试用户', card='6212261202040145600'):
    doc = pymupdf.open()
    def make_page(rows):
        page = doc.new_page(width=595, height=842)
        page.set_rotation(90)
        page.insert_font(fontname='hei', fontfile='C:/Windows/Fonts/simhei.ttf')
        def put(axis, t5, s, size=7):
            page.insert_text((axis, 842 - t5), s, fontname='hei', fontsize=size, rotate=90)
        put(24, 269, '中国工商银行借记账户历史明细（电子版）', 16)
        put(44, 86.2, '卡号 ' + card, 12)
        put(44, 247.86, '户名：' + who, 12)
        put(44, 436.47, '起止日期：2025-01-01 — 2025-12-31', 12)
        for t5, h in HEADERS: put(63, t5, h)
        for i, r in enumerate(rows):
            axis = 77 + 18 * i
            put(axis, 91.11, r['date'])
            put(axis + 7, 94.61, r['time'])
            for key, t5 in COLS:
                if r.get(key): put(axis + 4, t5, r[key])
    make_page([
      {'date':'2025-01-01','time':'09:24:44','account':'1202180301000327060','type':'活期','seq':'00001','currency':'人民币','note':'钞','summary':'无卡支付','region':'4600','amount':'-4.00','balance':'100.00','party':'测试商家甲','party_account':'0019****0002','channel':'网上银行'},
      {'date':'2025-01-01','time':'13:46:24','account':'1202180301000327060','type':'活期','seq':'00002','currency':'人民币','note':'钞','summary':'消费(美团)','region':'1202','amount':'-6.00','balance':'94.00','party':'测试商家乙','party_account':'0041****0864','channel':'其他'},
    ])
    # 与第 1 页相同的 axis；100 -> 94 -> 84 -> 104 余额链连续
    make_page([
      {'date':'2025-01-03','time':'09:00:00','account':'1202180301000327060','type':'活期','seq':'00003','currency':'人民币','note':'钞','summary':'跨行汇款','region':'1202','amount':'-10.00','balance':('999.00' if bad else '84.00'),'party':'测试商家丙','party_account':'6214****5506','channel':'手机银行'},
      {'date':'2025-01-04','time':'09:00:00','account':'1202180301000327060','type':'活期','seq':'00004','currency':'人民币','note':'钞','summary':'微信零钱提现','region':'1202','amount':'+20.00','balance':'104.00','party':'测试商家丁','party_account':'5468****2228','channel':'快捷支付'},
    ])
    doc.save(path)
build(sys.argv[1])
build(sys.argv[2], True)
build(sys.argv[3], False, '另一用户', '6222031211009751249')
`
assert.equal(spawnSync(PY, ['-c', genPy, pdfFile, badPdfFile, otherPdfFile], { encoding: 'utf8' }).status, 0)
const pdfB64 = fs.readFileSync(pdfFile).toString('base64')
const badPdfB64 = fs.readFileSync(badPdfFile).toString('base64')
const otherPdfB64 = fs.readFileSync(otherPdfFile).toString('base64')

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
  const upload = async (b64, name) => evaluate(`(() => {
    const input = [...document.querySelectorAll('input[type=file]')].find(x => x.accept.includes('.pdf'))
    if (!input) return false
    const bytes = Uint8Array.from(atob('${b64}'), c => c.charCodeAt(0))
    const dt = new DataTransfer()
    dt.items.add(new File([bytes], ${JSON.stringify(name)}, { type: 'application/pdf' }))
    input.files = dt.files
    input.dispatchEvent(new Event('change', { bubbles: true }))
    return true
  })()`)
  const openFileRow = name => evaluate(`(() => {
    const el = [...document.querySelectorAll('div')].find(x => x.textContent.includes(${JSON.stringify(name)}) && x.className.includes('rounded-md'))
    if (!el) return false; el.click(); return true
  })()`)

  await navigate(`/${BLANK}`)
  await putDB(seedDB)
  await navigate('/import')
  assert.ok(await waitFor('document.body.innerText.includes("选择账单文件")'), '导入页未加载')

  assert.ok(await upload(pdfB64, '工行测试明细.pdf'), '未找到 PDF 上传入口')
  if (!await waitFor('document.body.innerText.includes("✓ 工商银行")')) {
    console.log('PAGE TEXT:', (await evaluate('document.body.innerText')).slice(0, 2000))
  }
  assert.ok(await waitFor('document.body.innerText.includes("✓ 工商银行")'), 'PDF 未被识别为工商银行')
  assert.ok(await openFileRow('工行测试明细.pdf'), '未找到 PDF 文件行')
  assert.ok(await waitFor('document.querySelectorAll(\'tbody tr\').length === 4'), '预览行数不对（跨页漏单）')
  const previewText = await evaluate('document.querySelector(\'table\').innerText')
  for (const marker of ['2025-01-01', '2025-01-04', '测试商家甲', '测试商家丁', '4.00']) {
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
rows=c.execute("select occurred_at,amount,direction,counterparty,description,order_id,source from ledger_entries order by occurred_at").fetchall()
print(json.dumps(rows,ensure_ascii=False))`
  const r = spawnSync(PY, ['-c', query, checkDb], { encoding: 'utf8' })
  assert.equal(r.status, 0, r.stderr)
  const rows = JSON.parse(r.stdout)
  assert.equal(rows.length, 4, '跨页同 axis 行被拼接导致漏单')
  const bySeq = Object.fromEntries(rows.map(x => [x[5], x]))
  assert.equal(bySeq['00001'][1], 4)
  assert.equal(bySeq['00001'][2], 'expense')
  assert.equal(bySeq['00001'][3], '测试商家甲')
  assert.equal(bySeq['00001'][6], 'icbc')
  assert.equal(bySeq['00002'][3], '测试商家乙')
  assert.equal(bySeq['00003'][1], 10)
  assert.equal(bySeq['00004'][2], 'income')
  assert.ok(bySeq['00004'][0].includes('2025-01-04'), '日期解析错误')

  // 同版式、同交易但不同户名/卡号：必须当作两笔，不能互相去重覆盖
  assert.ok(await clickText('继续导入'), '关闭导入结果弹窗失败')
  assert.ok(await upload(otherPdfB64, '工行另一账户.pdf'), '另一账户 PDF 上传失败')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 工商银行")'), '另一账户 PDF 未识别')
  assert.ok(await clickText('确认导入'), '另一账户确认导入失败')
  if (await waitFor('!!document.querySelector(\'[data-testid="owner-prompt"]\')')) {
    assert.ok(await clickText('不设置归属人，仍要导入'), '另一账户跳过归属人失败')
  }
  assert.ok(await waitFor('document.body.innerText.includes("导入完成")'), '另一账户导入未完成')
  const result2 = (await evaluate('document.body.innerText')).match(/导入完成[^\n]*/)?.[0] || ''
  assert.ok(result2.includes('新增 4 条') && result2.includes('重复跳过 0 条'), `另一账户被覆盖: ${result2}`)
  const b64b = await getDB()
  const checkDb2 = path.join(TMP, 'check-other.db')
  fs.writeFileSync(checkDb2, Buffer.from(b64b, 'base64'))
  const query2 = `import sqlite3,sys,json
c=sqlite3.connect(sys.argv[1])
print(json.dumps(c.execute("select json_extract(raw_json,'$.户名'),count(*) from ledger_entries group by 1 order by 1").fetchall(),ensure_ascii=False))`
  const r2 = spawnSync(PY, ['-c', query2, checkDb2], { encoding: 'utf8' })
  assert.equal(r2.status, 0, r2.stderr)
  const holders = JSON.parse(r2.stdout)
  assert.deepEqual(holders, [['另一用户', 4], ['测试用户', 4]], '两账户数据未共存')

  // 余额不连续必须告警，且不静默丢数据
  assert.ok(await clickText('继续导入'), '关闭第二份导入结果弹窗失败')
  assert.ok(await upload(badPdfB64, '工行余额异常.pdf'), '异常余额 PDF 上传失败')
  assert.ok(await waitFor('document.body.innerText.includes("余额跳变 2 行")'), '余额不连续未提示')
  assert.ok(await openFileRow('工行余额异常.pdf'), '未找到异常 PDF 文件行')
  assert.ok(await waitFor('document.body.innerText.includes("不影响导入")'), '预览区未显示温和提示')
  assert.ok(await waitFor('/相差\\s+\\d+\\.\\d{2}\\s+元/.test(document.body.innerText)'), '预览区未显示具体差额')

  console.log('ICBC PDF browser check passed: 4 rows across 2 pages, balance chain ok/alert, rotated layout parsed')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
}
