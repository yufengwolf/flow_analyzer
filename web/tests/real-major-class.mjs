// A1 真实账单验证：用真实支付宝/微信账单导入新库，检查大类闸门后的分类归属。
// 不发假数据、不靠 state 自证：读 IndexedDB 里的 sqlite 文件，用 sqlite3 实际统计。
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const BILLS = 'C:/Users/99432/Desktop/个人数据/账单/xdl'
const FILES = [
  ['xdl支付宝交易明细(20230101-20231231).csv', '支付宝交易明细(2023).csv', '支付宝'],
  ['xdl支付宝交易明细(20240101-20241231).csv', '支付宝交易明细(2024).csv', '支付宝'],
  ['xdl支付宝交易明细(20250101-20251231).csv', '支付宝交易明细(2025).csv', '支付宝'],
  ['支付宝交易明细(20260101-20261215).csv', '支付宝交易明细(2026).csv', '支付宝'],
  ['微信支付账单流水文件(20230101-20231231).xlsx', '微信账单(2023).xlsx', '微信'],
  ['微信支付账单流水文件(20240101-20241231).xlsx', '微信账单(2024).xlsx', '微信'],
  ['微信支付账单流水文件(20250101-20251231).xlsx', '微信账单(2025).xlsx', '微信'],
  ['微信支付账单流水文件(20260101-20260831).xlsx', '微信账单(2026).xlsx', '微信'],
]
for (const [name] of FILES) assert.ok(fs.existsSync(path.join(BILLS, name)), `真实账单不存在: ${name}`)

const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-real-major-'))
const PORT = 8153
const CDP_PORT = 9249
const CHROME = 'C:/Program Files/Google/Chrome/Application/chrome.exe'
const BLANK = '__major_blank.html'

const server = http.createServer((req, res) => {
  let p = decodeURIComponent(new URL(req.url, 'http://x').pathname)
  if (p === '/' || !path.extname(p)) p = '/index.html'
  const file = path.join(DIST, p)
  if (!file.startsWith(DIST) || !fs.existsSync(file)) { res.writeHead(404); return res.end('not found') }
  const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.wasm': 'application/wasm', '.json': 'application/json', '.mjs': 'text/javascript' }
  res.writeHead(200, { 'content-type': types[path.extname(file)] || 'application/octet-stream' })
  fs.createReadStream(file).pipe(res)
})
await new Promise(resolve => server.listen(PORT, '127.0.0.1', resolve))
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
  await new Promise((resolve, reject) => { ws.onopen = resolve; ws.onerror = reject })
  let seq = 0
  const pending = new Map()
  ws.onmessage = ev => {
    const msg = JSON.parse(ev.data)
    if (msg.method === 'Page.javascriptDialogOpening' && msg.params?.type === 'confirm') {
      ws.send(JSON.stringify({ id: ++seq, method: 'Page.handleJavaScriptDialog', params: { accept: true } }))
      return
    }
    if (msg.id && pending.has(msg.id)) { pending.get(msg.id)(msg); pending.delete(msg.id) }
  }
  const send = (method, params = {}) => new Promise(resolve => {
    const id = ++seq
    pending.set(id, resolve)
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
      if (await evaluate(expr)) return true
      await new Promise(r => setTimeout(r, 150))
    }
    return false
  }
  const navigate = async url => {
    await send('Page.navigate', { url: `http://127.0.0.1:${PORT}${url}` })
    assert.ok(await waitFor('document.readyState === "complete"'), `页面未加载: ${url}`)
  }
  const clickText = (text, exact = false) => evaluate(`(() => {
    const bs = [...document.querySelectorAll('button')];
    const b = bs.find(x => x.textContent.trim() === ${JSON.stringify(text)}) || (${exact} ? null : bs.find(x => x.textContent.includes(${JSON.stringify(text)})));
    if (!b) return false; b.click(); return true;
  })()`)
  const importFile = async (b64, name) => {
    assert.ok(await evaluate(`(() => {
      const input = document.querySelector('input[type=file]');
      if (!input) return false;
      const bytes = Uint8Array.from(atob('${b64}'), c => c.charCodeAt(0));
      const dt = new DataTransfer();
      dt.items.add(new File([bytes], ${JSON.stringify(name)}, { type: '' }));
      input.files = dt.files;
      input.dispatchEvent(new Event('change', { bubbles: true }));
      return true;
    })()`), `未找到上传入口: ${name}`)
  }

  await navigate(`/${BLANK}`)
  await navigate('/import')
  assert.ok(await waitFor('document.body.innerText.includes("选择账单文件")'), '导入页未加载')

  for (const [name, asName, label] of FILES) {
    const b64 = fs.readFileSync(path.join(BILLS, name)).toString('base64')
    await importFile(b64, asName)
    assert.ok(await waitFor(`document.body.innerText.includes(${JSON.stringify('✓ ' + label)})`), `${name} 未识别为 ${label}`)
    assert.ok(await clickText('确认导入'), `${name} 确认导入失败`)
    if (await waitFor('!!document.querySelector(\'[data-testid="owner-prompt"]\')', 3000)) {
      assert.ok(await clickText('不设置归属人，仍要导入'), `${name} 跳过归属人失败`)
    }
    assert.ok(await waitFor('document.body.innerText.includes("导入完成")'), `${name} 导入未完成`)
    console.log(`  已导入 ${asName}`)
  }

  // 读 IndexedDB 里的 sqlite 二进制（真实库，非构造数据）
  const b64 = await evaluate(`(async () => {
    const db = await new Promise((res, rej) => {
      const r = indexedDB.open('flow-analyzer', 1);
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    });
    const bytes = await new Promise((res, rej) => {
      const r = db.transaction('sqlite-file', 'readonly').objectStore('sqlite-file').get('main');
      r.onsuccess = () => res(new Uint8Array(r.result)); r.onerror = () => rej(r.error);
    });
    db.close(); let s = ''; for (const b of bytes) s += String.fromCharCode(b); return btoa(s);
  })()`)
  const checkDb = path.join(TMP, 'check.db')
  fs.writeFileSync(checkDb, Buffer.from(b64, 'base64'))

  const py = `import sqlite3,sys,json,collections
c=sqlite3.connect(sys.argv[1])
rows=c.execute('select direction,category,amount from ledger_entries').fetchall()
inc=collections.Counter(cat for d,cat,a in rows if d=='income')
# 新 direction 三值模型：退款行是 income + __refund_role，支出侧只统计 expense
exp=collections.Counter(cat for d,cat,a in rows if d == 'expense')
out={
 'total':len(rows),
 'amount_total':round(sum(float(a or 0) for d,cat,a in rows),2),
 'income_total':sum(inc.values()),
 'income_in_expense_cats':sum(n for cat,n in inc.items() if cat not in ('收入所得','ignore')),
 'expense_in_income':exp.get('收入所得',0),
 'income_by_cat':dict(inc),
 'expense_by_cat':dict(exp),
}
print(json.dumps(out,ensure_ascii=False))`
  const r = spawnSync('C:/Users/99432/.venv/Scripts/python.exe', ['-c', py, checkDb], { encoding: 'utf8' })
  assert.equal(r.status, 0, r.stderr)
  const stat = JSON.parse(r.stdout)

  console.log('真实账单 A1 分类结果:')
  console.log(`  总行数 ${stat.total}，金额合计 ¥${stat.amount_total}`)
  console.log(`  收入行 ${stat.income_total}，按一级分类: ${JSON.stringify(stat.income_by_cat)}`)
  console.log(`  支出/退款行按一级分类: ${JSON.stringify(stat.expense_by_cat)}`)
  console.log(`  收入落支出类 ${stat.income_in_expense_cats}，支出/退款落收入所得 ${stat.expense_in_income}`)

  assert.ok(stat.total > 1000, `真实账单行数过少: ${stat.total}`)
  assert.ok(stat.income_total > 100, `真实收入行过少: ${stat.income_total}`)
  assert.equal(stat.income_in_expense_cats, 0, '收入行不应落入支出类')
  assert.equal(stat.expense_in_income, 0, '支出/退款行不应落入收入所得')
  console.log('Real-major-class check passed with actual alipay + wechat statements')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
}
