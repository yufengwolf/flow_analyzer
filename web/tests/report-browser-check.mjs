// 真实 Chrome headless 验证三视图：注入测试账本 → 切换 tab → 校验图表与关键指标
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-report-browser-'))
const DB_PATH = path.join(TMP, 'test.db')
const PORT = 8139
const CDP_PORT = 9235
const CHROME = 'C:/Program Files/Google/Chrome/Application/chrome.exe'
const BLANK = '__test_blank.html'

const py = `
import sqlite3, sys
c = sqlite3.connect(sys.argv[1])
c.executescript("""
CREATE TABLE ledger_entries (
 id INTEGER PRIMARY KEY AUTOINCREMENT, occurred_at TEXT NOT NULL, amount REAL NOT NULL,
 direction TEXT NOT NULL, source TEXT NOT NULL, counterparty TEXT DEFAULT '',
 description TEXT DEFAULT '', raw_category TEXT DEFAULT '', category TEXT DEFAULT '',
 subcategory TEXT DEFAULT '', owner TEXT DEFAULT '', payment_method TEXT DEFAULT '',
 status TEXT DEFAULT '', order_id TEXT DEFAULT '', fingerprint TEXT NOT NULL UNIQUE,
 import_batch_id INTEGER, raw_json TEXT DEFAULT '{}');
CREATE TABLE app_meta (key TEXT PRIMARY KEY, value TEXT);
INSERT INTO app_meta VALUES ('fingerprint_alg','fingerprint-v2');
""")
rows = [
 # t, amount, direction, counterparty, category, owner, raw_json（最后一列）
 ('2026-01-05 10:00:00', 1000, 'income',  '甲公司', '收入所得', '本人', '{}'),
 ('2026-01-06 10:00:00',  300, 'expense', '丙商店', '日常购物', '本人', '{}'),
 # 退款行：direction=income + __refund_role，报表按负支出冲减（不虚增收入）
 ('2026-01-07 10:00:00',  100, 'income',  '丙商店', '日常购物', '本人', '{"__refund_role":"refund"}'),
 ('2026-02-05 10:00:00',  500, 'income',  '甲公司', '收入所得', '本人', '{}'),
 ('2026-02-06 10:00:00',  200, 'income',  '乙公司', '收入所得', '本人', '{}'),
 ('2026-02-07 10:00:00',  200, 'expense', '丙商店', '日常购物', '本人', '{}'),
 ('2026-02-08 10:00:00',   50, 'neutral', '自家账户', '转账', '本人', '{}'),
 ('2025-06-10 10:00:00',  999, 'expense', '去年商店', '日常购物', '本人', '{}'),
]
for i, (t, a, d, cp, cat, owner, raw) in enumerate(rows, 1):
 c.execute('INSERT INTO ledger_entries (occurred_at,amount,direction,source,counterparty,category,owner,fingerprint,raw_json) VALUES (?,?,?,?,?,?,?,?,?)',
   (t, a, d, '支付宝', cp, cat, owner, 'fp'+str(i), raw))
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
  const ext = path.extname(file)
  const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.wasm': 'application/wasm', '.json': 'application/json' }
  res.writeHead(200, { 'content-type': types[ext] || 'application/octet-stream' })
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

  await send('Page.navigate', { url: `http://127.0.0.1:${PORT}/${BLANK}` })
  assert.ok(await waitFor('document.readyState === "complete"'), '空白页未加载')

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

  await send('Page.navigate', { url: `http://127.0.0.1:${PORT}/report` })
  assert.ok(await waitFor('document.body?.innerText?.includes("报表") && document.querySelectorAll("canvas").length > 0'), '报表页未渲染')
  await new Promise(r => setTimeout(r, 1200)) // 等 ECharts 初始动画结束，避免截到展开中间态

  const snap = async () => await evaluate(`({
    canvas: document.querySelectorAll('canvas').length,
    text: document.body.innerText.replace(/\\s+/g,' ').slice(0, 1400),
  })`)
  const clickTab = async label => {
    const clicked = await evaluate(`(() => {
      const b = [...document.querySelectorAll('button')].find(x => x.textContent.trim() === '${label}');
      if (!b) return false; b.click(); return true;
    })()`)
    assert.ok(clicked, `未找到 tab: ${label}`)
    await new Promise(r => setTimeout(r, 500))
    return snap()
  }
  const selectScope = async value => {
    const changed = await evaluate(`(() => {
      const sel = [...document.querySelectorAll('select')].find(s => [...s.options].some(o => o.value === ${JSON.stringify(value)}));
      if (!sel) return false;
      sel.value = ${JSON.stringify(value)};
      sel.dispatchEvent(new Event('change', { bubbles: true }));
      return true;
    })()`)
    assert.ok(changed, `未找到统计范围选项: ${value}`)
    await new Promise(r => setTimeout(r, 600))
    return snap()
  }
  const metric = async label => await evaluate(`(() => {
    const card = [...document.querySelectorAll('.card')].find(c => c.querySelector('.text-muted')?.textContent.trim() === ${JSON.stringify(label)});
    return card?.querySelector('.text-2xl')?.textContent.trim() || '';
  })()`)

  const shot = async name => {
    const r = await send('Page.captureScreenshot', { format: 'png', captureBeyondViewport: false })
    fs.writeFileSync(path.join(TMP, name), Buffer.from(r.result.data, 'base64'))
  }

  const expense = await snap()
  assert.ok(expense.canvas >= 4, `支出视图图表数不足: ${expense.canvas}`)
  assert.ok(expense.text.includes('消费习惯分析'), '支出视图缺少消费习惯')
  assert.ok(expense.text.includes('支出趋势（按月）'), '默认应按月展示图表')
  assert.ok(!expense.text.includes('月度概览'), '不应再显示周期概览卡片')
  assert.ok(expense.text.includes('最近一年'), '默认范围应标注最近一年')
  assert.equal(await metric('总支出'), '¥400.00', '默认只统计最近一年，不含 2025 年流水')
  await shot('report-expense.png')

  const allYears = await selectScope('all')
  assert.ok(allYears.text.includes('支出趋势（按年）'), '全部年份应改为按年图表')
  assert.ok(!allYears.text.includes('年度概览'), '不应再显示周期概览卡片')
  assert.equal(await metric('总支出'), '¥1399.00', '全部年份应累计 2025 + 2026')
  await shot('report-all-years.png')

  await selectScope('2026')
  assert.ok((await snap()).text.includes('支出趋势（按月）'), '切回单一年份应恢复按月图表')

  const income = await clickTab('收入')
  assert.ok(income.canvas >= 4, `收入视图图表数不足: ${income.canvas}`)
  for (const kw of ['谁给钱最多', '谁给得最频繁', '到账节奏', '收入稳定性']) {
    assert.ok(income.text.includes(kw), `收入视图缺少: ${kw}`)
  }
  const daily = await clickTab('按日')
  assert.ok(daily.text.includes('每天收入多少'), '收入视图按日切换失败')
  assert.ok(!daily.text.includes('每日概览'), '不应再显示周期概览卡片')
  await shot('report-income.png')

  const balance = await clickTab('综合')
  assert.ok(balance.canvas >= 3, `综合视图图表数不足: ${balance.canvas}`)
  for (const kw of ['净结余', '结余率', '盈余', '资金往来净额']) {
    assert.ok(balance.text.includes(kw), `综合视图缺少: ${kw}`)
  }

  await shot('report-combined.png')

  // 英文模式：切换语言后关键维度应有英文标题
  await evaluate(`localStorage.setItem('yf-lang','en'); true`)
  await send('Page.navigate', { url: `http://127.0.0.1:${PORT}/report?lang=en` })
  assert.ok(await waitFor('document.body?.innerText?.includes("Spending habits")'), '英文模式未生效')
  const enBalance = await clickTab('Combined')
  assert.ok(enBalance.text.includes('Savings rate'), '英文模式综合视图缺少 Savings rate')

  console.log('Browser check passed:', JSON.stringify({ expense: expense.canvas, income: income.canvas, balance: balance.canvas }))
  console.log('Combined view text:', balance.text.slice(0, 500))
  console.log('Screenshots:', TMP)
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
}
