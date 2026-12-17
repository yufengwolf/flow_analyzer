// 真实 Chrome 端到端：手动忽略 → 报表金额变化 → 处理记录留痕 → 定位流水 → 撤销 → 金额复原
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-audit-browser-'))
const DB_PATH = path.join(TMP, 'test.db')
const PORT = 8141
const CDP_PORT = 9237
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
 ('2026-03-01 10:00:00', 300, 'expense', '甲商店', '日常购物'),
 ('2026-03-02 10:00:00', 200, 'expense', '乙商店', '日常购物'),
 ('2026-03-03 10:00:00', 100, 'expense', '丙商店', '日常购物'),
 ('2026-03-04 10:00:00', 1000, 'income', '甲公司', '收入所得'),
]
for i, (t, a, d, cp, cat) in enumerate(rows, 1):
 c.execute('INSERT INTO ledger_entries (occurred_at,amount,direction,source,counterparty,category,owner,fingerprint,raw_json) VALUES (?,?,?,?,?,?,?,?,?)',
   (t, a, d, '支付宝', cp, cat, '本人', 'fp'+str(i), '{}'))
c.commit(); c.close()
`
const made = spawnSync('C:/Users/99432/.venv/Scripts/python.exe', ['-c', py, DB_PATH], { encoding: 'utf8' })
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
  const click = async (selector, text) => evaluate(`(() => {
    const els = [...document.querySelectorAll(${JSON.stringify(selector)})];
    const el = ${text ? `els.find(x => x.textContent.trim() === ${JSON.stringify(text)})` : 'els[0]'};
    if (!el) return false; el.click(); return true;
  })()`)
  const expandGroup = name => evaluate(`(() => {
    const tr = [...document.querySelectorAll('tr[data-group]')].find(x => x.getAttribute('data-group') === ${JSON.stringify(name)});
    if (!tr) return false; tr.click(); return true;
  })()`)

  await navigate(`/${BLANK}`)
  const b64 = fs.readFileSync(DB_PATH).toString('base64')
  await evaluate(`(async () => {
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
    return true;
  })()`)

  await navigate('/report')
  assert.ok(await waitFor('document.body.innerText.includes("总支出")'), '报表未加载')
  const beforeText = await evaluate('document.body.innerText')
  assert.ok(beforeText.includes('¥600.00'), `初始总支出应为 600: ${beforeText.slice(0, 300)}`)

  await navigate('/ledger')
  assert.ok(await waitFor('document.body.innerText.includes("乙商店")'), '流水页未加载')
  const expanded = await evaluate(`(() => {
    const tr = [...document.querySelectorAll('tr')].find(x => x.textContent.includes('乙商店') && !x.querySelector('[data-entry-id]'));
    if (!tr) return false; tr.click(); return true;
  })()`)
  assert.ok(expanded, '未找到乙商店分组行')
  assert.ok(await waitFor('!!document.querySelector("[data-entry-id=\\"2\\"]")'), '分组未展开')
  assert.ok(await evaluate(`(() => {
    const tr = document.querySelector('[data-entry-id="2"]');
    const b = [...tr.querySelectorAll('button')].find(x => x.textContent.trim() === '忽略');
    if (!b) return false; b.click(); return true;
  })()`), '未找到忽略按钮')
  assert.ok(await waitFor(`document.querySelector('[data-entry-id="2"]')?.textContent.includes('手动·不计收支')`), '手动标记未显示')

  await navigate('/report')
  assert.ok(await waitFor('document.body.innerText.includes("总支出")'), '报表未刷新')
  const afterIgnore = await evaluate('document.body.innerText')
  assert.ok(afterIgnore.includes('¥400.00'), `手动忽略后总支出应为 400: ${afterIgnore.slice(0, 300)}`)

  await navigate('/audit')
  assert.ok(await waitFor('document.body.innerText.includes("处理记录")'), '处理记录页未加载')
  assert.ok(await expandGroup('乙商店'), '未找到乙商店处理记录分组')
  assert.ok(await waitFor('!!document.querySelector("[data-log-id]")'), '处理记录分组未展开')
  const auditText = await evaluate('document.body.innerText')
  for (const kw of ['手动标记忽略', '乙商店', '在流水页手动标记']) {
    assert.ok(auditText.includes(kw), `处理记录缺少: ${kw}`)
  }
  assert.ok(/支出\s*→\s*不计收支/.test(auditText), '处理记录缺少方向变化 支出→不计收支')
  assert.ok(await click('button', '查看流水'), '未找到查看流水按钮')
  assert.ok(await waitFor('location.search.includes("entry=2") && !!document.querySelector("[data-entry-id=\\"2\\"]")'), '未能从处理记录定位到流水')

  await navigate('/audit')
  assert.ok(await expandGroup('乙商店'), '撤销前未找到乙商店分组')
  assert.ok(await waitFor('!!document.querySelector("[data-log-id]")'), '撤销前分组未展开')
  assert.ok(await click('button', '撤销'), '未找到撤销按钮')
  await new Promise(r => setTimeout(r, 300))
  await navigate('/report')
  const afterRestore = await evaluate('document.body.innerText')
  assert.ok(afterRestore.includes('¥600.00'), `撤销后总支出应恢复 600: ${afterRestore.slice(0, 300)}`)

  await navigate('/audit')
  assert.ok(await expandGroup('乙商店'), '复查未找到乙商店分组')
  assert.ok(await waitFor('!!document.querySelector("[data-log-id]")'), '复查分组未展开')
  const restoredAudit = await evaluate('document.body.innerText')
  assert.ok(restoredAudit.includes('撤销手动标记'), '撤销操作未留痕')

  await evaluate(`localStorage.setItem('yf-lang','en'); true`)
  await navigate('/audit?lang=en')
  assert.ok(await waitFor('document.body.innerText.includes("Change log")'), '英文模式未生效')
  assert.ok(await expandGroup('乙商店'), '英文模式未找到乙商店分组')
  assert.ok(await waitFor('!!document.querySelector("[data-log-id]")'), '英文模式分组未展开')
  const enAudit = await evaluate('document.body.innerText')
  assert.ok(enAudit.includes('Manual marks') && enAudit.includes('Undo manual mark'), '英文处理记录文案不完整')

  const shot = await send('Page.captureScreenshot', { format: 'png', captureBeyondViewport: false })
  fs.writeFileSync(path.join(TMP, 'audit-en.png'), Buffer.from(shot.result.data, 'base64'))

  // 导入时命中白名单的行也要留痕
  await evaluate(`localStorage.setItem('yf-lang','zh'); true`)
  await navigate('/rules')
  const addedFamily = await evaluate(`(() => {
    const input = [...document.querySelectorAll('input')].find(x => x.placeholder.includes('添加新名称'));
    if (!input) return false;
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
    setter.call(input, '妈妈'); input.dispatchEvent(new Event('input', { bubbles: true }));
    const btn = input.parentElement.querySelector('button');
    if (!btn) return false; btn.click(); return true;
  })()`)
  assert.ok(addedFamily, '未找到白名单输入框')
  assert.ok(await waitFor('document.body.innerText.includes("妈妈")'), '白名单成员未添加')

  const csvPath = path.join(TMP, 'alipay.csv')
  fs.writeFileSync(csvPath, '\ufeff交易时间,交易对方,商品说明,金额,交易分类,收/付款方式,交易状态,交易订单号,收/支\n2026-04-01 10:00:00,妈妈,家庭转账,66.00,转账,余额,交易成功,FAM001,支出\n2026-04-02 10:00:00,商店,购物,33.00,数码,余额,交易成功,SHOP001,支出\n', 'utf8')
  await navigate('/import')
  assert.ok(await waitFor('[...document.querySelectorAll("input[type=file]")].length > 0'), '文件输入框未渲染')
  const csvContent = fs.readFileSync(csvPath, 'utf8')
  const selected = await evaluate(`(() => {
    const input = [...document.querySelectorAll('input[type=file]')].find(x => !x.hasAttribute('webkitdirectory'));
    if (!input) return false;
    const dt = new DataTransfer();
    dt.items.add(new File([${JSON.stringify(csvContent)}], 'alipay.csv', { type: 'text/csv' }));
    input.files = dt.files;
    input.dispatchEvent(new Event('change', { bubbles: true }));
    return true;
  })()`)
  assert.ok(selected, '未找到文件输入框')
  assert.ok(await waitFor('[...document.querySelectorAll("button")].some(b => b.textContent.includes("确认导入"))'), '账单预览未出现')
  assert.ok(await waitFor(`/确认导入 \\([1-9]/.test([...document.querySelectorAll('button')].find(b => b.textContent.includes('确认导入'))?.textContent || '')`), '没有可导入的账单')
  assert.ok(await evaluate(`(() => {
    const b = [...document.querySelectorAll('button')].find(x => x.textContent.includes('确认导入'));
    if (!b) return false; b.click(); return true;
  })()`), '确认导入按钮点击失败')
  if (await waitFor('!!document.querySelector(\'[data-testid="owner-prompt"]\')', 3000)) {
    assert.ok(await evaluate(`(() => {
      const b = [...document.querySelectorAll('button')].find(x => x.textContent.includes('不设置归属人，仍要导入'));
      if (!b) return false; b.click(); return true;
    })()`), '归属人二次确认未找到跳过按钮')
  }
  assert.ok(await waitFor('document.body.innerText.includes("导入完成")'), '导入未完成')
  await navigate('/audit')
  assert.ok(await waitFor('!!document.querySelector(\'tr[data-group="妈妈"]\')'), '导入时的白名单忽略未生成分组')
  assert.ok(await expandGroup('妈妈'), '未找到妈妈处理记录分组')
  assert.ok(await waitFor('!!document.querySelector("[data-log-id]")'), '白名单分组未展开')
  const importGroup = await evaluate(`document.querySelector('tr[data-group="妈妈"]')?.textContent || ""`)
  const importAudit = await evaluate('document.querySelector("[data-log-id]")?.textContent || ""')
  assert.ok(importGroup.includes('妈妈'), '台账分组缺少被忽略的白名单账户')
  assert.ok(importAudit.includes('白名单命中忽略'), '台账缺少白名单忽略动作')
  assert.ok(importAudit.includes('导入') || importAudit.includes('白名单命中'), `台账缺少导入来源原因: ${importAudit}`)

  console.log('Audit browser check passed: manual ignore → ¥600 to ¥400 → log → locate → undo → ¥600; import whitelist-ignore logged')
  console.log('Screenshot:', path.join(TMP, 'audit-en.png'))
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
}
