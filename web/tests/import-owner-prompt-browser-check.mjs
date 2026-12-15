// 真实 Chrome 端到端：确认导入时未选归属人 → 二次确认（备选 / 自定义 / 跳过）
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-owner-prompt-'))
const PORT = 8144
const CDP_PORT = 9240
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
INSERT INTO categories (name, sort) VALUES ('日常购物', 1);
INSERT INTO subcategories (primary_name, name, sort) VALUES ('日常购物', '未分类', 1);
INSERT INTO ledger_entries (occurred_at,amount,direction,source,counterparty,category,owner,fingerprint,raw_json) VALUES
 ('2026-03-01 10:00:00',300,'expense','支付宝','已有商家','日常购物','妈妈','existing-fp','{}');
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
    const el = [...document.querySelectorAll('button')].find(x => x.textContent.includes(${JSON.stringify(text)}));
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
  const getDB = () => evaluate(`(async () => {
    const db = await new Promise((res, rej) => {
      const r = indexedDB.open('flow-analyzer', 1);
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    });
    const bytes = await new Promise((res, rej) => {
      const r = db.transaction('sqlite-file', 'readonly').objectStore('sqlite-file').get('main');
      r.onsuccess = () => res(new Uint8Array(r.result)); r.onerror = () => rej(r.error);
    });
    db.close();
    let s = ''; for (const b of bytes) s += String.fromCharCode(b); return btoa(s);
  })()`)
  const selectCsv = (counterparty, orderId) => evaluate(`(() => {
    const csv = '交易时间,交易对方,商品说明,金额,收/支,交易状态,交易分类,交易订单号\\n2026-12-01 10:00:00,${counterparty},测试商品,12.34,支出,交易成功,日常购物,${orderId}\\n2026-12-01 10:01:00,${counterparty},零元测试,0.00,支出,交易成功,日常购物,${orderId}-zero\\n';
    const input = [...document.querySelectorAll('input[type=file]')].find(x => x.accept.includes('.csv'));
    if (!input) return false;
    const dt = new DataTransfer();
    dt.items.add(new File([csv], '${counterparty}.csv', { type: 'text/csv' }));
    input.files = dt.files;
    input.dispatchEvent(new Event('change', { bubbles: true }));
    return true;
  })()`)
  const expectResultModal = async () => {
    assert.ok(await waitFor('!!document.querySelector(\'[data-testid="import-result"]\')'), '导入完成未弹窗')
    const text = await evaluate('document.querySelector(\'[data-testid="import-result"]\').innerText')
    for (const marker of ['账单已导入', '新增', '已移除 1 条 0 元记录', '查看报表', '继续导入']) {
      assert.ok(text.includes(marker), `结果弹窗缺少「${marker}」: ${text}`)
    }
  }
  const setInput = (selector, value) => evaluate(`(() => {
    const el = document.querySelector(${JSON.stringify(selector)});
    if (!el) return false;
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
    setter.call(el, ${JSON.stringify(value)});
    el.dispatchEvent(new Event('input', { bubbles: true }));
    return true;
  })()`)
  const readOwner = async counterparty => {
    const b64 = await getDB()
    const file = path.join(TMP, `query-${counterparty}.db`)
    fs.writeFileSync(file, Buffer.from(b64, 'base64'))
    const r = spawnSync('C:/Users/99432/.venv/Scripts/python.exe', [
      '-c', 'import sqlite3,sys; c=sqlite3.connect(sys.argv[1]); print(c.execute("select owner from ledger_entries where counterparty=?", (sys.argv[2],)).fetchone()[0])',
      file, counterparty,
    ], { encoding: 'utf8' })
    assert.equal(r.status, 0, `查询归属人失败: ${r.stderr}`)
    return r.stdout.trim()
  }

  await navigate(`/${BLANK}`)
  await putDB(seedDB)

  // 1. 备选归属人：弹二次确认 → 点已有归属人 → 导入落库
  await navigate('/import')
  assert.ok(await waitFor('document.body.innerText.includes("选择账单文件")'), '导入页未渲染')
  assert.ok(await selectCsv('备选商家', 'ORD-CANDIDATE-1'), '未找到账单文件选择框')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 支付宝") && !document.body.innerText.includes("解析中")'), '文件未解析完成')
  assert.ok(await clickText('确认导入'), '未找到确认导入按钮')
  assert.ok(await waitFor('!!document.querySelector(\'[data-testid="owner-prompt"]\')'), '未弹归属人二次确认')
  assert.ok((await evaluate('document.querySelector(\'[data-testid="owner-prompt"]\').innerText')).includes('未设置归属人'), '确认文案不对')
  assert.ok(await evaluate(`!!document.querySelector('[data-owner="妈妈"]')`), '缺少已有备选归属人')
  assert.ok(await evaluate(`(() => { const b = document.querySelector('[data-owner="妈妈"]'); b.click(); return true })()`), '备选归属人不可点')
  assert.equal(await evaluate(`document.querySelector('#owner-draft').value`), '妈妈', '点备选后输入框未同步')
  assert.ok(await clickText('选一个归属人并导入'), '未找到「选一个归属人并导入」按钮')
  assert.ok(await waitFor('document.body.innerText.includes("导入完成")'), '备选归属人导入未完成')
  await expectResultModal()
  assert.ok(await clickText('继续导入'), '结果弹窗未找到继续导入')
  assert.equal(await readOwner('备选商家'), '妈妈', '备选归属人未写入流水')

  // 2. 自定义归属人：重新进入页面（owner 状态清空）→ 输入新名字 → 导入落库
  await navigate('/import')
  assert.ok(await selectCsv('自定义商家', 'ORD-CUSTOM-1'), '第二个账单文件未选择')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 支付宝") && !document.body.innerText.includes("解析中")'), '第二个文件未解析完成')
  assert.ok(await clickText('确认导入'), '第二次未找到确认导入按钮')
  assert.ok(await waitFor('!!document.querySelector(\'[data-testid="owner-prompt"]\')'), '第二次未弹二次确认')
  assert.ok(await setInput('#owner-draft', '我自己'), '自定义归属人输入失败')
  assert.ok(await clickText('选一个归属人并导入'), '自定义确认按钮未找到')
  assert.ok(await waitFor('document.body.innerText.includes("导入完成")'), '自定义归属人导入未完成')
  await expectResultModal()
  assert.ok(await clickText('继续导入'), '结果弹窗未找到继续导入')
  assert.equal(await readOwner('自定义商家'), '我自己', '自定义归属人未写入流水')

  // 3. 明确跳过：选「不设置归属人，仍要导入」→ 空归属人落库
  await navigate('/import')
  assert.ok(await selectCsv('无主商家', 'ORD-SKIP-1'), '第三个账单文件未选择')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 支付宝") && !document.body.innerText.includes("解析中")'), '第三个文件未解析完成')
  assert.ok(await clickText('确认导入'), '第三次未找到确认导入按钮')
  assert.ok(await waitFor('!!document.querySelector(\'[data-testid="owner-prompt"]\')'), '第三次未弹二次确认')
  assert.ok(await clickText('不设置归属人，仍要导入'), '未找到跳过归属人按钮')
  assert.ok(await waitFor('document.body.innerText.includes("导入完成")'), '跳过归属人导入未完成')
  await expectResultModal()
  assert.ok(await clickText('继续导入'), '结果弹窗未找到继续导入')
  assert.equal(await readOwner('无主商家'), '', '跳过路径不应写入归属人')

  // 4. 已选归属人时不再打扰：直接在输入框填好 → 点确认直接导入
  await navigate('/import')
  assert.ok(await setInput('input[placeholder="或输入新归属人"]', '直接填写'), '顶部归属人输入框未找到')
  assert.ok(await selectCsv('直填商家', 'ORD-DIRECT-1'), '第四个账单文件未选择')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 支付宝") && !document.body.innerText.includes("解析中")'), '第四个文件未解析完成')
  assert.ok(await clickText('确认导入'), '第四次未找到确认导入按钮')
  await new Promise(r => setTimeout(r, 500))
  assert.ok(!(await evaluate(`!!document.querySelector('[data-testid="owner-prompt"]')`)), '已填归属人不应再弹确认')
  assert.ok(await waitFor('document.body.innerText.includes("导入完成")'), '已填归属人导入未完成')
  await expectResultModal()
  assert.ok(await clickText('查看报表'), '结果弹窗未找到查看报表')
  assert.equal(await evaluate('location.pathname'), '/report', '查看报表未跳转到报表页')
  assert.ok(await waitFor('document.body.innerText.includes("总支出")'), '报表页未加载')
  assert.equal(await readOwner('直填商家'), '直接填写', '顶部归属人未写入流水')

  console.log('Import owner prompt browser check passed: candidate / custom / skip / no-prompt-when-set / result modal')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
}
