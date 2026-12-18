// 真实 Chrome 端到端：设置页「账单数据导入导出 + 单一清空按钮」
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-settings-browser-'))
const PORT = 8143
const CDP_PORT = 9239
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
INSERT INTO categories (name, sort) VALUES ('日常购物', 1), ('收入所得', 2);
INSERT INTO subcategories (primary_name, name, sort) VALUES ('日常购物', '未分类', 1), ('收入所得', '未分类', 1);
INSERT INTO category_keywords (category, word) VALUES ('日常购物', '超市');
INSERT INTO family_accounts (name) VALUES ('自定义家人');
`
const rowsSql = `INSERT INTO import_batches (id, filename, source, owner, created_at, row_count, inserted, skipped) VALUES (1, '测试账单.csv', '支付宝', '本人', '2026-03-01 09:00:00', 2, 2, 0);
INSERT INTO ledger_entries (occurred_at,amount,direction,source,counterparty,category,owner,fingerprint,import_batch_id,raw_json) VALUES
 ('2026-03-01 10:00:00',300,'expense','支付宝','甲商店','日常购物','本人','fp1',1,'{}'),
 ('2026-03-02 10:00:00',200,'expense','支付宝','乙商店','日常购物','本人','fp2',1,'{}');
`
function makeDB(file, withRows, extraSql = '') {
  const py = `import sqlite3, sys\nc = sqlite3.connect(sys.argv[1])\nc.executescript(${JSON.stringify(schema + (withRows ? rowsSql : '') + extraSql)})\nc.commit(); c.close()`
  const r = spawnSync('C:/Users/99432/.venv/Scripts/python.exe', ['-c', py, file], { encoding: 'utf8' })
  assert.equal(r.status, 0, `生成测试库失败: ${r.stderr}`)
  return fs.readFileSync(file).toString('base64')
}
const fullDB = makeDB(path.join(TMP, 'full.db'), true)
const emptyDB = makeDB(path.join(TMP, 'empty.db'), false)
const multiRowsSql = `INSERT INTO import_batches (id, filename, source, owner, created_at, row_count, inserted, skipped) VALUES
 (1,'账单A.csv','支付宝','本人','2026-03-01 09:00:00',2,2,0),
 (2,'账单B.csv','微信','本人','2026-03-02 09:00:00',2,2,0),
 (3,'账单C.csv','cmb','本人','2026-03-03 09:00:00',1,1,0);
INSERT INTO ledger_entries (occurred_at,amount,direction,source,counterparty,category,owner,fingerprint,import_batch_id,raw_json) VALUES
 ('2026-03-01 10:00:00',100,'expense','支付宝','甲商店','日常购物','本人','fp1',1,'{}'),
 ('2026-03-02 10:00:00',200,'expense','支付宝','乙商店','日常购物','本人','fp2',1,'{}'),
 ('2026-03-03 10:00:00',300,'expense','微信','丙商店','日常购物','本人','fp3',2,'{}'),
 ('2026-03-04 10:00:00',400,'expense','微信','丁商店','日常购物','本人','fp4',2,'{}'),
 ('2026-03-05 10:00:00',500,'expense','cmb','戊商店','日常购物','本人','fp5',3,'{}');
`
const multiBatchDb = makeDB(path.join(TMP, 'multi.db'), false, multiRowsSql)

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
  let dialogCount = 0
  ws.onmessage = ev => {
    const msg = JSON.parse(ev.data)
    if (msg.method === 'Page.javascriptDialogOpening' && ['confirm', 'alert'].includes(msg.params?.type)) {
      dialogCount++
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

  await navigate(`/${BLANK}`)
  await putDB(fullDB)

  await navigate('/rules')
  assert.ok(await waitFor('document.body.innerText.includes("导入 / 导出账单数据")'), '规则页未加载')

  // 1. UI：旧按钮/旧标题/技术统计全部消失
  const buttons = await evaluate(`[...document.querySelectorAll('button')].map(b => b.textContent.trim()).filter(Boolean)`)
  for (const gone of ['下载 SQLite 数据库', '下载快照 JSON（推荐）', '导入数据库 / 快照', '清空所有流水和批次', '删除浏览器内全部数据（含 IndexedDB）']) {
    assert.ok(!buttons.some(b => b.includes(gone)), `仍存在旧按钮: ${gone}`)
  }
  assert.ok(buttons.some(b => b.includes('导出账单数据')), '缺少导出账单数据按钮')
  const bodyText = await evaluate('document.body.innerText')
  assert.ok(bodyText.includes('导入账单数据'), '缺少导入账单数据按钮')
  const accept = await evaluate(`[...document.querySelectorAll('input[type=file]')].find(x => x.accept.includes('.zip'))?.accept || ''`)
  assert.ok(accept.includes('.zip') && accept.includes('.json'), `导入应接受 ZIP 与旧 JSON，实际: ${accept}`)
  assert.equal(buttons.filter(b => b.includes('清空所有数据')).length, 1, '清空所有数据按钮应只有一个')
  assert.ok(buttons.some(b => b.includes('删除指定账单')), '缺少删除指定账单按钮')
  const navText = await evaluate(`document.querySelector('nav')?.textContent || ''`)
  assert.ok(!navText.includes('批次') && !navText.includes('设置'), '批次/设置导航项未移除')
  for (const gone of ['规则配置导入 / 导出', '导出全量配置', '导入配置']) {
    assert.ok(!bodyText.includes(gone), `仍存在冗余规则配置入口: ${gone}`)
  }
  assert.ok(buttons.some(b => b.includes('重新应用规则')), '规则页重分类入口丢失')
  assert.ok(!bodyText.includes('数据库快照（跨设备迁移）'), '仍显示数据库快照旧标题')
  assert.ok(!bodyText.includes('数据库大小'), '仍显示数据库大小技术统计')
  for (const gone of ['种子数据', '种子最后播种', '从 seeds 重建分类', '重新播种']) {
    assert.ok(!bodyText.includes(gone), `仍显示种子区块内容: ${gone}`)
  }
  assert.ok(bodyText.includes('导出为 ZIP 压缩包'), '迁移说明未强调 ZIP 压缩包')
  assert.ok(bodyText.includes('白名单'), '迁移说明未提到白名单')

  // 2. 导出：单个 JSON，文件名用户友好，内容含流水/分类/白名单
  await evaluate(`(() => {
    window.__download = null;
    const origClick = HTMLAnchorElement.prototype.click;
    HTMLAnchorElement.prototype.click = function () {
      if (this.download) window.__download = { name: this.download, href: this.href };
      return origClick.call(this);
    };
    return true;
  })()`)
  assert.ok(await clickText('导出账单数据'), '未找到导出按钮')
  assert.ok(await waitFor('!!window.__download'), '导出未触发下载')
  const dlName = await evaluate('window.__download?.name')
  assert.ok(/^账单数据-\d{4}-\d{2}-\d{2}\.zip$/.test(dlName), `导出文件名不友好: ${dlName}`)
  const zipB64 = await evaluate(`(async () => {
    const r = await fetch(window.__download.href);
    const buf = new Uint8Array(await r.arrayBuffer());
    let s = ''; for (const b of buf) s += String.fromCharCode(b); return btoa(s);
  })()`)
  const zipPath = path.join(TMP, 'export.zip')
  fs.writeFileSync(zipPath, Buffer.from(zipB64, 'base64'))
  const zipPy = `import zipfile,json,sys,os
z=zipfile.ZipFile(sys.argv[1])
m=json.loads(z.read('manifest.json'))
info=z.getinfo('database.sqlite')
print(json.dumps({'app':m['app'],'kind':m['kind'],'entries':m['summary'].get('entries'),'family':m['summary'].get('family_accounts'),'categories':m['summary'].get('categories'),'has_db':'database.sqlite' in z.namelist(),'raw':info.file_size,'packed':info.compress_size,'zip_bytes':os.path.getsize(sys.argv[1])}))`
  const zr = spawnSync('C:/Users/99432/.venv/Scripts/python.exe', ['-c', zipPy, zipPath], { encoding: 'utf8' })
  assert.equal(zr.status, 0, `读取 ZIP 失败: ${zr.stderr}`)
  const zipInfo = JSON.parse(zr.stdout)
  assert.equal(zipInfo.app, 'flow-analyzer')
  assert.equal(zipInfo.kind, 'database-snapshot')
  assert.equal(zipInfo.entries, 2)
  assert.ok(zipInfo.family >= 1, '快照未包含白名单')
  assert.equal(zipInfo.categories, 2, '快照未包含分类')
  assert.ok(zipInfo.has_db, 'ZIP 缺少原始 SQLite 数据')
  assert.ok(zipInfo.packed < zipInfo.raw, `ZIP 未压缩数据库: ${zipInfo.packed} / ${zipInfo.raw}`)
  console.log(`ZIP size: ${zipInfo.zip_bytes} bytes (database ${zipInfo.raw} -> ${zipInfo.packed})`)

  // 2.5 批次页已并入设置页：展开 → 删除指定账单 → 该批流水与批次一起清除，台账留痕
  assert.ok(await clickText('删除指定账单'), '未找到删除指定账单按钮')
  assert.ok(await waitFor('document.body.innerText.includes("测试账单.csv")'), '账单列表未展开')
  const shot = await send('Page.captureScreenshot', { format: 'png', captureBeyondViewport: false })
  fs.writeFileSync(path.join(TMP, 'settings-batch-delete.png'), Buffer.from(shot.result.data, 'base64'))
  const beforeBatchDelete = dialogCount
  const batchDeleteClicked = await evaluate(`(() => {
    const btn = [...document.querySelectorAll('button')].find(b =>
      b.textContent.includes('删除批次') && b.parentElement?.textContent.includes('测试账单.csv'));
    if (!btn) return false; btn.click(); return true;
  })()`)
  assert.ok(batchDeleteClicked, '未找到指定账单的删除按钮')
  for (let i = 0; i < 50 && dialogCount <= beforeBatchDelete; i++) await new Promise(r => setTimeout(r, 100))
  assert.ok(dialogCount > beforeBatchDelete, '删除指定账单未弹确认')
  assert.ok(await waitFor(`(() => {
    const g = [...document.querySelectorAll('.card')].find(c => c.textContent.includes('导入 / 导出账单数据'));
    return g && /流水\\s*0/.test(g.textContent);
  })()`), '删除指定账单后流水未归零')
  await navigate('/audit')
  assert.ok(await evaluate(`(() => { const row = document.querySelector('tr[data-group]'); if (!row) return false; row.click(); return true })()`), '处理记录无分组')
  assert.ok(await waitFor('document.body.innerText.includes("删除批次")'), '删除批次未在处理记录留痕')
  await navigate('/rules')
  const batchCountAfter = await evaluate(`(() => {
    const g = [...document.querySelectorAll('.card')].find(c => c.textContent.includes('导入 / 导出账单数据'));
    return Number((g?.textContent.match(/批次\\s*(\\d+)/) || [])[1] ?? -1);
  })()`)
  assert.equal(batchCountAfter, 0, '批次记录未清除')
  assert.ok(await clickText('删除指定账单'), '重新进入规则页后无法展开批次列表')
  assert.ok(await waitFor('document.body.innerText.includes("还没有导入过任何文件")'), '空批次提示未显示')

  // 3. 换成空库 → 导入快照 → 一个文件整体恢复
  await navigate(`/${BLANK}`)
  await putDB(emptyDB)
  await navigate('/rules')
  assert.ok(await waitFor('document.body.innerText.includes("导入 / 导出账单数据")'), '规则页重载失败')

  const beforeDialogs = dialogCount
  const selected = await evaluate(`(() => {
    const input = [...document.querySelectorAll('input[type=file]')].find(x => x.accept.includes('.zip'));
    if (!input) return false;
    const bytes = Uint8Array.from(atob('${zipB64}'), c => c.charCodeAt(0));
    const dt = new DataTransfer();
    dt.items.add(new File([bytes], '账单数据.zip', { type: 'application/zip' }));
    input.files = dt.files;
    input.dispatchEvent(new Event('change', { bubbles: true }));
    return true;
  })()`)
  assert.ok(selected, '未找到导入文件框')
  for (let i = 0; i < 50 && dialogCount <= beforeDialogs; i++) await new Promise(r => setTimeout(r, 100))
  assert.ok(dialogCount > beforeDialogs, '导入未弹确认')
  // 页面 reload 后等待流水数恢复
  await navigate('/rules')
  assert.ok(await waitFor(`(() => {
    const g = [...document.querySelectorAll('.card')].find(c => c.textContent.includes('导入 / 导出账单数据'));
    return g && /流水\\s*2/.test(g.textContent);
  })()`), '导入后规则页未恢复 2 笔流水')
  await navigate('/report')
  assert.ok(await waitFor('document.body.innerText.includes("总支出")'), '报表未加载')
  const reportText = await evaluate('document.body.innerText')
  assert.ok(reportText.includes('¥500.00'), `导入后流水未整体恢复: ${reportText.slice(0, 300)}`)

  // 4. 单一清空按钮：两次确认 → IndexedDB 删除 → 重建空库
  await navigate('/rules')
  assert.ok(await waitFor(`[...document.querySelectorAll('button')].some(b => b.textContent.includes('清空所有数据'))`), '清空按钮未渲染')
  const beforeClear = dialogCount
  assert.ok(await clickText('清空所有数据'), '未找到清空按钮')
  assert.ok(await waitFor(`typeof window !== 'undefined'`), '清空后页面未响应')
  assert.ok(dialogCount >= beforeClear + 2, `清空应有两次确认，实际 ${dialogCount - beforeClear}`)
  await navigate('/rules')
  assert.ok(await waitFor('document.body.innerText.includes("导入 / 导出账单数据")'), '清空后规则页未恢复')
  assert.ok(await waitFor(`(() => {
    const g = [...document.querySelectorAll('.card')].find(c => c.textContent.includes('导入 / 导出账单数据'));
    return g && /流水\\s*0/.test(g.textContent);
  })()`), '清空后流水数不为 0')

  // 5. 规则页：多勾选批次一键删除；批次平台显示中文
  await navigate(`/${BLANK}`)
  await putDB(multiBatchDb)
  await navigate('/rules')
  assert.ok(await waitFor('document.body.innerText.includes("导入 / 导出账单数据")'), '规则页重载失败')
  assert.ok(await clickText('删除指定账单'), '未找到删除指定账单按钮')
  assert.ok(await waitFor('document.body.innerText.includes("账单A.csv")'), '批次列表未展开')
  const batchText = await evaluate('document.body.innerText')
  assert.ok(batchText.includes('招商银行') && !batchText.includes('cmb'), '规则页批次平台未显示中文')
  const twoSelected = await evaluate(`(() => {
    const boxes = [...document.querySelectorAll('input[type=checkbox]')].filter(x => /账单[AB]\\.csv/.test(x.title || ''));
    if (boxes.length !== 2) return false;
    boxes[0].click(); boxes[1].click();
    return true;
  })()`)
  assert.ok(twoSelected, '未找到批次复选框')
  assert.ok(await waitFor('document.body.innerText.includes("已选 2 份账单，共 4 条流水")'), '多选计数不对')
  const beforeMultiDelete = dialogCount
  assert.ok(await clickText('删除选中'), '未找到删除选中按钮')
  for (let i = 0; i < 50 && dialogCount <= beforeMultiDelete; i++) await new Promise(r => setTimeout(r, 100))
  assert.ok(dialogCount > beforeMultiDelete, '批量删除未弹确认')
  assert.ok(await waitFor('document.body.innerText.includes("✅ 已删除 2 份账单及其 4 条流水")'), '批量删除结果未显示')
  const afterText = await evaluate('document.body.innerText')
  assert.ok(afterText.includes('账单C.csv') && !afterText.includes('账单A.csv'), '批量删除后剩余批次不对')
  const afterStats = await evaluate(`(() => {
    const g = [...document.querySelectorAll('.card')].find(c => c.textContent.includes('导入 / 导出账单数据'));
    return g?.textContent || '';
  })()`)
  assert.ok(/流水\s*1/.test(afterStats), `批量删除后流水应为 1: ${afterStats.slice(0, 300)}`)
  assert.ok(/批次\s*1/.test(afterStats), `批量删除后批次应为 1: ${afterStats.slice(0, 300)}`)

  console.log('Rules/Settings merged browser check passed: no separate settings page, no redundant config export, single batch delete, multi-batch delete, one-file restore, single clear button')
  console.log('Screenshot:', path.join(TMP, 'settings-batch-delete.png'))
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
}
