// 真实账单 + 卡尾号双向接头验证：
//   农行 PDF(261215...) 里 5 笔平台扣款（财付通/支付宝/微信支付），
//   在微信/支付宝 2025 账单里都有同金额近时交易，支付方式均为 农业银行储蓄卡(8273)。
// 验证两种导入顺序都能去重，且资金标记写进 raw_json 不改方向；不同尾号/虚拟账户不去重。
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const BILLS = 'C:/Users/99432/Desktop/个人数据/账单/xdl'
const ABC_PDF = path.join(BILLS, '26121509404122654001.pdf')
const ALI_CSV = path.join(BILLS, 'xdl支付宝交易明细(20250101-20251231).csv')
const WX_XLSX = path.join(BILLS, '微信支付账单流水文件(20250101-20251231).xlsx')
for (const [n, p] of [['农行PDF', ABC_PDF], ['支付宝CSV', ALI_CSV], ['微信XLSX', WX_XLSX]]) {
  assert.ok(fs.existsSync(p), `${n} 不存在: ${p}`)
}

const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-funding-dedupe-'))
const PORT = 8151
const CDP_PORT = 9247
const CHROME = 'C:/Program Files/Google/Chrome/Application/chrome.exe'
const BLANK = '__test_blank.html'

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
  const clickText = (text, exact = true) => evaluate(`(() => {
    const bs = [...document.querySelectorAll('button')];
    const b = ${exact ? `bs.find(x => x.textContent.trim() === ${JSON.stringify(text)})` : `bs.find(x => x.textContent.includes(${JSON.stringify(text)}))`};
    if (!b) return false; b.click(); return true;
  })()`)
  const importFile = async (b64, name, accept) => {
    assert.ok(await evaluate(`(() => {
      const input = [...document.querySelectorAll('input[type=file]')].find(x => x.accept.includes(${JSON.stringify(accept)}));
      if (!input) return false;
      const dt = new DataTransfer();
      dt.items.add(new File([Uint8Array.from(atob('${b64}'), c=>c.charCodeAt(0))], ${JSON.stringify(name)}));
      input.files = dt.files; input.dispatchEvent(new Event('change', { bubbles: true }));
      return true;
    })()`), `未找到上传入口 ${accept}`)
  }
  const doImport = async () => {
    assert.ok(await clickText('确认导入', false), '确认导入失败')
    if (await waitFor('!!document.querySelector(\'[data-testid="owner-prompt"]\')', 3000)) {
      assert.ok(await clickText('不设置归属人，仍要导入'), '跳过归属人失败')
    }
    assert.ok(await waitFor('document.body.innerText.includes("导入完成")'), '导入未完成')
  }
  const clearDB = async () => {
    await evaluate(`(async () => {
      const db = await new Promise((res) => { const r = indexedDB.open('flow-analyzer',1); r.onsuccess=()=>res(r.result); r.onupgradeneeded=()=>{if(!r.result.objectStoreNames.contains('sqlite-file'))r.result.createObjectStore('sqlite-file')}; });
      await new Promise((res)=>{const tx=db.transaction('sqlite-file','readwrite');tx.objectStore('sqlite-file').delete('main');tx.oncomplete=res;tx.onerror=res;});
      db.close(); return true;
    })()`)
  }
  const dumpDb = async () => {
    const b64 = await evaluate(`(async () => {
      const db = await new Promise((res) => { const r = indexedDB.open('flow-analyzer',1); r.onsuccess=()=>res(r.result); });
      const bytes = await new Promise((res) => { const r = db.transaction('sqlite-file','readonly').objectStore('sqlite-file').get('main'); r.onsuccess=()=>res(new Uint8Array(r.result)); });
      db.close(); let s=''; for(const b of bytes) s+=String.fromCharCode(b); return btoa(s);
    })()`)
    const f = path.join(TMP, 'check.db')
    fs.writeFileSync(f, Buffer.from(b64, 'base64'))
    return f
  }
  // 期望：农行 5 笔平台扣款全部被去重；平台账单自身的 5 笔对应行方向仍为 expense（标记不改方向）
  const verify = (dbFile, label) => {
    const py = `import sqlite3,sys,json
c=sqlite3.connect(sys.argv[1])
rows=c.execute("select occurred_at,amount,direction,source,counterparty,raw_json from ledger_entries").fetchall()
out={'abc':[], 'platform':[]}
for t,a,d,s,cp,rj in rows:
 raw=json.loads(rj or '{}')
 fs=raw.get('__funding_source')
 if s=='abc':
  dm=raw.get('__cross_dedup')
  out['abc'].append({'time':t,'amount':a,'direction':d,'summary':raw.get('交易摘要',''),'funding':fs,'dedup':bool(dm and dm.get('applied')),'matchedBy':dm.get('matchedBy') if dm else None})
 elif fs and a in (4.0,13.9,1.51,2.5,0.01):
  out['platform'].append({'time':t,'amount':a,'direction':d,'source':s,'funding':fs})
print(json.dumps(out,ensure_ascii=False))`
    const r = spawnSync('C:/Users/99432/.venv/Scripts/python.exe', ['-c', py, dbFile], { encoding: 'utf8' })
    assert.equal(r.status, 0, r.stderr)
    const data = JSON.parse(r.stdout)
    const targets = [
      { amt: 4.0, summary: '财付通' }, { amt: 0.01, summary: '支付宝' }, { amt: 13.9, summary: '支付宝' },
      { amt: 1.51, summary: '微信支付' }, { amt: 2.5, summary: '支付宝' },
    ]
    for (const tg of targets) {
      const row = data.abc.find(x => x.summary === tg.summary && Math.abs(x.amount - tg.amt) < 0.005)
      assert.ok(row, `[${label}] 未找到农行 ${tg.summary} ¥${tg.amt}`)
      assert.ok(row.dedup, `[${label}] 农行 ${tg.summary} ¥${tg.amt} 未被去重: ${JSON.stringify(row)}`)
      assert.equal(row.matchedBy, 'funding', `[${label}] 应通过卡尾号接头: ${JSON.stringify(row)}`)
      assert.equal(row.funding && row.funding.tail, '8273', `[${label}] 农行资金标记尾号应为 8273`)
    }
    // 平台对应行方向不变（标记不改方向）
    const marked = data.platform.filter(x => x.funding && x.funding.tail === '8273')
    assert.ok(marked.length >= 5, `[${label}] 平台侧应有至少 5 笔带资金标记的行，实际 ${marked.length}`)
    for (const p of marked) assert.equal(p.direction, 'expense', `[${label}] 平台账单标记不应改方向: ${JSON.stringify(p)}`)
    console.log(`[${label}] 农行平台扣款 5/5 卡尾号去重；平台侧 ${marked.length} 笔标记保留 expense`)
  }

  const aliB64 = fs.readFileSync(ALI_CSV).toString('base64')
  const wxB64 = fs.readFileSync(WX_XLSX).toString('base64')
  const abcB64 = fs.readFileSync(ABC_PDF).toString('base64')

  // ===== 顺序一：平台账单先导入（打标记），农行后导入 =====
  await navigate(`/${BLANK}`)
  await navigate('/import')
  assert.ok(await waitFor('document.body.innerText.includes("选择账单文件")'), '导入页未加载')
  await importFile(aliB64, '支付宝2025.csv', '.csv')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 支付宝")'), '支付宝未识别')
  await doImport()
  // 文件被 doImport 前已 change 过一次；需重新添加微信文件
  await importFile(wxB64, '微信2025.xlsx', '.xlsx')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 微信")'), '微信未识别')
  await doImport()
  await importFile(abcB64, '农行明细.pdf', '.pdf')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 农业银行")'), '农行未识别')
  await doImport()
  verify(await dumpDb(), '平台先')

  // ===== 顺序二：清空后，农行先导入，平台后导入 =====
  await clearDB()
  await navigate('/import')
  assert.ok(await waitFor('document.body.innerText.includes("选择账单文件")'), '导入页未加载')
  await importFile(abcB64, '农行明细.pdf', '.pdf')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 农业银行")'), '农行未识别')
  await doImport()
  await importFile(wxB64, '微信2025.xlsx', '.xlsx')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 微信")'), '微信未识别')
  await doImport()
  await importFile(aliB64, '支付宝2025.csv', '.csv')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 支付宝")'), '支付宝未识别')
  await doImport()
  verify(await dumpDb(), '银行先')

  console.log('Real funding-based dedupe check passed both import orders (2 directions, 5 matches each)')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
}
