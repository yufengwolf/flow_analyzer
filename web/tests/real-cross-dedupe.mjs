// 真实账单交叉验证：把用户真实的支付宝 CSV + 农行 PDF 导入同一个库，
// 检查农行「支付宝/微信支付/抖音支付」摘要的扣款是否被正确去重。
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const BILLS = 'C:/Users/99432/Desktop/个人数据/账单/xdl'
const ABC_PDF = path.join(BILLS, '26121423155222202546.pdf')
const ALIPAY_CSV = path.join(BILLS, '支付宝交易明细(20260101-20261215).csv')
assert.ok(fs.existsSync(ABC_PDF), `农行 PDF 不存在: ${ABC_PDF}`)
assert.ok(fs.existsSync(ALIPAY_CSV), `支付宝 CSV 不存在: ${ALIPAY_CSV}`)

const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-real-dedupe-'))
const PORT = 8147
const CDP_PORT = 9243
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
  const waitFor = async (expr, timeout = 15000) => {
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
      const bytes = Uint8Array.from(atob('${b64}'), c => c.charCodeAt(0));
      const dt = new DataTransfer();
      dt.items.add(new File([bytes], ${JSON.stringify(name)}, { type: '' }));
      input.files = dt.files;
      input.dispatchEvent(new Event('change', { bubbles: true }));
      return true;
    })()`), `未找到上传入口 ${accept}`)
  }

  await navigate(`/${BLANK}`)
  await navigate('/import')
  assert.ok(await waitFor('document.body.innerText.includes("选择账单文件")'), '导入页未加载')

  // 1) 先导入支付宝账单
  const csvB64 = fs.readFileSync(ALIPAY_CSV).toString('base64')
  await importFile(csvB64, '支付宝交易明细.csv', '.csv')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 支付宝")'), '支付宝 CSV 未识别')
  assert.ok(await clickText('确认导入', false), '支付宝确认导入失败')
  if (await waitFor('!!document.querySelector(\'[data-testid="owner-prompt"]\')', 3000)) {
    assert.ok(await clickText('不设置归属人，仍要导入'), '跳过归属人失败')
  }
  assert.ok(await waitFor('document.body.innerText.includes("导入完成")'), '支付宝导入未完成')

  // 2) 再导入农行 PDF
  const pdfB64 = fs.readFileSync(ABC_PDF).toString('base64')
  await importFile(pdfB64, '农行明细.pdf', '.pdf')
  assert.ok(await waitFor('document.body.innerText.includes("✓ 农业银行")'), '农行 PDF 未识别')
  assert.ok(await clickText('确认导入', false), '农行确认导入失败')
  if (await waitFor('!!document.querySelector(\'[data-testid="owner-prompt"]\')', 3000)) {
    assert.ok(await clickText('不设置归属人，仍要导入'), '跳过归属人失败')
  }
  assert.ok(await waitFor('document.body.innerText.includes("导入完成")'), '农行导入未完成')

  // 3) 导出库，检查农行平台摘要行的去重标记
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
  const py = `import sqlite3,sys,json
c=sqlite3.connect(sys.argv[1])
rows=c.execute("select occurred_at,amount,direction,source,counterparty,raw_json from ledger_entries where source='abc' order by occurred_at desc").fetchall()
out=[]
for t,a,d,s,cp,rj in rows:
    raw=json.loads(rj or '{}')
    summary=raw.get('交易摘要','')
    if summary in ('支付宝','微信支付','抖音支付'):
        dm=raw.get('__cross_dedup')
        out.append({'time':t,'amount':a,'direction':d,'summary':summary,'dedup':bool(dm and dm.get('applied')), 'platform':dm.get('platform') if dm else None})
print(json.dumps(out,ensure_ascii=False))`
  const r = spawnSync('C:/Users/99432/.venv/Scripts/python.exe', ['-c', py, checkDb], { encoding: 'utf8' })
  assert.equal(r.status, 0, r.stderr)
  const dedupRows = JSON.parse(r.stdout)
  console.log('农行平台摘要行去重结果:')
  for (const x of dedupRows) console.log(`  ${x.time} ¥${x.amount} ${x.summary} → ${x.dedup ? `已去重(${x.platform})` : '保留(无对应平台账单)'}`)

  assert.ok(dedupRows.length >= 2, '未找到农行平台摘要行')
  const alipayHits = dedupRows.filter(x => x.summary === '支付宝' && x.dedup)
  assert.ok(alipayHits.length >= 3, `支付宝摘要应至少去重 3 笔，实际 ${alipayHits.length}`)
  const wechat = dedupRows.find(x => x.summary === '微信支付')
  if (wechat) assert.equal(wechat.dedup, false, '微信扣款在本账单目录无 9 月微信账单，应保留不去重')
  const douyin = dedupRows.find(x => x.summary === '抖音支付')
  if (douyin) assert.equal(douyin.dedup, false, '抖音支付无对应账单，应保留不去重')

  console.log('Real cross-platform dedupe check passed with actual bank + alipay statements')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
}
