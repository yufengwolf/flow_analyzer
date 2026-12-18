// 真实账单验证：招行 PDF 只有日期（00:00:00），与支付宝/微信账单按「同日 + 同尾号 2967」去重。
// 覆盖 5 笔金额完全相等 + 4 笔满减差额（¥44→¥49 等），并确认非同日/异尾号不被误配。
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
  ['xdl支付宝交易明细(20230101-20231231).csv', '.csv'],
  ['xdl支付宝交易明细(20240101-20241231).csv', '.csv'],
  ['微信支付账单流水文件(20260101-20260831).xlsx', '.xlsx'],
  ['招商银行交易流水(申请时间2026年12月15日19时30分19秒).pdf', '.pdf'],
]
for (const [name] of FILES) assert.ok(fs.existsSync(path.join(BILLS, name)), `真实账单不存在: ${name}`)

const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-real-cmb-dedupe-'))
const PORT = 8153
const CDP_PORT = 9253
const CHROME = 'C:/Program Files/Google/Chrome/Application/chrome.exe'
const PY = 'C:/Users/99432/.venv/Scripts/python.exe'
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
await new Promise(r => server.listen(PORT, '127.0.0.1', r))
// 本地私有 *.user.json 会进 dist/seeds，使断言依赖个人白名单；测试期间隔离。
const SEEDS_DIR = path.join(DIST, 'seeds')
const moved = []
for (const name of fs.readdirSync(SEEDS_DIR)) {
  if (!name.endsWith('.user.json')) continue
  const from = path.join(SEEDS_DIR, name)
  fs.copyFileSync(from, path.join(TMP, name))
  fs.renameSync(from, `${from}.test-off`)
  moved.push(from)
}
const restoreSeeds = () => {
  for (const from of moved) {
    fs.copyFileSync(path.join(TMP, path.basename(from)), from)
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
    if (m.method === 'Page.javascriptDialogOpening' && m.params?.type === 'confirm') {
      ws.send(JSON.stringify({ id: ++seq, method: 'Page.handleJavaScriptDialog', params: { accept: true } }))
      return
    }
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
  const importFile = async (name, accept) => {
    const expected = { '.csv': '支付宝', '.xlsx': '微信', '.pdf': '招商银行' }[accept]
    const b64 = fs.readFileSync(path.join(BILLS, name)).toString('base64')
    assert.ok(await evaluate(`(() => {
      const input = [...document.querySelectorAll('input[type=file]')].find(x => x.accept.includes(${JSON.stringify(accept)}))
      if (!input) return false
      const bytes = Uint8Array.from(atob('${b64}'), c => c.charCodeAt(0))
      const dt = new DataTransfer()
      dt.items.add(new File([bytes], ${JSON.stringify(name)}, { type: '' }))
      input.files = dt.files
      input.dispatchEvent(new Event('change', { bubbles: true }))
      return true
    })()`), `未找到上传入口 ${accept}`)
    assert.ok(await waitFor(`document.body.innerText.includes("✓ ${expected}")`), `文件未被识别为 ${expected}: ${name}`)
    assert.ok(await clickText('确认导入'), `确认导入失败: ${name}`)
    if (await waitFor('!!document.querySelector(\'[data-testid="owner-prompt"]\')', 3000)) {
      assert.ok(await clickText('不设置归属人，仍要导入'), '跳过归属人失败')
    }
    assert.ok(await waitFor('document.body.innerText.includes("账单已导入")'), `导入未完成: ${name}`)
  }

  await navigate(`/${BLANK}`)
  await navigate('/import')
  assert.ok(await waitFor('document.body.innerText.includes("选择账单文件")'), '导入页未加载')
  for (const [name, accept] of FILES) await importFile(name, accept)

  const b64 = await evaluate(`(async () => {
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
  const dbFile = path.join(TMP, 'check.db')
  fs.writeFileSync(dbFile, Buffer.from(b64, 'base64'))

  const py = `import sqlite3,sys,json
c=sqlite3.connect(sys.argv[1])
rows=c.execute("select occurred_at,amount,raw_json from ledger_entries where source='cmb' and json_extract(raw_json,'$.__cross_dedup.applied')=1 order by occurred_at,amount").fetchall()
out=[]
for t,a,j in rows:
 m=json.loads(j or '{}').get('__cross_dedup',{})
 out.append({'date':t[:10],'amount':round(a,2),'matchedBy':m.get('matchedBy'),'dayLevel':m.get('dayLevel'),'fundingKey':m.get('fundingKey'),'delta':m.get('amountDeltaCents'),'gap':m.get('diffSeconds'),'platform':m.get('platform')})
print(json.dumps({'total':c.execute('select count(*) from ledger_entries').fetchone()[0],'bySource':c.execute('select source,count(*) from ledger_entries group by 1').fetchall(),'hits':out,'anyDedup':c.execute("select count(*) from ledger_entries where json_extract(raw_json,'$.__cross_dedup.applied')=1").fetchone()[0]},ensure_ascii=False))`
  const r = spawnSync(PY, ['-c', py, dbFile], { encoding: 'utf8' })
  assert.equal(r.status, 0, r.stderr)
  const diag = JSON.parse(r.stdout)
  const hits = diag.hits
  console.log('招行真实账单日级去重命中:')
  for (const h of hits) console.log(`  ${h.date} ¥${h.amount} ${h.matchedBy} 尾号=${h.fundingKey} 平台=${h.platform} 时差=${h.gap}s 差额=${h.delta ?? 0}分`)

  const expected = [
    ['2023-12-08', 93, 'funding-near', 500],
    ['2024-02-03', 44, 'funding-near', 500],
    ['2024-06-13', 36.9, 'funding-near', 300],
    ['2024-06-23', 54.74, 'funding-near', 326],
    ['2026-03-30', 26.81, 'funding', 0],
    ['2026-04-01', 2, 'funding', 0],
    ['2026-06-02', 5.09, 'funding', 0],
    ['2026-06-02', 25.1, 'funding', 0],
    ['2026-06-03', 18, 'funding', 0],
  ]
  assert.equal(hits.length, expected.length, `命中笔数应为 ${expected.length}，实际 ${hits.length}`)
  for (const [date, amount, matchedBy, delta] of expected) {
    const hit = hits.find(h => h.date === date && h.amount === amount)
    assert.ok(hit, `未命中 ${date} ¥${amount}`)
    assert.equal(hit.matchedBy, matchedBy, `${date} 匹配方式不符`)
    assert.equal(hit.dayLevel, true, `${date} 未标记日级匹配`)
    assert.equal(hit.fundingKey, 'cmb:2967', `${date} 尾号锚点不符`)
    assert.equal(hit.delta || 0, delta, `${date} 满减差额不符`)
    assert.ok(hit.gap > 4 * 3600, `${date} 应确实超过 4 小时窗口，否则无法证明日级匹配生效`)
  }
  console.log('Real CMB day-level dedupe check passed: 5 exact + 4 quota-discount, all cmb:2967')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  restoreSeeds()
}
