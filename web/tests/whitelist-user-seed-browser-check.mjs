// 浏览器端到端：本地私有白名单文件（family_accounts.user.json）播种、命名、删除后不回潮
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const SEEDS = path.join(DIST, 'seeds')
const USER_SEED = path.join(SEEDS, 'family_accounts.user.json')
const MARKER = '私有白名单测试账户'
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-whitelist-seed-'))
const PORT = 8148
const CDP_PORT = 9244
const CHROME = 'C:/Program Files/Google/Chrome/Application/chrome.exe'
const BLANK = '__test_blank.html'

const hadUserSeed = fs.existsSync(USER_SEED)
const originalUserSeed = hadUserSeed ? fs.readFileSync(USER_SEED) : null
fs.mkdirSync(SEEDS, { recursive: true })
fs.writeFileSync(USER_SEED, JSON.stringify([MARKER]), 'utf8')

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
  '--window-size=1440,1000', 'about:blank',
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

  // 全新 profile：先开首页等播种完成，再进规则页（避免直接深链的初始化竞态）
  await navigate('/')
  assert.ok(await waitFor('document.body.innerText.length > 50'), '首页未渲染')
  await navigate('/rules')
  assert.ok(await waitFor('document.body.innerText.includes("白名单（匹配即忽略）")'), '规则页未显示白名单卡片')
  assert.ok(await waitFor(`document.body.innerText.includes(${JSON.stringify(MARKER)})`), '私有白名单名字未播种进数据库')

  // 删除后再刷新：种子文件里仍有该名字，但页面删除过就不会回潮
  const removed = await evaluate(`(() => {
    const btn = [...document.querySelectorAll('button')].find(b => b.parentElement?.querySelector('span')?.textContent === ${JSON.stringify(MARKER)});
    if (!btn) return false; btn.click(); return true;
  })()`)
  assert.ok(removed, '未找到白名单删除按钮')
  assert.ok(await waitFor(`!document.body.innerText.includes(${JSON.stringify(MARKER)})`), '白名单名字未删除')
  await navigate('/rules')
  assert.ok(await waitFor('document.body.innerText.includes("白名单（匹配即忽略）")'), '规则页重载失败')
  await new Promise(r => setTimeout(r, 600))
  assert.ok(!(await evaluate(`document.body.innerText.includes(${JSON.stringify(MARKER)})`)), '删除的白名单名字被私有种子重新加回')

  console.log('Whitelist user-seed browser check passed: private seed loaded, named 白名单, deletion stays deleted')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
  if (hadUserSeed) fs.writeFileSync(USER_SEED, originalUserSeed)
  else fs.rmSync(USER_SEED, { force: true })
  // Chrome 退出时可能仍占用缓存文件，清理失败不影响测试结果
  try { fs.rmSync(TMP, { recursive: true, force: true }) } catch {}
}
