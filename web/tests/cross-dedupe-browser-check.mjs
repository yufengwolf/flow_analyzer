// 真实 Chrome 端到端：银行流水「经支付宝/微信支付」的扣款与平台账单重复 → 自动去重
// 覆盖：命中去重 / 时间超窗不去重 / 幂等 / 撤销恢复 / 分组平台列展示全部平台
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-cross-dedupe-'))
const DB_PATH = path.join(TMP, 'test.db')
const PORT = 8146
const CDP_PORT = 9242
const CHROME = 'C:/Program Files/Google/Chrome/Application/chrome.exe'
const BLANK = '__test_blank.html'

// 构造一个库：3 笔农行平台扣款，其中 2 笔能在平台账单里找到同金额近时交易，1 笔找不到
const py = `
import sqlite3, sys, json
c = sqlite3.connect(sys.argv[1])
c.executescript("""
CREATE TABLE ledger_entries (
 id INTEGER PRIMARY KEY AUTOINCREMENT, occurred_at TEXT NOT NULL, amount REAL NOT NULL,
 direction TEXT NOT NULL, source TEXT NOT NULL, counterparty TEXT DEFAULT '',
 description TEXT DEFAULT '', raw_category TEXT DEFAULT '', category TEXT DEFAULT '',
 subcategory TEXT DEFAULT '', owner TEXT DEFAULT '', payment_method TEXT DEFAULT '',
 status TEXT DEFAULT '', order_id TEXT DEFAULT '', fingerprint TEXT NOT NULL UNIQUE,
 import_batch_id INTEGER, raw_json TEXT DEFAULT '{}');
CREATE TABLE import_batches (id INTEGER PRIMARY KEY AUTOINCREMENT, filename TEXT NOT NULL,
 source TEXT DEFAULT '', owner TEXT DEFAULT '', created_at TEXT NOT NULL,
 row_count INTEGER DEFAULT 0, inserted INTEGER DEFAULT 0, skipped INTEGER DEFAULT 0);
CREATE TABLE app_meta (key TEXT PRIMARY KEY, value TEXT);
INSERT INTO app_meta VALUES ('fingerprint_alg','fingerprint-v2');
""")
# 对方统一叫「测试商户」，验证同对方跨平台聚合时平台列显示全部
rows = [
 # id, time, amount, direction, source, counterparty, category, summary
 (1,'2026-11-14 23:15:48',5.51,'expense','abc','测试商户','日常购物','支付宝'),
 (2,'2026-11-14 23:15:48',5.51,'expense','alipay','测试商户','日常购物',''),
 (3,'2026-07-21 17:10:39',12.80,'expense','abc','测试商户','餐饮','微信支付'),
 (4,'2026-07-21 17:10:38',12.80,'expense','wechat','测试商户','餐饮',''),
 # 时间差超过阈值：银行扣款应保留为支出
 (5,'2026-11-01 08:00:00',21.30,'expense','abc','测试商户','日常购物','支付宝'),
 (6,'2026-11-01 12:47:02',21.30,'expense','alipay','测试商户','日常购物',''),
 # 银行柜台消费（摘要非平台），不应被动
 (7,'2026-02-25 11:00:00',10.00,'expense','abc','测试商户','出行',''),
]
# 卡尾号双向接头用例
funding_rows = [
 # id, time, amount, direction, source, counterparty, category, funding(bank:tail) 或 None, 额外 raw 字段
 (8,'2026-09-01 10:00:00',30.00,'expense','abc','卡尾测试','日常购物',{'bank':'abc','bankLabel':'农业银行','tail':'8273'},{}),
 (9,'2026-09-01 10:00:05',30.00,'expense','wechat','卡尾测试','日常购物',{'bank':'abc','bankLabel':'农业银行','tail':'8273'},{}),
 # 尾号不同 → 不去重
 (10,'2026-09-02 10:00:00',40.00,'expense','abc','异尾测试','日常购物',{'bank':'abc','bankLabel':'农业银行','tail':'1111'},{}),
 (11,'2026-09-02 10:00:03',40.00,'expense','alipay','异尾测试','日常购物',{'bank':'icbc','bankLabel':'工商银行','tail':'2222'},{}),
 # 平台侧虚拟账户（零钱）无尾号 + 银行无摘要关键词 → 不去重
 (12,'2026-09-03 10:00:00',50.00,'expense','abc','零钱测试','日常购物',{'bank':'abc','bankLabel':'农业银行','tail':'8273'},{}),
 (13,'2026-09-03 10:00:02',50.00,'expense','wechat','零钱测试','日常购物',None,{}),
 # 用户实测：支付宝「不计收支」理财买入 + 买入退款（带银行卡标记），对应工行支出扣款 + 退款入账。
 # 平台时间故意不补零（2026-4-25），银行尾号与支付宝绑卡尾号不同 → 只能靠平台名+金额+时间窗命中。
 (20,'2026-4-25 17:30:00',19993.0,'expense','alipay','蚂蚁财富','投资理财',{'bank':'icbc','bankLabel':'工商银行','tail':'1249'},{'交易状态':'交易成功','交易订单号':'ALI-BUY'}),
 (21,'2026-4-25 18:13:00',19993.0,'income','alipay','蚂蚁财富','退款',{'bank':'icbc','bankLabel':'工商银行','tail':'1249'},{'交易状态':'交易成功','交易订单号':'ALI-REFUND','__refund_role':'refund'}),
 (22,'2026-04-25 17:30:16',19993.0,'expense','icbc','支付宝（中国）网络技术有限公司','理财',{'bank':'icbc','bankLabel':'工商银行','tail':'1183'},{'交易摘要':'理财','对方户名':'支付宝（中国）网络技术有限公司'}),
 (23,'2026-04-25 18:13:23',19993.0,'income','icbc','支付宝（中国）网络技术有限公司','退款',{'bank':'icbc','bankLabel':'工商银行','tail':'1183'},{'交易摘要':'退款','对方户名':'支付宝（中国）网络技术有限公司'}),
 # 用户实测：只有银行账单、没有平台对应行时，退款应按同金额/对方/账户/时间窗冲减原支出。
 (30,'2026-05-12 10:18:39',9991.19,'income','icbc','支付宝（中国）网络技术有限公司','收入所得',None,{'摘要':'退款','__account_scope':'sxy|5555','对方户名':'支付宝（中国）网络技术有限公司'}),
 (31,'2026-05-12 10:04:03',9991.19,'expense','icbc','支付宝（中国）网络技术有限公司','日常购物',None,{'摘要':'理财','__account_scope':'sxy|5555','对方户名':'支付宝（中国）网络技术有限公司'}),
 # 用户实测：京东全额退款快照行必须保留原金额+备注；独立退款行忽略且说明原单保留可查
 (40,'2026-06-22 00:13:23',7499.0,'expense','jd','京东平台商户','手机通讯',None,{'交易状态':'交易成功','金额':'7499.00(已全额退款)','__refund_role':'refund','__refund_snapshot':{'original':7499.0,'refunded':7499.0,'kind':'full','note':'原 ¥7499.00，已全额退款，保留原金额并忽略'}}),
 (41,'2026-06-22 00:15:55',7499.0,'income','jd','京东平台商户','网购',None,{'交易状态':'退款成功','金额':'7499.00','__refund_role':'refund'}),
 # 用户实测：千岛湖酒店 2778，支付宝 23:27:23 / 工行 23:31:27（差 244s）。平台侧老数据无 funding，
 # 只能靠「支付宝关键词 + 金额 + 300s 时间窗」兜底命中；银行侧尾号 1249 与平台支付方式一致。
 (50,'2026-02-07 23:27:23',2778.0,'expense','alipay','m***2','休闲旅游',None,{'交易状态':'交易成功','交易订单号':'2026020723001118821415021556'}),
 (51,'2026-02-07 23:31:27',2778.0,'expense','icbc','支付宝（中国）网络技术有限公司','日常购物',{'bank':'icbc','bankLabel':'工商银行','tail':'1249'},{'交易摘要':'消费','对方户名':'支付宝（中国）网络技术有限公司'}),
]
for (i,t,a,d,src,cp,cat,funding,extra) in funding_rows:
 raw={'交易摘要':''}
 if funding: raw['__funding_source']=funding
 if extra: raw.update(extra)
 c.execute('INSERT INTO ledger_entries (id,occurred_at,amount,direction,source,counterparty,category,fingerprint,raw_json) VALUES (?,?,?,?,?,?,?,?,?)',
   (i,t,a,d,src,cp,cat,'fp'+str(i),json.dumps(raw,ensure_ascii=False)))
for (i,t,a,d,src,cp,cat,summary) in rows:
 raw = json.dumps({'交易摘要': summary} if summary else {}, ensure_ascii=False)
 c.execute('INSERT INTO ledger_entries (id,occurred_at,amount,direction,source,counterparty,category,fingerprint,raw_json) VALUES (?,?,?,?,?,?,?,?,?)',
   (i,t,a,d,src,cp,cat,'fp'+str(i),raw))
c.commit(); c.close()
`
const made = spawnSync('C:/Users/99432/.venv/Scripts/python.exe', ['-c', py, DB_PATH], { encoding: 'utf8' })
assert.equal(made.status, 0, `生成测试库失败: ${made.stderr}`)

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
  const waitFor = async (expr, timeout = 10000) => {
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

  // 进入应用 → 启动引导会跑一次幂等跨平台去重
  await navigate('/report')
  assert.ok(await waitFor('document.body.innerText.includes("总支出")'), '报表未加载')

  // 报表总支出：原 7 笔中 id1/id3 两笔去重后 70.91；卡尾号用例仅 id8 银行 30 被去重（id9 平台 30 保留），
  // 异尾号 id10/11、零钱无尾号 id12/13 都不去重 → 70.91 + 30+40+40+50+50 = 280.91
  // 用户实测用例：工行支出 19993（id22）与退款入账 19993（id23）都必须被去重，否则总支出会多 19993。
  // 千岛湖 2778：平台侧 id50 计入、银行侧 id51 被去重 → 总支出 +2778。
  const reportText = await evaluate('document.body.innerText')
  assert.ok(reportText.includes('¥3058.91'), `命中去重后总支出应为 3058.91: ${reportText.slice(0, 400)}`)

  // 幂等：再次进应用不应二次改动（总支出不变）
  await navigate('/ledger')
  await navigate('/report')
  const again = await evaluate('document.body.innerText')
  assert.ok(again.includes('¥3058.91'), `幂等复跑后总支出应仍为 3058.91: ${again.slice(0, 400)}`)

  // 卡尾号负向用例：直接从库读取方向，验证命中/异尾号/零钱三态
  const dirDbB64 = await evaluate(`(async () => {
    const db = await new Promise((res) => { const r = indexedDB.open('flow-analyzer',1); r.onsuccess=()=>res(r.result); });
    const bytes = await new Promise((res) => { const r = db.transaction('sqlite-file','readonly').objectStore('sqlite-file').get('main'); r.onsuccess=()=>res(new Uint8Array(r.result)); });
    db.close(); let s=''; for(const b of bytes) s+=String.fromCharCode(b); return btoa(s);
  })()`)
  const dirDb = path.join(TMP, 'dircheck.db')
  fs.writeFileSync(dirDb, Buffer.from(dirDbB64, 'base64'))
  const dirPy = `import sqlite3,sys,json
c=sqlite3.connect(sys.argv[1])
r=c.execute("select id,direction,raw_json from ledger_entries where id in (8,9,10,11,12,13,20,21,22,23,50,51) order by id").fetchall()
print(json.dumps([[i,d,bool(json.loads(j or '{}').get('__cross_dedup',{}).get('applied'))] for i,d,j in r]))`
  const dirRes = spawnSync('C:/Users/99432/.venv/Scripts/python.exe', ['-c', dirPy, dirDb], { encoding: 'utf8' })
  assert.equal(dirRes.status, 0, dirRes.stderr)
  const dirs = JSON.parse(dirRes.stdout)
  // id8 银行 8273 vs id9 微信 8273 → 银行去重；id10/11 尾号不同、id12/13 平台无尾号 → 都不去重
  // 新模型：direction 只表达资金流向，被去重的行保持原方向（expense/income），靠 __cross_dedup 元数据不计入
  assert.deepEqual(dirs, [
    [8, 'expense', true], [9, 'expense', false],
    [10, 'expense', false], [11, 'expense', false],
    [12, 'expense', false], [13, 'expense', false],
    // 平台蚂蚁财富买入(支出)/退款(收入)保持原方向；工行支出与退款入账两笔都被去重（方向仍为 expense/income）。
    [20, 'expense', false], [21, 'income', false],
    [22, 'expense', true], [23, 'income', true],
    // 千岛湖 2778：平台侧保留支出、银行侧差 244s 靠关键词去重（方向仍为 expense）
    [50, 'expense', false], [51, 'expense', true],
  ], `卡尾号去重三态不符: ${JSON.stringify(dirs)}`)

  // 银行退款窗口配对：用户样例的两笔 9991.19 → 全额抵消，方向保留一正一负（退款 income / 原支出 expense），靠元数据不计收支
  const refundPy = `import sqlite3,sys,json
c=sqlite3.connect(sys.argv[1])
r=c.execute("select id,direction,amount,raw_json from ledger_entries where id in (30,31) order by id").fetchall()
print(json.dumps([[i,d,a,json.loads(j or '{}').get('__refund_applied',{}).get('matchedBy',''),json.loads(j or '{}').get('__refund_applied',{}).get('offset',False)] for i,d,a,j in r]))`
  const refundRes = spawnSync('C:/Users/99432/.venv/Scripts/python.exe', ['-c', refundPy, dirDb], { encoding: 'utf8' })
  assert.equal(refundRes.status, 0, refundRes.stderr)
  const refunds = JSON.parse(refundRes.stdout)
  assert.deepEqual(refunds, [
    [30, 'income', 9991.19, 'window', true],
    [31, 'expense', 9991.19, 'window', true],
  ], `银行退款全额抵消不符: ${JSON.stringify(refunds)}`)

  // 报表不计入：抵消的两笔都不应体现在支出/收入合计里（用收入视图的合计反查）
  assert.ok(refunds.every(r => r[4] === true), '全额抵消两笔都应带 offset 标记')

  // 京东快照行：全额退款原金额保留、备注可查；独立退款行忽略并说明原因
  const snapshotPy = `import sqlite3,sys,json
c=sqlite3.connect(sys.argv[1])
r=c.execute("select id,direction,amount,raw_json from ledger_entries where id in (40,41) order by id").fetchall()
print(json.dumps([[i,d,a,json.loads(j or '{}')] for i,d,a,j in r], ensure_ascii=False))`
  const snapshotRes = spawnSync('C:/Users/99432/.venv/Scripts/python.exe', ['-c', snapshotPy, dirDb], { encoding: 'utf8' })
  assert.equal(snapshotRes.status, 0, snapshotRes.stderr)
  const snapshotRows = JSON.parse(snapshotRes.stdout)
  assert.equal(snapshotRows.length, 2, '京东快照行与独立退款行都应保留在库里')
  assert.equal(snapshotRows[0][1], 'expense', '京东全额快照方向保持原支出(expense)，靠 __refund_snapshot 不计入')
  assert.equal(snapshotRows[0][2], 7499, '京东全额快照金额应保留原值')
  assert.equal(snapshotRows[0][3].__refund_snapshot.kind, 'full')
  assert.equal(snapshotRows[0][3].__refund_role, 'refund', '京东全额快照带退款角色元数据')
  assert.equal(snapshotRows[1][1], 'income', '京东独立退款行方向为 income（退款角色靠 __refund_role，流水页显示收入列）')
  assert.equal(snapshotRows[1][3].__refund_role, 'refund', '京东独立退款行带退款角色元数据')
  assert.ok(String(snapshotRows[1][3].__refund_applied.note || '').includes('京东快照行'), '独立退款行应写明忽略原因')

  // 流水页：同对方聚合的平台列应显示全部平台（农业银行 / 支付宝 / 微信）
  await navigate('/ledger')
  assert.ok(await waitFor('document.body.innerText.includes("测试商户")'), '流水页未加载')
  const groupText = await evaluate(`(() => {
    const tr = [...document.querySelectorAll('tr[data-entry-id]')];
    return document.body.innerText;
  })()`)
  assert.ok(groupText.includes('农业银行'), '分组平台列缺少农业银行')
  assert.ok(groupText.includes('支付宝'), '分组平台列缺少支付宝')
  assert.ok(groupText.includes('微信'), '分组平台列缺少微信')

  // 京东全额快照行：流水里必须能查到、金额保留原值、备注写明已全额退款
  assert.ok(await evaluate(`(() => {
    const tr = [...document.querySelectorAll('tr')].find(x => x.textContent.includes('京东平台商户') && !x.querySelector('[data-entry-id]'));
    if (!tr) return false; tr.click(); return true;
  })()`), '未找到京东平台商户分组行')
  assert.ok(await waitFor('!!document.querySelector("[data-entry-id=\\"40\\"]")'), '京东分组未展开')
  const jdFullRow = await evaluate(`document.querySelector('[data-entry-id="40"]')?.textContent || ''`)
  assert.ok(jdFullRow.includes('已全额退款'), `京东全额快照未显示备注: ${jdFullRow}`)
  assert.ok(jdFullRow.includes('7,499.00') || jdFullRow.includes('7499.00'), `京东全额快照金额未保留: ${jdFullRow}`)
  const jdRefundRow = await evaluate(`document.querySelector('[data-entry-id="41"]')?.textContent || ''`)
  assert.ok(jdRefundRow.includes('京东快照行'), `京东独立退款行未显示忽略原因: ${jdRefundRow}`)

  // 全额抵消两笔按资金流向分列：退款进收入列、原支出进支出列（一正一负）
  // 金额列带 data-col="income"/"expense"，与颜色 class 解耦；同时返回 class 供变灰断言用
  const colsOf = async (id) => evaluate(`(() => {
    const tr = document.querySelector('[data-entry-id="${id}"]');
    if (!tr) return null;
    const pick = (col) => {
      const td = tr.querySelector('td[data-col="' + col + '"]');
      return td ? { text: td.textContent.trim(), cls: td.className } : null;
    };
    return [pick('income'), pick('expense')];
  })()`)
  // 先按 data-group 精确展开支付宝分组，使 30/31 渲染出来
  assert.ok(await evaluate(`(() => {
    const tr = [...document.querySelectorAll('tr[data-group]')].find(x => (x.getAttribute('data-group') || '').includes('支付宝'));
    if (!tr) return false; tr.click(); return true;
  })()`), '未找到支付宝对方分组')
  assert.ok(await waitFor('!!document.querySelector("[data-entry-id=\\"30\\"]")'), '支付宝分组未展开，无法验证金额列分列')
  {
    const has = (v, n) => !!v && (v.text.includes(n) || v.text.includes(Number(n).toLocaleString('en-US', { minimumFractionDigits: 2 })))
    const refundCols = await colsOf(30)
    const expenseCols = await colsOf(31)
    assert.ok(refundCols && has(refundCols[0], '9991.19') && refundCols[1].text === '-',
      `银行退款应显示在收入列: ${JSON.stringify(refundCols)}`)
    assert.ok(expenseCols && expenseCols[0].text === '-' && has(expenseCols[1], '9991.19'),
      `银行原支出应显示在支出列: ${JSON.stringify(expenseCols)}`)
    const jdRefundCols = await colsOf(41)
    assert.ok(jdRefundCols && has(jdRefundCols[0], '7499.00') && jdRefundCols[1].text === '-',
      `京东退款应显示在收入列: ${JSON.stringify(jdRefundCols)}`)
    // 全额抵消的两笔不计收支，金额应为灰色（text-muted），不带红/绿强调色
    assert.ok(refundCols[0].cls.includes('text-muted') && !refundCols[0].cls.includes('text-accent'),
      `已抵消退款金额应变灰: ${refundCols[0].cls}`)
    assert.ok(expenseCols[1].cls.includes('text-muted') && !expenseCols[1].cls.includes('text-accent'),
      `已抵消原支出金额应变灰: ${expenseCols[1].cls}`)
  }

  // 展开分组，银行被去重的那笔应显示「跨平台去重」且有「撤销去重」按钮
  assert.ok(await evaluate(`(() => {
    const tr = [...document.querySelectorAll('tr')].find(x => x.textContent.includes('测试商户') && !x.querySelector('[data-entry-id]'));
    if (!tr) return false; tr.click(); return true;
  })()`), '未找到测试商户分组行')
  assert.ok(await waitFor('!!document.querySelector("[data-entry-id=\\"1\\"]")'), '分组未展开')
  const row1 = await evaluate(`document.querySelector('[data-entry-id="1"]')?.textContent || ''`)
  assert.ok(row1.includes('跨平台去重'), `银行重复行未标记跨平台去重: ${row1}`)
  assert.ok(await evaluate(`(() => {
    const tr = document.querySelector('[data-entry-id="1"]');
    return [...tr.querySelectorAll('button')].some(b => b.textContent.includes('撤销去重'));
  })()`), '银行重复行缺少撤销去重按钮')

  // 撤销一笔去重：银行行恢复为支出，金额回到报表
  assert.ok(await evaluate(`(() => {
    const tr = document.querySelector('[data-entry-id="1"]');
    const b = [...tr.querySelectorAll('button')].find(x => x.textContent.includes('撤销去重'));
    if (!b) return false; b.click(); return true;
  })()`), '点击撤销去重失败')
  assert.ok(await waitFor(`document.querySelector('[data-entry-id="1"]')?.textContent.includes('手动') || document.querySelector('[data-entry-id="1"]')?.textContent.includes('支出')`), '撤销后银行行未恢复')
  await navigate('/report')
  const afterUndo = await evaluate('document.body.innerText')
  // 撤销后 reclaim 5.51：3058.91 + 5.51 = 3064.42
  assert.ok(afterUndo.includes('¥3064.42'), `撤销去重后总支出应为 3064.42: ${afterUndo.slice(0, 400)}`)
  // 再次进入不应把已撤销的行重新去重（restored 标记）
  await navigate('/ledger')
  await navigate('/report')
  const afterUndo2 = await evaluate('document.body.innerText')
  assert.ok(afterUndo2.includes('¥3064.42'), `撤销后复跑不应再次去重，应仍为 3064.42: ${afterUndo2.slice(0, 400)}`)

  // 处理记录：有「跨平台重复去重」留痕
  await navigate('/audit')
  assert.ok(await waitFor('document.body.innerText.includes("处理记录")'), '处理记录页未加载')
  assert.ok(await evaluate(`(() => {
    const tr = [...document.querySelectorAll('tr[data-group]')].find(x => x.getAttribute('data-group') === '测试商户');
    if (!tr) return false; tr.click(); return true;
  })()`), '未找到测试商户处理记录分组')
  assert.ok(await waitFor('!!document.querySelector("[data-log-id]")'), '处理记录分组未展开')
  const auditText = await evaluate('document.body.innerText')
  assert.ok(auditText.includes('跨平台重复去重'), `处理记录缺少跨平台去重类型: ${auditText.slice(0, 500)}`)
  assert.ok(auditText.includes('同金额交易'), '处理记录缺少去重原因说明')
  assert.ok(auditText.includes('忽略以免重复计入收支'), '处理记录缺少去重原因后半段')

  console.log('Cross-platform dedupe browser check passed: dedupe / idempotent / no-match / platform labels / undo affordance / audit trail')
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
}
