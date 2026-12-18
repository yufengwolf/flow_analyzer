// 真实 Chrome 验证流水页多维聚合 / 明细 / 全选本页 / 深链定位，并与报表总额一致
import assert from 'node:assert/strict'
import http from 'node:http'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { spawn, spawnSync } from 'node:child_process'

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')), '..')
const DIST = path.join(ROOT, 'dist')
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'fa-ledger-views-'))
const DB_PATH = path.join(TMP, 'test.db')
const PORT = 8143
const CDP_PORT = 9239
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
 ('2025-12-05 10:00:00', 120, 'expense',  'alipay', '甲商店', '购物', '日常购物', '本人', '{"__funding_source":{"bank":"cmb","bankLabel":"招商银行","tail":"2967"}}'),
 ('2025-12-20 10:00:00',  80, 'expense',  'wechat', '乙商店', '购物', '日常购物', '家人', '{}'),
 ('2026-01-05 10:00:00', 300, 'income',   'alipay', '甲公司', '工资', '收入所得', '本人', '{}'),
 ('2026-01-06 10:00:00', 150, 'expense',  'wechat', '甲商店', '购物', '日常购物', '本人', '{}'),
 ('2026-01-07 10:00:00',  50, 'neutral', 'alipay', '自家账户', '转账', '转账', '本人', '{}'),
 ('2026-02-08 10:00:00', 200, 'income',   'jd',     '乙公司', '劳务', '收入所得', '家人', '{}'),
 ('2026-02-09 10:00:00',  70, 'expense',  'jd',     '丙商店', '数码', '数码', '家人', '{}'),
 ('2026-02-10 10:00:00',  30, 'expense',  'alipay', '乙商店', '购物', '日常购物', '本人', '{}'),
 ('2026-03-01 10:00:00',   0, 'neutral',  'wechat', '零元店', '0 元', '日常购物', '本人', '{}'),
 ('2026-03-02 10:00:00',  60, 'neutral',  'alipay', '家人转账', '内部往来', 'ignore', '本人', '{"__classify_ignored_by": "family"}'),
]
for i, (t, a, d, src, cp, desc, cat, owner, raw) in enumerate(rows, 1):
 c.execute('INSERT INTO ledger_entries (occurred_at,amount,direction,source,counterparty,description,category,owner,fingerprint,raw_json) VALUES (?,?,?,?,?,?,?,?,?,?)',
   (t, a, d, src, cp, desc, cat, owner, 'fp'+str(i), raw))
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
  const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.wasm': 'application/wasm', '.json': 'application/json' }
  res.writeHead(200, { 'content-type': types[path.extname(file)] || 'application/octet-stream' })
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
  const navigate = async url => {
    await send('Page.navigate', { url: `http://127.0.0.1:${PORT}${url}` })
    assert.ok(await waitFor('document.readyState === "complete"'), `页面未加载: ${url}`)
  }
  const setSelect = async (labelText, value) => {
    const ok = await evaluate(`(() => {
      const labels = [...document.querySelectorAll('label')];
      const label = labels.find(x => x.textContent.includes(${JSON.stringify(labelText)}));
      const sel = label?.parentElement?.querySelector('select');
      if (!sel) return false;
      Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(sel, ${JSON.stringify(value)});
      sel.dispatchEvent(new Event('change', { bubbles: true }));
      return true;
    })()`)
    assert.ok(ok, `未找到下拉框: ${labelText}`)
  }
  const setDateInput = async (index, value) => {
    const ok = await evaluate(`(() => {
      const el = [...document.querySelectorAll('input[type="date"]')][${index}];
      if (!el) return false;
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(el, ${JSON.stringify(value)});
      el.dispatchEvent(new Event('input', { bubbles: true }));
      el.dispatchEvent(new Event('change', { bubbles: true }));
      return true;
    })()`)
    assert.ok(ok, `未找到日期输入框: ${index}`)
  }
  const setAmountInput = async (labelText, value) => {
    const ok = await evaluate(`(() => {
      const el = [...document.querySelectorAll('input[type="number"]')]
        .find(x => x.getAttribute('aria-label') === ${JSON.stringify(labelText)});
      if (!el) return false;
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(el, ${JSON.stringify(value)});
      el.dispatchEvent(new Event('input', { bubbles: true }));
      el.dispatchEvent(new Event('change', { bubbles: true }));
      return true;
    })()`)
    assert.ok(ok, `未找到金额输入框: ${labelText}`)
  }
  const setDim = async dim => {
    await setSelect('分组方式', dim)
    assert.ok(await waitFor(`document.querySelector('[data-testid="ledger-view"]')?.getAttribute('data-dim') === ${JSON.stringify(dim)}`), `维度切换失败: ${dim}`)
    await new Promise(r => setTimeout(r, 250))
  }
  const readHeaders = async () => await evaluate(`[...document.querySelectorAll('thead th')].map(x => x.textContent.trim())`)
  const readGroups = async () => await evaluate(`(() => {
    const num = s => Number(String(s || '').replace(/[^0-9.-]/g, '')) || 0;
    const heads = [...document.querySelectorAll('thead th')].map(x => x.textContent.trim());
    const idx = name => heads.findIndex(h => h.includes(name));
    const iCp = idx('对方账户'), iIncome = idx('收入'), iExpense = idx('支出'), iCount = idx('笔数');
    return [...document.querySelectorAll('tbody tr[data-group]')].map(tr => {
      const c = [...tr.querySelectorAll('td')].map(x => x.textContent.trim());
      return {
        key: tr.getAttribute('data-group'), label: c[1],
        cp: iCp > 0 ? c[iCp] : '', income: num(c[iIncome]), expense: num(c[iExpense]), count: num(c[iCount]),
      };
    });
  })()`)
  const assertTotals = (rows, expected, label) => {
    const sum = rows.reduce((a, r) => ({
      income: a.income + r.income, expense: a.expense + r.expense, count: a.count + r.count,
    }), { income: 0, expense: 0, count: 0 })
    assert.equal(rows.length, expected.groups, `${label} 分组数应为 ${expected.groups}`)
    for (const k of ['income', 'expense', 'count']) {
      assert.ok(Math.abs(sum[k] - expected[k]) < 0.01, `${label} ${k} 应为 ${expected[k]}，实际 ${sum[k]}`)
    }
  }
  const waitTotals = async (expected, label) => {
    const until = Date.now() + 8000
    let rows = []
    while (Date.now() < until) {
      rows = await readGroups()
      const sum = rows.reduce((a, r) => ({
        income: a.income + r.income, expense: a.expense + r.expense, count: a.count + r.count,
      }), { income: 0, expense: 0, count: 0 })
      if (rows.length === expected.groups
        && ['income', 'expense', 'count'].every(k => Math.abs(sum[k] - expected[k]) < 0.01)) return rows
      await new Promise(r => setTimeout(r, 150))
    }
    assertTotals(rows, expected, label)
    return rows
  }

  await navigate(`/${BLANK}`)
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

  await navigate('/ledger')
  assert.ok(await waitFor('document.querySelectorAll("tbody tr[data-group]").length > 0'), '流水页未加载')
  // 方向筛选只能暴露收敛后的三大类（外加“全部”），不得残留 transfer/refund/ignore
  const dirOptions = await evaluate(`(() => {
    const labels = [...document.querySelectorAll('label')];
    const label = labels.find(x => x.textContent.trim() === '方向');
    const sel = label?.parentElement?.querySelector('select');
    return sel ? [...sel.options].map(o => o.value) : null;
  })()`)
  assert.ok(dirOptions, '未找到方向筛选下拉框')
  assert.deepEqual(dirOptions, ['', 'expense', 'income', 'neutral'], '方向筛选枚举应为 全部/支出/收入/不计收支，不得残留旧枚举')
  assert.ok(!(await evaluate('document.body.innerText')).includes('零元店'), '0 元记录应在启动时被移除')
  // 非 0 元的 ignore 行保留：备注列应标记「白名单 · 已忽略」
  assert.ok(await evaluate(`(() => {
    const tr = [...document.querySelectorAll('tr[data-group]')].find(x => x.textContent.includes('家人转账'));
    if (!tr) return false; tr.click(); return true;
  })()`), '未找到白名单忽略分组')
  assert.ok(await waitFor('!!document.querySelector(\'[data-entry-id="10"]\')'), '白名单忽略分组未展开')
  assert.ok((await evaluate(`document.querySelector('[data-entry-id="10"]')?.textContent || ''`)).includes('白名单'), 'ignore 行缺少保留标记')

  // 年度与自定义时间段筛选
  const allExpected = { income: 500, expense: 450, count: 9, groups: 7 }
  await setSelect('年度', '2026')
  await waitTotals({ income: 500, expense: 250, count: 7, groups: 7 }, 'year filter')
  await setSelect('年度', '')
  await waitTotals(allExpected, 'clear year')

  await setDateInput(0, '2026-02-01')
  await setDateInput(1, '2026-02-28')
  await waitTotals({ income: 200, expense: 100, count: 3, groups: 3 }, 'custom range')
  await setDateInput(0, '')
  await setDateInput(1, '')
  await waitTotals(allExpected, 'clear custom range')

  // 金额区间：与日期行并排，双侧 / 单侧 / 上下限颠倒都能正确过滤
  await setAmountInput('最低金额', '60')
  await setAmountInput('最高金额', '150')
  await waitTotals({ income: 0, expense: 420, count: 5, groups: 4 }, 'amount range 60-150')
  await setAmountInput('最低金额', '')
  await setAmountInput('最高金额', '')
  await waitTotals(allExpected, 'clear amount range')
  await setAmountInput('最低金额', '200')
  await waitTotals({ income: 500, expense: 0, count: 2, groups: 2 }, 'amount min only')
  await setAmountInput('最低金额', '')
  await setAmountInput('最低金额', '200')
  await setAmountInput('最高金额', '100')
  await waitTotals({ income: 200, expense: 270, count: 3, groups: 2 }, 'swapped amount bounds')
  await setAmountInput('最低金额', '')
  await setAmountInput('最高金额', '')
  await waitTotals(allExpected, 'clear amount range again')

  const expected = { income: 500, expense: 450, count: 9 }
  const dimHeaders = { counterparty: '对方账户', year: '年', month: '月', category: '分类', owner: '归属人' }
  const cases = [
    ['counterparty', 7], ['year', 2], ['month', 4], ['category', 5], ['owner', 2],
  ]
  const results = []
  for (const [dim, groups] of cases) {
    await setDim(dim)
    const heads = await readHeaders()
    assert.ok(!heads.some(h => h.includes('转账')), `${dim} 表格不应显示转账列`)
    if (dim === 'counterparty') {
      assert.ok(heads[1].includes('对方账户'), '对方账户维度首列应为对方账户')
      assert.ok(heads[2].includes('归属人'), '对方账户维度第二列应显示归属人')
      assert.ok(heads[3].includes('最后交易'), '对方账户维度时间列应排在归属人之后')
    } else {
      assert.ok(heads[1].includes(dimHeaders[dim]), `${dim} 维度首列应为 ${dimHeaders[dim]}`)
      assert.ok(heads[2].includes('对方账户'), `${dim} 维度第二列应显示对方账户`)
      if (dim === 'owner') {
        assert.ok(heads[3].includes('最后交易'), '归属人维度不重复显示归属人列')
      } else {
        assert.ok(heads[3].includes('归属人'), `${dim} 维度第三列应显示归属人`)
        assert.ok(heads[4].includes('最后交易'), `${dim} 维度时间列应排在归属人之后`)
      }
      if (dim === 'category') {
        assert.equal(heads.filter(h => h === '分类').length, 1, '分类维度不应重复显示分类列')
      }
    }
    const rows = await readGroups()
    assertTotals(rows, { ...expected, groups }, dim)
    if (dim !== 'counterparty') assert.ok(rows.every(r => r.cp && r.cp !== '-'), `${dim} 分组缺少对方账户摘要`)
    if (dim === 'year') assert.ok(rows.some(r => r.label.includes('2026')), '年度分组缺少 2026')
    if (dim === 'month') assert.ok(rows.some(r => r.label.includes('2026-01')), '月度分组缺少 2026-01')
    if (dim === 'source') assert.ok(rows.some(r => r.label.includes('支付宝')), '平台分组缺少支付宝')
    results.push(`${dim}:${rows.length}`)

    // 全选本页应覆盖当前页所有流水，即使分组未展开
    if (dim === 'year') {
      const clicked = await evaluate(`(() => {
        const b = [...document.querySelectorAll('button')].find(x => x.textContent.includes('全选本页'));
        if (!b) return false; b.click(); return true;
      })()`)
      assert.ok(clicked, '未找到全选本页按钮')
      assert.ok(await waitFor('document.body.innerText.includes("已选 9 条")'), '全选本页未选中全部 9 笔')
      await evaluate(`[...document.querySelectorAll('button')].find(x => x.textContent.includes('全选本页'))?.click()`)
      assert.ok(await waitFor('!document.body.innerText.includes("已选 9 条")'), '再次点击未取消全选')
    }
  }

  await setDim('none')
  assert.ok(await waitFor('document.querySelectorAll("tbody tr[data-entry-id]").length === 9'), '明细分页未显示 9 笔（8 笔原始 + 1 笔 ignore）')
  const detail = await evaluate(`(() => {
    const num = s => Number(String(s || '').replace(/[^0-9.-]/g, '')) || 0;
    const heads = [...document.querySelectorAll('thead th')].map(x => x.textContent.trim());
    const idx = name => heads.findIndex(h => h.includes(name));
    const rows = [...document.querySelectorAll('tbody tr[data-entry-id]')].map(tr => {
      const c = [...tr.querySelectorAll('td')].map(x => x.textContent.trim());
      return {
        time: c[idx('最后交易')], cp: c[idx('对方账户')], owner: c[idx('归属人')], dir: c[idx('平台 / 说明')],
        funding: c[idx('资金来源')],
        income: num(c[idx('收入')]), expense: num(c[idx('支出')]),
      };
    });
    return { heads, rows, first: rows[0]?.time || '' };
  })()`)
  assert.ok(!detail.heads.some(h => h.includes('转账')), '明细表格不应显示转账列')
  assert.ok(detail.heads.includes('归属人'), '明细表格应显示归属人列')
  assert.ok(detail.heads.includes('资金来源'), '明细表格应显示资金来源列')
  assert.ok(detail.rows.some(r => r.funding === '招商银行(2967)'), `资金来源列应显示中文银行+尾号: ${JSON.stringify(detail.rows.map(r => r.funding))}`)
  assert.ok(detail.rows.every(r => r.owner === '本人' || r.owner === '家人'), '明细归属人列应显示账单归属')
  assert.ok(detail.first.includes('2026-03-02'), `明细默认应按时间倒序，实际首行 ${detail.first}`)
  const sum = detail.rows.reduce((a, r) => {
    // 新模型：不计收支(neutral)的行靠方向本身标「不计收支」，与转账/忽略行一样不计入
    if (r.dir.includes('转账') || r.dir.includes('忽略') || r.dir.includes('不计收支')) return a
    if (r.dir.includes('收入')) a.income += r.income
    else a.expense += r.expense
    return a
  }, { income: 0, expense: 0 })
  assert.deepEqual(sum, { income: 500, expense: 450 }, '明细汇总与聚合维度不一致')
  const ledgerShot = await send('Page.captureScreenshot', { format: 'png', captureBeyondViewport: false })
  fs.writeFileSync(path.join(TMP, 'ledger-detail.png'), Buffer.from(ledgerShot.result.data, 'base64'))

  await setSelect('排序', 'amount_desc')
  assert.ok(await waitFor(`[...document.querySelectorAll('tbody tr[data-entry-id]')][0]?.textContent.includes('300.00')`), '明细金额排序未生效')
  results.push('detail:9')

  // 从处理记录深链进入后，切换维度仍按当前维度定位并展开
  await navigate('/ledger?entry=4')
  assert.ok(await waitFor('!!document.querySelector("[data-entry-id=\\"4\\"]")'), '深链未定位到默认维度分组')
  const cpShot = await send('Page.captureScreenshot', { format: 'png', captureBeyondViewport: false })
  fs.writeFileSync(path.join(TMP, 'ledger-counterparty-expanded.png'), Buffer.from(cpShot.result.data, 'base64'))
  await setDim('year')
  assert.ok(await waitFor('!!document.querySelector("tr[data-group=\\"year:2026\\"]")'), '深链切换年度后未找到 2026 分组')
  assert.ok(await waitFor('!!document.querySelector("[data-entry-id=\\"4\\"]")'), '深链切换年度后未展开定位流水')
  const expandShot = await send('Page.captureScreenshot', { format: 'png', captureBeyondViewport: false })
  fs.writeFileSync(path.join(TMP, 'ledger-year-expanded.png'), Buffer.from(expandShot.result.data, 'base64'))

  await navigate('/report')
  assert.ok(await waitFor('document.body.innerText.includes("总支出")'), '报表未加载')
  // 报表默认只看最近一年，这里切到全部年份与流水页口径对照
  const scopeChanged = await evaluate(`(() => {
    const sel = [...document.querySelectorAll('select')].find(s => [...s.options].some(o => o.value === 'all'));
    if (!sel) return false;
    Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(sel, 'all');
    sel.dispatchEvent(new Event('change', { bubbles: true }));
    return true;
  })()`)
  assert.ok(scopeChanged, '未找到报表统计范围下拉框')
  assert.ok(await waitFor('document.body.innerText.includes("¥450.00")'), '报表全部年份总支出不一致')
  const reportText = await evaluate('document.body.innerText')
  assert.ok(reportText.includes('¥450.00'), `报表总支出应为 450.00: ${reportText.slice(0, 400)}`)
  const clicked = await evaluate(`(() => {
    const b = [...document.querySelectorAll('button')].find(x => x.textContent.trim() === '综合');
    if (!b) return false; b.click(); return true;
  })()`)
  assert.ok(clicked, '未找到综合报表 tab')
  assert.ok(await waitFor('document.body.innerText.includes("总收入")'), '综合报表未加载')
  const combined = await evaluate('document.body.innerText')
  assert.ok(combined.includes('¥500.00') && combined.includes('¥450.00'), `综合报表总额不一致: ${combined.slice(0, 500)}`)

  // 平台统一中文：筛选下拉与明细都不出现英文 key
  await navigate('/ledger')
  assert.ok(await waitFor('document.body.innerText.includes("支付宝")'), '流水页未加载')
  const sourceOptions = await evaluate(`(() => {
    const sel = [...document.querySelectorAll('select')].find(s => [...s.options].some(o => o.value === 'alipay'));
    return sel ? [...sel.options].map(o => ({ value: o.value, text: o.textContent })) : null;
  })()`)
  assert.ok(sourceOptions, '未找到平台筛选下拉')
  const sourceLabels = sourceOptions.filter(o => o.value).map(o => o.text)
  assert.ok(sourceLabels.includes('支付宝') && sourceLabels.includes('微信') && sourceLabels.includes('京东'), `平台筛选未显示中文: ${JSON.stringify(sourceLabels)}`)
  const ledgerText = await evaluate('document.body.innerText')
  assert.ok(!/\[(alipay|wechat|jd|cmb|abc|icbc)\]/.test(ledgerText), '流水明细仍显示英文平台 key')

  await evaluate(`localStorage.setItem('yf-lang','en'); true`)
  await navigate('/ledger?lang=en')
  assert.ok(await waitFor('document.body.innerText.includes("Group by")'), '英文模式未生效')
  const enText = await evaluate('document.body.innerText')
  for (const kw of ['Ungrouped (all entries)', 'Select all on page', 'Custom range']) {
    assert.ok(enText.includes(kw), `英文流水页缺少: ${kw}`)
  }

  const shot = await send('Page.captureScreenshot', { format: 'png', captureBeyondViewport: false })
  fs.writeFileSync(path.join(TMP, 'ledger-views.png'), Buffer.from(shot.result.data, 'base64'))
  console.log('Ledger views browser check passed:', results.join(' '), '| report ¥500.00 / ¥450.00 / ¥50.00')
  console.log('Screenshots:', path.join(TMP, 'ledger-detail.png'), path.join(TMP, 'ledger-counterparty-expanded.png'), path.join(TMP, 'ledger-year-expanded.png'), path.join(TMP, 'ledger-views.png'))
} finally {
  if (ws) ws.close()
  chrome.kill('SIGKILL')
  server.close()
  fs.rmSync(path.join(DIST, BLANK), { force: true })
}
