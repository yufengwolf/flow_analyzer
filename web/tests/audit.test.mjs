import assert from 'node:assert/strict'
import { build } from 'esbuild'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const tmp = mkdtempSync(path.join(tmpdir(), 'flow-analyzer-audit-'))

const fakeStorage = `
export function getDB() {
  const rows = globalThis.__ROWS__, logs = globalThis.__LOGS__
  const meaningful = l => l.action === 'delete' || l.action === 'batch_delete' || !(
    l.direction_before === l.direction_after
    && l.amount_before === l.amount_after
    && l.category_before === l.category_after
    && l.subcategory_before === l.subcategory_after
  )
  const valid = () => logs.filter(meaningful)
  return {
    exec(sql, params = []) {
      const s = String(sql)
      if (s.includes('COUNT(*) AS c FROM (')) {
        const n = s.includes('GROUP BY counterparty')
          ? new Set(valid().map(l => l.counterparty)).size
          : valid().length
        return [{ c: n }]
      }
      if (s.includes('GROUP BY action')) {
        const m = new Map()
        for (const l of valid()) m.set(l.action, (m.get(l.action) || 0) + 1)
        return [...m.entries()].map(([action, c]) => ({ action, c }))
      }
      if (s.includes('GROUP BY counterparty')) {
        const m = new Map()
        for (const l of valid()) {
          const cp = l.counterparty
          const g = m.get(cp) || { counterparty: cp, count: 0, entries: new Set(), last_time: '', last_entry_time: '', manual: 0, refund: 0, family: 0, deletes: 0, actions: new Set() }
          g.count++
          if (l.entry_id != null) g.entries.add(l.entry_id)
          g.last_time = g.last_time > l.created_at ? g.last_time : l.created_at
          g.last_entry_time = g.last_entry_time > l.occurred_at ? g.last_entry_time : l.occurred_at
          if (String(l.action).startsWith('manual_')) g.manual++
          if (String(l.action).startsWith('refund_')) g.refund++
          if (l.action === 'family_ignore') g.family++
          if (l.action === 'delete' || l.action === 'batch_delete') g.deletes++
          g.actions.add(l.action)
          m.set(cp, g)
        }
        return [...m.values()].map(g => ({ ...g, entries: g.entries.size, actions: [...g.actions].join(',') }))
      }
      if (s.includes('COUNT(*)')) return [{ c: valid().length }]
      if (s.includes('FROM change_log') && s.includes('LIKE')) {
        return valid().filter(l => l.entry_id === params[0] && String(l.action).startsWith('manual_'))
      }
      if (s.includes('FROM change_log ORDER BY id DESC LIMIT 1')) {
        const v = valid()
        return v.length ? [v[v.length - 1]] : []
      }
      if (s.includes('FROM change_log')) {
        let out = valid()
        let i = 0
        if (s.includes('action = ?')) { const v = params[i++]; out = out.filter(l => l.action === v) }
        if (s.includes('entry_id = ?')) { const v = params[i++]; out = out.filter(l => l.entry_id === v) }
        if (s.includes('counterparty = ?')) { const v = params[i++]; out = out.filter(l => l.counterparty === v) }
        return out
      }
      if (s.includes('FROM ledger_entries WHERE id = ?')) return rows.filter(r => r.id === params[0])
      if (s.includes('FROM ledger_entries')) return rows
      return []
    },
    run(sql, params = []) {
      const s = String(sql)
      if (s.includes('INSERT INTO change_log')) {
        logs.push({
          id: logs.length + 1, created_at: params[0], action: params[1], entry_id: params[2],
          counterparty: params[3], occurred_at: params[4], amount: params[5],
          direction_before: params[6], direction_after: params[7],
          amount_before: params[8], amount_after: params[9],
          category_before: params[10], category_after: params[11],
          subcategory_before: params[12], subcategory_after: params[13],
          reason: params[14], detail: params[15],
        })
        return
      }
      if (s.includes('UPDATE ledger_entries')) {
        const row = rows.find(r => r.id === params[params.length - 1])
        if (!row) return
        if (s.includes('direction = ?, category = ?, subcategory = ?, raw_json = ?')) {
          [row.direction, row.category, row.subcategory, row.raw_json] = params.slice(0, 4)
        }
      }
    },
    async save() {},
  }
}
`

const row = (id, amount, direction = 'expense', category = '日常购物') => ({
  id, occurred_at: '2026-03-01 12:00:00', amount, direction, category,
  subcategory: '未分类', counterparty: '商家' + id, source: '支付宝',
  description: '', raw_category: '', owner: '本人', payment_method: '', status: '',
  order_id: '', fingerprint: 'fp' + id, import_batch_id: null, raw_json: '{}',
})

try {
  const fakePath = path.join(tmp, 'fake-storage.mjs')
  writeFileSync(fakePath, fakeStorage, 'utf8')
  const out = path.join(tmp, 'audit.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/audit.ts')],
    outfile: out, bundle: true, platform: 'node', format: 'cjs', target: 'node20', logLevel: 'silent',
    plugins: [{
      name: 'mock-storage',
      setup(b) {
        b.onResolve({ filter: /storage$/ }, args => {
          if (args.path === './storage' && args.importer.endsWith('audit.ts')) return { path: fakePath }
          return undefined
        })
      },
    }],
  })
  const { markEntry, restoreEntry, listChanges, listChangeGroups, countActions } = require(out)

  globalThis.__ROWS__ = [row(1, 300), row(2, 200, 'income', '收入所得')]
  globalThis.__LOGS__ = []

  const marked = await markEntry(1, 'neutral', '测试手动忽略')
  assert.equal(marked.action, 'manual_ignore')
  assert.equal(marked.direction_before, 'expense')
  assert.equal(marked.direction_after, 'neutral')
  assert.equal(globalThis.__ROWS__[0].direction, 'neutral')
  assert.equal(globalThis.__ROWS__[0].category, 'ignore')
  const mark = JSON.parse(globalThis.__ROWS__[0].raw_json).__manual_mark
  assert.equal(mark.direction, 'neutral')
  assert.equal(mark.reason, '测试手动忽略')

  const listed = await listChanges({ action: 'manual_ignore' })
  assert.equal(listed.total, 1)
  assert.equal(listed.rows[0].counterparty, '商家1')
  assert.equal((await countActions()).get('manual_ignore'), 1)
  const grouped = await listChangeGroups({})
  assert.equal(grouped.total, 1)
  assert.equal(grouped.groups[0].counterparty, '商家1')
  assert.equal(grouped.groups[0].count, 1)
  assert.equal(grouped.groups[0].entries, 1)
  assert.equal(grouped.groups[0].manual, 1)

  assert.equal(await restoreEntry(1), true)
  assert.equal(globalThis.__ROWS__[0].direction, 'expense')
  assert.equal(globalThis.__ROWS__[0].category, '日常购物')
  assert.equal(JSON.parse(globalThis.__ROWS__[0].raw_json).__manual_mark, undefined)
  assert.equal(globalThis.__LOGS__.length, 2)
  assert.equal(globalThis.__LOGS__[1].action, 'manual_restore')
  assert.equal(globalThis.__LOGS__[1].direction_before, 'neutral')
  assert.equal(globalThis.__LOGS__[1].direction_after, 'expense')

  // 本来就是 income → income：不算人工处理，不写台账
  assert.equal(await markEntry(2, 'income', '无变化'), null, '无变化不应写台账')
  assert.equal(globalThis.__LOGS__.length, 2)
  assert.equal(JSON.parse(globalThis.__ROWS__[1].raw_json).__manual_mark, undefined)

  // 老库里已有的 ignore → ignore 记录也不应在查询层显示
  globalThis.__LOGS__.push({
    id: 3, created_at: '2026-03-05 12:00:00', action: 'manual_ignore', entry_id: 99,
    counterparty: '幽灵商家', occurred_at: '2026-03-05 10:00:00', amount: 10,
    direction_before: 'neutral', direction_after: 'neutral',
    amount_before: 10, amount_after: 10,
    category_before: 'ignore', category_after: 'ignore',
    subcategory_before: '', subcategory_after: '', reason: '老数据', detail: '',
  })
  assert.equal((await listChanges({})).total, 2, '无变化的历史记录应被过滤')
  assert.equal((await countActions()).get('manual_ignore'), 1, '统计卡也不应计入无变化记录')
  assert.equal((await listChangeGroups({})).total, 1, '无变化记录不应生成分组')

  assert.equal(await markEntry(999, 'neutral'), null, '不存在的流水不应写台账')
  assert.equal(globalThis.__LOGS__.length, 3)

  console.log('Audit log tests passed: manual mark / restore / no-op skip / counterparty grouping')
} finally {
  rmSync(tmp, { recursive: true, force: true })
}
