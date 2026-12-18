import assert from 'node:assert/strict'
import { build } from 'esbuild'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const tmp = mkdtempSync(path.join(tmpdir(), 'flow-analyzer-seedfallback-'))

try {
  const out = path.join(tmp, 'taxonomy.cjs')
  await build({
    entryPoints: [path.join(root, 'src/core/taxonomy.ts')],
    outfile: out,
    bundle: true,
    platform: 'node',
    format: 'cjs',
    target: 'node20',
    logLevel: 'silent',
  })
  const { loadSeeds } = require(out)

  const realFetch = globalThis.fetch
  // 模拟静态托管 / Vite 的 SPA 回退：缺失路径统一返回 index.html（200 + text/html）。
  // 系统 keywords.json 存在且合法；所有 *.user.json 与 settlements.json 缺失→HTML。
  globalThis.fetch = async (url) => {
    if (url === '/seeds/keywords.json') {
      return { status: 200, ok: true, text: async () => JSON.stringify({ 日常购物: { 未分类: ['超市'] } }) }
    }
    return { status: 200, ok: true, text: async () => '<!doctype html><html><body>app</body></html>' }
  }
  try {
    // 关键：不再抛 Unexpected token '<'
    const seeds = await loadSeeds()
    assert.deepEqual(seeds.keywords, { 日常购物: { 未分类: ['超市'] } }, '合法 JSON 仍正常解析')
    assert.deepEqual([...seeds.channels], [], 'HTML 回退按未提供处理')
    assert.deepEqual(seeds.whitelist, [], 'HTML 回退按未提供处理')
    assert.deepEqual(seeds.settlement, { consumeRepay: [], assetTransfer: [], keep: [] }, 'HTML 回退按未提供处理，资金动作词库为空')
  } finally {
    globalThis.fetch = realFetch
  }

  console.log('Seed fallback tests passed: HTML 回退按未提供处理，不再抛 Unexpected token')
} finally {
  rmSync(tmp, { recursive: true, force: true })
}
