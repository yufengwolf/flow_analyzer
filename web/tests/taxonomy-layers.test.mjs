import assert from 'node:assert/strict'
import { build } from 'esbuild'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const tmp = mkdtempSync(path.join(tmpdir(), 'flow-analyzer-taxonomy-'))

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
  const { normalizeKeywordTree, mergeKeywordTrees, flattenKeywordTree } = require(out)

  const system = normalizeKeywordTree({
    日常购物: { 未分类: ['超市', '便利蜂'] },
    收入所得: ['工资'],
  })
  const user = normalizeKeywordTree({
    日常购物: { 常用商户: ['我的店', '超市'] },
    我的分类: { 未分类: ['专属词'] },
  })
  const systemBefore = JSON.stringify(system)

  const merged = mergeKeywordTrees(system, user)

  // 系统基线不被改写
  assert.equal(JSON.stringify(system), systemBefore, '合并不能改写系统级树')
  assert.deepEqual(Object.keys(system), ['日常购物', '收入所得'])

  // 用户新增分类追加在系统之后，已有分类的路径/词合并
  assert.deepEqual(Object.keys(merged), ['日常购物', '收入所得', '我的分类'])
  assert.deepEqual(merged['日常购物']['未分类'], ['超市', '便利蜂'])
  // 同一路径内重复词只保留一份；跨二级路径允许复用同一词（用户词优先级更高）
  assert.deepEqual(merged['日常购物']['常用商户'], ['我的店', '超市'])
  assert.equal(merged['日常购物']['未分类'].filter(w => w === '超市').length, 1)
  assert.deepEqual(merged['我的分类']['未分类'], ['专属词'])

  // 展开后系统词仍是 system，用户词是 user；弱词前缀原样保留
  const rows = [
    ...flattenKeywordTree(system, 'system'),
    ...flattenKeywordTree(user, 'user'),
  ]
  assert.ok(rows.some(r => r.category === '日常购物/未分类' && r.word === '超市' && r.origin === 'system'))
  assert.ok(rows.some(r => r.category === '我的分类/未分类' && r.word === '专属词' && r.origin === 'user'))
  const weak = flattenKeywordTree(normalizeKeywordTree({ 人情往来: ['~转账'] }), 'system')
  assert.equal(weak[0].word, '~转账', '弱词前缀必须原样保留')

  console.log('Taxonomy layering tests passed: system immutable, user merged, weak words preserved')
} finally {
  rmSync(tmp, { recursive: true, force: true })
}
