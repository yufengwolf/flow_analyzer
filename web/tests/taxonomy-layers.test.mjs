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
  const { mergeKeywordTrees, mergeWhitelist } = require(out)

  const system = {
    日常购物: { 未分类: ['超市', '便利蜂'] },
    收入所得: { 未分类: ['工资'] },
  }
  const user = {
    日常购物: { 常用商户: ['我的店', '超市'] },
    我的分类: { 未分类: ['专属词'] },
  }
  const systemBefore = JSON.stringify(system)
  const userBefore = JSON.stringify(user)

  const merged = mergeKeywordTrees(system, user)

  // 入参不被改写
  assert.equal(JSON.stringify(system), systemBefore, '合并不能改写系统树')
  assert.equal(JSON.stringify(user), userBefore, '合并不能改写用户树')

  // 合成一棵树：用户新增一级追加在后，已有一级的路径 / 词合并，同路径词去重
  assert.deepEqual(Object.keys(merged), ['日常购物', '收入所得', '我的分类'])
  assert.deepEqual(merged['日常购物']['未分类'], ['超市', '便利蜂'])
  assert.deepEqual(merged['日常购物']['常用商户'], ['我的店', '超市'])
  assert.deepEqual(merged['我的分类']['未分类'], ['专属词'])

  // 兼容旧格式：一级直接是词数组
  const legacy = mergeKeywordTrees({ 人情往来: ['~转账'] }, { 人情往来: ['红包'] })
  assert.deepEqual(legacy['人情往来']['未分类'], ['~转账', '红包'], '旧格式词数组归一到未分类')

  // 白名单：系统在前、私有在后，去重去空，不改入参
  const sysWl = ['沈许燕', '爸爸']
  const userWl = ['我的另一张卡', '沈许燕', '  ']
  const mergedWl = mergeWhitelist(sysWl, userWl)
  assert.deepEqual(mergedWl, ['沈许燕', '爸爸', '我的另一张卡'])
  assert.deepEqual(sysWl, ['沈许燕', '爸爸'], '合并不能改写系统白名单')
  assert.deepEqual(userWl, ['我的另一张卡', '沈许燕', '  '], '合并不能改写用户白名单')
  assert.deepEqual(mergeWhitelist(null, undefined), [], '缺失种子文件返回空名单')

  console.log('Taxonomy merge tests passed: 单树合并、白名单合并、入参不变、旧格式兼容')
} finally {
  rmSync(tmp, { recursive: true, force: true })
}
