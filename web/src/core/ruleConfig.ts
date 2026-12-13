// 分类规则配置的导出 / 校验导入
// 导出内容：一级分类、二级分类、关键词、家庭名单（全量，含 origin / sort，便于原样搬到另一台设备）
// 导入策略：先逐字段校验，任何错误都不写库；校验通过后在一个事务里整体替换，再重算历史流水。

import { getDB } from './storage'
import { RESERVED_SECONDARY, UNCATEGORIZED } from './constants'
import { stripWeakKeyword, reclassifyAll } from './classify'
import { listCategories, listSubcategories } from './categories'
import { listKeywords, listFamilyAccounts } from './ledger'

export const RULE_CONFIG_APP = 'flow-analyzer'
export const RULE_CONFIG_KIND = 'rule-config'
export const RULE_CONFIG_VERSION = 1

export interface RuleCategory {
  name: string
  sort: number
  origin: 'system' | 'user'
}
export interface RuleSubcategory {
  primary_name: string
  name: string
  sort: number
  origin: 'system' | 'user'
}
export interface RuleKeyword {
  category: string
  word: string
  sort: number
  origin: 'system' | 'user'
}
export interface RuleConfigData {
  categories: RuleCategory[]
  subcategories: RuleSubcategory[]
  keywords: RuleKeyword[]
  family_accounts: string[]
}
export interface RuleConfigFile {
  app: string
  kind: string
  version: number
  exported_at: string
  config: RuleConfigData
}
export interface ValidationResult {
  ok: boolean
  errors: string[]
  value?: RuleConfigData
}
export interface ImportRuleResult {
  categories: number
  subcategories: number
  keywords: number
  familyAccounts: number
  reclassified: number
}

const isObject = (v: unknown): v is Record<string, unknown> =>
  v !== null && typeof v === 'object' && !Array.isArray(v)

function readSort(v: unknown, path: string, fallback: number, errors: string[]): number {
  if (v === undefined || v === null) return fallback
  if (typeof v !== 'number' || !Number.isInteger(v) || v < 0) {
    errors.push(`${path}.sort：必须是非负整数`)
    return fallback
  }
  return v
}

function readOrigin(v: unknown, path: string, errors: string[]): 'system' | 'user' {
  if (v === undefined || v === null) return 'user'
  if (v !== 'system' && v !== 'user') {
    errors.push(`${path}.origin：只能是 "system" 或 "user"`)
    return 'user'
  }
  return v
}

function readName(v: unknown, path: string, errors: string[]): string {
  if (typeof v !== 'string' || !v.trim()) {
    errors.push(`${path}：必须是非空字符串`)
    return ''
  }
  return v.trim()
}

/** 从当前数据库导出全量规则配置 */
export async function exportRuleConfig(): Promise<RuleConfigFile> {
  const db = await getDB()
  const [cats, keywords, families] = await Promise.all([
    listCategories(),
    listKeywords(),
    listFamilyAccounts(),
  ])
  // 二级分类分散在各一级下，一次查全
  const subs = db.exec('SELECT primary_name, name, sort, origin FROM subcategories ORDER BY primary_name, sort, id') as {
    primary_name: string; name: string; sort: number; origin: string
  }[]

  return {
    app: RULE_CONFIG_APP,
    kind: RULE_CONFIG_KIND,
    version: RULE_CONFIG_VERSION,
    exported_at: new Date().toISOString(),
    config: {
      categories: cats.map(c => ({
        name: c.name,
        sort: Number(c.sort) || 0,
        origin: c.origin === 'system' ? 'system' : 'user',
      })),
      subcategories: subs.map(s => ({
        primary_name: s.primary_name,
        name: s.name,
        sort: Number(s.sort) || 0,
        origin: s.origin === 'system' ? 'system' : 'user',
      })),
      keywords: keywords.map(k => {
        const path = k.category || UNCATEGORIZED
        return {
          category: path.includes('/') ? path : `${path}/${RESERVED_SECONDARY}`,
          word: k.word,
          sort: Number(k.sort) || 0,
          origin: k.origin === 'system' ? 'system' : 'user',
        }
      }),
      family_accounts: families.map(f => f.name).filter(Boolean),
    },
  }
}

/**
 * 校验导入文件，返回规范化后的配置。
 * 错误路径直接写到数组项，例如 config.keywords[12].word，便于用户定位。
 */
export function validateRuleConfig(input: unknown): ValidationResult {
  const errors: string[] = []
  if (!isObject(input)) return { ok: false, errors: ['文件根节点：必须是 JSON 对象'] }
  if (input.app !== RULE_CONFIG_APP) errors.push(`app：应为 "${RULE_CONFIG_APP}"`)
  if (input.kind !== RULE_CONFIG_KIND) errors.push(`kind：应为 "${RULE_CONFIG_KIND}"`)
  if (input.version !== RULE_CONFIG_VERSION) errors.push(`version：应为 ${RULE_CONFIG_VERSION}`)
  if (!isObject(input.config)) {
    errors.push('config：必须是对象')
    return { ok: false, errors }
  }
  const cfg = input.config
  let arraysOk = true
  for (const key of ['categories', 'subcategories', 'keywords', 'family_accounts'] as const) {
    if (!Array.isArray(cfg[key])) { errors.push(`config.${key}：必须是数组`); arraysOk = false }
  }
  // 头部字段（app/kind/version）错了也继续检查明细，一次性列出所有问题
  if (!arraysOk) return { ok: false, errors }

  // 一级分类
  const categoryNames = new Set<string>()
  const categories: RuleCategory[] = []
  ;(cfg.categories as unknown[]).forEach((item, i) => {
    const path = `config.categories[${i}]`
    if (!isObject(item)) { errors.push(`${path}：必须是对象`); return }
    const name = readName(item.name, `${path}.name`, errors)
    if (name && (name.includes('/') || name === RESERVED_SECONDARY || name === 'ignore')) {
      errors.push(`${path}.name：不能包含 "/"，也不能是「${RESERVED_SECONDARY}」或 "ignore"`)
    } else if (name) {
      if (categoryNames.has(name)) errors.push(`${path}.name：一级分类「${name}」重复`)
      categoryNames.add(name)
    }
    categories.push({
      name,
      sort: readSort(item.sort, path, i, errors),
      origin: readOrigin(item.origin, path, errors),
    })
  })
  if (categories.length === 0) errors.push('config.categories：至少需要 1 个一级分类')

  // 二级分类
  const subNames = new Set<string>()
  const subcategories: RuleSubcategory[] = []
  ;(cfg.subcategories as unknown[]).forEach((item, i) => {
    const path = `config.subcategories[${i}]`
    if (!isObject(item)) { errors.push(`${path}：必须是对象`); return }
    const primary = readName(item.primary_name, `${path}.primary_name`, errors)
    if (primary && !categoryNames.has(primary)) {
      errors.push(`${path}.primary_name：一级分类「${primary}」不存在`)
    }
    const name = readName(item.name, `${path}.name`, errors)
    if (name && (name.includes('/') || name === RESERVED_SECONDARY)) {
      errors.push(`${path}.name：不能包含 "/"，也不能是保留名「${RESERVED_SECONDARY}」`)
    }
    const key = `${primary}/${name}`
    if (name && subNames.has(key)) errors.push(`${path}：二级分类「${key}」重复`)
    subNames.add(key)
    subcategories.push({
      primary_name: primary,
      name,
      sort: readSort(item.sort, path, i, errors),
      origin: readOrigin(item.origin, path, errors),
    })
  })

  // 关键词
  const keywordKeys = new Set<string>()
  const keywords: RuleKeyword[] = []
  ;(cfg.keywords as unknown[]).forEach((item, i) => {
    const path = `config.keywords[${i}]`
    if (!isObject(item)) { errors.push(`${path}：必须是对象`); return }
    const rawPath = readName(item.category, `${path}.category`, errors)
    let primary = ''
    let secondary = RESERVED_SECONDARY
    if (rawPath) {
      const slash = rawPath.indexOf('/')
      primary = slash >= 0 ? rawPath.slice(0, slash) : rawPath
      secondary = slash >= 0 ? (rawPath.slice(slash + 1) || RESERVED_SECONDARY) : RESERVED_SECONDARY
      if (!categoryNames.has(primary)) {
        errors.push(`${path}.category：一级分类「${primary}」不存在`)
      } else if (secondary !== RESERVED_SECONDARY && !subNames.has(`${primary}/${secondary}`)) {
        errors.push(`${path}.category：二级分类「${primary}/${secondary}」不存在`)
      }
    }
    const word = readName(item.word, `${path}.word`, errors)
    if (word && !stripWeakKeyword(word)) {
      errors.push(`${path}.word：去掉「~」兜底前缀后不能为空`)
    }
    const key = `${rawPath}\u0000${word}`
    if (word && keywordKeys.has(key)) errors.push(`${path}：关键词「${word}」在 ${rawPath} 下重复`)
    keywordKeys.add(key)
    keywords.push({
      category: rawPath ? `${primary}/${secondary}` : '',
      word,
      sort: readSort(item.sort, path, i, errors),
      origin: readOrigin(item.origin, path, errors),
    })
  })

  // 家庭名单
  const familySet = new Set<string>()
  const familyAccounts: string[] = []
  ;(cfg.family_accounts as unknown[]).forEach((item, i) => {
    const name = readName(item, `config.family_accounts[${i}]`, errors)
    if (!name) return
    if (familySet.has(name)) errors.push(`config.family_accounts[${i}]：「${name}」重复`)
    familySet.add(name)
    familyAccounts.push(name)
  })

  if (errors.length) return { ok: false, errors }
  return {
    ok: true,
    errors: [],
    value: { categories, subcategories, keywords, family_accounts: familyAccounts },
  }
}

/** 校验并整体应用配置；返回 null 表示校验失败（errors 里有具体位置） */
export async function importRuleConfig(input: unknown): Promise<{ result?: ImportRuleResult; errors: string[] }> {
  const check = validateRuleConfig(input)
  if (!check.ok || !check.value) return { errors: check.errors }
  const cfg = check.value

  const db = await getDB()
  db.run('BEGIN TRANSACTION')
  try {
    db.run('DELETE FROM categories')
    db.run('DELETE FROM subcategories')
    db.run('DELETE FROM category_keywords')
    db.run('DELETE FROM family_accounts')

    cfg.categories.forEach(c => {
      db.run('INSERT INTO categories(name, sort, origin) VALUES (?, ?, ?)', [c.name, c.sort, c.origin])
    })
    cfg.subcategories.forEach(s => {
      db.run('INSERT INTO subcategories(primary_name, name, sort, origin) VALUES (?, ?, ?, ?)',
        [s.primary_name, s.name, s.sort, s.origin])
    })
    cfg.keywords.forEach(k => {
      db.run('INSERT INTO category_keywords(category, word, origin, sort) VALUES (?, ?, ?, ?)',
        [k.category, k.word, k.origin, k.sort])
    })
    cfg.family_accounts.forEach(name => {
      db.run('INSERT INTO family_accounts(name) VALUES (?)', [name])
    })
    db.run('COMMIT')
  } catch (e: any) {
    try { db.run('ROLLBACK') } catch { /* 事务可能已自动回滚 */ }
    return { errors: [`写入数据库失败：${String(e?.message ?? e)}`] }
  }
  await db.save()

  const reclass = await reclassifyAll()
  return {
    errors: [],
    result: {
      categories: cfg.categories.length,
      subcategories: cfg.subcategories.length,
      keywords: cfg.keywords.length,
      familyAccounts: cfg.family_accounts.length,
      reclassified: reclass.updated,
    },
  }
}
