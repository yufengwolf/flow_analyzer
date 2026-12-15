// sql.js + IndexedDB 封装 —— 单例 db 连接
// sql.js 的 JS + WASM 都放在 public/sql/，运行时动态加载

import { openDB } from 'idb'
import { computeFingerprint } from './parsers/shared/fingerprint'
import { adapterOf } from './parsers/registry'

const DB_NAME = 'flow-analyzer'
const DB_STORE = 'sqlite-file'
const DB_KEY = 'main'

interface SqlJsStatic {
  Database: new (data?: Uint8Array) => any
}

export interface FlowDB {
  db: any
  exec(sql: string, params?: any[]): any[]
  run(sql: string, params?: any[]): void
  insert(sql: string, params?: any[]): number
  save(): Promise<void>
}

let _instance: FlowDB | null = null
let _initPromise: Promise<FlowDB> | null = null

// ===== IndexedDB 层 =====
async function loadFromIndexedDB(): Promise<Uint8Array | null> {
  const idb = openDB(DB_NAME, 1, {
    upgrade(db) {
      if (!db.objectStoreNames.contains(DB_STORE)) db.createObjectStore(DB_STORE)
    },
  })
  return (await idb).get(DB_STORE, DB_KEY) ?? null
}

async function saveToIndexedDB(data: Uint8Array): Promise<void> {
  const idb = openDB(DB_NAME, 1, {
    upgrade(db) {
      if (!db.objectStoreNames.contains(DB_STORE)) db.createObjectStore(DB_STORE)
    },
  })
  await (await idb).put(DB_STORE, data, DB_KEY)
}

// ===== 指纹升级：直接覆盖，不做兼容双写 =====
const FINGERPRINT_ALG = 'fingerprint-v3'

/** 旧行没有 __account_scope：银行行从原始字段还原，表格行保持空（行为不变） */
function legacyAccountScope(raw: Record<string, unknown>, source: string): string {
  if (adapterOf(source)?.family !== 'bank') return ''
  const s = (v: unknown) => String(v ?? '').trim()
  const holder = s(raw['户名'])
  const account = s(raw['卡号']) || s(raw['账户']) || s(raw['账号'])
  return holder || account ? `${holder}|${account}` : ''
}

function reindexFingerprints(flow: FlowDB): void {
  const meta = flow.exec("SELECT value FROM app_meta WHERE key = 'fingerprint_alg'") as { value: string }[]
  if (meta[0]?.value === FINGERPRINT_ALG) return

  flow.run('BEGIN TRANSACTION')
  try {
    const rows = flow.exec(
      'SELECT id, source, order_id, occurred_at, amount, counterparty, description, raw_json FROM ledger_entries ORDER BY id',
    ) as any[]
    const seen = new Set<string>()
    for (const r of rows) {
      let raw: Record<string, unknown> = {}
      try {
        const parsed = JSON.parse(r.raw_json || '{}')
        if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) raw = parsed
      } catch { /* 坏数据按空 raw 处理 */ }
      let fp = computeFingerprint({
        source: r.source || '',
        order_id: r.order_id || '',
        occurred_at: r.occurred_at || '',
        amount: Number(r.amount) || 0,
        counterparty: r.counterparty || '',
        description: r.description || '',
        scope: String(raw.__account_scope ?? legacyAccountScope(raw, r.source || '')),
        raw_json: raw,
      }, adapterOf(r.source)?.fingerprintMode ?? 'auto')
      // 极端情况下同订单同内容重复行：用 id 后缀避免违反 UNIQUE，不追溯旧算法
      if (seen.has(fp)) fp = `${fp}#${r.id}`
      seen.add(fp)
      flow.run('UPDATE ledger_entries SET fingerprint = ? WHERE id = ?', [fp, r.id])
    }
    flow.run("INSERT OR REPLACE INTO app_meta(key, value) VALUES ('fingerprint_alg', ?)", [FINGERPRINT_ALG])
    flow.run('COMMIT')
  } catch (e) {
    try { flow.run('ROLLBACK') } catch { /* 事务可能已自动回滚 */ }
    throw e
  }
}

// ===== SQL 初始化 =====
function schema(): string {
  return `
    CREATE TABLE IF NOT EXISTS import_batches (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      filename TEXT NOT NULL,
      source TEXT DEFAULT '',
      owner TEXT DEFAULT '',
      created_at TEXT NOT NULL,
      row_count INTEGER DEFAULT 0,
      inserted INTEGER DEFAULT 0,
      skipped INTEGER DEFAULT 0
    );
    CREATE TABLE IF NOT EXISTS ledger_entries (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      occurred_at TEXT NOT NULL,
      amount REAL NOT NULL,
      direction TEXT NOT NULL,
      source TEXT NOT NULL,
      counterparty TEXT DEFAULT '',
      description TEXT DEFAULT '',
      raw_category TEXT DEFAULT '',
      category TEXT DEFAULT '',
      subcategory TEXT DEFAULT '',
      owner TEXT DEFAULT '',
      payment_method TEXT DEFAULT '',
      status TEXT DEFAULT '',
      order_id TEXT DEFAULT '',
      fingerprint TEXT NOT NULL UNIQUE,
      import_batch_id INTEGER REFERENCES import_batches(id),
      raw_json TEXT DEFAULT '{}'
    );
    CREATE INDEX IF NOT EXISTS idx_ledger_owner    ON ledger_entries(owner);
    CREATE INDEX IF NOT EXISTS idx_ledger_category ON ledger_entries(category);
    CREATE INDEX IF NOT EXISTS idx_ledger_occurred ON ledger_entries(occurred_at);
    CREATE INDEX IF NOT EXISTS idx_ledger_dir      ON ledger_entries(direction);
    CREATE TABLE IF NOT EXISTS categories (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT UNIQUE NOT NULL,
      sort INTEGER DEFAULT 0,
      origin TEXT DEFAULT 'system'
    );
    CREATE TABLE IF NOT EXISTS subcategories (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      primary_name TEXT NOT NULL,
      name TEXT NOT NULL,
      sort INTEGER DEFAULT 0,
      origin TEXT DEFAULT 'system',
      UNIQUE(primary_name, name)
    );
    CREATE TABLE IF NOT EXISTS category_keywords (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      category TEXT NOT NULL,
      word TEXT NOT NULL,
      origin TEXT DEFAULT 'system',
      sort INTEGER DEFAULT 0
    );
    CREATE TABLE IF NOT EXISTS family_accounts (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT UNIQUE NOT NULL
    );
    -- 处理台账：被改过 / 忽略 / 人工标记的流水都留痕，方便回溯真实收支
    CREATE TABLE IF NOT EXISTS change_log (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      created_at TEXT NOT NULL,
      action TEXT NOT NULL,
      entry_id INTEGER,
      counterparty TEXT DEFAULT '',
      occurred_at TEXT DEFAULT '',
      amount REAL,
      direction_before TEXT DEFAULT '',
      direction_after TEXT DEFAULT '',
      amount_before REAL,
      amount_after REAL,
      category_before TEXT DEFAULT '',
      category_after TEXT DEFAULT '',
      subcategory_before TEXT DEFAULT '',
      subcategory_after TEXT DEFAULT '',
      reason TEXT DEFAULT '',
      detail TEXT DEFAULT ''
    );
    CREATE INDEX IF NOT EXISTS idx_change_action ON change_log(action);
    CREATE INDEX IF NOT EXISTS idx_change_entry  ON change_log(entry_id);
    CREATE TABLE IF NOT EXISTS app_meta (
      key TEXT PRIMARY KEY,
      value TEXT
    );
  `
}

// 等待 index.html 里的 <script src="/sql/sql-wasm.js"> 加载完成
// sql.js 是 UMD，加载后会挂 window.initSqlJs
async function loadSqlJs(): Promise<(opt: any) => Promise<SqlJsStatic>> {
  // 最多等 30s
  for (let i = 0; i < 300; i++) {
    const fn = (globalThis as any).initSqlJs
    if (typeof fn === 'function') return fn
    await new Promise(r => setTimeout(r, 100))
  }
  throw new Error('sql.js 加载超时：请检查 /sql/sql-wasm.js 是否可访问')
}

export async function getDB(): Promise<FlowDB> {
  if (_instance) return _instance
  if (_initPromise) return _initPromise

  _initPromise = (async () => {
    const initSqlJs = await loadSqlJs()
    const SQL = await initSqlJs({
      locateFile: (f: string) => `/sql/${f}`,
    })

    const saved = await loadFromIndexedDB()
    const db = saved ? new SQL.Database(saved) : new SQL.Database()

    db.run(schema())

    const flowDB: FlowDB = {
      db,
      exec(sql: string, params?: any[]) {
        const safe = (params ?? []).map(v => (v === undefined ? null : v))
        const stmt = db.prepare(sql)
        if (safe.length) stmt.bind(safe)
        const rows: any[] = []
        while (stmt.step()) rows.push(stmt.getAsObject())
        stmt.free()
        return rows
      },
      run(sql: string, params?: any[]) {
        const safe = (params ?? []).map(v => (v === undefined ? null : v))
        db.run(sql, safe)
      },
      insert(sql: string, params?: any[]): number {
        const safe = (params ?? []).map(v => (v === undefined ? null : v))
        db.run(sql, safe)
        // sql.js 原生 db.exec() 返回 {columns, values} 不是对象数组
        // 必须用 stmt.getAsObject() 才能拿到 {id: 1} 格式
        const stmt = db.prepare('SELECT last_insert_rowid() as id')
        stmt.step()
        const r = stmt.getAsObject()
        stmt.free()
        return Number(r.id ?? 0)
      },
      async save() {
        const data = db.export()
        await saveToIndexedDB(data)
      },
    }

    reindexFingerprints(flowDB)
    _instance = flowDB
    return flowDB
  })()

  return _initPromise
}

// ===== 数据库快照（跨设备迁移）=====

export interface DatabaseInfo {
  entries: number
  batches: number
  categories: number
  subcategories: number
  keywords: number
  familyAccounts: number
  size: number
}

const REQUIRED_TABLES = [
  'ledger_entries', 'import_batches', 'categories',
  'subcategories', 'category_keywords', 'family_accounts', 'app_meta',
]

/** 校验一组字节是不是本应用可用的 SQLite 数据库，并 read出摘要 */
export async function inspectDatabaseBytes(bytes: Uint8Array): Promise<DatabaseInfo> {
  if (!(bytes instanceof Uint8Array) || bytes.length === 0) throw new Error('数据库文件为空')
  const initSqlJs = await loadSqlJs()
  const SQL = await initSqlJs({ locateFile: (f: string) => `/sql/${f}` })
  let db: any = null
  try {
    db = new SQL.Database(bytes)
    const tableRows = db.exec("SELECT name FROM sqlite_master WHERE type='table'")[0]?.values ?? []
    const names = new Set(tableRows.map((r: any[]) => String(r[0])))
    const missing = REQUIRED_TABLES.filter(name => !names.has(name))
    if (missing.length) throw new Error(`不是本应用的数据库，缺少表：${missing.join('、')}`)
    const check = db.exec('PRAGMA integrity_check')?.[0]?.values?.[0]?.[0]
    if (check !== 'ok') throw new Error(`数据库完整性检查失败：${check ?? '未知错误'}`)
    const count = (table: string) =>
      Number(db.exec(`SELECT COUNT(*) FROM ${table}`)?.[0]?.values?.[0]?.[0] ?? 0)
    return {
      entries: count('ledger_entries'),
      batches: count('import_batches'),
      categories: count('categories'),
      subcategories: count('subcategories'),
      keywords: count('category_keywords'),
      familyAccounts: count('family_accounts'),
      size: bytes.length,
    }
  } finally {
    try { db?.close() } catch { /* 已关闭 */ }
  }
}

/** 用一组已校验的 SQLite 字节整体替换本地数据库；页面随后刷新即可生效 */
export async function replaceDatabase(bytes: Uint8Array): Promise<DatabaseInfo> {
  const info = await inspectDatabaseBytes(bytes)
  await saveToIndexedDB(bytes)
  return info
}

/** 彻底清空本机数据：关掉单例连接、删除 IndexedDB，随后由调用方刷新重建 */
export async function resetAllData(): Promise<void> {
  if (_instance) {
    try { _instance.db.close() } catch { /* 已关闭 */ }
    _instance = null
  }
  _initPromise = null
  await new Promise<void>((resolve, reject) => {
    const req = indexedDB.deleteDatabase(DB_NAME)
    req.onsuccess = () => resolve()
    req.onerror = () => reject(req.error ?? new Error('删除本地数据失败'))
    req.onblocked = () => resolve() // 其他标签页仍连着，刷新后由它们释放
  })
}
