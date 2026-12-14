// 账单数据文件：ZIP 压缩包（manifest.json + 原始 SQLite），比 JSON+Base64 更小
import JSZip from 'jszip'

export const SNAPSHOT_APP = 'flow-analyzer'
export const SNAPSHOT_KIND = 'database-snapshot'
export const SNAPSHOT_VERSION = 1

const MANIFEST_FILE = 'manifest.json'
const DATA_FILE = 'database.sqlite'

export function uint8ToB64(u: Uint8Array): string {
  let s = ''
  const chunk = 0x8000
  for (let i = 0; i < u.length; i += chunk) {
    s += String.fromCharCode(...u.subarray(i, i + chunk))
  }
  return btoa(s)
}

export function b64ToUint8(input: string): Uint8Array {
  const clean = input.replace(/\s+/g, '')
  if (!clean) throw new Error('data_b64 为空')
  const bin = atob(clean)
  const out = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i)
  return out
}

/** 旧 JSON 格式：一个 JSON 装下整个 SQLite 数据库（仍可导入） */
export function buildSnapshot(bytes: Uint8Array, summary: Record<string, number>): Record<string, unknown> {
  return {
    app: SNAPSHOT_APP,
    kind: SNAPSHOT_KIND,
    version: SNAPSHOT_VERSION,
    exported_at: new Date().toISOString(),
    summary,
    data_b64: uint8ToB64(bytes),
  }
}

/** 新 ZIP 格式：原始 SQLite 直接入包，无 Base64 膨胀 */
export async function buildSnapshotZip(bytes: Uint8Array, summary: Record<string, number>): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file(MANIFEST_FILE, JSON.stringify({
    app: SNAPSHOT_APP,
    kind: SNAPSHOT_KIND,
    version: SNAPSHOT_VERSION,
    exported_at: new Date().toISOString(),
    summary,
    data_file: DATA_FILE,
  }, null, 2))
  zip.file(DATA_FILE, bytes, { binary: true, compression: 'DEFLATE', compressionOptions: { level: 9 } })
  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 9 },
  })
}

export interface ParsedSnapshot {
  bytes: Uint8Array
  exportedAt?: string
}

function validateHeader(json: any): void {
  if (!json || typeof json !== 'object' || Array.isArray(json)) {
    throw new Error('快照文件根节点必须是 JSON 对象')
  }
  if (json.app !== SNAPSHOT_APP) {
    throw new Error(`不是本应用的快照：app 应为 "${SNAPSHOT_APP}"`)
  }
  if (json.version !== SNAPSHOT_VERSION) {
    throw new Error(`快照版本不支持：version 应为 ${SNAPSHOT_VERSION}`)
  }
  if (json.kind !== SNAPSHOT_KIND) {
    throw new Error(`账单数据类型不对：kind 应为 "${SNAPSHOT_KIND}"`)
  }
}

/** 解析旧 JSON 快照；失败时抛出可直接展示给用户的中文错误 */
export function parseSnapshot(text: string): ParsedSnapshot {
  let json: any
  try {
    json = JSON.parse(text)
  } catch (e: any) {
    throw new Error(`JSON 解析失败：${String(e?.message ?? e)}`)
  }
  validateHeader(json)
  if (typeof json.data_b64 !== 'string' || !json.data_b64.trim()) {
    throw new Error('账单数据缺少 data_b64 字段')
  }
  let bytes: Uint8Array
  try {
    bytes = b64ToUint8(json.data_b64)
  } catch (e: any) {
    throw new Error(`账单数据里的 data_b64 不是有效 Base64：${String(e?.message ?? e)}`)
  }
  return { bytes, exportedAt: typeof json.exported_at === 'string' ? json.exported_at : undefined }
}

/** 导入入口：ZIP 自动解压；旧 JSON 直接解析 */
export async function parseSnapshotFile(file: File): Promise<ParsedSnapshot> {
  const name = (file.name || '').toLowerCase()
  if (!name.endsWith('.zip')) {
    return parseSnapshot(await file.text())
  }

  let zip: JSZip
  try {
    zip = await JSZip.loadAsync(file)
  } catch (e: any) {
    throw new Error(`ZIP 解压失败：${String(e?.message ?? e)}`)
  }

  const manifestEntry = zip.file(MANIFEST_FILE)
    || Object.values(zip.files).find(f => !f.dir && /manifest\.json$/i.test(f.name))
  if (!manifestEntry) throw new Error('压缩包里缺少 manifest.json')

  let meta: any
  try {
    meta = JSON.parse(await manifestEntry.async('string'))
  } catch (e: any) {
    throw new Error(`压缩包里的 manifest.json 解析失败：${String(e?.message ?? e)}`)
  }
  validateHeader(meta)

  const dataName = typeof meta.data_file === 'string' && meta.data_file ? meta.data_file : DATA_FILE
  const dataEntry = zip.file(dataName) || zip.file(DATA_FILE)
  if (!dataEntry) throw new Error(`压缩包里缺少 ${DATA_FILE}`)

  const bytes = await dataEntry.async('uint8array')
  return { bytes, exportedAt: typeof meta.exported_at === 'string' ? meta.exported_at : undefined }
}
