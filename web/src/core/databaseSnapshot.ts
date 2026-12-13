// 数据库快照文件：一个 JSON 装下整个 SQLite 数据库，方便从电脑搬到手机
// 兼容早期「下载备份」生成的 JSON（app + version + exported_at + data_b64，无 kind 字段）

export const SNAPSHOT_APP = 'flow-analyzer'
export const SNAPSHOT_KIND = 'database-snapshot'
export const SNAPSHOT_VERSION = 1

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

export interface ParsedSnapshot {
  bytes: Uint8Array
  exportedAt?: string
  legacy: boolean
}

/** 解析快照 JSON；失败时抛出可直接展示给用户的中文错误 */
export function parseSnapshot(text: string): ParsedSnapshot {
  let json: any
  try {
    json = JSON.parse(text)
  } catch (e: any) {
    throw new Error(`JSON 解析失败：${String(e?.message ?? e)}`)
  }
  if (!json || typeof json !== 'object' || Array.isArray(json)) {
    throw new Error('快照文件根节点必须是 JSON 对象')
  }
  if (json.app !== SNAPSHOT_APP) {
    throw new Error(`不是本应用的快照：app 应为 "${SNAPSHOT_APP}"`)
  }
  if (json.version !== SNAPSHOT_VERSION) {
    throw new Error(`快照版本不支持：version 应为 ${SNAPSHOT_VERSION}`)
  }
  const legacy = json.kind === undefined
  if (!legacy && json.kind !== SNAPSHOT_KIND) {
    throw new Error(`快照类型不对：kind 应为 "${SNAPSHOT_KIND}"`)
  }
  if (typeof json.data_b64 !== 'string' || !json.data_b64.trim()) {
    throw new Error('快照缺少 data_b64 字段（如果是 SQLite 文件，请直接选择 .sqlite 文件导入）')
  }
  let bytes: Uint8Array
  try {
    bytes = b64ToUint8(json.data_b64)
  } catch (e: any) {
    throw new Error(`快照里的 data_b64 不是有效 Base64：${String(e?.message ?? e)}`)
  }
  return { bytes, exportedAt: typeof json.exported_at === 'string' ? json.exported_at : undefined, legacy }
}
