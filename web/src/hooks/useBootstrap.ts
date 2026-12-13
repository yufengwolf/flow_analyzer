// 应用初始化 hook —— load sql.js → 打开 DB → ensureSeeded → 收集 owners

import { useEffect } from 'react'
import { getDB } from '@/core/storage'
import { ensureSeeded } from '@/core/seed'
import { useApp } from '@/store/app'

export function useBootstrap() {
  const { setDbReady, setDbError, setOwners } = useApp()

  useEffect(() => {
    let cancelled = false
    ;(async () => {
      try {
        const db = await getDB()
        if (cancelled) return
        await ensureSeeded()
        // 收集已有 owners
        const rows = db.exec(
          "SELECT DISTINCT owner FROM ledger_entries WHERE owner IS NOT NULL AND owner != '' ORDER BY owner",
        )
        setOwners(rows.map(r => r.owner as string))
        setDbReady(true)
      } catch (e: any) {
        if (!cancelled) setDbError(String(e?.message ?? e))
      }
    })()
    return () => { cancelled = true }
  }, [])
}
