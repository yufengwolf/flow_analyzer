// 应用初始化 hook —— load sql.js → 打开 DB → ensureSeeded → 收集 owners

import { useEffect } from 'react'
import { getDB } from '@/core/storage'
import { ensureSeeded } from '@/core/seed'
import { reconcileCrossDedupe } from '@/core/crossDedupe'
import { reconcileRefunds } from '@/core/refunds'
import { reconcileReview } from '@/core/review'
import { reconcileFundingCandidates } from '@/core/fundingCandidate'
import { removeZeroAmountEntries } from '@/core/ledger'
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
        // 存量数据对账（幂等）：先去重再退款，避免银行退款误冲减平台重复行
        try { await reconcileCrossDedupe() } catch { /* 去重失败不阻断应用启动 */ }
        try {
          await reconcileRefunds()
          // 存疑标记（银行卡补充通道 / 独立退款）：只加标记，不改方向、不影响计入
          await reconcileReview()
          // 混合支付候选线索（§4.4 第二层）：bank-unmatched 行挂金额不等的疑似订单，只作查单线索
          await reconcileFundingCandidates()
          await removeZeroAmountEntries()
        } catch { /* 退款对账 / 存疑扫描失败不阻断应用启动 */ }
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
