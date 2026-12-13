import { create } from 'zustand'

interface AppState {
  // DB 状态
  dbReady: boolean
  dbError: string | null
  // UI
  ownerFilter: string       // 报表/流水筛选归属人，空 = 全部/对比
  owners: string[]          // 已存在的归属人
  // 操作
  setDbReady: (v: boolean) => void
  setDbError: (e: string | null) => void
  setOwnerFilter: (o: string) => void
  setOwners: (list: string[]) => void
}

export const useApp = create<AppState>(set => ({
  dbReady: false,
  dbError: null,
  ownerFilter: '',
  owners: [],
  setDbReady: v => set({ dbReady: v }),
  setDbError: e => set({ dbError: e }),
  setOwnerFilter: o => set({ ownerFilter: o }),
  setOwners: list => set({ owners: list }),
}))
