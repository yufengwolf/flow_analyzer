import { Routes, Route, NavLink, Navigate, Link } from 'react-router-dom'
import { Download, List, BarChart3, Database, Wrench, Settings, Loader2, AlertTriangle } from 'lucide-react'
import ImportPage from './pages/ImportPage'
import LedgerPage from './pages/LedgerPage'
import ReportPage from './pages/ReportPage'
import SeedPage from './pages/SeedPage'
import RulesPage from './pages/RulesPage'
import SettingsPage from './pages/SettingsPage'
import { useBootstrap } from './hooks/useBootstrap'
import { useApp } from './store/app'

const navItems = [
  { to: '/import', icon: Download, label: '导入' },
  { to: '/ledger', icon: List, label: '流水' },
  { to: '/report', icon: BarChart3, label: '报表' },
  { to: '/seeds', icon: Database, label: '批次' },
  { to: '/rules', icon: Wrench, label: '规则' },
  { to: '/settings', icon: Settings, label: '设置' },
]

export default function App() {
  useBootstrap()
  const { dbReady, dbError } = useApp()

  return (
    <div className="flex min-h-screen flex-col">
      {/* 顶部标签栏（原左侧导航移到这里；共享侧栏由 rail.js 注入） */}
      <header className="topbar-brand sticky top-0 z-30 flex items-center gap-4 border-b border-rule bg-bg2/95 px-5 py-2.5 backdrop-blur">
        <Link to="/import" className="flex shrink-0 items-center gap-2.5" title="Flow Analyzer · 纯静态版 v0.1">
          <span className="grid h-8 w-8 place-items-center rounded-lg bg-accent font-bold text-[#0f1218]">F</span>
          <span className="hidden text-accent font-bold leading-tight sm:block">Flow Analyzer</span>
        </Link>
        <div className="shrink-0 text-xs">
          {dbReady ? (
            <span className="text-accent">● 数据库就绪</span>
          ) : dbError ? (
            <span className="text-accent2">✕ 启动失败</span>
          ) : (
            <span className="text-muted flex items-center gap-1"><Loader2 size={12} className="animate-spin" /> 启动中</span>
          )}
        </div>
        <nav className="topbar-nav ml-auto flex min-w-0 items-center gap-1 overflow-x-auto" aria-label="主导航">
          {navItems.map(({ to, icon: Icon, label }) => (
            <NavLink
              key={to}
              to={to}
              className={({ isActive }) =>
                `flex shrink-0 items-center gap-1.5 rounded-md px-3 py-1.5 text-sm transition-colors ${
                  isActive
                    ? 'bg-accent text-[#0f1218] font-semibold'
                    : 'text-ink hover:bg-bg3'
                }`
              }
            >
              <Icon size={16} />
              {label}
            </NavLink>
          ))}
        </nav>
      </header>

      {/* 主内容 */}
      <main className="min-w-0 flex-1">
        {dbError && (
          <div className="m-6 p-4 rounded-md border border-accent2/40 bg-accent2/10 text-accent2 flex items-center gap-2">
            <AlertTriangle size={16} />
            启动失败：{dbError}
          </div>
        )}
        <Routes>
          <Route path="/" element={<Navigate to="/import" replace />} />
          <Route path="/import" element={<ImportPage />} />
          <Route path="/ledger" element={<LedgerPage />} />
          <Route path="/report" element={<ReportPage />} />
          <Route path="/seeds" element={<SeedPage />} />
          <Route path="/rules" element={<RulesPage />} />
          <Route path="/settings" element={<SettingsPage />} />
        </Routes>
      </main>
    </div>
  )
}
