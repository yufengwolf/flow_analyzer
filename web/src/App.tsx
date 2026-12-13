import { Routes, Route, NavLink, Navigate } from 'react-router-dom'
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
    <div className="flex min-h-screen">
      {/* 侧边栏 */}
      <aside className="w-48 shrink-0 border-r border-rule bg-bg2">
        <div className="px-4 py-4 border-b border-rule">
          <div className="text-accent font-bold text-lg">Flow Analyzer</div>
          <div className="text-muted text-xs">纯静态版 · v0.1</div>
          <div className="mt-2 flex items-center gap-1 text-xs">
            {dbReady ? (
              <span className="text-accent">● 数据库就绪</span>
            ) : dbError ? (
              <span className="text-accent2">✕ 启动失败</span>
            ) : (
              <span className="text-muted flex items-center gap-1"><Loader2 size={12} className="animate-spin" /> 启动中</span>
            )}
          </div>
        </div>
        <nav className="p-2 space-y-1">
          {navItems.map(({ to, icon: Icon, label }) => (
            <NavLink
              key={to}
              to={to}
              className={({ isActive }) =>
                `flex items-center gap-3 px-3 py-2 rounded-md text-sm transition-colors ${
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
      </aside>

      {/* 主内容 */}
      <main className="flex-1 min-w-0">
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
