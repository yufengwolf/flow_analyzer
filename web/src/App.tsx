import { Routes, Route, NavLink, Navigate, Link } from 'react-router-dom'
import { Download, List, BarChart3, Database, Wrench, Settings, AlertTriangle, Sun, Moon, History } from 'lucide-react'
import ImportPage from './pages/ImportPage'
import LedgerPage from './pages/LedgerPage'
import ReportPage from './pages/ReportPage'
import AuditPage from './pages/AuditPage'
import SeedPage from './pages/SeedPage'
import RulesPage from './pages/RulesPage'
import SettingsPage from './pages/SettingsPage'
import { useBootstrap } from './hooks/useBootstrap'
import { useApp } from './store/app'
import { useI18n } from './i18n'

const navItems = [
  { to: '/import', icon: Download, label: '导入' },
  { to: '/ledger', icon: List, label: '流水' },
  { to: '/report', icon: BarChart3, label: '报表' },
  { to: '/audit', icon: History, label: '处理记录' },
  { to: '/seeds', icon: Database, label: '批次' },
  { to: '/rules', icon: Wrench, label: '规则' },
  { to: '/settings', icon: Settings, label: '设置' },
]

export default function App() {
  useBootstrap()
  const { dbError } = useApp()
  const { t, lang, toggleLang, theme, toggleTheme } = useI18n()

  return (
    <div className="flex min-h-screen flex-col">
      {/* 顶部标签栏（原左侧导航移到这里；共享侧栏由 rail.js 注入） */}
      <header className="topbar-brand sticky top-0 z-30 flex items-center gap-4 border-b border-rule bg-bg2/95 px-5 py-2.5 backdrop-blur">
        <Link to="/import" className="flex shrink-0 items-center gap-2.5" title="Flow Analyzer · 纯静态版 v0.1">
          <span className="grid h-8 w-8 place-items-center rounded-lg bg-accent font-bold on-accent">F</span>
          <span className="hidden text-accent font-bold leading-tight sm:block">Flow Analyzer</span>
        </Link>
        <nav className="topbar-nav ml-auto flex min-w-0 items-center gap-1 overflow-x-auto" aria-label="主导航">
          {navItems.map(({ to, icon: Icon, label }) => (
            <NavLink
              key={to}
              to={to}
              className={({ isActive }) =>
                `flex shrink-0 items-center gap-1.5 rounded-md px-3 py-1.5 text-sm transition-colors ${
                  isActive
                    ? 'bg-accent on-accent font-semibold'
                    : 'text-ink hover:bg-bg3'
                }`
              }
            >
              <Icon size={16} />
              {t(label)}
            </NavLink>
          ))}
          <div className="ml-2 flex shrink-0 items-center gap-1 border-l border-rule pl-2">
            <button
              type="button"
              onClick={toggleLang}
              aria-label={t('切换语言')}
              title={t('切换语言')}
              className="rounded px-2 py-1 text-xs font-semibold text-muted hover:text-accent"
            >
              {lang === 'zh' ? 'EN' : '中'}
            </button>
            <button
              type="button"
              onClick={toggleTheme}
              aria-label={t('切换主题')}
              title={t('切换主题')}
              className="rounded p-1.5 text-muted hover:text-accent"
            >
              {theme === 'dark' ? <Sun size={15} /> : <Moon size={15} />}
            </button>
          </div>
        </nav>
      </header>

      {/* 主内容 */}
      <main className="min-w-0 flex-1">
        {dbError && (
          <div className="m-6 p-4 rounded-md border border-accent2/40 bg-accent2/10 text-accent2 flex items-center gap-2">
            <AlertTriangle size={16} />
            {t('启动失败')}：{dbError}
          </div>
        )}
        <Routes>
          <Route path="/" element={<Navigate to="/import" replace />} />
          <Route path="/import" element={<ImportPage />} />
          <Route path="/ledger" element={<LedgerPage />} />
          <Route path="/report" element={<ReportPage />} />
          <Route path="/audit" element={<AuditPage />} />
          <Route path="/seeds" element={<SeedPage />} />
          <Route path="/rules" element={<RulesPage />} />
          <Route path="/settings" element={<SettingsPage />} />
        </Routes>
      </main>
    </div>
  )
}
