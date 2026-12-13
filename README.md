# Flow Analyzer

家庭账单分析工具 —— Monorepo 包含两个版本，**共享种子 JSON 单源**。

```
flow-analyzer/
├── seeds/     🟢 种子数据（JSON 单源：分类/关键词/平台映射/渠道/家庭名单）
├── py/        🟡 Python + FastAPI + SQLAlchemy + SQLite（需要后端 / 本地跑）
└── web/       🔵 React + Vite + Tailwind + sql.js（纯静态，上 Cloudflare Pages）
```

## 目录结构

### seeds/ — 共享单源

| 文件 | 内容 |
|---|---|
| `categories.json` | 7 个一级分类 |
| `subcategories.json` | 一级 → 二级 → 关键词 |
| `platform_map.json` | 平台原分类 → 系统分类映射 |
| `channels.json` | 消费渠道列表 |
| `family_accounts.json` | 家庭名单（匹配即忽略） |

### py/ — Python 版

```bash
cd py
$USERPROFILE\.venv\Scripts\python.exe -m uvicorn entrypoints.http_server.main:app --reload
# 打开 http://localhost:8000
```

### web/ — 静态版

```bash
cd web
npm install
npm run dev       # http://localhost:5234
npm run build     # 产出 dist/，直接扔 Cloudflare Pages
```

技术栈：React 19 · Vite 5 · TypeScript 5.7 · Tailwind 3.4 · sql.js (SQLite WASM) · idb (IndexedDB) · SheetJS · PapaParse · decimal.js · echarts · zustand · lucide-react

数据持久化：浏览器 IndexedDB（通过 sql.js 写 SQLite，idb 存 .db 文件）。

## 架构

```
用户浏览器
  ├─ Vite SPA（React + Tailwind）
  ├─ sql.js（内存 SQLite → IndexedDB 持久化）
  ├─ SheetJS / PapaParse（解析 xlsx / csv 账单文件）
  └─ fetch seeds/*.json（分类体系，和 py/ 用同一份 JSON）
```

## 种子同步

改 `seeds/*.json` 后：
- `py/` 下次启动自动生效（`taxonomy.py` 每次动态读取 + lru_cache 会重新加载）
- `web/` dev server / 构建时 `vite.config.ts` 的 `copy-seeds` 插件会自动拷贝到 `public/seeds/`

## 部署

### Python 版
需要 VPS / Railway / Fly.io 等能跑 Python 的环境。

### Web 版（推荐）
纯静态，直接上 Cloudflare Pages：
1. 仓库链接 → 设置 Build command: `npm run build`，Output directory: `dist`
2. 搞定

## 约束

- 禁止新增或删除一级分类（7 个固定）
- 禁止删除二级分类，只能往二级里加关键词
- 相同输入账单 → 两个版本必须产出相同分类结果（契约测试）
