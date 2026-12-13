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
| `categories.json` | 首次启动播种的 7 个一级分类（之后由用户在页面增删改） |
| `keywords.json` | 一级 → 二级 → 关键词；默认词都在「未分类」，可自行新建二级并挪词 |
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

- `categories.json` / `keywords.json`：**只在首次运行时播种到数据库**，之后分类和关键词以页面维护为准。
  改完要让改动生效需要清库重来（web：设置 → 删除浏览器内全部数据；py：删掉 `py/db/flow.db`）
- `platform_map.json` / `channels.json`：每次启动实时读取，改完重启即生效
- `family_accounts.json`：仅首次播种
- web 版由 `vite.config.ts` 的 `copy-seeds` 插件在 dev / build 时拷贝到 `public/seeds/`

## 部署

### Python 版
需要 VPS / Railway / Fly.io 等能跑 Python 的环境。

### Web 版（推荐）
纯静态，直接上 Cloudflare Pages：
1. 仓库链接 → 设置 Build command: `npm run build`，Output directory: `dist`
2. 搞定

## 分类体系

- 一级分类：数据库 `categories` 表，首次启动预置 7 个，之后可自由新增 / 改名 / 删除
- 二级分类：数据库 `subcategories` 表，默认不预置，由用户按需添加；每个一级下有隐式「未分类」桶
- 关键词：数据库 `category_keywords` 表，路径统一 `一级/二级`，一级关键词落在 `一级/未分类`
- 兜底：关键词未命中 → 平台映射到一级 + 「未分类」；完全无匹配 → 一级「未分类」
- 改名一级会级联更新二级、关键词和历史流水；删除一级则历史流水归入「未分类」

## 约束

- 相同输入账单 → 两个版本必须产出相同分类结果（契约测试）
