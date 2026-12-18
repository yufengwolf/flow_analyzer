# Flow Analyzer

本地优先的账单聚合分析工具。导入平台账单和银行流水，统一分类、去重、对账，生成收支报表。账单与数据库不上传。

## 定位

- `web/`：推荐的纯静态版本。React + Vite + TypeScript + sql.js + IndexedDB，可部署到 Cloudflare Pages。
- `py/`：FastAPI + SQLite 的本地服务版本，支持平台账单导入、查询与报表。
- `seeds/`：两个版本共享的规则种子（分类、渠道、白名单、清偿词）。

架构与算法见 [ARCHITECTURE.md](ARCHITECTURE.md)。本文只覆盖使用与配置。

## 目录结构

| 目录 | 内容 |
|---|---|
| `seeds/` | 规则种子 JSON；`*.user.json` 为本地私有文件，不进仓库 |
| `web/` | 纯静态 SPA；`web/dist/` 为构建产物 |
| `py/` | 本地服务版；入口 `py/start.bat` / `py/entrypoints/cli/main.py` |

## 快速开始：web

需要 Node.js 18+。

```bash
cd web
npm install
npm run dev
```

打开 <http://localhost:5234>。

构建：

```bash
npm ci
npm run build
```

产物在 `web/dist/`。

Cloudflare Pages 推荐配置：

| 字段 | 值 |
|---|---|
| Root directory | `web` |
| Build command | `npm ci && npm run build` |
| Build output directory | `dist` |
| Node version | `20`（仓库 `.node-version` 已固定） |

若 Root directory 留空，则改用：Build command `cd web && npm ci && npm run build`，输出目录 `web/dist`。必须显式安装依赖；`package.json` 在 `web/`，只跑 `cd web && npm run build` 会因缺少 `node_modules` 报 `tsc: not found`。

## 快速开始：py

需要 Python 3.11+。

```bash
cd py
python -m pip install -r requirements.txt
python entrypoints/cli/main.py
```

Windows 可直接双击 `py/start.bat`。默认打开 <http://127.0.0.1:8011/>。

可用环境变量：`FLOW_HOST`、`FLOW_PORT`、`FLOW_DB_PATH`、`FLOW_NO_BROWSER`。

## 使用流程

1. **导入**：选择支付宝 / 微信 / 京东表格账单（xlsx / csv），或农行 / 工行 / 招行 PDF 流水、抖音支付 PDF 账单；指定归属人后导入。银行 PDF 会按余额链 / 页尾合并统计校验提取完整性。余额跳变只提示具体差额（如「相差 0.04 元」），通常来自账单未列出的结息等小额调整，不影响导入。
2. **流水**：查看分类、方向、备注标记、资金来源（`银行中文名(尾号)`）；处理存疑、清偿、资产划转、撤销去重等；按年度、时间、方向、平台、分类、归属人、关键词、金额筛选。基金/理财申赎、朝朝宝转入转出整类忽略，不计收支、不追踪收益。招行 PDF 只有日期，按「同日 + 同卡尾号」与平台账单去重，可识别满减差额。
3. **规则**：维护分类、关键词、白名单和清偿/资产划转词；分类改动后可一键重算。已导入账单支持多选一键删除，选中批次的流水一起清除，处理记录留痕。
4. **报表**：查看收入 / 支出 / 综合视图，按统计范围切换年度或累计。
5. **处理记录**：追溯人工标记与撤销操作。

## 规则种子

| 文件 | 作用 |
|---|---|
| `keywords.json` | 一级 / 二级分类与关键词基线 |
| `channels.json` | 消费渠道列表，每次启动读取 |
| `family_accounts.json` | 白名单基线；命中即忽略，不限于家庭成员 |
| `settlements.json` | 消费信贷清偿词、资产划转词（基金/理财申赎、朝朝宝）与保留词 |

每类规则都可追加同名 `*.user.json`（如 `keywords.user.json`）。私有文件：

- 不提交、不上传；缺失时自动忽略。
- `dev` / `build` 时由 `vite.config.ts` 从 `seeds/` 拷贝到 `web/public/seeds/`。
- 分类以浏览器数据库为准；首次启动播种，之后由页面维护。白名单和清偿词增量补入，页面删除过的名字不会被种子反复加回。

不要把真实账单或私有名单写进仓库内的基线文件。

## 验证

```bash
cd web
npm test
npm run build
```

单项检查可用 `npm run check:major-class`、`check:ledger-views`、`check:cross-dedupe`、`check:review-browser`、`check:settlement-browser`、`check:funding-split-browser`、`check:funding-candidate-browser` 等。浏览器检查使用本机 Chrome headless。

## 隐私与提交前检查

- 账单、数据库、分类改动都只存在浏览器本地。
- 私有种子文件在 `.gitignore` 中排除；不要提交 `*.user.json`（`*.user.example.json` 除外）。
- 推送前检查：

```bash
git status --short
git ls-files | grep '\.user\.json$'
```

后者应无输出；示例文件 `*.user.example.json` 可以提交。
