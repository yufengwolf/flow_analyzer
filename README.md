# Flow Analyzer

家庭账单分析工具 —— Monorepo 包含两个版本，**共享种子 JSON 单源**。

```
flow-analyzer/
├── seeds/     🟢 种子数据（JSON 单源：分类/关键词/渠道/白名单）
├── py/        🟡 Python + FastAPI + SQLAlchemy + SQLite（需要后端 / 本地跑）
└── web/       🔵 React + Vite + Tailwind + sql.js（纯静态，上 Cloudflare Pages）
```

## 目录结构

### seeds/ — 共享单源

| 文件 | 内容 |
|---|---|
| `keywords.json` | 共享分类：一级 → 二级 → 关键词；一级即文件的键，默认词都在「未分类」；平台原分类也已并入 |
| `keywords.user.json` | 本地私有分类（`.gitignore` 排除，不进仓库 / 不上传）；结构同 `keywords.json`，仅用于自己部署时追加个人分类；不存在时自动忽略 |
| `keywords.user.example.json` | 示例，供复制成 `keywords.user.json` 后修改 |
| `channels.json` | 消费渠道列表 |
| `family_accounts.json` | 仓库内白名单基线（对方命中即忽略，不限于家庭成员） |
| `family_accounts.user.json` | 本地私有白名单（`.gitignore` 排除，不进仓库 / 不上传）；格式同 `family_accounts.json`，仅用于自己部署时追加名字；不存在时自动忽略 |
| `family_accounts.user.example.json` | 示例，供复制成 `family_accounts.user.json` 后修改 |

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

- `keywords.json`：共享分类基线；web 版首次运行时播种进浏览器数据库，之后分类以数据库为准
- `keywords.user.json`：本地私有补充（不会进入仓库 / 上传），结构与 `keywords.json` 相同；构建时和 `keywords.json` 合并成同一份种子，你自己的分类就混在里面，运行起来和页面上加的没有区别
- 运行时分类、页面增删改、导入导出都只认浏览器数据库这一份；不要把个人分类写进仓库的 `keywords.json`
- `channels.json`：每次启动实时读取，改完重启即生效
- `family_accounts.json`：仓库内白名单基线；`family_accounts.user.json`：本地私有补充（不会进入仓库 / 上传）。两份按「系统在前、私有在后」合并，启动/构建时播种进数据库，页面照常增删改；修改私有文件后重启 dev / 重新构建，下次打开页面会增量补进缺失的名字，页面删过的名字不会被种子反复加回
- 白名单在页面上叫「白名单」（匹配即忽略）；数据库表名、快照字段仍沿用历史名称 `family_accounts`，保证老库和旧导出文件兼容
- web 版由 `vite.config.ts` 的 `copy-seeds` 插件在 dev / build 时拷贝到 `public/seeds/`

## 部署

### Python 版
需要 VPS / Railway / Fly.io 等能跑 Python 的环境。

### Web 版（推荐）
纯静态，直接上 Cloudflare Pages：
1. 仓库链接 → 设置 Build command: `npm run build`，Output directory: `dist`
2. 搞定

## 分类体系

- 一级分类：数据库 `categories` 表；首次启动时由 `keywords.json` + 本地 `keywords.user.json` 合并播种（顺序即显示顺序），之后完全由页面维护
- 二级分类：数据库 `subcategories` 表；来自两份种子文件的二级键或页面新增，「未分类」为隐式桶
- 关键词：数据库 `category_keywords` 表，路径统一 `一级/二级`，一级关键词落在 `一级/未分类`
- 弱兜底词：以 `~` 开头的关键词（如 `~转账`、`~转账红包`）只在所有普通关键词都没命中时参与匹配，避免宽泛词吞掉具体消费
- 同分命中按种子文件定义的一级 / 二级顺序裁决，不再按数据库分类名的字符串顺序裁决
- 兜底：普通关键词、弱兜底词都没命中 → 「其他/未分类」（若「其他」一级不存在则退回「未分类」）；平台原分类已作为普通关键词并入 `keywords.json`
- 改名一级会级联更新二级、关键词和历史流水；删除一级则历史流水归入「未分类」

## 流水筛选与保留标记

- 0 元记录无账务意义，导入时直接剔除；历史库启动时、每次导入完成后也会幂等清理，退款全额净额化新产生的 0 元行同样移除（删除写处理记录，可回溯）
- 忽略 / 已处理（白名单、交易状态、转账、退款净额化、跨平台去重、内部转账归一、人工标记）的非零流水**全部保留**，便于逐笔和银行账单对账；报表仍只统计真实收支，这些行不计入收入或支出
- 流水页「备注」列显示每行的处理原因（白名单 / 交易状态 / 转账 / 退款 / 去重 / 归一 / 人工），悬浮可看完整说明；「操作」列提供相应撤销入口，所有标记写入处理记录
- 流水页筛选栏新增「年度」与「自定义时间段」：年度优先，填写起止日期则按自定义范围（结束日期含当天）；两者与方向 / 平台 / 分类 / 归属人 / 关键词叠加生效

## 报表统计范围

- 顶层先选「统计范围」：默认最近一年（数据中最新年份），可切任意历史年份，也可选「全部年份（累计）」；三个视图（支出 / 收入 / 综合）共用同一份裁剪后的流水
- 范围决定图表粒度：单一年份按月展示，可切到按日；全部年份按年展示，此时不再显示日粒度
- 周期概览卡片已移除，趋势图和分类图直接反映统计范围；旧版视图各自独立的「按年 / 按月」按钮也不再和范围混用，年度汇总只在「全部年份」出现
- 收入仍只统计 `income`，支出用 `expense − refund` 净额；归属人筛选与统计范围叠加生效

## 退款处理（纯静态版）

支付宝把退款记成独立的「不计收支 + 退款成功」行：全额退款时原订单状态变成「交易关闭」，部分退款时原订单仍是「交易成功」。微信的退款是「已退款¥X」状态行。

- 导入时自动对账（`web/src/core/refunds.ts`），启动时对存量库也会跑一次（含清理净额化产生的 0 元行）；幂等，重复执行不会二次扣减
- **平台退款严格按交易状态识别**：只有 `退款成功`（支付宝）/ `已退款`（微信）且金额 > 0 才算真实退款。`交易分类=退款` 但状态 `交易成功` 的是理财买入退款，不算；`退款-` 前缀只是展示格式，也不算
- **银行退款认摘要**：工行 / 农行摘要含「退款」且金额 > 0 也算退款，不再当成收入所得
- 跨平台去重先于退款对账执行：银行行若已在平台账单里找到同笔（被去重忽略），不再参与银行内部退款配对
- **「交易关闭」不是有效订单**，绝不转成支出。平台退款只用 `交易订单号主单号` / `商家订单号` 找实际原单；银行退款没有订单号，按「同金额（分）+ 同对方 + 同账户 + 退款前 24 小时内最近一笔支出」兜底配对（滚动窗口，允许跨天），避免误伤同金额的其他交易
- 原单是有效支出（交易成功/支付成功/代付成功）→ 原支出金额改为净额，描述追加 `【原 ¥X，累计已退 ¥Y，净额 ¥Z】` 备注，退款行转 `ignore`；同一原单多笔退款会累计
- 原单无效（交易关闭 / 不计收支的购物金充值）→ 退款也转 `ignore`，两边都不进报表
- 找不到原单 → 保留独立 `refund` 行，报表按 `净支出 = Σexpense − Σrefund` 扣减；退款**绝不计入收入**
- 金额 0 的行导入时直接移除；`reclassifyAll` 不破坏已净额化的数据（靠 `raw_json.__refund_applied` 标记）

## 跨平台去重（平台 + 银行）

平台账单里用银行卡支付的行带资金来源（银行 + 卡尾号）。与银行账单按「尾号 + 金额 + 时间窗（±90s）」配对；尾号不同或缺失时回退「摘要/对方命中平台名 + 金额 + 时间窗」。命中后只忽略银行侧那笔，平台侧方向不变，避免同一笔钱重复计入收支。

- 平台侧：`expense` 无条件参与；`ignore / refund / income / transfer` 只要带银行卡资金标记也参与 —— 理财买入「不计收支」、买入退款同样是真实银行扣款
- 银行侧：`expense / income / ignore / refund` 全方向参与，退款入账也要去重
- 幂等、可撤销（流水页「撤销去重」），处理记录留痕；撤销后不再自动重配
- 时间解析兼容 `2026-4-25 17:30` 一类非补零格式，避免时间窗配对失效

## 约束

- 相同输入账单 → 两个版本必须产出相同分类结果（契约测试）
