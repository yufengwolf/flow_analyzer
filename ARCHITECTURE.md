# Flow Analyzer 工程架构（最终态）

> 技术栈：React 19 + Vite + TypeScript + sql.js + IndexedDB + ECharts + Tailwind + i18n。
> 部署形态：纯静态；账单与数据库只在浏览器本地，不上传。
> 工作方式：文档驱动开发。本文件是**框架事实来源**；代码变更必须能在本文件找到对应设计。历史方案不要写回本文，去 git 记录看。

## 本架构的五条硬约束

1. `direction` 只有 `income / expense / neutral`，表达**资金流向**，不再塞入“是否计入”“退款角色”“忽略/转账状态”。
2. `isCounted()` 是全应用**唯一计入口径**；去重、退款、内部转账、手工标记等状态全部正交写在 `raw_json` 元数据里。
3. 分类前必须先过**大类闸门**：收入行只扫收入词，支出行只扫支出词，不计收支行不参与分类。
4. 对账动作**不改写资金方向**；只改分类、金额、对方名和元数据。人工标记方向具有最高优先级。
5. `direction` 收敛不做老库兼容层；历史值回退到三值由 `rebuildDirection()` 统一处理，回滚靠 git。

---

## 0. 最终流水线总览

```mermaid
flowchart TD
    A["账单文件<br/>xlsx / csv / pdf"] --> B["detectAndParse<br/>registry 逐适配器试探"]
    B --> C["ParsedRow<br/>三值方向 + raw_json 角色标记"]
    C --> D["classifyRows<br/>大类闸门 → 大类内选词"]
    D --> E["写入 IndexedDB / sql.js"]
    E --> F["reconcileCrossDedupe<br/>银行重复 → __cross_dedup"]
    F --> G["reconcileRefunds<br/>退款配对 → __refund_applied"]
    G --> H["removeZeroAmountEntries<br/>清理零金额"]
    E --> I["reconcileInternalTransfers<br/>家人往来 → __internal_transfer"]
    H --> J["报表 / 图表 / 洞察 / 流水"]
    I --> J

    classDef core fill:#1e3a5f,stroke:#60a5fa,color:#ffffff
    class C,D,F,G core
```

**读取顺序是硬约束**：

- 导入时：`detect → parse → classify → 入库 → 内部转账归一`（`web/src/pages/ImportPage.tsx`）。
- 启动时：`去重 → 退款 → 清零金额`（`web/src/hooks/useBootstrap.ts`）。
- 报表、图表、洞察、流水展示统一通过 `counting.ts` 读取，不各自解释 `direction`。

---

## 1. 数据提取层

### 1.1 平台识别

仍由注册表驱动，不靠文件名。新增平台只需实现 `Adapter` 并在 `registry.ts` 注册。

| 适配器 | key | 类型 | family | 识别依据（match） | 指纹模式 |
|---|---|---|---|---|---|
| 支付宝 | `alipay` | 表格 | 平台 | 表头宽松命中 `交易时间 / 交易对方 / 商品说明 / 金额` | `auto` |
| 微信 | `wechat` | 表格 | 平台 | 表头命中 `交易时间 / 交易对方 / 金额(元)` | `auto` |
| 京东 | `jd` | 表格 | 平台 | 表头命中 `交易时间 / 商户名称 / 交易说明` | `row` |
| 农业银行 | `abc` | PDF | 银行 | PDF 正文含 `中国农业银行` | `row` |
| 工商银行 | `icbc` | PDF | 银行 | PDF 正文含 `中国工商银行` | `row` |

```mermaid
flowchart TD
    A["账单文件"] --> B{表格还是 PDF?}
    B -->|xlsx/csv| C["遍历表格适配器<br/>alipay → wechat → jd"]
    B -->|pdf| D["遍历 PDF 适配器<br/>abc → icbc"]
    C --> E{表头 required 列全部命中?}
    D --> F{正文含银行特征串?}
    E -->|否,试下一个| C
    F -->|否,试下一个| D
    E -->|是| G["用该适配器的列映射 parse"]
    F -->|是| G
    G --> H["若导入时指定 sourceHint<br/>则跳过试探并校验该适配器"]
```

- 表格平台用宽松表头匹配：每个 `required` 列归一化后能在某列子串里找到即可；取值精确优先、子串兜底（`shared/table.ts` 的 `getField`）。
- 银行 PDF 靠正文特征串 + 坐标切列：农行正向页用 x/y，工行旋转页用 axis/cross。
- 银行 PDF 跑余额链校验：农行倒序 `本行余额 − 带符号金额 = 下一行余额`，工行正序 `上行余额 + 带符号金额 = 本行余额`。只报告，不改数据。
- 历史 `source = douyin` 无解析器，但按平台参与跨平台去重。

### 1.2 ParsedRow 完整字段 × 5 平台映射表

这张表用于逐字段核对。**统一字段在左，各平台原始列或推导规则在右**。表格平台走 `shared/table.ts::parseTableRows`，列映射写在 `adapters/<key>.ts` 的 `spec.fields`；银行 PDF 各自实现 `toParsedRow`。「—」表示该平台没有此列，代码填空值。

| 统一字段 `ParsedRow` | 支付宝 `alipay` | 微信 `wechat` | 京东 `jd` | 农业银行 `abc` (PDF) | 工商银行 `icbc` (PDF) |
|---|---|---|---|---|---|
| `occurred_at` | `交易时间` → `parseDatetime` | `交易时间` → `parseDatetime` | `交易时间` → `parseDatetime` | `交易日期`(8位) + `交易时间`(6位) 拼装 | `交易日期`（同格含 `YYYY-MM-DD HH:mm:ss`，无时间补 `00:00:00`） |
| `amount` | `金额` → `parseAmount`；全额快照库内保留原金额、指纹按 0 算 | `金额(元)` → `parseAmount`；`已退款¥X` 走净额 | `金额` → `parseAmount`；支持 `7499.00(已全额退款)`、`343.60(已退款166.18)` 后缀 | `交易金额`（带符号，去 `,¥￥空格` 后取绝对值） | `收入/支出金额`（带符号，去符号取绝对值） |
| `direction` | `收/支` → `mapDirection`：`收入→income`、`不计收支///转账→neutral`、其余 `expense`；`退款成功` 行改 `income` 并写 `__refund_role`；无效状态不改方向，只写 `category=ignore` + `__not_counted` | 同左；`已退款¥X` 只作快照，不生成独立退款行 | 同左；京东全额快照/独立退款行都带退款元数据，方向仍按资金流向 | 金额符号：`-→expense`、`+→income`；摘要退款 → `income` + `__refund_role`；无效状态不改方向 + `__not_counted` | 同左 |
| `source` | 固定 `alipay` | 固定 `wechat` | 固定 `jd` | 固定 `abc` | 固定 `icbc` |
| `counterparty` | `交易对方` | `交易对方` | `商户名称` | `对手信息`（`--` → 空） | `对方户名`（`--` → 空） |
| `description` | `商品说明` | `商品`（子串匹配也可能命中「商品说明」） | `交易说明` | `交易附言` 去开头 `XX123...` 单号；空则回落 `交易摘要` | `摘要`；空则回落 `对方户名` |
| `raw_category` | `交易分类` | `交易类型` | `交易分类` | `交易摘要` | `摘要` |
| `category` | 忽略状态解析时写 `ignore`；其余由导入时 `classifyRows` 填 | 同左 | 同左 | 同左 | 同左 |
| `subcategory` | 空；导入时 `classifyRows` 填 | 同左 | 同左 | 同左 | 同左 |
| `payment_method` | `收/付款方式` | `支付方式` | `收/付款方式` | `交易渠道` | `渠道` |
| `status` | `交易状态` | `当前状态` | `交易状态` | `交易摘要` | `摘要` |
| `order_id` | `交易订单号` → `商家订单号` | `交易单号` → `商户单号` | `交易订单号` → `商户订单号` | `日志号`（**银行没有订单号**） | `序号`（**银行没有订单号**） |
| `funding_source` | `parseFundingFromPayment(收/付款方式)` | `parseFundingFromPayment(支付方式)` | `parseFundingFromPayment(收/付款方式)` | `parseFundingFromAccount(账户,'abc')` 取末 4 位 | `parseFundingFromAccount(卡号,'icbc')` 取末 4 位 |
| `raw_json` | 整行原始列 + `__account_scope` / `__funding_source` / `__refund_snapshot` / `__refund_role` / `__not_counted` | 同左 | 同左 | 9 个原始列 + `户名/账户/电子流水号` + 上述 `__` 字段 | 12 个原始列 + `户名/卡号/起止日期` + 上述 `__` 字段 |
| `fingerprint()` | `auto`：有订单号 → 订单+金额+时间+对方+说明哈希；无 → 整行哈希 | 同左 | `row`：订单号 + 整行 raw_json 哈希（同订单多商品/分期各自独立） | `row`：日志号 + 整行哈希，作用域 `户名\|账户` | `row`：序号 + 整行哈希，作用域 `户名\|账号` |

### 1.3 raw_json 原始键清单

`raw_json` 有两层内容：**原始列**（进指纹哈希、可追溯）和 `__` 前缀的**内部元数据**（不进指纹哈希）。

| 平台 | `raw_json` 原始键（按代码写入顺序） |
|---|---|
| 支付宝 `alipay` | 表头所有列（如 `交易时间/交易对方/商品说明/金额/收/支/交易状态/交易分类/收/付款方式/交易订单号/商家订单号` …） |
| 微信 `wechat` | 表头所有列（如 `交易时间/交易对方/商品/金额(元)/收/支/当前状态/交易类型/支付方式/交易单号/商户单号` …） |
| 京东 `jd` | 表头所有列（如 `交易时间/商户名称/交易说明/金额/收/支/交易状态/交易分类/收/付款方式/交易订单号/商户订单号` …） |
| 农行 `abc` | `交易日期`、`交易时间`、`交易摘要`、`交易金额`、`本次余额`、`对手信息`、`日志号`、`交易渠道`、`交易附言`、`户名`、`账户`、`电子流水号` |
| 工行 `icbc` | `交易日期`、`账号`、`储种`、`序号`、`币种`、`钞汇`、`摘要`、`地区`、`收入/支出金额`、`本次余额`、`对方户名`、`对方账号`、`渠道`、`户名`、`卡号`、`起止日期` |

内部元数据清单：

| 键 | 写入方 | 内容 | 作用 |
|---|---|---|---|
| `__account_scope` | 所有适配器 | `户名\|账户`（表格取 `table.meta.scope`，常为空） | 指纹跨账号隔离；退款配对校验同账户 |
| `__funding_source` | 所有适配器（有银行卡时） | `{bank, bankLabel, tail, raw}` | 跨平台去重强锚点；虚拟账户不写 |
| `__refund_role` | 表格 / 银行适配器、`refunds.ts` | 固定 `'refund'` | 标记“钱进来的这一行是退款”，报表按负支出冲减，绝不虚增收入 |
| `__refund_snapshot` | 表格适配器 | `{original, refunded, kind:'full'\|'partial', note}` | 账单自带的“已全额退款 / 已退款¥X”信息 |
| `__not_counted` | 解析层 | `'status'` / `'direction'` | 交易状态无效或原始不计收支；方向保持原值 |
| `__refund_applied` | `refunds.ts` | `{applied, action, targetId, refundId, offset, closedOrder…}` | 退款对账结果，决定两笔是否计入 |
| `__cross_dedup` | `crossDedupe.ts` | `{applied, platform, platformId, matchedBy, restored…}` | 银行侧重复流水；撤销后 `restored=true` |
| `__internal_transfer` | `internalTransfer.ts` | `partnerId / original / restored…` | 家人内部往来；撤销后恢复分类与对方名 |
| `__classify_ignored_by` | `classify.ts` | `'status'` / `'family'` | 分类层把行判为不计收支的原因 |
| `__manual_mark` | `audit.ts` | `{direction, reason, marked_at}` | 人工标记；重算时最高优先级 |

### 1.4 归一化规则

| 规则 | 实现 | 当前行为 |
|---|---|---|
| 文本归一化 | `normalize()` | 去 tab/BOM、全角括号转半角；**保留 `*`**（支付宝退款单号 `原单号*后缀` 靠它配对） |
| 时间 | `parseDatetime()` / `toEpoch()` | 兼容 `2026-04-25T17:30:16` / `2026-4-25 17:30`；比较按 UTC |
| 金额 | `parseAmount()` | 取绝对值；全额快照**指纹按 0 算**，但库内 `amount` 保留原金额供追溯 |
| 方向 | `mapDirection()` | `收入→income`、`不计收支///转账→neutral`、其余 `expense`；无 fifth value |
| 退款角色 | `markRefundRole()` | `isRefundRow()` 命中后 `direction='income'` + `__refund_role='refund'` |
| 退款快照 | `refundSnapshot()` | 京东金额后缀、微信状态统一解析；全额 → `kind=full` + 不计收支；部分 → 净额 |
| 状态无效 | `shouldIgnore(status, amount)` | 零金额或状态含 `交易关闭\|对方已退还\|已全额退款\|已关闭`；**不改方向**，写 `category=ignore` + `__not_counted` |
| 银行退款 | `isBankRefund()` | 摘要含“退款”且不含“退款失败/未成功”；银行无平台状态列 |
| 卡尾号 | `parseFundingFromPayment/Account()` | 银行别名表；括号里 4–6 位优先，账号取末 4 位；虚拟账户无尾号 |
| 指纹 | `computeFingerprint()` | `v3\|source\|scope\|orderId\|…`；`__` 内部字段不进哈希；`row` 模式整行哈希 |
| 余额链 | `checkBalanceChain()` | 农行 `desc`、工行 `asc`；只报告不改数据 |

### 1.5 导入与启动时序

```mermaid
sequenceDiagram
    participant UI as ImportPage
    participant D as detectAndParse
    participant C as classifyRows
    participant DB as IndexedDB
    participant B as useBootstrap

    UI->>D: detectAndParse(file)
    D-->>UI: ParsedRow[]（三值方向 + 退款/无效元数据）
    UI->>C: classifyRows(rows) ① 大类闸门先跑
    C-->>UI: category/subcategory 已填
    UI->>DB: 入库
    UI->>DB: reconcileInternalTransfers() ② 家人往来归一
    B->>DB: reconcileCrossDedupe() ③ 银行重复去重
    B->>DB: reconcileRefunds() ④ 退款配对
    B->>DB: removeZeroAmountEntries() ⑤ 清零金额
```

① 早于 ②③④ 已不再是问题：分类层的闸门读的是解析时就确定好的三值方向与 `__refund_role`，对账不会再改方向。

---

## 2. 大类识别层：方向、计入与角色

### 2.1 三条正交轴

```mermaid
flowchart LR
    A["LedgerEntry"] --> B["direction<br/>income / expense / neutral<br/>资金流向，账单事实"]
    A --> C["category / subcategory<br/>分类树位置"]
    A --> D["raw_json 元数据<br/>是否计入 + 退款/去重/内部往来/人工状态"]

    B --> E["报表分列 / 方向文案"]
    D --> F["isCounted()<br/>唯一计入口径"]
    C --> G["分类树 / 分类报表"]
```

- `direction` 是**资金流向事实**：钱进来 `income`，钱出去 `expense`，账单原始不计收支 `neutral`。
- `isCounted()` 是**是否进入统计**的唯一判定，读元数据，不读 `category` 猜状态。
- `category='ignore'` 是展示与分类树口径；真正的“不计入”由元数据决定。两者通常由同一次对账动作同时写入。

### 2.2 direction 三值

| 值 | 含义 | 典型来源 | 报表处理 |
|---|---|---|---|
| `income` | 钱进来 | 账单 `收入`、银行 `+`、退款行 | 真收入进收入侧；**退款角色行**走支出侧冲减 |
| `expense` | 钱出去 | 账单 `支出`、银行 `-` | 支出侧；若已被全额退款/去重/内部转账则不计入 |
| `neutral` | 账单原始不计收支 / 无效金额 | 账单 `不计收支`、`转账`、`/`，或手工标记不计收支 | `isCounted()` 恒 false |

**不再存在** `refund / ignore / transfer` 三个 direction 值。退款身份由 `__refund_role='refund'` 表达；忽略/转账由 `neutral` + `category='ignore'` + 对应元数据表达。

### 2.3 退款的资金表达

退款是“钱进来”，所以 `direction='income'`；但业务上它是支出冲减，不是收入。

| 场景 | 原支出 | 退款行 | 计入 |
|---|---|---|---|
| 部分退款 | `direction=expense`，金额改净额，保留原分类 | `direction=income` + `__refund_role` + `__refund_applied.targetId`，`category=ignore` | 原支出计入；退款行不计入，金额已体现在净额 |
| 全额退款（保留两笔） | `direction=expense`，金额保留原值，`category=ignore`，`__refund_applied.offset=true` | `direction=income` + `__refund_role`，`category=ignore`，`__refund_applied.offset=true` | 两笔都不计入；一正一负仅用于对账追溯 |
| 交易关闭且同单退款凑齐 | 账单状态虽为“交易关闭”，原始 `收/支=支出` 且退款合计 ≥ 原金额 → `direction=expense` + `offset=true` | 同全额退款 | 不计入，但不丢方向 |
| 原单无效 | `direction` 不变，`category=ignore`，`__refund_applied.action=ignore` | `__refund_role` + `__refund_applied.action=ignore` | 两笔都不计入 |
| 独立退款（找不到原单） | — | `direction=income` + `__refund_role` + `__refund_applied.action='standalone', applied=false` | 仍计入为独立退款，报表按负支出冲减；可重试配对 |
| 京东快照 | 金额已净额化或全额标记，原单保留可查 | 独立退款行按快照规则 `action=ignore` | 不二次扣减 |

配对规则：

- 平台退款：按 `交易订单号` 主单号 / `商家订单号` 找原单，不做商品说明模糊配对。
- 银行退款：**没有订单号**，按 `金额 + 对方 + 账户 + 退款前 24h` 配对（`BANK_REFUND_WINDOW_SECONDS`）。
- 幂等键：`__refund_applied`；重复执行不二次扣减。

### 2.4 isCounted() 决策链

```mermaid
flowchart TD
    A["一行流水"] --> B{direction = neutral ?}
    B -->|是| Z["不计入"]
    B -->|否| C{__not_counted ?}
    C -->|是| Z
    C -->|否| D{__cross_dedup 生效 ?}
    D -->|是| Z
    D -->|否| E{__internal_transfer 生效 ?}
    E -->|是| Z
    E -->|否| F{__refund_snapshot.kind = full ?}
    F -->|是| Z
    F -->|否| G{__refund_applied 命中 offset / ignore / targetId ?}
    G -->|是| Z
    G -->|否| H["计入"]
```

元数据带 `restored=true` 的撤销态不视为生效，自动恢复计入。

### 2.5 报表消费口径

| 函数 | 定义 | 用途 |
|---|---|---|
| `isCounted(row)` | 上述决策链 | 所有报表/洞察的统一过滤 |
| `isRefundEntry(row)` | `__refund_role === 'refund'` | 区分真收入与退款冲减 |
| `signedAmount(row)` | 退款 `-abs(amount)`，其余 `amount` | 报表金额聚合 |
| `incomeSideRows(rows)` | `isCounted && income && !isRefundEntry` | 收入报表 / 收入分析 |
| `expenseSideRows(rows)` | `isCounted` 且 `expense` 或 `isRefundEntry` | 支出报表 / 消费习惯分析 |

退款只冲减金额，不计消费笔数、不记活跃天（`insights.ts`）。报表侧用 `Decimal` 聚合，避免浮点误差（`reports.ts`）。

---

## 3. 分类关键词层

### 3.1 大类闸门

```ts
// web/src/core/classify.ts
type Flow = 'income' | 'expense' | 'neutral'
type MajorClass = 'INCOME' | 'EXPENSE' | 'IGNORE'

flowOf(row)        // income | expense | neutral
majorClassOf(row)  // INCOME | EXPENSE | IGNORE
classifyRow(row, rules)
```

| direction / 元数据 | flow | major | 分类动作 |
|---|---|---|---|
| `income` 且无退款角色 | `income` | `INCOME` | 只在收入类一级下选词 |
| `expense` | `expense` | `EXPENSE` | 只在支出类一级下选词 |
| `income` + `__refund_role='refund'` | `expense` | `EXPENSE` | 退款是支出冲减，绝不落收入所得 |
| `neutral` | `neutral` | `IGNORE` | `category='ignore'`，不进分类树 |

### 3.2 选词与兜底

```mermaid
flowchart TD
    A["classifyRow"] --> B{major = IGNORE ?}
    B -->|是| C["category=ignore<br/>__classify_ignored_by=status"]
    B -->|否| D{对方命中白名单 ?}
    D -->|是| E["direction=neutral<br/>category=ignore<br/>__classify_ignored_by=family"]
    D -->|否| F["文本 = counterparty + description + raw_category"]
    F --> G["强关键词：按 major 过滤一级后找最长命中"]
    G --> H{命中?}
    H -->|否| I["弱兜底词 ~：同样按 major 过滤"]
    I --> J{命中?}
    J -->|否| K["按大类兜底"]
    H -->|是| L["命中一级/二级"]
    J -->|是| L
    K --> M["INCOME → 收入所得/未分类"]
    K --> N["EXPENSE → 日常购物/未分类"]
```

- 收入侧一级：`收入所得` 或名称含“收入”的自定义一级（如 `兼职收入`）。
- 支出侧一级：其余一级分类。词库过滤与闸门兜底共用 `matchesMajor()`，不会出现“闸门按收入、选词按支出”的错位。
- 关键词优先级：强词先于弱词；用户词有加成；同分按一级/二级/关键词 sort，再按 id。
- 未命中：收入落 `收入所得/未分类`，支出落 `日常购物/未分类`（`FALLBACK_PRIMARY`）。
- 种子表在 `seeds/keywords.json`，规则页维护数据库 `category_keywords / family_accounts`；每次分类重新加载规则，改完立即生效。

### 3.3 一键重算

`reclassifyAll()`：

- 方向是账单事实：人工标记 `__manual_mark` 优先；否则沿用库内 `direction`（只在非 `income/neutral` 时归为 `expense`）。
- 用同一套 `classifyRow()` 重跑分类，不做老库方向还原分支。
- 只写真正变化的行，变更写 `change_log`。
- 白名单命中写 `neutral + ignore`，不再通过改写方向表达“忽略”。

---

## 4. 对账与状态变更

| 动作 | 触发 | 改什么 | 不改什么 | 撤销 |
|---|---|---|---|---|
| 退款对账 `refunds.ts` | 退款成功 / 银行摘要退款 | 原单金额（部分退款）、两笔 `category`、`__refund_applied`、`__refund_role` | `direction` 只做事实归位（交易关闭全额仍为 expense，退款为 income） | 靠元数据幂等；standalone 可重试 |
| 跨平台去重 `crossDedupe.ts` | 银行行与平台行疑似同笔 | 银行行 `category=ignore` + `__cross_dedup` | `direction` | `restoreCrossDedup()` 恢复分类，不恢复方向（方向从未变） |
| 内部转账 `internalTransfer.ts` | 家人名单 + 金额 + 时间窗 | 两行 `category=ignore`、对方名归一、`__internal_transfer` | `direction` | `restoreInternalTransfer()` 恢复分类与对方名 |
| 手工标记 `audit.ts` | 用户在流水页点忽略/收入/支出 | `direction`（三值）、`category`、`__manual_mark` | 原始账单列 | `restoreEntry()` 从 `change_log` 恢复 |
| 分类 `classify.ts` | 导入 / 一键重算 | `category`、`subcategory`、必要时 `neutral` | 金额、订单号、平台 | 一键重算可再次覆盖（人工标记除外） |

跨平台去重要点：

- 时间窗 4 小时；金额先精确到分分桶。
- 强锚点是卡尾号 `__funding_source.tail`；仅强锚点下允许 ≤5 元且 ≤5% 的红包/优惠差额。
- 银行一笔 = 平台多笔支出之和时，用 5 分钟紧窗、2–8 条明细、原始金额精确相加，记 `matchedBy='merged'`。

---

## 5. 展示与处理记录

- 流水金额列：`isCreditSide(row)` 按 `direction === 'income' && !isRefundEntry(row)` 判收入列；退款落支出侧但显示为正数入账颜色，未被计入的行灰显。
- 方向文案：`formatDirection()` 只输出 `支出 / 收入 / 不计收支`（`web/src/utils/format.ts`）。
- 流水备注标记：白名单、状态无效、跨平台重复、内部转账、退款、手工标记都从 `row.raw_json` 与 `change_log` 还原，不靠 `direction` 猜。
- 处理记录按对方分组，记录 `direction_before / direction_after / amount / category / reason`，所有非删除操作只在字段真变化时写一条。
- 金额区间筛选在流水页与自定义日期同一行；上下限自动交换。

---

## 6. 验证入口

| 类别 | 命令 / 文件 | 作用 |
|---|---|---|
| 单元测试 | `npm test` | 7 个脚本：P0、大类闸门、账户作用域、分类层级、内部转账、报表视图、处理记录 |
| 大类闸门 | `npm run check:major-class` | `flowOf / majorClassOf / classifyRow` 的闸门、兜底、退款侧、白名单 |
| 真实账单 | `npm run check:real-major-class` | 导入 8 份真实支付宝/微信账单，读 IndexedDB sqlite 实测分类归属 |
| 浏览器回归 | `npm run check:ledger-views`、`check:cross-dedupe`、`check:import-owner-prompt`、`check:mobile-layout` 等 | 真实 Chrome headless 验证 UI 与 DB |
| 报表浏览器 | `node tests/report-browser-check.mjs` | 收入/支出/结余三视图与退款冲减 |
| 处理记录浏览器 | `node tests/audit-browser-check.mjs` | 手工标记、恢复、文案 |
| 银行 PDF | `check:abc-pdf`、`check:icbc-pdf` | PDF 解析、余额链、退款识别 |

已验证结果（2026-12-17）：

- `npm test` 全绿，`npm run build` 通过。
- 真实账单 A1/A2：3389 行，收入 303 条全部归 `收入所得`，落支出类 0；支出/退款落 `收入所得` 0；A2 修正跨类词命中（学习教育 5→6、日常购物 694→693）。
- B 阶段后真实脚本复测通过；脚本中的 `income` 计数按 `direction` 统计，包含退款行，业务收入侧由 `incomeSideRows()` 排除退款角色。
- 浏览器回归全部通过；`audit-browser-check` 文案更新为“不计收支”。

---

## 7. 源码索引

| 层 | 关注点 | 文件 |
|---|---|---|
| 提取 | 平台识别入口 | `web/src/core/parsers/detect.ts` |
| 提取 | 适配器注册表 | `web/src/core/parsers/registry.ts` |
| 提取 | 解析层类型（对象 raw_json + FundingSource） | `web/src/core/parsers/types.ts` |
| 提取 | 表格通用解析 + 列映射 | `web/src/core/parsers/shared/table.ts` |
| 提取 | 方向/金额/时间/退款规则 | `web/src/core/parsers/shared/rules.ts` |
| 提取 | 5 个适配器 | `web/src/core/parsers/adapters/{alipay,wechat,jd,abc,icbc}.ts` |
| 提取 | 指纹 v3 | `web/src/core/parsers/shared/fingerprint.ts` |
| 提取 | 卡尾号解析 | `web/src/core/funding.ts` |
| 入口 | 数据库行类型（字符串 raw_json） | `web/src/core/types.ts` |
| 大类 | 计入口径（唯一真相来源） | `web/src/core/counting.ts` |
| 大类 | 退款对账 | `web/src/core/refunds.ts` |
| 大类 | 跨平台去重 / 合并扣款 | `web/src/core/crossDedupe.ts` |
| 大类 | 内部转账 | `web/src/core/internalTransfer.ts` |
| 分类 | 大类闸门 / 关键词 / 一键重算 | `web/src/core/classify.ts` |
| 分类 | 兜底常量 / 分类体系 | `web/src/core/constants.ts`、`web/src/core/taxonomy.ts` |
| 报表 | 三视图聚合 / 趋势洞察 | `web/src/core/reports.ts`、`analytics.ts`、`insights.ts` |
| 展示 | 流水页 | `web/src/pages/LedgerPage.tsx` |
| 展示 | 处理记录 | `web/src/pages/AuditPage.tsx` |
| 展示 | 导入预分类 | `web/src/pages/ImportPage.tsx` |
| 启动 | 播种与对账编排 | `web/src/hooks/useBootstrap.ts` |
