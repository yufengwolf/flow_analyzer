# Flow Analyzer 工程总览（分层架构 + 图表 + 字段映射）

> 目标：用最少的文字 + Mermaid 图 + 完整字段映射表讲清工程如何运转，并暴露当前设计的问题。
> 核心主张：**流水线应分三层**——① 数据提取层（识别平台、抽出每笔）→ ② 大类识别层（收入 / 支出 / 不计收支）→ ③ 分类关键词层（大类定死后再选词）。
> 当前实现把这三件事揉在一起，`direction` 一个字段塞了 5 种含义，是混乱的根源。
>
> **工作方式（2026-12-17 定案）**：文档驱动开发。先在本文件写清框架和改动方案，确认后再照文档改代码。
> 本文件是「唯一框架事实来源」；代码变更必须能在本文件找到对应条目。

---

## 0. 三层流水线总览

```mermaid
flowchart TD
    subgraph L1["① 数据提取层 · 账单文件 → 标准流水"]
        A1["账单文件<br/>xlsx / csv / pdf"] --> A2["平台识别<br/>逐适配器 match 表头或正文"]
        A2 --> A3["逐笔提取 + 字段统一<br/>ParsedRow"]
        A3 --> A4["指纹去重<br/>fingerprint v3"]
    end
    subgraph L2["② 大类识别层 · 三类定死"]
        B1["读带符号金额"] --> B2["收入 / 支出<br/>金额正负直接判"]
        B1 --> B3["不计收支<br/>最复杂：会反向改变原类型"]
        B3 --> B4["存疑数据<br/>标记待人工核查"]
    end
    subgraph L3["③ 分类关键词层 · 大类内选词"]
        C1["大类已定"] --> C2["收入行只在收入词库选"]
        C1 --> C3["支出行只在支出词库选"]
        C1 --> C4["不计收支行 → ignore"]
    end
    A4 --> B1
    B2 --> C1
    B3 --> C1
    B4 -.->|人工介入| B1
    C2 --> D["报表 / 图表 / 洞察"]
    C3 --> D

    classDef warn fill:#78350f,stroke:#f59e0b,color:#ffffff
    class B3,B4 warn
```

**顺序是硬约束**：大类没定死，绝不跑关键词。今天的问题正是分类（③）越过大类（②）先跑，才出现"收入掉进日常购物""支出掉进收入所得"。

---

## 1. 数据提取层

### 1.1 平台怎么识别

不是靠文件名，而是**注册表驱动的逐个试探**（`parsers/registry.ts` + `detect.ts`）。已有 5 个适配器：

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
    G --> H["若导入时指定 sourceHint<br/>则跳过试探，直接校验该适配器"]
```

- 表格平台用**宽松表头匹配**：每个 `required` 列归一化后能在某列子串里找到即可；取值时**精确优先，子串兜底**（`shared/table.ts` 的 `getField`）。
- 银行 PDF 靠正文特征串 + 按坐标切列（农行正向页用 x/y，工行旋转页用 axis/cross）。
- 银行 PDF 还会跑**余额链校验**（农行倒序 `余额−金额=下一行`，工行正序 `上行余额+金额=本行`），只报告不修改数据。
- 历史 source 还有 `douyin`，无解析器，但按平台参与跨平台去重。

### 1.2 ParsedRow 完整字段 × 5 平台映射表（核对用）

> 这张表是给人核对的：**左边是统一字段，右边是各平台原始列名/推导规则**。
> 表格平台（支付宝/微信/京东）走 `shared/table.ts::parseTableRows`，列映射写在 `adapters/<key>.ts` 的 `spec.fields`；
> 银行 PDF（农行/工行）各自实现 `toParsedRow`，从坐标分桶取列。
> 「—」表示该平台账单没有此列，字段由代码填空值。

| 统一字段 `ParsedRow` | 支付宝 `alipay` | 微信 `wechat` | 京东 `jd` | 农业银行 `abc` (PDF) | 工商银行 `icbc` (PDF) |
|---|---|---|---|---|---|
| `occurred_at` | `交易时间` → `parseDatetime` | `交易时间` → `parseDatetime` | `交易时间` → `parseDatetime` | `交易日期`(8位) + `交易时间`(6位) 拼装 | `交易日期`（同一格里含 `YYYY-MM-DD HH:mm:ss`，无时间补 `00:00:00`） |
| `amount` | `金额` → `parseAmount`（去 ¥/,/空格取绝对值；全额快照见下） | `金额(元)` → `parseAmount`；状态「已退款¥X」在快照里净额化 | `金额` → `parseAmount`；支持 `7499.00(已全额退款)`、`343.60(已退款166.18)` 后缀 | `交易金额`（带符号；去 `,¥￥空格` 后取绝对值，符号给方向） | `收入/支出金额`（带符号；去符号取绝对值） |
| `direction` | `收/支` → `mapDirection`；再被 `退款成功`/`交易关闭`/快照改写 | `收/支` → `mapDirection`；`已退款¥X` 走快照，不生成独立退款行 | `收/支` → `mapDirection`；`退款成功`/快照改写 | 金额符号判 `expense/income`；摘要含「退款」→ `refund`；`shouldIgnore` → `ignore` | 同左：金额符号 + `摘要`退款判定 + `shouldIgnore` |
| `source` | 固定 `alipay` | 固定 `wechat` | 固定 `jd` | 固定 `abc` | 固定 `icbc` |
| `counterparty` | `交易对方` | `交易对方` | `商户名称` | `对手信息`（值 `--` → 空） | `对方户名`（值 `--` → 空） |
| `description` | `商品说明` | `商品`（子串匹配也可能命中「商品说明」） | `交易说明` | `交易附言` 去掉开头 `XX123...` 单号；空则回落 `交易摘要` | `摘要`；空则回落 `对方户名` |
| `raw_category` | `交易分类` | `交易类型` | `交易分类` | `交易摘要` | `摘要` |
| `category` | 空 → 导入时 `classifyRows` 填 | 同左 | 同左 | 同左 | 同左 |
| `subcategory` | 空 → 导入时 `classifyRows` 填 | 同左 | 同左 | 同左 | 同左 |
| `payment_method` | `收/付款方式` | `支付方式` | `收/付款方式` | `交易渠道` | `渠道` |
| `status` | `交易状态` | `当前状态` | `交易状态` | `交易摘要` | `摘要` |
| `order_id` | `交易订单号` → `商家订单号` | `交易单号` → `商户单号` | `交易订单号` → `商户订单号` | `日志号`（**银行没有订单号**） | `序号`（**银行没有订单号**） |
| `funding_source` | `parseFundingFromPayment(收/付款方式)` | `parseFundingFromPayment(支付方式)` | `parseFundingFromPayment(收/付款方式)` | `parseFundingFromAccount(账户,'abc')` 取末 4 位 | `parseFundingFromAccount(卡号,'icbc')` 取末 4 位 |
| `raw_json` | 整行原始列 + `__account_scope`/`__funding_source`/`__refund_snapshot` | 同左 | 同左 | 9 个原始列 + `户名/账户/电子流水号` + 上述 `__` 字段 | 12 个原始列 + `户名/卡号/起止日期` + 上述 `__` 字段（详见 §1.3） |
| `fingerprint()` | `auto`：有订单号 → 订单+金额+时间+对方+说明哈希；无 → 整行哈希 | 同左 | `row`：订单号 + **整行 raw_json 哈希**（同订单多商品/分期各自独立） | `row`：日志号 + 整行哈希，作用域 `户名\|账户` | `row`：序号 + 整行哈希，作用域 `户名\|账号` |

### 1.3 各平台 raw_json 原始键清单（完整，用于核对内部字段）

`raw_json` 有两层内容：**原始列**（进指纹哈希、可追溯）和 `__` 前缀的**内部元数据**（不进指纹哈希）。
下表列出每个平台实际写入 `raw_json` 的键名；内部元数据的含义见 §1.4。

| 平台 | `raw_json` 原始键（按代码写入顺序） |
|---|---|
| 支付宝 `alipay` | 表头所有列（归一化后，如 `交易时间/交易对方/商品说明/金额/收/支/交易状态/交易分类/收/付款方式/交易订单号/商家订单号` …） |
| 微信 `wechat` | 表头所有列（如 `交易时间/交易对方/商品/金额(元)/收/支/当前状态/交易类型/支付方式/交易单号/商户单号` …） |
| 京东 `jd` | 表头所有列（如 `交易时间/商户名称/交易说明/金额/收/支/交易状态/交易分类/收/付款方式/交易订单号/商户订单号` …） |
| 农行 `abc` | `交易日期`、`交易时间`、`交易摘要`、`交易金额`、`本次余额`、`对手信息`、`日志号`、`交易渠道`、`交易附言`、`户名`、`账户`、`电子流水号` |
| 工行 `icbc` | `交易日期`、`账号`、`储种`、`序号`、`币种`、`钞汇`、`摘要`、`地区`、`收入/支出金额`、`本次余额`、`对方户名`、`对方账号`、`渠道`、`户名`、`卡号`、`起止日期` |

内部元数据（5 个来源都可能写，也可由后续对账补写）：

| 键 | 写入方 | 内容 | 作用 |
|---|---|---|---|
| `__account_scope` | 所有适配器 | `户名\|账户`（表格取 `table.meta.scope`，常为空） | 指纹跨账号隔离；退款配对时校验同账户 |
| `__funding_source` | 所有适配器（有银行卡时） | `{bank, bankLabel, tail, raw}` | 跨平台去重的强锚点；虚拟账户（零钱/余额宝/花呗）不写 |
| `__refund_snapshot` | 表格适配器 | `{original, refunded, kind:'full'\|'partial', note}` | 平台账单自带的「已全额退款/已退款¥X」信息 |
| `__refund_applied` | `refunds.ts` | `{applied, action, targetId, refundId, offset, closedOrder…}` | 退款对账结果，决定是否计入 |
| `__cross_dedup` | `crossDedupe.ts` | `{applied, platform, platformId, restored…}` | 跨平台重复，银行侧退出统计 |
| `__internal_transfer` | `internalTransfer.ts` | 内部往来配对标记 + `restored` | 家人间转账不计收支 |
| `__classify_ignored_by` | `classify.ts` | `status` / `family` | 分类层把行判为忽略的原因 |
| `__manual_mark` | `audit.ts` | `{direction, reason, marked_at}` | 人工标记，重算时最高优先级 |

### 1.4 归一化规则（决定映射表里的值怎么算出来）

| 规则 | 实现 | 要点 / 坑 |
|---|---|---|
| 文本归一化 | `normalize()` | 去 tab/BOM、全角括号转半角；**保留 `*`**（支付宝退款单号 `原单号*后缀` 靠它配对） |
| 时间 | `parseDatetime()` | 兼容 `2026-04-25T17:30:16` / `2026-4-25 17:30`；比较用 `toEpoch()` 按 UTC |
| 金额 | `parseAmount()` | 取绝对值；全额快照**指纹按 0 算**（防老库指纹漂移），但**库内 amount 保留原金额**（可追溯） |
| 退款快照 | `refundSnapshot()` | 一处读取金额后缀或状态，避免重复扣减；全额 → `kind=full`；部分 → 净额 |
| 方向 | `mapDirection()` | `支出→expense`、`收入→income`、`不计收支///转账→transfer`，其余一律 `expense`（兜底偏支出） |
| 忽略 | `shouldIgnore()` | 零金额 / `transfer` / 状态含 `交易关闭\|对方已退还\|已全额退款\|已关闭` |
| 独立退款行 | `isRefundRow()` | 只认 `退款成功\|退款退` 且金额 > 0；微信「已退款¥X」**不进** refund 池 |
| 银行退款 | `isBankRefund()` | 摘要含「退款」且不含「退款失败/未成功」；银行无状态列 |
| 卡尾号 | `parseFundingFromPayment/Account()` | 银行别名表 15 家；括号里 4-6 位优先，账号取末 4 位；虚拟账户无尾号 |
| 指纹 | `computeFingerprint()` | `v3\|source\|scope\|orderId\|…`；`__` 内部字段不进哈希；`row` 模式整行哈希 |
| 余额链 | `checkBalanceChain()` | 农行 `desc`（本行余额−带符号金额=下一行）、工行 `asc`（上行余额+带符号金额=本行）；只报告不改数据 |

**这一层的问题**：`amount` 在表格平台取了绝对值，资金流向被单独塞进 `direction`；银行 PDF 却用金额符号判方向。两种口径并存，是后面一切方向混乱的源头。

### 1.5 导入时序（P0 的影响面从这里看）

```mermaid
sequenceDiagram
    participant UI as ImportPage
    participant D as detectAndParse
    participant C as classifyRows
    participant DB as IndexedDB
    participant B as useBootstrap
    UI->>D: detectAndParse(file)
    D-->>UI: ParsedRow[] (direction 已含 refund/ignore)
    UI->>C: classifyRows(rows) ① 此时大类未定死
    C-->>UI: category/subcategory 已填
    UI->>DB: 入库
    B->>DB: reconcileCrossDedupe() ② 跨平台去重
    B->>DB: reconcileRefunds() ③ 退款对账
    Note over C,B: ① 早于 ②③ → 分类越过大类边界
```

---

## 2. 大类识别层（最关键的层）

三大类：**收入 / 支出 / 不计收支**。判定只看两个东西：带符号金额 + 原始"不计收支/转账"标记。**此层零关键词**。

```mermaid
flowchart TD
    A["标准流水 ParsedRow"] --> B{读带符号金额 + 原始标记}
    B -->|金额 > 0 且是真实收入| INC["收入 INCOME"]
    B -->|金额 < 0 且是真实支出| EXP["支出 EXPENSE"]
    B -->|金额 0 / 不计收支 / 转账| IGN["不计收支 IGNORE"]
    INC --> NOTE["⚠ 三类一旦定下<br/>后续任何处理都不改资金流向"]
    EXP --> NOTE
    IGN --> NOTE
```

### 2.1 收入 / 支出：简单，按金额正负

这两类判断直接。真正麻烦的是第三类。

### 2.2 不计收支：最复杂，且会反向改变已判好的类型

与"把某行单独标成 ignore"不同，**不计收支往往成对出现**：一笔退款必然对应一笔原支出，两者要**一起**退出统计，否则账目失衡。这是它比收入/支出复杂得多的根本原因。

```mermaid
flowchart TD
    A["一笔退款出现"] --> B{能找到原单?}
    B -->|找到, 全额退款| C["原支出 + 退款行<br/>一正一负都退出统计<br/>两笔都 ignore"]
    B -->|找到, 部分退款| D["只改原支出金额为净额<br/>退款行退出统计<br/>原支出仍是支出"]
    B -->|找不到原单| E["⚠ 存疑：保留独立退款行<br/>标记待人工核查"]
    B -->|原单无效| F["两边都 ignore<br/>购物金充值等真无效"]

    G["银行合并扣款"] --> H{能在平台找到明细?}
    H -->|找到| I["银行行去重退出<br/>平台明细保留"]
    H -->|找不到| J["⚠ 存疑：银行行可能是<br/>漏配的重复扣款"]

    classDef warn fill:#78350f,stroke:#f59e0b,color:#ffffff
    class E,J warn
```

| 场景 | 对原类型的影响 | 当前处理 | 是否够清楚 |
|---|---|---|---|
| 全额退款 | 原支出 + 退款两笔都从支出/收入变不计收支 | 两笔 `direction` 已被改成 `ignore`，靠元数据还原方向 | 方向被覆盖，依赖老库迁移补救 |
| 部分退款 | 原支出金额改净额，仍算支出；退款退出 | 净额化原单，退款配对后不计入 | 靠 `raw_json` 标记，分散 |
| 跨平台重复 | 银行那笔从支出变不计收支 | 银行行 `direction='ignore'` + `__cross_dedup` | 直接写死方向 |
| 转账/不计收支 | 本来就退出 | `mapDirection` 直接给 `transfer` | transfer 是第五种混装值 |
| 白名单 / 交易关闭 | 从支出变不计收支 | `shouldIgnore` → `direction='ignore'` | 方向丢失 |

**用户要的正确模型**：不计收支是一个**正交状态**，只写元数据，绝不覆盖资金的收入/支出本质。一笔"被全额退款的支出"，本质仍是支出，只是当前不计入统计。

### 2.3 存疑数据：必须标记出来给人看，而不是静默 ignore

这是当前最需要补的一环。**找不到原单、银行找不到平台，不能当成"已处理"丢进 ignore 了事**——那等于把算法的不确定性藏起来，永远无法改进。应统一进一个"待核查"队列，人工确认后反过来喂给算法。

```mermaid
flowchart TD
    A["大类判定中的不确定情况"] --> B["退款找不到原单<br/>action=standalone"]
    A --> C["银行卡支付在平台找不到<br/>cross-dedupe no-match"]
    A --> D["全额快照 / 交易关闭等<br/>需确认是否真无效"]
    B --> E["统一写入待核查清单<br/>理由 + 金额 + 对方 + 时间"]
    C --> E
    D --> E
    E --> F["人工查看：确认 / 手动配对 / 忽略"]
    F --> G["确认结果写回<br/>作为算法改进样本"]
    F -.->|下次导入| H["算法据此调整匹配规则"]

    classDef warn fill:#78350f,stroke:#f59e0b,color:#ffffff
    class B,C,D,E warn
```

**现状**（碎片化，无统一入口）：

| 存疑情况 | 现在的标记 | 在哪能看到 | 缺什么 |
|---|---|---|---|
| 退款找不到原单 | `__refund_applied.action='standalone'`、`retryable=true` | 流水页备注"未找到原单·独立退款"；处理记录"独立退款待配对"(琥珀) | 没有汇总清单，下次导入会重试但无人工确认闭环 |
| 银行找不到平台 | `crossDedupe.details` 里 `action='no-match'`，仅计数 | 只在导入结果提示"去重失败，可在处理记录查看" | 无逐笔待办，默认当真实支出 |
| 平台全额快照/交易关闭 | `direction='ignore'` + 元数据 | 流水页备注 | 与真无效混在一起，难分辨 |

---

## 3. 分类关键词层（大类定死之后）

只有大类=收入或支出时才跑。**收入行只在收入词库选词，支出行只在支出词库选词，不计收支行不参与分类**。兜底也分方向。

```mermaid
flowchart TD
    A["大类已定的行"] --> B{哪一大类?}
    B -->|收入| C["只扫收入类词库<br/>优先级：长词 > 普通词 > 弱兜底词~"]
    B -->|支出| D["只扫支出类词库<br/>优先级：长词 > 普通词 > 弱兜底词~"]
    B -->|不计收支| E["category=ignore<br/>不进分类树"]
    C --> F{命中?}
    F -->|是| G["→ 收入所得 / 具体收入类"]
    F -->|否| H["兜底 → 收入所得 / 其他收入"]
    D --> I{命中?}
    I -->|是| J["→ 具体支出类"]
    I -->|否| K["兜底 → 日常购物"]
```

分类细节（当前实现，本层逻辑本身问题不大）：
- 一级分类 = 收入所得 / 日常购物 / 人情往来 / …；二级 = 各子类；关键词种子在 `seeds/keywords.json`。
- 弱兜底词以 `~` 开头，仅在普通词全不命中时参与，避免宽泛词吞掉具体消费。
- 同分命中按种子定义的顺序裁决；改名一级级联更新二级/关键词/历史流水。

**本层的问题不在自己，而在被调用的时机**：当前 `classifyRow` 在方向尚未锁死时就执行，且 `FALLBACK_PRIMARY='日常购物'` 对所有方向生效——收入未命中关键词也会掉进日常购物。真实库 12308 行：收入 1069 条里 181 条进日常购物、513 条进人情往来，仅 351 条进收入所得；另有 3 条"发票抽奖冲红退款"支出被收入词库的"退款"命中，进了收入所得。根因就是分类跨过了大类边界。

---

## 4. 当前 `direction` 字段的混乱（核心症结）

```mermaid
flowchart TD
    D["direction 一个字段"] --> E["expense 支出"]
    D --> I["income 收入"]
    D --> T["transfer 转账/不计收支"]
    D --> G["ignore 忽略 ← 是否计入塞进来了"]
    D --> R["refund 退款 ← 角色塞进来了"]

    E --> M["本应只有 3 类：<br/>收入 / 支出 / 不计收支"]
    I --> M
    T --> M
    G --> X["混装了是否计入"]
    R --> Y["混装了退款角色"]

    classDef bad fill:#7f1d1d,stroke:#ef4444,color:#ffffff
    class G,R,X,Y bad
```

一个字段同时承担三件正交的事：

| 语义 | 当前的表达 | 应该的表达 |
|---|---|---|
| 资金流向（收入/支出/中性） | `income` / `expense` | 保留，看金额正负 |
| 是否计入统计 | 覆盖成 `ignore` / `transfer` | 独立到 `raw_json` 元数据，由 `isCounted()` 判定 |
| 退款角色 | `refund` | 独立元数据 |

**后果**：
- 全额抵消两笔的 `direction` 被改成 `ignore`，退款"钱进来"的信息丢失，流水页只能按"非 income 即支出"渲染 → 退款落到支出列（历史 bug）。
- 为补救又写了老库迁移：启动时按元数据把 `ignore` 还原成 `expense/refund`。
- 计入口径 `isCounted()` 不得不在 5 个值上再叠一堆 `raw_json` 判断，规则散落在 `refunds.ts`、`crossDedupe.ts`、`classify.ts`、`counting.ts` 四处。

**目标模型**：`direction` 收敛为「收入 / 支出 / 不计收支」三类（或直接只用金额正负 + 一个独立的 `counted` 状态）；忽略、退款、去重全部作为正交元数据；报表只认一个口径。

---

## 5. P0 简单适配方案与影响评估（先文档，确认后改代码）

> P0 两件事：① `direction` 混装；② 大类与分类解耦。
> 用户关心：**是否会影响后面的逻辑**。结论：**改读取口径不动写入语义 → 不影响；一旦把 `ignore/refund` 从 `direction` 移走 → 会波及 8 处读取，必须同步适配 + 老库迁移**。
> 因此采用「薄适配层 + 分阶段」，不一次性重写 schema。

### 5.1 影响面清单（谁在读 `direction`）

| 位置 | 现在怎么读 | 改动敏感度 | 适配方式 |
|---|---|---|---|
| `core/counting.ts` | `isCounted()` 先排除 `ignore/transfer`，再叠 4 类元数据 | 高 | 改为唯一口径：`flow + counted` 派生；旧值兼容映射 |
| `core/analytics.ts` | `direction==='income'` / `expense‖refund` 且 `isCounted()` | 高 | 改读派生函数，报表口径不变 |
| `core/insights.ts` | 同 analytics，支出侧含 `refund` | 高 | 同上 |
| `core/classify.ts::classifyRow` | 入口 `direction==='ignore'` 早退；白名单**改写 direction**；`refund` 误命中收入词库时兜底 | 高 | 闸门读大类；白名单只写元数据；删改方向 |
| `core/classify.ts::rebuildDirection` | 从 raw_json + 状态重建 5 值方向，含 3 条历史特判 | 高 | 保留为兼容层，输出新模型；老库重算入口不变 |
| `core/refunds.ts` / `core/crossDedupe.ts` | 直接写 `direction='ignore'`，靠元数据还原 | 高 | 先写元数据、方向保持不变；老库迁移继续兜底 |
| `pages/LedgerPage.tsx` | 按 `direction` 上色 / 分列 / 筛选，灰显靠 `isCounted()` | 中 | 展示改读 `flow`，列归属不变 |
| `core/parsers/*` | 解析时给 `refund/ignore/transfer` | 中 | 提取层保留原值，新增中性大类字段 |
| `core/types.ts` / `parsers/types.ts` | **两个不同的 `ParsedRow` 定义**（前者 `raw_json: string`、后者对象且带 `funding_source`） | 中 | P0 同时合并为单一类型，避免继续漂移 |
| fakeStorage / 测试正则 | 字面量 `SET direction='ignore'` | 低 | 兼容旧枚举到新字段的映射，测试不改语义 |

### 5.2 P0-A：大类闸门（先做，风险最低）

不改任何枚举值、不改已有 `direction` 写入路径，只在分类前加一层派生：

```ts
// A1 已实现于 web/src/core/classify.ts
type Flow = 'income' | 'expense' | 'neutral'       // 三大类：资金流向
function flowOf(row): Flow                        // 读 direction + 金额符号 + 元数据
function isCounted(row): boolean                  // 读元数据，唯一计入口径（A1 未动）
function majorClassOf(row): 'INCOME' | 'EXPENSE' | 'IGNORE'  // 分类层唯一入口
```

`refund` 归 `EXPENSE` 侧：它是支出冲减，和 `analytics/counting` 的支出侧保持一致，绝不是收入。
`ignore/transfer` 归 `IGNORE`：不参与分类；`__refund_snapshot.kind='full'` 永远不计收支；`__refund_applied` 已凑齐的交易关闭单可按元数据还原老库方向。

| 阶段 | 改什么 | 不改什么 | 影响 | 状态 |
|---|---|---|---|---|
| A1 | 新增 `flowOf()` / `majorClassOf()`，`classifyRow()` 入口先过闸门；未命中或跨大类命中一律按大类兜底（`INCOME→收入所得/未分类`、`EXPENSE→日常购物/未分类`） | 枚举值、入库流程、`isCounted()`、`direction` 写入路径 | 收入不再落日常购物/人情往来；退款不再落收入所得 | **已完成 2026-12-17** |
| A2 | 词库扫描按大类限定：收入行只扫收入词，支出行只扫支出词 | 关键词表结构 | 自定义收入类细分、避免跨类词命中 | 待做 |
| A3 | `reclassifyAll()` 走同一闸门；`rebuildDirection()` 输出兼容旧枚举 | 重算入口 | 历史库可一键修复，可回滚 | 待做（A1 已让重算走同一 `classifyRow`） |

**为什么 A 阶段不影响后面的逻辑**：`direction` 仍保留 5 值，去重/退款对账/老库迁移全部照旧；新增函数只被分类层调用，报表口径未变。

**A1 落地记录（2026-12-17）**：
- 代码：`web/src/core/classify.ts` 新增 `flowOf/majorClassOf/matchesMajor/fallbackForMajor`；`pickTaxonomy()` 返回 `hit` 供闸门区分「未命中」与「命中兜底词」；白名单仍写 `direction='ignore'`（原路径保留）。
- 种子表 `收入所得` 只有二级「未分类」（无「其他收入」），故收入兜底为 `收入所得/未分类`。
- 回归：`web/tests/major-class.test.mjs`，已加入 `npm test`，另加 `npm run check:major-class`；全套 7 个单元脚本 + `npm run build` 通过。
- 真实验证：`web/tests/real-major-class.mjs` 导入 8 份真实支付宝/微信账单（2023–2026），读 IndexedDB 内 sqlite 实测：3389 行，收入 303 条**全部**归「收入所得」（落支出类 0），支出/退款落「收入所得」0。未发假数据、未用 state 自证。

### 5.3 P0-B：`direction` 收敛（A 稳定后再做）

| 步骤 | 动作 | 必须同步 |
|---|---|---|
| B1 | 给 `LedgerEntry`/`ParsedRow` 增加 `flow` 列（或由元数据派生），`direction` 保持原值写入 | 两处类型定义合并；SQL schema 兼容旧库 |
| B2 | `isCounted()` 改为唯一真相来源；`analytics/insights/LedgerPage` 改读 `flow + isCounted()` | 三个消费方一次改完，避免双口径并存 |
| B3 | `refunds.ts`/`crossDedupe.ts`/`classify.ts` 停止覆盖 `direction`，只写元数据 | 老库迁移继续按元数据还原；`rebuildDirection()` 保留 |
| B4 | 存量数据跑一次迁移 + `reclassifyAll()`，对比报表总量不变 | 备份数据库；回归测试真实库 12308 行 |

### 5.4 P0 验收标准（照此核对，不靠自证）

- 真实库 12308 行：收入 1069 条中进「收入所得」应显著上升，进「日常购物/人情往来」应归零；支出进「收入所得」应为 0。
  - A1 实测（8 份真实支付宝/微信账单、3389 行）：收入 303 条全部进「收入所得」，进支出类 0；支出/退款进「收入所得」0。完整 12308 行（含银行 PDF）待 A3 重算时复核。
- 全额退款两笔：方向一正一负保持不变，`isCounted()` 均为 false；流水页退款显示在收入侧、灰色。
- 跨平台去重 / 合并扣款 / 内部转账：计数与今日一致（`check:*` 回归脚本全绿）。
- 老库重算前后总支出/总收入金额一致，只改分类与展示，不改金额。

---

## 6. 待重构清单

| 优先级 | 议题 | 现状 | 目标 | 文档章节 |
|---|---|---|---|---|
| P0 | 大类与分类解耦 | A1 已完成；A2/A3 待做 | A1 闸门上线 → A2 词库按大类限定 → A3 重算走闸门 | §5.2 |
| P0 | `direction` 混装 | 5 值塞了流向+计入+角色 | B1→B4 收敛，元数据正交 | §5.3 |
| P1 | 忽略反向改类型 | 直接覆盖 `direction='ignore'` | 正交状态，方向永保原值 | §5.3 B3 |
| P1 | 存疑数据无统一入口 | standalone 分散、no-match 无待办 | 统一"待核查清单"，人工确认闭环 | §2.3 |
| P1 | ParsedRow 双定义 | 两个接口字段不一致 | 合并为单一类型 | §5.1 |
| P2 | 提取层金额口径 | 表格取绝对值、银行看符号 | 统一保留带符号金额 | §1.4 |
| P2 | 人情往来归属 | 513 条收入落在支出类下 | 待定：收入子类 or 独立往来类 | §3 |
| P2 | 不计收支展示 | 靠 `transfer/ignore` 枚举 | 待定：保留枚举 or 纯元数据 | §5.3 |

---

## 7. 源码索引

| 层 | 关注点 | 文件 |
|---|---|---|
| 提取 | 平台识别入口 | `web/src/core/parsers/detect.ts` |
| 提取 | 适配器注册表 | `web/src/core/parsers/registry.ts` |
| 提取 | 统一行结构 / Adapter 接口 | `web/src/core/parsers/types.ts` |
| 提取 | 表格通用解析 + 列映射 | `web/src/core/parsers/shared/table.ts` |
| 提取 | 方向/金额/时间/退款规则 | `web/src/core/parsers/shared/rules.ts` |
| 提取 | 5 个适配器（列映射见各 spec） | `web/src/core/parsers/adapters/{alipay,wechat,jd,abc,icbc}.ts` |
| 提取 | 指纹 v3 | `web/src/core/parsers/shared/fingerprint.ts` |
| 提取 | 卡尾号解析 | `web/src/core/funding.ts` |
| 大类 | 计入口径（唯一真相来源） | `web/src/core/counting.ts` |
| 大类 | 退款对账 | `web/src/core/refunds.ts` |
| 大类 | 跨平台去重 / 合并扣款 | `web/src/core/crossDedupe.ts` |
| 大类 | 内部转账 | `web/src/core/internalTransfer.ts` |
| 分类 | 关键词分类 / 大类闸门 / 重算 / `rebuildDirection` | `web/src/core/classify.ts` |
| 分类 | 兜底常量 | `web/src/core/constants.ts` |
| 分类 | 分类体系表 | `web/src/core/taxonomy.ts` |
| 测试 | A1 闸门单元回归 | `web/tests/major-class.test.mjs` |
| 测试 | A1 真实账单验证（读 sqlite 实测） | `web/tests/real-major-class.mjs` |
| 展示 | 流水页备注/撤销/方向列 | `web/src/pages/LedgerPage.tsx` |
| 展示 | 处理记录 | `web/src/pages/AuditPage.tsx` |
| 展示 | 导入预分类时序 | `web/src/pages/ImportPage.tsx` |
| 展示 | 报表 / 洞察消费方向 | `web/src/core/analytics.ts`、`web/src/core/insights.ts` |
| 启动 | 播种与对账编排 | `web/src/hooks/useBootstrap.ts` |
