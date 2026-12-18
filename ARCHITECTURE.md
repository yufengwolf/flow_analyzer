# Flow Analyzer 工程架构（最终态）

> 技术栈：React 19 + Vite + TypeScript + sql.js + IndexedDB + ECharts + Tailwind + i18n。
> 部署形态：纯静态；账单与数据库只在浏览器本地，不上传。
> 工作方式：文档驱动开发。本文件是**框架事实来源**；代码变更必须能在本文件找到对应设计。历史方案不要写回本文，去 git 记录看。

## 本架构的五条硬约束

1. `direction` 只有 `income / expense / neutral`，表达**资金流向**，不再塞入“是否计入”“退款角色”“忽略/转账状态”。
2. `isCounted()` 是全应用**唯一计入口径**；去重、退款、内部转账、消费信贷清偿、手工标记等状态全部正交写在 `raw_json` 元数据里。
3. 分类前必须先过**大类闸门**：收入行只扫收入词，支出行只扫支出词，不计收支行不参与分类。
4. 对账动作**不改写资金方向**；只改分类、金额、对方名和元数据。人工标记方向具有最高优先级。
5. `direction` 收敛不做老库兼容层；历史值回退到三值由 `rebuildDirection()` 统一处理，回滚靠 git。
6. 处理分**两阶段**：阶段一单账单内部（并行、只看本文件），阶段二全库聚合（跨平台去重 / 退款 / 内部转账 / 存疑）。ignore 分前后，唯一标准是"判断所需信息是否在本账单内"。
7. **平台为主、银行卡为补充**：业务语义由平台承载，银行只是补充通道。存疑的语义是"**平台侧本该有一笔，却没对上**"，不是"银行行没配上平台"。因此银行行（**支出或收入**）只有文本明确标注了**当前已支持平台**（支付宝 / 微信·财付通 / 京东）才存疑；线下刷卡、工资、未支持平台（叮咚 / 拼多多 / 美团 / 抖音）都是唯一记录、准确，**不存疑**。真实账单中支付宝 / 财付通退款也会入账到银行卡，同样需要平台侧对账。支持平台集合从 `ADAPTERS` 的 `family='platform'` 派生，新增适配器自动纳入。存疑是正交轴，**默认不影响计入**。
8. **消费信贷还款是清偿、不是新支出**：信用卡 / 花呗 / 白条 / 月付的还款，对应消费已在平台账单计过一次，银行这笔只是清偿，再计一次就是重复 → 阶段一打 `__settlement` 元数据，不计收支也不存疑。房贷 / 车贷月供是大额真实支出（主要还利息、无平台承载），由词库 `keep` 豁免，照常计入。
9. **混合支付金额天然不等，多来源只作线索、不自动抵消**：支付宝 / 微信「收/付款方式」用 `&` 拼接多来源（银行卡 + 余额宝 + 立减金 / 优惠）。平台记的是订单全额，银行只记它实际扣的那一段，两者金额必然不同——精确金额匹配在这里失效。阶段一把多来源拆成 `__funding_split` 元数据并展示；阶段二对金额闸门失败的银行行，用「同卡尾号 + 时间窗」找金额不等的疑似订单，记为 `bank-unmatched` 存疑并附 `__funding_candidate` 候选清单供人工核实。**绝不按候选自动扣减金额，绝不反推各来源的分摊额**（平台分摊规则是黑盒，硬算即构造数据）。

---

## 0. 最终流水线总览

```mermaid
flowchart TD
    subgraph S1["阶段一 · 单账单内部（并行，只看本文件）"]
        A["账单文件<br/>xlsx / csv / pdf"] --> B["detectAndParse<br/>registry 逐适配器试探"]
        B --> C["ParsedRow<br/>三值方向 + raw_json 角色标记"]
        C --> D["classifyRows<br/>大类闸门 → 大类内选词"]
    end
    C --> C2["parseFundingSplit<br/>多来源 → __funding_split"]
    D --> E["写入 IndexedDB / sql.js"]
    subgraph S2["阶段二 · 全库聚合（串行，全库扫描）"]
        E --> I["reconcileInternalTransfers<br/>家人往来 → __internal_transfer"]
        I --> F["reconcileCrossDedupe<br/>银行重复 → __cross_dedup"]
        F --> G["reconcileRefunds<br/>退款配对 → __refund_applied"]
        G --> V["reconcileReview<br/>未匹配 → __review 存疑"]
        V --> W["reconcileFundingCandidates<br/>混合支付线索 → __funding_candidate"]
        W --> H["removeZeroAmountEntries<br/>清理零金额"]
    end
    H --> J["报表 / 图表 / 洞察 / 流水"]

    classDef core fill:#1e3a5f,stroke:#60a5fa,color:#ffffff
    class C,C2,D,F,G,V,W core
```

**读取顺序是硬约束**：

- 阶段一（导入，`web/src/pages/ImportPage.tsx`）：`detect → parse → classify → 入库`，逐账单独立。
- 阶段二（导入尾 + 启动，`ImportPage.tsx` / `useBootstrap.ts`）：`内部转账 → 去重 → 退款 → 存疑 → 混合支付候选 → 清零金额`，全库扫描、幂等。
- 阶段一早于阶段二不冲突：分类闸门读解析时已定的三值方向与 `__refund_role`，聚合不改方向。
- 报表、图表、洞察、流水展示统一通过 `counting.ts` 读取，不各自解释 `direction`。
- `reconcileReview`（存疑标记）已落地（`web/src/core/review.ts`），阶段二末尾全库扫描、幂等，设计见 §4.2。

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
| `funding_split`（派生，写 `raw_json.__funding_split`） | `parseFundingSplit(收/付款方式)`：`&` 拆段 | `parseFundingSplit(支付方式)`：`&` 拆段 | `parseFundingSplit(收/付款方式)`：`&` 拆段 | — （银行无多来源拼串） | — （银行无多来源拼串） |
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
| `__funding_split` | 表格适配器（有 `&` 多来源时） | `{raw, sources:[{kind,raw,label?,bank?,tail?}], mixed, count}` | 混合支付线索；阶段二候选关联 + 流水页展示；不参与金额计算 |
| `__refund_role` | 表格 / 银行适配器、`refunds.ts` | 固定 `'refund'` | 标记“钱进来的这一行是退款”，报表按负支出冲减，绝不虚增收入 |
| `__refund_snapshot` | 表格适配器 | `{original, refunded, kind:'full'\|'partial', note}` | 账单自带的“已全额退款 / 已退款¥X”信息 |
| `__not_counted` | 解析层 | `'status'` / `'direction'` | 交易状态无效或原始不计收支；方向保持原值 |
| `__refund_applied` | `refunds.ts` | `{applied, action, targetId, refundId, offset, closedOrder…}` | 退款对账结果，决定两笔是否计入 |
| `__cross_dedup` | `crossDedupe.ts` | `{applied, platform, platformId, matchedBy, restored…}` | 银行侧重复流水；撤销后 `restored=true` |
| `__internal_transfer` | `internalTransfer.ts` | `partnerId / original / restored…` | 家人内部往来；撤销后恢复分类与对方名 |
| `__settlement` | `parsers/shared/settlement.ts`（阶段一分类时） | `{kind:'consume-repay', word, field, original:{category,subcategory}, applied, restored?, at}` | 消费信贷还款（清偿）；`isCounted()` 排除，撤销恢复原分类 |
| `__classify_ignored_by` | `classify.ts` | `'status'` / `'family'` | 分类层把行判为不计收支的原因 |
| `__manual_mark` | `audit.ts` | `{direction, reason, marked_at}` | 人工标记；重算时最高优先级 |
| `__funding_candidate` | `fundingCandidate.ts`（阶段二） | `{candidates:[{id,source,amount,occurred_at,description,fundingSplit,reason}], at}` | 金额闸门失败的银行行的疑似混合支付订单清单；纯线索，不自动抵消、不改金额方向；随行去重/配对成功而清除 |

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
| 混合支付拆分 | `parseFundingSplit()` | 按 `&` 拆段；每段判 `bank`（银行+尾号）/ `virtual`（余额宝/零钱/花呗）/ `discount`（立减金/优惠/红包）；≥2 段记 `mixed=true`；只记录不拆金额 |
| 指纹 | `computeFingerprint()` | `v3\|source\|scope\|orderId\|…`；`__` 内部字段不进哈希；`row` 模式整行哈希 |
| 余额链 | `checkBalanceChain()` | 农行 `desc`、工行 `asc`；只报告不改数据 |

### 1.5 两阶段处理：单账单内部 → 全库聚合

处理模型分两阶段，这是理解"为什么有些判断在入库前、有些在入库后"的钥匙。

```mermaid
flowchart LR
    subgraph P1["阶段一 · 单账单内部（并行，互不可见）"]
        F1["微信账单<br/>解析 → 大类 → 分类 → 指纹去重"]
        F2["支付宝账单"]
        F3["京东 / 银行账单"]
    end
    F1 --> DB
    F2 --> DB
    F3 --> DB
    DB[("ledger_entries<br/>全部行先入库")]
    DB --> P2
    subgraph P2["阶段二 · 全库聚合（串行，全库扫描）"]
        R1["跨平台去重"]
        R2["退款对账"]
        R3["内部转账"]
        R4["存疑标记"]
    end
```

**阶段一（只看本账单，判断"内在属性"）**：识别平台 → 解析归一化 → 大类闸门 → 大类内选词 → 单文件指纹去重。此阶段就能定的 ignore：0 元行、交易状态关闭/已全额退款、白名单家人、原始不计收支或转账。这些结论与别的账单导没导入无关。

**阶段二（全库扫描，判断"关联属性"）**：跨平台去重、退款配对、内部转账归一、存疑标记。单独看银行这一笔支出，无法知道它是不是微信那笔的重复——所以必须等所有行入库、彼此可见后才能配对。

**隔离标准（硬约束）**：一条判断放在哪个阶段，只取决于它需要的信息在不在本账单内，而不取决于实现方便。阶段一不访问别人的行；阶段二才读全库。

**入库先后不影响结果**：阶段二的对账全部是"全库扫描 + 幂等"（靠 `__cross_dedup` / `__refund_applied` 元数据跳过已处理行），配对双向（平台行写 `__funding_source`，银行行按卡尾号+金额+时间找，谁先到都能配上）。每次导入与启动都会重扫，所以"银行卡先入库还是微信先入库"不改变结论——这正是这类判断必须放阶段二的原因。

```mermaid
sequenceDiagram
    participant UI as ImportPage
    participant D as detectAndParse
    participant C as classifyRows
    participant DB as IndexedDB
    participant B as useBootstrap

    Note over UI,C: 阶段一 · 逐账单独立处理
    UI->>D: detectAndParse(file)
    D-->>UI: ParsedRow[]（三值方向 + 退款/无效元数据）
    UI->>C: classifyRows(rows) 大类闸门先跑
    C-->>UI: category/subcategory 已填
    UI->>DB: 入库
    Note over DB,B: 阶段二 · 全库聚合
    UI->>DB: reconcileInternalTransfers() 家人往来归一
    B->>DB: reconcileCrossDedupe() 银行重复去重
    B->>DB: reconcileRefunds() 退款配对
    B->>DB: reconcileReview() 存疑标记
    B->>DB: removeZeroAmountEntries() 清零金额
```

① 阶段一早于阶段二不再是问题：分类闸门读的是解析时就定好的三值方向与 `__refund_role`，聚合不会再改方向。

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
    E -->|否| S{__settlement 生效 ?}
    S -->|是| Z
    S -->|否| F{__refund_snapshot.kind = full ?}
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

### 4.1 银行卡的定位：补充通道，不是权威来源

平台适配器只能覆盖微信 / 支付宝 / 京东 / 抖音等大平台；小平台、线下、工资入账无法逐一接入（工作量不现实）。因此定下语义分工：

- **平台行是权威**：业务语义（真实对手、订单号、分类、是否支付成功）由平台账单承载。
- **银行行是补充与校验**：它只证明"钱确实进出过账户"，不自带完整业务语义。
- 银行行文本标注了已支持平台并配上平台 → 去重，保留信息更全的平台行；标注了平台却配不上 → 见 §4.2 存疑，**不直接判错、不直接忽略**。
- 银行行没有平台标注（线下刷卡 / 工资 / 未支持平台）→ 本就是唯一记录，**不存疑**，照常计入。

### 4.2 存疑模型：`__review`

存疑是继"资金流向 / 是否计入 / 分类"之后的**第四条正交轴**，只加标记、不改变另外三条。

| 维度 | 取值 / 结构 |
|---|---|
| 载体 | `raw_json.__review = { state, reason, matchedBy?, detail?, at }` |
| `state` | `pending`（待核实）/ `resolved`（已人工确认，含 `by`/`note`）；去重或配对成功时自动消除 |
| `reason` | `bank-unmatched`（银行行文本标注已支持平台，但未找到平台对应）/ `refund-unmatched`（退款未找到原单）。无平台标注的银行行不存疑；消费信贷还款有 `__settlement` 解释，也不存疑 |
| `platform` | `bank-unmatched` 专用：命中的已支持平台（支付宝 / 微信 / 京东），供 UI 精确展示；由 `supportedPlatformOfText()` 从 `ADAPTERS` 派生 |
| 计入影响 | **无**。`isCounted()` 不读 `__review`——存疑行照常计入，避免漏记线下消费 |
| 可见性 | 流水页显示"存疑"标记 + 筛选入口；处理记录留痕，可人工标记 resolved |

触发与消解：

```mermaid
flowchart TD
    A["阶段二扫描银行行 / 独立退款"] --> B0{"清偿 / 已解释 / 无效？"}
    B0 -->|"是"| C["不写存疑"]
    B0 -->|"否"| B1{"文本标注已支持平台？"}
    B1 -->|"否：线下 / 工资 / 未支持平台"| C
    B1 -->|"是：支付宝 / 微信·财付通 / 京东"| B{"找到平台对应？"}
    B -->|"命中"| C
    B -->|"未命中"| D["__review<br/>reason=bank-unmatched"]
    A --> F0{"独立退款找到原单？"}
    F0 -->|"是"| C
    F0 -->|"否"| F["__review<br/>reason=refund-unmatched"]
    D --> G["后续导入平台账单<br/>触发全库重扫"]
    F --> G
    G -->|"重新命中→消除"| C
    G -->|"仍未命中"| H["人工核实<br/>标记 resolved"]
```

**为什么默认不影响计入**：存疑的代价应该只是"多一次人工核实"，而不是"漏记一笔真实收支"。存疑只标记、不排除，把判断权留给人。

**为什么只认"标注了已支持平台"的银行行**：平台是主通道，银行是补充。银行行若没写明平台，它本身就是唯一记录（线下刷卡、工资、未支持平台的消费），不存在"平台侧应有另一笔"的前提，标存疑只会制造噪音。真实账单验证：工行 PDF 里 `支付宝（中国）网络技术有限公司`、`深圳市财付通支付科技有限公司`、`网银在线（北京）科技有限公司` 的扣款与 `退款 +… 支付宝-消费` 的入账都带平台名——这些才是平台侧该有对应、却没对上的疑点。京东当前只认 `/京东/`（命中 `京东商城平台商户`）；`网银在线` 清算别名暂不覆盖，真实账单出现后再补。抖音虽有历史 source 但无适配器，不视为已支持平台，不触发存疑。

落地实现（`web/src/core/review.ts`）：

| 环节 | 实现 |
|---|---|
| 扫描 `reconcileReview()` | 阶段二末尾（导入尾 `ImportPage.tsx` + 启动 `useBootstrap.ts`）全库扫描；判定顺序：已去重 / 内部转账 / 消费信贷清偿 / 无效 / 原始不计收支 / 全额快照 / 已配对退款 → 不存疑；银行行再过"文本命中已支持平台"闸门（字段：交易摘要 / 摘要 / 对手信息 / 交易附言 / description / raw_category / status），未命中 → 不存疑；独立退款优先于"已忽略行"判断（`category='ignore'` 的独立退款仍须标记） |
| 支持平台来源 `supportedPlatformOfText()` | `web/src/core/parsers/registry.ts`：`PLATFORM_TEXT_HINTS` 按 key 过滤 `ADAPTERS` 里的 `family='platform'`（当前 alipay / wechat / jd）。新增平台适配器后自动纳入存疑判定，无需改第二处；去重兜底 `platformOfText()` 共用同一张正则表，两处不会漂移 |
| 幂等与消解 | pending 且 reason 一致 → 保留原 `at`；不再存疑（被去重 / 配对成功）→ 自动删除 `__review`；resolved → 永久保留不被扫描改写 |
| 人工确认 `resolveReview()` | `confirmed`（属实）/ `dismissed`（误报），只作用于 pending；写 `state/decision/note/by/at` + `change_log` 一条 `review_resolved`（该动作不改方向/金额/分类，靠 `ALWAYS_LOG_ACTIONS` 绕过"无字段变化"过滤） |
| 展示 | 流水页 `getRowMark` 出 `存疑·待核实` / `存疑·已核实`，操作列给确认/误报按钮；方向筛选旁加"存疑"下拉（`ListFilter.review` → SQL 读 `raw_json` 的 state，兼容有无空格的序列化） |
| 计入 | `counting.ts` 的 `isCounted()` 不读 `__review`，存疑行金额照常按方向计入 |

### 4.3 消费信贷清偿：`__settlement`

信用卡 / 花呗 / 京东白条 / 美团月付的还款，对应消费已在平台账单计过一次支出；银行这笔钱出去只是**清偿**，再计一次就是双重计算。反之房贷 / 车贷月供是大额真实支出（主体是利息、无平台承载），必须照常计入。二者靠可配置词库区分，**阶段一**（只看本行文本）就能判定。

| 维度 | 取值 / 结构 |
|---|---|
| 载体 | `raw_json.__settlement = { kind:'consume-repay', word, field, original:{category,subcategory}, applied, restored?, at }` |
| 词库 | `seeds/settlements.json`（系统基线）+ `settlements.user.json`（本地私有，不入库不上传）；`consumeRepay` 为清偿词，`keep` 为保留词 |
| 判定 | 收 `摘要 + 对方 + 附言` 三段文本；**keep 优先**——命中任一 keep 词整行保留（"房贷还款"不会被"还款"误伤），否则命中 consumeRepay 词即标记 |
| 方向 | **不改** `direction`（钱确实出去了，`expense` 是事实），只改 `category='ignore'` + 写元数据 |
| 计入 | `isCounted()` 读 `__settlement.applied && !restored` → 排除；撤销后恢复原分类并重新计入 |
| 存疑 | 自带解释，`reconcileReview()` 跳过，不打 `bank-unmatched` |

```mermaid
flowchart TD
    A["阶段一银行支出行"] --> B{"文本命中 keep 词？<br/>房贷 / 月供 / 车贷"}
    B -->|是| C["照常分类计入<br/>不写 __settlement"]
    B -->|否| D{"文本命中 consumeRepay 词？<br/>信用卡 / 花呗 / 白条 / 月付还款"}
    D -->|否| C
    D -->|是| E["__settlement 生效<br/>category=ignore<br/>不计收支 + 不存疑"]
    E --> F["流水页显示清偿标记<br/>可撤销 → 恢复原分类"]
```

落地实现：

| 环节 | 实现 |
|---|---|
| 判定 / 打标 | `parsers/shared/settlement.ts` 纯函数 `detectConsumeRepay` / `applySettlement`；词库由 `taxonomy.ts` 合并后注入 `Rules.settlement`，`classify.ts` 在阶段一分类中调用 |
| 幂等与优先级 | 已生效行重算不刷新 `at`；人工标记 / 已撤销 / 已去重 / 内部转账 / 状态忽略 / 退款行优先，不被清偿覆盖；重算时已生效行重新压住 `ignore` 分类 |
| 撤销 | `core/settlement.ts` 的 `restoreSettlement()`：恢复 `original` 分类、写 `restored=true`，`change_log` 留一条 `settle_restore` |
| 处理记录 | 导入时 `ImportPage.tsx` 对首次命中写 `settle_ignore` |
| 展示 | 流水页 `getRowMark` 出"消费信贷还款·已忽略"，操作列给撤销按钮；金额灰显（不计入） |

**为何不放阶段二**：判定只需本行的摘要 / 对方 / 附言，不依赖其它账单导没导入，符合"阶段一判断内在属性"的分界；也和去重 / 退款 / 内部转账正交、互不覆盖。

### 4.4 混合支付拆分与候选关联

支付宝 / 微信的「收/付款方式」会把一笔支付拆到多个来源，用 `&` 拼接，例如 `工商银行储蓄卡(1249)&余额宝&工商银行立减金`。平台记的是**订单全额**（3,499.02），银行流水只记它实际扣的那一段（2,649.27）——差额走的是余额宝 / 立减金，根本不进银行卡。同理退款按原路比例返回，平台退款额与银行入账额也不等。这直接击穿"金额精确到分"的匹配前提。

处理分两层，**都只作线索、不自动抵消金额**：

#### 第一层 · 阶段一：拆分并存证（`__funding_split`）

| 维度 | 取值 / 结构 |
|---|---|
| 载体 | `raw_json.__funding_split = { raw, sources:[{kind, raw, label?, bank?, tail?}], mixed, count }` |
| 拆分 | `parseFundingSplit(payment)` 按 `&` 切段（兼容全角 `＆`）；每段判三类：`bank`（命中银行别名 + 尾号）/ `virtual`（余额宝 / 零钱 / 花呗 / 白条）/ `discount`（立减金 / 优惠 / 红包 / 满减） |
| 触发 | 有 `&` 且拆出 ≥2 段才写；单一来源不写（无需线索） |
| 边界 | **只记录来源构成，不拆金额**：立减金全额抵 / 按比例抵 / 不退，各平台规则是黑盒，反推分摊额就是构造数据 |
| 展示 | 流水页备注列显示"混合支付·N 来源"，hover 给出完整来源串 |

**为何在阶段一**：拆分只看本行「收/付款方式」文本，不依赖其它账单，是行内固有属性；与去重 / 退款 / 清偿完全正交。

#### 第二层 · 阶段二：金额不等候选关联（`__funding_candidate`）

对**金额闸门失败**的银行行（已被 `reconcileReview` 标 `bank-unmatched`），找"金额不等但很可能是同一笔"的疑似平台订单，挂到存疑行上供人工核实。

| 维度 | 实现 |
|---|---|
| 触发对象 | 银行行（收入 / 支出均可），且 `__review.reason='bank-unmatched'`（文本已标注已支持平台，精确金额 / 合并扣款 / 5 元容差三轮都没命中） |
| 候选条件 | 平台行带 `__funding_split.mixed=true`；候选来源里含与该银行行**同卡尾号**（`bank:tail`）；时间在 4 小时窗内；平台金额 > 银行金额（差额是其它来源承担的部分） |
| 写入 | 银行行 `raw_json.__funding_candidate = { candidates:[{id, source, amount, occurred_at, description, fundingSplit, reason}], at }`；`reason` 记"金额不等，疑似混合支付拆分" |
| 幂等与消解 | 候选集一致则不重写 `at`；银行行被去重 / 配对成功 → `__review` 清除时一并删 `__funding_candidate`；人工 resolved 的存疑行保留不覆盖 |
| 计入影响 | **无**：不自动扣减金额、不改方向分类、`isCounted()` 不读该字段；只是把"查相关订单"的线索摆在流水页 |
| 审计 | 自动标记不写 `change_log`（与 `reconcileReview` 一致，避免全库噪音）；人工核实走既有 `review_resolved` |

红线（两条，缺一不可）：

1. **不按候选自动抵消金额**——同卡几分钟内多笔消费很常见，金额又不等，自动合并必然错配。
2. **不反推来源分摊**——立减金 / 红包的抵扣规则是平台黑盒，银行只看得见实际进出。

```mermaid
flowchart TD
    A["阶段二：银行行已标 bank-unmatched"] --> B{"带 __funding_split.mixed<br/>且来源含同卡尾号？"}
    B -->|否| Z["保持 bank-unmatched，无候选"]
    B -->|是| C{"平台金额 > 银行金额<br/>时间差 ≤ 4h？"}
    C -->|否| Z
    C -->|是| D["__funding_candidate<br/>挂候选订单清单"]
    D --> E["流水页显示候选线索<br/>人工核实 / 后续重扫消解"]
```

**为何不放阶段一**：候选判定要扫全库平台行、按尾号和时间比对，是跨账单聚合，只能在阶段二做；和阶段一的行内拆分职责分离。

---

## 5. 展示与处理记录

- 流水金额列：`isCreditSide(row)` 按 `direction === 'income' && !isRefundEntry(row)` 判收入列；退款落支出侧但显示为正数入账颜色，未被计入的行灰显。
- 方向文案：`formatDirection()` 只输出 `支出 / 收入 / 不计收支`（`web/src/utils/format.ts`）。
- 流水备注标记：白名单、状态无效、跨平台重复、内部转账、退款、混合支付、候选关联、手工标记都从 `row.raw_json` 与 `change_log` 还原，不靠 `direction` 猜。
- 混合支付：备注列显示"混合支付·N 来源"，hover 给出 `收/付款方式` 完整来源串（含余额宝 / 立减金等）；银行存疑行若有候选，hover 列出金额不等的疑似订单（金额、平台、时间），仅供人工查证，不改写金额。
- 处理记录按对方分组，记录 `direction_before / direction_after / amount / category / reason`，所有非删除操作只在字段真变化时写一条。
- 金额区间筛选在流水页与自定义日期同一行；上下限自动交换。

---

## 6. 验证入口

| 类别 | 命令 / 文件 | 作用 |
|---|---|---|
| 单元测试 | `npm test` | P0、大类闸门、账户作用域、分类层级、内部转账、报表视图、处理记录、混合支付拆分、候选关联、清偿、存疑、种子回退 |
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
| 提取 | 卡尾号解析 + 混合支付拆分 | `web/src/core/funding.ts`（`parseFundingFromPayment` / `parseFundingSplit`） |
| 对账 | 混合支付候选关联 | `web/src/core/fundingCandidate.ts`（`reconcileFundingCandidates`） |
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
| 存疑扫描 | 阶段二存疑标记 | `web/src/core/review.ts`（`reconcileReview` / `resolveReview` / `reviewOf`） |
| 资金动作识别 | 消费信贷清偿打标 / 撤销 | `web/src/core/parsers/shared/settlement.ts`（判定打标）、`web/src/core/settlement.ts`（撤销 / 读取） |

### 7.1 迭代状态

| 项 | 设计位置 | 状态 |
|---|---|---|
| 存疑标记 `reconcileReview()` + `__review` | §4.2 | **已落地**：阶段二末尾全库扫描，两类 reason（`bank-unmatched` / `refund-unmatched`）、幂等、自动消解；银行行只有文本标注已支持平台（从 `ADAPTERS` 派生）才存疑，收入 / 支出一视同仁；`counting.ts` 不读该字段；流水页加标记与筛选 |
| 存疑消解与人工确认 `resolveReview()` | §4.2 | **已落地**：`confirmed`/`dismissed` 只作用 pending，写 `state/decision/note` + `change_log` 一条 `review_resolved` |
| 消费信贷清偿 `__settlement` | §4.3 | **已落地**：阶段一词库识别（keep 优先豁免房贷车贷）、`isCounted()` 排除、不存疑、流水页标记与撤销、处理记录留痕 |
| 混合支付拆分 `__funding_split` | §4.4 第一层 | **已落地**：阶段一按 `&` 拆多来源存元数据、流水页展示徽标与来源 hover；只记录不拆金额，不改计入 |
| 金额不等候选关联 `__funding_candidate` | §4.4 第二层 | **已落地**：阶段二对 `bank-unmatched` 行按同卡尾号+4h 时间窗+平台金额>银行金额挂候选；纯线索不抵消金额，幂等/消解/resolved 保留 |
| 三条铁律的字段归位 | 对话定案 | 后续迭代：派生结论仍混在 `raw_json.__*` 与实体列之间，按"原始区只读 / 派生结论单一落点 / 覆盖项独立"逐步收口，保持幂等 |

> 存疑模型已实现并通过单元测试（`review.test.mjs`）、真实 Chrome 链路（`review-browser-check.mjs`）与 8 份真实账单端到端回归。
> 消费信贷清偿已实现并通过单元测试（`settlement.test.mjs`）、真实 Chrome 链路（`settlement-browser-check.mjs`）。
> 混合支付两层（§4.4）已分两个 commit 落地：先拆分+展示（`funding-split.test.mjs` / `funding-split-browser-check.mjs`），再候选关联（`funding-candidate.test.mjs` / `funding-candidate-browser-check.mjs`），均通过单元测试与真实 Chrome 回归。

> 词库校准说明：`seeds/settlements.json` 的光杆动作词（还款 / 代还 / 结清等）是通用兜底，具体产品词可在本地 `settlements.user.json` 增补。命中词以真实银行摘要为准，不凭空罗列；本地词库不进仓库 / 不上传。
