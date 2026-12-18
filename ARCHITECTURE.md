# Flow Analyzer 架构设计

> 本文描述 `web/` 静态版的当前实现；`py/` 是独立的本地服务实现。本文不记录方案演进、账单案例或验证结果，变更以 git 提交为准。使用与配置见 [README.md](README.md)。

## 1. 系统边界

- 应用形态：纯静态 SPA。账单文件在浏览器解析，数据保存在浏览器 IndexedDB（sql.js 持久化 SQLite 文件），不上传。
- 规则来源：仓库 `seeds/*.json` 基线 + 本地私有 `*.user.json` 覆盖；`dev`/`build` 时复制到 `web/public/seeds/` 并由前端读取。
- 统计口径：报表、图表、洞察、流水展示统一通过 `web/src/core/counting.ts` 读取，不各自解释状态字段。

```mermaid
flowchart LR
    F["账单文件<br/>xlsx / csv / pdf"] --> D["detectAndParse<br/>适配器识别"]
    D --> P["ParsedRow<br/>方向 + 原始列 + raw_json"]
    P --> C["classifyRows<br/>大类闸门 → 关键词"]
    C --> DB[("IndexedDB<br/>ledger_entries")]
    DB --> R["阶段二对账<br/>全库扫描"]
    R --> K["isCounted()<br/>统一计入口径"]
    K --> U["流水 / 报表 / 图表 / 洞察"]
    R --> A["change_log<br/>处理记录"]
```

## 2. 当前约束

1. `direction` 取值固定为 `income / expense / neutral`，表达资金流向；退款角色、去重、忽略、清偿、存疑都不塞入该字段。
2. `isCounted()` 是唯一计入口径；所有派生状态写入 `raw_json` 的 `__` 元数据，默认不影响计入的标记也不读方向猜状态。
3. 分类前先过大类闸门：收入只扫收入词，支出只扫支出词，不计收支行不参与分类。
4. 对账动作不改写资金方向；人工标记方向具有最高优先级。分类、金额、对方名与元数据可写。
5. 处理分两阶段：阶段一只看本账单，阶段二才读全库。划分标准是“判断所需信息是否在本账单内”。
6. 平台为主、银行为补充。银行行文本明确标注当前已支持平台时才进入存疑判定；未标注或标注未支持平台的记录按唯一记录处理。
7. 消费信贷还款是清偿，不是新支出；房贷 / 车贷由词库 `keep` 豁免，照常计入。
8. 混合支付只记录来源构成与候选线索，不自动抵消金额，不反推分摊。
9. 派生状态必须幂等、可撤销、可追溯；撤销通过 `restored` 标记恢复，关键动作写 `change_log`。

## 3. 数据模型

### 3.1 两层行类型

| 类型 | 位置 | 用途 |
|---|---|---|
| `ParsedRow` | `web/src/core/parsers/types.ts` | 解析阶段产物；`raw_json` 是对象；`fingerprint()` 为方法 |
| `LedgerEntry` | `web/src/core/types.ts` | 数据库行；`raw_json` 是 JSON 字符串；带 `id / fingerprint / owner` |

`raw_json` 分两层：原始列（进指纹哈希）与 `__` 内部元数据（不进指纹哈希）。

### 3.2 direction

| 值 | 含义 | 报表处理 |
|---|---|---|
| `income` | 钱进来 | 非退款行进入收入侧；退款角色行走支出侧冲减 |
| `expense` | 钱出去 | 进入支出侧；被去重 / 抵消 / 清偿等元数据命中时排除 |
| `neutral` | 账单原始不计收支 / 无效金额 | `isCounted()` 恒 false |

重算方向时人工标记优先；其余沿用库内 `direction`（非 `income/neutral` 归为 `expense`）。

### 3.3 raw_json 元数据

| 键 | 写入方 | 内容 | 作用 |
|---|---|---|---|
| `__account_scope` | 所有适配器 | `户名\|账户` | 指纹跨账号隔离；退款配对校验同账户 |
| `__funding_source` | 有银行卡的适配器 | `{bank, bankLabel, tail, raw}` | 跨平台去重强锚点；虚拟账户不写 |
| `__funding_split` | 表格适配器 | `{raw, sources:[{kind,raw,label?,bank?,tail?}], mixed, count}` | 混合支付来源存证；只展示，不拆金额 |
| `__refund_role` | 解析层 / 退款对账 | `'refund'` | 标记退款行；报表按负支出冲减 |
| `__refund_snapshot` | 解析层 | `{original, refunded, kind:'full'\|'partial', note}` | 账单自带退款快照 |
| `__not_counted` | 解析层 | `'status'` / `'direction'` | 状态无效或原始不计收支 |
| `__refund_applied` | `refunds.ts` | `{applied, action, targetId, refundId, offset, closedOrder…}` | 退款对账结果与幂等键 |
| `__cross_dedup` | `crossDedupe.ts` | `{applied, platform, platformId, matchedBy, restored…}` | 银行侧重复流水；撤销后恢复计入 |
| `__internal_transfer` | `internalTransfer.ts` | `{applied, partnerId, original, restored…}` | 家人内部往来；撤销后恢复分类与对方名 |
| `__settlement` | `classify.ts` | `{kind:'consume-repay'\|'asset-transfer', word, field, original, applied, restored?, at}` | 消费信贷清偿 / 资产形态转换；`isCounted()` 排除 |
| `__classify_ignored_by` | `classify.ts` | `'status'` / `'family'` | 分类层判为不计收支的原因 |
| `__manual_mark` | `audit.ts` | `{direction, reason, marked_at}` | 人工标记；重算时优先级最高 |
| `__review` | `review.ts` | `{state, reason, platform?, detail?, at, decision?, by?, note?}` | 存疑标记；正交轴，默认不影响计入 |
| `__funding_candidate` | `fundingCandidate.ts` | `{candidates:[…], at}` | 金额不等的疑似混合支付订单；纯线索 |

### 3.4 指纹

`computeFingerprint()` 输出 `v3|source|scope|orderId|…`：

- `auto`：有订单号时用订单号 + 金额 + 时间 + 对方 + 说明哈希；无订单号时整行哈希。
- `row`：订单号 + 整行 `raw_json` 哈希；用于多商品 / 分期各自独立的京东行和银行行。
- `__` 内部字段不进哈希；`normalize()` 保留 `*` 以支持退款主单号提取。

## 4. 数据提取层

### 4.1 适配器

| 适配器 | key | 类型 | family | 识别依据 | 指纹模式 |
|---|---|---|---|---|---|
| 支付宝 | `alipay` | 表格 | platform | 表头宽松命中 `交易时间 / 交易对方 / 商品说明 / 金额` | `auto` |
| 微信 | `wechat` | 表格 | platform | 表头命中 `交易时间 / 交易对方 / 金额(元)` | `auto` |
| 京东 | `jd` | 表格 | platform | 表头命中 `交易时间 / 商户名称 / 交易说明` | `row` |
| 抖音 | `douyin` | PDF | platform | PDF 正文含 `支付交易流水 / 抖音支付 / 商家单号` | `auto` |
| 农业银行 | `abc` | PDF | bank | PDF 正文含 `中国农业银行` | `row` |
| 工商银行 | `icbc` | PDF | bank | PDF 正文含 `中国工商银行` | `row` |
| 招商银行 | `cmb` | PDF | bank | PDF 正文含 `招商银行交易流水` | `row` |

`detect.ts` 按文件类型遍历适配器；表格用表头必填列匹配，PDF 用正文特征串识别后按坐标切列。工行 PDF 为旋转页，斜向水印按文字方向排除；抖音 PDF 为轴对齐横向页，斜向水印/印章文字按文字方向排除，页脚「说明：」与页码作为行边界；招行 PDF 为正向 A4 页，红色印章水印是图形不在文本层，仍过滤非轴对齐文本作防御，页尾「合并统计」作收支校验。导入时指定 `sourceHint` 则跳过试探并校验该适配器。

### 4.2 字段映射

| 统一字段 | 支付宝 | 微信 | 京东 | 抖音 PDF | 农行 PDF | 工行 PDF | 招行 PDF |
|---|---|---|---|---|---|---|---|
| `occurred_at` | `交易时间` | `交易时间` | `交易时间` | `交易时间` | `交易日期` + `交易时间` | `交易日期`（含时间格） | `记账日期`（补 `00:00:00`） |
| `amount` | `金额` | `金额(元)`；`已退款¥X` 取净额 | `金额`；支持退款后缀 | `金额（元）` 取绝对值 | `交易金额` 取绝对值 | `收入/支出金额` 取绝对值 | `交易金额` 取绝对值 |
| `direction` | `收/支` 映射；退款状态改 `income` | 同左 | 同左 | `收/支/其他` 映射；`其他` → `neutral` | 金额符号；退款摘要改 `income` | 同左 | 金额符号（`+` 收入 / `-` 支出） |
| `source` | `alipay` | `wechat` | `jd` | `douyin` | `abc` | `icbc` | `cmb` |
| `counterparty` | `交易对方` | `交易对方` | `商户名称` | `交易对方` | `对手信息` | `对方户名` | `对手信息` |
| `description` | `商品说明` | `商品` | `交易说明` | `商品说明` | `交易附言` / `交易摘要` | `摘要` / `对方户名` | `客户摘要` / `交易摘要` |
| `raw_category` | `交易分类` | `交易类型` | `交易分类` | `交易对方` | `交易摘要` | `摘要` | `交易摘要` |
| `payment_method` | `收/付款方式` | `支付方式` | `收/付款方式` | `收/付款方式` | `交易渠道` | `渠道` | — |
| `status` | `交易状态` | `当前状态` | `交易状态` | `收/支/其他` 原文 | `交易摘要` | `摘要` | `交易摘要` |
| `order_id` | `交易订单号` / `商家订单号` | `交易单号` / `商户单号` | `交易订单号` / `商户订单号` | `交易单号`（`商家单号` 留原始元数据） | `日志号` | `序号` | — |
| `funding_source` | `parseFundingFromPayment()` | 同左 | 同左 | `parseFundingFromPayment()` | `parseFundingFromAccount()` 取末 4 位 | 同左 | `parseFundingFromAccount()` 取末 4 位 |
| `__funding_split` | `parseFundingSplit()` | 同左 | 同左 | `parseFundingSplit()` | — | — | — |

银行行没有真实订单号，`order_id` 仅作行标识；退款配对不读该字段。抖音 PDF 的 `交易单号` 是平台真实单号，退款按 `__refund_role` 标记，方向保留账单事实 `income`，报表按负支出冲减。招行 PDF 只有日期（无时间、无订单号），按行内容取 `row` 指纹。

### 4.2.1 页尾合并统计校验

招行 PDF 页尾印有「合并收入(+) / 合并支出(-)」汇总。`cmb.ts` 在含标签的那一页内，按同列 x（容差 12pt）、标签下方 80pt 内取两位小数金额，与解析行按方向求和对比（容差 0.01）：校验结果写 `ParseOutcome.totalsCheck`，导入页展示「合并统计校验通过 / 异常」。异常只告警，不静默丢数据。该字段跨页隔离，避免把余额列或上一页金额误当声明值。

### 4.3 归一化规则

| 规则 | 实现 | 当前行为 |
|---|---|---|
| 文本 | `normalize()` | 去 tab / BOM，全角括号转半角；保留 `*` |
| 时间 | `parseDatetime()` / `toEpoch()` | 兼容标准 ISO 与非补零格式；比较按 UTC |
| 金额 | `parseAmount()` | 取绝对值；全额快照指纹按 0 算，`amount` 保留原值 |
| 方向 | `mapDirection()` | `收入→income`、`不计收支///转账→neutral`、其余 `expense` |
| 退款角色 | `markRefundRole()` | `isRefundRow()` 命中后 `direction='income'` + `__refund_role` |
| 退款快照 | `refundSnapshot()` | 全额 → `kind=full` + 不计收支；部分 → 净额 |
| 状态无效 | `shouldIgnore()` | 状态含关闭 / 已退还 / 已全额退款 → `ignore` + `__not_counted`，不改方向 |
| 银行退款 | `isBankRefund()` | 摘要含“退款”且不含失败语义 |
| 卡尾号 | `parseFundingFromPayment/Account()` | 银行别名表；括号里 4–6 位优先，账号取末 4 位 |
| 混合拆分 | `parseFundingSplit()` | 按 `&` / `＆` 切段；分类为 `bank / virtual / discount`；≥2 段记 `mixed=true` |
| 余额链 | `checkBalanceChain()` | 农行 `desc`、工行 / 招行 `asc`；首行无上一余额不参与；只报告不改数据，预览区按温和提示显示「时间 相差 X 元」，不拦导入 |

平台文本提示由 `registry.ts` 统一维护，去重兜底与存疑判定共用：

| key | 正则 | 当前用途 |
|---|---|---|
| `alipay` | `/支付宝/` | 去重识别 + 存疑 |
| `wechat` | `/微信\|财付通/` | 去重识别 + 存疑 |
| `jd` | `/京东/` | 去重识别 + 存疑 |
| `douyin` | `/抖音/` | 去重识别 + 存疑（适配器已接入） |

## 5. 分类层

### 5.1 大类闸门

| 行类型 | flow | major | 分类动作 |
|---|---|---|---|
| `income` 且无退款角色 | `income` | `INCOME` | 只在收入类一级下选词 |
| `expense` | `expense` | `EXPENSE` | 只在支出类一级下选词 |
| `income` + `__refund_role='refund'` | `expense` | `EXPENSE` | 按支出冲减处理 |
| `neutral` | `neutral` | `IGNORE` | `category='ignore'`，不进分类树 |

### 5.2 选词

- 文本 = `counterparty + description + raw_category`。
- 强关键词先于弱兜底词（`~` 前缀）；两者都按 major 过滤一级。
- 同分按一级 / 二级 / 关键词 sort 再按 id 裁决；用户词有加成。
- 未命中：收入落 `收入所得/未分类`，支出落 `日常购物/未分类`。
- 白名单命中：`direction=neutral`、`category=ignore`、`__classify_ignored_by='family'`。
- 清偿词命中：`category=ignore`、`__settlement` 生效；`keep` 优先豁免房贷 / 车贷。

### 5.3 一键重算

`reclassifyAll()` 用当前规则重跑分类，人工标记方向优先；只写真正变化的行并记 `change_log`。`__manual_mark` 不被覆盖。

## 6. 阶段二对账

### 6.1 执行顺序

| 入口 | 顺序 |
|---|---|
| `ImportPage.tsx` 导入尾 | 跨平台去重 → 退款 → 内部转账 → 存疑 → 混合支付候选 → 清零金额 |
| `useBootstrap.ts` 启动 | 跨平台去重 → 退款 → 存疑 → 混合支付候选 → 清零金额 |

全部为全库扫描、幂等。启动不重跑内部转账归一。

### 6.2 跨平台去重

`reconcileCrossDedupe()` 只忽略银行侧重复行，平台行方向不变。

| 轮次 | 条件 |
|---|---|
| 金额分桶 | 候选先按“金额精确到分”分桶；不同分位互为候选 |
| 强锚点 | 同卡尾号 `__funding_source.tail` + 时间差 ≤ 4 小时 |
| 兜底 | 无尾号时，摘要 / 对方命中已支持平台名 + 金额精确 + 时间差 ≤ 4 小时 |
| 小额容差 | 仅同卡尾号下允许差额 ≤ 5 元且 ≤ 金额的 5% |
| 合并扣款 | 银行一笔 = 同卡尾号 + ±5 分钟窗内 2–8 条平台支出原始金额之和（精确到分） |
| 招行日级 | 招行 `occurred_at` 固定 `00:00:00`，同日才视为时间命中；只处理 `expense`，摘要兜底不参与，容差比例放宽到 15%（绝对上限仍 5 元），真实账单 ¥44→¥49 达 11.36% |
| 一对一占用 | 一条平台明细只能解释一条银行行（`usedPlatformIds`），防止日级+容差下同日两笔银行扣款反复命中同一平台消费 |

参与行：平台侧 `expense` 无条件参与，其余方向带银行卡资金标记也参与；银行侧 `expense / income` 参与（含带 `ignore` 分类或退款标记的行）；**招行日级行只处理 `expense`**，因收入多为「银联代付」同名转入。撤销写 `restored=true`，不再自动重配。抖音 PDF 的 `金额（元）` / `收/支/其他` 与表格列等价读取；退款行继承原单 `__funding_source` 后，银行退款入账也能按卡尾号去重。日级命中写 `dayLevel=true`，审计保留真实秒差。真实招行账单验证：9 笔命中（5 笔微信同额 + 4 笔支付宝满减），全部 `cmb:2967`。

### 6.3 退款对账

`reconcileRefunds()` 从退款行出发找原单，靠 `__refund_applied` 幂等。

| 场景 | 规则 |
|---|---|
| 平台退款 | 仅 `退款成功` / `已退款` 且金额 > 0；按主单号 / 商家订单号找原单 |
| 抖音平台退款 | `__refund_role` / 商品说明 / 收付款方式命中退款；退款单号与原单号不同，按同对方 + 不超过原单金额 + 退款前 24 小时最近原单配对；原单有卡尾号时抄给退款行 |
| 银行退款 | 摘要含退款；按同金额 + 同对方 + 同账户 + 退款前 24 小时最近支出配对；不读订单号 |
| 银行侧抖音退款 | 对方 / 摘要含抖音；同对方 + 同账户 + 累计退款不超过原单 + 退款前 7 天，允许隔日分笔退齐同一原单 |
| 部分退款 | 原单金额改净额，方向仍为 `expense`；退款行 `category=ignore` |
| 全额退款 | 原单与退款行保留一正一负原金额，`offset=true`，两笔 `ignore` 且不计入 |
| 交易关闭 + 同单退款凑齐 | 按全额抵消处理；真无效订单仍两边忽略 |
| 原单无效 / 快照全额 | 退款行标记忽略，不二次扣减 |
| 独立退款 | 保留为独立退款行，报表按负支出冲减；后续可重试配对 |

### 6.4 内部转账

`reconcileInternalTransfers()` 处理银行把支付渠道写成对方户名的情况：银行行、金额分位相同、时间差 ≤ 90 秒、原始收 / 支方向相反、一侧对方名命中白名单。命中后归一对方名、两侧 `ignore`，写 `__internal_transfer`，支持撤销。

抖音不涉及这套「白名单双向配对」：抖音月付消费是真实支出，记录在平台侧；经银行还款时，银行行 `抖音月付` / `抖音钱包内还款` 由清偿词库标记 `ignore`，平台侧没有还款行可配时也只忽略银行这一笔，不倒扣原消费。

### 6.5 存疑

`reconcileReview()` 是第四条正交轴，只写 `__review`。

| reason | 触发 |
|---|---|
| `bank-unmatched` | 银行行（收入 / 支出均可）文本命中当前已支持平台，但未找到平台对应 |
| `refund-unmatched` | 独立退款未找到原单 |

- 支持平台从 `PLATFORM_TEXT_HINTS` 按 `ADAPTERS` 中 `family='platform'` 过滤派生；当前为 `alipay / wechat / jd / douyin`。
- 文本字段：交易摘要 / 摘要 / 对手信息 / 交易附言 / 对方 / 说明 / 原分类 / 状态。
- 跳过：已去重 / 内部转账 / 清偿 / 无效 / 原始不计收支 / 全额快照 / 已配对退款；无平台标注的银行行不存疑。
- 幂等：pending 且 reason 一致保留 `at`；不再命中自动清除；`resolved` 永久保留。
- 人工确认 `resolveReview()`：`confirmed / dismissed`，只作用于 pending，写 `change_log`。
- `isCounted()` 不读 `__review`，存疑行金额照常计入。

### 6.6 资金动作：消费信贷清偿 / 资产形态转换

阶段一判定，只看本行的摘要 / 对方 / 附言，共用 `__settlement` 元数据与 `keep` 闸门：

- `keep` 优先；命中房贷 / 月供 / 车贷 / 分红 / 利息 / 住房基金等词则整行保留。
- 命中 `consumeRepay` 词 → `kind='consume-repay'`，仅 expense。
- 命中 `assetTransfer` 词 → `kind='asset-transfer'`，expense / income 都标记（赎回是 income，必须一并忽略，否则凭空多一笔收入）。
- 方向不变；`isCounted()` 对两种 kind 都排除；撤销后恢复原分类并重新计入。
- 存疑扫描跳过带生效 `__settlement` 的行；资产划转行不参与跨平台去重（整万金额易与同额平台消费误配）。

资产形态转换的边界：基金 / 理财申赎、朝朝宝转入转出整类忽略，**不做申购赎回配对、不追踪收益**——赎回可能部分、金额不等，收益无法逐笔归集。真实收益（分红 / 利息）由 `keep` 保护照常计入。

- 抖音：`consumeRepay` 含 `抖音月付`；银行行 `抖音月付 134.83`、`抖音钱包内还款 505.83` 均不计收支。平台账单里的月付消费照常计支出；若将来出现平台侧还款行，同样按词库忽略。
- 招行真实账单 30 笔「基金申购」共 30 万整类忽略，页尾合并统计仍与原始提取一致。

### 6.7 混合支付

两层处理，都只作线索：

1. **阶段一存证**：`parseFundingSplit()` 按 `&` / `＆` 拆来源，分类 `bank / virtual / discount`，写 `__funding_split`；只记录来源构成，不拆金额。
2. **阶段二候选**：对 `bank-unmatched` 银行行，找平台行 `__funding_split.mixed=true`、候选来源含同卡尾号、时间差 ≤ 4 小时、平台金额 > 银行金额的订单，写 `__funding_candidate`（最多 5 条）。

红线：不按候选自动抵消金额；不反推来源分摊。候选随银行行去重 / 配对成功清除；人工 resolved 的存疑行保留不覆盖。

### 6.8 清零金额

`removeZeroAmountEntries()` 在导入尾和启动时清理 0 元行，退款净额化产生的新 0 元行同样移除；删除写处理记录。

## 7. 计入口径与报表

### 7.1 isCounted() 决策链

按以下顺序命中任一条件即不计入：

1. `direction === 'neutral'`
2. `__not_counted`
3. `__cross_dedup.applied && !restored`
4. `__internal_transfer.applied && !restored`
5. `__settlement` 生效（消费信贷清偿 / 资产形态转换）
6. `__refund_snapshot.kind === 'full'`
7. `__refund_applied.offset` / `action === 'ignore'` / 已配对的退款行

其他行计入。带 `restored=true` 的撤销态不视为生效。

### 7.2 报表消费函数

| 函数 | 定义 | 用途 |
|---|---|---|
| `isRefundEntry()` | `__refund_role === 'refund'` | 区分收入与退款冲减 |
| `signedAmount()` | 退款 `-abs(amount)`，其余 `amount` | 金额聚合 |
| `incomeSideRows()` | `isCounted && income && !isRefundEntry` | 收入报表 |
| `expenseSideRows()` | `isCounted` 且 `expense` 或 `isRefundEntry` | 支出报表 |

退款只冲减金额，不计消费笔数与活跃天；报表用 `decimal.js` 聚合。

## 8. 展示与处理记录

- 流水金额列按 `direction === 'income' && !isRefundEntry` 判收入列；不计入行灰显。
- 备注标记从 `raw_json` 与 `change_log` 还原，不靠 `direction` 猜：白名单、状态无效、去重、内部转账、退款、混合支付、候选关联、清偿、存疑、人工标记。
- 混合支付显示“混合支付·N 来源”并提供来源串 hover；候选关联显示金额、平台、时间，仅供人工查证。
- 筛选：年度 / 自定义时间、方向、平台、分类、归属人、关键词、金额、存疑；方向筛选只含 `income / expense / neutral`。
- 处理记录按对方分组，记录字段变化与原因；自动标记不写 `change_log`，避免全库噪音。
- 审计动作包括人工标记、恢复、内部转账、退款、去重、清偿忽略 / 撤销、存疑确认。

## 9. 种子配置

| 文件 | 内容 | 生效方式 |
|---|---|---|
| `keywords.json` | 一级 / 二级分类与关键词 | 首次启动播种；之后以数据库为准 |
| `channels.json` | 消费渠道 | 每次启动实时读取 |
| `family_accounts.json` | 白名单基线 | 启动 / 构建增量播种；页面删除过的名字不重复加回 |
| `settlements.json` | `consumeRepay` / `assetTransfer` / `keep` 词库 | 启动 / 构建合并后注入分类规则 |

`*.user.json` 为本地私有补充，缺失时忽略；不进仓库、不上传。

## 10. 验证入口

| 类别 | 命令 / 文件 | 作用 |
|---|---|---|
| 单元测试 | `npm test` | 方向、大类闸门、抖音提取/退款配对、招行提取+合并统计校验、账户作用域、分类、内部转账、报表、审计、清偿、存疑、混合支付、种子回退 |
| 大类闸门 | `npm run check:major-class` | 闸门、兜底、退款侧、白名单 |
| 浏览器回归 | `npm run check:ledger-views` / `check:cross-dedupe` / `check:review-browser` 等 | 真实 Chrome headless 验证 UI 与数据库 |
| 规则页回归 | `npm run check:settings-browser` | 单批删除、多批勾选一键删除、快照恢复、清空按钮、批次平台中文 |
| PDF 解析 | `npm run check:abc-pdf` / `check:icbc-pdf` / `check:douyin-pdf` / `check:cmb-pdf` | PDF 解析、坐标切列、水印过滤、余额链、页尾合并统计校验、退款识别 |
| 真实账单 | `npm run check:real-major-class` / `check:real-funding-dedupe` / `check:real-douyin-reconcile` / `check:real-cmb-dedupe` | 本机真实账单端到端回归；最后一项验证招行日级去重 9 笔（5 同额 + 4 满减） |

## 11. 源码索引

| 层 | 关注点 | 文件 |
|---|---|---|
| 提取 | 平台识别 | `web/src/core/parsers/detect.ts` |
| 提取 | 注册表 / 文本提示 | `web/src/core/parsers/registry.ts` |
| 提取 | 解析类型 | `web/src/core/parsers/types.ts` |
| 提取 | 表格通用解析 | `web/src/core/parsers/shared/table.ts` |
| 提取 | 方向 / 金额 / 时间 / 退款规则 | `web/src/core/parsers/shared/rules.ts` |
| 提取 | 适配器 | `web/src/core/parsers/adapters/{alipay,wechat,jd,douyin,abc,icbc,cmb}.ts` |
| 提取 | 指纹 v3 | `web/src/core/parsers/shared/fingerprint.ts` |
| 提取 | 卡尾号 / 混合拆分 | `web/src/core/funding.ts` |
| 对账 | 混合支付候选 | `web/src/core/fundingCandidate.ts` |
| 数据 | 数据库行类型 | `web/src/core/types.ts` |
| 统计 | 计入口径 | `web/src/core/counting.ts` |
| 对账 | 退款 / 去重 / 内部转账 | `web/src/core/{refunds,crossDedupe,internalTransfer}.ts`；抖音退款与卡尾号匹配同在 `refunds.ts` / `crossDedupe.ts` |
| 分类 | 闸门 / 关键词 / 重算 | `web/src/core/classify.ts` |
| 分类 | 常量 / 规则加载 | `web/src/core/constants.ts`、`web/src/core/taxonomy.ts` |
| 报表 | 聚合 / 趋势 / 洞察 | `web/src/core/{reports,analytics,insights}.ts` |
| 存疑 | 阶段二标记 / 人工确认 | `web/src/core/review.ts` |
| 资金动作（清偿 / 资产划转） | 判定打标 / 撤销 | `web/src/core/parsers/shared/settlement.ts`、`web/src/core/settlement.ts` |
| 展示 | 流水 / 处理记录 / 导入 | `web/src/pages/{LedgerPage,AuditPage,ImportPage}.tsx` |
| 启动 | 播种与对账编排 | `web/src/hooks/useBootstrap.ts` |
| 数据 | 批次删除（单批 / 多批） | `web/src/core/ledger.ts` 的 `deleteBatch()` / `deleteBatches()`；规则页 `RulesPage.tsx` 勾选后一键删除，逐条写 `batch_delete` 审计 |
| 展示 | 平台中文 | `web/src/core/parsers/registry.ts` 的 `sourceLabel()` 为唯一归一入口；流水 / 导入预览 / 规则页批次 / 报表轴统一调用，不直接渲染 source key |
