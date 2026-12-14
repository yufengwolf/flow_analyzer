import { createContext, useContext, useEffect, useMemo, useState, type ReactNode } from 'react'

export type Lang = 'zh' | 'en'

/* 中文原文作为 key，未翻译时自动回退中文，便于逐页补全 */
const DICT: Record<string, Partial<Record<Lang, string>>> = {
  "(重)": { en: "(dup)" },
  "/天": { en: "/day" },
  "24 小时分布": { en: "24-hour distribution" },
  "v0.1 (静态版)": { en: "v0.1 (static)" },
  "⚙️ 设置": { en: "⚙️ Settings" },
  "一句话看消费习惯": { en: "Spending habits at a glance" },
  "一级分类": { en: "Primary category" },
  "上一页": { en: "Previous" },
  "下一页": { en: "Next" },
  "什么时间下单": { en: "When you shop" },
  "仅显示前 500 行": { en: "Showing first 500 rows only" },
  "兜底": { en: "Fallback" },
  "全部": { en: "All" },
  "全部归属人（对比模式）": { en: "All owners (comparison mode)" },
  "关键词": { en: "Keywords" },
  "关闭": { en: "Close" },
  "分类": { en: "Category" },
  "分类明细（含二级）": { en: "Category breakdown (incl. subcategories)" },
  "切换主题": { en: "Toggle theme" },
  "切换语言": { en: "Toggle language" },
  "删除一级": { en: "Delete primary" },
  "删除二级": { en: "Delete subcategory" },
  "刷新": { en: "Refresh" },
  "占比": { en: "Share" },
  "危险操作": { en: "Danger zone" },
  "启动失败": { en: "Startup failed" },
  "周末": { en: "Weekend" },
  "哪天花得多": { en: "Top spending days" },
  "备注": { en: "Notes" },
  "家庭名单（匹配即忽略）": { en: "Family accounts (matched rows ignored)" },
  "对方": { en: "Counterparty" },
  "对方/说明": { en: "Counterparty / description" },
  "对方账户": { en: "Counterparty account" },
  "导入批次": { en: "Import batches" },
  "工作日": { en: "Weekday" },
  "工作日 vs 周末": { en: "Weekday vs weekend" },
  "平台": { en: "Platform" },
  "平台分布": { en: "Platform breakdown" },
  "平均": { en: "Average" },
  "应用信息": { en: "App info" },
  "归属人": { en: "Owner" },
  "当前规则与已有数据一致，没有需要变更的流水。": { en: "Current rules match existing data; no entries need updating." },
  "忽略": { en: "Ignore" },
  "恢复": { en: "Restore" },
  "或输入新归属人，如 爸爸 / 妈妈": { en: "Or type a new owner, e.g. Dad / Mom" },
  "扫描": { en: "Scan" },
  "批次总数": { en: "Total batches" },
  "按当前关键词和家庭名单重新分类全部历史流水": { en: "Reclassify all historical entries with current keywords and family accounts" },
  "按金额": { en: "By amount" },
  "排序": { en: "Sort" },
  "支出": { en: "Expense" },
  "支持 .xlsx / .xlsm / .csv，可多选": { en: "Supports .xlsx / .xlsm / .csv, multiple files allowed" },
  "支持支付宝 / 微信 / 京东导出文件（.xlsx / .csv），可自动识别平台。可单文件多选，也可直接选文件夹批量导入。": { en: "Supports Alipay / WeChat / JD exports (.xlsx / .csv) with automatic platform detection. Select multiple files or a whole folder." },
  "收入": { en: "Income" },
  "数据备份 / 恢复": { en: "Backup / restore" },
  "新忽略": { en: "New ignore" },
  "方向": { en: "Direction" },
  "时间": { en: "Time" },
  "时间 新→旧": { en: "Time: newest first" },
  "时间 旧→新": { en: "Time: oldest first" },
  "星期分布": { en: "Weekday distribution" },
  "暂无数据": { en: "No data yet" },
  "更新": { en: "Update" },
  "最后交易": { en: "Last transaction" },
  "最大单笔 Top 10": { en: "Top 10 largest entries" },
  "最大单笔是": { en: "Largest single payment" },
  "最大类别": { en: "Top category" },
  "最常光顾 Top 10": { en: "Top 10 merchants" },
  "条": { en: " entries" },
  "每一次文件导入都生成一个批次，可以单独删除某一份账单及其关联的全部流水": { en: "Each import creates a batch. You can delete one statement and all its associated entries." },
  "没有匹配的流水": { en: "No matching entries" },
  "流水记录": { en: "Transactions" },
  "消费习惯分析": { en: "Spending habits" },
  "添加关键词": { en: "Add keyword" },
  "添加新成员，如 爸爸 / 妈妈": { en: "Add a member, e.g. Dad / Mom" },
  "清空": { en: "Clear" },
  "点击选择文件，或拖拽到此处": { en: "Click to choose files or drag them here" },
  "版本": { en: "Version" },
  "白天 vs 晚上": { en: "Day vs night" },
  "种子数据": { en: "Seed data" },
  "种子最后播种": { en: "Last seeded" },
  "笔数": { en: "Count" },
  "等待中": { en: "Pending" },
  "累计入库": { en: "Total imported" },
  "累计重复": { en: "Total duplicates" },
  "解析中...": { en: "Parsing..." },
  "说明": { en: "Description" },
  "转账": { en: "Transfer" },
  "还没有导入过任何文件": { en: "No files imported yet" },
  "退款": { en: "Refund" },
  "退款对账": { en: "Refund reconciliation" },
  "退款对账修改过的笔数": { en: "Entries modified by refund reconciliation" },
  "选择账单文件": { en: "Choose statement files" },
  "重命名一级": { en: "Rename primary" },
  "重命名二级": { en: "Rename subcategory" },
  "重算完成": { en: "Recalculation complete" },
  "金额": { en: "Amount" },
  "金额 低→高": { en: "Amount: low to high" },
  "金额 高→低": { en: "Amount: high to low" },
  "金额占比": { en: "Amount share" },
  "页面搭建中，coming soon…": { en: "This page is under construction…" },
  "（无匹配记录）": { en: "(No matching records)" },
  "（暂无一级分类，点击右上角新增）": { en: "(No primary categories yet — add one at top right)" },
  "（暂无关键词）": { en: "(No keywords yet)" },
  "（暂无家庭名单）": { en: "(No family accounts yet)" },
  "（这批流水全部被重复跳过了）": { en: "(All entries in this batch were duplicates)" },
  "📊 报表": { en: "📊 Reports" },
  "📋 流水": { en: "📋 Ledger" },
  "📥 导入账单": { en: "📥 Import bills" },
  "🔧 分类规则": { en: "🔧 Classification rules" },
  "🧩 导入批次": { en: "🧩 Import batches" },
  "导入": { en: "Import" },
  "流水": { en: "Ledger" },
  "报表": { en: "Reports" },
  "批次": { en: "Batches" },
  "规则": { en: "Rules" },
  "设置": { en: "Settings" },
  "「仅作兜底」的词只有具体关键词都没命中时才生效，适合放「转账」这类宽泛词。": { en: "Fallback keywords apply only when no specific keyword matches — good for broad words like 'transfer'." },
  "一级": { en: "Primary" },
  "一级分类可自定义增删改；二级分类由你按需添加，未建二级的关键词归入该一级的「未分类」。": { en: "Primary categories are editable. Add subcategories as needed; keywords without one go to 'Uncategorized'." },
  "下载备份": { en: "Download backup" },
  "二级": { en: "Secondary" },
  "仅作兜底": { en: "Fallback only" },
  "从 JSON 恢复": { en: "Restore from JSON" },
  "从 seeds 重建分类": { en: "Rebuild categories from seeds" },
  "你最常在": { en: "You spend most on" },
  "入账金额最高；": { en: "highest income amount;" },
  "全选展开行": { en: "Select all expanded rows" },
  "共": { en: "Total" },
  "删除": { en: "Delete" },
  "删除批次": { en: "Delete batch" },
  "删除浏览器内全部数据（含 IndexedDB）": { en: "Delete all browser data (incl. IndexedDB)" },
  "删除选中": { en: "Delete selected" },
  "到账、": { en: "received on" },
  "收入最多在": { en: "Most income arrives on" },
  "改名": { en: "Rename" },
  "数据存储在浏览器 IndexedDB 中。换浏览器 / 清缓存 / 换设备前请先备份到 JSON 文件。\\n          备份文件包含全部流水、批次、关键词修改、归属人 —— 恢复时会整体替换。": { en: "Data is stored in browser IndexedDB. Back up to JSON before switching browsers, clearing cache or changing devices.\\n          The backup covers all transactions, batches, keyword changes and owners — restoring replaces everything." },
  "本次导入的全部账单将归属到": { en: "All statements imported this time will be assigned to" },
  "添加": { en: "Add" },
  "清空所有流水和批次": { en: "Clear all transactions and batches" },
  "清空流水和批次，但保留种子（重新分类仍可用）。": { en: "Clears transactions and batches but keeps seeds (reclassification still works)." },
  "花钱、": { en: "and spend most during" },
  "选择文件": { en: "Choose files" },
  "选择文件夹": { en: "Choose folder" },
  "重新对账全部流水的退款": { en: "Reconcile refunds for all transactions" },
  "重新播种（清空自定义关键词 + 恢复系统关键词）": { en: "Reseed (clears custom keywords + restores system keywords)" },
  "⚠️ 删除浏览器内所有数据（含备份记录）？": { en: "⚠️ Delete all browser data (including backups)?" },
  "⚠️ 彻底删除 IndexedDB 存储？页面将无任何数据。": { en: "⚠️ Permanently delete IndexedDB storage? The page will have no data." },
  "✅ 备份文件已下载": { en: "✅ Backup file downloaded" },
  "✅ 已清空所有流水和批次（种子保留）": { en: "✅ All transactions and batches cleared (seeds kept)" },
  "✅ 恢复成功！即将刷新页面…": { en: "✅ Restore successful! Reloading…" },
  "✅ 系统关键词和家庭名单已恢复（一级分类保留）": { en: "✅ System keywords and family accounts restored (primary categories kept)" },
  "临时文件 / 说明文档等，未参与导入": { en: "Temporary files / documents, skipped" },
  "对全部流水做退款对账？\\n\\n只处理「退款成功」且金额大于 0 的行：找到有效原支出则冲减并加备注；原单是「交易关闭」等无效订单则两边忽略；找不到的保留独立退款行（报表从支出净额扣减，绝不计收入）。可重复执行，不会二次扣减。": { en: "Reconcile refunds for all transactions?\\n\\nOnly rows with 'refund successful' and amount > 0 are processed: valid original expenses are reduced and noted; invalid originals such as 'transaction closed' are ignored on both sides; unmatched refunds stay as separate rows (reports deduct them from net expense, never count them as income). Safe to run repeatedly." },
  "真的要清空吗？二次确认。": { en: "Really clear everything? Please confirm again." },
  "确定删除系统关键词？删除后需要手动加回。": { en: "Delete this system keyword? You'll need to add it back manually." },
  "该一级分类已存在": { en: "This primary category already exists" },
  "该二级分类已存在": { en: "This subcategory already exists" },
  "该关键词已存在": { en: "This keyword already exists" },
  "重建系统关键词和家庭名单？会清空自定义关键词，不影响一级分类和已有流水。": { en: "Rebuild system keywords and family accounts? Custom keywords will be cleared; primary categories and existing transactions are unaffected." },
  "（留空=不归属人）": { en: "(leave blank = no owner)" },
  "共 {total} 行 · 重复 {dup} 行": { en: "{total} rows · {dup} duplicates" },
  "导入中...": { en: "Importing..." },
  "确认导入 ({count})": { en: "Confirm import ({count})" },
  "共 {total} 个对方 · 当前页 {page} 个": { en: "{total} counterparties · {page} on this page" },
  "已选 {count} 条": { en: "{count} selected" },
  "第 {page} / {pages} 页（每页 {size} 个对方）": { en: "Page {page} / {pages} ({size} counterparties per page)" },
  "对方账户命中这里的名字时，该笔账单会被自动标记为「忽略」（direction=ignore）。例如账户 A 转账给账户 B，两条都要忽略。需填写对方账户全名（含别名后缀）。": { en: "When a counterparty matches a name here, the transaction is marked as ignored (direction=ignore). For example, a transfer between account A and account B: both rows are ignored. Use the full account name, including any alias suffix." },
  "添加新成员（对方账户全名）": { en: "Add member (full account name)" },
  "或输入新归属人": { en: "Or type a new owner" },
  "规则配置导入 / 导出": { en: "Rule config import / export" },
  "导出当前一级 / 二级分类、全部关键词和家庭名单为 JSON；导入会先校验格式，通过后整体替换并自动重算历史流水。": { en: "Export all primary/subcategory names, keywords and family accounts as JSON. Import validates the format first, then replaces everything and reclassifies historical entries." },
  "导出全量配置": { en: "Export full config" },
  "导入配置": { en: "Import config" },
  "导入会替换当前全部分类、关键词和家庭名单，并按新规则重算历史流水，确定继续？": { en: "Importing replaces all current categories, keywords and family accounts, then reclassifies historical entries. Continue?" },
  "✅ 配置已导出": { en: "✅ Config exported" },
  "✅ 已导入 {c} 个一级 / {s} 个二级 / {k} 个关键词 / {f} 个家庭成员，重算 {r} 条流水": { en: "✅ Imported {c} primary / {s} secondary / {k} keywords / {f} family accounts; reclassified {r} entries" },
  "导入失败，请修正后重试：": { en: "Import failed. Fix the following and retry:" },
  "导出失败：{msg}": { en: "Export failed: {msg}" },
  "JSON 解析失败：{msg}": { en: "JSON parse failed: {msg}" },
  "导入失败：未知错误": { en: "Import failed: unknown error" },
  "导入处理失败：{msg}": { en: "Import processing failed: {msg}" },
  "数据库快照（跨设备迁移）": { en: "Database snapshot (move between devices)" },
  "数据存在本机浏览器里。电脑上导入多个账单后，导出一个快照文件；在手机浏览器打开本站，选择该文件导入即可直接查看全部流水、分类和归属人，不用重新导入每个账单。旧版备份 JSON 也兼容。": { en: "Data lives in this browser. After importing several bills on your computer, export one snapshot file; open this site on your phone, import that file, and all entries, categories and owners are ready — no need to re-import each bill. Legacy backup JSON is also supported." },
  "数据库大小": { en: "Database size" },
  "下载 SQLite 数据库": { en: "Download SQLite database" },
  "下载快照 JSON（推荐）": { en: "Download snapshot JSON (recommended)" },
  "导入数据库 / 快照": { en: "Import database / snapshot" },
  "导入会覆盖当前浏览器内的全部数据（当前 {n} 条流水），替换为文件中的 {m} 条流水，确定继续？": { en: "Importing overwrites all data in this browser ({n} entries now) with {m} entries from the file. Continue?" },
  "✅ 数据库文件已下载：{n} 条流水": { en: "✅ Database file downloaded: {n} entries" },
  "✅ 快照已下载：{n} 条流水，传到手机导入即可": { en: "✅ Snapshot downloaded: {n} entries. Send it to your phone and import." },
  "✅ {source} 导入成功（{n} 条流水），即将刷新页面…": { en: "✅ {source} imported ({n} entries). Refreshing…" },
  "旧版备份 JSON": { en: "legacy backup JSON" },
  "快照 JSON": { en: "snapshot JSON" },
  "SQLite 数据库文件": { en: "SQLite database file" },
  "操作失败，请检查文件后重试：": { en: "Operation failed. Check the file and retry:" },
  "导入失败：{msg}": { en: "Import failed: {msg}" },
  "合并": { en: "Combined" },
  "总支出": { en: "Total expense" },
  "总收入": { en: "Total income" },
  "净结余": { en: "Net balance" },
  "笔数（支出 / 收入）": { en: "Entries (expense / income)" },
  "支出分类": { en: "Expense categories" },
  "收入分类": { en: "Income categories" },
  "支出分类明细": { en: "Expense category detail" },
  "收入分类明细": { en: "Income category detail" },
  "按归属人对比（支出 / 收入）": { en: "By owner (expense / income)" },
  "综合": { en: "Combined" },
  "笔": { en: "entries" },
  "天": { en: "days" },
  "占": { en: "of" },
  "高": { en: "higher" },
  "低": { en: "lower" },
  "消费": { en: "spending" },
  "活跃": { en: "active" },
  "按日": { en: "Daily" },
  "按月": { en: "Monthly" },
  "按年": { en: "Yearly" },
  "年份": { en: "Year" },
  "月均": { en: "Monthly avg" },
  "最近一笔": { en: "Latest entry" },
  "到账笔数": { en: "Income entries" },
  "到账节奏": { en: "Income rhythm" },
  "单笔平均": { en: "per entry" },
  "个到账日": { en: "income days" },
  "仅统计真实收入": { en: "actual income only" },
  "平均每笔": { en: "Avg per entry" },
  "最大单笔收入": { en: "Largest single income" },
  "谁给钱最多（按金额）": { en: "Top payer (by amount)" },
  "谁给得最频繁（按笔数）": { en: "Most frequent payer (by count)" },
  "每天收入多少": { en: "daily income" },
  "每月收入多少": { en: "monthly income" },
  "每年收入多少": { en: "yearly income" },
  "收入稳定性": { en: "Income stability" },
  "收入不是越多越好，稳定才好用": { en: "Stable income is more useful than a big one-off" },
  "有收入的月份": { en: "Months with income" },
  "个月": { en: "months" },
  "最长连续": { en: "Longest streak" },
  "月均收入": { en: "Avg monthly income" },
  "按有收入的月份计算": { en: "based on months with income" },
  "最高月 / 最低月": { en: "Highest / lowest month" },
  "月收入波动系数": { en: "Monthly income volatility" },
  "越小越稳定": { en: "lower is more stable" },
  "最近一笔到账": { en: "Latest income" },
  "距今": { en: "days ago" },
  "暂无到账记录": { en: "No income records yet" },
  "年度收入汇总": { en: "Annual income summary" },
  "年收入": { en: "Annual income" },
  "收入平台来源": { en: "Income platforms" },
  "按归属人看收入": { en: "Income by owner" },
  "已扣退款": { en: "refunds deducted" },
  "收大于支": { en: "income exceeds spending" },
  "支大于收": { en: "spending exceeds income" },
  "结余率": { en: "Savings rate" },
  "净结余 / 总收入": { en: "Net balance / total income" },
  "一句话看收支平衡": { en: "Balance at a glance" },
  "本期收入": { en: "Period income" },
  "其中": { en: "Of these" },
  "个月盈余、": { en: " months in surplus, " },
  "个月赤字": { en: " months in deficit" },
  "最大盈余": { en: "Largest surplus" },
  "最大赤字": { en: "Largest deficit" },
  "月度净结余与累计结余": { en: "Monthly & cumulative net balance" },
  "柱为当月盈亏，线为累计": { en: "Bars: monthly net; line: cumulative" },
  "累计结余": { en: "Cumulative balance" },
  "盈余月": { en: "Surplus months" },
  "赤字月": { en: "Deficit months" },
  "净结余为正": { en: "positive net balance" },
  "净结余为负": { en: "negative net balance" },
  "最大盈余月": { en: "Best surplus month" },
  "最大赤字月": { en: "Worst deficit month" },
  "年度收支结余": { en: "Annual income, expense & balance" },
  "按归属人看净结余": { en: "Net balance by owner" },
  "平台净流入": { en: "Net inflow by platform" },
  "净往来": { en: "Net transfers" },
  "资金往来净额 Top 10": { en: "Top 10 net counterparties" },
  "正数净流入，负数净流出": { en: "positive = net inflow, negative = net outflow" },
  "按归属人对比（支出）": { en: "By owner (expense)" },
  "支出趋势": { en: "Expense trend" },
  "基于时间 · 对方 · 单笔金额": { en: "By time · counterparty · amount" },
  "花钱最多月份": { en: "Highest-spending month" },
  "最爱在": { en: "Most often on" },
  "花钱": { en: "spending" },
  "消费高峰时段": { en: "Peak spending hour" },
  "最常光顾": { en: "Top merchant" },
  "下单最频繁": { en: "orders most often" },
  "是花费最高的月份": { en: "was the highest-spending month" },
  "周末日均": { en: "Weekend daily avg" },
  "比工作日日均": { en: "vs weekday daily avg" },
  "日均口径": { en: "Daily average basis" },
  "仅有消费的日期计入": { en: "only days with spending are counted" },
}

function readLang(): Lang {
  const fromUrl = new URLSearchParams(location.search).get('lang')
  if (fromUrl === 'zh' || fromUrl === 'en') {
    try { localStorage.setItem('yf-lang', fromUrl) } catch {}
    return fromUrl
  }
  let saved: string | null = null
  try { saved = localStorage.getItem('yf-lang') } catch {}
  return saved === 'en' ? 'en' : 'zh'
}

function applyLangToHtml(lang: Lang) {
  document.documentElement.lang = lang === 'en' ? 'en' : 'zh-CN'
  document.title = lang === 'en' ? 'Flow Analyzer · Family Bills' : 'Flow Analyzer · 家庭账单分析'
}

/* 模块加载时即同步 HTML 语言，避免首屏闪烁（共享侧栏也会跟随） */
const initialLang = readLang()
applyLangToHtml(initialLang)

export type Theme = 'dark' | 'light'
type I18nValue = {
  lang: Lang
  toggleLang: () => void
  theme: Theme
  toggleTheme: () => void
  t: (zh: string, vars?: Record<string, string | number>) => string
}
const I18nContext = createContext<I18nValue>({
  lang: 'zh', toggleLang: () => {}, theme: 'dark', toggleTheme: () => {}, t: (s) => s,
})

export function I18nProvider({ children }: { children: ReactNode }) {
  const [lang, setLang] = useState<Lang>(initialLang)
  const [theme, setTheme] = useState<Theme>(() =>
    document.documentElement.getAttribute('data-theme') === 'light' ? 'light' : 'dark')

  useEffect(() => { applyLangToHtml(lang) }, [lang])

  const value = useMemo<I18nValue>(() => ({
    lang,
    toggleLang: () => setLang(prev => {
      const next = prev === 'zh' ? 'en' : 'zh'
      try { localStorage.setItem('yf-lang', next) } catch {}
      return next
    }),
    theme,
    toggleTheme: () => setTheme(prev => {
      const next: Theme = prev === 'light' ? 'dark' : 'light'
      document.documentElement.setAttribute('data-theme', next)
      try { localStorage.setItem('yf-theme', next) } catch {}
      return next
    }),
    t: (zh, vars) => {
      let s = DICT[zh]?.[lang] ?? zh
      if (vars) for (const [k, v] of Object.entries(vars)) s = s.replaceAll(`{${k}}`, String(v))
      return s
    },
  }), [lang, theme])

  return <I18nContext.Provider value={value}>{children}</I18nContext.Provider>
}

export function useI18n() {
  return useContext(I18nContext)
}

/** 主题初始化：与 qr-art 共用 localStorage key，URL 参数优先，共享侧栏自动跟随 */
export function initTheme() {
  const root = document.documentElement
  const fromUrl = new URLSearchParams(location.search).get('theme')
  let saved: string | null = null
  try { saved = localStorage.getItem('yf-theme') } catch {}
  const theme = fromUrl === 'light' || fromUrl === 'dark' ? fromUrl : saved
  if (theme === 'light' || theme === 'dark') {
    root.setAttribute('data-theme', theme)
    if (fromUrl === theme) { try { localStorage.setItem('yf-theme', theme) } catch {} }
  }
}
