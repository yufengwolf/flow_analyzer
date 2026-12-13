const SOURCE_LABEL = {
  alipay: "支付宝",
  wechat: "微信",
  jd: "京东",
  douyin: "抖音",
  meituan: "美团",
  bank: "银行卡",
};

const DIR_LABEL = {
  expense: "支出",
  income: "收入",
  transfer: "转账",
  ignore: "忽略",
  unknown: "未知",
};

const fileInput = document.getElementById("file-input");
const sourceHint = document.getElementById("source-hint");
const importMsg = document.getElementById("import-msg");
const PAGE_SIZE = 50;
let ledgerPage = 1;
let lastLedger = null;

function $(id) {
  return document.getElementById(id);
}

function escapeCell(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function selectedView(name) {
  return document.querySelector(`input[name="${name}"]:checked`)?.value || "classified";
}

async function api(url, options) {
  const response = await fetch(url, options);
  const payload = await response.json().catch(() => ({}));
  if (!response.ok) {
    throw new Error(payload.detail || payload.message || "请求失败");
  }
  return payload;
}

function money(value) {
  return Number(value || 0).toFixed(2);
}

function fillSourceSelects(platforms) {
  const options = platforms
    .map((item) => {
      const disabled = item.implemented ? "" : " disabled";
      const suffix = item.implemented ? "" : "（未接）";
      return `<option value="${item.key}"${disabled}>${item.label}${suffix}</option>`;
    })
    .join("");
  sourceHint.innerHTML = `<option value="">自动识别</option>${options}`;
  const ledgerSource = document.querySelector("#ledger-filter [name=source]");
  ledgerSource.innerHTML = `<option value="">全部平台</option>${platforms
    .map((item) => `<option value="${item.key}">${item.label}</option>`)
    .join("")}`;
}

function fillCategorySelect(items) {
  const select = document.querySelector("#ledger-filter [name=category]");
  if (!select) {
    return;
  }
  const current = select.value;
  const names = [];
  for (const item of items || []) {
    const name = String(item.category || "").trim();
    if (name && !names.includes(name)) {
      names.push(name);
    }
  }
  select.innerHTML = `<option value="">全部分类</option>${names
    .map((name) => `<option value="${escapeCell(name)}">${escapeCell(name)}</option>`)
    .join("")}`;
  if ([...select.options].some((option) => option.value === current)) {
    select.value = current;
  }
}

function table(headers, rows) {
  if (!rows.length) {
    return `<p class="hint">没有数据。</p>`;
  }
  return `<div style="overflow:auto"><table><thead><tr>${headers
    .map((h) => `<th>${escapeCell(h)}</th>`)
    .join("")}</tr></thead><tbody>${rows.join("")}</tbody></table></div>`;
}

function pageCount(total) {
  return Math.max(1, Math.ceil((total || 0) / PAGE_SIZE));
}

function slicePage(rows, page) {
  const start = (page - 1) * PAGE_SIZE;
  return rows.slice(start, start + PAGE_SIZE);
}

function renderPager(targetId, page, total, onPage) {
  const node = $(targetId);
  if (!node) {
    return;
  }
  const pages = pageCount(total);
  if (total <= PAGE_SIZE) {
    node.innerHTML = total ? `<span>共 ${total} 条，按时间从新到旧</span>` : "";
    return;
  }
  const buttons = [];
  buttons.push(
    `<button type="button" data-page="${page - 1}" ${page <= 1 ? "disabled" : ""}>上一页</button>`,
  );
  const windowStart = Math.max(1, page - 2);
  const windowEnd = Math.min(pages, windowStart + 4);
  for (let index = windowStart; index <= windowEnd; index += 1) {
    buttons.push(
      `<button type="button" data-page="${index}" class="${index === page ? "active" : ""}">${index}</button>`,
    );
  }
  buttons.push(
    `<button type="button" data-page="${page + 1}" ${page >= pages ? "disabled" : ""}>下一页</button>`,
  );
  node.innerHTML = `${buttons.join("")}<span>第 ${page}/${pages} 页，共 ${total} 条，按时间从新到旧</span>`;
  node.querySelectorAll("button[data-page]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const next = Number(btn.dataset.page);
      if (!Number.isFinite(next) || next < 1 || next > pages || next === page) {
        return;
      }
      onPage(next);
    });
  });
}

function rawColumns(rows) {
  const order = [];
  const seen = new Set();
  for (const row of rows) {
    const raw = row.raw || {};
    for (const key of Object.keys(raw)) {
      if (!seen.has(key)) {
        seen.add(key);
        order.push(key);
      }
    }
  }
  return order.filter((key) => rows.some((row) => String(row.raw?.[key] ?? "").trim() !== ""));
}

function renderRawTable(rows, extra = "") {
  const columns = rawColumns(rows);
  if (!columns.length) {
    return `<p class="hint">没有原始列。导入时会把文件里的每一列原样存下来。</p>`;
  }
  return table(
    ["平台", ...columns, extra].filter(Boolean),
    rows.map((row) => {
      const cells = columns
        .map((key) => `<td>${escapeCell(row.raw?.[key] ?? "")}</td>`)
        .join("");
      const tail = extra ? `<td>${extra === "操作" ? row._action || "" : ""}</td>` : "";
      return `<tr>
        <td>${escapeCell(SOURCE_LABEL[row.source] || row.source || "")}</td>
        ${cells}${tail}
      </tr>`;
    }),
  );
}

function switchTab(name) {
  document.querySelectorAll(".tabs button").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.tab === name);
  });
  document.querySelectorAll(".panel").forEach((panel) => {
    panel.classList.toggle("hidden", panel.id !== `tab-${name}`);
  });
  if (name === "ledger") {
    loadLedger();
  }
  if (name === "report") {
    loadReport();
  }
  if (name === "rules") {
    loadRules();
  }
}

document.querySelectorAll(".tabs button").forEach((btn) => {
  btn.addEventListener("click", () => switchTab(btn.dataset.tab));
});

async function importOne(file) {
  const data = new FormData();
  data.append("file", file);
  data.append("source", sourceHint.value);
  data.append("owner", $("owner-input")?.value?.trim() || "");
  const result = await api("api/import", { method: "POST", body: data });
  const inserted = result.inserted ?? 0;
  const dupes = result.duplicates ?? 0;
  const ownerLabel = result.owner ? `（归属：${result.owner}）` : "";
  return { ok: true, message: `新增 ${inserted} 条，重复 ${dupes} 条${ownerLabel}` };
}

$("upload-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const files = Array.from(fileInput.files || []);
  if (!files.length) {
    return;
  }
  const submitBtn = event.target.querySelector('button[type="submit"]');
  submitBtn.disabled = true;
  const summary = { ok: 0, fail: 0, inserted: 0, duplicates: 0, errors: [] };
  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    importMsg.textContent = `导入中（${i + 1}/${files.length}）：${file.name}`;
    try {
      const res = await importOne(file);
      if (res.ok) {
        summary.ok += 1;
        const ins = res.message.match(/(?:写入|新增)\s*(\d+)\s*条/);
        const dup = res.message.match(/重复(?:跳过)?\s*(\d+)\s*条/);
        if (ins) summary.inserted += Number(ins[1]);
        if (dup) summary.duplicates += Number(dup[1]);
      } else {
        summary.fail += 1;
        summary.errors.push(`${file.name}：${res.message}`);
      }
    } catch (error) {
      summary.fail += 1;
      summary.errors.push(`${file.name}：${error.message}`);
    }
  }
  const parts = [`成功 ${summary.ok} 个`];
  if (summary.ok) parts.push(`新增 ${summary.inserted} 条，重复 ${summary.duplicates} 条`);
  if (summary.fail) parts.push(`失败 ${summary.fail} 个`);
  importMsg.textContent = parts.join("，");
  if (summary.errors.length) {
    importMsg.textContent += `\n${summary.errors.join("\n")}`;
  }
  loadLedger();
  submitBtn.disabled = false;
  fileInput.value = "";
});

$("ledger-filter").addEventListener("submit", (event) => {
  event.preventDefault();
  ledgerPage = 1;
  loadLedger();
});

async function loadLedger() {
  const form = new FormData($("ledger-filter"));
  const params = new URLSearchParams();
  for (const [key, value] of form.entries()) {
    if (key === "include_ignore") {
      if (value) params.set("include_ignore", "true");
      continue;
    }
    if (value) params.set(key, value);
  }
  params.set("limit", String(PAGE_SIZE));
  params.set("offset", String((ledgerPage - 1) * PAGE_SIZE));
  $("ledger-msg").textContent = "读取中…";
  try {
    lastLedger = await api(`api/ledger/groups?${params}`);
    renderLedger(lastLedger);
  } catch (error) {
    $("ledger-msg").textContent = error.message;
  }
}

function entryRowHtml(row, trClass) {
  const cls = trClass ? ` class="${trClass}"` : "";
  const style = trClass === "group-detail" ? ' style="display:none"' : "";
  const owner = row.owner ? escapeCell(row.owner) : '<span class="muted">(未归属)</span>';
  return `<tr${cls}${style}>
      <td><input type="checkbox" class="row-check" data-id="${row.id}" /></td>
      <td>${escapeCell(row.occurred_at)}</td>
      <td>${owner}</td>
      <td>${escapeCell(SOURCE_LABEL[row.source] || row.source)}</td>
      <td>${escapeCell(DIR_LABEL[row.direction] || row.direction)}</td>
      <td>${escapeCell(row.amount)}</td>
      <td>${escapeCell(categoryLabel(row))}</td>
      <td>${escapeCell(row.raw_category)}</td>
      <td>${escapeCell(row.counterparty)}</td>
      <td>${escapeCell(row.description)}</td>
      <td>
        <button class="linkish" data-ignore="${row.id}" type="button">忽略</button>
      </td>
    </tr>`;
}

function bindIgnoreButtons(container) {
  container.querySelectorAll("[data-ignore]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      await api(`api/ledger/${btn.dataset.ignore}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ direction: "ignore" }),
      });
      loadLedger();
    });
  });
}

function renderLedger(payload) {
  const total = payload.total || 0;
  const groups = payload.groups || [];
  const sortLabels = {
    time_desc: "时间 新到旧",
    time_asc: "时间 旧到新",
    amount_desc: "金额 高到低",
    amount_asc: "金额 低到高",
  };
  const currentSort = $("ledger-filter").querySelector('select[name="sort"]')?.value || "time_desc";
  $("ledger-msg").textContent = `共 ${total} 个对方，按${sortLabels[currentSort] || "时间 新到旧"}`;
  const rows = [];
  groups.forEach((g) => {
    if (g.count === 1) {
      rows.push(entryRowHtml(g.entries[0]));
      return;
    }
    const inc = Number(g.income);
    const exp = Number(g.expense);
    const trf = Number(g.transfer);
    let summaryDir;
    let summaryAmount;
    if (exp > 0 || inc > 0) {
      if (exp >= inc) {
        summaryDir = "支出";
        summaryAmount = exp - inc;
        if (inc > 0) summaryDir += ` ${Math.round((exp / (exp + inc)) * 100)}%`;
      } else {
        summaryDir = "收入";
        summaryAmount = inc - exp;
        if (exp > 0) summaryDir += ` ${Math.round((inc / (exp + inc)) * 100)}%`;
      }
    } else {
      summaryDir = "转账";
      summaryAmount = trf;
    }
    rows.push(`<tr class="group-summary" data-counterparty="${escapeCell(g.counterparty)}" data-expanded="false">
        <td></td>
        <td>${escapeCell(g.last_occurred_at)}</td>
        <td></td>
        <td>${escapeCell(SOURCE_LABEL[g.last_source] || g.last_source)}</td>
        <td>${escapeCell(summaryDir)}</td>
        <td>${escapeCell(summaryAmount.toFixed(2))}</td>
        <td>${escapeCell(g.last_category)}</td>
        <td>${escapeCell(g.last_raw_category)}</td>
        <td>${escapeCell(g.counterparty)}</td>
        <td>${g.count} 笔</td>
        <td><button class="linkish group-toggle" type="button">▸ 展开</button></td>
      </tr>`);
    g.entries.forEach((row) => {
      rows.push(entryRowHtml(row, "group-detail"));
    });
  });
  const headers = ["", "时间", "归属", "平台", "方向", "金额", "分类", "平台原分类", "对方", "说明", "操作"];
  const thead = `<thead><tr>${headers.map((h) => `<th>${h}</th>`).join("")}</tr></thead>`;
  $("ledger-table").innerHTML = `<div style="overflow:auto"><table>${thead}<tbody>${rows.join("")}</tbody></table></div>`;
  bindIgnoreButtons($("ledger-table"));
  // checkbox：绑定点击事件；group-summary 点击不切换 checkbox
  $("ledger-table").querySelectorAll(".row-check").forEach((cb) => {
    cb.addEventListener("click", (e) => e.stopPropagation());
    cb.addEventListener("change", updateDeleteBtnState);
  });
  $("ledger-table").querySelectorAll(".group-summary").forEach((tr) => {
    tr.addEventListener("click", () => {
      const expanded = tr.dataset.expanded === "true";
      const toggle = tr.querySelector(".group-toggle");
      let sibling = tr.nextElementSibling;
      while (sibling && sibling.classList.contains("group-detail")) {
        sibling.style.display = expanded ? "none" : "";
        sibling = sibling.nextElementSibling;
      }
      tr.dataset.expanded = expanded ? "false" : "true";
      if (toggle) toggle.textContent = expanded ? "▸ 展开" : "▾ 折叠";
    });
  });
  renderPager("ledger-pager", ledgerPage, total, (page) => {
    ledgerPage = page;
    loadLedger().then(() => {
      $("ledger-table").scrollIntoView({ block: "start" });
    });
  });
}

$("report-filter").addEventListener("submit", (event) => {
  event.preventDefault();
  loadReport();
});

function bars(items) {
  const max = Math.max(...items.map((item) => Number(item.amount)), 1);
  return items
    .map(
      (item) => `
      <div class="bar">
        <span>${escapeCell(item.key)}</span>
        <i style="width:${(Number(item.amount) / max) * 100}%"></i>
        <span>${escapeCell(item.amount)}</span>
      </div>`,
    )
    .join("") || `<p class="hint">没有数据。</p>`;
}

function categoryBars(tree) {
  const nodes = tree || [];
  if (!nodes.length) {
    return `<p class="hint">没有数据。</p>`;
  }
  const max = Math.max(...nodes.map((item) => Number(item.amount)), 1);
  return nodes
    .map((item) => {
      const children = item.children || [];
      const hasChildren = children.length > 0;
      const childrenMax = hasChildren
        ? Math.max(...children.map((c) => Number(c.amount)), 1)
        : 1;
      const childrenHtml = hasChildren
        ? children
            .map(
              (child) => `
            <div class="bar sub">
              <span>└ ${escapeCell(child.key)}</span>
              <i style="width:${(Number(child.amount) / childrenMax) * 80}%"></i>
              <span>${escapeCell(child.amount)}</span>
            </div>`,
            )
            .join("")
        : "";
      return `
        <div class="cat-row ${hasChildren ? "expandable" : ""}" data-expanded="false">
          <div class="bar primary">
            <span><span class="cat-arrow">${hasChildren ? "▸" : ""}</span>${escapeCell(item.key)}</span>
            <i style="width:${(Number(item.amount) / max) * 100}%"></i>
            <span>${escapeCell(item.amount)}</span>
          </div>
          <div class="cat-children">${childrenHtml}</div>
        </div>`;
    })
    .join("");
}

function bindCategoryExpand(container) {
  container.querySelectorAll(".cat-row.expandable").forEach((row) => {
    row.querySelector(".bar.primary").addEventListener("click", () => {
      const expanded = row.dataset.expanded === "true";
      row.dataset.expanded = String(!expanded);
      const arrow = row.querySelector(".cat-arrow");
      if (arrow) arrow.textContent = expanded ? "▸" : "▾";
    });
  });
}

async function loadReport() {
  const form = new FormData($("report-filter"));
  const params = new URLSearchParams();
  for (const [key, value] of form.entries()) {
    if (value) params.set(key, value);
  }
  const payload = await api(`api/reports?${params}`);
  $("report-total").textContent = `${payload.kind === "income" ? "收入" : "支出"}合计 ${payload.total}，${payload.count} 笔`;
  $("report-periods").innerHTML = bars(payload.periods);
  $("report-categories").innerHTML = categoryBars(payload.category_tree);
  bindCategoryExpand($("report-categories"));
  $("report-sources").innerHTML = bars(
    payload.sources.map((item) => ({ ...item, key: SOURCE_LABEL[item.key] || item.key })),
  );
}

let useSubcategory = false;

function categoryLabel(row) {
  if (useSubcategory && row.subcategory) {
    return `${row.category}/${row.subcategory}`;
  }
  return row.category || "";
}

function showRulesMsg(reclassified) {
  if (reclassified === undefined || reclassified === null) {
    $("rules-msg").textContent = "";
    return;
  }
  if (!reclassified) {
    $("rules-msg").textContent = "已按当前规则重新分类，没有条目需要改。";
    return;
  }
  $("rules-msg").textContent = `已按当前规则重新分类，更新 ${reclassified} 条。`;
}

const RESERVED_SECONDARY = "未分类";

let selectedPrimary = "";
let selectedSecondary = RESERVED_SECONDARY;

function rulesMsg(text) {
  $("rules-msg").textContent = text || "";
}

async function guardRulesAction(fn) {
  try {
    await fn();
    return true;
  } catch (error) {
    rulesMsg(error.message);
    return false;
  }
}

function renderFamilyList(items) {
  $("family-list").innerHTML = items
    .map(
      (row) => `<div class="rule-row"><span>${escapeCell(row.name)}</span>
        <button class="linkish" data-del-family="${row.id}" type="button">删</button></div>`,
    )
    .join("");
  $("family-list").querySelectorAll("[data-del-family]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const result = await api(`api/family/${btn.dataset.delFamily}`, {
        method: "DELETE",
      });
      showRulesMsg(result.reclassified);
      loadRules();
    });
  });
}

async function loadRules() {
  const [rules, family] = await Promise.all([api("api/rules"), api("api/family")]);
  const items = rules.items || [];
  fillCategorySelect(items);
  $("applied-hint").textContent = rules.applied_at ? `上次按规则分类：${rules.applied_at}` : "";
  useSubcategory = Boolean(rules.settings?.use_subcategory);
  const toggle = $("use-subcategory");
  if (toggle) {
    toggle.checked = useSubcategory;
  }
  renderFamilyList(family.items || []);

  if (!items.length) {
    $("category-tabs").innerHTML = '<p class="hint">还没有一级分类，先新增一个。</p>';
    $("keyword-hint").textContent = "先新增一级分类。";
    $("keyword-chips").innerHTML = "";
    $("keyword-form").style.display = "none";
    return;
  }

  // 选中状态容错
  if (!items.some((item) => item.category === selectedPrimary)) {
    selectedPrimary = items[0].category;
    selectedSecondary = RESERVED_SECONDARY;
  }
  const primaryItem = items.find((item) => item.category === selectedPrimary) || items[0];
  selectedPrimary = primaryItem.category;
  const secondaries = primaryItem.secondaries || [];
  if (!secondaries.some((sub) => sub.name === selectedSecondary)) {
    selectedSecondary = secondaries[0]?.name || RESERVED_SECONDARY;
  }
  const isReserved = selectedSecondary === RESERVED_SECONDARY;

  // 一级分类按钮
  const primaryHtml = items
    .map(
      (item) =>
        `<button type="button" data-primary="${escapeCell(item.category)}" class="${
          item.category === selectedPrimary ? "active" : ""
        }">${escapeCell(item.category)}</button>`,
    )
    .join("");
  // 二级分类按钮（含隐式「未分类」桶）
  const secondaryHtml = secondaries
    .map(
      (sub) =>
        `<button type="button" data-secondary="${escapeCell(sub.name)}" class="${
          sub.name === selectedSecondary ? "active" : ""
        }">${escapeCell(sub.name)}</button>`,
    )
    .join("");

  $("category-tabs").innerHTML = `
    <div class="cat-row-block">
      <span class="row-label">一级</span>
      <div class="cat-tabs">${primaryHtml}</div>
      <div class="inline-form">
        <button type="button" class="linkish" id="add-primary">＋新增</button>
        <button type="button" class="linkish" id="rename-primary">改名</button>
        <button type="button" class="linkish" id="delete-primary">删除</button>
      </div>
    </div>
    <div class="cat-row-block">
      <span class="row-label">二级</span>
      <div class="cat-tabs">${secondaryHtml}</div>
      <div class="inline-form">
        <button type="button" class="linkish" id="add-secondary">＋新增</button>
        <button type="button" class="linkish" id="rename-secondary" ${isReserved ? "disabled" : ""}>改名</button>
        <button type="button" class="linkish" id="delete-secondary" ${isReserved ? "disabled" : ""}>删除</button>
      </div>
    </div>
  `;

  // 当前分类的关键词
  const currentSub = secondaries.find((sub) => sub.name === selectedSecondary);
  const keywords = currentSub?.keywords || [];
  $("keyword-hint").textContent = `当前分类：${selectedPrimary}/${selectedSecondary}`;
  $("keyword-chips").innerHTML =
    keywords
      .map(
        (kw) =>
          `<span class="kw-chip ${kw.origin === "user" ? "user" : ""}">${escapeCell(kw.word)}<button type="button" data-del-kw="${kw.id}" aria-label="删除 ${escapeCell(kw.word)}">×</button></span>`,
      )
      .join("") || '<span class="hint">暂无关键词，在下方添加。</span>';
  $("keyword-form").style.display = "";

  // ===== 事件绑定 =====
  $("category-tabs").querySelectorAll("[data-primary]").forEach((btn) => {
    btn.addEventListener("click", () => {
      selectedPrimary = btn.dataset.primary;
      selectedSecondary = RESERVED_SECONDARY;
      loadRules();
    });
  });
  $("category-tabs").querySelectorAll("[data-secondary]").forEach((btn) => {
    btn.addEventListener("click", () => {
      selectedSecondary = btn.dataset.secondary;
      loadRules();
    });
  });
  $("keyword-chips").querySelectorAll("[data-del-kw]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const result = await api(`api/rules/keywords/${btn.dataset.delKw}`, {
        method: "DELETE",
      });
      showRulesMsg(result.reclassified);
      loadRules();
    });
  });

  $("add-primary").addEventListener("click", async () => {
    const name = (prompt("新的一级分类名称") || "").trim();
    if (!name) {
      return;
    }
    const ok = await guardRulesAction(() =>
      api("api/rules/categories", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ name }),
      }),
    );
    if (ok) {
      selectedPrimary = name;
      selectedSecondary = RESERVED_SECONDARY;
      rulesMsg(`已新增一级分类：${name}`);
      loadRules();
    }
  });

  $("rename-primary").addEventListener("click", async () => {
    const name = (prompt("重命名一级分类（历史流水一起更新）", selectedPrimary) || "").trim();
    if (!name || name === selectedPrimary) {
      return;
    }
    const ok = await guardRulesAction(() =>
      api("api/rules/categories", {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ old_name: selectedPrimary, new_name: name }),
      }),
    );
    if (ok) {
      selectedPrimary = name;
      selectedSecondary = RESERVED_SECONDARY;
      rulesMsg(`已重命名为：${name}`);
      loadRules();
    }
  });

  $("delete-primary").addEventListener("click", async () => {
    if (
      !confirm(
        `删除一级分类「${selectedPrimary}」？\n该分类下的二级和关键词会一并删除，历史流水归入「${RESERVED_SECONDARY}」。`,
      )
    ) {
      return;
    }
    const ok = await guardRulesAction(() =>
      api(`api/rules/categories?category=${encodeURIComponent(selectedPrimary)}`, {
        method: "DELETE",
      }),
    );
    if (ok) {
      selectedPrimary = "";
      selectedSecondary = RESERVED_SECONDARY;
      rulesMsg("已删除一级分类。");
      loadRules();
    }
  });

  $("add-secondary").addEventListener("click", async () => {
    const name = (prompt(`在「${selectedPrimary}」下新增二级分类`) || "").trim();
    if (!name) {
      return;
    }
    const ok = await guardRulesAction(() =>
      api("api/rules/subcategories", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ primary: selectedPrimary, name }),
      }),
    );
    if (ok) {
      selectedSecondary = name;
      rulesMsg(`已新增二级分类：${selectedPrimary}/${name}`);
      loadRules();
    }
  });

  $("rename-secondary").addEventListener("click", async () => {
    if (selectedSecondary === RESERVED_SECONDARY) {
      return;
    }
    const name = (prompt("重命名二级分类（历史流水一起更新）", selectedSecondary) || "").trim();
    if (!name || name === selectedSecondary) {
      return;
    }
    const ok = await guardRulesAction(() =>
      api("api/rules/subcategories", {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          primary: selectedPrimary,
          old_name: selectedSecondary,
          new_name: name,
        }),
      }),
    );
    if (ok) {
      selectedSecondary = name;
      rulesMsg(`已重命名为：${selectedPrimary}/${name}`);
      loadRules();
    }
  });

  $("delete-secondary").addEventListener("click", async () => {
    if (selectedSecondary === RESERVED_SECONDARY) {
      return;
    }
    if (
      !confirm(
        `删除二级分类「${selectedPrimary}/${selectedSecondary}」？\n其关键词会一并删除，历史流水回到「${RESERVED_SECONDARY}」。`,
      )
    ) {
      return;
    }
    const params = new URLSearchParams({ primary: selectedPrimary, name: selectedSecondary });
    const ok = await guardRulesAction(() =>
      api(`api/rules/subcategories?${params}`, { method: "DELETE" }),
    );
    if (ok) {
      selectedSecondary = RESERVED_SECONDARY;
      rulesMsg("已删除二级分类。");
      loadRules();
    }
  });
}

$("use-subcategory").addEventListener("change", async (event) => {
  const result = await api("api/settings", {
    method: "PATCH",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ use_subcategory: event.target.checked }),
  });
  useSubcategory = Boolean(result.use_subcategory);
  if (lastLedger) {
    renderLedger(lastLedger);
  }
  if (document.querySelector('.tabs button[data-tab="report"].active')) {
    loadReport();
  }
});

$("reclassify-btn").addEventListener("click", async () => {
  const msg = $("rules-msg");
  try {
    msg.textContent = "正在按当前规则重新分类…";
    const result = await api("api/reclassify", { method: "POST" });
    const reclassified = result.reclassified ?? result.updated ?? 0;
    msg.textContent = reclassified > 0
      ? `分类完成：更新 ${reclassified} 条。`
      : "分类完成：没有条目需要改。";
    loadRules();
  } catch (error) {
    msg.textContent = error.message;
  }
});

$("rebuild-seeds-btn").addEventListener("click", async () => {
  const ok = confirm(
    "按 seeds/keywords.json 重建分类？\n\n会清空当前所有一级、二级和关键词（包含你在页面上手动添加的），然后按 seeds 重新播种并重算历史流水。",
  );
  if (!ok) {
    return;
  }
  const msg = $("rules-msg");
  try {
    msg.textContent = "正在按 seeds 重建分类…";
    const result = await api("api/rules/rebuild-seeds", { method: "POST" });
    msg.textContent = `已重建 ${result.categories.length} 个一级分类，重算 ${result.reclassified} 条流水。`;
    selectedPrimary = "";
    selectedSecondary = RESERVED_SECONDARY;
    loadRules();
    loadLedger();
  } catch (error) {
    msg.textContent = error.message;
  }
});

$("keyword-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  if (!selectedPrimary) {
    $("rules-msg").textContent = "先选一个一级分类。";
    return;
  }
  const form = new FormData(event.target);
  const category = `${selectedPrimary}/${selectedSecondary}`;
  try {
    const result = await api("api/rules/keywords", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ category, word: form.get("word") }),
    });
    event.target.reset();
    showRulesMsg(result.reclassified);
    loadRules();
  } catch (error) {
    $("rules-msg").textContent = error.message;
  }
});

$("family-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const form = new FormData(event.target);
  const result = await api("api/family", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ name: form.get("name") }),
  });
  event.target.reset();
  showRulesMsg(result.reclassified);
  loadRules();
});

api("api/platforms").then((payload) => fillSourceSelects(payload.items));
api("api/rules").then((payload) => fillCategorySelect(payload.items));
api("api/settings").then((payload) => {
  useSubcategory = Boolean(payload.use_subcategory);
  loadLedger();
});

// ============ Owners & Delete ============

let cachedOwners = [];

async function loadOwners() {
  try {
    const payload = await api("api/owners");
    cachedOwners = payload.items || [];
  } catch {
    cachedOwners = [];
  }
  fillOwnerSelects();
}

function fillOwnerSelects() {
  const ownerOpts = cachedOwners.length
    ? cachedOwners.map((o) => `<option value="${escapeCell(o)}">${escapeCell(o)}</option>`).join("")
    : '<option value="">（还没有归属人）</option>';
  const ledgerSel = $("ledger-owner-filter");
  if (ledgerSel) {
    const cur = ledgerSel.value;
    ledgerSel.innerHTML = `<option value="">全部归属</option>${ownerOpts}`;
    if (cur && [...ledgerSel.options].some((o) => o.value === cur)) ledgerSel.value = cur;
  }
  const reportSel = $("report-owner-filter");
  if (reportSel) {
    const cur = reportSel.value;
    reportSel.innerHTML = `<option value="">全部归属（对比模式）</option>${ownerOpts}`;
    if (cur && [...reportSel.options].some((o) => o.value === cur)) reportSel.value = cur;
  }
}

function updateDeleteBtnState() {
  const btn = $("delete-selected-btn");
  if (!btn) return;
  const checked = document.querySelectorAll("#ledger-table .row-check:checked");
  btn.disabled = checked.length === 0;
  btn.textContent = checked.length ? `删除选中 (${checked.length})` : "删除选中";
}

$("delete-selected-btn")?.addEventListener("click", async () => {
  const checked = document.querySelectorAll("#ledger-table .row-check:checked");
  const ids = [...checked].map((cb) => Number(cb.dataset.id)).filter((id) => id);
  if (!ids.length) return;
  if (!confirm(`确定要删除选中的 ${ids.length} 条流水吗？此操作不可恢复。`)) return;
  try {
    const result = await api("api/ledger/delete", {
      method: "DELETE",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ ids }),
    });
    $("ledger-msg").textContent = `已删除 ${result.deleted} 条`;
    await loadOwners(); // owner 列表可能变化
    loadLedger();
  } catch (error) {
    $("ledger-msg").textContent = error.message;
  }
});

// ============ Report by Owner ============

function renderByOwnerSection(byOwner) {
  const container = $("report-by-owner");
  if (!container || !byOwner || byOwner.length <= 1) {
    if (container) container.innerHTML = "";
    return;
  }
  // 简化版对比卡：每人一个小卡片显示合计
  const cards = byOwner.map((item) => {
    const kindLabel = Number(item.total) >= 0 ? "" : "";
    return `<div class="owner-card">
      <div class="owner-name">${escapeCell(item.owner)}</div>
      <div class="owner-total">${escapeCell(item.total)} <span class="owner-count">${item.count} 笔</span></div>
      <div class="owner-bars">${bars(item.periods)}</div>
    </div>`;
  }).join("");
  container.innerHTML = `<h3>按归属人对比</h3><div class="owner-grid">${cards}</div>`;
}

// 覆盖 loadReport，增加 by_owner 渲染和 owner filter 传参
const _origLoadReport = loadReport;
function loadReport() {
  const form = new FormData($("report-filter"));
  const params = new URLSearchParams();
  for (const [key, value] of form.entries()) {
    if (value) params.set(key, value);
  }
  api(`api/reports?${params}`).then((payload) => {
    const ownerLabel = payload.owner ? ` · ${payload.owner}` : "";
    $("report-total").textContent = `${payload.kind === "income" ? "收入" : "支出"}合计 ${payload.total}，${payload.count} 笔${ownerLabel}`;
    renderByOwnerSection(payload.by_owner);
    $("report-periods").innerHTML = bars(payload.periods);
    $("report-categories").innerHTML = categoryBars(payload.category_tree);
    bindCategoryExpand($("report-categories"));
    $("report-sources").innerHTML = bars(
      payload.sources.map((item) => ({ ...item, key: SOURCE_LABEL[item.key] || item.key })),
    );
  }).catch((error) => {
    $("report-total").textContent = error.message;
  });
}

// 初始加载 owners
loadOwners();
