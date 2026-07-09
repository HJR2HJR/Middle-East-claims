const state = {
  inventory: [],
  reimbursements: [],
  damageIssues: [],
  lostIssues: [],
  claimBaseDate: null,
  lostStats: { raw: 0, inWindow: 0, withQty: 0 },
  activePage: "damage",
  activeFilter: "all",
  selectedId: null,
  expandedGroups: new Set(),
  expandedSites: new Set(),
};

const CACHE_KEY = "mena-claims-cache-v1";

const CATEGORY = {
  strong: { label: "等待索赔", rank: 1 },
  paid: { label: "索赔到账", rank: 2 },
};

const $ = (selector) => document.querySelector(selector);
const $$ = (selector) => [...document.querySelectorAll(selector)];

$("#analyzeBtn").addEventListener("click", analyzeUploads);
$("#exportBtn").addEventListener("click", exportIssues);
$("#exportHtmlBtn").addEventListener("click", exportHtmlSnapshot);
$("#resetBtn").addEventListener("click", clearCurrentSession);
$("#inventoryFiles").addEventListener("change", () => updateFileCount("inventoryFiles", "inventoryCount"));
$("#reimbursementFiles").addEventListener("change", () => updateFileCount("reimbursementFiles", "reimbursementCount"));
$("#searchBox").addEventListener("input", render);
$("#sortBy").addEventListener("change", render);
$$(".page-tab").forEach((button) => {
  button.addEventListener("click", () => {
    state.activePage = button.dataset.page;
    setActiveFilter("all");
    $("#searchBox").value = "";
    state.selectedId = null;
    state.expandedGroups = new Set(groupIssuesForView(currentIssues()).map((group) => group.key));
    state.expandedSites = new Set(groupIssuesForView(currentIssues()).flatMap((group) => group.sites.map((site) => site.key)));
    $$(".page-tab").forEach((tab) => tab.classList.toggle("active", tab === button));
    persistCache();
    render();
  });
});
$$(".tab").forEach((button) => {
  button.addEventListener("click", () => {
    setActiveFilter(button.dataset.filter);
    render();
  });
});

function setActiveFilter(filter) {
  state.activeFilter = filter;
  $$(".tab").forEach((tab) => tab.classList.toggle("active", tab.dataset.filter === filter));
  persistCache();
}

async function analyzeUploads() {
  const inventoryFiles = [...$("#inventoryFiles").files];
  const reimbursementFiles = [...$("#reimbursementFiles").files];
  if (!inventoryFiles.length) {
    setStatus("请先上传盘存表");
    return;
  }
  if (!window.XLSX) {
    setStatus("XLSX 解析库未加载");
    return;
  }

  setStatus("读取中");
  state.inventory = [];
  state.reimbursements = [];
  state.damageIssues = [];
  state.lostIssues = [];
  state.claimBaseDate = null;
  state.lostStats = { raw: 0, inWindow: 0, withQty: 0 };
  state.selectedId = null;
  state.expandedGroups = new Set();
  state.expandedSites = new Set();
  $("#searchBox").value = "";
  setActiveFilter("all");

  for (const file of inventoryFiles) {
    const rows = await readWorkbookRows(file);
    state.inventory.push(...rows.map((row) => normalizeInventory(row, file.name)).filter(Boolean));
  }
  for (const file of reimbursementFiles) {
    const rows = await readWorkbookRows(file);
    state.reimbursements.push(...rows.map((row) => normalizeReimbursement(row, file.name)).filter(Boolean));
  }

  state.claimBaseDate = latestDate(state.inventory) || new Date();
  state.damageIssues = buildDamageIssues(state.inventory, state.reimbursements);
  state.lostIssues = buildLostIssues(state.inventory, state.reimbursements);
  state.expandedGroups = new Set(groupIssuesForView(currentIssues()).map((group) => group.key));
  state.expandedSites = new Set(groupIssuesForView(currentIssues()).flatMap((group) => group.sites.map((site) => site.key)));
  setStatus(`残损 ${visibleIssueCount(state.damageIssues)} 条 · 丢失 ${visibleIssueCount(state.lostIssues)} 条 · misplaced 原始${state.lostStats.raw} / 60天${state.lostStats.inWindow} / 原数量${state.lostStats.withQty} · 基准 ${formatDate(state.claimBaseDate)}`);
  persistCache();
  render();
}

function clearCurrentSession() {
  state.inventory = [];
  state.reimbursements = [];
  state.damageIssues = [];
  state.lostIssues = [];
  state.claimBaseDate = null;
  state.lostStats = { raw: 0, inWindow: 0, withQty: 0 };
  state.activePage = "damage";
  state.activeFilter = "all";
  state.selectedId = null;
  state.expandedGroups = new Set();
  state.expandedSites = new Set();
  $("#searchBox").value = "";
  $("#sortBy").value = "risk";
  setActiveFilter("all");
  $("#inventoryFiles").value = "";
  $("#reimbursementFiles").value = "";
  updateFileCount("inventoryFiles", "inventoryCount");
  updateFileCount("reimbursementFiles", "reimbursementCount");
  localStorage.removeItem(CACHE_KEY);
  setStatus("等待上传");
  render();
}

function persistCache() {
  try {
    const hasData = state.inventory.length || state.reimbursements.length;
    if (!hasData) return;
    localStorage.setItem(CACHE_KEY, JSON.stringify({
      inventory: state.inventory.map(serializeRecord),
      reimbursements: state.reimbursements.map(serializeRecord),
      claimBaseDate: formatDate(state.claimBaseDate),
      activePage: state.activePage,
      activeFilter: state.activeFilter,
      statusText: $("#runStatus").textContent,
    }));
  } catch {}
}

function restoreCache() {
  try {
    const cached = JSON.parse(localStorage.getItem(CACHE_KEY) || "null");
    if (!cached) return false;
    state.inventory = (cached.inventory || []).map(deserializeRecord);
    state.reimbursements = (cached.reimbursements || []).map(deserializeRecord);
    state.claimBaseDate = parseDate(cached.claimBaseDate) || latestDate(state.inventory) || new Date();
    state.activePage = cached.activePage === "lost" ? "lost" : "damage";
    state.activeFilter = cached.activeFilter && (cached.activeFilter === "all" || CATEGORY[cached.activeFilter]) ? cached.activeFilter : "all";
    state.damageIssues = buildDamageIssues(state.inventory, state.reimbursements);
    state.lostIssues = buildLostIssues(state.inventory, state.reimbursements);
    state.expandedGroups = new Set(groupIssuesForView(currentIssues()).map((group) => group.key));
    state.expandedSites = new Set(groupIssuesForView(currentIssues()).flatMap((group) => group.sites.map((site) => site.key)));
    $$(".page-tab").forEach((tab) => tab.classList.toggle("active", tab.dataset.page === state.activePage));
    setActiveFilter(state.activeFilter);
    setStatus(cached.statusText || `已载入上次分析 · 基准 ${formatDate(state.claimBaseDate)}`);
    return true;
  } catch {
    return false;
  }
}

function serializeRecord(record) {
  return {
    ...record,
    date: formatDate(record.date),
  };
}

function deserializeRecord(record) {
  return {
    ...record,
    date: parseDate(record.date),
  };
}

function readWorkbookRows(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const workbook = XLSX.read(event.target.result, { type: "array", cellDates: true });
        const sheetName = workbook.SheetNames.find((name) => name.toLowerCase() === "sheet1") || workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        resolve(XLSX.utils.sheet_to_json(sheet, { defval: "", raw: false }));
      } catch (error) {
        reject(error);
      }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

function normalizeInventory(row, source) {
  const storeParts = splitStoreAndSite(pick(row, ["店铺", "store"]));
  const record = {
    source,
    rawStore: storeParts.raw,
    store: storeParts.store,
    date: parseDate(pick(row, ["发货日期", "date", "时间"])),
    transactionId: normalizeTransactionId(pick(row, ["交易编号", "transaction id"])),
    msku: pick(row, ["MSKU", "sku"]),
    fnsku: pick(row, ["FNSKU"]),
    title: pick(row, ["标题", "title"]),
    center: pick(row, ["运营中心", "fulfillment center", "fc"]),
    qty: toNumber(pick(row, ["数量", "quantity", "qty"])),
    reason: pick(row, ["原因", "reason"]),
    disposition: pick(row, ["库存属性", "disposition"]),
  };
  record.site = storeParts.site;
  if (!record.date || (!record.fnsku && !record.msku) || !record.reason) return null;
  record.key = keyOf(record);
  record.search = [
    record.store,
    record.site,
    record.msku,
    record.fnsku,
    record.transactionId,
    record.title,
    record.center,
    record.reason,
    record.disposition,
    record.rawStore,
  ].join(" ").toLowerCase();
  return record;
}

function normalizeReimbursement(row, source) {
  const storeParts = splitStoreAndSite(pick(row, ["店铺", "store"]), pick(row, ["国家", "country"]));
  const record = {
    source,
    rawStore: storeParts.raw,
    store: storeParts.store,
    country: pick(row, ["国家", "country"]),
    date: parseDate(pick(row, ["时间", "date"])),
    reimbursementId: String(pick(row, ["赔偿编号", "reimbursement id"]) || ""),
    orderId: String(pick(row, ["订单号", "order id"]) || "").trim(),
    reason: pick(row, ["原因", "reason"]),
    msku: pick(row, ["MSKU", "sku"]),
    fnsku: pick(row, ["FNSKU"]),
    asin: pick(row, ["ASIN"]),
    title: pick(row, ["标题", "title"]),
    condition: pick(row, ["状况", "condition"]),
    currency: pick(row, ["币种", "currency"]),
    unitAmount: toNumber(pick(row, ["每件商品赔偿金额", "amount per unit"])),
    totalAmount: toNumber(pick(row, ["总金额", "total amount"])),
    cashQty: toNumber(pick(row, ["赔偿数量（现金）", "cash quantity"])),
    inventoryQty: toNumber(pick(row, ["赔偿数量（库存）", "inventory quantity"])),
    totalQty: toNumber(pick(row, ["赔偿数量（总计）", "total quantity"])),
    originalType: pick(row, ["原始赔偿类型", "original reimbursement type"]),
  };
  record.site = storeParts.site;
  if (!record.date || (!record.fnsku && !record.msku) || !record.reason) return null;
  record.key = keyOf(record);
  return record;
}

function splitStoreAndSite(store, country = "") {
  const raw = String(store || "").trim();
  const match = raw.match(/^(.+)-([A-Za-z]{2,3})$/);
  if (match) {
    return {
      raw,
      store: match[1].trim(),
      site: match[2].trim().toUpperCase(),
    };
  }
  return {
    raw,
    store: raw || "未知店铺",
    site: inferSite(raw, country),
  };
}

function inferSite(store, country = "") {
  const text = `${store || ""} ${country || ""}`.toUpperCase();
  if (text.includes("沙特") || /(^|[-_\s])SA($|[-_\s])/.test(text)) return "SA";
  if (text.includes("阿联酋") || /(^|[-_\s])AE($|[-_\s])/.test(text)) return "AE";
  if (text.includes("阿联酋")) return "AE";
  return "未识别";
}

function pick(row, names) {
  const entries = Object.entries(row);
  for (const name of names) {
    const found = entries.find(([key]) => normalizeHeader(key) === normalizeHeader(name));
    if (found) return typeof found[1] === "string" ? found[1].trim() : found[1];
  }
  return "";
}

function normalizeHeader(value) {
  return String(value).trim().toLowerCase().replace(/\s+/g, "");
}

function parseDate(value) {
  if (value instanceof Date && !Number.isNaN(value)) return startOfDay(value);
  if (typeof value === "number" && Number.isFinite(value)) {
    const excelEpoch = new Date(1899, 11, 30);
    return startOfDay(new Date(excelEpoch.getTime() + value * 86400000));
  }
  const text = String(value || "").trim();
  if (!text) return null;

  const iso = text.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (iso) return startOfDay(new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3])));

  const slash = text.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})/);
  if (slash) {
    const a = Number(slash[1]);
    const b = Number(slash[2]);
    const y = Number(slash[3]) < 100 ? 2000 + Number(slash[3]) : Number(slash[3]);
    const dayFirst = a > 12;
    const month = dayFirst ? b : a;
    const day = dayFirst ? a : b;
    return startOfDay(new Date(y, month - 1, day));
  }

  const date = new Date(text.replace(/\//g, "-"));
  if (!Number.isNaN(date)) return startOfDay(date);
  return null;
}

function startOfDay(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

function toNumber(value) {
  const number = Number(String(value ?? "").replace(/,/g, "").trim());
  return Number.isFinite(number) ? number : 0;
}

function normalizeTransactionId(value) {
  return String(value ?? "").replace(/,/g, "").trim();
}

function keyOf(record) {
  return [record.store || "", record.site || "", record.fnsku || "", record.msku || "", record.center || ""].join("|");
}

function buildDamageIssues(inventory, reimbursements) {
  const byKey = groupBy(inventory, (item) => item.key);
  const issues = [];

  for (const records of byKey.values()) {
    records.sort((a, b) => a.date - b.date || a.transactionId.localeCompare(b.transactionId));

    const unsellableRecords = records
      .filter(isWarehouseUnsellable)
      .filter((record) => record.qty > 0 && isWithinClaimWindow(record.date));
    for (const event of unsellableRecords) {
      const offsetFound = findNearestOffsettingInventoryFound(event, records);
      const related = records.filter((record) =>
        record === event ||
        record === offsetFound ||
        isWarehouseTransferToHolding(record) ||
        isSellableWarehouseDamage(record)
      );
      issues.push(makeIssue("warehouseUnsellable", event, related, [], {
        qty: Math.abs(event.qty),
        offsetFound,
        hasHoldingTransfer: records.some(isWarehouseTransferToHolding),
      }));
    }

    const hasWarehouseUnsellable = unsellableRecords.length > 0;
    const sellableDamageRecords = records.filter((record) => isSellableWarehouseDamage(record) && isWithinClaimWindow(record.date));
    if (!hasWarehouseUnsellable && sellableDamageRecords.length) {
      const netQty = sellableDamageRecords.reduce((sum, record) => sum + record.qty, 0);
      if (netQty < 0) {
        const start = sellableDamageRecords[0];
        const related = records.filter((record) => isSellableWarehouseDamage(record) || isWarehouseTransferToHolding(record));
        issues.push(makeIssue("sellableDamageWithoutUnsellable", start, related, [], {
          qty: Math.abs(netQty),
        }));
      }
    }
  }

  assignDamageReimbursements(issues, reimbursements);
  return issues.map((issue, index) => ({ ...issue, page: "damage", id: `damage-${index}` }));
}

function buildLostIssues(inventory, reimbursements) {
  const misplaced = inventory.filter(isInventoryMisplaced);
  const inWindow = misplaced.filter((record) => isWithinClaimWindow(record.date));
  const withQty = inWindow.filter((record) => record.qty !== 0);
  state.lostStats = {
    raw: misplaced.length,
    inWindow: inWindow.length,
    withQty: withQty.length,
  };

  const candidates = inWindow
    .map((record) => makeIssue("inventoryMisplaced", record, [record], [], {
      qty: Math.abs(record.qty) || 1,
    }));

  const lostPayments = reimbursements
    .filter((record) => normalizeReason(record.reason) === "lost_warehouse")
    .sort((a, b) => a.date - b.date);

  for (const payment of lostPayments) {
    const paymentQty = reimbursedQtyOf(payment);
    const match = candidates
      .filter((issue) =>
        issue.category !== "paid" &&
        issue.store === payment.store &&
        issue.site === payment.site &&
        sameSku(issue, payment) &&
        (paymentQty === 0 || paymentQty >= issue.qty) &&
        payment.date >= issue.start.date
      )
      .sort((a, b) => b.start.date - a.start.date)[0];
    if (match) {
      match.reimbursements = [payment];
      markIssuePaid(match, "已匹配到 Lost_Warehouse 赔偿记录，按丢失索赔到账处理。");
    }
  }

  return candidates.map((issue, index) => ({ ...issue, page: "lost", id: `lost-${index}` }));
}

function makeIssue(type, start, related, matches, detail) {
  const qty = detail.qty || 1;
  const paidAmount = sumReimbursedAmount(matches);
  const age = daysBetween(start.date, claimBaseDate());
  let category = "strong";
  let verdict = "存在库存异常线索，但证据链不够完整，建议人工核查后处理。";
  let basis = "异常库存流水";
  let action = "先打开原始报告核对相同 FNSKU、运营中心和日期附近的记录。";

  if (type === "warehouseUnsellable") {
    category = "strong";
    verdict = "仓库残损库存出现“无法销售/无法履约库存”正数记录，按可索赔残损候选处理。";
    basis = `库存属性：仓库残损库存；原因：无法销售/无法履约库存；数量：${qty} 件。`;
    action = detail.hasHoldingTransfer
      ? "同组出现“转入托管账户”，已检查赔偿表；未匹配赔偿时仍需索赔。"
      : "未见精确抵消或已赔记录，可提交索赔。";
    if (detail.offsetFound) {
      category = "nonclaim";
      verdict = "这条“无法销售/无法履约库存”被最近的“库存找回”精确抵消，已从当前索赔列表隐藏。";
      basis = `无法销售/无法履约库存 ${start.qty} 件，与 ${formatDate(detail.offsetFound.date)} 的库存找回 ${detail.offsetFound.qty} 件刚好抵消。`;
      action = "不放入索赔清单，只保留为抵消说明。";
    }
  }

  if (type === "sellableDamageWithoutUnsellable") {
    category = "strong";
    verdict = "可售库存出现“亚马逊仓库内残损”扣除，且同组没有“无法销售/无法履约库存”相关数据，标记为可索赔。";
    basis = `库存属性：可售库存；原因：亚马逊仓库内残损；净扣减：${qty} 件。`;
    action = "可提交索赔，并说明没有找到对应的仓库残损库存入账记录。";
  }

  if (type === "inventoryMisplaced") {
    category = "strong";
    verdict = "60 天内出现“库存丢失/错放”流水，按丢失索赔候选处理。";
    basis = `原因：库存丢失/错放；库存属性：${translateDisposition(start.disposition)}；数量：${qty} 件。`;
    action = "匹配 Lost_Warehouse 赔偿时，按同店铺、站点、SKU、数量向前找最近的丢失记录。";
  }

  return {
    type,
    category,
    verdict,
    start,
    qty,
    age,
    daysLeft: 60 - age,
    related,
    reimbursements: matches,
    paidAmount,
    basis,
    action,
    title: start.title,
    store: start.store,
    msku: start.msku,
    fnsku: start.fnsku,
    center: start.center,
    site: start.site,
    search: [start.search, verdict, ...matches.map((item) => item.reason)].join(" ").toLowerCase(),
  };
}

function assignDamageReimbursements(issues, reimbursements) {
  const paid = new Set();
  const payments = reimbursements
    .filter((record) => record.reason === "Damaged_Warehouse")
    .filter((record) => reimbursedQtyOf(record) > 0 || Math.abs(record.totalAmount || 0) > 0)
    .sort((a, b) => a.date - b.date);

  for (const issue of [...issues].sort((a, b) => a.start.date - b.start.date || a.qty - b.qty)) {
    if (issue.category === "nonclaim") continue;
    const payment = pickBestDamagePayment(issue, payments, paid);
    if (!payment) continue;
    paid.add(payment);
    issue.reimbursements = [payment];
    markIssuePaid(issue, "已匹配到单条仓库残损赔偿记录，按到账处理。");
  }
}

function pickBestDamagePayment(issue, payments, paid) {
  const matches = payments.filter((record) =>
    !paid.has(record) &&
    record.store === issue.store &&
    record.site === issue.site &&
    sameSku(issue, record) &&
    betweenDays(record.date, issue.start.date, -14, 120)
  );
  if (!matches.length) return null;

  const exactQty = matches.filter((record) => reimbursedQtyOf(record) === issue.qty);
  const pool = exactQty.length ? exactQty : matches;
  return [...pool].sort((a, b) => {
    const aQtyGap = Math.abs(reimbursedQtyOf(a) - issue.qty);
    const bQtyGap = Math.abs(reimbursedQtyOf(b) - issue.qty);
    const aDateGap = Math.abs(daysBetween(issue.start.date, a.date));
    const bDateGap = Math.abs(daysBetween(issue.start.date, b.date));
    return aQtyGap - bQtyGap || aDateGap - bDateGap || a.date - b.date;
  })[0];
}

function markIssuePaid(issue, verdictText = "已匹配到赔偿记录，按到账处理。") {
  issue.category = "paid";
  issue.paidAmount = sumReimbursedAmount(issue.reimbursements);
  issue.verdict = verdictText;
  const reasons = issue.reimbursements.map((record) => translateReimbursementReason(record.reason)).join(" / ");
  issue.basis = `赔偿原因：${reasons || "已匹配赔偿"}；到账金额：${formatMoney(issue.paidAmount)} AED。`;
  issue.action = "已匹配到账记录，可继续核对赔偿编号、数量和是否有后续扣回。";
  issue.search = [issue.search, reasons, issue.reimbursements.map((record) => record.reimbursementId).join(" ")].join(" ").toLowerCase();
}

function isWithinClaimWindow(date) {
  const age = daysBetween(date, claimBaseDate());
  return age >= 0 && age <= 60;
}

function claimBaseDate() {
  return state.claimBaseDate || new Date();
}

function latestDate(records) {
  return records
    .map((record) => record.date)
    .filter(Boolean)
    .sort((a, b) => b - a)[0] || null;
}

function isSellableWarehouseDamage(record) {
  return record.disposition === "SELLABLE" &&
    record.reason === "Damaged at Amazon fulfillment center" &&
    record.qty < 0;
}

function isWarehouseUnsellable(record) {
  return record.disposition === "WAREHOUSE_DAMAGED" &&
    record.reason === "Unsellable/unfulfillable inventory";
}

function isWarehouseInventoryFound(record) {
  return record.disposition === "WAREHOUSE_DAMAGED" &&
    record.reason === "Inventory found";
}

function isWarehouseTransferToHolding(record) {
  return record.disposition === "WAREHOUSE_DAMAGED" &&
    record.reason === "Transfer to holding account";
}

function isInventoryMisplaced(record) {
  return normalizeReason(record.reason).includes("misplaced");
}

function normalizeReason(reason) {
  return String(reason || "").trim().toLowerCase();
}

function findNearestOffsettingInventoryFound(event, records) {
  return records
    .filter((record) => isWarehouseInventoryFound(record) && record.qty === -event.qty)
    .sort((a, b) => Math.abs(daysBetween(event.date, a.date)) - Math.abs(daysBetween(event.date, b.date)))[0] || null;
}

function reimbursementMatches(event, reimbursements, daysAfter, claimType) {
  const allowedReasons = claimType === "damage"
    ? ["Damaged_Warehouse", "Payment_Retraction"]
    : ["Lost_Warehouse", "Lost_Inbound", "Payment_Retraction"];
  return reimbursements.filter((record) => {
    const sameItem = sameSku(event, record);
    const sameAccount = record.store === event.store && record.site === event.site;
    return sameItem &&
      sameAccount &&
      allowedReasons.includes(record.reason) &&
      betweenDays(record.date, event.date, -14, daysAfter);
  });
}

function sameSku(a, b) {
  return Boolean(
    (a.fnsku && b.fnsku && a.fnsku === b.fnsku) ||
    (a.msku && b.msku && a.msku === b.msku)
  );
}

function groupBy(items, getter) {
  const map = new Map();
  for (const item of items) {
    const key = getter(item);
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(item);
  }
  return map;
}

function betweenDays(date, base, min, max) {
  const days = daysBetween(base, date);
  return days >= min && days <= max;
}

function daysBetween(a, b) {
  return Math.floor((startOfDay(b) - startOfDay(a)) / 86400000);
}

function sumReimbursedQty(records) {
  return records.reduce((sum, record) => sum + reimbursedQtyOf(record), 0);
}

function reimbursedQtyOf(record) {
  return Math.max(0, record.totalQty || record.cashQty || record.inventoryQty || 0);
}

function sumReimbursedAmount(records) {
  return records.reduce((sum, record) => sum + Math.max(0, record.totalAmount || 0), 0);
}

function amountText(issue) {
  return issue.category === "paid" ? `${formatMoney(issue.paidAmount)} AED` : "未到账";
}

function formatMoney(value) {
  return Number(value || 0).toLocaleString("en-US", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

function currentIssues() {
  return state.activePage === "lost" ? state.lostIssues : state.damageIssues;
}

function render() {
  renderPageTabs();
  renderMetrics();
  renderList();
  renderDetail();
}

function renderPageTabs() {
  const labels = { damage: "残损", lost: "丢失" };
  $$(".page-tab").forEach((button) => {
    const page = button.dataset.page;
    const count = visibleIssueCount(page === "lost" ? state.lostIssues : state.damageIssues);
    button.classList.toggle("active", page === state.activePage);
    button.textContent = count ? `${labels[page]} ${count}` : labels[page];
  });
}

function visibleIssueCount(issues) {
  return issues.filter((issue) => CATEGORY[issue.category]).length;
}

function renderMetrics() {
  const metrics = $("#metrics");
  const visibleIssues = currentIssues().filter((issue) => CATEGORY[issue.category]);
  const counts = countBy(visibleIssues, (issue) => issue.category);
  const totalQty = visibleIssues.reduce((sum, issue) => sum + issue.qty, 0);
  const paidAmount = visibleIssues.reduce((sum, issue) => sum + (issue.category === "paid" ? issue.paidAmount : 0), 0);
  const rows = [
    ["全部明细", visibleIssues.length],
    ["等待索赔", counts.strong || 0],
    ["索赔到账", counts.paid || 0],
    ["已到账", `${formatMoney(paidAmount)} AED`],
  ];
  metrics.innerHTML = rows.map(([label, value]) => `
    <article class="metric-card">
      <span class="metric-label">${escapeHtml(label)}</span>
      <strong class="metric-value">${escapeHtml(value)}</strong>
    </article>
  `).join("");
}

function renderList() {
  const list = $("#issueList");
  const query = $("#searchBox").value.trim().toLowerCase();
  const issues = filteredIssues(query);

  if (!issues.length) {
    const pageTotal = visibleIssueCount(currentIssues());
    const filterLabel = state.activeFilter === "all" ? "全部" : CATEGORY[state.activeFilter]?.label || state.activeFilter;
    list.innerHTML = `<div class="empty-state">没有匹配的 60 天内索赔明细。当前页共 ${pageTotal} 条，筛选：${escapeHtml(filterLabel)}${query ? `，搜索：${escapeHtml(query)}` : ""}。</div>`;
    return;
  }

  const grouped = groupIssuesForView(issues);
  list.innerHTML = grouped.map((group) => `
    <section class="store-group">
      <button class="group-head" type="button" data-group="${escapeHtml(group.key)}">
        <span class="chevron">${state.expandedGroups.has(group.key) ? "⌄" : "›"}</span>
        <span class="group-name">${escapeHtml(group.store)}</span>
        <span class="group-summary">${group.siteCount} 个站点 · ${group.count} 个产品 · ${group.qty} 件 · ${group.amountText}</span>
      </button>
      <div class="product-list ${state.expandedGroups.has(group.key) ? "open" : ""}">
        ${group.sites.map((site) => `
          <div class="site-section">
            <button class="site-head" type="button" data-site="${escapeHtml(site.key)}">
              <span class="site-head-main">
                <span class="site-chevron">${state.expandedSites.has(site.key) ? "⌄" : "›"}</span>
                <span class="site-pill">${escapeHtml(site.site)}</span>
              </span>
              <span>${site.count} 个产品 · ${site.qty} 件</span>
            </button>
            <div class="site-items ${state.expandedSites.has(site.key) ? "open" : ""}">
            ${site.items.map((issue) => `
          <article class="product-row ${state.selectedId === issue.id ? "active" : ""}" data-id="${issue.id}">
            <div class="product-main">
              <div class="product-title">
                <span class="tag ${issue.category}">${escapeHtml(CATEGORY[issue.category].label)}</span>
                <strong>${escapeHtml(issue.msku || issue.fnsku)}</strong>
                <button class="copy-btn icon-only" type="button" data-copy="${escapeHtml(issue.msku || issue.fnsku)}" title="复制 SKU" aria-label="复制 SKU">${copyIcon()}</button>
              </div>
              <div class="product-sub">${escapeHtml(issueSummary(issue))}</div>
            </div>
            <div class="product-meta">
              <div class="amount-box ${issue.category === "paid" ? "paid" : ""}">
                <span class="meta-label">到账金额</span>
                <strong>${escapeHtml(amountText(issue))}</strong>
              </div>
              <div class="meta-item">
                <span class="meta-label">FNSKU</span>
                <span class="meta-value">${escapeHtml(issue.fnsku)}</span>
              </div>
              <div class="meta-item wide">
                <span class="meta-label">交易编号</span>
                <span class="meta-value with-copy">${escapeHtml(issue.start.transactionId || "无")}
                  <button class="copy-btn icon-only tiny" type="button" data-copy="${escapeHtml(issue.start.transactionId)}" title="复制交易编号" aria-label="复制交易编号">${copyIcon()}</button>
                </span>
              </div>
              <div class="meta-item">
                <span class="meta-label">仓库</span>
                <span class="meta-value">${escapeHtml(issue.center)}</span>
              </div>
              <div class="meta-item">
                <span class="meta-label">起始时间</span>
                <span class="meta-value with-copy ${issue.daysLeft <= 7 ? "date-warn" : ""}">${formatDate(issue.start.date)}
                  <button class="copy-btn icon-only tiny" type="button" data-copy="${formatDate(issue.start.date)}" title="复制起始日期" aria-label="复制起始日期">${copyIcon()}</button>
                </span>
              </div>
            </div>
            <div class="qty-box">
              <span>数量</span>
              <strong>${issue.qty}</strong>
            </div>
          </article>
            `).join("")}
            </div>
          </div>
        `).join("")}
      </div>
    </section>
  `).join("");

  $$(".group-head").forEach((button) => {
    button.addEventListener("click", () => {
      const key = button.dataset.group;
      if (state.expandedGroups.has(key)) state.expandedGroups.delete(key);
      else state.expandedGroups.add(key);
      render();
    });
  });
  $$(".site-head").forEach((button) => {
    button.addEventListener("click", () => {
      const key = button.dataset.site;
      if (state.expandedSites.has(key)) state.expandedSites.delete(key);
      else state.expandedSites.add(key);
      render();
    });
  });
  $$(".product-row").forEach((card) => {
    card.addEventListener("click", () => {
      state.selectedId = card.dataset.id;
      renderDetail();
      $$(".product-row").forEach((row) => row.classList.toggle("active", row === card));
    });
  });
  $$(".copy-btn").forEach((button) => {
    button.addEventListener("click", (event) => {
      event.stopPropagation();
      copyText(button.dataset.copy || "");
    });
  });
}

function copyIcon() {
  return `
    <svg viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <rect x="8" y="8" width="10" height="10" rx="2" />
      <path d="M6 14H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h7a2 2 0 0 1 2 2v1" />
    </svg>
  `;
}

function groupIssuesForView(issues) {
  const groups = groupBy(issues, (issue) => issue.store || "未知店铺");
  return [...groups.entries()].map(([store, items]) => {
    const siteGroups = groupBy(items, (issue) => issue.site || "未识别");
    const sites = [...siteGroups.entries()].map(([site, siteItems]) => ({
      key: `${store}::${site}`,
      site,
      items: siteItems,
      count: siteItems.length,
      qty: siteItems.reduce((sum, issue) => sum + issue.qty, 0),
      paidAmount: siteItems.reduce((sum, issue) => sum + (issue.category === "paid" ? issue.paidAmount : 0), 0),
    })).sort((a, b) => a.site.localeCompare(b.site));
    const paidAmount = items.reduce((sum, issue) => sum + (issue.category === "paid" ? issue.paidAmount : 0), 0);
    return {
      key: store,
      store,
      sites,
      siteCount: sites.length,
      items,
      count: items.length,
      qty: items.reduce((sum, issue) => sum + issue.qty, 0),
      paidAmount,
      amountText: paidAmount > 0 ? `${formatMoney(paidAmount)} AED` : "未到账",
    };
  }).sort((a, b) => a.store.localeCompare(b.store));
}

function filteredIssues(query) {
  let issues = currentIssues().filter((issue) => CATEGORY[issue.category]);
  issues = issues.filter((issue) => state.activeFilter === "all" || issue.category === state.activeFilter);
  if (query) issues = issues.filter((issue) => issue.search.includes(query));
  const sortBy = $("#sortBy").value;
  return [...issues].sort((a, b) => {
    if (sortBy === "dateAsc") return a.start.date - b.start.date;
    if (sortBy === "dateDesc") return b.start.date - a.start.date;
    if (sortBy === "qtyDesc") return b.qty - a.qty;
    return CATEGORY[a.category].rank - CATEGORY[b.category].rank || a.daysLeft - b.daysLeft;
  });
}

function renderDetail() {
  const panel = $("#detailPanel");
  const issue = currentIssues().find((item) => item.id === state.selectedId);
  if (!issue) {
    panel.innerHTML = `
      <div class="empty-detail">
        <h2>案件详情</h2>
        <p>点击左侧明细查看明细流水和判断依据。</p>
      </div>
    `;
    return;
  }

  const timeline = [
    ...issue.related.map((record) => ({ kind: "inventory", date: record.date, record })),
    ...issue.reimbursements.map((record) => ({ kind: "reimb", date: record.date, record })),
  ].sort((a, b) => a.date - b.date);
  const highlights = timeline.filter((item) => isImportantEvent(issue, item));

  panel.innerHTML = `
    <div class="detail-head">
      <span class="tag ${issue.category}">${escapeHtml(CATEGORY[issue.category].label)}</span>
      <h2>${escapeHtml(issue.msku || issue.fnsku)}</h2>
      <div class="meta">
        <span>店铺 ${escapeHtml(issue.store)}</span>
        <span>站点 ${escapeHtml(issue.site)}</span>
        <span>FNSKU ${escapeHtml(issue.fnsku)}</span>
        <span>仓库 ${escapeHtml(issue.center)}</span>
        <span>数量 ${issue.qty}</span>
        <span>金额 ${escapeHtml(amountText(issue))}</span>
      </div>
      <div class="reason-box">${escapeHtml(issue.verdict)}</div>
    </div>
    <section class="simple-detail">
      <div>
        <span class="detail-label">判断依据</span>
        <p>${escapeHtml(issue.basis)}</p>
      </div>
    </section>
    <h2 class="timeline-title">明细流水</h2>
    <div class="timeline compact">
      ${(highlights.length ? highlights : timeline.slice(0, 6)).map((item) => renderEvent(item, issue)).join("")}
    </div>
  `;
}

function isImportantEvent(issue, item) {
  const record = item.record;
  if (item.kind === "reimb") return true;
  if (record === issue.start) return true;
  return isSellableWarehouseDamage(record) ||
    isWarehouseUnsellable(record) ||
    isWarehouseInventoryFound(record) ||
    isWarehouseTransferToHolding(record) ||
    isInventoryMisplaced(record);
}

function renderEvent(item, issue = null) {
  const record = item.record;
  if (item.kind === "reimb") {
    return `
      <div class="event">
        <div class="event-date">${formatDate(record.date)}</div>
        <div class="event-main event-reimb">
          <strong>${escapeHtml(translateReimbursementReason(record.reason))} ${record.totalQty || record.cashQty || 0} 件</strong>
          <span>金额 ${escapeHtml(record.currency)} ${escapeHtml(record.totalAmount)} · 赔偿编号 ${escapeHtml(record.reimbursementId)}</span>
          <span>来源文件：${escapeHtml(record.source)}</span>
        </div>
      </div>
    `;
  }
  const qty = displayEventQty(record, issue);
  return `
    <div class="event">
      <div class="event-date">${formatDate(record.date)}</div>
      <div class="event-main">
        <strong>${qty > 0 ? "+" : ""}${escapeHtml(qty)} 件 · ${escapeHtml(translateReason(record.reason))}</strong>
        <span>${escapeHtml(translateDisposition(record.disposition))} · 仓库 ${escapeHtml(record.center)} · 交易号 ${escapeHtml(record.transactionId)}</span>
        <span>来源文件：${escapeHtml(record.source)}</span>
      </div>
    </div>
  `;
}

function displayEventQty(record, issue) {
  if (isWarehouseTransferToHolding(record) && record.qty === 0 && issue) return -Math.abs(issue.qty);
  if (isInventoryMisplaced(record) && record.qty === 0 && issue) return -Math.abs(issue.qty);
  return record.qty;
}

function exportIssues() {
  if (!window.XLSX) {
    setStatus("XLSX 解析库未加载");
    return;
  }
  const query = $("#searchBox").value.trim().toLowerCase();
  const rows = filteredIssues(query).map((issue) => ({
    店铺: issue.store,
    站点: issue.site,
    SKU: issue.msku || issue.fnsku,
    数量: issue.qty,
    状态: CATEGORY[issue.category].label,
    金额: amountText(issue),
    最早出现时间: formatDate(issue.start.date),
    交易编号: issue.start.transactionId,
  }));
  if (!rows.length) {
    setStatus("没有可导出的明细");
    return;
  }
  const worksheet = XLSX.utils.json_to_sheet(rows);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "索赔明细");
  XLSX.writeFile(workbook, `中东索赔明细-${formatDate(new Date())}.xlsx`);
  setStatus(`已导出 ${rows.length} 条`);
}

function exportHtmlSnapshot() {
  const query = $("#searchBox").value.trim().toLowerCase();
  const issues = filteredIssues(query);
  if (!issues.length) {
    setStatus("没有可导出的 HTML 明细");
    return;
  }
  const title = state.activePage === "lost" ? "中东亚马逊仓库丢失索赔整理" : "中东亚马逊仓库残损索赔整理";
  const html = buildSnapshotHtml(title, issues);
  const blob = new Blob([html], { type: "text/html;charset=utf-8" });
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = `${title}-${formatDate(new Date())}.html`;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(link.href), 1000);
  setStatus(`已导出 HTML ${issues.length} 条`);
}

function buildSnapshotHtml(title, issues) {
  const payload = issues.map((issue) => ({
    id: issue.id,
    store: issue.store,
    site: issue.site,
    sku: issue.msku || issue.fnsku,
    fnsku: issue.fnsku || "",
    center: issue.center || "",
    qty: issue.qty,
    status: CATEGORY[issue.category].label,
    amount: amountText(issue),
    startDate: formatDate(issue.start.date),
    summary: issueSummary(issue),
  }));
  return `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>${escapeHtml(title)}</title>
  <style>
    :root { color-scheme: light; --line:#e5e7eb; --ink:#243042; --muted:#64748b; --blue:#367da9; --soft:#f7fbfe; --paid:#eef8ed; --wait:#fffaf0; }
    * { box-sizing: border-box; }
    body { margin:0; padding:24px; font-family:"Segoe UI", Arial, sans-serif; color:var(--ink); background:#fff; }
    h1 { margin:0 0 6px; font-size:28px; }
    p { margin:0 0 18px; color:var(--muted); }
    .snap-toolbar { display:flex; gap:8px; margin:0 0 18px; flex-wrap:wrap; }
    .snap-tab { height:34px; padding:0 14px; border:1px solid var(--line); border-radius:999px; background:#fff; color:var(--ink); font-weight:700; cursor:pointer; }
    .snap-tab.active { border-color:#b7d9ee; background:var(--soft); color:var(--blue); }
    .snap-root { display:grid; gap:14px; }
    .snap-store, .snap-site, .snap-item { border:1px solid var(--line); border-radius:10px; background:#fff; }
    .snap-store { overflow:hidden; }
    .snap-head, .snap-site-head { display:grid; grid-template-columns:24px minmax(0,1fr) auto; gap:12px; align-items:center; padding:14px 16px; background:var(--soft); }
    .snap-site-head { padding:10px 12px; background:#fbfdff; }
    .snap-check-wrap { display:inline-grid; place-items:center; }
    .snap-store-name, .snap-site-name { font-weight:700; }
    .snap-store-meta, .snap-site-meta { color:var(--muted); font-size:12px; }
    .snap-sites { padding:12px 12px 12px 44px; display:grid; gap:10px; }
    .snap-items { padding:10px 12px 12px 44px; display:grid; gap:8px; }
    .snap-item { display:grid; grid-template-columns:24px minmax(0,1fr); gap:12px; padding:12px; align-items:start; }
    .snap-item-body { display:grid; gap:8px; min-width:0; }
    .snap-item-main { display:flex; justify-content:space-between; gap:12px; align-items:flex-start; }
    .snap-item-main strong { display:block; margin-bottom:4px; }
    .snap-item-main span { color:var(--muted); font-size:12px; display:block; }
    .snap-item-side { color:var(--muted); font-size:12px; text-align:right; white-space:nowrap; }
    .snap-note { width:100%; min-height:64px; border:1px solid var(--line); border-radius:8px; padding:10px; resize:vertical; font:inherit; color:var(--ink); }
    .snap-check { width:16px; height:16px; accent-color:var(--blue); }
    .snap-empty { padding:28px; border:1px dashed var(--line); border-radius:10px; text-align:center; color:var(--muted); }
    @media (max-width: 780px) {
      body { padding:16px; }
      .snap-head, .snap-site-head { grid-template-columns:24px 1fr; }
      .snap-store-meta, .snap-site-meta { grid-column:2; justify-content:flex-start; }
      .snap-sites, .snap-items { padding-left:12px; }
      .snap-item-main { display:grid; }
      .snap-item-side { text-align:left; white-space:normal; }
    }
  </style>
</head>
<body>
  <h1>${escapeHtml(title)}</h1>
  <p>导出时间 ${formatDate(new Date())}，勾选和备注仅保存在这个导出页面内，不影响原页面。</p>
  <div class="snap-toolbar">
    <button class="snap-tab active" type="button" data-view="pending">待处理</button>
    <button class="snap-tab" type="button" data-view="done">已处理</button>
  </div>
  <div id="snapRoot" class="snap-root"></div>
  <script>
    const issues = ${JSON.stringify(payload)};
    const state = { view: 'pending', done: {}, notes: {} };

    document.querySelectorAll('.snap-tab').forEach(function(button) {
      button.addEventListener('click', function() {
        state.view = button.dataset.view;
        document.querySelectorAll('.snap-tab').forEach(function(tab) { tab.classList.toggle('active', tab === button); });
        render();
      });
    });

    function groupIssues(view) {
      const filtered = issues.filter(function(issue) {
        return view === 'done' ? !!state.done[issue.id] : !state.done[issue.id];
      });
      const stores = new Map();
      filtered.forEach(function(issue) {
        if (!stores.has(issue.store)) stores.set(issue.store, new Map());
        const sites = stores.get(issue.store);
        if (!sites.has(issue.site)) sites.set(issue.site, []);
        sites.get(issue.site).push(issue);
      });
      return Array.from(stores.entries()).map(function(entry) {
        const store = entry[0];
        const sites = Array.from(entry[1].entries()).map(function(siteEntry) {
          const site = siteEntry[0];
          const items = siteEntry[1];
          return {
            site: site,
            qty: items.reduce(function(sum, item) { return sum + item.qty; }, 0),
            count: items.length,
            items: items
          };
        });
        const flat = sites.flatMap(function(site) { return site.items; });
        return {
          store: store,
          siteCount: sites.length,
          count: flat.length,
          qty: flat.reduce(function(sum, item) { return sum + item.qty; }, 0),
          sites: sites
        };
      });
    }

    function toggleMany(ids, checked) {
      ids.forEach(function(id) { state.done[id] = checked; });
      render();
    }

    function render() {
      const root = document.getElementById('snapRoot');
      const groups = groupIssues(state.view);
      if (!groups.length) {
        root.innerHTML = '<div class="snap-empty">' + (state.view === 'done' ? '还没有已处理明细。' : '当前没有待处理明细。') + '</div>';
        bind();
        return;
      }
      root.innerHTML = groups.map(function(group) {
        return '<section class="snap-store">' +
          '<div class="snap-head">' +
            '<label class="snap-check-wrap"><input type="checkbox" class="snap-check store-check" data-ids="' + group.sites.flatMap(function(site){ return site.items.map(function(item){ return item.id; }); }).join(',') + '"' + (state.view === 'done' ? ' checked' : '') + '></label>' +
            '<div><div class="snap-store-name">' + escapeHtml(group.store) + '</div><div class="snap-store-meta">' + group.siteCount + ' 个站点 · ' + group.count + ' 个产品 · ' + group.qty + ' 件</div></div>' +
          '</div>' +
          '<div class="snap-sites">' +
            group.sites.map(function(site) {
              return '<section class="snap-site">' +
                '<div class="snap-site-head">' +
                  '<label class="snap-check-wrap"><input type="checkbox" class="snap-check site-check" data-ids="' + site.items.map(function(item){ return item.id; }).join(',') + '"' + (state.view === 'done' ? ' checked' : '') + '></label>' +
                  '<div><div class="snap-site-name">' + escapeHtml(site.site) + '</div><div class="snap-site-meta">' + site.count + ' 个产品 · ' + site.qty + ' 件</div></div>' +
                '</div>' +
                '<div class="snap-items">' +
                  site.items.map(function(issue) {
                    return '<section class="snap-item">' +
                      '<label class="snap-check-wrap"><input type="checkbox" class="snap-check item-check" data-id="' + issue.id + '"' + (state.done[issue.id] ? ' checked' : '') + '></label>' +
                      '<div class="snap-item-body">' +
                        '<div class="snap-item-main">' +
                          '<div><strong>' + escapeHtml(issue.sku) + '</strong><span>' + escapeHtml(issue.summary) + '</span></div>' +
                          '<div class="snap-item-side">' + escapeHtml(issue.amount) + '<br>' + issue.qty + ' 件</div>' +
                        '</div>' +
                        '<div class="snap-item-main">' +
                          '<span>站点 ' + escapeHtml(issue.site) + ' · FNSKU ' + escapeHtml(issue.fnsku || '-') + ' · 仓库 ' + escapeHtml(issue.center || '-') + '</span>' +
                          '<span>' + escapeHtml(issue.status) + ' · 起始 ' + escapeHtml(issue.startDate) + '</span>' +
                        '</div>' +
                        '<textarea class="snap-note" data-note="' + issue.id + '" placeholder="备注">' + escapeHtml(state.notes[issue.id] || '') + '</textarea>' +
                      '</div>' +
                    '</section>';
                  }).join('') +
                '</div>' +
              '</section>';
            }).join('') +
          '</div>' +
        '</section>';
      }).join('');
      bind();
    }

    function bind() {
      document.querySelectorAll('.item-check').forEach(function(box) {
        box.addEventListener('change', function() {
          state.done[box.dataset.id] = box.checked;
          render();
        });
      });
      document.querySelectorAll('.site-check, .store-check').forEach(function(box) {
        box.addEventListener('change', function() {
          toggleMany((box.dataset.ids || '').split(',').filter(Boolean), box.checked);
        });
      });
      document.querySelectorAll('.snap-note').forEach(function(input) {
        input.addEventListener('input', function() {
          state.notes[input.dataset.note] = input.value;
        });
      });
    }

    function escapeHtml(value) {
      return String(value == null ? '' : value).replace(/[&<>"']/g, function(char) {
        return { '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[char];
      });
    }

    render();
  </script>
</body>
</html>`;
}

function issueSummary(issue) {
  if (issue.type === "warehouseUnsellable") {
    return `残损账户增加：${translateReason(issue.start.reason)}，${issue.qty} 件`;
  }
  if (issue.type === "sellableDamageWithoutUnsellable") {
    return `可售库存被仓库残损扣除，未找到对应残损账户入账，${issue.qty} 件`;
  }
  if (issue.type === "inventoryMisplaced") {
    return `库存丢失/错放：${translateDisposition(issue.start.disposition)}，${issue.qty} 件`;
  }
  return issue.verdict;
}

function translateReason(reason) {
  const map = {
    "Unsellable/unfulfillable inventory": "无法销售/无法履约库存",
    "Inventory found": "库存找回",
    "Transfer to holding account": "转入托管账户",
    "Transfer from holding account": "从托管账户转回",
    "Damaged at Amazon fulfillment center": "亚马逊仓库内残损",
    "Inventory misplaced": "库存丢失/错放",
    "Destroyed": "已销毁",
    "Damaged – customer return": "买家退货残损",
    "Damaged - customer return": "买家退货残损",
  };
  return map[reason] || reason;
}

function translateDisposition(disposition) {
  const map = {
    SELLABLE: "可售库存",
    WAREHOUSE_DAMAGED: "仓库残损库存",
    DISTRIBUTOR_DAMAGED: "供应商责任残损",
    CUSTOMER_DAMAGED: "买家责任残损",
    CARRIER_DAMAGED: "承运商责任残损",
    DEFECTIVE: "瑕疵/不可售库存",
  };
  return map[disposition] || disposition;
}

function translateReimbursementReason(reason) {
  const map = {
    Damaged_Warehouse: "仓库残损赔偿",
    Lost_Warehouse: "仓库丢失赔偿",
    Lost_Inbound: "入仓丢失赔偿",
    Payment_Retraction: "赔偿扣回",
    CustomerReturn: "买家退货赔偿",
    CustomerServiceIssue: "客服问题赔偿",
  };
  return map[reason] || reason;
}

function countBy(items, getter) {
  return items.reduce((acc, item) => {
    const key = getter(item);
    acc[key] = (acc[key] || 0) + 1;
    return acc;
  }, {});
}

function setStatus(text) {
  $("#runStatus").textContent = text;
}

function updateFileCount(inputId, labelId) {
  const count = $(`#${inputId}`).files.length;
  $(`#${labelId}`).textContent = count ? `${count} 个文件` : "未选择文件";
}

async function copyText(text) {
  if (!text) return;
  try {
    await navigator.clipboard.writeText(text);
    setStatus("已复制");
  } catch {
    const textarea = document.createElement("textarea");
    textarea.value = text;
    document.body.appendChild(textarea);
    textarea.select();
    document.execCommand("copy");
    textarea.remove();
    setStatus("已复制");
  }
}

function formatDate(date) {
  return date ? date.toISOString().slice(0, 10) : "";
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, (char) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    "\"": "&quot;",
    "'": "&#39;",
  }[char]));
}

if (!restoreCache()) setStatus("等待上传");
render();
