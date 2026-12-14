/* ============================================================
   Scale Science — Meta Ads Report Engine
   ============================================================ */

/* ── Constants ─────────────────────────────────────────────── */
const PURCHASE_ACTION  = "offsite_conversion.fb_pixel_purchase";
const CART_ACTION      = "offsite_conversion.fb_pixel_add_to_cart";
const CHECKOUT_ACTION  = "offsite_conversion.fb_pixel_initiate_checkout";
const OUTBOUND_CLICK   = "link_click";

/* ── State ─────────────────────────────────────────────────── */
let currentClient   = null;
let currentRange    = "last_7d";
let currentDates    = null;
let currentCompare  = null;
let sortState       = {};

/* ── Date Helpers ──────────────────────────────────────────── */
function formatDate(d) {
  return d.toISOString().split("T")[0];
}

function parseDateStr(s) {
  const [y, m, d] = s.split("-").map(Number);
  return new Date(y, m - 1, d);
}

function displayDate(s) {
  const d = parseDateStr(s);
  return d.toLocaleDateString("en-CA", { month: "short", day: "numeric", year: "numeric" });
}

function getRangeDates(rangeKey, customStart, customEnd) {
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const yesterday = new Date(today); yesterday.setDate(today.getDate() - 1);

  let since, until, compSince, compUntil;

  const daysAgo = (n) => { const d = new Date(today); d.setDate(today.getDate() - n); return d; };

  switch (rangeKey) {
    case "last_7d":
      since = daysAgo(7); until = yesterday;
      compSince = daysAgo(14); compUntil = daysAgo(8);
      break;
    case "last_14d":
      since = daysAgo(14); until = yesterday;
      compSince = daysAgo(28); compUntil = daysAgo(15);
      break;
    case "last_30d":
      since = daysAgo(30); until = yesterday;
      compSince = daysAgo(60); compUntil = daysAgo(31);
      break;
    case "last_90d":
      since = daysAgo(90); until = yesterday;
      compSince = daysAgo(180); compUntil = daysAgo(91);
      break;
    case "this_month": {
      since = new Date(today.getFullYear(), today.getMonth(), 1);
      until = yesterday;
      const prevEnd = new Date(since); prevEnd.setDate(prevEnd.getDate() - 1);
      const prevStart = new Date(prevEnd.getFullYear(), prevEnd.getMonth(), 1);
      compSince = prevStart; compUntil = prevEnd;
      break;
    }
    case "custom":
      since = parseDateStr(customStart); until = parseDateStr(customEnd);
      const days = Math.round((until - since) / 86400000) + 1;
      compUntil = new Date(since); compUntil.setDate(compUntil.getDate() - 1);
      compSince = new Date(compUntil); compSince.setDate(compUntil.getDate() - days + 1);
      break;
    default:
      since = daysAgo(7); until = yesterday;
      compSince = daysAgo(14); compUntil = daysAgo(8);
  }

  return {
    since:     formatDate(since),
    until:     formatDate(until),
    compSince: formatDate(compSince),
    compUntil: formatDate(compUntil)
  };
}

/* ── Currency Formatter ────────────────────────────────────── */
function formatCurrency(val, currency = "CAD") {
  if (val == null || isNaN(val)) return "—";
  return new Intl.NumberFormat("en-CA", {
    style: "currency",
    currency,
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  }).format(val);
}

function formatNum(val, decimals = 2) {
  if (val == null || isNaN(val)) return "—";
  return Number(val).toLocaleString("en-CA", { minimumFractionDigits: decimals, maximumFractionDigits: decimals });
}

function formatPct(val) {
  if (val == null || isNaN(val)) return "—";
  return (Number(val) * 1).toFixed(2) + "%";
}

function formatRoas(val) {
  if (val == null || isNaN(val)) return "—";
  return Number(val).toFixed(2) + "x";
}

/* ── Private client links ──────────────────────────────────── */
// A client's link ends in "#k=<key>". The client-report function looks the key up
// and only ever queries that client's ad account, with a Meta token that stays on
// the server. In this "share mode" the page holds no token and is read-only.
const SHARE_KEY = (() => {
  const m = location.hash.match(/[#&]k=([A-Za-z0-9_-]{20,64})/);
  return m ? m[1] : null;
})();

async function clientReportCall(body) {
  const res  = await fetch(CLIENT_REPORT_URL, {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify(body)
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok || data.error) throw new Error(data.error || `HTTP ${res.status}`);
  return data;
}

/* ── API Helpers ───────────────────────────────────────────── */
function getToken() {
  return localStorage.getItem(TOKEN_KEY) || "";
}

async function apiGet(path, params = {}) {
  if (SHARE_KEY) {
    const p = {};
    for (const [k, v] of Object.entries(params)) p[k] = typeof v === "object" ? JSON.stringify(v) : v;
    return clientReportCall({ action: "meta", key: SHARE_KEY, path, params: p });
  }
  const token = getToken();
  const url   = new URL(`${META_API_BASE}/${path}`);
  url.searchParams.set("access_token", token);
  for (const [k, v] of Object.entries(params)) {
    url.searchParams.set(k, typeof v === "object" ? JSON.stringify(v) : v);
  }

  const res = await fetch(url.toString());
  const data = await res.json();

  if (data.error) {
    throw new Error(data.error.message || "Meta API error");
  }
  return data;
}

// The page after `prev` of a Meta list, or null. With a token we follow Meta's
// `next` link; on a client link we ask the proxy again with the cursor, because
// the proxy never hands out Meta's links (they carry its token).
async function apiNextPage(prev, path, params) {
  if (!prev?.paging?.next) return null;
  if (SHARE_KEY) {
    const after = prev.paging.cursors?.after;
    return after ? apiGet(path, { ...params, after }) : null;
  }
  const res  = await fetch(prev.paging.next);
  const data = await res.json();
  if (data.error) throw new Error(data.error.message);
  return data;
}

async function fetchInsights(adAccountId, level, timeRange, extraFields = []) {
  const baseFields = [
    "spend", "impressions", "cpm", "frequency",
    "outbound_clicks", "outbound_clicks_ctr",
    "action_values", "actions", "cost_per_action_type",
    "purchase_roas"
  ];
  const fields = [...new Set([...baseFields, ...extraFields])].join(",");

  let all = [];

  const path   = `${adAccountId}/insights`;
  const params = {
    fields,
    time_range: JSON.stringify({ since: timeRange.since, until: timeRange.until }),
    level,
    limit: 100
  };

  let data = await apiGet(path, params);
  while (data) {
    if (data.data) all = all.concat(data.data);
    data = await apiNextPage(data, path, params);
  }

  return all;
}

/* ── Metric Extractors ─────────────────────────────────────── */
function getAction(row, actionType) {
  const actions = row.actions || [];
  const found = actions.find(a => a.action_type === actionType);
  return found ? parseFloat(found.value) : 0;
}

function getActionValue(row, actionType) {
  const vals = row.action_values || [];
  const found = vals.find(a => a.action_type === actionType);
  return found ? parseFloat(found.value) : 0;
}

function getCostPerAction(row, actionType) {
  const cpas = row.cost_per_action_type || [];
  const found = cpas.find(a => a.action_type === actionType);
  return found ? parseFloat(found.value) : null;
}

function getOutboundClicks(row) {
  // Try outbound_clicks array — Meta returns {action_type, value} pairs
  const oc = row.outbound_clicks;
  if (Array.isArray(oc) && oc.length > 0) {
    const found = oc.find(a =>
      a.action_type === "link_click" || a.action_type === "outbound_click"
    );
    if (found) return parseFloat(found.value) || 0;
    // Only one entry with a different action_type — use it anyway
    if (oc.length === 1) return parseFloat(oc[0].value) || 0;
  }
  // Flat number fallback (some API versions / breakdowns return a scalar)
  if (oc != null && !Array.isArray(oc) && !isNaN(parseFloat(oc))) {
    return parseFloat(oc);
  }
  // Last resort: pull link_click from the generic actions array
  const actions = row.actions || [];
  const lc = actions.find(a => a.action_type === "link_click");
  if (lc) return parseFloat(lc.value) || 0;
  return 0;
}

function getOutboundCtr(row) {
  // Try the dedicated outbound_clicks_ctr field first
  const ctrField = row.outbound_clicks_ctr;
  if (Array.isArray(ctrField) && ctrField.length > 0) {
    const found = ctrField.find(a =>
      a.action_type === "link_click" || a.action_type === "outbound_click"
    );
    if (found) return parseFloat(found.value) || 0;
    if (ctrField.length === 1) return parseFloat(ctrField[0].value) || 0;
  }
  if (ctrField != null && !Array.isArray(ctrField) && !isNaN(parseFloat(ctrField))) {
    return parseFloat(ctrField);
  }
  // Calculate manually: outbound_clicks / impressions * 100
  const clicks = getOutboundClicks(row);
  const impressions = parseFloat(row.impressions || 0);
  return impressions > 0 ? (clicks / impressions) * 100 : 0;
}

function parseRoas(row) {
  if (!row.purchase_roas || !row.purchase_roas.length) return 0;
  return parseFloat(row.purchase_roas[0].value) || 0;
}

function buildAccountMetrics(rows, currency) {
  if (!rows || rows.length === 0) return null;

  // Sum over all rows (usually one at account level)
  let spend = 0, impressions = 0, purchases = 0, revenue = 0, outboundClicks = 0, freq = 0, cpmSum = 0, rows_count = 0;

  for (const r of rows) {
    spend         += parseFloat(r.spend || 0);
    impressions   += parseFloat(r.impressions || 0);
    purchases     += getAction(r, PURCHASE_ACTION);
    revenue       += getActionValue(r, PURCHASE_ACTION);
    outboundClicks += getOutboundClicks(r);
    cpmSum        += parseFloat(r.cpm || 0) * parseFloat(r.impressions || 0);
    freq          += parseFloat(r.frequency || 0) * parseFloat(r.impressions || 0);
    rows_count    += 1;
  }

  const roas       = spend > 0 ? revenue / spend : 0;
  const cpa        = purchases > 0 ? spend / purchases : null;
  const aov        = purchases > 0 ? revenue / purchases : null;
  const cpm        = impressions > 0 ? cpmSum / impressions : 0;
  const frequency  = impressions > 0 ? freq / impressions : 0;
  const ctr        = outboundClicks > 0 && impressions > 0 ? (outboundClicks / impressions) * 100 : 0;
  const convRate   = outboundClicks > 0 ? (purchases / outboundClicks) * 100 : 0;

  return { spend, impressions, purchases, revenue, outboundClicks, roas, cpa, aov, cpm, frequency, ctr, convRate };
}

/* ── % Change Badge ────────────────────────────────────────── */
function pctChange(current, previous) {
  if (!previous || previous === 0) return null;
  return ((current - previous) / Math.abs(previous)) * 100;
}

function changeBadge(current, previous, lowerIsBetter = false) {
  const pct = pctChange(current, previous);
  if (pct === null) return `<span class="kpi-badge neutral">—</span>`;

  const isPositive = lowerIsBetter ? pct < 0 : pct > 0;
  const cls        = isPositive ? "positive" : "negative";
  const arrow      = pct > 0 ? "↑" : "↓";
  const label      = `${arrow} ${Math.abs(pct).toFixed(1)}%`;

  return `<span class="kpi-badge ${cls}">${label}</span>`;
}

/* ── Render KPI Cards ──────────────────────────────────────── */
function renderKPIs(metrics, prevMetrics, currency) {
  const curr = metrics;
  const prev = prevMetrics;
  const c = currency || "CAD";

  const cards = [
    {
      label: "Amount Spent",
      value: formatCurrency(curr.spend, c),
      badge: changeBadge(curr.spend, prev?.spend, true),
      compare: prev ? `vs ${formatCurrency(prev.spend, c)}` : ""
    },
    {
      label: "Revenue",
      value: formatCurrency(curr.revenue, c),
      badge: changeBadge(curr.revenue, prev?.revenue, false),
      compare: prev ? `vs ${formatCurrency(prev.revenue, c)}` : ""
    },
    {
      label: "Purchase ROAS",
      value: formatRoas(curr.roas),
      badge: changeBadge(curr.roas, prev?.roas, false),
      compare: prev ? `vs ${formatRoas(prev.roas)}` : ""
    },
    {
      label: "Cost per Purchase",
      value: curr.cpa != null ? formatCurrency(curr.cpa, c) : "—",
      badge: prev?.cpa != null ? changeBadge(curr.cpa, prev?.cpa, true) : `<span class="kpi-badge neutral">—</span>`,
      compare: prev?.cpa != null ? `vs ${formatCurrency(prev.cpa, c)}` : ""
    },
    {
      label: "Avg. Order Value",
      value: curr.aov != null ? formatCurrency(curr.aov, c) : "—",
      badge: prev?.aov != null ? changeBadge(curr.aov, prev?.aov, false) : `<span class="kpi-badge neutral">—</span>`,
      compare: prev?.aov != null ? `vs ${formatCurrency(prev.aov, c)}` : ""
    },
    {
      label: "CTR (Outbound)",
      value: formatPct(curr.ctr),
      badge: changeBadge(curr.ctr, prev?.ctr, false),
      compare: prev ? `vs ${formatPct(prev.ctr)}` : ""
    },
    {
      label: "CPM",
      value: formatCurrency(curr.cpm, c),
      badge: changeBadge(curr.cpm, prev?.cpm, true),
      compare: prev ? `vs ${formatCurrency(prev.cpm, c)}` : ""
    },
    {
      label: "Frequency",
      value: formatNum(curr.frequency, 2),
      badge: changeBadge(curr.frequency, prev?.frequency, true),
      compare: prev ? `vs ${formatNum(prev.frequency, 2)}` : ""
    },
    {
      label: "Conversion Rate",
      value: formatPct(curr.convRate),
      badge: changeBadge(curr.convRate, prev?.convRate, false),
      compare: prev ? `vs ${formatPct(prev.convRate)}` : ""
    }
  ];

  return cards.map(card => `
    <div class="kpi-card">
      <div class="kpi-label">${card.label}</div>
      <div class="kpi-value">${card.value}</div>
      <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
        ${card.badge}
        <span class="kpi-compare">${card.compare}</span>
      </div>
    </div>
  `).join("");
}

/* ── Shopify KPIs (clients with `shopify: true` in config.js) ── */
// Data comes from the shopify-metrics Supabase function, which checks the Meta token
// can see this client's ad account, then runs ShopifyQL for the same two periods.
let _shopifyReq = 0;

function ensureShopifySection() {
  let wrap = document.getElementById("shopify-kpis");
  if (wrap) return wrap;
  const kpiGrid = document.getElementById("kpi-grid");
  if (!kpiGrid) return null;
  wrap = document.createElement("div");
  wrap.id = "shopify-kpis";
  wrap.className = "shopify-kpis";
  wrap.innerHTML = `
    <div class="shopify-kpis-header">
      <span class="shopify-kpis-title">Shopify</span>
      <span class="shopify-kpis-note">Store-wide, all sales channels, not only ad-driven orders</span>
    </div>
    <div class="kpi-grid" id="shopify-kpi-grid"></div>`;
  kpiGrid.after(wrap);
  return wrap;
}

async function loadShopify() {
  if (!currentClient?.shopify || typeof SHOPIFY_METRICS_URL === "undefined") return;
  const wrap = ensureShopifySection();
  if (!wrap) return;
  const grid = wrap.querySelector("#shopify-kpi-grid");
  const req  = ++_shopifyReq;
  const d    = currentDates;
  grid.innerHTML = `<div class="skeleton skeleton-kpi"></div>`.repeat(5);
  try {
    const res = await fetch(SHOPIFY_METRICS_URL, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({
        client: currentClient.key,
        ...(SHARE_KEY ? { shareKey: SHARE_KEY } : { metaToken: getToken() }),
        since: d.since, until: d.until, compSince: d.compSince, compUntil: d.compUntil
      })
    });
    const data = await res.json().catch(() => ({}));
    if (req !== _shopifyReq) return; // a newer date range is loading
    if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
    grid.innerHTML = renderShopifyKPIs(data.current, data.previous, data.currency);
  } catch (err) {
    if (req !== _shopifyReq) return;
    console.error("Shopify KPIs failed:", err);
    grid.innerHTML = `<div class="shopify-kpis-error">Couldn't load Shopify data: ${escapeHtml(err.message)}</div>`;
  }
}

function renderShopifyKPIs(curr, prev, currency) {
  const c = currency || currentClient.currency || "USD";
  const typed = m => (m.subscriptionOrders || 0) + (m.oneTimeOrders || 0);
  const shareOf = (n, m) => typed(m) ? formatPct(n / typed(m) * 100) : "—";
  const count = v => formatNum(v, 0);
  const pct = v => v == null ? "—" : formatPct(v * 100);
  const newOrders = m => (m.subscriptionOrdersNew || 0) + (m.oneTimeOrdersNew || 0);

  const cards = [
    {
      label: "Subscription Orders",
      value: count(curr.subscriptionOrders),
      badge: changeBadge(curr.subscriptionOrders, prev?.subscriptionOrders),
      compare: prev ? `vs ${count(prev.subscriptionOrders)}` : "",
      sub: `${shareOf(curr.subscriptionOrders, curr)} of orders · ${formatCurrency(curr.subscriptionSales, c)}`
    },
    {
      label: "One-time Orders",
      value: count(curr.oneTimeOrders),
      badge: changeBadge(curr.oneTimeOrders, prev?.oneTimeOrders),
      compare: prev ? `vs ${count(prev.oneTimeOrders)}` : "",
      sub: `${shareOf(curr.oneTimeOrders, curr)} of orders · ${formatCurrency(curr.oneTimeSales, c)}`
    },
    {
      label: "New-Customer Subscriptions",
      value: count(curr.subscriptionOrdersNew),
      badge: changeBadge(curr.subscriptionOrdersNew, prev?.subscriptionOrdersNew),
      compare: prev ? `vs ${count(prev.subscriptionOrdersNew)}` : "",
      sub: `${count(curr.subscriptionOrdersReturning)} subscription orders from returning customers`
    },
    {
      // New customers' orders that chose subscription: subscription ÷ (subscription + one-time)
      label: "Subscription Take Rate",
      value: pct(curr.subscriptionTakeRate),
      badge: curr.subscriptionTakeRate != null && prev?.subscriptionTakeRate != null
        ? changeBadge(curr.subscriptionTakeRate, prev.subscriptionTakeRate)
        : `<span class="kpi-badge neutral">—</span>`,
      compare: prev?.subscriptionTakeRate != null ? `vs ${pct(prev.subscriptionTakeRate)}` : "",
      sub: curr.subscriptionTakeRate == null
        ? "No new-customer orders in this period"
        : `${count(curr.subscriptionOrdersNew)} of ${count(newOrders(curr))} new-customer orders chose subscription`
    },
    {
      label: "Repeat Customer %",
      value: pct(curr.returningCustomerRate),
      badge: curr.returningCustomerRate != null && prev?.returningCustomerRate != null
        ? changeBadge(curr.returningCustomerRate, prev.returningCustomerRate)
        : `<span class="kpi-badge neutral">—</span>`,
      compare: prev?.returningCustomerRate != null ? `vs ${pct(prev.returningCustomerRate)}` : "",
      sub: `${count(curr.returningCustomers)} of ${count(curr.customers)} customers had ordered before`
    }
  ];

  return cards.map(card => `
    <div class="kpi-card">
      <div class="kpi-label">${card.label}</div>
      <div class="kpi-value">${card.value}</div>
      <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
        ${card.badge}
        <span class="kpi-compare">${card.compare}</span>
      </div>
      <div class="kpi-sub">${card.sub}</div>
    </div>
  `).join("");
}

/* ── Render Campaign Table ─────────────────────────────────── */
function buildCampaignRows(rows, currency) {
  return rows.map(r => {
    const spend     = parseFloat(r.spend || 0);
    const roas      = parseRoas(r);
    const outClicks = getOutboundClicks(r);
    const ctr       = getOutboundCtr(r);        // uses full fallback chain
    const cpm       = parseFloat(r.cpm || 0);
    const frequency = parseFloat(r.frequency || 0);
    const purchases = getAction(r, PURCHASE_ACTION);
    const convRate  = outClicks > 0 ? (purchases / outClicks) * 100 : 0;
    return { name: r.campaign_name || "—", spend, roas, ctr, cpm, frequency, convRate };
  });
}

function renderCampaignTable(rows, currency) {
  const c = currency || "CAD";
  const tableId = "tbl-campaign";
  const cols = [
    { key: "name",     label: "Campaign",        numeric: false },
    { key: "spend",    label: "Amount Spent",     numeric: true,  fmt: v => formatCurrency(v, c), lowerBetter: true },
    { key: "roas",     label: "Purchase ROAS",    numeric: true,  fmt: formatRoas },
    { key: "ctr",      label: "CTR",              numeric: true,  fmt: formatPct },
    { key: "cpm",      label: "CPM",              numeric: true,  fmt: v => formatCurrency(v, c), lowerBetter: true },
    { key: "frequency",label: "Frequency",        numeric: true,  fmt: v => formatNum(v, 2) },
    { key: "convRate", label: "Conv. Rate",       numeric: true,  fmt: formatPct }
  ];

  if (!rows.length) return `<div class="table-empty">No campaign data for this period.</div>`;

  // Totals
  const totals = {
    spend: rows.reduce((s, r) => s + r.spend, 0),
    roas:  rows.reduce((s, r) => s + r.roas * r.spend, 0) / (rows.reduce((s, r) => s + r.spend, 0) || 1),
    ctr:   rows.reduce((s, r) => s + r.ctr, 0) / (rows.length || 1),
    cpm:   rows.reduce((s, r) => s + r.cpm, 0) / (rows.length || 1),
    frequency: rows.reduce((s, r) => s + r.frequency, 0) / (rows.length || 1),
    convRate: rows.reduce((s, r) => s + r.convRate, 0) / (rows.length || 1)
  };

  return renderSortableTable(tableId, cols, rows, totals, c);
}

/* ── Render Ad Set Table ───────────────────────────────────── */
function buildAdSetRows(rows, currency) {
  return rows.map(r => {
    const spend     = parseFloat(r.spend || 0);
    const revenue   = getActionValue(r, PURCHASE_ACTION);
    const roas      = parseRoas(r);
    const ctr       = getOutboundCtr(r);        // uses full fallback chain
    const cpm       = parseFloat(r.cpm || 0);
    const frequency = parseFloat(r.frequency || 0);
    return { name: r.adset_name || "—", spend, revenue, roas, ctr, cpm, frequency };
  });
}

function renderAdSetTable(rows, currency) {
  const c = currency || "CAD";
  const tableId = "tbl-adset";
  const cols = [
    { key: "name",     label: "Ad Set",           numeric: false },
    { key: "spend",    label: "Amount Spent",     numeric: true, fmt: v => formatCurrency(v, c) },
    { key: "revenue",  label: "Revenue",          numeric: true, fmt: v => formatCurrency(v, c) },
    { key: "roas",     label: "Purchase ROAS",    numeric: true, fmt: formatRoas },
    { key: "ctr",      label: "Outbound CTR",     numeric: true, fmt: formatPct },
    { key: "cpm",      label: "CPM",              numeric: true, fmt: v => formatCurrency(v, c), lowerBetter: true },
    { key: "frequency",label: "Frequency",        numeric: true, fmt: v => formatNum(v, 2) }
  ];

  if (!rows.length) return `<div class="table-empty">No ad set data for this period.</div>`;

  const totals = {
    spend:   rows.reduce((s, r) => s + r.spend, 0),
    revenue: rows.reduce((s, r) => s + r.revenue, 0),
    roas:    rows.reduce((s, r) => s + r.spend, 0) > 0
               ? rows.reduce((s, r) => s + r.revenue, 0) / rows.reduce((s, r) => s + r.spend, 0)
               : 0,
    ctr:      rows.reduce((s, r) => s + r.ctr, 0) / (rows.length || 1),
    cpm:      rows.reduce((s, r) => s + r.cpm, 0) / (rows.length || 1),
    frequency: rows.reduce((s, r) => s + r.frequency, 0) / (rows.length || 1)
  };

  return renderSortableTable(tableId, cols, rows, totals, c);
}

/* ── Render Ad Table ───────────────────────────────────────── */
function buildAdRows(rows, currency) {
  return rows.map(r => {
    const spend       = parseFloat(r.spend || 0);
    const purchases   = getAction(r, PURCHASE_ACTION);
    const checkouts   = getAction(r, CHECKOUT_ACTION);
    const cartAdds    = getAction(r, CART_ACTION);
    const outClicks   = getOutboundClicks(r);
    const roas        = parseRoas(r);
    const revenue     = getActionValue(r, PURCHASE_ACTION);
    const ctr         = getOutboundCtr(r);      // uses full fallback chain

    // Use API cost_per_action_type first; fall back to manual spend / conversions
    const cpPurchase  = getCostPerAction(r, PURCHASE_ACTION)
                        ?? (purchases > 0 ? spend / purchases : null);
    const cpCheckout  = getCostPerAction(r, CHECKOUT_ACTION)
                        ?? (checkouts > 0 ? spend / checkouts : null);
    const cpCart      = getCostPerAction(r, CART_ACTION)
                        ?? (cartAdds > 0 ? spend / cartAdds : null);
    const cpClick     = getCostPerAction(r, "link_click")
                        ?? (outClicks > 0 ? spend / outClicks : null);

    const cpm         = parseFloat(r.cpm || 0);
    const frequency   = parseFloat(r.frequency || 0);

    return {
      adId:      r.ad_id || null,
      name:      r.ad_name || "—",
      spend, purchases, roas, revenue, ctr,
      cpPurchase, cpCheckout, cpCart, cpClick,
      cpm, frequency
    };
  });
}

// Ad Preview Performance shows only the top N ads by spend.
const AD_TABLE_LIMIT = 15;

// Ad names come straight from Meta and can contain <, > or &. Interpolating
// them raw lets a stray angle bracket swallow the rest of the row's markup,
// which renders as an empty cell, so always escape before injecting.
function escapeHtml(v) {
  return String(v ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function renderAdTable(rows, currency) {
  const c = currency || "CAD";
  const tableId = "tbl-ad";

  if (!rows.length) return `<div class="table-empty">No ad data for this period.</div>`;

  // Default view: the top 15 highest-spending ads. Column sorting re-orders
  // these 15 rather than pulling in ads from outside the top spenders.
  const topRows = [...rows]
    .sort((a, b) => b.spend - a.spend)
    .slice(0, AD_TABLE_LIMIT);

  const cols = [
    {
      key: "name",
      label: "Ad Name",
      numeric: false,
      render(val, row) {
        // Never leave the cell empty: fall back to the ad id, then a dash.
        const text = (val && String(val).trim()) || (row.adId ? `Ad ${row.adId}` : "—");
        const safe = escapeHtml(text);
        if (!row.adId) return `<span class="creative-name" title="${safe}">${safe}</span>`;
        return `<span class="creative-name creative-preview-trigger" title="${safe}"
                      data-ad-id="${escapeHtml(row.adId)}" data-ad-name="${safe}"
                      style="cursor:pointer">${safe}</span>`;
      }
    },
    { key: "spend",     label: "Amount Spent",  numeric: true, fmt: v => formatCurrency(v, c) },
    { key: "revenue",   label: "Revenue",       numeric: true, fmt: v => formatCurrency(v, c) },
    { key: "roas",      label: "Purchase ROAS", numeric: true, fmt: formatRoas },
    { key: "ctr",       label: "Outbound CTR",  numeric: true, fmt: formatPct },
    { key: "cpm",       label: "CPM",           numeric: true, fmt: v => formatCurrency(v, c), lowerBetter: true },
    { key: "frequency", label: "Frequency",     numeric: true, fmt: v => formatNum(v, 2) }
  ];

  // Totals describe the rows actually on screen, not the full ad set.
  const totalSpend   = topRows.reduce((s, r) => s + r.spend, 0);
  const totalRevenue = topRows.reduce((s, r) => s + r.revenue, 0);
  const totals = {
    spend:     totalSpend,
    revenue:   totalRevenue,
    roas:      totalSpend > 0 ? totalRevenue / totalSpend : 0,
    ctr:       topRows.reduce((s, r) => s + r.ctr, 0) / (topRows.length || 1),
    cpm:       topRows.reduce((s, r) => s + r.cpm, 0) / (topRows.length || 1),
    frequency: topRows.reduce((s, r) => s + r.frequency, 0) / (topRows.length || 1)
  };

  const note = rows.length > topRows.length
    ? `<div class="table-note">Showing the top ${topRows.length} ads by spend of ${rows.length} total.</div>`
    : "";

  return renderSortableTable(tableId, cols, topRows, totals, c) + note;
}

/* ── Generic Sortable Table ────────────────────────────────── */
function renderSortableTable(tableId, cols, rows, totals, currency) {
  const state = sortState[tableId] || { col: null, dir: 1 };

  let sorted = [...rows];
  if (state.col) {
    sorted.sort((a, b) => {
      const av = a[state.col] ?? -Infinity;
      const bv = b[state.col] ?? -Infinity;
      if (typeof av === "string") return av.localeCompare(bv) * state.dir;
      return (av - bv) * state.dir;
    });
  }

  const headers = cols.map(col => {
    if (col.sortable === false) {
      return `<th class="${col.numeric ? "th-num" : ""}">${col.label}</th>`;
    }
    const isSorted = state.col === col.key;
    const icon = isSorted ? (state.dir === 1 ? "↑" : "↓") : "↕";
    const cls = `${col.numeric ? "th-num" : ""} ${isSorted ? "sorted" : ""}`;
    return `<th class="${cls}" data-table="${tableId}" data-col="${col.key}" style="cursor:pointer;">
      ${col.label}<i class="sort-icon">${icon}</i>
    </th>`;
  }).join("");

  const bodyRows = sorted.map(row => {
    const cells = cols.map(col => {
      const val  = row[col.key];
      const cell = col.render
        ? col.render(val, row)
        : (col.fmt || (v => v))(val);
      const cls  = col.numeric ? "td-num" : "td-name";
      return `<td class="${cls}">${cell}</td>`;
    }).join("");
    return `<tr>${cells}</tr>`;
  }).join("");

  const footCells = cols.map(col => {
    const val = totals?.[col.key];
    const fmt = col.fmt || (v => v);
    const cls = col.numeric ? "td-num" : "td-name";
    if (col.key === "name") return `<td class="${cls}">Totals</td>`;
    if (col.noTotal) return `<td class="${cls}"></td>`;
    if (val == null) return `<td class="${cls} td-num">—</td>`;
    return `<td class="${cls}">${fmt(val)}</td>`;
  }).join("");

  return `
    <div class="table-scroll">
      <table class="data-table" id="${tableId}">
        <thead><tr>${headers}</tr></thead>
        <tbody>${bodyRows}</tbody>
        <tfoot><tr>${footCells}</tr></tfoot>
      </table>
    </div>`;
}

/* ── Attach sort listeners ─────────────────────────────────── */
function attachSortListeners() {
  document.querySelectorAll("[data-table][data-col]").forEach(th => {
    th.addEventListener("click", () => {
      const tableId = th.dataset.table;
      const col     = th.dataset.col;
      const state   = sortState[tableId] || { col: null, dir: 1 };

      if (state.col === col) {
        sortState[tableId] = { col, dir: state.dir * -1 };
      } else {
        sortState[tableId] = { col, dir: -1 }; // desc by default on first click
      }

      refreshTables();
    });
  });
}

/* ── Notes: Summary + Next Steps blocks ──────────────────────── */
// Saved in this browser (as before) and, for the agency, in Supabase through the
// client-report function, so a client opening their private link sees them.
// The function only accepts writes from a Meta token that can see every client.
let _notes          = {};    // note_key -> content, from client-report
let _notesSynced    = false; // true once notes loaded from the server
let _notesPromise   = null;  // the latest loadNotes() call, for code that needs notes first
const _noteTimers   = {};

function rangeKey() {
  return currentRange === "custom"
    ? `${currentDates?.since}_${currentDates?.until}`
    : currentRange;
}

function editableKey(type) {
  const clientKey = currentClient?.key || "unknown";
  return `editorial_${clientKey}_${rangeKey()}_${type}`;
}

function editorialNoteKey(range, type) {
  return `editorial.${range}.${type}`.toLowerCase();
}

function loadNotes() {
  return (_notesPromise = fetchNotes());
}

async function fetchNotes() {
  let body;
  if (SHARE_KEY)       body = { action: "notes", key: SHARE_KEY };
  else if (getToken()) body = { action: "notes", client: currentClient.key, metaToken: getToken() };
  else return;
  try {
    _notes = (await clientReportCall(body)).notes || {};
    _notesSynced = true;
    if (!SHARE_KEY) uploadLocalNotes();
  } catch (err) {
    console.warn("Notes not synced:", err.message);
  }
}

function saveNoteRemote(noteKey, content) {
  if (SHARE_KEY || !_notesSynced) return;
  _notes[noteKey] = content;
  clearTimeout(_noteTimers[noteKey]);
  _noteTimers[noteKey] = setTimeout(() => {
    clientReportCall({
      action: "save_note", client: currentClient.key, metaToken: getToken(),
      note_key: noteKey, content
    }).catch(err => console.warn(`Couldn't save "${noteKey}":`, err.message));
  }, 800);
}

// One-time carry-over: notes written before server sync lived only in this browser.
function uploadLocalNotes() {
  const prefix = `editorial_${currentClient.key}_`;
  for (let i = 0; i < localStorage.length; i++) {
    const k = localStorage.key(i);
    if (!k?.startsWith(prefix)) continue;
    const m = k.slice(prefix.length).match(/^(.+)_(summary|nextsteps)$/);
    const noteKey = m && editorialNoteKey(m[1], m[2]);
    const local   = localStorage.getItem(k);
    if (noteKey && local && !(noteKey in _notes)) saveNoteRemote(noteKey, local);
  }
}

function saveEditorial(type, html) {
  localStorage.setItem(editableKey(type), html);
  saveNoteRemote(editorialNoteKey(rangeKey(), type), html);
}

function loadEditorial(type) {
  const remote = _notes[editorialNoteKey(rangeKey(), type)];
  if (remote != null) return remote;
  return SHARE_KEY ? "" : (localStorage.getItem(editableKey(type)) || "");
}

// Fill the editable blocks, unless the user has already started typing in one.
// On a client link the blocks follow the selected date range (blank if none).
function applyEditorial() {
  ["summary", "nextsteps"].forEach(type => {
    const el = document.getElementById(`editorial-${type}`);
    if (!el || el.dataset.edited) return;
    const saved = loadEditorial(type);
    if (saved || SHARE_KEY) el.innerHTML = saved;
  });
}

function initEditorialBlocks() {
  ["summary", "nextsteps"].forEach(type => {
    const el = document.getElementById(`editorial-${type}`);
    if (!el) return;

    if (SHARE_KEY) {
      el.setAttribute("contenteditable", "false");
      return;
    }

    const saved = loadEditorial(type);
    if (saved) el.innerHTML = saved;

    el.addEventListener("input", () => {
      el.dataset.edited = "1";
      saveEditorial(type, el.innerHTML);
    });

    // Handle paste — strip color styles, handle images
    el.addEventListener("paste", e => {
      e.preventDefault();
      const cd = e.clipboardData;
      if (!cd) return;

      // Image paste takes priority
      for (const item of cd.items || []) {
        if (item.type.startsWith("image/")) {
          const file = item.getAsFile();
          const reader = new FileReader();
          reader.onload = ev => document.execCommand("insertImage", false, ev.target.result);
          reader.readAsDataURL(file);
          return;
        }
      }

      // HTML paste — strip color/background/font styles so text is visible on dark bg
      const html = cd.getData("text/html");
      if (html) {
        const doc = new DOMParser().parseFromString(html, "text/html");
        doc.querySelectorAll("[style]").forEach(node => {
          let s = node.getAttribute("style");
          s = s.replace(/\bcolor\s*:[^;]+;?/gi, "")
               .replace(/\bbackground(-color)?\s*:[^;]+;?/gi, "")
               .replace(/\bfont-family\s*:[^;]+;?/gi, "")
               .replace(/\bfont-size\s*:[^;]+;?/gi, "");
          s.trim() ? node.setAttribute("style", s) : node.removeAttribute("style");
        });
        // Remove legacy color/bgcolor attributes
        doc.querySelectorAll("[color],[bgcolor]").forEach(node => {
          node.removeAttribute("color");
          node.removeAttribute("bgcolor");
        });
        document.execCommand("insertHTML", false, doc.body.innerHTML);
        return;
      }

      // Plain text fallback
      const text = cd.getData("text/plain");
      if (text) document.execCommand("insertText", false, text);
    });

    // Tab = indent bullet, Shift+Tab = outdent bullet
    el.addEventListener("keydown", e => {
      if (e.key === "Tab") {
        e.preventDefault();
        document.execCommand(e.shiftKey ? "outdent" : "indent");
      }
    });

    // Handle image drag-drop
    el.addEventListener("dragover", e => e.preventDefault());
    el.addEventListener("drop", e => {
      e.preventDefault();
      const file = e.dataTransfer?.files?.[0];
      if (file && file.type.startsWith("image/")) {
        const reader = new FileReader();
        reader.onload = ev => {
          document.execCommand("insertImage", false, ev.target.result);
        };
        reader.readAsDataURL(file);
      }
    });
  });

  // Toolbar buttons
  document.querySelectorAll(".toolbar-btn").forEach(btn => {
    btn.addEventListener("mousedown", e => {
      e.preventDefault();
      const cmd   = btn.dataset.cmd;
      const value = btn.dataset.value || null;

      if (cmd === "createLink") {
        const url = prompt("Enter URL:");
        if (url) document.execCommand("createLink", false, url);
      } else {
        document.execCommand(cmd, false, value);
      }
    });
  });
}

/* ── Render Period Label ───────────────────────────────────── */
function renderPeriodLabel(dates) {
  if (!dates) return "";
  return `${displayDate(dates.since)} – ${displayDate(dates.until)}`;
}

function renderComparePeriodLabel(dates) {
  if (!dates) return "";
  return `compared to ${displayDate(dates.compSince)} – ${displayDate(dates.compUntil)}`;
}

/* ── Main Load ─────────────────────────────────────────────── */
let _accountData   = null;
let _accountPrev   = null;
let _campaignData  = null;
let _adsetData     = null;
let _adData        = null;

async function loadReport() {
  if (!SHARE_KEY && !getToken()) {
    showTokenScreen();
    return;
  }

  showLoading(true);
  showError(null);
  if (SHARE_KEY) applyEditorial();
  loadShopify(); // independent of Meta; renders into its own block when ready
  if (currentClient.demographics && typeof loadDemographics === "function") loadDemographics(); // likewise

  const dates = currentDates;
  const client = currentClient;

  try {
    const [accInfo, accCurr, accPrev, campaigns, adsets, ads] = await Promise.all([
      apiGet(client.adAccountId, { fields: "currency" }),
      fetchInsights(client.adAccountId, "account",  { since: dates.since,     until: dates.until }),
      fetchInsights(client.adAccountId, "account",  { since: dates.compSince, until: dates.compUntil }),
      fetchInsights(client.adAccountId, "campaign", { since: dates.since,     until: dates.until }, ["campaign_name"]),
      fetchInsights(client.adAccountId, "adset",    { since: dates.since,     until: dates.until }, ["adset_name"]),
      fetchInsights(client.adAccountId, "ad",       { since: dates.since,     until: dates.until }, ["ad_name", "ad_id"])
    ]);

    // Use the currency the ad account is actually billed in
    const currency = accInfo.currency || client.currency;
    client.currency = currency;

    _accountData  = buildAccountMetrics(accCurr,    currency);
    _accountPrev  = buildAccountMetrics(accPrev,     currency);
    _campaignData = buildCampaignRows(campaigns,     currency);
    _adsetData    = buildAdSetRows(adsets,            currency);
    _adData       = buildAdRows(ads, currency);

    renderReport();
  } catch (err) {
    console.error(err);
    showError(err.message || "Failed to load data.");
  } finally {
    showLoading(false);
  }
}

function renderReport() {
  const client  = currentClient;
  const dates   = currentDates;
  const currency = client.currency;

  // Period labels
  document.getElementById("period-label").textContent  = renderPeriodLabel(dates);
  document.getElementById("compare-label").textContent = renderComparePeriodLabel(dates);

  // Print header
  const ph = document.getElementById("print-period");
  if (ph) ph.textContent = `${renderPeriodLabel(dates)} ${renderComparePeriodLabel(dates)}`;

  // KPI cards
  const kpiEl = document.getElementById("kpi-grid");
  if (kpiEl && _accountData) {
    kpiEl.innerHTML = renderKPIs(_accountData, _accountPrev, currency);
  } else if (kpiEl) {
    kpiEl.innerHTML = `<div class="empty-state"><h3>No data</h3><p>No metrics found for this period.</p></div>`;
  }

  // Default sort: spend descending (only set if user hasn't manually sorted)
  if (!sortState["tbl-campaign"]) sortState["tbl-campaign"] = { col: "spend", dir: -1 };
  if (!sortState["tbl-adset"])    sortState["tbl-adset"]    = { col: "spend", dir: -1 };
  if (!sortState["tbl-ad"])       sortState["tbl-ad"]       = { col: "spend", dir: -1 };

  // Tables
  refreshTables();

  // Re-attach sort listeners
  attachSortListeners();

  // Show report
  document.getElementById("report-content").style.display = "";
}

function refreshTables() {
  const currency = currentClient?.currency || "CAD";

  const campEl = document.getElementById("campaign-table-container");
  if (campEl && _campaignData) campEl.innerHTML = renderCampaignTable(_campaignData, currency);

  const adsetEl = document.getElementById("adset-table-container");
  if (adsetEl && _adsetData) adsetEl.innerHTML = renderAdSetTable(_adsetData, currency);

  const adEl = document.getElementById("ad-table-container");
  if (adEl && _adData) {
    adEl.innerHTML = renderAdTable(_adData, currency);
  }

  attachSortListeners();
}

/* ── UI State ──────────────────────────────────────────────── */
function showLoading(on) {
  const el = document.getElementById("loading-state");
  if (!el) return;
  el.classList.toggle("active", on);
  // report-content visibility is controlled by renderReport(), not here
  if (on) {
    const rc = document.getElementById("report-content");
    if (rc) rc.style.display = "none";
  }
}

function showError(msg) {
  const el  = document.getElementById("error-state");
  const txt = document.getElementById("error-message");
  if (!el) return;
  if (msg) {
    el.classList.add("active");
    if (txt) txt.textContent = msg;
  } else {
    el.classList.remove("active");
  }
}

function showTokenScreen() {
  const ts = document.getElementById("token-screen");
  if (ts) ts.classList.add("active");
}

function hideTokenScreen() {
  const ts = document.getElementById("token-screen");
  if (ts) ts.classList.remove("active");
}

/* ── Date Range Controls ───────────────────────────────────── */
function initDateControls() {
  const sel       = document.getElementById("date-range-select");
  const customRow = document.getElementById("custom-date-row");
  const applyBtn  = document.getElementById("apply-custom");

  if (!sel) return;

  sel.addEventListener("change", () => {
    currentRange = sel.value;
    if (currentRange === "custom") {
      customRow?.classList.add("active");
    } else {
      customRow?.classList.remove("active");
      currentDates = getRangeDates(currentRange);
      loadReport();
    }
  });

  applyBtn?.addEventListener("click", () => {
    const s = document.getElementById("custom-since")?.value;
    const u = document.getElementById("custom-until")?.value;
    if (!s || !u) return;
    currentDates = getRangeDates("custom", s, u);
    loadReport();
  });
}

/* ── Token Management ──────────────────────────────────────── */
function initTokenControls() {
  // Submit token
  document.getElementById("token-submit")?.addEventListener("click", () => {
    const val = document.getElementById("token-input")?.value?.trim();
    if (!val) return;
    localStorage.setItem(TOKEN_KEY, val);
    hideTokenScreen();
    loadNotes().then(applyEditorial);
    loadReport();
  });

  // Disconnect
  document.getElementById("btn-disconnect")?.addEventListener("click", () => {
    localStorage.removeItem(TOKEN_KEY);
    location.reload();
  });

  // Re-enter after error
  document.getElementById("btn-reenter")?.addEventListener("click", () => {
    showError(null);
    showTokenScreen();
  });
}

/* ── Ad Preview Modal ─────────────────────────────────────── */
const AD_PREVIEW_FORMATS = [
  { value: "DESKTOP_FEED_STANDARD",  label: "Facebook Feed" },
  { value: "MOBILE_FEED_STANDARD",   label: "Facebook Mobile" },
  { value: "INSTAGRAM_STANDARD",     label: "Instagram Feed" },
  { value: "INSTAGRAM_STORY",        label: "Instagram Story" },
  { value: "INSTAGRAM_REELS",        label: "Instagram Reels" },
];

function injectAdPreviewModal() {
  if (document.getElementById("ad-preview-modal")) return;
  const formatOptions = AD_PREVIEW_FORMATS.map(f =>
    `<option value="${f.value}">${f.label}</option>`
  ).join("");
  const el = document.createElement("div");
  el.id = "ad-preview-modal";
  el.innerHTML = `
    <div class="ad-preview-backdrop"></div>
    <div class="ad-preview-dialog">
      <div class="ad-preview-header">
        <span class="ad-preview-title" id="ad-preview-title"></span>
        <div class="ad-preview-controls">
          <select class="date-select" id="ad-preview-format">${formatOptions}</select>
          <button class="btn-ghost ad-preview-close" id="ad-preview-close">✕</button>
        </div>
      </div>
      <div class="ad-preview-body" id="ad-preview-body">
        <div class="ad-preview-loading">Loading preview…</div>
      </div>
    </div>`;
  document.body.appendChild(el);

  document.getElementById("ad-preview-close").addEventListener("click", closeAdPreview);
  document.getElementById("ad-preview-backdrop") ||
    el.querySelector(".ad-preview-backdrop").addEventListener("click", closeAdPreview);
  document.getElementById("ad-preview-format").addEventListener("change", () => {
    const adId = el.dataset.adId;
    if (adId) loadAdPreviewFrame(adId, document.getElementById("ad-preview-format").value);
  });

  document.addEventListener("keydown", e => {
    if (e.key === "Escape" && el.classList.contains("open")) closeAdPreview();
  });

  // Event delegation for creative-preview-trigger clicks
  document.addEventListener("click", e => {
    const trigger = e.target.closest(".creative-preview-trigger[data-ad-id]");
    if (trigger) openAdPreview(trigger.dataset.adId, trigger.dataset.adName);
  });
}

function openAdPreview(adId, adName) {
  const modal = document.getElementById("ad-preview-modal");
  if (!modal) return;
  modal.dataset.adId = adId;
  document.getElementById("ad-preview-title").textContent = adName || "Ad Preview";
  document.getElementById("ad-preview-format").value = AD_PREVIEW_FORMATS[0].value;
  modal.classList.add("open");
  document.body.style.overflow = "hidden";
  loadAdPreviewFrame(adId, AD_PREVIEW_FORMATS[0].value);
}

function closeAdPreview() {
  const modal = document.getElementById("ad-preview-modal");
  if (!modal) return;
  modal.classList.remove("open");
  document.body.style.overflow = "";
  document.getElementById("ad-preview-body").innerHTML =
    `<div class="ad-preview-loading">Loading preview…</div>`;
}

async function loadAdPreviewFrame(adId, format) {
  const body = document.getElementById("ad-preview-body");
  body.innerHTML = `<div class="ad-preview-loading">Loading preview…</div>`;
  try {
    const data = await apiGet(`${adId}/previews`, { ad_format: format });
    const html = data.data?.[0]?.body;
    if (!html) { body.innerHTML = `<div class="ad-preview-loading">No preview available for this format.</div>`; return; }
    // Meta returns an escaped iframe string — unescape it
    const unescaped = html.replace(/&lt;/g,"<").replace(/&gt;/g,">").replace(/&amp;/g,"&").replace(/&quot;/g,'"');
    body.innerHTML = `<div class="ad-preview-frame">${unescaped}</div>`;
  } catch(e) {
    body.innerHTML = `<div class="ad-preview-loading" style="color:var(--red)">Failed to load preview: ${e.message}</div>`;
  }
}

/* ── Bootstrap ─────────────────────────────────────────────── */
function initReport(clientKey) {
  if (!CLIENTS || !CLIENTS[clientKey]) {
    console.error("Unknown client key:", clientKey);
    return;
  }

  currentClient = { key: clientKey, ...CLIENTS[clientKey] };
  currentRange  = "last_7d";
  currentDates  = getRangeDates(currentRange);

  // Set client name in UI
  document.querySelectorAll(".client-name").forEach(el => {
    el.textContent = currentClient.name;
  });

  // Set page title
  document.title = `${currentClient.name} — Meta Ads Report | Scale Science`;

  initTokenControls();
  initDateControls();
  initEditorialBlocks();
  injectAdPreviewModal();
  if (currentClient.forecast && typeof initForecastTab === "function") initForecastTab();

  if (SHARE_KEY) {
    startShareMode(clientKey);
  } else if (!getToken()) {
    showTokenScreen();
  } else {
    loadNotes().then(applyEditorial);
    loadReport();
  }
}

// Client link: check the key belongs to this report, load the agency's notes,
// then the data. Nothing here can change what the key is allowed to see: the
// server decides that.
async function startShareMode(clientKey) {
  document.body.classList.add("share-mode");
  hideTokenScreen();
  try {
    const link = await clientReportCall({ action: "link", key: SHARE_KEY });
    if (link.client !== clientKey) throw new Error("This report link is for a different report.");
  } catch (err) {
    showError(err.message);
    return;
  }
  await loadNotes();
  applyEditorial();
  loadReport();
}
