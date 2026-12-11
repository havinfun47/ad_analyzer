/* ============================================================
   Scale Science — Forecasting tab
   ------------------------------------------------------------
   For clients with `forecast: true` in config.js. Mirrors the client's
   "Top Level View" forecast sheet: one Forecast / Actual / Pacing group per
   month.

   Forecasts start from FORECAST_SEEDS (copied from the sheet). The agency, or
   the client on their private report link, can change them on the page; changes
   are saved as notes (`forecast.<yyyy-mm>`) through the client-report function,
   which lets a report link write those notes and no others.

   Actuals are live:
     - Meta: spend, impressions, link clicks, and pixel purchases, which stand
       in for paid new customers.
     - Shopify (shopify-metrics, mode "monthly"): new / total customers,
       new-customer subscriptions, and net sales (less discounts and returns,
       no shipping or taxes), split new vs returning.
   Actual New Subs can be entered by hand per month (agency only), saved as
   `actual.<yyyy-mm>` notes; ACTUAL_SEEDS holds the brand's sheet numbers.
   Every other row is worked out the same way for forecasts and actuals, with
   the sheet's formulas.
   ============================================================ */

// Forecast inputs per month, from the "Top Level View" sheet (Lucille Monthly
// Forecast). Only the inputs are stored; every other row is derived.
//   rcs = returning customers; totalCustomers only where the sheet overrides
//   new + returning (September took it from a daily sheet).
const FORECAST_SEEDS = {
  lucillehealth: {
    "2026-07": { spend: 14500, impressions: 309523.8095, clicks: 5890.47619,
                 paidNCs: 0, organicNCs: 47.455 },
    "2026-08": { spend: 20000, impressions: 409523.8095, clicks: 8129.285714,
                 paidNCs: 0, organicNCs: 116, ncNetRevenue: 14425.61095 },
    "2026-09": { spend: 16850, impressions: 307730.7043, clicks: 7034.72068,
                 paidNCs: 141.8256203, organicNCs: 16.93440243, ncNetRevenue: 8955.074861,
                 rcs: 81.37470383, rcNetRevenue: 6391.205571, newSubs: 67.5502513,
                 totalCustomers: 272.0664951 },
    "2026-10": { spend: 24500, impressions: 431983.0488, clicks: 9545.16973,
                 paidNCs: 210.9655736, organicNCs: 52.9, ncNetRevenue: 12936.79778,
                 rcs: 132, rcNetRevenue: 9672.4, newSubs: 72.1359122 },
    "2026-11": { spend: 26000, impressions: 280774.1935, clicks: 7920.645161,
                 paidNCs: 250.2094752, organicNCs: 80, ncNetRevenue: 17910.56193,
                 rcs: 140, rcNetRevenue: 9556.4, newSubs: 115.5733163 }
  }
};

// The sheet's own forecast numbers, by sheet row (Top Level View, column per
// month), shown as-is until a month's forecast is edited on the page. Blank cells
// are left out; null is an error cell (#DIV/0!). Both show as "—".
const FORECAST_SHEET_VALUES = {
  lucillehealth: {
    "2026-07": { 3: 14500, 4: 46.84615385, 5: 309523.8095, 6: 0.01903076923, 7: 5890.47619,
               8: 2.461600647, 9: 0, 11: 47.455, 12: 0, 13: 47.455, 14: 0.35, 18: null, 19: 0,
               21: 14500, 22: 47.455, 25: null, 31: 0, 32: 0, 33: null },
    "2026-08": { 3: 20000, 4: 48.8372093, 5: 409523.8095, 6: 0.0198505814, 7: 8129.285714, 8: 2.460240752,
               9: 0, 11: 116, 12: 0, 13: 116, 14: 0.3307139593, 17: 14425.61095, 18: null,
               19: 0.7212805475, 21: 20000, 22: 116, 25: null, 30: 14425.61095, 31: -14425.61095, 32: 0,
               33: null },
    "2026-09": { 3: 16850, 4: 54.7556671, 5: 307730.7043, 6: 0.02285998954, 7: 7034.72068, 8: 2.395262124,
               9: 0.02016080336, 11: 158.7600228, 12: 141.8256203, 13: 16.93440243, 14: 0.1194029851,
               15: 118.807871, 16: 106.1350314, 17: 8955.074861, 18: 56.40635914, 19: 0.5314584487,
               21: 16850, 22: 272.0664951, 23: 158.7600228, 24: 81.37470383, 25: 78.54044648,
               26: 67.5502513, 27: 0.4254865307, 29: 15346.28043, 30: 8955.074861, 31: 6391.205571,
               32: 0.9107584826, 33: 1.004805874, 34: 1.292646114 },
    "2026-10": { 3: 24500, 4: 56.7151884, 5: 431983.0488, 6: 0.02209616733, 7: 9545.16973, 8: 2.566743253,
               9: 0.0221018148, 11: 263.8655736, 12: 210.9655736, 13: 52.9, 14: 0.2004808709,
               15: 116.1326921, 16: 92.85030884, 17: 12936.79778, 18: 49.0279865, 19: 0.5280325624,
               21: 24500, 22: 395.8655736, 23: 263.8655736, 24: 132, 25: 73.27575758, 26: 72.1359122,
               27: 0.273381295, 29: 22609.19778, 30: 12936.79778, 31: 9672.4, 32: 0.9228243991,
               33: 0.8974038045, 34: 1.108806192 },
    "2026-11": { 3: 26000, 4: 92.60110294, 5: 280774.1935, 6: 0.02821001838, 7: 7920.645161,
               8: 3.282560886, 9: 0.03158953217, 11: 330.2094752, 12: 250.2094752, 13: 80.0,
               14: 0.2422704556, 15: 103.9129313, 16: 78.73789808, 17: 17910.56193, 18: 54.24,
               19: 0.6888677666, 21: 26000, 22: 470.2094752, 23: 330.2094752, 24: 140.0, 25: 68.26,
               26: 115.5733163, 27: 0.35, 29: 27466.96193, 30: 17910.56193, 31: 9556.4, 32: 1.056421613,
               33: 1.223349903, 34: 1.542510061 }
  }
};

// Actuals entered by hand instead of the live number, per month. New Subs only:
// the brand's sheet (Top Level View, from Loop) for May–October.
const ACTUAL_SEEDS = {
  lucillehealth: {
    "2026-05": { newSubs: 12 }, "2026-06": { newSubs: 61 }, "2026-07": { newSubs: 33 },
    "2026-08": { newSubs: 63 }, "2026-09": { newSubs: 38 }, "2026-10": { newSubs: 59 }
  }
};
// Actual inputs that can be entered by hand.
const ACTUAL_INPUTS = [
  { key: "newSubs", label: "New subscriptions (actual)", source: "Shopify's count of new customers' subscription orders" }
];

// Per-client settings: first month shown, and the gross LTV of a new subscriber
// used by the "NC 3M / 6M Gross LTV ROAS" rows (from the sheet's retention curve).
const FORECAST_SETTINGS = {
  lucillehealth: { startMonth: "2026-05", subLtv3m: 174.48, subLtv6m: 246.28 }
};

// The inputs the editor asks for, in form order.
const FORECAST_INPUTS = [
  { key: "spend",        label: "Spend",                      fmt: "money" },
  { key: "impressions",  label: "Impressions",                fmt: "int" },
  { key: "clicks",       label: "Link clicks",                fmt: "int" },
  { key: "paidNCs",      label: "New customers (Meta)",       fmt: "int" },
  { key: "organicNCs",   label: "New customers (organic)",    fmt: "int" },
  { key: "ncNetRevenue", label: "New-customer net revenue",   fmt: "money" },
  { key: "rcs",          label: "Returning customers",        fmt: "int" },
  { key: "rcNetRevenue", label: "Returning-customer net revenue", fmt: "money" },
  { key: "newSubs",      label: "New subscriptions",          fmt: "int" }
];

// Rows as in the sheet. kind "sum" paces month-to-date against the full month;
// "ratio" compares straight. good: 1 higher is better, -1 lower is better, 0 neither.
const FORECAST_ROWS = [
  { section: "Media Metrics", note: "Meta" },
  { key: "spend",           label: "Spend",              fmt: "money", kind: "sum",   good: "target" },
  { key: "cpm",             label: "CPM",                fmt: "money", kind: "ratio", good: -1 },
  { key: "impressions",     label: "Impressions",        fmt: "int",   kind: "sum",   good: 1 },
  { key: "ctr",             label: "CTR",                fmt: "pct",   kind: "ratio", good: 1 },
  { key: "clicks",          label: "Clicks",             fmt: "int",   kind: "sum",   good: 1 },
  { key: "cpc",             label: "CPC",                fmt: "money", kind: "ratio", good: -1 },
  { key: "cvr",             label: "CvR",                fmt: "pct",   kind: "ratio", good: 1 },
  { section: "New Customers" },
  { key: "totalNCs",        label: "Total NCs",          fmt: "int",   kind: "sum",   good: 1 },
  { key: "paidNCs",         label: "New Customers (Meta)",    fmt: "int", kind: "sum", good: 1 },
  { key: "organicNCs",      label: "New Customers (Organic)", fmt: "int", kind: "sum", good: 1 },
  { key: "organicRate",     label: "Organic NC Rate",    fmt: "pct",   kind: "ratio", good: 1 },
  { key: "paidCac",         label: "NC Meta CPA (CAC)",  fmt: "money", kind: "ratio", good: -1 },
  { key: "totalCac",        label: "NC Total CPA (CAC)", fmt: "money", kind: "ratio", good: -1 },
  { key: "ncNetRevenue",    label: "NC Net Revenue",     fmt: "money", kind: "sum",   good: 1 },
  { key: "ncAov",           label: "NC AOV",             fmt: "money", kind: "ratio", good: 1 },
  { key: "firstOrderRoas",  label: "First Order ROAS",   fmt: "x",     kind: "ratio", good: 1 },
  { section: "All Customers" },
  { key: "spend",           label: "Spend",              fmt: "money", kind: "sum",   good: "target" },
  { key: "totalCustomers",  label: "Total Customers",    fmt: "int",   kind: "sum",   good: 1 },
  { key: "totalNCs",        label: "Total NCs",          fmt: "int",   kind: "sum",   good: 1 },
  { key: "rcs",             label: "Total RCs",          fmt: "int",   kind: "sum",   good: 1 },
  { key: "rcAov",           label: "RC AOV",             fmt: "money", kind: "ratio", good: 1 },
  { key: "newSubs",         label: "New Subs",           fmt: "int",   kind: "sum",   good: 1 },
  { key: "subRate",         label: "Sub%",               fmt: "pct",   kind: "ratio", good: 1 },
  { section: "Revenue" },
  { key: "netRevenue",      label: "Net Revenue (Excl. Shipping)", fmt: "money", kind: "sum", good: 1 },
  { key: "ncNetRevenue",    label: "NC Net Revenue",     fmt: "money", kind: "sum",   good: 1 },
  { key: "rcNetRevenue",    label: "RC Net Revenue",     fmt: "money", kind: "sum",   good: 1 },
  { key: "mer",             label: "MER",                fmt: "x",     kind: "ratio", good: 1 },
  { key: "ltv3m",           label: "NC 3M Gross LTV ROAS", fmt: "x",   kind: "ratio", good: 1 },
  { key: "ltv6m",           label: "NC 6M Gross LTV ROAS", fmt: "x",   kind: "ratio", good: 1 }
];
// The rows are in the sheet's order, one sheet row each from row 2 (section
// headings included), so FORECAST_SHEET_VALUES can be read by row.
FORECAST_ROWS.forEach((row, i) => { row.sheetRow = i + 2; });

/* ── Small helpers ─────────────────────────────────────────── */
const fcNum = v => (v == null || v === "" || isNaN(v) ? null : Number(v));
const fcAdd = (a, b) => (a == null && b == null ? null : (a || 0) + (b || 0));
const fcSub = (a, b) => (a == null || b == null ? null : a - b);
const fcDiv = (a, b) => (a == null || b == null || b === 0 ? null : a / b);

const pad2 = n => String(n).padStart(2, "0");
const ymOf = d => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}`;
const ymdOf = d => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
function daysInMonth(ym) {
  const [y, m] = ym.split("-").map(Number);
  return new Date(y, m, 0).getDate();
}
function addMonths(ym, n) {
  const [y, m] = ym.split("-").map(Number);
  return ymOf(new Date(y, m - 1 + n, 1));
}
function monthLabel(ym) {
  const [y, m] = ym.split("-").map(Number);
  return new Date(y, m - 1, 1).toLocaleDateString("en-CA", { month: "long", year: "numeric" });
}

// Every row from a month's inputs. Actuals pass totalNCs / totalCustomers /
// netRevenue (what Shopify reports); forecasts pass organicNCs / rcs /
// rcNetRevenue (what the sheet plans). Each gap is filled the sheet's way.
function deriveForecastRows(input, settings) {
  const b = {};
  for (const k in input) b[k] = fcNum(input[k]);

  const spend = b.spend, impressions = b.impressions, clicks = b.clicks, paidNCs = b.paidNCs;
  const totalNCs       = b.totalNCs ?? fcAdd(paidNCs, b.organicNCs);
  const organicNCs     = b.organicNCs ?? fcSub(totalNCs, paidNCs);
  const rcs            = b.rcs ?? fcSub(b.totalCustomers, totalNCs);
  const totalCustomers = b.totalCustomers ?? fcAdd(totalNCs, rcs);
  const ncNetRevenue   = b.ncNetRevenue;
  const rcNetRevenue   = b.rcNetRevenue ?? fcSub(b.netRevenue, ncNetRevenue);
  const netRevenue     = b.netRevenue ?? fcAdd(ncNetRevenue, rcNetRevenue);
  const newSubs        = b.newSubs;
  const ncAov          = fcDiv(ncNetRevenue, totalNCs);

  // ((new customers who didn't subscribe × first-order AOV) + (subscribers × sub LTV)) ÷ spend
  const ltv = subLtv => (totalNCs == null || newSubs == null || ncAov == null)
    ? null
    : fcDiv((totalNCs - newSubs) * ncAov + newSubs * subLtv, spend);

  return {
    spend, impressions, clicks, paidNCs, organicNCs, totalNCs,
    cpm:            fcDiv(spend, impressions) == null ? null : fcDiv(spend, impressions) * 1000,
    ctr:            fcDiv(clicks, impressions),
    cpc:            fcDiv(spend, clicks),
    cvr:            fcDiv(paidNCs, clicks),
    organicRate:    fcDiv(organicNCs, totalNCs),
    paidCac:        fcDiv(spend, paidNCs),
    totalCac:       fcDiv(spend, totalNCs),
    ncNetRevenue, ncAov,
    firstOrderRoas: fcDiv(ncNetRevenue, spend),
    totalCustomers, rcs,
    rcAov:          fcDiv(rcNetRevenue, rcs),
    newSubs,
    subRate:        fcDiv(newSubs, totalNCs),
    netRevenue, rcNetRevenue,
    mer:            fcDiv(netRevenue, spend),
    ltv3m:          ltv(settings.subLtv3m),
    ltv6m:          ltv(settings.subLtv6m)
  };
}

function fmtForecast(v, fmt, currency) {
  if (v == null || !isFinite(v)) return "—";
  switch (fmt) {
    case "money": return formatCurrency(v, currency);
    case "int":   return formatNum(Math.round(v), 0);
    case "pct":   return formatPct(v * 100);
    case "x":     return formatNum(v, 2);
    default:      return String(v);
  }
}

/* ── State ─────────────────────────────────────────────────── */
let _fc = null; // { months: [ym], actuals: {ym: input}, actualThrough: {ym: days}, error }
let _fcLoading = null;
let _fcEditing = false;

function forecastSettings() {
  return FORECAST_SETTINGS[currentClient.key] || { startMonth: ymOf(new Date()), subLtv3m: 0, subLtv6m: 0 };
}

function forecastNoteKey(ym) { return `forecast.${ym}`; }
function actualNoteKey(ym)   { return `actual.${ym}`; }

// Hand-entered actuals for the month: the version saved on the page, else the
// seed. A saved "{}" means use the live numbers.
function actualOverridesFor(ym) {
  const saved = typeof _notes !== "undefined" ? _notes[actualNoteKey(ym)] : undefined;
  if (saved != null && saved !== "") {
    try { const v = JSON.parse(saved); if (v && typeof v === "object") return v; }
    catch { /* fall through to the seed */ }
  }
  return ACTUAL_SEEDS[currentClient.key]?.[ym] || {};
}

// The sheet's forecast numbers for the month, by sheet row, while the month's
// forecast hasn't been edited on the page; else null.
function forecastSheetFor(ym) {
  const saved = typeof _notes !== "undefined" ? _notes[forecastNoteKey(ym)] : undefined;
  if (saved != null && saved !== "") return null;
  return FORECAST_SHEET_VALUES[currentClient.key]?.[ym] || null;
}

// The month's forecast inputs: the version saved on the page, else the sheet's.
// A saved "{}" means that month's forecast was removed.
function forecastFor(ym) {
  const saved = typeof _notes !== "undefined" ? _notes[forecastNoteKey(ym)] : undefined;
  if (saved != null && saved !== "") {
    try { const v = JSON.parse(saved); if (v && typeof v === "object") return Object.keys(v).length ? v : null; }
    catch { /* fall through to the seed */ }
  }
  return FORECAST_SEEDS[currentClient.key]?.[ym] || null;
}

// The agency (signed in) and the client (on their report link) can both edit.
function canEditForecast() {
  return typeof _notesSynced !== "undefined" && _notesSynced;
}

/* ── Data ──────────────────────────────────────────────────── */
// Months from the start month to this month, with the dates that have data
// (this month runs to yesterday, like the rest of the report).
function forecastMonths() {
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const yesterday = new Date(today); yesterday.setDate(today.getDate() - 1);
  const thisMonth = ymOf(today);
  const out = [];
  for (let ym = forecastSettings().startMonth; ym <= thisMonth; ym = addMonths(ym, 1)) {
    const since = `${ym}-01`;
    const last  = `${ym}-${pad2(daysInMonth(ym))}`;
    const until = ym === thisMonth ? ymdOf(yesterday) : last;
    out.push({ ym, since, until, current: ym === thisMonth, hasData: until >= since });
  }
  // Months ahead that already have a forecast
  for (let ym = addMonths(thisMonth, 1), i = 0; i < 6; ym = addMonths(ym, 1), i++) {
    if (forecastFor(ym)) out.push({ ym, since: `${ym}-01`, until: null, current: false, hasData: false, future: true });
  }
  return out;
}

async function fetchForecastMeta(withData) {
  if (!withData.length) return {};
  const path   = `${currentClient.adAccountId}/insights`;
  const params = {
    fields: "spend,impressions,inline_link_clicks,actions",
    time_range: JSON.stringify({ since: withData[0].since, until: withData[withData.length - 1].until }),
    time_increment: "monthly",
    level: "account",
    limit: 100
  };
  const byMonth = {};
  let data = await apiGet(path, params);
  while (data) {
    for (const r of data.data || []) {
      byMonth[r.date_start.slice(0, 7)] = {
        spend:       parseFloat(r.spend || 0),
        impressions: parseFloat(r.impressions || 0),
        clicks:      parseFloat(r.inline_link_clicks || 0),
        paidNCs:     getAction(r, PURCHASE_ACTION)
      };
    }
    data = await apiNextPage(data, path, params);
  }
  return byMonth;
}

async function fetchForecastShopify(withData) {
  if (!withData.length || !currentClient.shopify || typeof SHOPIFY_METRICS_URL === "undefined") return {};
  const res = await fetch(SHOPIFY_METRICS_URL, {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify({
      client: currentClient.key,
      ...(SHARE_KEY ? { shareKey: SHARE_KEY } : { metaToken: getToken() }),
      mode: "monthly",
      months: withData.map(m => ({ since: m.since, until: m.until }))
    })
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
  const byMonth = {};
  for (const m of data.months || []) {
    byMonth[m.since.slice(0, 7)] = {
      totalNCs:       m.newCustomers,
      totalCustomers: m.customers,
      ncNetRevenue:   m.newNetSales,
      netRevenue:     m.netSales,
      newSubs:        m.newSubs
    };
  }
  return byMonth;
}

async function loadForecast() {
  if (_fcLoading) return _fcLoading;
  _fcLoading = (async () => {
    const wrap = document.getElementById("forecast-table-wrap");
    if (wrap) wrap.innerHTML = `<div class="table-wrapper"><div class="skeleton skeleton-table" style="height:420px;border-radius:0;"></div></div>`;
    if (typeof _notesPromise !== "undefined" && _notesPromise) await _notesPromise.catch(() => {});

    const months   = forecastMonths();
    const withData = months.filter(m => m.hasData);
    const errors   = [];
    const [meta, shop] = await Promise.all([
      fetchForecastMeta(withData).catch(err => { errors.push(`Meta: ${err.message}`); return {}; }),
      fetchForecastShopify(withData).catch(err => { errors.push(`Shopify: ${err.message}`); return {}; })
    ]);

    const actuals = {};
    for (const m of withData) actuals[m.ym] = { ...(meta[m.ym] || {}), ...(shop[m.ym] || {}) };
    _fc = { months, actuals, errors };
    renderForecast();
  })().finally(() => { _fcLoading = null; });
  return _fcLoading;
}

/* ── Render ────────────────────────────────────────────────── */
function pacingFor(row, actual, forecast, m) {
  if (actual == null || forecast == null || forecast <= 0 || !m.hasData) return null;
  if (row.kind === "sum" && m.current) {
    const [, , d] = m.until.split("-").map(Number);
    return (actual / d * daysInMonth(m.ym)) / forecast;
  }
  return actual / forecast;
}

// good: 1 = higher is better, -1 = lower is better (costs), "target" = on plan is
// best either way (spend: green within 10% of plan, yellow within 20%).
function pacingClass(p, good) {
  if (p == null || !good) return "";
  if (good === "target") {
    const off = Math.abs(p - 1);
    return off <= 0.1 ? "fc-good" : off <= 0.2 ? "fc-warn" : "fc-bad";
  }
  const r = good > 0 ? p : 1 / p;
  return r >= 1 ? "fc-good" : r >= 0.9 ? "fc-warn" : "fc-bad";
}

function renderForecast() {
  const wrap = document.getElementById("forecast-table-wrap");
  if (!wrap || !_fc) return;
  const settings = forecastSettings();
  const currency = currentClient.currency || "USD";

  const cols = _fc.months.map(m => {
    const fInput = forecastFor(m.ym);
    const sheet  = forecastSheetFor(m.ym);
    const derived = fInput ? deriveForecastRows(fInput, settings) : null;
    return {
      m,
      // Unedited months show the sheet's numbers exactly; edited ones are worked out.
      forecast: sheet || derived,
      forecastValue: row => sheet ? (sheet[row.sheetRow] ?? null) : derived?.[row.key] ?? null,
      actual:   m.hasData ? deriveForecastRows({ ...(_fc.actuals[m.ym] || {}), ...actualOverridesFor(m.ym) }, settings) : null,
      manual:   m.hasData ? actualOverridesFor(m.ym) : {}
    };
  });

  const groupHead = cols.map(c => {
    const span = (c.forecast ? 1 : 0) + (c.m.future ? 0 : 1) + (c.forecast && !c.m.future ? 1 : 0);
    const tag  = c.m.current ? `<span class="fc-tag">MTD</span>` : c.m.future ? `<span class="fc-tag">Planned</span>` : "";
    return `<th class="fc-month" colspan="${span}">${monthLabel(c.m.ym)} ${tag}</th>`;
  }).join("");

  const subHead = cols.map(c => {
    const parts = [];
    if (c.forecast) parts.push(`<th class="th-num fc-sub fc-first">Forecast</th>`);
    if (!c.m.future) parts.push(`<th class="th-num fc-sub${c.forecast ? "" : " fc-first"}">Actual</th>`);
    if (c.forecast && !c.m.future) parts.push(`<th class="th-num fc-sub">Pacing</th>`);
    return parts.join("");
  }).join("");

  const body = FORECAST_ROWS.map(row => {
    if (row.section) {
      const note = row.note ? ` <span class="fc-section-note">${row.note}</span>` : "";
      return `<tr class="fc-section"><td class="fc-label">${row.section}${note}</td>${cols.map(c => {
        const span = (c.forecast ? 1 : 0) + (c.m.future ? 0 : 1) + (c.forecast && !c.m.future ? 1 : 0);
        return `<td colspan="${span}" class="fc-first"></td>`;
      }).join("")}</tr>`;
    }
    const cells = cols.map(c => {
      const f = c.forecast ? c.forecastValue(row) : null;
      const a = c.actual ? c.actual[row.key] : null;
      const parts = [];
      if (c.forecast) parts.push(`<td class="td-num fc-f fc-first">${fmtForecast(f, row.fmt, currency)}</td>`);
      if (!c.m.future) {
        const live = _fc.actuals[c.m.ym]?.[row.key];
        const manual = c.manual[row.key] != null
          ? ` fc-manual" title="Entered by hand${live != null ? `; live: ${fmtForecast(live, row.fmt, currency)}` : ""}`
          : "";
        parts.push(`<td class="td-num fc-a${c.forecast ? "" : " fc-first"}${manual}">${c.m.hasData ? fmtForecast(a, row.fmt, currency) : "—"}</td>`);
      }
      if (c.forecast && !c.m.future) {
        const p = pacingFor(row, a, f, c.m);
        parts.push(`<td class="td-num fc-p ${pacingClass(p, row.good)}">${p == null ? "—" : formatPct(p * 100)}</td>`);
      }
      return parts.join("");
    }).join("");
    return `<tr><td class="fc-label">${row.label}</td>${cells}</tr>`;
  }).join("");

  const errorNote = _fc.errors.length
    ? `<div class="shopify-kpis-error" style="margin-bottom:12px;">Some actuals didn't load. ${_fc.errors.map(escapeHtml).join(" · ")}</div>`
    : "";

  wrap.innerHTML = `
    ${errorNote}
    <div class="table-wrapper">
      <div class="table-scroll" id="forecast-scroll">
        <table class="data-table fc-table">
          <thead>
            <tr><th class="fc-label" rowspan="2"></th>${groupHead}</tr>
            <tr>${subHead}</tr>
          </thead>
          <tbody>${body}</tbody>
        </table>
      </div>
    </div>`;

  // Open on the latest months, like the sheet's right-hand end.
  const scroller = document.getElementById("forecast-scroll");
  if (scroller) scroller.scrollLeft = scroller.scrollWidth;

  const editBtn = document.getElementById("forecast-edit-btn");
  if (editBtn) editBtn.style.display = canEditForecast() ? "" : "none";
  if (_fcEditing) renderForecastEditor();
}

/* ── Editing (agency, or the client on their report link) ──── */
function forecastEditMonths() {
  const thisMonth = ymOf(new Date());
  const out = [];
  for (let ym = forecastSettings().startMonth; ym <= addMonths(thisMonth, 3); ym = addMonths(ym, 1)) out.push(ym);
  return out;
}

function renderForecastEditor(ym) {
  const panel = document.getElementById("forecast-editor");
  if (!panel) return;
  const months = forecastEditMonths();
  const sel = ym || panel.dataset.month || months.find(x => x === ymOf(new Date())) || months[months.length - 1];
  panel.dataset.month = sel;
  const f = forecastFor(sel) || {};
  const seed = FORECAST_SEEDS[currentClient.key]?.[sel];
  const saved = _notes[forecastNoteKey(sel)];
  // Actuals: agency only, for months that have started.
  const canEditActuals = !SHARE_KEY && sel <= ymOf(new Date());
  const ov = actualOverridesFor(sel);
  const live = _fc?.actuals?.[sel] || {};

  panel.innerHTML = `
    <div class="fc-editor-head">
      <label>Month
        <select id="fc-month">${months.map(x => `<option value="${x}"${x === sel ? " selected" : ""}>${monthLabel(x)}</option>`).join("")}</select>
      </label>
      <span class="fc-editor-note">${saved != null ? "Edited on this page" : seed ? "From the Top Level View sheet" : "No forecast yet"}</span>
    </div>
    <div class="fc-editor-grid">
      ${FORECAST_INPUTS.map(i => `
        <label>${i.label}
          <input type="number" step="any" min="0" data-key="${i.key}" value="${f[i.key] ?? ""}" placeholder="—" />
        </label>`).join("")}
    </div>
    <p class="fc-editor-help">Every other row (CPM, CAC, AOV, Sub%, MER, LTV ROAS…) is worked out from these, the same way as the sheet.</p>
    ${canEditActuals ? `
    <div class="fc-editor-sub">Actuals</div>
    <div class="fc-editor-grid">
      ${ACTUAL_INPUTS.map(i => `
        <label>${i.label}
          <input type="number" step="any" min="0" data-actual="${i.key}" value="${ov[i.key] ?? ""}" placeholder="${live[i.key] != null ? fcNum(live[i.key]) : "—"}" />
        </label>`).join("")}
    </div>
    <p class="fc-editor-help">Leave blank to use ${ACTUAL_INPUTS.map(i => i.source).join(", ")}${live.newSubs != null ? ` (${fcNum(live.newSubs)} this month)` : ""}.</p>` : ""}
    <div class="fc-editor-actions">
      <button class="btn-primary" id="fc-save">Save</button>
      ${seed && saved != null ? `<button class="btn-ghost" id="fc-reset">Reset to sheet</button>` : ""}
      ${Object.keys(f).length ? `<button class="btn-ghost" id="fc-clear">Remove forecast</button>` : ""}
      <button class="btn-ghost" id="fc-close">Close</button>
      <span class="fc-editor-status" id="fc-status"></span>
    </div>`;

  panel.querySelector("#fc-month").addEventListener("change", e => renderForecastEditor(e.target.value));
  panel.querySelector("#fc-close").addEventListener("click", () => toggleForecastEditor(false));
  panel.querySelector("#fc-save").addEventListener("click", () => {
    const v = {};
    panel.querySelectorAll("input[data-key]").forEach(inp => {
      if (inp.value.trim() !== "" && !isNaN(inp.value)) v[inp.dataset.key] = Number(inp.value);
    });
    // Keep the sheet's total-customer override only while nothing it depends on changed.
    if (f.totalCustomers != null && v.paidNCs === fcNum(f.paidNCs) && v.organicNCs === fcNum(f.organicNCs) && v.rcs === fcNum(f.rcs)) {
      v.totalCustomers = f.totalCustomers;
    }
    const changes = [];
    if (!sameInputs(v, f)) changes.push([forecastNoteKey(sel), JSON.stringify(v)]);
    if (canEditActuals) {
      const a = {};
      panel.querySelectorAll("input[data-actual]").forEach(inp => {
        if (inp.value.trim() !== "" && !isNaN(inp.value)) a[inp.dataset.actual] = Number(inp.value);
      });
      if (!sameInputs(a, ov)) changes.push([actualNoteKey(sel), JSON.stringify(a)]); // "{}" = live numbers
    }
    saveForecastNotes(sel, changes);
  });
  panel.querySelector("#fc-reset")?.addEventListener("click", () => saveForecastNotes(sel, [[forecastNoteKey(sel), ""]]));
  panel.querySelector("#fc-clear")?.addEventListener("click", () => {
    if (confirm(`Remove the ${monthLabel(sel)} forecast?`)) saveForecastNotes(sel, [[forecastNoteKey(sel), "{}"]]);
  });
}

function sameInputs(a, b) {
  const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
  return [...keys].every(k => fcNum(a[k]) === fcNum(b[k]));
}

// changes: [note_key, content] pairs. "" deletes the saved version (back to the seed).
async function saveForecastNotes(ym, changes) {
  const status = document.getElementById("fc-status");
  if (status) { status.textContent = "Saving…"; status.className = "fc-editor-status"; }
  try {
    for (const [note_key, content] of changes) {
      await clientReportCall({
        action: "save_note",
        ...(SHARE_KEY ? { key: SHARE_KEY } : { client: currentClient.key, metaToken: getToken() }),
        note_key, content
      });
      if (content === "") delete _notes[note_key];
      else _notes[note_key] = content;
    }
    if (_fc) _fc.months = forecastMonths();
    renderForecast();
    renderForecastEditor(ym);
    const s = document.getElementById("fc-status");
    if (s) { s.textContent = "Saved"; s.className = "fc-editor-status ok"; }
  } catch (err) {
    if (status) { status.textContent = `Couldn't save: ${err.message}`; status.className = "fc-editor-status err"; }
  }
}

function toggleForecastEditor(on) {
  _fcEditing = on;
  const panel = document.getElementById("forecast-editor");
  if (!panel) return;
  panel.style.display = on ? "" : "none";
  if (on) renderForecastEditor();
}

/* ── Tabs ──────────────────────────────────────────────────── */
function showReportTab(tab) {
  document.body.classList.toggle("view-forecast", tab === "forecast");
  document.querySelectorAll(".tab-btn[data-tab]").forEach(b => b.classList.toggle("active", b.dataset.tab === tab));
  if (tab === "forecast" && !_fc && !_fcLoading) loadForecast();
}

function initForecastTab() {
  const header = document.querySelector("#report .report-header");
  if (!header || document.getElementById("tab-bar")) return;

  const tabBar = document.createElement("div");
  tabBar.id = "tab-bar";
  tabBar.className = "no-print";
  tabBar.innerHTML = `
    <button class="tab-btn active" data-tab="report">Performance Report</button>
    <button class="tab-btn" data-tab="forecast">Forecasting</button>`;
  header.after(tabBar);

  const section = document.createElement("div");
  section.id = "forecast-content";
  section.innerHTML = `
    <div class="section">
      <div class="section-header fc-header">
        <div class="section-label">Monthly Forecast vs Actuals</div>
        <button class="btn-ghost no-print" id="forecast-edit-btn" style="display:none;">Edit forecast</button>
      </div>
      <div id="forecast-editor" class="fc-editor no-print" style="display:none;"></div>
      <div id="forecast-table-wrap"></div>
      <div class="fc-notes">
        <p><strong>Actuals</strong> are live. Spend, impressions, clicks (link clicks) and paid new customers (purchases) come from Meta only.
        Customers and revenue come from Shopify, store-wide; revenue is net sales (after discounts and returns, excluding shipping and taxes).
        New subs are new customers' subscription orders in Shopify; months marked * were entered by hand from the brand's records.
        Organic new customers are Shopify's new customers minus Meta's purchases.</p>
        <p><strong>Forecasts</strong> come from the Top Level View sheet, which plans spend across Meta and Google, so spend pacing compares Meta against that total.
        Use Edit forecast to add next month's numbers or change a month; anyone with this report's link can do so.</p>
        <p><strong>Pacing</strong>: for counts and revenue in the current month, month-to-date projected to the full month ÷ forecast; otherwise actual ÷ forecast.
        Green is on or ahead of forecast (for costs, at or under), yellow within 10%, red further behind.
        Spend is green within 10% of plan either way, yellow within 20%, red beyond.
        This month's actuals run to yesterday.</p>
        <p><strong>LTV ROAS</strong> counts a new subscriber at ${formatCurrency(forecastSettings().subLtv3m, currentClient.currency || "USD")} (3 months) and ${formatCurrency(forecastSettings().subLtv6m, currentClient.currency || "USD")} (6 months) gross, and other new customers at their first order.</p>
      </div>
    </div>`;
  document.getElementById("report").appendChild(section);

  tabBar.addEventListener("click", e => {
    const b = e.target.closest(".tab-btn[data-tab]");
    if (b) showReportTab(b.dataset.tab);
  });
  section.querySelector("#forecast-edit-btn").addEventListener("click", () => toggleForecastEditor(!_fcEditing));
}
