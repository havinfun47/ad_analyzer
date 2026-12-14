/* ============================================================
   Scale Science — Purchases & CAC by age and gender
   ------------------------------------------------------------
   For clients with `demographics: true` in config.js (the page must load this
   script). One Meta insights call with breakdowns=age,gender for the report's
   dates; drawn as two grouped column charts (purchases, CAC) with a hover
   tooltip and a table view. Works on client links too: the client-report proxy
   allows the `breakdowns` parameter.
   ============================================================ */

// Series colours: categorical slots 1 and 2 of the dataviz palette, dark steps,
// validated on the card surface (#141414).
const DEMO_SERIES = [
  { key: "female", label: "Female", color: "#338ced" },
  { key: "male",   label: "Male",   color: "#e76624" }
];
const DEMO_AGES = ["18-24", "25-34", "35-44", "45-54", "55-64", "65+"];

let _demo = null;        // { cells, other, currency } for the dates shown
let _demoRequest = 0;    // ignore answers to superseded requests
let _demoResizeTimer = null;

/* ── Data ──────────────────────────────────────────────────── */
async function fetchDemographics(dates) {
  const path   = `${currentClient.adAccountId}/insights`;
  const params = {
    fields: "spend,actions",
    breakdowns: "age,gender",
    level: "account",
    time_range: JSON.stringify({ since: dates.since, until: dates.until }),
    limit: 100
  };
  const cells = {};
  for (const age of DEMO_AGES) {
    cells[age] = {};
    for (const s of DEMO_SERIES) cells[age][s.key] = { spend: 0, purchases: 0 };
  }
  const other = { spend: 0, purchases: 0 }; // unknown age or gender: not charted
  let data = await apiGet(path, params);
  while (data) {
    for (const r of data.data || []) {
      const spend = parseFloat(r.spend || 0), purchases = getAction(r, PURCHASE_ACTION);
      const cell = cells[r.age]?.[r.gender];
      const target = cell || other;
      target.spend += spend;
      target.purchases += purchases;
    }
    data = await apiNextPage(data, path, params);
  }
  return { cells, other };
}

async function loadDemographics() {
  const section = ensureDemographicsSection();
  if (!section) return;
  const request = ++_demoRequest;
  const charts = section.querySelector(".demo-body");
  // Refetch keeps the frame: the last render stays, dimmed, until the new data lands.
  if (_demo) charts.classList.add("demo-loading");
  else charts.innerHTML = `<div class="skeleton" style="height:300px;border-radius:var(--radius-lg);"></div>`;
  section.querySelector(".demo-error").textContent = "";
  try {
    const result = await fetchDemographics(currentDates);
    if (request !== _demoRequest) return;
    _demo = { ...result, currency: currentClient.currency || "USD" };
    renderDemographics();
  } catch (err) {
    if (request !== _demoRequest) return;
    console.error(err);
    section.querySelector(".demo-error").textContent = `Age and gender breakdown didn't load: ${err.message}`;
    if (!_demo) charts.innerHTML = "";
  } finally {
    if (request === _demoRequest) charts.classList.remove("demo-loading");
  }
}

/* ── Layout ────────────────────────────────────────────────── */
function ensureDemographicsSection() {
  let section = document.getElementById("demo-section");
  if (section) return section;
  const overview = document.getElementById("kpi-grid")?.closest(".section");
  if (!overview) return null;
  section = document.createElement("div");
  section.className = "section demo-section";
  section.id = "demo-section";
  section.innerHTML = `
    <div class="section-header">
      <div class="section-label">Purchases &amp; CAC by Age and Gender</div>
      <button class="btn-ghost no-print" id="demo-table-toggle" aria-expanded="false">Show table</button>
    </div>
    <div class="demo-legend" aria-hidden="true">
      ${DEMO_SERIES.map(s => `<span class="demo-legend-item"><span class="demo-swatch" style="background:${s.color}"></span>${s.label}</span>`).join("")}
    </div>
    <div class="demo-error shopify-kpis-error" role="status"></div>
    <div class="demo-body"></div>
    <div class="demo-table" id="demo-table" hidden></div>
    <p class="demo-note"></p>
    <div class="demo-tooltip" role="tooltip" hidden></div>`;
  overview.after(section);

  section.querySelector("#demo-table-toggle").addEventListener("click", e => {
    const table = section.querySelector("#demo-table");
    table.hidden = !table.hidden;
    e.currentTarget.textContent = table.hidden ? "Show table" : "Hide table";
    e.currentTarget.setAttribute("aria-expanded", String(!table.hidden));
  });
  // Charts are drawn to the card's width: redraw when it changes (window resize,
  // or the report becoming visible after loading).
  let lastWidth = 0;
  new ResizeObserver(entries => {
    const w = Math.round(entries[0].contentRect.width);
    if (!w || w === lastWidth) return;
    lastWidth = w;
    clearTimeout(_demoResizeTimer);
    _demoResizeTimer = setTimeout(() => { if (_demo) renderDemographics(); }, 100);
  }).observe(section);
  return section;
}

/* ── Render ────────────────────────────────────────────────── */
function demoCac(cell) { return cell.purchases > 0 ? cell.spend / cell.purchases : null; }

function renderDemographics() {
  const section = document.getElementById("demo-section");
  if (!section || !_demo) return;
  const { cells, other, currency } = _demo;
  const body = section.querySelector(".demo-body");
  const total = DEMO_AGES.reduce((n, a) => n + DEMO_SERIES.reduce((m, s) => m + cells[a][s.key].purchases, 0), 0);

  if (total === 0 && other.purchases === 0) {
    body.innerHTML = `<div class="empty-state"><p>No purchases in this period.</p></div>`;
  } else {
    body.innerHTML = `
      <div class="demo-grid">
        <div class="demo-card">
          <div class="demo-card-title">Purchases</div>
          <div class="demo-chart" data-metric="purchases"></div>
        </div>
        <div class="demo-card">
          <div class="demo-card-title">CAC <span class="demo-card-sub">spend ÷ purchases</span></div>
          <div class="demo-chart" data-metric="cac"></div>
        </div>
      </div>`;
    body.querySelectorAll(".demo-chart").forEach(el => drawDemoChart(el, el.dataset.metric));
  }

  section.querySelector("#demo-table").innerHTML = demoTableHtml();
  const n = Math.round(other.purchases);
  section.querySelector(".demo-note").textContent =
    "Meta pixel purchases for the report's dates, by Meta's age and gender for the person who bought. " +
    "No CAC bar means no purchases in that group." +
    (n > 0 ? ` ${formatNum(n, 0)} purchase${n === 1 ? "" : "s"} with unknown age or gender aren't charted (they're in the table).` : "");
}

function demoValue(cell, metric) { return metric === "cac" ? demoCac(cell) : cell.purchases; }

function demoFormat(v, metric, currency) {
  if (v == null) return "—";
  return metric === "cac" ? formatCurrency(v, currency) : formatNum(v, 0);
}

// Clean axis ticks: 0 and 4–5 round steps covering max.
function demoTicks(max) {
  if (!(max > 0)) return [0, 1];
  const rough = max / 4, mag = Math.pow(10, Math.floor(Math.log10(rough)));
  const step = [1, 2, 2.5, 5, 10].map(m => m * mag).find(s => s >= rough);
  const ticks = [];
  for (let v = 0; v < max + step * 0.999; v += step) ticks.push(+v.toFixed(6));
  return ticks;
}

function demoTickLabel(v, metric, currency) {
  if (metric !== "cac") return v >= 10000 ? `${+(v / 1000).toFixed(1)}K` : formatNum(v, 0);
  const sym = (0).toLocaleString("en-US", { style: "currency", currency, maximumFractionDigits: 0 }).replace(/[\d.,\s]/g, "");
  return `${sym}${v >= 10000 ? `${+(v / 1000).toFixed(1)}K` : formatNum(v, 0)}`;
}

// A column with a 4px rounded top and a square foot on the baseline.
function demoBarPath(x, y, w, h) {
  if (h <= 0) return "";
  const r = Math.min(4, h, w / 2);
  return `M${x},${y + h}V${y + r}Q${x},${y} ${x + r},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${y + h}Z`;
}

function drawDemoChart(el, metric) {
  const { cells, currency } = _demo;
  const width = Math.max(280, el.clientWidth || 480), height = 240;
  const m = { top: 12, right: 8, bottom: 28, left: metric === "cac" ? 52 : 40 };
  const plotW = width - m.left - m.right, plotH = height - m.top - m.bottom;

  const values = DEMO_AGES.flatMap(a => DEMO_SERIES.map(s => demoValue(cells[a][s.key], metric) ?? 0));
  const ticks = demoTicks(Math.max(...values));
  const yMax = ticks[ticks.length - 1];
  const y = v => m.top + plotH - (v / yMax) * plotH;

  const band = plotW / DEMO_AGES.length;
  const gap = 2;                                             // surface gap between the pair
  const barW = Math.min(24, (band * 0.7 - gap) / DEMO_SERIES.length);
  const groupW = barW * DEMO_SERIES.length + gap * (DEMO_SERIES.length - 1);

  const grid = ticks.map(t => `
    <line x1="${m.left}" x2="${width - m.right}" y1="${y(t)}" y2="${y(t)}" class="${t === 0 ? "demo-baseline" : "demo-gridline"}"/>
    <text x="${m.left - 8}" y="${y(t)}" class="demo-tick" text-anchor="end" dominant-baseline="middle">${demoTickLabel(t, metric, currency)}</text>`).join("");

  let marks = "", hits = "";
  DEMO_AGES.forEach((age, i) => {
    const gx = m.left + band * i + (band - groupW) / 2;
    marks += `<text x="${m.left + band * i + band / 2}" y="${height - 8}" class="demo-tick" text-anchor="middle">${age}</text>`;
    DEMO_SERIES.forEach((s, j) => {
      const cell = cells[age][s.key];
      const v = demoValue(cell, metric);
      const x = gx + j * (barW + gap);
      if (v != null && v > 0) marks += `<path d="${demoBarPath(x, y(v), barW, y(0) - y(v))}" fill="${s.color}" class="demo-bar" data-hit="${i}-${j}"/>`;
      // Hit target: the bar's whole slot, full plot height (bigger than the mark).
      hits += `<rect x="${x - gap / 2}" y="${m.top}" width="${barW + gap}" height="${plotH}" class="demo-hit" tabindex="0"
        data-hit="${i}-${j}" data-age="${age}" data-series="${j}"
        aria-label="${s.label}, ${age}: ${demoFormat(v, metric, currency)} ${metric === "cac" ? "CAC" : "purchases"}"/>`;
    });
  });

  el.innerHTML = `<svg width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" role="img"
    aria-label="${metric === "cac" ? "CAC" : "Purchases"} by age and gender">${grid}${marks}${hits}</svg>`;

  const tooltip = document.querySelector("#demo-section .demo-tooltip");
  const show = (target, evt) => {
    const s = DEMO_SERIES[+target.dataset.series];
    const age = target.dataset.age;
    const cell = cells[age][s.key];
    el.querySelectorAll(".demo-bar").forEach(b => b.classList.toggle("demo-bar-active", b.dataset.hit === target.dataset.hit));
    tooltip.replaceChildren();
    const value = document.createElement("div");
    value.className = "demo-tip-value";
    value.textContent = demoFormat(demoValue(cell, metric), metric, currency) + (metric === "cac" ? " CAC" : ` purchase${cell.purchases === 1 ? "" : "s"}`);
    const who = document.createElement("div");
    who.className = "demo-tip-who";
    const key = document.createElement("span");
    key.className = "demo-tip-key";
    key.style.background = s.color;
    who.append(key, document.createTextNode(`${s.label} · ${age}`));
    const detail = document.createElement("div");
    detail.className = "demo-tip-detail";
    detail.textContent = `${formatCurrency(cell.spend, currency)} spend · ${formatNum(cell.purchases, 0)} purchases` +
      (cell.purchases > 0 ? ` · ${formatCurrency(demoCac(cell), currency)} CAC` : " · no purchases");
    tooltip.append(value, who, detail);
    tooltip.hidden = false;
    const host = document.getElementById("demo-section").getBoundingClientRect();
    const r = target.getBoundingClientRect();
    const left = Math.min(Math.max(r.left + r.width / 2 - host.left, 90), host.width - 90);
    tooltip.style.left = `${left}px`;
    tooltip.style.top = `${(evt?.clientY ?? r.top + 40) - host.top - 12}px`;
  };
  const hide = () => {
    tooltip.hidden = true;
    el.querySelectorAll(".demo-bar-active").forEach(b => b.classList.remove("demo-bar-active"));
  };
  el.querySelectorAll(".demo-hit").forEach(h => {
    h.addEventListener("pointermove", e => show(h, e));
    h.addEventListener("pointerleave", hide);
    h.addEventListener("focus", () => show(h));
    h.addEventListener("blur", hide);
  });
}

function demoTableHtml() {
  const { cells, other, currency } = _demo;
  const head = `<tr><th>Age</th>${DEMO_SERIES.map(s =>
    `<th class="th-num">${s.label} purchases</th><th class="th-num">${s.label} spend</th><th class="th-num">${s.label} CAC</th>`).join("")}</tr>`;
  const row = (label, bySeries) => `<tr><td>${label}</td>${bySeries.map(c =>
    `<td class="td-num">${formatNum(c.purchases, 0)}</td><td class="td-num">${formatCurrency(c.spend, currency)}</td><td class="td-num">${demoFormat(demoCac(c), "cac", currency)}</td>`).join("")}</tr>`;
  const rows = DEMO_AGES.map(a => row(a, DEMO_SERIES.map(s => cells[a][s.key]))).join("");
  const otherRow = other.spend > 0 || other.purchases > 0
    ? `<tr class="demo-table-other"><td>Unknown age or gender</td><td class="td-num">${formatNum(other.purchases, 0)}</td><td class="td-num">${formatCurrency(other.spend, currency)}</td><td class="td-num">${demoFormat(demoCac(other), "cac", currency)}</td>${"<td></td>".repeat(3 * (DEMO_SERIES.length - 1))}</tr>`
    : "";
  return `<div class="table-wrapper"><div class="table-scroll"><table class="data-table"><thead>${head}</thead><tbody>${rows}${otherRow}</tbody></table></div></div>`;
}
