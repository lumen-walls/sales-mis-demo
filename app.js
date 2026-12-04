/* Example Sales MIS preview. All figures come from fictional sample rows. */

const SAMPLE_END = "2026-12-04";
const state = {
  rows: [],
  summary: null,
  charts: {},
  sort: {
    product: { key: "revenue", dir: "desc" },
    location: { key: "revenue", dir: "desc" },
    team: { key: "revenue", dir: "desc" },
    channel: { key: "revenue", dir: "desc" },
  },
};

const $ = (id) => document.getElementById(id);

function parseCsv(text) {
  const lines = text.trim().split(/\r?\n/);
  const headers = lines[0].split(",");
  return lines.slice(1).map((line) => {
    const cols = line.split(",");
    const row = {};
    headers.forEach((h, i) => { row[h] = cols[i]; });
    row.Quantity = Number(row.Quantity);
    row.UnitPrice = Number(row["Unit Price"]);
    row.Revenue = Number(row.Revenue);
    return row;
  });
}

function inr(n, digits = 0) {
  const abs = Math.abs(Math.round(n * (digits ? 100 : 1)) / (digits ? 100 : 1));
  const [intPart, frac] = abs.toFixed(digits).split(".");
  const last3 = intPart.slice(-3);
  const head = intPart.slice(0, -3);
  const grouped = head ? head.replace(/\B(?=(\d{2})+(?!\d))/g, ",") + "," + last3 : last3;
  const body = digits ? `${grouped}.${frac}` : grouped;
  return `${n < 0 ? "-" : ""}₹${body}`;
}

function num(n) {
  return Math.round(n).toLocaleString("en-IN");
}

function isoAddDays(iso, days) {
  const d = new Date(iso + "T00:00:00");
  d.setDate(d.getDate() + days);
  return d.toISOString().slice(0, 10);
}

function mondayOf(iso) {
  const d = new Date(iso + "T00:00:00");
  const day = (d.getDay() + 6) % 7; // Mon=0
  d.setDate(d.getDate() - day);
  return d.toISOString().slice(0, 10);
}

function periodBounds() {
  const end = SAMPLE_END;
  const mode = $("period").value;
  if (mode === "all") return { start: "2026-10-19", end };
  return { start: isoAddDays(end, 1 - Number(mode)), end };
}

function previousBounds(start, end) {
  const len = (new Date(end) - new Date(start)) / 86400000 + 1;
  const prevEnd = isoAddDays(start, -1);
  const prevStart = isoAddDays(prevEnd, 1 - len);
  return { start: prevStart, end: prevEnd };
}

function applyFilters(rows, start, end) {
  const loc = $("location").value;
  const team = $("team").value;
  const channel = $("channel").value;
  return rows.filter((r) => {
    if (r.Date < start || r.Date > end) return false;
    if (loc !== "all" && r.Location !== loc) return false;
    if (team !== "all" && r["Team Member"] !== team) return false;
    if (channel !== "all" && r.Channel !== channel) return false;
    return true;
  });
}

function totals(rows) {
  const revenue = rows.reduce((s, r) => s + r.Revenue, 0);
  const orders = rows.length;
  const units = rows.reduce((s, r) => s + r.Quantity, 0);
  return { revenue, orders, units, aov: orders ? revenue / orders : 0 };
}

function delta(cur, prev) {
  if (!prev) return { cls: "flat", text: "No prior period in the sample" };
  const chg = cur / prev - 1;
  const cls = chg > 0.005 ? "up" : chg < -0.005 ? "down" : "flat";
  const sign = chg >= 0 ? "+" : "";
  return { cls, text: `${sign}${(chg * 100).toFixed(1)}% vs previous period` };
}

function card(el, title, value, hint, cls) {
  el.innerHTML = `<h2>${title}</h2><div class="metric">${value}</div><span class="delta ${cls}">${hint}</span>`;
}

function groupSum(rows, key) {
  const map = new Map();
  rows.forEach((r) => {
    const k = r[key];
    const cur = map.get(k) || { name: k, revenue: 0, orders: 0, units: 0 };
    cur.revenue += r.Revenue;
    cur.orders += 1;
    cur.units += r.Quantity;
    map.set(k, cur);
  });
  return [...map.values()].map((v) => ({ ...v, aov: v.orders ? v.revenue / v.orders : 0 }));
}

function renderTable(containerId, rows, sortKey) {
  const sort = state.sort[sortKey];
  const list = rows.slice().sort((a, b) => {
    const dir = sort.dir === "asc" ? 1 : -1;
    const va = a[sort.key];
    const vb = b[sort.key];
    if (typeof va === "string") return va.localeCompare(vb) * dir;
    return (va - vb) * dir;
  });
  const totalRev = list.reduce((s, r) => s + r.revenue, 0);
  const headers = [
    ["name", "Name", "left"],
    ["revenue", "Revenue", ""],
    ["orders", "Orders", ""],
    ["units", "Units", ""],
    ["share", "Share", ""],
    ["aov", "AOV", ""],
  ];
  const head = headers.map(([key, label, cls]) => `<th data-key="${key}" class="${cls}">${label}</th>`).join("");
  const body = list.map((r) => {
    const share = totalRev ? r.revenue / totalRev : 0;
    return `<tr>
      <td class="left">${r.name}</td>
      <td>${inr(r.revenue)}</td>
      <td>${num(r.orders)}</td>
      <td>${num(r.units)}</td>
      <td>${(share * 100).toFixed(1)}%</td>
      <td>${inr(r.aov)}</td>
    </tr>`;
  }).join("");
  const wrap = document.getElementById(containerId);
  wrap.innerHTML = `<table class="staff"><thead><tr>${head}</tr></thead><tbody>${body}</tbody></table>`;
  wrap.querySelectorAll("th").forEach((th) => {
    th.addEventListener("click", () => {
      const key = th.dataset.key === "share" ? "revenue" : th.dataset.key;
      if (state.sort[sortKey].key === key) state.sort[sortKey].dir = state.sort[sortKey].dir === "desc" ? "asc" : "desc";
      else {
        state.sort[sortKey].key = key;
        state.sort[sortKey].dir = key === "name" ? "asc" : "desc";
      }
      renderTable(containerId, rows, sortKey);
    });
  });
}

function fillSelect(id, values) {
  const el = $(id);
  const current = el.value;
  el.querySelectorAll("option:not([value=all])").forEach((o) => o.remove());
  values.forEach((v) => {
    const opt = document.createElement("option");
    opt.value = v;
    opt.textContent = v;
    el.appendChild(opt);
  });
  if ([...el.options].some((o) => o.value === current)) el.value = current;
}

function destroyChart(name) {
  if (state.charts[name]) {
    state.charts[name].destroy();
    state.charts[name] = null;
  }
}

function baseChartOptions() {
  return {
    responsive: true,
    maintainAspectRatio: false,
    plugins: { legend: { display: false } },
    scales: {
      x: { ticks: { color: "#6b6258", maxRotation: 0, autoSkip: true, maxTicksLimit: 8 }, grid: { color: "#ece6da" } },
      y: { ticks: { color: "#6b6258", callback: (v) => inr(v) }, grid: { color: "#ece6da" } },
    },
  };
}

function renderCharts(current) {
  const byDay = groupSum(current, "Date").sort((a, b) => a.name.localeCompare(b.name));
  const weekMap = new Map();
  current.forEach((r) => {
    const w = mondayOf(r.Date);
    const cur = weekMap.get(w) || { name: w, revenue: 0 };
    cur.revenue += r.Revenue;
    weekMap.set(w, cur);
  });
  const byWeek = [...weekMap.values()].sort((a, b) => a.name.localeCompare(b.name));
  const byCat = groupSum(current, "Category").sort((a, b) => b.revenue - a.revenue);

  destroyChart("daily");
  state.charts.daily = new Chart($("daily-chart"), {
    type: "line",
    data: {
      labels: byDay.map((d) => d.name.slice(5)),
      datasets: [{
        data: byDay.map((d) => d.revenue),
        borderColor: "#0f6f62",
        backgroundColor: "rgba(15, 111, 98, 0.12)",
        fill: true,
        tension: 0.25,
        pointRadius: 0,
        borderWidth: 2,
      }],
    },
    options: baseChartOptions(),
  });

  destroyChart("weekly");
  state.charts.weekly = new Chart($("weekly-chart"), {
    type: "bar",
    data: {
      labels: byWeek.map((d) => d.name),
      datasets: [{ data: byWeek.map((d) => d.revenue), backgroundColor: "#173644", borderRadius: 4 }],
    },
    options: baseChartOptions(),
  });

  destroyChart("mix");
  state.charts.mix = new Chart($("mix-chart"), {
    type: "bar",
    data: {
      labels: byCat.map((d) => d.name),
      datasets: [{ data: byCat.map((d) => d.revenue), backgroundColor: ["#173644", "#0f6f62", "#c7962c", "#6b6258"] }],
    },
    options: { ...baseChartOptions(), indexAxis: "y" },
  });
}

function renderInsights() {
  const paras = (state.summary && state.summary.insights) || [];
  $("insights").innerHTML = paras.map((p) => `<p>${p}</p>`).join("");
}

function render() {
  if (!state.rows.length) return;
  const { start, end } = periodBounds();
  const current = applyFilters(state.rows, start, end);
  const prev = applyFilters(state.rows, previousBounds(start, end).start, previousBounds(start, end).end);
  const curT = totals(current);
  const prevT = totals(prev);
  const dRev = delta(curT.revenue, prevT.revenue);
  const dOrd = delta(curT.orders, prevT.orders);
  const dUnits = delta(curT.units, prevT.units);
  const dAov = delta(curT.aov, prevT.aov);
  card($("kpi-revenue"), "Total revenue", inr(curT.revenue), dRev.text, dRev.cls);
  card($("kpi-orders"), "Orders", num(curT.orders), dOrd.text, dOrd.cls);
  card($("kpi-units"), "Units sold", num(curT.units), dUnits.text, dUnits.cls);
  card($("kpi-aov"), "Average order value", inr(curT.aov), dAov.text, dAov.cls);
  $("status").textContent = `${num(current.length)} example orders from ${start} to ${end}. Use the filters to slice the same sample.`;
  renderCharts(current);
  renderTable("tbl-product", groupSum(current, "Product"), "product");
  renderTable("tbl-location", groupSum(current, "Location"), "location");
  renderTable("tbl-team", groupSum(current, "Team Member"), "team");
  renderTable("tbl-channel", groupSum(current, "Channel"), "channel");
}

async function init() {
  try {
    const [csvRes, sumRes] = await Promise.all([
      fetch("data/sales.csv"),
      fetch("data/summary.json"),
    ]);
    if (!csvRes.ok) throw new Error(`sales.csv ${csvRes.status}`);
    state.rows = parseCsv(await csvRes.text());
    if (sumRes.ok) state.summary = await sumRes.json();
    fillSelect("location", [...new Set(state.rows.map((r) => r.Location))].sort());
    fillSelect("team", [...new Set(state.rows.map((r) => r["Team Member"]))].sort());
    fillSelect("channel", [...new Set(state.rows.map((r) => r.Channel))].sort());
    ["period", "location", "team", "channel"].forEach((id) => $(id).addEventListener("change", render));
    renderInsights();
    render();
  } catch (err) {
    $("status").textContent = "Could not load the example data file. Serve this folder over HTTP and retry.";
    $("status").classList.add("error");
    console.error(err);
  }
}

init();
