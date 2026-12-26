// ---------- State ----------
let allRows = [];
let has = { profit: false, category: false, region: false, quantity: false };
const picked = { region: new Set(), category: new Set() };
const charts = {};
const $ = id => document.getElementById(id);

// ---------- Helpers ----------
const inr = n => "₹" + Math.round(n).toLocaleString("en-IN");
const short = n => {
  const a = Math.abs(n);
  if (a >= 1e7) return "₹" + (n / 1e7).toFixed(2) + " Cr";
  if (a >= 1e5) return "₹" + (n / 1e5).toFixed(2) + " L";
  return inr(n);
};
const esc = s => String(s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const sum = (rows, key) => rows.reduce((t, r) => t + r[key], 0);

function groupBy(rows, key) {
  const map = new Map();
  for (const r of rows) {
    const g = map.get(r[key]) || { name: r[key], revenue: 0, profit: 0, units: 0, orders: new Set() };
    g.revenue += r.revenue;
    g.profit += r.profit;
    g.units += r.quantity;
    g.orders.add(r.order);
    map.set(r[key], g);
  }
  return [...map.values()];
}

// ---------- Data cleaning ----------
// Column names accepted for each field (case, spaces and underscores are ignored)
const ALIASES = {
  order: ["orderid", "invoiceno", "invoiceid", "order"],
  date: ["date", "orderdate", "saledate", "invoicedate"],
  product: ["product", "productname", "item", "itemname"],
  category: ["category", "productcategory"],
  region: ["region", "zone", "state", "city"],
  quantity: ["quantity", "qty", "units", "unitssold"],
  price: ["unitprice", "price", "rate"],
  revenue: ["revenue", "sales", "amount", "totalsales", "total"],
  cost: ["cost", "totalcost"],
  profit: ["profit"],
};

// Accepts Excel serial numbers, YYYY-MM-DD and DD-MM-YYYY / DD/MM/YYYY
function toDate(v) {
  let y, m, d, p;
  if (typeof v === "number") {
    if (v < 20000 || v > 80000) return null;
    return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
  }
  const s = String(v ?? "").trim();
  if ((p = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/))) [, y, m, d] = p;
  else if ((p = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/))) [, d, m, y] = p;
  else return null;
  const date = new Date(Date.UTC(+y, m - 1, +d));
  if (date.getUTCMonth() !== m - 1) return null; // rejects 31-02 etc.
  return date.toISOString().slice(0, 10);
}

const toNumber = v => {
  const s = String(v ?? "").replace(/[₹$,\s]/g, "");
  return s === "" ? NaN : Number(s);
};

function cleanRows(raw) {
  if (!raw.length) throw new Error("The file has no data rows.");
  const headers = Object.keys(raw[0]);
  const col = {};
  for (const [field, names] of Object.entries(ALIASES)) {
    for (const name of names) {
      const found = headers.find(h => h.toLowerCase().replace(/[\s_]/g, "") === name);
      if (found) { col[field] = found; break; }
    }
  }
  if (!col.date || !col.product || !(col.revenue || (col.quantity && col.price)))
    throw new Error("Needed columns: Date, Product, and Revenue (or Quantity + Unit Price).");

  const rows = [];
  raw.forEach((r, i) => {
    const date = toDate(r[col.date]);
    const product = String(r[col.product] ?? "").trim();
    const quantity = col.quantity ? toNumber(r[col.quantity]) : 0;
    const revenue = col.revenue ? toNumber(r[col.revenue]) : quantity * toNumber(r[col.price]);
    const cost = col.cost ? toNumber(r[col.cost]) : NaN;
    const profit = col.profit ? toNumber(r[col.profit]) : revenue - cost;
    if (!date || !product || !Number.isFinite(revenue)) return; // skip bad rows
    rows.push({
      order: col.order ? r[col.order] : i,
      date, product, revenue,
      month: date.slice(0, 7),
      category: (col.category && String(r[col.category] ?? "").trim()) || "Unknown",
      region: (col.region && String(r[col.region] ?? "").trim()) || "Unknown",
      quantity: quantity || 0,
      profit: Number.isFinite(profit) ? profit : 0,
    });
  });
  if (!rows.length) throw new Error("No valid rows found. Check the date and revenue values.");
  has = {
    profit: !!(col.profit || col.cost),
    category: !!col.category, region: !!col.region, quantity: !!col.quantity,
  };
  return { rows, skipped: raw.length - rows.length };
}

// ---------- Import ----------
function load(raw, label) {
  const { rows, skipped } = cleanRows(raw);
  allRows = rows;
  $("source").textContent = `${label} · ${rows.length.toLocaleString("en-IN")} rows` + (skipped ? ` · ${skipped} invalid rows skipped` : "");
  $("message").hidden = true;
  const products = [...new Set(rows.map(r => r.product))].sort();
  $("product").innerHTML = '<option value="">All products</option>' +
    products.map(p => `<option value="${esc(p)}">${esc(p)}</option>`).join("");
  reset();
}

async function readDatabase(file) {
  const SQL = await initSqlJs();
  const db = new SQL.Database(new Uint8Array(await file.arrayBuffer()));
  try {
    const found = db.exec("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'");
    if (!found.length) throw new Error("No tables in this database.");
    const names = found[0].values.map(v => v[0]);
    const table = names.find(n => n.toLowerCase() === "sales") || names[0];
    const stmt = db.prepare(`SELECT * FROM "${table.replace(/"/g, '""')}"`);
    const rows = [];
    while (stmt.step()) rows.push(stmt.getAsObject());
    stmt.free();
    return rows;
  } finally {
    db.close();
  }
}

async function readSheet(file) {
  // CSV is read as plain text so that DD-MM-YYYY dates are not read the US way
  const book = /\.csv$/i.test(file.name)
    ? XLSX.read(await file.text(), { type: "string", raw: true })
    : XLSX.read(await file.arrayBuffer(), { type: "array" });
  return XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { defval: "" });
}

$("file").addEventListener("change", async e => {
  const file = e.target.files[0];
  if (!file) return;
  try {
    const isDb = /\.(db|sqlite3?)$/i.test(file.name);
    load(isDb ? await readDatabase(file) : await readSheet(file), file.name);
  } catch (err) {
    $("message").textContent = "Import failed: " + err.message;
    $("message").hidden = false;
  }
  e.target.value = "";
});

// ---------- Filters and slicers ----------
function filtered() {
  const from = $("from").value, to = $("to").value, product = $("product").value;
  return allRows.filter(r =>
    (!from || r.date >= from) && (!to || r.date <= to) &&
    (!product || r.product === product) &&
    (!picked.region.size || picked.region.has(r.region)) &&
    (!picked.category.size || picked.category.has(r.category)));
}

function toggle(type, value) {
  picked[type].has(value) ? picked[type].delete(value) : picked[type].add(value);
  render();
}

function drawSlicer(type) {
  const box = $(type + "Slicer");
  box.innerHTML = "";
  [...new Set(allRows.map(r => r[type]))].sort().forEach(value => {
    const b = document.createElement("button");
    b.className = "chip" + (picked[type].has(value) ? " on" : "");
    b.textContent = value;
    b.onclick = () => toggle(type, value);
    box.appendChild(b);
  });
}

function reset() {
  $("from").value = $("to").value = $("product").value = "";
  picked.region.clear();
  picked.category.clear();
  render();
}

// ---------- KPIs, charts, insights ----------
const COLORS = ["#2563eb", "#16a34a", "#f59e0b", "#dc2626", "#7c3aed", "#0891b2", "#db2777", "#65a30d"];

function draw(id, type, labels, data, options = {}, onPick) {
  charts[id]?.destroy();
  const round = type === "doughnut";
  charts[id] = new Chart($(id), {
    type,
    data: {
      labels,
      datasets: [{
        label: "Revenue", data,
        backgroundColor: round ? COLORS : type === "line" ? "#2563eb22" : "#2563eb",
        borderColor: round ? "#fff" : "#2563eb",
        fill: type === "line", tension: 0.3,
      }],
    },
    options: {
      maintainAspectRatio: false,
      animation: false,
      plugins: {
        legend: { display: round, position: "right" },
        tooltip: { callbacks: { label: c => " " + inr(c.raw) } },
      },
      scales: round ? {} : {
        [options.indexAxis === "y" ? "x" : "y"]: { beginAtZero: true, ticks: { callback: v => short(v) } },
      },
      onClick: (_, hit) => { if (hit.length && onPick) onPick(labels[hit[0].index]); },
      ...options,
    },
  });
}

// Every month between the first and last one, so that empty months show as zero
function monthly(rows) {
  const totals = new Map(groupBy(rows, "month").map(g => [g.name, g.revenue]));
  const keys = [...totals.keys()].sort();
  const out = [];
  if (!keys.length) return out;
  let [y, m] = keys[0].split("-").map(Number);
  for (let key = keys[0]; key <= keys[keys.length - 1]; ) {
    out.push({ name: key, revenue: totals.get(key) || 0 });
    if (++m > 12) { m = 1; y++; }
    key = `${y}-${String(m).padStart(2, "0")}`;
  }
  return out;
}

const monthName = key => new Date(key + "-01T00:00:00Z")
  .toLocaleString("en-IN", { month: "short", year: "numeric", timeZone: "UTC" });

function render() {
  const rows = filtered();
  const revenue = sum(rows, "revenue");
  const profit = sum(rows, "profit");
  const orders = new Set(rows.map(r => r.order)).size;
  const months = monthly(rows);
  const last = months.at(-1), prev = months.at(-2);
  const growth = prev && prev.revenue ? (last.revenue - prev.revenue) / prev.revenue * 100 : null;
  const percent = n => (n >= 0 ? "+" : "") + n.toFixed(1) + "%";

  const kpis = [
    ["Total revenue", short(revenue), inr(revenue)],
    ["Total sales (orders)", orders.toLocaleString("en-IN"), "unique orders"],
    ["Units sold", has.quantity ? sum(rows, "quantity").toLocaleString("en-IN") : "N/A", "items"],
    ["Average order value", orders ? inr(revenue / orders) : "N/A", "revenue ÷ orders"],
    ["Profit", has.profit ? short(profit) : "N/A", has.profit && revenue ? (profit / revenue * 100).toFixed(1) + "% margin" : "needs cost or profit column"],
    ["Month-on-month growth", growth === null ? "N/A" : percent(growth), last ? "latest month: " + monthName(last.name) : ""],
  ];
  $("kpis").innerHTML = kpis.map(([t, v, s]) => `<div class="card"><span>${t}</span><strong>${v}</strong><small>${s}</small></div>`).join("");

  drawSlicer("region");
  drawSlicer("category");

  const byRevenue = key => groupBy(rows, key).sort((a, b) => b.revenue - a.revenue);
  const products = byRevenue("product"), cats = byRevenue("category"), regions = byRevenue("region");
  const top = products.slice(0, 8);

  draw("trend", "line", months.map(m => monthName(m.name)), months.map(m => m.revenue));
  draw("top", "bar", top.map(p => p.name), top.map(p => p.revenue), { indexAxis: "y" },
    name => { $("product").value = name; render(); });
  draw("category", "doughnut", cats.map(c => c.name), cats.map(c => c.revenue), {}, v => toggle("category", v));
  draw("region", "bar", regions.map(r => r.name), regions.map(r => r.revenue), {}, v => toggle("region", v));

  const insights = [];
  if (rows.length) {
    const share = g => (revenue ? g.revenue / revenue * 100 : 0).toFixed(1) + "%";
    const best = months.reduce((a, b) => (b.revenue > a.revenue ? b : a));
    insights.push(`<b>${esc(products[0].name)}</b> is the top product, with ${share(products[0])} of revenue.`);
    if (products.length > 1) insights.push(`<b>${esc(products.at(-1).name)}</b> earns the least (${share(products.at(-1))}). Review its pricing or promotion.`);
    if (has.region && regions.length > 1) insights.push(`<b>${esc(regions[0].name)}</b> leads the regions; <b>${esc(regions.at(-1).name)}</b> is weakest and has room to grow.`);
    if (has.category) insights.push(`<b>${esc(cats[0].name)}</b> is the largest category (${share(cats[0])}).`);
    insights.push(`Best month: <b>${monthName(best.name)}</b> (${short(best.revenue)}).`);
    if (growth !== null) insights.push(`Revenue ${growth >= 0 ? "rose" : "fell"} ${Math.abs(growth).toFixed(1)}% in ${monthName(last.name)} compared with the month before.`);
    if (has.profit) {
      const rich = products.filter(p => p.revenue > 0).sort((a, b) => b.profit / b.revenue - a.profit / a.revenue)[0];
      if (rich) insights.push(`<b>${esc(rich.name)}</b> has the best margin (${(rich.profit / rich.revenue * 100).toFixed(1)}%).`);
    }
  }
  $("insights").innerHTML = insights.map(i => `<li>${i}</li>`).join("") || "<li>No data for these filters.</li>";

  $("table").innerHTML = products.map(p => `<tr><td>${esc(p.name)}</td>
    <td>${has.quantity ? p.units.toLocaleString("en-IN") : "N/A"}</td><td>${p.orders.size}</td><td>${inr(p.revenue)}</td>
    <td>${has.profit ? inr(p.profit) : "N/A"}</td>
    <td>${has.profit && p.revenue ? (p.profit / p.revenue * 100).toFixed(1) + "%" : "N/A"}</td></tr>`).join("");
}

// ---------- Export ----------
$("export").onclick = () => {
  const keys = ["order", "date", "product", "category", "region", "quantity", "revenue", "profit"];
  // Text that starts with = + - @ is prefixed so that Excel does not run it as a formula
  const cell = v => {
    let s = String(v);
    if (typeof v === "string" && /^[=+\-@]/.test(s)) s = "'" + s;
    return `"${s.replace(/"/g, '""')}"`;
  };
  const csv = [keys.join(","), ...filtered().map(r => keys.map(k => cell(r[k])).join(","))].join("\n");
  const link = document.createElement("a");
  link.href = URL.createObjectURL(new Blob(["\ufeff" + csv], { type: "text/csv" }));
  link.download = "filtered_sales.csv";
  link.click();
  URL.revokeObjectURL(link.href);
};

["from", "to", "product"].forEach(id => $(id).addEventListener("change", render));
$("reset").onclick = reset;
$("sample").onclick = () => load(SAMPLE_DATA, "Sample data (synthetic)");
load(SAMPLE_DATA, "Sample data (synthetic)");
