/* ===================================================================
   Kallibr Facility Scorecard generator
   Reads the weekly single-site .xlsx (data block A1:G87), renders the
   agreed A4-landscape scorecard, prints via the browser dialog.
   Fully client-side: nothing is uploaded or stored.
   =================================================================== */

"use strict";

/* ---------------- helpers ---------------- */

// Placeholder values that mean "no data": show a grey dash, never invent data.
function isBlank(v) {
  if (v === null || v === undefined) return true;
  const s = String(v).trim();
  return s === "" || s === "-" || s === "–" || s.toLowerCase() === "#text here";
}

function num(v) {
  if (isBlank(v)) return null;
  const n = typeof v === "number" ? v : parseFloat(String(v).replace(/[$,\s]/g, ""));
  return Number.isFinite(n) ? n : null;
}

function money(v) {
  if (v === null) return "–";
  const sign = v < 0 ? "−" : "";
  return sign + "$" + Math.round(Math.abs(v)).toLocaleString("en-AU");
}

function moneyK(v) {
  if (v === null) return "–";
  const a = Math.abs(v);
  if (a >= 1000000) return "$" + (v / 1000000).toFixed(2) + "M";
  if (a >= 1000) return "$" + (v / 1000).toFixed(1) + "k";
  return "$" + Math.round(v);
}

function pct(v) { return v === null ? "–" : Math.round(v * 100) + "%"; }

function esc(s) {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

// Course names arrive UPPERCASE from aXc; make them read naturally.
function titleCase(s) {
  s = String(s).trim();
  if (s !== s.toUpperCase() || !/[A-Z]/.test(s)) return s; // already mixed case
  return s.toLowerCase().replace(/(^|[\s\-—(\/&+])([a-z])/g, (m, p, c) => p + c.toUpperCase())
          .replace(/\b(Dg|Rb|Lf|Wp|C6|Cb|Hp|Ri|Cn|Co|Cv|Iv|Ewp|Ewpa|Cpr|Voc|Bsb|Esv|Vic|Nsw|Apa|Pio|Gta|Tfnsw|Csi01c|Ba)\b/g,
                   m => m.toUpperCase());
}

// Dictionary lookup: normalised exact match, falls back to the full name.
const unknownCourses = new Set();
function shortName(name) {
  const key = String(name).toUpperCase().replace(/\s+/g, " ").trim();
  if (COURSE_SHORT_NAMES[key]) return COURSE_SHORT_NAMES[key];
  unknownCourses.add(String(name).trim());
  return titleCase(name);
}

/* colour rules (agreed):
   utilisation rings: >=75% green, 60-74.9% amber, <60% red
   budget gauge: >=90 green, 80-89.9 yellow-green, 60-79.9 amber, <60 red */
function utilColour(u) { return u >= 0.75 ? "#1e8e3e" : u >= 0.60 ? "#f5a623" : "#c5221f"; }
function gaugeColour(p) { return p >= 0.90 ? "#1e8e3e" : p >= 0.80 ? "#7cb342" : p >= 0.60 ? "#f5a623" : "#c5221f"; }

/* ---------------- SVG builders ---------------- */

const RING_C = 175.9;   // 2*pi*28
const GAUGE_C = 125.7;  // pi*40
const DONUT_C = 188.5;  // 2*pi*30

function ringSVG(util, colour, track) {
  track = track || "#edf1f6";
  if (util === null) {
    return `<svg viewBox="0 0 72 72"><circle cx="36" cy="36" r="28" fill="none" stroke="${track}" stroke-width="7"/>` +
           `<text x="36" y="41" text-anchor="middle" class="rblank">–</text></svg>`;
  }
  const dash = (Math.max(0, Math.min(1, util)) * RING_C).toFixed(1);
  return `<svg viewBox="0 0 72 72"><circle cx="36" cy="36" r="28" fill="none" stroke="${track}" stroke-width="7"/>` +
         `<circle cx="36" cy="36" r="28" fill="none" stroke="${colour}" stroke-width="7" stroke-linecap="round" ` +
         `stroke-dasharray="${dash} ${RING_C}" transform="rotate(-90 36 36)"/>` +
         `<text x="36" y="40" text-anchor="middle" class="rlabel">${pct(util)}</text></svg>`;
}

function gaugeSVG(p) {
  const dash = (Math.max(0, Math.min(1, p)) * GAUGE_C).toFixed(1);
  return `<svg viewBox="0 0 100 62">` +
         `<path d="M10 52 A40 40 0 0 1 90 52" fill="none" stroke="#edf1f6" stroke-width="10" stroke-linecap="round"/>` +
         `<path d="M10 52 A40 40 0 0 1 90 52" fill="none" stroke="${gaugeColour(p)}" stroke-width="10" stroke-linecap="round" stroke-dasharray="${dash} ${GAUGE_C}"/>` +
         `<text x="50" y="44" text-anchor="middle" class="gv">${(p * 100).toFixed(1)}%</text>` +
         `<text x="50" y="55" text-anchor="middle" class="gl">OF BUDGET TARGET</text></svg>`;
}

function donutSVG(pub, priv) {
  const total = pub + priv;
  const d1 = (pub / total * DONUT_C).toFixed(1);
  const d2 = (priv / total * DONUT_C).toFixed(1);
  return `<svg viewBox="0 0 72 72">` +
         `<circle cx="36" cy="36" r="30" fill="none" stroke="#f5a623" stroke-width="11" stroke-dasharray="${d1} ${DONUT_C}" transform="rotate(-90 36 36)"/>` +
         `<circle cx="36" cy="36" r="30" fill="none" stroke="#2c6fb3" stroke-width="11" stroke-dasharray="${d2} ${DONUT_C}" stroke-dashoffset="-${d1}" transform="rotate(-90 36 36)"/>` +
         `<text x="36" y="34" text-anchor="middle" style="font-size:11px;font-weight:700;fill:#101c30">${moneyK(total)}</text>` +
         `<text x="36" y="44" text-anchor="middle" style="font-size:6px;fill:#6b7a90">TOTAL</text></svg>`;
}

/* ---------------- workbook parsing ---------------- */

// Fixed row/column offsets within a site block (0-based, relative to the
// block's first column). Single-site files: block starts at column 0 (A1:G87).
const MAP = {
  site:        { r: 0,  c: 0 },
  mtdRevenue:  { r: 3,  c: 3 },
  budget:      { r: 4,  c: 3 },
  top5First:   8,   // rows 9-13 -> r 8..12: name c2, revenue c3, util c4, spots c5
  under50First: 16, // rows 17.. : name c2, util c3, until blank (max -> row 36)
  under50Last:  35,
  custFirst:   38,  // rows 39-43: name c2, revenue c3
  pubBookings: { r: 46, c: 3 },
  privBookings:{ r: 47, c: 3 },
  cancelCharge:{ r: 52, c: 3 },
  cancelNot:   { r: 53, c: 3 },
  quotesCreated:{ r: 57, c: 3 },
  quotesOpen:  { r: 58, c: 3 },
  quotes30:    { r: 59, c: 3 },
  quotes60Lbl: { r: 60, c: 2 },
  quotes60:    { r: 60, c: 3 },
  topTrFirst:  64,  // rows 65-69: name c2, seats c3
  botTrFirst:  71,  // rows 72-76
  upskilling:  { r: 79, c: 2 },
  onboarding:  { r: 80, c: 3 },
  offboarding: { r: 81, c: 3 },
  rm:          { r: 84, c: 2 },
  unpaidCOD:   { r: 86, c: 3 },
};

function cellVal(ws, r, c) {
  const cell = ws[XLSX.utils.encode_cell({ r, c })];
  return cell ? cell.v : null;
}

// Find every "SITE: x" label in row 1 -> block column offsets.
function findSiteBlocks(ws) {
  const blocks = [];
  for (let c = 0; c < 60; c++) {
    const v = cellVal(ws, 0, c);
    if (typeof v === "string" && v.trim().toUpperCase().startsWith("SITE:")) {
      blocks.push({ offset: c, name: v.trim().replace(/^SITE:\s*/i, "") });
    }
  }
  return blocks;
}

function parseSite(ws, base) {
  const g = (m) => cellVal(ws, m.r, base + m.c);
  const data = {
    site: String(g(MAP.site) || "").replace(/^SITE:\s*/i, "").trim(),
    mtdRevenue: num(g(MAP.mtdRevenue)),
    budget: num(g(MAP.budget)),
    top5: [], under50: [], customers: [],
    pubBookings: num(g(MAP.pubBookings)),
    privBookings: num(g(MAP.privBookings)),
    cancelCharge: num(g(MAP.cancelCharge)),
    cancelNot: num(g(MAP.cancelNot)),
    quotesCreated: num(g(MAP.quotesCreated)),
    quotesOpen: num(g(MAP.quotesOpen)),
    quotes30: num(g(MAP.quotes30)),
    quotes60: null,
    topTrainers: [], botTrainers: [],
    upskilling: g(MAP.upskilling),
    onboarding: g(MAP.onboarding),
    offboarding: g(MAP.offboarding),
    rm: g(MAP.rm),
    unpaidCOD: num(g(MAP.unpaidCOD)),
  };

  // >60d pipeline row is optional — include only when labelled and valued.
  const lbl60 = g(MAP.quotes60Lbl);
  if (!isBlank(lbl60) && /60/.test(String(lbl60))) data.quotes60 = num(g(MAP.quotes60));

  for (let i = 0; i < 5; i++) {
    const name = cellVal(ws, MAP.top5First + i, base + 2);
    if (isBlank(name)) continue;
    data.top5.push({
      name: String(name).trim(),
      revenue: num(cellVal(ws, MAP.top5First + i, base + 3)),
      util: num(cellVal(ws, MAP.top5First + i, base + 4)),
      spots: num(cellVal(ws, MAP.top5First + i, base + 5)),
    });
  }

  for (let r = MAP.under50First; r <= MAP.under50Last; r++) {
    const name = cellVal(ws, r, base + 2);
    if (isBlank(name)) { if (data.under50.length) break; else continue; }
    data.under50.push({ name: String(name).trim(), util: num(cellVal(ws, r, base + 3)) });
  }

  for (let i = 0; i < 5; i++) {
    const name = cellVal(ws, MAP.custFirst + i, base + 2);
    if (isBlank(name)) continue;
    data.customers.push({ name: String(name).trim(), revenue: num(cellVal(ws, MAP.custFirst + i, base + 3)) });
  }

  for (let i = 0; i < 5; i++) {
    const n1 = cellVal(ws, MAP.topTrFirst + i, base + 2);
    if (!isBlank(n1)) data.topTrainers.push({ name: String(n1).trim(), seats: num(cellVal(ws, MAP.topTrFirst + i, base + 3)) });
    const n2 = cellVal(ws, MAP.botTrFirst + i, base + 2);
    if (!isBlank(n2)) data.botTrainers.push({ name: String(n2).trim(), seats: num(cellVal(ws, MAP.botTrFirst + i, base + 3)) });
  }

  return data;
}

/* ---------------- rendering ---------------- */

function barRow(name, value, maxValue, fillClass, formatter) {
  const w = value === null || !maxValue ? 0 : Math.max(1.5, value / maxValue * 100);
  const label = value === null ? "–" : formatter(value);
  return `<div class="hbar"><div class="nm">${esc(name)}</div>` +
         `<div class="track"><div class="fill ${fillClass}" style="width:${w.toFixed(1)}%"></div></div>` +
         `<div class="vl">${label}</div></div>`;
}

function pill(value, label, cls) {
  const empty = value === null || value === "–";
  return `<div class="pill ${empty ? "" : cls}"><div class="v${empty ? " empty" : ""}">${empty ? "–" : value}</div>` +
         `<div class="l">${esc(label)}</div></div>`;
}

function fmtDates(dateStr) {
  const d = dateStr ? new Date(dateStr + "T00:00:00") : new Date();
  const days = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
  const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  const monthsFull = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  return {
    reporting: `${days[d.getDay()]} ${d.getDate()} ${months[d.getMonth()]} ${d.getFullYear()}`,
    period: `${monthsFull[d.getMonth()]} ${d.getFullYear()} (MTD)`,
    iso: d.toISOString().slice(0, 10),
  };
}

function render(data, dateStr) {
  const dt = fmtDates(dateStr);
  const budgetPct = (data.mtdRevenue !== null && data.budget) ? data.mtdRevenue / data.budget : null;
  const variance = (data.mtdRevenue !== null && data.budget !== null) ? data.mtdRevenue - data.budget : null;

  /* --- column 1: revenue & pipeline --- */
  const gaugeCard = `
    <div class="card">
      <h3>Budget Achievement <span class="tag">month to date</span></h3>
      <div class="gauge-big">
        ${budgetPct !== null ? gaugeSVG(budgetPct) : '<div class="emptydash" style="width:130px">–</div>'}
        <div class="side">
          <div class="row"><span>MTD Revenue</span><b>${money(data.mtdRevenue)}</b></div>
          <div class="row"><span>Budget</span><b>${money(data.budget)}</b></div>
          <div class="row"><span>Variance</span><b class="${variance !== null && variance < 0 ? "down" : "up"}">${money(variance)}</b></div>
        </div>
      </div>
    </div>`;

  const top5Rows = data.top5.map((c, i) =>
    `<tr><td class="rank">${i + 1}</td><td>${esc(titleCase(c.name))}</td>` +
    `<td class="num">${money(c.revenue)}</td>` +
    (c.spots === null ? `<td class="blank">–</td>` : `<td class="num">${c.spots < 0 ? "−" + Math.abs(c.spots) : c.spots}</td>`) +
    `</tr>`).join("");
  const top5Rings = data.top5.map(c =>
    `<div class="ring">${ringSVG(c.util, c.util === null ? null : utilColour(c.util))}` +
    `<div class="cap">${esc(shortName(c.name))}</div></div>`).join("");
  const top5Card = `
    <div class="card">
      <h3>Revenue per Course — Top 5 <span class="tag">$ · utilisation · spots left</span></h3>
      <table>
        <thead><tr><th></th><th></th><th>Revenue</th><th>Spots left</th></tr></thead>
        <tbody>${top5Rows}</tbody>
      </table>
      <div class="rings" style="margin-top:6px">${top5Rings}</div>
    </div>`;

  const pipeVals = [data.quotesOpen, data.quotes30, data.quotes60, data.quotesCreated].filter(v => v !== null);
  const pipeMax = pipeVals.length ? Math.max(...pipeVals) : 0;
  let pipeBars = barRow("Total open quotes", data.quotesOpen, pipeMax, "b", moneyK) +
                 barRow("Inactive > 30 days", data.quotes30, pipeMax, "r", moneyK);
  if (data.quotes60 !== null) pipeBars += barRow("Inactive > 60 days", data.quotes60, pipeMax, "r2", moneyK);
  pipeBars += barRow("Created this month", data.quotesCreated, pipeMax, "g", moneyK);
  const pipeCard = `<div class="card"><h3>Pipeline <span class="tag">quote value</span></h3>${pipeBars}</div>`;

  /* --- column 2: customers & utilisation --- */
  const hasSplit = data.pubBookings !== null && data.privBookings !== null && (data.pubBookings + data.privBookings) > 0;
  const total = hasSplit ? data.pubBookings + data.privBookings : 0;
  const splitCard = `
    <div class="card">
      <h3>Booking Split <span class="tag">this month</span></h3>
      ${hasSplit ? `<div class="donut">${donutSVG(data.pubBookings, data.privBookings)}
        <div class="legend">
          <div class="li"><span class="sw" style="background:#f5a623"></span><span class="nm">Public bookings</span><span class="vl">${money(data.pubBookings)} · ${Math.round(data.pubBookings / total * 100)}%</span></div>
          <div class="li"><span class="sw" style="background:#2c6fb3"></span><span class="nm">Private bookings</span><span class="vl">${money(data.privBookings)} · ${Math.round(data.privBookings / total * 100)}%</span></div>
        </div></div>` : `<div class="emptydash">–</div>`}
    </div>`;

  const custRows = data.customers.map((c, i) =>
    `<tr><td class="rank">${i + 1}</td><td>${esc(c.name)}</td><td class="num">${money(c.revenue)}</td></tr>`).join("");
  const custCard = `
    <div class="card">
      <h3>Top 5 Customers <span class="tag">revenue</span></h3>
      ${custRows ? `<table><tbody>${custRows}</tbody></table>` : `<div class="emptydash">–</div>`}
    </div>`;

  const u50Rings = data.under50.map(c =>
    `<div class="ring">${ringSVG(c.util, "#c5221f", "#f7e2e1")}` +
    `<div class="cap">${esc(shortName(c.name))}</div></div>`).join("");
  const u50Card = `
    <div class="card">
      <h3>Public Courses — Utilisation &lt; 50% <span class="tag">needs attention</span></h3>
      ${data.under50.length ? `<div class="rings uwrap">${u50Rings}</div>` : `<div class="emptydash">–</div>`}
    </div>`;

  const cancelCard = `
    <div class="card">
      <h3>Cancellations &amp; Debtors <span class="tag">this month / week</span></h3>
      <div class="pills">
        ${pill(data.cancelCharge === null ? null : money(data.cancelCharge), "Chargeable < 7d", "bad")}
        ${pill(data.cancelNot === null ? null : money(data.cancelNot), "Not Chargeable", "warn")}
        ${pill(data.unpaidCOD === null ? null : money(data.unpaidCOD), "Unpaid COD (wk)", "bad")}
      </div>
    </div>`;

  /* --- column 3: trainers & people --- */
  const trMax1 = Math.max(...data.topTrainers.map(t => t.seats ?? 0), 0);
  const trMax2 = Math.max(...data.botTrainers.map(t => t.seats ?? 0), 0);
  const topTrCard = `
    <div class="card">
      <h3>Top ${data.topTrainers.length || 5} Trainer Utilisation <span class="tag">number of seats</span></h3>
      ${data.topTrainers.length ? data.topTrainers.map(t => barRow(t.name, t.seats, trMax1, "navy", v => String(v))).join("") : `<div class="emptydash">–</div>`}
    </div>`;
  const botTrCard = `
    <div class="card">
      <h3>Bottom ${data.botTrainers.length || 5} Trainer Utilisation <span class="tag">number of seats</span></h3>
      ${data.botTrainers.length ? data.botTrainers.map(t => barRow(t.name, t.seats, trMax2, "r", v => String(v))).join("") : `<div class="emptydash">–</div>`}
    </div>`;

  // workforce: numeric -> pill number; free text -> note line; blank -> dash
  const wfPill = (v, label) => {
    if (isBlank(v)) return pill(null, label, "");
    const n = num(v);
    return pill(n !== null ? String(n) : "✱", label, "good");
  };
  const wfNotes = [];
  [[data.onboarding, "Onboarding"], [data.offboarding, "Offboarding"], [data.upskilling, "Upskilling"]].forEach(([v, l]) => {
    if (!isBlank(v) && num(v) === null) wfNotes.push(`<b>${l}:</b> ${esc(String(v).trim())}`);
  });
  const wfCard = `
    <div class="card">
      <h3>Workforce Activity <span class="tag">this month</span></h3>
      <div class="pills">
        ${wfPill(data.onboarding, "Onboarding")}
        ${wfPill(data.offboarding, "Offboarding")}
        ${wfPill(data.upskilling, "Upskilling")}
      </div>
      ${wfNotes.length ? `<div class="note" style="margin-top:5px">${wfNotes.join("<br>")}</div>` : ""}
    </div>`;

  const rmCard = `
    <div class="card">
      <h3>R&amp;M <span class="tag">repairs &amp; maintenance</span></h3>
      <div class="note">${isBlank(data.rm) ? `<span class="blankline">—</span>` : esc(String(data.rm).trim()) + "."}</div>
    </div>`;

  /* --- assemble --- */
  document.getElementById("report").innerHTML = `
    <div class="hdr">
      <div class="brand"><img class="logo-img" src="${LOGO_DATAURI}" alt="Kallibr Training"><div class="sub">Facility Scorecard</div></div>
      <div class="meta">
        <div><div class="lbl">Site</div><div class="val">${esc(data.site)}</div></div>
        <div><div class="lbl">Period</div><div class="val">${dt.period}</div></div>
        <div><div class="lbl">Reporting Date</div><div class="val">${dt.reporting}</div></div>
      </div>
    </div>
    <div class="cols">
      <div class="col"><div class="colhead">Revenue &amp; Pipeline</div>${gaugeCard}${top5Card}${pipeCard}</div>
      <div class="col"><div class="colhead">Customers &amp; Utilisation</div>${splitCard}${custCard}${u50Card}${cancelCard}</div>
      <div class="col"><div class="colhead">Trainers &amp; People</div>${topTrCard}${botTrCard}${wfCard}${rmCard}</div>
    </div>`;

  document.title = `Kallibr_Scorecard_${data.site.replace(/\s+/g, "_")}_${dt.iso}`;
}

/* ---------------- app state & wiring ---------------- */

let currentData = null;

function showWarnings() {
  const el = document.getElementById("warnings");
  const items = [];
  if (unknownCourses.size) {
    items.push(`<b>Courses not found in the short-name dictionary (full name shown on the report — add them to js/courses.js):</b>` +
      `<ul>${[...unknownCourses].map(c => `<li>${esc(c)}</li>`).join("")}</ul>`);
  }
  el.innerHTML = items.join("");
  el.classList.toggle("hidden", items.length === 0);
}

function renderCurrent() {
  if (!currentData) return;
  unknownCourses.clear();
  render(currentData, document.getElementById("repdate").value);
  showWarnings();
  document.getElementById("toolbar").classList.remove("hidden");
  document.getElementById("page-wrap").classList.remove("hidden");
  document.getElementById("dropzone").classList.add("hidden");
  // once a scorecard is showing, drop the landing-only bits (they never print anyway)
  document.querySelector(".privacy")?.classList.add("hidden");
  document.getElementById("how")?.classList.add("hidden");
}

function loadArrayBuffer(buf, filename) {
  let wb;
  try { wb = XLSX.read(buf, { type: "array" }); }
  catch (e) { alert("That file could not be read as an Excel workbook.\n\n" + e.message); return; }
  const ws = wb.Sheets[wb.SheetNames[0]];
  const blocks = findSiteBlocks(ws);
  if (!blocks.length) {
    alert('No "SITE:" label found in row 1. Expected the site name in cell A1 (e.g. "SITE: Salisbury") with the data block in A1:G87.');
    return;
  }
  document.getElementById("fname").textContent = filename || "";
  const pick = document.getElementById("sitepick");
  if (blocks.length === 1) {
    pick.classList.add("hidden");
    currentData = parseSite(ws, blocks[0].offset);
    renderCurrent();
  } else {
    // master file with several site blocks: let the user choose
    const btns = document.getElementById("sitepick-buttons");
    btns.innerHTML = "";
    blocks.forEach(b => {
      const btn = document.createElement("button");
      btn.textContent = b.name;
      btn.onclick = () => { pick.classList.add("hidden"); currentData = parseSite(ws, b.offset); renderCurrent(); };
      btns.appendChild(btn);
    });
    document.getElementById("dropzone").classList.add("hidden");
    pick.classList.remove("hidden");
  }
}

function handleFile(file) {
  const reader = new FileReader();
  reader.onload = (e) => loadArrayBuffer(new Uint8Array(e.target.result), file.name);
  reader.readAsArrayBuffer(file);
}

document.addEventListener("DOMContentLoaded", () => {
  document.getElementById("appbar-logo").src = LOGO_DATAURI;

  // fill the "how to use it" step screenshots from steps.js (base64, self-contained)
  if (typeof STEP_SHOTS !== "undefined") {
    document.querySelectorAll("img.shot[data-shot]").forEach(img => {
      const key = img.dataset.shot;
      if (STEP_SHOTS[key]) img.src = STEP_SHOTS[key];
    });
  }

  const dz = document.getElementById("dropzone");
  const fi = document.getElementById("fileinput");
  dz.addEventListener("click", () => fi.click());
  fi.addEventListener("change", () => { if (fi.files.length) handleFile(fi.files[0]); });
  dz.addEventListener("dragover", (e) => { e.preventDefault(); dz.classList.add("drag"); });
  dz.addEventListener("dragleave", () => dz.classList.remove("drag"));
  dz.addEventListener("drop", (e) => {
    e.preventDefault(); dz.classList.remove("drag");
    if (e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]);
  });

  const dateInput = document.getElementById("repdate");
  const today = new Date();
  dateInput.value = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, "0")}-${String(today.getDate()).padStart(2, "0")}`;
  dateInput.addEventListener("change", renderCurrent);

  document.getElementById("printbtn").addEventListener("click", () => window.print());
  document.getElementById("resetbtn").addEventListener("click", () => location.reload());

  // Dev/testing convenience: ?autoload=<file>&site=<n> fetches a same-origin
  // workbook and renders it (used for automated verification; harmless in prod).
  const params = new URLSearchParams(location.search);
  const auto = params.get("autoload");
  if (auto) {
    fetch(auto).then(r => r.arrayBuffer()).then(buf => {
      loadArrayBuffer(new Uint8Array(buf), auto);
      const siteIdx = parseInt(params.get("site") || "-1", 10);
      if (siteIdx >= 0) {
        const btns = document.querySelectorAll("#sitepick-buttons button");
        if (btns[siteIdx]) btns[siteIdx].click();
      }
    }).catch(err => console.error("autoload failed:", err));
  }
});

// exposed for console-driven testing
window.__loadArrayBuffer = loadArrayBuffer;
