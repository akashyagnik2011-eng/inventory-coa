import { useState, useRef, useCallback, useMemo, useEffect } from "react";

/* ─────────────────────────────────────────────────────────────────────────────
   PDF PARSER  — column-position aware
   The stock PDF (Print-to-PDF from Excel) has columns at fixed X positions:
     Col 0  Item Name      x ≈ 0–110
     Col 1  Supplier       x ≈ 110–200
     Col 2  Age            x ≈ 200–235
     Col 3  Lot            x ≈ 235–290
     Col 4  U1 Drums       x ≈ 290–335
     Col 5  U1 Qty         x ≈ 335–385
     Col 6  U2 Drums       x ≈ 385–435
     Col 7  U2 Qty         x ≈ 435–485
     Col 8  Sum Drums      x ≈ 485–535
     Col 9  Sum Qty        x ≈ 535–612
   We group PDF text items into logical rows by Y position (±4 pt),
   then bucket each text token into the column by its X midpoint.
   Multi-row items: Item Name / Supplier carry forward from previous row.
───────────────────────────────────────────────────────────────────────────── */

// Column X boundaries (left edge of each column) — calibrated from your PDF
const COL_X = [0, 108, 196, 232, 286, 330, 382, 432, 482, 530, 620];
// Returns 0-based column index for a given x coordinate
function xToCol(x) {
  for (let i = COL_X.length - 2; i >= 0; i--) {
    if (x >= COL_X[i]) return i;
  }
  return 0;
}

async function parsePDF(file, uploadDate) {
  const lib = window.pdfjsLib;
  if (!lib) throw new Error("PDF.js not loaded");
  lib.GlobalWorkerOptions.workerSrc =
    "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";

  const buf = await file.arrayBuffer();
  const pdf = await lib.getDocument({ data: buf }).promise;

  const allRows = []; // [{y, cols: {0:"Item", 1:"Supplier", ...}}]

  for (let p = 1; p <= pdf.numPages; p++) {
    const page    = await pdf.getPage(p);
    const vp      = page.getViewport({ scale: 1 });
    const content = await page.getTextContent();

    // Flip Y so 0=top of page
    const items = content.items
      .filter(i => i.str.trim())
      .map(i => ({
        str: i.str.trim(),
        x:   i.transform[4],
        y:   vp.height - i.transform[5],   // flip
      }));

    // Group into rows by Y (±5 pt tolerance)
    const rows = [];
    items.sort((a, b) => a.y - b.y);
    for (const it of items) {
      const existing = rows.find(r => Math.abs(r.y - it.y) < 5);
      if (existing) {
        existing.items.push(it);
      } else {
        rows.push({ y: it.y, items: [it] });
      }
    }

    // Sort items within each row by X
    rows.forEach(r => r.items.sort((a, b) => a.x - b.x));

    // Map each row to column buckets
    for (const row of rows) {
      const cols = {};
      for (const it of row.items) {
        const col = xToCol(it.x);
        cols[col] = cols[col] ? cols[col] + " " + it.str : it.str;
      }
      allRows.push({ y: row.y, cols });
    }
  }

  // Sort all rows top-to-bottom
  allRows.sort((a, b) => a.y - b.y);

  // Build stock records
  const records = [];
  let curItem = "", curSupplier = "";

  for (const row of allRows) {
    const c = row.cols;

    // Skip header row and footer rows
    const rawItem = (c[0] || "").trim();
    const rawSup  = (c[1] || "").trim();
    const rawAge  = (c[2] || "").trim();
    const rawLot  = (c[3] || "").trim();
    const rawQty  = (c[9] || c[8] || c[7] || c[5] || "").trim(); // prefer rightmost total

    if (/^(item\s*name|page\s*\d|grand\s*total)/i.test(rawItem)) continue;
    if (!rawLot && !rawAge) continue;

    // Lot must look like digits/digits or letter+digits
    const lotMatch = rawLot.match(/^([A-Z]?\d{2,4}\/\d{1,3}[A-Z]?|[A-Z]\d{1,2})$/i);
    if (!lotMatch && !rawLot.match(/\d{2,}\/\d+/)) continue;
    const lot = rawLot || "";

    // Item and supplier — persist across continuation rows
    if (rawItem && !/^\d/.test(rawItem)) curItem    = rawItem;
    if (rawSup  && !/^\d/.test(rawSup))  curSupplier = rawSup;

    const age  = parseInt(rawAge) || 0;
    const qty  = parseInt((rawQty || "").replace(/,/g, "")) || 0;

    // Drums: col 8 is "Sum of Drums", fall back to col 4 or 6
    const rawDrums = (c[8] || c[4] || c[6] || "").trim();
    const drums = parseInt((rawDrums || "").replace(/,/g, "")) || 0;

    if (!curItem || !lot || qty === 0) continue;

    records.push({
      item:     curItem,
      supplier: curSupplier || "—",
      age,
      lot,
      drums,
      qty,
      date:     uploadDate,
    });
  }

  // Deduplicate by lot (keep last occurrence — latest page wins)
  const seen = new Map();
  for (const r of records) seen.set(r.lot, r);
  return Array.from(seen.values());
}

/* ─── SAMPLE DATA  (from STOCK_03_03_26.pdf) ────────────────────────────────── */
const SAMPLE = [
  {item:"Acetic Acid",          supplier:"Bansi Associates",       age:57,  lot:"1348/1",   drums:0,   qty:42,    date:"2026-03-03"},
  {item:"Acetone",              supplier:"Arya Spec",              age:85,  lot:"1301/1",   drums:1,   qty:36,    date:"2026-03-03"},
  {item:"Acetone",              supplier:"R R Innovative",         age:19,  lot:"1423/110", drums:22,  qty:3740,  date:"2026-03-03"},
  {item:"Acetone Rec",          supplier:"VCL-Rajkot",             age:223, lot:"598/7",    drums:7,   qty:1104,  date:"2026-03-03"},
  {item:"Acetone Rec",          supplier:"Om Sairam",              age:223, lot:"431/26",   drums:10,  qty:1630,  date:"2026-03-03"},
  {item:"Acetonitrile",         supplier:"Shree Ganesh Chemicals", age:1,   lot:"1443/4",   drums:4,   qty:640,   date:"2026-03-03"},
  {item:"Acetonitrile",         supplier:"Pushkar Chem",           age:4,   lot:"1435/123", drums:104, qty:16562, date:"2026-03-03"},
  {item:"Act + Cyclo",          supplier:"A S Chemicals",          age:223, lot:"236/65",   drums:2,   qty:619,   date:"2026-03-03"},
  {item:"Anisole",              supplier:"Shrinal Ind.",           age:223, lot:"289/13",   drums:1,   qty:142,   date:"2026-03-03"},
  {item:"Benzene",              supplier:"VCL-Mum",                age:223, lot:"681/121",  drums:1,   qty:102,   date:"2026-03-03"},
  {item:"Benzene",              supplier:"Khodiyar Chemicals",     age:45,  lot:"1373/31",  drums:4,   qty:725,   date:"2026-03-03"},
  {item:"Benzene",              supplier:"Vighnaharta",            age:3,   lot:"1436/3",   drums:3,   qty:528,   date:"2026-03-03"},
  {item:"Butyl Acetate",        supplier:"Kiran Chemicals",        age:35,  lot:"1389/4",   drums:2,   qty:175,   date:"2026-03-03"},
  {item:"Chloroform",           supplier:"Arya Spec",              age:85,  lot:"1299/5",   drums:1,   qty:86,    date:"2026-03-03"},
  {item:"Cyclo + Tol",          supplier:"Parth Traders",          age:141, lot:"1200/33",  drums:20,  qty:3236,  date:"2026-03-03"},
  {item:"Cyclo Hexane Rec",     supplier:"Shrinal Ind.",           age:223, lot:"601/65",   drums:4,   qty:1020,  date:"2026-03-03"},
  {item:"Cyclo Hexanone",       supplier:"VCL-Rajkot",             age:21,  lot:"1418/20",  drums:14,  qty:2660,  date:"2026-03-03"},
  {item:"Di Ethyl Aniline",     supplier:"Aarti Ind",              age:6,   lot:"1433/12",  drums:12,  qty:2400,  date:"2026-03-03"},
  {item:"DIPE",                 supplier:"Altra Pure Chem",        age:66,  lot:"1336/53",  drums:60,  qty:9000,  date:"2026-03-03"},
  {item:"DMF",                  supplier:"Shree Ganesh Chemicals", age:223, lot:"898/50",   drums:1,   qty:200,   date:"2026-03-03"},
  {item:"DMSO",                 supplier:"VCL-Rajkot",             age:50,  lot:"1363/1",   drums:1,   qty:225,   date:"2026-03-03"},
  {item:"Ethyl Acetate",        supplier:"Accord Organics",        age:26,  lot:"1409/142", drums:65,  qty:13650, date:"2026-03-03"},
  {item:"Ethyl Acetate",        supplier:"Khushbu Dyechem",        age:31,  lot:"1395/53",  drums:2,   qty:380,   date:"2026-03-03"},
  {item:"Ethyl Hexane",         supplier:"VCL-Mumbai",             age:52,  lot:"1359/10",  drums:6,   qty:960,   date:"2026-03-03"},
  {item:"Ethyl Mix",            supplier:"Shree Ganesh Chemicals", age:223, lot:"533/52",   drums:22,  qty:3922,  date:"2026-03-03"},
  {item:"Ethyl Rec",            supplier:"Kirans Chemicals",       age:8,   lot:"1431/5",   drums:2,   qty:167,   date:"2026-03-03"},
  {item:"HD-Thinner",           supplier:"Shrinal Ind.",           age:223, lot:"370/32",   drums:13,  qty:3892,  date:"2026-03-03"},
  {item:"IPA",                  supplier:"Parth Traders",          age:15,  lot:"1425/121", drums:13,  qty:2142,  date:"2026-03-03"},
  {item:"IPA + TBA",            supplier:"Vighnaharta",            age:3,   lot:"1437/1",   drums:1,   qty:173,   date:"2026-03-03"},
  {item:"IPA + Tol",            supplier:"Shree Ganesh Chemicals", age:145, lot:"1194/21",  drums:3,   qty:2046,  date:"2026-03-03"},
  {item:"IPA Rec",              supplier:"VCL-Rajkot",             age:223, lot:"174/2",    drums:2,   qty:329,   date:"2026-03-03"},
  {item:"IS",                   supplier:"VCL-Rajkot",             age:28,  lot:"1399/42",  drums:54,  qty:8556,  date:"2026-03-03"},
  {item:"M76",                  supplier:"Diya Etp",               age:223, lot:"789/40",   drums:12,  qty:2010,  date:"2026-03-03"},
  {item:"MDC",                  supplier:"Holyland",               age:52,  lot:"1358/5",   drums:1,   qty:519,   date:"2026-03-03"},
  {item:"MEG",                  supplier:"Ketul Chem",             age:25,  lot:"1412/87",  drums:20,  qty:4590,  date:"2026-03-03"},
  {item:"MEK + Heptane",        supplier:"Shree Ganesh Chemicals", age:1,   lot:"1442/20",  drums:20,  qty:3200,  date:"2026-03-03"},
  {item:"MIBK Mix",             supplier:"Shree Ganesh Chemicals", age:223, lot:"535/29",   drums:6,   qty:958,   date:"2026-03-03"},
  {item:"Mix Solvent",          supplier:"Shree Ganesh Chemicals", age:223, lot:"563/168",  drums:5,   qty:910,   date:"2026-03-03"},
  {item:"Mix Solvent-H",        supplier:"VCL-Rajkot",             age:13,  lot:"1426/114", drums:107, qty:14923, date:"2026-03-03"},
  {item:"Mix-E",                supplier:"Shree Ganesh Chemicals", age:223, lot:"137/81",   drums:51,  qty:19263, date:"2026-03-03"},
  {item:"NBA Rec",              supplier:"Shree Ganesh Chemicals", age:1,   lot:"1441/14",  drums:14,  qty:2439,  date:"2026-03-03"},
  {item:"Nitro Benzene",        supplier:"Anand Petrochem",        age:74,  lot:"1322/20",  drums:5,   qty:1233,  date:"2026-03-03"},
  {item:"NPAC",                 supplier:"Shree Ganesh Chemicals", age:65,  lot:"1337/40",  drums:37,  qty:6660,  date:"2026-03-03"},
  {item:"NPAC",                 supplier:"Parth Traders",          age:69,  lot:"1328/29",  drums:29,  qty:5220,  date:"2026-03-03"},
  {item:"Ortho Xylene",         supplier:"Shree Ganesh Chemicals", age:217, lot:"1058/15",  drums:8,   qty:1376,  date:"2026-03-03"},
  {item:"Propoxy Ethyl Chloride",supplier:"OCSPL",                 age:6,   lot:"1432/3",   drums:3,   qty:600,   date:"2026-03-03"},
  {item:"Slop Oil",             supplier:"VCL-Rajkot",             age:24,  lot:"1413/60",  drums:49,  qty:8085,  date:"2026-03-03"},
  {item:"TBA Rec",              supplier:"Shree Ganesh Chemicals", age:20,  lot:"1420/84",  drums:33,  qty:5936,  date:"2026-03-03"},
  {item:"TEA",                  supplier:"Vedant Petrochem",       age:41,  lot:"1383/28",  drums:2,   qty:300,   date:"2026-03-03"},
  {item:"TEA",                  supplier:"Sunshine Recycling",     age:17,  lot:"1424/13",  drums:8,   qty:1200,  date:"2026-03-03"},
  {item:"THF",                  supplier:"VCL-Mumbai",             age:52,  lot:"1360/1",   drums:1,   qty:180,   date:"2026-03-03"},
  {item:"Tol + ETH (Tone)",     supplier:"Shree Ganesh Chemicals", age:223, lot:"749/45",   drums:43,  qty:7296,  date:"2026-03-03"},
  {item:"Toluene",              supplier:"Aditya Birla",           age:8,   lot:"1430/139", drums:40,  qty:7070,  date:"2026-03-03"},
  {item:"Toluene Rec",          supplier:"Kirans Chemicals",       age:223, lot:"822/10",   drums:2,   qty:154,   date:"2026-03-03"},
];

/* Simulate 4 prior days for history charts */
function buildHistory(base) {
  const days = ["2026-02-27","2026-02-28","2026-03-01","2026-03-02"];
  const snapshots = days.map((d, di) =>
    base.map(r => ({
      ...r,
      date: d,
      qty:  Math.max(50, r.qty + Math.round((Math.random() - 0.5) * r.qty * 0.15 * (di + 1))),
      age:  Math.max(1, r.age - (4 - di)),
    }))
  );
  return [...snapshots.flat(), ...base];
}

/* ─── UTILS ─────────────────────────────────────────────────────────────────── */
const fmtN   = v => Number(v).toLocaleString("en-IN");
const fmtD   = d => { if (!d) return "—"; return new Date(d).toLocaleDateString("en-IN",{day:"2-digit",month:"short",year:"numeric"}); };
const todayS = () => new Date().toISOString().split("T")[0];

const ageTag = age => {
  if (age <= 7)   return {label:"Fresh",    c:"#10B981",bg:"rgba(16,185,129,.13)"};
  if (age <= 30)  return {label:"Recent",   c:"#3B82F6",bg:"rgba(59,130,246,.13)"};
  if (age <= 90)  return {label:"Aging",    c:"#F59E0B",bg:"rgba(245,158,11,.13)"};
  if (age <= 180) return {label:"Old",      c:"#F97316",bg:"rgba(249,115,22,.13)"};
  return               {label:"Very Old", c:"#EF4444",bg:"rgba(239,68,68,.13)"};
};

const qtyTag = qty => {
  if (qty === 0)  return {label:"Out",      c:"#EF4444",bg:"rgba(239,68,68,.13)"};
  if (qty < 100)  return {label:"Critical", c:"#F97316",bg:"rgba(249,115,22,.13)"};
  if (qty < 500)  return {label:"Low",      c:"#F59E0B",bg:"rgba(245,158,11,.13)"};
  if (qty < 2000) return {label:"Normal",   c:"#3B82F6",bg:"rgba(59,130,246,.13)"};
  return               {label:"High",     c:"#10B981",bg:"rgba(16,185,129,.13)"};
};

/* ─── TINY SPARKLINE ─────────────────────────────────────────────────────────── */
function Spark({ points, color = "#3B82F6", w = 80, h = 28 }) {
  if (!points || points.length < 2) return <span style={{fontSize:10,color:"#3D5070"}}>—</span>;
  const mn = Math.min(...points), mx = Math.max(...points);
  const range = mx - mn || 1;
  const xs = points.map((_, i) => (i / (points.length - 1)) * w);
  const ys = points.map(v => h - ((v - mn) / range) * (h - 4) - 2);
  const d  = xs.map((x, i) => `${i === 0 ? "M" : "L"}${x.toFixed(1)},${ys[i].toFixed(1)}`).join(" ");
  return (
    <svg width={w} height={h} style={{overflow:"visible"}}>
      <polyline points={xs.map((x,i)=>`${x},${ys[i]}`).join(" ")}
        fill="none" stroke={color} strokeWidth={1.5} strokeLinecap="round" strokeLinejoin="round"/>
      <circle cx={xs[xs.length-1]} cy={ys[ys.length-1]} r={2.5} fill={color}/>
    </svg>
  );
}

/* ─── HISTORY CHART ──────────────────────────────────────────────────────────── */
function HistoryChart({ snapshots, item }) {
  // Get the last 5 unique dates for this item
  const dates = [...new Set(snapshots.map(r => r.date))].sort().slice(-5);
  const points = dates.map(d => {
    const rows = snapshots.filter(r => r.item === item && r.date === d);
    return rows.reduce((s, r) => s + r.qty, 0);
  });
  const maxVal = Math.max(...points, 1);
  const W = 340, H = 100, PAD = 30;
  const plotW = W - PAD * 2, plotH = H - 28;

  if (points.every(p => p === 0)) return <div style={{fontSize:12,color:"#3D5070",padding:"12px 0"}}>No history data</div>;

  const xs = dates.map((_, i) => PAD + (i / (dates.length - 1 || 1)) * plotW);
  const ys = points.map(v => plotH - (v / maxVal) * (plotH - 4) - 2 + 14);
  const pathD = xs.map((x, i) => `${i === 0 ? "M" : "L"}${x.toFixed(1)},${ys[i].toFixed(1)}`).join(" ");
  const fillD = pathD + ` L${xs[xs.length - 1]},${plotH + 14} L${xs[0]},${plotH + 14} Z`;

  return (
    <div style={{marginTop:8}}>
      <svg width={W} height={H} style={{overflow:"visible",width:"100%"}}>
        {/* grid */}
        {[0.25,0.5,0.75,1].map(f => {
          const y = plotH - f * (plotH - 4) - 2 + 14;
          return <line key={f} x1={PAD} y1={y} x2={W - PAD} y2={y} stroke="#1B2640" strokeWidth={1}/>;
        })}
        {/* fill */}
        <path d={fillD} fill="rgba(59,130,246,0.07)"/>
        {/* line */}
        <path d={pathD} fill="none" stroke="#3B82F6" strokeWidth={2} strokeLinecap="round" strokeLinejoin="round"/>
        {/* dots + labels */}
        {xs.map((x, i) => (
          <g key={i}>
            <circle cx={x} cy={ys[i]} r={3.5} fill="#3B82F6"/>
            <text x={x} y={ys[i] - 7} textAnchor="middle" fill="#60A5FA" fontSize={9} fontFamily="DM Mono,monospace">
              {fmtN(points[i])}
            </text>
            <text x={x} y={H - 2} textAnchor="middle" fill="#364D6E" fontSize={9} fontFamily="Nunito,sans-serif">
              {dates[i].slice(5)}
            </text>
          </g>
        ))}
      </svg>
    </div>
  );
}

/* ─── ICONS ─────────────────────────────────────────────────────────────────── */
const I = {
  Dashboard: ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><rect x="3" y="3" width="7" height="7" rx="1.5"/><rect x="14" y="3" width="7" height="7" rx="1.5"/><rect x="3" y="14" width="7" height="7" rx="1.5"/><rect x="14" y="14" width="7" height="7" rx="1.5"/></svg>,
  List:      ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><line x1="8" y1="6" x2="21" y2="6"/><line x1="8" y1="12" x2="21" y2="12"/><line x1="8" y1="18" x2="21" y2="18"/><circle cx="3" cy="6" r="1"/><circle cx="3" cy="12" r="1"/><circle cx="3" cy="18" r="1"/></svg>,
  Cards:     ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/></svg>,
  Summary:   ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/></svg>,
  Upload:    ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>,
  Search:    ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8} width={16} height={16}><circle cx="11" cy="11" r="8"/><path d="M21 21l-4.35-4.35"/></svg>,
  Alert:     ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><path d="M10.29 3.86L1.82 18a2 2 0 001.71 3h16.94a2 2 0 001.71-3L13.71 3.86a2 2 0 00-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>,
  Star:      ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/></svg>,
  X:         ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={2}><path d="M18 6L6 18M6 6l12 12"/></svg>,
  ChevD:     ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={2} width={12} height={12}><path d="M6 9l6 6 6-6"/></svg>,
  ChevU:     ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={2} width={12} height={12}><path d="M18 15l-6-6-6 6"/></svg>,
  Menu:      ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={2}><line x1="3" y1="6" x2="21" y2="6"/><line x1="3" y1="12" x2="21" y2="12"/><line x1="3" y1="18" x2="21" y2="18"/></svg>,
  History:   ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><polyline points="1 4 1 10 7 10"/><path d="M3.51 15a9 9 0 102.13-9.36L1 10"/></svg>,
  Box:       ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><path d="M20 7l-8-4-8 4m16 0l-8 4m8-4v10l-8 4m0-10L4 7m8 4v10M4 7v10l8 4"/></svg>,
  COA:       ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><path d="M9 11l3 3L22 4"/><path d="M21 12v7a2 2 0 01-2 2H5a2 2 0 01-2-2V5a2 2 0 012-2h11"/></svg>,
  Trend:     ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><polyline points="22 7 13.5 15.5 8.5 10.5 2 17"/><polyline points="16 7 22 7 22 13"/></svg>,
  Eye:       ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>,
  Download:  ()=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.8}><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>,
};

/* ─── HIGHLIGHT ─────────────────────────────────────────────────────────────── */
function Hl({ text, q }) {
  if (!q || !text) return <>{text}</>;
  const t = String(text), i = t.toLowerCase().indexOf(q.toLowerCase());
  if (i === -1) return <>{t}</>;
  return <>{t.slice(0, i)}<mark style={{background:"rgba(251,191,36,.3)",borderRadius:2,padding:"0 2px",color:"inherit"}}>{t.slice(i, i + q.length)}</mark>{t.slice(i + q.length)}</>;
}

/* ─── CSS ────────────────────────────────────────────────────────────────────── */
const CSS = `
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=DM+Mono:wght@400;500&family=Nunito:wght@400;500;600;700;800&display=swap');
:root{
  --bg0:#070915;--s1:#0D1322;--s2:#121A2E;--s3:#172040;
  --bd:#1B2640;--bd2:#243355;
  --tx:#E8EDF6;--mu:#8499BB;--dm:#364D6E;
  --ac:#3B82F6;--al:#60A5FA;--ag:rgba(59,130,246,.14);
  --gn:#10B981;--rd:#EF4444;--am:#F59E0B;--or:#F97316;--pu:#8B5CF6;
  --sb:218px;
}
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0;}
html,body,#root{height:100%;background:var(--bg0);}
body{font-family:'Nunito',sans-serif;color:var(--tx);-webkit-font-smoothing:antialiased;}
input,select,button{font-family:inherit;}
::-webkit-scrollbar{width:5px;height:5px;}
::-webkit-scrollbar-track{background:var(--s1);}
::-webkit-scrollbar-thumb{background:var(--bd2);border-radius:3px;}

.shell{display:flex;height:100vh;overflow:hidden;}

/* SIDEBAR */
.sidebar{width:var(--sb);flex-shrink:0;background:var(--s1);border-right:1px solid var(--bd);display:flex;flex-direction:column;overflow-y:auto;overflow-x:hidden;transition:width .22s ease;}
.sidebar.col{width:58px;}
.logo{padding:20px 16px 14px;border-bottom:1px solid var(--bd);display:flex;align-items:center;gap:10px;}
.logo-ico{width:34px;height:34px;border-radius:9px;flex-shrink:0;background:linear-gradient(135deg,#1e3a8a,#4c1d95);display:flex;align-items:center;justify-content:center;font-size:15px;}
.logo-t{font-family:'Syne',sans-serif;font-size:15px;font-weight:800;background:linear-gradient(135deg,var(--al),var(--pu));-webkit-background-clip:text;-webkit-text-fill-color:transparent;white-space:nowrap;}
.logo-s{font-size:9px;color:var(--dm);white-space:nowrap;margin-top:1px;}
.sidebar.col .logo-t,.sidebar.col .logo-s{display:none;}
.ns{padding:12px 8px 4px;}
.nl{font-size:9px;font-weight:800;color:var(--dm);text-transform:uppercase;letter-spacing:.1em;padding:0 6px 7px;white-space:nowrap;}
.sidebar.col .nl{opacity:0;}
.nb{display:flex;align-items:center;gap:8px;padding:8px 9px;border-radius:9px;font-size:12px;font-weight:700;color:var(--mu);cursor:pointer;transition:all .15s;border:none;background:none;width:100%;text-align:left;}
.nb:hover{background:var(--s2);color:var(--tx);}
.nb.on{background:var(--ag);color:var(--al);}
.nb svg{width:16px;height:16px;flex-shrink:0;}
.nb span{white-space:nowrap;overflow:hidden;}
.sidebar.col .nb span{display:none;}
.nbd{margin-left:auto;font-size:9px;font-weight:800;background:var(--s3);color:var(--mu);padding:1px 6px;border-radius:7px;}
.nb.on .nbd{background:rgba(59,130,246,.2);color:var(--al);}
.sidebar.col .nbd{display:none;}

.upbox{margin:8px;border:1.5px dashed var(--bd2);border-radius:11px;padding:12px 9px;text-align:center;cursor:pointer;transition:all .2s;}
.upbox:hover{border-color:var(--ac);background:var(--ag);}
.sidebar.col .upbox{padding:9px 0;}
.upbox-ico{font-size:20px;margin-bottom:5px;}
.upbox-t{font-size:11px;font-weight:700;color:var(--mu);}
.upbox-s{font-size:9px;color:var(--dm);margin-top:1px;}
.sidebar.col .upbox-t,.sidebar.col .upbox-s{display:none;}
.upbtn{margin-top:8px;width:100%;padding:7px;border-radius:8px;background:var(--ac);color:white;font-size:11px;font-weight:800;border:none;cursor:pointer;transition:opacity .2s;}
.upbtn:hover{opacity:.88;}
.sidebar.col .upbtn{display:none;}

.hist-sec{padding:4px 8px 10px;}
.hi{display:flex;align-items:center;gap:7px;padding:5px 7px;border-radius:7px;cursor:pointer;transition:background .12s;}
.hi:hover{background:var(--s2);}
.hdot{width:5px;height:5px;border-radius:50%;flex-shrink:0;}
.hn{flex:1;font-size:10px;color:var(--mu);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
.hd{font-size:9px;color:var(--dm);}
.sidebar.col .hist-sec{display:none;}

/* MAIN */
.main{flex:1;display:flex;flex-direction:column;overflow:hidden;min-width:0;}
.topbar{display:flex;align-items:center;gap:10px;padding:11px 18px;background:var(--s1);border-bottom:1px solid var(--bd);flex-shrink:0;flex-wrap:wrap;}
.tb-t{font-family:'Syne',sans-serif;font-size:16px;font-weight:700;letter-spacing:-.3px;white-space:nowrap;}
.tb-s{font-size:10px;color:var(--mu);margin-top:1px;}

.srch{display:flex;align-items:center;gap:7px;background:var(--s2);border:1.5px solid var(--bd);border-radius:11px;padding:0 11px;height:36px;transition:border-color .2s;flex:1;min-width:160px;max-width:340px;}
.srch:focus-within{border-color:var(--ac);box-shadow:0 0 0 3px rgba(59,130,246,.11);}
.srch input{flex:1;background:none;border:none;outline:none;color:var(--tx);font-size:12px;}
.srch input::placeholder{color:var(--dm);}

.dpair{display:flex;align-items:center;gap:5px;flex-shrink:0;}
.dpair input{background:var(--s2);border:1.5px solid var(--bd);border-radius:8px;padding:5px 8px;color:var(--tx);font-size:11px;outline:none;width:120px;font-family:'Nunito',sans-serif;}
.dpair input:focus{border-color:var(--ac);}

.frow{display:flex;align-items:center;gap:6px;padding:8px 18px;border-bottom:1px solid var(--bd);background:var(--s1);flex-shrink:0;overflow-x:auto;}
.frow::-webkit-scrollbar{display:none;}
.flbl{font-size:9px;font-weight:800;color:var(--dm);text-transform:uppercase;letter-spacing:.08em;flex-shrink:0;}
.chip{display:flex;align-items:center;gap:4px;padding:4px 10px;border-radius:14px;font-size:11px;font-weight:700;cursor:pointer;transition:all .15s;border:1px solid var(--bd2);background:transparent;color:var(--mu);white-space:nowrap;font-family:'Nunito',sans-serif;flex-shrink:0;}
.chip.on{background:var(--ac);color:white;border-color:var(--ac);}
.chip:hover:not(.on){background:var(--s2);color:var(--tx);}
.cdot{width:6px;height:6px;border-radius:50%;}
.fsep{width:1px;height:16px;background:var(--bd2);flex-shrink:0;margin:0 1px;}

.content{flex:1;overflow-y:auto;padding:16px 18px;}

/* KPI */
.kgrid{display:grid;grid-template-columns:repeat(5,1fr);gap:10px;margin-bottom:16px;}
.kcard{background:var(--s1);border:1px solid var(--bd);border-radius:12px;padding:14px;transition:transform .16s,border-color .16s;}
.kcard:hover{transform:translateY(-2px);border-color:var(--bd2);}
.kl{font-size:9px;font-weight:800;color:var(--mu);text-transform:uppercase;letter-spacing:.08em;}
.kv{font-family:'Syne',sans-serif;font-size:23px;font-weight:800;letter-spacing:-.5px;margin:6px 0 3px;}
.ks{font-size:10px;color:var(--mu);}

/* 3-COL */
.sg3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:11px;margin-bottom:16px;}
.scard{background:var(--s1);border:1px solid var(--bd);border-radius:12px;padding:14px;}
.sct{font-size:10px;font-weight:800;margin-bottom:9px;text-transform:uppercase;letter-spacing:.06em;}
.scr{display:flex;justify-content:space-between;align-items:center;padding:6px 0;border-bottom:1px solid var(--bd);}
.scr:last-child{border-bottom:none;}
.scn{font-size:11px;display:flex;align-items:center;gap:5px;}
.scv{font-size:11px;font-weight:700;font-family:'DM Mono',monospace;}
.tagnew{background:rgba(16,185,129,.13);color:#10B981;font-size:8px;font-weight:800;padding:1px 5px;border-radius:3px;text-transform:uppercase;}

/* ALERT */
.aband{background:rgba(245,158,11,.06);border:1px solid rgba(245,158,11,.2);border-radius:12px;padding:12px 14px;margin-bottom:16px;}
.abt{font-size:11px;font-weight:800;color:var(--am);margin-bottom:7px;}
.abi{display:flex;flex-wrap:wrap;gap:6px;}
.ach{background:rgba(245,158,11,.1);border:1px solid rgba(245,158,11,.2);border-radius:7px;padding:3px 9px;font-size:11px;font-weight:700;color:var(--am);cursor:pointer;}
.ach:hover{background:rgba(245,158,11,.2);}

/* BARS */
.bsec{display:grid;grid-template-columns:1fr 1fr;gap:11px;margin-bottom:16px;}
.bcard{background:var(--s1);border:1px solid var(--bd);border-radius:12px;padding:14px;}
.bct{font-size:10px;font-weight:800;color:var(--mu);text-transform:uppercase;letter-spacing:.06em;margin-bottom:10px;}
.bcr{margin-bottom:9px;}
.bch{display:flex;justify-content:space-between;margin-bottom:4px;}
.bcn{font-size:11px;color:var(--tx);}
.bcv{font-size:11px;font-weight:700;font-family:'DM Mono',monospace;}
.bcbg{height:5px;background:var(--bd);border-radius:3px;overflow:hidden;}
.bcf{height:100%;border-radius:3px;transition:width 1s ease;}

/* TABLE */
.tw{background:var(--s1);border:1px solid var(--bd);border-radius:13px;overflow:hidden;}
.th-row{display:grid;grid-template-columns:2fr 1.5fr 65px 105px 65px 85px 85px 80px 90px;padding:8px 14px;background:var(--s2);border-bottom:1px solid var(--bd);}
.th{font-size:9px;font-weight:800;color:var(--dm);text-transform:uppercase;letter-spacing:.08em;display:flex;align-items:center;gap:3px;cursor:pointer;user-select:none;}
.th:hover{color:var(--mu);}
.tr{display:grid;grid-template-columns:2fr 1.5fr 65px 105px 65px 85px 85px 80px 90px;padding:10px 14px;border-bottom:1px solid var(--bd);transition:background .11s;cursor:pointer;animation:ri .25s ease both;}
.tr:last-child{border-bottom:none;}
.tr:hover{background:var(--s2);}
@keyframes ri{from{opacity:0;transform:translateY(4px)}to{opacity:1;transform:translateY(0)}}
.td{font-size:12px;display:flex;align-items:center;}
.in{font-weight:700;font-size:13px;}
.isup{font-size:11px;color:var(--mu);}
.lot-t{font-family:'DM Mono',monospace;font-size:11px;color:var(--al);}
.qty-t{font-family:'DM Mono',monospace;font-weight:700;}
.age-bg{height:4px;background:var(--bd);border-radius:2px;overflow:hidden;margin-top:2px;}
.age-fill{height:100%;border-radius:2px;}
.bdg{display:inline-flex;align-items:center;padding:2px 7px;border-radius:12px;font-size:10px;font-weight:800;white-space:nowrap;}
.coa-btn{display:flex;align-items:center;gap:4px;background:rgba(139,92,246,.12);border:1px solid rgba(139,92,246,.25);border-radius:7px;padding:3px 8px;font-size:10px;font-weight:700;color:#8B5CF6;cursor:pointer;transition:all .14s;border:none;font-family:'Nunito',sans-serif;}
.coa-btn:hover{background:rgba(139,92,246,.22);}
.coa-btn.has{background:rgba(16,185,129,.12);color:#10B981;border:1px solid rgba(16,185,129,.25);}

/* CARDS */
.cgrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(248px,1fr));gap:11px;}
.icard{background:var(--s1);border:1px solid var(--bd);border-radius:13px;padding:14px;transition:all .18s;cursor:pointer;animation:ri .25s ease both;}
.icard:hover{border-color:var(--bd2);transform:translateY(-2px);box-shadow:0 8px 22px rgba(0,0,0,.28);}
.ic-top{display:flex;justify-content:space-between;align-items:flex-start;margin-bottom:9px;}
.ic-item{font-family:'Syne',sans-serif;font-size:14px;font-weight:700;}
.ic-sup{font-size:11px;color:var(--mu);margin-top:1px;}
.ic-lot{font-family:'DM Mono',monospace;font-size:10px;color:var(--al);margin-bottom:9px;}
.ic-stats{display:flex;gap:6px;}
.ic-s{flex:1;background:var(--s2);border-radius:8px;padding:7px;text-align:center;}
.ic-sl{font-size:9px;color:var(--mu);text-transform:uppercase;letter-spacing:.04em;}
.ic-sv{font-size:14px;font-weight:800;font-family:'Syne',sans-serif;margin-top:2px;}
.ic-coa{display:flex;align-items:center;justify-content:space-between;margin-top:9px;padding-top:8px;border-top:1px solid var(--bd);}

/* SUMMARY */
.stbl{background:var(--s1);border:1px solid var(--bd);border-radius:13px;overflow:hidden;}
.sh-row{display:grid;grid-template-columns:2.2fr 1fr 1fr 0.8fr 80px 80px;padding:8px 14px;background:var(--s2);border-bottom:1px solid var(--bd);}
.sr{display:grid;grid-template-columns:2.2fr 1fr 1fr 0.8fr 80px 80px;padding:11px 14px;border-bottom:1px solid var(--bd);cursor:pointer;transition:background .11s;}
.sr:last-child{border-bottom:none;}
.sr:hover{background:var(--s2);}
.sfoot{display:grid;grid-template-columns:2.2fr 1fr 1fr 0.8fr 80px 80px;padding:10px 14px;background:var(--s2);border-top:2px solid var(--bd2);}

/* DETAIL MODAL */
.dov{position:fixed;inset:0;background:rgba(0,0,0,.65);backdrop-filter:blur(6px);z-index:50;display:flex;align-items:center;justify-content:center;animation:fdi .18s ease;}
@keyframes fdi{from{opacity:0}to{opacity:1}}
.dpanel{background:var(--s1);border:1px solid var(--bd2);border-radius:17px;width:500px;max-height:88vh;overflow-y:auto;animation:pi .22s cubic-bezier(.34,1.56,.64,1);}
@keyframes pi{from{opacity:0;transform:scale(.92)}to{opacity:1;transform:scale(1)}}
.dp-hd{display:flex;justify-content:space-between;align-items:flex-start;padding:20px 20px 12px;border-bottom:1px solid var(--bd);}
.dp-title{font-family:'Syne',sans-serif;font-size:19px;font-weight:700;}
.dp-sup{font-size:12px;color:var(--mu);margin-top:2px;}
.dp-close{background:var(--s2);border:1px solid var(--bd);border-radius:7px;padding:5px;cursor:pointer;color:var(--mu);display:flex;}
.dp-close:hover{color:var(--tx);}
.dp-body{padding:14px 20px;}
.dp-row{display:flex;justify-content:space-between;align-items:center;padding:9px 0;border-bottom:1px solid var(--bd);}
.dp-row:last-child{border-bottom:none;}
.dp-k{font-size:12px;color:var(--mu);}
.dp-v{font-size:13px;font-weight:700;text-align:right;}

/* COA section in detail */
.coa-section{background:var(--s2);border:1px solid var(--bd);border-radius:11px;padding:12px 14px;margin-top:12px;}
.coa-sec-t{font-size:11px;font-weight:800;color:var(--mu);text-transform:uppercase;letter-spacing:.07em;margin-bottom:10px;display:flex;align-items:center;gap:6px;}
.coa-lot-item{display:flex;align-items:center;justify-content:space-between;padding:8px 0;border-bottom:1px solid var(--bd);}
.coa-lot-item:last-child{border-bottom:none;}
.coa-lot-t{font-size:12px;font-weight:600;color:var(--tx);}
.coa-lot-s{font-size:10px;color:var(--mu);margin-top:1px;}
.coa-lot-btns{display:flex;align-items:center;gap:6px;}
.btn-coa-view{display:flex;align-items:center;gap:4px;background:rgba(59,130,246,.12);border:none;border-radius:7px;padding:4px 9px;font-size:10px;font-weight:700;color:var(--al);cursor:pointer;}
.btn-coa-view:hover{background:rgba(59,130,246,.22);}
.btn-coa-up{display:flex;align-items:center;gap:4px;background:rgba(139,92,246,.12);border:none;border-radius:7px;padding:4px 9px;font-size:10px;font-weight:700;color:#8B5CF6;cursor:pointer;}
.btn-coa-up:hover{background:rgba(139,92,246,.22);}
.no-coa{font-size:11px;color:var(--dm);font-style:italic;}

/* HISTORY tab in detail */
.dtabs{display:flex;gap:6px;padding:0 20px 0;border-bottom:1px solid var(--bd);}
.dtab{padding:10px 14px;font-size:12px;font-weight:700;color:var(--mu);cursor:pointer;border-bottom:2px solid transparent;transition:all .15s;}
.dtab.on{color:var(--al);border-bottom-color:var(--ac);}

/* UPLOAD MODAL */
.uov{position:fixed;inset:0;background:rgba(0,0,0,.72);backdrop-filter:blur(8px);z-index:100;display:flex;align-items:center;justify-content:center;}
.upanel{background:var(--s1);border:1px solid var(--bd2);border-radius:17px;width:480px;padding:28px;animation:pi .22s cubic-bezier(.34,1.56,.64,1);max-height:92vh;overflow-y:auto;}
.um-t{font-family:'Syne',sans-serif;font-size:19px;font-weight:700;margin-bottom:4px;}
.um-s{font-size:12px;color:var(--mu);margin-bottom:18px;line-height:1.55;}
.dropz{border:2px dashed var(--bd2);border-radius:13px;padding:32px 18px;text-align:center;cursor:pointer;transition:all .18s;margin-bottom:14px;}
.dropz:hover,.dropz.drag{border-color:var(--ac);background:var(--ag);}
.dz-ico{font-size:36px;margin-bottom:9px;}
.dz-t{font-size:14px;font-weight:700;margin-bottom:4px;}
.dz-s{font-size:12px;color:var(--mu);}
.fprev{background:var(--s2);border:1px solid var(--bd);border-radius:10px;padding:11px 13px;display:flex;align-items:center;gap:9px;margin-bottom:12px;}
.fprev-n{font-size:13px;font-weight:700;}
.fprev-s{font-size:11px;color:var(--mu);}
.fprev-rm{margin-left:auto;background:none;border:none;cursor:pointer;color:var(--mu);display:flex;border-radius:5px;padding:2px;transition:all .12s;}
.fprev-rm:hover{color:var(--rd);background:rgba(239,68,68,.1);}
.prog-bg{height:4px;background:var(--bd);border-radius:2px;overflow:hidden;margin:9px 0;}
.prog-fill{height:100%;background:linear-gradient(90deg,var(--ac),var(--pu));border-radius:2px;transition:width .3s;}
.pok{background:rgba(16,185,129,.08);border:1px solid rgba(16,185,129,.2);border-radius:10px;padding:11px 13px;margin-bottom:12px;}
.pok-t{font-size:12px;font-weight:800;color:var(--gn);}
.pok-s{font-size:11px;color:var(--mu);margin-top:2px;}
.perr{background:rgba(239,68,68,.08);border:1px solid rgba(239,68,68,.2);border-radius:10px;padding:11px 13px;margin-bottom:12px;}
.perr-t{font-size:12px;font-weight:800;color:var(--rd);}
.perr-s{font-size:11px;color:var(--mu);margin-top:2px;}
.fmtbox{background:var(--s2);border-radius:9px;padding:10px 12px;margin-bottom:14px;font-size:11px;color:var(--mu);line-height:1.6;}
.fmtbox strong{color:var(--tx);}
.uma{display:flex;gap:8px;justify-content:flex-end;}
.btn-sec{padding:8px 16px;border-radius:9px;background:var(--s2);border:1px solid var(--bd);color:var(--mu);font-size:13px;font-weight:700;cursor:pointer;font-family:'Nunito',sans-serif;}
.btn-sec:hover{color:var(--tx);}
.btn-pri{padding:8px 20px;border-radius:9px;background:var(--ac);color:white;font-size:13px;font-weight:800;border:none;cursor:pointer;font-family:'Nunito',sans-serif;}
.btn-pri:hover{opacity:.88;}
.btn-pri:disabled{opacity:.35;cursor:not-allowed;}

/* PARSE DEBUG TABLE */
.pdebug{margin-bottom:14px;background:var(--s3);border:1px solid var(--bd2);border-radius:9px;overflow:hidden;max-height:180px;overflow-y:auto;}
.pdebug table{width:100%;border-collapse:collapse;font-size:10px;}
.pdebug th{padding:5px 8px;text-align:left;background:var(--s2);color:var(--mu);font-weight:800;text-transform:uppercase;letter-spacing:.05em;border-bottom:1px solid var(--bd);}
.pdebug td{padding:4px 8px;border-bottom:1px solid var(--bd);color:var(--tx);}
.pdebug tr:last-child td{border-bottom:none;}

/* TOAST */
.toast{position:fixed;bottom:20px;right:20px;z-index:200;background:var(--s2);border:1px solid var(--bd2);border-radius:11px;padding:12px 16px;display:flex;align-items:center;gap:8px;font-size:12px;font-weight:700;box-shadow:0 8px 26px rgba(0,0,0,.4);animation:tst .28s cubic-bezier(.34,1.56,.64,1);}
@keyframes tst{from{opacity:0;transform:translateY(12px) scale(.94)}to{opacity:1;transform:translateY(0) scale(1)}}
.empty{display:flex;flex-direction:column;align-items:center;justify-content:center;padding:60px 22px;text-align:center;gap:9px;}
.empty-ico{font-size:48px;}
.empty-t{font-family:'Syne',sans-serif;font-size:17px;font-weight:700;}
.empty-s{font-size:12px;color:var(--mu);max-width:280px;line-height:1.6;}

@media(max-width:1100px){
  .th-row,.tr{grid-template-columns:2fr 1.4fr 60px 95px 60px 80px 80px 80px;}
  .th-row .th:last-child,.tr .td:last-child{display:none;}
  .kgrid{grid-template-columns:repeat(3,1fr);}
  .sg3,.bsec{grid-template-columns:1fr 1fr;}
}
@media(max-width:800px){
  :root{--sb:56px;}
  .sidebar .nb span,.sidebar .logo-t,.sidebar .logo-s,
  .sidebar .nl,.sidebar .nbd,.sidebar .upbox-t,.sidebar .upbox-s,
  .sidebar .upbtn,.sidebar .hist-sec{display:none;}
  .sidebar .upbox{padding:8px 0;}
  .nb{justify-content:center;}
  .kgrid{grid-template-columns:repeat(2,1fr);}
  .sg3{grid-template-columns:1fr;}
  .bsec{grid-template-columns:1fr;}
  .sh-row,.sr,.sfoot{grid-template-columns:2fr 1fr 1fr 0.8fr;}
  .sh-row>:nth-child(5),.sr>:nth-child(5),.sh-row>:nth-child(6),.sr>:nth-child(6){display:none;}
}
`;

/* ─── APP ────────────────────────────────────────────────────────────────────── */
export default function App() {
  // stock = all lot-level records across all uploads
  const [stock, setStock]       = useState(() => buildHistory(SAMPLE));
  const [coaFiles, setCoaFiles] = useState({}); // {lot: {name, url, uploadedAt}}
  const [history, setHistory]   = useState([
    {id:1, name:"STOCK_03_03_26.pdf", date:"2026-03-03", count:SAMPLE.length, color:"#10B981"},
  ]);
  const [view, setView]       = useState("dashboard");
  const [search, setSearch]   = useState("");
  const [ageF, setAgeF]       = useState("All");
  const [stockF, setStockF]   = useState("All");
  const [sortBy, setSortBy]   = useState("item");
  const [sortDir,setSortDir]  = useState("asc");
  const [selected,setSelected]= useState(null);
  const [detailTab,setDetailTab]=useState("info"); // info | history | coa
  const [uploadOpen,setUpload]= useState(false);
  const [toast, setToast]     = useState(null);
  const [dateFrom,setDateFrom]= useState("");
  const [dateTo, setDateTo]   = useState("");
  const [sideOpen,setSideOpen]= useState(true);

  const showToast=(msg,c="#10B981")=>{setToast({msg,c});setTimeout(()=>setToast(null),3200);};

  // Latest snapshot = most recent date's records
  const latestDate = useMemo(()=>[...new Set(stock.map(r=>r.date))].sort().pop(),[stock]);
  const latest     = useMemo(()=>stock.filter(r=>r.date===latestDate),[stock,latestDate]);

  // Filtered from LATEST snapshot
  const filtered = useMemo(()=>{
    let d=[...latest];
    if(search){const q=search.toLowerCase();d=d.filter(r=>r.item.toLowerCase().includes(q)||r.lot.toLowerCase().includes(q)||r.supplier.toLowerCase().includes(q)||(r.date||"").includes(q));}
    if(dateFrom)d=d.filter(r=>(r.date||"")>=dateFrom);
    if(dateTo)  d=d.filter(r=>(r.date||"")<=dateTo);
    if(ageF!=="All")d=d.filter(r=>ageTag(r.age).label===ageF);
    if(stockF==="Critical")    d=d.filter(r=>r.qty<500);
    if(stockF==="ReadyToSell") d=d.filter(r=>r.age<=90&&r.qty>=500);
    if(stockF==="Abundant")    d=d.filter(r=>r.qty>=5000);
    d.sort((a,b)=>{let va=a[sortBy],vb=b[sortBy];if(typeof va==="string"){va=va.toLowerCase();vb=vb.toLowerCase();}return(va<vb?-1:va>vb?1:0)*(sortDir==="asc"?1:-1);});
    return d;
  },[latest,search,ageF,stockF,sortBy,sortDir,dateFrom,dateTo]);

  // KPIs from latest
  const totalQty   = latest.reduce((s,r)=>s+r.qty,0);
  const totalDrums = latest.reduce((s,r)=>s+r.drums,0);
  const critCount  = latest.filter(r=>r.qty<200&&r.qty>0).length;
  const oldCount   = latest.filter(r=>r.age>90).length;
  const freshCount = latest.filter(r=>r.age<=7).length;
  const uniqItems  = [...new Set(latest.map(r=>r.item))].length;

  const topItems = useMemo(()=>{const m={};latest.forEach(r=>{m[r.item]=(m[r.item]||0)+r.qty;});return Object.entries(m).sort((a,b)=>b[1]-a[1]).slice(0,6);},[latest]);
  const topSup   = useMemo(()=>{const m={};latest.forEach(r=>{m[r.supplier]=(m[r.supplier]||0)+r.qty;});return Object.entries(m).sort((a,b)=>b[1]-a[1]).slice(0,6);},[latest]);

  const toggleSort=col=>{if(sortBy===col)setSortDir(d=>d==="asc"?"desc":"asc");else{setSortBy(col);setSortDir("asc");}};
  const SI=({col})=>sortBy===col?(sortDir==="asc"?<I.ChevU/>:<I.ChevD/>):<span style={{opacity:.2}}><I.ChevD/></span>;

  // Import parsed PDF
  const handleImport=useCallback((rows,name,date)=>{
    if(!rows?.length){showToast("No rows parsed from PDF","#EF4444");return;}
    setStock(prev=>{
      const existing=prev.filter(r=>r.date!==date);
      return [...existing,...rows];
    });
    setHistory(prev=>[{id:Date.now(),name,date,count:rows.length,color:"#3B82F6"},...prev]);
    showToast(`✓ Imported ${rows.length} records from ${name}`);
    setUpload(false);
  },[]);

  // COA upload for a specific lot
  const handleCOAUpload=(lot,file)=>{
    const url=URL.createObjectURL(file);
    setCoaFiles(prev=>({...prev,[lot]:{name:file.name,url,uploadedAt:new Date().toLocaleDateString("en-IN")}}));
    showToast(`COA uploaded for lot ${lot}`,"#8B5CF6");
  };

  // History data for selected item (all dates)
  const itemHistory=useMemo(()=>{
    if(!selected)return[];
    return stock.filter(r=>r.item===selected.item);
  },[stock,selected]);

  // Unique dates in stock (up to last 5)
  const allDates=useMemo(()=>[...new Set(stock.map(r=>r.date))].sort().slice(-5),[stock]);

  const alertItems=latest.filter(r=>r.qty<200&&r.qty>0);

  return(
    <>
      <style>{CSS}</style>
      <div className="shell">

        {/* ── SIDEBAR ── */}
        <aside className={`sidebar ${sideOpen?"":"col"}`}>
          <div className="logo">
            <div className="logo-ico">🧪</div>
            <div><div className="logo-t">VCL Stock</div><div className="logo-s">Inventory Dashboard</div></div>
          </div>

          <div className="ns">
            <div className="nl">Views</div>
            {[
              {k:"dashboard",l:"Dashboard",    ico:<I.Dashboard/>},
              {k:"list",     l:"All Stock",    ico:<I.List/>,  badge:filtered.length},
              {k:"cards",    l:"Card View",    ico:<I.Cards/>},
              {k:"summary",  l:"Summary",      ico:<I.Summary/>},
            ].map(n=>(
              <button key={n.k} className={`nb ${view===n.k?"on":""}`} onClick={()=>setView(n.k)}>
                {n.ico}<span>{n.l}</span>{n.badge!=null&&<span className="nbd">{n.badge}</span>}
              </button>
            ))}
          </div>

          <div className="ns">
            <div className="nl">Quick Filters</div>
            <button className="nb" onClick={()=>{setView("list");setAgeF("Very Old");setStockF("All");}}>
              <I.Alert/><span>Very Old</span><span className="nbd" style={{color:"#EF4444"}}>{oldCount}</span>
            </button>
            <button className="nb" onClick={()=>{setView("list");setAgeF("All");setStockF("Critical");}}>
              <I.Box/><span>Critical Qty</span><span className="nbd" style={{color:"#F59E0B"}}>{critCount}</span>
            </button>
            <button className="nb" onClick={()=>{setView("list");setAgeF("All");setStockF("ReadyToSell");}}>
              <I.Star/><span>Ready to Sell</span>
            </button>
            <button className="nb" onClick={()=>{setView("list");setAgeF("Fresh");setStockF("All");}}>
              <I.Trend/><span>Fresh Arrivals</span><span className="nbd" style={{color:"#10B981"}}>{freshCount}</span>
            </button>
          </div>

          <div style={{flex:1}}/>
          <div className="upbox" onClick={()=>setUpload(true)}>
            <div className="upbox-ico">📄</div>
            <div className="upbox-t">Upload Stock PDF</div>
            <div className="upbox-s">Import daily report</div>
            <button className="upbtn" onClick={e=>{e.stopPropagation();setUpload(true);}}>+ Import PDF</button>
          </div>
          {history.length>0&&(
            <div className="hist-sec">
              <div className="nl" style={{padding:"8px 6px 5px",display:"flex",alignItems:"center",gap:5}}>
                <I.History/> History
              </div>
              {history.slice(0,5).map(h=>(
                <div key={h.id} className="hi">
                  <div className="hdot" style={{background:h.color}}/>
                  <div className="hn" title={h.name}>{h.name}</div>
                  <div className="hd">{h.date}</div>
                </div>
              ))}
            </div>
          )}
        </aside>

        {/* ── MAIN ── */}
        <main className="main">
          <div className="topbar">
            <button onClick={()=>setSideOpen(v=>!v)} style={{background:"none",border:"none",cursor:"pointer",color:"var(--mu)",padding:3,display:"flex",flexShrink:0}}><I.Menu/></button>
            <div style={{flexShrink:0}}>
              <div className="tb-t">{view==="dashboard"?"Stock Dashboard":view==="list"?"All Stock Lots":view==="cards"?"Card View":"Summary Report"}</div>
              <div className="tb-s">{filtered.length} records · Latest: {latestDate||"—"}</div>
            </div>
            <div className="srch">
              <I.Search/>
              <input placeholder="Search material, lot no., supplier, date…" value={search} onChange={e=>setSearch(e.target.value)} autoComplete="off"/>
              {search&&<button onClick={()=>setSearch("")} style={{background:"none",border:"none",cursor:"pointer",color:"var(--dm)",padding:0,display:"flex"}}><I.X/></button>}
            </div>
            <div className="dpair">
              <input type="date" value={dateFrom} onChange={e=>setDateFrom(e.target.value)}/>
              <span style={{fontSize:11,color:"var(--dm)"}}>–</span>
              <input type="date" value={dateTo} onChange={e=>setDateTo(e.target.value)}/>
              {(dateFrom||dateTo)&&<button onClick={()=>{setDateFrom("");setDateTo("");}} style={{background:"none",border:"none",cursor:"pointer",color:"var(--rd)",fontSize:11,fontWeight:800}}>✕</button>}
            </div>
            <button className="btn-pri" style={{display:"flex",alignItems:"center",gap:5,flexShrink:0,padding:"7px 14px",fontSize:12}} onClick={()=>setUpload(true)}>
              <I.Upload/> Upload PDF
            </button>
          </div>

          <div className="frow">
            <span className="flbl">Age:</span>
            {["All","Fresh","Recent","Aging","Old","Very Old"].map(f=>{
              const cols={Fresh:"#10B981",Recent:"#3B82F6",Aging:"#F59E0B",Old:"#F97316","Very Old":"#EF4444"};
              return<button key={f} className={`chip ${ageF===f?"on":""}`} onClick={()=>setAgeF(f)}>{f!=="All"&&<span className="cdot" style={{background:cols[f]}}/>}{f}</button>;
            })}
            <div className="fsep"/>
            <span className="flbl">Stock:</span>
            {[{k:"All",l:"All"},{k:"Critical",l:"⚠ Critical"},{k:"ReadyToSell",l:"✓ Ready"},{k:"Abundant",l:"↑ High 5k+"}].map(f=>(
              <button key={f.k} className={`chip ${stockF===f.k?"on":""}`} onClick={()=>setStockF(f.k)}>{f.l}</button>
            ))}
            <div style={{marginLeft:"auto",flexShrink:0}}>
              <button className={`chip ${sortBy!=="item"||sortDir!=="asc"?"on":""}`} style={sortBy!=="item"||sortDir!=="asc"?{background:"rgba(139,92,246,.12)",color:"#8B5CF6",borderColor:"#8B5CF6"}:{}}
                onClick={()=>{const o=["item","age","qty","drums"];setSortBy(c=>o[(o.indexOf(c)+1)%o.length]);setSortDir("asc");}}>
                Sort: {sortBy} {sortDir==="asc"?"↑":"↓"}
              </button>
            </div>
          </div>

          <div className="content">

            {/* ── DASHBOARD ── */}
            {view==="dashboard"&&(<>
              <div className="kgrid">
                {[
                  {l:"Unique Materials",v:uniqItems,       s:`${latest.length} total lots`,   c:"#3B82F6"},
                  {l:"Total Qty",       v:fmtN(totalQty),  s:"Combined L / Kg",               c:"#10B981"},
                  {l:"Total Drums",     v:fmtN(totalDrums),s:"Across all lots",               c:"#8B5CF6"},
                  {l:"Critical Stock",  v:critCount,        s:"Items below 200 L",             c:"#F59E0B"},
                  {l:"Very Old Lots",   v:oldCount,         s:"Age over 90 days",              c:"#EF4444"},
                ].map((k,i)=>(
                  <div key={i} className="kcard"><div className="kl">{k.l}</div><div className="kv" style={{color:k.c}}>{k.v}</div><div className="ks">{k.s}</div></div>
                ))}
              </div>

              {/* 5-day trend sparklines */}
              <div className="bsec" style={{marginBottom:16}}>
                <div className="bcard">
                  <div className="bct">📈 5-Day Quantity Trend — Top Materials</div>
                  {topItems.slice(0,6).map(([name],i)=>{
                    const pts=allDates.map(d=>{const rows=stock.filter(r=>r.item===name&&r.date===d);return rows.reduce((s,r)=>s+r.qty,0);});
                    const last2=pts.slice(-2);const delta=last2.length>1?last2[1]-last2[0]:0;
                    return(
                      <div key={i} style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"7px 0",borderBottom:"1px solid var(--bd)"}}>
                        <span style={{fontSize:11,fontWeight:600,minWidth:130}}>{name}</span>
                        <Spark points={pts} color={delta>=0?"#10B981":"#EF4444"}/>
                        <span style={{fontSize:11,fontWeight:700,fontFamily:"DM Mono",color:delta>=0?"#10B981":"#EF4444",minWidth:50,textAlign:"right"}}>
                          {delta>=0?"+":""}{fmtN(delta)}
                        </span>
                      </div>
                    );
                  })}
                </div>

                <div className="bcard">
                  <div className="bct">🏭 Top Suppliers by Stock</div>
                  {topSup.map(([name,qty],i)=>(
                    <div key={i} className="bcr">
                      <div className="bch"><span className="bcn">{name}</span><span className="bcv" style={{color:"#8B5CF6"}}>{fmtN(qty)}</span></div>
                      <div className="bcbg"><div className="bcf" style={{width:`${(qty/topSup[0][1])*100}%`,background:"linear-gradient(90deg,#8B5CF6,#EC4899)"}}/></div>
                    </div>
                  ))}
                </div>
              </div>

              <div className="sg3">
                <div className="scard">
                  <div className="sct" style={{color:"#10B981"}}>🆕 Newest (Age ≤ 7d)</div>
                  {latest.filter(r=>r.age<=7).slice(0,7).map((r,i)=>(
                    <div key={i} className="scr" onClick={()=>{setSelected(r);setDetailTab("info");}} style={{cursor:"pointer"}}>
                      <span className="scn">{r.item}<span className="tagnew">NEW</span></span>
                      <span className="scv" style={{color:"#10B981"}}>{fmtN(r.qty)}</span>
                    </div>
                  ))}
                  {latest.filter(r=>r.age<=7).length===0&&<div style={{fontSize:11,color:"var(--dm)",padding:"7px 0"}}>No fresh stock today</div>}
                </div>
                <div className="scard">
                  <div className="sct" style={{color:"#EF4444"}}>⏰ Oldest (&gt;180d)</div>
                  {latest.filter(r=>r.age>180).sort((a,b)=>b.age-a.age).slice(0,7).map((r,i)=>(
                    <div key={i} className="scr" onClick={()=>{setSelected(r);setDetailTab("info");}} style={{cursor:"pointer"}}>
                      <span className="scn">{r.item}</span>
                      <span className="scv" style={{color:"#EF4444"}}>{r.age}d</span>
                    </div>
                  ))}
                </div>
                <div className="scard">
                  <div className="sct" style={{color:"#3B82F6"}}>✅ Ready to Sell</div>
                  {latest.filter(r=>r.age<=90&&r.qty>=500).slice(0,7).map((r,i)=>(
                    <div key={i} className="scr" onClick={()=>{setSelected(r);setDetailTab("info");}} style={{cursor:"pointer"}}>
                      <span className="scn">{r.item}</span>
                      <span className="scv" style={{color:"#3B82F6"}}>{fmtN(r.qty)}</span>
                    </div>
                  ))}
                </div>
              </div>

              {alertItems.length>0&&(
                <div className="aband">
                  <div className="abt">⚠ Low Stock Alert — {alertItems.length} lots below 200 L</div>
                  <div className="abi">{alertItems.map((r,i)=><span key={i} className="ach" onClick={()=>{setSelected(r);setDetailTab("info");}}>{r.item} — {fmtN(r.qty)} L</span>)}</div>
                </div>
              )}
            </>)}

            {/* ── LIST ── */}
            {view==="list"&&(
              filtered.length===0
                ?<div className="empty"><div className="empty-ico">🔍</div><div className="empty-t">No results</div><div className="empty-s">Adjust filters or search terms</div></div>
                :<div className="tw">
                  <div className="th-row">
                    {[{k:"item",l:"Item / Supplier"},{k:"lot",l:"Lot No."},{k:"age",l:"Age"},{k:"qty",l:"Qty"},{k:"drums",l:"Drums"},{k:"",l:"Age Status"},{k:"",l:"Stock"},{k:"",l:"Trend"},{k:"",l:"COA"}].map((t,i)=>(
                      <div key={i} className="th" onClick={()=>t.k&&toggleSort(t.k)}>{t.l}{t.k&&<SI col={t.k}/>}</div>
                    ))}
                  </div>
                  {filtered.map((r,i)=>{
                    const ag=ageTag(r.age),sq=qtyTag(r.qty);
                    const pts=allDates.map(d=>{const rows=stock.filter(x=>x.item===r.item&&x.date===d);return rows.reduce((s,x)=>s+x.qty,0);});
                    const hasCOA=!!coaFiles[r.lot];
                    return(
                      <div key={`${r.lot}-${i}`} className="tr" style={{animationDelay:`${Math.min(i,30)*.016}s`}}>
                        <div className="td" style={{flexDirection:"column",alignItems:"flex-start",gap:2}} onClick={()=>{setSelected(r);setDetailTab("info");}}>
                          <span className="in"><Hl text={r.item} q={search}/></span>
                          <span className="isup"><Hl text={r.supplier} q={search}/></span>
                        </div>
                        <div className="td" onClick={()=>{setSelected(r);setDetailTab("info");}}><span className="lot-t"><Hl text={r.lot} q={search}/></span></div>
                        <div className="td" style={{flexDirection:"column",alignItems:"flex-start",gap:2}} onClick={()=>{setSelected(r);setDetailTab("info");}}>
                          <span style={{fontWeight:700,fontSize:12}}>{r.age}d</span>
                          <div className="age-bg" style={{width:50}}><div className="age-fill" style={{width:`${Math.min(100,(r.age/223)*100)}%`,background:ag.c}}/></div>
                        </div>
                        <div className="td" onClick={()=>{setSelected(r);setDetailTab("info");}}><span className="qty-t" style={{color:sq.c}}>{fmtN(r.qty)}</span></div>
                        <div className="td" style={{color:"var(--mu)",fontFamily:"DM Mono",fontSize:12}} onClick={()=>{setSelected(r);setDetailTab("info");}}>{r.drums||"—"}</div>
                        <div className="td" onClick={()=>{setSelected(r);setDetailTab("info");}}><span className="bdg" style={{background:ag.bg,color:ag.c}}>{ag.label}</span></div>
                        <div className="td" onClick={()=>{setSelected(r);setDetailTab("info");}}><span className="bdg" style={{background:sq.bg,color:sq.c}}>{sq.label}</span></div>
                        <div className="td" onClick={()=>{setSelected(r);setDetailTab("history");}}><Spark points={pts} w={70} h={24}/></div>
                        <div className="td">
                          <COAButton lot={r.lot} hasCOA={hasCOA} onUpload={handleCOAUpload} onView={()=>{setSelected(r);setDetailTab("coa");}}/>
                        </div>
                      </div>
                    );
                  })}
                </div>
            )}

            {/* ── CARDS ── */}
            {view==="cards"&&(
              filtered.length===0
                ?<div className="empty"><div className="empty-ico">📦</div><div className="empty-t">No stock found</div></div>
                :<div className="cgrid">
                  {filtered.map((r,i)=>{
                    const ag=ageTag(r.age),sq=qtyTag(r.qty);
                    const pts=allDates.map(d=>{const rows=stock.filter(x=>x.item===r.item&&x.date===d);return rows.reduce((s,x)=>s+x.qty,0);});
                    const hasCOA=!!coaFiles[r.lot];
                    return(
                      <div key={`${r.lot}-${i}`} className="icard" style={{animationDelay:`${Math.min(i,30)*.02}s`}}>
                        <div className="ic-top" onClick={()=>{setSelected(r);setDetailTab("info");}}>
                          <div><div className="ic-item">{r.item}</div><div className="ic-sup">{r.supplier}</div></div>
                          <span className="bdg" style={{background:ag.bg,color:ag.c}}>{ag.label}</span>
                        </div>
                        <div className="ic-lot" onClick={()=>{setSelected(r);setDetailTab("info");}}>Lot: {r.lot}</div>
                        <div className="ic-stats" onClick={()=>{setSelected(r);setDetailTab("info");}}>
                          <div className="ic-s"><div className="ic-sl">Qty</div><div className="ic-sv" style={{color:sq.c,fontSize:13}}>{fmtN(r.qty)}</div></div>
                          <div className="ic-s"><div className="ic-sl">Drums</div><div className="ic-sv" style={{fontSize:13}}>{r.drums||"—"}</div></div>
                          <div className="ic-s"><div className="ic-sl">Age</div><div className="ic-sv" style={{color:ag.c,fontSize:13}}>{r.age}d</div></div>
                        </div>
                        <div className="ic-coa">
                          <div style={{cursor:"pointer"}} onClick={()=>{setSelected(r);setDetailTab("history");}}>
                            <Spark points={pts} w={70} h={22}/>
                          </div>
                          <COAButton lot={r.lot} hasCOA={hasCOA} onUpload={handleCOAUpload} onView={()=>{setSelected(r);setDetailTab("coa");}}/>
                        </div>
                      </div>
                    );
                  })}
                </div>
            )}

            {/* ── SUMMARY ── */}
            {view==="summary"&&(()=>{
              const grp={};
              filtered.forEach(r=>{
                if(!grp[r.item])grp[r.item]={item:r.item,lots:[],totalQty:0,totalDrums:0,minAge:Infinity,maxAge:0};
                grp[r.item].lots.push(r);grp[r.item].totalQty+=r.qty;grp[r.item].totalDrums+=r.drums;
                grp[r.item].minAge=Math.min(grp[r.item].minAge,r.age);grp[r.item].maxAge=Math.max(grp[r.item].maxAge,r.age);
              });
              const items=Object.values(grp).sort((a,b)=>b.totalQty-a.totalQty);
              const tQ=filtered.reduce((s,r)=>s+r.qty,0),tD=filtered.reduce((s,r)=>s+r.drums,0);
              return(
                <div className="stbl">
                  <div className="sh-row">{["Material","Total Qty","Drums","Lots","Min Age","Max Age"].map(h=><div key={h} className="th">{h}</div>)}</div>
                  {items.map((g,i)=>{
                    const sq=qtyTag(g.totalQty),agMin=ageTag(g.minAge===Infinity?0:g.minAge),agMax=ageTag(g.maxAge);
                    const pts=allDates.map(d=>{const rows=stock.filter(r=>r.item===g.item&&r.date===d);return rows.reduce((s,r)=>s+r.qty,0);});
                    return(
                      <div key={i} className="sr" onClick={()=>{const r=filtered.find(x=>x.item===g.item);if(r){setSelected(r);setDetailTab("history");}}}>
                        <div style={{display:"flex",alignItems:"center",gap:8,fontSize:13,fontWeight:700}}>
                          {g.item}<span className="bdg" style={{background:sq.bg,color:sq.c,fontSize:10}}>{sq.label}</span>
                        </div>
                        <div style={{fontFamily:"DM Mono",fontWeight:700,color:sq.c,display:"flex",alignItems:"center",fontSize:13}}>{fmtN(g.totalQty)}</div>
                        <div style={{fontFamily:"DM Mono",color:"var(--mu)",display:"flex",alignItems:"center",fontSize:12}}>{g.totalDrums||"—"}</div>
                        <div style={{color:"var(--mu)",fontSize:12,display:"flex",alignItems:"center"}}>{g.lots.length} lot{g.lots.length>1?"s":""}</div>
                        <div style={{display:"flex",alignItems:"center"}}><span className="bdg" style={{background:agMin.bg,color:agMin.c,fontSize:10}}>{g.minAge===Infinity?0:g.minAge}d</span></div>
                        <div style={{display:"flex",alignItems:"center"}}><span className="bdg" style={{background:agMax.bg,color:agMax.c,fontSize:10}}>{g.maxAge}d</span></div>
                      </div>
                    );
                  })}
                  <div className="sfoot">
                    <div style={{fontWeight:800,fontSize:12,color:"var(--mu)",display:"flex",alignItems:"center"}}>Grand Total</div>
                    <div style={{fontFamily:"DM Mono",fontWeight:800,color:"#10B981",display:"flex",alignItems:"center"}}>{fmtN(tQ)}</div>
                    <div style={{fontFamily:"DM Mono",fontWeight:700,display:"flex",alignItems:"center"}}>{fmtN(tD)}</div>
                    <div style={{fontWeight:700,display:"flex",alignItems:"center"}}>{filtered.length} lots</div>
                    <div/><div/>
                  </div>
                </div>
              );
            })()}

          </div>
        </main>
      </div>

      {/* ── DETAIL PANEL ── */}
      {selected&&(
        <div className="dov" onClick={()=>setSelected(null)}>
          <div className="dpanel" onClick={e=>e.stopPropagation()}>
            <div className="dp-hd">
              <div>
                <div className="dp-title">{selected.item}</div>
                <div className="dp-sup">{selected.supplier}</div>
                <div style={{marginTop:7,display:"flex",gap:6}}>
                  {(()=>{const ag=ageTag(selected.age);return<span className="bdg" style={{background:ag.bg,color:ag.c}}>{ag.label} · {selected.age}d</span>;})()}
                  {(()=>{const sq=qtyTag(selected.qty);return<span className="bdg" style={{background:sq.bg,color:sq.c}}>{sq.label}</span>;})()}
                </div>
              </div>
              <button className="dp-close" onClick={()=>setSelected(null)}><I.X/></button>
            </div>

            {/* Tabs */}
            <div className="dtabs">
              {[{k:"info",l:"📋 Details"},{k:"history",l:"📈 5-Day History"},{k:"coa",l:"📄 COA Files"}].map(t=>(
                <div key={t.k} className={`dtab ${detailTab===t.k?"on":""}`} onClick={()=>setDetailTab(t.k)}>{t.l}</div>
              ))}
            </div>

            <div className="dp-body">
              {/* INFO TAB */}
              {detailTab==="info"&&[
                ["Lot Number",       selected.lot,                                              {fontFamily:"DM Mono",color:"#60A5FA"}],
                ["Quantity",         `${fmtN(selected.qty)} L / Kg`,                           {fontWeight:800,color:qtyTag(selected.qty).c}],
                ["Drums",            selected.drums>0?selected.drums:"—",                      {}],
                ["Age",              `${selected.age} days`,                                   {color:ageTag(selected.age).c}],
                ["Upload Date",      fmtD(selected.date),                                      {}],
                ["Ready to Sell",    selected.age<=90&&selected.qty>=500?"✅ Yes":"❌ No",     {}],
                ["Dead Stock Risk",  selected.age>180?"⚠ High":selected.age>90?"🟡 Medium":"✅ Low", {}],
                ["Reorder Needed",   selected.qty<200?"🔴 Yes — below 200 L":selected.qty<500?"🟡 Consider soon":"✅ No", {}],
                ["COA Available",    coaFiles[selected.lot]?"✅ "+coaFiles[selected.lot].name:"❌ Not uploaded", {}],
              ].map(([k,v,st])=>(
                <div key={k} className="dp-row"><span className="dp-k">{k}</span><span className="dp-v" style={st}>{v}</span></div>
              ))}

              {/* HISTORY TAB */}
              {detailTab==="history"&&(
                <div>
                  <div style={{fontSize:12,fontWeight:700,color:"var(--mu)",marginBottom:4}}>
                    Quantity trend for <strong style={{color:"var(--tx)"}}>{selected.item}</strong> across last {allDates.length} days
                  </div>
                  <HistoryChart snapshots={stock} item={selected.item}/>
                  <div style={{marginTop:14}}>
                    <div style={{fontSize:11,fontWeight:800,color:"var(--dm)",textTransform:"uppercase",letterSpacing:".07em",marginBottom:8}}>All lots for this material</div>
                    {itemHistory.filter(r=>r.date===latestDate).map((r,i)=>(
                      <div key={i} style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"8px 0",borderBottom:"1px solid var(--bd)"}}>
                        <div><div style={{fontSize:12,fontWeight:700}}>{r.lot}</div><div style={{fontSize:10,color:"var(--mu)"}}>{r.supplier}</div></div>
                        <div style={{textAlign:"right"}}>
                          <div style={{fontSize:13,fontWeight:700,fontFamily:"DM Mono",color:qtyTag(r.qty).c}}>{fmtN(r.qty)}</div>
                          <div style={{fontSize:10,color:"var(--mu)"}}>Age {r.age}d</div>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {/* COA TAB */}
              {detailTab==="coa"&&(
                <div className="coa-section" style={{background:"transparent",border:"none",padding:0}}>
                  <div style={{fontSize:11,fontWeight:800,color:"var(--mu)",textTransform:"uppercase",letterSpacing:".07em",marginBottom:12}}>
                    📄 COA Documents — {selected.item}
                  </div>
                  {/* Show all lots for this item */}
                  {[...new Set(latest.filter(r=>r.item===selected.item).map(r=>r.lot))].map(lot=>{
                    const coa=coaFiles[lot];
                    const lotRow=latest.find(r=>r.lot===lot);
                    return(
                      <div key={lot} className="coa-lot-item">
                        <div>
                          <div className="coa-lot-t">Lot {lot}</div>
                          <div className="coa-lot-s">{lotRow?.supplier} · Age {lotRow?.age}d · {fmtN(lotRow?.qty)} L</div>
                          {coa&&<div style={{fontSize:10,color:"#10B981",marginTop:2}}>✓ {coa.name} · uploaded {coa.uploadedAt}</div>}
                        </div>
                        <div className="coa-lot-btns">
                          {coa&&(
                            <a href={coa.url} target="_blank" rel="noreferrer" className="btn-coa-view" onClick={e=>e.stopPropagation()}>
                              <I.Eye/> View
                            </a>
                          )}
                          <COAUploadButton lot={lot} onUpload={handleCOAUpload}/>
                        </div>
                      </div>
                    );
                  })}
                  {latest.filter(r=>r.item===selected.item).length===0&&(
                    <div className="no-coa">No lots found for this material in current stock.</div>
                  )}
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* ── UPLOAD MODAL ── */}
      {uploadOpen&&<UploadModal onClose={()=>setUpload(false)} onImport={handleImport}/>}

      {/* ── TOAST ── */}
      {toast&&<div className="toast"><span style={{fontSize:16}}>✓</span><span style={{color:toast.c}}>{toast.msg}</span></div>}
    </>
  );
}

/* ─── COA BUTTON (inline in table/card) ────────────────────────────────────── */
function COAButton({ lot, hasCOA, onUpload, onView }) {
  const ref = useRef();
  return (
    <div style={{display:"flex",alignItems:"center",gap:4}}>
      {hasCOA&&(
        <button className="coa-btn has" onClick={e=>{e.stopPropagation();onView();}}>
          <I.Eye/> View
        </button>
      )}
      <button className={`coa-btn ${hasCOA?"":""}`} onClick={e=>{e.stopPropagation();ref.current?.click();}}>
        <I.Upload/> {hasCOA?"Re-upload":"COA"}
        <input ref={ref} type="file" accept=".pdf,.jpg,.png,.jpeg" style={{display:"none"}} onChange={e=>{const f=e.target.files[0];if(f)onUpload(lot,f);e.target.value="";}} onClick={e=>e.stopPropagation()}/>
      </button>
    </div>
  );
}

/* ─── COA UPLOAD BUTTON (in detail panel) ──────────────────────────────────── */
function COAUploadButton({ lot, onUpload }) {
  const ref = useRef();
  return (
    <button className="btn-coa-up" onClick={e=>{e.stopPropagation();ref.current?.click();}}>
      <I.Upload/> Upload COA
      <input ref={ref} type="file" accept=".pdf,.jpg,.png,.jpeg" style={{display:"none"}} onChange={e=>{const f=e.target.files[0];if(f)onUpload(lot,f);e.target.value="";}} onClick={e=>e.stopPropagation()}/>
    </button>
  );
}

/* ─── UPLOAD MODAL ──────────────────────────────────────────────────────────── */
function UploadModal({ onClose, onImport }) {
  const [file,    setFile]    = useState(null);
  const [drag,    setDrag]    = useState(false);
  const [prog,    setProg]    = useState(0);
  const [parsing, setParsing] = useState(false);
  const [parsed,  setParsed]  = useState(null);
  const [uploadDate, setUploadDate] = useState(todayS());
  const ref = useRef();

  const process = async f => {
    if (!f || f.type !== "application/pdf") return;
    setFile(f); setParsed(null); setParsing(true); setProg(10);
    try {
      setProg(30);
      const rows = await parsePDF(f, uploadDate);
      setProg(100);
      setParsed({ rows, count: rows.length });
    } catch(e) {
      console.error("PDF parse error:", e);
      setParsed({ rows:[], count:0, error: e.message });
    }
    setParsing(false);
  };

  return (
    <div className="uov" onClick={e=>e.target===e.currentTarget&&onClose()}>
      <div className="upanel">
        <div className="um-t">📄 Import Stock PDF</div>
        <div className="um-s">
          Upload your daily stock report PDF. The system uses column-position parsing
          (calibrated to your Excel Print-to-PDF format) to correctly separate
          Item Name, Supplier, Age, Lot, Drums and Qty — even when they appear on the same line.
        </div>

        {/* Upload date */}
        <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:14}}>
          <span style={{fontSize:12,color:"var(--mu)",fontWeight:600}}>Report Date:</span>
          <input type="date" value={uploadDate} onChange={e=>setUploadDate(e.target.value)}
            style={{background:"var(--s2)",border:"1.5px solid var(--bd)",borderRadius:8,padding:"5px 10px",color:"var(--tx)",fontSize:12,outline:"none",fontFamily:"Nunito"}}/>
          <span style={{fontSize:11,color:"var(--dm)"}}>Set the date this stock report was generated</span>
        </div>

        {!file ? (
          <div className={`dropz ${drag?"drag":""}`}
            onDragOver={e=>{e.preventDefault();setDrag(true);}}
            onDragLeave={()=>setDrag(false)}
            onDrop={e=>{e.preventDefault();setDrag(false);process(e.dataTransfer.files[0]);}}
            onClick={()=>ref.current?.click()}>
            <div className="dz-ico">📂</div>
            <div className="dz-t">Drop your stock PDF here</div>
            <div className="dz-s">or click to browse — matches Ankleshwar Inventory Excel PDF format</div>
            <input ref={ref} type="file" accept=".pdf" style={{display:"none"}} onChange={e=>process(e.target.files[0])}/>
          </div>
        ) : (
          <div className="fprev">
            <span style={{fontSize:22}}>📄</span>
            <div><div className="fprev-n">{file.name}</div><div className="fprev-s">{(file.size/1024).toFixed(1)} KB</div></div>
            <button className="fprev-rm" onClick={()=>{setFile(null);setParsed(null);setProg(0);}}>
              <I.X/>
            </button>
          </div>
        )}

        {parsing&&(
          <div>
            <div style={{fontSize:11,color:"var(--mu)",marginBottom:4}}>Parsing with column-position algorithm… {prog}%</div>
            <div className="prog-bg"><div className="prog-fill" style={{width:`${prog}%`}}/></div>
          </div>
        )}

        {parsed&&(
          parsed.count>0 ? (
            <>
              <div className="pok">
                <div className="pok-t">✓ Parsed {parsed.count} stock records for {uploadDate}</div>
                <div className="pok-s">Preview of first 5 rows below. Click Import to update the dashboard.</div>
              </div>
              {/* Preview table */}
              <div className="pdebug">
                <table>
                  <thead><tr><th>Item</th><th>Supplier</th><th>Lot</th><th>Age</th><th>Qty</th></tr></thead>
                  <tbody>
                    {parsed.rows.slice(0,5).map((r,i)=>(
                      <tr key={i}><td>{r.item}</td><td>{r.supplier}</td><td style={{fontFamily:"DM Mono"}}>{r.lot}</td><td>{r.age}</td><td>{fmtN(r.qty)}</td></tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          ) : (
            <div className="perr">
              <div className="perr-t">⚠ Could not parse this PDF {parsed.error?`— ${parsed.error}`:""}</div>
              <div className="perr-s">
                The PDF may be scanned (image-only) rather than text-based, or the column layout differs from the expected format.
                The sample data (03-Mar-2026) is already loaded for reference.
              </div>
            </div>
          )
        )}

        <div className="fmtbox">
          <strong>Expected columns (left → right):</strong>
          &nbsp;Item Name · Supplier · Age · Lot No. · U1 Drums · U1 Qty · U2 Drums · U2 Qty · Total Drums · Total Qty<br/>
          <span style={{marginTop:4,display:"block"}}>
            Parser is calibrated to your <em>Ankleshwar Inventory--Updated.xlsx</em> Print-to-PDF format.
            Multi-row items (continuation rows with just a new lot) are handled correctly.
          </span>
        </div>

        <div className="uma">
          <button className="btn-sec" onClick={onClose}>Cancel</button>
          <button className="btn-pri"
            disabled={!parsed||parsed.count===0}
            onClick={()=>parsed?.count>0&&onImport(parsed.rows,file.name,uploadDate)}>
            Import {parsed?.count>0?`${parsed.count} Records`:""}
          </button>
        </div>
      </div>
    </div>
  );
}
