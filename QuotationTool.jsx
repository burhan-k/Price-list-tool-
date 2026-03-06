import { useState, useMemo, useEffect, useCallback, useRef } from "react";

// ─── SheetJS ──────────────────────────────────────────────────────────────────
function useSheetJS() {
  const [ready, setReady] = useState(!!window.XLSX);
  useEffect(() => {
    if (window.XLSX) { setReady(true); return; }
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
    s.onload = () => setReady(true);
    document.head.appendChild(s);
  }, []);
  return ready;
}

// ─── Persistence (artifact storage API with chunking for large datasets) ────────
const CHUNK_SIZE = 400;
async function saveData(products) {
  try {
    const numChunks = Math.ceil(products.length / CHUNK_SIZE) || 1;
    await window.storage.set("catalog_meta", JSON.stringify({ numChunks, count: products.length }));
    for (let i = 0; i < numChunks; i++) {
      await window.storage.set("catalog_c" + i, JSON.stringify(products.slice(i * CHUNK_SIZE, (i + 1) * CHUNK_SIZE)));
    }
    // Remove stale chunks from smaller previous saves
    for (let i = numChunks; i < numChunks + 10; i++) {
      try { await window.storage.delete("catalog_c" + i); } catch {}
    }
  } catch (e) { console.warn("Storage save failed:", e); }
}
async function loadData() {
  try {
    const meta = await window.storage.get("catalog_meta");
    if (!meta) return null;
    const { numChunks } = JSON.parse(meta.value);
    const all = [];
    for (let i = 0; i < numChunks; i++) {
      const chunk = await window.storage.get("catalog_c" + i);
      if (chunk) all.push(...JSON.parse(chunk.value));
    }
    return all.length > 0 ? all : null;
  } catch { return null; }
}
async function clearStoredData() {
  try {
    const meta = await window.storage.get("catalog_meta");
    if (meta) {
      const { numChunks } = JSON.parse(meta.value);
      for (let i = 0; i < numChunks; i++) { try { await window.storage.delete("catalog_c" + i); } catch {} }
    }
    await window.storage.delete("catalog_meta");
  } catch {}
}

// ─── Helpers ──────────────────────────────────────────────────────────────────
function sheetUrlToCsvUrl(url) {
  const m = url.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (!m) return null;
  const gid = (url.match(/[#&?]gid=(\d+)/) || [])[1];
  return gid
    ? `https://docs.google.com/spreadsheets/d/${m[1]}/export?format=csv&gid=${gid}`
    : `https://docs.google.com/spreadsheets/d/${m[1]}/export?format=csv`;
}
function splitCSV(line) {
  const cols = []; let cur = "", inQ = false;
  for (const ch of line) {
    if (ch === '"') inQ = !inQ;
    else if (ch === ',' && !inQ) { cols.push(cur.trim()); cur = ""; }
    else cur += ch;
  }
  return [...cols, cur.trim()];
}
function parseCSV(text, brandOverride) {
  const lines = text.trim().split(/\r?\n/);
  if (lines.length < 2) return [];
  const hasBrand = lines[0].toLowerCase().includes("brand");
  return lines.slice(1).flatMap(l => {
    const c = splitCSV(l);
    if (!c[0]) return [];
    return [{ id: crypto.randomUUID(), brand: hasBrand ? (c[3] || brandOverride || "—") : (brandOverride || "—"), product: c[0], size: c[1] || "", price: parseFloat((c[2] || "0").replace(/[^0-9.]/g, "")) || 0 }];
  });
}
function parseExcel(wb) {
  const XLSX = window.XLSX; const rows = [];
  for (const name of wb.SheetNames) {
    const json = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: "" });
    if (!json.length) continue;
    const first = json[0].map(c => String(c).toLowerCase().trim());
    const isHdr = first.some(c => ["product","name","item","size","price","brand"].includes(c));
    let cp = 0, cs = 1, cpr = 2, cb = -1;
    if (isHdr) first.forEach((h, i) => {
      if (h.includes("product")||h.includes("name")||h.includes("item")) cp = i;
      if (h.includes("size")||h.includes("unit")) cs = i;
      if (h.includes("price")||h.includes("cost")||h.includes("rate")) cpr = i;
      if (h.includes("brand")||h.includes("make")) cb = i;
    });
    for (let i = isHdr ? 1 : 0; i < json.length; i++) {
      const r = json[i];
      const product = String(r[cp] || "").trim();
      if (!product) continue;
      rows.push({ id: crypto.randomUUID(), brand: cb >= 0 ? String(r[cb] || name).trim() : name, product, size: String(r[cs] || "").trim(), price: parseFloat(String(r[cpr] || "0").replace(/[^0-9.]/g, "")) || 0 });
    }
  }
  return rows;
}

const fmt = n => `₹${Number(n).toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
const GST = 0.18;
const REFRESH_OPTIONS = [{ label: "Off", value: 0 }, { label: "30s", value: 30 }, { label: "1 min", value: 60 }, { label: "5 min", value: 300 }];
const ADMIN_USER = "admin";
const ADMIN_PASS = "admin123";

// ─── PDF via Blob + hidden iframe print (works in sandboxed iframes) ──────────
function printQuotePDF(quote, subtotal, gstAmt, grandTotal) {
  const now = new Date().toLocaleString("en-IN");
  const rows = quote.map(q => `
    <tr>
      <td>${q.brand}</td>
      <td>${q.product}${q.size ? ` <span class="size">(${q.size})</span>` : ""}</td>
      <td class="right">${q.qty}</td>
      <td class="right">${fmt(q.price)}</td>
      <td class="right disc">${q.discountPct > 0 ? q.discountPct + "%" : "&mdash;"}</td>
      <td class="right">${fmt(q.discountedPrice)}</td>
      <td class="right bold">${fmt(q.discountedPrice * q.qty)}</td>
    </tr>`).join("");

  const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Quotation</title>
  <style>
    @page{size:A4 landscape;margin:16mm}
    *{box-sizing:border-box;margin:0;padding:0}
    body{font-family:Arial,Helvetica,sans-serif;font-size:10.5px;color:#111;padding:0}
    .header{margin-bottom:18px}
    h1{font-size:20px;font-weight:700;letter-spacing:1px;margin-bottom:3px}
    .meta{color:#888;font-size:9.5px}
    table{width:100%;border-collapse:collapse;margin-bottom:20px}
    thead tr{background:#111}
    th{color:#fff;padding:7px 9px;text-align:left;font-size:9px;letter-spacing:.6px;text-transform:uppercase;white-space:nowrap}
    td{padding:7px 9px;border-bottom:1px solid #f0f0f0;vertical-align:top}
    tbody tr:nth-child(even) td{background:#fafafa}
    .right{text-align:right}
    .bold{font-weight:700}
    .disc{color:#d97706;font-weight:600}
    .size{color:#aaa;font-size:9px}
    .summary-wrap{display:flex;justify-content:flex-end;margin-top:4px}
    .summary{width:270px;border:1px solid #e0e0e0;border-radius:6px;overflow:hidden}
    .sr{display:flex;justify-content:space-between;align-items:center;padding:8px 13px;border-bottom:1px solid #ebebeb;font-size:11px}
    .sr.total{background:#111;color:#fff;border-bottom:none;font-weight:700;font-size:12px}
    .sr-label{color:#666}
    .sr.total .sr-label{color:#ccc}
  </style></head><body>
  <div class="header">
    <h1>QUOTATION</h1>
    <div class="meta">Generated: ${now} &nbsp;&bull;&nbsp; ${quote.length} item${quote.length!==1?"s":""} &nbsp;&bull;&nbsp; ${quote.reduce((s,q)=>s+q.qty,0)} units</div>
  </div>
  <table>
    <thead><tr>
      <th>Brand</th><th>Product</th>
      <th class="right">Qty</th><th class="right">Unit Price</th>
      <th class="right">Disc %</th><th class="right">Net Price</th>
      <th class="right">Line Total</th>
    </tr></thead>
    <tbody>${rows}</tbody>
  </table>
  <div class="summary-wrap"><div class="summary">
    <div class="sr"><span class="sr-label">Subtotal (Before Tax)</span><span>${fmt(subtotal)}</span></div>
    <div class="sr"><span class="sr-label">GST @ 18%</span><span>${fmt(gstAmt)}</span></div>
    <div class="sr total"><span class="sr-label">Total (After Tax)</span><span>${fmt(grandTotal)}</span></div>
  </div></div>
  </body></html>`;

  // Create blob URL and use a hidden iframe to trigger print
  const blob = new Blob([html], { type: "text/html" });
  const url = URL.createObjectURL(blob);

  const iframe = document.createElement("iframe");
  iframe.style.cssText = "position:fixed;top:-9999px;left:-9999px;width:1px;height:1px;border:none;opacity:0";
  iframe.src = url;
  document.body.appendChild(iframe);

  iframe.onload = () => {
    try {
      iframe.contentWindow.focus();
      iframe.contentWindow.print();
    } catch(e) {
      // Fallback: open blob URL as a new tab for manual print
      const a = document.createElement("a");
      a.href = url;
      a.target = "_blank";
      a.rel = "noopener";
      a.click();
    }
    setTimeout(() => {
      document.body.removeChild(iframe);
      URL.revokeObjectURL(url);
    }, 5000);
  };
}

// ─── Icons ────────────────────────────────────────────────────────────────────
const CartIcon = ({ count }) => (
  <div style={{ position: "relative", display: "inline-flex" }}>
    <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round">
      <path d="M6 2L3 6v14a2 2 0 002 2h14a2 2 0 002-2V6l-3-4z"/><line x1="3" y1="6" x2="21" y2="6"/><path d="M16 10a4 4 0 01-8 0"/>
    </svg>
    {count > 0 && <span style={{ position:"absolute", top:-7, right:-7, background:"#111", color:"#fff", borderRadius:"50%", width:17, height:17, fontSize:10, display:"flex", alignItems:"center", justifyContent:"center", fontWeight:700 }}>{count > 99 ? "99+" : count}</span>}
  </div>
);

function Btn({ onClick, disabled, variant = "primary", size = "md", children, style: s = {} }) {
  const base = { border:"none", borderRadius:7, cursor: disabled ? "not-allowed" : "pointer", fontFamily:"inherit", fontWeight:500, display:"inline-flex", alignItems:"center", gap:6, transition:"all 0.15s", ...s };
  const sizes = { sm:{ padding:"5px 12px", fontSize:12 }, md:{ padding:"9px 18px", fontSize:13 }, lg:{ padding:"12px 24px", fontSize:14 } };
  const variants = {
    primary: { background: disabled ? "#ddd" : "#111", color: disabled ? "#aaa" : "#fff" },
    ghost:   { background:"transparent", color:"#555", border:"1px solid #e0e0e0" },
    danger:  { background:"#fff0f0", color:"#d00", border:"1px solid #fdd" },
  };
  return <button onClick={disabled ? undefined : onClick} style={{ ...base, ...sizes[size], ...variants[variant] }}>{children}</button>;
}

// ─── Main ─────────────────────────────────────────────────────────────────────
export default function App() {
  const xlsxReady = useSheetJS();

  const [storageLoaded, setStorageLoaded] = useState(false);
  const [page, setPage] = useState("catalog");
  const [isAdmin, setIsAdmin] = useState(false);
  const [loginUser, setLoginUser] = useState("");
  const [loginPass, setLoginPass] = useState("");
  const [loginErr, setLoginErr] = useState("");

  const [data, setData] = useState([]);
  const [dataSource, setDataSource] = useState(null);
  const [showImport, setShowImport] = useState(true);
  const [importTab, setImportTab] = useState("sheets");
  const [filters, setFilters] = useState({ brand:"", product:"", size:"", price:"" });
  const [discount, setDiscount] = useState(0);
  const [quote, setQuote] = useState([]);
  const [quantities, setQuantities] = useState({});
  const [copied, setCopied] = useState(false);

  const [sheetUrl, setSheetUrl] = useState("");
  const [brandOverride, setBrandOverride] = useState("");
  const [refreshInterval, setRefreshInterval] = useState(0);
  const [fetchStatus, setFetchStatus] = useState("idle");
  const [fetchError, setFetchError] = useState("");
  const [lastFetched, setLastFetched] = useState(null);
  const intervalRef = useRef(null);

  const [excelFile, setExcelFile] = useState(null);
  const [excelSheets, setExcelSheets] = useState([]);
  const [excelSelected, setExcelSelected] = useState([]);
  const [excelWb, setExcelWb] = useState(null);
  const [excelStatus, setExcelStatus] = useState("idle");
  const [excelError, setExcelError] = useState("");
  const [dragOver, setDragOver] = useState(false);
  const fileRef = useRef(null);

  const [deleteSelected, setDeleteSelected] = useState(new Set());
  const [confirmClearAll, setConfirmClearAll] = useState(false);

  // ── Load persisted data on mount ──
  useEffect(() => {
    loadData().then(saved => {
      if (saved && saved.length > 0) {
        setData(saved);
        setDataSource("stored");
        setShowImport(false);
      }
      setStorageLoaded(true);
    });
  }, []);

  // ── Persist whenever data changes (after initial load) ──
  useEffect(() => {
    if (!storageLoaded) return;
    if (data.length > 0) saveData(data);
    else clearStoredData();
  }, [data, storageLoaded]);

  const discPct = Math.min(Math.max(parseFloat(discount) || 0, 0), 100);
  const discMult = 1 - discPct / 100;

  // ── Login ──
  function handleLogin(e) {
    e.preventDefault();
    if (loginUser === ADMIN_USER && loginPass === ADMIN_PASS) {
      setIsAdmin(true); setLoginErr(""); setPage("admin"); setLoginUser(""); setLoginPass("");
    } else setLoginErr("Invalid username or password.");
  }

  // ── Fetch Google Sheet ──
  const fetchSheet = useCallback(async (url, brand) => {
    const csvUrl = sheetUrlToCsvUrl(url);
    if (!csvUrl) { setFetchError("Invalid URL."); setFetchStatus("error"); return; }
    setFetchStatus("loading"); setFetchError("");
    try {
      const res = await fetch(csvUrl);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const text = await res.text();
      if (text.includes("<html")) throw new Error("Sheet is private — Share → Anyone with the link → Viewer.");
      const rows = parseCSV(text, brand);
      if (!rows.length) throw new Error("No data found. Columns: A=Product, B=Size, C=Price.");
      setData(rows); setDataSource("sheets"); setLastFetched(new Date()); setFetchStatus("ok"); setShowImport(false);
    } catch (e) { setFetchError(e.message); setFetchStatus("error"); }
  }, []);

  useEffect(() => {
    if (intervalRef.current) clearInterval(intervalRef.current);
    if (dataSource === "sheets" && refreshInterval > 0 && sheetUrl)
      intervalRef.current = setInterval(() => fetchSheet(sheetUrl, brandOverride), refreshInterval * 1000);
    return () => clearInterval(intervalRef.current);
  }, [dataSource, refreshInterval, sheetUrl, brandOverride, fetchSheet]);

  // ── Excel ──
  function handleFile(file) {
    if (!file || !xlsxReady) return;
    setExcelError(""); setExcelStatus("idle"); setExcelWb(null); setExcelSheets([]); setExcelSelected([]);
    const ext = file.name.split(".").pop().toLowerCase();
    if (!["xlsx","xls","xlsm","csv"].includes(ext)) { setExcelError("Use .xlsx, .xls, .xlsm, or .csv"); return; }
    setExcelFile(file);
    const reader = new FileReader();
    reader.onload = e => {
      try {
        const wb = window.XLSX.read(new Uint8Array(e.target.result), { type:"array" });
        setExcelWb(wb); setExcelSheets(wb.SheetNames); setExcelSelected(wb.SheetNames); setExcelStatus("parsed");
      } catch (err) { setExcelError(err.message); setExcelStatus("error"); }
    };
    reader.readAsArrayBuffer(file);
  }
  function loadExcel() {
    if (!excelWb || !excelSelected.length) return;
    const rows = parseExcel({ SheetNames: excelSelected, Sheets: excelWb.Sheets });
    if (!rows.length) { setExcelError("No data rows found."); return; }
    setData(rows); setDataSource("excel"); setShowImport(false);
  }

  const filtered = useMemo(() => data.filter(r =>
    r.brand.toLowerCase().includes(filters.brand.toLowerCase()) &&
    r.product.toLowerCase().includes(filters.product.toLowerCase()) &&
    r.size.toLowerCase().includes(filters.size.toLowerCase()) &&
    (filters.price === "" || r.price.toString().includes(filters.price))
  ), [data, filters]);

  // ── Quote ──
  function addToQuote(row) {
    const qty = Math.max(1, parseInt(quantities[row.id] || 1));
    const discountedPrice = parseFloat((row.price * discMult).toFixed(2));
    setQuote(prev => {
      const ex = prev.find(q => q.id === row.id);
      if (ex) return prev.map(q => q.id === row.id ? { ...q, qty: q.qty + qty, discountedPrice, discountPct: discPct } : q);
      return [...prev, { ...row, qty, discountedPrice, discountPct: discPct }];
    });
    setQuantities(q => ({ ...q, [row.id]: 1 }));
  }
  function removeFromQuote(id) { setQuote(p => p.filter(q => q.id !== id)); }
  function updateQty(id, v) { const n = parseInt(v); if (n >= 1) setQuote(p => p.map(q => q.id === id ? { ...q, qty: n } : q)); }

  const subtotal = quote.reduce((s, q) => s + q.discountedPrice * q.qty, 0);
  const gstAmt = subtotal * GST;
  const grandTotal = subtotal + gstAmt;
  const quoteCount = quote.reduce((s, q) => s + q.qty, 0);

  // ── Copy ──
  function copyQuote() {
    const now = new Date().toLocaleString("en-IN");
    const lines = [
      "QUOTATION", "═".repeat(95), `Generated: ${now}`, "",
      `${"BRAND".padEnd(16)}  ${"PRODUCT".padEnd(26)}  ${"SIZE".padEnd(14)}  ${"QTY".padEnd(4)}  ${"UNIT(₹)".padEnd(13)}  ${"DISC%".padEnd(6)}  ${"NET UNIT".padEnd(13)}  LINE TOTAL`,
      "─".repeat(95),
      ...quote.map(q =>
        `${q.brand.padEnd(16)}  ${q.product.padEnd(26)}  ${q.size.padEnd(14)}  ${String(q.qty).padEnd(4)}  ${q.price.toFixed(2).padEnd(13)}  ${(q.discountPct+"%").padEnd(6)}  ${q.discountedPrice.toFixed(2).padEnd(13)}  ${(q.discountedPrice*q.qty).toFixed(2)}`
      ),
      "─".repeat(95),
      `${"".padEnd(78)} Subtotal: ₹${subtotal.toFixed(2)}`,
      `${"".padEnd(74)} GST @18%: ₹${gstAmt.toFixed(2)}`,
      `${"".padEnd(77)} TOTAL:    ₹${grandTotal.toFixed(2)}`,
    ];
    navigator.clipboard.writeText(lines.join("\n"));
    setCopied(true); setTimeout(() => setCopied(false), 2500);
  }

  // ── Export Excel ──
  function exportExcel() {
    if (!xlsxReady) return;
    const XLSX = window.XLSX;
    const ws = XLSX.utils.aoa_to_sheet([
      ["QUOTATION"],
      ["Generated", new Date().toLocaleString("en-IN")],
      [],
      ["Brand","Product","Size","Qty","Unit Price (₹)","Discount %","Discounted Price (₹)","Line Total (₹)"],
      ...quote.map(q => [q.brand, q.product, q.size, q.qty, q.price, q.discountPct, q.discountedPrice, parseFloat((q.discountedPrice*q.qty).toFixed(2))]),
      [],
      ["","","","","","","Subtotal (Before Tax)", parseFloat(subtotal.toFixed(2))],
      ["","","","","","","GST @ 18%",             parseFloat(gstAmt.toFixed(2))],
      ["","","","","","","Grand Total (After Tax)",parseFloat(grandTotal.toFixed(2))],
    ]);
    ws["!cols"] = [14,28,14,6,16,12,22,16].map(w => ({ wch: w }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Quotation");
    XLSX.writeFile(wb, `Quotation_${Date.now()}.xlsx`);
  }

  // ── Export PDF (browser print) ──
  function exportPDF() {
    printQuotePDF(quote, subtotal, gstAmt, grandTotal);
  }

  // ── Admin delete ──
  function toggleDel(id) { setDeleteSelected(p => { const n = new Set(p); n.has(id) ? n.delete(id) : n.add(id); return n; }); }
  function deleteSelected_() {
    setData(p => p.filter(r => !deleteSelected.has(r.id)));
    setQuote(p => p.filter(q => !deleteSelected.has(q.id)));
    setDeleteSelected(new Set());
  }
  function deleteAll() {
    setData([]); setQuote([]); setDeleteSelected(new Set());
    setDataSource(null); setShowImport(true); clearStoredData();
    setConfirmClearAll(false);
  }
  function selectAll() { setDeleteSelected(new Set(filtered.map(r => r.id))); }

  // ── Shared layout ──
  const NAV_H = 60;
  const navStyle = { position:"sticky", top:0, zIndex:50, background:"#fff", borderBottom:"1px solid #ebebeb", height:NAV_H, display:"flex", alignItems:"center", padding:"0 36px", gap:12 };
  const CSS = `
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600&display=swap');
    *{box-sizing:border-box;margin:0;padding:0} body{background:#fff}
    input::placeholder{color:#c0c0c0}
    input[type=number]::-webkit-inner-spin-button{opacity:0.4}
    ::-webkit-scrollbar{width:4px} ::-webkit-scrollbar-thumb{background:#e0e0e0;border-radius:4px}
    .rh:hover td{background:#fafafa!important}
    @keyframes spin{to{transform:rotate(360deg)}} .spin{display:inline-block;animation:spin 0.8s linear infinite}
    .dz:hover,.dz.over{border-color:#111!important;background:#fafafa!important}
    .chip:hover{opacity:0.8}
    .del-row:hover td{background:#fff8f8!important;cursor:pointer}
    .del-row.sel td{background:#fff0f0!important}
    .add-btn:hover{background:#111!important;color:#fff!important}
    input:focus{outline:none;border-color:#111!important}
    .xbtn:hover{background:#f4f4f4!important}
  `;

  if (!storageLoaded) return (
    <div style={{ minHeight:"100vh", display:"flex", alignItems:"center", justifyContent:"center", fontFamily:"Inter,system-ui,sans-serif", color:"#aaa", fontSize:14 }}>
      <style>{CSS}</style>
      <span className="spin" style={{ marginRight:10 }}>⟳</span> Loading…
    </div>
  );

  // ═══════════════════════════════════════════════════════════════════════════
  // LOGIN PAGE
  // ═══════════════════════════════════════════════════════════════════════════
  if (page === "login") return (
    <div style={{ minHeight:"100vh", background:"#fff", fontFamily:"'Inter',system-ui,sans-serif" }}>
      <style>{CSS}</style>
      <div style={navStyle}>
        <button onClick={() => setPage("catalog")} style={{ display:"flex", alignItems:"center", gap:6, background:"none", border:"none", cursor:"pointer", color:"#888", fontSize:13, fontFamily:"inherit" }}>
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="15 18 9 12 15 6"/></svg>
          Back to Catalog
        </button>
      </div>
      <div style={{ display:"flex", alignItems:"center", justifyContent:"center", minHeight:"calc(100vh - 60px)" }}>
        <div style={{ width:360, padding:"40px 36px", border:"1px solid #ebebeb", borderRadius:14 }}>
          <div style={{ textAlign:"center", marginBottom:28 }}>
            <div style={{ width:44, height:44, background:"#111", borderRadius:10, display:"flex", alignItems:"center", justifyContent:"center", margin:"0 auto 14px" }}>
              <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#fff" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0110 0v4"/>
              </svg>
            </div>
            <div style={{ fontSize:18, fontWeight:600 }}>Admin Login</div>
            <div style={{ fontSize:13, color:"#aaa", marginTop:4 }}>Manage and delete products</div>
          </div>
          <form onSubmit={handleLogin} style={{ display:"flex", flexDirection:"column", gap:12 }}>
            <div>
              <div style={{ fontSize:11, fontWeight:600, color:"#888", letterSpacing:0.5, marginBottom:6, textTransform:"uppercase" }}>Username</div>
              <input value={loginUser} onChange={e => { setLoginUser(e.target.value); setLoginErr(""); }} placeholder="Enter username" autoComplete="username"
                style={{ width:"100%", padding:"10px 13px", border:"1px solid #e0e0e0", borderRadius:7, fontSize:13, fontFamily:"inherit", color:"#111" }} />
            </div>
            <div>
              <div style={{ fontSize:11, fontWeight:600, color:"#888", letterSpacing:0.5, marginBottom:6, textTransform:"uppercase" }}>Password</div>
              <input type="password" value={loginPass} onChange={e => { setLoginPass(e.target.value); setLoginErr(""); }} placeholder="Enter password" autoComplete="current-password"
                style={{ width:"100%", padding:"10px 13px", border:"1px solid #e0e0e0", borderRadius:7, fontSize:13, fontFamily:"inherit", color:"#111" }} />
            </div>
            {loginErr && <div style={{ fontSize:12, color:"#d00", background:"#fff0f0", border:"1px solid #fdd", borderRadius:6, padding:"8px 12px" }}>{loginErr}</div>}
            <button type="submit" style={{ marginTop:4, padding:"11px", background:"#111", border:"none", borderRadius:7, color:"#fff", fontSize:14, fontWeight:500, cursor:"pointer", fontFamily:"inherit" }}>Sign In</button>
          </form>
          <div style={{ marginTop:18, padding:"10px 13px", background:"#fafafa", borderRadius:7, fontSize:11, color:"#bbb" }}>
            Default: <span style={{ color:"#888" }}>admin</span> / <span style={{ color:"#888" }}>admin123</span>
          </div>
        </div>
      </div>
    </div>
  );

  // ═══════════════════════════════════════════════════════════════════════════
  // QUOTE PAGE
  // ═══════════════════════════════════════════════════════════════════════════
  if (page === "quote") return (
    <div style={{ minHeight:"100vh", background:"#fff", fontFamily:"'Inter',system-ui,sans-serif" }}>
      <style>{CSS}</style>
      <div style={navStyle}>
        <button onClick={() => setPage("catalog")} style={{ display:"flex", alignItems:"center", gap:6, background:"none", border:"none", cursor:"pointer", color:"#888", fontSize:13, fontFamily:"inherit" }}>
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="15 18 9 12 15 6"/></svg>
          Back to Catalog
        </button>
        <div style={{ flex:1, textAlign:"center", fontSize:15, fontWeight:600 }}>Quotation</div>
        <div style={{ width:130 }}/>
      </div>

      <div style={{ maxWidth:960, margin:"0 auto", padding:"40px 24px" }}>
        {quote.length === 0 ? (
          <div style={{ textAlign:"center", padding:"80px 0" }}>
            <div style={{ fontSize:44, marginBottom:14 }}>🛒</div>
            <div style={{ fontSize:15, fontWeight:500, color:"#444", marginBottom:8 }}>Your quote is empty</div>
            <div style={{ fontSize:13, color:"#aaa", marginBottom:24 }}>Go back and click "Add to Quote" on products.</div>
            <Btn onClick={() => setPage("catalog")}>Browse Catalog</Btn>
          </div>
        ) : (<>
          {/* Table header */}
          <div style={{ display:"grid", gridTemplateColumns:"1fr 70px 100px 66px 100px 106px 32px", gap:8, padding:"0 0 10px", borderBottom:"2px solid #111", fontSize:11, fontWeight:600, color:"#999", letterSpacing:0.5, textTransform:"uppercase" }}>
            <div>Product</div><div style={{ textAlign:"center" }}>Qty</div>
            <div style={{ textAlign:"right" }}>Unit Price</div><div style={{ textAlign:"right" }}>Disc</div>
            <div style={{ textAlign:"right" }}>Net Price</div><div style={{ textAlign:"right" }}>Line Total</div><div/>
          </div>

          {quote.map(q => (
            <div key={q.id} style={{ display:"grid", gridTemplateColumns:"1fr 70px 100px 66px 100px 106px 32px", gap:8, padding:"14px 0", borderBottom:"1px solid #f0f0f0", alignItems:"center" }}>
              <div>
                <div style={{ fontSize:14, fontWeight:500 }}>{q.product}</div>
                <div style={{ fontSize:12, color:"#aaa", marginTop:2 }}>
                  {q.brand}{q.size ? ` · ${q.size}` : ""}
                  {q.discountPct > 0 && <span style={{ marginLeft:8, fontSize:10, background:"#fff7ed", color:"#d97706", border:"1px solid #fed7aa", borderRadius:4, padding:"1px 6px", fontWeight:600 }}>{q.discountPct}% OFF</span>}
                </div>
              </div>
              <div style={{ textAlign:"center" }}>
                <input type="number" min={1} value={q.qty} onChange={e => updateQty(q.id, e.target.value)}
                  style={{ width:54, textAlign:"center", border:"1px solid #e0e0e0", borderRadius:6, padding:"6px 4px", fontSize:13, fontFamily:"inherit", color:"#111" }} />
              </div>
              <div style={{ textAlign:"right", fontSize:13, color: q.discountPct > 0 ? "#bbb" : "#111", textDecoration: q.discountPct > 0 ? "line-through" : "none" }}>{fmt(q.price)}</div>
              <div style={{ textAlign:"right", fontSize:12, color:"#d97706", fontWeight:600 }}>{q.discountPct > 0 ? `-${q.discountPct}%` : "—"}</div>
              <div style={{ textAlign:"right", fontSize:13, fontWeight:500 }}>{fmt(q.discountedPrice)}</div>
              <div style={{ textAlign:"right", fontSize:14, fontWeight:700 }}>{fmt(q.discountedPrice * q.qty)}</div>
              <button onClick={() => removeFromQuote(q.id)}
                style={{ display:"flex", alignItems:"center", justifyContent:"center", background:"none", border:"none", cursor:"pointer", color:"#ddd", padding:4, borderRadius:4 }}
                onMouseEnter={e => e.currentTarget.style.color="#e00"} onMouseLeave={e => e.currentTarget.style.color="#ddd"}>
                <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                  <polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14H6L5 6"/><path d="M9 6V4h6v2"/>
                </svg>
              </button>
            </div>
          ))}

          {/* Summary */}
          <div style={{ display:"flex", justifyContent:"flex-end", marginTop:28 }}>
            <div style={{ width:300 }}>
              <div style={{ border:"1px solid #ebebeb", borderRadius:10, overflow:"hidden" }}>
                <div style={{ display:"flex", justifyContent:"space-between", padding:"12px 16px", borderBottom:"1px solid #ebebeb", background:"#fafafa" }}>
                  <span style={{ fontSize:13, color:"#666" }}>Subtotal (Before Tax)</span>
                  <span style={{ fontSize:13, fontWeight:500 }}>{fmt(subtotal)}</span>
                </div>
                <div style={{ display:"flex", justifyContent:"space-between", padding:"12px 16px", borderBottom:"1px solid #ebebeb", background:"#fafafa" }}>
                  <span style={{ fontSize:13, color:"#888" }}>GST @ 18%</span>
                  <span style={{ fontSize:13, color:"#888" }}>{fmt(gstAmt)}</span>
                </div>
                <div style={{ display:"flex", justifyContent:"space-between", padding:"14px 16px", background:"#111" }}>
                  <span style={{ fontSize:14, fontWeight:600, color:"#fff" }}>Total (After Tax)</span>
                  <span style={{ fontSize:16, fontWeight:700, color:"#fff" }}>{fmt(grandTotal)}</span>
                </div>
              </div>
              <div style={{ fontSize:11, color:"#bbb", marginTop:8, textAlign:"right" }}>
                {quoteCount} unit{quoteCount!==1?"s":""} · {quote.length} line{quote.length!==1?"s":""}
              </div>
            </div>
          </div>

          {/* Actions */}
          <div style={{ display:"flex", gap:8, justifyContent:"flex-end", marginTop:20, flexWrap:"wrap" }}>
            <Btn onClick={() => setQuote([])} variant="ghost">Clear All</Btn>
            <Btn onClick={() => setPage("catalog")} variant="ghost">+ Add More</Btn>

            <button className="xbtn" onClick={exportExcel} disabled={!xlsxReady}
              style={{ display:"inline-flex", alignItems:"center", gap:6, padding:"9px 16px", background:"#fff", border:"1px solid #e0e0e0", borderRadius:7, fontSize:13, cursor: xlsxReady ? "pointer" : "not-allowed", fontFamily:"inherit", fontWeight:500, color:"#166534", transition:"all 0.15s" }}>
              <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><polyline points="14 2 14 8 20 8"/>
                <line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/>
              </svg>
              Save as Excel
            </button>

            <button className="xbtn" onClick={exportPDF}
              style={{ display:"inline-flex", alignItems:"center", gap:6, padding:"9px 16px", background:"#fff", border:"1px solid #e0e0e0", borderRadius:7, fontSize:13, cursor:"pointer", fontFamily:"inherit", fontWeight:500, color:"#991b1b", transition:"all 0.15s" }}>
              <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><polyline points="14 2 14 8 20 8"/>
                <path d="M9 13h1a2 2 0 000-4H9v6m7-6v6m-2-3h2"/>
              </svg>
              Save as PDF
            </button>

            <Btn onClick={copyQuote}>{copied ? "✓ Copied!" : "Copy Text"}</Btn>
          </div>
        </>)}
      </div>
    </div>
  );

  // ═══════════════════════════════════════════════════════════════════════════
  // ADMIN PAGE
  // ═══════════════════════════════════════════════════════════════════════════
  if (page === "admin" && isAdmin) return (
    <div style={{ minHeight:"100vh", background:"#fff", fontFamily:"'Inter',system-ui,sans-serif" }}>
      <style>{CSS}</style>
      <div style={navStyle}>
        <button onClick={() => setPage("catalog")} style={{ display:"flex", alignItems:"center", gap:6, background:"none", border:"none", cursor:"pointer", color:"#888", fontSize:13, fontFamily:"inherit" }}>
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><polyline points="15 18 9 12 15 6"/></svg>
          Catalog
        </button>
        <div style={{ flex:1, fontSize:15, fontWeight:600 }}>Admin — Manage Products</div>
        <div style={{ fontSize:12, color:"#aaa" }}>{data.length} products stored</div>
        <Btn onClick={() => { setIsAdmin(false); setPage("catalog"); setDeleteSelected(new Set()); }} variant="ghost" size="sm">Sign Out</Btn>
      </div>

      <div style={{ padding:"28px 36px" }}>
        {/* Action bar */}
        <div style={{ display:"flex", alignItems:"center", gap:10, marginBottom:16, flexWrap:"wrap" }}>
          <span style={{ fontSize:13, color:"#888" }}>
            {deleteSelected.size > 0 ? <><strong style={{ color:"#111" }}>{deleteSelected.size}</strong> selected</> : "Click rows to select for deletion"}
          </span>
          <div style={{ flex:1 }}/>

          {/* Select / Clear selection */}
          {filtered.length > 0 && deleteSelected.size < filtered.length && (
            <Btn onClick={selectAll} variant="ghost" size="sm">Select All ({filtered.length})</Btn>
          )}
          {deleteSelected.size > 0 && <Btn onClick={() => setDeleteSelected(new Set())} variant="ghost" size="sm">Clear Selection</Btn>}

          {/* Delete selected */}
          {deleteSelected.size > 0 && (
            <Btn onClick={deleteSelected_} variant="danger" size="sm">
              <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14H6L5 6"/><path d="M9 6V4h6v2"/>
              </svg>
              Delete {deleteSelected.size} Selected
            </Btn>
          )}

          {/* Mass delete ALL */}
          {data.length > 0 && !confirmClearAll && (
            <button onClick={() => setConfirmClearAll(true)}
              style={{ display:"inline-flex", alignItems:"center", gap:6, padding:"5px 14px", background:"#111", border:"none", borderRadius:7, color:"#fff", fontSize:12, cursor:"pointer", fontFamily:"inherit", fontWeight:500 }}>
              <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14H6L5 6"/><path d="M9 6V4h6v2"/>
              </svg>
              Delete All Products
            </button>
          )}
          {confirmClearAll && (
            <div style={{ display:"flex", alignItems:"center", gap:8, background:"#fff0f0", border:"1px solid #fdd", borderRadius:8, padding:"6px 12px" }}>
              <span style={{ fontSize:12, color:"#d00", fontWeight:500 }}>Delete ALL {data.length} products?</span>
              <button onClick={deleteAll} style={{ padding:"4px 12px", background:"#d00", border:"none", borderRadius:5, color:"#fff", fontSize:12, cursor:"pointer", fontFamily:"inherit", fontWeight:600 }}>Yes, Delete All</button>
              <button onClick={() => setConfirmClearAll(false)} style={{ padding:"4px 12px", background:"#fff", border:"1px solid #ddd", borderRadius:5, color:"#555", fontSize:12, cursor:"pointer", fontFamily:"inherit" }}>Cancel</button>
            </div>
          )}
        </div>

        {/* Filters */}
        <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:10, marginBottom:14 }}>
          {[{ k:"brand", ph:"Filter brand…" },{ k:"product", ph:"Filter product…" },{ k:"size", ph:"Filter size…" },{ k:"price", ph:"Filter price…" }].map(({ k, ph }) => (
            <input key={k} value={filters[k]} onChange={e => setFilters(f => ({ ...f, [k]:e.target.value }))} placeholder={ph}
              style={{ padding:"8px 12px", border:"1px solid #e8e8e8", borderRadius:7, fontSize:13, fontFamily:"inherit", color:"#111" }} />
          ))}
        </div>

        {data.length === 0 ? (
          <div style={{ textAlign:"center", padding:"60px 0", color:"#ccc", fontSize:13 }}>
            No products stored. <button onClick={() => setPage("catalog")} style={{ background:"none", border:"none", color:"#111", textDecoration:"underline", cursor:"pointer", fontFamily:"inherit", fontSize:13 }}>Import first</button>.
          </div>
        ) : (
          <div style={{ border:"1px solid #ebebeb", borderRadius:10, overflow:"hidden" }}>
            <table style={{ width:"100%", borderCollapse:"collapse", fontSize:13 }}>
              <thead>
                <tr style={{ background:"#fafafa", borderBottom:"1px solid #ebebeb" }}>
                  <th style={{ padding:"11px 14px", width:40 }}>
                    <input type="checkbox" checked={deleteSelected.size === filtered.length && filtered.length > 0}
                      onChange={e => e.target.checked ? selectAll() : setDeleteSelected(new Set())}
                      style={{ cursor:"pointer", width:14, height:14 }} />
                  </th>
                  {["Brand","Product","Size","Unit Price"].map((h, i) => (
                    <th key={i} style={{ padding:"11px 14px", textAlign: i===3 ? "right" : "left", fontSize:11, fontWeight:600, color:"#999", letterSpacing:0.5, textTransform:"uppercase" }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {filtered.length === 0 && <tr><td colSpan={5} style={{ padding:28, textAlign:"center", color:"#ccc" }}>No results.</td></tr>}
                {filtered.map(row => {
                  const sel = deleteSelected.has(row.id);
                  return (
                    <tr key={row.id} className={`del-row${sel?" sel":""}`} onClick={() => toggleDel(row.id)} style={{ borderBottom:"1px solid #f4f4f4" }}>
                      <td style={{ padding:"11px 14px" }} onClick={e => e.stopPropagation()}>
                        <input type="checkbox" checked={sel} onChange={() => toggleDel(row.id)} style={{ cursor:"pointer", width:14, height:14 }} />
                      </td>
                      <td style={{ padding:"11px 14px", color:"#888", fontSize:12 }}>{row.brand}</td>
                      <td style={{ padding:"11px 14px", fontWeight:500 }}>{row.product}</td>
                      <td style={{ padding:"11px 14px", color:"#888" }}>{row.size}</td>
                      <td style={{ padding:"11px 14px", textAlign:"right", fontWeight:500 }}>{fmt(row.price)}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );

  // ═══════════════════════════════════════════════════════════════════════════
  // CATALOG PAGE
  // ═══════════════════════════════════════════════════════════════════════════
  return (
    <div style={{ minHeight:"100vh", background:"#fff", fontFamily:"'Inter',system-ui,sans-serif" }}>
      <style>{CSS}</style>

      <div style={navStyle}>
        <div style={{ fontSize:15, fontWeight:600, flex:1 }}>Product Catalog</div>
        {dataSource && (
          <div style={{ fontSize:12, color:"#bbb" }}>
            {dataSource==="sheets" ? "🔗" : dataSource==="stored" ? "💾" : "📊"} {data.length} products
            {dataSource==="sheets" && lastFetched && <span style={{ marginLeft:4 }}>· {lastFetched.toLocaleTimeString()}</span>}
            {dataSource==="stored" && <span style={{ marginLeft:4 }}>· saved locally</span>}
          </div>
        )}
        <Btn onClick={() => setShowImport(v => !v)} variant={showImport ? "primary" : "ghost"} size="sm">
          {dataSource ? "⟳ Change Source" : "Import Data"}
        </Btn>
        <button onClick={() => setPage(isAdmin ? "admin" : "login")}
          style={{ background:"none", border:"1px solid #e0e0e0", borderRadius:7, padding:"6px 12px", fontSize:12, cursor:"pointer", color: isAdmin ? "#111" : "#aaa", fontFamily:"inherit", display:"flex", alignItems:"center", gap:5 }}>
          <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
            <path d="M20 21v-2a4 4 0 00-4-4H8a4 4 0 00-4 4v2"/><circle cx="12" cy="7" r="4"/>
          </svg>
          {isAdmin ? "Admin" : "Admin Login"}
        </button>
        <button onClick={() => setPage("quote")} style={{ background:"none", border:"none", cursor:"pointer", color: quoteCount > 0 ? "#111" : "#ccc", padding:4 }}>
          <CartIcon count={quoteCount} />
        </button>
      </div>

      {/* Import Panel */}
      {showImport && (
        <div style={{ background:"#fafafa", borderBottom:"1px solid #ebebeb", padding:"22px 36px" }}>
          <div style={{ display:"flex", gap:4, marginBottom:18 }}>
            {[{ id:"sheets", label:"Google Sheets" },{ id:"excel", label:"Excel File" }].map(t => (
              <button key={t.id} onClick={() => setImportTab(t.id)}
                style={{ padding:"6px 16px", borderRadius:6, border:"none", cursor:"pointer", fontFamily:"inherit", fontSize:13, fontWeight:500, background: importTab===t.id ? "#111" : "transparent", color: importTab===t.id ? "#fff" : "#888" }}>
                {t.label}
              </button>
            ))}
          </div>

          {importTab === "sheets" && (
            <div style={{ display:"flex", flexDirection:"column", gap:10, maxWidth:680 }}>
              <div style={{ display:"flex", gap:8 }}>
                <input value={sheetUrl} onChange={e => setSheetUrl(e.target.value)} onKeyDown={e => e.key==="Enter" && fetchSheet(sheetUrl, brandOverride)}
                  placeholder="Paste your Google Sheet URL…"
                  style={{ flex:1, padding:"10px 13px", border:"1px solid #e0e0e0", borderRadius:7, fontSize:13, fontFamily:"inherit", color:"#111", background:"#fff" }} />
                <input value={brandOverride} onChange={e => setBrandOverride(e.target.value)} placeholder="Brand (optional)"
                  style={{ width:160, padding:"10px 13px", border:"1px solid #e0e0e0", borderRadius:7, fontSize:13, fontFamily:"inherit", color:"#111", background:"#fff" }} />
                <button onClick={() => fetchSheet(sheetUrl, brandOverride)} disabled={!sheetUrl || fetchStatus==="loading"}
                  style={{ padding:"10px 20px", background: sheetUrl ? "#111" : "#e0e0e0", border:"none", borderRadius:7, color: sheetUrl ? "#fff" : "#aaa", fontSize:13, fontFamily:"inherit", fontWeight:500, cursor: sheetUrl ? "pointer" : "not-allowed", whiteSpace:"nowrap" }}>
                  {fetchStatus==="loading" ? <span className="spin">⟳</span> : "Load"}
                </button>
              </div>
              <div style={{ display:"flex", alignItems:"center", gap:8, flexWrap:"wrap" }}>
                <span style={{ fontSize:12, color:"#bbb" }}>Auto-refresh:</span>
                {REFRESH_OPTIONS.map(o => (
                  <button key={o.value} onClick={() => setRefreshInterval(o.value)}
                    style={{ padding:"3px 10px", border:`1px solid ${refreshInterval===o.value ? "#111" : "#ddd"}`, borderRadius:20, background: refreshInterval===o.value ? "#111" : "#fff", color: refreshInterval===o.value ? "#fff" : "#888", fontSize:11, cursor:"pointer", fontFamily:"inherit" }}>
                    {o.label}
                  </button>
                ))}
                {fetchStatus==="ok" && <span style={{ fontSize:12, color:"#22a76a" }}>✓ {data.length} products loaded & saved</span>}
                {fetchError && <span style={{ fontSize:12, color:"#d00" }}>⚠ {fetchError}</span>}
              </div>
              <div style={{ fontSize:11, color:"#ccc" }}>Share → Anyone with the link → Viewer &nbsp;·&nbsp; A=Product · B=Size · C=Price · D=Brand (optional)</div>
            </div>
          )}

          {importTab === "excel" && (
            <div style={{ display:"grid", gridTemplateColumns:"260px 1fr", gap:20, maxWidth:680 }}>
              <div>
                <div className={`dz${dragOver?" over":""}`}
                  onDragOver={e => { e.preventDefault(); setDragOver(true); }}
                  onDragLeave={() => setDragOver(false)}
                  onDrop={e => { e.preventDefault(); setDragOver(false); handleFile(e.dataTransfer.files[0]); }}
                  onClick={() => fileRef.current?.click()}
                  style={{ border:"2px dashed #ddd", borderRadius:10, padding:"24px 16px", textAlign:"center", cursor:"pointer", display:"flex", flexDirection:"column", alignItems:"center", gap:8, transition:"all 0.18s" }}>
                  <svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="#ccc" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round">
                    <path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/>
                  </svg>
                  <div style={{ fontSize:13, fontWeight:500, color:"#555" }}>{excelFile ? excelFile.name : "Drop file here"}</div>
                  <div style={{ fontSize:11, color:"#bbb" }}>{excelFile ? `${(excelFile.size/1024).toFixed(1)} KB` : ".xlsx · .xls · .csv"}</div>
                  <input ref={fileRef} type="file" accept=".xlsx,.xls,.xlsm,.csv" style={{ display:"none" }} onChange={e => { handleFile(e.target.files[0]); e.target.value=""; }} />
                </div>
                {excelError && <div style={{ color:"#d00", fontSize:12, marginTop:6 }}>⚠ {excelError}</div>}
              </div>
              <div style={{ display:"flex", flexDirection:"column", gap:10 }}>
                {excelStatus === "parsed" ? (<>
                  <div style={{ fontSize:12, fontWeight:500, color:"#555" }}>Select sheets to import:</div>
                  <div style={{ display:"flex", flexWrap:"wrap", gap:6 }}>
                    {excelSheets.map(name => {
                      const sel = excelSelected.includes(name);
                      return (
                        <div key={name} className="chip" onClick={() => setExcelSelected(p => sel ? p.filter(s=>s!==name) : [...p,name])}
                          style={{ padding:"4px 12px", borderRadius:20, border:`1px solid ${sel?"#111":"#ddd"}`, background: sel?"#111":"#fff", color: sel?"#fff":"#666", fontSize:12, cursor:"pointer", userSelect:"none", transition:"all 0.15s" }}>
                          {name}
                        </div>
                      );
                    })}
                  </div>
                  <div style={{ fontSize:11, color:"#bbb" }}>Sheet tab name = Brand &nbsp;·&nbsp; Data saved automatically after load</div>
                  <Btn onClick={loadExcel} disabled={!excelSelected.length} style={{ marginTop:"auto", width:"fit-content" }}>
                    Load {excelSelected.length} sheet{excelSelected.length!==1?"s":""}
                  </Btn>
                </>) : (
                  <div style={{ flex:1, display:"flex", alignItems:"center", justifyContent:"center", color:"#ddd", fontSize:13, border:"1px dashed #eee", borderRadius:8, minHeight:100 }}>
                    Upload a file to continue
                  </div>
                )}
              </div>
            </div>
          )}
        </div>
      )}

      {/* Catalog body */}
      {data.length === 0 && !showImport ? (
        <div style={{ textAlign:"center", padding:"80px 0" }}>
          <div style={{ fontSize:13, color:"#bbb", marginBottom:12 }}>No products loaded yet.</div>
          <Btn onClick={() => setShowImport(true)}>Import Data</Btn>
        </div>
      ) : data.length > 0 && (
        <div style={{ padding:"24px 36px" }}>

          {/* Discount bar */}
          <div style={{ display:"flex", alignItems:"center", gap:12, marginBottom:14, flexWrap:"wrap" }}>
            <div style={{ display:"flex", alignItems:"center", gap:8, background:"#fffbeb", border:"1px solid #fde68a", borderRadius:8, padding:"8px 14px" }}>
              <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="#d97706" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <line x1="19" y1="5" x2="5" y2="19"/><circle cx="6.5" cy="6.5" r="2.5"/><circle cx="17.5" cy="17.5" r="2.5"/>
              </svg>
              <span style={{ fontSize:13, fontWeight:500, color:"#92400e" }}>Discount</span>
              <input type="number" min={0} max={100} value={discount} onChange={e => setDiscount(e.target.value)}
                style={{ width:60, textAlign:"center", border:"1px solid #fbbf24", borderRadius:5, padding:"4px 6px", fontSize:13, fontFamily:"inherit", color:"#92400e", background:"#fff", fontWeight:600 }} />
              <span style={{ fontSize:13, color:"#b45309", fontWeight:600 }}>%</span>
              {discPct > 0 && <span style={{ fontSize:11, color:"#d97706" }}>— showing {discPct}% off</span>}
            </div>
          </div>

          {/* Filters */}
          <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:10, marginBottom:12 }}>
            {[{ k:"brand", ph:"Filter by brand…" },{ k:"product", ph:"Filter by product…" },{ k:"size", ph:"Filter by size…" },{ k:"price", ph:"Filter by price…" }].map(({ k, ph }) => (
              <input key={k} value={filters[k]} onChange={e => setFilters(f => ({ ...f, [k]:e.target.value }))} placeholder={ph}
                style={{ padding:"9px 12px", border:"1px solid #e8e8e8", borderRadius:7, fontSize:13, fontFamily:"inherit", color:"#111", background:"#fff" }} />
            ))}
          </div>

          <div style={{ fontSize:12, color:"#bbb", marginBottom:12 }}>
            {filtered.length} result{filtered.length!==1?"s":""}
            {Object.values(filters).some(Boolean) && (
              <button onClick={() => setFilters({ brand:"", product:"", size:"", price:"" })}
                style={{ marginLeft:8, background:"none", border:"none", color:"#aaa", fontSize:12, cursor:"pointer", fontFamily:"inherit", textDecoration:"underline" }}>Clear</button>
            )}
          </div>

          {/* Product table */}
          <div style={{ border:"1px solid #ebebeb", borderRadius:10, overflow:"hidden" }}>
            <table style={{ width:"100%", borderCollapse:"collapse", fontSize:13 }}>
              <thead>
                <tr style={{ background:"#fafafa", borderBottom:"1px solid #ebebeb" }}>
                  {[
                    { label:"Brand", align:"left" },
                    { label:"Product", align:"left" },
                    { label:"Size", align:"left" },
                    { label:"Unit Price", align:"right" },
                    { label: discPct > 0 ? `Price (${discPct}% off)` : "—", align:"right" },
                    { label:"Qty", align:"right" },
                    { label:"", align:"right" },
                  ].map((h, i) => (
                    <th key={i} style={{ padding:"12px 16px", textAlign:h.align, fontSize:11, fontWeight:600, color: i===4&&discPct>0 ? "#d97706" : "#aaa", letterSpacing:0.4, textTransform:"uppercase", whiteSpace:"nowrap" }}>{h.label}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {filtered.length === 0 && <tr><td colSpan={7} style={{ padding:36, textAlign:"center", color:"#ccc" }}>No results match your filters.</td></tr>}
                {filtered.map(row => {
                  const discPrice = row.price * discMult;
                  const inQuote = quote.find(q => q.id === row.id);
                  return (
                    <tr key={row.id} className="rh" style={{ borderBottom:"1px solid #f4f4f4" }}>
                      <td style={{ padding:"12px 16px", color:"#aaa", fontSize:12 }}>{row.brand}</td>
                      <td style={{ padding:"12px 16px", fontWeight:500, color:"#111" }}>
                        {row.product}
                        {inQuote && <span style={{ marginLeft:8, fontSize:10, background:"#f0f7ff", color:"#4a90d9", borderRadius:4, padding:"2px 7px", fontWeight:600 }}>×{inQuote.qty} in quote</span>}
                      </td>
                      <td style={{ padding:"12px 16px", color:"#aaa" }}>{row.size}</td>
                      <td style={{ padding:"12px 16px", textAlign:"right", color: discPct>0 ? "#bbb" : "#111", fontWeight:500, textDecoration: discPct>0 ? "line-through" : "none", fontSize: discPct>0 ? 12 : 13 }}>{fmt(row.price)}</td>
                      <td style={{ padding:"12px 16px", textAlign:"right", fontWeight:600, color: discPct>0 ? "#111" : "#ddd", fontSize:13 }}>{discPct>0 ? fmt(discPrice) : "—"}</td>
                      <td style={{ padding:"12px 16px", textAlign:"right" }}>
                        <input type="number" min={1} value={quantities[row.id] ?? 1}
                          onChange={e => setQuantities(q => ({ ...q, [row.id]: Math.max(1, parseInt(e.target.value)||1) }))}
                          style={{ width:54, textAlign:"center", border:"1px solid #e8e8e8", borderRadius:6, padding:"6px 4px", fontSize:13, fontFamily:"inherit", color:"#111", background:"#fff" }} />
                      </td>
                      <td style={{ padding:"12px 16px", textAlign:"right" }}>
                        <button className="add-btn" onClick={() => addToQuote(row)}
                          style={{ display:"inline-flex", alignItems:"center", gap:5, padding:"7px 14px", background:"#f4f4f4", border:"1px solid #e8e8e8", borderRadius:7, color:"#555", fontSize:12, cursor:"pointer", fontFamily:"inherit", fontWeight:500, whiteSpace:"nowrap", transition:"all 0.15s" }}>
                          <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round">
                            <line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/>
                          </svg>
                          Add to Quote
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}
