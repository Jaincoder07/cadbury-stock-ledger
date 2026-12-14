import React, { useState, useEffect, useMemo, useCallback, useDeferredValue, useRef } from "react";
import { supabase, kvGet, kvGetMany, kvSet, kvSetBg, kvGetLike, kvGetRange, kvUpsertMany, kvDeleteMany, onStorageError, onSyncState, flushQueue } from "./storage";
import * as XLSX from "xlsx";
import { jsPDF } from "jspdf";
import autoTable from "jspdf-autotable";


const WAREHOUSES_DEFAULT = ["Main Warehouse"];

// movement columns the client uses
const isMac = typeof navigator !== "undefined" && /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent || "");
const TAB_TITLES = {
  dashboard: "Dashboard", entry: "Daily entry", stocktake: "Stock take", report: "Stock report",
  monthly: "Monthly", pl: "Profit & loss", config: "Configuration", users: "Users",
};
const MOVES = [
  { key: "in",     label: "Stock In",     sign: +1, color: "#1b7f4d" },
  { key: "out",    label: "Stock Out",    sign: -1, color: "#b3261e" },
  { key: "whole",  label: "Wholesale",    sign: -1, color: "#8a5a00" },
  { key: "retail", label: "Retail Extra", sign: -1, color: "#6b3fa0" },
  { key: "edit",   label: "Edit/Cancel",  sign: +1, color: "#0a6e7a" },
];

// ---------- helpers ----------
const todayStr = () => {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
};
const fmtDate = (s) => {
  const [y, m, dd] = s.split("-");
  const mo = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][parseInt(m,10)-1];
  return `${dd}-${mo}-${y}`;
};
// pure calendar arithmetic — no timezone conversions (the old version shifted
// through UTC, which skipped/repeated days for anyone east of Greenwich)
const addDays = (s, n) => {
  const [y, m, dd] = s.split("-").map(Number);
  const d = new Date(Date.UTC(y, m - 1, dd + n));
  return d.toISOString().slice(0, 10);
};
const inr = (n) => "₹" + Math.round(n).toLocaleString("en-IN");

// total pieces from case/box/pcs using product pack ratios
const toPcs = (c, b, p, pcsCase, pcsOuter) =>
  (c || 0) * pcsCase + (b || 0) * pcsOuter + (p || 0);
// pcs back into case / box / pcs for display
const fromPcs = (total, pcsCase, pcsOuter) => {
  let t = total, neg = t < 0;
  t = Math.abs(t);
  const c = pcsCase > 0 ? Math.floor(t / pcsCase) : 0;
  t -= c * pcsCase;
  const b = pcsOuter > 0 ? Math.floor(t / pcsOuter) : 0;
  t -= b * pcsOuter;
  const p = t;
  const s = neg ? -1 : 1;
  return { c: c * s, b: b * s, p: p * s };
};

// --- per-unit Case·Box·Pcs model (stock kept literally as entered, never re-bundled) ---
const ZERO = { c: 0, b: 0, p: 0 };
// normalize any stored opening value (legacy number, or {c,b,p}) to a raw {c,b,p}
const asCBP = (v, pr) => {
  if (v == null) return { ...ZERO };
  if (typeof v === "number") return fromPcs(v, pr.pcsCase, pr.pcsOuter);
  return { c: v.c || 0, b: v.b || 0, p: v.p || 0 };
};
const cbpPcs = (cbp, pr) => toPcs(cbp.c, cbp.b, cbp.p, pr.pcsCase, pr.pcsOuter);
// opening ± each day's movements, component by component (no carrying between units)
const computeClosing = (openCBP, mv) => {
  let c = openCBP.c || 0, b = openCBP.b || 0, p = openCBP.p || 0;
  if (mv) MOVES.forEach((m) => {
    const cell = mv[m.key];
    if (cell) { c += m.sign * (cell.c || 0); b += m.sign * (cell.b || 0); p += m.sign * (cell.p || 0); }
  });
  return { c, b, p };
};
// minimum borrow: if pcs run short, break just enough boxes into pcs; if boxes then
// run short, break just enough cases into boxes. Never compresses positives upward,
// and never changes the total piece count.
const borrow = (cbp, pr) => {
  let c = cbp.c || 0, b = cbp.b || 0, p = cbp.p || 0;
  const po = pr && pr.pcsOuter > 0 ? pr.pcsOuter : 0;
  const bpc = po > 0 && pr.pcsCase > 0 ? Math.round(pr.pcsCase / po) : 0;
  if (p < 0 && po > 0) { const k = Math.ceil(-p / po); p += k * po; b -= k; }
  if (b < 0 && bpc > 0) { const k = Math.ceil(-b / bpc); b += k * bpc; c -= k; }
  return { c, b, p };
};

// storage keys
const prodKey = (wh) => `cad:products:${wh}`;             // product master — separate per warehouse
const K_WAREHOUSES = "cad:warehouses";
const K_CONFIG = "cad:config";
const K_USERS = "cad:users";   // email -> { role: "admin"|"user", warehouses: [names] }

// pricing defaults (editable in the Configuration tab)
const CONFIG_DEFAULT = { ourMargin: 5.31, perSku: {} }; // ourMargin in %, fixed across SKUs
const SKU_DEFAULTS = { margin: 1.12, gst: 5, ws: 15 };  // retailer margin divisor, GST %, wholesale % off MRP

// per-SKU pricing: retail rate, RD (our cost incl GST), cost ex-GST, wholesale rate,
// and per-piece profit (ex-GST) on retail and wholesale sales
// Retailer margin may be entered as a divisor (1.12) or as a percentage (12 = 12%).
// Normalise so both are read correctly — a bare "12" meant MRP/12 before, which made
// cost ~9x too low. Likewise WS% may arrive as 16 or as 0.16.
const normMargin = (v) => { const n = Number(v); if (!n || n <= 0) return SKU_DEFAULTS.margin; return n > 1.5 ? 1 + n / 100 : n; };
const normWs = (v) => { const n = Number(v); if (!n || n <= 0) return 0; return n < 1 ? n * 100 : n; };

const skuPricing = (mrp, cfg, ourMargin) => {
  const m = normMargin(cfg.margin ?? SKU_DEFAULTS.margin);
  const g = (cfg.gst ?? SKU_DEFAULTS.gst) / 100;
  const retail = mrp / m;
  const rd = retail / (1 + ourMargin / 100);
  const cost = rd / (1 + g);
  // Standard wholesale price uses the DIVISOR form (Excel: Standard SP = MRP / (1 + std%)),
  // which equals the retailer SP. An ACTUAL deal discount is a straight cut off MRP
  // (Excel: Net = MRP x (1 - actual%)). Profit follows the actual whenever one is set.
  const stdPct = normWs(cfg.ws ?? SKU_DEFAULTS.ws);
  const actPct = (cfg.wsActual != null && cfg.wsActual !== "") ? normWs(cfg.wsActual) : null;
  const wsStd = mrp / (1 + stdPct / 100);
  const ws = actPct != null ? mrp * (1 - actPct / 100) : wsStd;
  const retailNet = retail / (1 + g);        // retail sale value per pc, ex-GST
  const wsNet = ws / (1 + g);                // wholesale sale value per pc, ex-GST
  const profitR = retailNet - cost;          // retail sale profit per pc, ex-GST
  const profitW = wsNet - cost;              // wholesale sale profit per pc, ex-GST
  return { retail, rd, cost, ws, wsStd, stdPct, actPct, retailNet, wsNet, profitR, profitW };
};
const mvKey = (wh, date) => `cad:mv:${wh}:${date}`;       // movements for a warehouse-day
const openKey = (wh, date) => `cad:open:${wh}:${date}`;   // opening snapshot (carry)
const countKey = (wh, date) => `cad:count:${wh}:${date}`; // physical stock-take counts
const remarkKey = (wh, date) => `cad:remark:${wh}:${date}`; // stock-take remarks (code -> text)
const lockKey = (wh, date) => `cad:lock:${wh}:${date}`;   // day locked after Save Day
const reportKey = (wh, date) => `cad:report:${wh}:${date}`; // daily PDF report generated flag
const invoicesKey = (wh) => `cad:invoices:${wh}`;         // wholesale invoices for a warehouse
const soKey = (wh) => `cad:so:${wh}`;                     // sales orders for a warehouse
const K_PARTIES = "cad:parties";                          // wholesaler master (global)
const K_COMPANY = "cad:company";                          // our firm / seller profile for tax invoices
const COMPANY_DEFAULT = {
  name: "KWALITY VENTURES", sub: "Mondelez Distribution",
  addr: "", city: "", state: "", stateCode: "", pin: "",
  gstin: "", fssai: "", phone: "", email: "", pan: "",
  hsn: "1806",
  bankName: "", bankAc: "", bankIfsc: "", bankBranch: "",
  terms: "Goods once sold will not be taken back. Subject to local jurisdiction.",
};
// GST state codes (India)
const GST_STATES = [["01","Jammu & Kashmir"],["02","Himachal Pradesh"],["03","Punjab"],["04","Chandigarh"],["05","Uttarakhand"],["06","Haryana"],["07","Delhi"],["08","Rajasthan"],["09","Uttar Pradesh"],["10","Bihar"],["11","Sikkim"],["12","Arunachal Pradesh"],["13","Nagaland"],["14","Manipur"],["15","Mizoram"],["16","Tripura"],["17","Meghalaya"],["18","Assam"],["19","West Bengal"],["20","Jharkhand"],["21","Odisha"],["22","Chhattisgarh"],["23","Madhya Pradesh"],["24","Gujarat"],["26","Dadra & Nagar Haveli and Daman & Diu"],["27","Maharashtra"],["29","Karnataka"],["30","Goa"],["31","Lakshadweep"],["32","Kerala"],["33","Tamil Nadu"],["34","Puducherry"],["35","Andaman & Nicobar Islands"],["36","Telangana"],["37","Andhra Pradesh"],["38","Ladakh"],["97","Other Territory"]];
const stateName = (code) => (GST_STATES.find((x) => x[0] === String(code))|| [])[1] || "";
// amount in words, Indian system
const wordsBelow100 = ["","One","Two","Three","Four","Five","Six","Seven","Eight","Nine","Ten","Eleven","Twelve","Thirteen","Fourteen","Fifteen","Sixteen","Seventeen","Eighteen","Nineteen"];
const wordsTens = ["","","Twenty","Thirty","Forty","Fifty","Sixty","Seventy","Eighty","Ninety"];
const two = (n) => n < 20 ? wordsBelow100[n] : (wordsTens[Math.floor(n / 10)] + (n % 10 ? " " + wordsBelow100[n % 10] : ""));
const three = (n) => (n >= 100 ? wordsBelow100[Math.floor(n / 100)] + " Hundred" + (n % 100 ? " " + two(n % 100) : "") : two(n));
const inWords = (amt) => {
  let n = Math.floor(Math.abs(Number(amt) || 0));
  const paise = Math.round((Math.abs(Number(amt) || 0) - n) * 100);
  if (n === 0 && !paise) return "Rupees Zero Only";
  const parts = [];
  const cr = Math.floor(n / 10000000); n %= 10000000;
  const lk = Math.floor(n / 100000); n %= 100000;
  const th = Math.floor(n / 1000); n %= 1000;
  if (cr) parts.push(three(cr) + " Crore");
  if (lk) parts.push(three(lk) + " Lakh");
  if (th) parts.push(three(th) + " Thousand");
  if (n) parts.push(three(n));
  let out = "Rupees " + parts.join(" ");
  if (paise) out += " and " + two(paise) + " Paise";
  return out + " Only";
};
const K_PAYMENTS = "cad:payments";                        // payments received (global)
const K_CNOTES = "cad:cnotes";                            // credit notes / returns (global)
const REPORT_GATE_FROM = "2026-07-10"; // next-day report gating applies only from this date on
// Modules still in testing. ON locally (VITE_ENABLE_WHOLESALE=true in .env.local),
// OFF on the live Vercel build, so production only shows the Stock Ledger.
const WHOLESALE_ENABLED = String(import.meta.env.VITE_ENABLE_WHOLESALE) === "true";
// The unfinished Wholesale module is shown only to these admin emails.
// Override with VITE_WHOLESALE_ADMINS (comma separated), or "*" for every admin.
const WS_ADMINS = String(import.meta.env.VITE_WHOLESALE_ADMINS || "ankit.jain@jainankit.in")
  .toLowerCase().split(",").map((x) => x.trim()).filter(Boolean);

// storage lives in Supabase (src/storage.js) — shared across all devices/users.

// ---------- tiny decimal cell (for config: margins, GST %) ----------
// ---------- Excel-style formulas in a cell: "=12+8", "=3*24", "=(2+1)*12" ----------
// Hand-written shunting-yard rather than eval(): the input is typed by a user, and
// eval would also be blocked under a strict Content-Security-Policy.
function evalFormula(text) {
  const src = String(text).trim().replace(/^=/, "").replace(/\s+/g, "");
  if (!src) return null;
  if (!/^[0-9+\-*/().]+$/.test(src)) return null;      // digits and operators only
  let i = 0;
  const peek = () => src[i];
  const expect = (c) => { if (src[i] === c) { i++; return true; } return false; };

  // number | ( expr ) | unary minus
  function factor() {
    if (expect("-")) { const v = factor(); return v === null ? null : -v; }
    if (expect("+")) return factor();
    if (expect("(")) {
      const v = expr();
      if (v === null || !expect(")")) return null;
      return v;
    }
    const start = i;
    while (i < src.length && /[0-9.]/.test(src[i])) i++;
    if (i === start) return null;
    const n = parseFloat(src.slice(start, i));
    return isNaN(n) ? null : n;
  }
  function term() {
    let v = factor();
    if (v === null) return null;
    while (peek() === "*" || peek() === "/") {
      const op = src[i++];
      const r = factor();
      if (r === null) return null;
      if (op === "/" && r === 0) return null;
      v = op === "*" ? v * r : v / r;
    }
    return v;
  }
  function expr() {
    let v = term();
    if (v === null) return null;
    while (peek() === "+" || peek() === "-") {
      const op = src[i++];
      const r = term();
      if (r === null) return null;
      v = op === "+" ? v + r : v - r;
    }
    return v;
  }
  const out = expr();
  if (out === null || i !== src.length || !isFinite(out)) return null;
  return out;
}
const isFormula = (t) => /^=/.test(String(t).trim());

function DecCell({ value, onChange, suffix }) {
  const [v, setV] = useState(value == null ? "" : String(value));
  useEffect(() => { setV(value == null ? "" : String(value)); }, [value]);
  return (
    <span className="dwrap">
      <input
        className="ncell dcell"
        inputMode="decimal"
        value={v}
        title="Type = to calculate, e.g. =12+8"
        onChange={(e) => setV(e.target.value.replace(/[^0-9.=+\-*/()]/g, ""))}
        onBlur={() => {
          const n = isFormula(v) ? evalFormula(v) : parseFloat(v);
          if (n === null || isNaN(n)) { setV(value == null ? "" : String(value)); return; }
          const r = Math.round(n * 100) / 100;
          setV(String(r));
          onChange(r);
        }}
        onKeyDown={(e) => { if (e.key === "Enter") e.target.blur(); }}
      />
      {suffix && <span className="dsuf">{suffix}</span>}
    </span>
  );
}

// resolve a warehouse-day's opening: latest uploaded snapshot on/before the day,
// rolled forward through every saved day's movements since (unlimited history,
// fetched with two small ranged queries).
async function resolveOpening(whName, d, prods) {
  // both ranges fetched in parallel — one round trip's latency instead of two
  const [opens, mvAll] = await Promise.all([
    kvGetRange(openKey(whName, "0000-00-00"), openKey(whName, d)),
    kvGetRange(mvKey(whName, "0000-00-00"), mvKey(whName, addDays(d, -1))),
  ]);
  if (!opens.length) return {};
  opens.sort((a, b) => (a.key < b.key ? 1 : -1));   // newest first
  const base = opens[0];
  const baseDate = base.key.slice(-10);
  const byCode = {};
  prods.forEach((p) => (byCode[p.code] = p));
  // start from the snapshot, as raw {c,b,p} (legacy numeric snapshots are converted)
  const open = {};
  Object.entries(base.value || {}).forEach(([code, v]) => {
    const pr = byCode[code];
    open[code] = pr ? asCBP(v, pr) : (typeof v === "number" ? { c: 0, b: 0, p: v } : { c: v.c || 0, b: v.b || 0, p: v.p || 0 });
  });
  if (baseDate === d) return open;
  // roll movements forward, component by component (no re-bundling)
  const mvRows = mvAll.filter((r) => r.key.slice(-10) >= baseDate);
  mvRows.forEach((r) => {
    Object.entries(r.value || {}).forEach(([code, row]) => {
      if (!byCode[code] || !row) return;
      const cur = open[code] || { ...ZERO };
      MOVES.forEach((mm) => {
        const cell = row[mm.key];
        if (cell) { cur.c += mm.sign * (cell.c || 0); cur.b += mm.sign * (cell.b || 0); cur.p += mm.sign * (cell.p || 0); }
      });
      open[code] = cur;
    });
  });
  return open;
}

// ---------- dashboard aggregation ----------
function aggWarehouse(prods, open, mvs, config) {
  let openVal = 0, closeVal = 0, costVal = 0, openCost = 0, soldCost = 0, soldMrp = 0, neg = 0, withStock = 0;
  const mvTot = {}; MOVES.forEach((m) => (mvTot[m.key] = 0));
  const list = [];
  prods.forEach((p) => {
    const oCBP = open[p.code] || { ...ZERO };
    const o = cbpPcs(oCBP, p);
    const mv = mvs[p.code];
    if (mv) MOVES.forEach((m) => {
      const c = mv[m.key];
      if (c) mvTot[m.key] += toPcs(c.c, c.b, c.p, p.pcsCase, p.pcsOuter);
    });
    const cl = cbpPcs(computeClosing(oCBP, mv), p);
    openVal += o * p.mrp; closeVal += cl * p.mrp;
    costVal += cl * skuPricing(p.mrp, config.perSku[p.code] || {}, config.ourMargin).cost;
    if (cl < 0) neg++;
    if (cl > 0) withStock++;
    const cost = skuPricing(p.mrp, config.perSku[p.code] || {}, config.ourMargin).cost;
    const pcsOut = (k) => (mv && mv[k] ? toPcs(mv[k].c, mv[k].b, mv[k].p, p.pcsCase, p.pcsOuter) : 0);
    const out = pcsOut("out"), whole = pcsOut("whole"), retail = pcsOut("retail");
    const soldPcs = out + whole + retail;
    soldCost += soldPcs * cost;
    soldMrp += soldPcs * p.mrp;
    openCost += o * cost;
    list.push({ code: p.code, desc: p.desc, cl, val: cl * p.mrp, costVal: cl * cost, out, whole, retail, sold: soldPcs, mrp: p.mrp });
  });
  const topOut = list.filter((x) => x.sold > 0).sort((a, b) => b.sold - a.sold).slice(0, 6);
  const topVal = list.filter((x) => x.val > 0).sort((a, b) => b.val - a.val).slice(0, 6);
  const negList = list.filter((x) => x.cl < 0).sort((a, b) => a.cl - b.cl).slice(0, 8);
  return { openVal, closeVal, costVal, openCost, soldCost, soldMrp, mvTot, neg, withStock, total: prods.length, topOut, topVal, negList };
}

// ---------- login screen ----------
function Login() {
  const [email, setEmail] = useState("");
  const [pw, setPw] = useState("");
  const [err, setErr] = useState("");
  const [busy, setBusy] = useState(false);
  const go = async (e) => {
    e.preventDefault();
    setBusy(true); setErr("");
    const { error } = await supabase.auth.signInWithPassword({ email: email.trim(), password: pw });
    if (error) setErr(error.message === "Invalid login credentials" ? "Wrong email or password." : error.message);
    setBusy(false);
  };
  return (
    <div className="wrap" style={{ display: "grid", placeItems: "center", minHeight: "100vh" }}>
      <style>{CSS}</style>
      <form className="loginbox" onSubmit={go}>
        <div className="logo" style={{ margin: "0 auto 12px", width: 48, height: 48, borderRadius: 14 }} aria-label="Anchor"><Ic n="anchor" s={24} /></div>
        <div className="title" style={{ textAlign: "center", fontSize: 21 }}>Anchor</div>
        <div className="sub" style={{ textAlign: "center", marginBottom: 2 }}>Stock &amp; inventory · Kwality Ventures</div>
        <div className="sub" style={{ textAlign: "center", marginBottom: 20 }}>Sign in to continue</div>
        <label>Email<input type="email" value={email} onChange={(e) => setEmail(e.target.value)} autoFocus /></label>
        <label>Password<input type="password" value={pw} onChange={(e) => setPw(e.target.value)} /></label>
        {err && <div className="aperr">{err}</div>}
        <button className="save" type="submit" disabled={busy || !email || !pw} style={{ width: "100%", marginTop: 14, padding: "11px" }}>
          {busy ? "Signing in…" : "Sign in"}
        </button>
        <div className="sub" style={{ textAlign: "center", marginTop: 16 }}>
          No account? Ask your administrator.
        </div>
        <div className="credit" style={{ marginTop: 16 }}>An app by Jain Ankit and Co, Chartered Accountants</div>
      </form>
    </div>
  );
}

// ---------- text cell (code / name editing) ----------
function TextCell({ value, onCommit, width }) {
  const [v, setV] = useState(value ?? "");
  useEffect(() => { setV(value ?? ""); }, [value]);
  return (
    <input
      className="ncell tcell"
      style={width ? { width } : undefined}
      value={v}
      onChange={(e) => setV(e.target.value)}
      onBlur={() => { if (v.trim() !== (value ?? "")) onCommit(v.trim()); }}
      onKeyDown={(e) => { if (e.key === "Enter") e.target.blur(); }}
    />
  );
}

// ---------- stock sheet upload (admin) ----------
// Builds this warehouse's product master AND opening stock from one sheet.
// Header row must contain: CODE, PRODUCT/DESCRIPTION, MRP, BOX/CASE, PCS/BOX,
// and opening quantity columns CASE, BOX, PCS (plain names, no "/").
function UploadOpeningPanel({ products, wh, onApply, onClose }) {
  const [asOn, setAsOn] = useState("2026-06-01");
  const [preview, setPreview] = useState(null);
  const [err, setErr] = useState("");
  const [busy, setBusy] = useState(false);

  const parseFile = async (file) => {
    setErr(""); setPreview(null);
    try {
      const wb = XLSX.read(await file.arrayBuffer());
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: "" });
      const hi = rows.findIndex((r) => r.some((c) => /code/i.test(String(c))));
      if (hi < 0) throw new Error("No header row with a CODE column found.");
      const hdr = rows[hi].map((c) => String(c).toLowerCase().replace(/\s+/g, " ").trim());
      const find = (re) => hdr.findIndex((h) => re.test(h));
      const ci = find(/code/);
      const di = find(/desc|product|name|item/);
      const mi = find(/mrp|price/);
      const bpcI = find(/box(es)? ?\/ ?case|box(es)? per case/);      // ratio: boxes per case
      const ppbI = find(/pcs ?\/ ?box|pcs per box|pieces ?\/ ?box/);  // ratio: pcs per box
      const wsI = hdr.findIndex((h) => /margin/.test(h) && /ws|whole/.test(h));            // wholesale margin %
      const rmI = hdr.findIndex((h) => /margin/.test(h) && !/ws|whole/.test(h));           // retailer margin (divisor)
      // opening quantities: plain CASE / BOX / PCS columns (must not contain "/")
      const plain = (re) => hdr.findIndex((h) => re.test(h) && !h.includes("/"));
      const caseI = plain(/^(opening )?cases?$/);
      const boxI = plain(/^(opening )?box(es)?$/);
      const pcsI = plain(/^(opening )?(pcs|pieces)$/);
      if (caseI < 0 && boxI < 0 && pcsI < 0) throw new Error("No opening CASE / BOX / PCS columns found.");

      const byCode = {};
      products.forEach((p) => (byCode[p.code.toLowerCase()] = p));
      const open = {}, newProducts = [], updates = {}, skipped = [], cfgUpdates = {};
      const seen = new Set();
      for (let i = hi + 1; i < rows.length; i++) {
        const r = rows[i];
        const code = String(r[ci] ?? "").trim();
        if (!code || seen.has(code.toLowerCase())) continue;
        seen.add(code.toLowerCase());
        const num = (idx) => (idx >= 0 ? parseFloat(r[idx]) || 0 : 0);
        const int = (idx) => (idx >= 0 ? parseInt(r[idx], 10) || 0 : 0);
        let p = byCode[code.toLowerCase()];
        if (!p) {
          // create from sheet — needs desc, mrp and pack ratios
          const desc = di >= 0 ? String(r[di]).trim() : "";
          const mrp = num(mi);
          const boxes = int(bpcI), pcsOuter = int(ppbI);
          if (!desc || mrp <= 0 || boxes <= 0 || pcsOuter <= 0) { skipped.push(code); continue; }
          p = { code, desc, mrp, pcsOuter, pcsCase: boxes * pcsOuter, openCase: 0, openBox: 0, openPcs: 0 };
          newProducts.push(p);
        } else {
          // existing product: refresh master fields the sheet provides
          const f = {};
          if (di >= 0 && String(r[di]).trim()) f.desc = String(r[di]).trim();
          if (mi >= 0 && num(mi) > 0) f.mrp = num(mi);
          const boxes = int(bpcI), pcsOuter = int(ppbI);
          if (boxes > 0 && pcsOuter > 0) { f.pcsOuter = pcsOuter; f.pcsCase = boxes * pcsOuter; }
          if (Object.keys(f).length) updates[p.code] = f;
          p = { ...p, ...f };
        }
        open[p.code] = { c: int(caseI), b: int(boxI), p: int(pcsI) };   // raw, exactly as entered
        // per-SKU margins (only stored when the sheet provides a value)
        const cfg = {};
        if (rmI >= 0 && num(rmI) > 0) cfg.margin = normMargin(num(rmI));
        if (wsI >= 0 && num(wsI) > 0) cfg.ws = normWs(num(wsI));
        if (Object.keys(cfg).length) cfgUpdates[p.code] = cfg;
      }
      if (!Object.keys(open).length) throw new Error("No usable rows found.");
      setPreview({ open, newProducts, updates, skipped, cfgUpdates });
    } catch (e) {
      setErr(e.message || String(e));
    }
  };

  const apply = async () => {
    setBusy(true);
    try {
      await onApply(asOn, preview.open, preview.newProducts, preview.updates, preview.cfgUpdates);
      onClose();
    } catch (e) { setErr(e.message || String(e)); }
    setBusy(false);
  };

  return (
    <div className="addpanel">
      <div className="aprow">
        <label>Opening as on<input type="date" value={asOn} onChange={(e) => setAsOn(e.target.value)} style={{ width: 140 }} /></label>
        <label className="wide">Stock sheet (.xlsx / .csv) — CODE, PRODUCT, MRP, BOX/CASE, PCS/BOX, CASE, BOX, PCS (+ optional RETAILER MARGIN, WS MARGIN %)
          <input type="file" accept=".xlsx,.xls,.csv" onChange={(e) => e.target.files[0] && parseFile(e.target.files[0])} />
        </label>
        {preview && <button className="save" onClick={apply} disabled={busy}>{busy ? "Applying…" : `Apply to ${wh}`}</button>}
        <button className="ghost2" onClick={onClose}>Cancel</button>
      </div>
      {preview && (
        <div className="apwarn" style={{ color: "#1b7f4d" }}>
          ✓ {preview.newProducts.length} new products will be created, {Object.keys(preview.updates).length} existing updated,
          opening stock set for {Object.keys(preview.open).length} products in <b>{wh}</b> as on {asOn}.
          {Object.keys(preview.cfgUpdates).length > 0 && <> Margins set for {Object.keys(preview.cfgUpdates).length} products.</>}
          {preview.skipped.length > 0 && (
            <div className="aperr"><Ic n="warn" s={14} /> {preview.skipped.length} rows skipped (missing product/MRP/Box-Case/Pcs-Box): {preview.skipped.slice(0, 12).join(", ")}{preview.skipped.length > 12 ? "…" : ""}</div>
          )}
        </div>
      )}
      {err && <div className="aperr">{err}</div>}
    </div>
  );
}

// ---------- users panel (admin) ----------
function UsersPanel({ usersMap, saveUsers, warehouses, myEmail }) {
  const [newEmail, setNewEmail] = useState("");
  const emails = Object.keys(usersMap).sort();
  const setUser = (em, patch) => saveUsers({ ...usersMap, [em]: { ...usersMap[em], ...patch } });
  const toggleWh = (em, w) => {
    const cur = usersMap[em].warehouses || [];
    setUser(em, { warehouses: cur.includes(w) ? cur.filter((x) => x !== w) : [...cur, w] });
  };
  const addUser = () => {
    const em = newEmail.trim().toLowerCase();
    if (!em || !em.includes("@")) return;
    if (usersMap[em]) { toastErr("That email is already in the list."); return; }
    saveUsers({ ...usersMap, [em]: { role: "user", warehouses: [] } });
    setNewEmail("");
  };
  const removeUser = (em) => {
    if (em === myEmail) return;
    const prevUsers = { ...usersMap };
    const next = { ...usersMap };
    delete next[em];
    saveUsers(next);
    toastUndo(`Access removed for ${em}`, () => saveUsers(prevUsers));
  };
  return (
    <div className="report">
      <div className="hint" style={{ paddingTop: 10 }}>
        Two steps to give someone access: <b>1.</b> create their login in Supabase → Authentication → Users → Add user
        (email + password, auto-confirm on). <b>2.</b> add the same email here and allot warehouses.
        Warehouse users can enter stock, stock-take, see reports, add products, and edit product code/name only.
      </div>
      <div className="addpanel" style={{ margin: "10px 18px" }}>
        <div className="aprow">
          <label className="wide">Add user by email<input value={newEmail} onChange={(e) => setNewEmail(e.target.value)} placeholder="staff@example.com" /></label>
          <button className="save" onClick={addUser}>Add</button>
        </div>
      </div>
      <div className="gridwrap" style={{ maxHeight: "none" }}>
        <table className="grid">
          <thead>
            <tr>
              <th style={{ textAlign: "left" }}>Email</th>
              <th>Role</th>
              <th style={{ textAlign: "left" }}>Allotted Warehouses</th>
              <th></th>
            </tr>
          </thead>
          <tbody>
            {emails.map((em) => {
              const u = usersMap[em];
              const self = em === myEmail;
              return (
                <tr key={em}>
                  <td className="mono" style={{ fontSize: 12 }}>{em}{self && <span className="dim"> (you)</span>}</td>
                  <td className="inp">
                    <select value={u.role} disabled={self} onChange={(e) => setUser(em, { role: e.target.value })}
                      style={{ padding: "5px 8px", borderRadius: 6, border: "1px solid #d2c2a8", background: "#fffdf8" }}>
                      <option value="user">user</option>
                      <option value="viewer">viewer (read-only)</option>
                      <option value="salesrep">salesrep (mobile)</option>
                      <option value="admin">admin</option>
                    </select>
                  </td>
                  <td>
                    {u.role === "admin" || u.role === "viewer" ? <span className="dim">all warehouses</span> :
                      warehouses.map((w) => (
                        <label key={w} className="zt" style={{ display: "inline-flex", marginRight: 14 }}>
                          <input type="checkbox" checked={(u.warehouses || []).includes(w)} onChange={() => toggleWh(em, w)} />
                          {w}
                        </label>
                      ))}
                  </td>
                  <td className="inp">
                    {!self && <button className="unct" onClick={() => removeUser(em)}>✕ Remove</button>}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ---------- excel-style header filter ----------
function FilterTh({ label, sub, col, values, selected, openCol, setOpenCol, onApply, thClass }) {
  const [q, setQ] = useState("");
  const open = openCol === col;
  const active = selected != null;
  const shown = values.filter((v) => !q || String(v).toLowerCase().includes(q.toLowerCase()));
  const isChecked = (v) => !selected || selected.includes(String(v));
  const toggle = (v) => {
    const cur = selected ? [...selected] : values.map(String);
    const sv = String(v);
    const next = cur.includes(sv) ? cur.filter((x) => x !== sv) : [...cur, sv];
    onApply(next.length === values.length ? null : next);
  };
  return (
    <th className={(thClass || "num") + (open ? " fopen" : "")}>
      <span className="hfhead">
        {label}{sub && <><br /><span>{sub}</span></>}
        <button className={"hfbtn" + (active ? " on" : "")} title="Filter"
          onClick={(e) => { e.stopPropagation(); setQ(""); setOpenCol(open ? null : col); }}>▼</button>
      </span>
      {open && (
        <div className="hfpop" onClick={(e) => e.stopPropagation()}>
          <input className="hfsearch" placeholder="Search…" value={q} onChange={(e) => setQ(e.target.value)} autoFocus />
          <div className="hfactions">
            <button onClick={() => onApply(null)}>Select all</button>
            <button onClick={() => onApply([])}>Unselect all</button>
          </div>
          <div className="hflist">
            {shown.map((v) => (
              <label key={String(v)} className="hfitem">
                <input type="checkbox" checked={isChecked(v)} onChange={() => toggle(v)} />
                {String(v)}
              </label>
            ))}
            {shown.length === 0 && <div className="hfempty">No values</div>}
          </div>
        </div>
      )}
    </th>
  );
}

// ---------- add product panel ----------
function AddProductPanel({ products, onAdd, onClose }) {
  const [f, setF] = useState({ code: "", desc: "", mrp: "", boxes: "", pcsOuter: "" });
  const [err, setErr] = useState("");
  const set = (k) => (e) => setF((p) => ({ ...p, [k]: e.target.value }));
  const codeTrim = f.code.trim();
  const dupCode = codeTrim && products.some((p) => p.code.toLowerCase() === codeTrim.toLowerCase());
  const descTrim = f.desc.trim();
  const dupDesc = descTrim && products.find((p) => p.desc.trim().toLowerCase() === descTrim.toLowerCase() && Number(p.mrp) === parseFloat(f.mrp));
  const boxes = parseInt(f.boxes, 10) || 0;
  const pcsOuter = parseInt(f.pcsOuter, 10) || 0;
  const pcsCase = boxes * pcsOuter; // auto-calculated

  const submit = async () => {
    setErr("");
    if (!codeTrim) return setErr("Code is required.");
    if (dupCode) return setErr(`Code "${codeTrim}" already exists — codes must be unique.`);
    if (!descTrim) return setErr("Description is required.");
    const mrp = parseFloat(f.mrp);
    if (!(mrp > 0)) return setErr("MRP must be a number greater than 0.");
    if (boxes <= 0) return setErr("Box/Case must be at least 1.");
    if (pcsOuter <= 0) return setErr("Pcs/Box must be at least 1.");
    if (dupDesc && !(await confirmAsync({
      title: "Looks like a duplicate",
      body: `${dupDesc.desc} at MRP ${dupDesc.mrp} already exists as code ${dupDesc.code}. Add this one anyway?`,
      confirmLabel: "Add anyway",
    }))) return;
    onAdd({ code: codeTrim, desc: descTrim, mrp, pcsOuter, pcsCase, openCase: 0, openBox: 0, openPcs: 0 });
    onClose();
  };

  return (
    <div className="addpanel">
      <div className="aprow">
        <label>Code<input value={f.code} onChange={set("code")} placeholder="e.g. FUSE60" className={dupCode ? "bad" : ""} /></label>
        <label className="wide">Description<input value={f.desc} onChange={set("desc")} placeholder="e.g. CADBURY FUSE 55G RS-60" /></label>
        <label>MRP ₹<input value={f.mrp} onChange={set("mrp")} inputMode="decimal" /></label>
        <label>Box/Case<input value={f.boxes} onChange={set("boxes")} inputMode="numeric" placeholder="10" /></label>
        <label>Pcs/Box<input value={f.pcsOuter} onChange={set("pcsOuter")} inputMode="numeric" placeholder="20" /></label>
        <label>Pcs/Case<span className="apauto">{pcsCase > 0 ? pcsCase : "auto"}</span></label>
        <button className="save" onClick={submit}>Add Product</button>
        <button className="ghost2" onClick={onClose}>Cancel</button>
      </div>
      {dupCode && <div className="aperr"><Ic n="warn" s={14} /> Code "{codeTrim}" is already taken.</div>}
      {!dupCode && dupDesc && <div className="apwarn"><Ic n="warn" s={14} /> Same description + MRP exists as code {dupDesc.code} — possible duplicate.</div>}
      {err && <div className="aperr">{err}</div>}
    </div>
  );
}

// ---------- tiny numeric cell ----------
// move focus to the nearest input cell in a direction (spreadsheet-style arrows)
function gridMove(el, dir) {
  const wrap = el.closest(".gridwrap");
  if (!wrap) return false;
  const inputs = [...wrap.querySelectorAll("input.ncell:not([disabled])")];
  const r = el.getBoundingClientRect();
  let best = null, bestScore = Infinity;
  for (const o of inputs) {
    if (o === el) continue;
    const b = o.getBoundingClientRect();
    const dx = b.left - r.left, dy = b.top - r.top;
    let ok = false, score = 0;
    if (dir === "right") { ok = dx > 1 && Math.abs(dy) < r.height; score = dx + Math.abs(dy) * 4; }
    else if (dir === "left") { ok = dx < -1 && Math.abs(dy) < r.height; score = -dx + Math.abs(dy) * 4; }
    else if (dir === "down") { ok = dy > 1 && Math.abs(dx) < r.width; score = dy + Math.abs(dx) * 4; }
    else if (dir === "up") { ok = dy < -1 && Math.abs(dx) < r.width; score = -dy + Math.abs(dx) * 4; }
    if (ok && score < bestScore) { bestScore = score; best = o; }
  }
  if (best) { best.focus(); if (best.select) best.select(); return true; }
  return false;
}

// "2c3b4p", "2c 3b", "2 3 4", "2-3-4" or a tab-separated paste -> {c,b,p}
function parseCBP(text) {
  const t = String(text).trim().toLowerCase();
  if (!t) return null;
  if (/[cbp]/.test(t)) {
    const out = { c: 0, b: 0, p: 0 }; let hit = false;
    for (const m of t.matchAll(/(-?\d+(?:\.\d+)?)\s*([cbp])/g)) { out[m[2]] = Math.round(Number(m[1])); hit = true; }
    return hit ? out : null;
  }
  const parts = t.split(/[\s,\t·\-/]+/).filter((x) => x !== "" && /^-?\d+$/.test(x));
  if (parts.length < 2) return null;
  return { c: +parts[0] || 0, b: +parts[1] || 0, p: +(parts[2] || 0) || 0 };
}

function NumCell({ value, onChange, onTriple, accent, disabled }) {
  const [v, setV] = useState(value === 0 || value == null ? "" : String(value));
  useEffect(() => { setV(value === 0 || value == null ? "" : String(value)); }, [value]);
  const commit = (raw) => {
    // "=12+8" is arithmetic for this one cell and takes precedence over "2c3b"
    if (isFormula(raw)) {
      const n = evalFormula(raw);
      if (n === null) { setV(value === 0 || value == null ? "" : String(value)); return false; }
      const r = Math.round(n);
      onChange(r);
      setV(r === 0 ? "" : String(r));
      return false;
    }
    const t = parseCBP(raw);
    if (t && onTriple) { onTriple(t); setV(t.c === 0 ? "" : String(t.c)); return true; }
    const n = parseInt(raw, 10);
    onChange(isNaN(n) ? 0 : n);
    return false;
  };
  const onKey = (e) => {
    const el = e.target;
    if (e.key === "Enter") {
      e.preventDefault();
      commit(v);
      // Enter walks down the column like a spreadsheet; Shift+Enter walks back up
      if (!gridMove(el, e.shiftKey ? "up" : "down")) el.blur();
      return;
    }
    if (e.key === "Escape") { setV(value === 0 || value == null ? "" : String(value)); el.blur(); return; }
    const atStart = el.selectionStart === 0 && el.selectionEnd === 0;
    const atEnd = el.selectionStart === el.value.length && el.selectionEnd === el.value.length;
    let dir = null;
    if (e.key === "ArrowUp") dir = "up";
    else if (e.key === "ArrowDown") dir = "down";
    else if (e.key === "ArrowLeft" && atStart) dir = "left";
    else if (e.key === "ArrowRight" && atEnd) dir = "right";
    if (dir) { commit(v); if (gridMove(el, dir)) e.preventDefault(); }
  };
  const onPaste = (e) => {
    const text = (e.clipboardData || window.clipboardData).getData("text");
    if (!text || !/[\s\t cbp]/i.test(text.trim())) return;   // a bare number pastes normally
    const t = parseCBP(text.split(/\r?\n/)[0]);
    if (t && onTriple) { e.preventDefault(); onTriple(t); setV(t.c === 0 ? "" : String(t.c)); }
  };
  return (
    <input
      className={"ncell" + (isFormula(v) ? " formula" : "")}
      inputMode="numeric"
      value={v}
      disabled={disabled}
      style={accent ? { color: accent } : undefined}
      title={onTriple ? "= to calculate (=12+8) · 2c3b for 2 cases 3 boxes · Enter moves down" : "Type = to calculate, e.g. =12+8"}
      onFocus={(e) => e.target.select()}
      onChange={(e) => {
        const typed = e.target.value;
        const raw = isFormula(typed)
          ? typed.replace(/[^0-9=+\-*/().\s]/g, "")
          : (onTriple ? typed.replace(/[^0-9cbp\s=+\-*/()-]/gi, "") : typed.replace(/[^0-9=+\-*/().-]/g, ""));
        setV(raw);
      }}
      onBlur={() => commit(v)}
      onPaste={onPaste}
      onKeyDown={onKey}
    />
  );
}

// ---------- change password (self-contained button + dialog) ----------
function PasswordButton({ email, className = "ghost", label = "Password", hideTrigger = false, openSignal = 0, onClosed }) {
  const [open, setOpen] = useState(false);
  useEffect(() => { if (openSignal) setOpen(true); }, [openSignal]);
  const [cur, setCur] = useState(""); const [p1, setP1] = useState(""); const [p2, setP2] = useState("");
  const [busy, setBusy] = useState(false); const [err, setErr] = useState(""); const [ok, setOk] = useState(false);
  const close = () => { setOpen(false); setCur(""); setP1(""); setP2(""); setErr(""); setOk(false); onClosed?.(); };
  const submit = async (e) => {
    e.preventDefault(); setErr("");
    if (p1.length < 6) return setErr("New password must be at least 6 characters.");
    if (p1 !== p2) return setErr("New passwords don't match.");
    setBusy(true);
    // re-check the current password before allowing a change
    const { error: e1 } = await supabase.auth.signInWithPassword({ email, password: cur });
    if (e1) { setBusy(false); return setErr("Current password is incorrect."); }
    const { error: e2 } = await supabase.auth.updateUser({ password: p1 });
    setBusy(false);
    if (e2) return setErr(e2.message);
    setOk(true);
  };
  return (
    <>
      {!hideTrigger && <button className={className} onClick={() => setOpen(true)} title="Change your password">{label}</button>}
      {open && (
        <div className="ovl" style={{ alignItems: "center" }} onClick={close}>
          <form className="loginbox" onClick={(e) => e.stopPropagation()} onSubmit={submit}>
            <div className="title" style={{ textAlign: "center", fontSize: 16 }}>Change password</div>
            <div className="sub" style={{ textAlign: "center", color: "#6b5a45", marginBottom: 10 }}>{email}</div>
            {ok ? (
              <>
                <div className="apwarn" style={{ color: "#1b7f4d", textAlign: "center" }}>✓ Password updated. Use it next time you sign in.</div>
                <button type="button" className="save" style={{ width: "100%", marginTop: 14, padding: 11 }} onClick={close}>Done</button>
              </>
            ) : (
              <>
                <label>Current password<input type="password" value={cur} onChange={(e) => setCur(e.target.value)} autoFocus /></label>
                <label>New password<input type="password" value={p1} onChange={(e) => setP1(e.target.value)} /></label>
                <label>Confirm new password<input type="password" value={p2} onChange={(e) => setP2(e.target.value)} /></label>
                {err && <div className="aperr">{err}</div>}
                <button className="save" type="submit" disabled={busy || !cur || !p1 || !p2} style={{ width: "100%", marginTop: 14, padding: 11 }}>
                  {busy ? "Updating…" : "Update Password"}
                </button>
                <button type="button" className="ghost2" style={{ width: "100%", marginTop: 8, padding: 10 }} onClick={close}>Cancel</button>
              </>
            )}
          </form>
        </div>
      )}
    </>
  );
}

// ---------- module picker (shown on login) ----------
function ModulePicker({ onPick }) {
  return (
    <div className="wrap" style={{ display: "grid", placeItems: "center", minHeight: "100vh" }}>
      <style>{CSS}</style>
      <div style={{ textAlign: "center" }}>
        <div className="logo" style={{ margin: "0 auto 10px" }} aria-label="Anchor"><Ic n="anchor" s={20} /></div>
        <div className="title" style={{ fontSize: 21 }}>Anchor</div>
        <div className="sub" style={{ marginBottom: 24 }}>Choose a module</div>
        <div style={{ display: "flex", gap: 16, justifyContent: "center", flexWrap: "wrap" }}>
          <button className="modcard" onClick={() => onPick("ledger")}>
            <div className="modicon"><Ic n="box" s={30} /></div>
            <div className="modname">Stock ledger</div>
            <div className="modsub">Daily entry, stock take, reports & dashboard</div>
          </button>
          <button className="modcard" onClick={() => onPick("invoicing")}>
            <div className="modicon"><Ic n="invoice" s={30} /></div>
            <div className="modname">Wholesale invoicing</div>
            <div className="modsub">Create wholesale invoices & post stock-out</div>
          </button>
        </div>
        <div className="credit" style={{ marginTop: 24 }}>An app by Jain Ankit and Co, Chartered Accountants</div>
      </div>
    </div>
  );
}

// ---------- inline icon set (stroke icons, inherit currentColor) ----------
const ICONS = {
  anchor: "M12 7v13M12 7a2.5 2.5 0 1 0 0-5 2.5 2.5 0 0 0 0 5M5 13H3a9 9 0 0 0 18 0h-2",
  invoice: "M6 3h12v18l-3-2-3 2-3-2-3 2zM9 8h6M9 12h6M9 16h3",
  eye: "M2 12s3.6-6 10-6 10 6 10 6-3.6 6-10 6-10-6-10-6M12 15a3 3 0 1 0 0-6 3 3 0 0 0 0 6",
  trash: "M4 7h16M10 11v6M14 11v6M5 7l1 13h12l1-13M9 7V4h6v3",
  lock: "M5 11h14v10H5zM8 11V7a4 4 0 0 1 8 0v4",
  clock: "M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18M12 7v5l3 2",
  warn: "M12 3 2 20h20zM12 9v5M12 17.5v.5",
  download: "M12 3v12M7 11l5 5 5-5M4 20h16",
  power: "M12 3v9M7.5 6.5a7 7 0 1 0 9 0",
  swap: "M4 8h14l-3-3M20 16H6l3 3",
  pencil: "M4 20h4L19 9a2.1 2.1 0 0 0-3-3L5 17z",
  refresh: "M20 12a8 8 0 1 1-2.3-5.6M20 4v4h-4",
  box: "M3 8 12 3l9 5v8l-9 5-9-5zM3 8l9 5 9-5M12 13v10",
  chart: "M4 20V10M10 20V4M16 20v-7M22 20H2",
  rupee: "M7 4h10M7 8h10M16 4c0 4-3.5 5-7 5l7 11H7",
  users: "M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2M9 11a4 4 0 1 0 0-8 4 4 0 0 0 0 8M22 21v-2a4 4 0 0 0-3-3.9",
  settings: "M12 15a3 3 0 1 0 0-6 3 3 0 0 0 0 6M19.4 15a1.6 1.6 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.6 1.6 0 0 0-1.8-.3 1.6 1.6 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1A1.6 1.6 0 0 0 9 19.4a1.6 1.6 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.6 1.6 0 0 0 .3-1.8 1.6 1.6 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1A1.6 1.6 0 0 0 4.6 9a1.6 1.6 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.6 1.6 0 0 0 1.8.3H9a1.6 1.6 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.6 1.6 0 0 0 1 1.5 1.6 1.6 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.6 1.6 0 0 0-.3 1.8V9a1.6 1.6 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.6 1.6 0 0 0-1.5 1",
  back: "M19 12H5M11 18l-6-6 6-6",
  check: "M20 6 9 17l-5-5",
  search: "M11 18a7 7 0 1 0 0-14 7 7 0 0 0 0 14M20 20l-3.6-3.6",
  arrow: "M5 12h14M13 6l6 6-6 6",
  calendar: "M3 9h18M7 3v4M17 3v4M5 5h14a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2",
  bell: "M18 8a6 6 0 1 0-12 0c0 7-3 7-3 9h18c0-2-3-2-3-9M10.5 21a2 2 0 0 0 3 0",
  link: "M10 13a5 5 0 0 0 7 0l3-3a5 5 0 0 0-7-7l-1.5 1.5M14 11a5 5 0 0 0-7 0l-3 3a5 5 0 0 0 7 7l1.5-1.5",
  info: "M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18M12 11v5M12 7.5v.5",
  plus: "M12 5v14M5 12h14",
  file: "M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8zM14 2v6h6M9 15h6",
};
function Ic({ n, s = 16, style }) {
  const d = ICONS[n]; if (!d) return null;
  return (
    <svg width={s} height={s} viewBox="0 0 24 24" fill="none" stroke="currentColor"
      strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"
      style={{ verticalAlign: "-3px", flex: "none", ...style }}>
      <path d={d} />
    </svg>
  );
}

// the active movement's colour, used for that zone's header text and rule
const zoneTints = (hex) => ({ "--movehead": hex });

// ---------- toasts: a tiny store any handler can call, no prop drilling ----------
const Toaster = (() => {
  let items = [], seq = 0;
  const subs = new Set();
  const emit = () => subs.forEach((fn) => fn(items));
  const remove = (id) => { items = items.filter((t) => t.id !== id); emit(); };
  const show = (msg, opts = {}) => {
    const id = ++seq;
    const t = { id, msg, tone: opts.tone || "info", actionLabel: opts.actionLabel, action: opts.action, ms: opts.ms === 0 ? 0 : (opts.ms || (opts.action ? 9000 : 4500)) };
    items = [...items, t].slice(-4); emit();
    if (t.ms) setTimeout(() => remove(id), t.ms);
    return id;
  };
  return { show, remove, subscribe: (fn) => { subs.add(fn); fn(items); return () => subs.delete(fn); } };
})();
const toast = (msg, opts) => Toaster.show(msg, opts);
const toastOk = (msg, opts) => Toaster.show(msg, { ...opts, tone: "ok" });
const toastErr = (msg, opts) => Toaster.show(msg, { ...opts, tone: "bad" });
// undoable action: do it now, offer a way back
const toastUndo = (msg, undo) => Toaster.show(msg, {
  tone: "info", actionLabel: "Undo",
  action: async () => { try { await undo(); toastOk("Undone"); } catch (e) { toastErr("Couldn't undo: " + (e.message || e)); } },
});

function ToastHost() {
  const [items, setItems] = useState([]);
  useEffect(() => Toaster.subscribe((v) => setItems([...v])), []);
  if (!items.length) return null;
  return (
    <div className="toasts">
      {items.map((t) => (
        <div key={t.id} className={"toast " + t.tone}>
          <span className="ticon">
            {t.tone === "ok" ? <Ic n="check" s={15} /> : t.tone === "bad" ? <Ic n="warn" s={15} /> : <Ic n="info" s={15} />}
          </span>
          <span className="tmsg">{t.msg}</span>
          {t.action && <button className="tact" onClick={() => { t.action(); Toaster.remove(t.id); }}>{t.actionLabel}</button>}
          <button className="tx" onClick={() => Toaster.remove(t.id)} aria-label="Dismiss">✕</button>
        </div>
      ))}
    </div>
  );
}

// ---------- promise-based confirm, for the few things undo can't cover ----------
let askConfirm = null;   // set by ConfirmHost
const confirmAsync = (opts) => (askConfirm ? askConfirm(opts) : Promise.resolve(window.confirm(opts.body || opts.title)));
function ConfirmHost() {
  const [req, setReq] = useState(null);
  useEffect(() => { askConfirm = (opts) => new Promise((resolve) => setReq({ ...opts, resolve })); return () => { askConfirm = null; }; }, []);
  useEffect(() => {
    if (!req) return;
    const onKey = (e) => { if (e.key === "Escape") { req.resolve(false); setReq(null); } };
    window.addEventListener("keydown", onKey); return () => window.removeEventListener("keydown", onKey);
  }, [req]);
  if (!req) return null;
  const done = (v) => { req.resolve(v); setReq(null); };
  return (
    <div className="ovl" onClick={() => done(false)} style={{ alignItems: "center" }}>
      <div className="confirmcard" onClick={(e) => e.stopPropagation()}>
        <div className="ctitle">{req.title}</div>
        {req.body && <div className="cbody">{req.body}</div>}
        <div className="cbtns">
          <button className="ghost2" onClick={() => done(false)}>{req.cancelLabel || "Cancel"}</button>
          <button className={req.tone === "bad" ? "save danger" : "save"} onClick={() => done(true)} autoFocus>{req.confirmLabel || "Confirm"}</button>
        </div>
      </div>
    </div>
  );
}

// ---------- command palette (Cmd/Ctrl+K) ----------
function Palette({ open, onClose, groups }) {
  const [q, setQ] = useState("");
  const [sel, setSel] = useState(0);
  const boxRef = useRef(null);
  useEffect(() => { if (open) { setQ(""); setSel(0); setTimeout(() => boxRef.current?.focus(), 10); } }, [open]);

  const hits = useMemo(() => {
    const term = q.trim().toLowerCase();
    const out = [];
    groups.forEach((g) => {
      let list = g.items || [];
      if (term) list = list.filter((it) => (it.label + " " + (it.sub || "")).toLowerCase().includes(term));
      else if (g.whenEmpty === false) list = [];
      list.slice(0, term ? 8 : (g.limit || 6)).forEach((it) => out.push({ ...it, group: g.name }));
    });
    return out;
  }, [q, groups]);

  useEffect(() => { setSel(0); }, [q]);
  useEffect(() => {
    if (!open) return;
    const onKey = (e) => {
      if (e.key === "Escape") { onClose(); return; }
      if (e.key === "ArrowDown") { e.preventDefault(); setSel((i) => Math.min(i + 1, hits.length - 1)); }
      if (e.key === "ArrowUp") { e.preventDefault(); setSel((i) => Math.max(i - 1, 0)); }
      if (e.key === "Enter") { e.preventDefault(); const h = hits[sel]; if (h) { h.run(); onClose(); } }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [open, hits, sel, onClose]);

  if (!open) return null;
  let lastGroup = null;
  return (
    <div className="ovl palovl" onClick={onClose}>
      <div className="palcard" onClick={(e) => e.stopPropagation()}>
        <div className="palsearch">
          <Ic n="search" s={16} />
          <input ref={boxRef} value={q} onChange={(e) => setQ(e.target.value)}
            placeholder="Jump to a product, party, invoice or screen…" />
          <span className="palkbd">esc</span>
        </div>
        <div className="pallist">
          {hits.length === 0 && <div className="palempty">Nothing matches “{q}”.</div>}
          {hits.map((h, i) => {
            const head = h.group !== lastGroup ? h.group : null;
            lastGroup = h.group;
            return (
              <div key={i}>
                {head && <div className="palgroup">{head}</div>}
                <button className={"palitem" + (i === sel ? " on" : "")} onMouseEnter={() => setSel(i)}
                  onClick={() => { h.run(); onClose(); }}>
                  <span className="palic"><Ic n={h.icon || "arrow"} s={14} /></span>
                  <span className="pallabel">{h.label}</span>
                  {h.sub && <span className="palsub">{h.sub}</span>}
                </button>
              </div>
            );
          })}
        </div>
        <div className="palfoot"><b>↑↓</b> move <b>↵</b> open <b>esc</b> close</div>
      </div>
    </div>
  );
}

// listens for the shortcut anywhere in the app
function usePalette() {
  const [open, setOpen] = useState(false);
  useEffect(() => {
    const onKey = (e) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "k") { e.preventDefault(); setOpen((v) => !v); }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, []);
  return [open, setOpen];
}

// ---------- a saved daily report, reopened from a link (sign-in and warehouse access still apply) ----------
function SharedReport({ wh, date, snap, onClose }) {
  const t = snap || {};
  const rows = t.rows || [];
  return (
    <div className="report">
      <div className="toolbar">
        <button className="ghost2" onClick={onClose}><Ic n="back" s={14} /> Back</button>
        <div className="title" style={{ fontSize: 14 }}>Daily report · {wh} · {fmtDate(date)}</div>
        <span className="livepill lock"><Ic n="lock" s={12} /> Locked day</span>
        <div className="spacer" />
        <span className="dim" style={{ fontSize: 11.5 }}>
          Generated {t.at ? new Date(t.at).toLocaleString("en-IN") : "—"}{t.by ? ` by ${String(t.by).split("@")[0]}` : ""}
        </span>
        <button className="ghost2" onClick={() => {
          const url = `${window.location.origin}${window.location.pathname}#report=${encodeURIComponent(wh)}|${date}`;
          navigator.clipboard?.writeText(url).then(
            () => toastOk("Link copied — the person opening it must sign in and have access to this warehouse"),
            () => toastErr("Couldn't copy the link"));
        }}><Ic n="link" s={14} /> Copy link</button>
      </div>
      <div className="rcards">
        <div className="rcard"><div className="rl">Opening value</div><div className="rv">{inr(t.openCost || 0)}</div></div>
        <div className="rcard"><div className="rl">Closing value</div><div className="rv">{inr(t.closeCost || 0)}</div></div>
        <div className="rcard"><div className="rl">Counted</div><div className="rv">{t.counted || 0}</div></div>
        <div className="rcard"><div className="rl">Differences</div><div className={"rv " + (t.diffCount ? "exctxt" : "")}>{t.diffCount || 0}</div></div>
        <div className="rcard"><div className="rl">Negative</div><div className={"rv " + (t.negCount ? "negtxt" : "")}>{t.negCount || 0}</div></div>
      </div>
      <div className="gridwrap">
        <table className="grid">
          <thead><tr>
            <th className="stick code">Code</th><th className="stick desc">Product</th><th className="num">Open</th>
            {MOVES.map((m) => <th key={m.key} className="num" style={{ color: m.color }}>{m.label}</th>)}
            <th className="num closing">Close</th><th className="num">Physical</th><th className="num">Diff</th><th className="num">Value</th>
          </tr></thead>
          <tbody>
            {rows.map((r) => (
              <tr key={r.code} className={r.close < 0 ? "rneg" : ""}>
                <td className="stick code mono">{r.code}</td>
                <td className="stick desc">{r.desc}</td>
                <td className="num dim">{r.open}</td>
                {MOVES.map((m) => <td key={m.key} className="num dim">{r.mv?.[m.key] || ""}</td>)}
                <td className={"num closing" + (r.close < 0 ? " negtxt" : "")}>{r.close}</td>
                <td className="num">{r.phys === null || r.phys === undefined ? "–" : r.phys}</td>
                <td className={"num " + (r.diff === null || r.diff === undefined ? "dim" : r.diff < 0 ? "negtxt" : r.diff > 0 ? "exctxt" : "oktxt")}>
                  {r.diff === null || r.diff === undefined ? "" : r.diff === 0 ? "✓" : (r.diff > 0 ? "+" : "") + r.diff}
                </td>
                <td className="num">{inr(r.val || 0)}</td>
              </tr>
            ))}
            {rows.length === 0 && <tr><td colSpan={12} className="dim" style={{ padding: 16 }}>This report has no stored lines — it was generated before snapshots were kept. Reopen and regenerate the day to store one.</td></tr>}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ---------- notification bell ----------
// read state lives on the device; an id encodes the condition, so a changed
// condition (3 negatives becoming 5) counts as a new notification
const READ_KEY = "cad:notes:read";
const loadRead = () => { try { return new Set(JSON.parse(localStorage.getItem(READ_KEY) || "[]")); } catch { return new Set(); } };
const saveRead = (set) => { try { localStorage.setItem(READ_KEY, JSON.stringify([...set].slice(-300))); } catch { /* ignore */ } };

function Notifications({ items }) {
  const [open, setOpen] = useState(false);
  const [read, setRead] = useState(loadRead);
  const unread = items.filter((it) => !read.has(it.id));
  const n = unread.length;

  const markRead = (ids) => setRead((prev) => {
    const next = new Set(prev);
    ids.forEach((id) => next.add(id));
    saveRead(next);
    return next;
  });

  return (
    <div style={{ position: "relative" }}>
      <button className={"ghost icon" + (n > 0 ? " hasnotes" : "")} onClick={() => setOpen((v) => !v)}
        title={n ? `${n} unread notification${n > 1 ? "s" : ""}` : "Notifications"} style={{ position: "relative" }}>
        <Ic n="bell" s={15} />
        {n > 0 && <span className="notedot">{n > 9 ? "9+" : n}</span>}
      </button>
      {open && <>
        <div className="hfback" onClick={() => setOpen(false)} />
        <div className="notepop">
          <div className="panelhead">
            Notifications {n > 0 && <span className="tag">{n}</span>}
            <span style={{ flex: 1 }} />
            {n > 0 && (
              <button className="unct" onClick={() => markRead(unread.map((x) => x.id))}>
                <Ic n="check" s={12} /> Mark all read
              </button>
            )}
          </div>
          {n === 0 && (
            <div className="emptyrail">
              {items.length === 0 ? "Nothing needs you right now." : "All caught up — nothing unread."}
            </div>
          )}
          {unread.map((it) => (
            <div key={it.id} className="noterow">
              <button className="alert" onClick={() => { markRead([it.id]); it.run?.(); setOpen(false); }}>
                <span className="ab" style={{ background: it.tone === "bad" ? "#b3261e" : it.tone === "warn" ? "#e0a21a" : "#157a4e" }} />
                <span><b>{it.title}</b><span className="as" style={{ display: "block" }}>{it.body}</span></span>
              </button>
              <button className="notex" title="Mark as read" onClick={() => markRead([it.id])}>✕</button>
            </div>
          ))}
        </div>
      </>}
    </div>
  );
}

// ---------- connection / sync state ----------
function SyncPill() {
  const [st, setSt] = useState({ pending: 0, online: true });
  useEffect(() => onSyncState(setSt), []);
  if (st.online && !st.pending) return null;
  if (!st.online) return (
    <span className="livepill lock" title="Entries are being saved on this device and will sync when you are back online">
      <span className="livedot" /> Offline{st.pending ? ` · ${st.pending} queued` : ""}
    </span>
  );
  return (
    <button className="livepill lock" onClick={flushQueue} title="Retry now">
      <span className="livedot" /> Syncing {st.pending}
    </button>
  );
}

// ---------- phone entry: one card per product instead of a 12-column table ----------
function EntryCards({ rows, move, moves, openCBP, closingCBP, closingPcs, openPcs, setCell, setCellTriple, canEdit }) {
  const step = (p, dim, delta) => {
    const cell = (moves[p.code] && moves[p.code][move.key]) || { c: 0, b: 0, p: 0 };
    setCell(p.code, move.key, dim, Math.max(0, (cell[dim] || 0) + delta));
  };
  return (
    <div className="ecards">
      {rows.map((p) => {
        const cell = (moves[p.code] && moves[p.code][move.key]) || { c: 0, b: 0, p: 0 };
        const od = openCBP(p.code), cd = closingCBP(p.code), cl = closingPcs(p.code);
        const touched = cell.c || cell.b || cell.p;
        return (
          <div key={p.code} className={"ecard2" + (cl < 0 ? " neg" : touched ? " touched" : "")}>
            <div className="ehead">
              <div>
                <div className="ename">{p.desc}</div>
                <div className="emeta">{p.code} · MRP {p.mrp} · opening {od.c}·{od.b}·{od.p} ({openPcs(p.code)} pcs)</div>
              </div>
              <div className={"eclose" + (cl < 0 ? " negtxt" : "")}>
                <span>{cd.c}·{cd.b}·{cd.p}</span>
                <small>{cl} pcs</small>
              </div>
            </div>
            <div className="esteps">
              {[["c", "Case"], ["b", "Box"], ["p", "Pcs"]].map(([dim, label]) => (
                <div className="estep" key={dim}>
                  <span>{label}</span>
                  <div>
                    <button disabled={!canEdit} onClick={() => step(p, dim, -1)} aria-label={`one less ${label}`}>−</button>
                    <b style={{ color: cell[dim] ? move.color : undefined }}>{cell[dim] || 0}</b>
                    <button disabled={!canEdit} onClick={() => step(p, dim, +1)} aria-label={`one more ${label}`}>+</button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        );
      })}
      {rows.length === 0 && <div className="mhint">Nothing matches. Clear the search or tick “show all”.</div>}
    </div>
  );
}

// ---------- tiny chart primitives (hand-drawn SVG, no chart library) ----------
function TrendChart({ series, height = 150, onPick, active }) {
  // series: [{date, out, in}]  — outward is the area, inward the dotted line
  const [hover, setHover] = useState(null);
  if (!series || series.length === 0) return <div className="chartempty">No movement recorded in this period.</div>;
  const W = 760, H = height, PL = 8, PR = 8, PT = 12, PB = 22;
  const max = Math.max(1, ...series.map((d) => Math.max(d.out, d.in)));
  const x = (i) => PL + (i * (W - PL - PR)) / Math.max(1, series.length - 1);
  const y = (v) => PT + (H - PT - PB) * (1 - v / max);
  const line = (key) => series.map((d, i) => `${i ? "L" : "M"}${x(i).toFixed(1)},${y(d[key]).toFixed(1)}`).join(" ");
  const area = `${line("out")} L${x(series.length - 1).toFixed(1)},${y(0)} L${x(0).toFixed(1)},${y(0)} Z`;
  const show = hover != null ? series[hover] : series[series.length - 1];
  return (
    <div className="chartwrap">
      <div className="charthead">
        <div>
          <div className="chartval">{show.out.toLocaleString("en-IN")} <small>pcs out</small></div>
          <div className="chartsub">{fmtDate(show.date)}{show.in ? ` · ${show.in.toLocaleString("en-IN")} in` : ""}</div>
        </div>
        <div className="chartlegend">
          <span><i className="sw out" /> Outward</span>
          <span><i className="sw inw" /> Inward</span>
        </div>
      </div>
      <svg viewBox={`0 0 ${W} ${H}`} preserveAspectRatio="none" className="chartsvg"
        onMouseLeave={() => setHover(null)}>
        <defs>
          <linearGradient id="gout" x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stopColor="var(--acc)" stopOpacity="0.18" />
            <stop offset="100%" stopColor="var(--acc)" stopOpacity="0" />
          </linearGradient>
        </defs>
        {[0.25, 0.5, 0.75].map((g) => <line key={g} x1={PL} x2={W - PR} y1={PT + (H - PT - PB) * g} y2={PT + (H - PT - PB) * g} className="gl" />)}
        <path d={area} fill="url(#gout)" />
        <path d={line("out")} className="pout" />
        <path d={line("in")} className="pin" />
        {series.map((d, i) => (
          <g key={d.date}>
            <rect x={x(i) - (W / series.length) / 2} y={0} width={W / series.length} height={H} fill="transparent"
              onMouseEnter={() => setHover(i)} onClick={() => onPick?.(d.date)} style={{ cursor: onPick ? "pointer" : "default" }} />
            {(hover === i || d.date === active) && <line x1={x(i)} x2={x(i)} y1={PT} y2={H - PB} className="cursorline" />}
            {(hover === i || d.date === active) && <circle cx={x(i)} cy={y(d.out)} r="3.5" className="dot" />}
          </g>
        ))}
        {series.map((d, i) => (i % Math.ceil(series.length / 7) === 0 || i === series.length - 1)
          ? <text key={"t" + d.date} x={x(i)} y={H - 6} className="xlab" textAnchor={i === 0 ? "start" : i === series.length - 1 ? "end" : "middle"}>{d.date.slice(8)}/{d.date.slice(5, 7)}</text>
          : null)}
      </svg>
    </div>
  );
}

function BarList({ rows, fmt, onPick, tone }) {
  const max = Math.max(1, ...rows.map((r) => Math.abs(r.v)));
  return (
    <div className="barlist">
      {rows.map((r, i) => (
        <button key={i} className="barrow" onClick={() => onPick?.(r)} disabled={!onPick}>
          <span className="blabel" title={r.label}>{r.label}{r.sub && <small> · {r.sub}</small>}</span>
          <span className="btrack"><i style={{ width: `${(Math.abs(r.v) / max) * 100}%`, background: tone === "bad" ? "var(--bad)" : tone === "warn" ? "#e0a21a" : "var(--acc)" }} /></span>
          <span className="bval">{fmt(r.v)}</span>
        </button>
      ))}
      {rows.length === 0 && <div className="chartempty">Nothing to show.</div>}
    </div>
  );
}

function Donut({ parts, size = 118 }) {
  const total = parts.reduce((a, p) => a + p.v, 0);
  const R = size / 2, r = R - 13, C = 2 * Math.PI * r;
  let acc = 0;
  return (
    <div className="donutwrap">
      <svg width={size} height={size} viewBox={`0 0 ${size} ${size}`}>
        <circle cx={R} cy={R} r={r} className="dbg" strokeWidth="13" fill="none" />
        {total > 0 && parts.map((p, i) => {
          const len = (p.v / total) * C;
          const el = <circle key={i} cx={R} cy={R} r={r} fill="none" stroke={p.color} strokeWidth="13"
            strokeDasharray={`${len} ${C - len}`} strokeDashoffset={-acc} transform={`rotate(-90 ${R} ${R})`} />;
          acc += len; return el;
        })}
        <text x={R} y={R - 2} className="dnum" textAnchor="middle">{total.toLocaleString("en-IN")}</text>
        <text x={R} y={R + 13} className="dlab" textAnchor="middle">pcs moved</text>
      </svg>
      <div className="dlegend">
        {parts.map((p, i) => (
          <div key={i}><i style={{ background: p.color }} /><span>{p.label}</span><b>{p.v.toLocaleString("en-IN")}</b></div>
        ))}
      </div>
    </div>
  );
}

// ---------- the day's state and its one next action, kept to a single control ----------
function DayControl({ locked, reported, saving, genning, blocked, isAdmin, onSave, onReport, onReopen }) {
  const [menu, setMenu] = useState(false);
  const done = locked && reported;
  return (
    <div className="daygrp">
      {!locked && (
        <button className="save" onClick={onSave} disabled={saving || blocked}
          title={blocked ? "Generate the previous day's report first" : "Lock this day so it can't be edited"}>
          {saving ? "Saving…" : <><Ic n="lock" s={13} /> Save &amp; lock</>}
        </button>
      )}
      {locked && !reported && (
        <button className="save pulse" onClick={onReport} disabled={genning} title="Generate the daily PDF report">
          {genning ? "Generating…" : <><Ic n="file" s={13} /> Generate report</>}
        </button>
      )}
      {done && <span className="daydone" title="This day is locked and its report has been generated"><Ic n="check" s={13} /> Day closed</span>}
      {locked && (
        <div style={{ position: "relative" }}>
          <button className="ghost2 icon" onClick={() => setMenu((v) => !v)} title="More">⋯</button>
          {menu && <>
            <div className="hfback" onClick={() => setMenu(false)} />
            <div className="daymenu">
              <button className="profitem" onClick={() => { setMenu(false); onReport(); }} disabled={genning}>
                <Ic n="file" s={14} /> {reported ? "Generate report again" : "Generate report"}
              </button>
              {isAdmin && (
                <button className="profitem danger" onClick={() => { setMenu(false); onReopen(); }} disabled={saving || genning}>
                  <Ic n="refresh" s={14} /> Reopen day
                </button>
              )}
            </div>
          </>}
        </div>
      )}
    </div>
  );
}

// ---------- icon rail: modules + sign-out ----------
function Rail({ items, onSignOut, email, role, onPreviewRep }) {
  const [menu, setMenu] = useState(false);
  const [pwSignal, setPwSignal] = useState(0);
  return (
    <div className="rail">
      <div className="raillogo" aria-label="Anchor"><Ic n="anchor" s={17} /></div>
      {items.map((it) => (
        <button key={it.key} className={"ric" + (it.on ? " on" : "")} onClick={it.onClick} aria-label={it.label} type="button">
          <Ic n={it.icon} s={17} />
          {it.dot && <span className="rdot" />}
          <span className="rtip">{it.label}</span>
        </button>
      ))}
      <div className="rspacer" />
      <div style={{ position: "relative" }}>
        <button className={"rav" + (menu ? " on" : "")} onClick={() => setMenu((v) => !v)} title={email} type="button">
          {(email || "?").slice(0, 2).toUpperCase()}
        </button>
        {menu && <>
          <div className="hfback" onClick={() => setMenu(false)} />
          <div className="profpop">
            <div className="profhead">
              <div className="profav">{(email || "?").slice(0, 2).toUpperCase()}</div>
              <div style={{ minWidth: 0 }}>
                <div className="profname">{(email || "").split("@")[0]}</div>
                <div className="profmail">{email}</div>
                {role && <div className="profrole">{role}</div>}
              </div>
            </div>
            <button className="profitem" onClick={() => { setMenu(false); setPwSignal((n2) => n2 + 1); }}>
              <Ic n="lock" s={14} /> Change password
            </button>
            {onPreviewRep && (
              <button className="profitem" onClick={() => { setMenu(false); onPreviewRep(); }}>
                <Ic n="eye" s={14} /> Preview sales app
              </button>
            )}
            <button className="profitem danger" onClick={() => { setMenu(false); onSignOut(); }}>
              <Ic n="power" s={14} /> Sign out
            </button>
          </div>
        </>}
      </div>
      <PasswordButton email={email} hideTrigger openSignal={pwSignal} />
    </div>
  );
}

// ---------- wholesale invoicing module ----------
function InvoicingModule({ wh, allowedWh, setWh, products, config, myEmail, isAdmin, readOnly, signOut, onSwitchModule }) {
  const ro = readOnly;
  const [view, setView] = useState("invoices"); // invoices | so | payments | credit | ledger | parties
  const [parties, setParties] = useState([]);
  const [payments, setPayments] = useState([]);
  const [cnotes, setCnotes] = useState([]);
  const [invoices, setInvoices] = useState([]);
  const [sos, setSos] = useState([]);
  const [editing, setEditing] = useState(null);   // {kind:'invoice'|'so'|'return', ...}
  const [pickQuery, setPickQuery] = useState("");
  const [ledgerParty, setLedgerParty] = useState("");
  const [ledgerRows, setLedgerRows] = useState(null);
  const [payForm, setPayForm] = useState(null);    // add-payment form
  const [payPending, setPayPending] = useState([]); // pending invoices for the chosen party
  const [partyForm, setPartyForm] = useState(null);
  const [company, setCompany] = useState(COMPANY_DEFAULT);
  const [palOpen, setPalOpen] = usePalette();
  const [impact, setImpact] = useState(null);      // stock position after posting {warehouse,date,rows}
  const [impactBusy, setImpactBusy] = useState(false);
  const [coForm, setCoForm] = useState(null);
  const [preview, setPreview] = useState(null);    // {doc, heading, prefix, showPricing}
  const [dbErr, setDbErr] = useState(null);
  const [busy, setBusy] = useState(false);
  const openPreview = (doc0, kind) => setPreview({ doc: kind === "payment" ? { ...doc0, no: doc0.no || "RCPT-" + String(doc0.id || "").replace(/^pay_/, "") } : doc0, kind,
    heading: kind === "so" ? "SALES ORDER" : kind === "return" ? "CREDIT NOTE" : kind === "payment" ? "PAYMENT RECEIPT" : "WHOLESALE INVOICE",
    prefix: kind === "so" ? "SO" : kind === "return" ? "CreditNote" : kind === "payment" ? "Receipt" : "Invoice",
    showPricing: kind !== "so" });

  const prodByCode = useMemo(() => { const m = {}; (products || []).forEach((p) => (m[p.code] = p)); return m; }, [products]);
  const costOf = (code, mrp) => skuPricing(mrp, config.perSku[code] || {}, config.ourMargin).cost;
  // standard wholesale discount % defined per product (from the Excel 'Standard Discount %')
  const stdDisc = (code) => normWs(config.perSku[code]?.ws ?? SKU_DEFAULTS.ws);
  const wsRate = (p) => Math.round(p.mrp / (1 + stdDisc(p.code) / 100) * 100) / 100;  // standard SP
  // suggested ACTUAL discount: the % last billed to THIS party for THIS product,
  // else the % last billed to anyone for it, else the standard.
  const suggestDisc = (partyId, code, std) => {
    const discOf = (it) => it.disc != null ? Number(it.disc)
      : (it.mrp ? (1 - (Number(it.rate) || 0) / it.mrp) * 100 : null);
    const scan = (list) => {
      let best = null, bestDate = "";
      list.forEach((inv) => inv.items?.forEach((it) => {
        if (it.code !== code) return;
        const d = discOf(it);
        if (d == null || !(inv.date >= bestDate)) return;
        bestDate = inv.date; best = Math.round(d * 100) / 100;
      }));
      return best;
    };
    const cfgAct = config.perSku[code]?.wsActual;
    return (partyId && scan(invoices.filter((i) => i.partyId === partyId)))
        ?? scan(invoices)
        ?? (cfgAct != null && cfgAct !== "" ? normWs(cfgAct) : null)
        ?? std;
  };
  const partyName = (id) => parties.find((x) => x.id === id)?.name || "—";

  useEffect(() => { let a = true; (async () => {
    try { const [pa, pay, cn, co] = await Promise.all([kvGet(K_PARTIES), kvGet(K_PAYMENTS), kvGet(K_CNOTES), kvGet(K_COMPANY)]);
      if (a) { setParties(pa || []); setPayments(pay || []); setCnotes(cn || []); setCompany({ ...COMPANY_DEFAULT, ...(co || {}) }); } }
    catch (e) { setDbErr(e.message || String(e)); }
  })(); return () => { a = false; }; }, []);
  useEffect(() => { if (!wh) return; let a = true; (async () => {
    try { const [inv, so] = await Promise.all([kvGet(invoicesKey(wh)), kvGet(soKey(wh))]);
      if (a) { setInvoices(inv || []); setSos(so || []); } }
    catch (e) { setDbErr(e.message || String(e)); }
  })(); return () => { a = false; }; }, [wh]);

  const saveParties = (v) => { setParties(v); kvSet(K_PARTIES, v).catch((e) => setDbErr(String(e))); };
  const saveCompany = (v) => { setCompany(v); kvSet(K_COMPANY, v).catch((e) => setDbErr(String(e))); };
  const approvePayment = (p) => {
    const list = payments.map((x) => (x.id === p.id ? { ...x, approved: { by: myEmail, at: new Date().toISOString() } } : x));
    savePayments(list);
    toastUndo(`${inr(p.amount)} from ${partyName(p.partyId)} posted to the ledger`,
      () => savePayments(payments.map((x) => (x.id === p.id ? { ...x, approved: null } : x))));
  };
  const unapprovePayment = (p) => {
    const list = payments.map((x) => (x.id === p.id ? { ...x, approved: null } : x));
    savePayments(list);
    toastUndo(`${inr(p.amount)} removed from the ledger`, () => savePayments(payments));
  };
  const savePayments = (v) => { setPayments(v); kvSet(K_PAYMENTS, v).catch((e) => setDbErr(String(e))); };
  const saveCnotes = (v) => { setCnotes(v); kvSet(K_CNOTES, v).catch((e) => setDbErr(String(e))); };
  const saveInvoices = async (v) => { setInvoices(v); await kvSet(invoicesKey(wh), v); };
  const saveSos = async (v) => { setSos(v); await kvSet(soKey(wh), v); };

  const linePcs = (it) => toPcs(it.c, it.b, it.p, it.pcsCase, it.pcsOuter);
  const lineRate = (it) => it.disc != null && it.mrp ? Math.round(it.mrp * (1 - Number(it.disc) / 100) * 100) / 100 : (Number(it.rate) || 0);
  const lineAmt = (it) => linePcs(it) * lineRate(it);
  const marginPc = (it) => lineRate(it) - (it.cost || 0);
  const excessPc = (it) => (Number(it.disc) || 0) - (Number(it.std) || 0);
  const docTotal = (d) => (d.items || []).reduce((a, it) => a + lineAmt(it), 0);
  // ---- GST: our wholesale rate is GST-inclusive, so tax is extracted out of the line amount ----
  const gstPct = (it) => { const g = config.perSku?.[it.code]?.gst; return g == null ? SKU_DEFAULTS.gst : Number(g); };
  const hsnOf = (it) => config.perSku?.[it.code]?.hsn || company.hsn || "1806";
  const partyOf = (id) => parties.find((x) => x.id === id) || {};
  const taxBreak = (d) => {
    const party = partyOf(d.partyId);
    const inter = !!(party.stateCode && company.stateCode && String(party.stateCode) !== String(company.stateCode));
    const groups = {}; let taxable = 0, tax = 0, gross = 0;
    (d.items || []).forEach((it) => {
      const g = gstPct(it), amt = lineAmt(it), tv = amt / (1 + g / 100), tx = amt - tv;
      const key = hsnOf(it) + "|" + g;
      if (!groups[key]) groups[key] = { hsn: hsnOf(it), gst: g, taxable: 0, tax: 0 };
      groups[key].taxable += tv; groups[key].tax += tx;
      taxable += tv; tax += tx; gross += amt;
    });
    const total = Math.round(gross);
    return { inter, rows: Object.values(groups), taxable, tax, gross, roundOff: total - gross, total, party };
  };
  const rateEx = (it) => lineRate(it) / (1 + gstPct(it) / 100);
  const nextNo = (list, pfx) => { const nums = (list || []).map((i) => parseInt(String(i.no).replace(/\D/g, ""), 10) || 0); return pfx + "-" + String((nums.length ? Math.max(...nums) : 0) + 1).padStart(4, "0"); };

  const newInvoice = () => setEditing({ kind: "invoice", id: "inv_" + Date.now(), no: nextNo(invoices, "INV"), date: todayStr(), partyId: "", warehouse: wh, items: [], note: "", posted: null, soId: null, by: myEmail });
  const newSO = () => setEditing({ kind: "so", id: "so_" + Date.now(), no: nextNo(sos, "SO"), date: todayStr(), partyId: "", warehouse: wh, items: [], note: "", status: "open", by: myEmail });
  // one item-wise credit note; "restock" decides whether it adds stock back via Edit/Cancel
  const newReturn = () => setEditing({ kind: "return", id: "cn_" + Date.now(), no: nextNo(cnotes, "CN"), date: todayStr(), partyId: "", warehouse: wh, type: "return", restock: true, items: [], note: "", posted: null });
  const openDoc = (kind, doc) => setEditing({ kind, ...JSON.parse(JSON.stringify(doc)) });

  const addLine = (p) => {
    setEditing((e) => {
      const std = stdDisc(p.code);
      const disc = suggestDisc(e.partyId, p.code, std);
      return { ...e, items: [...e.items, { code: p.code, desc: p.desc, c: 0, b: 0, p: 0,
        std, disc, rate: Math.round(p.mrp * (1 - disc / 100) * 100) / 100,
        cost: costOf(p.code, p.mrp), mrp: p.mrp, pcsCase: p.pcsCase, pcsOuter: p.pcsOuter }] };
    });
    setPickQuery("");
  };
  const setLine = (i, f, v) => setEditing((e) => {
    const items = e.items.slice(); const it = { ...items[i], [f]: v };
    if (f === "disc" && it.mrp) it.rate = Math.round(it.mrp * (1 - Number(v) / 100) * 100) / 100;
    if (f === "rate" && it.mrp) it.disc = Math.round((1 - Number(v) / it.mrp) * 10000) / 100;
    items[i] = it; return { ...e, items };
  });
  const setLineTriple = (i, t) => setEditing((e) => {
    const items = e.items.slice();
    items[i] = { ...items[i], c: t.c || 0, b: t.b || 0, p: t.p || 0 };
    return { ...e, items };
  });
  // re-suggest discounts for all lines when the party changes
  const reSuggest = (partyId) => setEditing((e) => ({ ...e, partyId, items: (e.items || []).map((it) => {
    const std = it.std ?? stdDisc(it.code);
    const disc = suggestDisc(partyId, it.code, std);
    return { ...it, std, disc, rate: Math.round(it.mrp * (1 - disc / 100) * 100) / 100 };
  }) }));
  const delLine = (i) => setEditing((e) => ({ ...e, items: e.items.filter((_, x) => x !== i) }));

  const dPickQuery = useDeferredValue(pickQuery);
  const psFiltered = useMemo(() => { const q = dPickQuery.trim().toLowerCase(); if (!q) return [];
    return (products || []).filter((p) => p.desc.toLowerCase().includes(q) || p.code.toLowerCase().includes(q)).slice(0, 8); }, [dPickQuery, products]);
  // amount paid against an invoice, and its outstanding balance
  // A payment counts once accounts have approved it. Payments recorded before
  // approval existed have no `approved` key at all — those are treated as
  // approved, so historical ledgers don't change. Only an explicit null, which
  // is what the rep app writes, means "pending".
  const payApproved = (p) => !("approved" in p) || !!p.approved;
  const paidFor = (invId) => payments.filter((p) => p.invoiceId === invId && payApproved(p)).reduce((a, p) => a + (Number(p.amount) || 0), 0);
  // pending (not fully paid) invoices for a party, across all warehouses
  const loadPending = async (pid) => {
    if (!pid) { setPayPending([]); return; }
    let list = [];
    for (const w of allowedWh) { const inv = (await kvGet(invoicesKey(w))) || []; list = list.concat(inv.filter((i) => i.partyId === pid).map((i) => ({ ...i, _w: w }))); }
    const pend = list.map((i) => ({ ...i, _bal: (i.items || []).reduce((a, it) => a + toPcs(it.c, it.b, it.p, it.pcsCase, it.pcsOuter) * (Number(it.rate) || 0), 0) - paidFor(i.id) })).filter((i) => i._bal > 0.01);
    setPayPending(pend);
  };

  // adjust a warehouse-day's movement field by items (reverse prevItems first)
  const postMovement = async (warehouse, date, field, items, prevItems) => {
    const key = mvKey(warehouse, date);
    const mv = (await kvGet(key)) || {};
    const apply = (code, dc, db, dp) => { const row = { ...(mv[code] || {}) }; const cell = { ...(row[field] || { c: 0, b: 0, p: 0 }) }; cell.c += dc; cell.b += db; cell.p += dp; row[field] = cell; mv[code] = row; };
    (prevItems || []).forEach((it) => apply(it.code, -it.c, -it.b, -it.p));
    (items || []).forEach((it) => apply(it.code, it.c, it.b, it.p));
    await kvSet(key, mv);
  };
  const snapItems = (items) => items.map((it) => ({ code: it.code, c: it.c, b: it.b, p: it.p }));

  // stock on hand for the document's warehouse and date, excluding what this document itself already posted
  const [avail, setAvail] = useState(null);     // { code: pcs } | null while loading
  useEffect(() => {
    let alive = true;
    const doc = editing;
    if (!doc || !doc.warehouse || !doc.date || doc.kind === "return") { setAvail(null); return; }
    (async () => {
      try {
        const [openAll, mv] = await Promise.all([
          resolveOpening(doc.warehouse, doc.date, products || []),
          kvGet(mvKey(doc.warehouse, doc.date)),
        ]);
        if (!alive) return;
        const own = {};
        (doc.posted?.items || []).forEach((it) => { own[it.code] = { c: it.c, b: it.b, p: it.p }; });
        const map = {};
        (products || []).forEach((pr) => {
          const op = asCBP((openAll || {})[pr.code], pr);
          const row = { ...((mv || {})[pr.code] || {}) };
          // take our own posting back out, so editing a posted invoice doesn't double-count it
          if (own[pr.code] && row.whole) {
            row.whole = { c: (row.whole.c || 0) - own[pr.code].c, b: (row.whole.b || 0) - own[pr.code].b, p: (row.whole.p || 0) - own[pr.code].p };
          }
          map[pr.code] = cbpPcs(borrow(computeClosing(op, row), pr), pr);
        });
        setAvail(map);
      } catch { if (alive) setAvail(null); }
    })();
    return () => { alive = false; };
  }, [editing?.id, editing?.warehouse, editing?.date, editing?.posted?.at, products]);
  const shortBy = (it) => (avail && avail[it.code] != null ? linePcs(it) - avail[it.code] : 0);

  // live stock position (same numbers as the Stock Report) for the items on a posted document
  const loadImpact = async (doc) => {
    if (!doc || !doc.warehouse || !(doc.items || []).length) { setImpact(null); return; }
    setImpactBusy(true);
    try {
      const [openAll, mv] = await Promise.all([
        resolveOpening(doc.warehouse, doc.date, products || []),
        kvGet(mvKey(doc.warehouse, doc.date)),
      ]);
      const codes = [...new Set(doc.items.map((it) => it.code))];
      const rows = codes.map((code) => {
        const pr = prodByCode[code] || { code, desc: code, pcsCase: 1, pcsOuter: 1 };
        const op = asCBP((openAll || {})[code], pr);
        const row = (mv || {})[code] || {};
        const cl = borrow(computeClosing(op, row), pr);
        return { code, desc: pr.desc, pr, open: op, row, closing: cl };
      });
      setImpact({ warehouse: doc.warehouse, date: doc.date, rows });
    } catch (e) { setDbErr("Stock position: " + (e.message || e)); }
    setImpactBusy(false);
  };
  useEffect(() => {
    if (editing && editing.kind === "invoice" && editing.posted) loadImpact(editing);
    else setImpact(null);
  }, [editing?.id, editing?.posted?.at]);

  // ---- invoice actions ----
  const saveDraftInvoice = async (inv) => { const list = invoices.slice(); const i = list.findIndex((x) => x.id === inv.id); if (i >= 0) list[i] = inv; else list.push(inv); await saveInvoices(list); };
  const postInvoice = async (inv) => {
    const short = (inv.items || []).filter((it) => shortBy(it) > 0);
    if (short.length && !(await confirmAsync({
      title: "Post more than you have?",
      body: `${short.length} line(s) bill more than ${inv.warehouse} holds on ${fmtDate(inv.date)} — ${short.slice(0, 3).map((it) => `${it.desc} short ${shortBy(it)} pcs`).join(", ")}${short.length > 3 ? "…" : ""}. Posting will leave stock negative.`,
      confirmLabel: "Post anyway", tone: "bad",
    }))) return;
    setBusy(true);
    try {
      const locked = await kvGet(lockKey(inv.warehouse, inv.date));
      if (locked && !isAdmin) { toastErr(`${fmtDate(inv.date)} is locked — ask an admin to reopen it.`); setBusy(false); return; }
      await postMovement(inv.warehouse, inv.date, "whole", inv.items, inv.posted?.items);
      const updated = { ...inv, posted: { at: new Date().toISOString(), by: myEmail, items: snapItems(inv.items) } };
      await saveDraftInvoice(updated); setEditing(updated);
      await loadImpact(updated);
      toastOk(`${inv.no} posted — wholesale stock-out on ${fmtDate(inv.date)}`);
    } catch (e) { setDbErr("Post failed: " + (e.message || e)); }
    setBusy(false);
  };
  const unpostInvoice = async (inv) => {
    if (!inv.posted) return;
    const was = inv.posted;
    setBusy(true);
    try {
      await postMovement(inv.warehouse, inv.date, "whole", [], was.items);
      await saveDraftInvoice({ ...inv, posted: null });
      setEditing((e) => (e && e.id === inv.id ? { ...e, posted: null } : e));
      toastUndo(`Stock posting for ${inv.no} removed`, async () => {
        await postMovement(inv.warehouse, inv.date, "whole", was.items, null);
        await saveDraftInvoice({ ...inv, posted: was });
        setEditing((e) => (e && e.id === inv.id ? { ...e, posted: was } : e));
      });
    } catch (e) { setDbErr(String(e)); }
    setBusy(false);
  };
  const deleteInvoice = async (inv) => {
    const prev = invoices;
    if (inv.posted) await postMovement(inv.warehouse, inv.date, "whole", [], inv.posted.items);
    await saveInvoices(invoices.filter((x) => x.id !== inv.id));
    if (inv.soId) { const so = sos.find((x) => x.id === inv.soId); if (so) await saveSO({ ...so, status: "open" }); }
    setEditing(null); setView("invoices");
    toastUndo(`Invoice ${inv.no} deleted`, async () => {
      await saveInvoices(prev);
      if (inv.posted) await postMovement(inv.warehouse, inv.date, "whole", inv.posted.items, null);
      if (inv.soId) { const so = sos.find((x) => x.id === inv.soId); if (so) await saveSO({ ...so, status: "invoiced" }); }
    });
  };

  // ---- SO actions ----
  const saveSO = async (so) => { const list = sos.slice(); const i = list.findIndex((x) => x.id === so.id); if (i >= 0) list[i] = so; else list.push(so); await saveSos(list); };
  const soToInvoice = async (so) => {
    setBusy(true);
    try {
      await saveSO({ ...so, status: "invoiced" });
      // rebuild each line with fresh WS rate + cost (SO never exposed pricing)
      const items = (so.items || []).map((it) => {
        const std = stdDisc(it.code), disc = suggestDisc(so.partyId, it.code, std);
        return { ...it, std, disc, rate: Math.round(it.mrp * (1 - disc / 100) * 100) / 100, cost: costOf(it.code, it.mrp) };
      });
      const inv = { kind: "invoice", id: "inv_" + Date.now(), no: nextNo(invoices, "INV"), date: todayStr(), partyId: so.partyId, warehouse: so.warehouse || wh, items, note: `From ${so.no}`, posted: null, soId: so.id };
      const list = invoices.slice(); list.push(inv); await saveInvoices(list);
      setView("invoices");
      setEditing(inv);
    } catch (e) { setDbErr("Create invoice failed: " + (e.message || e)); }
    setBusy(false);
  };
  // pull an open SO's lines into the invoice being edited, and mark the SO invoiced
  const loadSOIntoInvoice = (soId) => {
    const so = sos.find((s) => s.id === soId); if (!so) return;
    const items = (so.items || []).map((it) => {
      const std = stdDisc(it.code), disc = suggestDisc(so.partyId, it.code, std);
      return { ...it, std, disc, rate: Math.round(it.mrp * (1 - disc / 100) * 100) / 100, cost: costOf(it.code, it.mrp) };
    });
    setEditing((e) => ({ ...e, items: [...e.items, ...items], soId: soId, note: e.note || `From ${so.no}` }));
    saveSO({ ...so, status: "invoiced" });
  };
  const invOfSO = (so) => so && invoices.find((i) => i.soId === so.id);
  const deleteSO = async (so) => {
    const prev = sos;
    await saveSos(sos.filter((x) => x.id !== so.id));
    setEditing(null); setView("so");
    toastUndo(`${so.no} deleted`, () => saveSos(prev));
  };

  // ---- credit note actions: always item-wise; restock=true also adds stock back ----
  const postReturn = async (ret) => {
    setBusy(true);
    try {
      if (ret.restock) {
        const locked = await kvGet(lockKey(ret.warehouse, ret.date));
        if (locked && !isAdmin) { toastErr(`${fmtDate(ret.date)} is locked — ask an admin to reopen it.`); setBusy(false); return; }
        await postMovement(ret.warehouse, ret.date, "edit", ret.items, ret.posted?.items);
      } else if (ret.posted) {
        await postMovement(ret.warehouse, ret.date, "edit", [], ret.posted.items); // was restocked before, now not
      }
      const stamp = { at: new Date().toISOString(), by: myEmail };
      const updated = { ...ret, amount: docTotal(ret), approved: stamp, posted: { ...stamp, items: ret.restock ? snapItems(ret.items) : [] } };
      const list = cnotes.slice(); const i = list.findIndex((x) => x.id === ret.id); if (i >= 0) list[i] = updated; else list.push(updated);
      saveCnotes(list); setEditing(null);
      toastOk(ret.restock
        ? `Credit note ${ret.no} approved — party credited and stock added back on ${fmtDate(ret.date)}.`
        : `Credit note ${ret.no} approved — party credited, no stock change.`);
    } catch (e) { setDbErr("Post failed: " + (e.message || e)); }
    setBusy(false);
  };
  const saveDraftReturn = (ret) => { const list = cnotes.slice(); const upd = { ...ret, amount: docTotal(ret) }; const i = list.findIndex((x) => x.id === ret.id); if (i >= 0) list[i] = upd; else list.push(upd); saveCnotes(list); };
  const deleteCnote = async (cn) => {
    const prev = cnotes;
    if (cn.posted?.items?.length) await postMovement(cn.warehouse, cn.date, "edit", [], cn.posted.items);
    saveCnotes(cnotes.filter((x) => x.id !== cn.id));
    setEditing(null);
    toastUndo(`${cn.no || "Credit note"} deleted`, async () => {
      saveCnotes(prev);
      if (cn.posted?.items?.length) await postMovement(cn.warehouse, cn.date, "edit", cn.posted.items, null);
    });
  };
  // send an approved CN back to draft: reverse any stock and drop it from the ledger
  const unapproveCN = async (cn) => {
    const wasApproved = cn.approved, wasPosted = cn.posted;
    setBusy(true);
    try {
      if (cn.posted?.items?.length) await postMovement(cn.warehouse, cn.date, "edit", [], cn.posted.items);
      const upd = { ...cn, approved: null, posted: null };
      const list = cnotes.slice(); const i = list.findIndex((x) => x.id === cn.id); if (i >= 0) list[i] = upd;
      saveCnotes(list); setEditing((e) => e && { ...e, approved: null, posted: null });
      toastUndo(`${cn.no} returned to draft — it no longer shows in the party ledger`, async () => {
        if (wasPosted?.items?.length) await postMovement(cn.warehouse, cn.date, "edit", wasPosted.items, null);
        const back = cnotes.slice(); const j = back.findIndex((x) => x.id === cn.id);
        if (j >= 0) back[j] = { ...cn, approved: wasApproved, posted: wasPosted };
        saveCnotes(back);
        setEditing((e) => (e && e.id === cn.id ? { ...e, approved: wasApproved, posted: wasPosted } : e));
      });
    } catch (e) { setDbErr("Un-approve failed: " + (e.message || e)); }
    setBusy(false);
  };

  // ---- party ledger (across all warehouses) ----
  const buildLedger = async (pid) => {
    setBusy(true);
    try {
      let invAll = [];
      for (const w of allowedWh) { const list = (await kvGet(invoicesKey(w))) || []; invAll = invAll.concat(list.filter((i) => i.partyId === pid).map((i) => ({ ...i, _w: w }))); }
      const tx = [];
      const p = parties.find((x) => x.id === pid);
      if (p && Number(p.opening)) tx.push({ date: "0000-00-00", type: "Opening", ref: "", debit: p.opening > 0 ? p.opening : 0, credit: p.opening < 0 ? -p.opening : 0 });
      invAll.forEach((i) => tx.push({ date: i.date, type: "Invoice", ref: `${i.no} · ${i._w}`, debit: docTotal(i), credit: 0, doc: i, kind: "invoice" }));
      payments.filter((x) => x.partyId === pid && payApproved(x)).forEach((x) => tx.push({ date: x.date, type: "Payment", ref: `${x.mode || "Receipt"}${invAll.find((i) => i.id === x.invoiceId) ? " · " + invAll.find((i) => i.id === x.invoiceId).no : ""}`, debit: 0, credit: Number(x.amount) || 0, doc: x, kind: "payment" }));
      // only APPROVED (issued) credit notes affect the ledger — drafts await accounts approval
      cnotes.filter((x) => x.partyId === pid && (x.posted || x.approved)).forEach((x) => tx.push({ date: x.date, type: "Credit Note", ref: x.no || "", debit: 0, credit: (x.items && x.items.length) ? docTotal(x) : (Number(x.amount) || 0), doc: x, kind: "return" }));
      tx.sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0));
      let bal = 0; tx.forEach((t) => { bal += t.debit - t.credit; t.balance = bal; });
      setLedgerRows(tx);
    } catch (e) { setDbErr(String(e)); }
    setBusy(false);
  };

  // ---- PDFs ----
  const brandHead = (doc, W, heading) => {
    doc.setFont("helvetica", "bold"); doc.setFontSize(16); doc.setTextColor(107, 31, 36); doc.text("KWALITY VENTURES", 14, 16);
    doc.setFont("helvetica", "normal"); doc.setFontSize(9); doc.setTextColor(90, 74, 58); doc.text("Mondelez Distribution", 14, 21.5);
    doc.setFont("helvetica", "bold"); doc.setFontSize(13); doc.setTextColor(42, 32, 24); doc.text(heading, W - 14, 16, { align: "right" });
  };
  const docPDF = (d, heading, prefix, showPricing = true, kind) => {
    const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
    const W = doc.internal.pageSize.getWidth(), H = doc.internal.pageSize.getHeight();
    const title = kind === "so" ? "SALES ORDER" : kind === "return" ? "CREDIT NOTE" : kind === "payment" ? "PAYMENT RECEIPT" : "TAX INVOICE";
    const foot = () => { doc.setFont("helvetica", "normal"); doc.setFontSize(7.5); doc.setTextColor(150, 138, 114);
      doc.text("An app by Jain Ankit and Co, Chartered Accountants", 14, H - 8); };

    // ---- header: firm block + document meta ----
    doc.setFont("helvetica", "bold"); doc.setFontSize(13); doc.setTextColor(107, 31, 36);
    doc.text(title, W / 2, 14, { align: "center" });
    doc.setDrawColor(210, 194, 168); doc.line(14, 17, W - 14, 17);
    let y = 23;
    doc.setFont("helvetica", "bold"); doc.setFontSize(13); doc.setTextColor(107, 31, 36); doc.text(company.name || "", 14, y);
    doc.setFont("helvetica", "normal"); doc.setFontSize(8.5); doc.setTextColor(90, 74, 58);
    const left = [company.sub, company.addr, [company.city, company.pin].filter(Boolean).join(" - "),
      company.state ? `${company.state} (${company.stateCode || ""})` : "",
      company.gstin ? `GSTIN: ${company.gstin}` : "", company.fssai ? `FSSAI: ${company.fssai}` : "",
      [company.phone, company.email].filter(Boolean).join(" | ")].filter(Boolean);
    let ly = y + 5; left.forEach((t) => { doc.text(String(t), 14, ly); ly += 4.2; });
    const pr = partyOf(d.partyId);
    const right = [`No: ${d.no}`, `Date: ${fmtDate(d.date)}`, `Warehouse: ${d.warehouse || wh}`,
      (kind !== "payment" && pr.stateCode) ? `Place of supply: ${pr.state} (${pr.stateCode})` : ""].filter(Boolean);
    let ry = y; right.forEach((t) => { doc.text(String(t), W - 14, ry, { align: "right" }); ry += 4.2; });

    // ---- party block ----
    let by = Math.max(ly, ry) + 3;
    doc.setFont("helvetica", "bold"); doc.setFontSize(8.5); doc.setTextColor(107, 31, 36);
    doc.text(kind === "payment" ? "Received from" : kind === "return" ? "Credit to" : "Billed to", 14, by); by += 4.5;
    doc.setTextColor(42, 32, 24); doc.text(partyName(d.partyId), 14, by); by += 4.2;
    doc.setFont("helvetica", "normal"); doc.setTextColor(90, 74, 58);
    [pr.addr, [pr.city, pr.pin].filter(Boolean).join(" - "), pr.state ? `${pr.state} (${pr.stateCode || ""})` : "",
      `GSTIN: ${pr.gstin || "Unregistered"}${pr.phone ? " | " + pr.phone : ""}`].filter(Boolean)
      .forEach((t) => { doc.text(String(t), 14, by); by += 4.2; });

    const tStyles = { font: "helvetica", fontSize: 7.6, cellPadding: 1.3, textColor: [42, 32, 24], lineColor: [210, 194, 168] };
    const tHead = { fillColor: [239, 230, 214], textColor: [91, 74, 58], fontStyle: "bold", fontSize: 7.6 };

    if (kind === "payment") {
      autoTable(doc, { startY: by + 3, theme: "grid",
        body: [["Amount", "Rs " + Math.round(Number(d.amount) || 0).toLocaleString("en-IN")], ["Mode", d.mode || "-"],
          ["Against invoice", (invoices.find((i) => i.id === d.invoiceId)?.no) || d.invoiceId || "-"],
          ["Remarks", d.note || "-"], ["Recorded by", d.by || "-"], ["In words", inWords(d.amount)]],
        styles: { ...tStyles, fontSize: 9 }, columnStyles: { 0: { fontStyle: "bold", cellWidth: 48, fillColor: [249, 245, 237] } } });
      foot(); doc.save(`${prefix}_${d.no}_${d.date}.pdf`); return;
    }

    if (!showPricing) {
      autoTable(doc, { startY: by + 3, theme: "grid", head: [["#", "Product", "MRP", "Case", "Box", "Pcs", "Total Pcs"]],
        body: (d.items || []).map((it, i) => [i + 1, it.desc, it.mrp, it.c, it.b, it.p, linePcs(it)]),
        styles: tStyles, headStyles: tHead,
        columnStyles: { 0: { cellWidth: 8 }, 2: { halign: "right" }, 3: { halign: "right" }, 4: { halign: "right" }, 5: { halign: "right" }, 6: { halign: "right" } } });
      foot(); doc.save(`${prefix}_${d.no}_${d.date}.pdf`); return;
    }

    const tb = taxBreak(d);
    autoTable(doc, { startY: by + 3, theme: "grid",
      head: [["#", "Product", "HSN", "MRP", "C.B.P", "Pcs", "Rate\n(excl GST)", "Taxable", "GST%", "Tax", "Amount"]],
      body: (d.items || []).map((it, i) => { const g = gstPct(it), amt = lineAmt(it), tv = amt / (1 + g / 100);
        return [i + 1, it.desc, hsnOf(it), it.mrp, `${it.c}.${it.b}.${it.p}`, linePcs(it), rateEx(it).toFixed(2), tv.toFixed(2), g + "%", (amt - tv).toFixed(2), amt.toFixed(2)]; }),
      foot: [["", "Total", "", "", "", "", "", tb.taxable.toFixed(2), "", tb.tax.toFixed(2), tb.gross.toFixed(2)]],
      styles: tStyles, headStyles: tHead,
      footStyles: { fillColor: [249, 245, 237], textColor: [42, 32, 24], fontStyle: "bold", fontSize: 7.6, halign: "right" },
      columnStyles: { 0: { cellWidth: 7 }, 1: { cellWidth: 44 }, 2: { halign: "center" }, 3: { halign: "right" }, 4: { halign: "center" },
        5: { halign: "right" }, 6: { halign: "right" }, 7: { halign: "right" }, 8: { halign: "center" }, 9: { halign: "right" }, 10: { halign: "right" } } });

    let ty = doc.lastAutoTable.finalY + 6;
    // HSN-wise tax summary (left)
    autoTable(doc, { startY: ty, theme: "grid", margin: { left: 14, right: W / 2 + 2 },
      head: [tb.inter ? ["HSN", "Taxable", "IGST", "Tax"] : ["HSN", "Taxable", "CGST", "SGST", "Tax"]],
      body: tb.rows.map((r) => tb.inter
        ? [r.hsn, r.taxable.toFixed(2), `${r.gst}% ${r.tax.toFixed(2)}`, r.tax.toFixed(2)]
        : [r.hsn, r.taxable.toFixed(2), `${r.gst / 2}% ${(r.tax / 2).toFixed(2)}`, `${r.gst / 2}% ${(r.tax / 2).toFixed(2)}`, r.tax.toFixed(2)]),
      styles: tStyles, headStyles: tHead, columnStyles: { 1: { halign: "right" }, 2: { halign: "right" }, 3: { halign: "right" }, 4: { halign: "right" } } });
    const leftEnd = doc.lastAutoTable.finalY;

    // totals (right)
    const totRows = [["Taxable value", tb.taxable.toFixed(2)]];
    if (tb.inter) totRows.push(["IGST", tb.tax.toFixed(2)]);
    else { totRows.push(["CGST", (tb.tax / 2).toFixed(2)]); totRows.push(["SGST", (tb.tax / 2).toFixed(2)]); }
    totRows.push(["Round off", tb.roundOff.toFixed(2)]);
    totRows.push([kind === "return" ? "Credit total" : "Invoice total", "Rs " + Math.round(tb.total).toLocaleString("en-IN")]);
    autoTable(doc, { startY: ty, theme: "grid", margin: { left: W / 2 + 6, right: 14 }, body: totRows,
      styles: tStyles, columnStyles: { 0: { fontStyle: "bold", fillColor: [249, 245, 237] }, 1: { halign: "right" } },
      didParseCell: (h) => { if (h.row.index === totRows.length - 1) { h.cell.styles.fontStyle = "bold"; h.cell.styles.fontSize = 9; } } });

    let fy = Math.max(leftEnd, doc.lastAutoTable.finalY) + 6;
    doc.setFont("helvetica", "bold"); doc.setFontSize(8); doc.setTextColor(42, 32, 24);
    doc.text("Amount in words:", 14, fy);
    doc.setFont("helvetica", "normal");
    doc.text(doc.splitTextToSize(inWords(tb.total), W - 50), 42, fy); fy += 8;

    if (company.bankName || company.bankAc) {
      doc.setFont("helvetica", "bold"); doc.setFontSize(8); doc.text("Bank details", 14, fy); fy += 4;
      doc.setFont("helvetica", "normal"); doc.setTextColor(90, 74, 58);
      if (company.bankName) { doc.text([company.bankName, company.bankBranch].filter(Boolean).join(" | "), 14, fy); fy += 4; }
      if (company.bankAc) { doc.text(`A/c: ${company.bankAc}${company.bankIfsc ? " | IFSC: " + company.bankIfsc : ""}`, 14, fy); fy += 4; }
    }
    if (company.terms) { doc.setFontSize(7.5); doc.setTextColor(110, 96, 78);
      doc.text(doc.splitTextToSize("Terms: " + company.terms, W / 2 - 4), 14, fy + 2); }

    doc.setFont("helvetica", "normal"); doc.setFontSize(8); doc.setTextColor(42, 32, 24);
    doc.text(`For ${company.name}`, W - 14, H - 34, { align: "right" });
    doc.setDrawColor(201, 183, 154); doc.line(W - 70, H - 16, W - 14, H - 16);
    doc.setFontSize(7.5); doc.setTextColor(110, 96, 78); doc.text("Authorised Signatory", W - 14, H - 12, { align: "right" });
    foot();
    doc.save(`${prefix}_${d.no}_${d.date}.pdf`);
  };
  const ledgerPDF = () => {
    if (!ledgerRows) return; const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" }); const W = doc.internal.pageSize.getWidth();
    brandHead(doc, W, "PARTY LEDGER");
    doc.setFont("helvetica", "normal"); doc.setFontSize(10); doc.setTextColor(42, 32, 24); doc.text(partyName(ledgerParty), 14, 26);
    const body = ledgerRows.map((t) => [t.date === "0000-00-00" ? "Opening" : fmtDate(t.date), t.type, t.ref, t.debit ? Math.round(t.debit).toLocaleString("en-IN") : "", t.credit ? Math.round(t.credit).toLocaleString("en-IN") : "", Math.round(t.balance).toLocaleString("en-IN")]);
    autoTable(doc, { startY: 32, head: [["Date", "Type", "Ref", "Debit", "Credit", "Balance"]], body, theme: "grid",
      styles: { font: "helvetica", fontSize: 8.5, cellPadding: 1.4, lineColor: [210, 194, 168] }, headStyles: { fillColor: [239, 230, 214], textColor: [91, 74, 58], fontStyle: "bold" },
      columnStyles: { 3: { halign: "right" }, 4: { halign: "right" }, 5: { halign: "right" } } });
    const bal = ledgerRows.length ? ledgerRows[ledgerRows.length - 1].balance : 0;
    const y = doc.lastAutoTable.finalY + 8; doc.setFont("helvetica", "bold"); doc.setFontSize(12);
    doc.text(`Closing Balance: Rs ${Math.round(bal).toLocaleString("en-IN")} ${bal >= 0 ? "Dr" : "Cr"}`, W - 14, y, { align: "right" });
    doc.save(`Ledger_${partyName(ledgerParty).replace(/[^\w]+/g, "_")}.pdf`);
  };

  const TABS = [["invoices", "Invoices"], ["so", "Sales Orders"], ["payments", "Payments"], ["credit", "Credit / Returns"], ["ledger", "Party Ledger"], ["parties", "Parties"], ...(isAdmin ? [["settings", "Firm / GST Setup"]] : [])];

  const paletteGroups = [
    { name: "Go to", items: TABS.map(([k, label]) => ({ label, icon: "arrow", run: () => { setEditing(null); setView(k); } }))
      .concat([{ label: "Stock ledger", icon: "box", run: onSwitchModule }]) },
    { name: "Create", items: [
      { label: "New invoice", icon: "invoice", run: newInvoice },
      { label: "New sales order", icon: "file", run: newSO },
      { label: "New credit note", icon: "file", run: newReturn },
    ] },
    { name: "Parties", whenEmpty: false, items: parties.map((p) => ({
      label: p.name, sub: p.gstin || "", icon: "users",
      run: () => { setEditing(null); setLedgerParty(p.id); setView("ledger"); buildLedger(p.id); },
    })) },
    { name: "Invoices", whenEmpty: false, items: invoices.slice().reverse().map((i) => ({
      label: `${i.no} · ${partyName(i.partyId)}`, sub: inr(docTotal(i)), icon: "invoice",
      run: () => openDoc("invoice", i),
    })) },
  ];

  const railItems = [
    { key: "ledger", icon: "box", label: "Stock ledger", onClick: onSwitchModule },
    { key: "inv", icon: "invoice", label: "Invoices", on: view === "invoices" || view === "so", onClick: () => { setEditing(null); setView("invoices"); } },
    { key: "pay", icon: "rupee", label: "Payments & credit notes", on: view === "payments" || view === "credit", onClick: () => { setEditing(null); setView("payments"); } },
    { key: "party", icon: "users", label: "Parties & ledger", on: view === "parties" || view === "ledger", onClick: () => { setEditing(null); setView("parties"); } },
    ...(isAdmin ? [{ key: "set", icon: "settings", label: "Firm / GST setup", on: view === "settings", onClick: () => { setEditing(null); setView("settings"); } }] : []),
  ];


  // ---- shared line-item editor (invoice / so / return) ----
  // showPricing=false for Sales Orders → hides Cost/Rate/Margin/Amount from sales reps.
  // Called as a plain function ({LineEditor(...)}) so it doesn't remount on each keystroke.
  const LineEditor = (showPricing) => (
    <>
      <div className="addpanel" style={{ margin: "0 18px 12px" }}>
        <div className="aprow">
          <label>No.<input value={editing.no} onChange={(e) => setEditing({ ...editing, no: e.target.value })} /></label>
          <label>Date<input type="date" value={editing.date} onChange={(e) => setEditing({ ...editing, date: e.target.value })} style={{ width: 140 }} /></label>
          <label>Warehouse
            <select value={editing.warehouse} onChange={(e) => setEditing({ ...editing, warehouse: e.target.value })} style={{ padding: "7px 9px", borderRadius: 6, border: "1px solid #d2c2a8", background: "#fffdf8" }}>
              {allowedWh.map((w) => <option key={w}>{w}</option>)}
            </select>
          </label>
          <label className="wide">Party
            <select value={editing.partyId} onChange={(e) => reSuggest(e.target.value)} style={{ padding: "7px 9px", borderRadius: 6, border: "1px solid #d2c2a8", background: "#fffdf8" }}>
              <option value="">— select party —</option>
              {parties.map((p) => <option key={p.id} value={p.id}>{p.name}</option>)}
            </select>
          </label>
          {editing.kind === "return" && (
            <label style={{ display: "flex", flexDirection: "row", alignItems: "center", gap: 6, textTransform: "none", fontSize: 13, fontWeight: 600, color: "#2a2018", paddingBottom: 8 }}>
              <input type="checkbox" checked={!!editing.restock} disabled={ro} onChange={(e) => setEditing({ ...editing, restock: e.target.checked })} />
              Add stock back to {editing.warehouse}
            </label>
          )}
          {!ro && editing.kind === "invoice" && editing.partyId && (
            <label className="wide">From Sales Order
              <select value="" onChange={(e) => { if (e.target.value) loadSOIntoInvoice(e.target.value); }} style={{ padding: "7px 9px", borderRadius: 6, border: "1px solid #d2c2a8", background: "#fffdf8" }}>
                {(() => { const open = sos.filter((s) => s.partyId === editing.partyId && s.status !== "invoiced"); return <>
                  <option value="">{open.length ? "— pull an open SO —" : "no open SOs for this party"}</option>
                  {open.map((s) => <option key={s.id} value={s.id}>{s.no} · {s.items.length} items</option>)}
                </>; })()}
              </select>
            </label>
          )}
        </div>
      </div>
      <div className="toolbar" style={{ paddingTop: 0 }}>
        <div style={{ position: "relative" }}>
          <input className="search" style={{ minWidth: 300 }} placeholder="Add item — search product or code…" value={pickQuery} onChange={(e) => setPickQuery(e.target.value)} />
          {psFiltered.length > 0 && (
            <div className="hfpop" style={{ left: 0, right: "auto", width: 340, top: "100%" }}>
              {psFiltered.map((p) => <div key={p.code} className="hfitem" onClick={() => addLine(p)}><span className="mono" style={{ fontSize: 11, color: "#6b5a45", minWidth: 60 }}>{p.code}</span> {p.desc}</div>)}
            </div>
          )}
        </div>
      </div>
      <div className="gridwrap" style={{ maxHeight: "none" }}>
        <table className="grid">
          <thead><tr>
            <th className="stick code">Code</th><th className="stick desc">Product</th>
            <th className="num">MRP</th><th>Case</th><th>Box</th><th>Pcs</th><th className="num">Tot Pcs</th>
            {showPricing && <><th className="num">Std %</th><th className="num">Actual %</th><th className="num">Excess</th><th className="num">Rate</th><th className="num">Our Cost</th><th className="num">Margin/Pc</th><th className="num">Amount</th></>}
            <th></th>
          </tr></thead>
          <tbody>
            {editing.items.map((it, idx) => {
              const short = editing.kind === "return" ? 0 : shortBy(it);
              const below = showPricing && marginPc(it) < 0;
              return (
              <tr key={idx} className={short > 0 ? "rneg" : below ? "rexc" : ""}>
                <td className="stick code mono">{it.code}</td>
                <td className="stick desc">
                  {it.desc}
                  {short > 0 && <div className="lineflag"><Ic n="warn" s={11} /> only {avail[it.code]} pcs in {editing.warehouse} — short {short}</div>}
                  {short <= 0 && below && <div className="lineflag warn">selling {Math.abs(marginPc(it)).toFixed(2)}/pc below cost</div>}
                </td>
                <td className="num dim">{it.mrp}</td>
                <td className="inp"><NumCell value={it.c} onChange={(v) => setLine(idx, "c", v)} onTriple={(t) => setLineTriple(idx, t)} /></td>
                <td className="inp"><NumCell value={it.b} onChange={(v) => setLine(idx, "b", v)} /></td>
                <td className="inp"><NumCell value={it.p} onChange={(v) => setLine(idx, "p", v)} /></td>
                <td className="num">{linePcs(it)}</td>
                {showPricing && <>
                  <td className="num dim">{(it.std ?? stdDisc(it.code)).toFixed(2)}%</td>
                  <td className="inp"><DecCell value={it.disc ?? (it.std ?? stdDisc(it.code))} suffix="%" onChange={(v) => setLine(idx, "disc", v)} /></td>
                  <td className={"num " + (excessPc(it) > 0.001 ? "negtxt" : "dim")}>{excessPc(it) ? (excessPc(it) > 0 ? "+" : "") + excessPc(it).toFixed(2) + "%" : "—"}</td>
                  <td className="num">{lineRate(it).toFixed(2)}</td>
                  <td className="num dim">{(it.cost || 0).toFixed(2)}</td>
                  <td className={"num " + (marginPc(it) < 0 ? "negtxt" : "oktxt")}>{marginPc(it).toFixed(2)}</td>
                  <td className="num">{inr(lineAmt(it))}</td>
                </>}
                <td className="inp"><button className="unct del" onClick={() => delLine(idx)}>✕</button></td>
              </tr>
            ); })}
            {editing.items.length === 0 && <tr><td colSpan={showPricing ? 15 : 8} className="dim" style={{ padding: 14 }}>Search above to add items.{showPricing ? " Rate auto-fills from each product's WS%." : " Enter quantity per line."}</td></tr>}
          </tbody>
          {editing.items.length > 0 && <tfoot><tr className="trow">
            <td className="stick code">TOTAL</td><td className="stick desc">{editing.items.length} items</td>
            <td></td><td></td><td></td><td></td><td className="num">{editing.items.reduce((a, it) => a + linePcs(it), 0)}</td>
            {showPricing && <><td></td><td></td><td></td><td></td><td></td>
              <td className={"num " + (editing.items.reduce((a, it) => a + linePcs(it) * marginPc(it), 0) < 0 ? "negtxt" : "oktxt")}>
                {inr(editing.items.reduce((a, it) => a + linePcs(it) * marginPc(it), 0))}</td>
              <td className="num">{inr(docTotal(editing))}</td></>}<td></td>
          </tr></tfoot>}
        </table>
      </div>
    </>
  );

  return (
    <div className="wrap">
      <style>{CSS}</style>
      <ToastHost /><ConfirmHost />
      <ToastHost /><ConfirmHost />
      <Palette open={palOpen} onClose={() => setPalOpen(false)} groups={paletteGroups} />
      <div className="shell">
      <Rail items={railItems} onSignOut={signOut} email={myEmail} role={isAdmin ? "admin" : "user"} />
      <div className="main">
      {dbErr && <div className="dberr"><Ic n="warn" s={14} /> {dbErr}</div>}
      <div className="brandband">
        <div className="bb-left">
          <div className="bb-name">Anchor</div>
          <div className="bb-rule" />
          <div className="bb-firm">
            <span className="bb-firm-n">Kwality Ventures</span>
            <span className="bb-firm-s">Wholesale invoicing</span>
          </div>
        </div>
        <div className="spacer" />
        <select className="whsel" value={wh} onChange={(e) => setWh(e.target.value)} title="Warehouse">{allowedWh.map((w) => <option key={w}>{w}</option>)}</select>
        <span className="bb-sep" />
        <button className="palhintbtn" onClick={() => setPalOpen(true)} title="Search anything">
          <Ic n="search" s={14} /><span className="palkbd">{isMac ? "⌘K" : "Ctrl K"}</span>
        </button>
        <SyncPill />
      </div>

      {!editing && (
        <div className="tabs">
          {TABS.map(([k, l]) => <button key={k} className={view === k ? "tab on" : "tab"} onClick={() => setView(k)}>{l}</button>)}
        </div>
      )}

      {editing && (
        <div className="report">
          <div className="toolbar">
            <button className="ghost2" onClick={() => setEditing(null)}><Ic n="back" s={14} /> Back</button>
            <div className="ptitle" style={{ margin: 0, fontSize: 14, color: "#2a2018", fontWeight: 600 }}>{editing.no} <span className="dim" style={{ fontWeight: 400 }}>· {editing.kind === "so" ? "Sales Order" : editing.kind === "return" ? "Return" : "Invoice"}</span></div>
            {editing.by && (
              <span className="byline" title={editing.by}>
                <Ic n="users" s={12} /> {editing.kind === "so" ? "taken by" : "raised by"} <b>{String(editing.by).split("@")[0]}</b>
              </span>
            )}
            {editing.kind === "return"
              ? (editing.approved
                  ? <span className="oktxt" style={{ fontSize: 12 }}>✓ approved by {String(editing.approved.by || "").split("@")[0]}</span>
                  : <span className="exctxt" style={{ fontSize: 12 }}><Ic n="clock" s={13} /> pending approval{editing.by ? ` · raised by ${String(editing.by).split("@")[0]}` : ""}</span>)
              : (editing.posted && <span className="oktxt" style={{ fontSize: 12 }}>✓ posted ({fmtDate(editing.date)})</span>)}
            {editing.kind === "invoice" && (() => { const paid = paidFor(editing.id); const bal = docTotal(editing) - paid; return <span style={{ fontSize: 12, color: "#5b4a3a" }}>Paid <b>{inr(paid)}</b> · Balance <b className={bal <= 0.01 ? "oktxt" : "exctxt"}>{inr(bal)}</b></span>; })()}
            <div className="spacer" />
            <button className="ghost2" onClick={() => openPreview(editing, editing.kind)}><Ic n="eye" s={14} /> View</button>
            <button className="ghost2" onClick={() => docPDF(editing, "", editing.kind === "so" ? "SO" : editing.kind === "return" ? "CreditNote" : "Invoice", editing.kind !== "so", editing.kind)}><Ic n="download" /> PDF</button>
            {isAdmin && <button className="unct del" onClick={() => editing.kind === "so" ? deleteSO(editing) : editing.kind === "return" ? deleteCnote(editing) : deleteInvoice(editing)}><Ic n="trash" s={14} /> Delete</button>}
          </div>
          {LineEditor(editing.kind !== "so")}
          <div className="footbar">
            <div className="dim">
              {editing.kind === "invoice" && (() => {
                const pf = editing.items.reduce((a, it) => a + linePcs(it) * marginPc(it), 0);
                const exs = editing.items.filter((it) => excessPc(it) > 0.001).length;
                const sh = editing.items.filter((it) => shortBy(it) > 0).length;
                return <>Posting records a Wholesale stock-out on {fmtDate(editing.date)} in {editing.warehouse}.{" "}
                  <b className={pf < 0 ? "negtxt" : "oktxt"}>Profit {inr(pf)}</b>
                  {exs > 0 && <span className="negtxt"> · {exs} line(s) above standard discount</span>}
                  {sh > 0 && <span className="guard bad" style={{ marginLeft: 8 }}><Ic n="warn" s={12} /> {sh} line(s) exceed stock on hand</span>}</>;
              })()}
              {editing.kind === "return" && (editing.restock
                ? `Approving credits the party ${inr(docTotal(editing))} and adds stock back via Edit/Cancel on ${fmtDate(editing.date)} in ${editing.warehouse}.`
                : `Approving credits the party ${inr(docTotal(editing))}. No stock change (tick "Add stock back" if goods were returned).`)}
              {editing.kind === "so" && (() => { const li = invOfSO(editing); return li
                ? <>Already invoiced as <b>{li.no}</b> dated {fmtDate(li.date)} — edit that invoice for any change.</>
                : "Sales order — no stock impact until converted to an invoice."; })()}
            </div>
            <div style={{ display: "flex", gap: 10 }}>
              {!ro && editing.kind === "invoice" && <>
                <button className="ghost2" onClick={() => saveDraftInvoice(editing).then(() => toastOk("Draft saved"))} disabled={busy}>Save draft</button>
                {editing.posted && <button className="ghost2" title="Removes this invoice's stock-out from the day — the invoice stays, stock goes back" onClick={() => unpostInvoice(editing)} disabled={busy}>Undo stock posting</button>}
                <button className="save" title={editing.posted ? "Replaces the earlier stock-out with the lines as they are now" : "Records these lines as a Wholesale stock-out on the invoice date"}
                  onClick={() => postInvoice(editing)} disabled={busy || !editing.partyId || editing.items.length === 0}>
                  {busy ? "…" : editing.posted ? "Update stock posting" : "Post to stock (WS out)"}</button>
              </>}
              {!ro && editing.kind === "so" && <>
                <button className="ghost2" disabled={busy} onClick={async () => {
                  if (!editing.partyId) { toastErr("Select a party first."); return; }
                  if (!editing.items.length) { toastErr("Add at least one item."); return; }
                  setBusy(true);
                  try { await saveSO(editing); setEditing(null); setView("so"); }
                  catch (e) { setDbErr("Save failed: " + (e.message || e)); }
                  setBusy(false);
                }}>{busy ? "Saving…" : "Save"}</button>
                {(() => { const li = invOfSO(editing); return li
                  ? <button className="save" onClick={() => { setView("invoices"); openDoc("invoice", li); }}>→ Open {li.no}</button>
                  : <button className="save" onClick={() => soToInvoice(editing)} disabled={busy || !editing.partyId || editing.items.length === 0}>→ Create Invoice</button>; })()}
              </>}
              {!ro && editing.kind === "return" && <>
                <button className="ghost2" onClick={() => { saveDraftReturn(editing); toastOk("Draft saved"); }} disabled={busy}>Save draft</button>
                {editing.approved && <button className="ghost2" onClick={() => unapproveCN(editing)} disabled={busy}>Un-approve</button>}
                <button className="save" onClick={() => postReturn(editing)} disabled={busy || !editing.partyId || editing.items.length === 0}>{busy ? "…" : editing.approved ? "Re-approve" : (editing.restock ? "Approve + add stock back" : "Approve credit note")}</button>
              </>}
            </div>
          </div>

          {editing.kind === "invoice" && editing.posted && (
            <div className="report" style={{ marginTop: 14 }}>
              <div className="toolbar">
                <div className="ptitle" style={{ margin: 0, fontSize: 13, fontWeight: 600, color: "#2a2018" }}>
                  Stock position after posting — {impact?.warehouse || editing.warehouse} · {fmtDate(editing.date)}
                </div>
                <div className="spacer" />
                <span className="dim" style={{ fontSize: 12, marginRight: 10 }}>
                  Posted {new Date(editing.posted.at).toLocaleString("en-IN")}{editing.posted.by ? ` by ${String(editing.posted.by).split("@")[0]}` : ""}
                </span>
                <button className="ghost2" onClick={() => loadImpact(editing)} disabled={impactBusy}>{impactBusy ? "…" : <><Ic n="refresh" s={14} /> Refresh</>}</button>
              </div>
              <div className="gridwrap" style={{ maxHeight: "none" }}>
                <table className="grid">
                  <thead><tr>
                    <th className="stick code">Code</th><th className="stick desc">Product</th>
                    <th>Opening</th><th>Pcs</th>
                    {MOVES.map((m) => <th key={m.key} style={{ color: m.color }}>{m.label}</th>)}
                    <th>Closing</th><th>Pcs</th>
                  </tr></thead>
                  <tbody>
                    {(impact?.rows || []).map((r) => {
                      const clPcs = cbpPcs(r.closing, r.pr);
                      return (
                        <tr key={r.code}>
                          <td className="stick code mono">{r.code}</td>
                          <td className="stick desc">{r.desc}</td>
                          <td className="num mono">{r.open.c}·{r.open.b}·{r.open.p}</td>
                          <td className="num">{cbpPcs(r.open, r.pr)}</td>
                          {MOVES.map((m) => { const cell = r.row[m.key]; const has = cell && (cell.c || cell.b || cell.p);
                            return <td key={m.key} className="num mono" style={has ? { color: m.color, fontWeight: 600 } : { opacity: 0.35 }}>
                              {has ? `${cell.c || 0}·${cell.b || 0}·${cell.p || 0}` : "—"}</td>; })}
                          <td className="num mono" style={{ fontWeight: 600 }}>{r.closing.c}·{r.closing.b}·{r.closing.p}</td>
                          <td className={"num " + (clPcs < 0 ? "negtxt" : "")} style={{ fontWeight: 600 }}>{clPcs}</td>
                        </tr>
                      );
                    })}
                    {impact && impact.rows.length === 0 && <tr><td colSpan={10} className="dim" style={{ padding: 14 }}>No items.</td></tr>}
                    {!impact && <tr><td colSpan={10} className="dim" style={{ padding: 14 }}>{impactBusy ? "Loading stock position…" : "—"}</td></tr>}
                  </tbody>
                </table>
              </div>
              {(impact?.rows || []).some((r) => cbpPcs(r.closing, r.pr) < 0) && (
                <div className="aperr" style={{ margin: "10px 18px" }}><Ic n="warn" s={14} /> One or more items close negative on this day — check the opening stock or the quantities billed.</div>
              )}
              <div className="hint">Same figures as the Stock Report for {fmtDate(editing.date)}. This invoice sits in the <b>Wholesale</b> column.</div>
            </div>
          )}
        </div>
      )}

      {!editing && view === "invoices" && (
        <div className="report">
          <div className="toolbar"><div className="ptitle" style={{ margin: 0, fontSize: 13, fontWeight: 600, color: "#2a2018" }}>Invoices — {wh}</div><div className="spacer" />{!ro && <button className="save" onClick={newInvoice}>+ New Invoice</button>}</div>
          <ListTable rows={invoices} cols={["No.", "Party", "Date", "Total", "Paid", "Balance", "Status"]}
            render={(inv) => { const paid = paidFor(inv.id); const bal = docTotal(inv) - paid; return [
              inv.no, partyName(inv.partyId), fmtDate(inv.date), inr(docTotal(inv)), inr(paid),
              <span className={bal <= 0.01 ? "oktxt" : (bal < docTotal(inv) ? "exctxt" : "")}>{inr(bal)}</span>,
              <span className={bal <= 0.01 ? "oktxt" : "dim"}>{bal <= 0.01 ? "✓ paid" : paid > 0 ? "partial" : "unpaid"}{!inv.posted ? " · draft" : ""}</span>]; }}
            onOpen={(inv) => openDoc("invoice", inv)} onView={(inv) => openPreview(inv, "invoice")} onPDF={(inv) => docPDF(inv, "", "Invoice", true, "invoice")} />
        </div>
      )}
      {!editing && view === "so" && (
        <div className="report">
          <div className="toolbar"><div className="ptitle" style={{ margin: 0, fontSize: 13, fontWeight: 600, color: "#2a2018" }}>Sales Orders — {wh}</div><div className="spacer" />{!ro && <button className="save" onClick={newSO}>+ New Sales Order</button>}</div>
          <ListTable rows={sos} cols={["No.", "Party", "Date", "Items", "Value", "Taken by", "Status"]}
            render={(so) => [so.no, partyName(so.partyId), fmtDate(so.date), so.items.length, inr(docTotal(so)),
              so.by ? String(so.by).split("@")[0] : <span className="dim">office</span>, (() => { const li = invOfSO(so); return li ? <span className="oktxt">invoiced · {li.no}</span> : <span className="dim">open</span>; })()]}
            onOpen={(so) => openDoc("so", so)} onView={(so) => openPreview(so, "so")} onPDF={(so) => docPDF(so, "", "SO", false, "so")} />
        </div>
      )}
      {!editing && view === "payments" && (
        <div className="report">
          <div className="toolbar"><div className="ptitle" style={{ margin: 0, fontSize: 13, fontWeight: 600, color: "#2a2018" }}>Payments Received</div><div className="spacer" />{!ro && <button className="save" onClick={() => { setPayForm({ id: "pay_" + Date.now(), date: todayStr(), partyId: "", invoiceId: "", amount: "", mode: "Cash", note: "" }); setPayPending([]); }}>+ Record Payment</button>}</div>
          {payForm && (
            <div className="addpanel"><div className="aprow">
              <label>Date<input type="date" value={payForm.date} onChange={(e) => setPayForm({ ...payForm, date: e.target.value })} style={{ width: 140 }} /></label>
              <label className="wide">Party<select value={payForm.partyId} onChange={(e) => { setPayForm({ ...payForm, partyId: e.target.value, invoiceId: "", amount: "" }); loadPending(e.target.value); }} style={{ padding: "7px 9px", borderRadius: 6, border: "1px solid #d2c2a8", background: "#fffdf8" }}><option value="">— select party —</option>{parties.map((p) => <option key={p.id} value={p.id}>{p.name}</option>)}</select></label>
              <label className="wide">Against Invoice (pending)
                <select value={payForm.invoiceId} onChange={(e) => { const inv = payPending.find((i) => i.id === e.target.value); setPayForm({ ...payForm, invoiceId: e.target.value, amount: inv ? Math.round(inv._bal) : "" }); }} style={{ padding: "7px 9px", borderRadius: 6, border: "1px solid #d2c2a8", background: "#fffdf8" }}>
                  <option value="">{payForm.partyId ? (payPending.length ? "— select invoice —" : "no pending invoices") : "select party first"}</option>
                  {payPending.map((i) => <option key={i.id} value={i.id}>{i.no} · {i._w} · bal {inr(i._bal)}</option>)}
                </select>
              </label>
              <label>Amount<input value={payForm.amount} inputMode="decimal" onChange={(e) => setPayForm({ ...payForm, amount: e.target.value })} /></label>
              <label>Mode<input value={payForm.mode} onChange={(e) => setPayForm({ ...payForm, mode: e.target.value })} /></label>
              <button className="save" onClick={() => {
                if (!payForm.invoiceId) { toastErr("Select a pending invoice."); return; }
                const inv = payPending.find((i) => i.id === payForm.invoiceId);
                const amt = Number(payForm.amount);
                if (!(amt > 0)) { toastErr("Enter an amount."); return; }
                if (inv && amt > inv._bal + 0.5) { toastErr(`That is more than the invoice balance of ${inr(inv._bal)}.`); return; }
                savePayments([...payments, { ...payForm, amount: amt, by: myEmail, approved: { by: myEmail, at: new Date().toISOString() } }]);
                setPayForm(null); setPayPending([]);
                toastOk(`Payment of ${inr(amt)} recorded`);
              }}>Save</button>
              <button className="ghost2" onClick={() => { setPayForm(null); setPayPending([]); }}>Cancel</button>
            </div></div>
          )}
          <div className="hint" style={{ paddingTop: 0 }}>
            Payments collected by sales reps arrive as <b>pending</b>. They only reduce the party's balance once accounts approve them.
          </div>
          <ListTable rows={payments} cols={["Date", "Party", "Invoice", "Amount", "Mode", "Collected by", "Status"]}
            render={(x) => [fmtDate(x.date), partyName(x.partyId), (invoices.find((i) => i.id === x.invoiceId)?.no) || x.invoiceId || "—", inr(x.amount), x.mode,
              (x.by || "office").split("@")[0],
              payApproved(x)
                ? <span className="oktxt">✓ approved</span>
                : <span className="exctxt"><Ic n="clock" s={12} /> pending</span>]}
            onOpen={!ro ? (x) => (payApproved(x) ? unapprovePayment(x) : approvePayment(x)) : null}
            openLabel={(x) => (payApproved(x) ? "Un-approve" : "Approve")}
            onView={(x) => openPreview(x, "payment")} onPDF={(x) => docPDF({ ...x, no: x.no || "RCPT-" + String(x.id || "").replace(/^pay_/, "") }, "", "Receipt", true, "payment")}
            onDelete={isAdmin ? (x) => { const prev = payments; savePayments(payments.filter((y) => y.id !== x.id)); toastUndo(`Payment of ${inr(x.amount)} deleted`, () => savePayments(prev)); } : null} />
        </div>
      )}
      {!editing && view === "credit" && (
        <div className="report">
          <div className="toolbar"><div className="ptitle" style={{ margin: 0, fontSize: 13, fontWeight: 600, color: "#2a2018" }}>Credit Notes & Returns</div><div className="spacer" />
            {!ro && <button className="save" onClick={newReturn}>+ New Credit Note</button>}
          </div>
          <div className="hint" style={{ paddingTop: 0 }}>
            Credit notes raised by sales reps arrive as <b>drafts</b>. Accounts can edit lines, add or delete items, choose whether stock goes back, then <b>Approve</b> — only approved notes appear in the party ledger.
          </div>
          <ListTable rows={cnotes} cols={["No.", "Party", "Date", "Raised by", "Items", "Amount", "Stock", "Status"]}
            render={(x) => [x.no, partyName(x.partyId), fmtDate(x.date), (x.by || "office").split("@")[0], (x.items || []).length,
              inr(x.items ? docTotal(x) : (x.amount || 0)),
              x.restock ? <span className="oktxt">added back</span> : <span className="dim">no change</span>,
              x.approved ? <span className="oktxt">✓ approved</span> : <span className="exctxt"><Ic n="clock" s={13} /> pending</span>]}
            onOpen={(x) => openDoc("return", { ...x, items: x.items || [] })} onView={(x) => openPreview(x, "return")}
            onPDF={(x) => docPDF(x, "", "CreditNote", true, "return")} onDelete={isAdmin ? deleteCnote : null} />
        </div>
      )}
      {!editing && view === "ledger" && (
        <div className="report">
          <div className="toolbar">
            <div className="ptitle" style={{ margin: 0, fontSize: 13, fontWeight: 600, color: "#2a2018" }}>Party Ledger</div>
            <select value={ledgerParty} onChange={(e) => { setLedgerParty(e.target.value); setLedgerRows(null); if (e.target.value) buildLedger(e.target.value); }} style={{ padding: "7px 10px", borderRadius: 7, border: "1px solid #d2c2a8", background: "#fff", fontSize: 13, minWidth: 220 }}>
              <option value="">— select party —</option>{parties.map((p) => <option key={p.id} value={p.id}>{p.name}</option>)}
            </select>
            <div className="spacer" />
            {ledgerRows && <button className="ghost2" onClick={ledgerPDF}>📄 PDF</button>}
          </div>
          {busy && <div className="hint">Loading…</div>}
          {ledgerRows && (
            <div className="gridwrap" style={{ maxHeight: "none" }}>
              <table className="grid">
                <thead><tr><th>Date</th><th>Type</th><th className="stick desc" style={{ left: 0 }}>Reference</th><th className="num">Debit</th><th className="num">Credit</th><th className="num">Balance</th></tr></thead>
                <tbody>
                  {ledgerRows.map((t, i) => (
                    <tr key={i}>
                      <td>{t.date === "0000-00-00" ? "Opening" : fmtDate(t.date)}</td><td>{t.type}</td>
                      <td className="stick desc" style={{ left: 0 }}>
                        {t.doc ? <button className="reflink" onClick={() => openPreview(t.doc, t.kind)} title="Open">{t.ref}</button> : t.ref}
                      </td>
                      <td className="num">{t.debit ? inr(t.debit) : ""}</td><td className="num">{t.credit ? inr(t.credit) : ""}</td>
                      <td className="num"><b>{inr(Math.abs(t.balance))} {t.balance >= 0 ? "Dr" : "Cr"}</b></td>
                    </tr>
                  ))}
                  {ledgerRows.length === 0 && <tr><td colSpan={6} className="dim" style={{ padding: 14 }}>No transactions for this party.</td></tr>}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}
      {!editing && view === "parties" && (
        <div className="report">
          <div className="toolbar"><div className="ptitle" style={{ margin: 0, fontSize: 13, fontWeight: 600, color: "#2a2018" }}>Wholesalers / Parties</div><div className="spacer" />{!ro && <button className="save" onClick={() => setPartyForm({ id: "pty_" + Date.now(), name: "", gstin: "", addr: "", city: "", state: "", stateCode: "", pin: "", phone: "", email: "", opening: "" })}>+ Add Party</button>}</div>
          {partyForm && (
            <div className="addpanel">
              <div className="aprow">
                <label className="wide">Party Name<input value={partyForm.name} onChange={(e) => setPartyForm({ ...partyForm, name: e.target.value })} /></label>
                <label>GSTIN<input value={partyForm.gstin || ""} maxLength={15} onChange={(e) => setPartyForm({ ...partyForm, gstin: e.target.value.toUpperCase().trim(), ...(/^\d{2}/.test(e.target.value) ? { stateCode: e.target.value.slice(0, 2), state: stateName(e.target.value.slice(0, 2)) || partyForm.state } : {}) })} style={{ textTransform: "uppercase" }} /></label>
                <label>Phone<input value={partyForm.phone || ""} onChange={(e) => setPartyForm({ ...partyForm, phone: e.target.value })} /></label>
                <label>Email<input value={partyForm.email || ""} onChange={(e) => setPartyForm({ ...partyForm, email: e.target.value })} /></label>
              </div>
              <div className="aprow">
                <label className="wide">Address<input value={partyForm.addr || ""} placeholder="Shop / building, street, area" onChange={(e) => setPartyForm({ ...partyForm, addr: e.target.value })} /></label>
                <label>City<input value={partyForm.city || ""} onChange={(e) => setPartyForm({ ...partyForm, city: e.target.value })} /></label>
                <label>PIN<input value={partyForm.pin || ""} onChange={(e) => setPartyForm({ ...partyForm, pin: e.target.value })} /></label>
              </div>
              <div className="aprow">
                <label className="wide">State (place of supply)
                  <select value={partyForm.stateCode || ""} onChange={(e) => setPartyForm({ ...partyForm, stateCode: e.target.value, state: stateName(e.target.value) })} style={{ padding: "7px 9px", borderRadius: 6, border: "1px solid #d2c2a8", background: "#fffdf8" }}>
                    <option value="">— select state —</option>
                    {GST_STATES.map(([c, n]) => <option key={c} value={c}>{c} · {n}</option>)}
                  </select>
                </label>
                <label>Opening Bal (Dr+)<input value={partyForm.opening} inputMode="decimal" onChange={(e) => setPartyForm({ ...partyForm, opening: e.target.value })} /></label>
                <button className="save" onClick={() => {
                  if (!partyForm.name.trim()) { toastErr("Give the party a name."); return; }
                  const g = (partyForm.gstin || "").trim();
                  if (g && g.length !== 15) { toastErr("A GSTIN is 15 characters — leave it blank for an unregistered party."); return; }
                  const rec = { ...partyForm, name: partyForm.name.trim(), gstin: g, opening: Number(partyForm.opening) || 0 };
                  const list = parties.slice(); const i = list.findIndex((x) => x.id === rec.id);
                  if (i >= 0) list[i] = rec; else list.push(rec); saveParties(list); setPartyForm(null);
                }}>Save</button>
                <button className="ghost2" onClick={() => setPartyForm(null)}>Cancel</button>
              </div>
            </div>
          )}
          <ListTable rows={parties} cols={["Name", "GSTIN", "City / State", "Phone", "Opening Bal"]}
            render={(p) => [p.name, p.gstin || "—", [p.city, p.state].filter(Boolean).join(", ") || "—", p.phone || "—", p.opening ? inr(p.opening) : "0"]}
            onOpen={(p) => setPartyForm({ ...p, opening: p.opening || "" })} onDelete={isAdmin ? (p) => { const prev = parties; saveParties(parties.filter((x) => x.id !== p.id)); toastUndo(`${p.name} deleted`, () => saveParties(prev)); } : null} />
        </div>
      )}

      {!editing && view === "settings" && isAdmin && (
        <div className="report">
          <div className="toolbar"><div className="ptitle" style={{ margin: 0, fontSize: 13, fontWeight: 600, color: "#2a2018" }}>Firm details on the tax invoice</div><div className="spacer" />
            {!coForm ? <button className="save" onClick={() => setCoForm({ ...company })}><Ic n="pencil" s={14} /> Edit</button>
              : <><button className="save" onClick={() => { saveCompany({ ...coForm, gstin: (coForm.gstin || "").toUpperCase().trim(), stateCode: coForm.stateCode || "" }); setCoForm(null); }}>Save</button>
                  <button className="ghost2" style={{ marginLeft: 8 }} onClick={() => setCoForm(null)}>Cancel</button></>}
          </div>
          {(() => { const c = coForm || company; const set = (k) => (e) => setCoForm({ ...c, [k]: e.target.value }); const dis = !coForm; return (
            <div className="addpanel">
              <div className="aprow">
                <label className="wide">Firm name<input value={c.name || ""} disabled={dis} onChange={set("name")} /></label>
                <label className="wide">Sub-title<input value={c.sub || ""} disabled={dis} onChange={set("sub")} /></label>
                <label>GSTIN<input value={c.gstin || ""} maxLength={15} disabled={dis} style={{ textTransform: "uppercase" }}
                  onChange={(e) => setCoForm({ ...c, gstin: e.target.value.toUpperCase(), ...(/^\d{2}/.test(e.target.value) ? { stateCode: e.target.value.slice(0, 2), state: stateName(e.target.value.slice(0, 2)) } : {}) })} /></label>
                <label>PAN<input value={c.pan || ""} disabled={dis} onChange={set("pan")} /></label>
              </div>
              <div className="aprow">
                <label className="wide">Address<input value={c.addr || ""} disabled={dis} onChange={set("addr")} /></label>
                <label>City<input value={c.city || ""} disabled={dis} onChange={set("city")} /></label>
                <label>PIN<input value={c.pin || ""} disabled={dis} onChange={set("pin")} /></label>
              </div>
              <div className="aprow">
                <label className="wide">State
                  <select value={c.stateCode || ""} disabled={dis} onChange={(e) => setCoForm({ ...c, stateCode: e.target.value, state: stateName(e.target.value) })} style={{ padding: "7px 9px", borderRadius: 6, border: "1px solid #d2c2a8", background: "#fffdf8" }}>
                    <option value="">— select state —</option>{GST_STATES.map(([k, n]) => <option key={k} value={k}>{k} · {n}</option>)}
                  </select>
                </label>
                <label>Phone<input value={c.phone || ""} disabled={dis} onChange={set("phone")} /></label>
                <label>Email<input value={c.email || ""} disabled={dis} onChange={set("email")} /></label>
                <label>FSSAI<input value={c.fssai || ""} disabled={dis} onChange={set("fssai")} /></label>
                <label>Default HSN<input value={c.hsn || ""} disabled={dis} onChange={set("hsn")} /></label>
              </div>
              <div className="aprow">
                <label className="wide">Bank<input value={c.bankName || ""} disabled={dis} onChange={set("bankName")} /></label>
                <label>A/c No.<input value={c.bankAc || ""} disabled={dis} onChange={set("bankAc")} /></label>
                <label>IFSC<input value={c.bankIfsc || ""} disabled={dis} onChange={set("bankIfsc")} /></label>
                <label>Branch<input value={c.bankBranch || ""} disabled={dis} onChange={set("bankBranch")} /></label>
              </div>
              <div className="aprow">
                <label className="wide" style={{ flex: 1 }}>Terms printed on the invoice<input value={c.terms || ""} disabled={dis} onChange={set("terms")} /></label>
              </div>
              <div className="dim" style={{ fontSize: 12, padding: "4px 2px" }}>
                CGST + SGST is charged when the party's state matches the firm's state; otherwise IGST. Wholesale rates are GST-inclusive, so tax is extracted out of the rate.
              </div>
            </div>
          ); })()}
        </div>
      )}

      {preview && (() => { const d = preview.doc, sp = preview.showPricing; return (
        <div className="ovl" onClick={() => setPreview(null)}>
          <div className="ovlcard" onClick={(e) => e.stopPropagation()}>
            <div className="ovlbar">
              <b>{preview.heading} · {d.no}</b>
              <div style={{ display: "flex", gap: 8 }}>
                <button className="save" onClick={() => docPDF(d, preview.heading, preview.prefix, sp, preview.kind)}><Ic n="download" /> Download PDF</button>
                <button className="ghost2" onClick={() => setPreview(null)}>✕ Close</button>
              </div>
            </div>
            <div className="invsheet">
              {(() => {
                const kind = preview.kind, tb = taxBreak(d), pr = tb.party;
                const title = kind === "so" ? "SALES ORDER" : kind === "return" ? "CREDIT NOTE" : kind === "payment" ? "PAYMENT RECEIPT" : "TAX INVOICE";
                return (<>
                  <div style={{ textAlign: "center", fontSize: 13, fontWeight: 600, letterSpacing: 1.5, color: "#6b1f24", borderBottom: "1px solid #d2c2a8", paddingBottom: 6, marginBottom: 10 }}>{title}</div>
                  {kind !== "so" && !company.gstin && (
                    <div className="aperr" style={{ marginBottom: 8 }}><Ic n="warn" s={14} /> Firm GSTIN and address are not set yet — fill them in the <b>Firm / GST Setup</b> tab so invoices print correctly.</div>
                  )}
                  <div className="invhead">
                    <div>
                      <div style={{ fontSize: 19, fontWeight: 600, color: "#6b1f24" }}>{company.name}</div>
                      {company.sub && <div style={{ fontSize: 12, color: "#6b5a45" }}>{company.sub}</div>}
                      {company.addr && <div style={{ fontSize: 12, color: "#6b5a45" }}>{company.addr}</div>}
                      {(company.city || company.pin) && <div style={{ fontSize: 12, color: "#6b5a45" }}>{[company.city, company.pin].filter(Boolean).join(" - ")}</div>}
                      {company.state && <div style={{ fontSize: 12, color: "#6b5a45" }}>{company.state} ({company.stateCode})</div>}
                      {company.gstin && <div style={{ fontSize: 12 }}><b>GSTIN:</b> {company.gstin}</div>}
                      {company.fssai && <div style={{ fontSize: 12 }}><b>FSSAI:</b> {company.fssai}</div>}
                      {(company.phone || company.email) && <div style={{ fontSize: 12, color: "#6b5a45" }}>{[company.phone, company.email].filter(Boolean).join(" · ")}</div>}
                    </div>
                    <div style={{ textAlign: "right", fontSize: 12, color: "#6b5a45" }}>
                      <div style={{ fontSize: 13, fontWeight: 600, color: "#2a2018" }}>No: {d.no}</div>
                      <div>Date: {fmtDate(d.date)}</div>
                      <div>Warehouse: {d.warehouse || wh}</div>
                      {kind !== "payment" && pr.stateCode && <div>Place of supply: {pr.state} ({pr.stateCode})</div>}
                    </div>
                  </div>

                  <div style={{ margin: "10px 0", padding: "8px 10px", border: "1px solid #e2d6c0", borderRadius: 6, background: "#fcf9f3", fontSize: 12.5 }}>
                    <div style={{ fontWeight: 600, color: "#6b1f24", marginBottom: 2 }}>{kind === "payment" ? "Received from" : kind === "return" ? "Credit to" : "Billed to"}</div>
                    <div style={{ fontWeight: 600 }}>{partyName(d.partyId)}</div>
                    {pr.addr && <div>{pr.addr}</div>}
                    {(pr.city || pr.pin) && <div>{[pr.city, pr.pin].filter(Boolean).join(" - ")}</div>}
                    {pr.state && <div>{pr.state} ({pr.stateCode})</div>}
                    <div><b>GSTIN:</b> {pr.gstin || "Unregistered"}{pr.phone ? ` · ${pr.phone}` : ""}</div>
                  </div>

                  {kind === "payment" ? (
                    <table className="invtable"><tbody>
                      <tr><th style={{ textAlign: "left", width: 170 }}>Amount</th><td style={{ textAlign: "left", fontWeight: 600 }}>{inr(d.amount)}</td></tr>
                      <tr><th style={{ textAlign: "left" }}>Mode</th><td style={{ textAlign: "left" }}>{d.mode || "—"}</td></tr>
                      <tr><th style={{ textAlign: "left" }}>Against invoice</th><td style={{ textAlign: "left" }}>{(invoices.find((i) => i.id === d.invoiceId)?.no) || d.invoiceId || "—"}</td></tr>
                      <tr><th style={{ textAlign: "left" }}>Remarks</th><td style={{ textAlign: "left" }}>{d.note || "—"}</td></tr>
                      <tr><th style={{ textAlign: "left" }}>Recorded by</th><td style={{ textAlign: "left" }}>{d.by || "—"}</td></tr>
                    </tbody></table>
                  ) : (d.items || []).length === 0 ? (
                    <div className="dim" style={{ padding: "14px 0", fontSize: 13 }}>
                      No line items on this document.{kind === "return" && <> Amount credited: <b>{inr(d.amount || 0)}</b></>}
                    </div>
                  ) : !sp ? (
                    <table className="invtable">
                      <thead><tr><th>#</th><th style={{ textAlign: "left" }}>Product</th><th>MRP</th><th>C·B·P</th><th>Pcs</th></tr></thead>
                      <tbody>{(d.items || []).map((it, i) => (
                        <tr key={i}><td>{i + 1}</td><td style={{ textAlign: "left" }}>{it.desc}</td><td>{it.mrp}</td><td>{it.c}·{it.b}·{it.p}</td><td>{linePcs(it)}</td></tr>
                      ))}</tbody>
                    </table>
                  ) : (<>
                    <table className="invtable">
                      <thead><tr>
                        <th>#</th><th style={{ textAlign: "left" }}>Product</th><th>HSN</th><th>MRP</th><th>C·B·P</th><th>Pcs</th>
                        <th>Rate<div style={{ fontWeight: 400, fontSize: 10 }}>excl. GST</div></th><th>Taxable</th><th>GST%</th><th>Tax</th><th>Amount</th>
                      </tr></thead>
                      <tbody>
                        {(d.items || []).map((it, i) => { const g = gstPct(it), amt = lineAmt(it), tv = amt / (1 + g / 100); return (
                          <tr key={i}>
                            <td>{i + 1}</td><td style={{ textAlign: "left" }}>{it.desc}</td><td>{hsnOf(it)}</td><td>{it.mrp}</td>
                            <td>{it.c}·{it.b}·{it.p}</td><td>{linePcs(it)}</td>
                            <td>{rateEx(it).toFixed(2)}</td><td>{tv.toFixed(2)}</td><td>{g}%</td><td>{(amt - tv).toFixed(2)}</td><td>{amt.toFixed(2)}</td>
                          </tr> ); })}
                      </tbody>
                      <tfoot><tr>
                        <td colSpan={7} style={{ textAlign: "right", fontWeight: 600 }}>Total</td>
                        <td style={{ fontWeight: 600 }}>{tb.taxable.toFixed(2)}</td><td></td>
                        <td style={{ fontWeight: 600 }}>{tb.tax.toFixed(2)}</td><td style={{ fontWeight: 600 }}>{tb.gross.toFixed(2)}</td>
                      </tr></tfoot>
                    </table>

                    <div style={{ display: "flex", gap: 14, marginTop: 12, flexWrap: "wrap" }}>
                      <div style={{ flex: "1 1 320px", minWidth: 280 }}>
                        <table className="invtable">
                          <thead><tr><th>HSN</th><th>Taxable</th>{tb.inter ? <th>IGST</th> : <><th>CGST</th><th>SGST</th></>}<th>Total Tax</th></tr></thead>
                          <tbody>{tb.rows.map((r, i) => (
                            <tr key={i}><td>{r.hsn}</td><td>{r.taxable.toFixed(2)}</td>
                              {tb.inter ? <td>{r.gst}% · {r.tax.toFixed(2)}</td>
                                : <><td>{(r.gst / 2)}% · {(r.tax / 2).toFixed(2)}</td><td>{(r.gst / 2)}% · {(r.tax / 2).toFixed(2)}</td></>}
                              <td>{r.tax.toFixed(2)}</td></tr>
                          ))}</tbody>
                        </table>
                        <div style={{ fontSize: 12, marginTop: 8 }}><b>Amount in words:</b> {inWords(tb.total)}</div>
                      </div>
                      <div style={{ flex: "0 1 300px", minWidth: 260 }}>
                        <table className="invtable"><tbody>
                          <tr><th style={{ textAlign: "left" }}>Taxable value</th><td>{tb.taxable.toFixed(2)}</td></tr>
                          {tb.inter
                            ? <tr><th style={{ textAlign: "left" }}>IGST</th><td>{tb.tax.toFixed(2)}</td></tr>
                            : <><tr><th style={{ textAlign: "left" }}>CGST</th><td>{(tb.tax / 2).toFixed(2)}</td></tr>
                                <tr><th style={{ textAlign: "left" }}>SGST</th><td>{(tb.tax / 2).toFixed(2)}</td></tr></>}
                          <tr><th style={{ textAlign: "left" }}>Round off</th><td>{tb.roundOff.toFixed(2)}</td></tr>
                          <tr><th style={{ textAlign: "left", fontSize: 13 }}>{kind === "return" ? "Credit total" : "Invoice total"}</th><td style={{ fontWeight: 600, fontSize: 13 }}>{inr(tb.total)}</td></tr>
                        </tbody></table>
                      </div>
                    </div>

                    <div style={{ display: "flex", justifyContent: "space-between", gap: 20, marginTop: 16, fontSize: 11.5, color: "#6b5a45" }}>
                      <div>
                        {(company.bankName || company.bankAc) && (<>
                          <div style={{ fontWeight: 600, color: "#2a2018" }}>Bank details</div>
                          {company.bankName && <div>{company.bankName}{company.bankBranch ? ` · ${company.bankBranch}` : ""}</div>}
                          {company.bankAc && <div>A/c: {company.bankAc}{company.bankIfsc ? ` · IFSC: ${company.bankIfsc}` : ""}</div>}
                        </>)}
                        {company.terms && <div style={{ marginTop: 8, maxWidth: 420 }}><b>Terms:</b> {company.terms}</div>}
                      </div>
                      <div style={{ textAlign: "right", minWidth: 180 }}>
                        <div>For <b>{company.name}</b></div>
                        <div style={{ height: 46 }} />
                        <div style={{ borderTop: "1px solid #c9b79a", paddingTop: 4 }}>Authorised Signatory</div>
                      </div>
                    </div>
                  </>)}
                </>);
              })()}
            </div>
          </div>
        </div>
      ); })()}

      <div className="credit">An app by Jain Ankit and Co, Chartered Accountants</div>
      </div>
      </div>
    </div>
  );
}

// generic list table for the invoicing module
function ListTable({ rows, cols, render, onOpen, onView, onPDF, onDelete, openLabel }) {
  return (
    <div className="gridwrap" style={{ maxHeight: "none" }}>
      <table className="grid">
        <thead><tr>{cols.map((c, i) => <th key={i} className={i === 0 ? "stick code" : (i === 1 ? "stick desc" : "")}>{c}</th>)}<th></th></tr></thead>
        <tbody>
          {(rows || []).slice().reverse().map((r, ri) => (
            <tr key={r.id || ri}>
              {render(r).map((cell, i) => <td key={i} className={i === 0 ? "stick code mono" : (i === 1 ? "stick desc" : "num")}>{cell}</td>)}
              <td className="inp" style={{ whiteSpace: "nowrap" }}>
                {onOpen && <button className="unct" onClick={() => onOpen(r)}>{openLabel ? openLabel(r) : "Open"}</button>}
                {onView && <button className="unct" style={{ marginLeft: 6 }} onClick={() => onView(r)}><Ic n="eye" s={14} /> View</button>}
                {onPDF && <button className="unct" style={{ marginLeft: 6 }} onClick={() => onPDF(r)} title="Download PDF"><Ic n="download" s={14} /></button>}
                {onDelete && <button className="unct del" style={{ marginLeft: 6 }} onClick={() => onDelete(r)}>✕</button>}
              </td>
            </tr>
          ))}
          {rows && rows.length === 0 && <tr><td colSpan={cols.length + 1} className="dim" style={{ padding: 16 }}>Nothing here yet.</td></tr>}
        </tbody>
      </table>
    </div>
  );
}

// ---------- sales-rep mobile app (orders, payments, credit notes, ledger) ----------
function SalesRepMobile({ allowedWh, wh, setWh, products, config, myEmail, signOut }) {
  const [view, setView] = useState("home");
  const [parties, setParties] = useState([]);
  const [payments, setPayments] = useState([]);
  const [cnotes, setCnotes] = useState([]);
  const [sos, setSos] = useState([]);
  const [msg, setMsg] = useState(null);
  const [busy, setBusy] = useState(false);
  const [order, setOrder] = useState(null);
  const [q, setQ] = useState("");
  const [payParty, setPayParty] = useState(""); const [payPending, setPayPending] = useState([]); const [payInv, setPayInv] = useState(""); const [payAmt, setPayAmt] = useState(""); const [payMode, setPayMode] = useState("Cash");
  const [cParty, setCParty] = useState(""); const [cItems, setCItems] = useState([]); const [cNote, setCNote] = useState(""); const [cRestock, setCRestock] = useState(true); const [cq, setCq] = useState("");
  const [lParty, setLParty] = useState(""); const [lRows, setLRows] = useState(null);

  const partyName = (id) => parties.find((p) => p.id === id)?.name || "—";
  const linePcs = (it) => toPcs(it.c, it.b, it.p, it.pcsCase, it.pcsOuter);
  const flash = (m) => { setMsg(m); setTimeout(() => setMsg(null), 2500); };

  useEffect(() => { (async () => {
    try { const [pa, pay, cn] = await Promise.all([kvGet(K_PARTIES), kvGet(K_PAYMENTS), kvGet(K_CNOTES)]); setParties(pa || []); setPayments(pay || []); setCnotes(cn || []); } catch (e) { flash("Load error"); }
  })(); }, []);
  useEffect(() => { if (!wh) return; (async () => { setSos((await kvGet(soKey(wh))) || []); })(); }, [wh]);

  const dq = useDeferredValue(q);
  const found = useMemo(() => { const s = dq.trim().toLowerCase(); if (!s) return []; return (products || []).filter((p) => p.desc.toLowerCase().includes(s) || p.code.toLowerCase().includes(s)).slice(0, 10); }, [dq, products]);

  // ---- new sales order ----
  const startOrder = () => { setOrder({ partyId: "", items: [] }); setQ(""); setView("order"); };
  const addItem = (p) => { setOrder((o) => ({ ...o, items: [...o.items, { code: p.code, desc: p.desc, c: 0, b: 0, p: 0, pcsCase: p.pcsCase, pcsOuter: p.pcsOuter, mrp: p.mrp }] })); setQ(""); };
  const setQty = (i, f, v) => setOrder((o) => { const items = o.items.slice(); items[i] = { ...items[i], [f]: Math.max(0, v) }; return { ...o, items }; });
  const delItem = (i) => setOrder((o) => ({ ...o, items: o.items.filter((_, x) => x !== i) }));
  const saveOrder = async () => {
    if (!order.partyId) return flash("Select a party");
    if (!order.items.length || !order.items.some((it) => linePcs(it) > 0)) return flash("Add item quantities");
    setBusy(true);
    try {
      const list = (await kvGet(soKey(wh))) || [];
      const nums = list.map((i) => parseInt(String(i.no).replace(/\D/g, ""), 10) || 0);
      const no = "SO-" + String((nums.length ? Math.max(...nums) : 0) + 1).padStart(4, "0");
      const so = { id: "so_" + Date.now(), no, date: todayStr(), partyId: order.partyId, warehouse: wh, items: order.items.filter((it) => linePcs(it) > 0), status: "open", by: myEmail };
      const next = [...list, so]; await kvSet(soKey(wh), next); setSos(next);
      flash(`Order ${no} saved ✓`); setView("home");
    } catch (e) { flash("Save failed"); }
    setBusy(false);
  };

  // ---- payment (against pending invoice) ----
  const loadPending = async (pid) => {
    if (!pid) { setPayPending([]); return; }
    let list = [];
    for (const w of allowedWh) { const inv = (await kvGet(invoicesKey(w))) || []; list = list.concat(inv.filter((i) => i.partyId === pid).map((i) => ({ ...i, _w: w }))); }
    const paid = (id) => payments.filter((p) => p.invoiceId === id && (!("approved" in p) || p.approved)).reduce((a, p) => a + (Number(p.amount) || 0), 0);
    const total = (i) => (i.items || []).reduce((a, it) => a + toPcs(it.c, it.b, it.p, it.pcsCase, it.pcsOuter) * (Number(it.rate) || 0), 0);
    setPayPending(list.map((i) => ({ ...i, _bal: total(i) - paid(i.id) })).filter((i) => i._bal > 0.01));
  };
  const savePayment = async () => {
    if (!payInv) return flash("Select an invoice");
    const amt = Number(payAmt); if (!(amt > 0)) return flash("Enter amount");
    const inv = payPending.find((i) => i.id === payInv);
    if (inv && amt > inv._bal + 0.5) return flash("Amount exceeds balance");
    setBusy(true);
    try { const next = [...payments, { id: "pay_" + Date.now(), date: todayStr(), partyId: payParty, invoiceId: payInv, amount: amt, mode: payMode, by: myEmail, approved: null }]; await kvSet(K_PAYMENTS, next); setPayments(next); flash("Sent to accounts for approval ✓"); setPayParty(""); setPayInv(""); setPayAmt(""); setPayPending([]); setView("home"); } catch (e) { flash("Save failed"); }
    setBusy(false);
  };

  // ---- credit note ----
  // item-wise credit note; rep raises it as a draft for the office to issue
  const saveCredit = async () => {
    if (!cParty) return flash("Select a party");
    if (!cItems.length || !cItems.some((it) => linePcs(it) > 0)) return flash("Add item quantities");
    setBusy(true);
    try {
      const list = (await kvGet(K_CNOTES)) || [];
      const nums = list.map((i) => parseInt(String(i.no).replace(/\D/g, ""), 10) || 0);
      const no = "CN-" + String((nums.length ? Math.max(...nums) : 0) + 1).padStart(4, "0");
      const items = cItems.filter((it) => linePcs(it) > 0).map((it) => ({ ...it, rate: 0 }));
      const next = [...list, { id: "cn_" + Date.now(), no, date: todayStr(), partyId: cParty, warehouse: wh, type: "return", restock: cRestock, items, note: cNote, posted: null, by: myEmail }];
      await kvSet(K_CNOTES, next); setCnotes(next); flash(`${no} sent for approval ✓`); setCParty(""); setCItems([]); setCNote(""); setView("home");
    } catch (e) { flash("Save failed"); }
    setBusy(false);
  };

  // ---- party ledger ----
  const buildLedger = async (pid) => {
    setBusy(true); setLRows(null);
    try {
      let invAll = [];
      for (const w of allowedWh) { const list = (await kvGet(invoicesKey(w))) || []; invAll = invAll.concat(list.filter((i) => i.partyId === pid)); }
      const total = (i) => (i.items || []).reduce((a, it) => a + toPcs(it.c, it.b, it.p, it.pcsCase, it.pcsOuter) * (Number(it.rate) || 0), 0);
      const tx = [];
      const p = parties.find((x) => x.id === pid);
      if (p && Number(p.opening)) tx.push({ date: "0000-00-00", type: "Opening", debit: p.opening > 0 ? p.opening : 0, credit: p.opening < 0 ? -p.opening : 0 });
      invAll.forEach((i) => tx.push({ date: i.date, type: `Invoice ${i.no}`, debit: total(i), credit: 0 }));
      payments.filter((x) => x.partyId === pid && (!("approved" in x) || x.approved)).forEach((x) => tx.push({ date: x.date, type: "Payment", debit: 0, credit: Number(x.amount) || 0 }));
      cnotes.filter((x) => x.partyId === pid && (x.posted || x.approved)).forEach((x) => tx.push({ date: x.date, type: x.type === "return" ? "Return" : "Credit Note", debit: 0, credit: (x.items && x.items.length) ? total(x) : (Number(x.amount) || 0) }));
      // what the rep has sent in but accounts hasn't cleared yet, shown separately
      const waiting = payments.filter((x) => x.partyId === pid && "approved" in x && !x.approved).reduce((a, x) => a + (Number(x.amount) || 0), 0);
      if (waiting) tx.push({ date: "9999-99-99", type: "Awaiting approval", debit: 0, credit: 0, pending: waiting });
      tx.sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0));
      let bal = 0; tx.forEach((t) => { bal += t.debit - t.credit; t.balance = bal; });
      setLRows(tx);
    } catch (e) { flash("Load error"); }
    setBusy(false);
  };

  const PartySelect = ({ value, onChange }) => (
    <select className="mfield" value={value} onChange={onChange}>
      <option value="">— select party —</option>
      {parties.map((p) => <option key={p.id} value={p.id}>{p.name}</option>)}
    </select>
  );

  return (
    <div className="mwrap">
      <style>{CSS}</style>
      <div className="mtop">
        <div className="mbrand"><span className="mlogo"><Ic n="anchor" s={17} /></span> Anchor <span className="mrep">Sales</span></div>
        <select className="mwh" value={wh} onChange={(e) => setWh(e.target.value)}>{allowedWh.map((w) => <option key={w}>{w}</option>)}</select>
      </div>
      {msg && <div className="mmsg">{msg}</div>}

      {view === "home" && (
        <div className="mhome">
          <div className="mhi">Hi {myEmail.split("@")[0]} 👋</div>
          <button className="mcard" onClick={startOrder}><span><Ic n="invoice" s={26} /></span><b>New sales order</b><small>Take an order from a party</small></button>
          <button className="mcard" onClick={() => setView("payment")}><span>💰</span><b>Collect Payment</b><small>Against a pending invoice</small></button>
          <button className="mcard" onClick={() => setView("credit")}><span>📝</span><b>Credit Note</b><small>Record a credit to a party</small></button>
          <button className="mcard" onClick={() => { setLParty(""); setLRows(null); setView("ledger"); }}><span>📊</span><b>Party Ledger</b><small>See outstanding & history</small></button>
          <PasswordButton email={myEmail} className="mlink" label="Change password" />
          <button className="mlink" onClick={signOut}>Sign out</button>
        </div>
      )}

      {view === "order" && order && (
        <div className="mview">
          <div className="mvhead"><button className="mback" onClick={() => setView("home")}>←</button> New Sales Order</div>
          <label className="mlab">Party</label>
          <PartySelect value={order.partyId} onChange={(e) => setOrder({ ...order, partyId: e.target.value })} />
          <label className="mlab">Add items</label>
          <input className="mfield" placeholder="Search product…" value={q} onChange={(e) => setQ(e.target.value)} />
          {found.length > 0 && (
            <div className="mfound">{found.map((p) => <div key={p.code} className="mfrow" onClick={() => addItem(p)}>+ {p.desc} <small>MRP {p.mrp}</small></div>)}</div>
          )}
          {order.items.map((it, i) => (
            <div className="mitem" key={i}>
              <div className="miname">{it.desc} <small>MRP {it.mrp}</small><button className="mx" onClick={() => delItem(i)}>✕</button></div>
              <div className="mqty">
                {[["c", "Case"], ["b", "Box"], ["p", "Pcs"]].map(([f, lbl]) => (
                  <div className="mstep" key={f}>
                    <span>{lbl}</span>
                    <div><button onClick={() => setQty(i, f, (it[f] || 0) - 1)}>−</button><b>{it[f] || 0}</b><button onClick={() => setQty(i, f, (it[f] || 0) + 1)}><Ic n="plus" s={14} /></button></div>
                  </div>
                ))}
              </div>
              <div className="mtot">{linePcs(it)} pcs</div>
            </div>
          ))}
          {order.items.length === 0 && <div className="mhint">Search above and tap a product to add it.</div>}
          <button className="mbtn" disabled={busy} onClick={saveOrder}>{busy ? "Saving…" : "Save Order"}</button>
        </div>
      )}

      {view === "payment" && (
        <div className="mview">
          <div className="mvhead"><button className="mback" onClick={() => setView("home")}>←</button> Collect Payment</div>
          <label className="mlab">Party</label>
          <PartySelect value={payParty} onChange={(e) => { setPayParty(e.target.value); setPayInv(""); setPayAmt(""); loadPending(e.target.value); }} />
          <label className="mlab">Pending invoice</label>
          <select className="mfield" value={payInv} onChange={(e) => { setPayInv(e.target.value); const inv = payPending.find((i) => i.id === e.target.value); setPayAmt(inv ? Math.round(inv._bal) : ""); }}>
            <option value="">{payParty ? (payPending.length ? "— select invoice —" : "no pending invoices") : "select party first"}</option>
            {payPending.map((i) => <option key={i.id} value={i.id}>{i.no} · bal {inr(i._bal)}</option>)}
          </select>
          <label className="mlab">Amount</label>
          <input className="mfield" inputMode="decimal" value={payAmt} onChange={(e) => setPayAmt(e.target.value)} />
          <label className="mlab">Mode</label>
          <select className="mfield" value={payMode} onChange={(e) => setPayMode(e.target.value)}><option>Cash</option><option>UPI</option><option>Cheque</option><option>Bank</option></select>
          <button className="mbtn" disabled={busy} onClick={savePayment}>{busy ? "Saving…" : "Record Payment"}</button>
        </div>
      )}

      {view === "credit" && (
        <div className="mview">
          <div className="mvhead"><button className="mback" onClick={() => setView("home")}>←</button> Credit Note</div>
          <label className="mlab">Party</label>
          <PartySelect value={cParty} onChange={(e) => setCParty(e.target.value)} />
          <label className="mlab">Add items being credited</label>
          <input className="mfield" placeholder="Search product…" value={cq} onChange={(e) => setCq(e.target.value)} />
          {cq.trim() && (
            <div className="mfound">
              {(products || []).filter((p) => p.desc.toLowerCase().includes(cq.trim().toLowerCase()) || p.code.toLowerCase().includes(cq.trim().toLowerCase())).slice(0, 10)
                .map((p) => <div key={p.code} className="mfrow" onClick={() => { setCItems([...cItems, { code: p.code, desc: p.desc, c: 0, b: 0, p: 0, pcsCase: p.pcsCase, pcsOuter: p.pcsOuter, mrp: p.mrp }]); setCq(""); }}>+ {p.desc} <small>MRP {p.mrp}</small></div>)}
            </div>
          )}
          {cItems.map((it, i) => (
            <div className="mitem" key={i}>
              <div className="miname">{it.desc} <small>MRP {it.mrp}</small><button className="mx" onClick={() => setCItems(cItems.filter((_, x) => x !== i))}>✕</button></div>
              <div className="mqty">
                {[["c", "Case"], ["b", "Box"], ["p", "Pcs"]].map(([f, lbl]) => (
                  <div className="mstep" key={f}><span>{lbl}</span>
                    <div>
                      <button onClick={() => setCItems(cItems.map((x, xi) => xi === i ? { ...x, [f]: Math.max(0, (x[f] || 0) - 1) } : x))}>−</button>
                      <b>{it[f] || 0}</b>
                      <button onClick={() => setCItems(cItems.map((x, xi) => xi === i ? { ...x, [f]: (x[f] || 0) + 1 } : x))}><Ic n="plus" s={14} /></button>
                    </div>
                  </div>
                ))}
              </div>
              <div className="mtot">{linePcs(it)} pcs</div>
            </div>
          ))}
          {cItems.length === 0 && <div className="mhint">Search above and tap a product to add it.</div>}
          <label className="mlab">Goods returned?</label>
          <label style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 15, background: "#fff", border: "1px solid #d2c2a8", borderRadius: 10, padding: 13 }}>
            <input type="checkbox" checked={cRestock} onChange={(e) => setCRestock(e.target.checked)} /> Yes — goods came back
          </label>
          <div className="mhint" style={{ textAlign: "left", padding: "4px 2px" }}>Accounts will review and approve this credit note.</div>
          <label className="mlab">Reason</label>
          <input className="mfield" value={cNote} onChange={(e) => setCNote(e.target.value)} placeholder="e.g. damaged goods" />
          <button className="mbtn" disabled={busy} onClick={saveCredit}>{busy ? "Saving…" : "Save Credit Note"}</button>
        </div>
      )}

      {view === "ledger" && (
        <div className="mview">
          <div className="mvhead"><button className="mback" onClick={() => setView("home")}>←</button> Party Ledger</div>
          <PartySelect value={lParty} onChange={(e) => { setLParty(e.target.value); if (e.target.value) buildLedger(e.target.value); else setLRows(null); }} />
          {busy && <div className="mhint">Loading…</div>}
          {lRows && (
            <>
              {(() => {
                const posted = lRows.filter((t) => !t.pending);
                const pend = lRows.find((t) => t.pending);
                const bal = posted.length ? posted[posted.length - 1].balance : 0;
                return (<>
                  <div className="mbal">Balance: <b className={bal > 0 ? "negtxt" : "oktxt"}>{inr(Math.abs(bal))} {bal >= 0 ? "Dr" : "Cr"}</b></div>
                  {pend && (
                    <div className="mbal" style={{ borderColor: "var(--warn-line)", background: "var(--warn-bg)" }}>
                      <span className="exctxt">{inr(pend.pending)} collected, waiting for accounts to approve — not in the balance yet</span>
                    </div>
                  )}
                  {posted.slice().reverse().map((t, i) => (
                    <div className="mledrow" key={i}>
                      <div><b>{t.type}</b><small>{t.date === "0000-00-00" ? "Opening" : fmtDate(t.date)}</small></div>
                      <div className={t.debit ? "" : "oktxt"}>{t.debit ? inr(t.debit) : "− " + inr(t.credit)}</div>
                    </div>
                  ))}
                </>);
              })()}
              {lRows.length === 0 && <div className="mhint">No transactions.</div>}
            </>
          )}
        </div>
      )}
    </div>
  );
}
export default function App() {
  const [products, setProducts] = useState(null);
  const [warehouses, setWarehouses] = useState(WAREHOUSES_DEFAULT);
  const [wh, setWh] = useState(WAREHOUSES_DEFAULT[0]);
  const [date, setDate] = useState(todayStr());
  const [moves, setMoves] = useState({});       // code -> {in:{c,b,p}, out:{...}, ...}
  const [opening, setOpening] = useState({});    // code -> {c,b,p} (raw, carried)
  const [query, setQuery] = useState("");
  const [palOpen, setPalOpen] = usePalette();
  const [onlyNeg, setOnlyNeg] = useState(false);   // guardrail filter: only rows closing negative
  const [shared, setShared] = useState(null);      // {wh, date, snap} when opened from a #report= link
  const [repPreview, setRepPreview] = useState(() => /(^|#)rep\b/.test(window.location.hash || ""));

  const [activeMove, setActiveMove] = useState("in");
  const [saving, setSaving] = useState(false);
  const [savedAt, setSavedAt] = useState(null);
  const [loading, setLoading] = useState(true);
  const [tab, setTab] = useState("dashboard");   // dashboard | entry | stocktake | report | monthly | config | users
  const [moduleSel, setModuleSel] = useState(null); // null (picker) | "ledger" | "invoicing"
  const [showZero, setShowZero] = useState(true);
  const [config, setConfig] = useState(CONFIG_DEFAULT);

  // config is not day-based — persist immediately on every change
  const saveConfig = (next) => { setConfig(next); kvSetBg(K_CONFIG, next); };
  const setSkuCfg = (code, field, val) => {
    const next = { ...config, perSku: { ...config.perSku, [code]: { ...(config.perSku[code] || {}), [field]: val } } };
    saveConfig(next);
  };
  const [showAdd, setShowAdd] = useState(false);
  // config tab: excel-style column filters — col -> array of selected values (null = all)
  const [cfgSel, setCfgSel] = useState({});
  const [cfgOpenF, setCfgOpenF] = useState(null);
  const setColFilter = (col) => (arr) => setCfgSel((prev) => ({ ...prev, [col]: arr }));

  // ---- physical stock take (per warehouse-day, auto-saved) ----
  const [counts, setCounts] = useState({});          // code -> {c,b,p}; row present = counted (loaded in loadDay)
  const [remarks, setRemarks] = useState({});        // code -> remark text
  const [onlyDiff, setOnlyDiff] = useState(false);
  const [locked, setLocked] = useState(false);       // day locked after Save Day
  const [reported, setReported] = useState(false);   // daily PDF generated for this day
  const [prevBlocked, setPrevBlocked] = useState(false); // previous day locked but report not generated
  const [prevDate, setPrevDate] = useState("");
  const [promptReport, setPromptReport] = useState(false); // show "generate report" nudge after save
  const setCount = (code, dim, val) => {
    setCounts((prev) => {
      const next = { ...prev, [code]: { ...(prev[code] || { c: 0, b: 0, p: 0 }), [dim]: val } };
      kvSetBg(countKey(wh, date), next);
      return next;
    });
  };
  const setCountTriple = (code, t) => {
    setCounts((prev) => {
      const next = { ...prev, [code]: { c: t.c || 0, b: t.b || 0, p: t.p || 0 } };
      kvSetBg(countKey(wh, date), next);
      return next;
    });
  };
  const clearCount = (code) => {
    setCounts((prev) => {
      const next = { ...prev };
      delete next[code];
      kvSetBg(countKey(wh, date), next);
      return next;
    });
  };
  const setRemark = (code, text) => {
    setRemarks((prev) => {
      const next = { ...prev };
      if (text) next[code] = text; else delete next[code];
      kvSetBg(remarkKey(wh, date), next);
      return next;
    });
  };

  // ---- product master mutations (persist immediately) ----
  const updateProduct = (code, fields) => {
    setProducts((prev) => {
      const next = prev.map((p) => (p.code === code ? { ...p, ...fields } : p));
      kvSetBg(prodKey(wh), next);
      return next;
    });
  };

  // rename a product's code: master + per-SKU config + today's loaded data follow the new code.
  // (history saved under the old code on previous days stays there — rename soon after creating.)
  const renameProductCode = (oldCode, newCode) => {
    if (!newCode || newCode === oldCode) return;
    if (products.some((p) => p.code.toLowerCase() === newCode.toLowerCase() && p.code !== oldCode)) {
      toastErr(`Code ${newCode} already exists.`);
      return;
    }
    setProducts((prev) => {
      const next = prev.map((p) => (p.code === oldCode ? { ...p, code: newCode } : p));
      kvSetBg(prodKey(wh), next);
      return next;
    });
    if (config.perSku[oldCode]) {
      const perSku = { ...config.perSku, [newCode]: config.perSku[oldCode] };
      delete perSku[oldCode];
      saveConfig({ ...config, perSku });
    }
    const moveKeyed = (obj) => {
      if (!(oldCode in obj)) return obj;
      const next = { ...obj, [newCode]: obj[oldCode] };
      delete next[oldCode];
      return next;
    };
    setOpening((o) => moveKeyed(o));
    setMoves((mv) => { const n = moveKeyed(mv); if (n !== mv) setSavedAt(null); return n; });
    setCounts((c) => { const n = moveKeyed(c); if (n !== c) kvSetBg(countKey(wh, date), n); return n; });
    setEditRow(newCode);
  };

  // ---- row-level edit mode in config (prevents accidental edits) ----
  const [editRow, setEditRow] = useState(null);          // product code being edited
  const [editPack, setEditPack] = useState({ boxes: 0, pcsOuter: 0 });
  const startEdit = (p) => {
    setEditRow(p.code);
    setEditPack({ boxes: p.pcsOuter > 0 ? Math.round(p.pcsCase / p.pcsOuter) : 0, pcsOuter: p.pcsOuter });
  };
  const changePack = (code, dim, val) => {
    const np = { ...editPack, [dim]: Math.max(0, val) };
    setEditPack(np);
    if (np.boxes > 0 && np.pcsOuter > 0) {
      updateProduct(code, { pcsOuter: np.pcsOuter, pcsCase: np.boxes * np.pcsOuter });
    }
  };
  const addProduct = (np) => {
    setProducts((prev) => {
      const next = [...prev, np];
      kvSetBg(prodKey(wh), next);
      return next;
    });
    // make its opening stock visible on the currently loaded day (raw C·B·P)
    if (np.openCase || np.openBox || np.openPcs)
      setOpening((prev) => ({ ...prev, [np.code]: { c: np.openCase || 0, b: np.openBox || 0, p: np.openPcs || 0 } }));
  };
  // ---- delete a product from this warehouse's master (admin only) ----
  const deleteProduct = async (p) => {
    if (!isAdmin) return;
    if (!(await confirmAsync({
      title: `Delete ${p.desc}?`,
      body: `Code ${p.code} will be removed from ${wh} along with its pricing. Saved movements keep their record, but the item won't appear going forward.`,
      confirmLabel: "Delete product", tone: "bad",
    }))) return;
    setProducts((prev) => {
      const next = prev.filter((x) => x.code !== p.code);
      kvSetBg(prodKey(wh), next);
      return next;
    });
    // drop its pricing overrides
    if (config.perSku[p.code]) {
      const perSku = { ...config.perSku };
      delete perSku[p.code];
      saveConfig({ ...config, perSku });
    }
    // drop from currently loaded day's opening view
    setOpening((prev) => { const n = { ...prev }; delete n[p.code]; return n; });
    if (editRow === p.code) setEditRow(null);
  };

  const [dbError, setDbError] = useState(null);
  const dateRef = useRef(null);
  useEffect(() => { onStorageError((msg) => setDbError(msg)); }, []);

  // ---- auth session ----
  const [session, setSession] = useState(undefined);   // undefined = still checking
  const [usersMap, setUsersMap] = useState({});         // email -> {role, warehouses}
  const [profile, setProfile] = useState(null);         // current user's entry
  useEffect(() => {
    supabase.auth.getSession().then(({ data }) => setSession(data.session));
    // only react to a genuine change of user — ignore TOKEN_REFRESHED / focus events,
    // which otherwise re-run the loader and reset the selected warehouse
    const { data: sub } = supabase.auth.onAuthStateChange((_e, s) => {
      setSession((prev) => (prev?.user?.id === s?.user?.id ? prev : s));
    });
    return () => sub.subscription.unsubscribe();
  }, []);
  const myEmail = session?.user?.email?.toLowerCase() || null;
  const isAdmin = profile?.role === "admin";
  const isViewer = profile?.role === "viewer";   // read-only: sees everything, changes nothing
  const isRep = profile?.role === "salesrep";    // mobile sales-rep app only
  const signOut = () => supabase.auth.signOut();
  // once a day is saved it locks and no one edits it; only an admin can reopen it.
  // also blocked if the previous day was locked but its report hasn't been generated.
  const canEdit = !isViewer && !locked && !prevBlocked;

  // ---- load products + warehouses + config + users after login ----
  useEffect(() => {
    if (!session) return;
    (async () => {
      setLoading(true);
      try {
        const m = await kvGetMany([K_WAREHOUSES, K_CONFIG, K_USERS]);
        let w = m[K_WAREHOUSES];
        if (!w) { w = WAREHOUSES_DEFAULT; kvSetBg(K_WAREHOUSES, w); }
        setWarehouses(w);
        const cfg = m[K_CONFIG];
        if (cfg) setConfig({ ...CONFIG_DEFAULT, ...cfg, perSku: cfg.perSku || {} });
        // users: first ever login becomes admin
        let u = m[K_USERS];
        const em = session.user.email.toLowerCase();
        if (!u) { u = { [em]: { role: "admin", warehouses: [] } }; await kvSet(K_USERS, u); }
        setUsersMap(u);
        const prof = u[em] || null;
        setProfile(prof);
        // initial warehouse = last used (if still allowed), else first accessible
        const allowed = prof?.role === "admin" ? w : w.filter((x) => (prof?.warehouses || []).includes(x));
        let last = null;
        try { last = localStorage.getItem("cad:lastwh"); } catch { /* ignore */ }
        setWh(allowed.includes(last) ? last : (allowed[0] || ""));
        setDbError(null);
      } catch (e) {
        setDbError(e.message || String(e));
      }
      setLoading(false);
    })();
  }, [session]);

  // warehouses this user can see
  const allowedWh = useMemo(() => {
    if (!profile) return [];
    return (isAdmin || isViewer) ? warehouses : warehouses.filter((w) => (profile.warehouses || []).includes(w));
  }, [profile, isAdmin, isViewer, warehouses]);

  const saveUsers = (next) => { setUsersMap(next); kvSetBg(K_USERS, next); };

  // ---- load this warehouse's product master (each warehouse has its own, from its sheet) ----
  useEffect(() => {
    if (!session || !profile || !wh) return;
    let alive = true;
    (async () => {
      setProducts(null); // pauses day-loading until master arrives
      try {
        const m = await kvGetMany([prodKey(wh)]);
        if (alive) setProducts(m[prodKey(wh)] || []);
      } catch (e) {
        setDbError(e.message || String(e));
        if (alive) setProducts([]);
      }
    })();
    return () => { alive = false; };
  }, [wh, session, profile]);

  // ---- load a warehouse-day (opening + movements + physical counts) ----
  // Opening = this day's snapshot if saved; otherwise walk back through up to 62
  // previous days, take the nearest saved opening, and roll every saved day's
  // movements forward — so closing always carries to the next day, even across
  // gaps (Sundays, missed days) and even if "Save Day" wasn't pressed yet today.
  const loadDay = useCallback(async (whName, d, prods) => {
    if (!prods) return;
    try {
      const prev = addDays(d, -1);
      const [m, open] = await Promise.all([
        kvGetMany([mvKey(whName, d), countKey(whName, d), remarkKey(whName, d), lockKey(whName, d),
                   reportKey(whName, d), lockKey(whName, prev), reportKey(whName, prev),
                   mvKey(whName, prev), countKey(whName, prev)]),
        resolveOpening(whName, d, prods),
      ]);
      setOpening(open);
      setMoves(m[mvKey(whName, d)] || {});
      setCounts(m[countKey(whName, d)] || {});
      setRemarks(m[remarkKey(whName, d)] || {});
      setLocked(!!m[lockKey(whName, d)]);
      setReported(!!m[reportKey(whName, d)]);
      // previous day blocks the next only if it was actually worked on (locked, or has
      // saved movements/counts) AND its report hasn't been generated. Independent of
      // lock state, so reopening a reported day (which clears its report) re-blocks.
      // From REPORT_GATE_FROM onward, a day is blocked unless the immediately previous
      // day is BOTH locked and reported — this also prevents skipping ahead to future days.
      setPrevBlocked(d >= REPORT_GATE_FROM && !(m[lockKey(whName, prev)] && m[reportKey(whName, prev)]));
      setPrevDate(prev);
      setPromptReport(false);
      setDbError(null);
    } catch (e) {
      setDbError(e.message || String(e));
    }
  }, []);

  useEffect(() => { if (products) loadDay(wh, date, products); }, [wh, date, products, loadDay]);

  const prodByCode = useMemo(() => {
    const m = {}; (products || []).forEach((p) => (m[p.code] = p)); return m;
  }, [products]);

  // ---- closing per product (C·B·P, component-wise, with minimum borrow for display) ----
  const closingCBP = useCallback((code) => {
    return borrow(computeClosing(opening[code] || { ...ZERO }, moves[code]), prodByCode[code]);
  }, [opening, moves, prodByCode]);
  // total pcs of closing (for valuation / negative checks) — borrow keeps the total identical
  const closingPcs = useCallback((code) => {
    const pr = prodByCode[code]; if (!pr) return 0;
    return cbpPcs(closingCBP(code), pr);
  }, [closingCBP, prodByCode]);
  // opening as C·B·P (borrowed for display) and its total pcs
  const openCBP = useCallback((code) => borrow(opening[code] || { ...ZERO }, prodByCode[code]), [opening, prodByCode]);
  const openPcs = useCallback((code) => {
    const pr = prodByCode[code]; if (!pr) return 0;
    return cbpPcs(openCBP(code), pr);
  }, [openCBP, prodByCode]);

  // ---- update a single cell (auto-saved immediately, so nothing is lost on
  // reload / minimize / date switch; Save Day then just locks the day) ----
  const setCell = (code, moveKey, dim, val) => {
    setMoves((prev) => {
      const next = { ...prev };
      const row = { ...(next[code] || {}) };
      const cell = { ...(row[moveKey] || { c: 0, b: 0, p: 0 }) };
      cell[dim] = val;
      row[moveKey] = cell;
      next[code] = row;
      kvSetBg(mvKey(wh, date), next);
      return next;
    });
    setSavedAt(new Date());
  };
  const setCellTriple = (code, moveKey, t) => {
    setMoves((prev) => {
      const next = { ...prev };
      const row = { ...(next[code] || {}) };
      row[moveKey] = { c: t.c || 0, b: t.b || 0, p: t.p || 0 };
      next[code] = row;
      kvSetBg(mvKey(wh, date), next);
      return next;
    });
    setSavedAt(new Date());
  };

  // delete stale opening snapshots after a given date so they get recomputed
  // from the carry-forward chain (a past day changed → old stamps are wrong)
  const invalidateAfter = async (whName, afterDate) => {
    const all = await kvGetLike(`cad:open:${whName}:%`);
    const stale = all.map((r) => r.key).filter((k) => k.slice(-10) > afterDate);
    await kvDeleteMany(stale);
  };

  // ---- save day ----
  // Only the day's movements are saved. Openings are never stamped per-day:
  // every day's opening is computed live from the uploaded opening snapshot
  // plus all saved movements since — so the chain can never go stale.
  const save = async () => {
    setSaving(true);
    try {
      // persist movements, counts and remarks, then lock the day
      await Promise.all([
        kvSet(mvKey(wh, date), moves),
        kvSet(countKey(wh, date), counts),
        kvSet(remarkKey(wh, date), remarks),
        kvSet(lockKey(wh, date), { by: myEmail, at: new Date().toISOString() }),
      ]);
      setLocked(true);
      setSavedAt(new Date());
      setPromptReport(true);   // nudge the user to generate the daily PDF
      setDbError(null);
      toastOk(`${fmtDate(date)} saved and locked`);
    } catch (e) {
      setDbError("Save failed: " + (e.message || e));
    }
    setSaving(false);
  };

  // ---- admin: reopen a locked day for editing ----
  const reopenDay = async () => {
    if (!(await confirmAsync({
      title: `Reopen ${fmtDate(date)}?`,
      body: `Staff will be able to edit ${wh} for this day again. The day's report stays as it was until you regenerate it.`,
      confirmLabel: "Reopen day",
    }))) return;
    setSaving(true);
    try {
      // reopening invalidates the day's report — clear it so it must be regenerated
      await kvDeleteMany([lockKey(wh, date), reportKey(wh, date)]);
      setLocked(false);
      setReported(false);
      setSavedAt(null);
      setDbError(null);
      toastOk(`${fmtDate(date)} reopened — the report must be generated again before the next day`);
    } catch (e) {
      setDbError("Reopen failed: " + (e.message || e));
    }
    setSaving(false);
  };

  // open a report that someone shared as a link
  const openShared = async (w, d) => {
    if (!allowedWh.includes(w)) { toastErr(`You don't have access to ${w}.`); return; }
    try {
      const snap = await kvGet(reportKey(w, d));
      if (!snap) { toastErr(`No report has been generated for ${w} on ${fmtDate(d)}.`); return; }
      setShared({ wh: w, date: d, snap });
    } catch (e) { toastErr("Couldn't open that report: " + (e.message || e)); }
  };
  useEffect(() => {
    const read = () => {
      const h = window.location.hash || "";
      setRepPreview(/(^|#)rep\b/.test(h));
      const m = /#report=([^|]+)\|(\d{4}-\d{2}-\d{2})/.exec(h);
      if (m) openShared(decodeURIComponent(m[1]), m[2]);
    };
    read();
    window.addEventListener("hashchange", read);
    return () => window.removeEventListener("hashchange", read);
  }, [allowedWh.join("|")]);

  // ---- shared MRP column filter (Excel-style, used on every product table) ----
  const [mrpSel, setMrpSel] = useState(null);        // array of MRP strings, or null = all
  const [openMrpCol, setOpenMrpCol] = useState(null);
  const mrpValues = useMemo(
    () => [...new Set((products || []).map((p) => p.mrp))].sort((a, b) => a - b),
    [products]
  );
  const mrpMatch = (mrp) => !mrpSel || mrpSel.includes(String(mrp));
  const MrpFilterTh = ({ thClass }) => (
    <FilterTh label="MRP" col="mrp" thClass={thClass || "num"} values={mrpValues}
      selected={mrpSel} openCol={openMrpCol} setOpenCol={setOpenMrpCol} onApply={setMrpSel} />
  );

  // ---- filtered rows (deferred query keeps typing responsive on large tables) ----
  const deferredQuery = useDeferredValue(query);
  const rows = useMemo(() => {
    if (!products) return [];
    const q = deferredQuery.trim().toLowerCase();
    return products.filter((p) => {
      if (q && !(p.desc.toLowerCase().includes(q) || p.code.toLowerCase().includes(q))) return false;
      if (mrpSel && !mrpSel.includes(String(p.mrp))) return false;
      if (!showZero && tab !== "config") {
        const hasMv = moves[p.code] && Object.values(moves[p.code]).some((c) => c && (c.c || c.b || c.p));
        const o = opening[p.code] || ZERO;
        if (!hasMv && !o.c && !o.b && !o.p) return false;
      }
      if (onlyNeg && closingPcs(p.code) >= 0) return false;
      return true;
    });
  }, [products, deferredQuery, showZero, moves, opening, tab, mrpSel, onlyNeg, closingPcs]);

  // ---- day totals ----
  const totals = useMemo(() => {
    let openVal = 0, closeVal = 0, openCost = 0, closeCost = 0;
    const mvTot = {}; MOVES.forEach((m) => (mvTot[m.key] = 0));
    (products || []).forEach((pr) => {
      const o = openPcs(pr.code), cl = closingPcs(pr.code);
      const cost = skuPricing(pr.mrp, config.perSku[pr.code] || {}, config.ourMargin).cost;
      openVal += o * pr.mrp;
      closeVal += cl * pr.mrp;
      openCost += o * cost;
      closeCost += cl * cost;
      const mv = moves[pr.code];
      if (mv) MOVES.forEach((m) => {
        const c = mv[m.key];
        if (c) mvTot[m.key] += toPcs(c.c, c.b, c.p, pr.pcsCase, pr.pcsOuter);
      });
    });
    return { openVal, closeVal, openCost, closeCost, mvTot };
  }, [products, openPcs, moves, closingPcs, config]);

  // ---- notifications (bell in the top bar) ----
  const notifications = useMemo(() => {
    const out = [];
    if (prevBlocked) out.push({ id: `noreport:${wh}:${prevDate}`, tone: "bad", title: `Report missing for ${fmtDate(prevDate)}`, body: `${wh} can't move on until that day's report is generated.`, run: () => setDate(prevDate) });
    if (locked && !reported) out.push({ id: `locked-noreport:${wh}:${date}`, tone: "warn", title: `${fmtDate(date)} is locked but has no report`, body: "Generate it to close the day properly.", run: () => setTab("report") });
    const neg = (products || []).filter((p) => closingPcs(p.code) < 0).length;
    if (neg) out.push({ id: `neg:${wh}:${date}:${neg}`, tone: "bad", title: `${neg} item${neg > 1 ? "s" : ""} closing negative`, body: `In ${wh} on ${fmtDate(date)}.`, run: () => { setTab("entry"); setOnlyNeg(true); setShowZero(true); } });
    const diffs = (products || []).filter((p) => { const ct = counts[p.code]; if (!ct) return false; return toPcs(ct.c, ct.b, ct.p, p.pcsCase, p.pcsOuter) !== closingPcs(p.code); }).length;
    if (diffs) out.push({ id: `diff:${wh}:${date}:${diffs}`, tone: "warn", title: `${diffs} count difference${diffs > 1 ? "s" : ""}`, body: "Physical count doesn't match the system.", run: () => setTab("stocktake") });
    if (isAdmin && reported && locked) out.push({ id: `closed:${wh}:${date}`, tone: "ok", title: `${fmtDate(date)} closed`, body: `Closing value ${inr(totals.closeCost)} · ${(products || []).length} products.`, run: () => setTab("report") });
    return out;
  }, [prevBlocked, prevDate, locked, reported, products, closingPcs, counts, wh, date, isAdmin, totals]);

  // ---- stock-take summary ----
  const stTotals = useMemo(() => {
    let counted = 0, matched = 0, short = 0, excess = 0, shortPcs = 0, excessPcs = 0, diffVal = 0;
    (products || []).forEach((pr) => {
      const ct = counts[pr.code];
      if (!ct) return;
      counted++;
      const phys = toPcs(ct.c, ct.b, ct.p, pr.pcsCase, pr.pcsOuter);
      const d = phys - closingPcs(pr.code);
      if (d === 0) matched++;
      else if (d < 0) { short++; shortPcs += -d; }
      else { excess++; excessPcs += d; }
      diffVal += d * pr.mrp;
    });
    return { counted, matched, short, excess, shortPcs, excessPcs, diffVal };
  }, [products, counts, closingPcs]);

  // ---- dashboard data (per warehouse or consolidated) ----
  const [dashWh, setDashWh] = useState("ALL");
  const [dash, setDash] = useState(null);   // [{w, ...agg}]
  useEffect(() => {
    if (tab !== "dashboard" || !profile || allowedWh.length === 0) return;
    const targets = dashWh === "ALL" ? allowedWh : allowedWh.includes(dashWh) ? [dashWh] : allowedWh;
    let alive = true;
    (async () => {
      setDash(null);
      try {
        // all warehouses fetched in parallel
        const results = await Promise.all(targets.map(async (w) => {
          const m = await kvGetMany([prodKey(w), mvKey(w, date)]);
          const prods = m[prodKey(w)] || [];
          const open = await resolveOpening(w, date, prods);
          return { w, ...aggWarehouse(prods, open, m[mvKey(w, date)] || {}, config) };
        }));
        if (alive) setDash(results);
      } catch (e) { setDbError(e.message || String(e)); if (alive) setDash([]); }
    })();
    return () => { alive = false; };
  }, [tab, dashWh, date, profile, allowedWh, config]);

  // ---- movement trend for the dashboard chart ----
  const [trendDays, setTrendDays] = useState(14);
  const [trend, setTrend] = useState(null);
  useEffect(() => {
    if (tab !== "dashboard" || !profile || allowedWh.length === 0) return;
    const targets = dashWh === "ALL" ? allowedWh : allowedWh.includes(dashWh) ? [dashWh] : allowedWh;
    let alive = true;
    (async () => {
      setTrend(null);
      try {
        const from = addDays(date, -(trendDays - 1));
        const perWh = await Promise.all(targets.map(async (w) => {
          const [prods, rows] = await Promise.all([
            kvGet(prodKey(w)),
            kvGetRange(mvKey(w, from), mvKey(w, date)),
          ]);
          const byCode = {}; (prods || []).forEach((p) => (byCode[p.code] = p));
          return rows.map((r) => {
            const d = r.key.slice(-10);
            let out = 0, inn = 0;
            Object.entries(r.value || {}).forEach(([code, mv]) => {
              const p = byCode[code]; if (!p || !mv) return;
              const pcs = (k) => (mv[k] ? toPcs(mv[k].c, mv[k].b, mv[k].p, p.pcsCase, p.pcsOuter) : 0);
              out += pcs("out") + pcs("whole") + pcs("retail");
              inn += pcs("in") + pcs("edit");
            });
            return { date: d, out, in: inn };
          });
        }));
        if (!alive) return;
        const merged = {};
        for (let i = 0; i < trendDays; i++) { const d = addDays(from, i); merged[d] = { date: d, out: 0, in: 0 }; }
        perWh.flat().forEach((r) => { if (merged[r.date]) { merged[r.date].out += r.out; merged[r.date].in += r.in; } });
        setTrend(Object.values(merged));
      } catch { if (alive) setTrend([]); }
    })();
    return () => { alive = false; };
  }, [tab, dashWh, date, trendDays, profile, allowedWh]);

  // ---- monthly report data ----
  const [month, setMonth] = useState(todayStr().slice(0, 7));
  const [monthly, setMonthly] = useState(null);  // {baseOpen, baseDate, sums, days}
  useEffect(() => {
    if (tab !== "monthly" || !products || !wh) return;
    let alive = true;
    (async () => {
      setMonthly(null);
      try {
        const baseDate = `${month}-01`;
        const [mvRows, baseOpen] = await Promise.all([
          kvGetLike(`cad:mv:${wh}:${month}-%`),
          resolveOpening(wh, baseDate, products),   // opening as on the 1st, computed live
        ]);
        if (!alive) return;
        const sums = {}; const days = new Set();
        mvRows.forEach((r) => {
          const d = r.key.slice(-10);
          days.add(d);
          Object.entries(r.value || {}).forEach(([code, mv]) => {
            const p = prodByCode[code];
            if (!p || !mv) return;
            // accumulate movement quantities per unit (Case/Box/Pcs) across the month
            if (!sums[code]) { sums[code] = {}; MOVES.forEach((m) => (sums[code][m.key] = { c: 0, b: 0, p: 0 })); }
            MOVES.forEach((m) => {
              const c = mv[m.key];
              if (c) { sums[code][m.key].c += c.c || 0; sums[code][m.key].b += c.b || 0; sums[code][m.key].p += c.p || 0; }
            });
          });
        });
        setMonthly({ baseOpen, baseDate, sums, days: days.size });
      } catch (e) { setDbError(e.message || String(e)); if (alive) setMonthly({ baseOpen: {}, baseDate: null, sums: {}, days: 0 }); }
    })();
    return () => { alive = false; };
  }, [tab, wh, month, products, prodByCode]);

  // ---- P&L data (day uses loaded moves; month aggregates saved days) ----
  const [plMode, setPlMode] = useState("day");
  const [plMonth, setPlMonth] = useState(todayStr().slice(0, 7));
  const [plSums, setPlSums] = useState(null);   // month mode: code -> {out, whole}
  useEffect(() => {
    if (tab !== "pl" || plMode !== "month" || !products || !wh) return;
    let alive = true;
    (async () => {
      setPlSums(null);
      try {
        const mvRows = await kvGetLike(`cad:mv:${wh}:${plMonth}-%`);
        if (!alive) return;
        const sums = {};
        mvRows.forEach((r) => Object.entries(r.value || {}).forEach(([code, mv]) => {
          const p = prodByCode[code];
          if (!p || !mv) return;
          if (!sums[code]) sums[code] = { out: 0, whole: 0 };
          ["out", "whole"].forEach((k) => { const c = mv[k]; if (c) sums[code][k] += toPcs(c.c, c.b, c.p, p.pcsCase, p.pcsOuter); });
        }));
        setPlSums(sums);
      } catch (e) { setDbError(e.message || String(e)); if (alive) setPlSums({}); }
    })();
    return () => { alive = false; };
  }, [tab, plMode, plMonth, wh, products, prodByCode]);

  // ---- opening stock upload (admin) ----
  const [showUpload, setShowUpload] = useState(false);
  const applyOpening = async (asOn, openMap, newProds, updates, cfgUpdates) => {
    let next = products || [];
    if (newProds.length || Object.keys(updates).length) {
      next = next.map((p) => (updates[p.code] ? { ...p, ...updates[p.code] } : p));
      next = [...next, ...newProds];
      setProducts(next);
      await kvSet(prodKey(wh), next);
    }
    if (cfgUpdates && Object.keys(cfgUpdates).length) {
      const perSku = { ...config.perSku };
      Object.entries(cfgUpdates).forEach(([code, c]) => { perSku[code] = { ...(perSku[code] || {}), ...c }; });
      saveConfig({ ...config, perSku });
    }
    // MERGE into any existing opening snapshot for that date — so products in the
    // sheet are updated/added, and products NOT in the sheet keep their opening
    const existing = (await kvGetMany([openKey(wh, asOn)]))[openKey(wh, asOn)] || {};
    const merged = { ...existing, ...openMap };
    await kvSet(openKey(wh, asOn), merged);
    // a fresh opening invalidates every later stamped opening for this warehouse
    await invalidateAfter(wh, asOn);
    if (asOn === date) { setOpening(merged); }
    else loadDay(wh, date, next);
    toastOk(`${wh}: ${newProds.length} new, ${Object.keys(updates).length} updated, opening set for ${Object.keys(openMap).length} products as on ${fmtDate(asOn)}`);
  };

  // ---- export all tabs to one Excel workbook ----
  const exportAll = () => {
    const wb = XLSX.utils.book_new();
    const ps = products || [];
    const mvPcs = (p, key) => {
      const c = (moves[p.code] || {})[key];
      return c ? toPcs(c.c, c.b, c.p, p.pcsCase, p.pcsOuter) : 0;
    };
    const cbpStr = (x) => `${x.c}·${x.b}·${x.p}`;   // raw, as entered

    // Stock Report
    const rep = [["Code", "Product", "MRP", "Opening C·B·P", "Opening Pcs", ...MOVES.map((m) => m.label + " Pcs"), "Closing C·B·P", "Closing Pcs", "Physical Pcs", "Diff Pcs", "Stock Value (Cost ex-GST)"]];
    ps.forEach((p) => {
      const oCBP = openCBP(p.code), o = openPcs(p.code), cl = closingPcs(p.code);
      const ct = counts[p.code];
      const phys = ct ? toPcs(ct.c, ct.b, ct.p, p.pcsCase, p.pcsOuter) : "";
      const cost = skuPricing(p.mrp, config.perSku[p.code] || {}, config.ourMargin).cost;
      rep.push([p.code, p.desc, p.mrp, cbpStr(oCBP), o, ...MOVES.map((m) => mvPcs(p, m.key)), cbpStr(closingCBP(p.code)), cl, phys, ct ? phys - cl : "", +(cl * cost).toFixed(2)]);
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rep), "Stock Report");

    // Daily Entry (raw C·B·P entries)
    const ent = [["Code", "Product", ...MOVES.flatMap((m) => [m.label + " Case", "Box", "Pcs"])]];
    ps.forEach((p) => {
      const mv = moves[p.code] || {};
      ent.push([p.code, p.desc, ...MOVES.flatMap((m) => { const c = mv[m.key] || {}; return [c.c || 0, c.b || 0, c.p || 0]; })]);
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(ent), "Daily Entry");

    // Stock Take
    const st = [["Code", "Product", "System C·B·P", "System Pcs", "Physical C·B·P", "Physical Pcs", "Diff Pcs", "Diff Value (MRP)", "Remarks"]];
    ps.forEach((p) => {
      const cl = closingPcs(p.code), ct = counts[p.code];
      const phys = ct ? toPcs(ct.c, ct.b, ct.p, p.pcsCase, p.pcsOuter) : null;
      st.push([p.code, p.desc, cbpStr(closingCBP(p.code)), cl, ct ? `${ct.c}·${ct.b}·${ct.p}` : "not counted", phys ?? "", ct ? phys - cl : "", ct ? (phys - cl) * p.mrp : "", remarks[p.code] || ""]);
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(st), "Stock Take");

    // Configuration
    const cf = [["Code", "Product", "MRP", "Box/Case", "Pcs/Box", "Pcs/Case", "Margin", "GST %", "Retails", "RD", "Cost ex-GST", "WS % (std)", "Actual %", "WS Rate", "Cost/Case", "Profit/Pc Retail", "Profit/Pc WS"]];
    ps.forEach((p) => {
      const cfg = config.perSku[p.code] || {};
      const pr = skuPricing(p.mrp, cfg, config.ourMargin);
      cf.push([p.code, p.desc, p.mrp, p.pcsOuter > 0 ? +(p.pcsCase / p.pcsOuter).toFixed(2) : "", p.pcsOuter, p.pcsCase,
        normMargin(cfg.margin ?? SKU_DEFAULTS.margin), cfg.gst ?? SKU_DEFAULTS.gst, +pr.retail.toFixed(2), +pr.rd.toFixed(2), +pr.cost.toFixed(2),
        normWs(cfg.ws ?? SKU_DEFAULTS.ws), (pr.actPct == null ? "" : pr.actPct), +pr.ws.toFixed(2), +(pr.cost * p.pcsCase).toFixed(2), +pr.profitR.toFixed(2), +pr.profitW.toFixed(2)]);
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(cf), "Configuration");

    XLSX.writeFile(wb, `StockLedger_${wh.replace(/[^\w]+/g, "_")}_${date}.xlsx`);
  };

  // ---- daily PDF report: stock report + stock take in one landscape file ----
  const [genning, setGenning] = useState(false);
  const generateReport = async () => {
    setGenning(true);
    try {
      const ps = products || [];
      const cbpStr = (x) => `${x.c}·${x.b}·${x.p}`;
      const mvP = (p, key) => { const c = (moves[p.code] || {})[key]; return c ? toPcs(c.c, c.b, c.p, p.pcsCase, p.pcsOuter) : 0; };
      const inrp = (n) => "Rs " + Math.round(n).toLocaleString("en-IN");

      const doc = new jsPDF({ orientation: "landscape", unit: "mm", format: "a4" });
      const W = doc.internal.pageSize.getWidth();
      const title = (sub) => {
        doc.setFont("helvetica", "bold"); doc.setFontSize(15); doc.setTextColor(107, 31, 36);
        doc.text("ANCHOR", 14, 14);
        doc.setFont("helvetica", "normal"); doc.setFontSize(9); doc.setTextColor(90, 74, 58);
        doc.text(`Kwality Ventures · Mondelez Distribution`, 14, 19.5);
        doc.setFont("helvetica", "bold"); doc.setFontSize(11); doc.setTextColor(42, 32, 24);
        doc.text(sub, W - 14, 14, { align: "right" });
        doc.setFont("helvetica", "normal"); doc.setFontSize(9); doc.setTextColor(90, 74, 58);
        doc.text(`${wh}  ·  ${fmtDate(date)}`, W - 14, 19.5, { align: "right" });
      };

      const RED = [179, 38, 30], GRN = [27, 127, 77], AMB = [138, 90, 0], INK = [42, 32, 24];

      // ---- single pass: summary metrics ----
      let openCost = 0, closeCost = 0, negItems = 0, skus = 0;
      const mvT = { in: 0, out: 0, whole: 0, retail: 0, edit: 0 };
      let counted = 0, matched = 0, shortItems = 0, shortPcs = 0, shortVal = 0, excessItems = 0, excessPcs = 0, excessVal = 0;
      const topSales = [];
      ps.forEach((p) => {
        const op = openPcs(p.code), cp = closingPcs(p.code);
        const cost = skuPricing(p.mrp, config.perSku[p.code] || {}, config.ourMargin).cost;
        openCost += op * cost; closeCost += cp * cost;
        if (cp < 0) negItems++; if (cp > 0) skus++;
        MOVES.forEach((m) => { mvT[m.key] += mvP(p, m.key); });
        const sold = mvP(p, "out") + mvP(p, "whole");
        if (sold > 0) topSales.push({ desc: p.desc, sold });
        const ct = counts[p.code];
        if (ct) {
          counted++;
          const phys = toPcs(ct.c, ct.b, ct.p, p.pcsCase, p.pcsOuter);
          const d = phys - cp;
          if (d === 0) matched++;
          else if (d < 0) { shortItems++; shortPcs += -d; shortVal += -d * p.mrp; }
          else { excessItems++; excessPcs += d; excessVal += d * p.mrp; }
        }
      });
      const netDiffVal = excessVal - shortVal;
      topSales.sort((a, b) => b.sold - a.sold);

      // ---- Page 1: Summary dashboard ----
      title("Daily Summary");
      const margin = 14, gap = 4, cols = 3, cw = (W - margin * 2 - gap * (cols - 1)) / cols, ch = 19;
      const card = (x, y, w, h, label, value, color, sub) => {
        doc.setFillColor(249, 246, 239); doc.setDrawColor(210, 194, 168); doc.setLineWidth(0.2);
        doc.roundedRect(x, y, w, h, 1.6, 1.6, "FD");
        doc.setFont("helvetica", "normal"); doc.setFontSize(6.3); doc.setTextColor(130, 120, 104);
        doc.text(String(label).toUpperCase(), x + 3.5, y + 5.2);
        doc.setFont("helvetica", "bold"); doc.setFontSize(12); doc.setTextColor(...(color || INK));
        doc.text(String(value), x + 3.5, y + 12.5);
        if (sub) { doc.setFont("helvetica", "normal"); doc.setFontSize(6); doc.setTextColor(150, 138, 114); doc.text(String(sub), x + 3.5, y + 16.5); }
      };
      const grid = (items, y0) => items.forEach((it, i) => {
        const r = Math.floor(i / cols), c = i % cols;
        card(margin + c * (cw + gap), y0 + r * (ch + gap), cw, ch, it.l, it.v, it.color, it.s);
      });
      doc.setFont("helvetica", "bold"); doc.setFontSize(9.5); doc.setTextColor(107, 31, 36);
      doc.text("Stock & Movement", margin, 30);
      grid([
        { l: "Opening Value (Cost)", v: inrp(openCost) },
        { l: "Closing Value (Cost)", v: inrp(closeCost) },
        { l: "SKUs in Stock", v: skus, s: `of ${ps.length} products` },
        { l: "Stock In (pcs)", v: mvT.in, color: GRN },
        { l: "Retail Out (pcs)", v: mvT.out, color: RED },
        { l: "Wholesale (pcs)", v: mvT.whole, color: AMB },
      ], 33);
      const takeHeadY = 33 + 2 * (ch + gap) + 8;
      doc.setFont("helvetica", "bold"); doc.setFontSize(9.5); doc.setTextColor(107, 31, 36);
      doc.text("Physical Stock Take", margin, takeHeadY);
      grid([
        { l: "Items Counted", v: counted },
        { l: "Matched", v: matched, color: GRN },
        { l: "Negative Stock Items", v: negItems, color: negItems ? RED : GRN },
        { l: "Short", v: `${shortItems} items`, color: RED, s: `${shortPcs} pcs · ${inrp(shortVal)}` },
        { l: "Excess", v: `${excessItems} items`, color: AMB, s: `${excessPcs} pcs · ${inrp(excessVal)}` },
        { l: "Net Difference Value", v: inrp(netDiffVal), color: netDiffVal < 0 ? RED : netDiffVal > 0 ? AMB : GRN },
      ], takeHeadY + 4);
      // top movers
      const tmY = takeHeadY + 4 + 2 * (ch + gap) + 8;
      if (topSales.length) {
        doc.setFont("helvetica", "bold"); doc.setFontSize(9.5); doc.setTextColor(107, 31, 36);
        doc.text("Top Sellers Today", margin, tmY);
        autoTable(doc, {
          startY: tmY + 3, margin: { left: margin, right: W / 2 },
          head: [["Product", "Sold (pcs)"]], body: topSales.slice(0, 5).map((x) => [x.desc, x.sold]),
          theme: "grid", styles: { font: "helvetica", fontSize: 8, cellPadding: 1.4, lineColor: [210, 194, 168] },
          headStyles: { fillColor: [239, 230, 214], textColor: [91, 74, 58], fontStyle: "bold" },
          columnStyles: { 1: { halign: "right", cellWidth: 24 } },
        });
      }

      // ---- Page 2: Stock Report ----
      doc.addPage("a4", "landscape");
      title("Stock Report");
      const repRows = [], t = { open: 0, in: 0, out: 0, whole: 0, retail: 0, edit: 0, cl: 0, val: 0 };
      ps.forEach((p) => {
        const oc = openCBP(p.code), op = openPcs(p.code);
        const cc = closingCBP(p.code), cp = closingPcs(p.code);
        const anyMv = MOVES.some((m) => mvP(p, m.key));
        if (op === 0 && cp === 0 && !anyMv) return;
        const cost = skuPricing(p.mrp, config.perSku[p.code] || {}, config.ourMargin).cost;
        t.open += op; t.in += mvP(p, "in"); t.out += mvP(p, "out"); t.whole += mvP(p, "whole");
        t.retail += mvP(p, "retail"); t.edit += mvP(p, "edit"); t.cl += cp; t.val += cp * cost;
        repRows.push([p.code, p.desc, p.mrp, cbpStr(oc), op || "", mvP(p, "in") || "", mvP(p, "out") || "",
          mvP(p, "whole") || "", mvP(p, "retail") || "", mvP(p, "edit") || "", cbpStr(cc), cp, inrp(cp * cost)]);
      });
      repRows.push(["", "TOTAL", "", "", t.open, t.in, t.out, t.whole, t.retail, t.edit, "", t.cl, inrp(t.val)]);
      autoTable(doc, {
        startY: 24,
        head: [["Code", "Product", "MRP", "Opening C·B·P", "Op Pcs", "In", "Out", "Whlsl", "Retail", "Edit", "Closing C·B·P", "Cl Pcs", "Value (Cost)"]],
        body: repRows,
        theme: "grid",
        styles: { font: "helvetica", fontSize: 7, cellPadding: 1.2, textColor: INK, lineColor: [210, 194, 168] },
        headStyles: { fillColor: [239, 230, 214], textColor: [91, 74, 58], fontStyle: "bold", fontSize: 7 },
        columnStyles: { 1: { cellWidth: 52 }, 0: { cellWidth: 20 } },
        didParseCell: (d) => {
          const isTotal = d.row.index === repRows.length - 1;
          if (isTotal) { d.cell.styles.fontStyle = "bold"; d.cell.styles.fillColor = [239, 230, 214]; }
          // highlight negative closing rows in red
          const raw = d.row.raw; const cl = raw && Number(raw[11]);
          if (d.section === "body" && !isTotal && cl < 0) { d.cell.styles.textColor = RED; d.cell.styles.fillColor = [253, 236, 236]; }
        },
      });

      // ---- Page 3: Stock Take ----
      doc.addPage("a4", "landscape");
      title("Stock Take");
      const stRows = [];
      ps.forEach((p) => {
        const ct = counts[p.code]; if (!ct) return;
        const cc = closingCBP(p.code), cp = closingPcs(p.code);
        const phys = toPcs(ct.c, ct.b, ct.p, p.pcsCase, p.pcsOuter);
        const d = phys - cp;
        stRows.push([p.code, p.desc, cbpStr(cc), cp, `${ct.c}·${ct.b}·${ct.p}`, phys,
          d === 0 ? "0" : (d > 0 ? "+" : "") + d, d ? inrp(d * p.mrp) : "", remarks[p.code] || ""]);
      });
      if (stRows.length === 0) {
        doc.setFontSize(10); doc.setTextColor(120, 110, 95);
        doc.text("No physical stock count was recorded for this day.", 14, 30);
      } else {
        autoTable(doc, {
          startY: 24,
          head: [["Code", "Product", "System C·B·P", "Sys Pcs", "Physical C·B·P", "Phys Pcs", "Diff Pcs", "Diff Value", "Remarks"]],
          body: stRows,
          theme: "grid",
          styles: { font: "helvetica", fontSize: 7.5, cellPadding: 1.4, textColor: INK, lineColor: [210, 194, 168] },
          headStyles: { fillColor: [239, 230, 214], textColor: [91, 74, 58], fontStyle: "bold", fontSize: 7.5 },
          columnStyles: { 1: { cellWidth: 55 }, 8: { cellWidth: 60 } },
          didParseCell: (d) => {
            if (d.section !== "body") return;
            const dv = String(d.row.raw[6] || "");
            // shade the whole differing row, and colour the diff columns
            if (dv.startsWith("-")) d.cell.styles.fillColor = [253, 236, 236];
            else if (dv.startsWith("+")) d.cell.styles.fillColor = [250, 244, 225];
            if (d.column.index === 6 || d.column.index === 7) {
              if (dv.startsWith("-")) d.cell.styles.textColor = RED;
              else if (dv.startsWith("+")) d.cell.styles.textColor = AMB;
            }
          },
        });
        const afterY = doc.lastAutoTable.finalY + 6;
        doc.setFont("helvetica", "bold"); doc.setFontSize(9); doc.setTextColor(...INK);
        doc.text(`Counted: ${counted}    Matched: ${matched}    Short: ${shortItems} (${inrp(shortVal)})    Excess: ${excessItems} (${inrp(excessVal)})    Net diff: ${inrp(netDiffVal)}`, 14, afterY);
      }

      // footer on every page
      const pages = doc.internal.getNumberOfPages();
      for (let i = 1; i <= pages; i++) {
        doc.setPage(i);
        const H = doc.internal.pageSize.getHeight();
        doc.setFont("helvetica", "normal"); doc.setFontSize(7.5); doc.setTextColor(150, 138, 114);
        doc.text(`An app by Jain Ankit and Co, Chartered Accountants   ·   Generated ${new Date().toLocaleString("en-IN")}`, 14, H - 6);
        doc.text(`Page ${i} of ${pages}`, W - 14, H - 6, { align: "right" });
      }

      doc.save(`Anchor_${wh.replace(/[^\w]+/g, "_")}_${date}.pdf`);
      // snapshot the figures with the stamp, so the report can be reopened and shared in-app
      const snapRows = (products || []).map((p) => {
        const cl = closingPcs(p.code), ct = counts[p.code];
        const phys = ct ? toPcs(ct.c, ct.b, ct.p, p.pcsCase, p.pcsOuter) : null;
        const cost = skuPricing(p.mrp, config.perSku[p.code] || {}, config.ourMargin).cost;
        const mv = moves[p.code] || {};
        const mvPcs = {}; MOVES.forEach((m) => { const c = mv[m.key]; mvPcs[m.key] = c ? toPcs(c.c, c.b, c.p, p.pcsCase, p.pcsOuter) : 0; });
        return { code: p.code, desc: p.desc, mrp: p.mrp, open: openPcs(p.code), mv: mvPcs, close: cl, phys, diff: phys === null ? null : phys - cl, val: cl * cost };
      }).filter((r) => r.open || r.close || Object.values(r.mv).some(Boolean));
      await kvSet(reportKey(wh, date), {
        by: myEmail, at: new Date().toISOString(),
        openCost: totals.openCost, closeCost: totals.closeCost, mvTot: totals.mvTot,
        negCount: snapRows.filter((r) => r.close < 0).length,
        diffCount: snapRows.filter((r) => r.diff !== null && r.diff !== 0).length,
        counted: snapRows.filter((r) => r.phys !== null).length,
        rows: snapRows,
      });
      setReported(true);
      setPromptReport(false);
      setDbError(null);
      toastOk(`Report for ${fmtDate(date)} generated and downloaded`);
    } catch (e) {
      setDbError("Report failed: " + (e.message || e));
    }
    setGenning(false);
  };

  // ---- rename warehouse (admin): migrates all day-keys to the new name ----
  const [renaming, setRenaming] = useState(false);
  const renameWarehouse = async () => {
    const name = prompt(`Rename warehouse "${wh}" to:`, wh);
    if (!name || name === wh) return;
    if (warehouses.includes(name)) { toastErr("A warehouse with that name already exists."); return; }
    if (!(await confirmAsync({
      title: "Rename this warehouse?",
      body: `"${wh}" becomes "${name}". All of its stock history, invoices and users move with it.`,
      confirmLabel: "Rename",
    }))) return;
    setRenaming(true);
    try {
      for (const pre of ["cad:mv:", "cad:open:", "cad:count:"]) {
        const old = await kvGetLike(pre + wh + ":%");
        if (old.length) {
          await kvUpsertMany(old.map((r) => ({ key: pre + name + r.key.slice((pre + wh).length), value: r.value })));
          await kvDeleteMany(old.map((r) => r.key));
        }
      }
      // move this warehouse's product master too
      const pm = await kvGetMany([prodKey(wh)]);
      if (pm[prodKey(wh)]) {
        await kvSet(prodKey(name), pm[prodKey(wh)]);
        await kvDeleteMany([prodKey(wh)]);
      }
      const w = warehouses.map((x) => (x === wh ? name : x));
      setWarehouses(w); kvSetBg(K_WAREHOUSES, w);
      // update user allotments
      const nu = {};
      Object.entries(usersMap).forEach(([em, u]) => {
        nu[em] = { ...u, warehouses: (u.warehouses || []).map((x) => (x === wh ? name : x)) };
      });
      saveUsers(nu);
      setWh(name);
    } catch (e) {
      setDbError("Rename failed: " + (e.message || e));
    }
    setRenaming(false);
  };

  // ---- warehouse management ----
  const addWarehouse = async () => {
    const name = prompt("New warehouse name:");
    if (!name) return;
    if (warehouses.includes(name)) { toastErr("A warehouse with that name already exists."); return; }
    const w = [...warehouses, name];
    setWarehouses(w); kvSetBg(K_WAREHOUSES, w); setWh(name);
  };

  if (session === undefined) return (
    <div style={{ padding: 40, fontFamily: "monospace", color: "#5b4a3a" }}>Checking session…</div>
  );
  if (!session) return <Login />;
  if (loading) return (
    <div style={{ padding: 40, fontFamily: "monospace", color: "#5b4a3a" }}>Loading stock data from cloud…</div>
  );
  if (!profile) return (
    <div className="wrap" style={{ display: "grid", placeItems: "center", minHeight: "100vh" }}>
      <style>{CSS}</style>
      <div className="loginbox" style={{ textAlign: "center" }}>
        <div className="title" style={{ color: "#2a2018" }}>No access</div>
        <p style={{ fontSize: 13, color: "#6b5a45" }}>
          Your account <b>{myEmail}</b> has no permissions yet.<br />Ask the administrator to add you in the Users tab.
        </p>
        <button className="save" onClick={signOut}>Sign Out</button>
      </div>
    </div>
  );
  if (!isAdmin && allowedWh.length === 0) return (
    <div className="wrap" style={{ display: "grid", placeItems: "center", minHeight: "100vh" }}>
      <style>{CSS}</style>
      <div className="loginbox" style={{ textAlign: "center" }}>
        <div className="title" style={{ color: "#2a2018" }}>No warehouse assigned</div>
        <p style={{ fontSize: 13, color: "#6b5a45" }}>Ask the administrator to allot you a warehouse.</p>
        <button className="save" onClick={signOut}>Sign Out</button>
      </div>
    </div>
  );

  // admins can preview the sales-rep app without being a rep: #rep, or the profile menu
  if (repPreview && isAdmin) return (
    <>
      <div className="previewbar">
        <span><Ic n="eye" s={13} /> Previewing the sales app as an admin — orders you place here are real</span>
        <button className="ghost2" onClick={() => { window.location.hash = ""; setRepPreview(false); }}>Exit preview</button>
      </div>
      <SalesRepMobile allowedWh={allowedWh} wh={wh} setWh={setWh} products={products} config={config} myEmail={myEmail} signOut={signOut} />
    </>
  );

  // module selection: admin gets a picker on login; non-admins go straight to ledger for now
  if (isRep) return WHOLESALE_ENABLED ? (
    <SalesRepMobile allowedWh={allowedWh} wh={wh} setWh={setWh} products={products} config={config} myEmail={myEmail} signOut={signOut} />
  ) : (
    <div className="wrap" style={{ display: "grid", placeItems: "center", minHeight: "100vh" }}>
      <style>{CSS}</style>
      <div className="loginbox" style={{ textAlign: "center" }}>
        <div className="title" style={{ color: "#2a2018" }}>Coming soon</div>
        <p style={{ fontSize: 13, color: "#6b5a45" }}>The sales app isn't live yet. Please check back shortly.</p>
        <button className="save" onClick={signOut}>Sign Out</button>
      </div>
    </div>
  );
  // Wholesale: local dev flag, or an admin on the allowlist.
  const wsAllowed = (WHOLESALE_ENABLED && (isAdmin || isViewer))
    || (isAdmin && (WS_ADMINS.includes("*") || WS_ADMINS.includes(myEmail || "")));
  const canSwitchModule = wsAllowed;
  const effectiveModule = (moduleSel === "invoicing" && wsAllowed) ? "invoicing" : "ledger";
  if (WHOLESALE_ENABLED && (isAdmin || isViewer) && !moduleSel) return <ModulePicker onPick={setModuleSel} />;
  if (effectiveModule === "invoicing") return (
    <InvoicingModule wh={wh} allowedWh={allowedWh} setWh={setWh} products={products} config={config}
      myEmail={myEmail} isAdmin={isAdmin} readOnly={isViewer} signOut={signOut} onSwitchModule={() => setModuleSel("ledger")} />
  );

  const activeMv = MOVES.find((m) => m.key === activeMove);

  const paletteGroups = [
    { name: "Go to", items: [
      ...Object.entries(TAB_TITLES)
        .filter(([k]) => (k !== "users" || isAdmin))
        .map(([k, label]) => ({ label, icon: "arrow", run: () => setTab(k) })),
      ...(wsAllowed ? [{ label: "Wholesale invoicing", icon: "invoice", run: () => setModuleSel("invoicing") }] : []),
    ] },
    { name: "Date", items: [
      { label: "Today", sub: fmtDate(todayStr()), icon: "calendar", run: () => setDate(todayStr()) },
      { label: "Previous day", sub: fmtDate(addDays(date, -1)), icon: "calendar", run: () => setDate(addDays(date, -1)) },
      { label: "Next day", sub: fmtDate(addDays(date, 1)), icon: "calendar", run: () => setDate(addDays(date, 1)) },
    ] },
    { name: "Warehouse", whenEmpty: false, items: allowedWh.map((w) => ({
      label: w, icon: "box", sub: w === wh ? "current" : "", run: () => { setWh(w); try { localStorage.setItem("cad:lastwh", w); } catch { /* ignore */ } },
    })) },
    { name: "Products", whenEmpty: false, items: (products || []).map((p) => ({
      label: p.desc, sub: p.code, icon: "search",
      run: () => { setQuery(p.code); setTab(tab === "entry" || tab === "stocktake" ? tab : "report"); },
    })) },
  ];

  const railItems = [
    { key: "ledger", icon: "box", label: "Stock ledger", on: true, onClick: () => setTab("dashboard") },
    ...(wsAllowed ? [{ key: "ws", icon: "invoice", label: "Wholesale invoicing", onClick: () => setModuleSel("invoicing") }] : []),
    ...(isAdmin ? [{ key: "users", icon: "users", label: "Users", on: tab === "users", onClick: () => setTab("users") }] : []),
    { key: "cfg", icon: "settings", label: "Configuration", on: tab === "config", onClick: () => setTab("config") },
  ];

  return (
    <div className="wrap">
      <style>{CSS}</style>
      <ToastHost /><ConfirmHost />
      <Palette open={palOpen} onClose={() => setPalOpen(false)} groups={paletteGroups} />
      <div className="shell">
      <Rail items={railItems} onSignOut={signOut} email={myEmail} role={profile?.role}
        onPreviewRep={isAdmin ? () => { window.location.hash = "rep"; setRepPreview(true); } : null} />
      <div className="main">

      {dbError && (
        <div className="dberr">
          <Ic n="warn" s={14} /> Database error: {dbError} — your last change may not be saved.
          <button className="ghost2" style={{ marginLeft: 10 }} onClick={() => window.location.reload()}>Reload</button>
        </div>
      )}

      {/* ===== fixed brand bar: identity on the left, context on the right ===== */}
      <div className="brandband">
        <div className="bb-left">
          <div className="bb-name">Anchor</div>
          <div className="bb-rule" />
          <div className="bb-firm">
            <span className="bb-firm-n">Kwality Ventures</span>
            <span className="bb-firm-s">Mondelez Distribution</span>
          </div>
        </div>
        <div className="spacer" />
        <button className="palhintbtn" onClick={() => setPalOpen(true)} title="Search anything">
          <Ic n="search" s={14} /><span className="palkbd">{isMac ? "⌘K" : "Ctrl K"}</span>
        </button>
        <SyncPill />
        <Notifications items={notifications} />
      </div>

      {shared && (
        <SharedReport wh={shared.wh} date={shared.date} snap={shared.snap}
          onClose={() => { setShared(null); if (window.location.hash) window.history.replaceState(null, "", window.location.pathname); }} />
      )}

      {/* ===== tabs ===== */}
      <div className="tabs" style={shared ? { display: "none" } : undefined}>
        <button className={tab === "dashboard" ? "tab on" : "tab"} onClick={() => setTab("dashboard")}>Dashboard</button>
        <button className={tab === "entry" ? "tab on" : "tab"} onClick={() => setTab("entry")}>Daily Entry</button>
        <button className={tab === "stocktake" ? "tab on" : "tab"} onClick={() => setTab("stocktake")}>Stock Take</button>
        <button className={tab === "report" ? "tab on" : "tab"} onClick={() => setTab("report")}>Stock Report</button>
        <button className={tab === "monthly" ? "tab on" : "tab"} onClick={() => setTab("monthly")}>Monthly</button>
        <button className={tab === "pl" ? "tab on" : "tab"} onClick={() => setTab("pl")}>P&L</button>
        <div className="spacer" />
        <div className="tabctx">
          <select className="whsel" value={wh} title="Warehouse"
            onChange={(e) => { setWh(e.target.value); try { localStorage.setItem("cad:lastwh", e.target.value); } catch { /* ignore */ } e.target.blur(); }}
            onKeyDown={(e) => { if (e.altKey || e.metaKey || e.ctrlKey) e.preventDefault(); }}>
            {allowedWh.map((w) => <option key={w}>{w}</option>)}
          </select>
          {date !== todayStr() && <button className="ghost" onClick={() => setDate(todayStr())}>Today</button>}
          <div className="dategroup">
            <button className="ghost icon" onClick={() => setDate(addDays(date, -1))} title="Previous day">‹</button>
            <label className="datechip" title="Pick a date"
              onClick={() => { try { dateRef.current.showPicker(); } catch { dateRef.current.focus(); } }}>
              {["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"][new Date(date + "T00:00:00").getDay()]}, {fmtDate(date)}
              <input ref={dateRef} type="date" value={date} onChange={(e) => setDate(e.target.value)} className="dateinput" tabIndex={-1} />
            </label>
            <button className="ghost icon" onClick={() => setDate(addDays(date, +1))} title="Next day">›</button>
          </div>
          <button className="ghost2 icon" onClick={exportAll} title="Download all tabs as one Excel file"><Ic n="download" s={14} /></button>
          {(tab === "entry" || tab === "stocktake") && (
            isViewer
              ? <span className="lockpill"><Ic n="eye" s={13} /> View only</span>
              : <DayControl locked={locked} reported={reported} saving={saving} genning={genning}
                  blocked={prevBlocked} isAdmin={isAdmin} onSave={save} onReport={generateReport} onReopen={reopenDay} />
          )}
        </div>
      </div>

      {!shared && prevBlocked && (tab === "entry" || tab === "stocktake") && (
        <div className="blockbar">
          <span><Ic n="warn" s={14} /> The daily report for <b>{fmtDate(prevDate)}</b> hasn't been generated yet. Generate it before working on {fmtDate(date)}.</span>
          <button className="ghost2" onClick={() => setDate(prevDate)}>Go to {fmtDate(prevDate)} →</button>
        </div>
      )}
      {!shared && promptReport && locked && !reported && (tab === "entry" || tab === "stocktake") && (
        <div className="promptbar">
          <span>✓ Day saved & locked. Generate the daily PDF report to complete the day.</span>
          <button className="save" onClick={generateReport} disabled={genning}>{genning ? "Generating…" : <><Ic n="file" s={14} /> Generate report</>}</button>
        </div>
      )}

      {/* ===== dashboard ===== */}
      {!shared && tab === "dashboard" && (() => {
        const consolidated = dashWh === "ALL";
        const sum = (f) => (dash || []).reduce((a, x) => a + x[f], 0);
        const mvSum = (k) => (dash || []).reduce((a, x) => a + x.mvTot[k], 0);
        const mergeTop = (f, key) => (dash || []).flatMap((x) => x[f].map((t) => ({ ...t, w: x.w }))).sort((a, b) => b[key] - a[key]).slice(0, 5);
        const topOut = mergeTop("topOut", "out"), topVal = mergeTop("topVal", "val");
        return (
          <div className="report">
            <div className="toolbar" style={{ paddingBottom: 4 }}>
              <div className="ptitle" style={{ margin: 0, fontSize: 13, color: "#2a2018", fontWeight: 600 }}>
                {consolidated ? "All Warehouses · Consolidated" : dashWh} — {fmtDate(date)}
              </div>
              <div className="spacer" />
              {allowedWh.length > 1 && (
                <select value={dashWh} onChange={(e) => setDashWh(e.target.value)}
                  style={{ padding: "7px 10px", borderRadius: 7, border: "1px solid #d2c2a8", background: "#fff", fontSize: 13 }}>
                  <option value="ALL">All warehouses (consolidated)</option>
                  {allowedWh.map((w) => <option key={w} value={w}>{w}</option>)}
                </select>
              )}
            </div>
            {!dash ? (
              <div className="hero">
                {[0, 1, 2].map((i) => <div className="hcard" key={i}><div className="hl">Loading…</div><div className="hv sm dim">—</div></div>)}
              </div>
            ) : (() => {
              const closeCost = sum("costVal"), openCost = sum("openCost");
              const delta = closeCost - openCost;
              const pct = openCost ? (delta / openCost) * 100 : 0;
              const soldPcs = mvSum("out") + mvSum("whole") + mvSum("retail");
              const negAll = (dash || []).flatMap((x) => (x.negList || []).map((t) => ({ ...t, w: x.w })))
                .sort((a, b) => a.cl - b.cl).slice(0, 6);
              const moveParts = MOVES.filter((m) => mvSum(m.key) > 0).map((m) => ({ label: m.label, v: mvSum(m.key), color: m.color }));
              return (
              <>
                <div className="hero">
                  <div className="hcard primary">
                    <div className="hl"><Ic n="box" s={13} /> Closing stock value <span className="dim">at cost, ex-GST</span></div>
                    <div className="hv">{inr(closeCost)}
                      <span className={"delta " + (Math.abs(pct) < 0.01 ? "flat" : delta > 0 ? "up" : "dn")}>
                        {Math.abs(pct) < 0.01 ? "no change" : `${delta > 0 ? "▲" : "▼"} ${Math.abs(pct).toFixed(1)}%`}
                      </span>
                    </div>
                    <div className="hsub">Opened at {inr(openCost)} · {inr(sum("closeVal"))} at MRP</div>
                  </div>
                  <div className="hcard">
                    <div className="hl"><Ic n="rupee" s={13} /> Sold today</div>
                    <div className="hv sm">{inr(sum("soldMrp"))}</div>
                    <div className="hsub">{soldPcs.toLocaleString("en-IN")} pcs · cost {inr(sum("soldCost"))}</div>
                  </div>
                  <div className={"hcard" + (sum("neg") > 0 ? " clickable" : "")}
                    onClick={() => { if (sum("neg") > 0) { setTab("entry"); setOnlyNeg(true); setShowZero(true); } }}>
                    <div className="hl"><Ic n="warn" s={13} /> Needs attention</div>
                    <div className="hv sm" style={{ color: sum("neg") > 0 ? "var(--bad)" : "var(--ok)" }}>
                      {sum("neg")} <span style={{ fontSize: 14, fontWeight: 400, color: "var(--ink-4)" }}>negative</span>
                    </div>
                    <div className="hsub">{sum("withStock")} of {sum("total")} SKUs carry stock{sum("neg") > 0 ? " · click to fix" : ""}</div>
                  </div>
                </div>

                <div className="dashgrid" style={{ gridTemplateColumns: "minmax(0,2fr) minmax(0,1fr)" }}>
                  <div className="panelbox">
                    <div className="pbhead">
                      Movement trend <span className="sub">{consolidated ? "all warehouses" : dashWh}</span>
                      <div className="seg">
                        {[7, 14, 30].map((d) => (
                          <button key={d} className={trendDays === d ? "on" : ""} onClick={() => setTrendDays(d)}>{d}d</button>
                        ))}
                      </div>
                    </div>
                    <div className="pbbody">
                      {!trend ? <div className="chartempty">Loading…</div>
                        : <TrendChart series={trend} active={date} onPick={(d) => setDate(d)} />}
                    </div>
                  </div>

                  <div className="panelbox">
                    <div className="pbhead">Today's movement <span className="sub">by type</span></div>
                    <div className="pbbody">
                      {moveParts.length === 0
                        ? <div className="chartempty">Nothing moved today.</div>
                        : <Donut parts={moveParts} />}
                    </div>
                  </div>
                </div>

                <div className="dashgrid">
                  <div className="panelbox">
                    <div className="pbhead">Top movers <span className="sub">today, by pieces</span></div>
                    <div className="pbbody">
                      <BarList
                        rows={mergeTop("topOut", "sold").map((t) => ({ label: t.desc, sub: consolidated ? t.w : null, v: t.sold, code: t.code }))}
                        fmt={(v) => `${v.toLocaleString("en-IN")} pcs`}
                        onPick={(r) => { setQuery(r.code); setTab("report"); }} />
                    </div>
                  </div>

                  <div className="panelbox">
                    <div className="pbhead">Biggest holdings <span className="sub">at MRP</span></div>
                    <div className="pbbody">
                      <BarList
                        rows={mergeTop("topVal", "val").map((t) => ({ label: t.desc, sub: consolidated ? t.w : null, v: t.val, code: t.code }))}
                        fmt={(v) => inr(v)}
                        onPick={(r) => { setQuery(r.code); setTab("report"); }} />
                    </div>
                  </div>

                  {negAll.length > 0 && (
                    <div className="panelbox">
                      <div className="pbhead" style={{ color: "var(--bad)" }}><Ic n="warn" s={14} /> Negative stock <span className="sub">{sum("neg")} items</span></div>
                      <div className="pbbody">
                        <BarList tone="bad"
                          rows={negAll.map((t) => ({ label: t.desc, sub: consolidated ? t.w : null, v: t.cl, code: t.code }))}
                          fmt={(v) => `${v} pcs`}
                          onPick={(r) => { setQuery(r.code); setTab("entry"); setShowZero(true); }} />
                      </div>
                    </div>
                  )}

                  {consolidated && dash.length > 1 && (
                    <div className="panelbox">
                      <div className="pbhead">By warehouse <span className="sub">closing value at cost</span></div>
                      <div className="pbbody">
                        <BarList
                          rows={dash.map((x) => ({ label: x.w, sub: `${x.mvTot.in} in / ${x.mvTot.out + x.mvTot.whole + x.mvTot.retail} out`, v: x.costVal, w: x.w }))}
                          fmt={(v) => inr(v)}
                          onPick={(r) => setDashWh(r.w)} />
                      </div>
                    </div>
                  )}
                </div>
              </>
              );
            })()}
          </div>
        );
      })()}

      {/* ===== monthly report ===== */}
      {!shared && tab === "monthly" && (
        <div className="report">
          <div className="toolbar" style={{ paddingBottom: 4 }}>
            <div className="ptitle" style={{ margin: 0, fontSize: 13, color: "#2a2018", fontWeight: 600 }}>
              Monthly Movement — {wh}
            </div>
            <div className="spacer" />
            <input className="search" style={{ flex: "0 1 260px" }} placeholder="Search product or code…" value={query} onChange={(e) => setQuery(e.target.value)} />
            <input type="month" value={month} onChange={(e) => setMonth(e.target.value)}
              style={{ padding: "7px 10px", borderRadius: 7, border: "1px solid #d2c2a8", background: "#fff", fontSize: 13 }} />
          </div>
          {!monthly ? <div className="hint">Loading month…</div> : (() => {
            const ps = products || [];
            const ql = query.trim().toLowerCase();
            const rowsM = ps.map((p) => {
              const oCBP = monthly.baseOpen[p.code] || { ...ZERO };
              const s = monthly.sums[p.code] || {};
              // net and closing computed per unit (Case/Box/Pcs), no re-bundling
              const netCBP = { ...ZERO };
              MOVES.forEach((m) => { const c = s[m.key]; if (c) { netCBP.c += m.sign * c.c; netCBP.b += m.sign * c.b; netCBP.p += m.sign * c.p; } });
              const clCBP = { c: oCBP.c + netCBP.c, b: oCBP.b + netCBP.b, p: oCBP.p + netCBP.p };
              const o = cbpPcs(oCBP, p), net = cbpPcs(netCBP, p), cl = cbpPcs(clCBP, p);
              const movedAny = MOVES.some((m) => s[m.key] && (s[m.key].c || s[m.key].b || s[m.key].p));
              return { p, oCBP, s, netCBP, clCBP, o, net, cl, movedAny };
            }).filter((r) => r.oCBP.c || r.oCBP.b || r.oCBP.p || r.movedAny)
              .filter((r) => mrpMatch(r.p.mrp))
              .filter((r) => !ql || r.p.desc.toLowerCase().includes(ql) || r.p.code.toLowerCase().includes(ql));
            const tot = (f) => rowsM.reduce((a, r) => a + (r.s[f] ? toPcs(r.s[f].c, r.s[f].b, r.s[f].p, r.p.pcsCase, r.p.pcsOuter) : 0), 0);
            return (
              <>
                <div className="hint" style={{ paddingTop: 6 }}>
                  Opening as on {monthly.baseDate ? fmtDate(monthly.baseDate) : "—"} · {monthly.days} day(s) with saved entries this month · showing products with stock or movement.
                </div>
                <div className="gridwrap" style={openMrpCol ? { minHeight: 460 } : undefined}>
                  {openMrpCol && <div className="hfback" onClick={() => setOpenMrpCol(null)} />}
                  <table className="grid">
                    <thead>
                      <tr>
                        <th className="stick code">Code</th>
                        <th className="stick desc">Product</th>
                        <MrpFilterTh />
                        <th className="grp">Opening<br /><span>C · B · P</span></th>
                        <th className="num">Opening Pcs</th>
                        {MOVES.map((m) => <th key={m.key} className="num" style={{ color: m.color }}>{m.label}</th>)}
                        <th className="num">Net Pcs</th>
                        <th className="grp closing">Closing C·B·P</th>
                        <th className="num closing">Closing Pcs</th>
                        <th className="num">Stock Value<br /><span>Cost ex-GST</span></th>
                      </tr>
                    </thead>
                    <tbody>
                      {rowsM.map(({ p, oCBP, s, net, cl, clCBP }) => {
                        const cd = borrow(clCBP, p), od = borrow(oCBP, p);
                        const cost = skuPricing(p.mrp, config.perSku[p.code] || {}, config.ourMargin).cost;
                        return (
                          <tr key={p.code} className={cl < 0 ? "rneg" : ""}>
                            <td className="stick code mono">{p.code}</td>
                            <td className="stick desc">{p.desc}</td>
                            <td className="num dim">{p.mrp}</td>
                            <td className="cbp">{od.c}·{od.b}·{od.p}</td>
                            <td className="num dim">{cbpPcs(od, p)}</td>
                            {MOVES.map((m) => { const c = s[m.key]; const t = c ? toPcs(c.c, c.b, c.p, p.pcsCase, p.pcsOuter) : 0; return <td key={m.key} className="num dim">{t || ""}</td>; })}
                            <td className={"num " + (net < 0 ? "negtxt" : net > 0 ? "oktxt" : "dim")}>{net !== 0 ? (net > 0 ? "+" : "") + net : ""}</td>
                            <td className={"cbp closing" + (cl < 0 ? " negtxt" : "")}>{cd.c}·{cd.b}·{cd.p}</td>
                            <td className={"num closing" + (cl < 0 ? " negtxt" : "")}>{cl}</td>
                            <td className="num">{inr(cl * cost)}</td>
                          </tr>
                        );
                      })}
                    </tbody>
                    <tfoot>
                      {(() => {
                        const t = { open: 0, net: 0, cl: 0, val: 0 };
                        rowsM.forEach((r) => {
                          const cost = skuPricing(r.p.mrp, config.perSku[r.p.code] || {}, config.ourMargin).cost;
                          t.open += r.o; t.net += r.net; t.cl += r.cl; t.val += r.cl * cost;
                        });
                        return (
                          <tr className="trow">
                            <td className="stick code">TOTAL</td>
                            <td className="stick desc">{rowsM.length} products</td>
                            <td></td>
                            <td></td>
                            <td className="num">{t.open}</td>
                            {MOVES.map((m) => <td key={m.key} className="num" style={{ color: m.color }}>{tot(m.key) || ""}</td>)}
                            <td className={"num " + (t.net < 0 ? "negtxt" : t.net > 0 ? "oktxt" : "")}>{t.net !== 0 ? (t.net > 0 ? "+" : "") + t.net : ""}</td>
                            <td></td>
                            <td className="num">{t.cl}</td>
                            <td className="num">{inr(t.val)}</td>
                          </tr>
                        );
                      })()}
                    </tfoot>
                  </table>
                </div>
                <div className="footbar">
                  <div><b>{rowsM.length}</b> products with stock/movement</div>
                  <div className="ftot">
                    {MOVES.map((m) => <span key={m.key} style={{ color: m.color }}>{m.label}: <b>{tot(m.key)}</b> pcs</span>)}
                  </div>
                </div>
              </>
            );
          })()}
        </div>
      )}

      {/* ===== P&L statement ===== */}
      {!shared && tab === "pl" && (
        <div className="report">
          <div className="toolbar" style={{ paddingBottom: 4 }}>
            <div className="ptitle" style={{ margin: 0, fontSize: 13, color: "#2a2018", fontWeight: 600 }}>
              P&L — {wh} · {plMode === "day" ? fmtDate(date) : plMonth}
            </div>
            <div className="spacer" />
            <div className="movepick">
              <button className={plMode === "day" ? "mp on" : "mp"} style={plMode === "day" ? { background: "#6b1f24", borderColor: "#6b1f24" } : { color: "#6b1f24", borderColor: "#6b1f24" }} onClick={() => setPlMode("day")}>Day</button>
              <button className={plMode === "month" ? "mp on" : "mp"} style={plMode === "month" ? { background: "#6b1f24", borderColor: "#6b1f24" } : { color: "#6b1f24", borderColor: "#6b1f24" }} onClick={() => setPlMode("month")}>Month</button>
            </div>
            {plMode === "day" && (
              <input type="date" value={date} onChange={(e) => setDate(e.target.value)}
                style={{ padding: "7px 10px", borderRadius: 7, border: "1px solid #d2c2a8", background: "#fff", fontSize: 13 }} />
            )}
            {plMode === "month" && (
              <input type="month" value={plMonth} onChange={(e) => setPlMonth(e.target.value)}
                style={{ padding: "7px 10px", borderRadius: 7, border: "1px solid #d2c2a8", background: "#fff", fontSize: 13 }} />
            )}
          </div>
          {plMode === "month" && !plSums ? <div className="hint">Loading month…</div> : (() => {
            // qty sold per product: day mode reads today's loaded movements; month mode uses aggregated sums
            const qty = (p) => {
              if (plMode === "day") {
                const mv = moves[p.code] || {};
                const t = (k) => { const c = mv[k]; return c ? toPcs(c.c, c.b, c.p, p.pcsCase, p.pcsOuter) : 0; };
                return { r: t("out"), w: t("whole") };
              }
              const s = plSums[p.code] || {};
              return { r: s.out || 0, w: s.whole || 0 };
            };
            const rowsP = (products || []).map((p) => {
              const q = qty(p);
              if (!q.r && !q.w) return null;
              const pr = skuPricing(p.mrp, config.perSku[p.code] || {}, config.ourMargin);
              return {
                p, qR: q.r, qW: q.w, pr,
                revR: q.r * pr.retailNet, revW: q.w * pr.wsNet,
                costR: q.r * pr.cost, costW: q.w * pr.cost,
                profR: q.r * pr.profitR, profW: q.w * pr.profitW,
              };
            }).filter(Boolean).filter((r) => mrpMatch(r.p.mrp)).filter((r) => {
              const ql = query.trim().toLowerCase();
              return !ql || r.p.desc.toLowerCase().includes(ql) || r.p.code.toLowerCase().includes(ql);
            });
            const T = rowsP.reduce((a, r) => ({
              qR: a.qR + r.qR, qW: a.qW + r.qW, revR: a.revR + r.revR, revW: a.revW + r.revW,
              costR: a.costR + r.costR, costW: a.costW + r.costW,
              profR: a.profR + r.profR, profW: a.profW + r.profW,
            }), { qR: 0, qW: 0, revR: 0, revW: 0, costR: 0, costW: 0, profR: 0, profW: 0 });
            return (
              <>
                <div className="rcards">
                  <div className="rcard"><div className="rl">Retail Sales (Stock Out)</div><div className="rv sm" style={{ fontSize: 17 }}>{inr(T.revR)}<span className="rsub"> · {T.qR} pcs</span></div></div>
                  <div className="rcard"><div className="rl">Retail Cost</div><div className="rv sm" style={{ fontSize: 17 }}>{inr(T.costR)}</div></div>
                  <div className="rcard"><div className="rl">Retail Profit</div><div className="rv sm" style={{ fontSize: 17, color: "#1b7f4d" }}>{inr(T.profR)}</div></div>
                  <div className="rcard"><div className="rl">Wholesale Sales</div><div className="rv sm" style={{ fontSize: 17 }}>{inr(T.revW)}<span className="rsub"> · {T.qW} pcs</span></div></div>
                  <div className="rcard"><div className="rl">Wholesale Cost</div><div className="rv sm" style={{ fontSize: 17 }}>{inr(T.costW)}</div></div>
                  <div className="rcard"><div className="rl">Wholesale Profit</div><div className="rv sm" style={{ fontSize: 17, color: T.profW < 0 ? "#b3261e" : "#1b7f4d" }}>{inr(T.profW)}</div></div>
                  <div className="rcard"><div className="rl">Total Profit</div><div className="rv" style={{ color: T.profR + T.profW < 0 ? "#b3261e" : "#1b7f4d" }}>{inr(T.profR + T.profW)}</div></div>
                </div>
                <div className="toolbar" style={{ paddingTop: 0 }}>
                  <input className="search" placeholder="Search product or code…" value={query} onChange={(e) => setQuery(e.target.value)} />
                </div>
                <div className="hint" style={{ paddingTop: 0 }}>
                  Sales Value, Cost Value and Profit are all <b>ex-GST</b> (Sales − Cost = Profit exactly). Rate columns show the billing rate incl GST.
                  Edit/Cancel and Retail Extra are not counted. Showing only items sold.
                </div>
                <div className="gridwrap" style={openMrpCol ? { minHeight: 460 } : undefined}>
                  {openMrpCol && <div className="hfback" onClick={() => setOpenMrpCol(null)} />}
                  <table className="grid">
                    <thead>
                      <tr>
                        <th className="stick code">Code</th>
                        <th className="stick desc">Product</th>
                        <MrpFilterTh />
                        <th className="num" style={{ color: "#b3261e" }}>Retail Qty</th>
                        <th className="num">Rate</th>
                        <th className="num">Sales Value</th>
                        <th className="num">Cost Value</th>
                        <th className="num">Profit/Pc</th>
                        <th className="num closing">Retail Profit</th>
                        <th className="num" style={{ color: "#8a5a00" }}>WS Qty</th>
                        <th className="num">Rate</th>
                        <th className="num">Sales Value</th>
                        <th className="num">Cost Value</th>
                        <th className="num">Profit/Pc</th>
                        <th className="num closing">WS Profit</th>
                        <th className="num">Total Profit</th>
                      </tr>
                    </thead>
                    <tbody>
                      {rowsP.map((r) => (
                        <tr key={r.p.code}>
                          <td className="stick code mono">{r.p.code}</td>
                          <td className="stick desc">{r.p.desc}</td>
                          <td className="num dim">{r.p.mrp}</td>
                          <td className="num">{r.qR || ""}</td>
                          <td className="num dim">{r.qR ? r.pr.retail.toFixed(2) : ""}</td>
                          <td className="num">{r.qR ? inr(r.revR) : ""}</td>
                          <td className="num dim">{r.qR ? inr(r.costR) : ""}</td>
                          <td className="num dim">{r.qR ? r.pr.profitR.toFixed(2) : ""}</td>
                          <td className="num closing">{r.qR ? inr(r.profR) : ""}</td>
                          <td className="num">{r.qW || ""}</td>
                          <td className="num dim">{r.qW ? r.pr.ws.toFixed(2) : ""}</td>
                          <td className="num">{r.qW ? inr(r.revW) : ""}</td>
                          <td className="num dim">{r.qW ? inr(r.costW) : ""}</td>
                          <td className="num dim">{r.qW ? r.pr.profitW.toFixed(2) : ""}</td>
                          <td className="num closing">{r.qW ? inr(r.profW) : ""}</td>
                          <td className="num"><b>{inr(r.profR + r.profW)}</b></td>
                        </tr>
                      ))}
                    </tbody>
                    <tfoot>
                      <tr className="trow">
                        <td className="stick code">TOTAL</td>
                        <td className="stick desc">{rowsP.length} items sold</td>
                        <td></td>
                        <td className="num">{T.qR}</td>
                        <td></td>
                        <td className="num">{inr(T.revR)}</td>
                        <td className="num">{inr(T.costR)}</td>
                        <td></td>
                        <td className="num">{inr(T.profR)}</td>
                        <td className="num">{T.qW}</td>
                        <td></td>
                        <td className="num">{inr(T.revW)}</td>
                        <td className="num">{inr(T.costW)}</td>
                        <td></td>
                        <td className="num">{inr(T.profW)}</td>
                        <td className="num">{inr(T.profR + T.profW)}</td>
                      </tr>
                    </tfoot>
                  </table>
                </div>
              </>
            );
          })()}
        </div>
      )}

      {/* ===== entry ===== */}
      {!shared && tab === "entry" && (
        <>
          <div className="toolbar">
            <input className="search" placeholder="Search product or code…" value={query} onChange={(e) => setQuery(e.target.value)} />
            <div className="movepick">
              {MOVES.map((m) => (
                <button key={m.key}
                  className={activeMove === m.key ? "mp on" : "mp"}
                  style={activeMove === m.key ? { background: m.color, borderColor: m.color } : { color: m.color, borderColor: m.color }}
                  onClick={() => setActiveMove(m.key)}>
                  {m.label}
                </button>
              ))}
            </div>
            <label className="zt">
              <input type="checkbox" checked={showZero} onChange={(e) => setShowZero(e.target.checked)} />
              show all
            </label>
            {(() => {
              const bad = (products || []).filter((p) => closingPcs(p.code) < 0);
              if (!bad.length) return null;
              return (
                <button className={"guard bad" + (onlyNeg ? " on" : "")} title="Show only the lines that close negative"
                  onClick={() => { setOnlyNeg((v) => !v); setShowZero(true); }}>
                  <Ic n="warn" s={13} /> {bad.length} {bad.length === 1 ? "item closes" : "items close"} negative
                  {onlyNeg && <span className="gx">· showing only these</span>}
                </button>
              );
            })()}
          </div>

          <div className="hint">
            {(products || []).length === 0
              ? <b>No products in {wh} yet — go to Configuration → ⬆ Upload Opening Stock to load this warehouse's sheet.</b>
              : <>Type into <b style={{ color: activeMv.color }}>{activeMv.label}</b> — columns are <b>Case · Box · Pcs</b>.
                Start with <b>=</b> to add up as you count (<b>=12+8+5</b>), or type <b>2c3b</b> to fill a whole row.
                Closing carries to tomorrow's opening automatically.</>}
          </div>

          <EntryCards rows={rows} move={activeMv} moves={moves} openCBP={openCBP} closingCBP={closingCBP}
            closingPcs={closingPcs} openPcs={openPcs} setCell={setCell} setCellTriple={setCellTriple} canEdit={canEdit} />

          <div className="gridwrap entrytable" style={{ ...zoneTints(activeMv.color), ...(openMrpCol ? { minHeight: 460 } : {}) }}>
            {openMrpCol && <div className="hfback" onClick={() => setOpenMrpCol(null)} />}
            <table className="grid">
              <thead>
                <tr className="grouphead">
                  <th className="stick code zblank" />
                  <th className="stick desc zblank" />
                  <th className="zblank" />
                  <th className="zopen zedge" colSpan={2}>Opening</th>
                  <th className="zmove zedge" colSpan={4}>{activeMv.label}</th>
                  <th className="zclose zedge" colSpan={2}>Closing</th>
                  <th className="zblank" />
                </tr>
                <tr className="subhead">
                  <th className="stick code">Code</th>
                  <th className="stick desc">Product</th>
                  <MrpFilterTh />
                  <th className="grp zopen zedge"><span>C · B · P</span></th>
                  <th className="num zopen"><span>Pcs</span></th>
                  <th className="grp zmove zedge"><span>Case</span></th>
                  <th className="grp zmove"><span>Box</span></th>
                  <th className="grp zmove"><span>Pcs</span></th>
                  <th className="num zmove"><span>Total</span></th>
                  <th className="grp zclose zedge"><span>C · B · P</span></th>
                  <th className="num zclose"><span>Pcs</span></th>
                  <th className="num"><span>Value</span></th>
                </tr>
              </thead>
              <tbody>
                {rows.map((p) => {
                  const od = openCBP(p.code);
                  const o = openPcs(p.code);
                  const cd = closingCBP(p.code);
                  const cl = closingPcs(p.code);
                  const cell = (moves[p.code] && moves[p.code][activeMove]) || { c: 0, b: 0, p: 0 };
                  const neg = cl < 0;
                  return (
                    <tr key={p.code} className={neg ? "rneg" : ""}>
                      <td className="stick code mono">{p.code}</td>
                      <td className="stick desc">{p.desc}</td>
                      <td className="num dim">{p.mrp}</td>
                      <td className="cbp zopen zedge">{od.c}·{od.b}·{od.p}</td>
                      <td className="num dim zopen">{o}</td>
                      <td className="inp zmove zedge"><NumCell value={cell.c} accent={activeMv.color} disabled={!canEdit} onChange={(v) => setCell(p.code, activeMove, "c", v)} onTriple={(t) => setCellTriple(p.code, activeMove, t)} /></td>
                      <td className="inp zmove"><NumCell value={cell.b} accent={activeMv.color} disabled={!canEdit} onChange={(v) => setCell(p.code, activeMove, "b", v)} /></td>
                      <td className="inp zmove"><NumCell value={cell.p} accent={activeMv.color} disabled={!canEdit} onChange={(v) => setCell(p.code, activeMove, "p", v)} /></td>
                      <td className="num zmove" style={{ color: activeMv.color, fontWeight: 600 }}>{toPcs(cell.c, cell.b, cell.p, p.pcsCase, p.pcsOuter) || ""}</td>
                      <td className={"cbp zclose zedge" + (neg ? " negtxt" : "")}>{cd.c}·{cd.b}·{cd.p}</td>
                      <td className={"num zclose" + (neg ? " negtxt" : "")}>{cl}</td>
                      <td className="num">{inr(cl * p.mrp)}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className="footbar">
            <div>Showing <b>{rows.length}</b> / {(products || []).length} products</div>
            <div className="ftot">
              {MOVES.map((m) => (
                <span key={m.key} style={{ color: m.color }}>{m.label}: <b>{totals.mvTot[m.key]}</b> pcs</span>
              ))}
            </div>
            <div>Opening <b>{inr(totals.openVal)}</b> → Closing <b>{inr(totals.closeVal)}</b></div>
          </div>
        </>
      )}

      {/* ===== stock take ===== */}
      {!shared && tab === "stocktake" && (
        <>
          <div className="rcards">
            <div className="rcard"><div className="rl">Counted</div><div className="rv">{stTotals.counted}<span className="rsub"> / {(products || []).length}</span></div></div>
            <div className="rcard"><div className="rl">Matched</div><div className="rv" style={{ color: "#1b7f4d" }}>{stTotals.matched}</div></div>
            <div className="rcard"><div className="rl">Short</div><div className="rv" style={{ color: "#b3261e" }}>{stTotals.short}<span className="rsub"> items · {stTotals.shortPcs} pcs</span></div></div>
            <div className="rcard"><div className="rl">Excess</div><div className="rv" style={{ color: "#8a5a00" }}>{stTotals.excess}<span className="rsub"> items · {stTotals.excessPcs} pcs</span></div></div>
            <div className="rcard"><div className="rl">Net Diff Value (MRP)</div><div className="rv" style={{ color: stTotals.diffVal < 0 ? "#b3261e" : stTotals.diffVal > 0 ? "#8a5a00" : "#1b7f4d" }}>{inr(stTotals.diffVal)}</div></div>
          </div>

          <div className="toolbar">
            <input className="search" placeholder="Search product or code…" value={query} onChange={(e) => setQuery(e.target.value)} />
            <label className="zt">
              <input type="checkbox" checked={onlyDiff} onChange={(e) => setOnlyDiff(e.target.checked)} />
              only differences
            </label>
          </div>

          <div className="hint">
            Enter the <b>physical count</b> as Case · Box · Pcs after counting the warehouse — start with <b>=</b> to add lots as you go (<b>=12+8+5</b>). Diff = Physical − System Closing
            (closing includes all of today's In/Out/Wholesale/Retail/Edit). Untouched rows are treated as <b>not counted</b> — use ⟲ to un-count a row.
          </div>

          <div className="gridwrap" style={{ ...zoneTints("#0a6e7a"), ...(openMrpCol ? { minHeight: 460 } : {}) }}>
            {openMrpCol && <div className="hfback" onClick={() => setOpenMrpCol(null)} />}
            <table className="grid">
              <thead>
                <tr className="grouphead">
                  <th className="stick code zblank" />
                  <th className="stick desc zblank" />
                  <th className="zblank" />
                  <th className="zclose zedge" colSpan={2}>System closing</th>
                  <th className="zmove zedge" colSpan={4}>Physical count</th>
                  <th className="zdiff zedge" colSpan={3}>Difference</th>
                  <th className="zblank" />
                </tr>
                <tr className="subhead">
                  <th className="stick code">Code</th>
                  <th className="stick desc">Product</th>
                  <MrpFilterTh />
                  <th className="grp zclose zedge"><span>C · B · P</span></th>
                  <th className="num zclose"><span>Pcs</span></th>
                  <th className="grp zmove zedge"><span>Case</span></th>
                  <th className="grp zmove"><span>Box</span></th>
                  <th className="grp zmove"><span>Pcs</span></th>
                  <th className="num zmove"><span>Total Pcs</span></th>
                  <th className="num zdiff zedge"><span>Pcs</span></th>
                  <th className="grp zdiff"><span>C · B · P</span></th>
                  <th className="num zdiff"><span>Value</span></th>
                  <th className="rmkhead">Remarks</th>
                  <th></th>
                </tr>
              </thead>
              <tbody>
                {rows.map((p) => {
                  const cd = closingCBP(p.code);
                  const cl = closingPcs(p.code);
                  const ct = counts[p.code];
                  const phys = ct ? toPcs(ct.c, ct.b, ct.p, p.pcsCase, p.pcsOuter) : null;
                  const d = ct ? phys - cl : null;
                  if (onlyDiff && (d === null || d === 0)) return null;
                  // diff per-unit: physical C·B·P minus system closing C·B·P
                  const dd = ct ? { c: ct.c - cd.c, b: ct.b - cd.b, p: ct.p - cd.p } : null;
                  const cls = d === null ? "" : d === 0 ? "rok" : d < 0 ? "rneg" : "rexc";
                  return (
                    <tr key={p.code} className={cls}>
                      <td className="stick code mono">{p.code}</td>
                      <td className="stick desc">{p.desc}</td>
                      <td className="num dim">{p.mrp}</td>
                      <td className="cbp zclose zedge">{cd.c}·{cd.b}·{cd.p}</td>
                      <td className="num zclose">{cl}</td>
                      <td className="inp zmove zedge"><NumCell value={ct ? ct.c : 0} accent="#0a6e7a" disabled={!canEdit} onChange={(v) => setCount(p.code, "c", v)} onTriple={(t) => setCountTriple(p.code, t)} /></td>
                      <td className="inp zmove"><NumCell value={ct ? ct.b : 0} accent="#0a6e7a" disabled={!canEdit} onChange={(v) => setCount(p.code, "b", v)} /></td>
                      <td className="inp zmove"><NumCell value={ct ? ct.p : 0} accent="#0a6e7a" disabled={!canEdit} onChange={(v) => setCount(p.code, "p", v)} /></td>
                      <td className="num zmove" style={{ fontWeight: ct ? 600 : 400 }}>{ct ? phys : "–"}</td>
                      <td className={"num zdiff zedge " + (d === null ? "dim" : d < 0 ? "negtxt" : d > 0 ? "exctxt" : "oktxt")}>
                        {d === null ? "not counted" : d === 0 ? "✓ 0" : (d > 0 ? "+" : "") + d}
                      </td>
                      <td className="cbp zdiff">{ct && d !== 0 ? `${dd.c}·${dd.b}·${dd.p}` : ""}</td>
                      <td className={"num zdiff " + (d ? (d < 0 ? "negtxt" : "exctxt") : "dim")}>{ct && d !== 0 ? inr(d * p.mrp) : ""}</td>
                      <td className="rmkcell">
                        <textarea className="rmk" rows={1} value={remarks[p.code] || ""} disabled={!canEdit}
                          placeholder={canEdit ? "reason…" : ""}
                          onChange={(e) => { setRemark(p.code, e.target.value); e.target.style.height = "auto"; e.target.style.height = e.target.scrollHeight + "px"; }}
                          ref={(el) => { if (el) { el.style.height = "auto"; el.style.height = el.scrollHeight + "px"; } }} />
                      </td>
                      <td className="inp">{ct && canEdit && <button className="unct" title="Clear count (mark not counted)" onClick={() => clearCount(p.code)}>⟲</button>}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className="footbar">
            <div>Showing <b>{rows.length}</b> / {(products || []).length} products</div>
            <div className="ftot">
              <span style={{ color: "#1b7f4d" }}>Matched: <b>{stTotals.matched}</b></span>
              <span style={{ color: "#b3261e" }}>Short: <b>{stTotals.shortPcs}</b> pcs</span>
              <span style={{ color: "#8a5a00" }}>Excess: <b>{stTotals.excessPcs}</b> pcs</span>
            </div>
            <div>Net diff <b style={{ color: stTotals.diffVal < 0 ? "#b3261e" : "#2a2018" }}>{inr(stTotals.diffVal)}</b> at MRP</div>
          </div>
        </>
      )}

      {/* ===== users (admin) ===== */}
      {!shared && tab === "users" && isAdmin && (
        <UsersPanel usersMap={usersMap} saveUsers={saveUsers} warehouses={warehouses} myEmail={myEmail} />
      )}

      {/* ===== configuration ===== */}
      {!shared && tab === "config" && (
        <>
          {isAdmin && (
            <div className="whbar">
              <div className="whbar-l">
                <Ic n="box" s={15} />
                <div>
                  <div className="whbar-n">{wh}</div>
                  <div className="whbar-s">{(products || []).length} products · {allowedWh.length} warehouse{allowedWh.length > 1 ? "s" : ""} in total</div>
                </div>
              </div>
              <div className="spacer" />
              <button className="ghost2" onClick={renameWarehouse} disabled={renaming}>
                {renaming ? "Renaming…" : <><Ic n="pencil" s={13} /> Rename this warehouse</>}
              </button>
              <button className="ghost2" onClick={addWarehouse}><Ic n="plus" s={13} /> Add warehouse</button>
            </div>
          )}
          <div className="toolbar">
            <input className="search" placeholder="Search product or code…" value={query} onChange={(e) => setQuery(e.target.value)} />
            <label className="zt" title="Our fixed wholesaler margin, applied on the retail rate. RD = Retail ÷ (1 + this)">
              Our margin&nbsp;
              {isAdmin
                ? <DecCell value={config.ourMargin} suffix="%" onChange={(v) => saveConfig({ ...config, ourMargin: v })} />
                : <b>{config.ourMargin}%</b>}
            </label>
            {Object.values(cfgSel).some((v) => v != null) && (
              <button className="ghost2" onClick={() => setCfgSel({})}>✕ Clear filters</button>
            )}
            <span className="saved" style={{ marginLeft: "auto" }}>✓ changes save automatically</span>
            {!isViewer && <button className="save" onClick={() => setShowAdd(!showAdd)}>{showAdd ? "✕ Close" : "+ Add Product"}</button>}
            {isAdmin && (
              <button className="ghost2" onClick={() => setShowUpload(!showUpload)}>
                {showUpload ? "✕ Close upload" : "⬆ Upload Opening Stock"}
              </button>
            )}
          </div>

          {showAdd && <AddProductPanel products={products} onAdd={addProduct} onClose={() => setShowAdd(false)} />}
          {showUpload && isAdmin && (
            <UploadOpeningPanel products={products} wh={wh} onApply={applyOpening} onClose={() => setShowUpload(false)} />
          )}

          <div className="hint">
            Rows are read-only — click <b>Edit</b> at the end of a row to change
            {isAdmin ? <> code, name, MRP, Box/Case, Pcs/Box, Margin, GST % or WS %. <b>Pcs/Case is auto-calculated</b> (Box/Case × Pcs/Box).</>
              : <> the product <b>code and name</b> (other fields are admin-only).</>}
            {" "}Retails = MRP ÷ Margin · RD = Retails ÷ (1 + our %) · Cost = RD ÷ (1 + GST) — used for stock value.
          </div>

          {(() => {
            // excel-style column filters: value getters + distinct lists
            const getVal = {
              mrp: (p) => p.mrp,
              boxcase: (p) => (p.pcsOuter > 0 ? (p.pcsCase / p.pcsOuter).toFixed(1).replace(/\.0$/, "") : "–"),
              pcsbox: (p) => p.pcsOuter || "–",
              pcscase: (p) => p.pcsCase || "–",
              margin: (p) => config.perSku[p.code]?.margin ?? SKU_DEFAULTS.margin,
              gst: (p) => config.perSku[p.code]?.gst ?? SKU_DEFAULTS.gst,
              ws: (p) => config.perSku[p.code]?.ws ?? SKU_DEFAULTS.ws,
            };
            const distinct = (col) => [...new Set(rows.map(getVal[col]))].sort((a, b) =>
              (typeof a === "number" && typeof b === "number" ? a - b : String(a).localeCompare(String(b), undefined, { numeric: true })));
            const rowsC = rows.filter((p) =>
              Object.entries(cfgSel).every(([col, arr]) => arr == null || arr.includes(String(getVal[col](p)))));
            const fth = (label, sub, col, thClass) => (
              <FilterTh label={label} sub={sub} col={col} thClass={thClass} values={distinct(col)}
                selected={cfgSel[col] ?? null} openCol={cfgOpenF} setOpenCol={setCfgOpenF} onApply={setColFilter(col)} />
            );
            return (<>
          <div className="gridwrap" style={cfgOpenF ? { minHeight: 420 } : undefined}>
            {cfgOpenF && <div className="hfback" onClick={() => setCfgOpenF(null)} />}
            <table className="grid">
              <thead>
                <tr>
                  <th className="stick code">Code</th>
                  <th className="stick desc">Product</th>
                  {fth("MRP", null, "mrp")}
                  {fth("Box/Case", null, "boxcase")}
                  {fth("Pcs/Box", null, "pcsbox")}
                  {fth("Pcs/Case", "auto", "pcscase")}
                  {fth("Margin", null, "margin", "")}
                  {fth("GST %", null, "gst", "")}
                  <th className="num">Retails</th>
                  <th className="num">RD</th>
                  <th className="num closing">Cost ex-GST</th>
                  {fth("WS %", "std", "ws", "")}
                  <th className="num">Actual %</th>
                  <th className="num">WS Rate</th>
                  <th className="num">Cost/Case</th>
                  <th className="num closing">Profit/Pc<br /><span>Retail</span></th>
                  <th className="num closing">Profit/Pc<br /><span>WS</span></th>
                  <th></th>
                </tr>
              </thead>
              <tbody>
                {rowsC.map((p) => {
                  const cfg = config.perSku[p.code] || {};
                  const pr = skuPricing(p.mrp, cfg, config.ourMargin);
                  const editing = editRow === p.code;
                  const boxesShow = p.pcsOuter > 0 ? (p.pcsCase / p.pcsOuter).toFixed(1).replace(/\.0$/, "") : "–";
                  return (
                    <tr key={p.code} className={editing ? "redit" : ""}>
                      <td className="stick code mono">
                        {editing ? <TextCell value={p.code} width={70} onCommit={(v) => renameProductCode(p.code, v)} /> : p.code}
                      </td>
                      <td className="stick desc">
                        {editing ? <TextCell value={p.desc} width={210} onCommit={(v) => { if (v) updateProduct(p.code, { desc: v }); }} /> : p.desc}
                      </td>
                      {editing && isAdmin ? (
                        <>
                          <td className="inp"><DecCell value={p.mrp} onChange={(v) => { if (v > 0) updateProduct(p.code, { mrp: v }); }} /></td>
                          <td className="inp"><NumCell value={editPack.boxes} onChange={(v) => changePack(p.code, "boxes", v)} /></td>
                          <td className="inp"><NumCell value={editPack.pcsOuter} onChange={(v) => changePack(p.code, "pcsOuter", v)} /></td>
                          <td className="num dim">{p.pcsCase}</td>
                          <td className="inp"><DecCell value={normMargin(cfg.margin ?? SKU_DEFAULTS.margin)} onChange={(v) => setSkuCfg(p.code, "margin", v)} /></td>
                          <td className="inp"><DecCell value={cfg.gst ?? SKU_DEFAULTS.gst} suffix="%" onChange={(v) => setSkuCfg(p.code, "gst", v)} /></td>
                        </>
                      ) : (
                        <>
                          <td className="num dim">{p.mrp}</td>
                          <td className="num">{boxesShow}</td>
                          <td className="num">{p.pcsOuter || "–"}</td>
                          <td className="num">{p.pcsCase || "–"}</td>
                          <td className="num dim">{normMargin(cfg.margin ?? SKU_DEFAULTS.margin).toFixed(2)}</td>
                          <td className="num dim">{cfg.gst ?? SKU_DEFAULTS.gst}%</td>
                        </>
                      )}
                      <td className="num">{pr.retail.toFixed(2)}</td>
                      <td className="num">{pr.rd.toFixed(2)}</td>
                      <td className="num closing">{pr.cost.toFixed(2)}</td>
                      {editing && isAdmin
                        ? <td className="inp"><DecCell value={normWs(cfg.ws ?? SKU_DEFAULTS.ws)} suffix="%" onChange={(v) => setSkuCfg(p.code, "ws", v)} /></td>
                        : <td className="num dim">{normWs(cfg.ws ?? SKU_DEFAULTS.ws)}%</td>}
                      {editing && isAdmin
                        ? <td className="inp"><DecCell value={pr.actPct ?? ""} suffix="%" onChange={(v) => setSkuCfg(p.code, "wsActual", v)} /></td>
                        : <td className={"num " + (pr.actPct == null ? "dim" : (pr.actPct > pr.stdPct ? "negtxt" : "oktxt"))}>
                            {pr.actPct == null ? "— std —" : pr.actPct + "%"}</td>}
                      <td className="num">{pr.ws.toFixed(2)}</td>
                      <td className="num dim">{(pr.cost * p.pcsCase).toFixed(2)}</td>
                      <td className={"num closing " + (pr.profitR < 0 ? "negtxt" : "oktxt")}>{pr.profitR.toFixed(2)}</td>
                      <td className={"num closing " + (pr.profitW < 0 ? "negtxt" : "oktxt")}>{pr.profitW.toFixed(2)}</td>
                      <td className="inp" style={{ whiteSpace: "nowrap" }}>
                        {!isViewer && <button className={editing ? "unct edon" : "unct"} onClick={() => (editing ? setEditRow(null) : startEdit(p))}>
                          {editing ? <>✓ Done</> : <><Ic n="pencil" s={13} /> Edit</>}
                        </button>}
                        {isAdmin && editing && (
                          <button className="unct del" style={{ marginLeft: 6 }} onClick={() => deleteProduct(p)}><Ic n="trash" s={14} /> Delete</button>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className="footbar">
            <div>Showing <b>{rowsC.length}</b> / {(products || []).length} products{Object.values(cfgSel).some((v) => v != null) && <span className="dim"> · column filters active</span>}</div>
            <div className="ftot"><span>Retails = MRP ÷ Margin</span><span>RD = Retails ÷ (1 + {config.ourMargin}%)</span><span>Cost = RD ÷ (1 + GST)</span><span>WS Rate = MRP × (1 − WS%)</span></div>
          </div>
            </>);
          })()}
        </>
      )}

      {/* ===== report ===== */}
      {!shared && tab === "report" && (
        <div className="report">
          <div className="toolbar" style={{ paddingBottom: 4 }}>
            <input className="search" placeholder="Search product or code…" value={query} onChange={(e) => setQuery(e.target.value)} />
            <label className="zt">
              <input type="checkbox" checked={showZero} onChange={(e) => setShowZero(e.target.checked)} />
              show all
            </label>
          </div>
          <div className="rcards">
            <div className="rcard"><div className="rl">Opening value</div><div className="rv">{inr(totals.openCost)}</div></div>
            <div className="rcard"><div className="rl">Closing value</div><div className="rv">{inr(totals.closeCost)}</div></div>
            <div className="rcard"><div className="rl">Stock in</div><div className="rv" style={{ color: "var(--ok)" }}>{totals.mvTot.in || 0}</div></div>
            <div className="rcard"><div className="rl">Stock out</div><div className="rv" style={{ color: "var(--bad)" }}>{totals.mvTot.out || 0}</div></div>
            <div className="rcard"><div className="rl">Warehouse</div><div className="rv sm">{wh}</div></div>
            <div className="rcard"><div className="rl">As on</div><div className="rv sm">{fmtDate(date)}</div></div>
          </div>
          <div className="gridwrap" style={{ ...zoneTints("#5b6472"), ...(openMrpCol ? { minHeight: 460 } : {}) }}>
            {openMrpCol && <div className="hfback" onClick={() => setOpenMrpCol(null)} />}
            <table className="grid">
              <thead>
                <tr className="grouphead">
                  <th className="stick code zblank" />
                  <th className="stick desc zblank" />
                  <th className="zblank" />
                  <th className="zopen zedge" colSpan={2}>Opening</th>
                  <th className="zmove zedge" colSpan={MOVES.length}>Movement</th>
                  <th className="zclose zedge" colSpan={2}>Closing</th>
                  <th className="zdiff zedge" colSpan={2}>Stock take</th>
                  <th className="zblank" />
                </tr>
                <tr className="subhead">
                  <th className="stick code">Code</th>
                  <th className="stick desc">Product</th>
                  <MrpFilterTh />
                  <th className="grp zopen zedge"><span>C · B · P</span></th>
                  <th className="num zopen"><span>Pcs</span></th>
                  {MOVES.map((m, i) => <th key={m.key} className={"num zmove" + (i === 0 ? " zedge" : "")} style={{ color: m.color }}>{m.label}</th>)}
                  <th className="grp zclose zedge"><span>C · B · P</span></th>
                  <th className="num zclose"><span>Pcs</span></th>
                  <th className="num zdiff zedge" style={{ color: "#0a6e7a" }}><span>Physical</span></th>
                  <th className="num zdiff"><span>Diff</span></th>
                  <th className="num"><span>Value · cost ex-GST</span></th>
                </tr>
              </thead>
              <tbody>
                {rows.map((p) => {
                  const od = openCBP(p.code);
                  const o = openPcs(p.code);
                  const cl = closingPcs(p.code);
                  const cd = closingCBP(p.code);
                  const mv = moves[p.code] || {};
                  const ct = counts[p.code];
                  const phys = ct ? toPcs(ct.c, ct.b, ct.p, p.pcsCase, p.pcsOuter) : null;
                  const d = ct ? phys - cl : null;
                  const cost = skuPricing(p.mrp, config.perSku[p.code] || {}, config.ourMargin).cost;
                  return (
                    <tr key={p.code} className={cl < 0 ? "rneg" : ""}>
                      <td className="stick code mono">{p.code}</td>
                      <td className="stick desc">{p.desc}</td>
                      <td className="num dim">{p.mrp}</td>
                      <td className="cbp zopen zedge">{od.c}·{od.b}·{od.p}</td>
                      <td className="num dim zopen">{o}</td>
                      {MOVES.map((m, i) => {
                        const c = mv[m.key];
                        const t = c ? toPcs(c.c, c.b, c.p, p.pcsCase, p.pcsOuter) : 0;
                        return <td key={m.key} className={"num zmove" + (i === 0 ? " zedge" : "")} style={t ? { color: m.color, fontWeight: 600 } : undefined}>{t || ""}</td>;
                      })}
                      <td className={"cbp zclose zedge" + (cl < 0 ? " negtxt" : "")}>{cd.c}·{cd.b}·{cd.p}</td>
                      <td className={"num zclose" + (cl < 0 ? " negtxt" : "")}>{cl}</td>
                      <td className="num zdiff zedge" style={{ color: "#0a6e7a" }}>{ct ? phys : "–"}</td>
                      <td className={"num zdiff " + (d === null ? "dim" : d < 0 ? "negtxt" : d > 0 ? "exctxt" : "oktxt")}>
                        {d === null ? "" : d === 0 ? "✓" : (d > 0 ? "+" : "") + d}
                      </td>
                      <td className="num">{inr(cl * cost)}</td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                {(() => {
                  const t = { open: 0, mv: {}, cl: 0, phys: 0, diff: 0, val: 0 };
                  MOVES.forEach((m) => (t.mv[m.key] = 0));
                  rows.forEach((p) => {
                    const o = openPcs(p.code), cl = closingPcs(p.code);
                    const cost = skuPricing(p.mrp, config.perSku[p.code] || {}, config.ourMargin).cost;
                    t.open += o; t.cl += cl; t.val += cl * cost;
                    const mv = moves[p.code] || {};
                    MOVES.forEach((m) => { const c = mv[m.key]; if (c) t.mv[m.key] += toPcs(c.c, c.b, c.p, p.pcsCase, p.pcsOuter); });
                    const ct = counts[p.code];
                    if (ct) { const ph = toPcs(ct.c, ct.b, ct.p, p.pcsCase, p.pcsOuter); t.phys += ph; t.diff += ph - cl; }
                  });
                  return (
                    <tr className="trow">
                      <td className="stick code">TOTAL</td>
                      <td className="stick desc">{rows.length} products</td>
                      <td></td>
                      <td></td>
                      <td className="num">{t.open}</td>
                      {MOVES.map((m) => <td key={m.key} className="num" style={{ color: m.color }}>{t.mv[m.key] || ""}</td>)}
                      <td></td>
                      <td className="num">{t.cl}</td>
                      <td className="num" style={{ color: "#0a6e7a" }}>{t.phys || ""}</td>
                      <td className={"num " + (t.diff < 0 ? "negtxt" : t.diff > 0 ? "exctxt" : "")}>{t.diff !== 0 ? (t.diff > 0 ? "+" : "") + t.diff : ""}</td>
                      <td className="num">{inr(t.val)}</td>
                    </tr>
                  );
                })()}
              </tfoot>
            </table>
          </div>

        </div>
      )}

      <div className="credit">An app by Jain Ankit and Co, Chartered Accountants</div>
      </div>
      </div>
    </div>
  );
}

const CSS = `
:root{
  --acc:#8e2630; --acc-d:#731d26; --acc-bg:#fbeef0; --acc-ring:rgba(142,38,48,.16);
  --ink:#15181d; --ink-2:#4b5563; --ink-3:#737c8c; --ink-4:#9aa2b1;
  --bg:#f6f7f9; --surf:#fff; --surf-2:#fbfbfd; --surf-3:#f1f3f7;
  --line:#e6e9ee; --line-2:#dfe3ea; --line-3:#eef0f3;
  --head:#eef0f4; --head-line:#dce0e8; --head-ink:#5b6472;
  --ok:#157a4e; --ok-bg:#e9f7ef; --ok-line:#c9e9d8;
  --warn:#946108; --warn-bg:#fdf6e8; --warn-line:#f0e0b8;
  --bad:#b3261e; --bad-bg:#fdeeea; --bad-line:#f4cdc6;
  --r-xs:5px; --r-sm:7px; --r:9px; --r-lg:12px; --r-xl:16px;
  --sh-xs:0 1px 2px rgba(20,24,30,.05);
  --sh:0 1px 2px rgba(20,24,30,.05),0 6px 20px rgba(20,24,30,.06);
  --sh-lg:0 16px 48px rgba(20,24,30,.18);
  --rail-w:54px;
  --t:.15s cubic-bezier(.4,0,.2,1);
  --fs:'Inter',-apple-system,BlinkMacSystemFont,system-ui,sans-serif;
  --fm:'Inter',-apple-system,BlinkMacSystemFont,system-ui,sans-serif;
}
*{box-sizing:border-box}
.wrap{font-family:var(--fs);background:var(--bg);color:var(--ink);min-height:100vh;-webkit-font-smoothing:antialiased;font-size:12.5px;letter-spacing:-.07px;font-feature-settings:'cv05','ss01','tnum'}
.wrap input,.wrap select,.wrap button,.wrap textarea{font-family:inherit}
.wrap button{transition:background var(--t),border-color var(--t),color var(--t),box-shadow var(--t);cursor:pointer}
.wrap input,.wrap select,.wrap textarea{transition:border-color var(--t),box-shadow var(--t),background var(--t)}
.mono,.num,.cbp,.rv,.grid td.num,.invtable td{font-variant-numeric:tabular-nums}
.mono{font-family:var(--fm);font-variant-numeric:tabular-nums;letter-spacing:-.01em}

/* ================= shell: icon rail + main ================= */
.shell{display:grid;grid-template-columns:var(--rail-w) minmax(0,1fr);min-height:100vh}
.rail{background:var(--surf);border-right:1px solid var(--line);display:flex;flex-direction:column;align-items:center;padding:11px 0;gap:3px;position:sticky;top:0;align-self:start;height:100vh;z-index:40}
.raillogo{width:32px;height:32px;border-radius:var(--r);background:var(--acc);display:grid;place-items:center;color:#fff;margin-bottom:12px;flex:none}
.ric{width:36px;height:36px;border-radius:var(--r);display:grid;place-items:center;color:var(--ink-4);position:relative;background:transparent;border:none;flex:none}
.ric:hover{background:var(--surf-3);color:var(--ink-2)}
.ric.on{background:var(--acc-bg);color:var(--acc)}
.ric .rdot{position:absolute;top:6px;right:7px;width:6px;height:6px;border-radius:50%;background:#e0a21a;border:1.5px solid var(--surf)}
.ric .rtip{position:absolute;left:calc(100% + 8px);top:50%;transform:translateY(-50%);background:var(--ink);color:#fff;font-size:11.5px;padding:4px 9px;border-radius:var(--r-xs);white-space:nowrap;opacity:0;pointer-events:none;transition:opacity var(--t);z-index:90;font-family:var(--fs)}
.ric:hover .rtip{opacity:1}
.rspacer{flex:1}
.rav{width:28px;height:28px;border-radius:50%;background:var(--surf-3);color:var(--ink-2);display:grid;place-items:center;font-size:10.5px;font-weight:600;border:1px solid transparent}
.rav:hover,.rav.on{border-color:var(--acc);color:var(--acc);background:var(--acc-bg)}
.profpop{position:absolute;bottom:0;left:calc(100% + 8px);z-index:70;background:var(--surf);border:1px solid var(--line-2);border-radius:var(--r);box-shadow:var(--sh-lg);width:232px;padding:5px;text-align:left}
.profhead{display:flex;gap:10px;align-items:center;padding:9px 9px 11px;border-bottom:1px solid var(--line-3);margin-bottom:5px}
.profav{width:32px;height:32px;border-radius:50%;background:var(--acc);color:#fff;display:grid;place-items:center;font-size:11.5px;font-weight:600;flex:none}
.profname{font-size:13px;font-weight:600}
.profmail{font-size:11px;color:var(--ink-4);overflow:hidden;text-overflow:ellipsis}
.profrole{font-size:10.5px;color:var(--acc);background:var(--acc-bg);border-radius:999px;padding:1px 7px;display:inline-block;margin-top:3px;text-transform:capitalize}
.profitem{display:flex;align-items:center;gap:9px;width:100%;background:none;border:none;border-radius:var(--r-sm);padding:8px 9px;font-size:12.5px;color:var(--ink);text-align:left}
.profitem:hover{background:var(--surf-3)}
.profitem.danger{color:var(--bad)}
.profitem.danger:hover{background:var(--bad-bg)}
.main{display:flex;flex-direction:column;min-width:0;overflow-x:hidden}

/* ================= context bar ================= */
.topbar{display:flex;align-items:center;gap:9px;padding:9px 16px;background:var(--surf);border-bottom:1px solid var(--line);flex-wrap:wrap;min-width:0}
.brand{display:flex;align-items:center;gap:10px}
.logo{width:32px;height:32px;border-radius:var(--r);background:var(--acc);color:#fff;display:grid;place-items:center;flex:none}
.title{font-size:14.5px;font-weight:600;letter-spacing:-.2px;white-space:nowrap;flex:none}
.sub{font-size:11px;color:var(--ink-4)}
.controls{display:flex;align-items:center;gap:8px;flex-wrap:wrap}
.ctl{display:flex;flex-direction:column;gap:3px;font-size:10px;color:var(--ink-4);font-weight:500}
.ctl select,.ctl input,.whsel,.sel{background:var(--surf);border:1px solid var(--line-2);color:var(--ink-2);border-radius:var(--r-sm);padding:5px 10px;font-size:12px}
.whsel{max-width:180px}
.whsel:hover,.sel:hover{border-color:#b9c0cc}
.ctl select:focus,.ctl input:focus,.whsel:focus{outline:none;border-color:var(--acc);box-shadow:0 0 0 3px var(--acc-ring)}
.ghost{background:var(--surf);border:1px solid var(--line-2);color:var(--ink-2);border-radius:var(--r-sm);padding:5px 11px;font-size:12px;display:inline-flex;align-items:center;gap:6px}
.ghost:hover{border-color:#b9c0cc;color:var(--ink)}
.ghost.icon{padding:5px 8px;line-height:1}
.sep{width:1px;height:20px;background:var(--line);margin:0 3px;align-self:center}
.datechip{position:relative;background:var(--surf);border:1px solid var(--line-2);color:var(--ink-2);border-radius:var(--r-sm);padding:5px 11px;font-size:12px;white-space:nowrap;display:inline-flex;align-items:center}
.datechip:hover{border-color:#b9c0cc}
.dateinput{position:absolute;inset:0;opacity:0;pointer-events:none}
.livepill{display:inline-flex;align-items:center;gap:6px;font-size:11.5px;color:var(--ok);background:var(--ok-bg);border-radius:999px;padding:4px 10px;font-weight:500}
.livepill.lock{color:var(--warn);background:var(--warn-bg)}
.livedot{width:6px;height:6px;border-radius:50%;background:#1ea463}
.livepill.lock .livedot{background:#e0a21a}
.spacer{flex:1}
.save{background:var(--acc);color:#fff;border:1px solid var(--acc);padding:6px 13px;border-radius:var(--r-sm);font-weight:500;font-size:12px;display:inline-flex;align-items:center;gap:6px}
.save:hover{background:var(--acc-d);border-color:var(--acc-d)}
.save:disabled{opacity:.45;cursor:not-allowed}
.savebox{display:flex;align-items:center;gap:9px}
.saved{color:var(--ok);font-size:11.5px;font-weight:500}
.unsaved{color:var(--bad);font-size:11.5px}
.lockpill{color:var(--warn);background:var(--warn-bg);font-size:11.5px;font-weight:500;padding:4px 10px;border-radius:999px;display:inline-flex;align-items:center;gap:5px}

/* ---- one fixed maroon bar: identity left, context right ---- */
.brandband{display:flex;align-items:center;gap:9px;padding:0 14px;height:52px;background:var(--acc);color:#fff;position:sticky;top:0;z-index:30;box-shadow:0 1px 0 rgba(0,0,0,.08);flex-wrap:nowrap}
.bb-left{display:flex;align-items:center;gap:12px;flex:none;white-space:nowrap}
.bb-name{font-size:16.5px;font-weight:600;letter-spacing:2.4px;text-transform:uppercase;line-height:1;color:#fff;white-space:nowrap}
.bb-rule{width:1px;height:24px;background:rgba(255,255,255,.28);flex:none}
.bb-firm{display:flex;flex-direction:column;line-height:1.25;white-space:nowrap}
.bb-firm-n{font-size:12.5px;font-weight:500;color:rgba(255,255,255,.95);letter-spacing:.2px;white-space:nowrap}
.bb-firm-s{font-size:10.5px;color:rgba(255,255,255,.62);letter-spacing:.3px;white-space:nowrap}
.brandband > *{flex:none}
.brandband .spacer{flex:1 1 auto;min-width:8px}
@media (max-width:1180px){ .bb-rule,.bb-firm{display:none} }
@media (max-width:980px){ .tabs{overflow-x:auto} }
@media (max-width:760px){ .brandband .palhintbtn,.brandband .bb-sep{display:none} }
.bb-sep{width:1px;height:20px;background:rgba(255,255,255,.22);margin:0 2px}
.dategroup{display:flex;align-items:center;gap:0}
.dategroup .ghost.icon{border-radius:0;border-left-width:0;border-right-width:0}
.dategroup .ghost.icon:first-child{border-radius:var(--r-sm) 0 0 var(--r-sm);border-left-width:1px}
.dategroup .ghost.icon:last-child{border-radius:0 var(--r-sm) var(--r-sm) 0;border-right-width:1px}
.dategroup .datechip{border-radius:0}
/* controls sitting on the maroon bar */
.brandband .whsel,.brandband .ghost,.brandband .datechip,.brandband .palhintbtn{
  background:rgba(255,255,255,.12);border-color:rgba(255,255,255,.26);color:#fff}
.brandband .whsel:hover,.brandband .ghost:hover,.brandband .datechip:hover,.brandband .palhintbtn:hover{
  background:rgba(255,255,255,.2);border-color:rgba(255,255,255,.4);color:#fff}
.brandband .whsel option{color:var(--ink)}
.brandband .palhintbtn{min-width:0;gap:6px}
.brandband .palkbd{border-color:rgba(255,255,255,.3);color:rgba(255,255,255,.8);margin-left:0}
.brandband .livepill{background:rgba(255,255,255,.14);color:#fff}
.brandband .livepill.lock{background:rgba(255,255,255,.14);color:#ffd9a3}
.brandband .livedot{background:#8ff0bb}
.brandband .livepill.lock .livedot{background:#ffc46b}
.brandband .notedot{border-color:var(--acc)}
.brandband .ghost.hasnotes{border-color:rgba(255,255,255,.5)}
.tabs{position:sticky;top:52px;z-index:28}
/* ================= sub tabs ================= */
.tabs{display:flex;align-items:center;gap:3px;padding:0 14px;background:var(--surf);border-bottom:1px solid var(--line-2)}
.tab{background:none;border:none;font-size:13px;font-weight:500;color:var(--ink-2);padding:11px 12px 10px;border-bottom:2.5px solid transparent;margin-bottom:-1px;white-space:nowrap;border-radius:var(--r-sm) var(--r-sm) 0 0}
.tab:hover{color:var(--ink);background:var(--surf-3)}
.tab.on{color:var(--acc);border-bottom-color:var(--acc);font-weight:600;background:var(--acc-bg)}

.tabctx{display:flex;align-items:center;gap:7px;padding:6px 0 6px 10px;margin-left:6px;border-left:1px solid var(--line)}
.tabctx .whsel{max-width:160px}
.byline{display:inline-flex;align-items:center;gap:5px;font-size:11.5px;color:var(--ink-3);background:var(--surf-3);border-radius:999px;padding:3px 10px}
.byline b{font-weight:600;color:var(--ink-2)}
.daygrp{display:flex;align-items:center;gap:6px}
.daygrp .save{padding:6px 11px}
.daydone{display:inline-flex;align-items:center;gap:5px;font-size:11.5px;font-weight:500;color:var(--ok);background:var(--ok-bg);border:1px solid var(--ok-line);border-radius:999px;padding:4px 11px}
.daymenu{position:absolute;top:calc(100% + 5px);right:0;z-index:70;background:var(--surf);border:1px solid var(--line-2);border-radius:var(--r);box-shadow:var(--sh-lg);width:206px;padding:5px}
.daymenu .profitem:disabled{opacity:.45}
/* ================= toolbars / filters ================= */
.toolbar{display:flex;gap:9px;align-items:center;padding:11px 12px 8px;flex-wrap:wrap}
.search{flex:1;min-width:200px;padding:6px 11px;border:1px solid var(--line-2);border-radius:var(--r-sm);background:var(--surf);font-size:12.5px;color:var(--ink)}
.search:focus{outline:none;border-color:var(--acc);box-shadow:0 0 0 3px var(--acc-ring)}
.search::placeholder{color:var(--ink-4)}
.movepick{display:flex;gap:5px;flex-wrap:wrap}
.mp{background:var(--surf);border:1px solid var(--line-2);border-radius:999px;padding:4px 11px;font-size:11.5px;font-weight:500;color:var(--ink-2)}
.mp.on{color:#fff !important;font-weight:600}
.zt{font-size:11.5px;display:flex;align-items:center;gap:5px;color:var(--ink-3)}
.hint{padding:0 12px 10px;font-size:11.5px;color:var(--ink-4);line-height:1.55}
.tag{font-size:10.5px;background:var(--surf-3);color:var(--ink-3);border-radius:var(--r-xs);padding:2px 7px;font-weight:500}
.tag.acc{background:var(--acc-bg);color:var(--acc)}

.whbar{display:flex;align-items:center;gap:10px;margin:10px 12px 0;padding:11px 14px;background:var(--surf);border:1px solid var(--line);border-radius:var(--r);box-shadow:var(--sh-xs)}
.whbar-l{display:flex;align-items:center;gap:11px;color:var(--ink-3);min-width:0}
.whbar-n{font-size:13.5px;font-weight:600;color:var(--ink)}
.whbar-s{font-size:11.5px;color:var(--ink-4)}
/* ================= panels ================= */
.panel,.gridwrap,.addpanel,.rcard,.ecard{background:var(--surf);border:1px solid var(--line);border-radius:var(--r)}
.panelhead{display:flex;align-items:center;gap:8px;padding:9px 13px;border-bottom:1px solid var(--head-line);background:var(--head);font-size:12.5px;font-weight:600;color:var(--ink)}
.panel{padding:0;overflow:hidden}
.panel.pad{padding:13px 15px}
.ptitle{font-size:12.5px;color:var(--ink);font-weight:600;margin-bottom:9px}
.prow{display:flex;justify-content:space-between;gap:10px;font-size:12px;padding:6px 0;border-bottom:1px solid var(--line-3)}
.prow:last-child{border-bottom:none}
.prow span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--ink-3)}
.panelgrid{display:grid;grid-template-columns:repeat(auto-fit,minmax(290px,1fr));gap:10px;padding:4px 12px 14px}
.rcards{display:grid;grid-template-columns:repeat(auto-fit,minmax(158px,1fr));gap:10px;padding:10px 12px 12px}
.rcard{padding:13px 15px}
.rl{font-size:11px;color:var(--ink-3);margin-bottom:6px;font-weight:500}
.rv{font-size:21px;font-weight:600;color:var(--ink);letter-spacing:-.5px;font-variant-numeric:tabular-nums}
.rv.sm{font-size:14px}
.report{padding:2px 0}

/* ================= data grid ================= */
.gridwrap{overflow:auto;margin:0 12px;max-height:calc(100vh - 250px)}
.grid{border-collapse:separate;border-spacing:0;width:100%;font-size:12px}
.grid thead th{position:sticky;top:0;z-index:3;background:var(--head);border-bottom:1px solid var(--head-line);box-shadow:inset 0 -1px 0 var(--head-line);padding:8px 10px;text-align:center;font-size:10px;text-transform:uppercase;letter-spacing:.4px;color:var(--head-ink);font-weight:600;white-space:nowrap}
.grid thead th span{font-weight:400;font-size:9.5px;text-transform:none;letter-spacing:0}
.grid td{padding:5px 10px;border-bottom:1px solid #f4f5f8;white-space:nowrap}
.grid tbody tr:nth-child(even) td{background:var(--surf-2)}
.grid tbody tr:hover td{background:var(--acc-bg)}
.grid tbody tr:last-child td{border-bottom:none}
.stick{position:sticky;left:0;background:var(--surf);z-index:2}
.grid tbody tr:nth-child(even) td.stick{background:var(--surf-2)}
.grid tbody tr:hover td.stick{background:var(--acc-bg)}
.code{left:0;min-width:76px;max-width:76px;font-size:11px;color:var(--ink-4);font-variant-numeric:tabular-nums;border-right:1px solid var(--line-3)}
.desc{left:76px;min-width:226px;max-width:226px;overflow:hidden;text-overflow:ellipsis;border-right:1px solid var(--line-3);font-weight:500}
.grid thead th.code,.grid thead th.desc{z-index:4}
.num{text-align:right;font-family:var(--fm);font-variant-numeric:tabular-nums}
.dim{color:var(--ink-4)}
.cbp{text-align:center;font-family:var(--fm);font-variant-numeric:tabular-nums;color:var(--ink-2)}
.grp{text-align:center}
.closing{font-weight:600;color:#0f5c3c}
.grid thead th.closing{color:#0f5c3c}
.inp{padding:2px 4px;text-align:center}
.ncell{width:48px;border:1px solid var(--line-2);border-radius:var(--r-xs);padding:3px;text-align:center;font-size:12px;background:var(--surf);font-variant-numeric:tabular-nums;color:var(--ink)}
.ncell:hover{border-color:#b9c0cc}
.ncell:focus{outline:none;border-color:var(--acc);box-shadow:0 0 0 3px var(--acc-ring)}
.ncell.formula{color:var(--acc);font-weight:600;text-align:left;border-color:var(--acc);box-shadow:0 0 0 3px var(--acc-ring)}
.ncell:disabled{background:var(--surf-3);color:var(--ink-4);cursor:not-allowed;border-color:var(--line)}
.rmkhead{text-align:left;min-width:160px}
.rmkcell{padding:3px 6px;min-width:160px;max-width:220px}
.rmk{width:100%;min-width:150px;border:1px solid var(--line-2);border-radius:var(--r-xs);padding:4px 7px;font:inherit;font-size:11.5px;background:var(--surf);resize:none;overflow:hidden;line-height:1.4;color:var(--ink)}
.rmk:focus{outline:none;border-color:var(--acc);box-shadow:0 0 0 3px var(--acc-ring)}
.rmk:disabled{background:var(--surf-3);color:var(--ink-2);border-color:var(--line)}
.trow td{position:sticky;bottom:0;background:var(--surf-2) !important;font-weight:600;border-top:1px solid var(--line-2);z-index:2}
.trow td.stick{z-index:3}
.rneg td,.grid tbody tr.rneg:nth-child(even) td{background:var(--bad-bg) !important}
.rexc td,.grid tbody tr.rexc:nth-child(even) td{background:var(--warn-bg) !important}
.rok td,.grid tbody tr.rok:nth-child(even) td{background:var(--ok-bg) !important}
.redit td{background:#fffaf0 !important}
.negtxt{color:var(--bad) !important;font-weight:600}
.exctxt{color:var(--warn) !important;font-weight:500}
.oktxt{color:var(--ok) !important;font-weight:500}
.rsub{font-size:10.5px;font-weight:400;color:var(--ink-4)}
.unct{background:var(--surf);border:1px solid var(--line-2);border-radius:var(--r-xs);color:var(--ink-2);font-size:11.5px;padding:2px 8px;font-weight:500}
.unct:hover{border-color:#b9c0cc;color:var(--ink)}
.unct.edon{background:var(--ok);border-color:var(--ok);color:#fff}
.unct.del{color:var(--bad);border-color:var(--bad-line)}
.unct.del:hover{background:var(--bad-bg);border-color:var(--bad)}

/* ---- column-group grading: marked by headers, rules and dividers, not fills ---- */
.grid thead tr.grouphead th{padding:7px 9px 4px;font-size:10.5px;letter-spacing:.8px;text-transform:uppercase;font-weight:700;border-bottom:none;background:var(--head);color:var(--ink-3);text-align:center}
.grid thead tr.grouphead th.zopen{color:#49546a;box-shadow:inset 0 3px 0 #8f99a8}
.grid thead tr.grouphead th.zmove{color:var(--movehead);box-shadow:inset 0 3px 0 var(--movehead)}
.grid thead tr.grouphead th.zclose{color:#0f5c3c;box-shadow:inset 0 3px 0 #17794f}
.grid thead tr.grouphead th.zdiff{color:#946108;box-shadow:inset 0 3px 0 #e0a21a}
.grid thead tr.grouphead th.zblank{box-shadow:none}
.grid thead tr.subhead th{padding-top:4px}
.grid thead th.zmove{color:var(--movehead)}
.grid thead th.zclose{color:#0f5c3c}
.grid thead th.zdiff{color:#946108}
.zedge,.grid thead th.zedge{border-left:1px solid var(--line-2)}
td.zclose{font-weight:600;color:#0f5c3c}
.grid tbody tr.rneg td.zclose{color:var(--bad)}
.grid tbody tr:hover td{background:var(--acc-bg)}

/* ================= split layout: table + rail ================= */
.kv{display:flex;justify-content:space-between;gap:10px;padding:6px 13px;font-size:12px;border-bottom:1px solid #f4f5f8}
.kv:last-child{border-bottom:none}
.kv span{color:var(--ink-3)}
.kv b{font-weight:600;font-variant-numeric:tabular-nums}
.kv.hi{background:var(--surf-2)}
.alert{display:flex;gap:9px;padding:9px 13px;border-bottom:1px solid #f4f5f8;font-size:11.5px;line-height:1.45;text-align:left;width:100%;background:none;border-left:none;border-right:none;border-top:none}
.alert:last-child{border-bottom:none}
.alert:hover{background:var(--surf-2)}
.alert .ab{width:3px;border-radius:2px;flex:none}
.alert .as{color:var(--ink-4);margin-top:2px}
.emptyrail{padding:14px 13px;font-size:11.5px;color:var(--ink-4);line-height:1.5}

/* ================= status bars ================= */
.blockbar{display:flex;align-items:center;justify-content:space-between;gap:14px;background:var(--bad-bg);color:#8f261f;border-bottom:1px solid var(--bad-line);padding:8px 16px;font-size:12.5px;font-weight:500}
.promptbar{display:flex;align-items:center;justify-content:space-between;gap:14px;background:var(--ok-bg);color:var(--ok);border-bottom:1px solid var(--ok-line);padding:8px 16px;font-size:12.5px;font-weight:500}
.dberr{background:var(--bad);color:#fff;padding:8px 16px;font-size:12.5px;font-weight:500;display:flex;align-items:center;gap:7px}
.dberr .ghost2{color:#fff;border-color:rgba(255,255,255,.45);background:transparent}
.save.pulse{animation:pulse 1.6s ease-in-out infinite}
@keyframes pulse{0%,100%{box-shadow:0 0 0 0 rgba(142,38,48,.4)}50%{box-shadow:0 0 0 6px rgba(142,38,48,0)}}

/* ================= forms ================= */
.addpanel{margin:0 12px 10px;padding:14px}
.aprow{display:flex;gap:10px;flex-wrap:wrap;align-items:flex-end}
.aprow+.aprow{margin-top:11px}
.aprow label{display:flex;flex-direction:column;gap:5px;font-size:10.5px;color:var(--ink-3);font-weight:500}
.aprow input{border:1px solid var(--line-2);border-radius:var(--r-sm);padding:6px 10px;font-size:12.5px;width:100px;background:var(--surf);color:var(--ink)}
.aprow input:hover{border-color:#b9c0cc}
.aprow input:focus{outline:none;border-color:var(--acc);box-shadow:0 0 0 3px var(--acc-ring)}
.aprow input:disabled{background:var(--surf-3);color:var(--ink-3)}
.aprow input.bad{border-color:var(--bad);background:var(--bad-bg)}
.aprow .wide input{width:280px}
.ghost2{background:var(--surf);border:1px solid var(--line-2);color:var(--ink-2);border-radius:var(--r-sm);padding:6px 12px;font-size:12px;font-weight:500;display:inline-flex;align-items:center;gap:6px}
.ghost2:hover{border-color:#b9c0cc;color:var(--ink)}
.apauto{display:inline-block;padding:6px 10px;font-size:12.5px;font-weight:600;color:var(--ok);background:var(--ok-bg);border:1px solid var(--ok-line);border-radius:var(--r-sm);min-width:52px;text-align:center;font-family:var(--fm)}
.aperr{margin-top:9px;font-size:12px;color:var(--bad);background:var(--bad-bg);border:1px solid var(--bad-line);border-radius:var(--r-sm);padding:8px 11px;line-height:1.5;display:flex;align-items:flex-start;gap:7px}
.apwarn{margin-top:9px;font-size:12px;color:var(--warn);background:var(--warn-bg);border:1px solid var(--warn-line);border-radius:var(--r-sm);padding:8px 11px;line-height:1.5}
.reflink{background:none;border:none;padding:0;font:inherit;color:var(--acc);text-align:left;border-bottom:1px solid rgba(142,38,48,.3)}
.reflink:hover{color:var(--acc-d);border-bottom-color:var(--acc)}
.footbar{display:flex;justify-content:space-between;align-items:center;gap:16px;padding:12px 16px;font-size:12px;color:var(--ink-3);flex-wrap:wrap}
.ftot{display:flex;gap:14px;flex-wrap:wrap}

/* ================= login ================= */
.loginbox{background:var(--surf);border:1px solid var(--line);border-radius:var(--r-lg);padding:32px 34px;width:356px;box-shadow:var(--sh-lg)}
.loginbox label{display:flex;flex-direction:column;gap:6px;font-size:11px;color:var(--ink-3);font-weight:500;margin-top:14px}
.loginbox input{border:1px solid var(--line-2);border-radius:var(--r-sm);padding:10px 12px;font-size:13.5px;background:var(--surf);color:var(--ink)}
.loginbox input:focus{outline:none;border-color:var(--acc);box-shadow:0 0 0 3px var(--acc-ring)}

/* ================= header filters ================= */
.tcell{text-align:left}
.dwrap{display:inline-flex;align-items:center;gap:3px}
.dcell{width:56px}
.dsuf{font-size:10px;color:var(--ink-4)}
.hfhead{position:relative;display:inline-block}
.hfbtn{background:none;border:none;font-size:8px;color:var(--ink-4);padding:1px 3px;margin-left:3px;vertical-align:middle;border-radius:3px}
.hfbtn:hover{color:var(--ink);background:var(--surf-3)}
.hfbtn.on{color:#fff;background:var(--acc)}
.grid thead th.fopen{z-index:8 !important}
.hfpop{position:absolute;top:calc(100% + 4px);right:-10px;z-index:60;background:var(--surf);border:1px solid var(--line-2);border-radius:var(--r);box-shadow:var(--sh-lg);width:190px;padding:10px;text-align:left;text-transform:none;letter-spacing:0;font-weight:400}
.hfsearch{width:100%;border:1px solid var(--line-2);border-radius:var(--r-xs);padding:5px 8px;font-size:11.5px;margin-bottom:7px}
.hfsearch:focus{outline:none;border-color:var(--acc);box-shadow:0 0 0 3px var(--acc-ring)}
.hfactions{display:flex;gap:6px;margin-bottom:7px}
.hfactions button{flex:1;background:var(--surf-2);border:1px solid var(--line-2);border-radius:var(--r-xs);padding:4px;font-size:11px;color:var(--ink-2)}
.hfactions button:hover{background:var(--surf-3);color:var(--ink)}
.hflist{max-height:220px;overflow-y:scroll}
.hflist::-webkit-scrollbar{width:8px}
.hflist::-webkit-scrollbar-thumb{background:var(--line-2);border-radius:4px}
.hflist::-webkit-scrollbar-track{background:var(--surf-3);border-radius:4px}
.hfitem{display:flex;align-items:center;gap:7px;font-size:11.5px;padding:3px;color:var(--ink);cursor:pointer;border-radius:4px}
.hfitem:hover{background:var(--surf-2)}
.hfempty{font-size:11px;color:var(--ink-4);padding:5px}
.hfback{position:fixed;inset:0;z-index:7}

/* ================= overlays / invoice ================= */
.ovl{position:fixed;inset:0;background:rgba(21,24,29,.5);backdrop-filter:blur(2px);z-index:200;display:flex;align-items:flex-start;justify-content:center;overflow:auto;padding:30px 16px;animation:fade .16s ease-out}
@keyframes fade{from{opacity:0}to{opacity:1}}
.ovlcard{background:var(--bg);border-radius:var(--r-lg);width:100%;max-width:860px;box-shadow:var(--sh-lg);animation:rise .2s cubic-bezier(.2,.8,.2,1)}
@keyframes rise{from{transform:translateY(8px);opacity:.6}to{transform:none;opacity:1}}
.ovlbar{display:flex;justify-content:space-between;align-items:center;padding:12px 16px;border-bottom:1px solid var(--line);font-size:13.5px;font-weight:600}
.invsheet{background:var(--surf);margin:14px;padding:26px;border-radius:var(--r)}
.invhead{display:flex;justify-content:space-between;align-items:flex-start;border-bottom:1px solid var(--line-2);padding-bottom:13px}
.invtable{width:100%;border-collapse:collapse;font-size:12px;margin-top:8px}
.invtable th,.invtable td{border:1px solid var(--line);padding:6px 9px;text-align:right}
.invtable thead th{background:var(--head);color:var(--head-ink);font-weight:600;font-size:11px}
.invtable tfoot td{background:var(--surf-2);font-weight:600}
.modcard{background:var(--surf);border:1px solid var(--line-2);border-radius:var(--r-lg);padding:26px 22px;width:240px;text-align:center;box-shadow:var(--sh-xs);transition:border-color var(--t),box-shadow var(--t),transform var(--t)}
.modcard:hover{border-color:var(--acc);box-shadow:var(--sh);transform:translateY(-2px)}
.modicon{color:var(--acc);display:flex;justify-content:center;margin-bottom:10px}
.modname{font-weight:600;color:var(--ink);font-size:15px}
.modsub{font-size:12px;color:var(--ink-3);margin-top:6px;line-height:1.5}
.credit{text-align:center;font-size:11px;color:var(--ink-4);padding:16px}

.guard{display:inline-flex;align-items:center;gap:6px;border-radius:999px;padding:4px 11px;font-size:11.5px;font-weight:500;border:1px solid}
.guard.bad{background:var(--bad-bg);color:var(--bad);border-color:var(--bad-line)}
.guard.bad:hover{background:#fbe2dd}
.guard.bad.on{background:var(--bad);color:#fff;border-color:var(--bad)}
.guard.warn{background:var(--warn-bg);color:var(--warn);border-color:var(--warn-line)}
.gx{opacity:.8;font-weight:400}
.lineflag{display:inline-flex;align-items:center;gap:4px;font-size:10.5px;font-weight:600;color:var(--bad);white-space:nowrap}
.lineflag.warn{color:var(--warn)}

.noterow{display:flex;align-items:stretch;border-bottom:1px solid #f4f5f8}
.noterow:last-child{border-bottom:none}
.noterow .alert{border-bottom:none;flex:1}
.notex{background:none;border:none;color:var(--ink-4);font-size:11px;padding:0 10px;flex:none}
.notex:hover{color:var(--ink);background:var(--surf-3)}
.ghost.hasnotes{border-color:var(--bad-line)}
.notepop .panelhead{display:flex;align-items:center;gap:8px}
.notedot{position:absolute;top:-5px;right:-5px;background:var(--bad);color:#fff;font-size:9.5px;font-weight:600;min-width:15px;height:15px;border-radius:999px;display:grid;place-items:center;padding:0 3px;border:1.5px solid var(--surf)}
.notepop{position:absolute;top:calc(100% + 6px);right:0;z-index:60;background:var(--surf);border:1px solid var(--line-2);border-radius:var(--r);box-shadow:var(--sh-lg);width:320px;overflow:hidden}

/* ================= command palette ================= */
.palovl{align-items:flex-start;padding-top:12vh}
.palcard{background:var(--surf);border-radius:var(--r-lg);width:100%;max-width:560px;box-shadow:var(--sh-lg);overflow:hidden;animation:rise .18s cubic-bezier(.2,.8,.2,1)}
.palsearch{display:flex;align-items:center;gap:10px;padding:13px 15px;border-bottom:1px solid var(--line);color:var(--ink-4)}
.palsearch input{flex:1;border:none;outline:none;font-size:14.5px;color:var(--ink);background:transparent}
.palsearch input::placeholder{color:var(--ink-4)}
.palkbd{font-size:10.5px;border:1px solid var(--line-2);border-radius:4px;padding:2px 6px;color:var(--ink-4)}
.pallist{max-height:46vh;overflow:auto;padding:6px}
.palgroup{font-size:10px;text-transform:uppercase;letter-spacing:.5px;color:var(--ink-4);font-weight:600;padding:9px 10px 4px}
.palitem{display:flex;align-items:center;gap:10px;width:100%;background:none;border:none;border-radius:var(--r-sm);padding:8px 10px;text-align:left;color:var(--ink);font-size:13px}
.palitem.on{background:var(--acc-bg);color:var(--acc)}
.palic{display:inline-flex;color:var(--ink-4);flex:none}
.palitem.on .palic{color:var(--acc)}
.pallabel{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.palsub{font-size:11.5px;color:var(--ink-4);flex:none;font-variant-numeric:tabular-nums}
.palitem.on .palsub{color:var(--acc)}
.palempty{padding:22px 14px;text-align:center;color:var(--ink-4);font-size:12.5px}
.palfoot{border-top:1px solid var(--line);padding:7px 14px;font-size:11px;color:var(--ink-4);display:flex;gap:14px}
.palfoot b{font-weight:600;color:var(--ink-3)}
.palhintbtn{display:flex;align-items:center;gap:8px;background:var(--surf-2);border:1px solid var(--line-2);border-radius:var(--r-sm);padding:5px 10px;font-size:12px;color:var(--ink-4);min-width:190px}
.palhintbtn:hover{border-color:#b9c0cc;color:var(--ink-2)}
.palhintbtn .palkbd{margin-left:auto}

/* ================= dashboard ================= */
.dashgrid{display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:10px;padding:10px 12px 0}
.hero{display:grid;grid-template-columns:1.4fr 1fr 1fr;gap:10px;padding:10px 12px 0}
.hcard{background:var(--surf);border:1px solid var(--line);border-radius:var(--r-lg);padding:16px 18px;box-shadow:var(--sh-xs);position:relative;overflow:hidden}
.hcard.primary{background:linear-gradient(180deg,#fff 0%,#fdf7f8 100%);border-color:#f0dadd}
.hl{font-size:11.5px;color:var(--ink-3);display:flex;align-items:center;gap:6px}
.hv{font-size:29px;font-weight:600;letter-spacing:-1px;margin-top:6px;font-variant-numeric:tabular-nums;line-height:1.1}
.hv.sm{font-size:22px}
.hsub{font-size:11.5px;color:var(--ink-4);margin-top:5px}
.delta{display:inline-flex;align-items:center;gap:4px;font-size:11.5px;font-weight:600;border-radius:999px;padding:2px 8px;margin-left:8px;vertical-align:3px}
.delta.up{background:var(--ok-bg);color:var(--ok)}
.delta.dn{background:var(--bad-bg);color:var(--bad)}
.delta.flat{background:var(--surf-3);color:var(--ink-3)}
.hcard.clickable{cursor:pointer;transition:border-color var(--t),box-shadow var(--t)}
.hcard.clickable:hover{border-color:var(--acc);box-shadow:var(--sh)}
.panelbox{background:var(--surf);border:1px solid var(--line);border-radius:var(--r-lg);box-shadow:var(--sh-xs);overflow:hidden}
.pbhead{display:flex;align-items:center;gap:9px;padding:11px 15px;border-bottom:1px solid var(--line-3);font-size:12.5px;font-weight:600}
.pbhead .sub{font-weight:400;color:var(--ink-4);font-size:11.5px}
.pbbody{padding:13px 15px}
.seg{display:flex;background:var(--surf-3);border-radius:var(--r-sm);padding:2px;margin-left:auto}
.seg button{border:none;background:none;border-radius:5px;padding:3px 10px;font-size:11.5px;color:var(--ink-3)}
.seg button.on{background:var(--surf);color:var(--ink);font-weight:600;box-shadow:var(--sh-xs)}
.chartwrap{width:100%}
.charthead{display:flex;justify-content:space-between;align-items:flex-start;margin-bottom:6px}
.chartval{font-size:21px;font-weight:600;letter-spacing:-.5px;font-variant-numeric:tabular-nums}
.chartval small{font-size:12px;font-weight:400;color:var(--ink-4);letter-spacing:0}
.chartsub{font-size:11.5px;color:var(--ink-4)}
.chartlegend{display:flex;gap:12px;font-size:11px;color:var(--ink-3)}
.chartlegend i{display:inline-block;width:14px;height:3px;border-radius:2px;margin-right:5px;vertical-align:3px}
.sw.out{background:var(--acc)}
.sw.inw{background:var(--ok)}
.chartsvg{width:100%;height:150px;overflow:visible}
.chartsvg .gl{stroke:var(--line);stroke-width:1;stroke-dasharray:3 4}
.chartsvg .pout{fill:none;stroke:var(--acc);stroke-width:2;stroke-linejoin:round;stroke-linecap:round;vector-effect:non-scaling-stroke}
.chartsvg .pin{fill:none;stroke:var(--ok);stroke-width:1.6;stroke-dasharray:4 4;vector-effect:non-scaling-stroke}
.chartsvg .cursorline{stroke:var(--ink-4);stroke-width:1;stroke-dasharray:3 3}
.chartsvg .dot{fill:var(--acc);stroke:#fff;stroke-width:2}
.chartsvg .xlab{font-size:9px;fill:var(--ink-4)}
.chartempty{font-size:12px;color:var(--ink-4);padding:22px 0;text-align:center}
.barlist{display:flex;flex-direction:column}
.barrow{display:grid;grid-template-columns:1fr 92px 86px;align-items:center;gap:10px;background:none;border:none;border-bottom:1px solid var(--line-3);padding:8px 0;text-align:left;font-size:12.5px;color:var(--ink)}
.barrow:last-child{border-bottom:none}
.barrow:not(:disabled):hover{background:var(--surf-2)}
.blabel{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.blabel small{color:var(--ink-4)}
.btrack{height:6px;border-radius:3px;background:var(--surf-3);overflow:hidden}
.btrack i{display:block;height:100%;border-radius:3px}
.bval{text-align:right;font-variant-numeric:tabular-nums;font-weight:600;font-size:12px}
.donutwrap{display:flex;align-items:center;gap:18px}
.donutwrap .dbg{stroke:var(--surf-3)}
.donutwrap .dnum{font-size:17px;font-weight:600;fill:var(--ink)}
.donutwrap .dlab{font-size:9px;fill:var(--ink-4)}
.dlegend{flex:1;display:flex;flex-direction:column;gap:5px;font-size:12px}
.dlegend div{display:flex;align-items:center;gap:8px}
.dlegend i{width:9px;height:9px;border-radius:3px;flex:none}
.dlegend span{flex:1;color:var(--ink-2)}
.dlegend b{font-variant-numeric:tabular-nums}
@media (max-width:900px){ .hero{grid-template-columns:1fr} }

/* ================= phone entry cards ================= */
.ecards{display:none;flex-direction:column;gap:9px;padding:0 10px 14px}
.ecard2{background:var(--surf);border:1px solid var(--line);border-radius:var(--r);padding:12px;box-shadow:var(--sh-xs)}
.ecard2.touched{border-color:var(--acc);box-shadow:0 0 0 3px var(--acc-ring)}
.ecard2.neg{border-color:var(--bad);background:var(--bad-bg)}
.ehead{display:flex;justify-content:space-between;gap:12px;align-items:flex-start}
.ename{font-size:14px;font-weight:600;line-height:1.3}
.emeta{font-size:11.5px;color:var(--ink-4);margin-top:3px;font-variant-numeric:tabular-nums}
.eclose{text-align:right;flex:none}
.eclose span{font-size:14px;font-weight:600;font-variant-numeric:tabular-nums}
.eclose small{display:block;font-size:11px;color:var(--ink-4)}
.esteps{display:flex;gap:8px;margin-top:12px}
.estep{flex:1;text-align:center}
.estep span{font-size:11px;color:var(--ink-3)}
.estep div{display:flex;align-items:center;justify-content:space-between;margin-top:5px;background:var(--surf-2);border:1px solid var(--line-2);border-radius:var(--r-sm);padding:3px}
.estep button{width:38px;height:38px;border-radius:var(--r-xs);border:none;background:var(--surf);font-size:19px;color:var(--ink);box-shadow:var(--sh-xs)}
.estep button:active{background:var(--surf-3)}
.estep button:disabled{opacity:.4}
.estep b{font-size:17px;font-variant-numeric:tabular-nums;min-width:30px}
@media (max-width:760px){
  .entrytable{display:none}
  .ecards{display:flex}
}

/* ================= toasts & confirm ================= */
.toasts{position:fixed;left:50%;bottom:22px;transform:translateX(-50%);z-index:400;display:flex;flex-direction:column;gap:8px;align-items:center;pointer-events:none}
.toast{display:flex;align-items:center;gap:10px;background:var(--ink);color:#fff;border-radius:var(--r);padding:9px 10px 9px 12px;font-size:12.5px;box-shadow:var(--sh-lg);pointer-events:auto;min-width:260px;max-width:min(560px,92vw);animation:tin .18s cubic-bezier(.2,.8,.2,1)}
@keyframes tin{from{transform:translateY(10px);opacity:0}to{transform:none;opacity:1}}
.toast .ticon{display:inline-flex;opacity:.85;flex:none}
.toast.ok .ticon{color:#5fd39b}
.toast.bad{background:#7f1d18}
.toast.bad .ticon{color:#ffb4ad}
.tmsg{flex:1;line-height:1.45}
.tact{background:rgba(255,255,255,.14);border:1px solid rgba(255,255,255,.26);color:#fff;border-radius:var(--r-xs);padding:4px 10px;font-size:12px;font-weight:600;flex:none}
.tact:hover{background:rgba(255,255,255,.24)}
.tx{background:none;border:none;color:rgba(255,255,255,.55);font-size:12px;padding:2px 4px;flex:none}
.tx:hover{color:#fff}
.confirmcard{background:var(--surf);border-radius:var(--r-lg);width:100%;max-width:420px;padding:22px 24px 18px;box-shadow:var(--sh-lg);animation:rise .18s cubic-bezier(.2,.8,.2,1)}
.ctitle{font-size:15.5px;font-weight:600;margin-bottom:7px}
.cbody{font-size:13px;color:var(--ink-2);line-height:1.6}
.cbtns{display:flex;justify-content:flex-end;gap:9px;margin-top:20px}
.save.danger{background:var(--bad);border-color:var(--bad)}
.save.danger:hover{background:#8f1e17;border-color:#8f1e17}

.previewbar{display:flex;align-items:center;justify-content:space-between;gap:12px;padding:8px 14px;background:#2b2f3a;color:#fff;font-size:12px;position:sticky;top:0;z-index:40}
.previewbar .ghost2{background:rgba(255,255,255,.14);border-color:rgba(255,255,255,.3);color:#fff;padding:4px 10px;font-size:11.5px}
.previewbar .ghost2:hover{background:rgba(255,255,255,.24);color:#fff}
.previewbar span{display:inline-flex;align-items:center;gap:7px}
/* ================= sales-rep mobile ================= */
.mwrap{max-width:460px;margin:0 auto;min-height:100vh;background:var(--bg);font-family:var(--fs);color:var(--ink);padding-bottom:30px}
.mtop{display:flex;justify-content:space-between;align-items:center;background:var(--acc);color:#fff;padding:14px 16px;position:sticky;top:0;z-index:5}
.mbrand{font-weight:600;font-size:16px;display:flex;align-items:center;gap:8px}
.mlogo{display:inline-flex}
.mrep{font-size:11px;opacity:.75;font-weight:500;letter-spacing:1.4px}
.mwh{background:rgba(255,255,255,.15);border:1px solid rgba(255,255,255,.3);color:#fff;border-radius:var(--r-sm);padding:7px 10px;font-size:14px;max-width:150px}
.mmsg{background:var(--ok);color:#fff;text-align:center;padding:11px;font-size:14px;font-weight:500}
.mhome{padding:16px;display:flex;flex-direction:column;gap:11px}
.mhi{font-size:19px;font-weight:600;margin:6px 2px 4px}
.mcard{background:var(--surf);border:1px solid var(--line);border-radius:var(--r-lg);padding:17px 16px;text-align:left;display:grid;grid-template-columns:auto 1fr;grid-template-rows:auto auto;column-gap:14px;align-items:center;box-shadow:var(--sh-xs)}
.mcard:active{transform:scale(.99)}
.mcard span{grid-row:1/3;color:var(--acc);display:inline-flex}
.mcard b{font-size:15.5px;font-weight:600}
.mcard small{color:var(--ink-3);font-size:12.5px}
.mlink{background:none;border:none;color:var(--ink-3);text-decoration:underline;padding:14px;font-size:14px}
.mview{padding:16px;display:flex;flex-direction:column;gap:8px}
.mvhead{display:flex;align-items:center;gap:10px;font-size:19px;font-weight:600;margin-bottom:6px}
.mback{background:var(--surf);border:1px solid var(--line-2);border-radius:var(--r-sm);width:38px;height:38px;font-size:17px}
.mlab{font-size:11px;color:var(--ink-3);font-weight:500;margin-top:10px}
.mfield{width:100%;border:1px solid var(--line-2);border-radius:var(--r);padding:12px;font-size:16px;background:var(--surf);color:var(--ink)}
.mfield:focus{outline:none;border-color:var(--acc);box-shadow:0 0 0 3px var(--acc-ring)}
.mfound{background:var(--surf);border:1px solid var(--line);border-radius:var(--r);overflow:hidden}
.mfrow{padding:12px;border-bottom:1px solid var(--line-3);font-size:15px;cursor:pointer}
.mfrow:last-child{border-bottom:none}
.mfrow:active{background:var(--surf-2)}
.mfrow small{color:var(--ink-4);font-size:12px}
.mitem{background:var(--surf);border:1px solid var(--line);border-radius:var(--r);padding:12px;margin-top:7px;box-shadow:var(--sh-xs)}
.miname{font-weight:500;font-size:14px;display:flex;align-items:center;gap:6px}
.miname small{color:var(--ink-4);font-weight:400}
.mx{margin-left:auto;background:none;border:none;color:var(--bad);font-size:16px}
.mqty{display:flex;gap:8px;margin-top:10px}
.mstep{flex:1;text-align:center}
.mstep span{font-size:11px;color:var(--ink-3)}
.mstep div{display:flex;align-items:center;justify-content:center;gap:6px;margin-top:4px}
.mstep button{width:34px;height:34px;border-radius:var(--r-sm);border:1px solid var(--line-2);background:var(--surf);font-size:17px;color:var(--ink)}
.mstep button:active{background:var(--surf-3)}
.mstep b{min-width:26px;font-size:16px;font-variant-numeric:tabular-nums}
.mtot{text-align:right;font-size:12px;color:var(--ink-3);margin-top:8px}
.mhint{color:var(--ink-4);font-size:13px;text-align:center;padding:16px;line-height:1.5}
.mbtn{background:var(--acc);color:#fff;border:none;border-radius:var(--r);padding:15px;font-size:16px;font-weight:600;margin-top:16px}
.mbtn:active{background:var(--acc-d)}
.mbtn:disabled{opacity:.5}
.mbal{background:var(--surf);border:1px solid var(--line);border-radius:var(--r);padding:13px;font-size:15px;margin:8px 0;box-shadow:var(--sh-xs)}
.mledrow{display:flex;justify-content:space-between;align-items:center;background:var(--surf);border:1px solid var(--line);border-radius:var(--r);padding:11px 12px;margin-top:7px;font-size:14px}
.mledrow small{display:block;color:var(--ink-4);font-size:11.5px}

@media (max-width:640px){
  .shell{grid-template-columns:44px 1fr}
  :root{--rail-w:44px}
  .ric{width:32px;height:32px}
  .desc{min-width:150px;max-width:150px;left:76px}
  .gridwrap{max-height:calc(100vh - 300px);margin:0 8px}
  .split{padding:0 8px 10px}
  .toolbar{padding:10px 8px 6px}
  .addpanel{margin:0 8px 10px}
}
`;
