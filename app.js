/* Plant Setup Guide: data loading, saved project, table and document renderers, router. */
(function () {
"use strict";
const $ = (s, r) => (r || document).querySelector(s), $$ = (s, r) => [...(r || document).querySelectorAll(s)];
const esc = (s) => String(s === null || s === undefined ? "" : s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const slug = (s) => String(s).toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "");
const SECT = {
  cement: { n: "Cement", x: "Cement", a: "cement plant" },
  steel: { n: "Integrated steel", x: "Steel", a: "integrated steel plant" },
  chemical: { n: "Chemical", x: "Chemical", a: "chemical plant" },
  petrochemical: { n: "Petrochemical", x: "Petrochemical", a: "petrochemical complex" },
  energy: { n: "Captive power, WHRS and renewables", x: "energy", a: "captive power, WHRS or renewable project" },
};
const STATES = ["Gujarat", "Rajasthan", "Maharashtra", "Andhra Pradesh", "Odisha", "Chhattisgarh", "Karnataka"];
const WBN = { d2: "Approval tracker", d3: "Incentive model", d4: "Compliance roadmap", d5: "Risk matrix" };

/* ---------- saved project ---------- */
const KEY = "plant-setup-guide-v1";
let memoryOK = true;
const fresh = () => ({ v: 1, sector: "cement", state: "Rajasthan", ptype: "Greenfield", route: null, start: 46388, mode: "sample", status: null, con: {}, ed: {}, sc: [], site: {}, acts: {}, chat: {} });
let P = fresh();
function readSaved() { try { const t = localStorage.getItem(KEY); if (t) P = Object.assign(fresh(), JSON.parse(t)); } catch (e) { memoryOK = false; } }
let warned = false;
function save(msg) {
  try { localStorage.setItem(KEY, JSON.stringify(P)); if (msg) say(msg); }
  catch (e) { memoryOK = false; if (!warned) { warned = true; say("This browser is not keeping entries. Use Export on the Library page to save them to a file."); } }
}
const today = () => { const d = new Date(); return XL.toSerial(d.getFullYear(), d.getMonth(), d.getDate()); };
const iso = (n) => (typeof n === "number" ? XL.toDate(n).toISOString().slice(0, 10) : "");
const unIso = (s) => { const m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(s); return m ? XL.toSerial(+m[1], +m[2] - 1, +m[3]) : null; };
const dt = (n) => (typeof n === "number" && n > 0 ? XL.toDate(n).toLocaleDateString("en-GB", { day: "numeric", month: "short", year: "numeric", timeZone: "UTC" }) : "–");
const nf = (n, d) => Number(n).toLocaleString("en-IN", { maximumFractionDigits: d || 0, minimumFractionDigits: d || 0 });
const cr = (n) => (n < 0 ? "−₹" : "₹") + nf(Math.abs(Math.round(n))) + " Cr";

/* ---------- workbooks: every edit is a cell override, project choices are pushed into the setup cells ---------- */
const LINK = {
  d2: { "Setup!C5": "state", "Setup!C6": "ptype", "Setup!C7": "route", "Setup!C8": "start", "Setup!C9": "conGF", "Setup!C10": "conBF", "Setup!C11": "status" },
  d4: { "Setup!C5": "state", "Setup!C6": "ptype", "Setup!C7": "route", "Setup!C8": "start", "Setup!C9": "conGF", "Setup!C10": "conBF", "Setup!C11": "status" },
  d3: { "Inputs!C5": "ptype", "Inputs!C7": "state", "Deadline Check!C4": "start" },
  d5: { "Setup!C5": "state", "Setup!C6": "ptype" },
};
const LINK_E = { "Inputs!C19": "state" };
const link = (k, ref, s) => (k === "d3" && s === "energy" ? LINK_E[ref] : LINK[k][ref]);
const D4COL = { L: "X", M: "Y", N: "Z", O: "AA", Q: "AK" };
const books = {};
const eds = (s, k) => ((P.ed[s] = P.ed[s] || {})[k] = P.ed[s][k] || {});
const colB = (w, sheet, from) => { const o = {}; const c = w.sheets[sheet]; for (let r = from; r < 400; r++) { const v = c["B" + r]; if (v && v[0] !== null && v[0] !== undefined) o[v[0]] = r; } return o; };
async function book(s, k) {
  const id = s + k;
  if (!books[id]) books[id] = SITE.load("wb/" + k + "-" + s).then((d) => { const w = new XL.Workbook(d); w.k = k; w.s = s; w.sig = "{}"; w.dv = {}; for (const h of d.sheets) { const pas = /^(Dashboard|Read Me|Scales)$/.test(h.n); for (const a in h.c) { const c = h.c[a]; if (c[3] === "FFF2CC" && (pas || typeof c[0] === "string" && /^(Yellow|Orange)/.test(c[0])) && !h.dv.some((v) => v.r === a)) c[3] = "FFE699"; } }
    for (const h of d.sheets) w.dv[h.n] = h.dv.map((v) => ({ f: v.f, a: v.r.split(" ").map(XR) })); if (k === "d2") w.rows = colB(w, "Tracker", 5); if (k === "d4") w.rows = colB(w, "Approval Tracker", 5); return w; });
  const w = await books[id];
  let other = {};
  if (k === "d4") other.d2 = await book(s, "d2");
  if (k === "d3" && s !== "energy") other.d4 = await book(s, "d4");
  if (k === "d5" && s !== "energy") other.d3 = await book(s, "d3");
  const o = pushes(s, k, w, other), sig = JSON.stringify(o);
  if (sig !== w.sig) { w.reset(); w.nmv = {}; Object.assign(w.over, o); w.sig = sig; }
  return w;
}
const XR = (r) => { const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(r); return [XL.colNum(m[1]), +m[2], XL.colNum(m[3] || m[1]), +(m[4] || m[2])]; };
function pushes(s, k, w, other) {
  const o = {}, own = P.mode === "own", con = P.con[s] || {};
  if (k === "d2" || k === "d4") {
    o["Setup!C5"] = P.state; o["Setup!C6"] = P.ptype; if (P.route) o["Setup!C7"] = P.route; o["Setup!C8"] = P.start;
    if (con.conGF) o["Setup!C9"] = con.conGF; if (con.conBF) o["Setup!C10"] = con.conBF;
    if (P.status || own) o["Setup!C11"] = P.status || today();
  }
  if (k === "d2" && own) for (const id in w.rows) { const r = w.rows[id]; o["Tracker!X" + r] = "Not started"; for (const c of ["Y", "Z", "AA", "AK"]) o["Tracker!" + c + r] = null; }
  if (k === "d4") {
    const T = other.d2;
    for (const id in w.rows) { const r = w.rows[id], q = T.rows[id]; if (!q) continue; for (const c in D4COL) { let v = T.get("Tracker", D4COL[c] + q); if (v === "In preparation") v = "Not started"; o["Approval Tracker!" + c + r] = v; } }
    if (own) {
      const c1 = w.sheets["Post-COD Obligations"], c2 = w.sheets.Calendar;
      for (const a in c1) { const m = /^I(\d+)$/.exec(a); if (m && +m[1] > 4) { o["Post-COD Obligations!" + a] = "Pending"; o["Post-COD Obligations!J" + m[1]] = null; } }
      for (const a in c2) { const m = /^H(\d+)$/.exec(a); if (m && +m[1] > 4) { o["Calendar!" + a] = "Pending"; o["Calendar!I" + m[1]] = null; } }
      const t = new XL.Workbook(w.data); Object.assign(t.over, o, eds(s, "d4")); const g = gates(t), y = XL.toDate(g[3].date).getUTCFullYear() + 1;
      o["Setup!C12"] = y; o["Setup!C13"] = today();
    }
  }
  if (k === "d3") {
    if (s === "energy") o["Inputs!C19"] = P.state;
    else {
      o["Inputs!C5"] = P.ptype; o["Inputs!C7"] = P.state; o["Deadline Check!C4"] = P.start;
      STATES.forEach((_, i) => { const c = XL.colStr(3 + i); o["Deadline Check!C" + (7 + i)] = other.d4.get("State Benchmark", c + 6); o["Deadline Check!D" + (7 + i)] = other.d4.get("State Benchmark", c + 9); });
    }
  }
  if (k === "d5") {
    o["Setup!C5"] = P.state; o["Setup!C6"] = P.ptype;
    const e = eds(s, "d3"); // cost of delay follows changed project costs at the 1% a month used in the files
    for (const [c, r] of [["C", 7], ["D", 8]]) if ([10, 11, 12, 13].some((n) => "Inputs!" + c + n in e)) { let t = 0; for (const n of [10, 11, 12, 13]) t += +other.d3.get("Inputs", c + n) || 0; o["Setup!C" + r] = Math.round(t / 100 * 10) / 10; }
  }
  return Object.assign(o, eds(s, k));
}
function gates(w) { const g = P.ptype === "Brownfield" ? "Roadmap BF" : "Roadmap GF"; const out = []; const c = w.sheets[g]; for (let r = 20; r < 70; r++) if (c["B" + r] && /^G\d$/.test(c["B" + r][0])) out.push({ id: c["B" + r][0], d: w.get(g, "C" + r), month: w.get(g, "G" + r), date: w.get(g, "H" + r), act: w.get(g, "F" + r) }); return out; }
async function edit(k, ref, v, s) {
  s = s || P.sector;
  if (k === "d4" && /^Approval Tracker!(L|M|N|O|Q)\d+$/.test(ref)) { const w4 = await book(s, "d4"), w2 = await book(s, "d2"), m = /!([A-Z]+)(\d+)/.exec(ref); const id = Object.keys(w4.rows).find((x) => w4.rows[x] === +m[2]); k = "d2"; ref = "Tracker!" + D4COL[m[1]] + w2.rows[id]; }
  const l = link(k, ref, s);
  if (l) { if (l === "conGF" || l === "conBF") (P.con[s] = P.con[s] || {})[l] = v; else P[l] = v; }
  else {
    eds(s, k)[ref] = v;
    const w = await book(s, k), m = /^(.+)!([A-Z]+\d+)$/.exec(ref), c = w.sheets[m[1]][m[2]];
    if (P.mode === "sample" && c && !c[1] && (c[0] === v || (c[0] === null && (v === null || v === "")))) delete eds(s, k)[ref];
  }
}
function isEdited(k, ref) { return link(k, ref, P.sector) ? false : ref in eds(P.sector, k); }

/* ---------- key figures, used by the project bar, the compare page, the actions and the chat ---------- */
async function facts(s) {
  s = s || P.sector;
  const [d2, d3, d4, d5] = await Promise.all(["d2", "d3", "d4", "d5"].map((k) => book(s, k)));
  const bf = P.ptype === "Brownfield", en = s === "energy", F = { s, d2, d3, d4, d5, bf, st: {} };
  F.cost = d5.get("Setup", "C13");
  STATES.forEach((n, i) => {
    const r = 11 + i, c = XL.colStr(3 + i), e = XL.colStr(5 + i), x = {};
    x.npv = d3.get("Dashboard", (en ? "E" : "M") + r) || 0; x.opt = en ? "" : d3.text("Dashboard", "P" + r);
    x.months = d4.get("State Benchmark", c + (bf ? 9 : 6));
    if (!en) { x.dl = d3.text("Deadline Check", "H" + (7 + i)); x.limit = d3.get("Deadline Check", "F" + (7 + i)); x.margin = d3.get("Deadline Check", "G" + (7 + i)); x.prod = d3.get("Deadline Check", "E" + (7 + i)); x.rule = d3.text("Deadline Check", "I" + (7 + i)); }
    else x.captive = d3.get("Dashboard", "I" + r);
    x.i = i; x.col5 = e; F.st[n] = x;
  });
  const sc = d5.sheets["State Comparison"]; let rh = 0, rd = 0;
  for (const a in sc) { const v = sc[a][0]; if (a[0] === "C" && typeof v === "string") { if (v.startsWith("Critical + High")) rh = +a.slice(1); if (v.startsWith("Expected delay, sum")) rd = +a.slice(1); } }
  const fast = Math.min(...STATES.map((n) => F.st[n].months)); F.fast = fast;
  STATES.forEach((n) => { const x = F.st[n]; x.ch = d5.get("State Comparison", x.col5 + rh); x.ed = d5.get("State Comparison", x.col5 + rd); x.elig = en ? true : x.opt !== "Not eligible"; x.time = (x.months - fast) * F.cost; x.net = x.npv - x.time; x.late = !en && /late/i.test(x.dl); });
  F.rank = STATES.slice().sort((a, b) => (F.st[b].npv > 0) - (F.st[a].npv > 0) || F.st[b].net - F.st[a].net);
  F.scope = d2.get("Dashboard", "G5"); F.confirm = d2.get("Dashboard", "I5"); F.me = F.st[P.state]; F.gates = gates(d4);
  F.crit = d5.get("Dashboard", "I5"); F.risks = d5.get("Dashboard", "F5");
  F.fci = en ? d3.get("Inputs", "C11") : d3.get("Dashboard", "D5");
  return F;
}
/* rows of the approval tracker as objects */
const TC = { id: "B", track: "D", phase: "E", area: "F", name: "G", when: "H", level: "I", auth: "J", time: "L", valid: "M", applies: "N", resp: "O", acc: "P", pre: "Q", preS: "R", unlocks: "S", act: "T", start: "U", target: "V", path: "W", status: "X", applied: "Y", approved: "Z", until: "AA", days: "AB", risks: "AC", score: "AD", rating: "AE", bott: "AF", flag: "AG", rag: "AH", esc: "AI", folder: "AJ", rem: "AK", pri: "CE" };
function tracker(w) {
  const o = []; for (const id in w.rows) { const r = w.rows[id], x = { r }; for (const f in TC) x[f] = w.get("Tracker", TC[f] + r); x.unlocks = +x.unlocks || 0; const p = String(x.name).split("\n"); x.n = p[0]; x.law = p.slice(1).join(" "); o.push(x); }
  return o;
}

/* ---------- links on ids ---------- */
const CORE = () => SITE.d.core;
function linkify(t, ids) {
  let h = esc(t).replace(/\bAP-(\d{3})\b/g, '<a href="#approvals-ap-$1">AP-$1</a>').replace(/\b((?:R\d\d|BF-\d\d|CEM-\d\d|STL?-\d\d|CHM?-\d\d|PET-\d\d|PCH-\d\d|ENE?-\d\d|EN-\d\d))\b/g, (m) => (riskIds.has(m) ? '<a href="#risks-' + m.toLowerCase() + '">' + m + "</a>" : m)).replace(/\bA\d\d\b/g, (m) => '<a href="#timeline-' + m.toLowerCase() + '">' + m + "</a>");
  if (ids) { const M = CORE().maps[P.sector]; h = h.replace(/(^|[\s,(;>])([A-Z]{1,2}-?[A-Z]?\d{1,2})(?=$|[\s,):;.])/g, (m, a, b) => (M[b] || trackIds.has(b) ? a + '<a href="#approvals-' + b.toLowerCase() + '">' + b + "</a>" : m)); }
  return h;
}
let riskIds = new Set(), trackIds = new Set();
const CH = {
  ok: ["Approved", "Done", "Complete", "Inside", "Qualifies", "Met", "Filed", "Green", "Closed", "On track", "OK", "Low", "Yes"],
  bad: ["Late", "Overdue", "Expired", "Blocked", "Critical", "Red", "Not eligible", "Not met", "Fails", "Does not qualify", "Level 4", "Level 3"],
  warn: ["Query raised", "Query open", "Amber", "High", "Renewal due", "Start now", "Due soon", "Due now", "Near-critical", "Level 2"],
  mid: ["Applied", "In preparation", "In progress", "Medium", "Confirm", "Confirm applicability", "To be confirmed", "Check", "Level 1", "Verify"],
};
const CMAP = {}; for (const k in CH) for (const v of CH[k]) CMAP[v.toLowerCase()] = k;
const chip = (t) => '<span class="chip ' + (CMAP[String(t).toLowerCase()] || "") + '">' + esc(t) + "</span>";

/* ---------- editable cells and tables ---------- */
function listOf(w, sheet, col, row) {
  for (const v of w.dv[sheet] || []) if (v.a.some((a) => col >= a[0] && col <= a[2] && row >= a[1] && row <= a[3])) { const f = v.f.replace(/^=/, ""); if (f[0] === '"') return f.slice(1, -1).split(","); return w.name(f).flat().filter((x) => x !== null && x !== ""); }
  return null;
}
const canEdit = (c) => c && !c[1] && (c[3] === "FFF2CC" || c[3] === "FCE4D6");
function field(w, sheet, ref, label) {
  const c = w.sheets[sheet][ref], m = XR(ref), v = w.get(sheet, ref), full = sheet + "!" + ref, L = listOf(w, sheet, m[0], m[1]), fmt = c[2] || "";
  const at = ' class="inp" data-k="' + w.k + '" data-ref="' + esc(full) + '" aria-label="' + esc(label || ref) + '"';
  if (L) return "<select" + at + ">" + (v === null || v === "" ? '<option value=""></option>' : "") + L.map((x) => "<option" + (String(x) === String(v) ? " selected" : "") + ">" + esc(x) + "</option>").join("") + "</select>";
  if (XL.isDateFmt(fmt)) return '<input type="date"' + at + ' value="' + iso(v) + '">';
  if (typeof v === "number" || (v === null && fmt) || (v === "" && fmt)) { const p = /%/.test(fmt); return '<input type="number" step="any"' + at + (p ? ' data-pct="1"' : "") + ' value="' + (typeof v === "number" ? +(p ? v * 100 : v).toFixed(6) : "") + '">' + (p ? " %" : ""); }
  return '<input type="text"' + at + ' value="' + esc(v) + '">';
}
const HDR = "1F3864";
function hidden(w, sheet) { const d = w.data.sheets.find((s) => s.n === sheet), h = new Set(); for (const x of d.x || []) h.add(typeof x === "string" ? XL.colNum(x) : x); return h; }
/* split a sheet into titled tables and notes */
function regions(w, sheet) {
  const d = w.data.sheets.find((s) => s.n === sheet), c = d.c, hid = hidden(w, sheet); const rows = {}; let max = 0;
  for (const a in c) { const m = /^([A-Z]+)(\d+)$/.exec(a), n = XL.colNum(m[1]); if (hid.has(n)) continue; (rows[m[2]] = rows[m[2]] || []).push(n); if (+m[2] > max) max = +m[2]; }
  for (const r in rows) rows[r].sort((a, b) => a - b);
  const span = {}; for (const m of d.m || []) { const a = XR(m); if (a[1] === a[3]) span[XL.colStr(a[0]) + a[1]] = a[2]; }
  const out = [], used = new Set(), G = (n, r) => c[XL.colStr(n) + r], T = (n, r) => w.text(sheet, XL.colStr(n) + r);
  const segs = (r) => { const s = []; for (const n of rows[r] || []) { const q = G(n, r); if (!q || q[3] !== HDR || q[1] && !T(n, r)) continue; const e = span[XL.colStr(n) + r] || n, l = s[s.length - 1]; if (l && n <= l.e + 1) { l.h.push(n); l.e = e; } else s.push({ h: [n], e }); } return s; };
  for (let r = 1; r <= max; r++) {
    const S = segs(r);
    for (const s of S) {
      const t = { type: "table", r, sheet, cols: s.h.map((n) => ({ n, c: XL.colStr(n), t: T(n, r) })), rows: [], c1: s.h[0], c2: s.e }; used.add(r);
      for (let q = r + 1; q <= max + 1; q++) {
        if (s.h.some((n) => { const z = G(n, q); return z && z[3] === HDR; })) break;
        const vals = s.h.map((n) => (G(n, q) ? T(n, q) : "")), any = vals.some((v) => v !== "") || s.h.some((n) => canEdit(G(n, q)));
        if (!any) { if (t.rows.length || q > r + 1) break; else continue; }
        const f = G(s.h[0], q), only = vals.filter((v) => v !== "").length === 1 && vals[0] !== "" && !s.h.slice(1).some((n) => canEdit(G(n, q)));
        if (only && !(f && f[3]) && s.h.length > 2 && vals[0].length > 60) break; // a note under the table
        t.rows.push({ r: q, g: only && f && /D9E1F2|EEF3FA/.test(f[3] || ""), tot: !only && f && f[3] === "D9E1F2" }); used.add(q + ":" + s.h[0]); (t.set = t.set || new Set()).add(q);
      }
      out.push(t);
    }
  }
  // free text
  for (let r = 1; r <= max; r++) {
    if (used.has(r)) continue;
    const seg = out.filter((t) => t.type === "table" && t.set && t.set.has(r));
    const ns = (rows[r] || []).filter((n) => !seg.some((t) => n >= t.c1 && n <= t.c2)); if (!ns.length) continue;
    const parts = ns.map((n) => ({ n, t: T(n, r), b: G(n, r)[4], e: canEdit(G(n, r)), bg: G(n, r)[3] })).filter((p) => p.t !== "" || p.e); if (!parts.length) continue;
    out.push({ type: "text", r, parts });
  }
  return out.sort((a, b) => a.r - b.r || (a.type === "text" ? -1 : 1));
}
const idCol = /^(id|no\.?|approvals?.*|.*approvals|d1 .*|prereq.*|predecessors|next open step|roadmap activity|targets?)$/i;
function cell(w, sheet, col, r, o) {
  const ref = col.c + r, c = w.sheets[sheet][ref], me = o.me === col.n ? " me" : "";
  if (!c) return '<td class="' + me + '"></td>';
  if (canEdit(c) && !o.ro) return '<td class="' + (c[3] === "FCE4D6" ? "unv " : "") + (isEdited(w.k, sheet + "!" + ref) ? "edited " : "") + me + '">' + field(w, sheet, ref, col.t.replace(/\n/g, " ") + ", " + (o.lab ? w.text(sheet, o.lab + r) : ref)) + "</td>";
  let v = w.get(sheet, ref), t = w.text(sheet, ref); if (v === true) t = /unlocks/i.test(col.t) ? "1" : "Yes"; if (v === false) t = /unlocks/i.test(col.t) ? "0" : "No";
  if (o.link && o.link[col.t]) return '<td class="' + me + '">' + o.link[col.t](v, r) + "</td>";
  if (typeof v === "number") return '<td class="n' + me + '">' + esc(t) + "</td>";
  const k = CMAP[t.toLowerCase()]; if (k && !/^(yes|low)$/i.test(t) && t.length < 24) return '<td class="' + me + '">' + chip(t) + "</td>";
  return '<td class="' + (t.length > 160 ? "ww" : t.length > 60 ? "w" : t.length > 22 ? "md" : "") + me + '">' + linkify(t, idCol.test(col.t)) + "</td>";
}
const isNum = (w, t, c, rows) => { let n = 0, o = 0; for (const r of rows.slice(0, 8)) { if (r.g) continue; const v = w.get(t.sheet, c.c + r.r), d = w.sheets[t.sheet][c.c + r.r]; if (canEdit(d)) o++; else if (typeof v === "number") n++; else if (v !== null && v !== "") o++; } return n > o; };
const FS = {};
function table(w, t, o) {
  o = o || {}; const id = (o.id || w.k + "-" + slug(t.sheet) + "-" + t.r);
  let cols = t.cols.filter((c) => c.t !== "" || !o.id); if (o.hide) cols = cols.filter((c) => !o.hide.includes(c.t)); if (o.cols) cols = o.cols.map((n) => cols.find((c) => c.t === n)).filter(Boolean);
  const meC = cols.find((c) => c.t === P.state), oo = Object.assign({ me: meC && meC.n, lab: cols[1] ? cols[Math.min(1, cols.length - 1)].c : cols[0].c }, o);
  let rows = t.rows; if (o.rows) rows = rows.filter((r) => r.g || o.rows(r.r)); 
  const f = FS[id] || "", big = rows.length > 12;
  let h = "";
  if (big || o.csv) h += '<div class="tools">' + (big ? '<label class="fld">Filter this table<input class="inp" type="search" data-filter="' + id + '" value="' + esc(f) + '" placeholder="Type a word"></label>' : "<span></span>") + '<span class="row"><span class="cnt" data-cnt="' + id + '">' + rows.filter((r) => !r.g).length + ' rows</span><button type="button" class="btn s" data-csv="' + id + '">Download as CSV</button></span></div>';
  h += '<div class="tw" tabindex="0" role="region" aria-label="' + esc(o.label || t.sheet) + '"><table id="' + id + '"><thead><tr>' + cols.map((c) => '<th scope="col" class="' + (oo.me === c.n ? "me" : "") + (isNum(w, t, c, rows) ? " n" : "") + '">' + esc(o.ren && o.ren[c.t] || c.t) + "</th>").join("") + "</tr></thead><tbody>";
  for (const r of rows) {
    if (r.g) { h += '<tr class="grp"><th scope="rowgroup" colspan="' + cols.length + '">' + esc(w.text(t.sheet, t.cols[0].c + r.r)) + "</th></tr>"; continue; }
    const st = cols.some((c) => c.t === "State" && w.text(t.sheet, c.c + r.r) === P.state);
    h += "<tr" + (r.tot ? ' class="tot"' : st ? ' class="mine"' : "") + (o.attr ? o.attr(r.r) : "") + ">" + cols.map((c, i) => { const x = cell(w, t.sheet, c, r.r, oo); return st && i === 0 ? x.replace('class="', 'class="me ') : x; }).join("") + "</tr>";
  }
  return h + "</tbody></table></div>";
}
/* whole sheet as headings, notes and tables */
function sheet(w, name, o) {
  o = o || {}; let h = "", R = regions(w, name).filter((x) => !(x.type === "text" && x.r <= (o.from || 1)));
  let li = null;
  for (const x of R) {
    if (o.skip && o.skip(x)) continue;
    if (x.type === "table") { li = null; if (x.rows.length) h += table(w, x, o); continue; }
    const p = x.parts, first = p[0];
    if (p.length === 1 && !first.e) {
      if (first.b && first.t.length < 110 && x.r > 2 || /^[A-Z]\. /.test(first.t) && first.t.length < 130) h += "<h2>" + esc(first.t.replace(/^[A-Z]\. /, "")) + "</h2>";
      else h += '<p class="' + (x.r === 2 ? "lead" : "note") + '">' + linkify(first.t) + "</p>";
    } else h += '<p class="row">' + p.map((q) => { const ref = XL.colStr(q.n) + x.r; return q.e ? field(w, name, ref, p[0].t) : q.bg && !q.b ? "<b>" + esc(q.t) + "</b>" : "<span>" + linkify(q.t) + "</span>"; }).join(" ") + "</p>";
  }
  return h;
}
function region(w, name, headerRow, n) { return regions(w, name).filter((t) => t.type === "table" && t.r === headerRow)[n || 0]; }
/* sheet exactly as laid out in Excel */
function gridSheet(w, name) {
  const d = w.data.sheets.find((s) => s.n === name), hid = hidden(w, name), rows = {}; let mc = 1, mr = 1;
  for (const a in d.c) { const x = XR(a); if (hid.has(x[0])) continue; const v = d.c[a]; if (!canEdit(v) && w.text(name, a) === "") continue; (rows[x[1]] = rows[x[1]] || {})[x[0]] = a; mc = Math.max(mc, x[0]); mr = Math.max(mr, x[1]); }
  const cols = []; for (let i = 1; i <= mc; i++) if (!hid.has(i)) cols.push(i);
  const sp = {}, cov = new Set(); for (const m of d.m || []) { const a = XR(m), n = cols.filter((c) => c >= a[0] && c <= a[2]).length; sp[XL.colStr(a[0]) + a[1]] = [n, a[3] - a[1] + 1]; for (let r = a[1]; r <= a[3]; r++) for (let q = a[0]; q <= a[2]; q++) if (r !== a[1] || q !== a[0]) cov.add(q + ":" + r); }
  const BG = { "1F3864": "background:var(--lead);color:var(--bg);font-weight:600", D9E1F2: "background:var(--t2);font-weight:600", EEF3FA: "background:var(--alt)", C00000: "background:var(--heat3);color:#fff", FFC000: "background:var(--heat2)", "70AD47": "background:var(--okb)", "2E75B6": "background:var(--infob)", F4B183: "background:var(--heat2)", FFE699: "background:var(--midb)", C6EFCE: "background:var(--okb)" };
  let h = '<div class="tw grid-sheet" tabindex="0" role="region" aria-label="' + esc(name) + ' sheet"><table><thead><tr><th class="ax"></th>' + cols.map((c) => '<th class="ax" scope="col">' + XL.colStr(c) + "</th>").join("") + "</tr></thead><tbody>";
  for (let r = 1; r <= mr; r++) {
    if (!rows[r]) continue; h += '<tr><th class="ax" scope="row">' + r + "</th>";
    for (const q of cols) { if (cov.has(q + ":" + r)) continue; const a = XL.colStr(q) + r, s = sp[a], c = rows[r][q] && d.c[a], at = s ? (s[0] > 1 ? ' colspan="' + s[0] + '"' : "") + (s[1] > 1 ? ' rowspan="' + s[1] + '"' : "") : ""; if (!c) { h += "<td" + at + "></td>"; continue; } const v = w.get(name, a); let ex = at; if (!s && typeof v === "string" && v.length > 24) { let k = cols.indexOf(q), z = 1; while (k + z < cols.length && !rows[r][cols[k + z]] && !cov.has(cols[k + z] + ":" + r)) z++; if (z > 1) { ex = ' colspan="' + z + '"'; for (let j = 1; j < z; j++) cov.add(cols[k + j] + ":" + r); } } h += "<td" + ex + ' class="' + (typeof v === "number" ? "n" : "") + (canEdit(c) && isEdited(w.k, name + "!" + a) ? " edited" : "") + (c[3] === "FCE4D6" ? " unv" : "") + '" style="' + (BG[c[3]] || (c[4] ? "font-weight:650" : "")) + '">' + (canEdit(c) ? field(w, name, a, name + " " + a) : esc(v === true ? "Yes" : v === false ? "No" : w.text(name, a))) + "</td>"; }
    h += "</tr>";
  }
  return h + "</tbody></table></div>";
}

/* ---------- document blocks ---------- */
function plainTable(r, head, o) {
  o = o || {}; const n = Math.max(...r.map((x) => x.length)), mi = head ? r[0].indexOf(P.state) : -1; let h = '<div class="tw" tabindex="0" role="region" aria-label="' + esc(o.label || "Table") + '"><table>';
  if (head) h += "<thead><tr>" + r[0].map((c, i) => '<th scope="col" class="' + (i === mi ? "me" : "") + '">' + esc(c) + "</th>").join("") + "</tr></thead>";
  h += "<tbody>";
  for (const x of head ? r.slice(1) : r) {
    if (n > 2 && x[0] && !x.slice(1).some(Boolean)) { h += '<tr class="grp"><th colspan="' + n + '" scope="rowgroup">' + esc(x[0]) + "</th></tr>"; continue; }
    h += "<tr>" + x.map((c, i) => { const t = String(c); const k = CMAP[t.toLowerCase()]; const tag = i === 0 && n > 1 ? "th" : "td"; return "<" + tag + (tag === "th" ? ' scope="row"' : "") + ' class="' + (t.length > 160 ? "ww" : t.length > 60 ? "w" : t.length > 22 ? "md" : "") + (i === mi ? " me" : "") + '">' + (k && !/^(yes|low)$/i.test(t) ? chip(t) : linkify(t, head && idCol.test(r[0][i] || ""))) + "</" + tag + ">"; }).join("") + "</tr>";
  }
  return h + "</tbody></table></div>";
}
function blocks(b, o) {
  o = o || {}; let h = "";
  b.forEach((x, i) => {
    const id = o.base !== undefined ? ' id="s' + (o.base + i) + '"' : "";
    if (x.t === "table") h += plainTable(x.r, x.h, { label: o.title });
    else if (x.t === "img") h += '<img src="data:image/webp;base64,' + x.d + '" alt="' + esc(o.alt || "Figure from the source document; the figures behind it are in the tables on this page") + '" loading="lazy">';
    else if (x.t === "li") h += '<p class="li">' + linkify(x.x) + "</p>";
    else if (x.t === "box") h += '<div class="box">' + linkify(x.x) + "</div>";
    else if (x.t === "T") h += "<h2" + id + ">" + esc(x.x) + "</h2>";
    else if (x.t[0] === "h") h += (x.t === "h3" ? "<h3" : "<h2") + id + ' tabindex="-1">' + esc(x.x) + "</" + (x.t === "h3" ? "h3" : "h2") + ">";
    else h += "<p>" + linkify(x.x) + "</p>";
  });
  return h;
}
/* section of a document: from a heading that matches up to the next heading of the same or higher level */
function section(doc, re, o) {
  const L = { T: 0, h1: 1, h2: 2, h3: 3 }, b = doc.b, i = b.findIndex((x) => x.t in L && re.test(x.x)); if (i < 0) return null;
  let j = i + 1; while (j < b.length && !(b[j].t in L && L[b[j].t] <= L[b[i].t])) j++;
  return { i, title: b[i].x, p: b[i].p, b: b.slice(i + 1, j), href: "#library-" + doc.id + "-s" + i };
}
const docs = (s) => SITE.load("docs-" + (s || P.sector));
async function doc(id) { if (id === "d1-compendium") return CORE().comp; const m = /^d(\d)-(.+)$/.exec(id); return (await docs(m[2]))[+m[1] - 1]; }
const cite = (doc, p, href) => '<p class="src">Source: <a href="' + href + '">' + esc(doc.title) + ", page " + p + "</a></p>";

/* ---------- small charts ---------- */
function bars(items, o) {
  o = o || {}; const max = Math.max(1, ...items.map((x) => Math.abs(x.v))), top = o.low ? Math.min(...items.map((x) => x.v)) : Math.max(...items.map((x) => x.v));
  return '<ul class="bars' + (o.wide ? " wide" : "") + '">' + items.map((x) => '<li class="' + (x.n === P.state && !o.plain ? "me2" : x.v === top && !o.plain ? "best" : "") + '"><span>' + (x.href ? '<a href="' + x.href + '">' + esc(x.n) + "</a>" : esc(x.n)) + '</span><span class="t"><i style="width:' + Math.max(0, x.v) / max * 72 + '%"></i><b>' + esc(x.l) + "</b></span>" + (x.s ? "<small>" + esc(x.s) + "</small>" : "") + "</li>").join("") + "</ul>";
}
/* stacked bars: keys = [[name, colour or "gone"]], rows = {n, v:[…], l, href} */
const HUE = ["var(--red)", "var(--gold)", "var(--grn)", "var(--vio)", "var(--org)", "var(--rose)"];
const keyList = (keys) => '<ul class="key">' + keys.map((k) => '<li><i class="' + (k[1] === "gone" ? "gone" : "") + '"' + (k[1] === "gone" ? "" : ' style="background:' + k[1] + '"') + "></i>" + esc(k[0]) + "</li>").join("") + "</ul>";
function stacked(keys, rows, o) {
  o = o || {}; const max = Math.max(1, ...rows.map((r) => r.v.reduce((s, v) => s + Math.max(0, v), 0))), f = o.f || String;
  return (o.nokey ? "" : keyList(keys)) + '<ul class="bars' + (o.wide ? " wide" : "") + '">' + rows.map((r) => '<li class="' + (r.n === P.state ? "me2" : "") + '"><span>' + (r.href ? '<a href="' + r.href + '">' + esc(r.n) + "</a>" : esc(r.n)) + '</span><span class="t stk">' + r.v.map((v, i) => v > 0 ? '<i class="' + (keys[i][1] === "gone" ? "gone" : "seg") + '" data-tip="' + esc(r.n + ". " + keys[i][0] + ": " + f(v)) + '" style="width:' + v / max * (o.w || 72) + "%" + (keys[i][1] === "gone" ? "" : ";background:" + (r.c && i === 0 ? r.c : keys[i][1])) + '"></i>' : "").join("") + "<b>" + esc(r.l) + "</b></span></li>").join("") + "</ul>";
}
const more = (t, h) => '<details class="more"><summary>' + t + '</summary><div class="stack">' + h + "</div></details>";
const IC = {
  search: '<circle cx="11" cy="11" r="6.5"/><path d="M16 16l4.5 4.5"/>', menu: '<path d="M4 8h16M4 16h16"/>', close: '<path d="M6 6l12 12M18 6L6 18"/>',
  moon: '<path d="M20 14.5A8.5 8.5 0 0 1 9.5 4 8.5 8.5 0 1 0 20 14.5z"/>', sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2.5v2M12 19.5v2M2.5 12h2M19.5 12h2M5.300 5.300l1.400 1.400M17.300 17.300l1.400 1.400M5.300 18.700l1.400-1.400M17.300 6.700l1.400-1.400"/>',
  chat: '<path d="M12 3.5c5 0 9 3.300 9 7.5s-4 7.5-9 7.5c-1 0-2-.1-2.900-.4L4.5 20.5l1-3.800C3.900 15.300 3 13.300 3 11c0-4.200 4-7.5 9-7.5z"/><path d="M8 11h.01M12 11h.01M16 11h.01" stroke-width="2.6"/>',
  help: '<circle cx="12" cy="12" r="8.5"/><path d="M9.600 9.5a2.5 2.5 0 1 1 3.5 2.300c-.8.4-1.100.9-1.100 1.700M12 16.5h.01"/>', send: '<path d="M12 19V5M6 11l6-6 6 6"/>', again: '<path d="M4.5 12a7.5 7.5 0 1 0 2.300-5.400M4.5 4.5v3.800h3.800"/>',
  map: '<path d="M12 21s6.5-6 6.5-11a6.5 6.5 0 1 0-13 0c0 5 6.5 11 6.5 11z"/><circle cx="12" cy="10" r="2.300"/>', doc: '<path d="M6 3.5h8l4 4v13H6zM9 12h6M9 16h6"/>', time: '<path d="M4 6h9M8 12h10M5 18h7"/>', check: '<path d="M4 12.5l5 5L20 6.5"/>',
  coin: '<path d="M7 5h10M7 9h10M8 5c7 0 7 8 0 8H7l7 7"/>', shield: '<path d="M12 3.5l7.5 3v5.5c0 4.5-3 7.5-7.5 9-4.5-1.5-7.5-4.5-7.5-9V6.5z"/><path d="M12 8.5v4M12 15.800h.01"/>', cal: '<path d="M4 6h16v14H4zM4 10.5h16M8 3.5V7M16 3.5V7"/>', book: '<path d="M4 5c3-1 6-.5 8 1.5C14 4.5 17 4 20 5v13.5c-3-1-6-.5-8 1.5-2-2-5-2.5-8-1.5zM12 6.5V20"/>', down: '<path d="M6 9.5l6 6 6-6"/>',
};
const ic = (n) => '<svg class="i" viewBox="0 0 24 24" aria-hidden="true">' + IC[n] + "</svg>";

/* ---------- shell ---------- */
const TABS = [["start", "Start"], ["compare", "Compare"], ["approvals", "Approvals"], ["timeline", "Timeline"], ["tracker", "Tracker"], ["incentives", "Incentives"], ["risks", "Risks"], ["compliance", "Compliance"], ["actions", "Next actions"], ["sectors", "Sectors"], ["states", "States"], ["library", "Library"]];
const views = {};
const opt = (l, v) => l.map((x) => { const [a, b] = Array.isArray(x) ? x : [x, x]; return '<option value="' + esc(a) + '"' + (String(a) === String(v) ? " selected" : "") + ">" + esc(b) + "</option>"; }).join("");
const SO = Object.keys(SECT).map((k) => [k, SECT[k].n]), PO = [["Greenfield", "New plant"], ["Brownfield", "Expansion"]];
function bar() {
  const el = $("#proj"), a = document.activeElement, fk = el.contains(a) && a.dataset.p, L = (t) => "<span>" + t + "</span>";
  el.innerHTML = '<div class="proj-in"><button type="button" class="pick" data-act="pickbar" aria-expanded="' + el.classList.contains("open") + '">' + esc(SECT[P.sector].x === "energy" ? "Captive energy" : SECT[P.sector].n) + ", " + esc(P.state) + ", " + (P.ptype === "Brownfield" ? "expansion" : "new plant") + ic("down") + '</button><form aria-label="Your project"><label class="fld">' + L("Sector") + '<select data-p="sector">' + opt(SO, P.sector) + '</select></label><label class="fld">' + L("State") + '<select data-p="state">' + opt(STATES, P.state) + '</select></label><label class="fld">' + L("Project type") + '<select data-p="ptype">' + opt(PO, P.ptype) + '</select></label><label class="fld">' + L("Start date") + '<input type="date" data-p="start" value="' + iso(P.start) + '"></label></form><div class="figs" id="figs"></div></div>';
  if (fk) { const n = $('[data-p="' + fk + '"]', el); if (n) n.focus(); }
  facts().then((F) => {
    $("#figs").innerHTML = [["#approvals", F.scope, "approvals"], ["#timeline", F.me.months, "months"], ["#incentives", F.me.npv > 0 ? cr(F.me.npv) : "No", "incentives"], ["#risks", F.crit, "critical risks"]].map((x) => '<a href="' + x[0] + '"><b class="num">' + esc(x[1]) + "</b><span>" + x[2] + "</span></a>").join("");
  }).catch(() => {});
}
function shell() {
  $("#tabs").innerHTML = TABS.map((t) => '<li><a href="#' + t[0] + '"><span>' + t[1] + "</span></a></li>").join("");
  $("#menu").innerHTML = ic("menu"); $("#look").innerHTML = ic("search"); $(".askbtn").innerHTML = ic("chat") + "<span>Need help?</span>"; themeIcon();
  $("#foot").innerHTML = '<div><div><h2>Plant Setup Guide</h2><p>A live project by Kankala Rutwik, Poorvee Jain and Sanchi Ranka.</p></div><div><h2>What it rests on</h2><p>Files dated 27 December 2026, version 3.0. Check every approval with the issuing authority before you file. <a href="#library">Open the files</a></p></div><div><h2>Your entries</h2><p>Saved in this browser only. <a href="#library-saved">Export, import or clear them</a></p></div><div><h2>Take it with you</h2><p><a href="#brief">One-page project brief</a>, ready to print or save as PDF. State outlines: <a href="https://github.com/datameet/maps" rel="noopener">DataMeet</a>, CC BY 4.0.</p></div></div>';
}
const dark = () => document.documentElement.dataset.theme === "dark";
function themeIcon() { const b = $("#theme"); b.innerHTML = ic(dark() ? "sun" : "moon"); b.setAttribute("aria-label", dark() ? "Switch to light mode" : "Switch to dark mode"); b.title = b.getAttribute("aria-label"); }
let tm; function say(t) { $("#live").textContent = t; const e = $("#toast"); e.textContent = t; e.hidden = false; clearTimeout(tm); tm = setTimeout(() => (e.hidden = true), 3200); }
const next = (t, href, l) => '<div class="next"><p>' + t + '</p><a class="btn p" href="' + href + '">' + l + "</a></div>";
const sub = (view, list, cur) => '<nav aria-label="Sections of this tab"><ul class="sub">' + list.map((x) => '<li><a href="#' + view + (x[0] ? "-" + x[0] : "") + '"' + (x[0] === cur ? ' aria-current="page"' : "") + ">" + x[1] + "</a></li>").join("") + "</ul></nav>";

const menu = (v) => { const t = $(".tabs"), o = v === undefined ? !t.classList.contains("open") : v; t.classList.toggle("open", o); const b = $("#menu"); b.setAttribute("aria-expanded", o); b.innerHTML = ic(o ? "close" : "menu"); document.documentElement.style.overflow = o ? "hidden" : ""; };
let seq = 0, last = "";
const parse = () => { const h = decodeURIComponent(location.hash.slice(1)) || "start", i = h.indexOf("-"); return i < 0 ? [h, ""] : [h.slice(0, i), h.slice(i + 1)]; };
async function render(keep) {
  const me = ++seq, main = $("#main"); let [v, a] = parse(); if (!views[v]) { v = "start"; a = ""; }
  const y = scrollY, sc = keep ? $$(".tw", main).map((t) => [t.scrollLeft, t.scrollTop]) : [], ae = document.activeElement, fr = keep && ae && ae.dataset && (ae.dataset.ref ? '[data-ref="' + CSS.escape(ae.dataset.ref) + '"]' : ae.dataset.s ? '[data-s="' + CSS.escape(ae.dataset.s) + '"]' : ae.dataset.p && main.contains(ae) ? '#main [data-p="' + ae.dataset.p + '"]' : ""), op = keep ? $$("details", main).map((d) => d.open) : [];
  $$("#tabs a").forEach((x) => { if (x.hash === "#" + v) { x.setAttribute("aria-current", "page");  } else x.removeAttribute("aria-current"); });
  $("#proj").hidden = v === "start" || v === "brief"; if (!keep) menu(false);
  if (!keep && v !== last) main.innerHTML = '<p class="loading">Loading…</p>';
  let h; try { await Promise.all([SITE.load("core"), SITE.load("map")]); const w2 = await book(P.sector, "d2"), w5 = await book(P.sector, "d5"); trackIds = new Set(Object.keys(w2.rows)); riskIds = new Set(Object.keys(colB(w5, "Risk Register", 5))); h = await views[v](a); }
  catch (e) { console.error(e); h = "<h1>This page did not load</h1><p>" + esc(e.message) + '</p><p><button class="btn" data-act="reload">Try again</button></p>'; }
  if (me !== seq) return; main.innerHTML = h; last = v; main.classList.toggle("still", !!keep); if (!keep) { main.classList.remove("enter"); void main.offsetWidth; main.classList.add("enter"); }
  const h1 = $("h1", main); document.title = (h1 ? h1.textContent + " | " : "") + "Plant Setup Guide";
  $$("[data-filter]", main).forEach((i) => i.value && filter(i));
  if (keep) { if (op.length) $$("details", main).forEach((d, i) => { if (op[i] !== undefined) d.open = op[i]; }); $$(".tw", main).forEach((t, i) => { if (sc[i]) { t.scrollLeft = sc[i][0]; t.scrollTop = sc[i][1]; } }); scrollTo(0, y); if (fr) { const n = $(fr); if (n) n.focus({ preventScroll: true }); } }
  else { const m = /-s(\d+)$/.exec(a), t = m && $("#s" + m[1]); if (t) { t.scrollIntoView(); t.focus({ preventScroll: true }); } else { scrollTo(0, 0); if (started) main.focus({ preventScroll: true }); } }
  started = true;
}
let started = false;
async function changed(msg) { save(msg); APP.idx = null; bar(); await render(true); }

function filter(i) {
  const q = i.value.trim().toLowerCase().split(/\s+/).filter(Boolean), t = document.getElementById(i.dataset.filter); FS[i.dataset.filter] = i.value; if (!t) return; let n = 0;
  for (const r of t.tBodies[0].rows) { if (r.classList.contains("grp")) { r.hidden = q.length > 0; continue; } const s = [...r.cells].map((c) => { const f = $("select,input", c); return f ? f.value : c.textContent; }).join(" ").toLowerCase(); r.hidden = !q.every((x) => s.includes(x)); if (!r.hidden) n++; }
  const c = $('[data-cnt="' + i.dataset.filter + '"]'); if (c) c.textContent = n + (n === 1 ? " row" : " rows");
}
function download(name, text, type) { const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([text], { type: type || "text/plain" })); a.download = name; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000); }
function csv(id) {
  const t = document.getElementById(id), L = []; for (const r of t.rows) { if (r.hidden) continue; L.push([...r.cells].map((c) => { const f = $("select,input", c); let v = f ? f.value + (f.dataset.pct ? "%" : "") : c.innerText.trim(); if (/^[=+@]/.test(v) || /^-[^\d]/.test(v)) v = "'" + v; return '"' + v.replace(/"/g, '""') + '"'; }).join(",")); }
  download(id + "-" + P.sector + ".csv", "\ufeff" + L.join("\r\n"), "text/csv"); say("CSV downloaded");
}
const acts = {
  reload: () => location.reload(),
  async own() { P.mode = "own"; P.status = null; const e = P.ed[P.sector]; if (e && e.d2) for (const r in e.d2) if (/^Tracker!(X|Y|Z|AA|AK)\d/.test(r)) delete e.d2[r]; await changed("Tracker cleared. Every approval is now Not started and today is the status date."); },
  async sample() { P.mode = "sample"; P.status = null; await changed("The sample entries from the files are back."); },
  async clear() { P = fresh(); APP.P = P; await changed("Everything is back to the files as delivered."); },
  async clearsector() { delete P.ed[P.sector]; delete P.con[P.sector]; await changed("Your changes for this sector are cleared."); },
  export() { download("plant-setup-entries-" + iso(today()) + ".json", JSON.stringify(P, null, 1), "application/json"); say("Entries exported"); },
  import() { const i = document.createElement("input"); i.type = "file"; i.accept = ".json,application/json"; i.onchange = async () => { try { const o = JSON.parse(await i.files[0].text()); if (o.v !== 1 || !SECT[o.sector] || !STATES.includes(o.state)) throw 0; P = Object.assign(fresh(), o); APP.P = P; await changed("Entries imported"); } catch (e) { say("That file is not an export from this site. Nothing was changed."); } }; i.click(); },
};
acts.menu = () => menu();
acts.pickbar = (b) => { const o = $("#proj").classList.toggle("open"); b.setAttribute("aria-expanded", o); };
acts.theme = () => { const t = dark() ? "light" : "dark"; document.documentElement.dataset.theme = t; try { localStorage.setItem(KEY + "-theme", t); } catch (e) { /* stays for this visit */ } themeIcon(); };
/* quick search: results as you type, "/" or Ctrl K opens it */
let ft;
function finder() { const d = $("#finder"); if (!d.open) d.showModal(); const q = $("#q"); q.value = ""; q.focus(); hits(""); }
acts.finder = finder; acts.unfind = () => $("#finder").close();
async function hits(q) {
  const el = $("#hits"), n = q.toLowerCase(), row = (h, t, s) => '<a href="' + h + '">' + esc(t) + (s ? "<small>" + esc(s) + "</small>" : "") + "</a>";
  const pages = TABS.filter((t) => n && t[1].toLowerCase().includes(n)).map((t) => row("#" + t[0], t[1], "Page"));
  if (!q) { el.innerHTML = "<p>Go to</p>" + [["#compare", "Compare the seven states"], ["#approvals", "What you must file"], ["#tracker-register", "Update an approval’s status"], ["#incentives-deadline", "Check an incentive deadline"], ["#library", "Open the documents and Excel files"], ["#brief", "Print a one-page brief"]].map((x) => row(x[0], x[1])).join(""); return; }
  const R = await APP.search(q, 8); if ($("#q").value.trim() !== q) return;
  el.innerHTML = pages.join("") + R.map((r) => row(r.href, r.t.slice(0, 110), r.src)).join("") || "<p>Nothing matches. Try fewer or different words.</p>";
}
function wire() {
  addEventListener("keydown", (e) => { if ((e.key === "k" && (e.ctrlKey || e.metaKey)) || (e.key === "/" && !/^(INPUT|SELECT|TEXTAREA)$/.test(document.activeElement.tagName))) { e.preventDefault(); finder(); } if (e.key === "Escape" && $(".tabs").classList.contains("open")) { menu(false); $("#menu").focus(); } });
  $("#q").addEventListener("input", (e) => { clearTimeout(ft); const q = e.target.value.trim(); ft = setTimeout(() => hits(q), 160); });
  $("#finder").addEventListener("click", (e) => { if (e.target.id === "finder" || e.target.closest("#hits a")) $("#finder").close(); });
  const tip = $("#tip"), show = (e) => { const t = e.target.closest && e.target.closest("[data-tip]"); if (!t) { tip.hidden = true; return; } tip.textContent = t.dataset.tip; tip.hidden = false; const r = t.getBoundingClientRect(), w = tip.offsetWidth; tip.style.left = Math.max(8, Math.min(innerWidth - w - 8, r.left + r.width / 2 - w / 2)) + "px"; tip.style.top = (r.top > 60 ? r.top - tip.offsetHeight - 8 : r.bottom + 8) + "px"; };
  document.addEventListener("pointerover", show); document.addEventListener("focusin", show); addEventListener("scroll", () => (tip.hidden = true), { passive: true, capture: true });
  addEventListener("hashchange", () => { render(); });
  document.addEventListener("submit", (e) => { e.preventDefault(); if (e.target.id === "find") { APP.q = $("#q").value.trim(); if (APP.q) { $("#finder").close(); if (location.hash === "#search") render(); else location.hash = "search"; } } });
  document.addEventListener("click", (e) => {
    const s = e.target.closest("[data-skip]"); if (s) { e.preventDefault(); $("#main").focus(); $("#main").scrollIntoView(); return; }
    const c = e.target.closest("[data-csv]"); if (c) return csv(c.dataset.csv);
    const b = e.target.closest("[data-act]"); if (b && acts[b.dataset.act]) { e.preventDefault(); acts[b.dataset.act](b); return; }
    const l = e.target.closest("a[href^='#']"); if (l && l.hash === location.hash && l.hash) { render(); }
  });
  document.addEventListener("input", (e) => { if (e.target.dataset.filter) filter(e.target); });
  document.addEventListener("change", async (e) => {
    const t = e.target, d = t.dataset;
    if (d.p) { const v = d.p === "start" ? unIso(t.value) : t.value; if (v === null) return; if (d.p === "start" && (v < 43831 || v > 55153)) { say("Choose a start date between 2020 and 2050."); return bar(); } P[d.p] = v; return changed(); }
    if (d.ref) {
      let v = t.value; if (t.type === "date") v = unIso(v); else if (t.type === "number") { if (t.value === "" ) v = null; else v = +t.value / (d.pct ? 100 : 1); } else if (t.tagName === "SELECT" && v !== "" && !isNaN(v)) v = +v; else if (v === "") v = null;
      await edit(d.k, d.ref, v); return changed("Saved");
    }
    if (d.s) { const f = APP.set[d.s.split("|")[0]]; if (f) { f(d.s.split("|").slice(1), t.value, t); return changed(); } }
  });
}
const APP = window.APP = {
  $, $$, esc, slug, SECT, STATES, WBN, get P() { return P; }, set P(v) {}, book, books, facts, tracker, edit, linkify, chip, field, regions, region, table, sheet, gridSheet, plainTable, stacked, keyList, HUE, more, ic, blocks, section, docs, doc, cite, bars, views, sub, next, say, iso, unIso, dt, nf, cr, today, acts, set: {}, render, changed, save, opt, SO, PO, core: CORE, pushes, gates, TABS, colB, download, fresh, memory: () => memoryOK,
  get trackIds() { return trackIds; }, get riskIds() { return riskIds; },
  start() { readSaved(); APP.P = P; wire(); shell(); SITE.load("core").then(() => { bar(); render(); }).catch((e) => { $("#main").innerHTML = "<h1>The data did not load</h1><p>" + esc(e.message) + "</p>"; }); },
};
})();
