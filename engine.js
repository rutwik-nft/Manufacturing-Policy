/* Workbook engine.
   Runs the formulas of the project's own Excel files in the browser, so the
   analysis pages give the same answers as the workbooks. It supports exactly
   the functions those files use. */
(function (root) {
  "use strict";

  // ---------- helpers ----------
  const colNum = (s) => { let n = 0; for (const c of s) n = n * 26 + c.charCodeAt(0) - 64; return n; };
  const colStr = (n) => { let s = ""; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - r - 1) / 26; } return s; };
  class XErr { constructor(c) { this.code = c; } toString() { return this.code; } }
  const NA = new XErr("#N/A"), VALUE = new XErr("#VALUE!"), DIV0 = new XErr("#DIV/0!"), NUM = new XErr("#NUM!"), NAME = new XErr("#NAME?"), REF = new XErr("#REF!");
  const isErr = (v) => v instanceof XErr;
  // A range value: 2-D array wrapper
  class Arr { constructor(rows, r0, c0) { this.rows = rows; this.r0 = r0; this.c0 = c0; } get h() { return this.rows.length; } get w() { return this.rows[0] ? this.rows[0].length : 0; } flat() { return [].concat(...this.rows); } }
  const isArr = (v) => v instanceof Arr;
  const scalar = (v) => (isArr(v) ? (v.h ? v.rows[0][0] : null) : v);
  const num = (v) => {
    v = scalar(v);
    if (isErr(v)) throw v;
    if (v === null || v === undefined) return 0;
    if (v === "") throw VALUE;
    if (typeof v === "number") return v;
    if (typeof v === "boolean") return v ? 1 : 0;
    const n = Number(v); if (Number.isNaN(n)) throw VALUE; return n;
  };
  const str = (v) => { v = scalar(v); if (isErr(v)) throw v; if (v === null || v === undefined) return ""; if (typeof v === "boolean") return v ? "TRUE" : "FALSE"; if (typeof v === "number") return String(+v.toPrecision(15)); return String(v); };
  const bool = (v) => { v = scalar(v); if (isErr(v)) throw v; if (v === null || v === undefined) return false; if (typeof v === "boolean") return v; if (typeof v === "number") return v !== 0; if (/^true$/i.test(v)) return true; if (/^false$/i.test(v)) return false; throw VALUE; };
  const typeRank = (v) => (typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);
  function compare(a, b) {
    if (a === null || a === undefined) a = typeof b === "string" ? "" : typeof b === "boolean" ? false : 0;
    if (b === null || b === undefined) b = typeof a === "string" ? "" : typeof a === "boolean" ? false : 0;
    const ra = typeRank(a), rb = typeRank(b);
    if (ra !== rb) return ra - rb;
    if (ra === 1) { a = a.toLowerCase(); b = b.toLowerCase(); }
    return a < b ? -1 : a > b ? 1 : 0;
  }
  const round15 = (x) => (Number.isFinite(x) ? x : NUM);
  const OPS = {
    "+": (a, b) => round15(num(a) + num(b)), "-": (a, b) => round15(num(a) - num(b)),
    "*": (a, b) => round15(num(a) * num(b)), "/": (a, b) => { const d = num(b); if (d === 0) throw DIV0; return num(a) / d; },
    "^": (a, b) => round15(Math.pow(num(a), num(b))), "&": (a, b) => str(a) + str(b),
    "=": (a, b) => compare(a, b) === 0, "<>": (a, b) => compare(a, b) !== 0, "<": (a, b) => compare(a, b) < 0,
    ">": (a, b) => compare(a, b) > 0, "<=": (a, b) => compare(a, b) <= 0, ">=": (a, b) => compare(a, b) >= 0,
  };
  const safe = (fn) => { try { return fn(); } catch (e) { if (isErr(e)) return e; throw e; } };
  function map2(a, b, f) {
    if (!isArr(a) && !isArr(b)) { if (isErr(a)) throw a; if (isErr(b)) throw b; return f(a, b); }
    const h = Math.max(isArr(a) ? a.h : 1, isArr(b) ? b.h : 1), w = Math.max(isArr(a) ? a.w : 1, isArr(b) ? b.w : 1);
    const at = (x, r, c) => { if (!isArr(x)) return x; const rr = x.h === 1 ? 0 : r, cc = x.w === 1 ? 0 : c; return rr < x.h && cc < x.w ? x.rows[rr][cc] : NA; };
    const out = [];
    for (let r = 0; r < h; r++) { const row = []; for (let c = 0; c < w; c++) { const x = at(a, r, c), y = at(b, r, c); row.push(isErr(x) ? x : isErr(y) ? y : safe(() => f(x, y))); } out.push(row); }
    return new Arr(out);
  }
  const map1 = (a, f) => map2(a, 0, (x) => f(x));

  // dates: Excel serial numbers
  const EPOCH = Date.UTC(1899, 11, 30);
  const toDate = (n) => new Date(EPOCH + Math.floor(n) * 864e5);
  const toSerial = (y, m, d) => Math.round((Date.UTC(y, m, d) - EPOCH) / 864e5);
  const edate = (n, k) => { const d = toDate(n), y = d.getUTCFullYear(), m = d.getUTCMonth() + Math.trunc(k); const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate(); return toSerial(y, m, Math.min(d.getUTCDate(), last)); };

  const MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  const isDateFmt = (nf) => !!nf && /[ymd]/i.test(nf.replace(/"[^"]*"|\[[^\]]*\]|\\./g, ""));
  const indian = (n, dp) => n.toLocaleString("en-IN", { minimumFractionDigits: dp, maximumFractionDigits: dp });
  function format(v, nf) {
    if (v === null || v === undefined) return "";
    if (isErr(v)) return v.code;
    if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
    if (typeof v !== "number") return String(v);
    if (isDateFmt(nf)) {
      if (v === 0) return "";
      const d = toDate(v), f = nf.toLowerCase();
      const M = MON[d.getUTCMonth()], Y = d.getUTCFullYear();
      if (!/d/.test(f)) return M + " " + Y;
      if (!/y/.test(f)) return d.getUTCDate() + " " + M;
      return d.getUTCDate() + " " + M + " " + Y;
    }
    let sec = (nf || "").split(";");
    if (v === 0 && sec.length > 2) { const z = sec[2].replace(/["\\_()\s*]/g, ""); if (!/[0#]/.test(z)) return z; }
    const pat = v < 0 && sec[1] ? sec[1] : sec[0] || "";
    const dp = (/\.(0+)/.exec(pat) || ["", ""])[1].length;
    if (/%/.test(pat)) return (v * 100).toFixed(dp) + "%";
    if (/[0#]/.test(pat)) return indian(v, dp);
    if (Number.isInteger(v)) return Math.abs(v) >= 1e4 ? indian(v, 0) : String(v);
    return indian(v, Math.abs(v) >= 100 ? 0 : 2);
  }

  // ---------- criteria (COUNTIF family) ----------
  function criterion(c) {
    c = scalar(c);
    if (typeof c === "string") {
      const m = /^(<>|<=|>=|=|<|>)(.*)$/s.exec(c); const op = m ? m[1] : "=", rhs = m ? m[2] : c;
      const n = rhs !== "" && !Number.isNaN(Number(rhs)) ? Number(rhs) : null;
      if (op === "=" || op === "<>") {
        let t;
        if (n !== null) t = (v) => v === n || (typeof v === "string" && v !== "" && Number(v) === n);
        else if (rhs === "") t = (v) => v === null || v === undefined || (v === "" && !m);
        else { const re = new RegExp("^" + rhs.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, "[\\s\\S]*").replace(/\?/g, "[\\s\\S]") + "$", "i"); t = (v) => typeof v === "string" && re.test(v); }
        return op === "=" ? t : (v) => !t(v);
      }
      if (n !== null) return (v) => typeof v === "number" && OPS[op](v, n);
      return (v) => typeof v === "string" && OPS[op](v, rhs);
    }
    if (c === null || c === undefined) return (v) => v === 0;
    return (v) => typeof v === typeof c && compare(v, c) === 0;
  }

  const nums = (args) => { const o = []; for (const a of args) { if (isArr(a)) { for (const v of a.flat()) { if (isErr(v)) throw v; if (typeof v === "number") o.push(v); } } else if (a !== null && a !== undefined) o.push(num(a)); } return o; };
  const bools = (args) => { const o = []; for (const a of args) { if (isArr(a)) { for (const v of a.flat()) { if (isErr(v)) throw v; if (typeof v === "number" || typeof v === "boolean") o.push(!!v); } } else o.push(bool(a)); } return o; };
  function matchFn(x, arr, type) {
    x = scalar(x); if (isErr(x)) throw x;
    const l = isArr(arr) ? arr.flat() : [arr]; type = type === undefined ? 1 : num(type);
    if (type === 0) { for (let i = 0; i < l.length; i++) { const v = l[i]; if (v === null || v === undefined || isErr(v)) continue; if (typeRank(v) === typeRank(x) && compare(v, x) === 0) return i + 1; } throw NA; }
    let best = -1; for (let i = 0; i < l.length; i++) { const v = l[i]; if (v === null || typeRank(v) !== typeRank(x)) continue; const c = compare(v, x); if (type > 0 ? c <= 0 : c >= 0) best = i; else break; }
    if (best < 0) throw NA; return best + 1;
  }
  const FN = {
    SUM: (...a) => nums(a).reduce((x, y) => x + y, 0),
    MAX: (...a) => { const n = nums(a); return n.length ? Math.max(...n) : 0; },
    MIN: (...a) => { const n = nums(a); return n.length ? Math.min(...n) : 0; },
    AVERAGE: (...a) => { const n = nums(a); if (!n.length) throw DIV0; return n.reduce((x, y) => x + y, 0) / n.length; },
    LARGE: (a, k) => { const n = nums([a]).sort((x, y) => y - x); k = num(k); if (k < 1 || k > n.length) throw NUM; return n[k - 1]; },
    ABS: (a) => Math.abs(num(a)), INT: (a) => Math.floor(num(a)),
    ROUND: (a, d) => { const p = Math.pow(10, num(d)); const v = num(a); return Math.sign(v) * Math.round(Math.abs(v) * p + 1e-9) / p; },
    AND: (...a) => bools(a).every(Boolean), OR: (...a) => bools(a).some(Boolean), NOT: (a) => !bool(a),
    LEN: (a) => str(a).length, LEFT: (a, n) => str(a).slice(0, n === undefined ? 1 : num(n)),
    MID: (a, s, n) => str(a).substr(num(s) - 1, num(n)),
    ISNUMBER: (a) => (isArr(a) ? map1Err(a, (v) => typeof v === "number") : typeof a === "number"),
    TEXT: (a, f) => { const v = scalar(a); if (typeof v !== "number") return str(v); return format(v, str(f)); },
    TEXTJOIN: (d, skip, ...a) => { const o = []; for (const x of a) for (const v of isArr(x) ? x.flat() : [x]) { if (isErr(v)) throw v; const s = str(v); if (s === "" && bool(skip)) continue; o.push(s); } return o.join(str(d)); },
    INDEX: (a, r, c) => {
      if (!isArr(a)) return a; r = num(r); c = c === undefined ? undefined : num(c);
      if (c === undefined) { if (a.h === 1) { c = r; r = 1; } else c = 1; }
      if (r === 0) return new Arr(a.rows.map((x) => [x[c - 1]])); if (c === 0) return new Arr([a.rows[r - 1]]);
      if (r > a.h || c > a.w || r < 0 || c < 0) throw REF; const v = a.rows[r - 1][c - 1]; if (isErr(v)) throw v; return v;
    },
    MATCH: matchFn,
    RANK: (x, a, o) => { x = num(x); const n = nums([a]); return 1 + n.filter((v) => (o && num(o) ? v < x : v > x)).length; },
    COUNTIF: (a, c) => { const t = criterion(c); return (isArr(a) ? a.flat() : [a]).filter(t).length; },
    COUNTIFS: (...p) => { const l = []; for (let i = 0; i < p.length; i += 2) l.push([p[i].flat(), criterion(p[i + 1])]); let n = 0; for (let i = 0; i < l[0][0].length; i++) if (l.every(([a, t]) => t(a[i]))) n++; return n; },
    SUMIFS: (s, ...p) => { const l = []; for (let i = 0; i < p.length; i += 2) l.push([p[i].flat(), criterion(p[i + 1])]); let n = 0; s.flat().forEach((v, i) => { if (typeof v === "number" && l.every(([a, t]) => t(a[i]))) n += v; }); return n; },
    SUMPRODUCT: (...a) => { const f = a.map((x) => (isArr(x) ? x.flat() : [x])); let s = 0; for (let i = 0; i < f[0].length; i++) { let p = 1; for (const l of f) { const v = l[i]; if (isErr(v)) throw v; p *= typeof v === "number" ? v : 0; } s += p; } return s; },
    DATE: (y, m, d) => toSerial(num(y), num(m) - 1, num(d)),
    YEAR: (a) => toDate(num(a)).getUTCFullYear(), MONTH: (a) => toDate(num(a)).getUTCMonth() + 1, DAY: (a) => toDate(num(a)).getUTCDate(),
    EDATE: (a, k) => edate(num(a), num(k)),
    EOMONTH: (a, k) => { const d = toDate(num(a)); return toSerial(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(num(k)) + 1, 0); },
  };
  function map1Err(a, f) { return new Arr(a.rows.map((r) => r.map(f))); }

  // ---------- parser: formula text -> closure(ctx) ----------
  const TOK = /\s*(?:("(?:[^"]|"")*")|(\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+)|((?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)|(\$?[A-Z]{1,3}\$?\d+(?![\w(.]))|([A-Za-z_][\w.]*)|(<>|<=|>=|[-+*\/^&=<>(),:%{};])|(#[A-Z\/0!?]+))/y;
  function tokenize(s) {
    const t = []; TOK.lastIndex = 0; let i = 0;
    while (i < s.length) {
      TOK.lastIndex = i; const m = TOK.exec(s);
      if (!m) { if (/^\s*$/.test(s.slice(i))) break; throw new Error("Cannot read formula at " + s.slice(i, i + 20)); }
      i = TOK.lastIndex;
      if (m[1] !== undefined) t.push(["s", m[1].slice(1, -1).replace(/""/g, '"')]);
      else if (m[2] !== undefined) t.push(["n", Number(m[2])]);
      else if (m[3] !== undefined) t.push(["sh", m[3].slice(0, -1).replace(/^'|'$/g, "").replace(/''/g, "'")]);
      else if (m[4] !== undefined) t.push(["r", m[4].replace(/\$/g, "")]);
      else if (m[5] !== undefined) t.push(["id", m[5].replace(/^_xlfn\./, "").replace(/^_xlws\./, "")]);
      else if (m[6] !== undefined) t.push(["o", m[6]]);
      else t.push(["e", m[7]]);
    }
    return t;
  }
  const PREC = { "=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5 };
  function compile(src) {
    const t = tokenize(src.replace(/^=/, "")); let i = 0;
    const peek = () => t[i], isOp = (o) => t[i] && t[i][0] === "o" && t[i][1] === o;
    const need = (o) => { if (!isOp(o)) throw new Error("Expected " + o + " in " + src); i++; };
    function expr(p) {
      let l = unary();
      for (;;) { const k = peek(); if (!k || k[0] !== "o" || !(k[1] in PREC) || PREC[k[1]] < p) return l; i++; const r = expr(PREC[k[1]] + 1), f = OPS[k[1]], a = l; l = (x) => map2(a(x), r(x), f); }
    }
    function unary() {
      if (isOp("-")) { i++; const a = unary(); return (x) => map1(a(x), (v) => -num(v)); }
      if (isOp("+")) { i++; return unary(); }
      let a = atom(); while (isOp("%")) { i++; const b = a; a = (x) => map1(b(x), (v) => num(v) / 100); } return a;
    }
    function ref(sheet) {
      const a = t[i++]; if (!a || a[0] !== "r") throw new Error("Bad reference in " + src);
      if (isOp(":")) { i++; const b = t[i++]; if (b[0] === "sh") { const c = t[i++]; return rng(sheet, a[1], c[1]); } return rng(sheet, a[1], b[1]); }
      const id = a[1]; return (x) => { const v = x.wb.get(sheet || x.sheet, id); if (isErr(v)) throw v; return v; };
    }
    function rng(sheet, a, b) {
      const A = /([A-Z]+)(\d+)/.exec(a), B = /([A-Z]+)(\d+)/.exec(b); const c1 = colNum(A[1]), c2 = colNum(B[1]), r1 = +A[2], r2 = +B[2];
      return (x) => x.wb.range(sheet || x.sheet, r1, c1, r2, c2);
    }
    function atom() {
      const k = t[i]; if (!k) throw new Error("Unexpected end in " + src);
      if (k[0] === "s" || k[0] === "n") { i++; return () => k[1]; }
      if (k[0] === "e") { i++; const e = new XErr(k[1]); return () => { throw e; }; }
      if (k[0] === "sh") { i++; return ref(k[1]); }
      if (k[0] === "r") return ref(null);
      if (isOp("(")) { i++; const a = expr(1); need(")"); return a; }
      if (isOp("{")) { i++; const rows = [[]]; while (!isOp("}")) { if (isOp(",")) { i++; continue; } if (isOp(";")) { i++; rows.push([]); continue; } let s = 1; if (isOp("-")) { i++; s = -1; } const v = t[i++]; rows[rows.length - 1].push(v[0] === "n" ? s * v[1] : v[1]); } i++; const a = new Arr(rows); return () => a; }
      if (k[0] === "id") {
        i++; const name = k[1], up = name.toUpperCase();
        if (isOp("(")) {
          i++; const a = []; while (!isOp(")")) { if (isOp(",")) { a.push(null); i++; continue; } a.push(expr(1)); if (isOp(",")) { i++; if (isOp(")")) a.push(null); } } i++;
          return call(up, a);
        }
        if (up === "TRUE") return () => true; if (up === "FALSE") return () => false;
        return (x) => x.wb.name(name);
      }
      throw new Error("Unexpected " + k[1] + " in " + src);
    }
    function call(f, a) {
      const ev = (g, x) => (g ? g(x) : null);
      if (f === "IF") return (x) => {
        const c = a[0](x);
        if (isArr(c)) { const y = ev(a[1], x), n = a.length > 2 ? ev(a[2], x) : false; const p = (v, r, q) => (isArr(v) ? v.rows[v.h === 1 ? 0 : r][v.w === 1 ? 0 : q] : v); return new Arr(c.rows.map((row, r) => row.map((v, q) => (isErr(v) ? v : safe(() => (bool(v) ? p(y, r, q) : p(n, r, q))))))); }
        return bool(c) ? ev(a[1], x) : a.length > 2 ? ev(a[2], x) : false;
      };
      if (f === "IFERROR") return (x) => { try { const v = a[0](x); return isErr(v) ? a[1](x) : v; } catch (e) { if (!isErr(e)) throw e; return ev(a[1], x); } };
      if (f === "CHOOSE") return (x) => { const n = Math.trunc(num(a[0](x))); if (n < 1 || n >= a.length) throw VALUE; return ev(a[n], x); };
      if (f === "ISNUMBER") return (x) => { try { return FN.ISNUMBER(a[0](x)); } catch (e) { if (!isErr(e)) throw e; return false; } };
      if (f === "ROW") return (x) => (a.length ? (() => { const v = a[0](x); return isArr(v) ? new Arr(v.rows.map((_, r) => [v.r0 + r])) : VALUE; })() : +/\d+/.exec(x.cell)[0]);
      if (!FN[f]) throw new Error("Function not supported: " + f);
      return (x) => FN[f](...a.map((g) => (g ? g(x) : undefined)));
    }
    const out = expr(1); if (i < t.length) throw new Error("Left over text in " + src); return out;
  }

  // ---------- workbook ----------
  /* data: {file, names:{}, sheets:[{n, c:{A1:[value, formula?, numberFormat?, style?]}}]} */
  class Workbook {
    constructor(data) {
      this.data = data; this.sheets = {}; this.over = {}; this.cache = {}; this.busy = new Set(); this.code = Workbook.code;
      for (const s of data.sheets) this.sheets[s.n] = s.c;
      this.nm = {};
    }
    cell(sheet, id) { return this.sheets[sheet][id]; }
    set(sheet, id, v) { this.over[sheet + "!" + id] = v; this.cache = {}; this.nmv = {}; return this; }
    setName(name, v) { const m = /^'?(.+?)'?!\$?([A-Z]+)\$?(\d+)$/.exec(this.data.names[name]); return this.set(m[1], m[2] + m[3], v); }
    reset() { this.over = {}; this.cache = {}; }
    get(sheet, id) {
      const k = sheet + "!" + id;
      if (k in this.over) return this.over[k];
      const c = this.sheets[sheet] && this.sheets[sheet][id];
      if (!c) return null;
      if (!c[1]) return c[0];
      if (k in this.cache) return this.cache[k];
      if (this.busy.has(k)) return 0; // circular: Excel default
      this.busy.add(k);
      let v;
      try { const f = this.code.get(c[1]) || (this.code.set(c[1], compile(c[1])), this.code.get(c[1])); v = scalar(f({ wb: this, sheet, cell: id })); if (v === null || v === undefined) v = 0; }
      catch (e) { if (!isErr(e)) { this.busy.delete(k); throw new Error(k + ": " + e.message); } v = e; }
      this.busy.delete(k); this.cache[k] = v; return v;
    }
    range(sheet, r1, c1, r2, c2) {
      const key = "R:" + sheet + "!" + r1 + "," + c1 + "," + r2 + "," + c2; if (this.cache[key]) return this.cache[key];
      const rows = []; for (let r = r1; r <= r2; r++) { const row = []; for (let c = c1; c <= c2; c++) row.push(this.get(sheet, colStr(c) + r)); rows.push(row); }
      const a = new Arr(rows, r1, c1); if (!this.busy.size) this.cache[key] = a; return a;
    }
    name(n) {
      const d = this.data.names[n]; if (d === undefined) throw NAME;
      if (!this.nm[n]) this.nm[n] = compile(d);
      return this.nm[n]({ wb: this, sheet: this.data.sheets[0].n, cell: "A1" });
    }
    text(sheet, id) { const c = this.cell(sheet, id); return format(this.get(sheet, id), c && c[2]); }
  }
  Workbook.code = new Map();

  root.XL = { Workbook, colNum, colStr, format, toDate, toSerial, isErr, isDateFmt, edate };
})(typeof window !== "undefined" ? window : globalThis);
