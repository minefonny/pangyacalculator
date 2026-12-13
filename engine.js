// Excel-compatible evaluation runtime for the generated FORMULAS/STATIC tables.
class XErr { constructor(code) { this.e = code; } toString() { return this.e; } }
const ERR = (c) => { throw new XErr(c); };
const MISSING = { missing: true };
const isErr = (v) => v instanceof XErr || (v && typeof v === 'object' && 'e' in v && !(v instanceof Array));
const asErr = (v) => (v instanceof XErr ? v : new XErr(v.e));

let INPUTS = {}, FORMULAS = {}, STATIC = {};
let CACHE = new Map();

function colToNum(s) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
function numToCol(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

// raw value of a cell (may be an XErr object, never throws)
function V(sheet, a) {
  const key = sheet + '!' + a;
  if (CACHE.has(key)) return CACHE.get(key);
  let v;
  const fs = FORMULAS[sheet];
  if (fs && fs[a]) {
    CACHE.set(key, new XErr('#CIRC!'));
    try { v = fs[a](); if (v === MISSING) v = 0; }
    catch (e) { if (e instanceof XErr) v = e; else throw e; }
  } else if (INPUTS[sheet] && a in INPUTS[sheet]) {
    v = INPUTS[sheet][a];
  } else if (STATIC[sheet] && a in STATIC[sheet]) {
    v = STATIC[sheet][a];
  } else v = null;
  if (v && typeof v === 'object' && !(v instanceof XErr) && 'e' in v) v = new XErr(v.e);
  CACHE.set(key, v);
  return v;
}
// value for use in an expression: errors propagate
function C(sheet, a) { const v = V(sheet, a); if (v instanceof XErr) throw v; return v; }
// 2D array of raw values
function R(sheet, c1, r1, c2, r2) {
  const out = [];
  for (let r = r1; r <= r2; r++) { const row = []; for (let c = c1; c <= c2; c++) row.push(V(sheet, numToCol(c) + r)); out.push(row); }
  out.isRange = true;
  return out;
}

const fix15 = (x) => (isFinite(x) ? +x.toPrecision(15) : x);
function N(v) {
  if (v instanceof XErr) throw v;
  if (Array.isArray(v)) return N(v[0][0]);
  if (v === null || v === undefined || v === MISSING) return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'string') { const t = v.trim(); if (t !== '' && !isNaN(+t)) return +t; ERR('#VALUE!'); }
  ERR('#VALUE!');
}
function fmtNum(x) {
  if (Number.isInteger(x)) return String(x);
  let s = String(+x.toPrecision(15));
  if (/e/.test(s)) s = x.toPrecision(10).replace(/\.?0+e/, 'E').replace('e', 'E');
  return s;
}
function S(v) {
  if (v instanceof XErr) throw v;
  if (Array.isArray(v)) return S(v[0][0]);
  if (v === null || v === undefined || v === MISSING) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return fmtNum(v);
  return String(v);
}
const chk = (x) => { if (!isFinite(x)) ERR('#NUM!'); return x; };
const ADD = (a, b) => chk(N(a) + N(b));
const SUB = (a, b) => chk(N(a) - N(b));
const MUL = (a, b) => chk(N(a) * N(b));
const DIV = (a, b) => { const d = N(b), n = N(a); if (d === 0) ERR('#DIV/0!'); return chk(n / d); };
const POW = (a, b) => { const r = Math.pow(N(a), N(b)); if (isNaN(r)) ERR('#NUM!'); return chk(r); };
const CAT = (a, b) => S(a) + S(b);
function scalar(v) { if (Array.isArray(v)) v = v[0][0]; if (v instanceof XErr) throw v; return v; }
function cmp(a, b) {
  a = scalar(a); b = scalar(b);
  const rank = (v) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : -1);
  if (a === null || a === MISSING) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null || b === MISSING) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const ra = rank(a), rb = rank(b);
  if (ra !== rb) return ra < rb ? -1 : 1;
  if (ra === 1) { a = a.toLowerCase(); b = b.toLowerCase(); }
  if (ra === 0) { a = fix15(a); b = fix15(b); }
  return a < b ? -1 : a > b ? 1 : 0;
}
const EQ = (a, b) => cmp(a, b) === 0, NE = (a, b) => cmp(a, b) !== 0;
const LT = (a, b) => cmp(a, b) < 0, GT = (a, b) => cmp(a, b) > 0;
const LE = (a, b) => cmp(a, b) <= 0, GE = (a, b) => cmp(a, b) >= 0;
function TRUTH(v) {
  v = scalar(v);
  if (typeof v === 'string') { const u = v.toUpperCase(); if (u === 'TRUE') return true; if (u === 'FALSE') return false; ERR('#VALUE!'); }
  return N(v) !== 0;
}
function AND_(...fs) { let r = true; for (const f of fs) { const v = f(); if (Array.isArray(v)) { for (const x of v.flat()) { if (x instanceof XErr) throw x; if (typeof x === 'number' || typeof x === 'boolean') r = r && !!x; } } else r = r && TRUTH(v); } return r; }

// collect numbers for statistical functions
function nums(args) {
  const out = [];
  for (const a of args) {
    if (a === MISSING) continue;
    if (Array.isArray(a)) { for (const x of a.flat()) { if (x instanceof XErr) throw x; if (typeof x === 'number') out.push(x); } }
    else out.push(N(a));
  }
  return out;
}
function roundCore(x, d, mode) {
  x = N(x); d = Math.trunc(N(d));
  const m = Math.pow(10, d);
  const v = fix15(Math.abs(x) * m);
  const r = mode === 'up' ? Math.ceil(v) : mode === 'down' ? Math.floor(v) : Math.floor(v + 0.5);
  return Math.sign(x) * (d >= 0 ? r / m : r * Math.pow(10, -d)) || 0;
}
const flat = (a) => (Array.isArray(a) ? a.flat() : [a]);
function approxIdx(x, vec) {
  // largest value <= x (Excel approximate match on ascending data)
  x = scalar(x);
  let idx = -1;
  for (let i = 0; i < vec.length; i++) {
    const v = vec[i];
    if (v === null || v instanceof XErr) continue;
    const sameType = (typeof v === 'string') === (typeof x === 'string');
    if (!sameType) continue;
    if (cmp(v, x) <= 0) idx = i; else break;
  }
  return idx;
}
const F = {
  ABS: (x) => Math.abs(N(x)),
  ATAN: (x) => Math.atan(N(x)),
  SIN: (x) => Math.sin(N(x)),
  COS: (x) => Math.cos(N(x)),
  RADIANS: (x) => (N(x) * Math.PI) / 180,
  DEGREES: (x) => (N(x) * 180) / Math.PI,
  POWER: (a, b) => POW(a, b),
  MOD: (n, d) => { n = N(n); d = N(d); if (d === 0) ERR('#DIV/0!'); return n - d * Math.floor(n / d); },
  ROUND: (x, d) => roundCore(x, d, 'half'),
  ROUNDUP: (x, d) => roundCore(x, d, 'up'),
  ROUNDDOWN: (x, d) => roundCore(x, d, 'down'),
  NA: () => ERR('#N/A'),
  PI: () => Math.PI,
  SQRT: (x) => { x = N(x); if (x < 0) ERR('#NUM!'); return Math.sqrt(x); },
  ASIN: (x) => { x = N(x); if (x < -1 || x > 1) ERR('#NUM!'); return Math.asin(x); },
  HLOOKUP: (x, tbl, row, approx) => {
    const r = Math.trunc(N(row));
    if (r < 1) ERR('#VALUE!');
    if (r > tbl.length) ERR('#REF!');
    const first = tbl[0];
    let i;
    if (approx === undefined || approx === MISSING || TRUTH(approx)) i = approxIdx(x, first);
    else { x = scalar(x); i = first.findIndex((v) => v !== null && !(v instanceof XErr) && cmp(v, x) === 0); }
    if (i < 0) ERR('#N/A');
    const v = tbl[r - 1][i];
    if (v instanceof XErr) throw v;
    return v === null ? 0 : v;
  },
  CONCATENATE: (...a) => a.map(S).join(''),
  AVERAGE: (...a) => { const v = nums(a); if (!v.length) ERR('#DIV/0!'); return v.reduce((s, x) => s + x, 0) / v.length; },
  MIN: (...a) => { const v = nums(a); return v.length ? Math.min(...v) : 0; },
  MEDIAN: (...a) => { const v = nums(a).sort((x, y) => x - y); if (!v.length) ERR('#NUM!'); const m = v.length >> 1; return v.length % 2 ? v[m] : (v[m - 1] + v[m]) / 2; },
  INDEX: (rng, row, col) => {
    if (!Array.isArray(rng)) rng = [[rng]];
    let r = row === undefined || row === MISSING ? 0 : Math.trunc(N(row));
    let c = col === undefined || col === MISSING ? 0 : Math.trunc(N(col));
    if (r < 0 || c < 0) ERR('#VALUE!');
    const h = rng.length, w = rng[0].length;
    if (col === undefined && h === 1) { c = r; r = 1; }
    if (r === 0) r = 1; if (c === 0) c = 1;
    if (r > h || c > w) ERR('#REF!');
    const v = rng[r - 1][c - 1];
    if (v instanceof XErr) throw v;
    return v === null ? 0 : v;
  },
  LOOKUP: (x, vec, res) => {
    let look, out;
    if (res === undefined) {
      const h = vec.length, w = vec[0].length;
      if (w > h) { look = vec[0]; out = vec[h - 1]; }
      else { look = vec.map((r) => r[0]); out = vec.map((r) => r[w - 1]); }
    } else { look = flat(vec); out = flat(res); }
    const i = approxIdx(x, look);
    if (i < 0) ERR('#N/A');
    if (i >= out.length) ERR('#N/A');
    const v = out[i];
    if (v instanceof XErr) throw v;
    return v === null ? 0 : v;
  },
  VLOOKUP: (x, tbl, col, approx) => {
    const c = Math.trunc(N(col));
    if (c < 1) ERR('#VALUE!');
    if (c > tbl[0].length) ERR('#REF!');
    const first = tbl.map((r) => r[0]);
    let i;
    if (approx === undefined || approx === MISSING || TRUTH(approx)) i = approxIdx(x, first);
    else { x = scalar(x); i = first.findIndex((v) => v !== null && !(v instanceof XErr) && cmp(v, x) === 0); }
    if (i < 0) ERR('#N/A');
    const v = tbl[i][c - 1];
    if (v instanceof XErr) throw v;
    return v === null ? 0 : v;
  },
  MATCH: (x, rng, type) => {
    const vec = flat(rng);
    const t = type === undefined || type === MISSING ? 1 : N(type);
    x = scalar(x);
    let i = -1;
    if (t === 0) i = vec.findIndex((v) => v !== null && !(v instanceof XErr) && cmp(v, x) === 0);
    else if (t > 0) i = approxIdx(x, vec);
    else { for (let k = 0; k < vec.length; k++) { const v = vec[k]; if (v === null || v instanceof XErr) continue; if (cmp(v, x) >= 0) i = k; else break; } }
    if (i < 0) ERR('#N/A');
    return i + 1;
  },
};

function useBook(name, inp) { const b = WB[name]; FORMULAS = b.FORMULAS; STATIC = b.STATIC; INPUTS = inp; CACHE = new Map(); }
function display(sheet, a) { const v = V(sheet, a); return v; }


