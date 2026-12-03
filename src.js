// Tiny spreadsheet evaluator. Provided by the loader: fs (node:fs).
// Reads $MAKEFUN_INPUT_DIR/<id>/workbook.txt, writes $MAKEFUN_OUTPUT_DIR/<id>/values.txt.
const IN = process.env.MAKEFUN_INPUT_DIR || '/input';
const OUT = process.env.MAKEFUN_OUTPUT_DIR || '/output';

const isErr = v => v !== null && typeof v === 'object' && 'e' in v;

function fmt(n) {
  if (!isFinite(n)) throw '#NUM!';
  if (n === 0) return '0';
  return String(Number(n.toPrecision(15)));
}
function toNum(v) {
  if (typeof v === 'number') { if (!isFinite(v)) throw '#NUM!'; return v; }
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v === null) return 0;
  if (isErr(v)) throw v.e;
  const s = v.trim();
  if (!s) throw '#VALUE!';
  const m = s.match(/(%+)$/);
  let t = s, d = 1;
  if (m) { d = Math.pow(0.01, m[1].length); t = s.slice(0, s.length - m[1].length).trim(); }
  if (!/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(t)) throw '#VALUE!';
  const n = Number(t) * d;
  if (!isFinite(n)) throw '#NUM!';
  return n;
}
function toText(v) {
  if (typeof v === 'number') return fmt(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (v === null) return '';
  if (isErr(v)) throw v.e;
  return v;
}
function toBool(v) {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v === null) return false;
  if (isErr(v)) throw v.e;
  const s = v.trim();
  if (/^TRUE$/i.test(s)) return true;
  if (/^FALSE$/i.test(s)) return false;
  return toNum(v) !== 0;
}
function rank(v) { return typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2; }
function cmp(a, b) {
  if (a === null) a = (b === '') ? '' : 0;
  if (b === null) b = (a === '') ? '' : 0;
  const ra = rank(a), rb = rank(b);
  if (ra !== rb) return ra < rb ? -1 : 1;
  if (ra === 0) return a < b ? -1 : a > b ? 1 : 0;
  if (ra === 1) { const x = a.toLowerCase(), y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
  return a === b ? 0 : (a ? 1 : -1);
}
function eq(a, b) {
  if (a === null || b === null) {
    if (a === null && b === null) return true;
    const o = a === null ? b : a;
    return o === 0 || o === '';
  }
  if (typeof a !== typeof b) return false;
  if (typeof a === 'string') return a.toLowerCase() === b.toLowerCase();
  return a === b;
}

// ---- Excel date serials (1900 leap-year bug: Feb 1900 has 29 days) ----
const DIM = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
const leap = y => (y % 4 === 0 && (y % 100 !== 0 || y % 400 === 0)) || y === 1900;
const dim = (y, m) => m === 2 ? (leap(y) ? 29 : 28) : DIM[m - 1];
function dayNum(y, m, d) {
  let n = (y - 1) * 365 + Math.floor((y - 1) / 4) - Math.floor((y - 1) / 100) + Math.floor((y - 1) / 400) + (y > 1900 ? 1 : 0);
  for (let mm = 1; mm < m; mm++) n += dim(y, mm);
  return n + (d - 1);
}
const EPOCH = dayNum(1899, 12, 31);
function fromSerial(s) {
  let y = 1899, days = s;
  while (days >= (leap(y + 1) ? 366 : 365)) { days -= (leap(y + 1) ? 366 : 365); y++; }
  if (days === 0) return [y, 12, 31];
  y++;
  let m = 1;
  while (days > dim(y, m)) { days -= dim(y, m); m++; }
  return [y, m, days];
}
function dateSerial(y, m, d) {
  y = Math.trunc(toNum(y)); m = Math.trunc(toNum(m)); d = Math.trunc(toNum(d));
  if (y < 0 || y > 9999) throw '#NUM!';
  if (y < 1900) y += 1900;
  const tm = y * 12 + (m - 1);
  const y2 = Math.floor(tm / 12), m2 = tm - y2 * 12 + 1;
  const s = dayNum(y2, m2, d) - EPOCH;
  if (s > 2958465) throw '#NUM!';
  return s;
}
function ymd(s, w) {
  s = Math.trunc(toNum(s));
  if (s < 0 || s > 2958465) throw '#NUM!';
  return fromSerial(s)[w];
}

// ---- refs ----
function colNum(s) { let n = 0; for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
function colName(n) { let s = ''; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; }
function normRef(ref) { return ref.split('!').pop().replace(/\$/g, '').toUpperCase(); }
function refParts(ref) { const m = /^([A-Z]+)(\d+)$/.exec(ref); return [colNum(m[1]), parseInt(m[2], 10)]; }
function rangeBounds(a) {
  const p1 = refParts(a.a), p2 = refParts(a.b);
  return [Math.min(p1[1], p2[1]), Math.min(p1[0], p2[0]), Math.max(p1[1], p2[1]), Math.max(p1[0], p2[0])];
}
function typed(s) {
  const t = s.trim();
  if (t === '') return null;
  if (/^TRUE$/i.test(t)) return true;
  if (/^FALSE$/i.test(t)) return false;
  let u = t, d = 1;
  const m = u.match(/(%+)$/);
  if (m) { d = Math.pow(0.01, m[1].length); u = u.slice(0, u.length - m[1].length).trim(); }
  if (/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(u)) return Number(u) * d;
  return s;
}

// ---- formula parser (tokenize + recursive descent) ----
function parse(f) {
  let i = 0; const toks = [];
  while (i < f.length) {
    const ch = f[i];
    if (ch === ' ' || ch === '\t') { i++; continue; }
    if (ch === '"') {
      let j = i + 1, out = '';
      while (j < f.length) {
        if (f[j] === '"') {
          if (f[j + 1] === '"') { out += '"'; j += 2; } else { j++; break; }
        } else { out += f[j]; j++; }
      }
      toks.push({ t: 'str', v: out }); i = j; continue;
    }
    if ((ch >= '0' && ch <= '9') || ch === '.') {
      const m = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(f.slice(i));
      if (!m) throw '#VALUE!';
      const n = Number(m[0]);
      if (!isFinite(n)) throw '#NUM!';
      toks.push({ t: 'num', v: n }); i += m[0].length; continue;
    }
    if ((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || ch === '_' || ch === '$') {
      const m = /^[A-Za-z_$][A-Za-z0-9_$]*/.exec(f.slice(i));
      const w = m[0]; i += w.length;
      let j = i;
      while (f[j] === ' ' || f[j] === '\t') j++;
      if (f[j] === '(') { toks.push({ t: 'id', v: w.toUpperCase() }); continue; }
      const rm = /^(\$?)([A-Za-z]+)(\$?)(\d+)$/.exec(w);
      if (rm) toks.push({ t: 'ref', v: rm[2].toUpperCase() + rm[4] });
      else if (/^TRUE$/i.test(w)) toks.push({ t: 'bool', v: true });
      else if (/^FALSE$/i.test(w)) toks.push({ t: 'bool', v: false });
      else toks.push({ t: 'id', v: w.toUpperCase() });
      continue;
    }
    const two = f.slice(i, i + 2);
    if (two === '<=' || two === '>=' || two === '<>') { toks.push({ t: 'op', v: two }); i += 2; continue; }
    if ('<>=+-*/%&(),:^'.includes(ch)) { toks.push({ t: 'op', v: ch }); i++; continue; }
    throw '#VALUE!';
  }
  let p = 0;
  const peek = () => toks[p];
  const next = () => toks[p++];
  function expectOp(v) { const t = next(); if (!t || t.t !== 'op' || t.v !== v) throw '#VALUE!'; }
  function parseE() { return parseCmp(); }
  function parseCmp() {
    let l = parseConcat();
    while (peek() && peek().t === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(peek().v)) {
      const op = next().v, r = parseConcat();
      l = { t: 'bin', op, a: l, b: r };
    }
    return l;
  }
  function parseConcat() {
    let l = parseAdd();
    while (peek() && peek().t === 'op' && peek().v === '&') { next(); const r = parseAdd(); l = { t: 'bin', op: '&', a: l, b: r }; }
    return l;
  }
  function parseAdd() {
    let l = parseMul();
    while (peek() && peek().t === 'op' && (peek().v === '+' || peek().v === '-')) { const op = next().v; const r = parseMul(); l = { t: 'bin', op, a: l, b: r }; }
    return l;
  }
  function parseMul() {
    let l = parsePower();
    while (peek() && peek().t === 'op' && (peek().v === '*' || peek().v === '/')) { const op = next().v; const r = parsePower(); l = { t: 'bin', op, a: l, b: r }; }
    return l;
  }
  function parsePower() {
    const l = parseUnary();
    if (peek() && peek().t === 'op' && peek().v === '^') { next(); const r = parsePower(); return { t: 'pow', a: l, b: r }; }
    return l;
  }
  function parseUnary() {
    const t = peek();
    if (t && t.t === 'op' && (t.v === '-' || t.v === '+')) { next(); const a = parseUnary(); return { t: 'neg', neg: t.v === '-', a }; }
    return parsePostfix();
  }
  function parsePostfix() {
    let a = parseAtom();
    while (peek() && peek().t === 'op' && peek().v === '%') { next(); a = { t: 'pct', a }; }
    return a;
  }
  function parseAtom() {
    const t = next();
    if (!t) throw '#VALUE!';
    if (t.t === 'num' || t.t === 'str' || t.t === 'bool') return t;
    if (t.t === 'ref') {
      if (peek() && peek().t === 'op' && peek().v === ':') {
        next();
        const t2 = next();
        if (!t2 || t2.t !== 'ref') throw '#VALUE!';
        return { t: 'range', a: t.v, b: t2.v };
      }
      return t;
    }
    if (t.t === 'id') {
      if (peek() && peek().t === 'op' && peek().v === '(') {
        next();
        const args = [];
        if (!(peek() && peek().t === 'op' && peek().v === ')')) {
          while (true) {
            if (peek() && peek().t === 'op' && (peek().v === ',' || peek().v === ')')) args.push({ t: 'blank' });
            else args.push(parseE());
            if (peek() && peek().t === 'op' && peek().v === ',') { next(); continue; }
            break;
          }
        }
        expectOp(')');
        return { t: 'call', name: t.v, args };
      }
      return { t: 'name', v: t.v };
    }
    if (t.t === 'op' && t.v === '(') { const e = parseE(); expectOp(')'); return e; }
    throw '#VALUE!';
  }
  const ast = parseE();
  if (p < toks.length) throw '#VALUE!';
  return ast;
}

function fmtVal(v) {
  if (v === null) return '0';
  if (typeof v === 'number') return fmt(v);
  if (typeof v === 'string') return JSON.stringify(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return v.e;
}

// ---- one workbook ----
function runInstance(dir) {
  let txt = '';
  try { txt = fs.readFileSync(IN + '/' + dir + '/workbook.txt', 'utf8'); } catch (e) { txt = ''; }
  const cells = new Map(), order = [];
  for (let raw of txt.split('\n')) {
    const line = raw.endsWith('\r') ? raw.slice(0, -1) : raw;
    if (!line) continue;
    const t = line.indexOf('\t');
    const ref = t < 0 ? line : line.slice(0, t);
    const content = t < 0 ? '' : line.slice(t + 1);
    const key = normRef(ref);
    if (content[0] === '=') { cells.set(key, { f: content.slice(1) }); order.push(ref); }
    else cells.set(key, { v: typed(content) });
  }
  const memo = new Map(), state = new Map();
  function cell(key) {
    const m0 = /(\d+)$/.exec(key);
    if (m0 && parseInt(m0[1], 10) === 0) throw '#NAME?';
    const st = state.get(key);
    if (st === 2) { const v = memo.get(key); if (isErr(v)) throw v.e; return v; }
    if (st === 1) throw '#CIRC!';
    const c = cells.get(key);
    if (!c) return null;
    state.set(key, 1);
    let v;
    try { v = c.f !== undefined ? ev(parse(c.f)) : c.v; }
    catch (e) { v = { e: (typeof e === 'string' && e[0] === '#') ? e : '#VALUE!' }; }
    state.set(key, 2); memo.set(key, v);
    if (isErr(v)) throw v.e;
    return v;
  }
  function rangeVals(a, skipErr) {
    const b = rangeBounds(a);
    const out = [];
    for (let r = b[0]; r <= b[2]; r++) for (let c = b[1]; c <= b[3]; c++) {
      const key = colName(c) + r;
      if (skipErr) {
        try { out.push(cell(key)); }
        catch (e) { if (e === '#CIRC!') throw e; if (typeof e === 'string' && e[0] === '#') continue; throw e; }
      } else out.push(cell(key));
    }
    return out;
  }
  function ev(n) {
    switch (n.t) {
      case 'num': case 'str': case 'bool': return n.v;
      case 'blank': return null;
      case 'ref': return cell(n.v);
      case 'range': throw '#VALUE!';
      case 'name': throw '#NAME?';
      case 'neg': { const v = toNum(ev(n.a)); return n.neg ? -v : v; }
      case 'pct': return toNum(ev(n.a)) / 100;
      case 'pow': {
        const l = toNum(ev(n.a)), r = toNum(ev(n.b));
        const res = Math.pow(l, r);
        if (isNaN(res)) throw '#NUM!';
        if (!isFinite(res)) { if (l === 0 && r < 0) throw '#DIV/0!'; throw '#NUM!'; }
        return res;
      }
      case 'bin': {
        const op = n.op;
        if (op === '&') return toText(ev(n.a)) + toText(ev(n.b));
        if (op === '=' || op === '<>' || op === '<' || op === '>' || op === '<=' || op === '>=') {
          const c = cmp(ev(n.a), ev(n.b));
          return op === '=' ? c === 0 : op === '<>' ? c !== 0 : op === '<' ? c < 0 : op === '>' ? c > 0 : op === '<=' ? c <= 0 : c >= 0;
        }
        const l = toNum(ev(n.a)), r = toNum(ev(n.b));
        let res;
        if (op === '+') res = l + r;
        else if (op === '-') res = l - r;
        else if (op === '*') res = l * r;
        else if (op === '/') { if (r === 0) throw '#DIV/0!'; res = l / r; }
        else throw '#VALUE!';
        if (!isFinite(res)) throw '#NUM!';
        return res;
      }
      case 'call': return callFn(n.name, n.args);
    }
    throw '#VALUE!';
  }
  function callFn(name, args) {
    switch (name) {
      case 'IF': {
        if (args.length < 2 || args.length > 3) throw '#VALUE!';
        const c = toBool(ev(args[0]));
        if (c) return ev(args[1]);
        return args.length === 3 ? ev(args[2]) : false;
      }
      case 'SUM': case 'AVERAGE': case 'MIN': case 'MAX': case 'COUNT':
        return agg(name, args);
      case 'CONCAT': {
        let s = '';
        for (const a of args) {
          if (a.t === 'range') { for (const v of rangeVals(a, false)) s += toText(v); }
          else s += toText(ev(a));
        }
        return s;
      }
      case 'LEFT': case 'RIGHT': {
        if (args.length < 1 || args.length > 2) throw '#VALUE!';
        const t = toText(ev(args[0]));
        const n = args.length === 2 ? Math.trunc(toNum(ev(args[1]))) : 1;
        if (n < 0) throw '#VALUE!';
        if (name === 'LEFT') return t.slice(0, n);
        return n === 0 ? '' : t.slice(-n);
      }
      case 'LEN': {
        if (args.length !== 1) throw '#VALUE!';
        return toText(ev(args[0])).length;
      }
      case 'DATE': {
        if (args.length !== 3) throw '#VALUE!';
        return dateSerial(ev(args[0]), ev(args[1]), ev(args[2]));
      }
      case 'YEAR': case 'MONTH': case 'DAY': {
        if (args.length !== 1) throw '#VALUE!';
        return ymd(ev(args[0]), name === 'YEAR' ? 0 : name === 'MONTH' ? 1 : 2);
      }
      case 'VLOOKUP': return vlookup(args);
      case 'INDEX': return indexFn(args);
      case 'MATCH': return matchFn(args);
      default: throw '#NAME?';
    }
  }
  function agg(name, args) {
    let sum = 0, cnt = 0, mn = Infinity, mx = -Infinity, count = 0;
    for (const a of args) {
      if (a.t === 'range') {
        const vals = rangeVals(a, name === 'COUNT');
        for (const v of vals) {
          if (typeof v !== 'number') continue;
          if (name === 'COUNT') { count++; continue; }
          sum += v; cnt++;
          if (v < mn) mn = v;
          if (v > mx) mx = v;
        }
      } else {
        const v = ev(a);
        if (name === 'COUNT') {
          if (v === null) continue;
          if (typeof v === 'number' || typeof v === 'boolean') { count++; continue; }
          if (typeof v === 'string') {
            try { toNum(v); count++; } catch (e) { /* not numeric */ }
          }
          continue;
        }
        const n = toNum(v);
        sum += n; cnt++;
        if (n < mn) mn = n;
        if (n > mx) mx = n;
      }
    }
    if (name === 'COUNT') return count;
    if (name === 'SUM') { if (!isFinite(sum)) throw '#NUM!'; return sum; }
    if (name === 'AVERAGE') { if (cnt === 0) throw '#DIV/0!'; const r = sum / cnt; if (!isFinite(r)) throw '#NUM!'; return r; }
    if (name === 'MIN') return cnt === 0 ? 0 : mn;
    if (name === 'MAX') return cnt === 0 ? 0 : mx;
    throw '#VALUE!';
  }
  function tableOf(a) {
    if (a.t === 'range') {
      const b = rangeBounds(a);
      const rows = b[2] - b[0] + 1, cols = b[3] - b[1] + 1;
      return { rows, cols, get: (r, c) => cell(colName(b[1] + c) + (b[0] + r)) };
    }
    const v = ev(a);
    return { rows: 1, cols: 1, get: () => v };
  }
  function vlookup(args) {
    if (args.length < 3 || args.length > 4) throw '#VALUE!';
    const lk = ev(args[0]);
    const tb = tableOf(args[1]);
    const ci = Math.trunc(toNum(ev(args[2])));
    if (ci < 1) throw '#VALUE!';
    if (ci > tb.cols) throw '#REF!';
    const approx = args.length === 4 ? toBool(ev(args[3])) : true;
    let row = -1;
    if (approx) {
      let lo = 0, hi = tb.rows;
      while (lo < hi) {
        const mid = (lo + hi) >> 1;
        if (cmp(tb.get(mid, 0), lk) <= 0) lo = mid + 1; else hi = mid;
      }
      row = lo - 1;
      if (row < 0) throw '#N/A';
    } else {
      for (let r = 0; r < tb.rows; r++) {
        if (eq(tb.get(r, 0), lk)) { row = r; break; }
      }
      if (row < 0) throw '#N/A';
    }
    const v = tb.get(row, ci - 1);
    return v === null ? 0 : v;
  }
  function indexFn(args) {
    if (args.length < 2 || args.length > 3) throw '#VALUE!';
    const tb = tableOf(args[0]);
    let r = Math.trunc(toNum(ev(args[1])));
    let c = args.length === 3 ? Math.trunc(toNum(ev(args[2]))) : (tb.cols === 1 ? 1 : 0);
    if (r === 0) r = tb.rows === 1 ? 1 : 0;
    if (r === 0 || c === 0) throw '#VALUE!';
    if (r < 1 || c < 1) throw '#VALUE!';
    if (r > tb.rows || c > tb.cols) throw '#REF!';
    const v = tb.get(r - 1, c - 1);
    return v === null ? 0 : v;
  }
  function matchFn(args) {
    if (args.length < 2 || args.length > 3) throw '#VALUE!';
    const lk = ev(args[0]);
    const a = args[1];
    let n, get;
    if (a.t === 'range') {
      const b = rangeBounds(a);
      const rows = b[2] - b[0] + 1, cols = b[3] - b[1] + 1;
      if (rows !== 1 && cols !== 1) throw '#N/A';
      n = rows * cols;
      get = i => rows === 1 ? cell(colName(b[1] + i) + b[0]) : cell(colName(b[1]) + (b[0] + i));
    } else {
      const v = ev(a);
      n = 1; get = () => v;
    }
    const ty = args.length === 3 ? Math.trunc(toNum(ev(args[2]))) : 1;
    if (ty !== 1 && ty !== 0 && ty !== -1) throw '#N/A';
    if (ty === 0) {
      for (let i = 0; i < n; i++) { if (eq(get(i), lk)) return i + 1; }
      throw '#N/A';
    }
    let lo = 0, hi = n;
    if (ty === 1) {
      while (lo < hi) { const mid = (lo + hi) >> 1; if (cmp(get(mid), lk) <= 0) lo = mid + 1; else hi = mid; }
    } else {
      while (lo < hi) { const mid = (lo + hi) >> 1; if (cmp(get(mid), lk) >= 0) lo = mid + 1; else hi = mid; }
    }
    if (lo - 1 < 0) throw '#N/A';
    return lo;
  }
  const out = [];
  for (const ref of order) {
    const key = normRef(ref);
    let v;
    try { v = cell(key); } catch (e) { v = { e: (typeof e === 'string' && e[0] === '#') ? e : '#VALUE!' }; }
    if (v === null) v = 0;
    out.push(ref + '\t' + fmtVal(v));
  }
  fs.mkdirSync(OUT + '/' + dir, { recursive: true });
  fs.writeFileSync(OUT + '/' + dir + '/values.txt', out.length ? out.join('\n') + '\n' : '');
}

// ---- driver ----
let dirs = [];
try { dirs = fs.readdirSync(IN, { withFileTypes: true }).filter(d => d.isDirectory()).map(d => d.name).sort(); } catch (e) { dirs = []; }
for (const d of dirs) runInstance(d);
