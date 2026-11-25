// Spreadsheet formula engine: tokenizer → parser → evaluator with Excel-compatible functions.

export class FErr { constructor(code) { this.code = code; } toString() { return this.code; } }
const ERR = { div0: new FErr('#DIV/0!'), value: new FErr('#VALUE!'), ref: new FErr('#REF!'), name: new FErr('#NAME?'), na: new FErr('#N/A'), num: new FErr('#NUM!'), circ: new FErr('#CIRC!') };
export const isErr = (v) => v instanceof FErr;

// ---------- addresses ----------
export function colName(c) { let s = ''; c++; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
export function colIndex(name) { let n = 0; for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; }
export const addr = (r, c) => `${colName(c)}${r + 1}`;
export function parseAddr(a) { const m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(a); return m ? { r: +m[2] - 1, c: colIndex(m[1]) } : null; }

// ---------- tokenizer ----------
function tokenize(src) {
  const t = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') {
      let s = ''; i++;
      while (i < src.length) { if (src[i] === '"') { if (src[i + 1] === '"') { s += '"'; i += 2; continue; } break; } s += src[i++]; }
      i++; t.push({ type: 'str', v: s }); continue;
    }
    const num = /^(\d+\.?\d*|\.\d+)(e[+-]?\d+)?/i.exec(src.slice(i));
    if (num && !/^[A-Z]/i.test(src[i])) { t.push({ type: 'num', v: parseFloat(num[0]) }); i += num[0].length; continue; }
    // sheet-qualified or plain refs / ranges / names
    const ref = /^(?:('(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?(?![\w(])/.exec(src.slice(i));
    if (ref) {
      const sheet = ref[1] ? ref[1].replace(/^'|'$/g, '').replace(/''/g, "'") : null;
      t.push({ type: ref[3] ? 'range' : 'ref', sheet, a: ref[2].toUpperCase(), b: ref[3]?.toUpperCase() });
      i += ref[0].length; continue;
    }
    const colRange = /^(\$?[A-Za-z]{1,3}):(\$?[A-Za-z]{1,3})(?![\w(])/.exec(src.slice(i));
    if (colRange) { t.push({ type: 'range', sheet: null, a: colRange[1].replace('$', '').toUpperCase() + '1', b: colRange[2].replace('$', '').toUpperCase() + '1048576' }); i += colRange[0].length; continue; }
    const name = /^[A-Za-z_][\w.]*/.exec(src.slice(i));
    if (name) { t.push({ type: 'name', v: name[0].toUpperCase() }); i += name[0].length; continue; }
    const op = /^(<>|<=|>=|[-+*/^&=<>%(),;:])/.exec(src.slice(i));
    if (op) { t.push({ type: 'op', v: op[0] === ';' ? ',' : op[0] }); i += op[0].length; continue; }
    throw ERR.name;
  }
  return t;
}

// ---------- parser (precedence climbing) ----------
function parse(tokens) {
  let p = 0;
  const peek = () => tokens[p];
  const isOp = (v) => peek()?.type === 'op' && peek().v === v;
  const next = () => tokens[p++];
  const expect = (v) => { if (!isOp(v)) throw ERR.value; p++; };

  const cmp = () => {
    let l = concat();
    while (peek()?.type === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(peek().v)) { const op = next().v; l = { k: 'bin', op, l, r: concat() }; }
    return l;
  };
  const concat = () => { let l = add(); while (isOp('&')) { next(); l = { k: 'bin', op: '&', l, r: add() }; } return l; };
  const add = () => { let l = mul(); while (isOp('+') || isOp('-')) { const op = next().v; l = { k: 'bin', op, l, r: mul() }; } return l; };
  const mul = () => { let l = pow(); while (isOp('*') || isOp('/')) { const op = next().v; l = { k: 'bin', op, l, r: pow() }; } return l; };
  const pow = () => { let l = unary(); while (isOp('^')) { next(); l = { k: 'bin', op: '^', l, r: unary() }; } return l; };
  const unary = () => {
    if (isOp('-')) { next(); return { k: 'neg', e: unary() }; }
    if (isOp('+')) { next(); return unary(); }
    return postfix();
  };
  const postfix = () => { let e = primary(); while (isOp('%')) { next(); e = { k: 'pct', e }; } return e; };
  const primary = () => {
    const tk = next();
    if (!tk) throw ERR.value;
    if (tk.type === 'num') return { k: 'num', v: tk.v };
    if (tk.type === 'str') return { k: 'str', v: tk.v };
    if (tk.type === 'ref') return { k: 'ref', sheet: tk.sheet, a: tk.a };
    if (tk.type === 'range') return { k: 'range', sheet: tk.sheet, a: tk.a, b: tk.b };
    if (tk.type === 'op' && tk.v === '(') { const e = cmp(); expect(')'); return e; }
    if (tk.type === 'name') {
      if (isOp('(')) {
        next();
        const args = [];
        if (!isOp(')')) {
          do {
            if (isOp(',') || isOp(')')) args.push({ k: 'empty' });
            else args.push(cmp());
          } while (isOp(',') && next());
        }
        expect(')');
        return { k: 'fn', name: tk.v, args };
      }
      if (tk.v === 'TRUE') return { k: 'bool', v: true };
      if (tk.v === 'FALSE') return { k: 'bool', v: false };
      throw ERR.name;
    }
    throw ERR.value;
  };
  const e = cmp();
  if (p < tokens.length) throw ERR.value;
  return e;
}

const astCache = new Map();
export function compile(formula) {
  let ast = astCache.get(formula);
  if (!ast) {
    try { ast = parse(tokenize(formula)); } catch (e) { ast = { k: 'err', e: isErr(e) ? e : ERR.value }; }
    if (astCache.size > 5000) astCache.clear();
    astCache.set(formula, ast);
  }
  return ast;
}

// ---------- values ----------
export function toNum(v) {
  if (isErr(v)) throw v;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v == null || v === '') return 0;
  const s = String(v).trim().replace(/,/g, '');
  if (/%$/.test(s) && !isNaN(parseFloat(s))) return parseFloat(s) / 100;
  const n = Number(s);
  if (s !== '' && !isNaN(n)) return n;
  throw ERR.value;
}
const toStr = (v) => { if (isErr(v)) throw v; if (v == null) return ''; if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; if (typeof v === 'number') return fmtGeneral(v); return String(v); };
const toBool = (v) => { if (isErr(v)) throw v; if (typeof v === 'boolean') return v; if (typeof v === 'number') return v !== 0; const s = String(v ?? '').toUpperCase(); if (s === 'TRUE') return true; if (s === 'FALSE' || s === '') return false; throw ERR.value; };

export function fmtGeneral(n) {
  if (!isFinite(n)) return '#NUM!';
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  const a = Math.abs(n);
  if (a !== 0 && (a < 1e-9 || a >= 1e15)) return n.toExponential(5).replace(/\.?0+e/, 'e');
  return String(parseFloat(n.toPrecision(11)));
}

const flat = (args) => {
  const out = [];
  for (const a of args) { if (Array.isArray(a)) for (const row of a) for (const v of row) out.push({ v, fromRange: true }); else out.push({ v: a, fromRange: false }); }
  return out;
};
const nums = (args) => {
  const out = [];
  for (const { v, fromRange } of flat(args)) {
    if (isErr(v)) throw v;
    if (fromRange) { if (typeof v === 'number') out.push(v); }
    else if (v !== null && v !== undefined && v !== '') out.push(toNum(v));
  }
  return out;
};

// Excel date serials (1900 system).
const EPOCH = Date.UTC(1899, 11, 30);
export const dateToSerial = (d) => (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds()) - EPOCH) / 86400000;
export const serialToDate = (s) => { const d = new Date(EPOCH + Math.round(s * 86400000)); return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes(), d.getUTCSeconds()); };

function criteria(crit) {
  if (typeof crit === 'number') return (v) => v === crit || (typeof v === 'string' && v !== '' && Number(v) === crit);
  const s = String(crit ?? '');
  const m = /^(<>|<=|>=|=|<|>)?(.*)$/.exec(s);
  const op = m[1] || '=', rhs = m[2];
  const rn = rhs !== '' && !isNaN(Number(rhs)) ? Number(rhs) : null;
  const re = /[*?]/.test(rhs) ? new RegExp('^' + rhs.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.') + '$', 'i') : null;
  return (v) => {
    if (rn !== null && typeof v === 'number') {
      return { '=': v === rn, '<>': v !== rn, '<': v < rn, '>': v > rn, '<=': v <= rn, '>=': v >= rn }[op];
    }
    const sv = String(v ?? '').toLowerCase(), r = rhs.toLowerCase();
    if (op === '=') return re ? re.test(String(v ?? '')) : sv === r;
    if (op === '<>') return re ? !re.test(String(v ?? '')) : sv !== r;
    if (rn !== null) return false;
    return { '<': sv < r, '>': sv > r, '<=': sv <= r, '>=': sv >= r }[op];
  };
}
const area = (a) => (Array.isArray(a) ? a : [[a]]);
const round = (n, d) => { const k = 10 ** d; return Math.round((n + Number.EPSILON * Math.sign(n)) * k) / k; };

const FN = {
  SUM: (...a) => nums(a).reduce((s, x) => s + x, 0),
  AVERAGE: (...a) => { const n = nums(a); if (!n.length) throw ERR.div0; return n.reduce((s, x) => s + x, 0) / n.length; },
  MIN: (...a) => { const n = nums(a); return n.length ? Math.min(...n) : 0; },
  MAX: (...a) => { const n = nums(a); return n.length ? Math.max(...n) : 0; },
  COUNT: (...a) => flat(a).filter(({ v, fromRange }) => typeof v === 'number' || (!fromRange && v !== '' && !isNaN(Number(v)))).length,
  COUNTA: (...a) => flat(a).filter(({ v }) => v !== '' && v != null).length,
  COUNTBLANK: (...a) => flat(a).filter(({ v }) => v === '' || v == null).length,
  PRODUCT: (...a) => nums(a).reduce((s, x) => s * x, 1),
  MEDIAN: (...a) => { const n = nums(a).sort((x, y) => x - y); if (!n.length) throw ERR.num; const m = n.length >> 1; return n.length % 2 ? n[m] : (n[m - 1] + n[m]) / 2; },
  STDEV: (...a) => { const n = nums(a); if (n.length < 2) throw ERR.div0; const m = n.reduce((s, x) => s + x, 0) / n.length; return Math.sqrt(n.reduce((s, x) => s + (x - m) ** 2, 0) / (n.length - 1)); },
  SUMPRODUCT: (...a) => { const arrs = a.map(area); const rows = arrs[0].length, cols = arrs[0][0]?.length || 0; let s = 0; for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) { let p = 1; for (const ar of arrs) { const v = ar[r]?.[c]; p *= typeof v === 'number' ? v : 0; } s += p; } return s; },
  COUNTIF: (rng, crit) => { const f = criteria(crit); return area(rng).flat().filter((v) => f(v)).length; },
  SUMIF: (rng, crit, sumRng) => { const f = criteria(crit); const r = area(rng), s = area(sumRng ?? rng); let t = 0; r.forEach((row, i) => row.forEach((v, j) => { if (f(v)) { const x = s[i]?.[j]; if (typeof x === 'number') t += x; } })); return t; },
  AVERAGEIF: (rng, crit, avgRng) => { const f = criteria(crit); const r = area(rng), s = area(avgRng ?? rng); let t = 0, n = 0; r.forEach((row, i) => row.forEach((v, j) => { if (f(v)) { const x = s[i]?.[j]; if (typeof x === 'number') { t += x; n++; } } })); if (!n) throw ERR.div0; return t / n; },
  COUNTIFS: (...a) => { const r0 = area(a[0]); let n = 0; r0.forEach((row, i) => row.forEach((_, j) => { let ok = true; for (let k = 0; k < a.length; k += 2) if (!criteria(a[k + 1])(area(a[k])[i]?.[j])) { ok = false; break; } if (ok) n++; })); return n; },
  SUMIFS: (sumRng, ...a) => { const s = area(sumRng); let t = 0; s.forEach((row, i) => row.forEach((x, j) => { let ok = true; for (let k = 0; k < a.length; k += 2) if (!criteria(a[k + 1])(area(a[k])[i]?.[j])) { ok = false; break; } if (ok && typeof x === 'number') t += x; })); return t; },
  ABS: (x) => Math.abs(toNum(x)),
  SQRT: (x) => { const n = toNum(x); if (n < 0) throw ERR.num; return Math.sqrt(n); },
  POWER: (x, y) => toNum(x) ** toNum(y),
  MOD: (x, y) => { const d = toNum(y); if (d === 0) throw ERR.div0; const n = toNum(x); return n - d * Math.floor(n / d); },
  INT: (x) => Math.floor(toNum(x)),
  ROUND: (x, d = 0) => round(toNum(x), toNum(d)),
  ROUNDUP: (x, d = 0) => { const k = 10 ** toNum(d); const n = toNum(x); return Math.sign(n) * Math.ceil(Math.abs(n) * k - 1e-9) / k; },
  ROUNDDOWN: (x, d = 0) => { const k = 10 ** toNum(d); const n = toNum(x); return Math.sign(n) * Math.floor(Math.abs(n) * k + 1e-9) / k; },
  CEILING: (x, s = 1) => { const k = toNum(s) || 1; return Math.ceil(toNum(x) / k) * k; },
  FLOOR: (x, s = 1) => { const k = toNum(s) || 1; return Math.floor(toNum(x) / k) * k; },
  PI: () => Math.PI,
  RAND: () => Math.random(),
  RANDBETWEEN: (a, b) => { const lo = Math.ceil(toNum(a)), hi = Math.floor(toNum(b)); return lo + Math.floor(Math.random() * (hi - lo + 1)); },
  LN: (x) => Math.log(toNum(x)), LOG10: (x) => Math.log10(toNum(x)), LOG: (x, b = 10) => Math.log(toNum(x)) / Math.log(toNum(b)), EXP: (x) => Math.exp(toNum(x)),
  IF: (c, a = true, b = false) => (toBool(c) ? a : b),
  IFERROR: (v, alt) => (isErr(v) ? alt : v),
  IFNA: (v, alt) => (v === ERR.na ? alt : v),
  AND: (...a) => flat(a).filter(({ v }) => v !== '' && v != null).every(({ v }) => toBool(v)),
  OR: (...a) => flat(a).filter(({ v }) => v !== '' && v != null).some(({ v }) => toBool(v)),
  NOT: (v) => !toBool(v),
  ISBLANK: (v) => v === '' || v == null,
  ISNUMBER: (v) => typeof v === 'number',
  ISTEXT: (v) => typeof v === 'string' && v !== '',
  ISERROR: (v) => isErr(v),
  LEN: (s) => toStr(s).length,
  UPPER: (s) => toStr(s).toUpperCase(),
  LOWER: (s) => toStr(s).toLowerCase(),
  PROPER: (s) => toStr(s).toLowerCase().replace(/(^|[^a-z])([a-z])/g, (m, a, b) => a + b.toUpperCase()),
  TRIM: (s) => toStr(s).trim().replace(/\s+/g, ' '),
  LEFT: (s, n = 1) => toStr(s).slice(0, toNum(n)),
  RIGHT: (s, n = 1) => { const t = toStr(s); const k = toNum(n); return k ? t.slice(-k) : ''; },
  MID: (s, st, n) => toStr(s).substr(toNum(st) - 1, toNum(n)),
  CONCAT: (...a) => flat(a).map(({ v }) => toStr(v)).join(''),
  CONCATENATE: (...a) => flat(a).map(({ v }) => toStr(v)).join(''),
  TEXTJOIN: (d, ignore, ...a) => flat(a).map(({ v }) => toStr(v)).filter((s) => !toBool(ignore) || s !== '').join(toStr(d)),
  SUBSTITUTE: (s, f, r) => toStr(s).split(toStr(f)).join(toStr(r)),
  REPLACE: (s, st, n, r) => { const t = toStr(s); const i = toNum(st) - 1; return t.slice(0, i) + toStr(r) + t.slice(i + toNum(n)); },
  REPT: (s, n) => toStr(s).repeat(Math.max(0, toNum(n))),
  FIND: (f, s, st = 1) => { const i = toStr(s).indexOf(toStr(f), toNum(st) - 1); if (i < 0) throw ERR.value; return i + 1; },
  SEARCH: (f, s, st = 1) => { const i = toStr(s).toLowerCase().indexOf(toStr(f).toLowerCase(), toNum(st) - 1); if (i < 0) throw ERR.value; return i + 1; },
  VALUE: (s) => toNum(s),
  TEXT: (v, fmt) => formatValue(toNum(v), excelFmtToOurs(toStr(fmt))),
  EXACT: (a, b) => toStr(a) === toStr(b),
  TODAY: () => Math.floor(dateToSerial(new Date())),
  NOW: () => dateToSerial(new Date()),
  DATE: (y, m, d) => dateToSerial(new Date(toNum(y), toNum(m) - 1, toNum(d))),
  YEAR: (s) => serialToDate(toNum(s)).getFullYear(),
  MONTH: (s) => serialToDate(toNum(s)).getMonth() + 1,
  DAY: (s) => serialToDate(toNum(s)).getDate(),
  WEEKDAY: (s) => serialToDate(toNum(s)).getDay() + 1,
  DAYS: (e, s) => Math.round(toNum(e) - toNum(s)),
  VLOOKUP: (key, table, col, approx = true) => lookup(key, area(table), toNum(col) - 1, toBool(approx), false),
  HLOOKUP: (key, table, row, approx = true) => lookup(key, area(table), toNum(row) - 1, toBool(approx), true),
  INDEX: (rng, r, c = 1) => { const a = area(rng); const row = a.length === 1 && c === 1 && toNum(r) > 1 ? 0 : toNum(r) - 1; const col = a.length === 1 && c === 1 && toNum(r) > 1 ? toNum(r) - 1 : toNum(c) - 1; const v = a[row]?.[col]; if (v === undefined) throw ERR.ref; return v; },
  MATCH: (key, rng, type = 1) => {
    const list = area(rng).length === 1 ? area(rng)[0] : area(rng).map((r) => r[0]);
    const t = toNum(type);
    if (t === 0) { const f = criteria(typeof key === 'number' ? key : `=${toStr(key)}`); const i = list.findIndex((v) => f(v)); if (i < 0) throw ERR.na; return i + 1; }
    let best = -1;
    for (let i = 0; i < list.length; i++) { const v = list[i]; if (v === '' || v == null) continue; if (t > 0 ? v <= key : v >= key) best = i; else break; }
    if (best < 0) throw ERR.na;
    return best + 1;
  },
  CHOOSE: (i, ...opts) => { const v = opts[toNum(i) - 1]; if (v === undefined) throw ERR.value; return v; },
  ROWS: (r) => area(r).length,
  COLUMNS: (r) => area(r)[0]?.length || 0,
};
FN.AVG = FN.AVERAGE;

function lookup(key, table, idx, approx, horizontal) {
  const rows = horizontal ? table[0].map((_, c) => table.map((r) => r[c])) : table;
  const eq = (v) => (typeof key === 'number' ? v === key : String(v ?? '').toLowerCase() === String(key ?? '').toLowerCase());
  let hit = -1;
  if (!approx) hit = rows.findIndex((r) => eq(r[0]));
  else for (let i = 0; i < rows.length; i++) { const v = rows[i][0]; if (v === '' || v == null) continue; if (v <= key) hit = i; else break; }
  if (hit < 0) throw ERR.na;
  const v = rows[hit][idx];
  if (v === undefined) throw ERR.ref;
  return v;
}

// ---------- evaluator ----------
/**
 * ctx: { getValue(sheetName|null, r, c) → value, maxRow, maxCol }
 */
export function evaluate(formula, ctx) {
  const ast = compile(formula);
  try {
    const v = ev(ast, ctx);
    if (Array.isArray(v)) return v[0]?.[0] ?? 0;
    if (typeof v === 'number' && !isFinite(v)) return ERR.num;
    return v === undefined || v === null ? 0 : v;
  } catch (e) {
    if (isErr(e)) return e;
    console.warn(e);
    return ERR.value;
  }
}

function ev(n, ctx) {
  switch (n.k) {
    case 'num': case 'str': case 'bool': return n.v;
    case 'empty': return '';
    case 'err': throw n.e;
    case 'ref': {
      const a = parseAddr(n.a);
      const v = ctx.getValue(n.sheet, a.r, a.c);
      if (v === undefined) throw ERR.ref;
      return v ?? '';
    }
    case 'range': {
      const a = parseAddr(n.a), b = parseAddr(n.b);
      const r1 = Math.min(a.r, b.r), r2 = Math.min(Math.max(a.r, b.r), ctx.maxRow(n.sheet));
      const c1 = Math.min(a.c, b.c), c2 = Math.min(Math.max(a.c, b.c), ctx.maxCol(n.sheet));
      const out = [];
      for (let r = r1; r <= r2; r++) { const row = []; for (let c = c1; c <= c2; c++) { const v = ctx.getValue(n.sheet, r, c); if (v === undefined) throw ERR.ref; row.push(v ?? ''); } out.push(row); }
      if (!out.length) out.push(['']);
      return out;
    }
    case 'neg': return -toNum(scalar(ev(n.e, ctx)));
    case 'pct': return toNum(scalar(ev(n.e, ctx))) / 100;
    case 'bin': {
      const l = scalar(ev(n.l, ctx)), r = scalar(ev(n.r, ctx));
      if (isErr(l)) throw l;
      if (isErr(r)) throw r;
      switch (n.op) {
        case '+': return toNum(l) + toNum(r);
        case '-': return toNum(l) - toNum(r);
        case '*': return toNum(l) * toNum(r);
        case '/': { const d = toNum(r); if (d === 0) throw ERR.div0; return toNum(l) / d; }
        case '^': return toNum(l) ** toNum(r);
        case '&': return toStr(l) + toStr(r);
        default: return compare(l, r, n.op);
      }
    }
    case 'fn': {
      const f = FN[n.name];
      if (!f) throw ERR.name;
      const lazy = n.name === 'IF' || n.name === 'IFERROR' || n.name === 'IFNA';
      if (lazy) {
        if (n.name === 'IF') {
          const c = scalar(ev(n.args[0], ctx));
          const branch = toBool(c) ? n.args[1] : n.args[2];
          return branch ? scalar(ev(branch, ctx)) : (toBool(c) ? true : false);
        }
        let v;
        try { v = scalar(ev(n.args[0], ctx)); } catch (e) { if (!isErr(e)) throw e; v = e; }
        if ((n.name === 'IFERROR' && isErr(v)) || (n.name === 'IFNA' && v === ERR.na)) return scalar(ev(n.args[1], ctx));
        return v;
      }
      const args = n.args.map((a) => {
        try { return ev(a, ctx); } catch (e) { if (isErr(e) && /^IS/.test(n.name)) return e; throw e; }
      });
      return f(...args);
    }
    default: throw ERR.value;
  }
}

const scalar = (v) => (Array.isArray(v) ? v[0]?.[0] ?? '' : v);

function compare(l, r, op) {
  let a = l, b = r;
  if (typeof a === 'string' && typeof b === 'string') { a = a.toLowerCase(); b = b.toLowerCase(); }
  else if (typeof a !== typeof b) {
    if (a === '' ) a = typeof b === 'number' ? 0 : typeof b === 'boolean' ? false : '';
    if (b === '') b = typeof a === 'number' ? 0 : typeof a === 'boolean' ? false : '';
  }
  switch (op) {
    case '=': return a === b;
    case '<>': return a !== b;
    case '<': return a < b;
    case '>': return a > b;
    case '<=': return a <= b;
    case '>=': return a >= b;
  }
  return false;
}

// ---------- display formats ----------
export const FORMATS = [
  { value: '', label: 'General' },
  { value: 'num', label: 'Number 1,234.56' },
  { value: 'int', label: 'Number 1,235' },
  { value: 'cur:$', label: 'Currency $' },
  { value: 'cur:₦', label: 'Currency ₦' },
  { value: 'cur:€', label: 'Currency €' },
  { value: 'cur:£', label: 'Currency £' },
  { value: 'pct', label: 'Percent %' },
  { value: 'date', label: 'Date' },
  { value: 'datetime', label: 'Date & time' },
  { value: 'text', label: 'Plain text' },
];

function excelFmtToOurs(f) {
  if (/%/.test(f)) return 'pct';
  if (/[ymd]/i.test(f)) return 'date';
  if (/0\.0/.test(f)) return 'num';
  return '';
}

export function formatValue(v, fmt) {
  if (isErr(v)) return v.code;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v !== 'number') return v == null ? '' : String(v);
  if (!fmt || fmt === 'text') return fmtGeneral(v);
  if (fmt === 'num') return v.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  if (fmt === 'int') return v.toLocaleString(undefined, { maximumFractionDigits: 0 });
  if (fmt.startsWith('cur:')) { const sym = fmt.slice(4); const s = Math.abs(v).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 }); return `${v < 0 ? '-' : ''}${sym}${s}`; }
  if (fmt === 'pct') return `${parseFloat((v * 100).toFixed(2))}%`;
  if (fmt === 'date') return serialToDate(v).toLocaleDateString();
  if (fmt === 'datetime') return serialToDate(v).toLocaleString();
  return fmtGeneral(v);
}

/** Interprets a typed literal: numbers, percents, booleans, dates (as serials). */
export function parseLiteral(raw) {
  const s = String(raw).trim();
  if (s === '') return '';
  if (/^[-+]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$|^[-+]?\.\d+$/.test(s)) return Number(s.replace(/,/g, ''));
  if (/^[-+]?\d+(\.\d+)?e[-+]?\d+$/i.test(s)) return Number(s);
  if (/^[-+]?\d+(\.\d+)?%$/.test(s)) return parseFloat(s) / 100;
  if (/^(true|false)$/i.test(s)) return s.toUpperCase() === 'TRUE';
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) { const [y, m, d] = s.split('-').map(Number); return { date: dateToSerial(new Date(y, m - 1, d)) }; }
  return raw;
}

/** Shifts row/column references in a formula (for row/column insert & delete). */
export function shiftFormula(formula, { axis, at, delta }) {
  return formula.split('"').map((seg, i) => (i % 2 ? seg : seg.replace(/(?<![A-Za-z_\d!.])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (m, d1, col, d2, row) => {
    let r = +row - 1, c = colIndex(col);
    if (axis === 'row' && r >= at) { if (delta < 0 && r < at - delta) return '#REF!'; r += delta; }
    if (axis === 'col' && c >= at) { if (delta < 0 && c < at - delta) return '#REF!'; c += delta; }
    return `${d1}${colName(c)}${d2}${r + 1}`;
  }))).join('"');
}
