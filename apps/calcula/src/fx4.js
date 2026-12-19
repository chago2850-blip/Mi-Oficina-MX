// Calcula Datos — funciones de Excel que le faltaban a HyperFormula (0.22):
// DIVIDIRTEXTO, REGEX…, AGRUPARPOR, PORCENTAJEDE, RECORTARRANGO, COINCIDIRX, ORDENARPOR, MATRIZALEAT,
// EXPANDIR, CONCAT, INDIRECTO, JERARQUIA, FRECUENCIA, TENDENCIA, AGREGAR, PRONOSTICO.ETS… GPL-3.0
import { HyperFormula, FunctionPlugin, FunctionArgumentType, ArraySize, SimpleRangeValue, CellError, ErrorType, EmptyValue } from 'hyperformula';

const VAL = (m) => new CellError(ErrorType.VALUE, m);
const NA = () => new CellError(ErrorType.NA);
const isRange = (v) => v instanceof SimpleRangeValue;
const plain = (v) => { if (v === EmptyValue) return null; if (v && typeof v === 'object' && !(v instanceof CellError) && !isRange(v) && 'val' in v) return v.val; return v; };
const rows2d = (v) => (isRange(v) ? v.data.map((r) => r.map(plain)) : [[plain(v)]]);
const flat = (v) => rows2d(v).flat();
const nums = (v) => flat(v).filter((x) => typeof x === 'number');
const out = (m) => (m.length === 1 && m[0].length === 1 ? m[0][0] : SimpleRangeValue.onlyValues(m.map((r) => r.map((x) => (x == null ? '' : x)))));
const isErr = (v) => v instanceof CellError;
const str = (v) => (v == null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v));
const toNum = (v, d = 0) => { v = plain(v); if (v == null || v === '') return d; if (typeof v === 'number') return v; if (typeof v === 'boolean') return Number(v); const n = Number(v); return Number.isNaN(n) ? NaN : n; };
const LAZY = { doesNotNeedArgumentsToBeComputed: true };
const any = (n) => Array.from({ length: n }, () => ({ argumentType: FunctionArgumentType.ANY }));

// agregaciones que se pueden pasar por nombre (eta): AGRUPARPOR(A2:A9; B2:B9; SUMA)
const AGG = {
  SUM: (a) => a.reduce((s, x) => s + x, 0), AVERAGE: (a) => (a.length ? a.reduce((s, x) => s + x, 0) / a.length : new CellError(ErrorType.DIV_BY_ZERO)),
  COUNT: (a) => a.length, COUNTA: (a, all) => all.filter((x) => x != null && x !== '').length, MAX: (a) => (a.length ? Math.max(...a) : 0), MIN: (a) => (a.length ? Math.min(...a) : 0),
  PRODUCT: (a) => a.reduce((s, x) => s * x, 1), MEDIAN: (a) => { if (!a.length) return NA(); const s = [...a].sort((x, y) => x - y); const m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; },
  'STDEV.S': (a) => { const n = a.length; if (n < 2) return new CellError(ErrorType.DIV_BY_ZERO); const mu = a.reduce((s, x) => s + x, 0) / n; return Math.sqrt(a.reduce((s, x) => s + (x - mu) ** 2, 0) / (n - 1)); },
  'VAR.S': (a) => { const n = a.length; if (n < 2) return new CellError(ErrorType.DIV_BY_ZERO); const mu = a.reduce((s, x) => s + x, 0) / n; return a.reduce((s, x) => s + (x - mu) ** 2, 0) / (n - 1); },
  ARRAYTOTEXT: (a, all) => all.map(str).join(', '), PERCENTOF: null,
};
AGG.STDEV = AGG['STDEV.S']; AGG.VAR = AGG['VAR.S'];
export const ES_AGG = { SUMA: 'SUM', PROMEDIO: 'AVERAGE', CONTAR: 'COUNT', CONTARA: 'COUNTA', MAX: 'MAX', MIN: 'MIN', PRODUCTO: 'PRODUCT', MEDIANA: 'MEDIAN', 'DESVEST.M': 'STDEV.S', DESVEST: 'STDEV', 'VAR.S': 'VAR.S', VAR: 'VAR', MATRIZATEXTO: 'ARRAYTOTEXT', PORCENTAJEDE: 'PERCENTOF' };

// Suavizado exponencial triple (Holt-Winters aditivo), como PRONOSTICO.ETS
export function etsFit(y, season) {
  const n = y.length;
  let best = null;
  const m = season > 1 && n >= 2 * season ? season : 0;
  const grid = [0.05, 0.15, 0.3, 0.5, 0.7, 0.9];
  for (const a of grid) for (const b of [0.01, 0.05, 0.15, 0.3]) for (const g of m ? [0.05, 0.2, 0.5] : [0]) {
    let L = y[0], T = n > 1 ? (m ? (y.slice(m, 2 * m).reduce((s, x) => s + x, 0) - y.slice(0, m).reduce((s, x) => s + x, 0)) / (m * m) : y[1] - y[0]) : 0;
    const S = m ? (() => { const mu = y.slice(0, m).reduce((s, x) => s + x, 0) / m; L = mu; return y.slice(0, m).map((x) => x - mu); })() : [];
    let sse = 0; const res = [];
    for (let t = m ? m : 1; t < n; t++) {
      const s = m ? S[t % m] : 0;
      const f = L + T + s; const e = y[t] - f; sse += e * e; res.push(e);
      const L0 = L;
      L = a * (y[t] - s) + (1 - a) * (L + T);
      T = b * (L - L0) + (1 - b) * T;
      if (m) S[t % m] = g * (y[t] - L) + (1 - g) * s;
    }
    if (!best || sse < best.sse) best = { sse, L, T, S: [...S], m, n, a, b, g, sd: Math.sqrt(sse / Math.max(1, res.length)) };
  }
  best.at = (h) => best.L + h * best.T + (best.m ? best.S[(best.n - 1 + h) % best.m] : 0);
  return best;
}
export function detectSeason(y) {
  const n = y.length; if (n < 8) return 0;
  const mu = y.reduce((s, x) => s + x, 0) / n; const v = y.reduce((s, x) => s + (x - mu) ** 2, 0); if (!v) return 0;
  // quita la tendencia antes de buscar el periodo
  const d = y.map((x, i) => (i ? x - y[i - 1] : 0)).slice(1); const dm = d.reduce((s, x) => s + x, 0) / d.length; const dv = d.reduce((s, x) => s + (x - dm) ** 2, 0) || 1;
  let bestK = 0, bestR = 0.3;
  for (let k = 2; k <= Math.min(Math.floor(d.length / 2), 366); k++) { let c = 0; for (let i = k; i < d.length; i++) c += (d[i] - dm) * (d[i - k] - dm); const r = c / dv; if (r > bestR) { bestR = r; bestK = k; } }
  return bestK;
}

class Oficina4Plugin extends FunctionPlugin {
  v(ast, state) { return this.evaluateAst(ast, state); }
  a(ast, i, state, d) { return ast.args[i] && ast.args[i].type !== 'EMPTY' ? plain(this.v(ast.args[i], state)) : d; }
  lit(ast) { if (!ast) return null; if (ast.type === 'NUMBER') return ast.value; if (ast.type === 'MINUS_UNARY_OP' && ast.value?.type === 'NUMBER') return -ast.value.value; return null; }
  sz(ast, state) { return this.arraySizeForAst(ast, state); }
  // tamaño calculando el resultado ya (para funciones cuyo tamaño depende de los datos)
  static dyn(method) { return function size(ast, state) { try { const r = this[method](ast, state); return isRange(r) ? new ArraySize(r.width(), r.height()) : ArraySize.scalar(); } catch { return ArraySize.scalar(); } }; }

  // ---------------- texto
  textsplit(ast, state) {
    const text = str(this.a(ast, 0, state, '')); const cd = this.a(ast, 1, state, null), rd = this.a(ast, 2, state, null);
    const ignore = !!this.a(ast, 3, state, false), ci = Number(this.a(ast, 4, state, 0)) === 1, pad = this.a(ast, 5, state, NA());
    const delims = (d) => (d == null || d === '' ? [] : (Array.isArray(d) ? d : [d]).map(str).filter(Boolean));
    const arr = (i) => { const x = ast.args[i] && ast.args[i].type !== 'EMPTY' ? this.v(ast.args[i], state) : null; return x == null ? [] : isRange(x) ? flat(x) : [plain(x)]; };
    const cds = delims(arr(1)), rds = delims(arr(2)); void cd; void rd;
    const split = (s, ds) => { if (!ds.length) return [s]; const re = new RegExp(ds.map((d) => d.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|'), ci ? 'gi' : 'g'); let p = s.split(re); if (ignore) p = p.filter((x) => x !== ''); return p; };
    const rows = split(text, rds).map((r) => split(r, cds));
    const w = Math.max(...rows.map((r) => r.length));
    return out(rows.map((r) => Array.from({ length: w }, (_, i) => (i < r.length ? r[i] : pad))));
  }
  re(ast, i, ci, state) { const p = str(this.a(ast, i, state, '')); try { return new RegExp(p, ci ? 'i' : ''); } catch { return null; } }
  regextest(ast, state) { const re = this.re(ast, 1, Number(this.a(ast, 2, state, 0)) === 1, state); if (!re) return VAL('Patrón no válido'); return re.test(str(this.a(ast, 0, state, ''))); }
  regexextract(ast, state) {
    const mode = Number(this.a(ast, 2, state, 0)); const ci = Number(this.a(ast, 3, state, 0)) === 1;
    const p = str(this.a(ast, 1, state, '')); let re; try { re = new RegExp(p, `g${ci ? 'i' : ''}`); } catch { return VAL('Patrón no válido'); }
    const t = str(this.a(ast, 0, state, ''));
    const ms = [...t.matchAll(re)]; if (!ms.length) return NA();
    if (mode === 1) return out(ms.map((m) => [m[0]]));
    if (mode === 2) return ms[0].length > 1 ? out([ms[0].slice(1).map((x) => x ?? '')]) : ms[0][0];
    return ms[0][0];
  }
  regexreplace(ast, state) {
    const occ = Number(this.a(ast, 3, state, 0)); const ci = Number(this.a(ast, 4, state, 0)) === 1;
    let re; try { re = new RegExp(str(this.a(ast, 1, state, '')), `g${ci ? 'i' : ''}`); } catch { return VAL('Patrón no válido'); }
    const t = str(this.a(ast, 0, state, '')); const rep = str(this.a(ast, 2, state, ''));
    if (!occ) return t.replace(re, rep);
    const all = [...t.matchAll(re)]; const m = occ > 0 ? all[occ - 1] : all[all.length + occ]; if (!m) return t;
    return t.slice(0, m.index) + m[0].replace(new RegExp(re.source, re.flags.replace('g', '')), rep) + t.slice(m.index + m[0].length);
  }
  concat(ast, state) { let s = ''; for (const a of ast.args) { const x = this.v(a, state); if (isErr(x)) return x; for (const y of flat(x)) { if (isErr(y)) return y; s += str(y); } } return s; }
  valuetotext(ast, state) { const x = this.a(ast, 0, state, ''); const f = Number(this.a(ast, 1, state, 0)); return f === 1 && typeof x === 'string' ? `"${x}"` : str(x); }
  arraytotext(ast, state) { const m = rows2d(this.v(ast.args[0], state)); const f = Number(this.a(ast, 1, state, 0)); const q = (x) => (f === 1 && typeof x === 'string' ? `"${x}"` : str(x)); return f === 1 ? `{${m.map((r) => r.map(q).join(',')).join(';')}}` : m.flat().map(q).join(', '); }
  numbervalue(ast, state) { const t = str(this.a(ast, 0, state, '')); const d = str(this.a(ast, 1, state, '.')) || '.'; const g = str(this.a(ast, 2, state, ',')) || ','; let s = t.split(g).join('').replace(/\s/g, ''); s = s.split(d).join('.'); let k = 1; while (s.endsWith('%')) { s = s.slice(0, -1); k /= 100; } const n = Number(s); return s === '' ? 0 : Number.isNaN(n) ? VAL('No es un número') : n * k; }
  encodeurl(ast, state) { return encodeURIComponent(str(this.a(ast, 0, state, ''))); }

  // ---------------- búsqueda y matrices
  xmatch(ast, state) {
    const look = this.a(ast, 0, state, null); const arr = flat(this.v(ast.args[1], state));
    const mode = Number(this.a(ast, 2, state, 0)); const search = Number(this.a(ast, 3, state, 1));
    const eq = (x) => { if (typeof look === 'string' && typeof x === 'string') { if (mode === 2) return new RegExp(`^${look.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.')}$`, 'i').test(x); return look.toLowerCase() === x.toLowerCase(); } return look === x; };
    const idx = search < 0 ? [...arr.keys()].reverse() : [...arr.keys()];
    for (const i of idx) if (eq(arr[i])) return i + 1;
    if (mode === -1 || mode === 1) {
      let bi = -1;
      for (const i of idx) { const x = arr[i]; if (typeof x !== typeof look || x == null) continue; if (mode === -1 ? x < look && (bi < 0 || x > arr[bi]) : x > look && (bi < 0 || x < arr[bi])) bi = i; }
      if (bi >= 0) return bi + 1;
    }
    return NA();
  }
  sortby(ast, state) {
    const m = rows2d(this.v(ast.args[0], state));
    const keys = [];
    for (let i = 1; i < ast.args.length; i += 2) keys.push([flat(this.v(ast.args[i], state)), ast.args[i + 1] ? Number(plain(this.v(ast.args[i + 1], state))) || 1 : 1]);
    if (keys.some(([k]) => k.length !== m.length)) return VAL('Los criterios deben tener el mismo número de filas');
    const cmp = (x, y) => (x == null ? 1 : y == null ? -1 : typeof x === 'number' && typeof y === 'number' ? x - y : str(x).localeCompare(str(y), 'es', { sensitivity: 'base', numeric: true }));
    const idx = m.map((_, i) => i).sort((i, j) => { for (const [k, o] of keys) { const d = cmp(k[i], k[j]); if (d) return d * o; } return i - j; });
    return out(idx.map((i) => m[i]));
  }
  randarray(ast, state) {
    const R = Math.max(1, Number(this.a(ast, 0, state, 1))), C = Math.max(1, Number(this.a(ast, 1, state, 1)));
    const lo = Number(this.a(ast, 2, state, 0)), hi = Number(this.a(ast, 3, state, 1)); const int = !!this.a(ast, 4, state, false);
    return out(Array.from({ length: R }, () => Array.from({ length: C }, () => (int ? Math.floor(lo + Math.random() * (hi - lo + 1)) : lo + Math.random() * (hi - lo)))));
  }
  randarraySize(ast) { const r = ast.args[0] ? this.lit(ast.args[0]) : 1; const c = ast.args[1] ? this.lit(ast.args[1]) : 1; return r >= 1 && c >= 1 ? new ArraySize(c, r) : ArraySize.error(); }
  expand(ast, state) {
    const m = rows2d(this.v(ast.args[0], state)); const R = Number(this.a(ast, 1, state, m.length)) || m.length; const C = Number(this.a(ast, 2, state, m[0].length)) || m[0].length; const pad = this.a(ast, 3, state, NA());
    if (R < m.length || C < m[0].length) return VAL('EXPANDIR no puede reducir la matriz');
    return out(Array.from({ length: R }, (_, i) => Array.from({ length: C }, (__, j) => (i < m.length && j < m[0].length ? m[i][j] : pad))));
  }
  expandSize(ast, state) { const s = this.sz(ast.args[0], state); const r = ast.args[1] && ast.args[1].type !== 'EMPTY' ? this.lit(ast.args[1]) : s.height; const c = ast.args[2] && ast.args[2].type !== 'EMPTY' ? this.lit(ast.args[2]) : s.width; return r && c ? new ArraySize(c, r) : ArraySize.error(); }
  wrapcols(ast, state) {
    const v = flat(this.v(ast.args[0], state)); const k = Number(this.a(ast, 1, state, 1)); const pad = this.a(ast, 2, state, NA()); if (!(k >= 1)) return VAL('Tamaño no válido');
    const cols = Math.ceil(v.length / k); return out(Array.from({ length: k }, (_, i) => Array.from({ length: cols }, (__, j) => (j * k + i < v.length ? v[j * k + i] : pad))));
  }
  trimrange(ast, state) {
    const m = rows2d(this.v(ast.args[0], state)); const tr = Number(this.a(ast, 1, state, 3)), tc = Number(this.a(ast, 2, state, 3));
    const empty = (x) => x == null || x === '';
    let r1 = 0, r2 = m.length - 1, c1 = 0, c2 = m[0].length - 1;
    const rowEmpty = (r) => m[r].slice(c1, c2 + 1).every(empty), colEmpty = (c) => m.slice(r1, r2 + 1).every((row) => empty(row[c]));
    if (tr & 1) while (r1 < r2 && rowEmpty(r1)) r1++; if (tr & 2) while (r2 > r1 && rowEmpty(r2)) r2--;
    if (tc & 1) while (c1 < c2 && colEmpty(c1)) c1++; if (tc & 2) while (c2 > c1 && colEmpty(c2)) c2--;
    return out(m.slice(r1, r2 + 1).map((r) => r.slice(c1, c2 + 1)));
  }
  indirect(ast, state) {
    let ref = str(this.a(ast, 0, state, '')).trim(); const a1 = this.a(ast, 1, state, true);
    let sheet = state.formulaAddress.sheet;
    const mm = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(ref);
    if (mm) { const name = (mm[1] ? mm[1].replace(/''/g, "'") : mm[2]).toLowerCase(); const id = this.dependencyGraph.sheetMapping.mappingFromCanonicalNameToId?.get(name); if (id === undefined) return new CellError(ErrorType.REF); sheet = id; ref = mm[3]; }
    const cell = (s) => {
      if (a1 === false || a1 === 0) { const r = /^R\[?(-?\d+)\]?C\[?(-?\d+)\]?$/i.exec(s); return r ? { r: Number(r[1]) - 1, c: Number(r[2]) - 1 } : null; }
      const r = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(s); if (!r) return null; return { r: Number(r[2]) - 1, c: r[1].toUpperCase().split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1 };
    };
    const [p, q] = ref.split(':'); const A = cell(p), B = q ? cell(q) : A;
    if (!A || !B) return new CellError(ErrorType.REF);
    const get = (r, c) => plain(this.dependencyGraph.getCellValue({ sheet, row: r, col: c }));
    if (A.r === B.r && A.c === B.c) { const x = get(A.r, A.c); return x == null ? 0 : x; }
    const rows = []; for (let r = Math.min(A.r, B.r); r <= Math.max(A.r, B.r); r++) { const row = []; for (let c = Math.min(A.c, B.c); c <= Math.max(A.c, B.c); c++) row.push(get(r, c)); rows.push(row); }
    return out(rows);
  }

  // ---------------- AGRUPARPOR
  aggFn(node) {
    const n = node?.type === 'NAMED_EXPRESSION' ? node.expressionName.toUpperCase() : node?.type === 'FUNCTION_CALL' && !node.args.length ? node.procedureName : null;
    const k = n ? (ES_AGG[n] || n) : null;
    return k && k in AGG ? k : null;
  }
  groupby(ast, state) {
    const keys = rows2d(this.v(ast.args[0], state)); const vals = rows2d(this.v(ast.args[1], state));
    if (keys.length !== vals.length) return VAL('Las filas y los valores deben tener el mismo alto');
    const fnNode = ast.args[2]; const fk = this.aggFn(fnNode);
    const headers = Number(this.a(ast, 3, state, 0)); const total = Number(this.a(ast, 4, state, 1)); const order = Number(this.a(ast, 5, state, 1));
    const filt = ast.args[6] && ast.args[6].type !== 'EMPTY' ? flat(this.v(ast.args[6], state)) : null;
    let start = 0; let hdrK = null, hdrV = null;
    if (headers === 1 || headers === 3) { hdrK = keys[0]; hdrV = vals[0]; start = 1; }
    const groups = new Map();
    for (let i = start; i < keys.length; i++) {
      if (filt && !filt[i]) continue;
      const k = keys[i]; if (k.every((x) => x == null || x === '')) continue;
      const id = JSON.stringify(k.map((x) => (typeof x === 'string' ? x.toLowerCase() : x)));
      if (!groups.has(id)) groups.set(id, { k, rows: [] });
      groups.get(id).rows.push(vals[i]);
    }
    const allRows = [...groups.values()].flatMap((g) => g.rows);
    const calc = (rows, col) => {
      const all = rows.map((r) => r[col]); const ns = all.filter((x) => typeof x === 'number');
      if (fk === 'PERCENTOF') { const tot = allRows.map((r) => r[col]).filter((x) => typeof x === 'number').reduce((s, x) => s + x, 0); return tot ? ns.reduce((s, x) => s + x, 0) / tot : new CellError(ErrorType.DIV_BY_ZERO); }
      if (fk) return plain(AGG[fk](ns, all));
      if (fnNode?.type === 'FUNCTION_CALL' && fnNode.procedureName === 'LAMBDA' && fnNode.args.length === 2) {
        const p = fnNode.args[0].expressionName?.toUpperCase(); const arr = SimpleRangeValue.onlyValues(all.map((x) => [x == null ? '' : x]));
        const sub = (n) => { if (!n || typeof n !== 'object') return n; if (n.type === 'NAMED_EXPRESSION' && n.expressionName.toUpperCase() === p) return { type: 'ARRAY', args: all.map((x) => [typeof x === 'number' ? { type: 'NUMBER', value: x } : { type: 'STRING', value: str(x) }]) }; const o = { ...n }; if (Array.isArray(n.args)) o.args = n.args.map((a) => (Array.isArray(a) ? a.map(sub) : sub(a))); for (const kk of ['left', 'right', 'value', 'expression']) if (n[kk]?.type) o[kk] = sub(n[kk]); return o; };
        void arr; return plain(this.v(sub(fnNode.args[1]), state));
      }
      return VAL('Función de agregación no válida');
    };
    let list = [...groups.values()].map((g) => ({ k: g.k, v: vals[0].map((_, c) => calc(g.rows, c)) }));
    const so = Math.abs(order) || 1; const desc = order < 0;
    const sv = (x) => (so <= keys[0].length ? x.k[so - 1] : x.v[so - 1 - keys[0].length]);
    list.sort((x, y) => { const a = sv(x), b = sv(y); const d = typeof a === 'number' && typeof b === 'number' ? a - b : str(a).localeCompare(str(b), 'es', { sensitivity: 'base', numeric: true }); return desc ? -d : d; });
    const res = [];
    if (hdrK) res.push([...hdrK.map(str), ...hdrV.map(str)]);
    for (const x of list) res.push([...x.k, ...x.v]);
    if (total) res.push(['Total', ...Array(keys[0].length - 1).fill(''), ...vals[0].map((_, c) => calc(allRows, c))]);
    return out(res);
  }
  percentof(ast, state) { const a = nums(this.v(ast.args[0], state)).reduce((s, x) => s + x, 0); const b = nums(this.v(ast.args[1], state)).reduce((s, x) => s + x, 0); return b ? a / b : new CellError(ErrorType.DIV_BY_ZERO); }

  // ---------------- estadística
  rank(ast, state, avg = false) {
    const x = toNum(this.a(ast, 0, state, null)); const ref = nums(this.v(ast.args[1], state)); const asc = !!Number(this.a(ast, 2, state, 0));
    if (!ref.includes(x)) return NA();
    const better = ref.filter((y) => (asc ? y < x : y > x)).length; const ties = ref.filter((y) => y === x).length;
    return avg ? better + (ties + 1) / 2 : better + 1;
  }
  rankavg(ast, state) { return this.rank(ast, state, true); }
  percentrank(ast, state) {
    const a = nums(this.v(ast.args[0], state)).sort((p, q) => p - q); const x = toNum(this.a(ast, 1, state, null)); const sig = Number(this.a(ast, 2, state, 3));
    if (!a.length || x < a[0] || x > a[a.length - 1]) return NA();
    let i = a.findIndex((y) => y >= x); let r;
    if (a[i] === x) r = a.filter((y) => y < x).length / (a.length - 1);
    else { const lo = a[i - 1], hi = a[i]; r = ((i - 1) + (x - lo) / (hi - lo)) / (a.length - 1); }
    const k = 10 ** sig; return Math.floor(r * k) / k;
  }
  frequency(ast, state) {
    const d = nums(this.v(ast.args[0], state)); const b = nums(this.v(ast.args[1], state)).sort((p, q) => p - q);
    const c = Array(b.length + 1).fill(0); for (const x of d) { const i = b.findIndex((y) => x <= y); c[i < 0 ? b.length : i]++; }
    return out(c.map((x) => [x]));
  }
  frequencySize(ast, state) { const s = this.sz(ast.args[1], state); return new ArraySize(1, s.width * s.height + 1); }
  linfit(ys, xs) { const n = ys.length; const mx = xs.reduce((s, x) => s + x, 0) / n, my = ys.reduce((s, x) => s + x, 0) / n; let sxy = 0, sxx = 0; for (let i = 0; i < n; i++) { sxy += (xs[i] - mx) * (ys[i] - my); sxx += (xs[i] - mx) ** 2; } const m = sxx ? sxy / sxx : 0; return { m, b: my - m * mx }; }
  trendlike(ast, state, log) {
    const ys = nums(this.v(ast.args[0], state)); const xs = ast.args[1] && ast.args[1].type !== 'EMPTY' ? nums(this.v(ast.args[1], state)) : ys.map((_, i) => i + 1);
    if (xs.length !== ys.length || ys.length < 2) return VAL('Datos insuficientes');
    if (log && ys.some((y) => y <= 0)) return new CellError(ErrorType.NUM);
    const { m, b } = this.linfit(log ? ys.map(Math.log) : ys, xs);
    const nx = ast.args[2] && ast.args[2].type !== 'EMPTY' ? rows2d(this.v(ast.args[2], state)) : xs.map((x) => [x]);
    return out(nx.map((r) => r.map((x) => (log ? Math.exp(b + m * toNum(x)) : b + m * toNum(x)))));
  }
  trend(ast, state) { return this.trendlike(ast, state, false); }
  growth(ast, state) { return this.trendlike(ast, state, true); }
  trendSize(ast, state) { return this.sz(ast.args[2] && ast.args[2].type !== 'EMPTY' ? ast.args[2] : (ast.args[1] && ast.args[1].type !== 'EMPTY' ? ast.args[1] : ast.args[0]), state); }
  aggregate(ast, state) {
    const fn = Number(this.a(ast, 0, state, 9)); const opt = Number(this.a(ast, 1, state, 0)); const skipErr = [2, 3, 6, 7].includes(opt);
    const vals = []; for (const a of ast.args.slice(2, fn >= 14 ? 3 : undefined)) for (const x of flat(this.v(a, state))) { if (isErr(x)) { if (skipErr) continue; return x; } if (typeof x === 'number') vals.push(x); }
    const k = fn >= 14 ? Number(this.a(ast, 3, state, 0)) : 0;
    const s = [...vals].sort((p, q) => p - q);
    const pct = (p, exc) => { const n = s.length; const h = exc ? (n + 1) * p - 1 : (n - 1) * p; if (h < 0 || h > n - 1) return new CellError(ErrorType.NUM); const lo = Math.floor(h); return s[lo] + (h - lo) * ((s[lo + 1] ?? s[lo]) - s[lo]); };
    const F = { 1: () => AGG.AVERAGE(vals), 2: () => vals.length, 3: () => vals.length, 4: () => AGG.MAX(vals), 5: () => AGG.MIN(vals), 6: () => AGG.PRODUCT(vals), 7: () => AGG['STDEV.S'](vals), 8: () => { const n = vals.length; const mu = AGG.SUM(vals) / n; return Math.sqrt(vals.reduce((t, x) => t + (x - mu) ** 2, 0) / n); }, 9: () => AGG.SUM(vals), 10: () => AGG['VAR.S'](vals), 11: () => { const n = vals.length; const mu = AGG.SUM(vals) / n; return vals.reduce((t, x) => t + (x - mu) ** 2, 0) / n; }, 12: () => AGG.MEDIAN(vals), 13: () => { const c = new Map(); vals.forEach((x) => c.set(x, (c.get(x) || 0) + 1)); let b = null; for (const [x, n] of c) if (n > 1 && (!b || n > b[1])) b = [x, n]; return b ? b[0] : NA(); }, 14: () => s[s.length - k] ?? new CellError(ErrorType.NUM), 15: () => s[k - 1] ?? new CellError(ErrorType.NUM), 16: () => pct(k, false), 17: () => pct(k / 4, false), 18: () => pct(k, true), 19: () => pct(k / 4, true) };
    return F[fn] ? F[fn]() : VAL('Función no válida');
  }
  ets(ast, state, what) {
    const t = toNum(this.a(ast, 0, state, null)); const y = nums(this.v(ast.args[1], state)); const x = nums(this.v(ast.args[2], state));
    if (y.length !== x.length || y.length < 3) return VAL('Datos insuficientes');
    const order = x.map((_, i) => i).sort((i, j) => x[i] - x[j]); const ys = order.map((i) => y[i]), xs = order.map((i) => x[i]);
    const step = xs.length > 1 ? (xs[xs.length - 1] - xs[0]) / (xs.length - 1) : 1;
    let season = what === 'season' ? 1 : Number(this.a(ast, 3, state, 1));
    const sArg = what === 'confint' ? 4 : 3; season = ast.args[sArg] && ast.args[sArg].type !== 'EMPTY' ? Number(plain(this.v(ast.args[sArg], state))) : 1;
    if (season === 1) season = detectSeason(ys);
    if (what === 'season') return season;
    const fit = etsFit(ys, season);
    const h = Math.max(1, Math.round((t - xs[xs.length - 1]) / step));
    if (what === 'confint') { const conf = Number(this.a(ast, 3, state, 0.95)); const z = conf >= 0.99 ? 2.576 : conf >= 0.95 ? 1.96 : conf >= 0.9 ? 1.645 : 1.282; return z * fit.sd * Math.sqrt(h); }
    return fit.at(h);
  }
  etsF(ast, state) { return this.ets(ast, state, 'value'); }
  etsConf(ast, state) { return this.ets(ast, state, 'confint'); }
  etsSeason(ast, state) { const y = nums(this.v(ast.args[0], state)); return detectSeason(y); }
  checkbox() { return false; }
}
const P = Oficina4Plugin.prototype;
for (const m of ['sortby', 'textsplit', 'regexextract', 'groupby', 'trimrange', 'indirect', 'wrapcols']) P[`${m}Size`] = Oficina4Plugin.dyn(m);

const F = (method, n, extra = {}) => ({ method, ...LAZY, parameters: any(n), ...extra });
Oficina4Plugin.implementedFunctions = {
  TEXTSPLIT: F('textsplit', 2, { repeatLastArgs: 0, sizeOfResultArrayMethod: 'textsplitSize' }),
  REGEXTEST: F('regextest', 2), REGEXEXTRACT: F('regexextract', 2, { sizeOfResultArrayMethod: 'regexextractSize' }), REGEXREPLACE: F('regexreplace', 3),
  CONCAT: F('concat', 1, { repeatLastArgs: 1 }), VALUETOTEXT: F('valuetotext', 1), ARRAYTOTEXT: F('arraytotext', 1), NUMBERVALUE: F('numbervalue', 1), ENCODEURL: F('encodeurl', 1),
  XMATCH: F('xmatch', 2), SORTBY: F('sortby', 2, { repeatLastArgs: 1, sizeOfResultArrayMethod: 'sortbySize' }),
  RANDARRAY: F('randarray', 0, { isVolatile: true, sizeOfResultArrayMethod: 'randarraySize' }), EXPAND: F('expand', 2, { sizeOfResultArrayMethod: 'expandSize' }), WRAPCOLS: F('wrapcols', 2, { sizeOfResultArrayMethod: 'wrapcolsSize' }),
  TRIMRANGE: F('trimrange', 1, { sizeOfResultArrayMethod: 'trimrangeSize' }), INDIRECT: F('indirect', 1, { isVolatile: true, sizeOfResultArrayMethod: 'indirectSize' }),
  GROUPBY: F('groupby', 3, { sizeOfResultArrayMethod: 'groupbySize' }), PERCENTOF: F('percentof', 2),
  RANK: F('rank', 2), 'RANK.EQ': F('rank', 2), 'RANK.AVG': F('rankavg', 2), PERCENTRANK: F('percentrank', 2), 'PERCENTRANK.INC': F('percentrank', 2),
  FREQUENCY: F('frequency', 2, { sizeOfResultArrayMethod: 'frequencySize' }), TREND: F('trend', 1, { sizeOfResultArrayMethod: 'trendSize' }), GROWTH: F('growth', 1, { sizeOfResultArrayMethod: 'trendSize' }),
  AGGREGATE: F('aggregate', 3, { repeatLastArgs: 1 }),
  'FORECAST.ETS': F('etsF', 3), 'FORECAST.ETS.CONFINT': F('etsConf', 3), 'FORECAST.ETS.SEASONALITY': F('etsSeason', 2),
};
// parámetros opcionales: HyperFormula pide la cantidad mínima; se marcan como opcionales los demás
for (const [, d] of Object.entries(Oficina4Plugin.implementedFunctions)) d.parameters = [...d.parameters, ...Array.from({ length: 6 }, () => ({ argumentType: FunctionArgumentType.ANY, optionalArg: true }))].slice(0, d.repeatLastArgs ? d.parameters.length : d.parameters.length + 6);
const names4 = Object.keys(Oficina4Plugin.implementedFunctions);
HyperFormula.registerFunctionPlugin(Oficina4Plugin, { enGB: Object.fromEntries(names4.map((n) => [n, n])) });

export const ES_NAMES4 = {
  TEXTSPLIT: 'DIVIDIRTEXTO', REGEXTEST: 'REGEXPRUEBA', REGEXEXTRACT: 'REGEXEXTRAE', REGEXREPLACE: 'REGEXREEMPLAZAR', CONCAT: 'CONCAT', VALUETOTEXT: 'VALORATEXTO', ARRAYTOTEXT: 'MATRIZATEXTO',
  NUMBERVALUE: 'VALOR.NUMERO', ENCODEURL: 'URLCODIF', XMATCH: 'COINCIDIRX', SORTBY: 'ORDENARPOR', RANDARRAY: 'MATRIZALEAT', EXPAND: 'EXPANDIR', WRAPCOLS: 'AJUSTARCOLS', TRIMRANGE: 'RECORTARRANGO',
  INDIRECT: 'INDIRECTO', GROUPBY: 'AGRUPARPOR', PERCENTOF: 'PORCENTAJEDE', RANK: 'JERARQUIA', 'RANK.EQ': 'JERARQUIA.EQV', 'RANK.AVG': 'JERARQUIA.MEDIA', PERCENTRANK: 'RANGO.PERCENTIL', 'PERCENTRANK.INC': 'RANGO.PERCENTIL.INC',
  FREQUENCY: 'FRECUENCIA', TREND: 'TENDENCIA', GROWTH: 'CRECIMIENTO', AGGREGATE: 'AGREGAR', 'FORECAST.ETS': 'PRONOSTICO.ETS', 'FORECAST.ETS.CONFINT': 'PRONOSTICO.ETS.CONFINT', 'FORECAST.ETS.SEASONALITY': 'PRONOSTICO.ETS.ESTACIONALIDAD',
};
