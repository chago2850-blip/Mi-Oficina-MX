// Calcula Datos como Excel, parte 1 (0.22): Copiar formato, Buscar y seleccionar (Buscar todos, Ir a,
// Ir a Especial), Relleno rápido, combinar, orientación y sangría, más bordes, ocultar filas y columnas,
// biblioteca de funciones por categoría con «Argumentos de función», Usar en la fórmula, Crear desde la
// selección, Evaluar fórmula, Ventana Inspección, Comprobación de errores, cálculo manual (F9), vistas
// Normal y Ver saltos de página, mostrar cuadrícula/encabezados/barra de fórmulas, zoom y barra de estado
// configurable. GPL-3.0
import { h, toast, t, modal, form, esc, dropdown, icon } from '../../shared/office.js';
import { colName, addr, parseRange, rangeStr, parseAddr } from './workbook.js';
import { toSpanish, toEnglish, FUNCTION_HELP, EN_TO_ES, ES_TO_EN, errorText } from './i18n.js';
import { getLang } from '../../shared/i18n.js';

let C = null; // { wb, grid, shell, act, refresh, sel, clamp, switchSheet, refreshCharts, applyFilter, zoom }
const X3 = (s = C.wb.sheet) => { if (!s.x3) s.x3 = { sparklines: [], rowGroups: [], colGroups: [], slicers: [] }; return s.x3; };
const view = (s = C.wb.sheet) => X3(s).view || {};
const redraw = () => { const g = C.grid; g.touchMeta(); g.invalidate(); g.updateSpacer(); g.syncScroll(); g.draw(); };

export function init(ctx) {
  C = ctx;
  const g = C.grid;
  g.onSelectEnd = () => { if (painter) applyPainter(); };
  g.onPainterCancel = () => stopPainter();
  const prev = g.overlay;
  g.overlay = (c2, r1, r2, c1, c2b) => { prev?.(c2, r1, r2, c1, c2b); drawErrorFlags(c2, r1, r2, c1, c2b); drawPageBreaks(c2); };
  // cálculo manual: los resultados de fórmulas se quedan como estaban hasta pulsar F9
  const wb = C.wb; const val0 = wb.value.bind(wb);
  wb.calcCache = new Map();
  wb.value = (r, c, s = wb.sheet) => {
    if (!wb.manualCalc) return val0(r, c, s);
    const k = `${s.id}:${r}:${c}`;
    if (wb.calcCache.has(k)) return wb.calcCache.get(k);
    const v = val0(r, c, s);
    if (wb.hf.doesCellHaveFormula({ sheet: s.id, row: r, col: c }) || wb.hf.isCellPartOfArray?.({ sheet: s.id, row: r, col: c })) wb.calcCache.set(k, v);
    return v;
  };
  wb.onChange((kind) => { if (kind === 'edit') { if (wb.manualCalc) { wb.calcDirty = true; } renderWatch(); } });
  addEventListener('keydown', onKey, true);
  applyFormulaBar();
}
function onKey(e) {
  const mod = e.ctrlKey || e.metaKey; const k = e.key;
  const onGrid = document.activeElement === C.grid.canvas;
  if (k === 'F9' && !mod) { e.preventDefault(); calcNow(e.shiftKey); return; }
  if (!onGrid) return;
  if ((mod && !e.shiftKey && (k === 'g' || k === 'G')) || (k === 'F5' && !mod)) { e.preventDefault(); e.stopPropagation(); goTo(); return; }
  if (mod && !e.shiftKey && (k === 'e' || k === 'E')) { e.preventDefault(); e.stopPropagation(); flashFill(); return; }
  if (mod && !e.shiftKey && (k === 'h' || k === 'H')) { e.preventDefault(); e.stopPropagation(); findDialog(true); return; }
  if (mod && !e.shiftKey && (k === 'f' || k === 'F')) { e.preventDefault(); e.stopPropagation(); findDialog(false); return; }
  if (mod && k === '9' && !e.shiftKey) { e.preventDefault(); hideRows(true); return; }
  if (mod && k === '0' && !e.shiftKey) { e.preventDefault(); hideCols(true); return; }
  if (mod && e.shiftKey && (k === '(' || k === '9')) { e.preventDefault(); hideRows(false); return; }
  if (mod && e.altKey && (k === 'Tab')) return;
}
const cells = (g) => { const o = []; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) o.push([r, c]); return o; };
const ranges = () => C.grid.allRanges().map((g) => C.clamp(g));

// ------------------------------------------------------------------ Copiar formato
let painter = null;
export function startPainter(persist = false) {
  const g = C.clamp(C.sel()); const s = C.wb.sheet;
  const st = []; for (let r = g.r1; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push(s.style(r, c)); st.push(row); }
  const merges = s.merges.filter((m) => m.r1 >= g.r1 && m.r2 <= g.r2 && m.c1 >= g.c1 && m.c2 <= g.c2).map((m) => ({ r1: m.r1 - g.r1, c1: m.c1 - g.c1, r2: m.r2 - g.r1, c2: m.c2 - g.c1 }));
  painter = { st, merges, persist, h: g.r2 - g.r1 + 1, w: g.c2 - g.c1 + 1 };
  C.grid.painter = true; C.grid.canvas.style.cursor = 'copy'; C.grid.draw();
  C.shell.ribbon.setOn('formatPainter', true);
  toast(persist ? 'Copiar formato: haz clic en las celdas donde lo quieres aplicar. Esc para terminar.' : 'Copiar formato: haz clic o arrastra sobre las celdas de destino.');
}
export function stopPainter() { painter = null; C.grid.painter = false; C.grid.draw(); C.shell.ribbon.setOn('formatPainter', false); }
function applyPainter() {
  const p = painter; const s = C.wb.sheet;
  let g = C.clamp(C.sel());
  if (g.r1 === g.r2 && g.c1 === g.c2) g = { r1: g.r1, c1: g.c1, r2: g.r1 + p.h - 1, c2: g.c1 + p.w - 1 };
  C.act('Copiar formato', () => {
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const st = p.st[(r - g.r1) % p.h][(c - g.c1) % p.w]; if (st) s.styles.set(`${r},${c}`, st); else s.styles.delete(`${r},${c}`); }
    s.merges = s.merges.filter((m) => m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2);
    for (let br = g.r1; br <= g.r2; br += p.h) for (let bc = g.c1; bc <= g.c2; bc += p.w) for (const m of p.merges) if (br + m.r2 <= g.r2 && bc + m.c2 <= g.c2) s.merges.push({ r1: br + m.r1, c1: bc + m.c1, r2: br + m.r2, c2: bc + m.c2 });
  }, { hf: false });
  if (!p.persist) stopPainter();
}

// ------------------------------------------------------------------ combinar, orientación, sangría, bordes
export function mergeOp(kind) {
  const s = C.wb.sheet; const g = C.sel();
  if (kind === 'unmerge') { C.act('Separar celdas', () => { s.merges = s.merges.filter((m) => m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2); }, { hf: false }); return; }
  if (g.r1 === g.r2 && g.c1 === g.c2) return;
  C.act(kind === 'across' ? 'Combinar horizontalmente' : 'Combinar celdas', () => {
    s.merges = s.merges.filter((m) => m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2);
    const rows = kind === 'across' ? [...Array(g.r2 - g.r1 + 1).keys()].map((i) => [g.r1 + i, g.r1 + i]) : [[g.r1, g.r2]];
    for (const [a, b] of rows) {
      if (g.c1 === g.c2 && a === b) continue;
      for (let r = a; r <= b; r++) for (let c = g.c1; c <= g.c2; c++) if ((r !== a || c !== g.c1) && C.wb.raw(r, c) != null) C.wb.setRaw(r, c, null);
      s.merges.push({ r1: a, c1: g.c1, r2: b, c2: g.c2 });
    }
  });
}
export function orientation(v) {
  if (v === 'dialog') return C.formatCells(2);
  C.act('Orientación', () => { for (const g of ranges()) C.wb.styleRange(g, { rot: v || undefined }); }, { hf: false });
}
export function indent(d) {
  C.act('Sangría', () => { for (const g of ranges()) for (const [r, c] of cells(g)) { const st = C.wb.sheet.style(r, c) || {}; const n = Math.max(0, Math.min(15, (st.indent || 0) + d)); C.wb.setStyle(r, c, { indent: n || undefined, align: n && !st.align ? 'left' : st.align }); } }, { hf: false });
}
export function border(kind, color = '#000000') {
  const thick = `${color} thick`, med = `${color} medium`, dbl = `${color} double`;
  C.act('Bordes', () => {
    for (const g of ranges()) for (const [r, c] of cells(g)) {
      const b = { ...(C.wb.sheet.style(r, c)?.border || {}) };
      const top = r === g.r1, bot = r === g.r2, left = c === g.c1, right = c === g.c2;
      if (kind === 'left' && left) b.l = color;
      if (kind === 'right' && right) b.r = color;
      if (kind === 'top' && top) b.t = color;
      if (kind === 'bottom' && bot) b.b = color;
      if (kind === 'thickBox') { if (top) b.t = thick; if (bot) b.b = thick; if (left) b.l = thick; if (right) b.r = thick; }
      if (kind === 'doubleBottom' && bot) b.b = dbl;
      if (kind === 'thickBottom' && bot) b.b = med;
      if (kind === 'topBottom') { if (top) b.t = color; if (bot) b.b = color; }
      if (kind === 'topThickBottom') { if (top) b.t = color; if (bot) b.b = med; }
      if (kind === 'topDoubleBottom') { if (top) b.t = color; if (bot) b.b = dbl; }
      if (kind === 'inside') { if (!bot) b.b = color; if (!right) b.r = color; }
      C.wb.setStyle(r, c, { border: Object.keys(b).length ? b : undefined });
    }
  }, { hf: false });
}
export const borderMenu = (base) => [
  ...base,
  { label: 'Borde izquierdo', icon: 'alignLeft', run: () => border('left') }, { label: 'Borde derecho', icon: 'alignRight', run: () => border('right') },
  { label: 'Bordes interiores', icon: 'borders', run: () => border('inside') }, '-',
  { label: 'Borde inferior doble', icon: 'underline', run: () => border('doubleBottom') }, { label: 'Borde inferior grueso', icon: 'underline', run: () => border('thickBottom') },
  { label: 'Bordes superior e inferior', icon: 'hr', run: () => border('topBottom') }, { label: 'Borde superior e inferior grueso', icon: 'hr', run: () => border('topThickBottom') },
  { label: 'Borde superior e inferior doble', icon: 'hr', run: () => border('topDoubleBottom') }, { label: 'Borde de cuadro grueso', icon: 'rect', run: () => border('thickBox') },
  '-', { label: 'Más bordes…', icon: 'borders', run: () => C.formatCells(3) },
];

// ------------------------------------------------------------------ ocultar y mostrar filas y columnas
export function hideRows(hide) {
  const s = C.wb.sheet;
  C.act(hide ? 'Ocultar filas' : 'Mostrar filas', () => { for (const g of C.grid.allRanges()) { const r2 = Math.min(g.r2, g.r1 + 100000); for (let r = hide ? g.r1 : Math.max(0, g.r1 - (g.r1 === g.r2 ? 1 : 0)); r <= (hide ? r2 : r2 + (g.r1 === g.r2 ? 1 : 0)); r++) { if (hide) s.hiddenRows.add(r); else s.hiddenRows.delete(r); } } }, { hf: false });
  redraw();
}
export function hideCols(hide) {
  const x = X3();
  C.act(hide ? 'Ocultar columnas' : 'Mostrar columnas', () => {
    const set = new Set(x.hiddenCols || []);
    for (const g of C.grid.allRanges()) for (let c = hide ? g.c1 : Math.max(0, g.c1 - 1); c <= (hide ? Math.min(g.c2, g.c1 + 500) : g.c2 + 1); c++) { if (hide) set.add(c); else { set.delete(c); if (C.wb.sheet.colW.get(c) === 0) C.wb.sheet.colW.delete(c); } }
    x.hiddenCols = [...set].sort((a, b) => a - b);
  }, { hf: false });
  redraw();
}
export const hideMenu = () => [
  { label: 'Ocultar filas', kbd: 'Ctrl+9', run: () => hideRows(true) }, { label: 'Ocultar columnas', kbd: 'Ctrl+0', run: () => hideCols(true) },
  { label: 'Mostrar filas', kbd: 'Ctrl+Mayús+9', run: () => hideRows(false) }, { label: 'Mostrar columnas', run: () => hideCols(false) },
];

// ------------------------------------------------------------------ Buscar y reemplazar (con Buscar todos)
const fold = (s, mc) => { s = String(s ?? ''); return mc ? s : s.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase(); };
let findState = { q: '', rep: '', within: 'sheet', by: 'rows', look: 'formulas', mc: false, whole: false };
function matchesIn(opts) {
  const wb = C.wb; const out = [];
  const sheets = opts.within === 'book' ? wb.sheets : [wb.sheet];
  const q = fold(opts.q, opts.mc);
  const test = (txt) => { const v = fold(txt, opts.mc); if (!q) return false; if (opts.whole) return v === q; if (/[*?]/.test(q)) return new RegExp(q.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.')).test(v); return v.includes(q); };
  for (const s of sheets) {
    const u = wb.usedRange(s);
    const order = [];
    if (opts.by === 'cols') { for (let c = 0; c <= u.c2; c++) for (let r = 0; r <= u.r2; r++) order.push([r, c]); } else for (let r = 0; r <= u.r2; r++) for (let c = 0; c <= u.c2; c++) order.push([r, c]);
    for (const [r, c] of order) {
      let txt;
      if (opts.look === 'notes') txt = s.notes?.get(`${r},${c}`);
      else if (opts.look === 'values') txt = wb.display(r, c, s).text;
      else { const raw = wb.raw(r, c, s); txt = raw == null ? '' : typeof raw === 'string' && raw.startsWith('=') ? toSpanish(raw) : wb.display(r, c, s).text || String(raw); }
      if (txt && test(txt)) out.push({ s, r, c, txt: wb.display(r, c, s).text, f: wb.editText(r, c, s) });
    }
  }
  return out;
}
function goCell(m) { const i = C.wb.sheets.indexOf(m.s); if (i !== C.wb.active) C.switchSheet(i); C.grid.select(m.r, m.c); }
export async function findDialog(replace = false) {
  const o = findState; const sel0 = C.wb.sheet;
  const inp = (name, val, ph) => h('input', { name, value: val, placeholder: ph || '', style: { flex: '1' } });
  const qIn = inp('q', o.q || C.shell.searchBox?.value || ''); const rIn = inp('rep', o.rep);
  const opt = (name, val, options) => h('select', { name }, ...options.map(([v, l]) => h('option', { value: v, selected: v === val ? true : null }, l)));
  const within = opt('within', o.within, [['sheet', 'Hoja'], ['book', 'Libro']]);
  const by = opt('by', o.by, [['rows', 'Por filas'], ['cols', 'Por columnas']]);
  const look = opt('look', o.look, [['formulas', 'Fórmulas'], ['values', 'Valores'], ['notes', 'Notas']]);
  const mc = h('input', { type: 'checkbox', name: 'mc', checked: o.mc ? true : null }); const whole = h('input', { type: 'checkbox', name: 'whole', checked: o.whole ? true : null });
  const repRow = h('label', { class: 'field' }, h('span', {}, t('Reemplazar con')), rIn);
  const list = h('div', { class: 'x1-findlist', role: 'listbox' });
  const status = h('div', { class: 'x1-muted' });
  const read = () => Object.assign(o, { q: qIn.value, rep: rIn.value, within: within.value, by: by.value, look: look.value, mc: mc.checked, whole: whole.checked });
  let mode = replace;
  const tabs = h('div', { class: 'x1-tabs' });
  const setMode = (m) => { mode = m; repRow.hidden = !m; btnRep.hidden = !m; btnRepAll.hidden = !m; tabs.querySelectorAll('button').forEach((b, i) => b.classList.toggle('on', !!i === m)); };
  tabs.append(h('button', { class: 'btn', onclick: () => setMode(false) }, t('Buscar')), h('button', { class: 'btn', onclick: () => setMode(true) }, t('Reemplazar')));
  let last = null;
  const findAll = () => {
    read(); const ms = matchesIn(o); list.replaceChildren();
    ms.slice(0, 1000).forEach((m) => { const it = h('button', { class: 'x1-finditem', onclick: () => { goCell(m); list.querySelectorAll('.on').forEach((x) => x.classList.remove('on')); it.classList.add('on'); } }, h('span', {}, m.s.name), h('span', {}, addr(m.r, m.c)), h('span', {}, m.txt), h('span', {}, m.f.startsWith('=') ? m.f : '')); list.append(it); });
    status.textContent = `${ms.length} ${t(ms.length === 1 ? 'celda encontrada' : 'celdas encontradas')}`;
    if (ms.length) C.grid.selectRanges(ms.filter((m) => m.s === C.wb.sheet).slice(0, 500).map((m) => ({ r1: m.r, c1: m.c, r2: m.r, c2: m.c })));
  };
  const findNext = () => {
    read(); const ms = matchesIn(o); if (!ms.length) { status.textContent = t('No se encontró nada.'); return null; }
    const cur = { s: C.wb.sheet, r: C.grid.sel.r, c: C.grid.sel.c }; const si = (m) => C.wb.sheets.indexOf(m.s);
    const key = (m) => [si(m), o.by === 'cols' ? m.c : m.r, o.by === 'cols' ? m.r : m.c];
    const after = (a, b) => { const x = key(a), y = key(b); for (let i = 0; i < 3; i++) if (x[i] !== y[i]) return x[i] > y[i]; return false; };
    const m = ms.find((x) => after(x, cur)) || ms[0]; goCell(m); last = m; status.textContent = `${addr(m.r, m.c)}: ${m.txt}`; return m;
  };
  const replaceIn = (m) => {
    const raw = C.wb.raw(m.r, m.c, m.s); if (raw == null) return false;
    const shown = typeof raw === 'string' && raw.startsWith('=') ? toSpanish(raw) : String(raw);
    const re = new RegExp(o.whole ? `^${o.q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$` : o.q.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.'), o.mc ? 'g' : 'gi');
    const nv = shown.replace(re, o.rep); if (nv === shown) return false;
    const i = C.wb.sheets.indexOf(m.s); const a = C.wb.active; C.wb.active = i; C.wb.setInput(m.r, m.c, nv); C.wb.active = a; return true;
  };
  const btnRep = h('button', { class: 'btn', onclick: () => { read(); const cur = last && last.s === C.wb.sheet && last.r === C.grid.sel.r && last.c === C.grid.sel.c ? last : null; if (cur) C.act('Reemplazar', () => replaceIn(cur)); findNext(); C.refreshCharts(); } }, t('Reemplazar'));
  const btnRepAll = h('button', { class: 'btn', onclick: () => { read(); const ms = matchesIn(o); let n = 0; C.act('Reemplazar todos', () => { for (const m of ms) if (replaceIn(m)) n++; }, { sheets: o.within === 'book' ? C.wb.sheets : undefined }); status.textContent = tfmt('Se hicieron {n} reemplazos.', n); C.refreshCharts(); } }, t('Reemplazar todos'));
  const body = h('div', { class: 'x1-find' }, tabs,
    h('label', { class: 'field' }, h('span', {}, t('Buscar')), qIn), repRow,
    h('div', { class: 'x1-grid2' }, h('label', { class: 'field' }, h('span', {}, t('Dentro de')), within), h('label', { class: 'field' }, h('span', {}, t('Buscar')), by), h('label', { class: 'field' }, h('span', {}, t('Buscar en')), look),
      h('div', {}, h('label', { class: 'check' }, mc, t('Coincidir mayúsculas y minúsculas')), h('label', { class: 'check' }, whole, t('Coincidir con el contenido de toda la celda')))),
    h('div', { class: 'x1-row' }, btnRepAll, btnRep, h('div', { style: { flex: 1 } }), h('button', { class: 'btn', onclick: findAll }, t('Buscar todos')), h('button', { class: 'btn primary', onclick: findNext }, t('Buscar siguiente'))),
    status, list);
  setMode(replace);
  void sel0;
  await modal({ title: replace ? 'Buscar y reemplazar' : 'Buscar', body, width: '620px', buttons: [{ label: 'Cerrar', value: null }] });
  read();
}
const tfmt = (s, n) => t(s).replace('{n}', n);

// ------------------------------------------------------------------ Ir a / Ir a Especial
const recent = [];
export async function goTo(arg) {
  const names = (C.wb.names || []).map((n) => n.name);
  const listEl = h('select', { size: 8, style: { width: '100%' } }, ...[...names, ...recent].map((n) => h('option', { value: n }, n)));
  const ref = h('input', { value: arg || '', placeholder: t('Ejemplo: B5, A1:C10, Hoja2!A1 o un nombre') });
  listEl.addEventListener('change', () => { ref.value = listEl.value; });
  listEl.addEventListener('dblclick', () => { ref.value = listEl.value; document.querySelector('.modal-back:last-child .btn.primary')?.click(); });
  const body = h('div', {}, h('label', { class: 'field' }, h('span', {}, t('Ir a')), listEl), h('label', { class: 'field' }, h('span', {}, t('Referencia')), ref));
  const res = await modal({ title: 'Ir a', body, width: '420px', buttons: [{ label: 'Especial…', value: 'special' }, { label: 'Cancelar', value: null }, { label: 'Aceptar', value: 'ok', primary: true }] });
  if (res === 'special') return goToSpecial();
  if (res !== 'ok' || !ref.value.trim()) return;
  if (!jumpTo(ref.value.trim())) toast(t('Referencia no válida.'), { error: true });
}
export function jumpTo(text) {
  const wb = C.wb;
  let sheetName = null, rest = text;
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(text);
  if (m) { sheetName = (m[1] || m[2]).replace(/''/g, "'"); rest = m[3]; }
  const nm = (wb.names || []).find((n) => n.name.toLowerCase() === rest.toLowerCase());
  if (nm && !sheetName) return jumpTo(nm.expr.replace(/^=/, '').replace(/\$/g, ''));
  const g = parseRange(rest.replace(/\$/g, ''));
  if (!g) return false;
  if (sheetName) { const i = wb.sheets.findIndex((s) => s.name.toLowerCase() === sheetName.toLowerCase()); if (i < 0) return false; if (i !== wb.active) C.switchSheet(i); }
  const cur = rangeStr(C.sel()); if (!recent.includes(cur)) { recent.unshift(cur); recent.length = Math.min(recent.length, 6); }
  C.grid.selectRange(g); C.grid.canvas.focus(); return true;
}
export async function goToSpecial(preset) {
  const opts = [['notes', 'Notas'], ['constants', 'Constantes'], ['formulas', 'Fórmulas'], ['blanks', 'Celdas en blanco'], ['region', 'Región actual'], ['array', 'Matriz actual'], ['rowdiff', 'Diferencias entre filas'], ['coldiff', 'Diferencias entre columnas'], ['precedents', 'Celdas precedentes'], ['dependents', 'Celdas dependientes'], ['last', 'Última celda'], ['visible', 'Solo celdas visibles'], ['cf', 'Formatos condicionales'], ['validation', 'Validación de datos']];
  let kind = preset;
  if (!kind) {
    const radios = h('div', { class: 'x1-radios' }, ...opts.map(([v, l], i) => h('label', { class: 'check' }, h('input', { type: 'radio', name: 'k', value: v, checked: i === 1 ? true : null }), t(l))));
    const types = h('div', { class: 'x1-sub' }, ...[['n', 'Números'], ['t', 'Texto'], ['l', 'Valores lógicos'], ['e', 'Errores']].map(([v, l]) => h('label', { class: 'check' }, h('input', { type: 'checkbox', name: `ty_${v}`, checked: true }), t(l))));
    const res = await modal({ title: 'Ir a Especial', body: h('div', {}, radios, types), width: '460px', buttons: [{ label: 'Cancelar', value: null }, { label: 'Aceptar', primary: true, value: (b) => ({ k: b.querySelector('[name=k]:checked').value, ty: ['n', 't', 'l', 'e'].filter((x) => b.querySelector(`[name=ty_${x}]`).checked) }) }] });
    if (!res) return;
    kind = res.k; specialTypes = res.ty;
  }
  const found = special(kind);
  if (!found.length) { toast(t('No se encontraron celdas.')); return; }
  C.grid.selectRanges(found.slice(0, 2000));
  if (found.length > 1) toast(tfmt('{n} áreas seleccionadas.', found.length));
}
let specialTypes = ['n', 't', 'l', 'e'];
function runs(list) {
  // agrupa celdas sueltas en tramos horizontales y luego en bloques
  const byRow = new Map(); for (const [r, c] of list) { if (!byRow.has(r)) byRow.set(r, []); byRow.get(r).push(c); }
  const segs = [];
  for (const [r, cs] of [...byRow].sort((a, b) => a[0] - b[0])) { cs.sort((a, b) => a - b); let s0 = cs[0], p = cs[0]; for (const c of cs.slice(1).concat([Infinity])) { if (c === p + 1) { p = c; continue; } segs.push({ r1: r, r2: r, c1: s0, c2: p }); s0 = p = c; } }
  const out = [];
  for (const s of segs) { const prev = out.find((o) => o.r2 === s.r1 - 1 && o.c1 === s.c1 && o.c2 === s.c2); if (prev) prev.r2 = s.r2; else out.push(s); }
  return out;
}
function special(kind) {
  const wb = C.wb, s = wb.sheet, g0 = C.sel();
  const multi = g0.r1 !== g0.r2 || g0.c1 !== g0.c2;
  const u = wb.usedRange(); const area = multi ? C.clamp(g0) : { r1: 0, c1: 0, r2: u.r2, c2: u.c2 };
  const pick = (fn) => { const l = []; for (const [r, c] of cells(area)) if (fn(r, c)) l.push([r, c]); return runs(l); };
  const isF = (r, c) => wb.hf.doesCellHaveFormula({ sheet: s.id, row: r, col: c });
  const typeOk = (v) => (typeof v === 'number' && specialTypes.includes('n')) || (typeof v === 'string' && specialTypes.includes('t')) || (typeof v === 'boolean' && specialTypes.includes('l')) || (wb.isError(v) && specialTypes.includes('e'));
  switch (kind) {
    case 'notes': return pick((r, c) => s.notes?.has(`${r},${c}`));
    case 'constants': return pick((r, c) => !isF(r, c) && wb.raw(r, c) != null && wb.raw(r, c) !== '' && typeOk(wb.value(r, c)));
    case 'formulas': return pick((r, c) => isF(r, c) && typeOk(wb.value(r, c)));
    case 'blanks': return pick((r, c) => wb.raw(r, c) == null || wb.raw(r, c) === '');
    case 'region': return [wb.region(C.grid.sel.r, C.grid.sel.c)];
    case 'array': { const a = { sheet: s.id, row: C.grid.sel.r, col: C.grid.sel.c }; for (const [r, c] of cells(wb.region(a.row, a.col))) { const v = wb.hf.getCellFormula?.({ sheet: s.id, row: r, col: c }); void v; } const reg = wb.region(a.row, a.col); return [reg]; }
    case 'rowdiff': case 'coldiff': {
      const ac = C.grid.sel; const l = [];
      for (const [r, c] of cells(C.clamp(g0))) { const ref = kind === 'rowdiff' ? [r, ac.c] : [ac.r, c]; const a = wb.raw(r, c), b = wb.raw(...ref); const norm = (x, rr, cc) => (typeof x === 'string' && x.startsWith('=') ? relForm(x, rr, cc) : x); if (String(norm(a, r, c)) !== String(norm(b, ...ref))) l.push([r, c]); }
      return runs(l);
    }
    case 'precedents': case 'dependents': {
      const a = { sheet: s.id, row: C.grid.sel.r, col: C.grid.sel.c };
      const list = kind === 'precedents' ? wb.hf.getCellPrecedents(a) : wb.hf.getCellDependents(a);
      const out = [];
      for (const x of list) { if ('start' in x) { if (x.start.sheet === s.id) out.push({ r1: x.start.row, c1: x.start.col, r2: x.end.row, c2: x.end.col }); } else if (x.sheet === s.id) out.push({ r1: x.row, c1: x.col, r2: x.row, c2: x.col }); }
      return out;
    }
    case 'last': return [{ r1: u.r2, c1: u.c2, r2: u.r2, c2: u.c2 }];
    case 'visible': { const g = C.clamp(g0); const l = []; for (let r = g.r1; r <= g.r2; r++) { if (s.rh(r) === 0) continue; for (let c = g.c1; c <= g.c2; c++) if (s.cw(c)) l.push([r, c]); } return runs(l); }
    case 'cf': return (s.cf || []).map((r) => parseRange(r.range)).filter(Boolean);
    case 'validation': return (s.validations || []).map((v) => parseRange(v.range)).filter(Boolean);
    default: return [];
  }
}
// fórmula en forma R1C1 relativa (para comparar filas o columnas)
function relForm(f, r, c) { return f.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)/g, (_, a, col, b, row) => `R${b ? row : `[${Number(row) - 1 - r}]`}C${a ? col : `[${col.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1 - c}]`}`); }
export const findMenu = () => [
  { label: 'Buscar…', icon: 'find', kbd: 'Ctrl+F', run: () => findDialog(false) }, { label: 'Reemplazar…', icon: 'replace', kbd: 'Ctrl+H', run: () => findDialog(true) },
  { label: 'Ir a…', icon: 'arrow', kbd: 'Ctrl+G', run: () => goTo() }, { label: 'Ir a Especial…', icon: 'arrow', run: () => goToSpecial() }, '-',
  { label: 'Fórmulas', run: () => goToSpecial('formulas') }, { label: 'Notas', run: () => goToSpecial('notes') }, { label: 'Formato condicional', run: () => goToSpecial('cf') },
  { label: 'Constantes', run: () => goToSpecial('constants') }, { label: 'Validación de datos', run: () => goToSpecial('validation') },
];

// ------------------------------------------------------------------ Relleno rápido (Ctrl+E)
const TRANS = { same: (x) => x, upper: (x) => x.toUpperCase(), lower: (x) => x.toLowerCase(), title: (x) => x.toLowerCase().replace(/(^|[\s-])(\p{L})/gu, (m, a, b) => a + b.toUpperCase()), initial: (x) => x.charAt(0) };
const SEP = /[\s,;\-_/@.|:()]+/;
function tokensOf(row) {
  const out = [];
  row.forEach((v, j) => {
    const s = v == null ? '' : String(v); if (!s) return;
    out.push({ col: j, idx: 'all', text: s });
    const parts = s.split(SEP).filter(Boolean);
    parts.forEach((p, i) => { out.push({ col: j, idx: i, text: p }); out.push({ col: j, idx: i - parts.length, text: p }); });
    const nums = s.match(/\d+(?:\.\d+)?/g) || []; nums.forEach((p, i) => out.push({ col: j, idx: `n${i}`, text: p }));
  });
  return out;
}
function evalProg(prog, row) {
  let s = '';
  for (const p of prog) {
    if (p.lit != null) { s += p.lit; continue; }
    const v = row[p.col]; const str = v == null ? '' : String(v); if (!str) return null;
    let tok;
    if (p.idx === 'all') tok = str;
    else if (typeof p.idx === 'string') { tok = (str.match(/\d+(?:\.\d+)?/g) || [])[Number(p.idx.slice(1))]; }
    else { const parts = str.split(SEP).filter(Boolean); tok = parts[p.idx >= 0 ? p.idx : parts.length + p.idx]; }
    if (tok == null) return null;
    s += TRANS[p.tr](tok);
  }
  return s;
}
function programs(row, target, limit = 400) {
  const toks = tokensOf(row); const res = [];
  const rec = (pos, prog) => {
    if (res.length >= limit) return;
    if (pos === target.length) { res.push(prog); return; }
    const rest = target.slice(pos);
    const cands = [];
    for (const tk of toks) for (const tr of Object.keys(TRANS)) { const x = TRANS[tr](tk.text); if (x && rest.startsWith(x) && (tr === 'same' || x !== tk.text || tr === 'initial')) cands.push({ col: tk.col, idx: tk.idx, tr, len: x.length }); }
    cands.sort((a, b) => b.len - a.len || (a.tr === 'same' ? -1 : 1));
    for (const cd of cands.slice(0, 12)) rec(pos + cd.len, [...prog, { col: cd.col, idx: cd.idx, tr: cd.tr }]);
    const last = prog[prog.length - 1];
    rec(pos + 1, last?.lit != null ? [...prog.slice(0, -1), { lit: last.lit + target[pos] }] : [...prog, { lit: target[pos] }]);
  };
  rec(0, []);
  return res;
}
export function flashFill() {
  const wb = C.wb; const g = C.grid.sel; const c = g.c;
  const reg = wb.region(g.r, Math.max(0, c - 1));
  const r1 = reg.r1, r2 = Math.max(reg.r2, g.r);
  const srcCols = []; for (let cc = reg.c1; cc <= Math.max(reg.c2, c); cc++) if (cc !== c) srcCols.push(cc);
  if (!srcCols.length) { toast(t('Relleno rápido necesita una columna de datos junto a la columna que estás llenando.'), { error: true }); return; }
  const rowVals = (r) => srcCols.map((cc) => { const v = wb.value(r, cc); return v == null || wb.isError(v) ? '' : wb.display(r, cc).text; });
  const examples = [];
  for (let r = r1; r <= r2; r++) { const v = wb.raw(r, c); if (v != null && v !== '' && !(typeof v === 'string' && v.startsWith('='))) examples.push([r, String(wb.display(r, c).text)]); }
  // la primera fila puede ser un encabezado: si no se puede explicar, se ignora
  let ex = examples.filter(([r]) => rowVals(r).some(Boolean));
  if (!ex.length) { toast(t('Escribe primero uno o dos ejemplos del resultado que quieres en esta columna.'), { error: true }); return; }
  let progs = null;
  for (let skip = 0; skip <= Math.min(1, ex.length - 1) && !progs; skip++) {
    const use = ex.slice(skip);
    const cand = programs(rowVals(use[0][0]), use[0][1]).filter((p) => p.some((x) => x.lit == null));
    const ok = cand.filter((p) => use.every(([r, out]) => evalProg(p, rowVals(r)) === out));
    if (ok.length) { progs = ok; ex = use; }
  }
  if (!progs) { toast(t('Relleno rápido no encontró un patrón. Escribe otro ejemplo y vuelve a intentarlo.'), { error: true }); return; }
  // se prefiere el programa más simple (menos partes y menos texto fijo)
  const score = (p) => p.length * 10 + new Set(p.filter((x) => x.lit == null).map((x) => x.col)).size * 6 + p.filter((x) => x.lit == null && x.tr !== 'same').length + p.filter((x) => x.lit != null).reduce((s, x) => s + x.lit.length + 8 * (x.lit.match(/[\p{L}\p{N}]/gu) || []).length, 0) + p.filter((x) => typeof x.idx === 'number' && x.idx < 0).length;
  progs.sort((a, b) => score(a) - score(b));
  const prog = progs[0];
  const firstEx = ex[0][0];
  let n = 0;
  C.act('Relleno rápido', () => {
    for (let r = firstEx + 1; r <= reg.r2; r++) {
      const cur = wb.raw(r, c); if (cur != null && cur !== '') continue;
      const vals = rowVals(r); if (!vals.some(Boolean)) continue;
      const v = evalProg(prog, vals); if (v == null) continue;
      wb.setRaw(r, c, /^-?\d+(\.\d+)?$/.test(v) && !/^0\d/.test(v) ? Number(v) : v); n++;
    }
  });
  C.grid.selectRange({ r1: firstEx, c1: c, r2: reg.r2, c2: c });
  toast(n ? tfmt('Relleno rápido llenó {n} celdas.', n) : t('No había celdas vacías que llenar.'));
}

// ------------------------------------------------------------------ biblioteca de funciones
const CATS = {
  Financieras: 'PMT IPMT PPMT FV PV NPER RATE NPV XNPV IRR XIRR MIRR CUMIPMT CUMPRINC DB DDB SLN SYD EFFECT NOMINAL ISPMT RRI PDURATION FVSCHEDULE DOLLARDE DOLLARFR TBILLEQ TBILLPRICE TBILLYIELD',
  Lógicas: 'AND FALSE IF IFERROR IFNA IFS NOT OR SWITCH TRUE XOR LAMBDA LET MAP REDUCE SCAN BYROW BYCOL MAKEARRAY',
  Texto: 'CHAR CLEAN CODE CONCAT CONCATENATE EXACT FIND LEFT LEN LOWER MID NUMBERVALUE PROPER REGEXEXTRACT REGEXREPLACE REGEXTEST REPLACE REPT RIGHT SEARCH SUBSTITUTE T TEXT TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TRIM UNICHAR UNICODE UPPER VALUE VALUETOTEXT ARRAYTOTEXT ENCODEURL',
  'Fecha y hora': 'DATE DATEDIF DATEVALUE DAY DAYS DAYS360 EDATE EOMONTH HOUR ISOWEEKNUM MINUTE MONTH NETWORKDAYS NETWORKDAYS.INTL NOW SECOND TIME TIMEVALUE TODAY WEEKDAY WEEKNUM WORKDAY WORKDAY.INTL YEAR YEARFRAC',
  'Búsqueda y referencia': 'ADDRESS CHOOSE CHOOSECOLS CHOOSEROWS COLUMN COLUMNS DROP EXPAND FILTER FORMULATEXT GROUPBY HLOOKUP HSTACK HYPERLINK IMAGE INDEX INDIRECT MATCH OFFSET ROW ROWS SORT SORTBY TAKE TOCOL TOROW TRANSPOSE TRIMRANGE UNIQUE VLOOKUP VSTACK WRAPCOLS WRAPROWS XLOOKUP XMATCH',
  'Matemáticas y trigonométricas': 'ABS ACOS ACOSH ACOT ACOTH AGGREGATE ARABIC ASIN ASINH ATAN ATAN2 ATANH BASE CEILING CEILING.MATH COMBIN COMBINA COS COSH COT COTH CSC CSCH DECIMAL DEGREES EVEN EXP FACT FACTDOUBLE FLOOR FLOOR.MATH GCD INT LCM LN LOG LOG10 MMULT MOD MROUND MULTINOMIAL ODD PERCENTOF PI POWER PRODUCT QUOTIENT RADIANS RAND RANDARRAY RANDBETWEEN ROMAN ROUND ROUNDDOWN ROUNDUP SEC SECH SEQUENCE SERIESSUM SIGN SIN SINH SQRT SQRTPI SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT SUMSQ SUMX2MY2 SUMX2PY2 SUMXMY2 TAN TANH TRUNC',
  Estadísticas: 'AVEDEV AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS BETA.DIST BETA.INV BINOM.DIST BINOM.INV CHISQ.DIST CHISQ.TEST CONFIDENCE.NORM CONFIDENCE.T CORREL COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS COVARIANCE.P COVARIANCE.S DEVSQ EXPON.DIST F.DIST F.TEST FISHER FORECAST FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.LINEAR FREQUENCY GAMMA GAMMA.DIST GEOMEAN GROWTH HARMEAN INTERCEPT KURT LARGE LOGNORM.DIST MAX MAXA MAXIFS MEDIAN MIN MINA MINIFS MODE.SNGL NORM.DIST NORM.INV NORM.S.DIST PEARSON PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.INC POISSON.DIST QUARTILE.EXC QUARTILE.INC RANK.AVG RANK.EQ RSQ SKEW SLOPE SMALL STANDARDIZE STDEV.P STDEV.S STDEVA STEYX T.DIST T.INV T.TEST TREND VAR.P VAR.S VARA WEIBULL.DIST Z.TEST',
  Ingeniería: 'BESSELI BESSELJ BESSELK BESSELY BIN2DEC BIN2HEX BIN2OCT BITAND BITLSHIFT BITOR BITRSHIFT BITXOR COMPLEX DEC2BIN DEC2HEX DEC2OCT DELTA ERF ERFC HEX2BIN HEX2DEC HEX2OCT IMABS IMAGINARY IMREAL IMSUM IMPRODUCT OCT2BIN OCT2DEC OCT2HEX',
  Información: 'ISBLANK ISERR ISERROR ISEVEN ISFORMULA ISLOGICAL ISNA ISNONTEXT ISNUMBER ISODD ISREF ISTEXT N NA SHEET SHEETS',
  'Base de datos': 'DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR DVARP',
};
const fnName = (en) => (getLang() === 'en' ? en : (EN_TO_ES[en] || en));
export const libraryMenu = (cat) => () => CATS[cat].split(' ').map((en) => ({ label: fnName(en), run: () => functionArgs(en) }));
export const moreFunctionsMenu = () => ['Estadísticas', 'Ingeniería', 'Información', 'Base de datos'].map((c) => ({ label: `${t(c)}…`, run: () => pickFromCategory(c) }));
async function pickFromCategory(cat) {
  const list = h('select', { size: 14, style: { width: '100%' } }, ...CATS[cat].split(' ').map((en) => h('option', { value: en }, fnName(en))));
  const v = await modal({ title: cat, body: list, width: '320px', buttons: [{ label: 'Cancelar', value: null }, { label: 'Aceptar', primary: true, value: () => list.value }] });
  if (v) functionArgs(v);
}

// «Argumentos de función»: un cuadro por argumento, con su valor y el resultado al momento
export async function functionArgs(en, prefill) {
  const help = FUNCTION_HELP.find((f) => f.en === en);
  const name = fnName(en);
  let params = [];
  if (help) { const m = /\((.*)\)/.exec(help.syntax); params = m ? m[1].split(/[,;]\s*/).map((p) => p.trim()).filter((p) => p && p !== '…') : []; }
  if (!params.length) params = ['valor1', 'valor2', 'valor3'];
  const wb = C.wb; const at = { ...C.grid.sel };
  const ins = []; const vals = [];
  const preview = h('div', { class: 'x1-result' });
  const calc = (expr) => { try { const v = wb.hf.calculateFormula(toEnglish(`=${expr}`), wb.sid); return Array.isArray(v) ? `{${v.slice(0, 3).map((r) => r.slice(0, 4).join(', ')).join('; ')}${v.length > 3 ? '; …' : ''}}` : wb.isError(v) ? errorText(v) : typeof v === 'boolean' ? (v ? 'VERDADERO' : 'FALSO') : String(v); } catch { return '#¡NOMBRE?'; } };
  const sep = getLang() === 'en' ? ',' : ',';
  const formula = () => { const a = ins.map((i) => i.value.trim()); while (a.length && !a[a.length - 1]) a.pop(); return `${name}(${a.join(sep)})`; };
  const upd = () => { ins.forEach((i, k) => { vals[k].textContent = i.value.trim() ? `= ${calc(i.value.trim())}` : ''; }); preview.textContent = `${t('Resultado de la fórmula')} = ${calc(formula())}`; };
  const pre = prefill || [];
  const rows = params.map((p, k) => { const i = h('input', { value: pre[k] ?? '', placeholder: p.replace(/[[\]]/g, '') }); i.addEventListener('input', () => { if (k === ins.length - 1 && /…|\d$/.test(params[params.length - 1] || '')) { /* */ } upd(); }); ins.push(i); const v = h('span', { class: 'x1-argval' }); vals.push(v); return h('div', { class: 'x1-argrow' }, h('label', {}, p.replace(/[[\]]/g, '')), i, v); });
  const more = h('button', { class: 'btn', onclick: () => { const k = ins.length; const i = h('input', { placeholder: `valor${k + 1}` }); i.addEventListener('input', upd); ins.push(i); const v = h('span', { class: 'x1-argval' }); vals.push(v); argsBox.append(h('div', { class: 'x1-argrow' }, h('label', {}, `valor${k + 1}`), i, v)); i.focus(); } }, t('Agregar argumento'));
  const argsBox = h('div', { class: 'x1-args' }, ...rows);
  const body = h('div', {}, h('h3', { style: { margin: '0 0 6px' } }, help?.syntax || `${name}(…)`), argsBox, more, h('p', { class: 'x1-muted' }, help?.desc || t('Escribe los argumentos: números, texto entre comillas o referencias como A1:B10.')), preview);
  upd();
  const ok = await modal({ title: 'Argumentos de función', body, width: '560px', buttons: [{ label: 'Cancelar', value: false }, { label: 'Aceptar', value: true, primary: true }] });
  if (!ok) return;
  C.grid.select(at.r, at.c);
  C.act('Insertar función', () => wb.setInput(at.r, at.c, `=${formula()}`));
  C.refreshCharts();
}

// Usar en la fórmula / Crear desde la selección
export const useInFormulaMenu = () => {
  const names = C.wb.names || [];
  if (!names.length) return [{ label: t('No hay nombres definidos'), run: () => {} }];
  return names.map((n) => ({ label: n.name, run: () => { const g = C.grid; if (!g.editing) g.startEdit('='); const ed = g.editor; const p = ed.selectionStart ?? ed.value.length; ed.value = ed.value.slice(0, p) + n.name + ed.value.slice(ed.selectionEnd ?? p); ed.focus(); ed.setSelectionRange(p + n.name.length, p + n.name.length); g.onEdit?.(ed.value); } }));
};
export async function createFromSelection(addName) {
  const g = C.clamp(C.sel()); const s = C.wb.sheet;
  if (g.r1 === g.r2 && g.c1 === g.c2) { toast(t('Selecciona el rango con sus títulos.'), { error: true }); return; }
  const v = await form('Crear nombres a partir de la selección', [{ name: 'top', label: 'Fila superior', type: 'checkbox', value: true }, { name: 'left', label: 'Columna izquierda', type: 'checkbox', value: g.c2 > g.c1 && typeof C.wb.value(g.r1 + 1, g.c1) === 'string' }, { name: 'bottom', label: 'Fila inferior', type: 'checkbox', value: false }, { name: 'right', label: 'Columna derecha', type: 'checkbox', value: false }]);
  if (!v) return;
  const sh = /^[A-Za-z_]\w*$/.test(s.name) ? s.name : `'${s.name}'`;
  const ref = (a) => `${sh}!$${colName(a.c1)}$${a.r1 + 1}${a.r1 !== a.r2 || a.c1 !== a.c2 ? `:$${colName(a.c2)}$${a.r2 + 1}` : ''}`;
  const clean = (x) => String(x ?? '').trim().replace(/[^\wÁÉÍÓÚÑáéíóúñ.]+/g, '_').replace(/^(\d)/, '_$1');
  const body = { r1: g.r1 + (v.top ? 1 : 0), r2: g.r2 - (v.bottom ? 1 : 0), c1: g.c1 + (v.left ? 1 : 0), c2: g.c2 - (v.right ? 1 : 0) };
  let n = 0; const errs = [];
  const add = (label, rg) => { const nm = clean(label); if (!nm) return; try { addName(nm, ref(rg)); n++; } catch (e) { errs.push(`${nm}: ${e.message}`); } };
  if (v.top) for (let c = body.c1; c <= body.c2; c++) add(C.wb.value(g.r1, c), { r1: body.r1, r2: body.r2, c1: c, c2: c });
  if (v.bottom) for (let c = body.c1; c <= body.c2; c++) add(C.wb.value(g.r2, c), { r1: body.r1, r2: body.r2, c1: c, c2: c });
  if (v.left) for (let r = body.r1; r <= body.r2; r++) add(C.wb.value(r, g.c1), { r1: r, r2: r, c1: body.c1, c2: body.c2 });
  if (v.right) for (let r = body.r1; r <= body.r2; r++) add(C.wb.value(r, g.c2), { r1: r, r2: r, c1: body.c1, c2: body.c2 });
  C.refresh();
  toast(errs.length ? `${tfmt('Se crearon {n} nombres.', n)} ${errs[0]}` : tfmt('Se crearon {n} nombres.', n), { error: !!errs.length && !n });
}

// ------------------------------------------------------------------ Evaluar fórmula
function tokenize(f) {
  // separa cadenas, referencias, funciones, números y operadores (fórmula en inglés)
  const re = /("(?:[^"]|"")*")|((?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)|(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![\w(])|([A-Za-z_][\w.]*)\s*\(|(\d+(?:\.\d+)?(?:E[+-]?\d+)?)|(\s+)|(.)/g;
  const out = []; let m;
  while ((m = re.exec(f))) {
    if (m[1]) out.push({ t: 'str', v: m[1] }); else if (m[2] || m[3]) out.push({ t: 'ref', v: m[2] || m[3] }); else if (m[4]) out.push({ t: 'fn', v: m[4] }, { t: 'op', v: '(' }); else if (m[5]) out.push({ t: 'num', v: m[5] }); else if (m[6]) out.push({ t: 'ws', v: m[6] }); else out.push({ t: 'op', v: m[7] });
  }
  return out;
}
const lit = (v) => { if (Array.isArray(v)) return `{${v.map((r) => r.map(lit).join(',')).join(';')}}`; if (v && typeof v === 'object' && 'type' in v) return `#${v.type === 'DIV_BY_ZERO' ? 'DIV/0!' : v.type === 'NA' ? 'N/A' : `${v.type}!`}`; if (typeof v === 'string') return `"${v.replace(/"/g, '""')}"`; if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; if (v == null) return '0'; return String(Math.round(v * 1e12) / 1e12); };
function evalStep(toks, sheetId) {
  const wb = C.wb; const calc = (expr) => wb.hf.calculateFormula(`=${expr}`, sheetId);
  // 1) la primera referencia se cambia por su valor
  const ri = toks.findIndex((x) => x.t === 'ref');
  if (ri >= 0) { const v = calc(toks[ri].v); const big = Array.isArray(v) && v.length * (v[0]?.length || 0) > 200; return { at: ri, len: 1, rep: big ? null : { t: 'val', v: lit(v) }, label: toks[ri].v }; }
  // 2) la función más interna (sin otras funciones dentro)
  for (let i = toks.length - 1; i >= 0; i--) {
    if (toks[i].t !== 'fn') continue;
    let d = 0, j = i + 1; for (; j < toks.length; j++) { if (toks[j].v === '(' && toks[j].t === 'op') d++; if (toks[j].v === ')' && toks[j].t === 'op') { d--; if (!d) break; } }
    const inner = toks.slice(i, j + 1);
    if (inner.slice(1).some((x) => x.t === 'fn')) continue;
    const expr = inner.map((x) => x.v).join(''); const v = calc(expr);
    return { at: i, len: j - i + 1, rep: { t: 'val', v: lit(v) }, label: expr };
  }
  // 3) paréntesis sin función
  const close = toks.findIndex((x) => x.t === 'op' && x.v === ')');
  if (close >= 0) { let o = close; while (o >= 0 && !(toks[o].t === 'op' && toks[o].v === '(')) o--; const expr = toks.slice(o, close + 1).map((x) => x.v).join(''); return { at: o, len: close - o + 1, rep: { t: 'val', v: lit(calc(expr)) }, label: expr }; }
  const expr = toks.map((x) => x.v).join(''); const v = calc(expr);
  return { at: 0, len: toks.length, rep: { t: 'val', v: lit(v) }, label: expr, final: true };
}
export async function evaluateFormula() {
  const wb = C.wb; const { r, c } = C.grid.sel; const raw = wb.raw(r, c);
  if (!(typeof raw === 'string' && raw.startsWith('='))) { toast(t('La celda activa no tiene una fórmula.'), { error: true }); return; }
  let toks = tokenize(raw.slice(1)); let done = false;
  const show = h('div', { class: 'x1-eval' }); const info = h('div', { class: 'x1-muted' });
  const disp = (list, mark) => { show.replaceChildren(h('span', {}, '=')); list.forEach((x, i) => { const txt = x.t === 'fn' ? toSpanish(`=${x.v}(`).slice(1, -1) : x.t === 'val' ? toSpanish(`=${x.v}`).slice(1) : x.v; const el = h('span', { class: mark && i >= mark.at && i < mark.at + mark.len ? 'x1-evalnext' : '' }, txt); show.append(el); }); };
  let next = null;
  const prepare = () => { if (done) return; next = evalStep(toks, wb.sid); disp(toks, next); info.textContent = next.final ? t('Siguiente: el resultado final.') : `${t('Siguiente')}: ${toSpanish(`=${next.label}`).slice(1)}`; };
  const step = () => {
    if (done) { toks = tokenize(raw.slice(1)); done = false; prepare(); btn.textContent = t('Evaluar'); return; }
    if (!next.rep) { info.textContent = t('El rango es demasiado grande para mostrarlo; se calcula con la función que lo usa.'); toks = [...toks.slice(0, next.at), { t: 'val', v: next.label }, ...toks.slice(next.at + 1)]; toks[next.at].t = 'big'; }
    else toks = [...toks.slice(0, next.at), next.rep, ...toks.slice(next.at + next.len)];
    if (next.final || (toks.length === 1 && toks[0].t === 'val')) { done = true; disp(toks); info.textContent = t('Evaluación terminada.'); btn.textContent = t('Reiniciar'); return; }
    // las referencias grandes se dejan como están
    if (toks.some((x) => x.t === 'big')) toks = toks.map((x) => (x.t === 'big' ? { t: 'rawref', v: x.v } : x));
    prepare();
  };
  const btn = h('button', { class: 'btn primary', onclick: step }, t('Evaluar'));
  prepare();
  const body = h('div', {}, h('p', {}, `${t('Referencia')}: ${C.wb.sheet.name}!${addr(r, c)}`), show, info, h('div', { class: 'x1-row' }, btn));
  await modal({ title: 'Evaluar fórmula', body, width: '620px', buttons: [{ label: 'Cerrar', value: null }] });
}

// ------------------------------------------------------------------ Ventana Inspección
const watches = []; let watchPanel = null;
export function panel(title, onClose) {
  const p = h('div', { class: 'x1-panel', role: 'dialog', 'aria-label': t(title) });
  const head = h('div', { class: 'x1-phead' }, h('b', {}, t(title)), h('button', { class: 'x1-close', title: t('Cerrar'), html: icon('close', 14), onclick: () => { p.remove(); onClose?.(); } }));
  let drag = null;
  head.addEventListener('mousedown', (e) => { if (e.target.closest('button')) return; const r = p.getBoundingClientRect(); drag = { x: e.clientX - r.left, y: e.clientY - r.top }; const mv = (ev) => { p.style.left = `${ev.clientX - drag.x}px`; p.style.top = `${ev.clientY - drag.y}px`; p.style.right = 'auto'; p.style.bottom = 'auto'; }; const up = () => { removeEventListener('mousemove', mv); removeEventListener('mouseup', up); }; addEventListener('mousemove', mv); addEventListener('mouseup', up); });
  const body = h('div', { class: 'x1-pbody' }); p.append(head, body); document.body.append(p); return { p, body };
}
export function watchWindow() {
  if (watchPanel) { watchPanel.p.remove(); watchPanel = null; return; }
  watchPanel = panel('Ventana Inspección', () => { watchPanel = null; });
  renderWatch();
}
export function addWatch() {
  const s = C.wb.sheet; const g = C.clamp(C.sel()); let n = 0;
  for (const [r, c] of cells(g).slice(0, 50)) if (!watches.some((w) => w.s === s && w.r === r && w.c === c)) { watches.push({ s, r, c }); n++; }
  if (!watchPanel) watchWindow(); else renderWatch();
  return n;
}
function renderWatch() {
  if (!watchPanel) return;
  const wb = C.wb; const b = watchPanel.body;
  const tbl = h('table', { class: 'x1-table' }, h('thead', {}, h('tr', {}, ...['Hoja', 'Nombre', 'Celda', 'Valor', 'Fórmula', ''].map((x) => h('th', {}, t(x))))));
  const tb = h('tbody'); tbl.append(tb);
  for (const w of watches.filter((x) => wb.sheets.includes(x.s))) {
    const nm = (wb.names || []).find((n) => n.expr.replace(/\$/g, '').toUpperCase().endsWith(`!${addr(w.r, w.c)}`) && n.expr.includes(w.s.name));
    tb.append(h('tr', { onclick: () => goCell(w) }, h('td', {}, w.s.name), h('td', {}, nm?.name || ''), h('td', {}, addr(w.r, w.c)), h('td', {}, wb.display(w.r, w.c, w.s).text), h('td', {}, wb.editText(w.r, w.c, w.s).startsWith('=') ? wb.editText(w.r, w.c, w.s) : ''),
      h('td', {}, h('button', { class: 'x1-close', title: t('Eliminar inspección'), html: icon('close', 12), onclick: (e) => { e.stopPropagation(); watches.splice(watches.indexOf(w), 1); renderWatch(); } }))));
  }
  b.replaceChildren(h('div', { class: 'x1-row' }, h('button', { class: 'btn', onclick: () => addWatch() }, t('Agregar inspección')), h('button', { class: 'btn', onclick: () => { watches.length = 0; renderWatch(); } }, t('Eliminar todas'))), watches.length ? tbl : h('p', { class: 'x1-muted' }, t('Selecciona celdas y pulsa «Agregar inspección» para vigilar su valor mientras trabajas en otras hojas.')));
}

// ------------------------------------------------------------------ Comprobación de errores
const ignored = new Set();
const numText = (v) => typeof v === 'string' && /^\s*-?\d+([.,]\d+)?\s*$/.test(v) && v.trim().length < 16;
function problemAt(s, r, c) {
  if (ignored.has(`${s.id}:${r}:${c}`)) return null;
  const wb = C.wb; const v = wb.value(r, c, s);
  if (wb.isError(v)) return { kind: 'error', text: `${t('Error')}: ${errorText(v)}`, help: errHelp(v) };
  const raw = wb.raw(r, c, s);
  if (numText(raw) && s.style(r, c)?.fmt !== '@') return { kind: 'text', text: t('Número almacenado como texto'), help: t('El número está guardado como texto, así que las fórmulas como SUMA no lo cuentan.') };
  return null;
}
function errHelp(v) {
  return t({ DIV_BY_ZERO: 'Se está dividiendo entre cero o entre una celda vacía.', NAME: 'Hay un nombre de función o de rango que no existe. Revisa cómo está escrito.', REF: 'La fórmula usa una celda que ya no existe (por ejemplo, se eliminó una fila o columna).', VALUE: 'Uno de los valores no es del tipo esperado (por ejemplo, texto donde va un número).', NA: 'La búsqueda no encontró el valor.', NUM: 'El número no es válido para esta función o es demasiado grande.', CYCLE: 'La fórmula se refiere a sí misma (referencia circular).', SPILL: 'El resultado no cabe porque hay datos en las celdas donde se derrama.' }[v.type] || 'La fórmula devolvió un error.');
}
function drawErrorFlags(ctx, r1, r2, c1, c2) {
  const s = C.wb.sheet; if (view(s).errorFlags === false || C.wb.showFormulas) return;
  const g = C.grid;
  for (let r = r1; r <= Math.min(r2, r1 + 80); r++) for (let c = c1; c <= c2; c++) {
    const raw = C.wb.raw(r, c); if (raw == null) continue;
    if (!(numText(raw) && s.style(r, c)?.fmt !== '@') || ignored.has(`${s.id}:${r}:${c}`)) continue;
    const rc = g.cellRect(r, c); ctx.fillStyle = '#1E8E3E'; ctx.beginPath(); ctx.moveTo(rc.x + 1, rc.y + 1); ctx.lineTo(rc.x + 7, rc.y + 1); ctx.lineTo(rc.x + 1, rc.y + 7); ctx.fill();
  }
}
export function convertToNumber() {
  C.act('Convertir en número', () => { for (const g of ranges()) for (const [r, c] of cells(g)) { const raw = C.wb.raw(r, c); if (numText(raw)) C.wb.setRaw(r, c, Number(raw.trim().replace(',', '.'))); } });
}
export async function errorChecking() {
  const wb = C.wb;
  const list = [];
  wb.sheets.forEach((s) => { const u = wb.usedRange(s); for (let r = 0; r <= u.r2; r++) for (let c = 0; c <= u.c2; c++) { const p = problemAt(s, r, c); if (p) list.push({ s, r, c, p }); } });
  if (!list.length) { toast(t('Se completó la comprobación de errores de toda la hoja.')); return; }
  let i = 0;
  const where = h('b'); const what = h('div', { style: { fontWeight: 600, marginTop: '6px' } }); const help = h('p', { class: 'x1-muted' }); const ftxt = h('code', { class: 'x1-code' });
  const actions = h('div', { class: 'x1-col' });
  const show = () => {
    const it = list[i]; goCell(it); where.textContent = `${it.s.name}!${addr(it.r, it.c)} (${i + 1}/${list.length})`; what.textContent = it.p.text; help.textContent = it.p.help; ftxt.textContent = wb.editText(it.r, it.c, it.s);
    actions.replaceChildren(
      ...(it.p.kind === 'text' ? [h('button', { class: 'btn', onclick: () => { convertToNumber(); list.splice(i, 1); if (!list.length) close(); else { i = Math.min(i, list.length - 1); show(); } } }, t('Convertir en número'))] : [h('button', { class: 'btn', onclick: () => { close(); evaluateFormula(); } }, t('Mostrar pasos de cálculo…')), h('button', { class: 'btn', onclick: () => { close(); C.traceError?.(); } }, t('Rastrear error'))]),
      h('button', { class: 'btn', onclick: () => { ignored.add(`${it.s.id}:${it.r}:${it.c}`); list.splice(i, 1); C.grid.draw(); if (!list.length) close(); else { i = Math.min(i, list.length - 1); show(); } } }, t('Omitir error')),
      h('button', { class: 'btn', onclick: () => { close(); C.grid.startEdit(); } }, t('Modificar en la barra de fórmulas')));
  };
  let close = () => {};
  const nav = h('div', { class: 'x1-row' }, h('button', { class: 'btn', onclick: () => { i = (i - 1 + list.length) % list.length; show(); } }, t('Anterior')), h('button', { class: 'btn primary', onclick: () => { i = (i + 1) % list.length; show(); } }, t('Siguiente')));
  const body = h('div', { class: 'x1-errcheck' }, h('div', {}, where, what, ftxt, help), actions, nav);
  show();
  await modal({ title: 'Comprobación de errores', body, width: '600px', buttons: [{ label: 'Cerrar', value: null }], onOpen: (_b, cl) => { close = () => cl(null); } });
}

// ------------------------------------------------------------------ cálculo manual
export function setCalcMode(manual) {
  const wb = C.wb; wb.manualCalc = !!manual; wb.calcCache.clear(); wb.calcDirty = false;
  C.shell.ribbon.setOn('calcAuto', !manual); C.shell.ribbon.setOn('calcManual', !!manual);
  C.shell.markDirty(); C.grid.draw(); C.refresh();
  toast(manual ? t('Cálculo manual: pulsa F9 para recalcular.') : t('Cálculo automático.'));
}
export function calcNow(sheetOnly = false) {
  const wb = C.wb;
  if (sheetOnly) { for (const k of [...wb.calcCache.keys()]) if (k.startsWith(`${wb.sid}:`)) wb.calcCache.delete(k); } else wb.calcCache.clear();
  wb.calcDirty = false; C.grid.invalidate(); C.grid.draw(); C.refresh(); C.refreshCharts(); renderWatch();
}

// ------------------------------------------------------------------ Vista: mostrar, saltos de página, zoom
export function toggleView(key) {
  const x = X3(); const cur = x.view?.[key] !== false;
  C.act(t('Vista'), () => { x.view = { ...(x.view || {}), [key]: !cur }; }, { hf: false });
  redraw(); syncViewButtons();
}
export function setViewMode(mode) {
  const x = X3();
  C.act(t('Vista'), () => { x.view = { ...(x.view || {}), mode }; }, { hf: false });
  C.grid.draw(); syncViewButtons();
  if (mode === 'pagebreak') toast(t('Vista previa de salto de página: las líneas azules marcan dónde empieza cada página impresa.'));
}
export function syncViewButtons() {
  const v = view(); const rb = C.shell.ribbon;
  rb.setOn('viewGrid', v.grid !== false); rb.setOn('viewHeadings', v.headings !== false); rb.setOn('viewFormulaBar', C.shell.workspace.querySelector('.formulabar')?.hidden !== true);
  rb.setOn('viewNormal', (v.mode || 'normal') === 'normal'); rb.setOn('viewPageBreak', v.mode === 'pagebreak'); rb.setOn('viewPageLayout', v.mode === 'layout');
  rb.setOn('calcManual', !!C.wb.manualCalc); rb.setOn('calcAuto', !C.wb.manualCalc);
}
export function toggleFormulaBar() {
  const bar = C.shell.workspace.querySelector('.formulabar'); if (!bar) return;
  bar.hidden = !bar.hidden; try { localStorage.setItem('calcula.formulaBar', bar.hidden ? '0' : '1'); } catch { /* */ }
  syncViewButtons();
}
function applyFormulaBar() { try { if (localStorage.getItem('calcula.formulaBar') === '0') { const bar = C.shell.workspace.querySelector('.formulabar'); if (bar) bar.hidden = true; } } catch { /* */ } }
export async function zoomDialog() {
  const cur = C.zoom.get();
  const v = await form('Zoom', [{ name: 'z', label: 'Ampliación', type: 'select', value: [200, 100, 75, 50, 25].includes(cur) ? String(cur) : 'custom', options: [['200', '200 %'], ['100', '100 %'], ['75', '75 %'], ['50', '50 %'], ['25', '25 %'], ['fit', 'Ajustar la selección'], ['custom', 'Personalizado']] }, { name: 'p', label: 'Personalizado (%)', type: 'number', value: cur, min: 10, max: 400 }]);
  if (!v) return;
  if (v.z === 'fit') return zoomToSelection();
  C.zoom.set(v.z === 'custom' ? Math.max(10, Math.min(400, Number(v.p) || 100)) : Number(v.z));
}
export function zoomToSelection() {
  const g = C.grid; const r = C.clamp(C.sel()); const p = g.prefix();
  const w = p.cx[r.c2 + 1] - p.cx[r.c1] + 60, hh = p.ry[r.r2 + 1] - p.ry[r.r1] + 40;
  const z = Math.max(10, Math.min(400, Math.floor(Math.min(g.W / w, g.H / hh) * 100)));
  C.zoom.set(z); g.scrollTo(r.r1, r.c1);
}

// saltos de página (automáticos según papel, márgenes y escala, y manuales)
export const PAPERS = { letter: [8.5, 11], legal: [8.5, 14], a4: [8.27, 11.69], a3: [11.69, 16.54], a5: [5.83, 8.27], executive: [7.25, 10.5], tabloid: [11, 17] };
export function pageGeometry(s = C.wb.sheet) {
  const ps = s.pageSetup || {}; const [pw, ph] = PAPERS[ps.paper || 'letter'] || PAPERS.letter;
  const m = { l: 0.7, r: 0.7, t: 0.75, b: 0.75, ...(ps.margins || {}) };
  const p = C.grid.prefix(); const u = C.wb.usedRange(s);
  const area = s.printArea ? parseRange(s.printArea) : { r1: 0, c1: 0, r2: u.r2, c2: u.c2 };
  const totalW = p.cx[area.c2 + 1] - p.cx[area.c1];
  const land = ps.orientation === 'landscape' || (ps.orientation !== 'portrait' && totalW > (pw - m.l - m.r) * 96 && !ps.scale);
  const W = ((land ? ph : pw) - m.l - m.r) * 96, H = ((land ? pw : ph) - m.t - m.b) * 96 - (ps.header || ps.footer ? 20 : 0);
  let k = (ps.scale || 100) / 100;
  if (ps.fit === 'width' || ps.fit === 'page' || ps.fitW || ps.fitH) {
    const tw = totalW, th = p.ry[area.r2 + 1] - p.ry[area.r1];
    const fw = ps.fit === 'width' || ps.fit === 'page' ? 1 : ps.fitW || 0, fh = ps.fit === 'page' ? 1 : ps.fitH || 0;
    k = Math.min(1, fw ? (W * fw) / tw : 1, fh ? (H * fh) / th : 1);
  }
  const br = X3(s).breaks || { rows: [], cols: [] };
  const split = (a, b, size, limit, manual) => { const out = []; let acc = 0; for (let i = a; i <= b; i++) { const w = size(i) * k; if ((acc + w > limit && acc > 0) || (manual.includes(i) && i > a)) { out.push({ at: i, manual: manual.includes(i) }); acc = 0; } acc += w; } return out; };
  return { area, k, land, colBreaks: split(area.c1, area.c2, (c) => s.cw(c), W, br.cols || []), rowBreaks: split(area.r1, area.r2, (r) => s.rh(r), H, br.rows || []) };
}
function drawPageBreaks(ctx) {
  const s = C.wb.sheet; const v = view(s);
  if (v.mode !== 'pagebreak' && !v.showBreaks) return;
  const g = C.grid; const geo = pageGeometry(s); const a = geo.area;
  const ra = g.cellRect(a.r1, a.c1), rb = g.cellRect(a.r2, a.c2);
  const x1 = ra.x, y1 = ra.y, x2 = rb.x + rb.w, y2 = rb.y + rb.h;
  ctx.save();
  if (v.mode === 'pagebreak') {
    ctx.fillStyle = 'rgba(120,124,140,.28)';
    ctx.beginPath(); ctx.rect(-1e5, -1e5, 2e5, 2e5); ctx.rect(x1, y1, x2 - x1, y2 - y1); ctx.fill('evenodd');
    // número de página de fondo
    const cs = [a.c1, ...geo.colBreaks.map((b) => b.at), a.c2 + 1], rs = [a.r1, ...geo.rowBreaks.map((b) => b.at), a.r2 + 1];
    ctx.font = 'bold 44px Calibri, Carlito, sans-serif'; ctx.fillStyle = 'rgba(110,116,135,.30)'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
    let n = 1;
    for (let j = 0; j < cs.length - 1; j++) for (let i = 0; i < rs.length - 1; i++) {
      const p1 = g.cellRect(rs[i], cs[j]); const p2 = g.cellRect(rs[i + 1] - 1, cs[j + 1] - 1);
      ctx.fillText(`${t('Página')} ${n++}`, (p1.x + p2.x + p2.w) / 2, (p1.y + p2.y + p2.h) / 2);
    }
    ctx.textAlign = 'start';
    ctx.strokeStyle = '#1F5FD6'; ctx.lineWidth = 3; ctx.strokeRect(x1, y1, x2 - x1, y2 - y1);
  }
  ctx.strokeStyle = '#1F5FD6'; ctx.lineWidth = v.mode === 'pagebreak' ? 3 : 1;
  for (const b of geo.colBreaks) { const x = g.colLeft(b.at); ctx.setLineDash(b.manual ? [] : [6, 4]); ctx.beginPath(); ctx.moveTo(x, y1); ctx.lineTo(x, y2); ctx.stroke(); }
  for (const b of geo.rowBreaks) { const y = g.rowTop(b.at); ctx.setLineDash(b.manual ? [] : [6, 4]); ctx.beginPath(); ctx.moveTo(x1, y); ctx.lineTo(x2, y); ctx.stroke(); }
  ctx.restore();
}
export function pageBreak(kind) {
  const x = X3(); const { r, c } = C.grid.sel;
  C.act('Saltos de página', () => {
    const b = { rows: [...(x.breaks?.rows || [])], cols: [...(x.breaks?.cols || [])] };
    if (kind === 'insert') { if (r > 0 && !b.rows.includes(r)) b.rows.push(r); if (c > 0 && !b.cols.includes(c)) b.cols.push(c); }
    if (kind === 'remove') { b.rows = b.rows.filter((i) => i !== r); b.cols = b.cols.filter((i) => i !== c); }
    if (kind === 'reset') { b.rows = []; b.cols = []; }
    x.breaks = { rows: b.rows.sort((p, q) => p - q), cols: b.cols.sort((p, q) => p - q) };
    x.view = { ...(x.view || {}), showBreaks: true };
  }, { hf: false });
  C.grid.draw();
}

// ------------------------------------------------------------------ barra de estado configurable
const STAT_DEF = { avg: true, count: true, ncount: false, min: false, max: false, sum: true };
let statCfg = (() => { try { return { ...STAT_DEF, ...JSON.parse(localStorage.getItem('calcula.status') || '{}') }; } catch { return { ...STAT_DEF }; } })();
const STAT_LABELS = [['avg', 'Promedio'], ['count', 'Recuento'], ['ncount', 'Recuento numérico'], ['min', 'Mínimo'], ['max', 'Máximo'], ['sum', 'Suma']];
export function statusText(fmt) {
  const wb = C.wb; let sum = 0, cnt = 0, nums = 0, mn = Infinity, mx = -Infinity, cellsN = 0;
  for (const g0 of C.grid.allRanges()) {
    const g = C.clamp(g0);
    if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > 200000) continue;
    for (let r = g.r1; r <= g.r2; r++) { if (wb.sheet.hiddenRows.has(r)) continue; for (let c = g.c1; c <= g.c2; c++) { cellsN++; const v = wb.value(r, c); if (v === null || v === '') continue; cnt++; if (typeof v === 'number') { sum += v; nums++; if (v < mn) mn = v; if (v > mx) mx = v; } } }
  }
  const parts = [];
  if (wb.manualCalc && wb.calcDirty) parts.push(t('Calcular'));
  if (cellsN > 1 && cnt > 1) {
    if (statCfg.avg && nums) parts.push(`${t('Promedio')}: ${fmt(sum / nums)}`);
    if (statCfg.count) parts.push(`${t('Recuento')}: ${cnt}`);
    if (statCfg.ncount && nums) parts.push(`${t('Recuento numérico')}: ${nums}`);
    if (statCfg.min && nums) parts.push(`${t('Mín.')}: ${fmt(mn)}`);
    if (statCfg.max && nums) parts.push(`${t('Máx.')}: ${fmt(mx)}`);
    if (statCfg.sum && nums) parts.push(`${t('Suma')}: ${fmt(sum)}`);
  }
  return parts.join('   ');
}
export function statusMenu(anchor) {
  dropdown(anchor, [{ header: 'Personalizar barra de estado' }, ...STAT_LABELS.map(([k, l]) => ({ label: `${statCfg[k] ? '✓ ' : '    '}${t(l)}`, run: () => { statCfg = { ...statCfg, [k]: !statCfg[k] }; try { localStorage.setItem('calcula.status', JSON.stringify(statCfg)); } catch { /* */ } C.refresh(); } }))]);
}

let addName = () => { throw new Error('sin nombres'); };
export function setAddName(fn) { addName = fn; }
export { esc };
