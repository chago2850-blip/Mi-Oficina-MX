// Calcula Datos como Excel, parte 3 (0.22): Análisis rápido (Ctrl+Q), tablas con pestaña Diseño de tabla
// (nombre, fila de totales, bandas, primera y última columna), tablas dinámicas recomendadas, gráfico
// dinámico, escala de tiempo para filtrar fechas, Hoja de previsión (PRONOSTICO.ETS con intervalo de
// confianza), Formulario de datos y Vistas personalizadas. GPL-3.0
import { h, toast, t, tf, modal, form, icon } from '../../shared/office.js';
import { field, sel, chk } from '../../shared/dialogs.js';
import { colName, parseRange, rangeStr, addr } from './workbook.js';
import * as F from './features.js';
import { isDateFormat, formatValue } from './format.js';

let C = null; // { wb, grid, shell, act, refresh, switchSheet, sel, clamp, applyFilter, refreshCharts, mountCharts, insertChart, sparkline, zoom }
const X3 = (s = C.wb.sheet) => { if (!s.x3) s.x3 = { sparklines: [], rowGroups: [], colGroups: [], slicers: [] }; return s.x3; };
const uid = () => Math.random().toString(36).slice(2, 10);
const pickRange = () => { let g = C.grid.range; if (g.r1 === g.r2 && g.c1 === g.c2) g = C.wb.region(g.r1, g.c1); return C.clamp(g); };
const isNum = (v) => typeof v === 'number' && Number.isFinite(v);

export function init(ctx) {
  C = ctx;
  addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey && (e.key === 'q' || e.key === 'Q') && document.activeElement === C.grid.canvas) { e.preventDefault(); e.stopPropagation(); quickAnalysis(); }
    if ((e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey && (e.key === 't' || e.key === 'T') && document.activeElement === C.grid.canvas) { e.preventDefault(); e.stopPropagation(); if (!currentTable()) createTable(); }
  }, true);
  const pc = C.grid.positionCharts.bind(C.grid);
  C.grid.positionCharts = () => { pc(); positionTimelines(); };
  // la pestaña Diseño de tabla aparece cuando la celda activa está dentro de una tabla
  const os = C.grid.onSelect; C.grid.onSelect = () => { os?.(); syncTableTab(); };
}

// ================================================================ Análisis rápido
let qa = null;
export function closeQuick() { qa?.remove(); qa = null; removeEventListener('mousedown', outside, true); }
function outside(e) { if (qa && !qa.contains(e.target) && !e.target.closest?.('.modal-back, .dropdown')) closeQuick(); }
export function quickAnalysis(tab = 'format') {
  closeQuick();
  const g = pickRange();
  if (C.wb.usedRange().empty || (g.r1 === g.r2 && g.c1 === g.c2 && C.wb.raw(g.r1, g.c1) == null)) { toast('Selecciona primero los datos que quieres analizar.'); return null; }
  C.grid.selectRange(g);
  const dataG = { ...g, r1: g.r1 + (hasHeader(g) ? 1 : 0) };
  const btn = (ic, label, run) => h('button', { type: 'button', class: 'x3-qbtn', onclick: () => { closeQuick(); run(); } }, h('span', { html: icon(ic, 22) }), h('small', {}, t(label)));
  const nums = rangeStr(numericPart(dataG));
  const TABS = {
    format: ['Formato', () => [
      btn('chart', 'Barras de datos', () => F.addRule({ range: nums, type: 'bar', color: '#5B9BD5' })),
      btn('fill', 'Escala de colores', () => F.addRule({ range: nums, type: 'scale3' })),
      btn('star', 'Conjunto de iconos', () => F.addRule({ range: nums, type: 'icons', set: 'arrows' })),
      btn('chevronDown', 'Mayor que', () => F.cfDialog('gt')),
      btn('sortDesc', '10% superior', () => { const n = countNums(numericPart(dataG)); F.addRule({ range: nums, type: 'top', n: Math.max(1, Math.ceil(n * 0.1)), style: { bg: '#FFC7CE', color: '#9C0006' } }); }),
      btn('clear', 'Borrar formato', () => F.clearRules(true)),
    ]],
    charts: ['Gráficos', () => [['column', 'Columnas', 'chart'], ['bar', 'Barras', 'chart'], ['line', 'Líneas', 'chartLine'], ['pie', 'Circular', 'chartPie'], ['scatter', 'Dispersión', 'chartLine'], ['', 'Más gráficos…', 'chart']].map(([k, l, ic]) => btn(ic, l, () => C.insertChart(k || null)))],
    totals: ['Totales', () => [['SUM', 'Suma'], ['AVERAGE', 'Promedio'], ['COUNT', 'Recuento'], ['PCT', '% del total'], ['RUN', 'Total acumulado'], ['SUMR', 'Suma (filas)']].map(([k, l]) => btn(k === 'SUMR' ? 'sum' : 'sum', l, () => totals(k, g)))],
    tables: ['Tablas', () => [btn('table', 'Tabla', () => createTable(g)), btn('layout', 'Tablas dinámicas recomendadas', () => recommendedPivots(g))]],
    spark: ['Minigráficos', () => [['line', 'Línea', 'chartLine'], ['column', 'Columna', 'chart'], ['winloss', 'Ganancia o pérdida', 'decDec']].map(([k, l, ic]) => btn(ic, l, () => sparklines(k, dataG)))],
  };
  const heads = h('div', { class: 'x3-qtabs', role: 'tablist' });
  const body = h('div', { class: 'x3-qbody' });
  const show = (k) => { heads.querySelectorAll('button').forEach((b) => b.classList.toggle('on', b.dataset.k === k)); body.replaceChildren(...TABS[k][1]()); };
  for (const [k, [label]] of Object.entries(TABS)) heads.append(h('button', { type: 'button', 'data-k': k, onclick: () => show(k) }, t(label)));
  qa = h('div', { class: 'x3-qa', role: 'dialog', 'aria-label': t('Análisis rápido') }, heads, body, h('p', { class: 'x1-muted' }, t('El formato condicional usa reglas para resaltar datos interesantes.')));
  show(TABS[tab] ? tab : 'format');
  document.body.append(qa);
  const rc = C.grid.cellRect(g.r2, g.c2); const host = C.grid.canvas.getBoundingClientRect(); const z = C.grid.zoom;
  const x = Math.min(innerWidth - 470, Math.max(8, host.left + (rc.x + rc.w) * z - 40)); const y = Math.min(innerHeight - 190, host.top + (rc.y + rc.h) * z + 6);
  Object.assign(qa.style, { left: `${x}px`, top: `${y}px` });
  qa.addEventListener('keydown', (e) => { if (e.key === 'Escape') { closeQuick(); C.grid.canvas.focus(); } });
  setTimeout(() => addEventListener('mousedown', outside, true));
  qa.querySelector('.x3-qtabs button.on')?.focus();
  return qa;
}
function hasHeader(g) { if (g.r2 <= g.r1) return false; let txt = 0, num = 0; for (let c = g.c1; c <= g.c2; c++) { const v = C.wb.value(g.r1, c); const v2 = C.wb.value(g.r1 + 1, c); if (typeof v === 'string' && v) txt++; if (isNum(v2)) num++; } return txt > 0 && (num > 0 || txt === g.c2 - g.c1 + 1); }
function numericPart(g) { let c1 = g.c1; while (c1 < g.c2 && ![...Array(Math.min(20, g.r2 - g.r1 + 1)).keys()].some((k) => isNum(C.wb.value(g.r1 + k, c1)))) c1++; return { ...g, c1 }; }
function countNums(g) { let n = 0; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (isNum(C.wb.value(r, c))) n++; return n; }
// totales debajo de cada columna (o a la derecha de cada fila)
export function totals(kind, g = pickRange()) {
  const head = hasHeader(g); const d = { ...g, r1: g.r1 + (head ? 1 : 0) };
  const cols = []; for (let c = d.c1; c <= d.c2; c++) if ([...Array(d.r2 - d.r1 + 1).keys()].some((k) => isNum(C.wb.value(d.r1 + k, c)))) cols.push(c);
  if (kind === 'SUMR') {
    const n = numericPart(d); const c = g.c2 + 1;
    C.act(t('Totales'), () => { if (head) { C.wb.setRaw(g.r1, c, t('Total')); C.wb.setStyle(g.r1, c, { ...(C.wb.sheet.style(g.r1, g.c2) || {}) }); } for (let r = d.r1; r <= d.r2; r++) { C.wb.setRaw(r, c, `=SUM(${colName(n.c1)}${r + 1}:${colName(n.c2)}${r + 1})`); C.wb.setStyle(r, c, { b: true }); } });
    C.refresh(); return;
  }
  if (!cols.length) { toast('No hay números en la selección.'); return; }
  const fn = { SUM: 'SUM', AVERAGE: 'AVERAGE', COUNT: 'COUNT' }[kind];
  C.act(t('Totales'), () => {
    if (fn) {
      const r = d.r2 + 1;
      for (const c of cols) { const ref = `${colName(c)}${d.r1 + 1}:${colName(c)}${d.r2 + 1}`; C.wb.setRaw(r, c, `=${fn}(${ref})`); C.wb.setStyle(r, c, { ...(C.wb.sheet.style(d.r2, c) || {}), b: true, bg: '#F0F8F5', border: { t: '#0E9C74' } }); }
      if (!cols.includes(g.c1) && C.wb.raw(r, g.c1) == null) { C.wb.setRaw(r, g.c1, t({ SUM: 'Suma', AVERAGE: 'Promedio', COUNT: 'Recuento' }[kind])); C.wb.setStyle(r, g.c1, { b: true }); }
      return;
    }
    // % del total y total acumulado: una columna nueva a la derecha de cada columna numérica (se escribe al final del rango)
    let at = g.c2 + 1;
    for (const c of cols) {
      if (head) { C.wb.setRaw(g.r1, at, `${C.wb.display(g.r1, c).text} ${t(kind === 'PCT' ? '(% del total)' : '(acumulado)')}`); C.wb.setStyle(g.r1, at, { ...(C.wb.sheet.style(g.r1, c) || {}) }); }
      for (let r = d.r1; r <= d.r2; r++) {
        const col = colName(c);
        C.wb.setRaw(r, at, kind === 'PCT' ? `=${col}${r + 1}/SUM($${col}$${d.r1 + 1}:$${col}$${d.r2 + 1})` : `=SUM($${col}$${d.r1 + 1}:${col}${r + 1})`);
        if (kind === 'PCT') C.wb.setStyle(r, at, { fmt: '0.0%' });
      }
      at++;
    }
  });
  C.refresh();
}
function sparklines(kind, d) {
  const n = numericPart(d); const c = d.c2 + 1; const s = C.wb.sheet;
  const list = []; for (let r = d.r1; r <= d.r2; r++) list.push({ id: uid(), r, c, range: `${colName(n.c1)}${r + 1}:${colName(n.c2)}${r + 1}`, type: kind, color: '#0E9C74' });
  C.act(t('Minigráficos'), () => { const x = X3(s); x.sparklines = [...x.sparklines.filter((sp) => !list.some((q) => q.r === sp.r && q.c === sp.c)), ...list]; }, { hf: false });
  C.grid.draw();
}

// ================================================================ tablas y Diseño de tabla
export const tables = (s = C.wb.sheet) => X3(s).tables || [];
export const tableAt = (r, c, s = C.wb.sheet) => tables(s).find((x) => r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2) || null;
const DEF = { header: true, total: false, banded: true, bandedCols: false, firstCol: false, lastCol: false, filter: true };
function nextName() { const all = new Set(C.wb.sheets.flatMap((s) => tables(s).map((x) => x.name.toLowerCase())).concat((C.wb.names || []).map((n) => n.name.toLowerCase()))); let i = 1; while (all.has(`tabla_${i}`)) i++; return `Tabla_${i}`; }
// HyperFormula no acepta nombres que parecen una celda (Tabla1, Ventas2024): se pide un guion bajo
const nameOk = (n) => { try { return C.wb.hf.isItPossibleToAddNamedExpression(n, '=1') || (C.wb.names || []).some((x) => x.name.toLowerCase() === n.toLowerCase()); } catch { return false; } };
function paint(tb, s = C.wb.sheet) {
  const [dark, light] = F.TABLE_STYLES[tb.style] || F.TABLE_STYLES.verde;
  const body1 = tb.r1 + (tb.header ? 1 : 0); const body2 = tb.r2 - (tb.total ? 1 : 0);
  for (let r = tb.r1; r <= tb.r2; r++) for (let c = tb.c1; c <= tb.c2; c++) {
    const st = { ...(s.style(r, c) || {}) };
    st.bg = undefined; st.b = undefined; st.border = undefined; if (st.color === '#FFFFFF') st.color = undefined;
    const isHead = tb.header && r === tb.r1; const isTot = tb.total && r === tb.r2;
    if (isHead) Object.assign(st, { b: true, color: '#FFFFFF', bg: dark, border: { b: dark } });
    else if (isTot) Object.assign(st, { b: true, border: { t: dark }, bg: light });
    else {
      const i = r - body1; const j = c - tb.c1;
      if ((tb.banded && i % 2 === 1) || (tb.bandedCols && j % 2 === 1)) st.bg = light;
      if ((tb.firstCol && c === tb.c1) || (tb.lastCol && c === tb.c2)) st.b = true;
      st.border = { b: r === body2 ? dark : '#D9DCE5' };
    }
    C.wb.setStyle(r, c, st, s);
  }
  if (tb.filter && tb.header) s.filter = { range: { r1: tb.r1, c1: tb.c1, r2: body2, c2: tb.c2 }, hidden: s.filter && s.filter.range.r1 === tb.r1 && s.filter.range.c1 === tb.c1 ? s.filter.hidden : new Map() };
  else if (s.filter && s.filter.range.r1 === tb.r1 && s.filter.range.c1 === tb.c1) { s.filter = null; s.hiddenRows = new Set(); }
  // el nombre de la tabla apunta al cuerpo de datos, para usarlo en fórmulas: =SUMA(Tabla1)
  const ref = `=${/^[A-Za-z_][\w.]*$/.test(s.name) ? s.name : `'${s.name.replace(/'/g, "''")}'`}!$${colName(tb.c1)}$${body1 + 1}:$${colName(tb.c2)}$${Math.max(body1, body2) + 1}`;
  try { F.addName(tb.name, ref); } catch { /* el nombre se conserva aunque no se pueda usar en fórmulas */ }
}
export function createTable(g = pickRange(), style = 'verde', opts = {}) {
  if (tables().some((x) => x.r1 <= g.r2 && x.r2 >= g.r1 && x.c1 <= g.c2 && x.c2 >= g.c1)) { toast('La selección ya está dentro de una tabla.', { error: true }); return null; }
  const tb = { id: uid(), name: nextName(), ...g, style, ...DEF, header: hasHeader(g) || g.r2 > g.r1, ...opts };
  C.act(t('Crear tabla'), () => { X3().tables = [...tables(), tb]; paint(tb); });
  C.grid.touchMeta?.(); C.grid.draw(); syncTableTab(); C.refresh();
  return tb;
}
export const currentTable = () => tableAt(C.grid.sel.r, C.grid.sel.c);
function updateTable(label, fn, tb = currentTable()) {
  if (!tb) { toast('Coloca el cursor dentro de una tabla.'); return null; }
  C.act(t(label), () => { const l = tables().map((x) => ({ ...x })); const x = l.find((y) => y.id === tb.id); fn(x, l); X3().tables = l.filter((y) => !y.__del); if (!x.__del) paint(x); });
  C.grid.touchMeta?.(); C.grid.invalidate?.(); C.grid.draw(); syncTableTab(); C.refresh();
  return tables().find((y) => y.id === tb.id) || null;
}
export function setTableOption(key, on) {
  const tb = currentTable(); if (!tb) { toast('Coloca el cursor dentro de una tabla.'); return null; }
  const v = on ?? !tb[key];
  if (key === 'total') return updateTable(v ? 'Fila de totales' : 'Quitar fila de totales', (x) => {
    if (v) {
      x.r2 += 1; x.total = true; const r = x.r2; const b1 = x.r1 + (x.header ? 1 : 0);
      C.wb.setRaw(r, x.c1, t('Total'));
      for (let c = x.c1 + 1; c <= x.c2; c++) { let num = false; for (let k = b1; k < r && !num; k++) num = isNum(C.wb.value(k, c)); if (num) C.wb.setRaw(r, c, `=SUBTOTAL(109,${colName(c)}${b1 + 1}:${colName(c)}${r})`); }
    } else { for (let c = x.c1; c <= x.c2; c++) { C.wb.setRaw(x.r2, c, null); C.wb.setStyle(x.r2, c, { bg: undefined, b: undefined, border: undefined, color: undefined }); } x.r2 -= 1; x.total = false; }
  });
  return updateTable('Opciones de estilo de tabla', (x) => { x[key] = v; });
}
export function setTableStyle(style) { return updateTable('Estilo de tabla', (x) => { x.style = style; }); }
export async function renameTable(name) {
  const tb = currentTable(); if (!tb) { toast('Coloca el cursor dentro de una tabla.'); return null; }
  let n = name;
  if (n == null) { const v = await form('Nombre de tabla', [{ name: 'n', label: 'Nombre de la tabla', value: tb.name }], 'Aceptar'); if (!v) return null; n = v.n.trim(); }
  if (!/^[A-Za-zÁÉÍÓÚÑáéíóúñ_][\wÁÉÍÓÚÑáéíóúñ.]*$/.test(n) || /^[A-Z]{1,3}\d+$/i.test(n)) { toast('Nombre no válido: empieza con una letra y no uses espacios.', { error: true }); return null; }
  if (n.toLowerCase() !== tb.name.toLowerCase() && !nameOk(n)) { toast(tf('«{0}» parece una referencia de celda o ya existe. Usa un guion bajo, por ejemplo {1}.', n, n.replace(/(\D)(\d)/, '$1_$2')), { error: true }); return null; }
  try { F.removeName?.(tb.name); } catch { /* */ }
  return updateTable('Cambiar nombre de tabla', (x) => { x.name = n; });
}
export async function resizeTable(ref) {
  const tb = currentTable(); if (!tb) { toast('Coloca el cursor dentro de una tabla.'); return null; }
  let v = ref;
  if (v == null) { const f = await form('Cambiar tamaño de la tabla', [{ name: 'r', label: 'Nuevo rango de datos para la tabla', value: rangeStr(tb) }], 'Aceptar'); if (!f) return null; v = f.r; }
  const g = parseRange(String(v).trim().toUpperCase()); if (!g || g.r1 !== tb.r1) { toast('El encabezado debe quedar en la misma fila.', { error: true }); return null; }
  return updateTable('Cambiar tamaño de la tabla', (x) => { for (let r = x.r1; r <= x.r2; r++) for (let c = x.c1; c <= x.c2; c++) C.wb.setStyle(r, c, { bg: undefined, b: undefined, border: undefined, color: undefined }); Object.assign(x, { c1: g.c1, r2: g.r2, c2: g.c2 }); });
}
export function convertToRange() {
  const tb = currentTable(); if (!tb) { toast('Coloca el cursor dentro de una tabla.'); return; }
  updateTable('Convertir en rango', (x) => { x.__del = true; });
  try { F.removeName?.(tb.name); } catch { /* */ }
  toast(t('La tabla se convirtió en un rango normal (se conserva el formato).'));
}
export function tableToPivot() { const tb = currentTable(); if (!tb) return; recommendedPivots({ r1: tb.r1, c1: tb.c1, r2: tb.r2 - (tb.total ? 1 : 0), c2: tb.c2 }); }
export function syncTableTab() {
  const tb = currentTable(); const rb = C.shell.ribbon; if (!rb) return;
  rb.setContextual?.('tableDesign', !!tb);
  if (!tb) return;
  for (const k of Object.keys(DEF)) rb.setOn(`tbl_${k}`, !!tb[k]);
}
export const tableStylesMenu = () => Object.entries(F.TABLE_STYLES).map(([k, [d, l]]) => ({ label: tf('Estilo {0}', t(k)), style: { borderLeft: `14px solid ${d}`, background: `linear-gradient(90deg, ${l}, transparent)` }, run: () => (currentTable() ? setTableStyle(k) : createTable(pickRange(), k)) }));

// ================================================================ tablas dinámicas recomendadas y gráfico dinámico
export function pivotCandidates(g) {
  const heads = []; for (let c = g.c1; c <= g.c2; c++) heads.push(String(C.wb.value(g.r1, c) ?? `${t('Columna')} ${c - g.c1 + 1}`));
  const cat = []; const num = [];
  heads.forEach((name, i) => {
    const c = g.c1 + i; const vals = new Set(); let n = 0, tot = 0;
    for (let r = g.r1 + 1; r <= g.r2; r++) { const v = C.wb.value(r, c); if (v == null || v === '') continue; tot++; if (isNum(v) && !isDateFormat(C.wb.sheet.style(r, c)?.fmt || '')) n++; vals.add(C.wb.display(r, c).text); }
    if (tot && n / tot > 0.8) num.push(name); else if (vals.size > 0 && vals.size <= Math.max(30, tot / 2)) cat.push({ name, k: vals.size });
  });
  cat.sort((a, b) => a.k - b.k);
  const out = [];
  for (const v of num) for (const r of cat) out.push({ rows: r.name, value: v, agg: 'sum' });
  for (const r of cat) if (out.length < 8) out.push({ rows: r.name, value: r.name, agg: 'count' });
  return { heads, list: out.slice(0, 8) };
}
export async function recommendedPivots(g0, pickIndex) {
  const g = g0 || pickRange();
  if (g.r2 <= g.r1) { toast('Selecciona una tabla con encabezados (al menos 2 filas).', { error: true }); return null; }
  const { list } = pivotCandidates(g);
  if (!list.length) { toast('No se encontraron combinaciones para recomendar. Usa Insertar → Tabla dinámica.'); return null; }
  const source = `${C.wb.sheet.name}!${rangeStr(g)}`;
  const AGGL = { sum: 'Suma', count: 'Cuenta' };
  let choice = pickIndex;
  if (choice == null) {
    let cur = 0; const items = h('div', { class: 'x3-recs' });
    list.forEach((d, i) => items.append(h('button', { type: 'button', class: `x3-rec${i ? '' : ' on'}`, onclick: (e) => { cur = i; items.querySelectorAll('.x3-rec').forEach((b) => b.classList.remove('on')); e.currentTarget.classList.add('on'); } }, h('b', {}, `${t(AGGL[d.agg])} ${t('de')} ${d.value} ${t('por')} ${d.rows}`), h('small', {}, preview(d, g)))));
    const ok = await modal({ title: 'Tablas dinámicas recomendadas', body: items, width: '560px', buttons: [{ label: 'Cancelar', value: false }, { label: 'Tabla dinámica en blanco…', value: 'blank' }, { label: 'Aceptar', value: true, primary: true }] });
    if (ok === 'blank') return F.pivotDialog();
    if (!ok) return null;
    choice = cur;
  }
  const d = list[choice];
  try { const s = F.buildPivot({ source, rows: d.rows, cols: '', value: d.value, agg: d.agg }); C.switchSheet(C.wb.sheets.indexOf(s)); C.shell.markDirty(); toast('Tabla dinámica creada'); return s; } catch (e) { toast(e.message, { error: true }); return null; }
}
function preview(d, g) {
  const heads = []; for (let c = g.c1; c <= g.c2; c++) heads.push(String(C.wb.value(g.r1, c) ?? ''));
  const rc = g.c1 + heads.indexOf(d.rows), vc = g.c1 + heads.indexOf(d.value); const m = new Map();
  for (let r = g.r1 + 1; r <= g.r2; r++) { const k = C.wb.display(r, rc).text; const v = C.wb.value(r, vc); m.set(k, (m.get(k) || 0) + (d.agg === 'count' ? (v != null && v !== '' ? 1 : 0) : isNum(v) ? v : 0)); }
  return [...m].slice(0, 4).map(([k, v]) => `${k || t('(vacío)')}: ${Math.round(v * 100) / 100}`).join(' · ') + (m.size > 4 ? ' …' : '');
}
export async function pivotChart(type = 'column') {
  let s = C.wb.sheet;
  if (!s.pivot) { const made = await recommendedPivots(); if (!made) return null; s = C.wb.sheet; }
  const u = C.wb.usedRange(s); const last = u.r2; const W = u.c2; // fila 0 título, 1 encabezados, última = total general
  const c2 = W > 1 ? W - 1 : W; // sin la columna Total general cuando hay columnas
  C.grid.selectRange({ r1: 1, c1: 0, r2: Math.max(2, last - 1), c2 });
  await C.insertChart(type);
  const ch = s.charts[s.charts.length - 1]; if (ch) { C.act(t('Gráfico dinámico'), () => { ch.pivotChart = true; ch.title = C.wb.display(0, 0, s).text; }, { hf: false }); C.mountCharts(); }
  return ch;
}

// ================================================================ escala de tiempo
const timelines = (s = C.wb.sheet) => X3(s).timelines || [];
const LEVELS = [['year', 'AÑOS'], ['quarter', 'TRIMESTRES'], ['month', 'MESES'], ['day', 'DÍAS']];
const MES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
const serialDate = (n) => new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 864e5);
const periodKey = (n, level) => { const d = serialDate(n); const y = d.getUTCFullYear(), m = d.getUTCMonth(); return level === 'year' ? `${y}` : level === 'quarter' ? `${y}-T${Math.floor(m / 3) + 1}` : level === 'month' ? `${y}-${String(m + 1).padStart(2, '0')}` : `${y}-${String(m + 1).padStart(2, '0')}-${String(d.getUTCDate()).padStart(2, '0')}`; };
const periodLabel = (k, level) => { if (level === 'year') return k; if (level === 'quarter') return k.replace('-', ' '); const [y, m, d] = k.split('-'); return level === 'month' ? `${t(MES[Number(m) - 1])} ${y}` : `${Number(d)} ${t(MES[Number(m) - 1])}`; };
function dateCols(f) { const out = []; for (let c = f.range.c1; c <= f.range.c2; c++) { let n = 0, d = 0; for (let r = f.range.r1 + 1; r <= Math.min(f.range.r2, f.range.r1 + 30); r++) { const v = C.wb.value(r, c); if (v == null) continue; n++; if (isNum(v) && isDateFormat(C.wb.sheet.style(r, c)?.fmt || '')) d++; } if (n && d / n > 0.7) out.push(c); } return out; }
export async function insertTimeline(colArg) {
  const s = C.wb.sheet; const g0 = C.grid.range;
  const reg = tableAt(g0.r1, g0.c1) ? (() => { const tb = tableAt(g0.r1, g0.c1); return { r1: tb.r1, c1: tb.c1, r2: tb.r2 - (tb.total ? 1 : 0), c2: tb.c2 }; })() : (g0.r1 === g0.r2 && g0.c1 === g0.c2 ? C.wb.region(g0.r1, g0.c1) : g0);
  if (reg.r2 <= reg.r1) { toast('Selecciona una tabla con encabezados y una columna de fechas.', { error: true }); return null; }
  const f0 = { range: reg };
  const cols = dateCols(f0);
  if (!cols.length) { toast('La tabla no tiene una columna con fechas.', { error: true }); return null; }
  let col = colArg ?? cols[0];
  if (colArg == null && cols.length > 1) { const v = await form('Insertar escala de tiempo', [{ name: 'c', label: 'Columna de fechas', type: 'select', value: String(cols[0]), options: cols.map((c) => [String(c), C.wb.display(reg.r1, c).text || colName(c)]) }], 'Aceptar'); if (!v) return null; col = Number(v.c); }
  const p = C.grid.prefix();
  const tl = { id: uid(), col, title: C.wb.display(reg.r1, col).text || colName(col), level: 'month', from: null, to: null, x: (p.cx[reg.c2 + 1] || 0) + 24, y: (p.ry[reg.r2 + 1] || 0) + 16 };
  C.act(t('Escala de tiempo'), () => {
    if (!s.filter || s.filter.range.r1 !== reg.r1 || s.filter.range.c1 !== reg.c1) s.filter = { range: { ...reg }, hidden: new Map() };
    X3(s).timelines = [...timelines(s), tl];
  }, { hf: false });
  renderTimelines();
  return tl;
}
function periodsOf(tl) {
  const f = C.wb.sheet.filter; if (!f) return [];
  const set = new Set(); for (let r = f.range.r1 + 1; r <= f.range.r2; r++) { const v = C.wb.value(r, tl.col); if (isNum(v)) set.add(periodKey(v, tl.level)); }
  const l = [...set].sort();
  // rellena los huecos de meses y trimestres para que la escala sea continua
  if (l.length > 1 && (tl.level === 'month' || tl.level === 'year')) {
    const out = []; let [y, m] = l[0].split('-').map(Number); const [y2, m2] = l[l.length - 1].split('-').map(Number);
    while (tl.level === 'year' ? y <= y2 : (y < y2 || (y === y2 && m <= m2))) { out.push(tl.level === 'year' ? `${y}` : `${y}-${String(m).padStart(2, '0')}`); if (tl.level === 'year') y++; else { m++; if (m > 12) { m = 1; y++; } } if (out.length > 600) break; }
    return out;
  }
  return l;
}
export function setTimeline(id, from, to, level) {
  const s = C.wb.sheet; const f = s.filter; if (!f) return;
  C.act(t('Escala de tiempo'), () => {
    const l = timelines(s).map((x) => ({ ...x })); const tl = l.find((x) => x.id === id); if (!tl) return;
    if (level && level !== tl.level) { tl.level = level; tl.from = tl.to = null; }
    else { tl.from = from; tl.to = to ?? from; if (tl.from && tl.to && tl.from > tl.to) [tl.from, tl.to] = [tl.to, tl.from]; }
    X3(s).timelines = l;
    if (!tl.from) f.hidden.delete(tl.col);
    else {
      const hid = new Set(); const keep = new Set();
      for (let r = f.range.r1 + 1; r <= f.range.r2; r++) { const v = C.wb.value(r, tl.col); const txt = C.wb.display(r, tl.col).text; const k = isNum(v) ? periodKey(v, tl.level) : ''; if (k && k >= tl.from && k <= tl.to) keep.add(txt); else hid.add(txt); }
      for (const x of keep) hid.delete(x);
      if (hid.size) f.hidden.set(tl.col, hid); else f.hidden.delete(tl.col);
    }
    C.applyFilter();
  }, { hf: false });
  C.grid.touchMeta?.(); C.grid.invalidate?.(); C.grid.draw(); C.refreshCharts(); renderTimelines(); C.refresh();
}
export function removeTimeline(id) { const s = C.wb.sheet; const tl = timelines(s).find((x) => x.id === id); C.act(t('Quitar escala de tiempo'), () => { X3(s).timelines = timelines(s).filter((x) => x.id !== id); if (tl && s.filter) { s.filter.hidden.delete(tl.col); C.applyFilter(); } }, { hf: false }); C.grid.draw(); renderTimelines(); }
export function renderTimelines() {
  if (!C) return;
  const layer = C.grid.chartLayer; layer.querySelectorAll('.x3-timeline').forEach((n) => n.remove());
  for (const tl of timelines()) {
    const per = periodsOf(tl);
    let anchor = null;
    const bar = h('div', { class: 'x3-tlbar' }, ...per.map((k) => h('button', { type: 'button', class: `x3-tlp${tl.from && k >= tl.from && k <= tl.to ? ' on' : ''}`, 'data-k': k, title: periodLabel(k, tl.level), onmousedown: (e) => { e.stopPropagation(); anchor = e.shiftKey && tl.from ? tl.from : k; }, onclick: (e) => { e.stopPropagation(); setTimeline(tl.id, anchor || k, k); } }, periodLabel(k, tl.level))));
    const levelSel = h('select', { class: 'x3-tllevel', 'aria-label': t('Nivel') }, ...LEVELS.map(([k, l]) => h('option', { value: k, selected: k === tl.level ? true : null }, t(l))));
    levelSel.addEventListener('change', () => setTimeline(tl.id, null, null, levelSel.value));
    levelSel.addEventListener('mousedown', (e) => e.stopPropagation());
    const range = tl.from ? (tl.from === tl.to ? periodLabel(tl.from, tl.level) : `${periodLabel(tl.from, tl.level)} – ${periodLabel(tl.to, tl.level)}`) : t('Todos los períodos');
    const box = h('div', { class: 'x3-timeline', 'data-timeline': tl.id },
      h('div', { class: 'sl-head' }, h('b', {}, tl.title), h('button', { class: 'sl-clear', title: t('Borrar filtro'), onclick: (e) => { e.stopPropagation(); setTimeline(tl.id, null); } }, '⨯'), h('button', { class: 'sl-del', title: t('Quitar escala de tiempo'), onclick: (e) => { e.stopPropagation(); removeTimeline(tl.id); } }, '🗑')),
      h('div', { class: 'x3-tlinfo' }, h('span', {}, range), levelSel), bar);
    box.addEventListener('mousedown', (e) => {
      if (e.target.closest('button, select')) return;
      const x0 = e.clientX, y0 = e.clientY, sx = tl.x, sy = tl.y;
      const move = (ev) => { tl.x = Math.max(0, sx + (ev.clientX - x0) / C.grid.zoom); tl.y = Math.max(0, sy + (ev.clientY - y0) / C.grid.zoom); positionTimelines(); };
      const up = () => { removeEventListener('mousemove', move); removeEventListener('mouseup', up); C.shell.markDirty(); };
      addEventListener('mousemove', move); addEventListener('mouseup', up);
    });
    layer.append(box);
    bar.querySelector('.on')?.scrollIntoView?.({ block: 'nearest', inline: 'center' });
  }
  positionTimelines();
}
let tlKey = '';
export function positionTimelines() {
  const g = C.grid; const list = timelines();
  const key = `${C.wb.sid}|${list.map((x) => x.id).join()}`;
  if (key !== tlKey || g.chartLayer.querySelectorAll('.x3-timeline').length !== list.length) { tlKey = key; if (list.length || g.chartLayer.querySelector('.x3-timeline')) { renderTimelines(); return; } }
  const p = g.prefix(); const { fr, fc, FW, FH } = g.frozen();
  for (const box of g.chartLayer.querySelectorAll('.x3-timeline')) {
    const tl = list.find((q) => q.id === box.dataset.timeline); if (!tl) continue;
    box.style.left = `${46 + FW + tl.x - p.cx[fc] - g.scrollX}px`; box.style.top = `${24 + FH + tl.y - p.ry[fr] - g.scrollY}px`;
  }
}

// ================================================================ Hoja de previsión
export async function forecastSheet(opts) {
  const g = pickRange();
  if (g.c2 - g.c1 < 1 || g.r2 - g.r1 < 3) { toast('Selecciona dos columnas: fechas (o períodos) y valores, con al menos 4 filas.', { error: true }); return null; }
  const head = typeof C.wb.value(g.r1, g.c1) === 'string' || typeof C.wb.value(g.r1, g.c1 + 1) === 'string';
  const d1 = g.r1 + (head ? 1 : 0);
  const src = C.wb.sheet; const xs = [], ys = [];
  for (let r = d1; r <= g.r2; r++) { const x = C.wb.value(r, g.c1), y = C.wb.value(r, g.c1 + 1); if (isNum(x) && isNum(y)) { xs.push(x); ys.push(y); } }
  if (xs.length < 4) { toast('Se necesitan al menos 4 pares de fecha y valor numéricos.', { error: true }); return null; }
  const step = (xs[xs.length - 1] - xs[0]) / (xs.length - 1) || 1;
  let o = opts;
  if (!o) {
    const v = await form('Crear hoja de previsión', [
      { name: 'periods', label: 'Períodos a pronosticar', type: 'number', value: Math.max(3, Math.round(xs.length / 3)), min: 1, max: 500 },
      { name: 'conf', label: 'Intervalo de confianza (%)', type: 'number', value: 95, min: 50, max: 99 },
      { name: 'season', label: 'Estacionalidad (0 = detectar automáticamente)', type: 'number', value: 0, min: 0, max: 100 },
      { name: 'chart', label: 'Gráfico', type: 'select', value: 'line', options: [['line', 'Líneas'], ['column', 'Columnas']] },
    ], 'Crear');
    if (!v) return null;
    o = { periods: Number(v.periods) || 6, conf: Number(v.conf) || 95, season: Number(v.season) || 0, chart: v.chart };
  }
  const wb = C.wb; let n = 1; while (wb.sheets.some((x) => x.name === `${t('Previsión')}${n}`)) n++;
  const s = wb.addSheet(`${t('Previsión')}${n}`);
  const fmtX = src.style(d1, g.c1)?.fmt; const fmtY = src.style(d1, g.c1 + 1)?.fmt;
  const N = xs.length; const last = N + 1; // fila (1-based) del último dato real
  const H = [head ? C.wb.display(g.r1, g.c1, src).text : t('Período'), head ? C.wb.display(g.r1, g.c1 + 1, src).text : t('Valores'), t('Previsión'), t('Límite de confianza inferior'), t('Límite de confianza superior')];
  const rows = [H];
  const vals = `$B$2:$B$${last}`, tml = `$A$2:$A$${last}`; const sea = o.season ? `,${o.season}` : ',1';
  xs.forEach((x, i) => rows.push([x, ys[i], i === N - 1 ? `=B${i + 2}` : null, i === N - 1 ? `=B${i + 2}` : null, i === N - 1 ? `=B${i + 2}` : null]));
  for (let k = 1; k <= o.periods; k++) {
    const r = N + 1 + k; // fila 1-based
    rows.push([`=A${r - 1}+${Math.round(step * 1e6) / 1e6}`, null, `=FORECAST.ETS(A${r},${vals},${tml}${sea})`, `=C${r}-FORECAST.ETS.CONFINT(A${r},${vals},${tml},${o.conf / 100}${sea})`, `=C${r}+FORECAST.ETS.CONFINT(A${r},${vals},${tml},${o.conf / 100}${sea})`]);
  }
  wb.hf.setSheetContent(s.id, rows);
  for (let c = 0; c < 5; c++) { wb.setStyle(0, c, { b: true, color: '#FFFFFF', bg: '#0E9C74', wrap: true }, s); s.colW.set(c, c === 0 ? 110 : 130); }
  for (let r = 1; r < rows.length; r++) { if (fmtX) wb.setStyle(r, 0, { fmt: fmtX }, s); for (let c = 1; c < 5; c++) wb.setStyle(r, c, { fmt: fmtY || '#,##0.00' }, s); }
  s.rowH.set(0, 34);
  X3(s).tables = [{ id: uid(), name: nextName(), r1: 0, c1: 0, r2: rows.length - 1, c2: 4, style: 'verde', ...DEF }];
  s.charts.push({ id: uid(), type: o.chart === 'column' ? 'column' : 'line', range: `A1:E${rows.length}`, title: tf('Previsión de {0}', H[1]), x: 5 * 130 + 140, y: 10, w: 560, h: 320, markers: false });
  wb.undoStack = []; wb.redoStack = []; wb.hf.clearUndoStack?.();
  C.switchSheet(wb.sheets.indexOf(s)); C.shell.markDirty(); C.refresh();
  toast(t('Hoja de previsión creada'));
  return s;
}

// ================================================================ Formulario de datos
export async function dataForm(script) {
  let g = pickRange();
  const tb = tableAt(C.grid.sel.r, C.grid.sel.c); if (tb) g = { r1: tb.r1, c1: tb.c1, r2: tb.r2 - (tb.total ? 1 : 0), c2: tb.c2 };
  if (g.r2 < g.r1 || C.wb.usedRange().empty) { toast('Selecciona una tabla con encabezados.', { error: true }); return null; }
  const s = C.wb.sheet; const heads = []; for (let c = g.c1; c <= g.c2; c++) heads.push(C.wb.display(g.r1, c).text || colName(c));
  let range = { ...g }; let i = Math.max(0, Math.min(C.grid.sel.r - g.r1 - 1, g.r2 - g.r1 - 1)); let isNew = g.r2 === g.r1;
  const inputs = heads.map((hd) => h('input', { 'aria-label': hd }));
  const pos = h('div', { class: 'x3-fpos' });
  const fields = h('div', { class: 'x3-form' }, ...heads.map((hd, k) => h('label', {}, h('span', {}, hd), inputs[k])));
  const dirty = () => inputs.some((x, k) => x.value !== x.dataset.orig);
  const load = () => {
    const n = range.r2 - range.r1;
    pos.textContent = isNew ? t('Registro nuevo') : tf('{0} de {1}', i + 1, n);
    heads.forEach((_, k) => { const c = range.c1 + k; const r = range.r1 + 1 + i; const formula = !isNew && C.wb.hf.doesCellHaveFormula({ sheet: s.id, row: r, col: c }); const v = isNew ? '' : C.wb.editText(r, c); inputs[k].value = formula ? C.wb.display(r, c).text : (v ?? ''); inputs[k].dataset.orig = inputs[k].value; inputs[k].disabled = formula; });
  };
  const save = () => {
    if (!dirty()) return;
    if (isNew) {
      if (inputs.every((x) => !x.value)) return;
      const r = range.r2 + 1;
      C.act(t('Formulario: nuevo registro'), () => { heads.forEach((_, k) => { if (!inputs[k].disabled) C.wb.setInput(r, range.c1 + k, inputs[k].value); C.wb.setStyle(r, range.c1 + k, { ...(s.style(range.r2, range.c1 + k) || {}) }); }); const t2 = tb && tables().find((x) => x.id === tb.id); if (t2 && !t2.total) { t2.r2 = r; paint(t2); } if (s.filter && s.filter.range.r1 === range.r1) s.filter.range.r2 = r; });
      range.r2 += 1; i = range.r2 - range.r1 - 1; isNew = false;
    } else {
      const r = range.r1 + 1 + i;
      C.act(t('Formulario'), () => heads.forEach((_, k) => { if (!inputs[k].disabled && inputs[k].value !== inputs[k].dataset.orig) C.wb.setInput(r, range.c1 + k, inputs[k].value); }));
    }
    C.refresh();
  };
  const go = (d) => { save(); const n = range.r2 - range.r1; if (isNew) { isNew = false; i = d < 0 ? n - 1 : n - 1; } else { i = Math.max(0, Math.min(n - 1, i + d)); } load(); };
  const actions = {
    prev: () => go(-1), next: () => go(1),
    new: () => { save(); isNew = true; load(); inputs[0].focus(); },
    del: () => {
      if (isNew) return;
      const r = range.r1 + 1 + i;
      C.act(t('Formulario: eliminar registro'), () => { C.wb.hf.removeRows(s.id, [r, 1]); C.wb.shiftMeta(s, 'row', r, -1); const t2 = tb && tables().find((x) => x.id === tb.id); if (t2) t2.r2 -= 1; if (s.filter && s.filter.range.r1 === range.r1) s.filter.range.r2 -= 1; });
      range.r2 -= 1; i = Math.max(0, Math.min(i, range.r2 - range.r1 - 1)); if (range.r2 === range.r1) isNew = true; C.grid.touchMeta?.(); C.grid.invalidate?.(); C.refresh(); load();
    },
    restore: () => load(),
  };
  const side = h('div', { class: 'x3-fside' }, pos, ...[['new', 'Nuevo'], ['del', 'Eliminar'], ['restore', 'Restaurar'], ['prev', 'Buscar anterior'], ['next', 'Buscar siguiente']].map(([k, l]) => h('button', { type: 'button', class: 'btn', 'data-k': k, onclick: () => actions[k]() }, t(l))));
  load();
  if (script) { for (const step of script) { if (step.set) Object.entries(step.set).forEach(([k, v]) => { inputs[heads.indexOf(k)].value = v; }); if (step.do) actions[step.do](); } save(); return { range, i }; }
  const done = await modal({ title: tf('Formulario: {0}', s.name), body: h('div', { class: 'x3-formwrap' }, fields, side), width: '560px', buttons: [{ label: 'Cerrar', value: true, primary: true }] });
  if (done) save();
  return { range, i };
}

// ================================================================ Vistas personalizadas
const views = () => { C.wb.x22 = C.wb.x22 || {}; return C.wb.x22.customViews || []; };
export function saveView(name, { print = true, filters = true } = {}) {
  const s = C.wb.sheet; const g = C.grid;
  const v = { name, sheet: s.name, sel: { ...g.range }, active: { r: g.sel.r, c: g.sel.c }, scroll: [g.scrollX, g.scrollY], zoom: Math.round(g.zoom * 100), colW: [...s.colW], rowH: [...s.rowH], hiddenRows: [...s.hiddenRows], hiddenCols: [...(s.x3?.hiddenCols || [])], freeze: { ...s.freeze }, view: { ...(s.x3?.view || {}) } };
  if (filters && s.filter) v.filter = { range: { ...s.filter.range }, hidden: [...s.filter.hidden].map(([k, x]) => [k, [...x]]) };
  if (print) { v.pageSetup = JSON.parse(JSON.stringify(s.pageSetup || {})); v.printArea = s.printArea || null; }
  C.act(t('Agregar vista'), () => { C.wb.x22 = { ...(C.wb.x22 || {}), customViews: [...views().filter((x) => x.name.toLowerCase() !== name.toLowerCase()), v] }; }, { hf: false });
  C.shell.markDirty();
  return v;
}
export function showView(name) {
  const v = views().find((x) => x.name === name); if (!v) return false;
  const i = C.wb.sheets.findIndex((x) => x.name === v.sheet); if (i < 0) { toast('La hoja de esta vista ya no existe.', { error: true }); return false; }
  if (i !== C.wb.active) C.switchSheet(i);
  const s = C.wb.sheet;
  C.act(t('Mostrar vista'), () => {
    s.colW = new Map(v.colW); s.rowH = new Map(v.rowH); s.hiddenRows = new Set(v.hiddenRows); X3(s).hiddenCols = [...v.hiddenCols]; s.freeze = { ...v.freeze }; X3(s).view = { ...v.view };
    if (v.filter) s.filter = { range: { ...v.filter.range }, hidden: new Map(v.filter.hidden.map(([k, x]) => [k, new Set(x)])) };
    if (v.pageSetup) { s.pageSetup = JSON.parse(JSON.stringify(v.pageSetup)); s.printArea = v.printArea; }
  }, { hf: false });
  C.zoom?.set?.(v.zoom || 100);
  C.grid.touchMeta?.(); C.grid.invalidate?.(); C.grid.updateSpacer?.();
  C.grid.selectRange(v.sel); C.grid.scrollX = v.scroll[0]; C.grid.scrollY = v.scroll[1]; C.grid.syncScroll?.(); C.grid.draw(); C.refresh();
  return true;
}
export function deleteView(name) { C.act(t('Eliminar vista'), () => { C.wb.x22 = { ...(C.wb.x22 || {}), customViews: views().filter((x) => x.name !== name) }; }, { hf: false }); }
export async function customViewsDialog() {
  const list = h('select', { size: 8, class: 'x3-views' });
  const fill = () => { list.replaceChildren(...views().map((v) => h('option', { value: v.name }, `${v.name} — ${v.sheet}`))); list.selectedIndex = 0; };
  fill();
  let close = null;
  const add = async () => {
    const f = await form('Agregar vista', [{ name: 'n', label: 'Nombre', value: '' }, { name: 'p', label: 'Incluir configuración de impresión', type: 'checkbox', value: true }, { name: 'f', label: 'Incluir filas y columnas ocultas y filtros', type: 'checkbox', value: true }], 'Aceptar');
    if (f && f.n.trim()) { saveView(f.n.trim(), { print: f.p !== false, filters: f.f !== false }); fill(); }
  };
  const body = h('div', { class: 'x3-viewsbox' }, h('label', { class: 'rv-lbl' }, t('Vistas:')), list,
    h('div', { class: 'x1-row' }, h('button', { type: 'button', class: 'btn primary', onclick: () => { if (list.value) { close?.(false); showView(list.value); } } }, t('Mostrar')), h('button', { type: 'button', class: 'btn', onclick: add }, t('Agregar…')), h('button', { type: 'button', class: 'btn', onclick: () => { if (list.value) { deleteView(list.value); fill(); } } }, t('Eliminar'))));
  list.addEventListener('dblclick', () => { if (list.value) { close?.(false); showView(list.value); } });
  await modal({ title: 'Vistas personalizadas', body, width: '440px', buttons: [{ label: 'Cerrar', value: false }], onOpen: (_c, cl) => { close = cl; } });
}
export { formatValue, addr, field, sel, chk };
