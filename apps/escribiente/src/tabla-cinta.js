// Escribiente — pestañas contextuales «Diseño de tabla» y «Disposición de tabla», como en Word:
// opciones de estilo (encabezado, totales, bandas, primera y última columna), galería de estilos de tabla,
// sombreado, pluma de bordes (estilo, grosor y color), menú Bordes, Copiar borde y Muestreo de bordes,
// líneas de división, Dibujar tabla y Borrador, eliminar celdas, Autoajustar, alto y ancho de celda,
// alineación de celda en 9 posiciones, dirección del texto, márgenes de celda y repetir filas de encabezado. GPL-3.0
import { h, toast, form, dropdown, closeDropdown, icon, esc, t } from '../../shared/office.js';
import * as TB from './tablas.js';

let C = null; // { editor, shell, restoreSelection, saveSelection, schedulePaginate }
export function init(ctx) {
  C = ctx;
  C.editor.addEventListener('mousedown', onMouseDown, true);
  C.editor.addEventListener('mousemove', onHover);
  addEventListener('keydown', (e) => { if (e.key === 'Escape' && mode) setMode(null); });
  if (localStorage.getItem('escribiente.tgridlines') === '1') C.editor.classList.add('tgridlines');
}
const PX_CM = 2.54 / 96;
const r2 = (n) => Math.round(n * 100) / 100;
const cellsOrCur = () => (TB.selCells().length ? TB.selCells() : [TB.curCell()].filter(Boolean));
const need = () => { const tb = TB.tableOfSel(); if (!tb) toast('Coloca el cursor dentro de una tabla.'); return tb; };

// ================================================================ Diseño de tabla
// ---------------------------------------------------------------- opciones de estilo de tabla (casillas)
export const OPT_LABELS = [['header', 'Fila de encabezado'], ['total', 'Fila de totales'], ['banded', 'Filas con bandas'], ['firstCol', 'Primera columna'], ['lastCol', 'Última columna'], ['bandedCols', 'Columnas con bandas']];
const optEls = new Map();
export function optCheck(key, label) {
  return {
    render: () => {
      const inp = h('input', { type: 'checkbox', tabindex: -1 });
      const l = h('label', { class: 'rck', 'data-opt': key, title: t(label) }, inp, h('span', {}, t(label)));
      l.addEventListener('mousedown', (e) => e.preventDefault());
      inp.addEventListener('change', () => { TB.setTableOpt(key, inp.checked); renderGallery(); sync(); });
      optEls.set(key, inp);
      return l;
    },
  };
}
// ---------------------------------------------------------------- galería de estilos
const QUICK = ['tgrid', 'plain1', 'grid1-azul', 'grid4-azul', 'grid4-turquesa', 'grid5-azul', 'list4-naranja'];
let galEl = null;
const curOpts = () => { const tb = TB.tableOfSel(); return tb ? TB.tableOpts(tb) : undefined; };
function thumbBtn(key, cur) {
  const b = h('button', { class: `tgi${cur === key ? ' on' : ''}`, title: t(TB.styleLabel(key)), 'aria-label': t(TB.styleLabel(key)), 'data-tstyle': key, html: TB.styleThumb(key, curOpts()) });
  b.addEventListener('mousedown', (e) => e.preventDefault());
  b.addEventListener('click', () => { closeDropdown(); const tb = need(); if (tb) { TB.applyTableStyle(key, tb); renderGallery(); sync(); } });
  return b;
}
function renderGallery(force = false) {
  if (!galEl || (!force && !galEl.isConnected)) return;
  const cur = TB.tableOfSel()?.dataset.tstyle;
  // el estilo actual siempre se ve en la cinta
  const keys = cur && !QUICK.includes(cur) && TB.isKnownStyle(cur) ? [cur, ...QUICK.slice(0, -1)] : QUICK;
  galEl.querySelector('.tgal-strip').replaceChildren(...keys.map((k) => thumbBtn(k, cur)));
}
export const styleGallery = {
  render: () => {
    galEl = h('div', { class: 'tgal' }, h('div', { class: 'tgal-strip' }));
    const more = h('button', { class: 'tgal-more', title: t('Más estilos de tabla'), 'aria-label': t('Más estilos de tabla'), html: icon('chevronDown', 14) });
    more.addEventListener('mousedown', (e) => e.preventDefault());
    more.addEventListener('click', () => allStyles(more));
    galEl.append(more); renderGallery(true);
    return galEl;
  },
};
function allStyles(anchor) {
  const cur = TB.tableOfSel()?.dataset.tstyle;
  const box = h('div', { class: 'tgal-all' });
  for (const g of TB.STYLE_GROUPS) box.append(h('div', { class: 'hdr' }, t(g.label)), h('div', { class: 'tgal-grid' }, ...g.items.map((x) => thumbBtn(x.key, cur))));
  box.append(h('hr'), h('button', { class: 'mi', onclick: () => { closeDropdown(); const tb = need(); if (tb) { TB.clearTableStyle(tb); renderGallery(); sync(); } }, html: `${icon('clear', 18)}<span>${esc(t('Borrar'))}</span>` }));
  dropdown(anchor, box);
}

// ---------------------------------------------------------------- pluma de bordes
export const pen = { style: 'solid', width: 0.5, color: '#000000' };
export const PEN_STYLES = [['solid', 'Sencillo sólido'], ['dotted', 'Punteado'], ['dashed', 'Discontinuo'], ['double', 'Doble'], ['none', 'Sin borde']];
export const PEN_WIDTHS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];
export const ptLabel = (w) => `${{ 0.25: '¼', 0.5: '½', 0.75: '¾', 1.5: '1½', 2.25: '2¼', 4.5: '4½' }[w] || w} pto`;
const penCss = () => (pen.style === 'none' ? '0px none transparent' : `${pen.width}pt ${pen.style} ${pen.color}`);
let penStyleSel = null; let penWidthSel = null;
export const penStyleSelect = {
  render: () => {
    penStyleSel = h('select', { class: 'rsel', title: t('Estilo de línea'), 'aria-label': t('Estilo de línea'), style: { width: '130px' } }, ...PEN_STYLES.map(([v, l]) => h('option', { value: v }, t(l))));
    penStyleSel.value = pen.style; penStyleSel.addEventListener('mousedown', () => C.saveSelection());
    penStyleSel.addEventListener('change', () => { setPen({ style: penStyleSel.value }); });
    return penStyleSel;
  },
};
export const penWidthSelect = {
  render: () => {
    penWidthSel = h('select', { class: 'rsel', title: t('Grosor de la pluma'), 'aria-label': t('Grosor de la pluma'), style: { width: '130px' } }, ...PEN_WIDTHS.map((w) => h('option', { value: String(w) }, ptLabel(w))));
    penWidthSel.value = String(pen.width); penWidthSel.addEventListener('mousedown', () => C.saveSelection());
    penWidthSel.addEventListener('change', () => { setPen({ width: Number(penWidthSel.value) }); });
    return penWidthSel;
  },
};
// como en Word, cambiar la pluma activa Copiar borde
export function setPen(p, { paint = true } = {}) {
  Object.assign(pen, p);
  if (penStyleSel) penStyleSel.value = pen.style; if (penWidthSel) penWidthSel.value = String(pen.width);
  const pc = C.shell.ribbon.controls.get('penColor'); if (pc) pc.style.setProperty('--c', pen.color);
  if (paint && TB.tableOfSel()) setMode('paint');
}
const ACC = { '#000000': 'Negro', '#4472C4': 'Azul', '#ED7D31': 'Naranja', '#A5A5A5': 'Gris', '#2E9A8C': 'Verde azulado', '#70AD47': 'Verde' };
const BORDER_THEMES = [['solid', 0.5, '#000000'], ['solid', 0.5, '#4472C4'], ['solid', 1.5, '#000000'], ['solid', 2.25, '#4472C4'], ['double', 1.5, '#000000'], ['double', 2.25, '#ED7D31'], ['dotted', 1, '#000000'], ['dashed', 1, '#000000'], ['solid', 0.5, '#A5A5A5'], ['solid', 3, '#2E9A8C'], ['solid', 1, '#70AD47']];
export function borderStylesMenu() {
  return [{ header: 'Bordes de tema' }, ...BORDER_THEMES.map(([s, w, c]) => ({
    label: `${t(PEN_STYLES.find((x) => x[0] === s)[1])}, ${ptLabel(w)}, ${t(ACC[c] || c)}`,
    style: { borderBottom: `${Math.max(2, w * 1.4)}px ${s} ${c}` },
    run: () => setPen({ style: s, width: w, color: c }),
  })), '-', { label: 'Muestreo de bordes', icon: 'eyedropper', run: () => { if (need()) setMode('sample'); } }];
}
// ---------------------------------------------------------------- menú Bordes
export const BORDER_KINDS = [['bottom', 'Borde inferior'], ['top', 'Borde superior'], ['left', 'Borde izquierdo'], ['right', 'Borde derecho'], '-', ['none', 'Sin borde'], ['all', 'Todos los bordes'], ['outer', 'Bordes externos'], ['inner', 'Bordes internos'], '-', ['insideH', 'Borde interno horizontal'], ['insideV', 'Borde interno vertical']];
export let lastBorder = 'all';
export function bordersMenu() {
  return [...BORDER_KINDS.map((k) => (k === '-' ? '-' : { label: k[1], run: () => applyBorder(k[0]) })), '-',
    { label: 'Ver cuadrícula', icon: C.editor.classList.contains('tgridlines') ? 'check' : 'borders', run: toggleGridlines },
    { label: 'Bordes y sombreado…', icon: 'dialogLauncher', run: () => TB.propertiesDialog(4) }];
}
// aplica la pluma actual a los lados elegidos de las celdas seleccionadas (o de la celda actual)
export function applyBorder(kind = lastBorder, cells = cellsOrCur()) {
  if (!cells.length) { need(); return; }
  lastBorder = kind;
  const table = cells[0].closest('table'); const G = TB.grid(table); const list = cells.map((td) => G.at(td)).filter(Boolean);
  const r0 = Math.min(...list.map((x) => x.r)), r1 = Math.max(...list.map((x) => x.r + x.rs - 1)), c0 = Math.min(...list.map((x) => x.c)), c1 = Math.max(...list.map((x) => x.c + x.cs - 1));
  const line = kind === 'none' ? '0px none transparent' : penCss();
  const inSel = new Set(list);
  for (const x of list) {
    const edge = { top: x.r === r0, bottom: x.r + x.rs - 1 === r1, left: x.c === c0, right: x.c + x.cs - 1 === c1 };
    for (const s of ['top', 'bottom', 'left', 'right']) {
      const horiz = s === 'top' || s === 'bottom';
      const on = kind === 'none' || kind === 'all' || kind === s && edge[s] || (kind === 'outer' && edge[s]) || (kind === 'inner' && !edge[s]) || (kind === 'insideH' && horiz && !edge[s]) || (kind === 'insideV' && !horiz && !edge[s]);
      if (!on) continue;
      x.td.style.setProperty(`border-${s}`, line);
      // la celda vecina comparte el borde: se pone igual para que no gane el de ella
      if (edge[s]) for (const nb of neighbors(G, x, s)) if (!inSel.has(nb)) nb.td.style.setProperty(`border-${OPP[s]}`, line);
    }
  }
  TB.dirty();
}
const OPP = { top: 'bottom', bottom: 'top', left: 'right', right: 'left' };
function neighbors(G, x, side) {
  const out = new Set();
  if (side === 'top' && x.r > 0) for (let c = x.c; c < x.c + x.cs; c++) out.add(G.m[x.r - 1][c]);
  if (side === 'bottom') for (let c = x.c; c < x.c + x.cs; c++) out.add(G.m[x.r + x.rs]?.[c]);
  if (side === 'left' && x.c > 0) for (let r = x.r; r < x.r + x.rs; r++) out.add(G.m[r][x.c - 1]);
  if (side === 'right') for (let r = x.r; r < x.r + x.rs; r++) out.add(G.m[r]?.[x.c + x.cs]);
  out.delete(undefined); out.delete(x); return [...out];
}
export function toggleGridlines(on) {
  const v = C.editor.classList.toggle('tgridlines', typeof on === 'boolean' ? on : undefined);
  localStorage.setItem('escribiente.tgridlines', v ? '1' : '0');
  C.shell.ribbon.setOn('tblGridlines', v);
  return v;
}

// ---------------------------------------------------------------- modos con el ratón: Copiar borde, Muestreo, Dibujar tabla, Borrador
export let mode = null; // 'paint' | 'sample' | 'draw' | 'erase'
const MODE_CMD = { paint: 'borderPainter', draw: 'drawTable', erase: 'eraser' };
export function setMode(m) {
  mode = mode === m ? null : m;
  C.editor.querySelectorAll('.terase').forEach((x) => x.classList.remove('terase', 'top', 'bottom', 'left', 'right'));
  C.editor.classList.toggle('tmode-paint', mode === 'paint' || mode === 'sample');
  C.editor.classList.toggle('tmode-draw', mode === 'draw');
  C.editor.classList.toggle('tmode-erase', mode === 'erase');
  for (const [k, cmd] of Object.entries(MODE_CMD)) C.shell.ribbon.setOn(cmd, mode === k);
  if (mode === 'sample') toast('Haz clic en un borde de la tabla para tomar su estilo.');
  if (mode === 'draw') toast('Arrastra dentro de una celda para dividirla, o fuera de las tablas para dibujar una nueva. Esc para terminar.');
  return mode;
}
// lado de la celda más cercano al punto, si está a menos de «max» píxeles
function edgeNear(td, x, y, max = Infinity) {
  const r = td.getBoundingClientRect();
  const d = { top: Math.abs(y - r.top), bottom: Math.abs(r.bottom - y), left: Math.abs(x - r.left), right: Math.abs(r.right - x) };
  const side = Object.keys(d).sort((a, b) => d[a] - d[b])[0];
  return d[side] <= max ? side : null;
}
function onHover(e) {
  if (mode !== 'erase') return;
  const td = e.target.closest?.('td,th');
  C.editor.querySelectorAll('.terase').forEach((x) => x.classList.remove('terase', 'top', 'bottom', 'left', 'right'));
  if (!td) return; const s = edgeNear(td, e.clientX, e.clientY, 10); if (s) td.classList.add('terase', s);
}
function onMouseDown(e) {
  if (!mode || e.button !== 0) return;
  const td = e.target.closest?.('td,th');
  if (mode === 'draw') { e.preventDefault(); e.stopPropagation(); drawStart(e, td); return; }
  if (!td || !C.editor.contains(td)) { if (mode !== 'draw') setMode(null); return; }
  e.preventDefault(); e.stopPropagation();
  const side = edgeNear(td, e.clientX, e.clientY, mode === 'erase' ? 10 : Infinity);
  if (mode === 'paint') paintEdge(td, side);
  else if (mode === 'sample') { sampleEdge(td, side); }
  else if (mode === 'erase' && side) eraseEdge(td, side);
}
export function paintEdge(td, side) {
  const G = TB.grid(td.closest('table')); const x = G.at(td); const line = penCss();
  td.style.setProperty(`border-${side}`, line);
  for (const nb of neighbors(G, x, side)) nb.td.style.setProperty(`border-${OPP[side]}`, line);
  TB.dirty();
}
export function sampleEdge(td, side) {
  const cs = getComputedStyle(td); const S = side[0].toUpperCase() + side.slice(1);
  const st = cs[`border${S}Style`]; const w = parseFloat(cs[`border${S}Width`]) * 0.75;
  const toHex = (c) => { const m = /rgba?\(([^)]+)\)/.exec(c); if (!m) return '#000000'; return `#${m[1].split(',').slice(0, 3).map((n) => Math.round(parseFloat(n)).toString(16).padStart(2, '0')).join('').toUpperCase()}`; };
  const width = PEN_WIDTHS.reduce((a, b) => (Math.abs(b - w) < Math.abs(a - w) ? b : a), 0.5);
  setPen({ style: !st || st === 'none' || st === 'hidden' ? 'none' : PEN_STYLES.some((p) => p[0] === st) ? st : 'solid', width, color: toHex(cs[`border${S}Color`]) }, { paint: false });
  mode = null; setMode('paint');
}
// Borrador: en un borde interior junta las dos celdas; en el contorno quita el borde
export function eraseEdge(td, side) {
  const table = td.closest('table'); const G = TB.grid(table); const x = G.at(td);
  const nb = neighbors(G, x, side);
  const fits = nb.length === 1 && ((side === 'left' || side === 'right') ? nb[0].r === x.r && nb[0].rs === x.rs : nb[0].c === x.c && nb[0].cs === x.cs);
  if (fits) { TB.clearSel(); td.classList.add('csel'); nb[0].td.classList.add('csel'); TB.mergeCells(); return; }
  if (nb.length) { toast('Para borrar esa línea, las dos celdas deben tener el mismo alto (o ancho).'); return; }
  td.style.setProperty(`border-${side}`, '0px none transparent'); TB.dirty();
}
// Dibujar tabla: arrastrar dentro de una celda la divide; fuera de las tablas crea una tabla nueva
let ghost = null;
function drawStart(e, td) {
  const x0 = e.clientX, y0 = e.clientY;
  ghost = h('div', { class: 'tdraw-ghost' }); document.body.append(ghost);
  const move = (ev) => {
    const dx = ev.clientX - x0, dy = ev.clientY - y0;
    if (td) { if (Math.abs(dx) > Math.abs(dy)) Object.assign(ghost.style, { left: `${Math.min(x0, ev.clientX)}px`, top: `${y0}px`, width: `${Math.abs(dx)}px`, height: '0px' }); else Object.assign(ghost.style, { left: `${x0}px`, top: `${Math.min(y0, ev.clientY)}px`, width: '0px', height: `${Math.abs(dy)}px` }); }
    else Object.assign(ghost.style, { left: `${Math.min(x0, ev.clientX)}px`, top: `${Math.min(y0, ev.clientY)}px`, width: `${Math.abs(dx)}px`, height: `${Math.abs(dy)}px` });
  };
  const up = (ev) => {
    removeEventListener('mousemove', move); removeEventListener('mouseup', up); ghost?.remove(); ghost = null;
    drawEnd(td, x0, y0, ev.clientX, ev.clientY);
  };
  addEventListener('mousemove', move); addEventListener('mouseup', up);
}
export function drawEnd(td, x0, y0, x1, y1) {
  const dx = x1 - x0, dy = y1 - y0;
  if (td && C.editor.contains(td)) {
    if (Math.max(Math.abs(dx), Math.abs(dy)) < 8) { paintEdge(td, edgeNear(td, x1, y1)); return; }
    TB.splitCell(td, 2, Math.abs(dx) > Math.abs(dy) ? 'h' : 'v'); return;
  }
  if (Math.abs(dx) < 20 || Math.abs(dy) < 10) return;
  // bloque donde empezó el trazo: la tabla nueva va después de él
  const pos = document.caretRangeFromPoint?.(x0, y0); let b = pos?.startContainer; if (b?.nodeType === 3) b = b.parentElement;
  while (b && b.parentElement !== C.editor && b !== C.editor) b = b.parentElement;
  if (!b || b === C.editor || b.closest?.('table')) b = C.editor.lastElementChild;
  const zoom = C.editor.getBoundingClientRect().width / (C.editor.offsetWidth || 1) || 1;
  const table = h('table', { style: { width: `${r2((Math.abs(dx) / zoom) * 0.75)}pt` } }); const tb = h('tbody'); table.append(tb);
  const tr = h('tr', { style: { height: `${r2((Math.abs(dy) / zoom) * 0.75)}pt` } }); const cell = TB.mkCell('td'); cell.style.border = penCss(); tr.append(cell); tb.append(tr);
  b.after(table); if (!table.nextElementSibling) { const p = h('p'); p.innerHTML = '<br>'; table.after(p); }
  TB.placeCaret(cell); TB.dirty();
}

// ================================================================ Disposición de tabla
export const selectMenu = () => [
  { label: 'Seleccionar celda', icon: 'rect', run: () => TB.selectWhole('cell') }, { label: 'Seleccionar columna', icon: 'colAdd', run: () => TB.selectWhole('col') },
  { label: 'Seleccionar fila', icon: 'rowAdd', run: () => TB.selectWhole('row') }, { label: 'Seleccionar tabla', icon: 'table', run: () => TB.selectWhole('table') },
];
export const deleteMenu = () => [
  { label: 'Eliminar celdas…', icon: 'trash', run: deleteCellsDialog }, { label: 'Eliminar columnas', icon: 'colDel', run: () => TB.deleteCols() },
  { label: 'Eliminar filas', icon: 'rowDel', run: () => TB.deleteRows() }, { label: 'Eliminar tabla', icon: 'trash', run: () => TB.deleteTable() },
];
export async function deleteCellsDialog() {
  const cells = cellsOrCur(); if (!cells.length) { need(); return; }
  const v = await form('Eliminar celdas', [{ name: 'how', label: 'Al eliminar', type: 'select', value: 'left', options: [['left', t('Desplazar las celdas hacia la izquierda')], ['up', t('Desplazar las celdas hacia arriba')], ['row', t('Eliminar toda la fila')], ['col', t('Eliminar toda la columna')]] }], 'Aceptar');
  if (v) deleteCells(v.how, cells);
}
export function deleteCells(how, cells = cellsOrCur()) {
  if (!cells.length) return;
  if (how === 'row') return TB.deleteRows();
  if (how === 'col') return TB.deleteCols();
  const table = cells[0].closest('table'); const G = TB.grid(table);
  if (cells.some((td) => td.colSpan > 1 || td.rowSpan > 1)) { toast('Las celdas combinadas no se pueden desplazar. Divídelas primero.', { error: true }); return; }
  if (how === 'left') {
    for (const td of cells) { const tr = td.parentElement; const last = [...tr.children].at(-1); tr.append(TB.mkCell(last.tagName.toLowerCase(), last)); td.remove(); }
  } else {
    const xs = cells.map((td) => G.at(td)).sort((a, b) => b.r - a.r);
    for (const x of xs) {
      const col = []; for (let r = x.r; r < G.rows.length; r++) { const o = G.m[r][x.c]; if (!o || o.cs > 1 || o.rs > 1) { toast('La columna tiene celdas combinadas.', { error: true }); return; } col.push(o.td); }
      for (let k = 0; k < col.length - 1; k++) col[k].innerHTML = col[k + 1].innerHTML;
      col.at(-1).innerHTML = '<br>';
    }
  }
  TB.clearSel(); TB.dirty();
}
export const autofitMenu = () => [
  { label: 'Autoajustar al contenido', icon: 'fitWidth', run: () => autofit('content') },
  { label: 'Autoajustar a la ventana', icon: 'columns', run: () => autofit('window') },
  { label: 'Ancho de columna fijo', icon: 'table', run: () => autofit('fixed') },
];
export function autofit(kind, table = TB.tableOfSel()) {
  if (!table) { need(); return; }
  if (kind === 'content') { TB.optimalWidth(); table.dataset.autofit = 'content'; return; }
  if (kind === 'window') { TB.ensureCols(table); table.style.width = '100%'; table.style.marginLeft = ''; table.style.marginRight = ''; table.dataset.autofit = 'window'; TB.dirty(); return; }
  TB.ensureCols(table); table.style.width = `${r2(table.offsetWidth * 0.75)}pt`; table.dataset.autofit = 'fixed'; TB.dirty();
}
// ---------------------------------------------------------------- alto y ancho de celda
let hIn = null; let wIn = null;
const sizeInput = (kind) => ({
  render: () => {
    const inp = h('input', { type: 'number', step: '0.1', min: '0', max: '50', class: 'tsz', 'aria-label': t(kind === 'h' ? 'Alto' : 'Ancho') });
    const wrap = h('label', { class: 'tszw', title: t(kind === 'h' ? 'Alto de la fila' : 'Ancho de la columna') }, h('span', { class: 'l' }, `${t(kind === 'h' ? 'Alto' : 'Ancho')}:`), inp, h('span', { class: 'u' }, 'cm'));
    inp.addEventListener('mousedown', () => C.saveSelection());
    inp.addEventListener('focus', () => C.saveSelection());
    inp.addEventListener('change', () => { C.restoreSelection(); if (kind === 'h') setRowHeight(Number(inp.value)); else setColWidth(Number(inp.value)); syncSizes(); });
    inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); inp.dispatchEvent(new Event('change')); C.restoreSelection(); } });
    if (kind === 'h') hIn = inp; else wIn = inp;
    return wrap;
  },
});
export const heightInput = sizeInput('h'); export const widthInput = sizeInput('w');
export function setRowHeight(cm, cells = cellsOrCur()) {
  if (!cells.length) { need(); return; }
  for (const tr of new Set(cells.map((td) => td.parentElement))) tr.style.height = cm > 0 ? `${r2((cm / PX_CM) * 0.75)}pt` : '';
  TB.dirty();
}
export function setColWidth(cm, cells = cellsOrCur()) {
  if (!cells.length || !(cm > 0)) { if (!cells.length) need(); return; }
  const table = cells[0].closest('table'); const G = TB.grid(table);
  const { cg } = TB.ensureCols(table);
  const px = [...cg.children].map((c, i) => { const one = G.cells.find((x) => x.c === i && x.cs === 1); return one ? one.td.offsetWidth : table.offsetWidth / G.cols; });
  const cols = new Set(); for (const td of cells) { const x = G.at(td); for (let c = x.c; c < x.c + x.cs; c++) cols.add(c); }
  for (const c of cols) px[c] = cm / PX_CM;
  const sum = px.reduce((a, b) => a + b, 0);
  [...cg.children].forEach((col, i) => { col.style.width = `${r2((px[i] / sum) * 100)}%`; });
  table.style.width = `${r2(sum * 0.75)}pt`; table.dataset.autofit = 'fixed';
  TB.dirty();
}
function syncSizes() {
  const td = TB.selCells()[0] || TB.curCell();
  if (hIn && document.activeElement !== hIn) hIn.value = td ? r2(td.parentElement.offsetHeight * PX_CM) : '';
  if (wIn && document.activeElement !== wIn) wIn.value = td ? r2(td.offsetWidth * PX_CM) : '';
}
// ---------------------------------------------------------------- alineación (9 posiciones)
const ALIGNS = [['top', 'left', 'Alinear arriba a la izquierda'], ['top', 'center', 'Alinear arriba en el centro'], ['top', 'right', 'Alinear arriba a la derecha'], ['middle', 'left', 'Alinear al centro a la izquierda'], ['middle', 'center', 'Centrar horizontal y verticalmente'], ['middle', 'right', 'Alinear al centro a la derecha'], ['bottom', 'left', 'Alinear abajo a la izquierda'], ['bottom', 'center', 'Alinear abajo en el centro'], ['bottom', 'right', 'Alinear abajo a la derecha']];
const alignIcon = (v, a) => { const y = { top: 5, middle: 10, bottom: 15 }[v]; const x0 = { left: 4, center: 7, right: 10 }[a]; return `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.4"><rect x="2.5" y="2.5" width="19" height="19" rx="1" opacity=".35"/><path d="M${x0} ${y}h10 M${x0 + (a === 'right' ? 4 : a === 'center' ? 2 : 0)} ${y + 3}h${a === 'left' ? 7 : 6}" stroke-width="1.8"/></svg>`; };
let alignBtns = [];
export const alignGrid = {
  render: () => {
    alignBtns = ALIGNS.map(([v, a, l]) => {
      const b = h('button', { class: 'rb sm talign', title: t(l), 'aria-label': t(l), 'data-va': v, 'data-ha': a, html: alignIcon(v, a) });
      b.addEventListener('mousedown', (e) => e.preventDefault());
      b.addEventListener('click', () => { cellAlign(v, a); syncAlign(); });
      return b;
    });
    return h('div', { class: 'talign-grid' }, ...alignBtns);
  },
};
export function cellAlign(v, a, cells = cellsOrCur()) {
  if (!cells.length) { need(); return; }
  for (const td of cells) {
    td.style.verticalAlign = v; td.style.textAlign = a;
    td.querySelectorAll(':scope > p, :scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > h5, :scope > h6').forEach((p) => { p.style.textAlign = a; });
  }
  TB.dirty();
}
function syncAlign() {
  const td = TB.selCells()[0] || TB.curCell(); if (!td) return;
  const cs = getComputedStyle(td); const blk = td.querySelector(':scope > p'); const ta = getComputedStyle(blk || td).textAlign;
  const v = cs.verticalAlign === 'middle' ? 'middle' : cs.verticalAlign === 'bottom' ? 'bottom' : 'top'; const a = /center/.test(ta) ? 'center' : /right|end/.test(ta) ? 'right' : 'left';
  alignBtns.forEach((b) => b.classList.toggle('on', b.dataset.va === v && b.dataset.ha === a));
}
// ---------------------------------------------------------------- dirección del texto
export const TEXT_DIRS = ['', 'tbRl', 'btLr'];
export function cycleTextDir(cells = cellsOrCur()) {
  if (!cells.length) { need(); return; }
  const next = TEXT_DIRS[(TEXT_DIRS.indexOf(cells[0].dataset.tdir || '') + 1) % 3];
  setTextDir(next, cells);
}
export function setTextDir(dir, cells = cellsOrCur()) {
  for (const td of cells) {
    if (dir) {
      td.dataset.tdir = dir; td.style.writingMode = 'vertical-rl';
      // el texto girado de abajo hacia arriba necesita estar en párrafos
      if (dir === 'btLr' && [...td.childNodes].some((n) => n.nodeType === 3 || (n.nodeType === 1 && !/^(P|H[1-6]|UL|OL|TABLE|DIV|BLOCKQUOTE)$/.test(n.tagName)))) { const p = document.createElement('p'); while (td.firstChild) p.append(td.firstChild); td.append(p); }
    } else { delete td.dataset.tdir; td.style.writingMode = ''; }
  }
  TB.dirty();
}
// ---------------------------------------------------------------- márgenes de celda (Opciones de tabla)
export async function cellMarginsDialog() {
  const table = need(); if (!table) return;
  const td = table.querySelector('td,th'); const cs = getComputedStyle(td); const cm = (px) => r2(parseFloat(px) * PX_CM);
  const sp = table.style.borderCollapse === 'separate' ? r2(parseFloat(table.style.borderSpacing) * PX_CM) : 0;
  const v = await form('Opciones de tabla', [
    { type: 'note', label: t('Márgenes de celda predeterminados') },
    { name: 'mt', label: 'Superior (cm)', type: 'number', value: cm(cs.paddingTop), min: 0, max: 5, step: 0.05 },
    { name: 'mb', label: 'Inferior (cm)', type: 'number', value: cm(cs.paddingBottom), min: 0, max: 5, step: 0.05 },
    { name: 'ml', label: 'Izquierdo (cm)', type: 'number', value: cm(cs.paddingLeft), min: 0, max: 5, step: 0.05 },
    { name: 'mr', label: 'Derecho (cm)', type: 'number', value: cm(cs.paddingRight), min: 0, max: 5, step: 0.05 },
    { name: 'spOn', label: 'Permitir espaciado entre celdas', type: 'checkbox', value: sp > 0 },
    { name: 'sp', label: 'Espaciado (cm)', type: 'number', value: sp || 0.05, min: 0, max: 2, step: 0.01 },
    { name: 'auto', label: 'Ajustar automáticamente el tamaño al contenido', type: 'checkbox', value: table.dataset.autofit === 'content' },
  ], 'Aceptar');
  if (!v) return;
  setCellMargins(table, v);
}
export function setCellMargins(table, { mt, mb, ml, mr, spOn = false, sp = 0, auto = false }) {
  const pt = (c) => `${r2(((Number(c) || 0) / PX_CM) * 0.75)}pt`;
  for (const x of TB.grid(table).cells) x.td.style.padding = `${pt(mt)} ${pt(mr)} ${pt(mb)} ${pt(ml)}`;
  if (spOn && sp > 0) { table.style.borderCollapse = 'separate'; table.style.borderSpacing = pt(sp); } else { table.style.borderCollapse = ''; table.style.borderSpacing = ''; }
  if (auto) autofit('content', table); else if (table.dataset.autofit === 'content') delete table.dataset.autofit;
  TB.dirty();
}
// ---------------------------------------------------------------- repetir filas de encabezado
const isHeadRow = (tr) => tr && [...tr.children].length && [...tr.children].every((c) => c.tagName === 'TH');
export function headerRepeatOn(table = TB.tableOfSel()) { return !!table && isHeadRow(TB.rowsOf(table)[0]) && table.dataset.norepeat !== '1'; }
// como en Word: marca como encabezado desde la primera fila hasta la fila actual
export function toggleRepeatHeader(table = TB.tableOfSel()) {
  if (!table) { need(); return; }
  const rows = TB.rowsOf(table);
  if (headerRepeatOn(table)) { rows.forEach((tr) => setRowTag(tr, false)); }
  else {
    const td = TB.selCells().at(-1) || TB.curCell(); const upto = td ? Math.max(0, rows.indexOf(td.parentElement)) : 0;
    rows.forEach((tr, i) => setRowTag(tr, i <= upto));
    delete table.dataset.norepeat;
  }
  TB.restyle(table); TB.dirty(); sync();
}
function setRowTag(tr, th) {
  [...tr.children].forEach((c) => { if ((c.tagName === 'TH') === th) return; const n = document.createElement(th ? 'th' : 'td'); for (const at of c.attributes) n.setAttribute(at.name, at.value); n.innerHTML = c.innerHTML; c.replaceWith(n); });
}

// ================================================================ estado de la cinta
export function sync() {
  const tb = TB.tableOfSel(); if (!tb) return;
  const o = TB.tableOpts(tb); const styled = !!tb.dataset.tstyle;
  for (const [k, inp] of optEls) if (inp.isConnected) inp.checked = styled ? o[k] : (k === 'header' ? isHeadRow(TB.rowsOf(tb)[0]) : false);
  // miniaturas con las opciones de esta tabla (se redibujan solo si cambió algo)
  const gkey = `${tb.dataset.tstyle}|${tb.dataset.topts}`; if (galEl?.isConnected && galEl.dataset.k !== gkey) { galEl.dataset.k = gkey; renderGallery(); }
  const rb = C.shell.ribbon;
  rb.setOn('tblGridlines', C.editor.classList.contains('tgridlines'));
  rb.setOn('repeatHeader', headerRepeatOn(tb));
  const td = TB.selCells()[0] || TB.curCell(); rb.setOn('textDir', !!td?.dataset.tdir);
  for (const [k, cmd] of Object.entries(MODE_CMD)) rb.setOn(cmd, mode === k);
  syncSizes(); syncAlign();
}
