// Escribiente — reglas como en Word: regla vertical a la izquierda (márgenes superior e inferior de la
// página donde está el cursor, en cm desde el margen, con los márgenes arrastrables), y en la regla
// horizontal los números a ambos lados del margen izquierdo y las marcas de columnas de la tabla
// actual, que se arrastran para cambiar el ancho de las columnas. GPL-3.0
import { h } from '../../shared/office.js';
import * as TB from './tablas.js';

let C = null; // { scroller, pagesEl, ruler, editor, state, CM, sectionGeom, setSectionPage, markDirty, schedulePaginate }
export let vruler = null;
export function init(ctx) {
  C = ctx;
  vruler = h('div', { class: 'vruler', 'aria-hidden': 'true' });
  C.scroller.parentElement.append(vruler);
  let raf = 0;
  C.scroller.addEventListener('scroll', () => { cancelAnimationFrame(raf); raf = requestAnimationFrame(drawV); });
}
const fmtCm = (px) => `${(Math.round((px / C.CM) * 100) / 100).toLocaleString(document.documentElement.lang === 'en' ? 'en-US' : 'es-MX')} cm`;

// marcas cada 0.25 cm y números cada cm, contados desde el margen (hacia atrás en el margen, como Word)
export function ticks(parent, { start, end, origin, cm, vertical }) {
  const pos = vertical ? 'top' : 'left';
  const first = Math.ceil(((start - origin) / cm) * 4) / 4; const last = Math.floor(((end - origin) / cm) * 4) / 4;
  for (let c = first; c <= last + 1e-9; c += 0.25) {
    const p = origin + c * cm; const n = Math.round(c * 4) / 4;
    if (n % 1 === 0) { if (n !== 0) parent.append(h('div', { class: 'lab', style: { [pos]: `${p}px` } }, String(Math.abs(n)))); }
    else parent.append(h('div', { class: `tick${n % 0.5 === 0 ? ' half' : ''}`, style: { [pos]: `${p}px` } }));
  }
}

// ---------------------------------------------------------------- regla vertical
function pageForView() {
  const S = C.state; if (!S.pageGeo?.length) return 0;
  const z = S.zoom / 100; const top = C.pagesEl.getBoundingClientRect().top; const sr = C.scroller.getBoundingClientRect();
  // la página del cursor si se ve; si no, la que ocupa la parte de arriba de la ventana
  const sel = getSelection(); let y = null;
  if (sel.rangeCount && C.editor.contains(sel.anchorNode)) { const r = sel.getRangeAt(0).getClientRects()[0] || sel.anchorNode.parentElement?.getBoundingClientRect?.(); if (r && r.top >= sr.top && r.top <= sr.bottom) y = r.top; }
  if (y == null) y = sr.top + sr.height / 3;
  return Math.max(0, S.pageGeo.findLastIndex((g) => top + g.T * z <= y));
}
export function drawV() {
  if (!vruler) return;
  const S = C.state; vruler.replaceChildren();
  const g = S.pageGeo?.[pageForView()]; if (!g) return;
  const z = S.zoom / 100; const vr = vruler.getBoundingClientRect();
  const top = C.pagesEl.getBoundingClientRect().top + g.T * z - vr.top; const H = g.h * z;
  const track = h('div', { class: 'track', style: { top: `${top}px`, height: `${H}px` } },
    h('div', { class: 'm', style: { top: 0, height: `${g.mt * z}px` } }), h('div', { class: 'm', style: { bottom: 0, height: `${g.mb * z}px` } }));
  vruler.append(track);
  ticks(vruler, { start: Math.max(top, -40), end: Math.min(top + H, vr.height + 40), origin: top + g.mt * z, cm: C.CM * z, vertical: true });
  // márgenes superior e inferior arrastrables
  for (const side of ['t', 'b']) {
    const y = side === 't' ? top + g.mt * z : top + H - g.mb * z;
    const m = h('div', { class: 'mhandle', title: side === 't' ? 'Margen superior' : 'Margen inferior', style: { top: `${y}px` } });
    m.addEventListener('mousedown', (e) => {
      e.preventDefault(); const y0 = e.clientY; const v0 = side === 't' ? g.mt : g.mb; let v = v0;
      const tip = h('div', { class: 'rtip' }); vruler.append(tip);
      const move = (ev) => { const d = (ev.clientY - y0) / z; v = Math.max(0, Math.min(g.h / 2 - 20, v0 + (side === 't' ? d : -d))); m.style.top = `${side === 't' ? top + v * z : top + H - v * z}px`; tip.style.top = m.style.top; tip.textContent = `${side === 't' ? 'Margen superior' : 'Margen inferior'}: ${fmtCm(v)}`; };
      const up = () => { removeEventListener('mousemove', move); removeEventListener('mouseup', up); tip.remove(); if (v !== v0) C.setSectionPage(side === 't' ? { mt: v } : { mb: v }); };
      addEventListener('mousemove', move); addEventListener('mouseup', up);
    });
    vruler.append(m);
  }
}

// ---------------------------------------------------------------- marcas de columnas de tabla en la regla horizontal
export function drawTableMarks(rulerLeft) {
  const td = TB.selCells()[0] || TB.curCell(); if (!td) return;
  const table = td.closest('table'); const G = TB.grid(table);
  const rr = C.ruler.getBoundingClientRect(); const z = C.state.zoom / 100;
  // bordes de columna a partir de las celdas de una sola columna
  const xs = []; for (let c = 0; c < G.cols; c++) { const one = G.cells.find((x) => x.c === c && x.cs === 1) || G.cells.find((x) => x.c <= c && x.c + x.cs > c); const b = one.td.getBoundingClientRect(); if (one.c === c) xs[c] = b.left - rr.left; if (one.c + one.cs - 1 === c) xs[c + 1] = b.right - rr.left; }
  const tr = table.getBoundingClientRect(); xs[0] ??= tr.left - rr.left; xs[G.cols] ??= tr.right - rr.left;
  for (let c = 0; c <= G.cols; c++) {
    if (xs[c] == null) continue;
    const m = h('div', { class: 'tcolmark', title: c === 0 || c === G.cols ? 'Borde de la tabla' : 'Mover columna de tabla', style: { left: `${xs[c]}px` } });
    if (c > 0) m.addEventListener('mousedown', (e) => dragCol(e, table, c - 1, m, z));
    C.ruler.append(m);
  }
  void rulerLeft;
}
function dragCol(e, table, ci, mark, z) {
  e.preventDefault(); e.stopPropagation();
  const G = TB.grid(table); const { cg } = TB.ensureCols(table);
  const w0 = [...cg.children].map((_, i) => { const one = G.cells.find((x) => x.c === i && x.cs === 1); return one ? one.td.offsetWidth : table.offsetWidth / G.cols; });
  const tw0 = table.offsetWidth; const x0 = e.clientX; const last = ci >= G.cols - 1; const left0 = parseFloat(mark.style.left);
  const tip = h('div', { class: 'rtip' }); C.ruler.append(tip);
  const move = (ev) => {
    const d = (ev.clientX - x0) / z; const w = [...w0];
    if (last) w[ci] = Math.max(12, w0[ci] + d); else { const tot = w0[ci] + w0[ci + 1]; w[ci] = Math.max(12, Math.min(tot - 12, w0[ci] + d)); w[ci + 1] = tot - w[ci]; }
    const sum = w.reduce((a, b) => a + b, 0);
    [...cg.children].forEach((col, k) => { col.style.width = `${Math.round((w[k] / sum) * 10000) / 100}%`; });
    if (last) table.style.width = `${Math.round((tw0 + (w[ci] - w0[ci])) * 0.75 * 100) / 100}pt`;
    mark.style.left = `${left0 + (w[ci] - w0[ci]) * z}px`; tip.style.left = mark.style.left; tip.textContent = fmtCm(w[ci]);
  };
  const up = () => { removeEventListener('mousemove', move); removeEventListener('mouseup', up); tip.remove(); C.markDirty(); C.schedulePaginate(); };
  addEventListener('mousemove', move); addEventListener('mouseup', up);
}
