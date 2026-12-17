// Escribiente — Saltos de sección como en Word: página siguiente, continua, página par y página impar.
// Cada sección puede tener su propio tamaño de papel, orientación y márgenes, su propia numeración de
// página (reiniciar, número inicial y formato 1, i, I, a, A) y su propio encabezado y pie (o «vincular
// al anterior»). El salto es un div.pb.sb no editable que guarda en atributos data-* la configuración
// de la sección que empieza después de él; la primera sección usa la configuración del documento. GPL-3.0
import { h, toast, form, t, tf } from '../../shared/office.js';

let C = null; // { editor, state, shell, insertHTMLAtCursor, restoreSelection, saveSelection, currentBlock, schedulePaginate, PAGE_SIZES }
export function init(ctx) { C = ctx; }
const CM = 37.7953;

export const BREAK_TYPES = [['next', 'Página siguiente'], ['cont', 'Continua'], ['even', 'Página par'], ['odd', 'Página impar']];
export const NUM_FMTS = [['decimal', '1, 2, 3…'], ['lowerRoman', 'i, ii, iii…'], ['upperRoman', 'I, II, III…'], ['lowerLetter', 'a, b, c…'], ['upperLetter', 'A, B, C…']];
const GEO = ['w', 'h', 'mt', 'mb', 'ml', 'mr'];
export const labelOf = (type) => t({ next: 'Salto de sección (página siguiente)', cont: 'Salto de sección (continua)', even: 'Salto de sección (página par)', odd: 'Salto de sección (página impar)' }[type] || 'Salto de sección (página siguiente)');

// ---------------------------------------------------------------- lectura del modelo
// Lista de secciones: { el, type, g:{w,h,mt,mb,ml,mr,landscape,size}, start, fmt, header, footer }
export function sections(editor = C.editor, page = C.state.page, st = C.state) {
  const base = { w: page.w, h: page.h, mt: page.mt, mb: page.mb, ml: page.ml, mr: page.mr, landscape: !!page.landscape, size: page.size };
  const out = [{ el: null, type: 'first', g: base, start: (st.firstPageNum || 1) !== 1 ? st.firstPageNum : null, fmt: st.pageNumFmt || 'decimal', header: null, footer: null }];
  for (const el of editor.children) {
    if (!el.classList.contains('sb')) continue;
    const prev = out[out.length - 1].g; const d = el.dataset;
    const type = d.type || 'next';
    const g = type === 'cont' ? { ...prev } : { ...prev, ...Object.fromEntries(GEO.filter((k) => d[k] != null && d[k] !== '').map((k) => [k, Number(d[k])])), landscape: d.land != null ? d.land === '1' : prev.landscape, size: d.size || prev.size };
    out.push({ el, type, g, start: d.start ? Number(d.start) : null, fmt: d.fmt || out[out.length - 1].fmt, header: d.header ?? null, footer: d.footer ?? null });
  }
  return out;
}
export function sectionIndexOf(node) {
  const ed = C.editor; let b = node; while (b && b.parentElement !== ed) b = b.parentElement;
  if (!b) return 0;
  let i = 0; for (let x = b; x; x = x.previousElementSibling) if (x.classList?.contains('sb') && x !== b) i++;
  return b.classList?.contains('sb') ? i + 1 : i;
}
export function currentSectionIndex() {
  const s = getSelection(); const n = s.rangeCount && C.editor.contains(s.anchorNode) ? s.anchorNode : null;
  return n ? sectionIndexOf(n) : 0;
}
export function count() { return C.editor.querySelectorAll(':scope > .sb').length + 1; }

// número que se muestra en la página i (0 = primera física), según la sección
export function fmtPageNum(v, f) {
  if (f === 'lowerLetter' || f === 'upperLetter') { let s = ''; let n = v; while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); } return f === 'upperLetter' ? s.toUpperCase() : s; }
  if (f === 'lowerRoman' || f === 'upperRoman') { const m = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]; let s = ''; let n = Math.max(1, v); for (const [k, r] of m) while (n >= k) { s += r; n -= k; } return f === 'upperRoman' ? s.toUpperCase() : s; }
  return String(v);
}
// etiquetas de número de página por página física: secs = sections(), pageSec[i] = sección de la página i
export function pageLabels(secs, pageSec) {
  const out = []; let n = 0; let prevSec = -1;
  pageSec.forEach((si, i) => {
    const s = secs[si] || secs[0];
    if (si !== prevSec) { if (s.start != null) n = s.start - 1; prevSec = si; }
    n += 1; out[i] = fmtPageNum(n, s.fmt);
  });
  return out;
}

// ---------------------------------------------------------------- insertar y cambiar
export function breakMenu(onPage, onColumn) {
  return [
    { label: 'Salto de página', kbd: 'Ctrl+Enter', run: onPage }, { label: 'Salto de columna', kbd: 'Ctrl+Mayús+Enter', run: onColumn }, '-',
    ...BREAK_TYPES.map(([k, l]) => ({ label: tf('Salto de sección: {0}', t(l)), run: () => insertBreak(k) })),
  ];
}
export function insertBreak(type = 'next') {
  C.restoreSelection();
  const cur = C.currentBlock?.();
  if (cur && cur.closest('td,th,li,.cols,.tbox')) { toast('Los saltos de sección van entre párrafos, fuera de tablas, listas y columnas.'); return null; }
  const s = getSelection();
  // se parte el párrafo en el cursor y el salto queda entre las dos mitades
  let blk = cur; while (blk && blk.parentElement !== C.editor) blk = blk.parentElement;
  const sb = document.createElement('div'); sb.className = 'pb sb'; sb.contentEditable = 'false'; sb.dataset.type = type; sb.dataset.label = labelOf(type);
  if (!blk) { C.editor.append(sb, Object.assign(document.createElement('p'), { innerHTML: '<br>' })); }
  else {
    const r = s.rangeCount ? s.getRangeAt(0) : null;
    const tail = document.createRange();
    if (r && blk.contains(r.endContainer)) { tail.setStart(r.endContainer, r.endOffset); tail.setEnd(blk, blk.childNodes.length); } else { tail.selectNodeContents(blk); tail.collapse(false); }
    const frag = tail.extractContents();
    const second = blk.cloneNode(false); second.removeAttribute('id'); second.append(frag);
    if (!second.textContent && !second.querySelector('img,br,table')) second.innerHTML = '<br>';
    if (!blk.textContent && !blk.querySelector('img,br,table')) blk.innerHTML = '<br>';
    blk.after(sb, second);
    const c = document.createRange(); c.setStart(second, 0); c.collapse(true); s.removeAllRanges(); s.addRange(c);
  }
  C.saveSelection(); C.shell.markDirty(); C.schedulePaginate();
  return sb;
}
export function setBreakType(sb, type) { sb.dataset.type = type; sb.dataset.label = labelOf(type); C.shell.markDirty(); C.schedulePaginate(); }

// aplica cambios de página a la sección idx (0 = la del documento) o a todas
export function setSectionPage(idx, o, all = false) {
  const targets = all ? [0, ...[...C.editor.querySelectorAll(':scope > .sb')].map((_, k) => k + 1)] : [idx];
  for (const i of targets) {
    if (i === 0) { C.setPage(o); continue; }
    const sb = C.editor.querySelectorAll(':scope > .sb')[i - 1]; if (!sb) continue;
    if (sb.dataset.type === 'cont' && !all) { toast('Una sección continua comparte la página con la anterior: cambia la configuración de la sección anterior o usa un salto de página siguiente.'); }
    const secs = sections(); const g = { ...secs[i].g, ...o };
    if (o.size || o.landscape !== undefined) { const sz = C.PAGE_SIZES[g.size] || { w: g.w, h: g.h }; g.w = g.landscape ? Math.max(sz.w, sz.h) : Math.min(sz.w, sz.h); g.h = g.landscape ? Math.min(sz.w, sz.h) : Math.max(sz.w, sz.h); }
    for (const k of GEO) sb.dataset[k] = String(Math.round(g[k] * 100) / 100);
    sb.dataset.land = g.landscape ? '1' : '0'; if (g.size) sb.dataset.size = g.size;
  }
  C.shell.markDirty(); C.schedulePaginate();
}
export function sectionGeom(idx) { return sections()[idx]?.g || sections()[0].g; }

// Configurar página con «Aplicar a» (esta sección, de aquí en adelante, todo el documento)
export async function pageSetupDialog() {
  const secs = sections(); const idx = currentSectionIndex(); const g = secs[idx].g;
  const multi = secs.length > 1;
  const v = await form('Configurar página', [
    { name: 'size', label: 'Tamaño del papel', type: 'select', value: g.size || 'carta', options: Object.entries(C.PAGE_SIZES).map(([k, s]) => [k, t(s.name)]) },
    { name: 'orient', label: 'Orientación', type: 'select', value: g.landscape ? 'h' : 'v', options: [['v', t('Vertical')], ['h', t('Horizontal')]] },
    { name: 'mt', label: 'Margen superior (cm)', type: 'number', step: 0.1, value: (g.mt / CM).toFixed(1) },
    { name: 'mb', label: 'Margen inferior (cm)', type: 'number', step: 0.1, value: (g.mb / CM).toFixed(1) },
    { name: 'ml', label: 'Margen izquierdo (cm)', type: 'number', step: 0.1, value: (g.ml / CM).toFixed(1) },
    { name: 'mr', label: 'Margen derecho (cm)', type: 'number', step: 0.1, value: (g.mr / CM).toFixed(1) },
    { name: 'apply', label: 'Aplicar a', type: 'select', value: multi ? 'this' : 'all', options: multi ? [['this', tf('Esta sección ({0} de {1})', idx + 1, secs.length)], ['forward', t('De aquí en adelante')], ['all', t('Todo el documento')]] : [['all', t('Todo el documento')], ['forward', t('De aquí en adelante (nueva sección)')]] },
  ], 'Aplicar');
  if (!v) return;
  const o = { size: v.size, landscape: v.orient === 'h', mt: v.mt * CM, mb: v.mb * CM, ml: v.ml * CM, mr: v.mr * CM };
  if (v.apply === 'all') return setSectionPage(0, o, true);
  if (v.apply === 'forward') {
    // como Word: se agrega un salto de sección en el cursor si hace falta y se cambia desde ahí
    const sb = insertBreak('next'); if (!sb) return;
    const i = sectionIndexOf(sb);
    const after = [...C.editor.querySelectorAll(':scope > .sb')].slice(i - 1).map((_, k) => i + k);
    after.forEach((k) => setSectionPage(k, o));
    return;
  }
  return setSectionPage(idx, o);
}

// numeración y encabezado/pie de la sección donde está el cursor
export async function sectionDialog() {
  const secs = sections(); const idx = currentSectionIndex(); const s = secs[idx];
  const v = await form(tf('Sección {0} de {1}', idx + 1, secs.length), [
    ...(idx > 0 ? [{ name: 'type', label: 'Inicio de la sección', type: 'select', value: s.type, options: BREAK_TYPES.map(([k, l]) => [k, t(l)]) }] : []),
    { name: 'restart', label: 'Reiniciar la numeración de página', type: 'checkbox', value: s.start != null },
    { name: 'start', label: 'Empezar en', type: 'number', min: 0, max: 9999, value: s.start ?? 1 },
    { name: 'fmt', label: 'Formato del número', type: 'select', value: s.fmt || 'decimal', options: NUM_FMTS.map(([k, l]) => [k, l]) },
    ...(idx > 0 ? [
      { name: 'linkH', label: 'Encabezado: vincular al anterior', type: 'checkbox', value: s.header == null },
      { name: 'header', label: 'Encabezado de esta sección', value: s.header ?? '', placeholder: t('Ej.: Capítulo 2 · {pagina}') },
      { name: 'linkF', label: 'Pie: vincular al anterior', type: 'checkbox', value: s.footer == null },
      { name: 'footer', label: 'Pie de esta sección', value: s.footer ?? '' },
    ] : []),
    { type: 'note', label: 'En el encabezado y el pie puedes escribir {pagina} y {paginas}.' },
  ]);
  if (!v) return;
  applySection(idx, v);
}
export function applySection(idx, v) {
  if (idx === 0) {
    C.state.firstPageNum = v.restart ? Number(v.start) || 1 : 1;
    C.state.pageNumFmt = v.fmt && v.fmt !== 'decimal' ? v.fmt : undefined;
  } else {
    const sb = C.editor.querySelectorAll(':scope > .sb')[idx - 1]; if (!sb) return;
    if (v.type) setBreakType(sb, v.type);
    if (v.restart) sb.dataset.start = String(Number(v.start) || 1); else delete sb.dataset.start;
    if (v.fmt) sb.dataset.fmt = v.fmt; else delete sb.dataset.fmt;
    if ('linkH' in v) { if (v.linkH) delete sb.dataset.header; else sb.dataset.header = v.header || ''; }
    if ('linkF' in v) { if (v.linkF) delete sb.dataset.footer; else sb.dataset.footer = v.footer || ''; }
  }
  C.shell.markDirty(); C.schedulePaginate();
}
void h;
