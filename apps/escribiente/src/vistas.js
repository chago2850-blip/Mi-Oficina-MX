// Escribiente — Vistas como en Word: Diseño de impresión (páginas), Borrador (texto continuo, sin
// márgenes ni encabezados), Diseño web (el texto ocupa todo el ancho), Esquema (títulos por niveles:
// subir y bajar de nivel, mover, contraer y expandir, mostrar hasta un nivel) y Varias páginas. GPL-3.0
import { h, t, tf, toast } from '../../shared/office.js';

let C = null; // { editor, state, pagesEl, scroller, ribbon, schedulePaginate, paginate, buildPrint, goToPage, pageDims, restoreSelection, saveSelection, currentBlock, shell }
export function init(ctx) { C = ctx; }
export const VIEWS = [['print', 'Diseño de impresión'], ['draft', 'Borrador'], ['web', 'Diseño web'], ['outline', 'Esquema']];
const isHeading = (b) => /^H[1-6]$/.test(b?.tagName || '');
const levelOf = (b) => (isHeading(b) ? Number(b.tagName[1]) : 0);
const blocks = () => [...C.editor.children];

export function setView(v) {
  closeMultiPage();
  const prev = C.state.view || 'print';
  C.state.view = v === 'print' ? undefined : v;
  document.body.classList.remove('view-draft', 'view-web', 'view-outline');
  if (v !== 'print') document.body.classList.add(`view-${v}`);
  if (prev === 'outline' && v !== 'outline') clearOutline();
  C.ribbon?.setContextual('outline', v === 'outline');
  if (v === 'outline') { C.ribbon?.show('outline'); C.ribbon?.setOn('olPlain', !plain); C.ribbon?.setOn('olFirst', firstLine); }
  else if (prev === 'outline') C.ribbon?.show('view');
  C.paginate();
  return v;
}
export const view = () => C.state.view || 'print';

// Después de paginar: en Borrador, Web y Esquema el texto corre sin páginas (se quitan los empujes)
export function afterPaginate() {
  const v = view(); if (v === 'print') return;
  const ed = C.editor;
  for (const b of ed.children) if (b.dataset.push) { b.style.marginTop = b.dataset.mt0 || ''; delete b.dataset.push; delete b.dataset.mt0; }
  const { cw } = C.pageDims();
  const avail = Math.max(320, C.scroller.clientWidth / (C.state.zoom / 100) - 64);
  const w = v === 'web' ? avail : v === 'outline' ? Math.min(avail, Math.max(cw, 760)) : cw;
  ed.style.left = `${v === 'outline' ? 56 : 32}px`; ed.style.top = '24px'; ed.style.width = `${w}px`; ed.style.minHeight = '200px';
  C.pagesEl.style.width = `${w + (v === 'outline' ? 88 : 64)}px`;
  if (v === 'outline') layoutOutline();
  C.pagesEl.style.height = `${ed.offsetHeight + 64}px`;
}

// ---------------------------------------------------------------- Esquema
let showLevel = 9; let firstLine = false; let plain = false;
function layoutOutline() {
  const ed = C.editor; let cur = 0; const hidden = new Set();
  const bl = blocks();
  // contraídos: se ocultan los bloques hasta el siguiente título del mismo nivel o superior
  bl.forEach((b, i) => {
    const lv = levelOf(b);
    if (lv) cur = lv;
    b.dataset.ol = String(lv || 0); b.style.setProperty('--olv', String(lv ? lv - 1 : cur));
    const hasKids = lv && bl[i + 1] && (levelOf(bl[i + 1]) === 0 || levelOf(bl[i + 1]) > lv);
    if (lv) b.dataset.olk = hasKids ? '1' : '0';
    if (lv && b.dataset.ocoll && hasKids) { for (let j = i + 1; j < bl.length && !(levelOf(bl[j]) && levelOf(bl[j]) <= lv); j++) hidden.add(bl[j]); }
    if ((lv && lv > showLevel) || (!lv && showLevel < 9)) hidden.add(b);
  });
  bl.forEach((b) => b.classList.toggle('ol-hide', hidden.has(b)));
  ed.classList.toggle('ol-first', firstLine); ed.classList.toggle('ol-plain', plain);
}
function clearOutline() {
  for (const b of blocks()) { b.classList.remove('ol-hide'); delete b.dataset.ol; delete b.dataset.olk; b.style.removeProperty('--olv'); }
  C.editor.classList.remove('ol-first', 'ol-plain');
}
function curBlock() { C.restoreSelection(); const b = C.currentBlock(); let x = b; while (x && x.parentElement !== C.editor) x = x.parentElement; return x; }
function retag(b, tag) {
  if (b.tagName === tag.toUpperCase()) return b;
  const n = document.createElement(tag);
  for (const a of b.attributes) if (!/^data-(ol|olk|ocoll)$/.test(a.name) && a.name !== 'class') n.setAttribute(a.name, a.value);
  for (const c of b.classList) if (c !== 'title' && c !== 'subtitle') n.classList.add(c);
  if (tag === 'p') delete n.dataset.style;
  n.append(...b.childNodes); b.replaceWith(n);
  const r = document.createRange(); r.selectNodeContents(n); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); C.saveSelection();
  return n;
}
const changed = () => { C.shell.markDirty(); C.paginate(); };
const prevHeadingLevel = (b) => { for (let x = b.previousElementSibling; x; x = x.previousElementSibling) if (isHeading(x)) return levelOf(x); return 1; };
export function promote(toTop = false) {
  const b = curBlock(); if (!b) return;
  const lv = levelOf(b);
  if (!lv) { retag(b, `h${toTop ? 1 : prevHeadingLevel(b)}`); changed(); return; }
  retag(b, `h${toTop ? 1 : Math.max(1, lv - 1)}`); changed();
}
export function demote(toBody = false) {
  const b = curBlock(); if (!b) return;
  const lv = levelOf(b);
  if (!lv) return;
  if (toBody || lv >= 6) retag(b, 'p'); else retag(b, `h${lv + 1}`);
  changed();
}
export function setLevel(n) { const b = curBlock(); if (!b) return; retag(b, n ? `h${n}` : 'p'); changed(); }
// un bloque con sus descendientes ocultos (título contraído)
function unit(b) {
  const lv = levelOf(b); const out = [b];
  if (lv && b.dataset.ocoll) for (let x = b.nextElementSibling; x && !(levelOf(x) && levelOf(x) <= lv); x = x.nextElementSibling) out.push(x);
  return out;
}
const visible = (x) => x && !x.classList.contains('ol-hide');
export function move(dir) {
  const b = curBlock(); if (!b) return;
  const u = unit(b);
  if (dir < 0) {
    let p = u[0].previousElementSibling; while (p && !visible(p)) p = p.previousElementSibling;
    if (!p) return;
    // si el anterior es un título contraído oculto dentro de otro, se sube al inicio de su unidad
    p.before(...u);
  } else {
    let n = u[u.length - 1].nextElementSibling; while (n && !visible(n)) n = n.nextElementSibling;
    if (!n) return;
    const nu = unit(n); nu[nu.length - 1].after(...u);
  }
  const r = document.createRange(); r.selectNodeContents(b); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); C.saveSelection();
  changed();
}
export function expand(on = true) {
  const b = curBlock(); if (!b || !isHeading(b)) return;
  if (on) {
    // expandir: primero el propio título; si ya está abierto, los subtítulos contraídos debajo
    if (b.dataset.ocoll) delete b.dataset.ocoll;
    else { const lv = levelOf(b); for (let x = b.nextElementSibling; x && !(levelOf(x) && levelOf(x) <= lv); x = x.nextElementSibling) delete x.dataset.ocoll; }
  } else b.dataset.ocoll = '1';
  C.paginate();
}
export function setShowLevel(n) { showLevel = n; C.paginate(); }
export function toggleFirstLine(on = !firstLine) { firstLine = on; C.paginate(); return on; }
export function togglePlain(on = !plain) { plain = on; C.paginate(); return on; }
export const outlineState = () => ({ showLevel, firstLine, plain });
export function showLevelMenu() {
  return [...[1, 2, 3, 4, 5, 6].map((n) => ({ label: tf('Nivel {0}', n), icon: showLevel === n ? 'check' : 'blank', run: () => setShowLevel(n) })), { label: 'Todos los niveles', icon: showLevel === 9 ? 'check' : 'blank', run: () => setShowLevel(9) }];
}
export function levelMenu() {
  return [...[1, 2, 3, 4, 5, 6].map((n) => ({ label: tf('Nivel {0}', n), run: () => setLevel(n) })), { label: 'Texto independiente', run: () => setLevel(0) }];
}
// teclas de la vista Esquema (como en Word)
export function onKey(e) {
  if (view() !== 'outline') return false;
  const k = e.key;
  if (k === 'Tab' && !e.ctrlKey && !e.altKey) { const b = curBlock(); if (b && (isHeading(b) || e.shiftKey)) { e.preventDefault(); if (e.shiftKey) promote(); else demote(); return true; } }
  if (e.altKey && e.shiftKey) {
    if (k === 'ArrowLeft') { e.preventDefault(); promote(); return true; }
    if (k === 'ArrowRight') { e.preventDefault(); demote(); return true; }
    if (k === 'ArrowUp') { e.preventDefault(); move(-1); return true; }
    if (k === 'ArrowDown') { e.preventDefault(); move(1); return true; }
    if (k === '+' || k === '=') { e.preventDefault(); expand(true); return true; }
    if (k === '-' || k === '_') { e.preventDefault(); expand(false); return true; }
  }
  return false;
}
// clic en el símbolo de un título (⊕): contraer / expandir
export function onClick(e) {
  if (view() !== 'outline') return;
  const b = e.target.parentElement === C.editor ? e.target : null;
  if (!b || !isHeading(b) || b.dataset.olk !== '1') return;
  const r = b.getBoundingClientRect();
  if (e.clientX < r.left + 20) { e.preventDefault(); if (b.dataset.ocoll) delete b.dataset.ocoll; else b.dataset.ocoll = '1'; C.paginate(); }
}

// ---------------------------------------------------------------- Varias páginas
let multi = null;
export function multiPage(perRow = 0) {
  closeMultiPage();
  if (view() !== 'print') setView('print');
  C.buildPrint();
  const src = [...document.querySelectorAll('#printRoot .ppage')];
  const avail = C.scroller.clientWidth - 48;
  const pw = Math.max(...src.map((p) => p.offsetWidth || parseFloat(p.style.width) || 816));
  const n = perRow || Math.max(2, Math.min(6, Math.floor(avail / (pw * 0.3 + 24)) || 2));
  const scale = Math.min(1, (avail - (n - 1) * 24) / n / pw);
  const grid = h('div', { class: 'multipage', role: 'list', 'aria-label': t('Varias páginas') });
  src.forEach((p, i) => {
    const w = (parseFloat(p.style.width) || pw) * scale; const hh = (parseFloat(p.style.height) || 1056) * scale;
    const c = p.cloneNode(true); c.style.transform = `scale(${scale})`; c.style.transformOrigin = '0 0'; c.style.position = 'absolute'; c.style.left = '0'; c.style.top = '0';
    const cell = h('button', { class: 'mp-page', role: 'listitem', title: tf('Página {0}', C.state.pageLabels?.[i] ?? i + 1), style: { width: `${w}px`, height: `${hh}px` }, onclick: () => { closeMultiPage(); C.goToPage(i + 1); } }, c);
    grid.append(h('div', { class: 'mp-cell' }, cell, h('div', { class: 'mp-num' }, String(C.state.pageLabels?.[i] ?? i + 1))));
  });
  const bar = h('div', { class: 'mp-bar' }, h('span', {}, tf('{0} páginas', src.length)),
    ...[2, 3, 4].map((k) => h('button', { class: `btn${k === n ? ' on' : ''}`, onclick: () => multiPage(k) }, tf('{0} por fila', k))),
    h('button', { class: 'btn primary', onclick: closeMultiPage }, t('Volver a editar')));
  multi = h('div', { class: 'mp-wrap' }, bar, grid);
  C.scroller.append(multi); C.scroller.scrollTop = 0;
  document.body.classList.add('multi-page');
  multi.querySelector('.mp-page')?.focus();
  return src.length;
}
export function closeMultiPage() { if (!multi) return; multi.remove(); multi = null; document.body.classList.remove('multi-page'); C.paginate(); }
export const multiOpen = () => !!multi;
void toast;
