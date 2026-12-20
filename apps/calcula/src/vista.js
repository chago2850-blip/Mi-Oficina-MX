// Calcula Datos — pestaña Vista completada como en Excel (0.24): Regla, Celda de enfoque, panel de
// Navegación, Dividir, Organizar todo, Ocultar/Mostrar ventana, Cambiar ventanas, Ver en paralelo con
// desplazamiento sincrónico, Pantalla completa y Macros (grabadora de pasos, sin código). GPL-3.0
import { h, toast, modal, form, dropdown, api, t, tf, icon, openTaskPane, closeTaskPane, currentTaskPane } from '../../shared/office.js';
import { Grid, HDR_W, HDR_H } from './grid.js';
import { addr, parseRange, rangeStr } from './workbook.js';

let C = null; // { wb, grid, shell, act, refresh, switchSheet, onCommand, refreshCharts, setLayoutRefresh }
const LS = { get: (k, d) => { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch { return d; } }, set: (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* */ } } };
const rb = () => C.shell.ribbon;

export function init(ctx) {
  C = ctx;
  // Celda de enfoque: resalta la fila y la columna de la celda activa
  const g = C.grid; const ds0 = g.drawSelection.bind(g);
  g.drawSelection = (W, H) => { if (focusOn) drawFocus(g, W, H); ds0(W, H); };
  focusOn = LS.get('calcula.focusCell', false);
  document.body.classList.toggle('x-no-ruler', !LS.get('calcula.ruler', true));
  // desplazamiento sincrónico y eventos de la otra ventana
  api?.onWinEvent?.(onWinEvent);
  g.scroller.addEventListener('scroll', () => { if (side.sync && performance.now() > side.quietUntil) sendScroll(); });
  addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && document.body.classList.contains('x-fullscreen')) { e.preventDefault(); fullScreen(false); }
    if (e.key === 'F1' && (e.ctrlKey || e.metaKey) && e.shiftKey) { e.preventDefault(); fullScreen(); }
    // atajos de macros: Ctrl+Mayús+letra
    if (e.altKey && e.key === 'F8') { e.preventDefault(); macrosDialog(); }
    if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.altKey && /^Key[A-Z]$/.test(e.code)) { const m = macros().find((x) => x.key === e.code.slice(3)); if (m) { e.preventDefault(); runMacro(m); } }
  });
  syncButtons();
}
export function syncButtons() {
  const r = rb(); if (!r) return;
  r.setOn('viewRuler', LS.get('calcula.ruler', true)); r.setOn('focusCell', focusOn); r.setOn('navPane', currentTaskPane() === 'nav');
  r.setOn('split', !!split); r.setOn('syncScroll', side.sync); r.setOn('sideBySide', side.on); r.setOn('fullScreen', document.body.classList.contains('x-fullscreen'));
  r.setOn('recordMacro', !!rec); r.setOn('relRefs', LS.get('calcula.relRefs', false));
}
export function toggleRelRefs() { LS.set('calcula.relRefs', !LS.get('calcula.relRefs', false)); if (rec) toast(t('El cambio se aplica a la próxima grabación.')); syncButtons(); }

// ================================================================ Mostrar: Regla y Celda de enfoque
export function toggleRuler() {
  const on = !LS.get('calcula.ruler', true); LS.set('calcula.ruler', on);
  document.body.classList.toggle('x-no-ruler', !on); syncButtons();
  if (on && C.wb.sheet.x3?.view?.mode !== 'layout') toast(t('La regla se ve en la vista Diseño de página.'));
}
// reglas en centímetros arriba y a la izquierda de cada página de la vista Diseño de página
export function addRulers(root, info) {
  const pw = info?.pw || 8.5, ph = info?.ph || 11;
  for (const pg of root.querySelectorAll('.ppage')) {
    if (pg.parentElement?.classList.contains('x-pwrap')) continue;
    const w = pg.offsetWidth, hh = pg.offsetHeight; if (!w || !hh) continue;
    const pcm = w / (pw * 2.54); // píxeles por centímetro
    const m = { l: 0.7, r: 0.7, t: 0.75, b: 0.75, ...(C.wb.sheet.pageSetup?.margins || {}) };
    const mk = (vertical, len, m1, m2) => {
      const el = h('div', { class: `x-ruler ${vertical ? 'v' : 'hz'}`, 'aria-hidden': 'true' });
      el.style.setProperty('--cm', `${pcm}px`);
      el.append(h('i', { class: 'x-rm', style: vertical ? { top: 0, height: `${m1 * 2.54 * pcm}px` } : { left: 0, width: `${m1 * 2.54 * pcm}px` } }), h('i', { class: 'x-rm', style: vertical ? { bottom: 0, height: `${m2 * 2.54 * pcm}px` } : { right: 0, width: `${m2 * 2.54 * pcm}px` } }));
      for (let k = 1; k * pcm < len - 4; k++) el.append(h('span', { style: vertical ? { top: `${k * pcm}px` } : { left: `${k * pcm}px` } }, String(k)));
      return el;
    };
    const wrap = h('div', { class: 'x-pwrap' }); pg.replaceWith(wrap); wrap.append(pg, mk(false, w, m.l, m.r), mk(true, hh, m.t, m.b));
    void ph;
  }
}

let focusOn = false;
export function toggleFocusCell() { focusOn = !focusOn; LS.set('calcula.focusCell', focusOn); C.grid.draw(); split?.pane.draw(); syncButtons(); }
function drawFocus(g, W, H) {
  const ctx = g.ctx; const a = g.cellRect(g.sel.r, g.sel.c);
  ctx.save(); ctx.beginPath(); ctx.rect(HDR_W, HDR_H, W - HDR_W, H - HDR_H); ctx.clip();
  ctx.fillStyle = 'rgba(255, 176, 32, .16)';
  ctx.fillRect(0, a.y, W, a.h); ctx.fillRect(a.x, 0, a.w, H);
  ctx.strokeStyle = 'rgba(224, 138, 0, .55)'; ctx.lineWidth = 1;
  ctx.beginPath(); ctx.moveTo(0, Math.round(a.y) + 0.5); ctx.lineTo(W, Math.round(a.y) + 0.5); ctx.moveTo(0, Math.round(a.y + a.h) - 0.5); ctx.lineTo(W, Math.round(a.y + a.h) - 0.5);
  ctx.moveTo(Math.round(a.x) + 0.5, 0); ctx.lineTo(Math.round(a.x) + 0.5, H); ctx.moveTo(Math.round(a.x + a.w) - 0.5, 0); ctx.lineTo(Math.round(a.x + a.w) - 0.5, H); ctx.stroke();
  ctx.restore();
}

// ================================================================ panel de Navegación
export function toggleNavigation() {
  if (currentTaskPane() === 'nav') { closeTaskPane(); syncButtons(); return; }
  const body = h('div', { class: 'x-nav' });
  openTaskPane({ id: 'nav', title: 'Navegación', body, width: 300, onClose: () => { navBody = null; syncButtons(); } });
  navBody = body; renderNav(); syncButtons();
}
let navBody = null; const navOpen = new Set();
let navSig = '';
export function refreshNav() {
  if (!navBody) return;
  const wb = C.wb; const sig = JSON.stringify([wb.active, wb.sheets.map((s) => [s.name, s.hidden, s.charts?.length, s.x3?.tables?.length, s.x3?.shapes?.length, !!s.pivot, wb.usedRange(s)]), wb.names?.length]);
  if (sig !== navSig) { navSig = sig; renderNav(); }
}
function cellAt(s, x, y) {
  let c = 0, r = 0, acc = 0;
  for (; c < s.nCols - 1 && acc + s.cw(c) <= x; c++) acc += s.cw(c);
  acc = 0; for (; r < s.nRows - 1 && acc + s.rh(r) <= y; r++) acc += s.rh(r);
  return { r, c };
}
function go(si, g) {
  if (C.wb.active !== si) C.switchSheet(si);
  if (g) C.grid.selectRange({ r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 });
  C.grid.canvas.focus();
}
function renderNav() {
  const wb = C.wb; const q = (navBody.querySelector('.x-nav-q')?.value || '').toLowerCase();
  const search = h('input', { class: 'x-nav-q', type: 'search', placeholder: t('Buscar elementos'), value: q });
  search.addEventListener('input', () => { const pos = search.selectionStart; renderNav(); const s2 = navBody.querySelector('.x-nav-q'); s2.focus(); s2.setSelectionRange(pos, pos); });
  const out = [search];
  wb.sheets.forEach((s, si) => {
    const items = [];
    const u = wb.usedRange(s);
    if (u.r2 >= 0 && (u.r2 > 0 || u.c2 > 0 || wb.raw(0, 0, s) != null)) items.push({ ic: 'table', label: tf('Rango de datos {0}', rangeStr(u)), go: () => go(si, u) });
    for (const tb of s.x3?.tables || []) items.push({ ic: 'tableStyle', label: tb.name || t('Tabla'), go: () => go(si, { r1: tb.r1, c1: tb.c1, r2: tb.r2, c2: tb.c2 }) });
    for (const ch of s.charts || []) items.push({ ic: 'chart', label: ch.title || t('Gráfico'), go: () => { const p = cellAt(s, ch.x || 0, ch.y || 0); go(si, { r1: p.r, c1: p.c, r2: p.r, c2: p.c }); } });
    for (const o of s.x3?.shapes || []) items.push({ ic: o.kind === 'image' ? 'image' : o.kind === 'text' ? 'textbox' : 'rect', label: o.alt || o.text?.slice(0, 40) || (o.kind === 'image' ? t('Imagen') : t('Forma')), go: () => { const p = cellAt(s, o.x || 0, o.y || 0); go(si, { r1: p.r, c1: p.c, r2: p.r, c2: p.c }); } });
    if (s.pivot) items.push({ ic: 'layout', label: t('Tabla dinámica'), go: () => go(si, null) });
    for (const n of wb.names || []) { const m = /^=?(?:'?([^'!]+)'?!)?(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/.exec(n.expr || ''); if (m && (m[1] || wb.sheets[0].name) === s.name) { const g = parseRange(m[2].replace(/\$/g, '')); if (g) items.push({ ic: 'textbox', label: n.name, go: () => go(si, g) }); } }
    const shown = q ? items.filter((it) => it.label.toLowerCase().includes(q)) : items;
    if (q && !shown.length && !s.name.toLowerCase().includes(q)) return;
    const open = q || navOpen.has(s.id) || si === wb.active;
    out.push(h('div', { class: `x-nav-sheet${si === wb.active ? ' on' : ''}${s.hidden ? ' hid' : ''}` },
      h('button', { class: 'x-nav-tw', title: open ? t('Contraer') : t('Expandir'), onclick: () => { if (navOpen.has(s.id)) navOpen.delete(s.id); else navOpen.add(s.id); renderNav(); } }, open ? '▾' : '▸'),
      h('button', { class: 'x-nav-name no-i18n', onclick: () => go(si, null) }, h('span', { html: icon('sheet', 15) }), s.name),
      h('small', {}, String(items.length))));
    if (open) for (const it of shown) out.push(h('button', { class: 'x-nav-item no-i18n', onclick: it.go }, h('span', { html: icon(it.ic, 14) }), h('span', {}, it.label)));
  });
  navBody.replaceChildren(...out);
}

// ================================================================ Dividir
let split = null; // { pane, wrap, host, bar, dir }
export function toggleSplit(dir) {
  if (split && (!dir || dir === split.dir)) { unsplit(); return; }
  if (split) unsplit();
  const g = C.grid; const host = g.host;
  dir = dir || (g.sel.c > 0 && g.sel.r === 0 ? 'v' : 'h');
  const wrap = h('div', { class: `x-split ${dir}` });
  host.replaceWith(wrap);
  const paneHost = h('div', { class: 'gridhost x-pane' });
  const bar = h('div', { class: 'x-splitbar', title: t('Arrastra para mover la división; doble clic para quitarla'), ondblclick: () => unsplit() });
  wrap.append(host, bar, paneHost);
  const pane = new Grid(paneHost, C.wb, {
    accent: g.accent,
    onSelect: () => { mirror(pane, g); g.draw(); C.refresh(); },
    onEdit: () => {},
    onChange: () => { g.onChange?.(); g.draw(); },
    onContext: (e, kind) => { mirror(pane, g); g.onContext?.(e, kind); },
  });
  for (const k of ['cfStyle', 'validationAt', 'validate', 'canEdit', 'onClear', 'onListButton', 'linkAt']) if (g[k]) pane[k] = g[k];
  pane.onZoomWheel = g.onZoomWheel;
  pane.zoom = g.zoom; pane.scrollX = g.scrollX; pane.scrollY = g.scrollY;
  mirror(g, pane);
  // lo que cambia en la cuadrícula principal se ve también en el otro panel
  const draw0 = g.draw.bind(g); g.draw = () => { draw0(); if (split) { if (pane.zoom !== g.zoom) { pane.zoom = g.zoom; pane.updateSpacer(); } mirror(g, pane); pane.requestDraw(); } };
  const inv0 = g.invalidate.bind(g); g.invalidate = () => { inv0(); pane.invalidate(); };
  const tm0 = g.touchMeta.bind(g); g.touchMeta = () => { tm0(); pane.touchMeta(); };
  split = { pane, wrap, host, bar, dir, restore: () => { g.draw = draw0; g.invalidate = inv0; g.touchMeta = tm0; } };
  // arrastrar la barra de división
  bar.addEventListener('mousedown', (e0) => {
    e0.preventDefault(); const r = wrap.getBoundingClientRect();
    const mv = (ev) => { const f = dir === 'h' ? (ev.clientY - r.top) / r.height : (ev.clientX - r.left) / r.width; wrap.style.setProperty('--split', `${Math.max(0.12, Math.min(0.88, f)) * 100}%`); };
    const up = () => { removeEventListener('mousemove', mv); removeEventListener('mouseup', up); };
    addEventListener('mousemove', mv); addEventListener('mouseup', up);
  });
  // el panel nuevo empieza en la fila (o columna) activa, como la división de Excel
  requestAnimationFrame(() => {
    const p = pane.prefix(); const { fr, fc } = pane.frozen();
    if (dir === 'h') pane.scrollY = Math.max(0, p.ry[Math.max(fr, g.sel.r)] - p.ry[fr]); else pane.scrollX = Math.max(0, p.cx[Math.max(fc, g.sel.c)] - p.cx[fc]);
    pane.syncScroll(); pane.draw(); g.syncScroll(); g.draw(); // mover el lienzo en la página reinicia su barra de desplazamiento
  });
  syncButtons();
  toast(t('Ventana dividida: cada panel se desplaza por separado. Vuelve a pulsar Dividir para quitar la división.'));
}
function mirror(from, to) { to.sel = { ...from.sel }; to.range = { ...from.range }; to.anchor = { ...from.anchor }; to.areas = from.areas.map((x) => ({ ...x })); }
export function unsplit() {
  if (!split) return;
  const { wrap, host, pane, restore } = split;
  if (pane.editing) pane.commitEdit(null);
  restore(); split = null;
  wrap.replaceWith(host);
  requestAnimationFrame(() => C.grid.syncScroll());
  C.grid.draw(); syncButtons();
  void pane;
}
export const isSplit = () => !!split;

// ================================================================ Ventana: organizar, ocultar, mostrar, cambiar
const winApi = (op, args) => (api?.win ? api.win(op, args) : Promise.resolve(null));
export async function arrangeAll() {
  const v = await form('Organizar ventanas', [
    { name: 'mode', label: 'Organizar', type: 'select', value: 'tile', options: [['tile', 'Mosaico'], ['horizontal', 'Horizontal'], ['vertical', 'Vertical'], ['cascade', 'Cascada']] },
    { name: 'onlyApp', label: 'Solo las ventanas de Calcula Datos', type: 'checkbox', value: false },
  ], 'Aceptar');
  if (!v) return;
  const n = await winApi('arrange', { mode: v.mode, onlyApp: v.onlyApp });
  if (n === 1) toast(t('Solo hay una ventana abierta.'));
}
export async function hideWindow() {
  const list = (await winApi('list')) || [];
  if (list.length <= 1 && !api?.win) { toast(t('No disponible aquí.')); return; }
  toast(t('Ventana oculta. Para volver a verla usa Vista → Mostrar en otra ventana o abre la app desde Mi Oficina MX.'));
  setTimeout(() => winApi('hide'), 400);
}
export async function unhideWindow() {
  const hidden = ((await winApi('list')) || []).filter((w) => !w.visible);
  if (!hidden.length) { toast(t('No hay ventanas ocultas.')); return; }
  const v = await form('Mostrar', [{ name: 'id', label: 'Mostrar la ventana', type: 'select', value: String(hidden[0].id), options: hidden.map((w) => [String(w.id), `${w.doc} — ${w.appName}`]) }], 'Aceptar');
  if (v) winApi('show', { id: Number(v.id) });
}
export async function switchMenu() {
  const list = ((await winApi('list')) || []).filter((w) => w.visible);
  return list.length ? list.map((w, i) => ({ label: `${w.me ? '✓ ' : ''}${i + 1} ${w.doc} — ${w.appName}`, run: () => winApi('focus', { id: w.id }) })) : [{ label: t('No hay otras ventanas'), run: () => {} }];
}

// ---------------- Ver en paralelo y desplazamiento sincrónico
const side = { on: false, sync: false, quietUntil: 0 };
export async function sideBySide() {
  if (side.on) { await winApi('endSideBySide'); side.on = false; side.sync = false; syncButtons(); return; }
  const others = ((await winApi('list')) || []).filter((w) => !w.me && w.visible);
  if (!others.length) { toast(t('Abre otro libro u otra ventana para verlos en paralelo.')); return; }
  let id = others[0].id;
  if (others.length > 1) {
    const v = await form('Comparar en paralelo', [{ name: 'id', label: 'Comparar en paralelo con', type: 'select', value: String(id), options: others.map((w) => [String(w.id), `${w.doc} — ${w.appName}`]) }], 'Aceptar');
    if (!v) return; id = Number(v.id);
  }
  if (await winApi('sideBySide', { id, on: true })) { side.on = true; side.sync = true; syncButtons(); }
}
export async function toggleSyncScroll() {
  if (!side.on) { toast(t('Primero elige Ver en paralelo.')); return; }
  side.sync = !side.sync; await winApi('sync', { on: side.sync }); syncButtons();
}
export function resetWindowPosition() { if (!side.on) { toast(t('Primero elige Ver en paralelo.')); return; } winApi('resetSideBySide'); }
function sendScroll() {
  if (sendScroll.raf) return;
  sendScroll.raf = requestAnimationFrame(() => {
    sendScroll.raf = 0; const g = C.grid; const p = g.prefix(); const { fr, fc } = g.frozen();
    winApi('scroll', { data: { r: g.bsearch(p.ry, p.ry[fr] + g.scrollY), c: g.bsearch(p.cx, p.cx[fc] + g.scrollX) } });
  });
}
function onWinEvent(m) {
  if (m.type === 'side') { side.on = !!m.on; side.sync = !!m.on; syncButtons(); }
  else if (m.type === 'sync') { side.sync = !!m.on; syncButtons(); }
  else if (m.type === 'scroll' && m.data) {
    const g = C.grid; const p = g.prefix(); const { fr, fc } = g.frozen();
    side.quietUntil = performance.now() + 200;
    g.scrollY = Math.max(0, p.ry[Math.max(fr, Math.min(m.data.r, C.wb.sheet.nRows - 1))] - p.ry[fr]);
    g.scrollX = Math.max(0, p.cx[Math.max(fc, Math.min(m.data.c, C.wb.sheet.nCols - 1))] - p.cx[fc]);
    g.syncScroll(); g.draw();
  }
}

// ---------------- Pantalla completa (Ctrl+Mayús+F1)
export function fullScreen(on) {
  const want = on == null ? !document.body.classList.contains('x-fullscreen') : !!on;
  document.body.classList.toggle('x-fullscreen', want);
  winApi('fullscreen', { on: want });
  if (want) toast(t('Pantalla completa: pulsa Esc para salir.'));
  dispatchEvent(new Event('resize')); syncButtons();
}

// ================================================================ Macros (grabadora de pasos)
// Graba lo que haces (selecciones, lo que escribes en las celdas y los comandos de la cinta) y lo
// repite después. Se guarda en el libro como una lista de pasos, sin código, así que es segura.
const macros = () => C.wb.x22?.macros || [];
const setMacros = (label, list) => C.act(t(label), () => { C.wb.x22 = { ...(C.wb.x22 || {}), macros: list }; }, { hf: false });
let rec = null; // { name, relative, steps, base, lastSel }
const NO_REC = new Set(['undo', 'redo', 'recordMacro', 'stopMacro', 'macros', 'relRefs', 'findText', 'navPane', 'macrosMenu']);
const selOf = () => { const g = C.grid.range; return { r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 }; };
const rel = (g) => (rec.relative ? { r1: g.r1 - rec.base.r, c1: g.c1 - rec.base.c, r2: g.r2 - rec.base.r, c2: g.c2 - rec.base.c } : g);
function noteSel() {
  const g = selOf(); const key = JSON.stringify(g);
  if (key !== rec.lastSel) { rec.steps.push({ t: 'sel', ...rel(g), sheet: C.wb.sheet.name }); rec.lastSel = key; }
}
export function recordCommand(cmd, arg) {
  if (!rec || NO_REC.has(cmd)) return;
  if (arg != null && !['string', 'number', 'boolean'].includes(typeof arg)) arg = null; // el botón de la cinta no se guarda
  noteSel(); rec.steps.push({ t: 'cmd', cmd, ...(arg != null ? { arg } : {}) }); updateRecBadge();
}
export function hookEditing() {
  const g = C.grid; const ce = g.commitEdit.bind(g);
  g.commitEdit = (move) => {
    const ed = rec && g.editing ? { r: g.editing.r, c: g.editing.c, v: g.editor.value } : null;
    const r = ce(move);
    if (ed && !g.editing) { const p = rec.relative ? { dr: ed.r - rec.base.r, dc: ed.c - rec.base.c } : { r: ed.r, c: ed.c }; rec.steps.push({ t: 'set', ...p, v: ed.v, sheet: C.wb.sheet.name }); rec.lastSel = null; updateRecBadge(); }
    return r;
  };
}
let badge = null;
function updateRecBadge() {
  if (!rec) { badge?.remove(); badge = null; return; }
  if (!badge) { badge = h('button', { class: 'x-recbadge', title: t('Detener grabación'), onclick: () => stopRecording() }); C.shell.status.prepend(badge); }
  badge.replaceChildren(h('i'), ` ${tf('Grabando «{0}» · {1} pasos', rec.name, rec.steps.length)} `, h('b', {}, t('Detener')));
}
export async function startRecording() {
  if (rec) return stopRecording();
  const n = macros().length + 1;
  const v = await form('Grabar macro', [
    { name: 'name', label: 'Nombre de la macro', value: `Macro${n}` },
    { name: 'key', label: 'Tecla de método abreviado: Ctrl+Mayús+Alt+ (una letra, opcional)', value: '' },
    { name: 'desc', label: 'Descripción', value: '' },
    { name: 'relative', label: 'Usar referencias relativas (repetir a partir de la celda activa)', type: 'checkbox', value: LS.get('calcula.relRefs', false) },
  ], 'Aceptar');
  if (!v) return;
  const name = (v.name || '').trim().replace(/\s+/g, '_') || `Macro${n}`;
  if (macros().some((m) => m.name.toLowerCase() === name.toLowerCase()) && !(await modal({ title: t('Grabar macro'), body: h('p', {}, tf('Ya existe una macro llamada {0}. ¿Reemplazarla?', name)), buttons: [{ label: 'Cancelar', value: false }, { label: 'Reemplazar', value: true, primary: true }] }))) return;
  LS.set('calcula.relRefs', !!v.relative); syncButtons();
  rec = { name, key: (v.key || '').trim().toUpperCase().slice(0, 1).replace(/[^A-Z]/, ''), desc: v.desc || '', relative: !!v.relative, steps: [], base: { ...C.grid.sel }, lastSel: v.relative ? JSON.stringify(selOf()) : null };
  updateRecBadge(); syncButtons();
  toast(t('Grabando: lo que hagas en la hoja se guardará en la macro. Pulsa Detener grabación al terminar.'));
}
export function stopRecording() {
  if (!rec) { toast(t('No se está grabando ninguna macro.')); return; }
  const m = { name: rec.name, key: rec.key || undefined, desc: rec.desc || undefined, relative: rec.relative, steps: rec.steps, created: new Date().toISOString() };
  rec = null; updateRecBadge(); syncButtons();
  if (!m.steps.some((s) => s.t !== 'sel')) { toast(t('La macro no tenía pasos y no se guardó.')); return; }
  setMacros('Grabar macro', [...macros().filter((x) => x.name.toLowerCase() !== m.name.toLowerCase()), m]);
  toast(tf('Macro {0} guardada con {1} pasos.', m.name, m.steps.length));
}
export async function runMacro(m) {
  if (rec) { toast(t('Detén la grabación antes de ejecutar una macro.'), { error: true }); return; }
  const base = { ...C.grid.sel };
  const abs = (s) => (m.relative ? { r1: base.r + s.r1, c1: base.c + s.c1, r2: base.r + s.r2, c2: base.c + s.c2 } : { r1: s.r1, c1: s.c1, r2: s.r2, c2: s.c2 });
  const sheetIdx = (name) => { const i = C.wb.sheets.findIndex((x) => x.name === name); return i; };
  let n = 0;
  try {
    for (const s of m.steps) {
      if (s.t === 'sel') {
        if (!m.relative && s.sheet) { const i = sheetIdx(s.sheet); if (i >= 0 && i !== C.wb.active) C.switchSheet(i); }
        const g = abs(s); if (g.r1 < 0 || g.c1 < 0) throw new Error(t('La macro se sale de la hoja desde esta celda.'));
        C.grid.selectRange(g);
      } else if (s.t === 'set') {
        const r = m.relative ? base.r + s.dr : s.r, c = m.relative ? base.c + s.dc : s.c;
        if (r < 0 || c < 0) throw new Error(t('La macro se sale de la hoja desde esta celda.'));
        C.act(tf('Macro {0}', m.name), () => C.wb.setInput(r, c, s.v));
        C.grid.select(r, c, false, { scroll: false });
      } else if (s.t === 'cmd') await C.onCommand(s.cmd, s.arg);
      n++;
    }
  } catch (e) { toast(tf('La macro {0} se detuvo en el paso {1}: {2}', m.name, n + 1, e.message), { error: true, ms: 7000 }); }
  C.refreshCharts?.(); C.grid.draw(); C.refresh(); C.shell.markDirty();
}
const stepText = (s) => (s.t === 'sel' ? tf('Seleccionar {0}', s.r1 === s.r2 && s.c1 === s.c2 ? `${s.r1},${s.c1}` : `${s.r1},${s.c1} : ${s.r2},${s.c2}`) : s.t === 'set' ? tf('Escribir «{0}»', s.v) : tf('Comando {0}{1}', s.cmd, s.arg != null ? ` (${s.arg})` : ''));
const stepTextAbs = (m, s) => (m.relative ? stepText(s) : s.t === 'sel' ? tf('Seleccionar {0}', rangeStr({ r1: s.r1, c1: s.c1, r2: s.r2, c2: s.c2 })) : s.t === 'set' ? tf('Escribir «{0}» en {1}', s.v, addr(s.r, s.c)) : stepText(s));
export async function macrosDialog() {
  const list = h('div', { class: 'x-macros' }); let selName = macros()[0]?.name || null; let runIt = null;
  const steps = h('ol', { class: 'x-msteps no-i18n' });
  const draw = () => {
    const ms = macros();
    list.replaceChildren(...(ms.length ? ms.map((m) => h('button', { class: `x-mitem no-i18n${m.name === selName ? ' on' : ''}`, onclick: () => { selName = m.name; draw(); }, ondblclick: () => { runIt = m; list.closest('.modal')?.querySelector('.btn.primary')?.click(); } }, h('b', {}, m.name), h('small', {}, `${tf('{0} pasos', m.steps.length)}${m.key ? ` · Ctrl+Mayús+Alt+${m.key}` : ''}${m.relative ? ` · ${t('relativa')}` : ''}${m.desc ? ` · ${m.desc}` : ''}`))) : [h('p', { class: 'x1-muted' }, t('Este libro no tiene macros. Usa Grabar macro para crear una.'))]));
    const m = ms.find((x) => x.name === selName);
    steps.replaceChildren(...(m ? m.steps.map((s) => h('li', {}, stepTextAbs(m, s))) : []));
  };
  const btn = (label, fn) => h('button', { class: 'btn', onclick: fn }, t(label));
  const tools = h('div', { class: 'x-mtools' },
    btn('Eliminar', () => { if (!selName) return; setMacros('Eliminar macro', macros().filter((x) => x.name !== selName)); selName = macros()[0]?.name || null; draw(); }),
    btn('Cambiar nombre…', async () => { const m = macros().find((x) => x.name === selName); if (!m) return; const v = await form('Cambiar nombre', [{ name: 'name', label: 'Nombre nuevo', value: m.name }, { name: 'key', label: 'Tecla: Ctrl+Mayús+Alt+', value: m.key || '' }, { name: 'desc', label: 'Descripción', value: m.desc || '' }], 'Aceptar'); if (!v) return; const nm = v.name.trim().replace(/\s+/g, '_') || m.name; setMacros('Cambiar nombre', macros().map((x) => (x === m ? { ...m, name: nm, key: v.key.trim().toUpperCase().slice(0, 1).replace(/[^A-Z]/, '') || undefined, desc: v.desc || undefined } : x))); selName = nm; draw(); }),
    btn('Grabar macro…', () => { list.closest('.modal')?.querySelector('.btn:not(.primary)')?.click(); setTimeout(startRecording, 50); }));
  draw();
  const r = await modal({ title: t('Macros'), width: '640px', body: h('div', { class: 'x-mbox' }, h('div', {}, h('b', {}, t('Macros de este libro')), list, tools), h('div', {}, h('b', {}, t('Pasos')), steps)), buttons: [{ label: 'Cerrar', value: null }, { label: 'Ejecutar', primary: true, value: true }] });
  const m = runIt || (r && macros().find((x) => x.name === selName));
  if (m) await runMacro(m);
}
export const macrosMenu = () => [
  { label: 'Ver macros…', icon: 'layout', kbd: 'Alt+F8', run: () => macrosDialog() },
  { label: rec ? 'Detener grabación' : 'Grabar macro…', icon: rec ? 'close' : 'record', run: () => (rec ? stopRecording() : startRecording()) },
  { label: `${LS.get('calcula.relRefs', false) ? '✓ ' : ''}Usar referencias relativas`, run: () => toggleRelRefs() },
  ...(macros().length ? ['-', ...macros().map((m) => ({ label: `▶ ${m.name}`, run: () => runMacro(m) }))] : []),
];
export const isRecording = () => !!rec;
export { dropdown };
