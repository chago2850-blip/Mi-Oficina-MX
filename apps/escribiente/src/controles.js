// Escribiente — Controles de contenido (formularios) y Restringir edición, como en Word (pestaña
// Programador y Revisar > Proteger). Un control es un <span class="cc" data-cc="…"> dentro del texto:
//   rich (texto enriquecido), text (texto sin formato), check (casilla), combo (cuadro combinado),
//   drop (lista desplegable) y date (selector de fecha).
// Datos: data-title, data-tag, data-ph (texto del marcador de posición), data-empty="1" mientras muestra
// el marcador, data-items (JSON [[texto, valor]…]), data-value, data-fmt y data-date (AAAA-MM-DD) del
// selector de fecha, data-checked de la casilla y data-lock (sdt | content | both).
// Restringir edición: state.protect = { mode: forms | readonly | comments | track, salt, hash }. Con
// «Rellenando formularios» solo se pueden llenar los controles; con «Sin cambios» solo las excepciones
// (span.perm); con «Comentarios» solo se comenta; con «Cambios controlados» todo cambio queda marcado.
// La contraseña es opcional y se guarda como SHA-256 con sal. GPL-3.0
import { h, toast, form, t, tf, dropdown, closeDropdown, modal } from '../../shared/office.js';

let C = null; // { editor, state, shell, insertHTMLAtCursor, restoreSelection, saveSelection, schedulePaginate, setTrack }
const dirty = () => { C.shell.markDirty(); C.schedulePaginate(); };

export const TYPES = [
  ['rich', 'Control de contenido de texto enriquecido'], ['text', 'Control de contenido de texto sin formato'],
  ['check', 'Control de contenido de casilla'], ['combo', 'Control de contenido de cuadro combinado'],
  ['drop', 'Control de contenido de lista desplegable'], ['date', 'Control de contenido de selector de fecha'],
];
export const MODES = [['forms', 'Rellenando formularios'], ['readonly', 'Sin cambios (solo lectura)'], ['comments', 'Comentarios'], ['track', 'Cambios controlados']];
const EDITABLE = new Set(['rich', 'text', 'combo']);
const CHECK_ON = '☒'; const CHECK_OFF = '☐';
export const DATE_FMTS = ['dd/MM/yyyy', 'd/M/yyyy', 'dd-MM-yyyy', 'yyyy-MM-dd', "d 'de' MMMM 'de' yyyy", "dddd, d 'de' MMMM 'de' yyyy", 'MMMM yyyy'];
const defaultPh = (type) => t(type === 'date' ? 'Haga clic aquí o pulse para escribir una fecha.' : type === 'drop' || type === 'combo' ? 'Elija un elemento.' : 'Haga clic o pulse aquí para escribir texto.');

// ---------------------------------------------------------------- utilidades
const ccOf = (n) => (n?.nodeType === 3 ? n.parentElement : n)?.closest?.('.cc') || null;
export const items = (el) => { try { const v = JSON.parse(el.dataset.items || '[]'); return Array.isArray(v) ? v.map((x) => (Array.isArray(x) ? x : [String(x), String(x)])) : []; } catch { return []; } };
const locked = (el, what) => { const l = el?.dataset.lock || ''; return l === 'both' || l === what; };
const MONTHS = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const DAYS = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
export function formatDate(iso, fmt = 'dd/MM/yyyy') {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso || ''); if (!m) return '';
  const y = +m[1]; const mo = +m[2]; const d = +m[3]; const wd = new Date(y, mo - 1, d).getDay();
  const en = document.documentElement.lang === 'en';
  const MN = en ? ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'] : MONTHS;
  const DN = en ? ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'] : DAYS;
  return fmt.replace(/'([^']*)'|dddd|ddd|dd|d|MMMM|MMM|MM|M|yyyy|yy/g, (tk, lit) => {
    if (lit !== undefined) return lit;
    switch (tk) {
      case 'dddd': return DN[wd]; case 'ddd': return DN[wd].slice(0, 3); case 'dd': return String(d).padStart(2, '0'); case 'd': return String(d);
      case 'MMMM': return MN[mo - 1]; case 'MMM': return MN[mo - 1].slice(0, 3); case 'MM': return String(mo).padStart(2, '0'); case 'M': return String(mo);
      case 'yyyy': return String(y); case 'yy': return String(y).slice(-2); default: return tk;
    }
  });
}
const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };

// formato de fecha de Word (dd/MM/yyyy) ↔ código de LibreOffice (DD/MM/YYYY)
export const dateFmtToLo = (f) => String(f || 'dd/MM/yyyy').replace(/'([^']*)'|dddd|ddd|dd|d|yyyy|yy/g, (tk, lit) => (lit !== undefined ? `"${lit}"` : { dddd: 'NNNN', ddd: 'NN', dd: 'DD', d: 'D', yyyy: 'YYYY', yy: 'YY' }[tk]));
export const dateFmtFromLo = (f) => String(f || 'DD/MM/YYYY').replace(/"([^"]*)"|'([^']*)'|NNNN|NN|DD|D|YYYY|YY/gi, (tk, lit, lit2) => (lit !== undefined || lit2 !== undefined ? `'${lit ?? lit2}'` : { NNNN: 'dddd', NN: 'ddd', DD: 'dd', D: 'd', YYYY: 'yyyy', YY: 'yy' }[tk.toUpperCase()]));
// HTML de un control importado: at = { cc, title, tag, lock, empty, items, value, date, fmt, checked }
export function ccHtml(at, inner) {
  const a = { ...at }; const esc2 = (v) => String(v).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
  const text = inner.replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
  if (a.empty) a.ph = text;
  if ((a.cc === 'drop' || a.cc === 'combo') && a.value == null && !a.empty) { try { const it = JSON.parse(a.items).find((q) => q[0] === text); if (it) a.value = it[1]; } catch { /* */ } }
  return `<span class="cc" ${Object.entries(a).filter(([, v]) => v != null).map(([k, v]) => `data-${k}="${esc2(v)}"`).join(' ')}>${a.cc === 'check' ? '' : inner}</span>`;
}
// pinta el contenido de un control según sus datos
export function render(el) {
  const ty = el.dataset.cc;
  if (ty === 'check') { el.textContent = el.dataset.checked === '1' ? CHECK_ON : CHECK_OFF; el.setAttribute('role', 'checkbox'); el.setAttribute('aria-checked', el.dataset.checked === '1' ? 'true' : 'false'); }
  else if (ty === 'date') { const txt = formatDate(el.dataset.date, el.dataset.fmt || 'dd/MM/yyyy'); if (txt) { el.textContent = txt; delete el.dataset.empty; } else { el.textContent = el.dataset.ph || defaultPh(ty); el.dataset.empty = '1'; } }
  else if (ty === 'drop') { const v = el.dataset.value; const it = items(el).find((x) => x[1] === v); if (it) { el.textContent = it[0]; delete el.dataset.empty; } else if (!el.dataset.empty && el.textContent) { /* texto importado */ } else { el.textContent = el.dataset.ph || defaultPh(ty); el.dataset.empty = '1'; } }
  if (!EDITABLE.has(ty)) el.contentEditable = 'false'; else el.removeAttribute('contenteditable');
  if (el.dataset.title) el.title = el.dataset.title; else el.removeAttribute('title');
}
export function renderAll(root = C.editor) { root.querySelectorAll('.cc').forEach(render); applyProtection(); }

// ---------------------------------------------------------------- insertar
let nextId = 1;
const newId = () => { const used = new Set([...C.editor.querySelectorAll('.cc[data-id]')].map((x) => x.dataset.id)); while (used.has(String(nextId))) nextId++; return String(nextId++); };
export function insertControl(type) {
  if (C.state.protect) { toast('El documento está protegido. Desactiva la protección para agregar controles.'); return; }
  C.restoreSelection();
  const s = getSelection(); const r = s.rangeCount ? s.getRangeAt(0) : null;
  if (!r || !C.editor.contains(r.startContainer)) { toast('Coloca el cursor en el documento.'); return; }
  if (ccOf(r.startContainer)) { toast('No se puede poner un control dentro de otro.'); return; }
  const el = document.createElement('span'); el.className = 'cc'; el.dataset.cc = type; el.dataset.id = newId();
  const sel = r.collapsed ? '' : r.toString();
  if (type === 'check') el.dataset.checked = '0';
  else if (type === 'drop' || type === 'combo') { el.dataset.items = JSON.stringify([[t('Elija un elemento.'), '']]); }
  else if (type === 'date') el.dataset.fmt = 'dd/MM/yyyy';
  if (EDITABLE.has(type) && sel) { el.append(r.extractContents()); if (type === 'text') el.textContent = el.textContent; }
  else if (type !== 'check') { if (!r.collapsed) r.deleteContents(); el.textContent = defaultPh(type); el.dataset.empty = '1'; }
  else if (!r.collapsed) r.deleteContents();
  r.insertNode(el); render(el);
  // cursor después del control (con un espacio de texto para poder seguir escribiendo)
  const after = document.createTextNode('\u200B'); el.after(after);
  const a = document.createRange(); a.setStart(after, 1); a.collapse(true); s.removeAllRanges(); s.addRange(a);
  C.saveSelection(); dirty();
  return el;
}

// ---------------------------------------------------------------- propiedades
export function current() { C.restoreSelection(); const s = getSelection(); return s.rangeCount ? ccOf(s.anchorNode) || (selectedCc && C.editor.contains(selectedCc) ? selectedCc : null) : selectedCc; }
let selectedCc = null;
export async function propertiesDialog(el = current()) {
  if (!el) { toast('Coloca el cursor en un control de contenido.'); return; }
  if (C.state.protect) { toast('El documento está protegido.'); return; }
  const ty = el.dataset.cc; const d = el.dataset;
  const lock = d.lock || '';
  const fields = [
    { type: 'note', label: t(TYPES.find((x) => x[0] === ty)?.[1] || '') },
    { name: 'title', label: 'Título', value: d.title || '' },
    { name: 'tag', label: 'Etiqueta', value: d.tag || '' },
    ...(ty !== 'check' ? [{ name: 'ph', label: 'Texto del marcador de posición', value: d.ph || defaultPh(ty) }] : []),
    { name: 'lockSdt', label: 'No se puede eliminar el control de contenido', type: 'checkbox', value: lock === 'sdt' || lock === 'both' },
    { name: 'lockContent', label: 'No se puede editar el contenido', type: 'checkbox', value: lock === 'content' || lock === 'both' },
    ...(ty === 'drop' || ty === 'combo' ? [{ name: 'items', label: 'Elementos de la lista (uno por línea; «texto|valor» si el valor es distinto)', type: 'textarea', rows: 6, value: items(el).map(([a, b]) => (a === b ? a : `${a}|${b}`)).join('\n') }] : []),
    ...(ty === 'date' ? [{ name: 'fmt', label: 'Mostrar la fecha así', type: 'select', value: d.fmt || 'dd/MM/yyyy', options: DATE_FMTS.map((f) => [f, `${f.replace(/'/g, '')}  →  ${formatDate(today(), f)}`]) }] : []),
    ...(ty === 'check' ? [{ name: 'checked', label: 'Marcada', type: 'checkbox', value: d.checked === '1' }] : []),
  ];
  const v = await form('Propiedades del control de contenido', fields);
  if (!v) return;
  for (const k of ['title', 'tag']) { if (v[k]) d[k] = v[k]; else delete d[k]; }
  if ('ph' in v) { const ph = v.ph && v.ph !== defaultPh(ty) ? v.ph : ''; if (ph) d.ph = ph; else delete d.ph; if (d.empty) el.textContent = ph || defaultPh(ty); }
  const lk = v.lockSdt && v.lockContent ? 'both' : v.lockSdt ? 'sdt' : v.lockContent ? 'content' : ''; if (lk) d.lock = lk; else delete d.lock;
  if ('items' in v) d.items = JSON.stringify(String(v.items).split('\n').map((l) => l.trim()).filter(Boolean).map((l) => { const [a, b] = l.split('|'); return [a.trim(), (b ?? a).trim()]; }));
  if ('fmt' in v) d.fmt = v.fmt;
  if ('checked' in v) d.checked = v.checked ? '1' : '0';
  render(el); dirty();
}
export function removeControl(el = current(), keepContent = true) {
  if (!el) return;
  if (keepContent && !el.dataset.empty && EDITABLE.has(el.dataset.cc)) el.replaceWith(...el.childNodes); else el.remove();
  dirty();
}
export function toggleDesign(on = !C.editor.classList.contains('cc-design')) { C.editor.classList.toggle('cc-design', on); return on; }

// ---------------------------------------------------------------- llenar
function setChecked(el, on) { el.dataset.checked = on ? '1' : '0'; render(el); dirty(); }
function pick(el, [label, value]) {
  el.dataset.value = value; delete el.dataset.empty; el.textContent = label; render(el); dirty();
}
function openList(el) {
  const its = items(el).filter(([a, b]) => b !== '' || a !== t('Elija un elemento.'));
  if (!its.length) { toast('La lista no tiene elementos. Agrégalos en Propiedades.'); return; }
  dropdown(el, its.map((it) => ({ label: it[0], run: () => pick(el, it) })));
}
function openDate(el) {
  const inp = h('input', { type: 'date', value: el.dataset.date || today() });
  const box = h('div', { class: 'cc-datebox' }, inp,
    h('button', { class: 'btn', onclick: () => { closeDropdown(); el.dataset.date = today(); render(el); dirty(); } }, t('Hoy')),
    h('button', { class: 'btn', onclick: () => { closeDropdown(); delete el.dataset.date; render(el); dirty(); } }, t('Borrar')));
  inp.addEventListener('change', () => { if (!inp.value) return; el.dataset.date = inp.value; closeDropdown(); render(el); dirty(); });
  dropdown(el, box); setTimeout(() => inp.focus(), 0);
}
export function activate(el) {
  if (!el || locked(el, 'content')) { if (el) toast('El contenido de este control está bloqueado.'); return; }
  const ty = el.dataset.cc;
  if (ty === 'check') setChecked(el, el.dataset.checked !== '1');
  else if (ty === 'drop' || ty === 'combo') openList(el);
  else if (ty === 'date') openDate(el);
}
// el marcador de posición se selecciona completo al entrar, para que lo escrito lo reemplace
function selectAllIn(el) { const r = document.createRange(); r.selectNodeContents(el); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
function fillEmpty(el) {
  if (!el.dataset.empty) return;
  delete el.dataset.empty; el.textContent = '\u200B';
  const r = document.createRange(); r.setStart(el.firstChild, 1); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
}
function refillIfEmpty(el) {
  if (!el?.isConnected || !EDITABLE.has(el.dataset.cc)) return;
  if (!el.textContent.replace(/\u200B/g, '').length && !el.querySelector('img')) { el.textContent = el.dataset.ph || defaultPh(el.dataset.cc); el.dataset.empty = '1'; }
}
const controls = () => [...C.editor.querySelectorAll('.cc')];
function focusControl(el) {
  el.scrollIntoView({ block: 'nearest' });
  if (EDITABLE.has(el.dataset.cc)) { el.focus?.(); if (el.dataset.empty) selectAllIn(el); else { const r = document.createRange(); r.selectNodeContents(el); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); } }
  else { const r = document.createRange(); r.selectNode(el); const s = getSelection(); s.removeAllRanges(); s.addRange(r); selectedCc = el; }
  C.saveSelection();
}
export function nextControl(dir = 1) {
  const all = controls().filter((x) => !locked(x, 'content')); if (!all.length) return null;
  const cur = current();
  let i = cur ? all.indexOf(cur) : -1;
  if (i < 0) { const s = getSelection(); const node = s.rangeCount ? s.getRangeAt(0).startContainer : null; i = node ? all.findIndex((x) => node.compareDocumentPosition(x) & Node.DOCUMENT_POSITION_FOLLOWING) - (dir > 0 ? 1 : 0) : -1; }
  const n = all[(i + dir + all.length) % all.length];
  focusControl(n); return n;
}

// ---------------------------------------------------------------- restringir edición
async function sha(text) { const b = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text)); return [...new Uint8Array(b)].map((x) => x.toString(16).padStart(2, '0')).join(''); }
export async function protect(mode, password = '') {
  const p = { mode };
  if (password) { p.salt = [...crypto.getRandomValues(new Uint8Array(8))].map((x) => x.toString(16).padStart(2, '0')).join(''); p.hash = await sha(p.salt + password); }
  C.state.protect = p;
  if (mode === 'track' && !C.state.track) C.setTrack(true);
  applyProtection(); C.shell.markDirty();
  toast(tf('Protección activada: {0}.', t(MODES.find((m) => m[0] === mode)?.[1] || mode)));
}
export async function unprotect(password = '') {
  const p = C.state.protect; if (!p) return true;
  if (p.hash && (await sha((p.salt || '') + password)) !== p.hash) { toast('La contraseña no es correcta.', { error: true }); return false; }
  C.state.protect = null; applyProtection(); C.shell.markDirty(); toast('Protección desactivada.');
  return true;
}
export function applyProtection() {
  const p = C.state.protect; const ed = C.editor;
  ed.classList.toggle('protected', !!p); ed.dataset.protect = p?.mode || '';
  if (!p || p.mode === 'track') ed.contentEditable = 'true';
  else {
    // solo se escribe dentro de los controles (formularios) o de las excepciones (span.perm)
    ed.contentEditable = 'false';
    ed.querySelectorAll('.cc').forEach((el) => { if (EDITABLE.has(el.dataset.cc)) { if (p.mode === 'forms' && !locked(el, 'content')) el.contentEditable = 'true'; else el.removeAttribute('contenteditable'); } });
    ed.querySelectorAll('.perm').forEach((el) => { el.contentEditable = p.mode === 'readonly' ? 'true' : 'inherit'; });
  }
  if (!p) ed.querySelectorAll('.cc').forEach((el) => { if (EDITABLE.has(el.dataset.cc)) el.removeAttribute('contenteditable'); });
  if (!p) ed.querySelectorAll('.perm').forEach((el) => el.removeAttribute('contenteditable'));
  renderPane();
}
// comandos que se permiten con el documento protegido
const SAFE = /^(find|findText|zoom\w*|wordCount|goTo|readAloud|a11y|navPane|showComments|showChanges|revPrev|revNext|export\w+|focusMode|readingMode|selectAll|undo|redo|protect|spell|thesaurus|translate|docReview|view(Print|Draft|Web|Outline)|multiPage|ol(First|Plain|Close|Expand|Collapse))$/;
const FMT = /^(bold|italic|underline|strikeThrough|superscript|subscript|foreColor|hiliteColor|fontName|fontSize|grow|shrink|removeFormat|changeCase|textFx)$/;
export function allows(cmd) {
  const p = C.state.protect; if (!p) return true;
  if (SAFE.test(cmd)) return true;
  if (p.mode === 'comments' && cmd === 'comment') return true;
  if (p.mode === 'track') return cmd !== 'track';
  // formato dentro de un control de texto enriquecido o de una excepción
  if (FMT.test(cmd)) { C.restoreSelection(); const s = getSelection(); const el = s.rangeCount ? (s.anchorNode?.nodeType === 3 ? s.anchorNode.parentElement : s.anchorNode) : null; if (el?.closest?.('.cc[data-cc="rich"]') || el?.closest?.('.perm')) return true; }
  toast(p.mode === 'forms' ? 'Documento protegido: solo puedes llenar los campos del formulario.' : 'Documento protegido: no se puede modificar.');
  return false;
}
export function markException() {
  if (C.state.protect) return;
  C.restoreSelection(); const s = getSelection(); if (!s.rangeCount || s.isCollapsed) { toast('Selecciona el texto que todos podrán editar.'); return; }
  const r = s.getRangeAt(0); const sp = document.createElement('span'); sp.className = 'perm';
  try { r.surroundContents(sp); } catch { sp.append(r.extractContents()); r.insertNode(sp); }
  dirty(); renderPane();
}
export function clearExceptions() { C.editor.querySelectorAll('.perm').forEach((x) => x.replaceWith(...x.childNodes)); dirty(); renderPane(); }

// panel «Restringir edición»
let pane = null;
export function togglePane(on = !pane) {
  if (!on) { pane?.remove(); pane = null; return; }
  pane = h('aside', { class: 'side-pane protect-pane', role: 'complementary', 'aria-label': t('Restringir edición') });
  document.querySelector('.app-body, .workspace, main')?.append(pane) || document.body.append(pane);
  renderPane();
}
function renderPane() {
  if (!pane) return;
  const p = C.state.protect;
  pane.replaceChildren(h('div', { class: 'pane-head' }, h('b', {}, t('Restringir edición')), h('button', { class: 'btn ghost', 'aria-label': t('Cerrar'), onclick: () => togglePane(false) }, '✕')));
  if (p) {
    pane.append(h('p', {}, tf('Este documento está protegido: {0}.', t(MODES.find((m) => m[0] === p.mode)?.[1] || ''))),
      p.mode === 'forms' ? h('p', { class: 'muted' }, t('Usa Tab para pasar de un campo al siguiente.')) : '',
      h('button', { class: 'btn primary', onclick: async () => { let pw = ''; if (p.hash) { const v = await form('Desproteger documento', [{ name: 'pw', label: 'Contraseña', type: 'password' }]); if (!v) return; pw = v.pw; } await unprotect(pw); } }, t('Suspender la protección')));
    return;
  }
  const sel = h('select', { class: 'prot-mode' }, ...MODES.map(([k, l]) => h('option', { value: k }, t(l))));
  const nEx = C.editor.querySelectorAll('.perm').length;
  pane.append(
    h('p', {}, h('b', {}, '1. '), t('Restricciones de edición: permitir solo este tipo de edición en el documento')), sel,
    h('p', {}, h('b', {}, '2. '), t('Excepciones (opcional): partes que todos pueden editar con «Sin cambios»')),
    h('div', { class: 'row' }, h('button', { class: 'btn', onclick: markException }, t('Marcar la selección')), nEx ? h('button', { class: 'btn', onclick: clearExceptions }, tf('Quitar excepciones ({0})', nEx)) : ''),
    h('p', {}, h('b', {}, '3. '), t('Comenzar a aplicar')),
    h('button', { class: 'btn primary prot-start', onclick: async () => {
      const v = await form('Comenzar a aplicar la protección', [{ name: 'pw', label: 'Contraseña (opcional)', type: 'password' }, { name: 'pw2', label: 'Repita la contraseña', type: 'password' }, { type: 'note', label: 'Sin contraseña, cualquiera puede suspender la protección. En Word la contraseña de Escribiente no se pide.' }], 'Proteger');
      if (!v) return; if (v.pw !== v.pw2) { toast('Las contraseñas no coinciden.', { error: true }); return; }
      await protect(sel.value, v.pw);
    } }, t('Sí, aplicar la protección')));
}

// ---------------------------------------------------------------- eventos del editor
export function init(ctx) {
  C = ctx;
  const ed = C.editor;
  ed.addEventListener('mousedown', (e) => {
    const el = e.target.closest?.('.cc'); selectedCc = el && !EDITABLE.has(el.dataset.cc) ? el : null;
    if (!el) return;
    if (!EDITABLE.has(el.dataset.cc)) { e.preventDefault(); activate(el); const r = document.createRange(); r.selectNode(el); const s = getSelection(); s.removeAllRanges(); s.addRange(r); C.saveSelection(); }
    else if (el.dataset.empty) { e.preventDefault(); if (C.state.protect?.mode !== 'forms') ed.focus({ preventScroll: true }); else el.focus({ preventScroll: true }); selectAllIn(el); C.saveSelection(); }
  }, true);
  ed.addEventListener('beforeinput', (e) => {
    const s = getSelection(); if (!s.rangeCount) return;
    const r = s.getRangeAt(0); const a = ccOf(r.startContainer); const b = ccOf(r.endContainer);
    // controles con el contenido bloqueado, o casillas/listas/fechas: no se escribe dentro
    for (const el of new Set([a, b].filter(Boolean))) {
      if (locked(el, 'content') || !EDITABLE.has(el.dataset.cc)) { if (a === b || !r.collapsed) { e.preventDefault(); e.stopImmediatePropagation(); return; } }
    }
    // borrar un control bloqueado contra eliminación
    if (!r.collapsed && /^(delete|insert)/.test(e.inputType)) {
      const frag = r.cloneContents(); const inside = [...frag.querySelectorAll?.('.cc') || []];
      if (inside.some((x) => locked(x, 'sdt'))) { e.preventDefault(); e.stopImmediatePropagation(); toast('Este control de contenido no se puede eliminar.'); return; }
    }
    if (a && a === b && EDITABLE.has(a.dataset.cc)) {
      if (e.inputType === 'insertParagraph' || (a.dataset.cc !== 'rich' && e.inputType === 'insertLineBreak')) { e.preventDefault(); e.stopImmediatePropagation(); return; }
      if (a.dataset.empty) { if (e.inputType.startsWith('delete')) { e.preventDefault(); e.stopImmediatePropagation(); return; } fillEmpty(a); }
      if (a.dataset.cc === 'text' && /^insertFrom/.test(e.inputType)) { e.preventDefault(); e.stopImmediatePropagation(); const txt = e.dataTransfer?.getData('text/plain') || ''; document.execCommand('insertText', false, txt.replace(/\s*\n\s*/g, ' ')); }
    }
  }, true);
  ed.addEventListener('input', () => { const s = getSelection(); const el = s.rangeCount ? ccOf(s.anchorNode) : null; if (el) { setTimeout(() => refillIfEmpty(el), 0); if (el.dataset.cc === 'text') el.querySelectorAll('*').forEach((x) => { if (x.tagName !== 'BR') x.replaceWith(...x.childNodes); }); } });
  ed.addEventListener('keydown', (e) => {
    const s = getSelection(); const el = s.rangeCount ? ccOf(s.anchorNode) || (selectedCc?.isConnected ? selectedCc : null) : null;
    if (e.key === 'Tab' && C.state.protect?.mode === 'forms') { e.preventDefault(); e.stopImmediatePropagation(); nextControl(e.shiftKey ? -1 : 1); return; }
    if (el && !EDITABLE.has(el.dataset.cc) && (e.key === ' ' || e.key === 'Enter' || (e.altKey && e.key === 'ArrowDown'))) { e.preventDefault(); e.stopImmediatePropagation(); activate(el); }
  }, true);
  // en el modo «Cambios controlados» no se puede desactivar el control de cambios
}
export function setContext(ctx) { Object.assign(C, ctx); }
void modal;
