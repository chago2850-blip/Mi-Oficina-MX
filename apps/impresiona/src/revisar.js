// Impresiona — pestaña Revisar como en PowerPoint: ortografía (F7) en un panel con sugerencias del
// diccionario de español, sinónimos, traducir diapositivas, leer en voz alta, comprobar accesibilidad
// con orden de lectura, comentarios con respuestas (se guardan también como comentarios de PowerPoint)
// y contar palabras. GPL-3.0
import { h, toast, modal, api, t, tf, icon, esc } from '../../shared/office.js';
import { tabbed, field, sel } from '../../shared/dialogs.js';

let C = null; // { getPres, cur, goto, slide, commit, select, selObjs, renderAll, theme, shell, stageWrap, uid, startEditing, stopEditing, editingId, objName, nameDialog, tblOpts }
export function init(ctx) { C = ctx; }
const P = () => C.getPres();

// ================================================================ panel lateral (uno a la vez)
let panel = null; let panelKind = '';
export function openPanel(kind, title, body, onClose) {
  if (!panel) { panel = h('aside', { class: 'animpanel rv-panel', hidden: true }); C.stageWrap().parentElement.append(panel); }
  panel.hidden = false; panelKind = kind; panel._onClose = onClose;
  panel.replaceChildren(h('div', { class: 'sp-head' }, h('b', {}, t(title)), h('button', { class: 'rb sm', title: t('Cerrar'), html: icon('close', 16), onclick: () => closePanel() })), body);
  ['spell', 'thesaurus', 'a11y', 'comments', 'designer'].forEach((k) => C.shell.ribbon.setOn(k === 'comments' ? 'showComments' : k === 'a11y' ? 'a11yCheck' : k, k === kind));
  return panel;
}
export function closePanel() {
  if (!panel || panel.hidden) return;
  const f = panel._onClose; panel._onClose = null; panel.hidden = true; panelKind = '';
  ['spell', 'thesaurus', 'a11yCheck', 'showComments', 'designer'].forEach((k) => C.shell.ribbon.setOn(k, false));
  f?.();
}
export const panelOpen = (kind) => !!panel && !panel.hidden && (!kind || panelKind === kind);
// se llama cuando cambia la diapositiva o el contenido
export function refresh() {
  if (!panelOpen()) return;
  if (panelKind === 'comments') renderComments();
  if (panelKind === 'a11y') renderA11y();
}

// ================================================================ texto de la presentación
// unidades de texto: cuadros con HTML, celdas de tabla y notas del orador
function units() {
  const out = [];
  P().slides.forEach((s, si) => {
    for (const o of s.objects) {
      if (o.html) out.push({ si, oid: o.id, kind: 'html' });
      if (o.type === 'table') o.rows.forEach((row, r) => row.forEach((c, ci) => { if (!c.hidden && c.text) out.push({ si, oid: o.id, kind: 'cell', r, c: ci }); }));
    }
    if (s.notes) out.push({ si, kind: 'notes' });
  });
  return out;
}
const objOf = (u) => P().slides[u.si]?.objects.find((o) => o.id === u.oid);
const parseHtml = (html) => new DOMParser().parseFromString(`<body>${html || ''}</body>`, 'text/html').body;
function textNodes(root) { const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT); const out = []; while (tw.nextNode()) out.push(tw.currentNode); return out; }
// cadenas de una unidad (para HTML, una por nodo de texto)
function strings(u) {
  if (u.kind === 'notes') return [P().slides[u.si].notes || ''];
  const o = objOf(u); if (!o) return [];
  if (u.kind === 'cell') return [o.rows[u.r]?.[u.c]?.text || ''];
  return textNodes(parseHtml(o.html)).map((n) => n.nodeValue);
}
// reemplaza [start, end) del texto k de la unidad (sin registrar deshacer)
function setString(u, k, start, end, text) {
  if (u.kind === 'notes') { const s = P().slides[u.si]; s.notes = s.notes.slice(0, start) + text + s.notes.slice(end); return; }
  const o = objOf(u); if (!o) return;
  if (u.kind === 'cell') { const c = o.rows[u.r][u.c]; c.text = c.text.slice(0, start) + text + c.text.slice(end); return; }
  const body = parseHtml(o.html); const n = textNodes(body)[k]; if (!n) return;
  n.nodeValue = n.nodeValue.slice(0, start) + text + n.nodeValue.slice(end);
  o.html = body.innerHTML;
}
const plain = (html) => parseHtml(html).textContent;
export function slideText(s, { notes = false } = {}) {
  const parts = [];
  for (const o of s.objects) { if (o.html) parts.push(plain(o.html)); if (o.type === 'smartart') parts.push((o.items || []).map((i) => i.text).join('\n')); if (o.type === 'table') parts.push(o.rows.map((r) => r.filter((c) => !c.hidden).map((c) => c.text).join(' ')).join('\n')); }
  if (notes && s.notes) parts.push(s.notes);
  return parts.filter((x) => x && x.trim()).join('\n');
}
export const slideTitle = (s) => { const o = s.objects.find((x) => x.role === 'title' && x.html && plain(x.html).trim()); return o ? plain(o.html).trim() : ''; };

// ================================================================ ortografía (F7)
const WORD = /[\p{L}][\p{L}\p{M}]*(?:['’][\p{L}]+)*/gu;
const ignoreAll = new Set();
const changeAll = new Map();
let sp = null; // { pos: {ui, k, off}, hit, n }
const misspelled = (w) => !!api?.spell?.misspelled(w);
const suggest = (w) => { try { return (api?.spell?.suggest(w) || []).slice(0, 8); } catch { return []; } };

function findFrom(pos) {
  const list = units();
  for (let ui = pos.ui; ui < list.length; ui++) {
    const u = list[ui]; const strs = strings(u);
    for (let k = ui === pos.ui ? pos.k : 0; k < strs.length; k++) {
      const txt = strs[k]; const off = ui === pos.ui && k === pos.k ? pos.off : 0;
      WORD.lastIndex = 0; let m;
      while ((m = WORD.exec(txt))) {
        if (m.index < off) continue;
        const w = m[0];
        if (w.length < 2 || ignoreAll.has(w.toLowerCase())) continue;
        const before = txt[m.index - 1] || ''; const after = txt[m.index + w.length] || '';
        if (/\d/.test(before + after) || (w === w.toUpperCase() && w.length <= 6)) continue;
        if (changeAll.has(w)) {
          const rep = changeAll.get(w);
          C.commit('Cambiar todo', () => setString(u, k, m.index, m.index + w.length, rep));
          return findFrom({ ui, k, off: m.index + rep.length });
        }
        if (misspelled(w)) return { ui, k, start: m.index, end: m.index + w.length, word: w, u, ctx: txt };
      }
    }
  }
  return null;
}
export function spelling() {
  if (!api?.spell) { toast('La revisión ortográfica no está disponible.', { error: true }); return; }
  C.stopEditing();
  const ctx = h('div', { class: 'rv-ctx' });
  const where = h('div', { class: 'rv-where' });
  const word = h('input', { class: 'rv-word', 'aria-label': t('Cambiar a') });
  const list = h('div', { class: 'rv-list', role: 'listbox' });
  const count = h('small', { class: 'rv-count' });
  const btn = (label, kind, primary) => h('button', { class: `btn${primary ? ' primary' : ''} rv-act`, 'data-k': kind, onclick: () => act(kind) }, t(label));
  const body = h('div', { class: 'ap-body rv-spell' }, where, ctx,
    h('div', { class: 'rv-btns' }, btn('Omitir', 'ignore'), btn('Omitir todo', 'ignoreAll'), btn('Agregar', 'add')),
    h('label', { class: 'rv-lbl' }, t('Sugerencias')), list,
    h('label', { class: 'rv-lbl' }, t('Cambiar a')), word,
    h('div', { class: 'rv-btns' }, btn('Cambiar', 'change', true), btn('Cambiar todo', 'changeAll')), count);
  sp = { pos: { ui: 0, k: 0, off: 0 }, hit: null, n: 0, ctx, where, word, list, count, body };
  openPanel('spell', 'Ortografía', body, () => { sp = null; });
  // empieza en la diapositiva actual
  const list0 = units(); const first = list0.findIndex((u) => u.si >= C.cur());
  sp.pos = { ui: first < 0 ? 0 : first, k: 0, off: 0 }; sp.wrapped = first <= 0;
  next();
}
function next() {
  if (!sp) return;
  let hit = findFrom(sp.pos);
  if (!hit && !sp.wrapped) { sp.wrapped = true; sp.pos = { ui: 0, k: 0, off: 0 }; hit = findFrom(sp.pos); }
  sp.hit = hit;
  if (!hit) {
    sp.where.textContent = ''; sp.ctx.replaceChildren(h('b', {}, t('La revisión ortográfica ha terminado.')));
    sp.word.value = ''; sp.list.replaceChildren(); sp.body.querySelectorAll('.rv-act').forEach((b) => { b.disabled = true; });
    sp.body.dataset.done = '1';
    return;
  }
  sp.body.dataset.done = '';
  if (C.cur() !== hit.u.si) C.goto(hit.u.si);
  if (hit.u.oid) C.select([hit.u.oid]); else C.select([]);
  sp.where.textContent = tf('Diapositiva {0}', String(hit.u.si + 1)) + (hit.u.kind === 'notes' ? ` · ${t('Notas del orador')}` : '');
  const a = Math.max(0, hit.start - 50); const b = Math.min(hit.ctx.length, hit.end + 50);
  sp.ctx.replaceChildren(a > 0 ? '…' : '', hit.ctx.slice(a, hit.start), h('mark', {}, hit.word), hit.ctx.slice(hit.end, b), b < hit.ctx.length ? '…' : '');
  const sugs = suggest(hit.word);
  sp.word.value = sugs[0] || hit.word;
  sp.list.replaceChildren(...(sugs.length ? sugs.map((s, i) => h('button', { type: 'button', class: `rv-sug${i === 0 ? ' on' : ''}`, onclick: (e) => { sp.list.querySelectorAll('.rv-sug').forEach((x) => x.classList.remove('on')); e.currentTarget.classList.add('on'); sp.word.value = s; }, ondblclick: () => { sp.word.value = s; act('change'); } }, s)) : [h('div', { class: 'sp-empty' }, t('(Sin sugerencias)'))]));
  sp.body.querySelectorAll('.rv-act').forEach((x) => { x.disabled = false; });
  sp.count.textContent = tf('Palabras revisadas: {0}', String(++sp.n));
}
async function act(kind) {
  const c = sp?.hit; if (!c) return;
  const after = { ui: c.ui, k: c.k, off: c.end };
  if (kind === 'ignore') { sp.pos = after; return next(); }
  if (kind === 'ignoreAll' || kind === 'add') { ignoreAll.add(c.word.toLowerCase()); if (kind === 'add') { try { await api?.spell?.addWord(c.word); } catch { /* nada */ } } sp.pos = after; return next(); }
  const val = sp.word.value.trim();
  if (!val || val === c.word) { sp.pos = after; return next(); }
  const fixed = /^\p{Lu}/u.test(c.word) ? val[0].toUpperCase() + val.slice(1) : val;
  if (kind === 'changeAll') changeAll.set(c.word, fixed);
  C.commit('Ortografía', () => setString(c.u, c.k, c.start, c.end, fixed));
  sp.pos = { ui: c.ui, k: c.k, off: c.start + fixed.length };
  next();
}
export const _spell = () => ({ open: !!sp, word: sp?.hit?.word || null, done: sp?.body?.dataset.done === '1' });

// ================================================================ sinónimos
let THES = null;
async function loadThes() {
  if (THES) return THES;
  const res = await fetch('../shared/data/thes-es.json.gz');
  THES = await new Response(res.body.pipeThrough(new DecompressionStream('gzip'))).json();
  return THES;
}
const strip = (s) => s.normalize('NFD').replace(/[̀-ͯ]/g, '');
export async function lookup(word) {
  const th = await loadThes(); const w = word.toLowerCase();
  for (const k of [w, w.replace(/es$/, ''), w.replace(/s$/, ''), w.replace(/as$/, 'o'), w.replace(/a$/, 'o'), w.replace(/os$/, 'o')]) if (th[k]) return { key: k, groups: th[k] };
  const sw = strip(w); const k2 = Object.keys(th).find((k) => strip(k) === sw);
  return k2 ? { key: k2, groups: th[k2] } : { key: w, groups: [] };
}
// palabra seleccionada (o bajo el cursor) dentro del texto en edición
function wordAtCaret() {
  const s = getSelection(); if (!s.rangeCount) return null;
  let r = s.getRangeAt(0).cloneRange();
  if (!r.startContainer.parentElement?.closest('.tin[contenteditable="true"]')) return null;
  if (!r.collapsed && r.toString().trim()) return { range: r, word: r.toString().trim() };
  const n = r.startContainer; if (n.nodeType !== 3) return null;
  const txt = n.nodeValue; let a = r.startOffset; let b = r.startOffset;
  while (a > 0 && /[\p{L}'’-]/u.test(txt[a - 1])) a--; while (b < txt.length && /[\p{L}'’-]/u.test(txt[b])) b++;
  if (a === b) return null;
  r = document.createRange(); r.setStart(n, a); r.setEnd(n, b);
  return { range: r, word: txt.slice(a, b) };
}
export async function thesaurus(wordArg) {
  const w = wordArg ? { word: wordArg, range: null } : wordAtCaret();
  if (!w) { toast('Escribe en un cuadro de texto y coloca el cursor en una palabra.'); return; }
  const input = h('input', { class: 'rv-word', value: w.word, 'aria-label': t('Reemplazar con') });
  const list = h('div', { class: 'th-list rv-thes' });
  const body = h('div', { class: 'ap-body' }, h('div', { class: 'rv-where' }, w.word), list, h('label', { class: 'rv-lbl' }, t('Reemplazar con')), input,
    h('button', { class: 'btn primary', disabled: w.range ? null : true, onclick: () => replace() }, t('Insertar')),
    h('p', { class: 'sp-empty' }, t('Diccionario de sinónimos de RLA-ES (GPL/LGPL/MPL).')));
  openPanel('thesaurus', 'Sinónimos', body);
  let res; try { res = await lookup(w.word); } catch { list.replaceChildren(h('p', { class: 'sp-empty' }, t('No se pudo cargar el diccionario de sinónimos.'))); return; }
  const pick = (s) => { input.value = /^\p{Lu}/u.test(w.word) ? s[0].toUpperCase() + s.slice(1) : s; };
  if (!res.groups.length) list.append(h('p', { class: 'sp-empty' }, tf('No hay sinónimos para «{0}».', w.word)));
  res.groups.forEach((g, i) => list.append(h('div', { class: 'th-g' }, h('b', {}, `${i + 1}. `), ...g.map((s) => h('button', { type: 'button', class: 'th-w', onclick: () => pick(s), ondblclick: () => { pick(s); replace(); } }, s)))));
  function replace() {
    if (!w.range || !input.value || input.value === w.word) return;
    const tin = w.range.startContainer.parentElement?.closest('.tin'); if (!tin?.isConnected) { toast('Vuelve a seleccionar la palabra.'); return; }
    tin.focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(w.range);
    document.execCommand('insertText', false, input.value);
    tin.dispatchEvent(new Event('input'));
    w.word = input.value; w.range = null;
  }
  return res;
}

// ================================================================ traducir
export const LANGS = [['es', 'Español'], ['en', 'Inglés'], ['pt', 'Portugués'], ['fr', 'Francés'], ['it', 'Italiano'], ['de', 'Alemán'], ['ca', 'Catalán'], ['nl', 'Neerlandés'], ['pl', 'Polaco'], ['ru', 'Ruso'], ['zh', 'Chino'], ['ja', 'Japonés'], ['ko', 'Coreano'], ['ar', 'Árabe'], ['hi', 'Hindi'], ['tr', 'Turco'], ['el', 'Griego'], ['sv', 'Sueco'], ['he', 'Hebreo'], ['qu', 'Quechua'], ['nah', 'Náhuatl'], ['yua', 'Maya yucateco']];
const PROVIDERS = [['google', 'Google Translate (gratuito, sin cuenta)'], ['mymemory', 'MyMemory (gratuito, ~5 000 caracteres al día)'], ['deepl', 'DeepL (requiere clave de API)'], ['libre', 'LibreTranslate (servidor propio o público)']];
const PREF = 'impresiona.traducir';
const loadPref = () => { try { return JSON.parse(localStorage.getItem(PREF) || '{}'); } catch { return {}; } };
const BLOCKS = 'p,h1,h2,h3,h4,h5,h6,li,div,blockquote';
// bloques más internos con texto de un cuadro (o el cuadro entero si no tiene bloques)
function leafBlocks(body) { const l = [...body.querySelectorAll(BLOCKS)].filter((b) => !b.querySelector(BLOCKS) && b.textContent.trim()); return l.length ? l : (body.textContent.trim() ? [body] : []); }
function setBlockText(b, text) {
  const nodes = textNodes(b).filter((n) => n.nodeValue.trim()); if (!nodes.length) return;
  nodes[0].nodeValue = text; nodes.slice(1).forEach((n) => { const p = n.parentElement; n.remove(); if (p !== b && !p.textContent && p.matches('span,b,strong,i,em,u,s,font,mark,sup,sub')) p.remove(); });
}
// pide la traducción de una lista de textos
export async function callTranslate(texts, o) {
  if (!api?.translate) throw new Error(t('La traducción no está disponible.'));
  if (navigator.onLine === false) throw new Error(t('No hay conexión a Internet. La traducción usa servicios en línea.'));
  const res = await api.translate({ ...o, texts });
  if (!res?.ok) throw new Error(res?.offline ? t('No hay conexión a Internet. La traducción usa servicios en línea.') : `${t('El servicio de traducción respondió con un error:')} ${res?.error || ''}`);
  return res;
}
// recoge los textos a traducir: [{ get, set }]
function translateTargets(scope, notes) {
  const pres = P(); const out = [];
  const slides = scope === 'all' ? pres.slides : [C.slide()];
  const only = scope === 'sel' ? new Set(C.selObjs().map((o) => o.id)) : null;
  for (const s of slides) {
    for (const o of s.objects) {
      if (only && !only.has(o.id)) continue;
      if (o.html) { const body = parseHtml(o.html); for (const b of leafBlocks(body)) out.push({ text: b.textContent, set: (tx) => { setBlockText(b, tx); o.html = body.innerHTML; } }); }
      if (o.type === 'table') o.rows.forEach((row) => row.forEach((c) => { if (!c.hidden && c.text?.trim()) out.push({ text: c.text, set: (tx) => { c.text = tx; } }); }));
    }
    if (notes && !only && s.notes?.trim()) out.push({ text: s.notes, set: (tx) => { s.notes = tx; } });
  }
  return out;
}
export async function translate(preset) {
  const p = { provider: 'google', from: 'auto', to: 'en', ...loadPref() };
  let o = preset;
  if (!o) {
    const hasSel = C.selObjs().length > 0;
    const b = await tabbed('Traducir', [{ label: 'Traducir', body: h('div', { class: 'fx-grid' },
      field('Traducir', sel('scope', hasSel ? 'sel' : 'slide', [...(hasSel ? [['sel', 'Los objetos seleccionados']] : []), ['slide', 'Esta diapositiva'], ['all', 'Toda la presentación']])),
      field('Notas del orador', sel('notes', 'yes', [['yes', 'Traducirlas también'], ['no', 'Dejarlas como están']])),
      field('Del idioma', sel('from', p.from, [['auto', 'Detectar idioma'], ...LANGS])),
      field('Al idioma', sel('to', p.to, LANGS)),
      field('Servicio', sel('provider', p.provider, PROVIDERS)),
      field('Clave de API', h('input', { name: 'key', type: 'password', value: p.key || '', placeholder: t('(solo DeepL o LibreTranslate)'), autocomplete: 'off' })),
      field('Servidor', h('input', { name: 'url', type: 'url', value: p.url || '', placeholder: 'https://libretranslate.com' })),
      h('p', { class: 'fx-note', style: { gridColumn: '1 / -1' } }, t('Se necesita conexión a Internet. Solo se envía el texto que se va a traducir al servicio elegido.'))) }], { width: '520px' });
    if (!b) return null;
    const v = (n) => b.querySelector(`[name=${n}]`).value;
    o = { provider: v('provider'), from: v('from'), to: v('to'), key: v('key').trim(), url: v('url').trim(), scope: v('scope'), notes: v('notes') === 'yes' };
    try { localStorage.setItem(PREF, JSON.stringify({ provider: o.provider, from: o.from, to: o.to, key: o.key, url: o.url })); } catch { /* nada */ }
  }
  if (o.from !== 'auto' && o.from === o.to) { toast('Elige dos idiomas distintos.', { error: true }); return null; }
  C.stopEditing();
  // se calcula sobre una copia: si el servicio falla, no cambia nada
  let count = 0;
  try {
    const probe = translateTargets(o.scope || 'slide', o.notes !== false);
    if (!probe.length) { toast('No hay texto para traducir.'); return null; }
    toast('Traduciendo…');
    const res = await callTranslate(probe.map((x) => x.text), o);
    C.commit('Traducir', () => { const tg = translateTargets(o.scope || 'slide', o.notes !== false); tg.forEach((x, i) => { if (res.texts[i] != null) { x.set(res.texts[i]); count++; } }); });
    toast(tf('Se tradujeron {0} textos.', String(count)));
    return res.texts;
  } catch (e) { toast(e.message || String(e), { error: true }); return null; }
}

// ================================================================ leer en voz alta
let reading = null;
export const readingNow = () => !!reading;
export function readAloud() {
  if (reading) { stopReading(); return; }
  const synth = window.speechSynthesis;
  if (!synth) { toast('Tu sistema no tiene voces para leer en voz alta.', { error: true }); return; }
  C.stopEditing();
  // en el orden de lectura (el de los objetos), desde el seleccionado
  const s = C.slide(); const sel0 = C.selObjs()[0];
  let objs = s.objects.filter((o) => (o.html && plain(o.html).trim()) || (o.type === 'table'));
  if (sel0) { const k = objs.findIndex((o) => o.id === sel0.id); if (k > 0) objs = objs.slice(k); }
  if (!objs.length) { toast('Esta diapositiva no tiene texto.'); return; }
  const voice = (synth.getVoices() || []).find((v) => /^es/i.test(v.lang));
  reading = { objs, i: 0 };
  C.shell.ribbon.setOn('readAloud', true);
  const speakNext = () => {
    if (!reading) return;
    const o = reading.objs[reading.i++];
    if (!o) { stopReading(); return; }
    C.select([o.id]);
    const text = o.type === 'table' ? o.rows.map((r) => r.filter((c) => !c.hidden).map((c) => c.text).join(', ')).join('. ') : plain(o.html);
    const u = new SpeechSynthesisUtterance(text);
    if (voice) u.voice = voice; u.lang = voice?.lang || 'es-MX';
    u.onend = speakNext; u.onerror = speakNext;
    reading.u = u;
    synth.speak(u);
  };
  speakNext();
}
export function stopReading() {
  if (!reading) return;
  reading = null;
  try { window.speechSynthesis.cancel(); } catch { /* nada */ }
  C.shell.ribbon.setOn('readAloud', false);
}

// ================================================================ comprobar accesibilidad
const hexRgb = (c) => { const m = /^#?([0-9a-f]{6})$/i.exec(c || ''); if (!m) return null; const n = parseInt(m[1], 16); return [n >> 16, (n >> 8) & 255, n & 255]; };
const lum = (c) => { const v = hexRgb(c); if (!v) return null; const [r, g, b] = v.map((x) => { x /= 255; return x <= 0.03928 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4; }); return 0.2126 * r + 0.7152 * g + 0.0722 * b; };
export function contrast(a, b) { const la = lum(a); const lb = lum(b); if (la == null || lb == null) return 21; const [x, y] = la > lb ? [la, lb] : [lb, la]; return (x + 0.05) / (y + 0.05); }
const needsAlt = (o) => ['image', 'chart', 'media', 'smartart', 'icon', 'equation', 'camera'].includes(o.type) && !o.alt?.desc && !o.alt?.title && !o.alt?.decorative;
export function checkAccessibility() {
  const pres = P(); const th = C.theme(); const issues = [];
  const titles = new Map();
  pres.slides.forEach((s, si) => {
    const title = slideTitle(s);
    if (!title) issues.push({ level: 'error', kind: 'title', si, msg: 'Falta el título de la diapositiva', tip: 'Agrega un título para que se pueda navegar por la presentación con un lector de pantalla.' });
    else { const k = title.toLowerCase(); if (titles.has(k)) issues.push({ level: 'warn', kind: 'dupTitle', si, msg: 'Título de diapositiva duplicado', tip: tf('El título «{0}» se repite. Usa títulos distintos para cada diapositiva.', title) }); else titles.set(k, si); }
    for (const o of s.objects) {
      if (needsAlt(o)) issues.push({ level: 'error', kind: 'alt', si, oid: o.id, msg: 'Falta texto alternativo', tip: 'Describe la imagen, el gráfico o el video, o márcalo como decorativo.' });
      if (o.type === 'table' && !C.tblOpts(o).header) issues.push({ level: 'warn', kind: 'header', si, oid: o.id, msg: 'La tabla no tiene fila de encabezado', tip: 'Activa «Fila de encabezado» en Diseño de tabla.' });
      if (o.type === 'media' && o.kind === 'video' && !(o.captions || []).length) issues.push({ level: 'warn', kind: 'captions', si, oid: o.id, msg: 'El video no tiene subtítulos', tip: 'Agrega subtítulos desde Reproducción > Subtítulos.' });
      if (o.html && plain(o.html).trim() && !s.bgImage && !String(s.bg || th.band || '').includes('gradient')) {
        const st = o.style || {}; const fg = st.color || (o.type === 'shape' ? '#FFFFFF' : o.role === 'title' ? th.title : th.text);
        const bg = o.type === 'shape' ? (st.fill || th.accent) : (st.fill || s.bg || th.bg);
        const r = contrast(fg, bg);
        if (r < 4.5) issues.push({ level: 'warn', kind: 'contrast', si, oid: o.id, msg: 'El texto es difícil de leer', tip: tf('El contraste es de {0}:1; se recomienda al menos 4.5:1.', r.toFixed(1)) });
      }
    }
    const tIdx = s.objects.findIndex((o) => o.role === 'title' && o.html);
    if (tIdx > 0 && s.objects.slice(0, tIdx).some((o) => o.html || needsAlt(o) || o.type === 'image')) issues.push({ level: 'tip', kind: 'order', si, msg: 'Comprueba el orden de lectura', tip: 'El título no es lo primero que lee un lector de pantalla.' });
  });
  return issues;
}
let a11yBody = null;
export function accessibilityPane() {
  C.stopEditing();
  a11yBody = h('div', { class: 'ap-body rv-a11y' });
  openPanel('a11y', 'Accesibilidad', a11yBody, () => { a11yBody = null; });
  renderA11y();
}
const LEVEL = { error: 'Errores', warn: 'Advertencias', tip: 'Sugerencias' };
function renderA11y() {
  if (!a11yBody) return;
  const issues = checkAccessibility();
  const parts = [];
  if (!issues.length) parts.push(h('p', { class: 'sp-empty' }, t('No se encontraron problemas de accesibilidad. Las personas con discapacidad no deberían tener dificultades para leer esta presentación.')));
  for (const lv of ['error', 'warn', 'tip']) {
    const l = issues.filter((x) => x.level === lv); if (!l.length) continue;
    parts.push(h('div', { class: `rv-sec ${lv}` }, `${t(LEVEL[lv])} (${l.length})`));
    for (const it of l) {
      const fix = it.kind === 'alt' ? h('button', { class: 'btn', onclick: (e) => { e.stopPropagation(); go(it); C.nameDialog(); } }, t('Agregar descripción'))
        : it.kind === 'order' ? h('button', { class: 'btn', onclick: (e) => { e.stopPropagation(); titleFirst(it.si); } }, t('Poner el título primero')) : null;
      parts.push(h('div', { class: `ap-item rv-issue ${lv}`, tabindex: 0, onclick: () => go(it) }, h('div', { class: 'ap-row' }, h('b', {}, t(it.msg)), h('small', {}, tf('Diapositiva {0}', String(it.si + 1)))), h('div', { class: 'rv-tip' }, it.tip.includes('«') || it.tip.includes(':1') ? it.tip : t(it.tip)), fix || ''));
    }
  }
  // orden de lectura de la diapositiva actual
  const s = C.slide();
  parts.push(h('div', { class: 'rv-sec' }, t('Orden de lectura (esta diapositiva)')));
  const names = s.objects.map((o, i) => [o, i]);
  if (!names.length) parts.push(h('p', { class: 'sp-empty' }, t('La diapositiva está vacía.')));
  names.forEach(([o, i]) => parts.push(h('div', { class: 'ap-row rv-order' }, h('span', { class: 'anim-num' }, String(i + 1)), h('b', { onclick: () => C.select([o.id]) }, C.objName(o)),
    h('button', { class: 'rb sm', title: t('Subir'), disabled: i === 0 ? true : null, html: icon('chevronDown', 14).replace('M6 9l6 6 6-6', 'M6 15l6-6 6 6'), onclick: () => moveOrder(i, -1) }),
    h('button', { class: 'rb sm', title: t('Bajar'), disabled: i === names.length - 1 ? true : null, html: icon('chevronDown', 14), onclick: () => moveOrder(i, 1) }))));
  parts.push(h('p', { class: 'sp-empty' }, t('El orden de lectura es el mismo que el orden de los objetos: el primero queda al fondo.')));
  a11yBody.replaceChildren(...parts);
}
function go(it) { if (C.cur() !== it.si) C.goto(it.si); if (it.oid) C.select([it.oid]); }
function moveOrder(i, d) { const j = i + d; C.commit('Orden de lectura', () => { const l = C.slide().objects; [l[i], l[j]] = [l[j], l[i]]; }); renderA11y(); }
function titleFirst(si) { C.commit('Orden de lectura', () => { const l = P().slides[si].objects; const k = l.findIndex((o) => o.role === 'title'); if (k > 0) l.unshift(...l.splice(k, 1)); }); renderA11y(); }

// ================================================================ comentarios
const author = () => C.shell.prefs?.author || t('Yo');
const nowIso = () => new Date().toISOString();
const fmtDate = (iso) => { try { return new Date(iso).toLocaleString('es-MX', { dateStyle: 'short', timeStyle: 'short' }); } catch { return iso; } };
let cmBody = null; let focusId = null;
export function newComment() {
  C.stopEditing();
  const s = C.slide(); const o = C.selObjs()[0];
  const cm = { id: C.uid(), author: author(), date: nowIso(), text: '', replies: [], ...(o ? { oid: o.id } : { x: 12, y: 12 }) };
  C.commit('Comentario', () => { (s.comments ||= []).push(cm); });
  focusId = cm.id; showComments(true);
  return cm;
}
export function showComments(force) {
  if (force === false || (force === undefined && panelOpen('comments'))) { closePanel(); return; }
  cmBody = h('div', { class: 'ap-body rv-comments' });
  openPanel('comments', 'Comentarios', cmBody, () => { cmBody = null; C.renderAll(); });
  renderComments(); C.renderAll();
}
export const commentsVisible = () => panelOpen('comments');
function renderComments() {
  if (!cmBody) return;
  const s = C.slide(); const list = s.comments || [];
  const parts = [h('div', { class: 'rv-btns' }, h('button', { class: 'btn primary', onclick: () => newComment() }, `+ ${t('Nuevo')}`), h('button', { class: 'btn', onclick: () => navComment(-1) }, t('Anterior')), h('button', { class: 'btn', onclick: () => navComment(1) }, t('Siguiente')))];
  if (!list.length) parts.push(h('p', { class: 'sp-empty' }, t('No hay comentarios en esta diapositiva. Selecciona un objeto y pulsa «Nuevo» para comentar sobre él.')));
  for (const cm of list) {
    const ta = h('textarea', { class: 'rv-cm-text', rows: 2, placeholder: t('Escribe un comentario…'), value: cm.text });
    ta.value = cm.text;
    ta.addEventListener('change', () => { const v = ta.value; C.commit('Comentario', () => { const x = (C.slide().comments || []).find((y) => y.id === cm.id); if (x) x.text = v; }); });
    const reply = h('input', { class: 'rv-reply', placeholder: t('Responder…') });
    reply.addEventListener('keydown', (e) => { if (e.key === 'Enter' && reply.value.trim()) { e.preventDefault(); e.stopPropagation(); addReply(cm.id, reply.value.trim()); } });
    const anchor = cm.oid ? s.objects.find((o) => o.id === cm.oid) : null;
    parts.push(h('div', { class: `ap-item rv-cm${cm.done ? ' done' : ''}${focusId === cm.id ? ' on' : ''}`, 'data-id': cm.id, onclick: (e) => { if (anchor && e.target.tagName === 'DIV') C.select([anchor.id]); } },
      h('div', { class: 'ap-row' }, h('b', {}, cm.author), h('small', {}, fmtDate(cm.date))),
      anchor ? h('small', { class: 'rv-tip' }, `${t('Sobre')}: ${C.objName(anchor)}`) : '',
      ta,
      ...(cm.replies || []).map((r) => h('div', { class: 'rv-rep' }, h('div', { class: 'ap-row' }, h('b', {}, r.author), h('small', {}, fmtDate(r.date))), h('div', {}, r.text))),
      cm.done ? '' : reply,
      h('div', { class: 'ap-row end' },
        h('button', { class: 'btn ghost', onclick: () => C.commit('Comentario', () => { const x = (C.slide().comments || []).find((y) => y.id === cm.id); if (x) x.done = !x.done; }) }, t(cm.done ? 'Volver a abrir' : 'Resolver')),
        h('button', { class: 'rb sm', title: t('Eliminar comentario'), html: icon('trash', 15), onclick: () => deleteComment(cm.id) }))));
  }
  cmBody.replaceChildren(...parts);
  if (focusId) { const ta = cmBody.querySelector(`[data-id="${focusId}"] textarea`); if (ta && !ta.value) setTimeout(() => ta.focus(), 0); focusId = null; }
}
function addReply(id, text) { C.commit('Responder', () => { const x = (C.slide().comments || []).find((y) => y.id === id); if (x) (x.replies ||= []).push({ author: author(), date: nowIso(), text }); }); }
export function deleteComment(id) {
  const s = C.slide(); const l = s.comments || [];
  const target = id || l.find((c) => C.selObjs().some((o) => o.id === c.oid))?.id || l[l.length - 1]?.id;
  if (!target) { toast('No hay comentarios en esta diapositiva.'); return; }
  C.commit('Eliminar comentario', () => { s.comments = l.filter((c) => c.id !== target); if (!s.comments.length) delete s.comments; });
}
export function deleteAllComments() { C.commit('Eliminar comentarios', () => P().slides.forEach((s) => { delete s.comments; })); }
export function navComment(d) {
  const sl = P().slides; const n = sl.length;
  for (let k = 1; k <= n; k++) { const i = (C.cur() + d * k + n * 2) % n; if (sl[i].comments?.length) { C.goto(i); if (!panelOpen('comments')) showComments(true); return; } }
  toast('No hay más comentarios.');
}
// marcas de comentario sobre la diapositiva (solo al editar)
export function decorateSlide(el, s, mode) {
  if (mode !== 'edit' || !s.comments?.length) return;
  s.comments.forEach((cm, k) => {
    const o = cm.oid ? s.objects.find((x) => x.id === cm.oid) : null;
    const x = o ? o.x + o.w - 6 : cm.x ?? 12; const y = o ? o.y - 14 : cm.y ?? 12;
    el.append(h('button', { class: `cm-mark${cm.done ? ' done' : ''}`, title: `${cm.author}: ${cm.text}`, style: { left: `${x}px`, top: `${y}px` }, html: icon('comment', 18), 'data-cm': cm.id, onmousedown: (e) => { e.stopPropagation(); focusId = null; showComments(true); } }, h('span', {}, String(k + 1))));
  });
}

// ================================================================ contar palabras
export function stats() {
  const pres = P(); const words = (x) => (String(x).match(/[\p{L}\p{N}]+(?:['’-][\p{L}\p{N}]+)*/gu) || []).length;
  let w = 0; let ch = 0; let nw = 0; let paras = 0;
  for (const s of pres.slides) {
    const txt = slideText(s); w += words(txt); ch += txt.replace(/\n/g, '').length;
    nw += words(s.notes || '');
    for (const o of s.objects) if (o.html) paras += Math.max(1, parseHtml(o.html).querySelectorAll('p,li,div').length);
  }
  return { slides: pres.slides.length, hidden: pres.slides.filter((s) => s.hidden).length, words: w, chars: ch, paras, notesWords: nw, comments: pres.slides.reduce((a, s) => a + (s.comments?.length || 0), 0) };
}
export async function wordCount() {
  const st = stats();
  const row = (l, v) => h('tr', {}, h('td', {}, t(l)), h('td', { style: { textAlign: 'right', fontWeight: '600' } }, String(v)));
  await modal({ title: t('Contar palabras'), body: h('table', { class: 'rv-stats' }, row('Diapositivas', st.slides), row('Diapositivas ocultas', st.hidden), row('Palabras', st.words), row('Caracteres (sin saltos de línea)', st.chars), row('Párrafos', st.paras), row('Palabras en las notas', st.notesWords), row('Comentarios', st.comments)), buttons: [{ label: 'Cerrar', value: true, primary: true }] });
  return st;
}

// ================================================================ .pptx: comentarios de PowerPoint
const x = (s) => esc(String(s ?? ''));
// agrega los comentarios como los guarda PowerPoint (ppt/comments/commentN.xml y commentAuthors.xml)
export async function writePptxComments(zip, pres, slideFiles) {
  const all = pres.slides.map((s) => s.comments || []);
  if (!all.some((l) => l.length)) return;
  const authors = [...new Set(all.flat().flatMap((c) => [c.author, ...(c.replies || []).map((r) => r.author)]))];
  const last = new Map(); let idx = 0;
  const files = slideFiles(zip);
  for (let i = 0; i < files.length; i++) {
    const l = all[i]; if (!l?.length) continue;
    const s = pres.slides[i];
    const cms = [];
    for (const c of l) {
      const o = c.oid ? s.objects.find((ob) => ob.id === c.oid) : null;
      // posición en "unidades de comentario" (1/8 de punto = 1/576 de pulgada... PowerPoint usa 1/8 pt)
      const px = o ? o.x + o.w : c.x ?? 12; const py = o ? o.y : c.y ?? 12;
      const pos = `<p:pos x="${Math.round(px * 0.75 * 8 / 6)}" y="${Math.round(py * 0.75 * 8 / 6)}"/>`;
      const push = (au, dt, text) => { const a = authors.indexOf(au); const n = (last.get(a) || 0) + 1; last.set(a, n); idx++; cms.push(`<p:cm authorId="${a}" dt="${x(String(dt).replace(/Z$/, ''))}" idx="${n}">${pos}<p:text>${x(text)}</p:text></p:cm>`); };
      push(c.author, c.date, `${c.done ? `[${t('Resuelto')}] ` : ''}${c.text}`);
      for (const r of c.replies || []) push(r.author, r.date, `↳ ${r.text}`);
    }
    const name = `ppt/comments/comment${i + 1}.xml`;
    zip.file(name, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:cmLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">${cms.join('')}</p:cmLst>`);
    const relName = files[i].replace('slides/', 'slides/_rels/') + '.rels';
    const rf = zip.file(relName);
    let rels = rf ? await rf.async('string') : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    rels = rels.replace('</Relationships>', `<Relationship Id="rIdCm1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment${i + 1}.xml"/></Relationships>`);
    zip.file(relName, rels);
  }
  void idx;
  zip.file('ppt/commentAuthors.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:cmAuthorLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">${authors.map((a, k) => `<p:cmAuthor id="${k}" name="${x(a)}" initials="${x(String(a).split(/\s+/).map((w) => w[0] || '').join('').slice(0, 3).toUpperCase())}" lastIdx="${last.get(k) || 0}" clrIdx="${k % 8}"/>`).join('')}</p:cmAuthorLst>`);
  const pr = zip.file('ppt/_rels/presentation.xml.rels');
  if (pr) { let r = await pr.async('string'); if (!/commentAuthors/.test(r)) r = r.replace('</Relationships>', '<Relationship Id="rIdCmA" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors" Target="commentAuthors.xml"/></Relationships>'); zip.file('ppt/_rels/presentation.xml.rels', r); }
  let ct = await zip.file('[Content_Types].xml').async('string');
  const add = (part, type) => { if (!ct.includes(`PartName="${part}"`)) ct = ct.replace('</Types>', `<Override PartName="${part}" ContentType="${type}"/></Types>`); };
  add('/ppt/commentAuthors.xml', 'application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml');
  all.forEach((l, i) => { if (l.length) add(`/ppt/comments/comment${i + 1}.xml`, 'application/vnd.openxmlformats-officedocument.presentationml.comments+xml'); });
  zip.file('[Content_Types].xml', ct);
}
// lee los comentarios de PowerPoint (formato clásico) de un .pptx
export async function readPptxComments(zip, slideFiles, slides, uid) {
  try {
    const af = zip.file('ppt/commentAuthors.xml'); const authors = {};
    if (af) for (const m of (await af.async('string')).matchAll(/<p:cmAuthor\b[^>]*\bid="(\d+)"[^>]*\bname="([^"]*)"/g)) authors[m[1]] = decodeXml(m[2]);
    const files = slideFiles(zip);
    for (let i = 0; i < files.length && i < slides.length; i++) {
      const rf = zip.file(files[i].replace('slides/', 'slides/_rels/') + '.rels'); if (!rf) continue;
      const rels = await rf.async('string');
      const tg = /Type="[^"]*\/comments"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Type="[^"]*\/comments"/.exec(rels); if (!tg) continue;
      const cf = zip.file(`ppt/${(tg[1] || tg[2]).replace(/^\.\.\//, '')}`); if (!cf) continue;
      const xml = await cf.async('string'); const out = [];
      for (const m of xml.matchAll(/<p:cm\b([^>]*)>([\s\S]*?)<\/p:cm>/g)) {
        const a = /authorId="(\d+)"/.exec(m[1])?.[1]; const dt = /dt="([^"]+)"/.exec(m[1])?.[1];
        const pos = /<p:pos x="(-?\d+)" y="(-?\d+)"/.exec(m[2]); const text = decodeXml(/<p:text>([\s\S]*?)<\/p:text>/.exec(m[2])?.[1] || '');
        const item = { author: authors[a] || t('Autor'), date: dt ? `${dt}${/Z|[+-]\d\d:?\d\d$/.test(dt) ? '' : 'Z'}` : nowIso(), text };
        if (text.startsWith('↳ ') && out.length) { out[out.length - 1].replies.push({ ...item, text: text.slice(2) }); continue; }
        const done = text.startsWith(`[${t('Resuelto')}] `);
        out.push({ id: uid(), ...item, text: done ? text.slice(t('Resuelto').length + 3) : text, replies: [], ...(done ? { done: true } : {}), x: pos ? Math.round(Number(pos[1]) * 6 / 8 / 0.75) : 12, y: pos ? Math.round(Number(pos[2]) * 6 / 8 / 0.75) : 12 });
      }
      if (out.length) slides[i].comments = out;
    }
  } catch (e) { console.warn('comentarios', e); }
}
const decodeXml = (s) => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'").replace(/&amp;/g, '&');
