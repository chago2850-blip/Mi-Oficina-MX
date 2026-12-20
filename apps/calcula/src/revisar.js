// Calcula Datos — pestaña Revisar como en Excel (0.22): ortografía (F7) sobre los textos de las celdas,
// sinónimos, traducir celdas, comprobar accesibilidad, comentarios con respuestas (hilos que se pueden
// resolver), mostrar todas las notas y estadísticas del libro. GPL-3.0
import { h, toast, t, tf, modal, api, icon } from '../../shared/office.js';
import { tabbed, field, sel } from '../../shared/dialogs.js';
import { addr, rangeStr } from './workbook.js';
import { lookup, callTranslate, LANGS, contrast } from '../../impresiona/src/revisar.js';
import { panel } from './excel1.js';

let C = null; // { wb, grid, shell, act, refresh, switchSheet, sel, clamp, author, charts }
const X3 = (s = C.wb.sheet) => { if (!s.x3) s.x3 = { sparklines: [], rowGroups: [], colGroups: [], slicers: [] }; return s.x3; };
const uid = () => Math.random().toString(36).slice(2, 10);
const isFormula = (r, c, s = C.wb.sheet) => C.wb.hf.doesCellHaveFormula({ sheet: s.id, row: r, col: c });
const textCells = (s, from = null) => {
  const u = C.wb.usedRange(s); const out = [];
  if (u.empty) return out;
  for (let r = 0; r <= u.r2; r++) for (let c = 0; c <= u.c2; c++) { const v = C.wb.raw(r, c, s); if (typeof v === 'string' && v && !v.startsWith('=') && !isFormula(r, c, s)) out.push({ r, c, v }); }
  if (from) { const i = out.findIndex((x) => x.r > from.r || (x.r === from.r && x.c >= from.c)); if (i > 0) return [...out.slice(i), ...out.slice(0, i)]; }
  return out;
};

export function init(ctx) {
  C = ctx;
  const g = C.grid;
  // indicador de comentario (esquina morada) y notas visibles
  const ov0 = g.overlay; g.overlay = (ctx2, r1, r2, c1, c2) => { ov0?.(ctx2, r1, r2, c1, c2); drawComments(ctx2, r1, r2, c1, c2); drawAllNotes(ctx2, r1, r2, c1, c2); };
  addEventListener('keydown', (e) => {
    if (e.key === 'F7' && !e.shiftKey && !e.ctrlKey && !e.metaKey && !e.altKey && !document.querySelector('.modal-back')) { e.preventDefault(); e.stopPropagation(); spelling(); }
    if (e.key === 'F7' && e.shiftKey) { e.preventDefault(); thesaurus(); }
    if ((e.ctrlKey || e.metaKey) && e.altKey && (e.key === 'm' || e.key === 'M')) { e.preventDefault(); newComment(); }
  }, true);
}

// ================================================================ ortografía
const ignoreAll = new Set(); const changeAll = new Map();
const misspelled = (w) => !!api?.spell?.misspelled(w);
const suggest = (w) => { try { return (api?.spell?.suggest(w) || []).slice(0, 8); } catch { return []; } };
const WORD = /[\p{L}][\p{L}'’-]*/gu;
function findMiss(list, start) {
  for (let i = start.i; i < list.length; i++) {
    const it = list[i]; const txt = String(C.wb.raw(it.r, it.c, it.s) ?? '');
    WORD.lastIndex = i === start.i ? start.off : 0;
    let m;
    while ((m = WORD.exec(txt))) {
      const w = m[0].replace(/['’-]+$/, '');
      if (w.length < 2 || /\d/.test(w) || /^\p{Lu}+$/u.test(w) || ignoreAll.has(w.toLowerCase())) continue;
      if (changeAll.has(w)) { const rep = changeAll.get(w); C.act('Ortografía', () => C.wb.setRaw(it.r, it.c, txt.slice(0, m.index) + rep + txt.slice(m.index + w.length), it.s)); return findMiss(list, { i, off: m.index + rep.length }); }
      if (misspelled(w)) return { i, it, start: m.index, end: m.index + w.length, word: w, txt };
    }
  }
  return null;
}
export async function spelling() {
  if (!api?.spell) { toast('La revisión ortográfica no está disponible.', { error: true }); return null; }
  if (C.grid.editing) C.grid.commitEdit(null);
  const s0 = C.wb.sheet;
  // en la selección si es de varias celdas; si no, en toda la hoja desde la celda activa
  const g = C.grid.range; const multi = g.r1 !== g.r2 || g.c1 !== g.c2;
  let list = textCells(s0, multi ? null : C.grid.sel).map((x) => ({ ...x, s: s0 }));
  if (multi) list = list.filter((x) => x.r >= g.r1 && x.r <= g.r2 && x.c >= g.c1 && x.c <= g.c2);
  const where = h('div', { class: 'rv-where' }); const ctx = h('div', { class: 'rv-ctx' });
  const word = h('input', { class: 'rv-word', 'aria-label': t('Cambiar a') }); const sugs = h('div', { class: 'rv-list', role: 'listbox' });
  const btn = (label, kind, primary) => h('button', { type: 'button', class: `btn${primary ? ' primary' : ''} rv-act`, 'data-k': kind, onclick: () => doAct(kind) }, t(label));
  const body = h('div', { class: 'x3-spell' }, where, ctx, h('div', { class: 'x3-spgrid' }, h('div', {}, h('label', { class: 'rv-lbl' }, t('Sugerencias')), sugs, h('label', { class: 'rv-lbl' }, t('Cambiar a')), word),
    h('div', { class: 'x3-spbtns' }, btn('Omitir una vez', 'ignore'), btn('Omitir todo', 'ignoreAll'), btn('Agregar al diccionario', 'add'), btn('Cambiar', 'change', true), btn('Cambiar todas', 'changeAll'))));
  let pos = { i: 0, off: 0 }; let hit = null; let close = null; let checked = 0;
  const show = () => {
    hit = findMiss(list, pos);
    if (!hit) { close?.(true); return; }
    checked++;
    C.grid.select(hit.it.r, hit.it.c);
    where.textContent = tf('No está en el diccionario ({0}):', addr(hit.it.r, hit.it.c));
    const a = Math.max(0, hit.start - 40), b = Math.min(hit.txt.length, hit.end + 40);
    ctx.replaceChildren(a > 0 ? '…' : '', hit.txt.slice(a, hit.start), h('mark', {}, hit.word), hit.txt.slice(hit.end, b), b < hit.txt.length ? '…' : '');
    const sg = suggest(hit.word); word.value = sg[0] || hit.word;
    sugs.replaceChildren(...(sg.length ? sg.map((x, i) => h('button', { type: 'button', class: `rv-sug${i ? '' : ' on'}`, onclick: (e) => { sugs.querySelectorAll('.rv-sug').forEach((y) => y.classList.remove('on')); e.currentTarget.classList.add('on'); word.value = x; }, ondblclick: () => { word.value = x; doAct('change'); } }, x)) : [h('div', { class: 'sp-empty' }, t('(Sin sugerencias)'))]));
  };
  async function doAct(kind) {
    if (!hit) return;
    const after = { i: hit.i, off: hit.end };
    if (kind === 'ignore') { pos = after; return show(); }
    if (kind === 'ignoreAll' || kind === 'add') { ignoreAll.add(hit.word.toLowerCase()); if (kind === 'add') { try { await api.spell.addWord?.(hit.word); } catch { /* */ } } pos = after; return show(); }
    const val = word.value.trim(); if (!val || val === hit.word) { pos = after; return show(); }
    const fixed = /^\p{Lu}/u.test(hit.word) ? val[0].toUpperCase() + val.slice(1) : val;
    if (kind === 'changeAll') changeAll.set(hit.word, fixed);
    const { it, txt, start, end } = hit;
    C.act('Ortografía', () => C.wb.setRaw(it.r, it.c, txt.slice(0, start) + fixed + txt.slice(end), it.s));
    C.refresh();
    pos = { i: hit.i, off: start + fixed.length }; show();
  }
  const p = modal({ title: 'Ortografía: Español (México)', body, width: '560px', buttons: [{ label: 'Cerrar', value: false }], onOpen: (_c, cl) => { close = cl; } });
  show();
  const done = await p;
  if (done === true) toast(checked ? t('La revisión ortográfica ha terminado.') : t('La revisión ortográfica ha terminado. No se encontraron errores.'));
  C.grid.canvas.focus();
  return { checked };
}
export const _spellState = () => ({ ignore: [...ignoreAll], change: [...changeAll] });

// ================================================================ sinónimos
export async function thesaurus(wordArg) {
  const { r, c } = C.grid.sel; const raw = C.wb.raw(r, c);
  const w = wordArg || (typeof raw === 'string' && !raw.startsWith('=') ? (raw.match(/[\p{L}][\p{L}'’-]*/u) || [])[0] : null);
  if (!w) { toast('Escribe una palabra en la celda activa.'); return null; }
  let res; try { res = await lookup(w); } catch { toast('No se pudo cargar el diccionario de sinónimos.', { error: true }); return null; }
  const input = h('input', { class: 'rv-word', value: w });
  const list = h('div', { class: 'th-list rv-thes' });
  const pick = (x) => { input.value = /^\p{Lu}/u.test(w) ? x[0].toUpperCase() + x.slice(1) : x; };
  if (!res.groups.length) list.append(h('p', { class: 'sp-empty' }, tf('No hay sinónimos para «{0}».', w)));
  res.groups.forEach((gr, i) => list.append(h('div', { class: 'th-g' }, h('b', {}, `${i + 1}. `), ...gr.map((x) => h('button', { type: 'button', class: 'th-w', onclick: () => pick(x) }, x)))));
  const ok = await modal({ title: tf('Sinónimos de «{0}»', w), body: h('div', {}, list, h('label', { class: 'rv-lbl' }, t('Reemplazar con')), input, h('p', { class: 'sp-empty' }, t('Diccionario de sinónimos de RLA-ES (GPL/LGPL/MPL).'))), width: '480px', buttons: [{ label: 'Cerrar', value: false }, { label: 'Insertar', value: true, primary: true }] });
  if (ok && input.value && input.value !== w && typeof raw === 'string') { const i = raw.indexOf(w); C.act('Sinónimo', () => C.wb.setRaw(r, c, raw.slice(0, i) + input.value + raw.slice(i + w.length))); C.refresh(); }
  return res;
}

// ================================================================ traducir celdas
const PREF = 'calcula.traducir';
export async function translate(preset) {
  let o = preset;
  if (!o) {
    let p = {}; try { p = JSON.parse(localStorage.getItem(PREF) || '{}'); } catch { /* */ }
    const g = C.grid.range; const multi = g.r1 !== g.r2 || g.c1 !== g.c2;
    const b = await tabbed('Traducir', [{ label: 'Traducir', body: h('div', { class: 'fx-grid' },
      field('Traducir', sel('scope', multi ? 'sel' : 'sheet', [['sel', 'Las celdas seleccionadas'], ['sheet', 'Toda la hoja']])),
      field('Del idioma', sel('from', p.from || 'auto', [['auto', 'Detectar idioma'], ...LANGS])), field('Al idioma', sel('to', p.to || 'en', LANGS)),
      field('Resultado', sel('dest', 'replace', [['replace', 'Reemplazar el texto'], ['right', 'Escribirlo en la columna de la derecha']])),
      h('p', { class: 'fx-note', style: { gridColumn: '1 / -1' } }, t('Se necesita conexión a Internet. Solo se envía el texto de las celdas (no las fórmulas) al servicio de traducción.'))) }], { width: '480px' });
    if (!b) return null;
    const v = (n) => b.querySelector(`[name=${n}]`).value;
    o = { provider: p.provider || 'google', key: p.key, url: p.url, from: v('from'), to: v('to'), scope: v('scope'), dest: v('dest') };
    try { localStorage.setItem(PREF, JSON.stringify({ ...p, from: o.from, to: o.to })); } catch { /* */ }
  }
  if (o.from !== 'auto' && o.from === o.to) { toast('Elige dos idiomas distintos.', { error: true }); return null; }
  const s = C.wb.sheet; const g = C.clamp(C.grid.range);
  const cells = textCells(s).filter((x) => o.scope !== 'sel' || (x.r >= g.r1 && x.r <= g.r2 && x.c >= g.c1 && x.c <= g.c2)).slice(0, 2000);
  if (!cells.length) { toast('No hay texto para traducir.'); return null; }
  try {
    toast('Traduciendo…');
    const res = await callTranslate(cells.map((x) => x.v), o);
    C.act('Traducir', () => cells.forEach((x, i) => { if (res.texts[i] != null) C.wb.setRaw(x.r, o.dest === 'right' ? x.c + 1 : x.c, res.texts[i]); }));
    C.refresh(); toast(tf('Se tradujeron {0} celdas.', String(cells.length)));
    return res.texts;
  } catch (e) { toast(e.message || String(e), { error: true }); return null; }
}

// ================================================================ comprobar accesibilidad
export function checkAccessibility() {
  const issues = [];
  C.wb.sheets.forEach((s, si) => {
    if (s.x3?.hidden) return;
    if (/^(Hoja|Sheet)\d+$/i.test(s.name) && !C.wb.usedRange(s).empty) issues.push({ level: 'tip', si, msg: 'Nombre de hoja predeterminado', tip: tf('Cambia «{0}» por un nombre que describa su contenido.', s.name) });
    for (const ch of s.charts || []) if (!ch.title && !ch.alt) issues.push({ level: 'error', si, ch: ch.id, msg: 'Falta texto alternativo', tip: 'El gráfico no tiene título ni texto alternativo.' });
    for (const o of s.x3?.shapes || []) if (o.kind === 'image' && !o.alt) issues.push({ level: 'error', si, shape: o.id, msg: 'Falta texto alternativo', tip: 'Describe la imagen o el icono (clic derecho → Texto alternativo).' });
    for (const m of s.merges) issues.push({ level: 'warn', si, r: m.r1, c: m.c1, msg: 'Celdas combinadas', tip: tf('{0}: los lectores de pantalla navegan mal por celdas combinadas.', rangeStr(m)) });
    let low = 0;
    for (const [k, st] of s.styles) {
      if (!st?.color && !st?.bg) continue;
      const [r, c] = k.split(',').map(Number); const v = C.wb.raw(r, c, s); if (v == null || v === '') continue;
      const ratio = contrast(st.color || '#000000', st.bg || '#FFFFFF');
      if (ratio < 4.5 && low++ < 20) issues.push({ level: 'warn', si, r, c, msg: 'El texto es difícil de leer', tip: tf('{0}: el contraste es de {1}:1; se recomienda al menos 4.5:1.', addr(r, c), ratio.toFixed(1)) });
    }
  });
  return issues;
}
export async function accessibilityDialog() {
  const issues = checkAccessibility();
  const lv = { error: ['Errores', '#C62828'], warn: ['Advertencias', '#B26A00'], tip: ['Sugerencias', '#2F5597'] };
  const body = h('div', { class: 'x3-a11y' });
  if (!issues.length) body.append(h('p', {}, t('No se encontraron problemas de accesibilidad. ¡Bien hecho!')));
  let close = null;
  for (const k of ['error', 'warn', 'tip']) {
    const l = issues.filter((x) => x.level === k); if (!l.length) continue;
    body.append(h('h4', { style: { color: lv[k][1] } }, `${t(lv[k][0])} (${l.length})`));
    for (const x of l) body.append(h('button', { type: 'button', class: 'x3-issue', onclick: () => { close?.(false); C.switchSheet(x.si); if (x.r != null) C.grid.select(x.r, x.c); } }, h('b', {}, `${C.wb.sheets[x.si].name} · ${t(x.msg)}`), h('small', {}, t(x.tip))));
  }
  await modal({ title: 'Accesibilidad', body, width: '520px', buttons: [{ label: 'Cerrar', value: false }], onOpen: (_c, cl) => { close = cl; } });
  return issues;
}

// ================================================================ comentarios con respuestas
const comments = (s = C.wb.sheet) => X3(s).comments || [];
const author = () => C.shell.prefs?.author || t('Usuario');
const commentAt = (r, c, s = C.wb.sheet) => comments(s).find((x) => x.r === r && x.c === c);
function commitComments(label, fn) {
  const x = X3();
  C.act(label, () => { const l = (x.comments || []).map((o) => ({ ...o, replies: [...(o.replies || [])] })); fn(l); x.comments = l; }, { hf: false });
  C.grid.draw(); renderComments();
}
export async function newComment(text) {
  const { r, c } = C.grid.sel;
  const ex = commentAt(r, c);
  if (ex) { showComments(true); setTimeout(() => document.querySelector(`.x3-cm[data-id="${ex.id}"] textarea`)?.focus(), 30); return ex; }
  let v = text;
  if (v == null) { const f = await modal({ title: tf('Comentario en {0}', addr(r, c)), body: h('textarea', { class: 'x3-cmin', rows: 4, placeholder: t('Escribe un comentario…') }), width: '420px', buttons: [{ label: 'Cancelar', value: null }, { label: 'Publicar', primary: true, value: (b) => b.value }] }); v = f; }
  if (!v || !String(v).trim()) return null;
  const o = { id: uid(), r, c, author: author(), date: new Date().toISOString(), text: String(v).trim(), replies: [] };
  commitComments('Nuevo comentario', (l) => l.push(o));
  showComments(true);
  return o;
}
export function reply(id, text) { if (!text?.trim()) return; commitComments('Responder', (l) => { l.find((x) => x.id === id)?.replies.push({ author: author(), date: new Date().toISOString(), text: text.trim() }); }); }
export function resolve(id, on = true) { commitComments(on ? 'Resolver conversación' : 'Volver a abrir', (l) => { const x = l.find((y) => y.id === id); if (x) x.resolved = on || undefined; }); }
export function deleteComment(id) { commitComments('Eliminar comentario', (l) => { const i = l.findIndex((x) => x.id === id); if (i >= 0) l.splice(i, 1); }); }
export function deleteCellComment() { const x = commentAt(C.grid.sel.r, C.grid.sel.c); if (x) deleteComment(x.id); else toast('La celda activa no tiene comentarios.'); }
export function navComment(d) {
  const l = [...comments()].sort((a, b) => a.r - b.r || a.c - b.c); if (!l.length) { toast('Esta hoja no tiene comentarios.'); return; }
  const { r, c } = C.grid.sel; const cur = (x) => x.r * 1e5 + x.c; const me = r * 1e5 + c;
  const x = d > 0 ? (l.find((y) => cur(y) > me) || l[0]) : ([...l].reverse().find((y) => cur(y) < me) || l[l.length - 1]);
  C.grid.select(x.r, x.c); showComments(true);
}
let cmPanel = null;
export function showComments(force) {
  if (cmPanel && !force) { cmPanel.p.remove(); cmPanel = null; C.shell.ribbon?.setOn?.('showComments', false); return; }
  if (!cmPanel) { cmPanel = panel('Comentarios', () => { cmPanel = null; C.shell.ribbon?.setOn?.('showComments', false); }); cmPanel.p.classList.add('x3-cmpanel'); }
  C.shell.ribbon?.setOn?.('showComments', true);
  renderComments();
}
const when = (iso) => { try { return new Date(iso).toLocaleString('es-MX', { dateStyle: 'short', timeStyle: 'short' }); } catch { return ''; } };
function renderComments() {
  if (!cmPanel) return;
  const b = cmPanel.body; b.replaceChildren();
  b.append(h('button', { type: 'button', class: 'btn primary', onclick: () => newComment() }, h('span', { html: icon('comment', 14) }), ` ${t('Nuevo comentario')}`));
  const l = [...comments()].sort((a, x) => a.r - x.r || a.c - x.c);
  if (!l.length) b.append(h('p', { class: 'x1-muted' }, t('Esta hoja no tiene comentarios. Selecciona una celda y elige Nuevo comentario (Ctrl+Alt+M).')));
  for (const x of l) {
    const ta = h('textarea', { rows: 1, placeholder: t('Responder…') });
    ta.addEventListener('keydown', (e) => { e.stopPropagation(); if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); reply(x.id, ta.value); } });
    b.append(h('div', { class: `x3-cm${x.resolved ? ' resolved' : ''}`, 'data-id': x.id },
      h('div', { class: 'x3-cmhead' }, h('button', { type: 'button', class: 'x3-cmcell', onclick: () => C.grid.select(x.r, x.c) }, addr(x.r, x.c)), h('b', {}, x.author), h('small', {}, when(x.date)),
        h('button', { type: 'button', class: 'x1-close', title: t(x.resolved ? 'Volver a abrir' : 'Resolver conversación'), html: icon(x.resolved ? 'recover' : 'check', 13), onclick: () => resolve(x.id, !x.resolved) }),
        h('button', { type: 'button', class: 'x1-close', title: t('Eliminar conversación'), html: icon('trash', 13), onclick: () => deleteComment(x.id) })),
      h('p', {}, x.text),
      ...(x.replies || []).map((rp) => h('div', { class: 'x3-reply' }, h('b', {}, rp.author), h('small', {}, ` ${when(rp.date)}`), h('p', {}, rp.text))),
      x.resolved ? h('small', { class: 'x1-muted' }, t('Resuelto')) : ta));
  }
}
function drawComments(ctx, r1, r2, c1, c2) {
  const l = comments(); if (!l.length) return;
  for (const x of l) {
    if (x.r < r1 || x.r > r2 || x.c < c1 || x.c > c2) continue;
    const rc = C.grid.cellRect(x.r, x.c);
    ctx.save(); ctx.fillStyle = x.resolved ? '#A0A4B4' : '#7B3FE4'; ctx.beginPath(); ctx.moveTo(rc.x + rc.w - 8, rc.y); ctx.lineTo(rc.x + rc.w, rc.y); ctx.lineTo(rc.x + rc.w, rc.y + 8); ctx.closePath(); ctx.fill(); ctx.restore();
  }
}

// ================================================================ mostrar todas las notas
export function toggleAllNotes() {
  const x = X3();
  C.act('Mostrar notas', () => { x.view = { ...(x.view || {}), notes: !x.view?.notes || undefined }; }, { hf: false });
  C.shell.ribbon?.setOn?.('showNotes', !!x.view?.notes); C.grid.draw();
}
function drawAllNotes(ctx, r1, r2, c1, c2) {
  const s = C.wb.sheet; if (!s.x3?.view?.notes || !s.notes?.size) return;
  ctx.save(); ctx.font = '12px Calibri, Carlito, sans-serif'; ctx.textBaseline = 'top';
  for (const [k, txt] of s.notes) {
    const [r, c] = k.split(',').map(Number); if (r < r1 || r > r2 || c < c1 - 3 || c > c2) continue;
    const rc = C.grid.cellRect(r, c); const lines = String(txt).split('\n').flatMap((ln) => { const out = []; let cur = ''; for (const w of ln.split(' ')) { if (ctx.measureText(`${cur} ${w}`).width > 150 && cur) { out.push(cur); cur = w; } else cur = cur ? `${cur} ${w}` : w; } out.push(cur); return out; }).slice(0, 8);
    const x = rc.x + rc.w + 12, y = rc.y - 4, w = 164, hh = lines.length * 15 + 10;
    ctx.strokeStyle = '#8C7A1E'; ctx.beginPath(); ctx.moveTo(rc.x + rc.w, rc.y + 2); ctx.lineTo(x, y + 8); ctx.stroke();
    ctx.fillStyle = '#FFF8C5'; ctx.strokeStyle = '#D9C65A'; ctx.fillRect(x, y, w, hh); ctx.strokeRect(x + 0.5, y + 0.5, w, hh);
    ctx.fillStyle = '#333'; lines.forEach((ln, i) => ctx.fillText(ln, x + 6, y + 5 + i * 15));
  }
  ctx.restore();
}

// ================================================================ estadísticas del libro
export function workbookStats() {
  const wb = C.wb; const s = wb.sheet; const u = wb.usedRange(s);
  const count = (sh) => { const uu = wb.usedRange(sh); let cells = 0, f = 0; if (!uu.empty) for (let r = 0; r <= uu.r2; r++) for (let c = 0; c <= uu.c2; c++) { const v = wb.raw(r, c, sh); if (v != null && v !== '') { cells++; if (isFormula(r, c, sh)) f++; } } return { cells, f }; };
  const cur = count(s); let all = { cells: 0, f: 0 }; for (const sh of wb.sheets) { const x = count(sh); all = { cells: all.cells + x.cells, f: all.f + x.f }; }
  const sum = (fn) => wb.sheets.reduce((a, sh) => a + fn(sh), 0);
  const rows = [
    ['Hoja actual', s.name, ''], ['Final de la hoja', u.empty ? '—' : addr(u.r2, u.c2), ''], ['Celdas con datos', cur.cells, all.cells], ['Fórmulas', cur.f, all.f],
    ['Tablas', (s.x3?.tables || []).length, sum((sh) => (sh.x3?.tables || []).length)], ['Tablas dinámicas', s.pivot ? 1 : 0, sum((sh) => (sh.pivot ? 1 : 0))], ['Gráficos', s.charts.length, sum((sh) => sh.charts.length)],
    ['Imágenes, formas y cuadros de texto', (s.x3?.shapes || []).length, sum((sh) => (sh.x3?.shapes || []).length)], ['Notas', s.notes.size, sum((sh) => sh.notes.size)], ['Comentarios', comments(s).length, sum((sh) => (sh.x3?.comments || []).length)],
    ['Hojas', '', wb.sheets.length], ['Nombres definidos', '', (wb.names || []).length],
  ];
  const tb = h('table', { class: 'x1-table x3-stats' }, h('tr', {}, h('th', {}, ''), h('th', {}, t('Hoja actual')), h('th', {}, t('Libro'))), ...rows.map(([k, a, b]) => h('tr', {}, h('td', {}, t(k)), h('td', {}, String(a)), h('td', {}, String(b)))));
  modal({ title: 'Estadísticas del libro', body: tb, width: '460px' });
  return Object.fromEntries(rows.map(([k, a, b]) => [k, [a, b]]));
}
