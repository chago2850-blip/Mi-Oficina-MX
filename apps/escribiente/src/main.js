// Escribiente — procesador de textos de Mi Oficina MX. GPL-3.0-or-later
import { OfficeShell, h, $, $$, icon, toast, modal, form, dropdown, esc, api, closeDropdown, localizeHtml, tf, t } from '../../shared/office.js';
import { TEMPLATES as BASE_TEMPLATES, thumb } from './templates.js';
import { PRO_TEMPLATES, proThumb, pageCm } from './plantillas-pro.js';
const TEMPLATES = [...BASE_TEMPLATES, ...PRO_TEMPLATES];
// vista previa con los estilos de tabla ya aplicados
function styledThumb(t) { const d = document.createElement('div'); d.innerHTML = proThumb(t); for (const tb of d.querySelectorAll('table[data-tstyle]')) TB.restyle(tb); return d.innerHTML; }
import { htmlToDocx } from './docx-out.js';
import { docxToHtml, textToHtml, markdownToHtml, sanitize, htmlToText } from './docx-in.js';
import { readCoreProps } from '../../shared/coreprops.js';
import * as F from './features.js';
import * as F3 from './fase3.js';
import * as FX from './formato.js';
import * as ES from './estilos.js';
import * as TB from './tablas.js';
import * as TC from './tabla-cinta.js';
import * as RG from './reglas.js';
import * as IN from './insertar.js';
import * as PG from './pagina.js';
import * as HT from './herramientas.js';
import * as RV from './revision.js';
import * as PG2 from './pegar.js';
import * as AR from './archivo.js';
import * as IM from './imagen.js';
import * as GX from './graficos.js';
import * as WD from './word.js';
import * as SC from './seccion.js';
import * as CC from './controles.js';
import * as VW from './vistas.js';
import * as DZ from './diseno.js';
import * as FXT from './efectos.js';
import { FONT_LIST, SYSTEM_FONTS, onSystemFonts, addFontOptions } from '../../shared/fuentes.js';
import { rtfToHtml } from './rtf.js';
import * as CXE from './complementos.js';
import { odtToHtml, htmlToOdt } from './odt.js';

const CM = 37.7953; // px por cm
const PAGE_SIZES = {
  carta: { name: 'Carta (21.6 × 27.9 cm)', w: 816, h: 1056 },
  oficio: { name: 'Oficio México (21.6 × 34 cm)', w: 816, h: 1285 },
  legal: { name: 'Legal (21.6 × 35.6 cm)', w: 816, h: 1344 },
  a4: { name: 'A4 (21 × 29.7 cm)', w: 794, h: 1123 },
  a5: { name: 'A5 (14.8 × 21 cm)', w: 559, h: 794 },
};
const FONTS = FONT_LIST;
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 60, 72];
const BLOCK_STYLES = [
  ['p', 'Normal'], ['title', 'Título'], ['subtitle', 'Subtítulo'], ['h1', 'Título 1'], ['h2', 'Título 2'], ['h3', 'Título 3'], ['h4', 'Título 4'], ['blockquote', 'Cita'],
];
const BLOCK_TAGS = /^(P|H[1-6]|BLOCKQUOTE|LI|DIV|TD|TH)$/;

// ------------------------------------------------------------------ estado del documento
const state = {
  page: { size: 'carta', w: 816, h: 1056, mt: 2.5 * CM, mb: 2.5 * CM, ml: 3 * CM, mr: 3 * CM, landscape: false, gap: 24 },
  header: '', footer: '', pageNumbers: 'footer-center',
  comments: [], footnotes: {}, endnotes: {}, track: false, watermark: null, pageColor: null, merge: null, pageFns: [], enPos: null,
  zoom: 100, pages: 1, pageOf: [],
};

// ------------------------------------------------------------------ DOM del área de trabajo
let shell, editor, pagesEl, scroller, ruler, statusPages, statusWords, imgBox, selImg = null;

function buildWorkspace(ws) {
  scroller = h('div', { class: 'scroller', role: 'region', 'aria-label': 'Páginas del documento', tabindex: '0' });
  ruler = h('div', { class: 'ruler', 'aria-hidden': 'true' });
  pagesEl = h('div', { class: 'pages' });
  editor = h('div', { id: 'editor', class: 'doc', contenteditable: 'true', spellcheck: 'true', role: 'textbox', 'aria-multiline': 'true', 'aria-label': 'Documento' });
  imgBox = h('div', { class: 'imgbox', hidden: true }, ...['nw', 'ne', 'sw', 'se'].map((c) => h('div', { class: `hd ${c}`, 'data-h': c })));
  pagesEl.append(editor, imgBox);
  scroller.append(ruler, pagesEl);
  ws.append(scroller, h('div', { id: 'printRoot' }));

  editor.addEventListener('input', (e) => { PG2.onEdited(); if (e.inputType === 'insertParagraph') ES.onNewParagraph(); shell.markDirty(); schedulePaginate(); updateCounts(); });
  editor.addEventListener('keyup', (e) => PG2.onKeyUp(e));
  editor.addEventListener('keydown', onEditorKey);
  editor.addEventListener('paste', onPaste);
  editor.addEventListener('mousedown', (e) => VW.onClick(e));
  editor.addEventListener('click', (e) => {
    if (e.target.tagName === 'IMG') selectImage(e.target); else selectImage(null);
    const a = e.target.closest('a');
    if (a && (e.ctrlKey || e.metaKey)) { e.preventDefault(); window.open(a.href); }
  });
  pagesEl.addEventListener('mousedown', (e) => {
    // Clic en el margen o debajo del texto: el cursor va al final más cercano
    if (e.target === pagesEl || e.target.classList.contains('sheet')) {
      e.preventDefault();
      editor.focus();
      if (!caretAtPoint(e.clientX, e.clientY)) placeCaretAtEnd();
    }
  });
  // Doble clic en cualquier parte de la hoja: «hacer clic y escribir» como en Word
  pagesEl.addEventListener('dblclick', (e) => {
    if (e.target.closest('.hf-l, img, table, .pb, .cbk, .otab, .fld, .mf')) return;
    if (e.target !== pagesEl && e.target !== editor && !e.target.classList.contains('sheet')) return;
    clickAndType(e.clientX, e.clientY);
  });
  document.addEventListener('selectionchange', () => { if (editor.contains(document.getSelection().anchorNode)) { saveSelection(); reflectState(); F.refreshStylesPane(); const b = currentBlock(); if (b !== drawRuler.block) { drawRuler.block = b; drawRuler(); } else RG.drawV(); } });
  scroller.addEventListener('scroll', () => { updateStatusPage(); positionImgBox(); });
  new ResizeObserver(() => schedulePaginate()).observe(editor);
  imgBox.addEventListener('mousedown', startImgResize);
}

// ------------------------------------------------------------------ selección
let savedRange = null;
function saveSelection() {
  const s = document.getSelection();
  if (s.rangeCount && editor.contains(s.anchorNode)) savedRange = s.getRangeAt(0).cloneRange();
}
function restoreSelection() {
  if (document.activeElement !== editor) editor.focus({ preventScroll: true });
  if (savedRange) { const s = document.getSelection(); s.removeAllRanges(); s.addRange(savedRange); }
}
function placeCaretAtEnd() {
  const r = document.createRange();
  const last = editor.lastElementChild || editor;
  r.selectNodeContents(last); r.collapse(false);
  const s = document.getSelection(); s.removeAllRanges(); s.addRange(r);
}
function currentBlock() {
  const s = document.getSelection();
  let n = s.anchorNode;
  if (!n || !editor.contains(n)) return null;
  if (n.nodeType === 3) n = n.parentElement;
  while (n && n !== editor && !BLOCK_TAGS.test(n.tagName)) n = n.parentElement;
  return n === editor ? null : n;
}
function selectedBlocks() {
  const s = document.getSelection();
  if (!s.rangeCount) return [];
  const r = s.getRangeAt(0);
  const all = [...editor.querySelectorAll('p,h1,h2,h3,h4,h5,h6,blockquote,li,td,th')].filter((b) => !b.querySelector('p,h1,h2,h3,h4,h5,h6,li'));
  const out = all.filter((b) => r.intersectsNode(b));
  if (!out.length) { const b = currentBlock(); if (b) out.push(b); }
  return out;
}
const exec = (cmd, val = null) => { restoreSelection(); if (/List$/.test(cmd)) listCmd(cmd); else { document.execCommand(cmd, false, val); if (/dent$/.test(cmd)) fixLists(); } saveSelection(); shell.markDirty(); schedulePaginate(); reflectState(); };
// listas: Chromium mueve el cursor al principio; se deja donde estaba
function listCmd(cmd) {
  const s = getSelection(); const r0 = s.rangeCount ? s.getRangeAt(0) : null;
  // posición como número de caracteres desde el principio del párrafo (Chromium rehace los nodos de texto)
  const blk = r0 && (r0.startContainer.nodeType === 3 ? r0.startContainer.parentElement : r0.startContainer).closest('p,h1,h2,h3,h4,h5,h6,li,blockquote,div');
  let off = -1;
  if (blk && r0.collapsed && editor.contains(blk)) { const pr = document.createRange(); pr.selectNodeContents(blk); pr.setEnd(r0.startContainer, r0.startOffset); off = pr.toString().length; }
  document.execCommand(cmd); fixLists();
  if (off < 0) return;
  const s2 = getSelection(); const n = s2.anchorNode; const li = n && (n.nodeType === 3 ? n.parentElement : n).closest('li,p,h1,h2,h3,h4,h5,h6,blockquote,div');
  if (!li || !editor.contains(li)) return;
  const tw = document.createTreeWalker(li, NodeFilter.SHOW_TEXT, { acceptNode: (x) => (x.parentElement.closest('ol,ul') !== li.closest('ol,ul') && li.tagName === 'LI' ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT) });
  let left = off; let tn;
  while ((tn = tw.nextNode())) { if (left <= tn.length) { const r = document.createRange(); r.setStart(tn, left); r.collapse(true); s2.removeAllRanges(); s2.addRange(r); return; } left -= tn.length; }
}
// Chromium deja la lista dentro del párrafo (<p><ol>…</ol></p>): se saca la lista y se conserva el texto de alrededor
function fixLists() {
  const sel = getSelection(); const r0 = sel.rangeCount ? sel.getRangeAt(0) : null;
  const keep = r0 && { sc: r0.startContainer, so: r0.startOffset, ec: r0.endContainer, eo: r0.endOffset }; // nodos, no un rango vivo (se movería al mover la lista)
  for (const l of [...editor.querySelectorAll('p > ol, p > ul, h1 > ol, h1 > ul, h2 > ol, h2 > ul, h3 > ol, h3 > ul, h4 > ol, h4 > ul, h5 > ol, h5 > ul, h6 > ol, h6 > ul, blockquote > ol, blockquote > ul')]) {
    const p = l.parentElement; if (!p || p === editor) continue;
    const after = p.cloneNode(false); let n = l.nextSibling; while (n) { const nx = n.nextSibling; after.append(n); n = nx; }
    p.after(l); l.after(after);
    const empty = (x) => !x.textContent.trim() && !x.querySelector('img,span.eq,sup');
    if (empty(after)) after.remove(); if (empty(p)) p.remove();
  }
  // elementos de lista dentro de otro elemento (al quitar sangría): pasan detrás
  for (const li of [...editor.querySelectorAll('li > li')]) { const par = li.parentElement; let n = li; const move = []; while (n) { move.push(n); n = n.nextSibling; } par.after(...move); }
  if (keep && editor.contains(keep.sc) && editor.contains(keep.ec)) { try { const r = document.createRange(); r.setStart(keep.sc, keep.so); r.setEnd(keep.ec, keep.eo); sel.removeAllRanges(); sel.addRange(r); } catch { /* */ } }
}

// Aplica un estilo de texto (tamaño, fuente) a la selección mediante <span style>
// Aplica varias propiedades CSS a la selección (cadena vacía = quitar la propiedad)
function applySpanStyles(styles, { hidden, attrs } = {}) {
  restoreSelection();
  const s = document.getSelection();
  if (!s.rangeCount) return;
  const setOn = (span) => {
    for (const [k, v] of Object.entries(styles)) { if (v === '' || v == null) span.style[k] = ''; else span.style[k] = v; }
    if (hidden != null) span.classList.toggle('hidden-text', !!hidden);
    for (const [k, v] of Object.entries(attrs || {})) { if (v == null) span.removeAttribute(k); else span.setAttribute(k, v); span.querySelectorAll(`[${k}]`).forEach((d) => d.removeAttribute(k)); }
    if (!span.getAttribute('style')) span.removeAttribute('style');
    // los descendientes con el mismo estilo directo dejan de pisarlo
    span.querySelectorAll('span').forEach((d) => { for (const k of Object.keys(styles)) d.style[k] = ''; if (hidden != null) d.classList.remove('hidden-text'); if (!d.getAttribute('style')) d.removeAttribute('style'); });
  };
  if (s.isCollapsed) {
    const span = document.createElement('span'); setOn(span); span.textContent = '\u200B';
    const r = s.getRangeAt(0); r.insertNode(span);
    r.setStart(span.firstChild, 1); r.collapse(true); s.removeAllRanges(); s.addRange(r);
  } else {
    document.execCommand('styleWithCSS', false, true);
    document.execCommand('fontSize', false, '7');
    const marked = [...editor.querySelectorAll('[style*="xxx-large"], font[size="7"]')];
    for (const el of marked) {
      const span = document.createElement('span');
      if (el.tagName === 'SPAN' || el.tagName === 'FONT') {
        span.setAttribute('style', (el.getAttribute('style') || '').replace(/font-size:\s*xxx-large;?/, ''));
        span.innerHTML = el.innerHTML; el.replaceWith(span);
      } else {
        // Chrome puso el tamaño en un <b>/<i>/<u>…: se quita de ahí y el estilo va en un span interior
        el.style.fontSize = ''; if (!el.getAttribute('style')) el.removeAttribute('style');
        span.append(...el.childNodes); el.append(span);
      }
      setOn(span);
    }
  }
  saveSelection(); shell.markDirty(); schedulePaginate(); reflectState();
}
function applySpanStyle(prop, value) {
  restoreSelection();
  const s = document.getSelection();
  if (!s.rangeCount) return;
  document.execCommand('styleWithCSS', false, true);
  if (s.isCollapsed) {
    // Sin selección: se inserta un span vacío para que lo siguiente que se escriba tenga ese estilo.
    const span = document.createElement('span');
    span.style[prop] = value;
    span.textContent = '\u200B';
    const r = s.getRangeAt(0); r.insertNode(span);
    r.setStart(span.firstChild, 1); r.collapse(true); s.removeAllRanges(); s.addRange(r);
  } else {
    document.execCommand('fontSize', false, '7');
    editor.querySelectorAll('span[style*="xxx-large"], font[size="7"]').forEach((el) => {
      const span = document.createElement('span');
      span.setAttribute('style', (el.getAttribute('style') || '').replace(/font-size:\s*xxx-large;?/, ''));
      span.style[prop] = value;
      if (prop !== 'fontSize' && el.dataset.keepSize) span.style.fontSize = el.dataset.keepSize;
      span.innerHTML = el.innerHTML;
      el.replaceWith(span);
    });
  }
  saveSelection(); shell.markDirty(); schedulePaginate(); reflectState();
}
function applyFontFamily(name) {
  const stack = (FONTS.find((f) => f[0] === name) || [name, `"${name}"`])[1];
  restoreSelection();
  document.execCommand('styleWithCSS', false, true);
  document.execCommand('fontName', false, stack);
  saveSelection(); shell.markDirty(); schedulePaginate(); reflectState();
}
function setBlockStyle(kind) {
  restoreSelection();
  if (['p', 'h1', 'h2', 'h3', 'h4', 'blockquote'].includes(kind)) document.execCommand('formatBlock', false, kind);
  else { document.execCommand('formatBlock', false, 'p'); }
  selectedBlocks().forEach((b) => {
    if (b.tagName === 'P') { b.classList.remove('title', 'subtitle'); if (kind === 'title' || kind === 'subtitle') b.classList.add(kind); }
  });
  saveSelection(); shell.markDirty(); schedulePaginate(); reflectState();
}
function adjustSize(delta) {
  const cur = parseFloat(currentFontSizePt()) || 11;
  const idx = SIZES.findIndex((s) => s >= cur);
  const next = delta > 0 ? SIZES[Math.min(SIZES.length - 1, (SIZES[idx] === cur ? idx + 1 : idx))] : SIZES[Math.max(0, (idx === -1 ? SIZES.length : idx) - 1)];
  applySpanStyle('fontSize', `${next}pt`);
}
function currentFontSizePt() {
  const s = document.getSelection();
  let n = s.anchorNode; if (!n) return '11';
  if (n.nodeType === 3) n = n.parentElement;
  if (!editor.contains(n)) return '11';
  const px = parseFloat(getComputedStyle(n).fontSize);
  return String(Math.round(px * 0.75 * 2) / 2);
}
function setLineHeight(v) {
  selectedBlocks().forEach((b) => { b.style.lineHeight = v; });
  shell.markDirty(); schedulePaginate();
}
function setIndent(delta) {
  const b = selectedBlocks();
  if (b.some((x) => x.tagName === 'LI')) { exec(delta > 0 ? 'indent' : 'outdent'); return; }
  b.forEach((x) => { const cur = x.style.marginLeft ? parseFloat(getComputedStyle(x).marginLeft) || 0 : 0; const n = Math.max(0, cur + delta * 48); x.style.marginLeft = n ? `${n}px` : ''; });
  shell.markDirty(); schedulePaginate();
}

// ------------------------------------------------------------------ teclado y pegado
let plainPaste = false;
function onEditorKey(e) {
  if (PG2.onKeyDown(e)) return;
  if (VW.onKey(e)) return;
  const mod = e.ctrlKey || e.metaKey;
  if (mod && e.shiftKey && !e.altKey && e.key.toLowerCase() === 'v') { plainPaste = true; setTimeout(() => { plainPaste = false; }, 400); }
  if (mod && !e.shiftKey && !e.altKey) {
    const k = e.key.toLowerCase();
    if (k === 'b') { e.preventDefault(); exec('bold'); }
    else if (k === 'i') { e.preventDefault(); exec('italic'); }
    else if (k === 'u') { e.preventDefault(); exec('underline'); }
    else if (k === 'e') { e.preventDefault(); exec('justifyCenter'); }
    else if (k === 'l') { e.preventDefault(); exec('justifyLeft'); }
    else if (k === 'r') { e.preventDefault(); exec('justifyRight'); }
    else if (k === 'j') { e.preventDefault(); exec('justifyFull'); }
    else if (k === 'k') { e.preventDefault(); insertLink(); }
    else if (k === 'enter') { e.preventDefault(); insertPageBreak(); }
    else if (k === ']') { e.preventDefault(); adjustSize(1); }
    else if (k === '[') { e.preventDefault(); adjustSize(-1); }
    else if (k === 'd' && !e.shiftKey) { e.preventDefault(); saveSelection(); FX.fontDialog(); }
    else if (k === 'f10') { e.preventDefault(); onCommand('marks'); }
  }
  if (mod && e.key === 'F11') { e.preventDefault(); onCommand('stylesPane'); }
  if (mod && !e.shiftKey && !e.altKey && e.key.toLowerCase() === 'g') { e.preventDefault(); saveSelection(); WD.goToDialog(); }
  if (mod && e.altKey && e.code === 'Space') { e.preventDefault(); saveSelection(); WD.toggleReadAloud(); }
  if (!mod && !e.shiftKey && !e.altKey && e.key === 'F3') { if (WD.expandAutoText()) e.preventDefault(); }
  if (e.key === 'F9' && !mod) { e.preventDefault(); IN.updateAll(); }
  if (mod && e.key === 'F7') { e.preventDefault(); onCommand('thesaurus'); }
  if (!mod && !e.shiftKey && e.key === 'F7') { e.preventDefault(); onCommand('docReview'); }
  if (mod && e.shiftKey && e.key === 'Enter') { e.preventDefault(); saveSelection(); IN.insertColumnBreak(); }
  if (e.shiftKey && !mod && e.key === 'F3') { e.preventDefault(); saveSelection(); const sel = document.getSelection().toString(); FX.changeCase(sel === sel.toLocaleUpperCase('es') ? 'lower' : sel === sel.toLocaleLowerCase('es') ? 'title' : 'upper'); }
  if (mod && e.altKey && /^[1-3]$/.test(e.key)) { e.preventDefault(); setBlockStyle(`h${e.key}`); }
  if (mod && e.altKey && e.key === '0') { e.preventDefault(); setBlockStyle('p'); }
  if (e.key === 'Tab') {
    const b = currentBlock();
    const cell = b && b.closest('td,th');
    if (cell) { e.preventDefault(); moveCell(cell, e.shiftKey ? -1 : 1); return; }
    if (b && b.tagName === 'LI') { e.preventDefault(); exec(e.shiftKey ? 'outdent' : 'indent'); return; }
    e.preventDefault(); if (e.shiftKey) return; F.insertTab(); shell.markDirty(); schedulePaginate();
  }
  if ((e.key === 'Delete' || e.key === 'Backspace') && !selImg && !mod && deleteBreak(e.key === 'Backspace')) { e.preventDefault(); return; }
  if ((e.key === 'Delete' || e.key === 'Backspace') && selImg) { e.preventDefault(); selImg.remove(); selectImage(null); shell.markDirty(); schedulePaginate(); }
  // Evita que el editor quede vacío sin párrafo
  if (e.key === 'Backspace' || e.key === 'Delete') setTimeout(() => { if (!editor.firstElementChild) editor.innerHTML = '<p><br></p>'; }, 0);
}
// Retroceso/Supr junto a un salto de página (div.pb) o de columna (span.cbk): Chrome no borra
// los elementos no editables, así que se seleccionan y se borran con deshacer.
function deleteBreak(back) {
  const sel = document.getSelection();
  if (!sel.rangeCount || !sel.isCollapsed || !editor.contains(sel.anchorNode)) return false;
  const r = sel.getRangeAt(0);
  const isBreak = (n) => n && n.nodeType === 1 && (n.classList.contains('pb') || n.classList.contains('cbk'));
  const blank = (n) => n && n.nodeType === 3 && !n.nodeValue.replace(/[\u200B\s]/g, '');
  // nodo vecino dentro del mismo flujo (salta textos vacíos)
  const sib = (n, dir) => { let x = dir < 0 ? n.previousSibling : n.nextSibling; while (blank(x)) x = dir < 0 ? x.previousSibling : x.nextSibling; return x; };
  let target = null;
  // 1) salto en línea (cbk) justo antes/después del cursor
  const c = r.startContainer; const o = r.startOffset;
  if (c.nodeType === 3) {
    const txt = c.nodeValue; const edge = back ? !txt.slice(0, o).replace(/\u200B/g, '') : !txt.slice(o).replace(/\u200B/g, '');
    if (edge && isBreak(sib(c, back ? -1 : 1))) target = sib(c, back ? -1 : 1);
  } else if (c.nodeType === 1) {
    const n = back ? c.childNodes[o - 1] : c.childNodes[o];
    if (isBreak(n)) target = n; else if (blank(n) && isBreak(sib(n, back ? -1 : 1))) target = sib(n, back ? -1 : 1);
  }
  // 2) salto de página entre bloques: cursor al inicio (o al final) del bloque de primer nivel
  if (!target) {
    let top = c.nodeType === 1 ? c : c.parentNode;
    if (top === editor) return false;
    while (top && top.parentNode !== editor) top = top.parentNode;
    if (!top) return false;
    const pre = document.createRange();
    if (back) { pre.setStart(top, 0); pre.setEnd(r.startContainer, r.startOffset); } else { pre.setStart(r.startContainer, r.startOffset); pre.setEnd(top, top.childNodes.length); }
    const frag = pre.cloneContents();
    const empty = !frag.textContent.replace(/[\u200B\s]/g, '') && !frag.querySelector?.('img,table,hr,.otab,.cbk,.fld');
    if (!empty) return false;
    const nb = sib(top, back ? -1 : 1);
    if (isBreak(nb)) target = nb;
  }
  if (!target) return false;
  const rr = document.createRange(); rr.setStartBefore(target); rr.setEndAfter(target);
  sel.removeAllRanges(); sel.addRange(rr);
  const n0 = editor.querySelectorAll('.pb,.cbk').length;
  document.execCommand('delete');
  if (editor.contains(target) && editor.querySelectorAll('.pb,.cbk').length >= n0) { const after = target.nextSibling; const parent = target.parentNode; target.remove(); const r2 = document.createRange(); if (after) r2.setStartBefore(after); else r2.selectNodeContents(parent); r2.collapse(true); sel.removeAllRanges(); sel.addRange(r2); }
  shell.markDirty(); schedulePaginate();
  return true;
}
// --- hacer clic y escribir
function lastBlockBottom() {
  const kids = [...editor.children].filter((k) => !k.classList.contains('pb') && k.getClientRects().length);
  const last = kids[kids.length - 1];
  return last ? { el: last, bottom: last.getBoundingClientRect().bottom + (parseFloat(getComputedStyle(last).marginBottom) || 0) * state.zoom / 100 } : null;
}
// coloca el cursor en el punto más cercano del texto (devuelve false si el punto queda debajo del texto)
function caretAtPoint(x, y) {
  const lb = lastBlockBottom(); if (!lb || y > lb.bottom) return false;
  const er = editor.getBoundingClientRect();
  const cx = Math.max(er.left + 2, Math.min(er.right - 2, x));
  const r = document.caretRangeFromPoint?.(cx, y);
  if (!r || !editor.contains(r.startContainer)) return false;
  const sel = document.getSelection(); sel.removeAllRanges(); sel.addRange(r); saveSelection();
  return true;
}
function clickAndType(x, y) {
  editor.focus();
  if (caretAtPoint(x, y)) return;
  const lb = lastBlockBottom(); const z = state.zoom / 100;
  if (!lb) { placeCaretAtEnd(); return; }
  // líneas vacías necesarias para llegar al punto (como Word)
  const lineH = (11 * 1.15 + 8) * (96 / 72) * z;
  const n = Math.max(1, Math.min(400, Math.round((y - lb.bottom) / lineH) + 1));
  placeCaretAtEnd();
  const lastEl = editor.lastElementChild;
  const textual = lastEl && /^(P|H[1-6]|BLOCKQUOTE|DIV)$/.test(lastEl.tagName) && !lastEl.classList.contains('pb') && !lastEl.classList.contains('toc');
  let target;
  if (textual && !lastEl.textContent.replace(/[\u200B\s]/g, '') && !lastEl.querySelector('img') && n === 1) target = lastEl;
  else {
    document.execCommand('insertHTML', false, '<p><br></p>'.repeat(n));
    target = editor.lastElementChild;
    // si el último párrafo era un título, los nuevos son párrafos normales
    if (target && target.tagName !== 'P') { const p = document.createElement('p'); p.innerHTML = '<br>'; editor.append(p); target = p; }
  }
  // alineación según dónde se hizo el doble clic
  const er = editor.getBoundingClientRect(); const rel = (x - er.left) / Math.max(1, er.width);
  const align = rel > 0.35 && rel < 0.65 ? 'center' : rel >= 0.8 ? 'right' : '';
  if (target) {
    if (align) target.style.textAlign = align; else if (target.style.textAlign) target.style.textAlign = '';
    const r = document.createRange(); r.setStart(target, 0); r.collapse(true);
    const sel = document.getSelection(); sel.removeAllRanges(); sel.addRange(r); saveSelection();
  }
  shell.markDirty(); schedulePaginate();
}
function moveCell(cell, dir) {
  const cells = [...cell.closest('table').querySelectorAll('td,th')].filter((c) => !c.closest('tr.tpush, tr.trep'));
  let i = cells.indexOf(cell) + dir;
  if (i >= cells.length && dir > 0) { tableOp('rowBelow'); return moveCell(cell, dir); }
  i = Math.max(0, Math.min(cells.length - 1, i));
  const r = document.createRange(); r.selectNodeContents(cells[i]);
  const s = document.getSelection(); s.removeAllRanges(); s.addRange(r);
}
function onPaste(e) {
  const html = e.clipboardData.getData('text/html');
  const text = e.clipboardData.getData('text/plain');
  if (html || (text && plainPaste)) {
    e.preventDefault();
    PG2.paste({ html, text }, plainPaste ? 'text' : 'keep');
    plainPaste = false;
  } else if ([...e.clipboardData.items].some((i) => i.type.startsWith('image/'))) {
    e.preventDefault();
    const f = [...e.clipboardData.items].find((i) => i.type.startsWith('image/')).getAsFile();
    const rd = new FileReader();
    rd.onload = () => insertImageDataUrl(rd.result);
    rd.readAsDataURL(f);
  }
}

// ------------------------------------------------------------------ paginación
let paginateRaf = 0;
function schedulePaginate() { cancelAnimationFrame(paginateRaf); paginateRaf = requestAnimationFrame(paginate); }

function pageDims() {
  const p = state.page;
  return { W: p.w, Hp: p.h, H: p.h - p.mt - p.mb, S: p.h + p.gap, cw: p.w - p.ml - p.mr };
}

function paginate() {
  if (VW.multiOpen()) return; // la vista Varias páginas oculta las páginas: no se puede medir
  const p = state.page;
  const { H, cw } = pageDims();
  // secciones (saltos de sección con su propia página): geometría de cada una
  const secs = SC.sections();
  const W = Math.max(...secs.map((x) => x.g.w));
  const g0 = secs[0].g; const cwOf = (g) => g.w - g.ml - g.mr; const leftOf = (g) => (W - g.w) / 2 + g.ml;
  editor.style.left = `${leftOf(g0)}px`;
  editor.style.top = `${p.mt}px`;
  editor.style.width = `${cw}px`;
  pagesEl.style.width = `${W}px`;
  // filas de relleno y encabezados repetidos de la paginación anterior
  editor.querySelectorAll('tr.tpush, tr.trep').forEach((r) => r.remove());
  const blocks = [...editor.children];
  // sección de cada bloque y ancho/posición de los bloques de secciones con otra página
  let si0 = 0; const secOf = blocks.map((b) => { if (b.classList.contains('sb')) { si0++; b.dataset.label = SC.labelOf(b.dataset.type); } return si0; });
  blocks.forEach((b, i) => {
    const g = secs[secOf[i]].g; const dx = leftOf(g) - leftOf(g0); const dw = cwOf(g) - cw;
    if (Math.abs(dx) < 0.5 && Math.abs(dw) < 0.5) { if (b.dataset.sx) { delete b.dataset.sx; b.style.removeProperty('--sx'); b.style.removeProperty('--sw'); } return; }
    b.dataset.sx = '1'; b.style.setProperty('--sx', `${dx}px`);
    if (b.tagName !== 'TABLE') { b.style.removeProperty('--sw'); const c0 = getComputedStyle(b); b.style.setProperty('--sw', `${cwOf(g) - (parseFloat(c0.marginLeft) || 0) - (parseFloat(c0.marginRight) || 0)}px`); }
  });
  F.layoutTabs();
  // páginas: cada una con la geometría de su sección; se crean a medida que hace falta
  const gap = p.gap;
  const pages = [{ sec: 0, T: 0 }];
  let flowSec = 0;
  const G = (k) => secs[pages[k].sec].g;
  const addPage = (sec) => { const l = pages[pages.length - 1]; pages.push({ sec, T: l.T + secs[l.sec].g.h + gap }); };
  const CS = (k) => { while (k >= pages.length) addPage(flowSec); return pages[k].T + G(k).mt - p.mt; };
  const HH = (k) => { CS(k); const g = G(k); return g.h - g.mt - g.mb; };
  const NS = (k) => CS(k + 1);
  let hint = 0;
  const pageAtY = (y) => { let k = Math.min(hint, pages.length - 1); while (k > 0 && y < CS(k)) k--; while (y >= NS(k)) k++; hint = k; return k; };
  // se quita el empuje anterior y se restaura el margen superior propio del párrafo
  for (const b of blocks) if (b.dataset.push) { b.style.marginTop = b.dataset.mt0 || ''; delete b.dataset.push; delete b.dataset.mt0; }
  const tops = blocks.map((b) => b.offsetTop);
  const hs = blocks.map((b) => b.offsetHeight);
  // se leen todos los márgenes antes de escribir estilos (leerlos dentro del bucle forzaba recalcular la página en cada salto: muy lento en documentos largos)
  const css = blocks.map((b) => getComputedStyle(b));
  const mbs = css.map((c) => parseFloat(c.marginBottom) || 0);
  const mts = css.map((c) => parseFloat(c.marginTop) || 0);
  // tablas: posición de cada fila (para partir la tabla entre páginas fila por fila)
  const tblRows = blocks.map((b) => {
    if (b.tagName !== 'TABLE') return null;
    const t0 = b.getBoundingClientRect().top; const z = (b.getBoundingClientRect().height / (b.offsetHeight || 1)) || 1;
    return TB.rowsOf(b).map((r) => { const rc = r.getBoundingClientRect(); return { r, top: (rc.top - t0) / z, h: rc.height / z }; });
  });
  const shiftAt = [];
  let shift = 0, forceNext = false;
  const pageOf = [];
  // notas al pie: reducen el espacio de la página donde aparece su llamada
  const fnOrder = F.numberFootnotes();
  const fnH = fnOrder.length ? F.footnoteHeights(cw) : {};
  const pageFns = []; const pageFnH = [];
  const fnsOf = (b) => [...new Set([...(b.matches('sup.fn') ? [b] : []), ...b.querySelectorAll('sup.fn')].map((x) => x.dataset.fid))].filter((f) => state.footnotes[f] != null);
  const extraFor = (page, fids) => { const cur = pageFns[page] || []; const add = fids.filter((f) => !cur.includes(f)); if (!add.length) return 0; return (cur.length ? 0 : 14) + add.reduce((a, f) => a + (fnH[f] || 16), 0); };
  const pushBlock = (j, add) => {
    const bj = blocks[j];
    const prevMB = j > 0 ? mbs[j - 1] : 0;
    if (!bj.dataset.push) bj.dataset.mt0 = bj.style.marginTop || '';
    bj.style.marginTop = `${Math.max(prevMB, mts[j]) + add}px`;
    bj.dataset.push = String(add);
  };
  blocks.forEach((b, i) => {
    shiftAt[i] = shift;
    let top = tops[i] + shift;
    let page = pageAtY(top);
    const fids = fnOrder.length ? fnsOf(b) : [];
    const zoneEnd = CS(page) + HH(page) - (pageFnH[page] || 0) - extraFor(page, fids);
    let add = 0;
    if (b.classList.contains('sb')) {
      // salto de sección: la siguiente sección empieza en página nueva (par o impar si se pide) o continua
      pages.length = Math.min(pages.length, page + 1); hint = Math.min(hint, page); flowSec = secOf[i]; pageOf.push(page);
      if (b.dataset.type !== 'cont') { forceNext = b.dataset.type === 'even' || b.dataset.type === 'odd' ? b.dataset.type : true; }
      return;
    }
    if (b.classList.contains('pb')) { pageOf.push(page); forceNext = true; return; }
    let overflow = false;
    if (forceNext || (b.dataset.pbb && i > 0 && pageOf[i - 1] === page && !blocks[i - 1].classList.contains('pb'))) { let np = page + 1; if ((forceNext === 'even' && (np + 1) % 2) || (forceNext === 'odd' && !((np + 1) % 2))) np += 1; add = CS(np) - top; forceNext = false; }
    else if (top >= zoneEnd - 0.5) { add = NS(page) - top; overflow = true; }
    else if (tblRows[i] && !(b.dataset.nosplit && hs[i] <= HH(page))) {
      // la tabla se parte por filas: se baja entera solo si no cabe ni su primera fila
      const R = tblRows[i]; const firstH = R.length ? R[0].h + (R[1] && [...R[0].r.children].every((c) => c.tagName === 'TH') ? R[1].h : 0) : hs[i];
      if (top + firstH > zoneEnd && top > CS(page) + 1) { add = NS(page) - top; overflow = true; }
    }
    else if (top + hs[i] > zoneEnd && hs[i] <= HH(page) && top > CS(page) + 1) { add = NS(page) - top; overflow = true; }
    // conservar con el siguiente: los párrafos marcados se van a la página nueva junto con este
    if (overflow && add > 0) {
      let j = i;
      while (j > 0 && blocks[j - 1].dataset.keepnext && pageOf[j - 1] === page && !blocks[j - 1].dataset.push && !blocks[j - 1].classList.contains('pb')) j--;
      const chainTop = tops[j] + shiftAt[j];
      if (j < i && chainTop > CS(pageAtY(chainTop)) + 1 && (tops[i] + hs[i]) - tops[j] <= HH(page)) {
        const pg = pageAtY(chainTop);
        const addJ = NS(pg) - chainTop;
        pushBlock(j, addJ);
        shift = shiftAt[j] + addJ;
        for (let k = j; k < i; k++) pageOf[k] = pg + 1;
        top = tops[i] + shift; page = pageAtY(top); add = 0;
      }
    }
    if (add > 0) {
      pushBlock(i, add);
      shift += add; top += add; page = pageAtY(top);
    }
    if (tblRows[i] && tblRows[i].length > 1) {
      const R = tblRows[i]; let local = 0;
      const heads = []; for (const x of R) { if ([...x.r.children].every((c) => c.tagName === 'TH')) heads.push(x); else break; }
      if (b.dataset.norepeat === '1') heads.length = 0;
      const ncols = TB.grid(b).cols || 1;
      for (let k = Math.max(1, heads.length); k < R.length; k++) {
        const rt = top + R[k].top + local; const pg = pageAtY(rt); const ze = CS(pg) + HH(pg) - (pageFnH[pg] || 0);
        if (rt + R[k].h <= ze || rt <= CS(pg) + 1 || R[k].h > HH(pg)) continue;
        const gap = NS(pg) - rt;
        const sp = document.createElement('tr'); sp.className = 'tpush'; sp.setAttribute('contenteditable', 'false'); sp.setAttribute('aria-hidden', 'true');
        sp.innerHTML = `<td colspan="${ncols}" style="height:${gap}px"></td>`;
        R[k].r.before(sp); local += gap;
        for (const head of heads) { const rep = head.r.cloneNode(true); rep.className = 'trep'; rep.setAttribute('contenteditable', 'false'); rep.setAttribute('aria-hidden', 'true'); R[k].r.before(rep); local += head.h; }
      }
      shift += local;
    }
    if (fids.length) { const ex = extraFor(page, fids); pageFns[page] = [...new Set([...(pageFns[page] || []), ...fids])]; pageFnH[page] = (pageFnH[page] || 0) + ex; }
    pageOf.push(page);
  });
  state.pageFns = pageFns;
  const lastBottom = blocks.length ? tops[blocks.length - 1] + shift + hs[blocks.length - 1] : 0;
  let n = Math.max(1, pageAtY(Math.max(0, lastBottom - 1)) + 1, (pageOf[pageOf.length - 1] ?? 0) + 1);
  // notas al final: después del último párrafo; si no caben, en la página siguiente
  state.enPos = null;
  const enOrder = F.endnoteOrder();
  if (enOrder.length) {
    const eh = F.endnotesHeight(cw);
    let start = lastBottom + 24; let pg = pageAtY(start);
    if (start + eh > CS(pg) + HH(pg) - (pageFnH[pg] || 0) && start > CS(pg) + 1) { pg += 1; start = CS(pg); }
    state.enPos = { page: pg, y: start - CS(pg) };
    n = Math.max(n, pg + 1);
  }
  CS(n - 1);
  state.pages = n; state.pageOf = pageOf;
  // geometría y numeración de cada página (encabezados, impresión, regla, Ir a…)
  state.pageGeo = pages.slice(0, n).map((pg) => ({ ...secs[pg.sec].g, T: pg.T, left: (W - secs[pg.sec].g.w) / 2, sec: pg.sec }));
  state.pageLabels = SC.pageLabels(secs, state.pageGeo.map((x) => x.sec));
  state.pageSecHF = state.pageGeo.map((x) => { let k = x.sec; const o = {}; for (const kind of ['header', 'footer']) { let j = k; while (j > 0 && secs[j][kind] == null) j--; o[kind] = j > 0 ? secs[j][kind] : null; } return o; });
  state.pagesW = W;
  if (editor.querySelector('.fld')) IN.updateFields();
  // hojas
  const sheets = $$('.sheet', pagesEl);
  for (let i = sheets.length; i < n; i++) pagesEl.insertBefore(h('div', { class: 'sheet' }), editor);
  $$('.sheet', pagesEl).forEach((sh, i) => {
    if (i >= n) { sh.remove(); return; }
    const pg = state.pageGeo[i];
    sh.style.top = `${pg.T}px`; sh.style.left = `${pg.left}px`; sh.style.width = `${pg.w}px`; sh.style.height = `${pg.h}px`;
    renderHeaderFooter(sh, i, n);
  });
  pagesEl.style.height = `${state.pageGeo[n - 1].T + state.pageGeo[n - 1].h}px`;
  editor.style.minHeight = `${H}px`;
  applyZoom();
  drawRuler();
  updateStatusPage();
  positionImgBox();
  VW.afterPaginate();
  clearTimeout(paginate.navT); paginate.navT = setTimeout(() => { F.renderNav(); }, 400);
  PG.drawLineNumbers();
  if (state.hyphenate) { clearTimeout(paginate.hyT); paginate.hyT = setTimeout(() => { if (HT.hyphenateDoc()) schedulePaginate(); }, 900); }
}

function hfText(tpl, i, n) { return (tpl || '').replace(/\{pagina\}/gi, String(i + 1)).replace(/\{paginas\}/gi, String(n)); }
function renderHeaderFooter(sh, i, n) {
  const p = state.pageGeo?.[i] || state.page;
  sh.replaceChildren();
  const pad = { left: `${p.ml}px`, right: `${p.mr}px` };
  const hd = PG.hfNode('header', i, n, { ...pad, top: `${Math.max(12, p.mt / 2 - 10)}px` }); if (hd) sh.append(hd);
  const ft = PG.hfNode('footer', i, n, { ...pad, bottom: `${Math.max(12, p.mb / 2 - 10)}px` }); if (ft) sh.append(ft);
  const pbd = PG.borderNode(p); if (pbd) sh.append(pbd);
  const pn = state.pageNumbers;
  if (state.pageColor) sh.style.background = state.pageColor; else sh.style.background = '';
  if (state.watermark?.text) sh.append(h('div', { class: 'wm', style: { color: state.watermark.color || '#C9CBD6' } }, state.watermark.text));
  const fns = state.pageFns?.[i];
  if (fns?.length) {
    const order = [...editor.querySelectorAll('sup.fn')].map((x) => x.dataset.fid).filter((v, k, a) => a.indexOf(v) === k);
    sh.append(h('div', { class: 'fnotes doc', style: { left: `${p.ml}px`, width: `${p.w - p.ml - p.mr}px`, bottom: `${p.mb}px` } }, ...fns.map((f) => h('div', { class: 'fnote' }, h('sup', {}, String(order.indexOf(f) + 1)), ` ${state.footnotes[f]}`))));
  }
  if (state.enPos && state.enPos.page === i) sh.append(F.endnotesEl({ left: `${p.ml}px`, width: `${p.w - p.ml - p.mr}px`, top: `${p.mt + state.enPos.y}px` }));
  if (pn && pn !== 'none') {
    const label = tf('Página {0} de {1}', state.pageLabels?.[i] ?? i + (state.firstPageNum || 1), n);
    const style = pn.startsWith('header') ? { top: `${Math.max(12, p.mt / 2 - 10)}px` } : { bottom: `${Math.max(12, p.mb / 2 - 10)}px` };
    if (pn.endsWith('center')) Object.assign(style, { left: '0', right: '0', textAlign: 'center' });
    else Object.assign(style, { right: `${p.mr}px` });
    sh.append(h('div', { class: 'num', style }, label));
  }
}

function applyZoom() {
  const z = state.zoom / 100;
  pagesEl.style.transform = `scale(${z})`;
  pagesEl.style.marginBottom = `${(parseFloat(pagesEl.style.height) || 0) * (z - 1) + 60}px`;
  // centrado cuando la página es más angosta que la ventana
  const W = state.page.w * z;
  pagesEl.style.marginLeft = pagesEl.style.marginRight = W + 48 < scroller.clientWidth ? 'auto' : '24px';
  pagesEl.style.transformOrigin = W + 48 < scroller.clientWidth ? 'top center' : 'top left';
}

function drawRuler() {
  // la regla muestra la página de la sección donde está el cursor
  const z = state.zoom / 100, p = SC.sectionGeom(SC.currentSectionIndex());
  const W = p.w * z;
  const rect = pagesEl.getBoundingClientRect(), sr = scroller.getBoundingClientRect();
  const left = rect.left - sr.left + scroller.scrollLeft + ((state.pagesW || p.w) - p.w) / 2 * z;
  ruler.replaceChildren();
  const track = h('div', { class: 'track', style: { left: `${left}px`, width: `${W}px` } },
    h('div', { class: 'm', style: { left: 0, width: `${p.ml * z}px` } }), h('div', { class: 'm', style: { right: 0, width: `${p.mr * z}px` } }));
  ruler.append(track);
  // como Word: números a los dos lados del margen izquierdo, contados desde el margen
  RG.ticks(ruler, { start: left, end: left + W, origin: left + p.ml * z, cm: CM * z });
  F.drawIndentMarkers(left + p.ml * z, z, p.w - p.ml - p.mr, p);
  F.drawTabMarkers(left + p.ml * z, z, p.w - p.ml - p.mr);
  RG.drawTableMarks(left);
  RG.drawV();
}

// ------------------------------------------------------------------ barra de estado
function updateCounts() {
  clearTimeout(updateCounts.t);
  updateCounts.t = setTimeout(() => {
    const text = (editor.innerText || '').replace(/\u00AD/g, '');
    const words = (text.match(/[\p{L}\p{N}]+(?:['’-][\p{L}\p{N}]+)*/gu) || []).length;
    statusWords.textContent = `${words.toLocaleString('es-MX')} palabras`;
    statusWords.dataset.chars = String(text.replace(/\s/g, '').length);
  }, 200);
}
function updateStatusPage() {
  if (!statusPages) return;
  const y = (scroller.scrollTop + scroller.clientHeight / 3) / (state.zoom / 100);
  const cur = Math.min(state.pages, state.pageGeo ? Math.max(0, state.pageGeo.findLastIndex((g) => g.T <= y)) + 1 : 1);
  statusPages.textContent = `Página ${cur} de ${state.pages}`;
}

// ------------------------------------------------------------------ estado de la cinta
function reflectState() {
  if (!shell) return;
  const r = shell.ribbon;
  const q = (c) => { try { return document.queryCommandState(c); } catch { return false; } };
  ['bold', 'italic', 'underline', 'strikeThrough', 'superscript', 'subscript', 'insertUnorderedList', 'insertOrderedList'].forEach((c) => r.setOn(c, q(c)));
  const b = currentBlock();
  const align = b ? getComputedStyle(b).textAlign : 'left';
  r.setOn('justifyLeft', align === 'left' || align === 'start');
  r.setOn('justifyCenter', align === 'center');
  r.setOn('justifyRight', align === 'right' || align === 'end');
  r.setOn('justifyFull', align === 'justify');
  r.setValue('fontSize', currentFontSizePt());
  const s = document.getSelection();
  let n = s.anchorNode; if (n && n.nodeType === 3) n = n.parentElement;
  if (n && editor.contains(n)) {
    const fam = getComputedStyle(n).fontFamily.split(',')[0].replace(/["']/g, '').trim();
    const known = FONTS.find((f) => f[1].split(',').map((x) => x.trim().replace(/["']/g, '')).includes(fam));
    r.setValue('fontName', known ? known[0] : fam);
  }
  let kind = 'p';
  if (b) {
    if (/^H[1-6]$/.test(b.tagName)) kind = b.tagName.toLowerCase();
    else if (b.tagName === 'BLOCKQUOTE') kind = 'blockquote';
    else if (b.classList.contains('title')) kind = 'title';
    else if (b.classList.contains('subtitle')) kind = 'subtitle';
  }
  const sid = b?.dataset?.style && state.styles?.[b.dataset.style] ? b.dataset.style : null;
  $$('.stylegal .gi').forEach((g) => g.classList.toggle('on', sid ? g.dataset.sid === sid : (g.dataset.style === kind && !g.dataset.sid)));
  const inTable = !!(b && b.closest('table'));
  r.setOn('toggleRuler', !document.body.classList.contains('no-ruler'));
  r.setContextual('tableDesign', inTable);
  r.setContextual('tableLayout', inTable);
  if (inTable) TC.sync(); else if (TC.mode) TC.setMode(null);
  r.setContextual('picture', !!selImg);
  r.setContextual('chart', !!selImg?.classList.contains('chart'));
  if (selImg?.classList.contains('chart')) r.setOn('chart3d', GX.modelOf(selImg)?.fx3d !== false);
}

// ------------------------------------------------------------------ insertar
function insertHTMLAtCursor(html) { restoreSelection(); document.execCommand('insertHTML', false, html); saveSelection(); shell.markDirty(); schedulePaginate(); }

function insertTable(rows, cols) {
  const head = `<tr>${'<th><br></th>'.repeat(cols)}</tr>`;
  const body = Array.from({ length: rows - 1 }, () => `<tr>${'<td><br></td>'.repeat(cols)}</tr>`).join('');
  insertHTMLAtCursor(`<table><tbody>${head}${body}</tbody></table><p><br></p>`);
}
function tablePicker(anchor) {
  const box = h('div', {});
  const lbl = h('div', { class: 'hdr' }, 'Insertar tabla');
  const grid = h('div', { class: 'gridpick' });
  const cells = [];
  for (let r = 0; r < 8; r++) for (let c = 0; c < 10; c++) {
    const s = h('span', { 'data-r': r, 'data-c': c });
    cells.push(s); grid.append(s);
  }
  grid.addEventListener('mouseover', (e) => {
    const t = e.target.closest('span'); if (!t) return;
    const R = +t.dataset.r, C = +t.dataset.c;
    cells.forEach((s) => s.classList.toggle('on', +s.dataset.r <= R && +s.dataset.c <= C));
    lbl.textContent = `Tabla de ${C + 1} × ${R + 1}`;
  });
  grid.addEventListener('click', (e) => { const t = e.target.closest('span'); if (!t) return; closeDropdown(); insertTable(+t.dataset.r + 1, +t.dataset.c + 1); });
  box.append(lbl, grid, h('button', { class: 'mi', onclick: async () => { closeDropdown(); const v = await form('Insertar tabla', [{ name: 'cols', label: 'Columnas', type: 'number', value: 3, min: 1, max: 30 }, { name: 'rows', label: 'Filas', type: 'number', value: 4, min: 1, max: 300 }], 'Insertar'); if (v) insertTable(Math.max(1, v.rows), Math.max(1, v.cols)); }, html: `${icon('table', 18)}<span>Más opciones…</span>` }));
  dropdown(anchor, box);
}
function tableOp(op, arg) {
  const b = currentBlock();
  if (!(b && b.closest('td,th')) && !TB.selCells().length) return;
  switch (op) {
    case 'rowAbove': return TB.insertRows('above');
    case 'rowBelow': return TB.insertRows('below');
    case 'colLeft': return TB.insertCols('left');
    case 'colRight': return TB.insertCols('right');
    case 'delRow': return TB.deleteRows();
    case 'delCol': return TB.deleteCols();
    case 'delTable': return TB.deleteTable();
    case 'shade': return TB.shadeCells(arg);
    case 'header': return TB.toggleHeaderRow();
    default:
  }
}

function insertImageDataUrl(url) {
  const img = new Image();
  img.onload = () => {
    const max = pageDims().cw;
    const w = Math.min(img.naturalWidth, max);
    insertHTMLAtCursor(`<img src="${url}" width="${Math.round(w)}" alt="">`);
    setTimeout(schedulePaginate, 50);
  };
  img.src = url;
}
async function insertImage() {
  if (!api) return;
  const f = await api.openImage();
  if (!f) return;
  const b64 = btoa(Array.from(f.bytes, (c) => String.fromCharCode(c)).join(''));
  insertImageDataUrl(`data:${f.mime};base64,${b64}`);
}

async function insertLink() {
  saveSelection();
  const s = document.getSelection();
  const a = s.anchorNode && (s.anchorNode.nodeType === 3 ? s.anchorNode.parentElement : s.anchorNode).closest('a');
  const v = await form('Insertar vínculo', [
    { name: 'text', label: 'Texto a mostrar', value: a ? a.textContent : s.toString() },
    { name: 'url', label: 'Dirección (URL o correo)', value: a ? a.getAttribute('href') : 'https://', placeholder: 'https://…' },
  ], 'Aceptar');
  if (!v || !v.url) return;
  let url = v.url.trim();
  if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(url)) url = `mailto:${url}`;
  if (!/^(https?:|mailto:)/i.test(url)) url = `https://${url}`;
  if (a) { a.href = url; a.textContent = v.text || url; shell.markDirty(); return; }
  insertHTMLAtCursor(`<a href="${esc(url)}">${esc(v.text || url)}</a>`);
}

function insertPageBreak() {
  insertHTMLAtCursor('<div class="pb" contenteditable="false"></div><p><br></p>');
}

async function insertSymbol(anchor) {
  const syms = '© ® ™ ° ± × ÷ ≠ ≤ ≥ ≈ ∞ √ π Σ µ € $ £ ¥ ¢ § ¶ † • … – — « » ¿ ¡ ñ Ñ á é í ó ú ü Á É Í Ó Ú Ü ← → ↑ ↓ ✓ ✗ ★ ☆ ♥ ☎ ✉ ½ ¼ ¾ ² ³ ‰'.split(' ');
  const box = h('div', { class: 'swatches', style: { gridTemplateColumns: 'repeat(10, 26px)' } });
  syms.forEach((s) => box.append(h('button', { style: { width: '26px', height: '26px', background: '#fff', fontSize: '15px' }, onclick: () => { closeDropdown(); insertHTMLAtCursor(esc(s)); } }, s)));
  dropdown(anchor, box);
}

function buildTOC() {
  const heads = [...editor.querySelectorAll(':scope > h1, :scope > h2, :scope > h3')];
  const lines = heads.map((hd) => {
    const idx = [...editor.children].indexOf(hd);
    return `<div class="toc-l l${hd.tagName[1]}"><span>${esc(hd.textContent)}</span><span></span><span>${(state.pageOf[idx] ?? 0) + 1}</span></div>`;
  }).join('') || '<div class="toc-l"><span>Usa los estilos Título 1, 2 y 3 para generar el índice.</span></div>';
  return `<div class="toc" contenteditable="false"><div class="toc-h">Contenido</div>${lines}</div>`;
}
function insertTOC() {
  const existing = editor.querySelector('.toc:not([data-kind])');
  if (existing) { existing.outerHTML = buildTOC(); schedulePaginate(); setTimeout(() => { const t = editor.querySelector('.toc:not([data-kind])'); if (t) t.outerHTML = buildTOC(); }, 60); toast('Índice actualizado'); shell.markDirty(); return; }
  insertHTMLAtCursor(`${buildTOC()}<p><br></p>`);
  setTimeout(() => { const t = editor.querySelector('.toc:not([data-kind])'); if (t) t.outerHTML = buildTOC(); }, 80);
}

// ------------------------------------------------------------------ imágenes: seleccionar y cambiar tamaño
function selectImage(img) {
  $$('img.sel', editor).forEach((i) => i.classList.remove('sel'));
  selImg = img;
  if (img) img.classList.add('sel');
  imgBox.hidden = !img;
  positionImgBox();
  reflectState();
}
function positionImgBox() {
  if (!selImg || !selImg.isConnected) { imgBox.hidden = true; return; }
  imgBox.style.left = `${selImg.offsetLeft + editor.offsetLeft}px`;
  imgBox.style.top = `${selImg.offsetTop + editor.offsetTop}px`;
  imgBox.style.width = `${selImg.offsetWidth}px`;
  imgBox.style.height = `${selImg.offsetHeight}px`;
}
function startImgResize(e) {
  const hd = e.target.dataset.h; if (!hd || !selImg) return;
  e.preventDefault();
  const z = state.zoom / 100, x0 = e.clientX, w0 = selImg.offsetWidth, max = pageDims().cw;
  const move = (ev) => {
    const dx = (ev.clientX - x0) / z * (hd.includes('w') ? -1 : 1);
    selImg.width = Math.round(Math.max(24, Math.min(max, w0 + dx)));
    selImg.removeAttribute('height');
    IM.apply(selImg);
    positionImgBox();
  };
  const up = () => { removeEventListener('mousemove', move); removeEventListener('mouseup', up); GX.resized(selImg); shell.markDirty(); schedulePaginate(); };
  addEventListener('mousemove', move); addEventListener('mouseup', up);
}
function imageOp(op) {
  if (!selImg) return;
  const b = selImg.closest('p,div,li,td') || selImg.parentElement;
  if (op === 'left' || op === 'center' || op === 'right') b.style.textAlign = op;
  if (op === 'size') {
    form('Tamaño de la imagen', [{ name: 'w', label: 'Ancho (px)', type: 'number', value: selImg.width, min: 16, max: Math.round(pageDims().cw) }]).then((v) => { if (v) { selImg.width = v.w; selImg.removeAttribute('height'); IM.apply(selImg); GX.resized(selImg); shell.markDirty(); schedulePaginate(); } });
    return;
  }
  if (op === 'reset') { IM.resetPicture(false); return; }
  if (op === 'delete') { selImg.remove(); selectImage(null); }
  shell.markDirty(); schedulePaginate();
}

// ------------------------------------------------------------------ buscar y reemplazar
const norm = (s) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
let findState = { ranges: [], idx: -1 };
function findAll(query, { matchCase = false, accents = false } = {}) {
  const ranges = [];
  if (!query) return ranges;
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
  const nodes = []; let full = '';
  while (walker.nextNode()) { nodes.push({ n: walker.currentNode, start: full.length }); full += walker.currentNode.nodeValue; }
  const prep = (s) => { let x = s; if (!accents) x = x.normalize('NFD').replace(/[\u0300-\u036f]/g, ''); if (!matchCase) x = x.toLowerCase(); return x; };
  // la normalización NFD puede cambiar longitudes: se trabaja carácter por carácter
  const mapIdx = []; let hay = '';
  for (let i = 0; i < full.length; i++) { const p = prep(full[i]); for (let k = 0; k < p.length; k++) mapIdx.push(i); hay += p; }
  const needle = prep(query);
  let from = 0;
  while (needle && (from = hay.indexOf(needle, from)) !== -1) {
    const s = mapIdx[from], e = mapIdx[from + needle.length - 1] + 1;
    const locate = (pos) => { let lo = 0; for (let j = 0; j < nodes.length; j++) if (nodes[j].start <= pos) lo = j; return lo; };
    const a = locate(s), b = locate(e - 1);
    const r = document.createRange();
    r.setStart(nodes[a].n, s - nodes[a].start); r.setEnd(nodes[b].n, e - nodes[b].start);
    ranges.push(r);
    from += needle.length;
  }
  return ranges;
}
function paintFind() {
  if (!window.CSS?.highlights) return;
  CSS.highlights.set('find', new Highlight(...findState.ranges));
  const cur = findState.ranges[findState.idx];
  if (cur) { CSS.highlights.set('find-cur', new Highlight(cur)); scrollRangeIntoView(cur); } else CSS.highlights.delete('find-cur');
}
function scrollRangeIntoView(r) {
  const rect = r.getBoundingClientRect(), sr = scroller.getBoundingClientRect();
  if (rect.top < sr.top + 40 || rect.bottom > sr.bottom - 40) scroller.scrollTop += rect.top - sr.top - sr.height / 3;
}
let findbar = null;
function openFind(replace = false, initial = '') {
  if (!findbar) {
    const q = h('input', { placeholder: 'Buscar', 'aria-label': 'Buscar' });
    const rep = h('input', { placeholder: 'Reemplazar con', 'aria-label': 'Reemplazar con' });
    const count = h('span', { class: 'count' });
    const mc = h('input', { type: 'checkbox' }), acc = h('input', { type: 'checkbox' }), ww = h('input', { type: 'checkbox' }), rx = h('input', { type: 'checkbox' }), insel = h('input', { type: 'checkbox' });
    const stSel = h('select', { 'aria-label': t('Estilo de párrafo'), style: { maxWidth: '150px' } });
    const fillStyles = () => { const cur = stSel.value; stSel.replaceChildren(h('option', { value: '' }, t('(cualquier estilo)')), ...ES.allPara().map((x) => h('option', { value: x.id }, t(x.name)))); stSel.value = cur; };
    let selRange = null;
    // caracteres especiales de Word (^p, ^t, ^#…): la búsqueda se vuelve una expresión regular
    const special = () => !rx.checked && WD.hasSpecial(q.value);
    const opts = () => ({ matchCase: mc.checked, accents: acc.checked || special(), words: ww.checked, regex: rx.checked || special(), style: stSel.value, inSel: insel.checked ? selRange : null });
    const query = () => (special() ? WD.specialToRegex(q.value) : q.value);
    const repText = (r) => (special() ? WD.specialReplacement(rep.value, r.toString()) : HT.replacementFor(r, rep.value, opts()));
    const run = () => {
      try { findState.ranges = HT.findRanges(editor, query(), opts()); q.classList.remove('bad'); } catch { findState.ranges = []; q.classList.add('bad'); }
      findState.idx = findState.ranges.length ? 0 : -1;
      count.textContent = q.value ? (findState.ranges.length ? `1 de ${findState.ranges.length}` : 'Sin resultados') : '';
      paintFind();
    };
    const step = (d) => {
      if (!findState.ranges.length) return;
      findState.idx = (findState.idx + d + findState.ranges.length) % findState.ranges.length;
      count.textContent = `${findState.idx + 1} de ${findState.ranges.length}`;
      paintFind();
    };
    const replaceOne = () => {
      const r = findState.ranges[findState.idx]; if (!r) return;
      const s = document.getSelection(); s.removeAllRanges(); s.addRange(r);
      document.execCommand('insertText', false, repText(r));
      shell.markDirty(); run();
    };
    const replaceAll = () => {
      const n = findState.ranges.length; if (!n) return;
      for (let i = n - 1; i >= 0; i--) { const s = document.getSelection(); s.removeAllRanges(); s.addRange(findState.ranges[i]); document.execCommand('insertText', false, repText(findState.ranges[i])); }
      shell.markDirty(); run(); toast(`${n} reemplazos`);
    };
    q.addEventListener('input', run);
    q.addEventListener('keydown', (e) => { if (e.key === 'Enter') step(e.shiftKey ? -1 : 1); if (e.key === 'Escape') closeFind(); });
    rep.addEventListener('keydown', (e) => { if (e.key === 'Enter') replaceOne(); if (e.key === 'Escape') closeFind(); });
    mc.addEventListener('change', run); acc.addEventListener('change', run); ww.addEventListener('change', run); rx.addEventListener('change', run); stSel.addEventListener('change', run);
    insel.addEventListener('change', () => { if (insel.checked) { const s = getSelection(); selRange = savedRange ? savedRange.cloneRange() : s.rangeCount ? s.getRangeAt(0).cloneRange() : null; } run(); });
    stSel.addEventListener('focus', fillStyles);
    const repRow = h('div', { class: 'row' }, rep, h('button', { class: 'btn', onclick: replaceOne }, 'Reemplazar'), h('button', { class: 'btn', onclick: replaceAll }, 'Todos'));
    const special_ = h('button', { class: 'btn ghost', title: t('Caracteres especiales'), onclick: (e) => dropdown(e.currentTarget, [['^p', 'Marca de párrafo'], ['^t', 'Carácter de tabulación'], ['^#', 'Cualquier dígito'], ['^$', 'Cualquier letra'], ['^?', 'Cualquier carácter'], ['^w', 'Espacio en blanco'], ['^-', 'Guion opcional'], ['^^', 'Acento circunflejo']].map(([c, l]) => ({ label: `${t(l)}   ${c}`, run: () => { q.value += c; q.focus(); run(); } }))) }, t('Especial'));
    const hiAll = h('button', { class: 'btn ghost hi-all', title: t('Resaltar en amarillo todo lo encontrado'), onclick: () => { const n = WD.highlightAll(findState.ranges); if (n) toast(tf('{0} resultados resaltados', n)); run(); } }, t('Resaltar todo'));
    findbar = h('div', { class: 'findbar' },
      h('div', { class: 'row' }, q, count, h('button', { class: 'rb sm', title: 'Anterior', html: icon('chevronDown', 16).replace('M6 9l6 6 6-6', 'M6 15l6-6 6 6'), onclick: () => step(-1) }), h('button', { class: 'rb sm', title: 'Siguiente', html: icon('chevronDown', 16), onclick: () => step(1) }), h('button', { class: 'rb sm', title: 'Cerrar', html: icon('close', 16), onclick: () => closeFind() })),
      repRow,
      h('div', { class: 'row', style: { gap: '14px', fontSize: '12px', flexWrap: 'wrap' } }, h('label', { class: 'check' }, mc, 'Mayúsculas'), h('label', { class: 'check' }, acc, 'Distinguir acentos'), h('label', { class: 'check' }, ww, 'Palabras completas'), h('label', { class: 'check' }, rx, 'Expresiones regulares'), h('label', { class: 'check' }, insel, 'Solo en la selección'), stSel, special_, hiAll));
    fillStyles();
    findbar.q = q; findbar.rep = repRow; findbar.run = run; findbar.opts = { mc, acc, ww, rx, insel, stSel };
    shell.workspace.append(findbar);
  }
  findbar.hidden = false;
  findbar.rep.hidden = !replace;
  const sel = document.getSelection().toString();
  if (initial || (sel && sel.length < 80)) findbar.q.value = initial || sel;
  findbar.q.focus(); findbar.q.select();
  findbar.run();
}
function closeFind() { if (findbar) findbar.hidden = true; CSS.highlights?.clear(); editor.focus(); }

// ------------------------------------------------------------------ página, encabezado y pie
// sección donde estaba el cursor antes de usar la cinta
function curSec() { return savedRange && editor.contains(savedRange.startContainer) ? SC.sectionIndexOf(savedRange.startContainer) : SC.currentSectionIndex(); }
async function pageSetup() { restoreSelection(); return SC.pageSetupDialog(); }
function setPage(o) {
  const p = state.page;
  Object.assign(p, o);
  const s = PAGE_SIZES[p.size] || { w: p.w, h: p.h };
  if (o.size || o.landscape !== undefined) { p.w = p.landscape ? Math.max(s.w, s.h) : Math.min(s.w, s.h); p.h = p.landscape ? Math.min(s.w, s.h) : Math.max(s.w, s.h); }
  shell.markDirty(); schedulePaginate();
}
const MARGIN_PRESETS = [
  ['Normal (2.5 / 3 cm)', { mt: 2.5, mb: 2.5, ml: 3, mr: 3 }], ['Estrecho (1.27 cm)', { mt: 1.27, mb: 1.27, ml: 1.27, mr: 1.27 }],
  ['Moderado (2.54 / 1.91 cm)', { mt: 2.54, mb: 2.54, ml: 1.91, mr: 1.91 }], ['Ancho (2.54 / 5.08 cm)', { mt: 2.54, mb: 2.54, ml: 5.08, mr: 5.08 }],
];
async function headerFooter() { return PG.headerFooterDialog(); }
async function headerFooterOld() {
  const v = await form('Encabezado y pie de página', [
    { name: 'header', label: 'Encabezado (se repite en cada página)', value: state.header, placeholder: 'Ej.: Nombre de la empresa' },
    { name: 'footer', label: 'Pie de página', value: state.footer, placeholder: 'Ej.: Documento confidencial' },
    { name: 'pageNumbers', label: 'Números de página', type: 'select', value: state.pageNumbers, options: [['none', 'Sin números'], ['footer-center', 'Abajo, al centro'], ['footer-right', 'Abajo, a la derecha'], ['header-right', 'Arriba, a la derecha']] },
    { type: 'note', label: 'Puedes escribir {pagina} y {paginas} dentro del texto.' },
  ], 'Aplicar');
  if (!v) return;
  Object.assign(state, v);
  shell.markDirty(); schedulePaginate();
}

async function watermarkDialog() {
  const v = await form('Marca de agua', [
    { name: 'text', label: 'Texto (déjalo vacío para quitarla)', value: state.watermark?.text || '', placeholder: 'Ej.: CONFIDENCIAL, BORRADOR, MUESTRA' },
    { name: 'color', label: 'Color', type: 'select', value: state.watermark?.color || '#C9CBD6', options: [['#C9CBD6', 'Gris claro'], ['#F4B6C2', 'Rosa'], ['#B9B2E3', 'Lila'], ['#A8DCC8', 'Verde']] },
    { type: 'note', label: 'La marca de agua aparece en pantalla, al imprimir y en el PDF.' },
  ], 'Aplicar');
  if (!v) return;
  state.watermark = v.text.trim() ? { text: v.text.trim(), color: v.color } : null;
  shell.markDirty(); schedulePaginate();
}

// ------------------------------------------------------------------ impresión / PDF (páginas idénticas a la pantalla)
let pageStyleEl = null;
function buildPrint() {
  paginate();
  const root = $('#printRoot');
  root.replaceChildren();
  const n = state.pages;
  // cada página con el tamaño y los márgenes de su sección (páginas con nombre para el PDF)
  const sizes = new Map();
  const pages = Array.from({ length: n }, (_, i) => {
    const p = state.pageGeo?.[i] || state.page;
    const key = `${Math.round(p.w)}x${Math.round(p.h)}`; if (!sizes.has(key)) sizes.set(key, `pg${sizes.size}`);
    const pg = h('div', { class: 'ppage', style: { width: `${p.w}px`, height: `${p.h}px`, page: sizes.get(key) } });
    const sheet = h('div', { class: 'sheet', style: { position: 'absolute', inset: '0', boxShadow: 'none' } });
    renderHeaderFooter(sheet, i, n);
    const content = h('div', { class: 'pcontent doc', style: { left: `${p.ml}px`, top: `${p.mt}px`, width: `${p.w - p.ml - p.mr}px` } });
    pg.append(sheet, content);
    root.append(pg);
    return content;
  });
  [...editor.children].forEach((b, i) => {
    const c = b.cloneNode(true);
    c.style.marginTop = '';
    delete c.dataset.push;
    if (c.dataset.sx) { delete c.dataset.sx; c.style.removeProperty('--sx'); c.style.removeProperty('--sw'); }
    c.querySelectorAll('img.sel').forEach((x) => x.classList.remove('sel'));
    const target = pages[Math.min(n - 1, state.pageOf[i] ?? 0)];
    target.append(c);
  });
  pageStyleEl?.remove();
  const p0 = state.pageGeo?.[0] || state.page;
  pageStyleEl = h('style', {}, `@page { size: ${p0.w / 96}in ${p0.h / 96}in; margin: 0; }\n${[...sizes].map(([k, nm]) => { const [w, hh] = k.split('x').map(Number); return `@page ${nm} { size: ${w / 96}in ${hh / 96}in; margin: 0; }`; }).join('\n')}`);
  document.head.append(pageStyleEl);
}

// ------------------------------------------------------------------ adaptador del archivo
function snapshotSettings() {
  return { page: { ...state.page }, header: state.header, footer: state.footer, pageNumbers: state.pageNumbers, comments: state.comments, footnotes: state.footnotes, endnotes: state.endnotes, sources: state.sources, track: state.track, watermark: state.watermark, pageColor: state.pageColor, defTab: state.defTab || null, styles: state.styles || {}, chapnum: state.chapnum || null, headerFirst: state.headerFirst, footerFirst: state.footerFirst, headerEven: state.headerEven, footerEven: state.footerEven, hfFirst: !!state.hfFirst, hfOddEven: !!state.hfOddEven, hfStyle: state.hfStyle || null, firstPageNum: state.firstPageNum || 1, pageNumFmt: state.pageNumFmt || null, protect: state.protect || null, design: state.design || null, pageBorder: state.pageBorder || null, lineNum: state.lineNum || null, hyphenate: !!state.hyphenate };
}
function setContent(html, settings) {
  editor.innerHTML = html || '<p><br></p>';
  if (settings) {
    if (settings.page) Object.assign(state.page, settings.page);
    ['header', 'footer', 'pageNumbers', 'comments', 'footnotes', 'endnotes', 'sources', 'track', 'watermark', 'pageColor', 'defTab', 'styles', 'chapnum', 'headerFirst', 'footerFirst', 'headerEven', 'footerEven', 'hfFirst', 'hfOddEven', 'hfStyle', 'firstPageNum', 'pageNumFmt', 'pageBorder', 'lineNum', 'hyphenate'].forEach((k) => { if (settings[k] !== undefined) state[k] = settings[k]; });
    editor.classList.toggle('tracking', !!state.track);
    if ('protect' in settings) state.protect = settings.protect || null;
    if ('design' in settings) state.design = settings.design || null;
  }
  CC.renderAll();
  ES.render();
  selectImage(null);
  editor.querySelectorAll('img').forEach((img) => img.addEventListener('load', schedulePaginate, { once: true }));
  schedulePaginate(); updateCounts();
  scroller.scrollTop = 0;
}

const adapter = {
  i18nSkip: '#pages, .doc, .fnmeasure, .cm-text, .cmcard .reply-text, .nav-item',
  exts: ['docx', 'odt', 'doc', 'rtf', 'txt', 'html', 'htm', 'md'],
  writable: ['docx', 'odt', 'rtf', 'html', 'htm', 'txt', 'md'],
  saveExt: 'docx',
  docIcon: 'doc',
  homeHint: 'Escribe cartas, reportes y documentos que se abren en cualquier procesador de textos.',
  templates: TEMPLATES.map((t) => ({ ...t, thumb: PRO_TEMPLATES.includes(t) ? styledThumb(t) : thumb(t) })),
  exportFormats: [
    { ext: 'docx', ic: 'doc', label: 'Documento de Word (.docx)', desc: 'Para editar en cualquier procesador de textos compatible.' },
    { ext: 'odt', ic: 'doc', label: 'Documento ODF (.odt)', desc: 'Formato abierto, compatible con LibreOffice y otros procesadores.' },
    { ext: 'rtf', ic: 'doc', label: 'Formato de texto enriquecido (.rtf)', desc: 'Texto con formato que abre casi cualquier programa, incluso los más antiguos.' },
    { ext: 'epub', ic: 'doc', label: 'Libro electrónico (.epub)', desc: 'Para leer en lectores de libros electrónicos, teléfonos y tabletas.', run: () => { shell.hideBackstage(); AR.epubDialog(); } },
    { ext: 'html', ic: 'link', label: 'Página web (.html)', desc: 'Para publicar en internet o abrir en el navegador.' },
    { ext: 'txt', ic: 'words', label: 'Texto sin formato (.txt)', desc: 'Solo el texto, sin estilos ni imágenes.' },
    { ext: 'txt', ic: 'words', label: 'Texto codificado (.txt)…', desc: 'Solo el texto, eligiendo la codificación (UTF-8, Windows-1252, UTF-16) y el fin de línea.', run: () => { shell.hideBackstage(); AR.txtDialog(); } },
    { ext: 'md', ic: 'words', label: 'Markdown (.md)', desc: 'Texto con títulos, listas, negritas y tablas, para GitHub, blogs y notas.' },
  ],
  async newDoc(tplId) {
    const t = TEMPLATES.find((x) => x.id === tplId) || TEMPLATES[0];
    state.page = { size: 'carta', w: 816, h: 1056, mt: 2.5 * CM, mb: 2.5 * CM, ml: 3 * CM, mr: 3 * CM, landscape: false, gap: 24 };
    state.header = ''; state.footer = ''; state.defTab = null; state.styles = {}; state.chapnum = null; Object.assign(state, { protect: null, design: null, headerFirst: '', footerFirst: '', headerEven: undefined, footerEven: undefined, hfFirst: false, hfOddEven: false, hfStyle: null, firstPageNum: 1, pageNumFmt: undefined, pageBorder: null, lineNum: null, hyphenate: false }); state.pageNumbers = tplId === 'reporte' ? 'footer-center' : 'none';
    Object.assign(state, { comments: [], footnotes: {}, endnotes: {}, sources: [], track: false, watermark: null, pageColor: null, merge: null });
    editor.classList.remove('tracking');
    if (t.page) Object.assign(state.page, pageCm(t.page));
    setContent(localizeHtml(t.html()));
    for (const tb of editor.querySelectorAll('table[data-tstyle]')) TB.restyle(tb);
    DZ.applyDefault(); shell.markClean?.();
    editor.focus();
    const first = editor.querySelector('p,h1');
    if (first && t.blank) { const r = document.createRange(); r.setStart(first, 0); r.collapse(true); document.getSelection().removeAllRanges(); document.getSelection().addRange(r); }
  },
  async load(f) {
    state.styles = {}; state.chapnum = null; state.protect = null; state.design = null; // estilos y protección del documento anterior
    const text = () => new TextDecoder('utf-8').decode(f.bytes);
    if (f.ext === 'docx') {
      const r = await docxToHtml(f.bytes);
      state.header = r.header || ''; state.footer = r.footer || ''; state.pageNumbers = 'none'; state.defTab = r.defTab || null; state.styles = r.styles || {}; state.chapnum = r.chapnum || null;
      Object.assign(state, { headerFirst: r.headerFirst ?? '', footerFirst: r.footerFirst ?? '', headerEven: r.headerEven, footerEven: r.footerEven, hfFirst: !!r.hfFirst, hfOddEven: !!r.hfOddEven, hfStyle: null, firstPageNum: r.firstPageNum || 1, pageNumFmt: r.pageNumFmt || undefined, pageBorder: r.pageBorder || null, lineNum: r.lineNum || null, hyphenate: /\u00AD/.test(r.html || '') });
      Object.assign(state, { comments: r.comments || [], footnotes: r.footnotes || {}, endnotes: r.endnotes || {}, sources: r.sources || [], track: false, watermark: null, pageColor: null, merge: null, protect: r.protect || null, design: r.design || null });
      setContent(r.html, r.page ? { page: { ...state.page, ...r.page, size: matchSize(r.page) } } : null);
      if (r.design) DZ.apply(r.design);
      return { warnings: r.warnings, props: await readCoreProps(f.bytes) };
    }
    if (f.ext === 'odt') {
      const r = await odtToHtml(f.bytes);
      Object.assign(state, { styles: r.styles || {}, chapnum: r.chapnum || null, defTab: r.defTab || null, header: r.header || '', footer: r.footer || '', pageNumbers: 'none', comments: r.comments || [], footnotes: r.footnotes || {}, endnotes: r.endnotes || {}, sources: r.sources || [], track: false, watermark: null, pageColor: null, merge: null, protect: r.protect || null, design: r.design || null });
      setContent(r.html, r.page ? { page: { ...state.page, ...r.page, size: matchSize(r.page) } } : null);
      return { props: r.props };
    }
    if (f.ext === 'doc') {
      // Documento binario antiguo de Word: se recupera el texto (modo compatibilidad)
      const d = f.doc || {};
      Object.assign(state, { header: (d.headers || '').trim().split('\n')[0] || '', footer: (d.footers || '').trim().split('\n')[0] || '', pageNumbers: 'none', comments: [], footnotes: {}, endnotes: {}, sources: [], track: false, watermark: null, pageColor: null, merge: null });
      const paras = String(d.body || '').replace(/\r\n?/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
      let html = d.html ? sanitize(d.html) : textToHtml(paras);
      const notes = [d.footnotes, d.endnotes].map((x) => String(x || '').trim()).filter(Boolean);
      if (notes.length) html += `<h2>${esc(t('Notas'))}</h2>${textToHtml(notes.join('\n'))}`;
      setContent(html);
      return { warnings: [d.html ? t('Documento de Word 97-2003 (.doc): se recuperaron el texto, los títulos, las tablas, las listas y el formato básico. Se guardará como .docx (modo compatibilidad)') : t('Documento de Word 97-2003 (.doc): se recuperó el texto; el formato se pierde (modo compatibilidad)')] };
    }
    if (f.ext === 'rtf') {
      const r = rtfToHtml(f.bytes);
      Object.assign(state, { header: r.header || '', footer: r.footer || '', headerFirst: r.headerFirst || '', footerFirst: r.footerFirst || '', hfFirst: !!r.hfFirst, hfOddEven: false, headerEven: undefined, footerEven: undefined, hfStyle: null, firstPageNum: r.firstPageNum || 1, pageNumFmt: r.pageNumFmt || undefined, pageBorder: null, lineNum: null, hyphenate: false, pageNumbers: 'none', defTab: null, comments: [], footnotes: r.footnotes || {}, endnotes: r.endnotes || {}, sources: [], track: false, watermark: null, pageColor: null, merge: null, protect: r.protect || null, design: r.design || null });
      setContent(r.html, r.page?.w ? { page: { ...state.page, ...r.page, size: matchSize({ ...state.page, ...r.page }) } } : null);
      if (r.design) DZ.apply(r.design);
      return { props: r.props };
    }
    if (f.ext === 'txt') { setContent(textToHtml(decodeText(f.bytes))); return {}; }
    if (f.ext === 'md') { setContent(markdownToHtml(text())); return {}; }
    if (f.ext === 'html' || f.ext === 'htm') {
      const raw = text();
      const meta = /<script type="application\/json" id="escribiente">([\s\S]*?)<\/script>/.exec(raw);
      const body = /<body[^>]*>([\s\S]*)<\/body>/i.exec(raw);
      setContent(sanitize(body ? body[1] : raw), meta ? JSON.parse(meta[1]) : null);
      return {};
    }
    throw new Error('Formato no compatible');
  },
  async serialize(ext) {
    // sin las filas de relleno de la paginación ni la selección de celdas
    editor.querySelectorAll('tr.tpush, tr.trep').forEach((r) => r.remove()); TB.clearSel(); setTimeout(schedulePaginate, 0);
    const extra = await AR.serializeExtra(ext); if (extra != null) return extra;
    if (ext === 'txt') return htmlToText(editor);
    if (ext === 'md') return F3.htmlToMarkdown(editor);
    if (ext === 'html' || ext === 'htm') return exportHtml();
    if (ext === 'odt') return htmlToOdt(editor, { ...snapshotSettings(), ...shell.docProps() });
    return htmlToDocx(editor, { ...snapshotSettings(), ...shell.docProps() });
  },
  snapshot() { return JSON.stringify({ html: editor.innerHTML.replace(/<tr class="(tpush|trep)"[\s\S]*?<\/tr>/g, ''), settings: snapshotSettings() }); },
  async restore(s) { const j = JSON.parse(s); setContent(j.html, j.settings); },
  isPristine() { return !shell.doc.dirty && (editor.innerText || '').trim() === '' && !editor.querySelector('img,table'); },
  currentPage: () => AR.currentPage(),
  pdfOptions() { return { landscape: false, pageSize: { width: state.page.w / 96, height: state.page.h / 96 } }; },
  beforePrint() { buildPrint(); },
  afterPrint() { $('#printRoot').replaceChildren(); },
  focus() { editor.focus({ preventScroll: true }); },
  stats() {
    const text = editor.innerText || '';
    return [['Páginas', state.pages], ['Palabras', (text.match(/[\p{L}\p{N}]+/gu) || []).length], ['Caracteres (sin espacios)', text.replace(/\s/g, '').length], ['Párrafos', editor.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li,blockquote').length]];
  },
  onDropFile(file) {
    if (file.type.startsWith('image/')) { const rd = new FileReader(); rd.onload = () => insertImageDataUrl(rd.result); rd.readAsDataURL(file); return true; }
    return false;
  },
  onCommand,
};

// texto en UTF-8, UTF-16 (con BOM) o, si no es UTF-8 válido, Windows-1252
function decodeText(bytes) {
  if (bytes[0] === 0xFF && bytes[1] === 0xFE) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 0xFE && bytes[1] === 0xFF) return new TextDecoder('utf-16be').decode(bytes);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes); } catch { return new TextDecoder('windows-1252').decode(bytes); }
}
function matchSize(pg) {
  const w = Math.min(pg.w, pg.h), hh = Math.max(pg.w, pg.h);
  return Object.entries(PAGE_SIZES).find(([, s]) => Math.abs(s.w - w) < 6 && Math.abs(s.h - hh) < 6)?.[0] || 'custom';
}

function exportHtml() {
  const clone = editor.cloneNode(true);
  clone.querySelectorAll('[data-push]').forEach((b) => { b.style.marginTop = ''; b.removeAttribute('data-push'); });
  clone.querySelectorAll('[data-sx]').forEach((b) => { b.removeAttribute('data-sx'); b.style.removeProperty('--sx'); b.style.removeProperty('--sw'); });
  clone.querySelectorAll('.sel').forEach((b) => b.classList.remove('sel'));
  const css = [...document.styleSheets].flatMap((ss) => { try { return [...ss.cssRules].map((r) => r.cssText).filter((t) => t.startsWith('.doc')); } catch { return []; } }).join('\n');
  const title = esc(shell.doc.name.replace(/\.[^.]+$/, ''));
  return `<!doctype html>\n<html lang="es"><head><meta charset="utf-8"><title>${title}</title><meta name="generator" content="Escribiente · Mi Oficina MX">\n<style>body{background:#eee;margin:0;padding:24px}.doc{position:static!important;background:#fff;max-width:${state.page.w - state.page.ml - state.page.mr}px;margin:0 auto;padding:${state.page.mt}px ${state.page.mr}px ${state.page.mb}px ${state.page.ml}px;box-shadow:0 2px 10px rgba(0,0,0,.1)}\n${css}</style>\n<script type="application/json" id="escribiente">${JSON.stringify(snapshotSettings()).replace(/</g, '\\u003c')}</script></head>\n<body><div class="doc">${clone.innerHTML}</div></body></html>`;
}

// ------------------------------------------------------------------ comandos
async function onCommand(cmd, arg) {
  if (!CC.allows(cmd)) return;
  switch (cmd) {
    case 'addinsManage': return CXE.AD.managerDialog();
    case 'undo': return exec('undo');
    case 'redo': return exec('redo');
    case 'selectAll': editor.focus(); document.getSelection().selectAllChildren(editor); return;
    case 'bold': case 'italic': case 'underline': case 'strikeThrough': case 'superscript': case 'subscript':
    case 'justifyLeft': case 'justifyCenter': case 'justifyRight': case 'justifyFull':
    case 'insertUnorderedList': case 'insertOrderedList':
      return exec(cmd);
    case 'removeFormat': exec('removeFormat'); exec('unlink'); return;
    case 'fontDialog': return FX.fontDialog();
    case 'paraDialog': return FX.paragraphDialog();
    case 'paraBorders': return FX.paragraphDialog('borders');
    case 'tabs': return F.tabsDialog();
    case 'stylesPane': return F.toggleSide('styles');
    case 'newStyle': return ES.newFromSelection();
    case 'chapters': return;
    case 'changeCase': return;
    case 'marks': { const on = FX.toggleMarks(); shell.ribbon.setOn('marks', on); return; }
    case 'fontName': return applyFontFamily(arg);
    case 'fontSize': return applySpanStyle('fontSize', `${parseFloat(arg) || 11}pt`);
    case 'grow': return adjustSize(1);
    case 'shrink': return adjustSize(-1);
    case 'foreColor': restoreSelection(); document.execCommand('styleWithCSS', false, true); return exec('foreColor', arg === 'transparent' ? '#000000' : arg);
    case 'hiliteColor': restoreSelection(); document.execCommand('styleWithCSS', false, true); return exec('hiliteColor', arg);
    case 'indent': return setIndent(1);
    case 'outdent': return setIndent(-1);
    case 'lineSpacing': return; // menú
    case 'style': return setBlockStyle(arg);
    case 'insertTable': return tablePicker(arg && arg.nodeType ? arg : $('[data-cmd="insertTable"]') || shell.ribbonEl);
    case 'insertImage': return insertImage();
    case 'insertLink': return insertLink();
    case 'pageBreak': return insertPageBreak();
    case 'hr': return insertHTMLAtCursor('<hr><p><br></p>');
    case 'symbol': return insertSymbol(arg);
    case 'toc': return insertTOC();
    case 'fields': return;
    case 'fieldDlg': return IN.fieldDialog();
    case 'bookmark': return IN.bookmarkDialog();
    case 'crossRef': return IN.crossRefDialog();
    case 'caption': return IN.captionDialog();
    case 'figIndex': return IN.figureIndexDialog();
    case 'markEntry': return IN.markEntryDialog();
    case 'alphaIndex': return IN.insertIndex('alpha');
    case 'updateAll': return IN.updateAll();
    case 'columnBreak': return IN.insertColumnBreak();
    case 'pageBorder': return PG.pageBorderDialog();
    case 'thesaurus': saveSelection(); return HT.thesaurusDialog();
    case 'docReview': return RV.documentReview();
    case 'translate': return RV.translateDialog();
    case 'exportEpub': return AR.epubDialog();
    case 'exportRtf': return shell.saveAsFormat('rtf', 'Formato de texto enriquecido');
    case 'exportTxt': return AR.txtDialog();
    case 'autocorrect': return HT.autocorrectDialog();
    case 'hyphenation': return HT.hyphenationDialog();
    case 'sortParas': saveSelection(); return HT.sortDialog();
    case 'lineNum': return PG.lineNumDialog();
    case 'headerFooter': return headerFooter();
    case 'pageSetup': return pageSetup();
    case 'orientation': { const i = curSec(); return SC.setSectionPage(i, { landscape: !SC.sectionGeom(i).landscape }); }
    case 'dzDefault': return DZ.saveDefault();
    case 'viewPrint': return VW.setView('print');
    case 'viewDraft': return VW.setView('draft');
    case 'viewWeb': return VW.setView('web');
    case 'viewOutline': return VW.setView('outline');
    case 'multiPage': return VW.multiPage();
    case 'olPromote1': return VW.promote(true);
    case 'olPromote': return VW.promote();
    case 'olDemote': return VW.demote();
    case 'olBody': return VW.demote(true);
    case 'olUp': return VW.move(-1);
    case 'olDown': return VW.move(1);
    case 'olExpand': return VW.expand(true);
    case 'olCollapse': return VW.expand(false);
    case 'olFirst': return shell.ribbon.setOn('olFirst', VW.toggleFirstLine());
    case 'olPlain': return shell.ribbon.setOn('olPlain', !VW.togglePlain());
    case 'olClose': return VW.setView('print');
    case 'ccInsert': return CC.insertControl(arg || 'rich');
    case 'ccRich': case 'ccText': case 'ccCheck': case 'ccCombo': case 'ccDrop': case 'ccDate': return CC.insertControl(cmd.slice(2).toLowerCase());
    case 'ccProps': return CC.propertiesDialog();
    case 'ccDesign': return CC.toggleDesign();
    case 'protect': return CC.togglePane();
    case 'sectionBreak': return SC.insertBreak(arg || 'next');
    case 'sectionProps': return SC.sectionDialog();
    case 'find': return openFind(false);
    case 'findText': return openFind(false, arg);
    case 'replace': return openFind(true);
    case 'zoomIn': return zoom.set(state.zoom + 10);
    case 'zoomOut': return zoom.set(state.zoom - 10);
    case 'zoomReset': return zoom.set(100);
    case 'zoomWidth': return zoom.set(Math.floor(((scroller.clientWidth - 60) / state.page.w) * 100));
    case 'zoomPage': return zoom.set(Math.floor(((scroller.clientHeight - 60) / state.page.h) * 100));
    case 'wordCount': {
      const st = adapter.stats();
      return modal({ title: 'Contar palabras', body: h('table', {}, ...st.map(([k, v]) => h('tr', {}, h('td', { style: { padding: '4px 30px 4px 0', color: 'var(--ink-2)' } }, k), h('td', { style: { textAlign: 'right' } }, Number(v).toLocaleString('es-MX'))))) });
    }
    case 'spell': {
      const on = editor.spellcheck = !editor.spellcheck;
      shell.ribbon.setOn('spell', on);
      editor.innerHTML = editor.innerHTML; // fuerza a repintar los subrayados
      schedulePaginate();
      return toast(on ? 'Revisión ortográfica activada' : 'Revisión ortográfica desactivada');
    }
    case 'rowAbove': case 'rowBelow': case 'colLeft': case 'colRight': case 'delRow': case 'delCol': case 'delTable': case 'header':
      return tableOp(cmd);
    case 'cellShade': return tableOp('shade', arg);
    case 'mergeCells': return TB.mergeCells();
    case 'splitCells': return TB.splitDialog();
    case 'splitTable': return TB.splitTable();
    case 'distCols': return TB.distributeCols();
    case 'distRows': return TB.distributeRows();
    case 'optWidth': return TB.optimalWidth();
    case 'vaTop': return TB.cellVAlign('top');
    case 'vaMiddle': return TB.cellVAlign('middle');
    case 'vaBottom': return TB.cellVAlign('bottom');
    case 'tableProps': return TB.propertiesDialog();
    case 'tableBorders': return TC.applyBorder();
    case 'tableStyle': return;
    case 'penColor': return TC.setPen({ color: arg });
    case 'borderStyles': return;
    case 'borderPainter': return TB.tableOfSel() ? TC.setMode('paint') : toast('Coloca el cursor dentro de una tabla.');
    case 'drawTable': return TC.setMode('draw');
    case 'eraser': return TB.tableOfSel() ? TC.setMode('erase') : toast('Coloca el cursor dentro de una tabla.');
    case 'tblGridlines': return TC.toggleGridlines();
    case 'textDir': TC.cycleTextDir(); return TC.sync();
    case 'cellMargins': return TC.cellMarginsDialog();
    case 'repeatHeader': return TC.toggleRepeatHeader();
    case 'tblDelete': case 'tblSelect': case 'autofit': return;
    case 'toggleRuler': { const off = document.body.classList.toggle('no-ruler'); localStorage.setItem('escribiente.noRuler', off ? '1' : '0'); shell.ribbon.setOn('toggleRuler', !off); applyZoom(); drawRuler(); return; }
    case 'chart3d': if (selImg?.classList.contains('chart')) shell.ribbon.setOn('chart3d', GX.toggle3d(selImg)); return;
    case 'sortTable': return TB.sortDialog();
    case 'tableFormula': return TB.formulaDialog();
    case 'recalc': TB.recalcAll(); return;
    case 'tableToText': return TB.tableToTextDialog();
    case 'textToTable': return TB.textToTableDialog();
    case 'insRows': return TB.insertDialog('row');
    case 'insCols': return TB.insertDialog('col');
    case 'selCell': return TB.selectWhole('cell');
    case 'selRow': return TB.selectWhole('row');
    case 'selCol': return TB.selectWhole('col');
    case 'selTable': return TB.selectWhole('table');
    case 'imgLeft': return IM.setPos('left');
    case 'imgCenter': return IM.setPos('center');
    case 'imgRight': return IM.setPos('right');
    case 'imgSize': return imageOp('size');
    case 'imgReset': return imageOp('reset');
    case 'imgDelete': return imageOp('delete');
    case 'imgWrap': return IM.setWrap(arg || 'square');
    case 'dropCap': return WD.dropCapDialog();
    case 'cover': return WD.insertCover(arg || 'clasica');
    case 'blankPage': return WD.insertBlankPage();
    case 'quickParts': return;
    case 'goTo': return WD.goToDialog();
    case 'readAloud': return WD.toggleReadAloud();
    case 'a11y': return WD.toggleA11y();
    case 'imgFront': return IM.setWrap('front');
    case 'imgBehind': return IM.setWrap('behind');
    case 'imgRotate': return IM.rotate(90);
    case 'imgCrop': return IM.cropDialog();
    case 'imgAlt': return IM.altTextDialog();
    case 'imgLayout': return IM.layoutDialog();
    case 'imgChange': return IM.changePicture();
    case 'imgCorrections': return IM.correctionsDialog();
    case 'imgColor': case 'imgAlpha': case 'imgStyle': case 'imgBorder': case 'imgEffects': return;
    case 'exportDocx': return shell.saveAsFormat('docx', 'Documento de Word');
    case 'painter': return F.startPainter(false);
    case 'navPane': return F.toggleNav();
    case 'comment': return F.newComment();
    case 'showComments': return F.toggleSide('comments');
    case 'showChanges': return F.toggleSide('changes');
    case 'track': return F.setTrack(!state.track);
    case 'revPrev': return F.reviewAction('prev');
    case 'revNext': return F.reviewAction('next');
    case 'revAccept': return F.reviewAction('accept');
    case 'revReject': return F.reviewAction('reject');
    case 'revAcceptAll': return F.reviewAction('acceptAll');
    case 'revRejectAll': return F.reviewAction('rejectAll');
    case 'footnote': return F.insertFootnote();
    case 'endnote': return F.insertEndnote();
    case 'equation': return F3.insertEquation();
    case 'smartart': return F3.insertSmartArt();
    case 'chart': return GX.insert();
    case 'chartEdit': return GX.edit(selImg);
    case 'chartSwap': { const m = selImg && GX.modelOf(selImg); if (!m) return; GX.rerender(selImg, { ...m, cats: m.series.map((x) => x.name), series: m.cats.map((c, i) => ({ name: c, values: m.series.map((x) => x.values[i]) })) }); shell.markDirty(); return; }
    case 'sources': return F3.manageSources();
    case 'bibliography': return F3.updateBibliography();
    case 'compare': return F3.compareDocuments();
    case 'labels': return F3.labels();
    case 'envelope': return F3.envelope();
    case 'focusMode': return F3.focusMode();
    case 'readingMode': return F3.readingMode();
    case 'exportMd': return shell.saveAsFormat('md', 'Markdown');
    case 'textbox': return F.insertTextBox();
    case 'cols1': return F.setColumns(1);
    case 'cols2': return F.setColumns(2);
    case 'cols3': return F.setColumns(3);
    case 'recipients': return F.chooseRecipients();
    case 'mergePreview': return F.previewMerge(0);
    case 'mergePrev': return F.previewMerge(-1);
    case 'mergeNext': return F.previewMerge(1);
    case 'mergeFinish': return F.finishMerge();
    case 'watermark': return watermarkDialog();
    case 'pageColor': state.pageColor = arg === 'transparent' || arg === '#FFFFFF' ? null : arg; shell.markDirty(); schedulePaginate(); return;
    case 'exportOdt': return shell.saveAsFormat('odt', 'Documento ODF');
    default: return undefined;
  }
}

// ------------------------------------------------------------------ cinta
const GAL_ID = { p: 'Normal', title: 'Title', subtitle: 'Subtitle', h1: 'Heading1', h2: 'Heading2', h3: 'Heading3', h4: 'Heading4', blockquote: 'Quote' };
let galleryEl = null;
function fillGallery() {
  const g = galleryEl; if (!g) return;
  const prev = {
    p: 'font-size:13px', title: 'font-size:19px;font-weight:300', subtitle: 'font-size:13px;color:#6B6F80', h1: 'font-size:15px;font-weight:600;color:#2F2496',
    h2: 'font-size:14px;font-weight:600;color:#3D30B5', h3: 'font-size:13px;font-weight:600;color:#3D30B5', h4: 'font-size:12.5px;font-weight:600;font-style:italic;color:#3D30B5', blockquote: 'font-size:12.5px;font-style:italic;color:#555',
  };
  const items = BLOCK_STYLES.map(([k, name]) => ({ k, name, sid: null, css: prev[k] }));
  // estilos propios del documento después de los predeterminados
  for (const st of Object.values(state.styles || {})) if (st.kind === 'p' && !Object.values(GAL_ID).includes(st.id)) { const c = ES.effectiveCss(st.id); items.push({ k: 'p', name: st.name, sid: st.id, css: ['font-family', 'font-weight', 'font-style', 'color'].filter((x) => c[x]).map((x) => `${x}:${c[x]}`).join(';') + ';font-size:13px' }); }
  g.replaceChildren(...items.map((it) => {
    const b = h('button', { class: 'gi', 'data-style': it.k, ...(it.sid ? { 'data-sid': it.sid } : {}), title: it.name, html: `<b style="${it.css}">AaBbCc</b><small>${esc(it.name)}</small>` });
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', () => ES.applyPara(it.sid || GAL_ID[it.k]));
    b.addEventListener('contextmenu', (e) => { e.preventDefault(); dropdown(b, [{ label: 'Aplicar', run: () => ES.applyPara(it.sid || GAL_ID[it.k]) }, { label: 'Modificar…', run: () => ES.modifyStyle(it.sid || GAL_ID[it.k]) }, { label: 'Actualizar con la selección', run: () => ES.updateFromSelection(it.sid || GAL_ID[it.k]) }]); });
    return b;
  }));
}
function styleGallery() {
  galleryEl = h('div', { class: 'gallery stylegal' });
  fillGallery();
  return galleryEl;
}
// Interlineado y, como en Word, quitar o agregar el espacio que deja Normal después de cada párrafo (Intro)
const lineMenu = () => {
  const bs = selectedBlocks(); const has = bs.some((b) => parseFloat(getComputedStyle(b).marginBottom) > 0.5);
  return ['1.0', '1.15', '1.5', '2.0', '2.5', '3.0'].map((v) => ({ label: v, run: () => setLineHeight(v) })).concat(['-',
    { label: has ? 'Quitar espacio después del párrafo' : 'Agregar espacio después del párrafo', run: () => setSpaceAfter(!has) },
    { label: 'Sin espacio entre párrafos en todo el documento', run: () => DZ.setSpacing('none') },
  ]);
};
function setSpaceAfter(on) {
  selectedBlocks().forEach((b) => { b.style.marginBottom = on ? '8pt' : '0pt'; });
  shell.markDirty(); schedulePaginate();
}
const secPage = (o) => SC.setSectionPage(curSec(), o);
const marginMenu = () => MARGIN_PRESETS.map(([l, m]) => ({ label: l, run: () => secPage({ mt: m.mt * CM, mb: m.mb * CM, ml: m.ml * CM, mr: m.mr * CM }) })).concat(['-', { label: 'Márgenes personalizados…', run: pageSetup }]);
const sizeMenu = () => Object.entries(PAGE_SIZES).map(([k, s]) => ({ label: s.name, run: () => secPage({ size: k }) }));

const TABS = [
  {
    id: 'home', label: 'Inicio', groups: [
      { label: 'Portapapeles', items: [
        { cmd: 'paste', label: 'Pegar', icon: 'paste', size: 'lg', title: 'Pegar (Ctrl+V)', split: () => [{ label: 'Mantener el formato original', kbd: 'Ctrl+V', run: () => shell.command('paste') }, { label: 'Combinar formato', run: () => shell.command('paste', 'merge') }, { label: 'Mantener solo texto', kbd: 'Ctrl+Mayús+V', run: () => shell.command('paste', 'text') }] },
        { stack: [{ cmd: 'cut', label: 'Cortar', icon: 'cut', title: 'Cortar (Ctrl+X)' }, { cmd: 'copy', label: 'Copiar', icon: 'copy', title: 'Copiar (Ctrl+C)' }, { cmd: 'painter', label: 'Copiar formato', icon: 'brush', title: 'Copiar formato (doble clic: varias veces)' }] },
      ] },
      { label: 'Fuente', items: [
        { stack: [
          { row: [{ cmd: 'fontName', label: 'Fuente', select: { options: FONTS.filter((f) => !SYSTEM_FONTS.includes(f[0])).map((f) => f[0]), width: '150px', after: (sl) => addFontOptions(sl, SYSTEM_FONTS) } }, { cmd: 'fontSize', label: 'Tamaño', select: { options: SIZES.map(String), width: '62px' } }, { cmd: 'grow', label: 'Aumentar tamaño', icon: 'grow', kbd: 'Ctrl+]' }, { cmd: 'shrink', label: 'Reducir tamaño', icon: 'shrink', kbd: 'Ctrl+[' }] },
          { row: [
            { cmd: 'bold', label: 'Negrita', icon: 'bold', kbd: 'Ctrl+B' }, { cmd: 'italic', label: 'Cursiva', icon: 'italic', kbd: 'Ctrl+I' }, { cmd: 'underline', label: 'Subrayado', icon: 'underline', kbd: 'Ctrl+U' },
            { cmd: 'strikeThrough', label: 'Tachado', icon: 'strike' }, { cmd: 'subscript', label: 'Subíndice', icon: 'sub' }, { cmd: 'superscript', label: 'Superíndice', icon: 'sup' },
            { cmd: 'hiliteColor', label: 'Color de resaltado', icon: 'highlight', color: true, colorValue: '#FFF59D', colorOpts: { noneLabel: 'Sin resaltado' } },
            { cmd: 'foreColor', label: 'Color de fuente', icon: 'textColor', color: true, colorValue: '#C62828', colorOpts: { allowNone: false } },
            { cmd: 'changeCase', label: 'Cambiar mayúsculas y minúsculas', icon: 'changeCase', menu: () => FX.caseMenu() },
            { cmd: 'textFx', label: 'Efectos de texto y tipografía', icon: 'textFx', menu: () => FXT.panel() },
            { cmd: 'removeFormat', label: 'Borrar formato', icon: 'clear' },
            { cmd: 'fontDialog', label: 'Fuente… (Ctrl+D)', icon: 'dialogLauncher' },
          ] },
        ] },
      ] },
      { label: 'Párrafo', items: [
        { stack: [
          { row: [{ cmd: 'insertUnorderedList', label: 'Viñetas', icon: 'bullets', split: () => ES.bulletMenu() }, { cmd: 'insertOrderedList', label: 'Numeración', icon: 'numbers', split: () => ES.numberingMenu() }, { cmd: 'outdent', label: 'Disminuir sangría', icon: 'outdent' }, { cmd: 'indent', label: 'Aumentar sangría', icon: 'indent' }] },
          { row: [{ cmd: 'justifyLeft', label: 'Alinear a la izquierda', icon: 'alignLeft', kbd: 'Ctrl+L' }, { cmd: 'justifyCenter', label: 'Centrar', icon: 'alignCenter', kbd: 'Ctrl+E' }, { cmd: 'justifyRight', label: 'Alinear a la derecha', icon: 'alignRight', kbd: 'Ctrl+R' }, { cmd: 'justifyFull', label: 'Justificar', icon: 'justify', kbd: 'Ctrl+J' }, { cmd: 'lineSpacing', label: 'Interlineado', icon: 'lineSpacing', menu: lineMenu }, { cmd: 'paraBorders', label: 'Bordes y sombreado', icon: 'paraBorder' }, { cmd: 'marks', label: 'Marcas de formato (Ctrl+F10)', icon: 'pilcrow' }, { cmd: 'tabs', label: 'Tabulaciones…', icon: 'tabs' }, { cmd: 'paraDialog', label: 'Párrafo…', icon: 'dialogLauncher' }] },
        ] },
      ] },
      { label: 'Estilos', items: [{ render: styleGallery }, { stack: [{ cmd: 'stylesPane', label: 'Panel de estilos (Ctrl+F11)', icon: 'styles' }, { cmd: 'newStyle', label: 'Nuevo estilo a partir de la selección…', icon: 'plus' }, { cmd: 'chapters', label: 'Numeración de capítulos', icon: 'chapters', menu: () => ES.chapterMenu() }] }] },
      { label: 'Edición', items: [{ stack: [{ cmd: 'find', label: 'Buscar', icon: 'find', showLabel: true, kbd: 'Ctrl+F' }, { cmd: 'replace', label: 'Reemplazar', icon: 'replace', showLabel: true, kbd: 'Ctrl+H' }, { cmd: 'goTo', label: 'Ir a…', icon: 'goTo', showLabel: true, kbd: 'Ctrl+G' }, { cmd: 'selectAll', label: 'Seleccionar', icon: 'check', showLabel: true }] }] },
    ],
  },
  {
    id: 'insert', label: 'Insertar', groups: [
      { label: 'Páginas', items: [{ cmd: 'cover', label: 'Portada', icon: 'coverPage', size: 'lg', menu: () => WD.coverMenu() }, { cmd: 'blankPage', label: 'Página en blanco', icon: 'blankPage', size: 'lg' }, { cmd: 'pageBreak', label: 'Salto de página', icon: 'pageBreak', size: 'lg', kbd: 'Ctrl+Enter', split: () => { saveSelection(); return SC.breakMenu(() => onCommand('pageBreak'), () => onCommand('columnBreak')); } }] },
      { label: 'Tablas', items: [{ cmd: 'insertTable', label: 'Tabla', icon: 'table', size: 'lg' }, { cmd: 'textToTable', label: 'Texto en tabla…', icon: 'textTable', size: 'lg' }] },
      { label: 'Ilustraciones', items: [{ cmd: 'insertImage', label: 'Imagen', icon: 'image', size: 'lg' }, { cmd: 'shapes', label: 'Formas', icon: 'star', size: 'lg', menu: () => F.shapeMenu() }, { cmd: 'smartart', label: 'SmartArt', icon: 'layout', size: 'lg' }, { cmd: 'chart', label: 'Gráfico', icon: 'chart', size: 'lg' }] },
      { label: 'Texto', items: [{ cmd: 'textbox', label: 'Cuadro de texto', icon: 'textbox', size: 'lg' }, { cmd: 'quickParts', label: 'Elementos rápidos', icon: 'quickParts', size: 'lg', menu: () => { saveSelection(); return WD.quickPartsMenu(); } }, { cmd: 'dropCap', label: 'Letra capital', icon: 'dropCap', size: 'lg', split: () => { saveSelection(); return WD.dropCapMenu(); } }] },
      { label: 'Vínculos', items: [{ cmd: 'insertLink', label: 'Vínculo', icon: 'link', size: 'lg', kbd: 'Ctrl+K' }, { stack: [{ cmd: 'bookmark', label: 'Marcador…', icon: 'bookmark', showLabel: true }, { cmd: 'crossRef', label: 'Referencia cruzada…', icon: 'link', showLabel: true }] }] },
      { label: 'Campos', items: [{ cmd: 'fields', label: 'Campos', icon: 'fields', size: 'lg', menu: () => [...IN.FIELDS.map(([k, l]) => ({ label: l, run: () => { saveSelection(); IN.insertField(k); } })), '-', { label: 'Más campos…', run: () => { saveSelection(); IN.fieldDialog(); } }] }] },
      { label: 'Encabezado y pie', items: [{ cmd: 'headerFooter', label: 'Encabezado y pie', icon: 'header', size: 'lg' }, { cmd: 'headerFooter', label: 'Número de página', icon: 'pageNum', size: 'lg' }] },
      { label: 'Símbolos', items: [{ cmd: 'equation', label: 'Ecuación', icon: 'func', size: 'lg' }, { cmd: 'symbol', label: 'Símbolo', icon: 'symbol', size: 'lg' }, { cmd: 'hr', label: 'Línea horizontal', icon: 'hr', size: 'lg' }] },
      { label: 'Complementos', items: [{ cmd: 'addinsManage', label: 'Obtener complementos', icon: 'addins', size: 'lg' }, { cmd: 'myAddins', label: 'Mis complementos', icon: 'addins', size: 'lg', menu: () => CXE.AD.addinsMenu() }] },
    ],
  },
  {
    id: 'layout', label: 'Disposición', groups: [
      { label: 'Configurar página', items: [
        { cmd: 'margins', label: 'Márgenes', icon: 'margins', size: 'lg', menu: marginMenu },
        { cmd: 'orientation', label: 'Orientación', icon: 'orientation', size: 'lg' },
        { cmd: 'size', label: 'Tamaño', icon: 'pageSetup', size: 'lg', menu: sizeMenu },
        { cmd: 'columns', label: 'Columnas', icon: 'columns', size: 'lg', menu: () => [{ label: 'Una columna', run: () => F.setColumns(1) }, { label: 'Dos columnas', run: () => F.setColumns(2) }, { label: 'Tres columnas', run: () => F.setColumns(3) }, '-', { label: 'Se aplica a los párrafos seleccionados', run: () => {} }] },
        { cmd: 'sectionBreak', label: 'Saltos', icon: 'pageBreak', size: 'lg', menu: () => { saveSelection(); return SC.breakMenu(() => onCommand('pageBreak'), () => onCommand('columnBreak')); } },
        { cmd: 'sectionProps', label: 'Sección…', icon: 'pageNum', size: 'lg' },
        { cmd: 'pageSetup', label: 'Más opciones', icon: 'pageSetup', size: 'lg' },
      ] },
      { label: 'Párrafo', items: [{ stack: [{ cmd: 'indent', label: 'Aumentar sangría', icon: 'indent', showLabel: true }, { cmd: 'outdent', label: 'Disminuir sangría', icon: 'outdent', showLabel: true }, { cmd: 'lineSpacing', label: 'Interlineado', icon: 'lineSpacing', showLabel: true, menu: lineMenu }] }] },
    ],
  },
  {
    id: 'design', label: 'Diseño', groups: [
      { label: 'Formato del documento', items: [
        { cmd: 'dzThemes', label: 'Temas', icon: 'themes', size: 'lg', menu: () => DZ.themeGallery() },
        { cmd: 'dzSets', label: 'Conjuntos de estilos', icon: 'styleSets', size: 'lg', menu: () => DZ.setGallery() },
        { stack: [{ cmd: 'dzColors', label: 'Colores', icon: 'picColor', showLabel: true, menu: () => DZ.colorsMenu() }, { cmd: 'dzFonts', label: 'Fuentes', icon: 'fontLetters', showLabel: true, menu: () => DZ.fontsMenu() }, { cmd: 'dzSpacing', label: 'Espaciado entre párrafos', icon: 'lineSpacing', showLabel: true, menu: () => DZ.spacingMenu() }] },
        { cmd: 'dzDefault', label: 'Establecer como predeterminado', icon: 'check', size: 'lg' },
      ] },
      { label: 'Fondo de página', items: [{ cmd: 'watermark', label: 'Marca de agua', icon: 'background', size: 'lg' }, { cmd: 'pageColor', label: 'Color de página', icon: 'fill', size: 'lg', color: true, colorValue: '#FFF8E1', colorOpts: { noneLabel: 'Sin color' } }, { cmd: 'pageBorder', label: 'Bordes de página', icon: 'paraBorder', size: 'lg' }] },
      { label: 'Líneas', items: [{ cmd: 'lineNum', label: 'Números de línea', icon: 'numbers', size: 'lg' }] },
    ],
  },
  {
    id: 'refs', label: 'Referencias', groups: [
      { label: 'Tabla de contenido', items: [{ cmd: 'toc', label: 'Índice / actualizar', icon: 'styles', size: 'lg' }, { cmd: 'updateAll', label: 'Actualizar todo', icon: 'recover', size: 'lg', kbd: 'F9' }] },
      { label: 'Títulos', items: [{ cmd: 'caption', label: 'Insertar título', icon: 'caption', size: 'lg' }, { stack: [{ cmd: 'figIndex', label: 'Índice de ilustraciones…', icon: 'styles', showLabel: true }, { cmd: 'crossRef', label: 'Referencia cruzada…', icon: 'link', showLabel: true }] }] },
      { label: 'Índice alfabético', items: [{ cmd: 'markEntry', label: 'Marcar entrada', icon: 'bookmark', size: 'lg' }, { cmd: 'alphaIndex', label: 'Insertar índice', icon: 'styles', size: 'lg' }] },
      { label: 'Notas al pie', items: [{ cmd: 'footnote', label: 'Insertar nota al pie', icon: 'sup', size: 'lg' }, { cmd: 'endnote', label: 'Insertar nota al final', icon: 'sup' }] },
      { label: 'Citas y bibliografía', items: [{ cmd: 'cite', label: 'Insertar cita', icon: 'comment', size: 'lg', menu: () => F3.citeMenu() }, { stack: [{ cmd: 'sources', label: 'Administrar fuentes', icon: 'folder', showLabel: true }, { cmd: 'bibliography', label: 'Bibliografía', icon: 'styles', showLabel: true }] }] },
    ],
  },
  {
    id: 'mail', label: 'Correspondencia', groups: [
      { label: 'Crear', items: [{ cmd: 'envelope', label: 'Sobres', icon: 'doc', size: 'lg' }, { cmd: 'labels', label: 'Etiquetas', icon: 'table', size: 'lg' }] },
      { label: 'Iniciar combinación', items: [{ cmd: 'recipients', label: 'Elegir destinatarios', icon: 'open', size: 'lg' }] },
      { label: 'Escribir e insertar campos', items: [{ cmd: 'fields', label: 'Insertar campo', icon: 'textbox', size: 'lg', menu: () => F.fieldMenu() }] },
      { label: 'Vista previa', items: [{ cmd: 'mergePreview', label: 'Vista previa', icon: 'find', size: 'lg' }, { stack: [{ cmd: 'mergePrev', label: 'Anterior', icon: 'undo', showLabel: true }, { cmd: 'mergeNext', label: 'Siguiente', icon: 'redo', showLabel: true }] }] },
      { label: 'Finalizar', items: [{ cmd: 'mergeFinish', label: 'Finalizar y combinar', icon: 'check', size: 'lg' }] },
    ],
  },
  {
    id: 'review', label: 'Revisar', groups: [
      { label: 'Revisión', items: [{ cmd: 'docReview', label: 'Revisión de documento', icon: 'spellDoc', size: 'lg', kbd: 'F7' }, { cmd: 'spell', label: 'Ortografía', icon: 'spell', size: 'lg' }, { cmd: 'wordCount', label: 'Contar palabras', icon: 'words', size: 'lg' }, { cmd: 'thesaurus', label: 'Sinónimos', icon: 'thesaurus', size: 'lg', kbd: 'Ctrl+F7' }] },
      { label: 'Voz', items: [{ cmd: 'readAloud', label: 'Leer en voz alta', icon: 'readAloud', size: 'lg', kbd: 'Ctrl+Alt+Espacio' }] },
      { label: 'Accesibilidad', items: [{ cmd: 'a11y', label: 'Comprobar accesibilidad', icon: 'a11y', size: 'lg' }] },
      { label: 'Idioma', items: [{ cmd: 'translate', label: 'Traducir', icon: 'translate', size: 'lg' }] },
      { label: 'Herramientas', items: [{ stack: [{ cmd: 'autocorrect', label: 'Autocorrección…', icon: 'check', showLabel: true }, { cmd: 'hyphenation', label: 'Separación silábica…', icon: 'hyphen', showLabel: true }, { cmd: 'sortParas', label: 'Ordenar párrafos…', icon: 'sortAsc', showLabel: true }] }] },
      { label: 'Comentarios', items: [{ cmd: 'comment', label: 'Nuevo comentario', icon: 'comment', size: 'lg' }, { cmd: 'showComments', label: 'Mostrar comentarios', icon: 'notes', size: 'lg' }] },
      { label: 'Seguimiento', items: [{ cmd: 'track', label: 'Control de cambios', icon: 'replace', size: 'lg' }, { cmd: 'showChanges', label: 'Panel de revisiones', icon: 'words', size: 'lg' }] },
      { label: 'Comparar', items: [{ cmd: 'compare', label: 'Comparar', icon: 'columns', size: 'lg' }] },
      { label: 'Proteger', items: [{ cmd: 'protect', label: 'Restringir edición', icon: 'lock', size: 'lg' }] },
      { label: 'Cambios', items: [{ stack: [{ cmd: 'revAccept', label: 'Aceptar', icon: 'check', showLabel: true, menu: null }, { cmd: 'revReject', label: 'Rechazar', icon: 'close', showLabel: true }, { cmd: 'revAcceptAll', label: 'Aceptar todos', icon: 'check', showLabel: true }] }, { stack: [{ cmd: 'revPrev', label: 'Anterior', icon: 'undo', showLabel: true }, { cmd: 'revNext', label: 'Siguiente', icon: 'redo', showLabel: true }, { cmd: 'revRejectAll', label: 'Rechazar todos', icon: 'trash', showLabel: true }] }] },
    ],
  },
  {
    id: 'developer', label: 'Programador', groups: [
      { label: 'Controles', items: [
        { stack: [{ cmd: 'ccRich', label: 'Texto enriquecido', icon: 'ccRich', showLabel: true }, { cmd: 'ccText', label: 'Texto sin formato', icon: 'ccText', showLabel: true }, { cmd: 'ccCheck', label: 'Casilla', icon: 'ccCheck', showLabel: true }] },
        { stack: [{ cmd: 'ccCombo', label: 'Cuadro combinado', icon: 'ccCombo', showLabel: true }, { cmd: 'ccDrop', label: 'Lista desplegable', icon: 'ccCombo', showLabel: true }, { cmd: 'ccDate', label: 'Selector de fecha', icon: 'ccDate', showLabel: true }] },
        { stack: [{ cmd: 'ccDesign', label: 'Modo diseño', icon: 'ccDesign', showLabel: true }, { cmd: 'ccProps', label: 'Propiedades', icon: 'settings', showLabel: true }] },
      ] },
      { label: 'Proteger', items: [{ cmd: 'protect', label: 'Restringir edición', icon: 'lock', size: 'lg' }] },
    ],
  },
  {
    id: 'view', label: 'Vista', groups: [
      { label: 'Vistas', items: [{ cmd: 'readingMode', label: 'Modo lectura', icon: 'doc', size: 'lg' }, { cmd: 'viewPrint', label: 'Diseño de impresión', icon: 'viewPrint', size: 'lg' }, { cmd: 'viewWeb', label: 'Diseño web', icon: 'viewWeb', size: 'lg' }, { stack: [{ cmd: 'viewOutline', label: 'Esquema', icon: 'viewOutline', showLabel: true }, { cmd: 'viewDraft', label: 'Borrador', icon: 'viewDraft', showLabel: true }, { cmd: 'focusMode', label: 'Modo enfoque', icon: 'zoomIn', showLabel: true }] }] },
      { label: 'Mostrar', items: [{ cmd: 'navPane', label: 'Panel de navegación', icon: 'styles', size: 'lg' }, { cmd: 'toggleRuler', label: 'Regla', icon: 'pageSetup', size: 'lg' }] },
      { label: 'Zoom', items: [{ cmd: 'zoomReset', label: '100 %', icon: 'zoomIn', size: 'lg' }, { cmd: 'zoomWidth', label: 'Ancho de página', icon: 'columns', size: 'lg' }, { cmd: 'zoomPage', label: 'Página completa', icon: 'doc', size: 'lg' }, { cmd: 'multiPage', label: 'Varias páginas', icon: 'multiPage', size: 'lg' }] },
    ],
  },
  {
    id: 'outline', label: 'Esquema', contextual: true, groups: [
      { label: 'Herramientas de esquema', items: [
        { stack: [{ cmd: 'olPromote1', label: 'Subir a Título 1', icon: 'olTop', showLabel: true }, { cmd: 'olPromote', label: 'Subir de nivel', icon: 'olLeft', showLabel: true, kbd: 'Alt+Mayús+←' }, { cmd: 'olDemote', label: 'Bajar de nivel', icon: 'olRight', showLabel: true, kbd: 'Alt+Mayús+→' }] },
        { stack: [{ cmd: 'olBody', label: 'Bajar a texto independiente', icon: 'olBody', showLabel: true }, { cmd: 'olLevel', label: 'Nivel', icon: 'numbers', showLabel: true, menu: () => VW.levelMenu() }, { cmd: 'olShow', label: 'Mostrar nivel', icon: 'styles', showLabel: true, menu: () => VW.showLevelMenu() }] },
        { stack: [{ cmd: 'olUp', label: 'Subir', icon: 'olUp', showLabel: true, kbd: 'Alt+Mayús+↑' }, { cmd: 'olDown', label: 'Bajar', icon: 'olDown', showLabel: true, kbd: 'Alt+Mayús+↓' }, { cmd: 'olFirst', label: 'Mostrar solo la primera línea', icon: 'check', showLabel: true }] },
        { stack: [{ cmd: 'olExpand', label: 'Expandir', icon: 'plus', showLabel: true, kbd: 'Alt+Mayús++' }, { cmd: 'olCollapse', label: 'Contraer', icon: 'minus', showLabel: true, kbd: 'Alt+Mayús+-' }, { cmd: 'olPlain', label: 'Mostrar formato del texto', icon: 'textColor', showLabel: true }] },
      ] },
      { label: 'Cerrar', items: [{ cmd: 'olClose', label: 'Cerrar vista Esquema', icon: 'close', size: 'lg' }] },
    ],
  },
  {
    id: 'tableDesign', label: 'Diseño de tabla', contextual: true, groups: [
      { label: 'Opciones de estilo de tabla', items: [{ stack: [TC.optCheck('header', 'Fila de encabezado'), TC.optCheck('total', 'Fila de totales'), TC.optCheck('banded', 'Filas con bandas')] }, { stack: [TC.optCheck('firstCol', 'Primera columna'), TC.optCheck('lastCol', 'Última columna'), TC.optCheck('bandedCols', 'Columnas con bandas')] }] },
      { label: 'Estilos de tabla', items: [TC.styleGallery, { cmd: 'cellShade', label: 'Sombreado', icon: 'fill', size: 'lg', color: true, colorValue: '#DEEAF6' }] },
      { label: 'Bordes', items: [
        { cmd: 'borderStyles', label: 'Estilos de borde', icon: 'paraBorder', size: 'lg', menu: () => TC.borderStylesMenu() },
        { stack: [TC.penStyleSelect, TC.penWidthSelect] },
        { cmd: 'penColor', label: 'Color de la pluma', icon: 'pen', size: 'lg', color: true, colorValue: '#000000', colorOpts: { allowNone: false } },
        { cmd: 'tableBorders', label: 'Bordes', icon: 'borders', size: 'lg', split: () => TC.bordersMenu() },
        { cmd: 'borderPainter', label: 'Copiar borde', icon: 'brush', size: 'lg' },
      ] },
    ],
  },
  {
    id: 'tableLayout', label: 'Disposición de tabla', contextual: true, groups: [
      { label: 'Tabla', items: [{ stack: [{ cmd: 'tblSelect', label: 'Seleccionar', icon: 'cursor', showLabel: true, menu: () => TC.selectMenu() }, { cmd: 'tblGridlines', label: 'Ver líneas de división', icon: 'borders', showLabel: true }, { cmd: 'tableProps', label: 'Propiedades', icon: 'tableProps', showLabel: true }] }] },
      { label: 'Dibujar', items: [{ cmd: 'drawTable', label: 'Dibujar tabla', icon: 'pen', size: 'lg' }, { cmd: 'eraser', label: 'Borrador', icon: 'eraser', size: 'lg' }] },
      { label: 'Filas y columnas', items: [
        { cmd: 'tblDelete', label: 'Eliminar', icon: 'rowDel', size: 'lg', menu: () => TC.deleteMenu() },
        { cmd: 'rowAbove', label: 'Insertar arriba', icon: 'rowAdd', size: 'lg' }, { cmd: 'rowBelow', label: 'Insertar debajo', icon: 'rowAdd', size: 'lg', split: () => [{ label: 'Insertar filas…', run: () => TB.insertDialog('row') }] },
        { stack: [{ cmd: 'colLeft', label: 'Insertar a la izquierda', icon: 'colAdd', showLabel: true }, { cmd: 'colRight', label: 'Insertar a la derecha', icon: 'colAdd', showLabel: true, split: () => [{ label: 'Insertar columnas…', run: () => TB.insertDialog('col') }] }] },
      ] },
      { label: 'Combinar', items: [{ cmd: 'mergeCells', label: 'Combinar celdas', icon: 'merge', size: 'lg' }, { stack: [{ cmd: 'splitCells', label: 'Dividir celdas', icon: 'splitCell', showLabel: true }, { cmd: 'splitTable', label: 'Dividir tabla', icon: 'splitTable', showLabel: true }] }] },
      { label: 'Tamaño de celda', items: [{ cmd: 'autofit', label: 'Autoajustar', icon: 'fitWidth', size: 'lg', menu: () => TC.autofitMenu() }, { stack: [TC.heightInput, TC.widthInput] }, { stack: [{ cmd: 'distRows', label: 'Distribuir filas', icon: 'distRows', showLabel: true }, { cmd: 'distCols', label: 'Distribuir columnas', icon: 'distCols', showLabel: true }] }] },
      { label: 'Alineación', items: [TC.alignGrid, { cmd: 'textDir', label: 'Dirección del texto', icon: 'textDir', size: 'lg' }, { cmd: 'cellMargins', label: 'Márgenes de celda', icon: 'cellMargins', size: 'lg' }] },
      { label: 'Datos', items: [{ cmd: 'sortTable', label: 'Ordenar', icon: 'sortAsc', size: 'lg' }, { cmd: 'repeatHeader', label: 'Repetir filas de encabezado', icon: 'repeatHead', size: 'lg' }, { cmd: 'tableToText', label: 'Convertir en texto', icon: 'textTable', size: 'lg' }, { cmd: 'tableFormula', label: 'Fórmula', icon: 'func', size: 'lg', split: () => [{ label: 'Fórmula…', run: () => TB.formulaDialog() }, { label: 'Actualizar fórmulas', icon: 'recover', run: () => TB.recalcAll() }] }] },
    ],
  },
  {
    id: 'chart', label: 'Diseño de gráfico', contextual: true, groups: [
      { label: 'Tipo', items: [{ cmd: 'chartType', label: 'Cambiar tipo', icon: 'chart', size: 'lg', menu: () => GX.TYPES.map(([v, l]) => ({ label: l, icon: GX.modelOf(selImg)?.type === v ? 'check' : undefined, run: () => { const m = GX.modelOf(selImg); if (m) { m.type = v; GX.rerender(selImg, m); shell.markDirty(); } } })) }] },
      { label: 'Datos', items: [{ cmd: 'chartEdit', label: 'Editar datos', icon: 'table', size: 'lg' }, { cmd: 'chartSwap', label: 'Cambiar filas/columnas', icon: 'rotate', size: 'lg' }] },
      { label: 'Estilo', items: [{ cmd: 'chart3d', label: 'Efecto 3D', icon: 'chart', size: 'lg' }] },
    ],
  }, {
    id: 'picture', label: 'Imagen', contextual: true, groups: [
      { label: 'Ajustar imagen', items: [
        { cmd: 'imgCorrections', label: 'Correcciones', icon: 'corrections', size: 'lg', split: () => IM.correctionsMenu() },
        { cmd: 'imgColor', label: 'Color', icon: 'picColor', size: 'lg', menu: () => IM.colorMenu() },
        { cmd: 'imgAlpha', label: 'Transparencia', icon: 'transparency', size: 'lg', menu: () => IM.alphaMenu() },
        { stack: [{ cmd: 'imgChange', label: 'Cambiar imagen…', icon: 'changePic', showLabel: true }, { cmd: 'imgReset', label: 'Restablecer imagen', icon: 'undo', showLabel: true, split: () => [{ label: 'Restablecer imagen', run: () => IM.resetPicture(false) }, { label: 'Restablecer imagen y tamaño', run: () => IM.resetPicture(true) }] }] },
      ] },
      { label: 'Estilos de imagen', items: [
        { cmd: 'imgStyle', label: 'Estilos', icon: 'picStyle', size: 'lg', menu: () => IM.styleMenu() },
        { stack: [{ cmd: 'imgBorder', label: 'Borde de imagen', icon: 'borders', showLabel: true, menu: () => IM.borderMenu() }, { cmd: 'imgEffects', label: 'Efectos de imagen', icon: 'effects', showLabel: true, menu: () => IM.effectsMenu() }] },
      ] },
      { label: 'Accesibilidad', items: [{ cmd: 'imgAlt', label: 'Texto alternativo', icon: 'altText', size: 'lg' }] },
      { label: 'Organizar', items: [
        { cmd: 'imgWrap', label: 'Ajustar texto', icon: 'wrap', size: 'lg', menu: () => IM.wrapMenu() },
        { stack: [{ cmd: 'imgLeft', label: 'Izquierda', icon: 'alignLeft', showLabel: true }, { cmd: 'imgCenter', label: 'Centro', icon: 'alignCenter', showLabel: true }, { cmd: 'imgRight', label: 'Derecha', icon: 'alignRight', showLabel: true }] },
        { stack: [{ cmd: 'imgFront', label: 'Traer delante del texto', icon: 'front', showLabel: true }, { cmd: 'imgBehind', label: 'Enviar detrás del texto', icon: 'back', showLabel: true }, { cmd: 'imgRotate', label: 'Girar', icon: 'rotate', showLabel: true, split: () => IM.rotateMenu() }] },
      ] },
      { label: 'Tamaño', items: [{ cmd: 'imgCrop', label: 'Recortar', icon: 'crop', size: 'lg', split: () => IM.cropMenu() }, { stack: [{ cmd: 'imgSize', label: 'Tamaño…', icon: 'zoomIn', showLabel: true }, { cmd: 'imgLayout', label: 'Más opciones de diseño…', icon: 'dialogLauncher', showLabel: true }, { cmd: 'imgDelete', label: 'Eliminar', icon: 'trash', showLabel: true }] }] },
    ],
  },
];

// ------------------------------------------------------------------ arranque
let zoom;
shell = new OfficeShell({ appId: 'escribiente', appName: 'Escribiente', logo: '../shared/img/escribiente.svg', tabs: TABS, adapter });
// Cortar/copiar/pegar desde la cinta usan el portapapeles del sistema
const origCommand = shell.command.bind(shell);
shell.command = async (cmd, arg) => {
  if (cmd === 'cut' || cmd === 'copy') { restoreSelection(); document.execCommand(cmd); return; }
  if (cmd === 'paste') {
    restoreSelection();
    try {
      const items = await navigator.clipboard.read();
      for (const it of items) {
        const get = async (ty) => (it.types.includes(ty) ? (await it.getType(ty)).text() : '');
        if (it.types.includes('text/html') || it.types.includes('text/plain')) { { const html = await get('text/html'); PG2.paste({ html, text: await get('text/plain') }, html && (arg === 'text' || arg === 'merge') ? arg : 'keep'); } return; }
      }
    } catch { toast('Usa Ctrl+V para pegar.'); }
    return;
  }
  return origCommand(cmd, arg);
};
shell.ribbon.onBeforeSelect = saveSelection;
shell.ribbon.onRender = () => setTimeout(reflectState, 0);
buildWorkspace(shell.workspace);
onSystemFonts((added) => { addFontOptions(shell.ribbon.controls.get('fontName'), added); });

F.initFeatures({
  renderStylesPane: () => ES.renderPane(),
  editor, state, shell, scroller, ruler, pagesEl, schedulePaginate, paginate, insertHTMLAtCursor, restoreSelection, saveSelection, selectedBlocks, currentBlock, applySpanStyle, setPage: (o) => SC.setSectionPage(SC.currentSectionIndex(), o),
  setContent: (html) => setContent(html), toDocx: (el) => htmlToDocx(el, { ...snapshotSettings(), ...shell.docProps() }),
});
ES.init({ editor, state, shell, selectedBlocks, currentBlock, restoreSelection, saveSelection, schedulePaginate, setBlockStyle, applySpanStyles, FONTS, reflectState, fixLists, listCmd, renderSide: () => F.renderSide(), onChange: () => fillGallery() });
PG2.init({ editor, scroller, shell, schedulePaginate });
RV.init({ editor, shell, saveSelection, restoreSelection, schedulePaginate, selectedBlocks });
HT.init({ editor, state, shell, saveSelection, restoreSelection, schedulePaginate, currentBlock, selectedBlocks });
PG.init({ state, editor, get pagesEl() { return pagesEl; }, shell, schedulePaginate });
AR.init({ state, editor, shell, settings: () => snapshotSettings() });
IN.init({ editor, state, shell, insertHTMLAtCursor, restoreSelection, saveSelection, currentBlock, schedulePaginate });
DZ.init({ state, shell, ES, schedulePaginate });
FXT.init({ editor, shell, applySpanStyles, restoreSelection, saveSelection });
VW.init({ editor, state, pagesEl, scroller, ribbon: shell.ribbon, shell, paginate: () => paginate(), buildPrint: () => buildPrint(), goToPage: (n) => WD.goTo('page', String(n)), pageDims: () => pageDims(), restoreSelection, saveSelection, currentBlock });
CC.init({ editor, state, shell, insertHTMLAtCursor, restoreSelection, saveSelection, schedulePaginate, setTrack: (on) => F.setTrack(on) });
SC.init({ editor, state, shell, insertHTMLAtCursor, restoreSelection, saveSelection, currentBlock, schedulePaginate, setPage: (o) => setPage(o), PAGE_SIZES });
WD.init({ editor, state, shell, scroller, insertHTMLAtCursor, restoreSelection, saveSelection, currentBlock, schedulePaginate, selectImage, onCommand: (c, a) => onCommand(c, a), pageDims: () => pageDims() });
GX.init({ editor, shell, schedulePaginate, insertHTMLAtCursor, saveSelection, restoreSelection, selImg: () => selImg, contentWidth: () => pageDims().cw });
IM.init({ editor, shell, schedulePaginate, selImg: () => selImg, selectImage, positionImgBox, contentWidth: () => pageDims().cw, zoom: () => state.zoom / 100 });
TB.init({ editor, shell, currentBlock, restoreSelection, saveSelection, schedulePaginate, selectedBlocks, layoutTabs: () => F.layoutTabs?.() });
TC.init({ editor, shell, restoreSelection, saveSelection, schedulePaginate });
RG.init({ scroller, pagesEl, ruler, editor, state, CM, setSectionPage: (o) => secPage(o), markDirty: () => shell.markDirty(), schedulePaginate });
if (localStorage.getItem('escribiente.noRuler') === '1') document.body.classList.add('no-ruler');
FX.init({ editor, selectedBlocks, restoreSelection, saveSelection, markDirty: () => shell.markDirty(), schedulePaginate, reflectState, FONTS, applySpanStyles, exec });
F3.init({ editor, state, shell, insertHTMLAtCursor, restoreSelection, saveSelection, schedulePaginate, paginate, setContent: (html, s) => setContent(html, s), zoomWidth: () => onCommand('zoomWidth'), setZoom: (v) => zoom.set(v) });
adapter.onPrefs = (p) => { editor.spellcheck = p.spellcheck !== false; };
statusPages = h('span', {}, 'Página 1 de 1');
statusWords = h('button', { class: 'sb-btn', title: 'Contar palabras', onclick: () => onCommand('wordCount') }, '0 palabras');
zoom = shell.zoomControl({ value: 100, min: 30, max: 300, onChange: (v) => { state.zoom = v; applyZoom(); drawRuler(); positionImgBox(); } });
// Control de cambios visible en la barra de estado (como Word): un clic lo activa o desactiva
const statusTrack = h('button', { class: 'sb-btn sb-track', title: 'Clic para activar o desactivar el control de cambios', onclick: () => onCommand('track') });
const syncTrack = () => { const on = editor.classList.contains('tracking'); statusTrack.textContent = t(on ? 'Control de cambios: activado' : 'Control de cambios: desactivado'); statusTrack.classList.toggle('on', on); shell.ribbon.setOn('track', on); };
new MutationObserver(syncTrack).observe(editor, { attributes: true, attributeFilter: ['class'] });
shell.status.append(statusPages, statusWords, statusTrack, h('span', {}, 'Español (México)'), h('div', { class: 'grow' }), zoom);
syncTrack();
addEventListener('resize', () => { applyZoom(); drawRuler(); });
editor.innerHTML = '<p><br></p>';
schedulePaginate();
shell.start();

// Para pruebas automáticas
CXE.init({ editor, shell, saveSelection, restoreSelection, insertText: (txt) => { restoreSelection(); document.execCommand('insertText', false, txt); saveSelection(); shell.markDirty(); schedulePaginate(); } });
window.__escribiente = { CXE, TC, IM, GX, WD, SC, CC, VW, DZ, FXT, RV, PG2, editor, state, paginate, setContent, onCommand, buildPrint, F, F3, F_X: FX, ES, TB, IN, HT, PG, saveSelection, insertCite: (s) => F3.insertCitation(s) };
