// Escribiente — funciones de Word que faltaban (fase 1): letra capital, portada, página en blanco,
// elementos rápidos (autotexto), Ir a (Ctrl+G), buscar con caracteres especiales (^p ^t ^# ^$ ^? ^w),
// resaltar todo, leer en voz alta y comprobar accesibilidad. GPL-3.0
import { h, toast, form, t, tf, esc, icon, dropdown } from '../../shared/office.js';

let C = null; // { editor, state, shell, scroller, insertHTMLAtCursor, restoreSelection, saveSelection, currentBlock, schedulePaginate, selectImage, onCommand }
export function init(ctx) { C = ctx; }
const dirty = () => { C.shell.markDirty(); C.schedulePaginate(); };
// inserta HTML en el cursor sin que Chromium agregue estilos calculados (como hace insertHTML)
function insertFragment(html, range = null) {
  if (!range) C.restoreSelection();
  const s = getSelection();
  const r = range || (s.rangeCount ? s.getRangeAt(0) : null);
  if (!r || !C.editor.contains(r.startContainer)) { C.insertHTMLAtCursor(html); return; }
  r.deleteContents();
  const tpl = document.createElement('template'); tpl.innerHTML = html;
  const nodes = [...tpl.content.childNodes]; r.insertNode(tpl.content);
  const last = nodes[nodes.length - 1]; if (last) { const a = document.createRange(); a.setStartAfter(last); a.collapse(true); s.removeAllRanges(); s.addRange(a); }
  C.saveSelection(); dirty();
}

// ================================================================ letra capital
export function dropCapMenu() {
  return [
    { label: 'Ninguna', run: () => setDropCap('none') },
    { label: 'En texto', run: () => setDropCap('drop') },
    { label: 'En margen', run: () => setDropCap('margin') },
    '-', { label: 'Opciones de letra capital…', run: dropCapDialog },
  ];
}
function targetPara() {
  C.restoreSelection();
  let b = C.currentBlock();
  if (b && b.tagName === 'LI') b = null;
  if (!b || !/^(P|H[1-6]|BLOCKQUOTE|DIV)$/.test(b.tagName) || b.closest('td,th')) { toast('Coloca el cursor en un párrafo de texto.'); return null; }
  return b;
}
export async function dropCapDialog() {
  const b = targetPara(); if (!b) return;
  const cur = b.querySelector(':scope > .dropcap');
  const v = await form('Letra capital', [
    { name: 'mode', label: 'Posición', type: 'select', value: cur?.dataset.mode || 'drop', options: [['none', t('Ninguna')], ['drop', t('En texto')], ['margin', t('En margen')]] },
    { name: 'font', label: 'Fuente', type: 'select', value: cur?.style.fontFamily?.replace(/["']/g, '') || '', options: [['', t('(la del párrafo)')], 'Liberation Serif', 'EB Garamond', 'Libertinus Serif', 'Gentium Book Plus', 'Source Serif 4', 'Montserrat', 'Lato'] },
    { name: 'lines', label: 'Líneas que ocupa', type: 'number', min: 1, max: 10, value: Number(cur?.dataset.lines) || 3 },
    { name: 'dist', label: 'Distancia desde el texto (cm)', type: 'number', min: 0, max: 2, step: 0.05, value: Number(cur?.dataset.dist) || 0 },
  ]);
  if (v) setDropCap(v.mode, { lines: Math.max(1, Math.min(10, Number(v.lines) || 3)), font: v.font, dist: Number(v.dist) || 0 }, b);
}
export function setDropCap(mode, { lines = 3, font = '', dist = 0 } = {}, blk = null) {
  const b = blk || targetPara(); if (!b) return;
  const old = b.querySelector(':scope > .dropcap');
  if (old) { old.replaceWith(document.createTextNode(old.textContent)); b.normalize(); }
  if (mode === 'none') { dirty(); return; }
  // primera letra (con su signo de apertura, si lo hay: «¿», «“»…)
  const tw = document.createTreeWalker(b, NodeFilter.SHOW_TEXT, { acceptNode: (n) => (n.parentElement.closest('.fld,sup,.cm-mark,[contenteditable="false"]') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT) });
  let n = null; while (tw.nextNode()) { if (/\S/.test(tw.currentNode.nodeValue)) { n = tw.currentNode; break; } }
  if (!n) { toast('El párrafo no tiene texto.'); return; }
  const m = /^(\s*)([¿¡"“«'‘(]*[\p{L}\p{N}])/u.exec(n.nodeValue); if (!m) { toast('El párrafo no empieza con una letra.'); return; }
  const r = document.createRange(); r.setStart(n, m[1].length); r.setEnd(n, m[1].length + m[2].length);
  const span = document.createElement('span'); span.className = 'dropcap';
  span.dataset.mode = mode; span.dataset.lines = String(lines); if (dist) span.dataset.dist = String(dist);
  span.style.setProperty('--dcl', String(lines)); if (dist) span.style.setProperty('--dcd', `${dist}cm`);
  if (font) span.style.fontFamily = font;
  r.surroundContents(span);
  while (span.previousSibling && span.previousSibling.nodeType === 3 && !span.previousSibling.nodeValue.trim()) span.previousSibling.remove();
  // la letra capital se mueve al principio del párrafo para que flote a la izquierda de la primera línea
  if (span.parentElement !== b) { const p = span.parentElement; b.insertBefore(span, b.firstChild); if (!p.textContent) p.remove(); }
  dirty();
}

// ================================================================ portada y página en blanco
const today = () => new Date().toLocaleDateString('es-MX', { day: 'numeric', month: 'long', year: 'numeric' });
export const COVERS = [
  ['clasica', 'Clásica'], ['banda', 'Banda de color'], ['lateral', 'Línea lateral'], ['minima', 'Minimalista'],
];
export function coverMenu() {
  return [...COVERS.map(([k, l]) => ({ label: tf('Portada: {0}', t(l)), run: () => insertCover(k) })), '-', { label: 'Quitar portada actual', run: removeCover }];
}
export function coverHtml(kind, { title, subtitle = '', author = '', date = today(), color = '#3D30B5' } = {}) {
  const T = esc(title || t('Título del documento')), S = esc(subtitle || t('Subtítulo del documento')), A = esc(author || t('Autor')), D = esc(date);
  const p = (style, txt) => `<p data-cover="1" style="${style}">${txt || '<br>'}</p>`;
  switch (kind) {
    case 'banda': return [
      p('margin:0 0 0pt', ''), p(`margin:150pt 0 0;padding:24pt 18pt 6pt;background-color:${color};color:#FFFFFF;font-size:34pt;font-weight:bold;line-height:1.1`, T),
      p(`margin:0 0 0;padding:4pt 18pt 22pt;background-color:${color};color:#FFFFFF;font-size:15pt`, S),
      p('margin:230pt 0 0;text-align:right;font-size:13pt;font-weight:bold', A), p('margin:0;text-align:right;font-size:12pt;color:#555555', D),
    ].join('');
    case 'lateral': return [
      p(`margin:180pt 0 0;padding-left:14pt;border-left:6pt solid ${color};font-size:36pt;font-weight:bold;color:#1D2030;line-height:1.1`, T),
      p(`margin:0;padding-left:14pt;border-left:6pt solid ${color};font-size:16pt;color:#555555`, S),
      p('margin:200pt 0 0;padding-left:14pt;font-size:12pt;font-weight:bold', A), p('margin:0;padding-left:14pt;font-size:12pt;color:#555555', D),
    ].join('');
    case 'minima': return [
      p('margin:260pt 0 0;text-align:center;font-size:30pt;letter-spacing:2pt;color:#1D2030', T.toUpperCase()),
      p(`margin:8pt 0 0;text-align:center;font-size:12pt;color:${color};letter-spacing:3pt`, S.toUpperCase()),
      p('margin:240pt 0 0;text-align:center;font-size:11pt;color:#555555', `${A} · ${D}`),
    ].join('');
    default: return [
      p('margin:200pt 0 0;text-align:center;font-size:36pt;font-weight:bold;color:#1D2030;line-height:1.1', T),
      p(`margin:10pt 0 0;padding-bottom:10pt;text-align:center;font-size:16pt;color:#555555;border-bottom:1.5pt solid ${color}`, S),
      p('margin:220pt 0 0;text-align:center;font-size:13pt;font-weight:bold', A), p('margin:0;text-align:center;font-size:12pt;color:#555555', D),
    ].join('');
  }
}
export function insertCover(kind = 'clasica') {
  removeCover(true);
  const pr = C.shell.docProps();
  const html = `${coverHtml(kind, { title: pr.title, subtitle: pr.subject, author: pr.author })}<div class="pb" contenteditable="false" data-cover="1"></div>`;
  C.editor.insertAdjacentHTML('afterbegin', html);
  C.scroller.scrollTo({ top: 0 });
  dirty();
  toast('Portada insertada: escribe sobre el título, el subtítulo y el autor.');
}
export function removeCover(quiet = false) {
  const els = [...C.editor.querySelectorAll(':scope > [data-cover]')];
  if (!els.length) { if (!quiet) toast('El documento no tiene una portada insertada desde Escribiente.'); return; }
  els.forEach((e) => e.remove());
  if (!C.editor.firstElementChild) C.editor.innerHTML = '<p><br></p>';
  dirty();
}
export function insertBlankPage() {
  C.insertHTMLAtCursor('<div class="pb" contenteditable="false"></div><p><br></p><div class="pb" contenteditable="false"></div><p><br></p>');
  dirty();
}

// ================================================================ elementos rápidos (autotexto)
const QP_KEY = 'escribiente.quickparts';
export function quickParts() { try { return JSON.parse(localStorage.getItem(QP_KEY) || '[]'); } catch { return []; } }
function saveQuickParts(list) { localStorage.setItem(QP_KEY, JSON.stringify(list)); }
export function quickPartsMenu() {
  const list = quickParts();
  const pr = C.shell.docProps();
  return [
    ...(list.length ? list.map((q) => ({ label: q.name, run: () => insertQuickPart(q.name) })) : [{ label: t('(sin elementos guardados)'), run: () => {} }]),
    '-',
    { label: 'Propiedad del documento: Título', run: () => { C.restoreSelection(); C.insertHTMLAtCursor(esc(pr.title || '')); dirty(); } },
    { label: 'Propiedad del documento: Autor', run: () => { C.restoreSelection(); C.insertHTMLAtCursor(esc(pr.author || '')); dirty(); } },
    { label: 'Propiedad del documento: Asunto', run: () => { C.restoreSelection(); C.insertHTMLAtCursor(esc(pr.subject || '')); dirty(); } },
    { label: 'Campo…', run: () => C.onCommand('fieldDlg') },
    '-',
    { label: 'Guardar selección en la galería de elementos rápidos…', run: saveSelectionAsQuickPart },
    { label: 'Organizador de bloques de creación…', run: organizeQuickParts },
  ];
}
export async function saveSelectionAsQuickPart(name) {
  C.restoreSelection();
  const s = getSelection();
  if (!s.rangeCount || s.isCollapsed || !C.editor.contains(s.anchorNode)) { toast('Selecciona primero el texto que quieres guardar.'); return false; }
  const div = document.createElement('div'); div.append(s.getRangeAt(0).cloneContents());
  let nm = name;
  if (!nm) { const v = await form('Crear nuevo bloque de creación', [{ name: 'name', label: 'Nombre', value: s.toString().trim().split(/\s+/).slice(0, 3).join(' ').slice(0, 40) }, { type: 'note', label: 'Se guarda en este equipo y queda disponible en todos tus documentos.' }]); if (!v) return false; nm = v.name.trim(); }
  if (!nm) return false;
  const list = quickParts().filter((q) => q.name !== nm);
  list.push({ name: nm, html: div.innerHTML });
  list.sort((a, b) => a.name.localeCompare(b.name, 'es'));
  saveQuickParts(list);
  toast(tf('Elemento rápido «{0}» guardado', nm));
  return true;
}
export function insertQuickPart(name) {
  const q = quickParts().find((x) => x.name === name); if (!q) return false;
  insertFragment(q.html);
  return true;
}
async function organizeQuickParts() {
  const list = quickParts();
  if (!list.length) { toast('Todavía no hay elementos rápidos guardados.'); return; }
  const v = await form('Organizador de bloques de creación', [
    { name: 'name', label: 'Elemento', type: 'select', value: list[0].name, options: list.map((q) => q.name) },
    { name: 'act', label: 'Acción', type: 'select', value: 'insert', options: [['insert', t('Insertar')], ['delete', t('Eliminar')]] },
  ]);
  if (!v) return;
  if (v.act === 'delete') { saveQuickParts(list.filter((q) => q.name !== v.name)); toast(tf('«{0}» eliminado', v.name)); } else insertQuickPart(v.name);
}
// Autotexto como en Word: escribir el nombre de un elemento rápido y pulsar F3 lo inserta
export function expandAutoText() {
  const s = getSelection(); if (!s.rangeCount || !s.isCollapsed) return false;
  const n = s.anchorNode; if (n?.nodeType !== 3) return false;
  const before = n.nodeValue.slice(0, s.anchorOffset);
  const list = quickParts().sort((a, b) => b.name.length - a.name.length);
  const q = list.find((x) => before.toLowerCase().endsWith(x.name.toLowerCase()));
  if (!q) return false;
  const r = document.createRange(); r.setStart(n, s.anchorOffset - q.name.length); r.setEnd(n, s.anchorOffset);
  insertFragment(q.html, r);
  return true;
}

// ================================================================ Ir a (Ctrl+G)
export const GOTO_KINDS = [
  ['page', 'Página'], ['heading', 'Título'], ['table', 'Tabla'], ['image', 'Gráfico o imagen'], ['comment', 'Comentario'], ['footnote', 'Nota al pie'], ['bookmark', 'Marcador'], ['line', 'Línea'],
];
export async function goToDialog() {
  const bms = [...C.editor.querySelectorAll('a.bm[id]')].map((a) => a.id);
  const v = await form('Ir a', [
    { name: 'kind', label: 'Ir a', type: 'select', value: 'page', options: GOTO_KINDS.map(([k, l]) => [k, t(l)]) },
    { name: 'n', label: 'Número (o +2 / −1 para avanzar o retroceder); para marcador, su nombre', value: '' , placeholder: bms[0] || '1' },
  ], 'Ir a');
  if (!v) return;
  goTo(v.kind, v.n.trim().replace('−', '-'));
}
export function goTo(kind, spec) {
  const ed = C.editor;
  const scrollTo = (node, sel = true) => {
    const z = C.state.zoom / 100;
    let top = 0; let el = node; while (el && el !== ed) { top += el.offsetTop; el = el.offsetParent === ed.offsetParent ? null : el.offsetParent; }
    if (node.offsetParent !== ed) { const r = node.getBoundingClientRect(), er = ed.getBoundingClientRect(); top = (r.top - er.top) / z; }
    C.scroller.scrollTo({ top: Math.max(0, (top + ed.offsetTop) * z - 60) });
    if (sel) { ed.focus({ preventScroll: true }); const r = document.createRange(); if (node.tagName === 'IMG') { C.selectImage(node); return; } r.selectNodeContents(node); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); C.saveSelection(); }
  };
  if (kind === 'bookmark') { const a = ed.querySelector(`a.bm[id="${CSS.escape(spec)}"]`); if (!a) { toast(tf('No existe el marcador {0}.', spec), { error: true }); return false; } scrollTo(a.parentElement || a); return true; }
  if (kind === 'page') {
    const pages = C.state.pages || 1;
    const cur = curPage();
    let n = /^[+-]/.test(spec) ? cur + Number(spec) : Number(spec || cur + 1);
    if (!Number.isFinite(n)) return false;
    n = Math.max(1, Math.min(pages, Math.round(n)));
    const i = (C.state.pageOf || []).findIndex((p) => p === n - 1);
    const blk = i >= 0 ? ed.children[i] : null;
    const top = Math.max(0, pageTop(n - 1) * (C.state.zoom / 100));
    if (blk) scrollTo(blk);
    C.scroller.scrollTop = top;
    return n;
  }
  const lists = {
    heading: () => [...ed.querySelectorAll('h1,h2,h3,h4,h5,h6,p.title')],
    table: () => [...ed.querySelectorAll('table')].filter((x) => !x.parentElement.closest('table')),
    image: () => [...ed.querySelectorAll('img')],
    comment: () => [...ed.querySelectorAll('.cm[data-cid]')],
    footnote: () => [...ed.querySelectorAll('sup.fn')],
    line: () => lineStarts(),
  };
  const items = lists[kind]?.() || [];
  if (!items.length) { toast('No hay elementos de ese tipo en el documento.'); return false; }
  const caretY = (() => { const s = getSelection(); if (!s.rangeCount) return -Infinity; return s.getRangeAt(0).getBoundingClientRect().top; })();
  let idx;
  if (/^[+-]\d*$/.test(spec) || !spec) {
    const step = spec === '-' ? -1 : spec === '+' || !spec ? 1 : Number(spec);
    const tops = items.map((x) => (x.range ? x.range.getBoundingClientRect().top : x.getBoundingClientRect().top));
    const after = tops.findIndex((y) => y > caretY + 2);
    const curI = after < 0 ? items.length : after;
    idx = step > 0 ? curI + step - 1 : curI + step - (tops[curI - 1] !== undefined && Math.abs(tops[curI - 1] - caretY) < 3 ? 1 : 0);
  } else idx = Number(spec) - 1;
  idx = Math.max(0, Math.min(items.length - 1, idx));
  const it = items[idx];
  if (it.range) { const s = getSelection(); ed.focus({ preventScroll: true }); s.removeAllRanges(); s.addRange(it.range); C.saveSelection(); scrollTo(it.node, false); } else scrollTo(it);
  return idx + 1;
}
// posición de cada página (las secciones pueden tener páginas de distinto tamaño)
function pageTop(i) {
  const g = C.state.pageGeo?.[i]; if (g) return g.T;
  const { S } = C.pageDims(); return i * S;
}
function curPage() {
  const z = C.state.zoom / 100; const y = (C.scroller.scrollTop + 80) / z;
  const geo = C.state.pageGeo;
  if (geo?.length) { let k = 0; while (k + 1 < geo.length && geo[k + 1].T <= y) k++; return k + 1; }
  const { S } = C.pageDims(); return Math.floor(y / S) + 1;
}
// comienzo de cada línea del documento (para «Ir a línea»)
function lineStarts() {
  const out = []; let lastTop = null;
  const tw = document.createTreeWalker(C.editor, NodeFilter.SHOW_TEXT);
  while (tw.nextNode()) {
    const n = tw.currentNode; const r = document.createRange();
    for (let i = 0; i < n.length; i++) {
      r.setStart(n, i); r.setEnd(n, i + 1);
      const b = r.getClientRects()[0]; if (!b) continue;
      if (lastTop === null || Math.abs(b.top - lastTop) > 3) { const rr = document.createRange(); rr.setStart(n, i); rr.collapse(true); out.push({ range: rr, node: n.parentElement }); lastTop = b.top; }
    }
  }
  return out;
}

// ================================================================ buscar con caracteres especiales de Word
// ^p párrafo · ^t tabulación · ^# dígito · ^$ letra · ^? cualquier carácter · ^w espacio en blanco · ^^ acento circunflejo
export function hasSpecial(q) { return /\^[pt#$?w^l&-]/.test(q || ''); }
export function specialToRegex(q) {
  let out = '';
  for (let i = 0; i < q.length; i++) {
    const c = q[i];
    if (c === '^' && i + 1 < q.length) {
      const k = q[++i];
      out += { p: '\\n', t: '\\t', '#': '\\p{N}', $: '\\p{L}', '?': '.', w: '\\s+', '^': '\\^', l: '\\n', '-': '\\u00AD', '&': '' }[k] ?? k.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    } else out += c.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return out;
}
// reemplazo: ^t tabulación, ^^, ^& el texto encontrado
export function specialReplacement(rep, found) { return rep.replace(/\^(\^|t|&)/g, (_, k) => (k === 't' ? '\t' : k === '&' ? found : '^')); }
export function highlightAll(ranges, color = '#FFF59D') {
  if (!ranges.length) return 0;
  const s = getSelection();
  // de atrás hacia adelante: al envolver un resultado no se mueven los anteriores
  for (let i = ranges.length - 1; i >= 0; i--) {
    const r = ranges[i];
    if (r.startContainer === r.endContainer && r.startContainer.nodeType === 3) { const sp = document.createElement('span'); sp.style.backgroundColor = color; r.surroundContents(sp); }
    else { s.removeAllRanges(); s.addRange(r); document.execCommand('hiliteColor', false, color); }
  }
  s.removeAllRanges(); dirty();
  return ranges.length;
}

// ================================================================ leer en voz alta (Revisar → Leer en voz alta, Ctrl+Alt+Espacio)
let reader = null;
export function readAloudActive() { return !!reader; }
export function voices() { return (window.speechSynthesis?.getVoices() || []).filter((v) => /^(es|en|pt|fr|it|de)/i.test(v.lang)); }
export function toggleReadAloud() { if (reader) stopReading(); else startReading(); }
export function startReading() {
  const synth = window.speechSynthesis;
  if (!synth) { toast('La lectura en voz alta no está disponible en este equipo.', { error: true }); return false; }
  stopReading(true);
  // desde la selección, o desde el cursor hasta el final
  const ed = C.editor; const s = getSelection();
  let start = null, end = null;
  if (s.rangeCount && ed.contains(s.anchorNode)) { const r = s.getRangeAt(0); if (!r.collapsed) { start = r.cloneRange(); end = r; } else { start = r.cloneRange(); } }
  const tw = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT, { acceptNode: (n) => (n.parentElement.closest('.fld,.pb,sup.fn,[contenteditable="false"]') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT) });
  // trozos por párrafo: { text, nodes:[{n, at}] }
  const chunks = []; let cur = null; let lastBlk = null;
  while (tw.nextNode()) {
    const n = tw.currentNode;
    if (start && start.comparePoint(n, n.length) < 0) continue;
    if (end && end.comparePoint(n, 0) > 0) break;
    const blk = n.parentElement.closest('p,h1,h2,h3,h4,h5,h6,li,td,th,blockquote,div');
    if (blk !== lastBlk || !cur) { cur = { text: '', nodes: [] }; chunks.push(cur); lastBlk = blk; }
    let from = 0, to = n.length;
    if (start && start.startContainer === n) from = start.startOffset;
    if (end && end.endContainer === n) to = end.endOffset;
    cur.nodes.push({ n, at: cur.text.length, from });
    cur.text += n.nodeValue.slice(from, to);
  }
  const list = chunks.filter((c) => c.text.trim());
  if (!list.length) { toast('No hay texto para leer.'); return false; }
  reader = { list, i: 0, rate: Number(localStorage.getItem('escribiente.rate')) || 1, voice: localStorage.getItem('escribiente.voice') || '', paused: false, bar: null };
  showBar();
  speakNext();
  return true;
}
function speakNext() {
  const rd = reader; if (!rd) return;
  if (rd.i >= rd.list.length) { stopReading(); return; }
  const ch = rd.list[rd.i];
  const u = new SpeechSynthesisUtterance(ch.text);
  u.lang = 'es-MX'; u.rate = rd.rate;
  const vv = voices(); const v = vv.find((x) => x.name === rd.voice) || vv.find((x) => /^es/i.test(x.lang));
  if (v) { try { u.voice = v; } catch { /* voz no válida */ } u.lang = v.lang; }
  u.onboundary = (e) => { if (e.name && e.name !== 'word') return; markWord(ch, e.charIndex, e.charLength || (/\S+/.exec(ch.text.slice(e.charIndex))?.[0].length || 1)); };
  u.onend = () => { if (reader !== rd) return; rd.i++; speakNext(); };
  u.onerror = (e) => { if (reader !== rd || e.error === 'interrupted' || e.error === 'canceled') return; toast(tf('No se pudo leer en voz alta: {0}', e.error || ''), { error: true }); stopReading(); };
  rd.utter = u;
  markWord(ch, 0, /\S+/.exec(ch.text)?.[0].length || 1);
  window.speechSynthesis.speak(u);
}
function markWord(ch, at, len) {
  if (!window.CSS?.highlights) return;
  const pos = (k) => { let j = ch.nodes.length - 1; while (j > 0 && ch.nodes[j].at > k) j--; const nd = ch.nodes[j]; return [nd.n, Math.min(nd.n.length, nd.from + k - nd.at)]; };
  try {
    const r = document.createRange(); const [a, ao] = pos(at); const [b, bo] = pos(at + len); r.setStart(a, ao); r.setEnd(b, bo);
    CSS.highlights.set('read-aloud', new Highlight(r));
    const rect = r.getBoundingClientRect(), sr = C.scroller.getBoundingClientRect();
    if (rect.top < sr.top + 40 || rect.bottom > sr.bottom - 40) C.scroller.scrollTop += rect.top - sr.top - sr.height / 3;
    if (reader) reader.lastRange = r;
  } catch { /* nodo cambiado */ }
}
export function pauseReading() {
  if (!reader) return;
  if (reader.paused) { window.speechSynthesis.resume(); reader.paused = false; } else { window.speechSynthesis.pause(); reader.paused = true; }
  reader.bar?.querySelector('.ra-pause')?.replaceChildren(...h('span', { html: icon(reader.paused ? 'present' : 'readStop', 16) }).childNodes);
}
export function stopReading(silent = false) {
  if (!reader) return;
  const rd = reader; reader = null;
  try { window.speechSynthesis.cancel(); } catch { /* */ }
  rd.bar?.remove();
  CSS.highlights?.delete('read-aloud');
  C.shell.ribbon.setOn?.('readAloud', false);
  void silent;
}
function showBar() {
  const rd = reader;
  const rate = h('select', { 'aria-label': t('Velocidad de lectura'), onchange: () => { rd.rate = Number(rate.value); localStorage.setItem('escribiente.rate', rate.value); restartChunk(); } }, ...[0.6, 0.8, 1, 1.2, 1.5, 2].map((x) => h('option', { value: String(x), selected: x === rd.rate ? true : null }, `${x}×`)));
  const vv = voices();
  const voice = h('select', { 'aria-label': t('Voz'), style: { maxWidth: '170px' }, onchange: () => { rd.voice = voice.value; localStorage.setItem('escribiente.voice', voice.value); restartChunk(); } }, h('option', { value: '' }, t('Voz predeterminada')), ...vv.map((v) => h('option', { value: v.name, selected: v.name === rd.voice ? true : null }, `${v.name} (${v.lang})`)));
  rd.bar = h('div', { class: 'readbar', role: 'toolbar', 'aria-label': t('Leer en voz alta') },
    h('button', { class: 'rb sm', title: t('Párrafo anterior'), html: icon('undo', 16), onclick: () => { rd.i = Math.max(0, rd.i - 1); restartChunk(); } }),
    h('button', { class: 'rb sm ra-pause', title: t('Pausa / continuar'), html: icon('readStop', 16), onclick: pauseReading }),
    h('button', { class: 'rb sm', title: t('Párrafo siguiente'), html: icon('redo', 16), onclick: () => { rd.i = Math.min(rd.list.length, rd.i + 1); restartChunk(); } }),
    rate, voice,
    h('button', { class: 'rb sm', title: t('Detener'), html: icon('close', 16), onclick: () => stopReading() }));
  C.shell.workspace.append(rd.bar);
  C.shell.ribbon.setOn?.('readAloud', true);
}
function restartChunk() { const rd = reader; if (!rd) return; rd.utter && (rd.utter.onend = null); window.speechSynthesis.cancel(); rd.paused = false; setTimeout(() => { if (reader === rd) speakNext(); }, 60); }

// ================================================================ comprobar accesibilidad
let a11yPanel = null;
const lum = (hex) => { const m = /^#?([0-9a-f]{6})$/i.exec(hex || ''); if (!m) return null; const c = [0, 2, 4].map((i) => parseInt(m[1].slice(i, i + 2), 16) / 255).map((v) => (v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)); return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2]; };
const toHex = (c) => { const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?/.exec(c || ''); if (!m || (m[4] != null && Number(m[4]) < 0.5)) return null; return `#${[m[1], m[2], m[3]].map((x) => Number(x).toString(16).padStart(2, '0')).join('')}`; };
export function contrastRatio(a, b) { const la = lum(a), lb = lum(b); if (la == null || lb == null) return 21; const [x, y] = la > lb ? [la, lb] : [lb, la]; return (x + 0.05) / (y + 0.05); }
export function checkAccessibility() {
  const ed = C.editor; const issues = [];
  const add = (level, kind, msg, node, fix) => issues.push({ level, kind, msg, node, fix });
  // imágenes sin texto alternativo
  ed.querySelectorAll('img').forEach((im, i) => { if (!im.getAttribute('alt')?.trim() && im.getAttribute('role') !== 'presentation') add('error', 'alt', tf('Imagen {0}: falta el texto alternativo', i + 1), im, () => { C.selectImage(im); C.onCommand('imgAlt'); }); });
  ed.querySelectorAll('.shape svg, .smartart').forEach((s, i) => { if (!s.getAttribute('aria-label') && !s.closest('[aria-label]')) add('warn', 'alt', tf('Forma o diagrama {0}: sin texto alternativo', i + 1), s, null); });
  // tablas
  [...ed.querySelectorAll('table')].filter((x) => !x.parentElement.closest('table')).forEach((tb, i) => {
    const first = tb.rows[0];
    if (first && ![...first.cells].some((c) => c.tagName === 'TH')) add('error', 'table', tf('Tabla {0}: no tiene fila de encabezado', i + 1), tb, () => { const r = tb.rows[0]; [...r.cells].forEach((c) => { const th = document.createElement('th'); for (const a of c.attributes) th.setAttribute(a.name, a.value); th.innerHTML = c.innerHTML; c.replaceWith(th); }); dirty(); });
    if (tb.querySelector('[colspan]:not([colspan="1"]),[rowspan]:not([rowspan="1"])')) add('warn', 'table', tf('Tabla {0}: tiene celdas combinadas (dificultan la lectura con lector de pantalla)', i + 1), tb, null);
    if ([...tb.querySelectorAll('td,th')].every((c) => !c.textContent.trim())) add('warn', 'table', tf('Tabla {0}: está vacía o se usa solo para dar formato', i + 1), tb, null);
  });
  // títulos
  let prev = 0; const hs = [...ed.querySelectorAll(':scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > h5, :scope > h6')];
  hs.forEach((hd) => { const lv = Number(hd.tagName[1]); if (!hd.textContent.trim()) add('warn', 'head', t('Título vacío'), hd, () => { hd.outerHTML = `<p>${hd.innerHTML}</p>`; dirty(); }); else if (prev && lv > prev + 1) add('warn', 'head', tf('Se salta un nivel de título: «{0}» (Título {1} después de Título {2})', hd.textContent.trim().slice(0, 40), lv, prev), hd, null); prev = lv; });
  const words = (ed.innerText.match(/\S+/g) || []).length;
  if (!hs.length && words > 400) add('tip', 'head', t('El documento es largo y no usa estilos de título: ayudan a navegar con lector de pantalla'), ed.firstElementChild, null);
  // vínculos con texto poco descriptivo
  ed.querySelectorAll('a[href]').forEach((a) => { const tx = a.textContent.trim(); if (/^(https?:\/\/|www\.)/i.test(tx) || /^(clic aquí|haz clic aquí|aquí|click here|here|más|leer más|link|enlace|vínculo)$/i.test(tx)) add('warn', 'link', tf('Vínculo poco descriptivo: «{0}»', tx.slice(0, 50)), a, null); });
  // contraste del texto
  const seen = new Set();
  ed.querySelectorAll('[style*="color"], font[color]').forEach((el) => {
    if (seen.size > 40 || !el.textContent.trim()) return;
    const cs = getComputedStyle(el); const fg = toHex(cs.color); let bg = null; let p = el;
    while (p && p !== ed.parentElement) { const b = toHex(getComputedStyle(p).backgroundColor); if (b) { bg = b; break; } p = p.parentElement; }
    bg = bg || C.state.pageColor || '#ffffff';
    if (!fg) return;
    const ratio = contrastRatio(fg, bg); const big = parseFloat(cs.fontSize) >= 24 || (parseFloat(cs.fontSize) >= 18.66 && Number(cs.fontWeight) >= 700);
    if (ratio < (big ? 3 : 4.5) && !seen.has(`${fg}|${bg}`)) { seen.add(`${fg}|${bg}`); add('warn', 'contrast', tf('Contraste de texto difícil de leer ({0}:1): «{1}»', ratio.toFixed(1), el.textContent.trim().slice(0, 30)), el, null); }
  });
  // párrafos vacíos repetidos para dar espacio
  let run = 0; let runStart = null;
  for (const b of ed.children) { const empty = b.tagName === 'P' && !b.textContent.trim() && !b.querySelector('img,table,.eq'); if (empty) { if (!run) runStart = b; run++; } else { if (run >= 3) add('tip', 'space', tf('{0} párrafos vacíos seguidos: usa el espaciado del párrafo o un salto de página', run), runStart, null); run = 0; } }
  if (run >= 3) add('tip', 'space', tf('{0} párrafos vacíos seguidos: usa el espaciado del párrafo o un salto de página', run), runStart, null);
  // objetos que no están en línea con el texto
  ed.querySelectorAll('img[data-wrap="behind"], img[data-wrap="front"]').forEach((im, i) => add('tip', 'float', tf('Imagen flotante {0}: los lectores de pantalla pueden leerla fuera de orden', i + 1), im, null));
  // título del documento
  if (!C.shell.props?.title) add('tip', 'title', t('El documento no tiene título en sus propiedades'), null, () => C.shell.command?.('docProperties'));
  return issues;
}
export function toggleA11y(force) {
  if (!a11yPanel) { a11yPanel = h('aside', { class: 'sidepanel right a11y-panel', hidden: true, 'aria-label': t('Accesibilidad') }); C.shell.workspace.append(a11yPanel); }
  const show = force ?? a11yPanel.hidden;
  a11yPanel.hidden = !show;
  C.scroller.style.right = show ? '310px' : '0';
  if (show) renderA11y();
  return show;
}
export function renderA11y() {
  if (!a11yPanel || a11yPanel.hidden) return;
  const issues = checkAccessibility();
  const groups = [['error', 'Errores'], ['warn', 'Advertencias'], ['tip', 'Sugerencias']];
  const body = h('div', { class: 'a11y-body' });
  if (!issues.length) body.append(h('p', { class: 'sp-empty' }, t('No se encontraron problemas de accesibilidad. ¡Las personas con discapacidad podrán leer este documento sin dificultad!')));
  for (const [lv, title] of groups) {
    const list = issues.filter((x) => x.level === lv); if (!list.length) continue;
    body.append(h('h4', { class: `a11y-h ${lv}` }, `${t(title)} (${list.length})`));
    list.forEach((it) => body.append(h('div', { class: `a11y-item ${lv}` },
      h('button', { class: 'a11y-go', onclick: () => { if (it.node) { it.node.scrollIntoView({ block: 'center' }); if (it.node.tagName === 'IMG') C.selectImage(it.node); else { const r = document.createRange(); r.selectNodeContents(it.node); getSelection().removeAllRanges(); getSelection().addRange(r); C.saveSelection(); } } } }, it.msg),
      it.fix ? h('button', { class: 'btn ghost', onclick: () => { it.fix(); setTimeout(renderA11y, 300); } }, t(it.kind === 'alt' ? 'Agregar descripción' : it.kind === 'table' ? 'Usar la primera fila como encabezado' : it.kind === 'title' ? 'Agregar título' : 'Corregir')) : null)));
  }
  a11yPanel.replaceChildren(
    h('div', { class: 'sp-head' }, h('b', {}, t('Accesibilidad')), h('div', { class: 'row' }, h('button', { class: 'rb sm', title: t('Volver a comprobar'), html: icon('recover', 16), onclick: renderA11y }), h('button', { class: 'rb sm', title: t('Cerrar'), html: icon('close', 16), onclick: () => toggleA11y(false) }))),
    h('p', { class: 'a11y-sum' }, issues.length ? tf('{0} errores, {1} advertencias y {2} sugerencias', issues.filter((x) => x.level === 'error').length, issues.filter((x) => x.level === 'warn').length, issues.filter((x) => x.level === 'tip').length) : ''),
    body);
}
void dropdown;
