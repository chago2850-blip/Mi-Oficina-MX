// Impresiona — fase 1 de PowerPoint: Fuente y Párrafo completos (superíndice, subíndice, resaltado,
// espaciado entre caracteres, mayúsculas y minúsculas, borrar formato, sombra de texto, justificar,
// interlineado, sangría, columnas, dirección y alineación del texto), WordArt, símbolos y ecuaciones.
// GPL-3.0
import temml from 'temml';
import { h, toast, modal, t, esc, dropdown, closeDropdown } from '../../shared/office.js';
import { PRESETS as FX_PRESETS, cssOf } from '../../escribiente/src/efectos.js';

let C = null; // { slide, commit, select, selObjs, center, uid, editingId, textCmd, tinOf, syncEditing, renderAll, styleObjs, theme }
export function init(ctx) { C = ctx; }

// ================================================================ selección dentro del texto en edición
let saved = null;
const inTin = (n) => !!(n?.nodeType === 1 ? n : n?.parentElement)?.closest?.('.tin[contenteditable="true"]');
// recuerda la selección del texto en edición (los menús desplegables se llevan el foco)
export function saveRange() {
  const s = getSelection();
  saved = s.rangeCount && inTin(s.getRangeAt(0).startContainer) ? s.getRangeAt(0).cloneRange() : saved;
}
function restoreRange() {
  // si la selección ya está dentro del texto en edición, se usa tal cual
  const cs = getSelection(); if (cs.rangeCount && inTin(cs.getRangeAt(0).startContainer) && document.activeElement?.closest?.('.tin[contenteditable="true"]')) return true;
  if (!saved) return false;
  const sc = saved.startContainer; const tin = (sc.nodeType === 1 ? sc : sc.parentElement)?.closest('.tin'); if (!tin?.isConnected) { saved = null; return false; }
  tin.focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(saved); return true;
}
const inEdit = () => !!C.editingId();
// envuelve la selección en un span con estilo (si está vacía, no hace nada)
function wrapSelection(css) {
  restoreRange();
  const s = getSelection(); if (!s.rangeCount || s.isCollapsed) return false;
  const r = s.getRangeAt(0); const sp = document.createElement('span'); Object.assign(sp.style, css);
  sp.append(r.extractContents()); r.insertNode(sp);
  // quita el mismo estilo de los tramos internos para no anidar valores viejos
  sp.querySelectorAll('span').forEach((x) => { for (const k of Object.keys(css)) x.style[k] = ''; if (!x.getAttribute('style')) x.replaceWith(...x.childNodes); });
  s.removeAllRanges(); const nr = document.createRange(); nr.selectNodeContents(sp); s.addRange(nr);
  C.syncEditing(); return true;
}

// ================================================================ Fuente
export function supSub(kind) {
  if (inEdit()) { restoreRange(); C.textCmd(kind === 'sup' ? 'superscript' : 'subscript'); return; }
  toast('Selecciona el texto que quieres convertir en superíndice o subíndice.');
}
export function highlight(color) {
  if (!inEdit()) { toast('Selecciona el texto que quieres resaltar.'); return; }
  restoreRange();
  C.textCmd('hiliteColor', color === 'transparent' ? 'transparent' : color);
}
export const SPACING = [['Muy estrecho', -3], ['Estrecho', -1.5], ['Normal', 0], ['Separado', 3], ['Muy separado', 6]];
export function setSpacing(pt) {
  if (inEdit() && wrapSelection({ letterSpacing: pt ? `${pt}pt` : '' })) return;
  C.styleObjs({ spacing: pt || undefined });
}
export const spacingMenu = () => SPACING.map(([l, v]) => ({ label: l, run: () => setSpacing(v) }));
const CASES = [['sentence', 'Tipo oración.'], ['lower', 'minúsculas'], ['upper', 'MAYÚSCULAS'], ['title', 'Poner En Mayúsculas Cada Palabra'], ['toggle', 'tIPO iNVERSO']];
export function caseOf(text, kind) {
  if (kind === 'lower') return text.toLocaleLowerCase('es');
  if (kind === 'upper') return text.toLocaleUpperCase('es');
  if (kind === 'title') return text.toLocaleLowerCase('es').replace(/(^|[\s(¿¡"«-])(\p{L})/gu, (m, a, b) => a + b.toLocaleUpperCase('es'));
  if (kind === 'toggle') return [...text].map((c) => (c === c.toLocaleUpperCase('es') ? c.toLocaleLowerCase('es') : c.toLocaleUpperCase('es'))).join('');
  // oración: mayúscula al empezar y después de . ! ?
  return text.toLocaleLowerCase('es').replace(/(^\s*|[.!?¿¡]\s+)(\p{L})/gu, (m, a, b) => a + b.toLocaleUpperCase('es'));
}
function mapTextNodes(html, fn) {
  const d = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
  const tw = document.createTreeWalker(d.body, NodeFilter.SHOW_TEXT); const nodes = []; while (tw.nextNode()) nodes.push(tw.currentNode);
  // «oración» necesita saber si un nodo empieza oración: se trata cada párrafo como un todo
  nodes.forEach((n) => { n.nodeValue = fn(n.nodeValue, n); });
  return d.body.innerHTML;
}
export function changeCase(kind) {
  if (inEdit()) {
    restoreRange();
    const s = getSelection(); if (!s.rangeCount || s.isCollapsed) { toast('Selecciona el texto.'); return; }
    const r = s.getRangeAt(0); const frag = r.cloneContents(); const tmp = document.createElement('div'); tmp.append(frag);
    const out = mapTextNodes(tmp.innerHTML, (v) => caseOf(v, kind));
    document.execCommand('insertHTML', false, out); C.syncEditing(); return;
  }
  const objs = C.selObjs().filter((o) => o.html || o.type === 'table');
  if (!objs.length) { toast('Selecciona un cuadro de texto.'); return; }
  C.commit('Mayúsculas y minúsculas', () => objs.forEach((o) => {
    if (o.html) { let first = true; o.html = mapTextNodes(o.html, (v) => { const r = kind === 'sentence' && !first ? caseOf(`x. ${v}`, kind).slice(3) : caseOf(v, kind); first = false; return r; }); }
    if (o.type === 'table') o.rows.forEach((row) => row.forEach((c) => { c.text = caseOf(c.text || '', kind); }));
  }));
}
export const caseMenu = () => CASES.map(([k, l]) => ({ label: l, run: () => changeCase(k) }));
export function clearFormat() {
  if (inEdit()) { restoreRange(); C.textCmd('removeFormat'); C.textCmd('unlink'); return; }
  const objs = C.selObjs().filter((o) => o.html || o.style);
  if (!objs.length) { toast('Selecciona un cuadro de texto.'); return; }
  C.commit('Borrar formato', () => objs.forEach((o) => {
    if (o.html) {
      const d = new DOMParser().parseFromString(`<body>${o.html}</body>`, 'text/html');
      d.body.querySelectorAll('[style]').forEach((x) => x.removeAttribute('style'));
      d.body.querySelectorAll('b,strong,i,em,u,s,strike,font,span,sup,sub,mark').forEach((x) => x.replaceWith(...x.childNodes));
      o.html = d.body.innerHTML;
    }
    if (o.style) for (const k of ['font', 'size', 'color', 'bold', 'italic', 'spacing', 'tshadow', 'fx']) delete o.style[k];
  }));
}
export function toggleTextShadow() {
  if (inEdit()) { wrapSelection({ textShadow: '2px 2px 3px rgba(0,0,0,0.45)' }); return; }
  const objs = C.selObjs(); if (!objs.length) { toast('Selecciona un cuadro de texto.'); return; }
  const on = !objs[0].style?.tshadow;
  C.styleObjs({ tshadow: on || undefined });
}

// ================================================================ Párrafo
export const LINE_SPACING = [[1, 1.2], [1.15, 1.38], [1.5, 1.8], [2, 2.4], [2.5, 3], [3, 3.6]];
export const lineSpacingMenu = (more) => [...LINE_SPACING.map(([l, v]) => ({ label: String(l).replace('.', ','), run: () => C.styleObjs({ lineH: Math.abs(v - 1.2) < 0.001 ? undefined : v }) })), '-', { label: 'Opciones de interlineado…', run: more }];
export const columnsMenu = (more) => [[1, 'Una columna'], [2, 'Dos columnas'], [3, 'Tres columnas']].map(([n, l]) => ({ label: l, icon: 'columns', run: () => C.styleObjs({ cols: n > 1 ? n : undefined }) })).concat(['-', { label: 'Más columnas…', run: more }]);
export const DIRECTIONS = [['horz', 'Horizontal'], ['vert', 'Girar todo el texto 90°'], ['vert270', 'Girar todo el texto 270°'], ['stacked', 'Apilado']];
export const directionMenu = () => DIRECTIONS.map(([k, l]) => ({ label: l, run: () => C.styleObjs({ vert: k === 'horz' ? undefined : k }) }));
export const valignMenu = () => [['top', 'Superior', 'vaTop'], ['middle', 'En el medio', 'vaMiddle'], ['bottom', 'Inferior', 'vaBottom']].map(([k, l, ic]) => ({ label: l, icon: ic, run: () => C.styleObjs({ valign: k }) }));
export function indent(more) {
  if (inEdit()) { restoreRange(); C.textCmd(more ? 'indent' : 'outdent'); return; }
  toast('Coloca el cursor en el párrafo o la viñeta.');
}

// estilos de texto que esta fase agrega a cada objeto
export function decorateText(o, box) {
  const st = o.style || {}; const txt = box.querySelector('.otxt'); if (!txt) return;
  if (st.spacing) txt.style.letterSpacing = `${st.spacing}pt`;
  if (st.tshadow) txt.style.textShadow = '2px 2px 3px rgba(0,0,0,0.45)';
  if (st.align === 'justify') txt.style.textAlign = 'justify';
  if (st.vert) { txt.classList.add(`vt-${st.vert}`); }
  if (st.fx) { const css = cssOf(st.fx); const tin = txt.querySelector('.tin'); if (tin) { tin.classList.add('wordart'); for (const [k, v] of Object.entries(css)) if (v) tin.style[k] = v; } }
}

// ================================================================ WordArt
export const WORDART = FX_PRESETS;
export function wordArtMenu() {
  const g = h('div', { class: 'wa-gal' });
  WORDART.forEach((p, i) => {
    const css = cssOf(p.fx); const sample = h('span', { class: 'wa-sample' }, 'A'); for (const [k, v] of Object.entries(css)) if (v) sample.style[k] = v;
    g.append(h('button', { class: 'wa-item', title: t(p.name), onclick: () => { closeDropdown(); insertWordArt(i); } }, sample));
  });
  return g;
}
export function insertWordArt(i = 0, text) {
  const p = WORDART[i] || WORDART[0];
  const o = { id: C.uid(), type: 'text', ...C.center(620, 120), rot: 0, html: esc(text || t('Escribe aquí tu texto')), style: { size: 54, bold: true, align: 'center', valign: 'middle', fx: JSON.parse(JSON.stringify(p.fx)) } };
  C.commit('WordArt', () => C.slide().objects.push(o)); C.select([o.id]);
  return o;
}
export function applyWordArt(i) {
  const objs = C.selObjs().filter((o) => o.type === 'text' || o.type === 'shape'); if (!objs.length) { toast('Selecciona un cuadro de texto.'); return; }
  C.styleObjs({ fx: i < 0 ? undefined : JSON.parse(JSON.stringify(WORDART[i].fx)) });
}
export const wordArtStyleMenu = () => [...WORDART.map((p, i) => ({ label: p.name, run: () => applyWordArt(i) })), '-', { label: 'Quitar WordArt', run: () => applyWordArt(-1) }];
// opciones de PptxGenJS para el texto con efectos
export function pptxTextFx(st) {
  const fx = st.fx; const out = {};
  if (st.spacing) out.charSpacing = st.spacing;
  if (st.vert) out.vert = st.vert === 'stacked' ? 'wordArtVert' : st.vert;
  if (st.align === 'justify') out.align = 'justify';
  if (st.tshadow && !fx?.shadow) out.shadow = { type: 'outer', color: '000000', blur: 2, offset: 2, angle: 45, opacity: 0.45 };
  if (!fx) return out;
  const hex = (c) => { const m = /#([0-9a-f]{6})/i.exec(c || ''); if (m) return m[1].toUpperCase(); const r = /rgba?\(\s*(\d+)[ ,]+(\d+)[ ,]+(\d+)/i.exec(c || ''); return r ? [r[1], r[2], r[3]].map((n) => Number(n).toString(16).padStart(2, '0')).join('').toUpperCase() : '000000'; };
  if (fx.grad) out.color = hex(fx.grad[0]); else if (fx.color) out.color = hex(fx.color);
  if (fx.outline) out.outline = { size: fx.outline.w, color: hex(fx.outline.color) };
  if (fx.glow) out.glow = { size: fx.glow.r * 0.75, opacity: 0.6, color: hex(fx.glow.color) };
  if (fx.shadow) out.shadow = { type: 'outer', color: hex(fx.shadow.color), blur: Math.round(fx.shadow.blur * 0.75), offset: Math.max(1, Math.round(Math.hypot(fx.shadow.dx, fx.shadow.dy) * 0.75)), angle: 45, opacity: 0.45 };
  return out;
}

// ================================================================ símbolos
export const SYMBOLS = [
  ['Comunes', '© ® ™ ° ± × ÷ ≠ ≤ ≥ ≈ ∞ √ π µ § ¶ † • … – — « » ¿ ¡ ½ ¼ ¾ ² ³ ‰ №'],
  ['Monedas', '$ € £ ¥ ¢ ₿ ₩ ₹ ₽ ₱ ₡ ₲'],
  ['Flechas', '← → ↑ ↓ ↔ ↕ ⇐ ⇒ ⇑ ⇓ ⇔ ↗ ↘ ↙ ↖ ➜ ➔'],
  ['Matemáticas', '∑ ∏ ∫ ∂ ∆ ∇ ∈ ∉ ⊂ ⊃ ∪ ∩ ∧ ∨ ¬ ∀ ∃ ∅ ≡ ∝ ∠ ⊥ ∥ ∴ ∵'],
  ['Griego', 'α β γ δ ε ζ η θ λ μ ν ξ ρ σ τ φ χ ψ ω Γ Δ Θ Λ Ξ Σ Φ Ψ Ω'],
  ['Viñetas y formas', '✓ ✗ ✔ ✘ ★ ☆ ● ○ ■ □ ◆ ◇ ▲ △ ▶ ◀ ♥ ♦ ♣ ♠ ☎ ✉ ☀ ☁ ☂ ♪ ♫ ⚑'],
];
export function symbolMenu() {
  saveRange();
  const wrap = h('div', { class: 'sym-menu' });
  for (const [cat, list] of SYMBOLS) {
    wrap.append(h('div', { class: 'sym-cat' }, t(cat)));
    const box = h('div', { class: 'sym-grid' });
    list.split(' ').forEach((s) => box.append(h('button', { class: 'sym', title: `U+${s.codePointAt(0).toString(16).toUpperCase().padStart(4, '0')}`, onmousedown: (e) => e.preventDefault(), onclick: () => { closeDropdown(); insertSymbol(s); } }, s)));
    wrap.append(box);
  }
  return wrap;
}
export function insertSymbol(s) {
  if (inEdit() && restoreRange()) { document.execCommand('insertText', false, s); C.syncEditing(); saveRange(); return; }
  if (inEdit()) { const tin = C.tinOf(); if (tin) { tin.focus(); document.execCommand('insertText', false, s); C.syncEditing(); return; } }
  // sin texto en edición: un cuadro de texto nuevo con el símbolo
  const o = { id: C.uid(), type: 'text', ...C.center(120, 80), rot: 0, html: esc(s), style: { size: 40, align: 'center' } };
  C.commit('Símbolo', () => C.slide().objects.push(o)); C.select([o.id]);
}

// ================================================================ ecuaciones
const EQ_SAMPLES = [
  ['Fracción', '\\frac{a}{b}'], ['Potencia', 'x^{2}'], ['Subíndice', 'x_{i}'], ['Raíz', '\\sqrt{x}'], ['Suma', '\\sum_{i=1}^{n} i'],
  ['Integral', '\\int_{a}^{b} f(x)\\,dx'], ['Fórmula general', 'x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}'], ['Pitágoras', 'a^2 + b^2 = c^2'],
  ['Área del círculo', 'A = \\pi r^2'], ['Binomio', '(a+b)^2 = a^2 + 2ab + b^2'], ['Matriz', '\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}'], ['Límite', '\\lim_{x \\to \\infty} \\frac{1}{x} = 0'],
];
export function renderTex(tex) { try { return temml.renderToString(tex, { throwOnError: true, displayMode: true }); } catch { return null; } }
async function equationDialog(tex = '') {
  const ta = h('textarea', { rows: 3, class: 'eq-src', spellcheck: 'false', placeholder: 'x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}' }, tex);
  const prev = h('div', { class: 'eq-preview' }); const err = h('div', { class: 'eq-err' });
  const upd = () => { const m = renderTex(ta.value.trim()); prev.innerHTML = m || ''; err.textContent = ta.value.trim() && !m ? t('La ecuación tiene un error de escritura.') : ''; };
  ta.addEventListener('input', upd);
  const chips = h('div', { class: 'eq-chips' }, ...EQ_SAMPLES.map(([n, s]) => h('button', { class: 'btn ghost', type: 'button', title: s, onclick: () => { const a = ta.selectionStart; ta.value = ta.value.slice(0, a) + s + ta.value.slice(ta.selectionEnd); ta.focus(); upd(); } }, t(n))));
  const body = h('div', { class: 'eq-dialog' }, h('p', { class: 'muted' }, t('Escribe la ecuación con notación LaTeX o elige un modelo.')), chips, ta, err, h('div', { class: 'muted small' }, t('Vista previa')), prev);
  upd();
  return modal({ title: t(tex ? 'Editar ecuación' : 'Insertar ecuación'), body, width: '620px', buttons: [{ label: 'Cancelar', value: null }, { label: tex ? 'Aplicar' : 'Insertar', primary: true, value: () => ta.value.trim() }] });
}
// imagen PNG de la ecuación (para PowerPoint y otros programas): MathML dentro de un SVG
export async function equationPng(tex, { size = 32, color = '#000000' } = {}) {
  const mml = renderTex(tex); if (!mml) return null;
  const probe = h('div', { style: { position: 'fixed', left: '-9999px', top: '0', fontSize: `${size}pt`, color, display: 'inline-block', padding: '4px', fontFamily: 'Latin Modern Math, STIX Two Math, Cambria Math, serif' }, html: mml });
  document.body.append(probe);
  const w = Math.ceil(probe.offsetWidth) + 2; const hh = Math.ceil(probe.offsetHeight) + 2;
  const xml = new XMLSerializer().serializeToString(probe.firstElementChild);
  probe.remove();
  const k = 2;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w * k}" height="${hh * k}"><foreignObject width="${w}" height="${hh}" transform="scale(${k})"><div xmlns="http://www.w3.org/1999/xhtml" style="font-size:${size}pt;color:${color};padding:4px;display:inline-block;font-family:Latin Modern Math, STIX Two Math, Cambria Math, serif">${xml}</div></foreignObject></svg>`;
  try {
    const img = new Image(); img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`; await img.decode();
    const cv = document.createElement('canvas'); cv.width = w * k; cv.height = hh * k; cv.getContext('2d').drawImage(img, 0, 0);
    return { src: cv.toDataURL('image/png'), w, h: hh };
  } catch { return null; }
}
export async function insertEquation(texArg) {
  const tex = texArg ?? await equationDialog(); if (!tex) return null;
  if (!renderTex(tex)) { toast('La ecuación tiene un error de escritura.', { error: true }); return null; }
  const color = C.theme().text; const png = await equationPng(tex, { size: 28, color });
  const w = Math.max(80, Math.round((png?.w || 300))); const hh = Math.max(40, Math.round(png?.h || 80));
  const o = { id: C.uid(), type: 'equation', tex, src: png?.src || '', ...C.center(w, hh), rot: 0, style: { size: 28 } };
  C.commit('Ecuación', () => C.slide().objects.push(o)); C.select([o.id]);
  return o;
}
export async function editEquation(o) {
  const tex = await equationDialog(o.tex || ''); if (tex == null) return;
  if (!tex) return;
  if (!renderTex(tex)) { toast('La ecuación tiene un error de escritura.', { error: true }); return; }
  const png = await equationPng(tex, { size: o.style?.size || 28, color: o.style?.color || C.theme().text });
  C.commit('Editar ecuación', () => { const x = C.slide().objects.find((y) => y.id === o.id); if (!x) return; x.tex = tex; if (png) { x.src = png.src; const r = png.h / png.w; x.h = Math.round(x.w * r); } });
}
// dibuja la ecuación dentro de la diapositiva
export function equationBox(o, box, th) {
  const st = o.style || {}; const m = renderTex(o.tex || '');
  const inner = h('div', { class: 'eq-box', style: { color: st.color || th.text, fontSize: `${st.size || 28}pt` }, html: m || esc(o.tex || '') });
  box.append(inner);
  // la ecuación se escala para llenar su caja, como una imagen
  requestAnimationFrame(() => { if (!inner.isConnected) return; const k = Math.min(o.w / Math.max(1, inner.scrollWidth), o.h / Math.max(1, inner.scrollHeight)); inner.style.transform = `scale(${Math.max(0.1, Math.min(k, 6))})`; });
}
export function menuAt(anchor, items) { dropdown(anchor, items); }
