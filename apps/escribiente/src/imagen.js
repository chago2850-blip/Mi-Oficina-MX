// Escribiente — Formato de imagen como en Word: ajuste del texto (en línea, cuadrado, estrecho, arriba y
// abajo, detrás y delante del texto), mover arrastrando, girar y voltear, recortar (también a una
// proporción), correcciones (brillo y contraste), color (escala de grises, sepia, decolorar),
// transparencia, estilos de imagen (marcos, sombra, esquinas redondeadas, óvalo), borde, texto
// alternativo, cambiar y restablecer imagen. Todo vive en atributos data-* de la <img> y se guarda en
// .docx como imagen flotante real (anclaje, ajuste, giro, volteo y contorno) y en .odt. GPL-3.0
import { h, toast, form, modal, t, tf, esc } from '../../shared/office.js';

let C = null; // { editor, shell, schedulePaginate, selImg(), selectImage, positionImgBox, contentWidth(), zoom() }
export function init(ctx) { C = ctx; bindDrag(); }

export const WRAPS = [
  ['inline', 'En línea con el texto'], ['square', 'Cuadrado'], ['tight', 'Estrecho'],
  ['topbottom', 'Arriba y abajo'], ['behind', 'Detrás del texto'], ['front', 'Delante del texto'],
];
export const PIC_STYLES = [
  ['none', 'Sin estilo', {}],
  ['thin', 'Marco fino gris', { bw: 1, bc: '#8A8FA0' }],
  ['white', 'Marco blanco con sombra', { bw: 7, bc: '#FFFFFF', shadow: 1 }],
  ['black', 'Marco negro grueso', { bw: 7, bc: '#1D2030' }],
  ['shadow', 'Sombra suave', { shadow: 1 }],
  ['rounded', 'Rectángulo redondeado', { radius: 16 }],
  ['roundshadow', 'Redondeado con sombra', { radius: 16, shadow: 1 }],
  ['oval', 'Óvalo', { radius: '50%' }],
  ['polaroid', 'Instantánea', { bw: 10, bc: '#FFFFFF', shadow: 1, radius: 2 }],
];
const DATA_KEYS = ['wrap', 'pos', 'dx', 'dy', 'rot', 'flip', 'bright', 'contrast', 'color', 'alpha', 'bw', 'bc', 'radius', 'shadow', 'dist'];

// ---------------------------------------------------------------- estilo CSS a partir de los datos
// d: objeto con las claves de DATA_KEYS (texto); w,h: tamaño en px. Puro: lo usan también los lectores.
export function imgCss(d, w, hgt) {
  const css = [];
  const wrap = d.wrap || 'inline';
  const pos = d.pos || 'left';
  const dist = d.dist != null && d.dist !== '' ? Number(d.dist) : 9; // distancia al texto en pt
  if (wrap === 'square' || wrap === 'tight') {
    if (pos === 'right') css.push('float:right', `margin:0 0 ${Math.round(dist * 0.67)}pt ${dist}pt`);
    else css.push('float:left', `margin:0 ${dist}pt ${Math.round(dist * 0.67)}pt 0`);
  } else if (wrap === 'topbottom') {
    css.push('display:block', pos === 'center' ? 'margin:6pt auto' : pos === 'right' ? 'margin:6pt 0 6pt auto' : 'margin:6pt auto 6pt 0');
  } else if (wrap === 'behind' || wrap === 'front') {
    const W = Number(w) || 0, H = Number(hgt) || 0;
    css.push(pos === 'right' ? 'float:right' : 'float:left', pos === 'right' ? `margin:0 0 -${H}px -${W}px` : `margin:0 -${W}px -${H}px 0`, 'position:relative', `left:${Number(d.dx) || 0}px`, `top:${Number(d.dy) || 0}px`, `z-index:${wrap === 'behind' ? -1 : 3}`);
  }
  const tr = [];
  if (Number(d.rot)) tr.push(`rotate(${Number(d.rot)}deg)`);
  if (/h/.test(d.flip || '')) tr.push('scaleX(-1)');
  if (/v/.test(d.flip || '')) tr.push('scaleY(-1)');
  if (tr.length) css.push(`transform:${tr.join(' ')}`);
  const f = filterOf(d);
  if (f) css.push(`filter:${f}`);
  if (Number(d.alpha)) css.push(`opacity:${(1 - Number(d.alpha) / 100).toFixed(2)}`);
  if (Number(d.bw)) css.push(`border:${Number(d.bw)}px solid ${d.bc || '#000000'}`, 'box-sizing:border-box');
  if (d.radius) css.push(`border-radius:${/%$/.test(String(d.radius)) ? d.radius : `${Number(d.radius)}px`}`);
  if (Number(d.shadow)) css.push('box-shadow:3px 4px 9px rgba(0,0,0,.38)');
  return css.join(';');
}
export function filterOf(d) {
  const f = [];
  const b = Number(d.bright) || 0, c = Number(d.contrast) || 0;
  if (d.color === 'gray') f.push('grayscale(1)');
  if (d.color === 'sepia') f.push('sepia(1)');
  if (d.color === 'washout') f.push('brightness(1.45)', 'contrast(0.45)');
  if (b) f.push(`brightness(${(1 + b / 100).toFixed(2)})`);
  if (c) f.push(`contrast(${(1 + c / 100).toFixed(2)})`);
  return f.join(' ');
}
export function dataOf(img) { const d = {}; for (const k of DATA_KEYS) { const v = img.getAttribute(`data-${k}`); if (v != null && v !== '') d[k] = v; } return d; }
export function hasFormat(img) { return DATA_KEYS.some((k) => img.hasAttribute(`data-${k}`)); }
// atributos data-* + style listos para una etiqueta <img> en HTML (para los lectores de .docx y .odt)
export function attrsFor(d, w, hgt) {
  const keep = Object.entries(d).filter(([k, v]) => DATA_KEYS.includes(k) && v != null && v !== '' && !(k === 'wrap' && v === 'inline'));
  const css = imgCss(d, w, hgt);
  return keep.map(([k, v]) => ` data-${k}="${esc(String(v))}"`).join('') + (css ? ` style="${esc(css)}"` : '');
}
export function apply(img) {
  if (!img) return;
  const d = dataOf(img);
  const css = imgCss(d, img.width || img.offsetWidth, img.height || img.offsetHeight);
  if (css) img.setAttribute('style', css); else img.removeAttribute('style');
}
function set(img, vals) {
  for (const [k, v] of Object.entries(vals)) { if (v == null || v === '' || v === 0 || v === '0' || (k === 'wrap' && v === 'inline')) img.removeAttribute(`data-${k}`); else img.setAttribute(`data-${k}`, String(v)); }
  apply(img);
  changed();
}
function changed() { C.shell.markDirty(); C.schedulePaginate(); setTimeout(() => C.positionImgBox(), 30); }
const sel = () => { const i = C.selImg(); if (!i) toast('Selecciona primero una imagen.'); return i; };

// ---------------------------------------------------------------- órdenes de la cinta
export function wrapMenu() {
  const i = C.selImg(); const cur = i?.dataset.wrap || 'inline';
  return [...WRAPS.map(([k, l]) => ({ label: `${cur === k ? '✓ ' : ''}${t(l)}`, run: () => setWrap(k) })), '-', { label: 'Más opciones de diseño…', run: layoutDialog }];
}
export function setWrap(k) {
  const i = sel(); if (!i) return;
  const vals = { wrap: k };
  if (k === 'inline') Object.assign(vals, { dx: '', dy: '', pos: '' });
  if (k !== 'behind' && k !== 'front') Object.assign(vals, { dx: '', dy: '' });
  if (k === 'topbottom' && !i.dataset.pos) vals.pos = 'center';
  set(i, vals);
}
export function setPos(p) {
  const i = sel(); if (!i) return;
  const w = i.dataset.wrap || 'inline';
  if (w === 'inline') { const b = i.closest('p,div,li,td') || i.parentElement; b.style.textAlign = p; changed(); return; }
  if ((w === 'square' || w === 'tight') && p === 'center') { set(i, { wrap: 'topbottom', pos: 'center' }); return; }
  set(i, { pos: p, dx: '', dy: '' });
}
export function rotateMenu() {
  return [
    { label: 'Girar 90° a la derecha', run: () => rotate(90) }, { label: 'Girar 90° a la izquierda', run: () => rotate(-90) },
    { label: 'Voltear verticalmente', run: () => flip('v') }, { label: 'Voltear horizontalmente', run: () => flip('h') },
    '-', { label: 'Más opciones de giro…', run: layoutDialog },
  ];
}
export function rotate(deg) { const i = sel(); if (!i) return; let r = ((Number(i.dataset.rot) || 0) + deg) % 360; if (r < 0) r += 360; set(i, { rot: r }); }
export function flip(axis) { const i = sel(); if (!i) return; let f = i.dataset.flip || ''; f = f.includes(axis) ? f.replace(axis, '') : f + axis; set(i, { flip: f }); }
export function correctionsMenu() {
  const opts = [];
  for (const b of [-40, -20, 0, 20, 40]) for (const c of [-40, 0, 40]) opts.push({ label: tf('Brillo: {0} %  Contraste: {1} %', b > 0 ? `+${b}` : b, c > 0 ? `+${c}` : c), run: () => { const i = sel(); if (i) set(i, { bright: b, contrast: c }); } });
  return [...opts, '-', { label: 'Opciones de correcciones de imagen…', run: correctionsDialog }];
}
export async function correctionsDialog() {
  const i = sel(); if (!i) return;
  const v = await form('Correcciones de imagen', [
    { name: 'bright', label: 'Brillo (%)', type: 'number', min: -100, max: 100, step: 5, value: Number(i.dataset.bright) || 0 },
    { name: 'contrast', label: 'Contraste (%)', type: 'number', min: -100, max: 100, step: 5, value: Number(i.dataset.contrast) || 0 },
    { name: 'alpha', label: 'Transparencia (%)', type: 'number', min: 0, max: 100, step: 5, value: Number(i.dataset.alpha) || 0 },
  ]);
  if (v) set(i, { bright: clamp(v.bright, -100, 100), contrast: clamp(v.contrast, -100, 100), alpha: clamp(v.alpha, 0, 100) });
}
const clamp = (x, a, b) => Math.max(a, Math.min(b, Number(x) || 0));
export function colorMenu() {
  return [['', 'Color original'], ['gray', 'Escala de grises'], ['sepia', 'Sepia'], ['washout', 'Decolorar']].map(([k, l]) => ({ label: l, run: () => { const i = sel(); if (i) set(i, { color: k }); } }));
}
export function alphaMenu() {
  return [0, 15, 30, 50, 65, 80].map((a) => ({ label: a ? tf('Transparencia: {0} %', a) : 'Sin transparencia', run: () => { const i = sel(); if (i) set(i, { alpha: a }); } }));
}
export function styleMenu() {
  return PIC_STYLES.map(([k, l, s]) => ({ label: l, run: () => { const i = sel(); if (i) set(i, { bw: '', bc: '', radius: '', shadow: '', ...s }); } }));
}
export function borderMenu() {
  const colors = [['#1D2030', 'Negro'], ['#FFFFFF', 'Blanco'], ['#8A8FA0', 'Gris'], ['#3D30B5', 'Morado'], ['#1565C0', 'Azul'], ['#C62828', 'Rojo'], ['#2E7D32', 'Verde'], ['#F9A825', 'Amarillo']];
  return [
    ...colors.map(([c, l]) => ({ label: tf('Color: {0}', t(l)), run: () => { const i = sel(); if (i) set(i, { bc: c, bw: Number(i.dataset.bw) || 2 }); } })),
    '-', ...[1, 2, 4, 7].map((w) => ({ label: tf('Grosor: {0} px', w), run: () => { const i = sel(); if (i) set(i, { bw: w, bc: i.dataset.bc || '#1D2030' }); } })),
    '-', { label: 'Sin borde', run: () => { const i = sel(); if (i) set(i, { bw: '', bc: '' }); } },
  ];
}
export function effectsMenu() {
  return [
    { label: 'Sombra', run: () => { const i = sel(); if (i) set(i, { shadow: i.dataset.shadow ? '' : 1 }); } },
    { label: 'Esquinas redondeadas', run: () => { const i = sel(); if (i) set(i, { radius: i.dataset.radius ? '' : 16 }); } },
    { label: 'Óvalo', run: () => { const i = sel(); if (i) set(i, { radius: i.dataset.radius === '50%' ? '' : '50%' }); } },
    '-', { label: 'Quitar efectos', run: () => { const i = sel(); if (i) set(i, { shadow: '', radius: '' }); } },
  ];
}

// ---------------------------------------------------------------- texto alternativo
export async function altTextDialog() {
  const i = sel(); if (!i) return;
  const deco = i.getAttribute('role') === 'presentation';
  const v = await form('Texto alternativo', [
    { type: 'note', label: '¿Cómo describirías esta imagen a alguien que no puede verla? Lo leen los lectores de pantalla y se guarda en el documento.' },
    { name: 'alt', label: 'Descripción', type: 'textarea', rows: 4, value: i.getAttribute('alt') || '' },
    { name: 'title', label: 'Título (opcional)', value: i.getAttribute('title') || '' },
    { name: 'deco', label: 'Marcar como decorativa (no necesita descripción)', type: 'checkbox', value: deco },
  ]);
  if (!v) return;
  if (v.deco) { i.setAttribute('role', 'presentation'); i.setAttribute('alt', ''); } else { i.removeAttribute('role'); i.setAttribute('alt', v.alt.trim()); }
  if (v.title.trim()) i.setAttribute('title', v.title.trim()); else i.removeAttribute('title');
  C.shell.markDirty();
  toast('Texto alternativo guardado');
}

// ---------------------------------------------------------------- diseño avanzado (tamaño, posición, giro)
export async function layoutDialog() {
  const i = sel(); if (!i) return;
  const d = dataOf(i);
  const v = await form('Diseño de la imagen', [
    { name: 'wrap', label: 'Ajuste del texto', type: 'select', value: d.wrap || 'inline', options: WRAPS.map(([k, l]) => [k, t(l)]) },
    { name: 'pos', label: 'Posición horizontal', type: 'select', value: d.pos || 'left', options: [['left', t('Izquierda')], ['center', t('Centro')], ['right', t('Derecha')]] },
    { name: 'dx', label: 'Desplazamiento horizontal (cm)', type: 'number', step: 0.1, value: ((Number(d.dx) || 0) / 37.7953).toFixed(2) },
    { name: 'dy', label: 'Desplazamiento vertical (cm)', type: 'number', step: 0.1, value: ((Number(d.dy) || 0) / 37.7953).toFixed(2) },
    { name: 'dist', label: 'Distancia al texto (pt)', type: 'number', min: 0, max: 72, value: d.dist != null ? Number(d.dist) : 9 },
    { name: 'w', label: 'Ancho (cm)', type: 'number', step: 0.1, min: 0.3, value: (i.width / 37.7953).toFixed(2) },
    { name: 'h', label: 'Alto (cm)', type: 'number', step: 0.1, min: 0.3, value: ((i.height || i.offsetHeight) / 37.7953).toFixed(2) },
    { name: 'lock', label: 'Bloquear relación de aspecto', type: 'checkbox', value: true },
    { name: 'rot', label: 'Giro (grados)', type: 'number', min: -360, max: 360, value: Number(d.rot) || 0 },
    { name: 'fh', label: 'Voltear horizontalmente', type: 'checkbox', value: /h/.test(d.flip || '') },
    { name: 'fv', label: 'Voltear verticalmente', type: 'checkbox', value: /v/.test(d.flip || '') },
  ]);
  if (!v) return;
  const max = C.contentWidth();
  const w0 = i.width, h0 = i.height || i.offsetHeight;
  let nw = Math.round(Number(v.w) * 37.7953), nh = Math.round(Number(v.h) * 37.7953);
  if (v.lock) { if (Math.abs(nw - w0) >= 1) nh = Math.round(nw * (h0 / (w0 || 1))); else if (Math.abs(nh - h0) >= 1) nw = Math.round(nh * (w0 / (h0 || 1))); }
  nw = Math.max(12, Math.min(max, nw)); nh = Math.max(12, nh);
  i.width = nw; if (v.lock) i.removeAttribute('height'); else i.height = nh;
  const free = v.wrap === 'behind' || v.wrap === 'front';
  let rot = Number(v.rot) % 360; if (rot < 0) rot += 360;
  set(i, { wrap: v.wrap, pos: v.wrap === 'inline' ? '' : v.pos, dx: free ? Math.round(Number(v.dx) * 37.7953) : '', dy: free ? Math.round(Number(v.dy) * 37.7953) : '', dist: Number(v.dist) === 9 ? '' : clamp(v.dist, 0, 72), rot, flip: `${v.fh ? 'h' : ''}${v.fv ? 'v' : ''}` });
}

// ---------------------------------------------------------------- recortar (se hornea en la imagen; el original se conserva para restablecer)
export function cropMenu() {
  return [{ label: 'Recortar…', run: cropDialog }, '-', ...[['1:1', 1], ['4:3', 4 / 3], ['3:2', 3 / 2], ['16:9', 16 / 9], ['3:4', 3 / 4], ['2:3', 2 / 3]].map(([l, r]) => ({ label: tf('Relación de aspecto {0}', l), run: () => cropAspect(r) }))];
}
export async function cropDialog() {
  const i = sel(); if (!i) return;
  const v = await form('Recortar imagen', [
    { type: 'note', label: 'Porcentaje de la imagen que se quita de cada lado. «Restablecer imagen» recupera la imagen completa.' },
    { name: 'l', label: 'Izquierda (%)', type: 'number', min: 0, max: 95, value: 0 },
    { name: 't', label: 'Arriba (%)', type: 'number', min: 0, max: 95, value: 0 },
    { name: 'r', label: 'Derecha (%)', type: 'number', min: 0, max: 95, value: 0 },
    { name: 'b', label: 'Abajo (%)', type: 'number', min: 0, max: 95, value: 0 },
  ], 'Recortar');
  if (!v) return;
  const L = clamp(v.l, 0, 95) / 100, T = clamp(v.t, 0, 95) / 100, R = clamp(v.r, 0, 95) / 100, B = clamp(v.b, 0, 95) / 100;
  if (L + R >= 0.98 || T + B >= 0.98) { toast('El recorte deja la imagen vacía.', { error: true }); return; }
  await crop(i, L, T, R, B);
}
export async function cropAspect(ratio) {
  const i = sel(); if (!i) return;
  const nw = i.naturalWidth, nh = i.naturalHeight; if (!nw || !nh) return;
  const cur = nw / nh;
  if (Math.abs(cur - ratio) < 0.01) return;
  if (cur > ratio) { const keep = (nh * ratio) / nw; await crop(i, (1 - keep) / 2, 0, (1 - keep) / 2, 0); } else { const keep = (nw / ratio) / nh; await crop(i, 0, (1 - keep) / 2, 0, (1 - keep) / 2); }
}
export async function crop(img, L, T, R, B) {
  if (!img.complete) await img.decode().catch(() => {});
  const nw = img.naturalWidth, nh = img.naturalHeight;
  const sx = Math.round(nw * L), sy = Math.round(nh * T), sw = Math.max(1, Math.round(nw * (1 - L - R))), sh = Math.max(1, Math.round(nh * (1 - T - B)));
  const cv = document.createElement('canvas'); cv.width = sw; cv.height = sh;
  cv.getContext('2d').drawImage(img, sx, sy, sw, sh, 0, 0, sw, sh);
  const jpeg = /^data:image\/jpe?g/i.test(img.getAttribute('src') || '');
  const dispW = Math.max(12, Math.round((img.width || nw) * (sw / nw)));
  if (!img.dataset.orig) img.dataset.orig = img.getAttribute('src');
  img.src = cv.toDataURL(jpeg ? 'image/jpeg' : 'image/png', 0.92);
  await img.decode().catch(() => {});
  img.width = dispW; img.removeAttribute('height');
  apply(img); changed();
  toast('Imagen recortada');
}

// ---------------------------------------------------------------- cambiar y restablecer
export function changePicture() {
  const i = sel(); if (!i) return;
  const inp = h('input', { type: 'file', accept: 'image/*' });
  inp.addEventListener('change', () => {
    const f = inp.files[0]; if (!f) return;
    const rd = new FileReader();
    rd.onload = async () => { const w = i.width; i.src = rd.result; delete i.dataset.orig; await i.decode().catch(() => {}); i.width = w; i.removeAttribute('height'); apply(i); changed(); toast('Imagen cambiada'); };
    rd.readAsDataURL(f);
  });
  inp.click();
}
export async function resetPicture(sizeToo = false) {
  const i = sel(); if (!i) return;
  for (const k of DATA_KEYS) if (!['wrap', 'pos', 'dx', 'dy', 'dist'].includes(k) || sizeToo) i.removeAttribute(`data-${k}`);
  if (i.dataset.orig) { i.src = i.dataset.orig; delete i.dataset.orig; await i.decode().catch(() => {}); }
  if (sizeToo) i.width = Math.min(i.naturalWidth || i.width, C.contentWidth());
  i.removeAttribute('height');
  apply(i); changed();
}

// ---------------------------------------------------------------- mover arrastrando
function bindDrag() {
  const ed = C.editor;
  // las imágenes detrás del texto quedan bajo los párrafos: se eligen si el clic no cae sobre letras
  ed.addEventListener('mousedown', (e) => {
    if (e.button !== 0 || e.target.tagName === 'IMG') return;
    const behind = document.elementsFromPoint(e.clientX, e.clientY).find((x) => x.tagName === 'IMG' && x.dataset.wrap === 'behind' && ed.contains(x));
    if (behind && !overText(e.clientX, e.clientY)) { e.preventDefault(); C.selectImage(behind); startMove(e, behind); }
  }, true);
  ed.addEventListener('mousedown', (e) => {
    if (e.button !== 0 || e.target.tagName !== 'IMG' || e.target !== C.selImg()) return;
    startMove(e, e.target);
  });
  ed.addEventListener('dragstart', (e) => { if (e.target.tagName === 'IMG') e.preventDefault(); });
}
function overText(x, y) {
  const r = document.caretRangeFromPoint(x, y);
  if (!r || r.startContainer.nodeType !== 3) return false;
  const rr = document.createRange(); const n = r.startContainer; const o = Math.min(r.startOffset, n.length - 1);
  if (o < 0) return false;
  rr.setStart(n, Math.max(0, o)); rr.setEnd(n, Math.min(n.length, o + 1));
  return [...rr.getClientRects()].some((b) => x >= b.left - 2 && x <= b.right + 2 && y >= b.top - 1 && y <= b.bottom + 1);
}
function startMove(e, img) {
  const x0 = e.clientX, y0 = e.clientY; const z = C.zoom() || 1;
  const wrap = img.dataset.wrap || 'inline';
  const free = wrap === 'behind' || wrap === 'front';
  const dx0 = Number(img.dataset.dx) || 0, dy0 = Number(img.dataset.dy) || 0;
  let moved = false;
  const ghost = free ? null : h('div', { class: 'img-drop-caret' });
  const move = (ev) => {
    const dx = (ev.clientX - x0) / z, dy = (ev.clientY - y0) / z;
    if (!moved && Math.hypot(dx, dy) < 4) return;
    if (!moved) { moved = true; document.body.classList.add('img-moving'); if (ghost) document.body.append(ghost); }
    ev.preventDefault();
    if (free) { img.dataset.dx = String(Math.round(dx0 + dx)); img.dataset.dy = String(Math.round(dy0 + dy)); apply(img); C.positionImgBox(); }
    else {
      const r = document.caretRangeFromPoint(ev.clientX, ev.clientY);
      const b = r && C.editor.contains(r.startContainer) ? r.getBoundingClientRect() : null;
      if (b && ghost) Object.assign(ghost.style, { left: `${b.left}px`, top: `${b.top}px`, height: `${Math.max(14, b.height)}px` });
    }
  };
  const up = (ev) => {
    removeEventListener('mousemove', move, true); removeEventListener('mouseup', up, true);
    document.body.classList.remove('img-moving'); ghost?.remove();
    if (!moved) return;
    if (!free) {
      const r = document.caretRangeFromPoint(ev.clientX, ev.clientY);
      if (r && C.editor.contains(r.startContainer) && !img.contains(r.startContainer) && !r.startContainer.closest?.('[contenteditable="false"]')) {
        r.insertNode(img);
        if (wrap === 'square' || wrap === 'tight') { const blk = img.closest('p,li,td,h1,h2,h3,h4,div') || C.editor; const br = blk.getBoundingClientRect(); img.dataset.pos = ev.clientX > br.left + br.width / 2 ? 'right' : 'left'; apply(img); }
      }
    }
    C.selectImage(img); changed();
  };
  addEventListener('mousemove', move, true); addEventListener('mouseup', up, true);
}

// ---------------------------------------------------------------- para guardar: imagen «horneada» con los efectos que Word/LibreOffice no leen
// Devuelve un PNG con brillo, contraste, color, transparencia, esquinas, borde y sombra ya aplicados (sin giro).
export async function bakeForExport(img, { border = true, rotate = false } = {}) {
  const d = dataOf(img);
  const needs = filterOf(d) || Number(d.alpha) || d.radius || Number(d.shadow) || (border && Number(d.bw)) || (rotate && (Number(d.rot) || d.flip));
  if (!needs) return null;
  const src = new Image(); src.src = img.getAttribute('src'); await src.decode().catch(() => {});
  const W = img.width || src.naturalWidth, H = img.height || Math.round(W * (src.naturalHeight / (src.naturalWidth || 1)));
  const k = Math.min(3, Math.max(1, (src.naturalWidth || W) / W)); // conserva la resolución original (hasta 3×)
  const sh = Number(d.shadow) ? Math.round(10 * k) : 0;
  const cv = document.createElement('canvas'); cv.width = Math.round(W * k) + sh; cv.height = Math.round(H * k) + sh;
  const g = cv.getContext('2d');
  const w = Math.round(W * k), hh = Math.round(H * k);
  const rad = d.radius ? (/%$/.test(String(d.radius)) ? Math.min(w, hh) / 2 : Number(d.radius) * k) : 0;
  const path = () => { g.beginPath(); if (d.radius === '50%') g.ellipse(w / 2, hh / 2, w / 2, hh / 2, 0, 0, Math.PI * 2); else if (g.roundRect) g.roundRect(0, 0, w, hh, rad); else g.rect(0, 0, w, hh); };
  if (sh) { g.save(); g.shadowColor = 'rgba(0,0,0,.38)'; g.shadowBlur = 9 * k; g.shadowOffsetX = 3 * k; g.shadowOffsetY = 4 * k; path(); g.fillStyle = '#fff'; g.fill(); g.restore(); }
  g.save(); path(); g.clip();
  g.globalAlpha = Number(d.alpha) ? 1 - Number(d.alpha) / 100 : 1;
  const f = filterOf(d); if (f) g.filter = f;
  if (rotate && (Number(d.rot) || d.flip)) { g.translate(w / 2, hh / 2); if (/h/.test(d.flip || '')) g.scale(-1, 1); if (/v/.test(d.flip || '')) g.scale(1, -1); g.translate(-w / 2, -hh / 2); }
  g.drawImage(src, 0, 0, w, hh);
  g.filter = 'none'; g.globalAlpha = 1;
  if (border && Number(d.bw)) { const bw = Number(d.bw) * k; g.lineWidth = bw * 2; g.strokeStyle = d.bc || '#000'; path(); g.stroke(); }
  g.restore();
  let out = cv;
  if (rotate && Number(d.rot)) {
    const a = (Number(d.rot) * Math.PI) / 180; const c = Math.abs(Math.cos(a)), sn = Math.abs(Math.sin(a));
    const r = document.createElement('canvas'); r.width = Math.round(cv.width * c + cv.height * sn); r.height = Math.round(cv.width * sn + cv.height * c);
    const rg = r.getContext('2d'); rg.translate(r.width / 2, r.height / 2); rg.rotate(a); rg.drawImage(cv, -cv.width / 2, -cv.height / 2);
    out = r;
  }
  const url = out.toDataURL('image/png');
  const bytes = Uint8Array.from(atob(url.split(',')[1]), (c) => c.charCodeAt(0));
  return { url, bytes, w: Math.round(out.width / k), h: Math.round(out.height / k) };
}

// ---------------------------------------------------------------- lectores: datos a partir de un <wp:anchor>/<wp:inline> de Word
const EMU = 9525;
export function fromDrawingXml(holder, isAnchor) {
  const d = {};
  const kid = (el, n) => el && [...el.children].find((c) => c.localName === n);
  const kidsDeep = (el, n) => (el ? [...el.getElementsByTagNameNS('*', n)] : []);
  const attr = (el, n) => (el ? (el.getAttribute(n) ?? [...el.attributes].find((a) => a.localName === n)?.value ?? null) : null);
  const xfrm = kidsDeep(holder, 'xfrm')[0];
  if (xfrm) {
    const rot = Number(attr(xfrm, 'rot')) || 0; if (rot) d.rot = String(Math.round(rot / 60000) % 360);
    const fl = `${attr(xfrm, 'flipH') === '1' ? 'h' : ''}${attr(xfrm, 'flipV') === '1' ? 'v' : ''}`; if (fl) d.flip = fl;
  }
  const ln = kidsDeep(holder, 'ln').find((x) => x.parentElement?.localName === 'spPr');
  if (ln && !kid(ln, 'noFill')) {
    const clr = kidsDeep(ln, 'srgbClr')[0]; const w = Number(attr(ln, 'w')) || 9525;
    if (clr) { d.bw = String(Math.max(1, Math.round(w / EMU))); d.bc = `#${attr(clr, 'val')}`; }
  }
  if (isAnchor) {
    const ch = [...holder.children].map((c) => c.localName);
    const behind = attr(holder, 'behindDoc') === '1';
    if (ch.includes('wrapSquare')) d.wrap = 'square';
    else if (ch.includes('wrapTight') || ch.includes('wrapThrough')) d.wrap = 'tight';
    else if (ch.includes('wrapTopAndBottom')) d.wrap = 'topbottom';
    else d.wrap = behind ? 'behind' : 'front';
    const ph = kid(holder, 'positionH'); const pv = kid(holder, 'positionV');
    const al = kid(ph, 'align')?.textContent; const off = Number(kid(ph, 'posOffset')?.textContent || 0) / EMU;
    const voff = Number(kid(pv, 'posOffset')?.textContent || 0) / EMU;
    const rel = attr(ph, 'relativeFrom');
    if (al) d.pos = al === 'right' || al === 'outside' ? 'right' : al === 'center' ? 'center' : 'left';
    else d.pos = 'left';
    if (d.wrap === 'behind' || d.wrap === 'front') {
      d.dx = String(Math.round(off - (rel === 'page' ? 113 : 0))); // posición relativa a la página: se resta el margen típico
      if (pv && attr(pv, 'relativeFrom') === 'paragraph') d.dy = String(Math.round(voff));
    } else if ((d.wrap === 'square' || d.wrap === 'tight') && d.pos === 'center') d.pos = 'left';
    const dl = Number(attr(holder, 'distL')) || 0, dr = Number(attr(holder, 'distR')) || 0;
    const dist = Math.round(Math.max(dl, dr) / 12700);
    if ((d.wrap === 'square' || d.wrap === 'tight') && dist && dist !== 9) d.dist = String(dist);
    for (const k of ['dx', 'dy']) if (d[k] === '0') delete d[k];
  }
  return d;
}
void modal;
