// Calcula Datos como Excel, parte 2 (0.22): imágenes, formas, cuadros de texto, WordArt e iconos sobre
// la hoja (nativos en .xlsx), casillas de verificación en celdas, Configurar página completo (papel,
// márgenes, escala, encabezado y pie, imprimir títulos, centrar, orden), impresión por páginas con
// saltos, vista Diseño de página, fondo de hoja. GPL-3.0
import JSZip from 'jszip';
import { h, toast, t, modal, form, icon, esc, dropdown, api } from '../../shared/office.js';
import { tabbed, field, sel, chk } from '../../shared/dialogs.js';
import { colName, parseRange, rangeStr } from './workbook.js';
import { pageGeometry, PAPERS } from './excel1.js';
import { ICONS } from '../../impresiona/src/iconos-data.js';

let C = null; // { wb, grid, shell, act, refresh, sel, clamp, switchSheet, refreshCharts, charts, mountCharts, docName }
const X3 = (s = C.wb.sheet) => { if (!s.x3) s.x3 = { sparklines: [], rowGroups: [], colGroups: [], slicers: [] }; return s.x3; };
const uid = () => Math.random().toString(36).slice(2, 10);
const EMU = 9525;

export function init(ctx) {
  C = ctx;
  const g = C.grid;
  // las formas viven en la misma capa que los gráficos
  const pc = g.positionCharts.bind(g);
  g.positionCharts = () => { pc(); positionShapes(); syncLayout(); };
  C.wb.onChange(() => { edits++; if (layoutEl) { clearTimeout(layoutTimer); layoutTimer = setTimeout(refreshLayout, 120); } });
  // casillas de verificación: se dibujan en lugar del texto y se marcan con un clic o la barra espaciadora
  const skip0 = g.skipText; g.skipText = (r, c) => !!C.wb.sheet.style(r, c)?.chk || !!skip0?.(r, c);
  const ov0 = g.overlay; g.overlay = (ctx2, r1, r2, c1, c2) => { ov0?.(ctx2, r1, r2, c1, c2); drawChecks(ctx2, r1, r2, c1, c2); };
  const oc0 = g.overlayClick; g.overlayClick = (x, y, e) => clickCheck(x, y, e) || !!oc0?.(x, y, e);
  const ul0 = g.underlay; g.underlay = (ctx2, W, H) => { ul0?.(ctx2, W, H); drawBackground(ctx2, W, H); };
  addEventListener('keydown', (e) => {
    if (document.activeElement !== g.canvas) return;
    if (e.key === ' ' && !e.ctrlKey && !e.metaKey && C.wb.sheet.style(g.sel.r, g.sel.c)?.chk) { e.preventDefault(); e.stopPropagation(); toggleChecks(); }
  }, true);
  document.addEventListener('mousedown', (e) => { if (!e.target.closest?.('.x2-shape, .dropdown, .modal-back')) selectShape(null); }, true);
}

// ================================================================ formas, imágenes y cuadros de texto
export const SHAPES = [
  ['rect', 'Rectángulo'], ['roundRect', 'Rectángulo redondeado'], ['ellipse', 'Elipse'], ['triangle', 'Triángulo'], ['rtTriangle', 'Triángulo rectángulo'], ['diamond', 'Rombo'],
  ['pentagon', 'Pentágono'], ['hexagon', 'Hexágono'], ['rightArrow', 'Flecha derecha'], ['leftArrow', 'Flecha izquierda'], ['upArrow', 'Flecha arriba'], ['downArrow', 'Flecha abajo'],
  ['star5', 'Estrella'], ['heart', 'Corazón'], ['wedgeRectCallout', 'Llamada'], ['line', 'Línea'], ['plus', 'Cruz'], ['chevron', 'Cheurón'],
];
function shapePath(k, w, hh) {
  const p = (pts) => `M${pts.map(([x, y]) => `${(x * w).toFixed(1)},${(y * hh).toFixed(1)}`).join(' L')} Z`;
  switch (k) {
    case 'ellipse': return `M0,${hh / 2} A${w / 2},${hh / 2} 0 1,0 ${w},${hh / 2} A${w / 2},${hh / 2} 0 1,0 0,${hh / 2} Z`;
    case 'roundRect': { const r = Math.min(w, hh) * 0.16; return `M${r},0 H${w - r} Q${w},0 ${w},${r} V${hh - r} Q${w},${hh} ${w - r},${hh} H${r} Q0,${hh} 0,${hh - r} V${r} Q0,0 ${r},0 Z`; }
    case 'triangle': return p([[0.5, 0], [1, 1], [0, 1]]);
    case 'rtTriangle': return p([[0, 0], [1, 1], [0, 1]]);
    case 'diamond': return p([[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]]);
    case 'pentagon': return p([[0.5, 0], [1, 0.38], [0.81, 1], [0.19, 1], [0, 0.38]]);
    case 'hexagon': return p([[0.25, 0], [0.75, 0], [1, 0.5], [0.75, 1], [0.25, 1], [0, 0.5]]);
    case 'rightArrow': return p([[0, 0.25], [0.6, 0.25], [0.6, 0], [1, 0.5], [0.6, 1], [0.6, 0.75], [0, 0.75]]);
    case 'leftArrow': return p([[1, 0.25], [0.4, 0.25], [0.4, 0], [0, 0.5], [0.4, 1], [0.4, 0.75], [1, 0.75]]);
    case 'upArrow': return p([[0.25, 1], [0.25, 0.4], [0, 0.4], [0.5, 0], [1, 0.4], [0.75, 0.4], [0.75, 1]]);
    case 'downArrow': return p([[0.25, 0], [0.25, 0.6], [0, 0.6], [0.5, 1], [1, 0.6], [0.75, 0.6], [0.75, 0]]);
    case 'star5': return p([[0.5, 0], [0.62, 0.38], [1, 0.38], [0.69, 0.61], [0.81, 1], [0.5, 0.76], [0.19, 1], [0.31, 0.61], [0, 0.38], [0.38, 0.38]]);
    case 'heart': return `M${w / 2},${hh * 0.25} C${w * 0.5},0 0,0 0,${hh * 0.3} C0,${hh * 0.6} ${w * 0.4},${hh * 0.8} ${w / 2},${hh} C${w * 0.6},${hh * 0.8} ${w},${hh * 0.6} ${w},${hh * 0.3} C${w},0 ${w * 0.5},0 ${w / 2},${hh * 0.25} Z`;
    case 'wedgeRectCallout': return p([[0, 0], [1, 0], [1, 0.75], [0.42, 0.75], [0.2, 1], [0.25, 0.75], [0, 0.75]]);
    case 'plus': return p([[0.33, 0], [0.67, 0], [0.67, 0.33], [1, 0.33], [1, 0.67], [0.67, 0.67], [0.67, 1], [0.33, 1], [0.33, 0.67], [0, 0.67], [0, 0.33], [0.33, 0.33]]);
    case 'chevron': return p([[0, 0], [0.7, 0], [1, 0.5], [0.7, 1], [0, 1], [0.3, 0.5]]);
    case 'line': return `M0,0 L${w},${hh}`;
    default: return `M0,0 H${w} V${hh} H0 Z`;
  }
}
const shapes = (s = C.wb.sheet) => X3(s).shapes || [];
let selected = null;
function newPos(w, hh) {
  const g = C.grid; const p = g.prefix(); const { r, c } = g.sel;
  return { x: p.cx[c] + 12, y: p.ry[r] + 8, w, h: hh };
}
function commit(label, fn) {
  const x = X3();
  C.act(label, () => { const list = (x.shapes || []).map((o) => ({ ...o })); fn(list); x.shapes = list; }, { hf: false });
  mountShapes(true);
}
export function insertShape(kind) {
  const o = { id: uid(), kind: kind === 'textbox' ? 'text' : 'shape', shape: kind === 'textbox' ? 'rect' : kind, ...newPos(kind === 'line' ? 160 : 150, kind === 'line' ? 2 : 100) };
  if (o.kind === 'shape') Object.assign(o, { fill: kind === 'line' ? null : '#5B9BD5', line: kind === 'line' ? '#2F5597' : '#2F5597', lw: kind === 'line' ? 2 : 1, color: '#FFFFFF', text: '' });
  else Object.assign(o, { fill: '#FFFFFF', line: '#9AA0B4', lw: 1, color: '#111111', text: t('Escribe aquí'), size: 11, align: 'left' });
  commit(o.kind === 'text' ? 'Insertar cuadro de texto' : 'Insertar forma', (l) => l.push(o));
  selectShape(o.id);
  if (o.kind === 'text') setTimeout(() => editText(o.id), 30);
}
export function insertWordArt() {
  const o = { id: uid(), kind: 'text', shape: 'rect', ...newPos(360, 80), fill: null, line: null, lw: 0, color: '#2F5597', text: t('Tu texto aquí'), size: 36, b: true, align: 'center', valign: 'middle', wordart: true };
  commit('Insertar WordArt', (l) => l.push(o)); selectShape(o.id); setTimeout(() => editText(o.id), 30);
}
export function insertImage() {
  const inp = h('input', { type: 'file', accept: 'image/png,image/jpeg,image/gif,image/webp,image/svg+xml', style: { display: 'none' } });
  inp.addEventListener('change', () => {
    const f = inp.files?.[0]; if (!f) return;
    const rd = new FileReader();
    rd.onload = () => addImage(String(rd.result), f.name.replace(/\.[^.]+$/, ''));
    rd.readAsDataURL(f); inp.remove();
  });
  document.body.append(inp); inp.click();
}
export function addImage(src, name = '') {
  const img = new Image();
  img.onload = () => {
    const k = Math.min(1, 420 / img.naturalWidth, 320 / img.naturalHeight);
    const o = { id: uid(), kind: 'image', src, alt: name, ...newPos(Math.round(img.naturalWidth * k) || 200, Math.round(img.naturalHeight * k) || 150) };
    commit('Insertar imagen', (l) => l.push(o)); selectShape(o.id);
  };
  img.onerror = () => toast(t('No se pudo leer la imagen.'), { error: true });
  img.src = src;
}
export async function insertIcon() {
  const q = h('input', { placeholder: t('Buscar iconos (p. ej. casa, correo, dinero)') });
  const gridEl = h('div', { class: 'x2-icons' });
  const color = h('input', { type: 'color', value: '#2F5597' });
  let pick = null;
  const render = () => {
    const nq = q.value.trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
    gridEl.replaceChildren();
    let n = 0;
    for (const [cat, list] of Object.entries(ICONS)) for (const [id, kw, svg] of list) {
      if (nq && !`${id} ${kw} ${cat}`.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').includes(nq)) continue;
      if (n++ > 240) break;
      const b = h('button', { class: 'x2-icon', title: kw, html: `<svg viewBox="0 0 24 24" width="28" height="28" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${svg}</svg>`, onclick: () => { gridEl.querySelectorAll('.on').forEach((x) => x.classList.remove('on')); b.classList.add('on'); pick = [id, svg]; } });
      gridEl.append(b);
    }
  };
  q.addEventListener('input', render); render();
  const ok = await modal({ title: 'Insertar iconos', body: h('div', {}, h('div', { class: 'x1-row' }, q, field('Color', color)), gridEl), width: '620px', buttons: [{ label: 'Cancelar', value: false }, { label: 'Insertar', primary: true, value: true }] });
  if (!ok || !pick) return;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="96" height="96" fill="none" stroke="${color.value}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${pick[1]}</svg>`;
  const o = { id: uid(), kind: 'image', src: `data:image/svg+xml;base64,${btoa(unescape(encodeURIComponent(svg)))}`, alt: pick[0], icon: true, ...newPos(96, 96) };
  commit('Insertar icono', (l) => l.push(o)); selectShape(o.id);
}
export const shapesMenu = () => SHAPES.map(([k, l]) => ({ label: l, html: true, run: () => insertShape(k) }));

let mountedRef = null;
export function mountShapes(force = false) {
  const layer = C.grid.chartLayer; const list = shapes();
  const have = layer.querySelectorAll('.x2-shape').length;
  if (!force && mountedRef === list && have === list.length) return;
  mountedRef = list;
  layer.querySelectorAll('.x2-shape').forEach((e) => e.remove());
  for (const o of list) layer.append(shapeEl(o));
  positionShapes(true);
}
function shapeEl(o) {
  const el = h('div', { class: `x2-shape x2-${o.kind}${o.id === selected ? ' sel' : ''}`, 'data-shape': o.id, tabindex: 0, role: 'img', 'aria-label': o.alt || o.text || t('Forma') });
  el.style.width = `${o.w}px`; el.style.height = `${o.h}px`;
  if (o.kind === 'image') el.append(h('img', { src: o.src, alt: o.alt || '', draggable: 'false' }));
  else {
    const w = Math.max(2, o.w), hh = Math.max(2, o.h);
    const lw = o.line ? (o.lw || 1) : 0;
    el.insertAdjacentHTML('beforeend', `<svg class="x2-geom" width="${w}" height="${hh}" viewBox="${-lw / 2} ${-lw / 2} ${w + lw} ${hh + lw}" preserveAspectRatio="none"><path d="${shapePath(o.shape, w, hh)}" fill="${o.fill || 'none'}" stroke="${o.line || 'none'}" stroke-width="${lw}" vector-effect="non-scaling-stroke"/></svg>`);
    const tx = h('div', { class: 'x2-text', style: { color: o.color || '#111', fontSize: `${o.size || 11}pt`, fontWeight: o.b ? '700' : '', fontStyle: o.i ? 'italic' : '', textAlign: o.align || (o.kind === 'shape' ? 'center' : 'left'), justifyContent: { top: 'flex-start', bottom: 'flex-end' }[o.valign] || (o.kind === 'shape' ? 'center' : 'flex-start'), fontFamily: o.font ? `"${o.font}", Carlito, sans-serif` : '', textShadow: o.wordart ? '2px 2px 3px rgba(0,0,0,.25)' : '' } });
    tx.textContent = o.text || '';
    el.append(tx);
  }
  if (o.rot) el.style.rotate = `${o.rot}deg`;
  el.append(h('div', { class: 'x2-handle' }));
  el.addEventListener('mousedown', (e) => onShapeDown(e, o.id, el));
  el.addEventListener('dblclick', (e) => { e.stopPropagation(); if (o.kind !== 'image') editText(o.id); else formatShape(o.id); });
  el.addEventListener('keydown', (e) => {
    if (el.querySelector('[contenteditable=true]')) return;
    if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); deleteShape(o.id); }
    const d = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key];
    if (d) { e.preventDefault(); const k = e.shiftKey ? 10 : 1; commit('Mover', (l) => { const x = l.find((y) => y.id === o.id); x.x = Math.max(0, x.x + d[0] * k); x.y = Math.max(0, x.y + d[1] * k); }); selectShape(o.id); }
    if (e.key === 'Escape') { selectShape(null); C.grid.canvas.focus(); }
  });
  el.addEventListener('contextmenu', (e) => { e.preventDefault(); e.stopPropagation(); selectShape(o.id); shapeMenu(el, o.id); });
  return el;
}
export function positionShapes(skipMount) {
  if (!skipMount) mountShapes();
  const g = C.grid; const z = g.zoom; const p = g.prefix(); const { fc, fr, FW, FH } = g.frozen();
  const HW = g.colLeft(fc) - FW + p.cx[fc] - p.cx[fc] + (g.scrollX || 0) - (g.scrollX || 0);
  void HW;
  for (const el of g.chartLayer.querySelectorAll('.x2-shape')) {
    const o = shapes().find((x) => x.id === el.dataset.shape); if (!o) continue;
    const x = g.colLeft(fc) + o.x - p.cx[fc], y = g.rowTop(fr) + o.y - p.ry[fr];
    el.style.transform = `translate(${x * z}px, ${y * z}px) scale(${z})`;
  }
}
export function selectShape(id) {
  selected = id;
  for (const el of C.grid.chartLayer.querySelectorAll('.x2-shape')) el.classList.toggle('sel', el.dataset.shape === id);
  C.shell.ribbon?.setOn?.('shapeFormat', !!id);
  if (id) C.grid.chartLayer.querySelector(`[data-shape="${id}"]`)?.focus({ preventScroll: true });
}
export const selectedShape = () => shapes().find((o) => o.id === selected) || null;
function onShapeDown(e, id, el) {
  if (e.button !== 0 || e.target.closest('[contenteditable=true]')) return;
  e.stopPropagation(); e.preventDefault();
  selectShape(id);
  const o = shapes().find((x) => x.id === id); const start = { ...o };
  const resizing = e.target.classList.contains('x2-handle');
  const x0 = e.clientX, y0 = e.clientY; const z = C.grid.zoom; let moved = false;
  const move = (ev) => {
    const dx = (ev.clientX - x0) / z, dy = (ev.clientY - y0) / z; if (Math.abs(dx) + Math.abs(dy) > 1) moved = true;
    if (resizing) {
      let w = Math.max(8, start.w + dx), hh = Math.max(o.shape === 'line' ? 1 : 8, start.h + dy);
      if (o.kind === 'image' && !ev.shiftKey) { const k = start.h / start.w; hh = w * k; }
      o.w = w; o.h = hh; el.style.width = `${w}px`; el.style.height = `${hh}px`;
      const svg = el.querySelector('.x2-geom'); if (svg) { svg.setAttribute('width', w); svg.setAttribute('height', hh); svg.setAttribute('viewBox', `0 0 ${w} ${hh}`); svg.querySelector('path').setAttribute('d', shapePath(o.shape, w, hh)); }
    } else { o.x = Math.max(0, start.x + dx); o.y = Math.max(0, start.y + dy); }
    positionShapes(true);
  };
  const up = () => {
    removeEventListener('mousemove', move); removeEventListener('mouseup', up);
    if (!moved) return;
    const fin = { x: o.x, y: o.y, w: o.w, h: o.h }; Object.assign(o, { x: start.x, y: start.y, w: start.w, h: start.h });
    commit(resizing ? 'Cambiar tamaño' : 'Mover', (l) => Object.assign(l.find((y) => y.id === id), fin)); selectShape(id);
  };
  addEventListener('mousemove', move); addEventListener('mouseup', up);
}
function editText(id) {
  const el = C.grid.chartLayer.querySelector(`[data-shape="${id}"]`); const tx = el?.querySelector('.x2-text'); if (!tx) return;
  tx.contentEditable = 'true'; tx.focus();
  const r = document.createRange(); r.selectNodeContents(tx); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  const done = () => { tx.removeEventListener('blur', done); tx.contentEditable = 'false'; getSelection()?.removeAllRanges(); const v = tx.innerText.replace(/\n$/, ''); const o = shapes().find((x) => x.id === id); if (o && o.text !== v) commit('Escribir en la forma', (l) => { l.find((y) => y.id === id).text = v; }); };
  tx.addEventListener('blur', done);
  tx.addEventListener('keydown', (e) => { if (e.key === 'Escape') { e.preventDefault(); tx.blur(); } e.stopPropagation(); });
}
export function deleteShape(id = selected) { if (!id) return; commit('Eliminar forma', (l) => { const i = l.findIndex((o) => o.id === id); if (i >= 0) l.splice(i, 1); }); selected = null; C.grid.canvas.focus(); }
export function orderShape(where, id = selected) {
  if (!id) return;
  commit('Ordenar', (l) => { const i = l.findIndex((o) => o.id === id); const [o] = l.splice(i, 1); if (where === 'front') l.push(o); else if (where === 'back') l.unshift(o); else if (where === 'forward') l.splice(Math.min(l.length, i + 1), 0, o); else l.splice(Math.max(0, i - 1), 0, o); });
  selectShape(id);
}
function shapeMenu(anchor, id) {
  const o = shapes().find((x) => x.id === id);
  dropdown(anchor, [
    ...(o.kind !== 'image' ? [{ label: 'Editar texto', icon: 'textbox', run: () => editText(id) }] : []),
    { label: o.kind === 'image' ? 'Formato de imagen…' : 'Formato de forma…', icon: 'brush', run: () => formatShape(id) },
    { label: 'Texto alternativo…', icon: 'altText', run: () => altText(id) }, '-',
    { label: 'Traer al frente', icon: 'front', run: () => orderShape('front', id) }, { label: 'Enviar al fondo', icon: 'back', run: () => orderShape('back', id) }, '-',
    { label: 'Eliminar', icon: 'trash', run: () => deleteShape(id) },
  ]);
}
export async function altText(id = selected) {
  const o = shapes().find((x) => x.id === id); if (!o) return;
  const v = await form('Texto alternativo', [{ name: 'alt', label: 'Describe el objeto para las personas que usan lector de pantalla', type: 'textarea', value: o.alt || '' }]);
  if (v) commit('Texto alternativo', (l) => { l.find((y) => y.id === id).alt = v.alt.trim(); });
}
export async function formatShape(id = selected) {
  const o = shapes().find((x) => x.id === id); if (!o) { toast(t('Selecciona primero una forma, imagen o cuadro de texto.'), { error: true }); return; }
  const color = (name, v) => h('input', { type: 'color', name, value: v || '#000000' });
  const tabs = [
    { label: 'Tamaño y posición', body: h('div', { class: 'fx-grid2' }, field('Ancho (px)', h('input', { type: 'number', name: 'w', value: Math.round(o.w), min: 2 })), field('Alto (px)', h('input', { type: 'number', name: 'h', value: Math.round(o.h), min: 1 })), field('Izquierda (px)', h('input', { type: 'number', name: 'x', value: Math.round(o.x), min: 0 })), field('Arriba (px)', h('input', { type: 'number', name: 'y', value: Math.round(o.y), min: 0 })), field('Giro (°)', h('input', { type: 'number', name: 'rot', value: o.rot || 0, min: -360, max: 360 }))) },
  ];
  if (o.kind !== 'image') {
    tabs.unshift({ label: 'Relleno y línea', body: h('div', { class: 'fx-grid2' }, chk('nofill', 'Sin relleno', !o.fill), field('Color de relleno', color('fill', o.fill || '#5B9BD5')), chk('noline', 'Sin línea', !o.line), field('Color de línea', color('line', o.line || '#2F5597')), field('Grosor de línea (px)', h('input', { type: 'number', name: 'lw', value: o.lw || 1, min: 0, max: 20, step: 0.5 })), field('Forma', sel('shape', o.shape, SHAPES))) });
    tabs.splice(1, 0, { label: 'Texto', body: h('div', { class: 'fx-grid2' }, field('Texto', h('textarea', { name: 'text', rows: 3 }, o.text || '')), field('Color del texto', color('color', o.color || '#111111')), field('Tamaño (pt)', h('input', { type: 'number', name: 'size', value: o.size || 11, min: 6, max: 200 })), chk('b', 'Negrita', o.b), chk('i', 'Cursiva', o.i), field('Alineación', sel('align', o.align || (o.kind === 'shape' ? 'center' : 'left'), [['left', 'Izquierda'], ['center', 'Centro'], ['right', 'Derecha']])), field('Vertical', sel('valign', o.valign || (o.kind === 'shape' ? 'middle' : 'top'), [['top', 'Arriba'], ['middle', 'Centro'], ['bottom', 'Abajo']]))) });
  }
  const body = await tabbed(o.kind === 'image' ? 'Formato de imagen' : 'Formato de forma', tabs, { width: '520px' });
  if (!body) return;
  const v = (n) => { const el = body.querySelector(`[name="${n}"]`); return el ? (el.type === 'checkbox' ? el.checked : el.value) : undefined; };
  commit('Formato de forma', (l) => {
    const x = l.find((y) => y.id === id);
    Object.assign(x, { w: Math.max(2, Number(v('w'))), h: Math.max(1, Number(v('h'))), x: Math.max(0, Number(v('x'))), y: Math.max(0, Number(v('y'))), rot: Number(v('rot')) || undefined });
    if (o.kind !== 'image') Object.assign(x, { fill: v('nofill') ? null : v('fill'), line: v('noline') ? null : v('line'), lw: Number(v('lw')) || 0, shape: v('shape'), text: v('text'), color: v('color'), size: Number(v('size')) || 11, b: v('b') || undefined, i: v('i') || undefined, align: v('align'), valign: v('valign') });
  });
  selectShape(id);
}
export const shapeFormatMenu = () => {
  const o = selectedShape();
  if (!o) return [{ label: t('Selecciona primero una forma, imagen o cuadro de texto.'), run: () => {} }];
  return [{ label: 'Formato…', icon: 'brush', run: () => formatShape() }, { label: 'Texto alternativo…', icon: 'altText', run: () => altText() }, '-', { label: 'Traer al frente', icon: 'front', run: () => orderShape('front') }, { label: 'Traer adelante', icon: 'front', run: () => orderShape('forward') }, { label: 'Enviar atrás', icon: 'back', run: () => orderShape('backward') }, { label: 'Enviar al fondo', icon: 'back', run: () => orderShape('back') }, '-', { label: 'Eliminar', icon: 'trash', run: () => deleteShape() }];
};

// --- .xlsx: formas e imágenes como dibujos de verdad (DrawingML)
const X = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
function cellAt(sheet, px, py) {
  let x = 0; let c = 0; while (c < 16000 && x + sheet.cw(c) <= px) { x += sheet.cw(c); c++; }
  let y = 0; let r = 0; while (r < 1048000 && y + sheet.rh(r) <= py) { y += sheet.rh(r); r++; }
  return { c, r, dx: Math.round((px - x) * EMU), dy: Math.round((py - y) * EMU) };
}
const hex = (c) => String(c || '#000000').replace('#', '').toUpperCase().slice(0, 6);
async function toPng(src, w, hh) {
  if (/^data:image\/(png|jpe?g|gif)/.test(src)) return src;
  return new Promise((res) => { const img = new Image(); img.onload = () => { const cv = document.createElement('canvas'); cv.width = Math.max(1, Math.round(w * 2)); cv.height = Math.max(1, Math.round(hh * 2)); cv.getContext('2d').drawImage(img, 0, 0, cv.width, cv.height); res(cv.toDataURL('image/png')); }; img.onerror = () => res(null); img.src = src; });
}
// devuelve los anclajes de las formas de una hoja (para el dibujo de la hoja) y las imágenes a guardar
export async function xlsxShapeParts(s, idBase, mediaBase) {
  const anchors = []; const rels = []; const media = [];
  let n = idBase; let m = mediaBase;
  for (const o of shapes(s)) {
    const a = cellAt(s, o.x, o.y), b = cellAt(s, o.x + o.w, o.y + o.h);
    const from = `<xdr:from><xdr:col>${a.c}</xdr:col><xdr:colOff>${a.dx}</xdr:colOff><xdr:row>${a.r}</xdr:row><xdr:rowOff>${a.dy}</xdr:rowOff></xdr:from><xdr:to><xdr:col>${b.c}</xdr:col><xdr:colOff>${b.dx}</xdr:colOff><xdr:row>${b.r}</xdr:row><xdr:rowOff>${b.dy}</xdr:rowOff></xdr:to>`;
    const xfrm = `<a:xfrm${o.rot ? ` rot="${Math.round(o.rot * 60000)}"` : ''}><a:off x="${Math.round(o.x * EMU)}" y="${Math.round(o.y * EMU)}"/><a:ext cx="${Math.round(o.w * EMU)}" cy="${Math.round(o.h * EMU)}"/></a:xfrm>`;
    n += 1;
    if (o.kind === 'image') {
      const png = await toPng(o.src, o.w, o.h); if (!png) continue;
      const mm = /^data:image\/(\w+);base64,(.*)$/.exec(png); if (!mm) continue;
      m += 1; const ext = mm[1] === 'jpeg' ? 'jpeg' : mm[1]; const rid = `rIdImg${m}`;
      media.push({ path: `xl/media/calcula${m}.${ext}`, data: mm[2], ext });
      rels.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/calcula${m}.${ext}"/>`);
      anchors.push(`<xdr:twoCellAnchor editAs="oneCell">${from}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${n}" name="${X(o.icon ? `Icono ${n}` : `Imagen ${n}`)}" descr="${X(o.alt || '')}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`);
    } else {
      const fill = o.fill ? `<a:solidFill><a:srgbClr val="${hex(o.fill)}"/></a:solidFill>` : '<a:noFill/>';
      const ln = o.line ? `<a:ln w="${Math.round((o.lw || 1) * EMU)}"><a:solidFill><a:srgbClr val="${hex(o.line)}"/></a:solidFill></a:ln>` : '<a:ln><a:noFill/></a:ln>';
      const algn = { left: 'l', center: 'ctr', right: 'r' }[o.align || (o.kind === 'shape' ? 'center' : 'left')];
      const anchor = { top: 't', middle: 'ctr', bottom: 'b' }[o.valign || (o.kind === 'shape' ? 'middle' : 'top')];
      const paras = String(o.text || '').split('\n').map((ln2) => `<a:p><a:pPr algn="${algn}"/>${ln2 ? `<a:r><a:rPr lang="es-MX" sz="${Math.round((o.size || 11) * 100)}"${o.b ? ' b="1"' : ''}${o.i ? ' i="1"' : ''}><a:solidFill><a:srgbClr val="${hex(o.color || '#111111')}"/></a:solidFill>${o.font ? `<a:latin typeface="${X(o.font)}"/>` : ''}</a:rPr><a:t>${X(ln2)}</a:t></a:r>` : ''}</a:p>`).join('');
      const prst = o.shape === 'line' ? 'line' : o.shape || 'rect';
      const sp = prst === 'line'
        ? `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${n}" name="Conector ${n}" descr="${X(o.alt || '')}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr>${xfrm}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>${ln}</xdr:spPr></xdr:cxnSp>`
        : `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${n}" name="${X(o.kind === 'text' ? `CuadroTexto ${n}` : `Forma ${n}`)}" descr="${X(o.alt || '')}"/><xdr:cNvSpPr${o.kind === 'text' ? ' txBox="1"' : ''}/></xdr:nvSpPr><xdr:spPr>${xfrm}<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${fill}${ln}</xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" wrap="square" rtlCol="0" anchor="${anchor}"/><a:lstStyle/>${paras || '<a:p/>'}</xdr:txBody></xdr:sp>`;
      anchors.push(`<xdr:twoCellAnchor>${from}${sp}<xdr:clientData/></xdr:twoCellAnchor>`);
    }
  }
  return { anchors, rels, media, n, m };
}
// lee formas e imágenes de un .xlsx de Excel (cuando no venían guardadas por Calcula)
export async function readXlsxShapes(bytes, wb) {
  let zip; try { zip = await JSZip.loadAsync(bytes); } catch { return; }
  const wbx = await zip.file('xl/workbook.xml')?.async('string'); const wbr = await zip.file('xl/_rels/workbook.xml.rels')?.async('string'); if (!wbx || !wbr) return;
  const rels = Object.fromEntries([...wbr.matchAll(/<Relationship\b[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/g)].map((m) => [m[1], m[2]]));
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main', XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  for (const m of wbx.matchAll(/<sheet\b[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"/g)) {
    const name = m[1].replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>');
    const s = wb.sheets.find((q) => q.name === name); if (!s) continue;
    const known = s.x3?.shapes?.length ? s.x3.shapes : null; // guardadas por Calcula: solo faltan los bytes de las imágenes
    if (known && !known.some((o) => o.kind === 'image' && !o.src)) continue;
    const sf = `xl/${rels[m[2]].replace(/^\/?xl\//, '')}`; const sx = await zip.file(sf)?.async('string'); if (!sx) continue;
    const did = /<drawing\b[^>]*r:id="([^"]+)"/.exec(sx)?.[1]; if (!did) continue;
    const sr = await zip.file(sf.replace(/([^/]+)$/, '_rels/$1.rels'))?.async('string') || '';
    const dt = new RegExp(`Id="${did}"[^>]*Target="([^"]+)"`).exec(sr)?.[1] || new RegExp(`Target="([^"]+)"[^>]*Id="${did}"`).exec(sr)?.[1]; if (!dt) continue;
    const dPath = new URL(dt, `http://x/${sf}`).pathname.slice(1);
    const dx = await zip.file(dPath)?.async('string'); if (!dx) continue;
    const drel = await zip.file(dPath.replace(/([^/]+)$/, '_rels/$1.rels'))?.async('string') || '';
    const relMap = Object.fromEntries([...drel.matchAll(/<Relationship\b[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/g)].map((q) => [q[1], new URL(q[2], `http://x/${dPath}`).pathname.slice(1)]));
    const doc = new DOMParser().parseFromString(dx, 'application/xml');
    const px = (an, tag) => { const el = an.getElementsByTagNameNS(XDR, tag)[0]; if (!el) return null; const g = (k) => Number(el.getElementsByTagNameNS(XDR, k)[0]?.textContent || 0); let x = 0; for (let c = 0; c < g('col'); c++) x += s.cw(c); let y = 0; for (let r = 0; r < g('row'); r++) y += s.rh(r); return { x: x + g('colOff') / EMU, y: y + g('rowOff') / EMU }; };
    const out = [];
    for (const an of [...doc.getElementsByTagNameNS(XDR, 'twoCellAnchor'), ...doc.getElementsByTagNameNS(XDR, 'oneCellAnchor')]) {
      const a = px(an, 'from'); if (!a) continue;
      let b = px(an, 'to'); const ext = an.getElementsByTagNameNS(XDR, 'ext')[0] || an.getElementsByTagNameNS(A, 'ext')[0];
      if (!b && ext) b = { x: a.x + Number(ext.getAttribute('cx')) / EMU, y: a.y + Number(ext.getAttribute('cy')) / EMU };
      if (!b) continue;
      const nv = an.getElementsByTagNameNS(XDR, 'cNvPr')[0]; const alt = nv?.getAttribute('descr') || '';
      const pos = { x: a.x, y: a.y, w: Math.max(2, b.x - a.x), h: Math.max(1, b.y - a.y) };
      const rot = Number(an.getElementsByTagNameNS(A, 'xfrm')[0]?.getAttribute('rot') || 0) / 60000 || undefined;
      const pic = an.getElementsByTagNameNS(XDR, 'pic')[0];
      if (pic) {
        const rid = pic.getElementsByTagNameNS(A, 'blip')[0]?.getAttributeNS(R, 'embed'); const f = relMap[rid]; const file = f && zip.file(f); if (!file) continue;
        const ext2 = f.split('.').pop().toLowerCase(); const mime = { jpg: 'jpeg', jpeg: 'jpeg', png: 'png', gif: 'gif', svg: 'svg+xml', webp: 'webp' }[ext2]; if (!mime) continue;
        const src = `data:image/${mime};base64,${await file.async('base64')}`;
        if (known) { const o = known.find((x) => x.kind === 'image' && !x.src); if (o) o.src = src; continue; }
        out.push({ id: uid(), kind: 'image', src, alt, ...pos, rot });
        continue;
      }
      const sp = an.getElementsByTagNameNS(XDR, 'sp')[0] || an.getElementsByTagNameNS(XDR, 'cxnSp')[0]; if (!sp) continue;
      const spPr = sp.getElementsByTagNameNS(XDR, 'spPr')[0];
      const prst = spPr?.getElementsByTagNameNS(A, 'prstGeom')[0]?.getAttribute('prst') || 'rect';
      const solid = (el) => el?.getElementsByTagNameNS(A, 'srgbClr')[0]?.getAttribute('val');
      const fillEl = [...(spPr?.children || [])].find((c) => c.localName === 'solidFill'); const noFill = [...(spPr?.children || [])].some((c) => c.localName === 'noFill');
      const lnEl = spPr?.getElementsByTagNameNS(A, 'ln')[0];
      const txt = [...sp.getElementsByTagNameNS(A, 'p')].map((p) => [...p.getElementsByTagNameNS(A, 't')].map((x) => x.textContent).join('')).join('\n');
      const rPr = sp.getElementsByTagNameNS(A, 'rPr')[0];
      const isText = sp.getElementsByTagNameNS(XDR, 'cNvSpPr')[0]?.getAttribute('txBox') === '1';
      out.push({ id: uid(), kind: isText ? 'text' : 'shape', shape: SHAPES.some(([k]) => k === prst) ? prst : (prst === 'straightConnector1' ? 'line' : 'rect'), ...pos, rot,
        fill: noFill ? null : (solid(fillEl) ? `#${solid(fillEl)}` : (isText ? '#FFFFFF' : '#5B9BD5')), line: lnEl?.getElementsByTagNameNS(A, 'noFill')[0] ? null : (solid(lnEl) ? `#${solid(lnEl)}` : (isText ? null : '#2F5597')), lw: lnEl?.getAttribute('w') ? Number(lnEl.getAttribute('w')) / EMU : 1,
        text: txt, size: rPr?.getAttribute('sz') ? Number(rPr.getAttribute('sz')) / 100 : 11, b: rPr?.getAttribute('b') === '1' || undefined, color: solid(rPr) ? `#${solid(rPr)}` : (isText ? '#111111' : '#FFFFFF'), alt,
        align: { l: 'left', ctr: 'center', r: 'right' }[sp.getElementsByTagNameNS(A, 'pPr')[0]?.getAttribute('algn')] || undefined });
    }
    if (known) { for (let i = known.length - 1; i >= 0; i--) if (known[i].kind === 'image' && !known[i].src) known.splice(i, 1); continue; }
    if (out.length) X3(s).shapes = out;
  }
}

// ================================================================ casillas de verificación
export function insertCheckbox() {
  C.act('Casilla', () => {
    for (const g0 of C.grid.allRanges()) { const g = C.clamp(g0); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const st = C.wb.sheet.style(r, c) || {}; C.wb.setStyle(r, c, { chk: true, align: st.align || 'center' }); const v = C.wb.raw(r, c); if (v !== true && v !== false) C.wb.setRaw(r, c, false); } }
  });
}
export function removeCheckbox() { C.act('Quitar casillas', () => { for (const g0 of C.grid.allRanges()) { const g = C.clamp(g0); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (C.wb.sheet.style(r, c)?.chk) C.wb.setStyle(r, c, { chk: undefined }); } }, { hf: false }); }
function toggleChecks() {
  const cells = []; for (const g0 of C.grid.allRanges()) { const g = C.clamp(g0); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (C.wb.sheet.style(r, c)?.chk) cells.push([r, c]); }
  if (!cells.length) return;
  const on = !cells.every(([r, c]) => C.wb.value(r, c) === true);
  C.act('Marcar casilla', () => cells.forEach(([r, c]) => { if (!C.wb.hf.doesCellHaveFormula({ sheet: C.wb.sid, row: r, col: c })) C.wb.setRaw(r, c, on); }));
  C.refreshCharts();
}
function boxRect(r, c) { const rc = C.grid.cellRect(r, c); const st = C.wb.sheet.style(r, c) || {}; const sz = 13; const x = st.align === 'left' ? rc.x + 6 : st.align === 'right' ? rc.x + rc.w - sz - 6 : rc.x + (rc.w - sz) / 2; return { x, y: rc.y + (rc.h - sz) / 2, sz }; }
function drawChecks(ctx, r1, r2, c1, c2) {
  const s = C.wb.sheet; if (!s.styles.size) return;
  for (let r = r1; r <= r2; r++) { if (!s.rh(r)) continue; for (let c = c1; c <= c2; c++) {
    const st = s.style(r, c); if (!st?.chk) continue;
    const { x, y, sz } = boxRect(r, c); const on = C.wb.value(r, c) === true;
    ctx.save(); ctx.lineWidth = 1.2; ctx.strokeStyle = on ? (st.color || '#0E9C74') : '#5E6378'; ctx.fillStyle = on ? (st.color || '#0E9C74') : '#fff';
    ctx.beginPath(); ctx.roundRect ? ctx.roundRect(x, y, sz, sz, 2.5) : ctx.rect(x, y, sz, sz); ctx.fill(); ctx.stroke();
    if (on) { ctx.strokeStyle = '#fff'; ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(x + 3, y + sz / 2); ctx.lineTo(x + sz / 2 - 1, y + sz - 3.5); ctx.lineTo(x + sz - 3, y + 3.5); ctx.stroke(); }
    ctx.restore();
  } }
}
function clickCheck(x, y, e) {
  if (e.shiftKey || e.ctrlKey || e.metaKey) return false;
  const g = C.grid; const { r, c } = g.hit(x * g.zoom, y * g.zoom); if (r < 0 || c < 0) return false;
  if (!C.wb.sheet.style(r, c)?.chk) return false;
  const b = boxRect(r, c); if (x < b.x - 3 || x > b.x + b.sz + 3 || y < b.y - 3 || y > b.y + b.sz + 3) return false;
  g.select(r, c); toggleChecks(); return true;
}

// ================================================================ fondo de la hoja
const bgCache = new Map();
export function setBackground(clear = false, src = null) {
  if (clear) { C.act('Eliminar fondo', () => { delete X3().background; }, { hf: false }); C.grid.draw(); return; }
  if (src) { C.act('Fondo', () => { X3().background = src; }, { hf: false }); C.grid.draw(); return; }
  const inp = h('input', { type: 'file', accept: 'image/*', style: { display: 'none' } });
  inp.addEventListener('change', () => { const f = inp.files?.[0]; if (!f) return; const rd = new FileReader(); rd.onload = () => { C.act('Fondo', () => { X3().background = String(rd.result); }, { hf: false }); C.grid.draw(); }; rd.readAsDataURL(f); inp.remove(); });
  document.body.append(inp); inp.click();
}
function drawBackground(ctx, W, H) {
  const src = C.wb.sheet.x3?.background; if (!src) return;
  let img = bgCache.get(src);
  if (!img) { img = new Image(); img.onload = () => C.grid.draw(); img.src = src; bgCache.set(src, img); }
  if (!img.complete || !img.naturalWidth) return;
  const g = C.grid; const x0 = g.colLeft(0), y0 = g.rowTop(0);
  ctx.save(); ctx.beginPath(); ctx.rect(g.colLeft(0) > 0 ? 0 : 0, 0, W, H); ctx.clip();
  const iw = img.naturalWidth, ih = img.naturalHeight;
  for (let y = y0 - Math.floor((y0) / ih) * ih - ih; y < H; y += ih) for (let x = x0 - Math.floor(x0 / iw) * iw - iw; x < W; x += iw) ctx.drawImage(img, x, y);
  ctx.restore();
}

// ================================================================ Configurar página
const PAPER_LABELS = [['letter', 'Carta (21.6 × 27.9 cm)'], ['legal', 'Oficio / Legal (21.6 × 35.6 cm)'], ['a4', 'A4 (21 × 29.7 cm)'], ['a3', 'A3 (29.7 × 42 cm)'], ['a5', 'A5 (14.8 × 21 cm)'], ['executive', 'Ejecutivo (18.4 × 26.7 cm)'], ['tabloid', 'Tabloide (27.9 × 43.2 cm)']];
const MARGINS = { normal: { l: 0.7, r: 0.7, t: 0.75, b: 0.75, h: 0.3, f: 0.3 }, wide: { l: 1, r: 1, t: 1, b: 1, h: 0.5, f: 0.5 }, narrow: { l: 0.25, r: 0.25, t: 0.75, b: 0.75, h: 0.3, f: 0.3 } };
const ps = (s = C.wb.sheet) => s.pageSetup || {};
const setPs = (label, patch, s = C.wb.sheet) => { C.act(label, () => { s.pageSetup = { ...(s.pageSetup || {}), ...patch }; }, { hf: false }); C.grid.draw(); refreshLayout(); };
export const marginsMenu = () => [
  { label: 'Normal (sup. 1.9 cm, izq. 1.8 cm)', run: () => setPs('Márgenes', { margins: { ...MARGINS.normal } }) },
  { label: 'Ancho (2.5 cm)', run: () => setPs('Márgenes', { margins: { ...MARGINS.wide } }) },
  { label: 'Estrecho (sup. 1.9 cm, izq. 0.6 cm)', run: () => setPs('Márgenes', { margins: { ...MARGINS.narrow } }) },
  '-', { label: 'Márgenes personalizados…', run: () => pageSetupDialog(1) },
];
export const sizeMenu = () => [...PAPER_LABELS.map(([k, l]) => ({ label: `${(ps().paper || 'letter') === k ? '✓ ' : ''}${t(l)}`, run: () => setPs('Tamaño', { paper: k }) })), '-', { label: 'Más tamaños de papel…', run: () => pageSetupDialog(0) }];
export const scaleMenu = (key) => () => [['', 'Automático'], ['1', '1 página'], ['2', '2 páginas'], ['3', '3 páginas'], ['4', '4 páginas']].map(([v, l]) => ({ label: l, run: () => setPs(key === 'fitW' ? 'Ancho' : 'Alto', { [key]: Number(v) || 0, fit: 'none', scale: undefined }) }));
export async function scaleDialog() { const v = await form('Escala', [{ name: 'scale', label: 'Ajustar al (% del tamaño normal)', type: 'number', value: ps().scale || 100, min: 10, max: 400 }]); if (v) setPs('Escala', { scale: Math.max(10, Math.min(400, Number(v.scale) || 100)), fit: 'none', fitW: 0, fitH: 0 }); }
const cm = (inch) => Math.round(inch * 2.54 * 100) / 100;
export async function pageSetupDialog(start = 0) {
  const s = C.wb.sheet; const p = ps(); const mg = { ...MARGINS.normal, ...(p.margins || {}) };
  const num = (name, v, step = 0.1) => h('input', { type: 'number', name, value: v, step, min: 0, max: 20 });
  const tokBtns = (target) => h('div', { class: 'x1-row' }, ...[['{pagina}', 'Número de página'], ['{paginas}', 'Número de páginas'], ['{fecha}', 'Fecha'], ['{hora}', 'Hora'], ['{archivo}', 'Nombre de archivo'], ['{hoja}', 'Nombre de hoja']].map(([tk, l]) => h('button', { type: 'button', class: 'btn x2-tok', onclick: () => { const el = document.activeElement?.matches?.(`[name^="${target}"]`) ? document.activeElement : document.querySelector(`.modal [name="${target}C"]`); el.value += tk; el.focus(); } }, t(l))));
  const hfRow = (k, v = {}) => h('div', { class: 'x2-hf' }, ...['L', 'C', 'R'].map((pos) => h('input', { name: `${k}${pos}`, value: v[pos.toLowerCase()] || '', placeholder: t({ L: 'Izquierda', C: 'Centro', R: 'Derecha' }[pos]) })));
  const presets = h('select', { name: 'hfPreset' }, ...[['', '(ninguno)'], ['page', 'Página 1'], ['pageOf', 'Página 1 de ?'], ['sheet', 'Nombre de la hoja'], ['file', 'Nombre del archivo'], ['fileSheet', 'Archivo, hoja y fecha']].map(([v, l]) => h('option', { value: v }, t(l))));
  presets.addEventListener('change', () => {
    const m = { page: { C: `${t('Página')} {pagina}` }, pageOf: { C: `${t('Página')} {pagina} ${t('de')} {paginas}` }, sheet: { C: '{hoja}' }, file: { C: '{archivo}' }, fileSheet: { L: '{archivo}', C: '{hoja}', R: '{fecha}' } }[presets.value] || {};
    for (const pos of ['L', 'C', 'R']) document.querySelector(`.modal [name="footer${pos}"]`).value = m[pos] || '';
  });
  const tabs = [
    { label: 'Página', body: h('div', { class: 'fx-grid2' }, field('Orientación', sel('orientation', p.orientation || 'auto', [['auto', 'Automática'], ['portrait', 'Vertical'], ['landscape', 'Horizontal']])), field('Tamaño del papel', sel('paper', p.paper || 'letter', PAPER_LABELS)),
      field('Ajustar al (%)', h('input', { type: 'number', name: 'scale', value: p.scale || 100, min: 10, max: 400 })), field('Ajustar a … páginas de ancho (0 = libre)', h('input', { type: 'number', name: 'fitW', value: p.fit === 'width' || p.fit === 'page' ? 1 : p.fitW || 0, min: 0, max: 50 })),
      field('… por … de alto (0 = libre)', h('input', { type: 'number', name: 'fitH', value: p.fit === 'page' ? 1 : p.fitH || 0, min: 0, max: 50 })), field('Primer número de página', h('input', { type: 'number', name: 'firstPage', value: p.firstPage || 1, min: 1 }))) },
    { label: 'Márgenes', body: h('div', { class: 'fx-grid2' }, field('Superior (cm)', num('mt', cm(mg.t))), field('Inferior (cm)', num('mb', cm(mg.b))), field('Izquierdo (cm)', num('ml', cm(mg.l))), field('Derecho (cm)', num('mr', cm(mg.r))), field('Encabezado (cm)', num('mh', cm(mg.h))), field('Pie de página (cm)', num('mf', cm(mg.f))), chk('centerH', 'Centrar horizontalmente', p.centerH), chk('centerV', 'Centrar verticalmente', p.centerV)) },
    { label: 'Encabezado y pie de página', body: h('div', {}, h('b', {}, t('Encabezado')), hfRow('header', p.header ? { l: p.header.l, c: p.header.c, r: p.header.r } : {}), h('b', {}, t('Pie de página')), hfRow('footer', p.footer || {}), field('Pie predefinido', presets), tokBtns('footer'), h('p', { class: 'x1-muted' }, t('Escribe el texto de cada sección o usa los botones para insertar campos.'))) },
    { label: 'Hoja', body: h('div', { class: 'fx-grid2' }, field('Área de impresión', h('input', { name: 'printArea', value: s.printArea || '', placeholder: 'A1:H40' })), field('Repetir filas en extremo superior', h('input', { name: 'titleRows', value: p.titleRows || '', placeholder: '1:1' })), field('Repetir columnas a la izquierda', h('input', { name: 'titleCols', value: p.titleCols || '', placeholder: 'A:A' })),
      chk('gridlines', 'Imprimir líneas de cuadrícula', p.gridlines !== false), chk('printHeadings', 'Imprimir encabezados de filas y columnas', p.printHeadings), field('Orden de las páginas', sel('order', p.order || 'down', [['down', 'Hacia abajo, luego hacia la derecha'], ['over', 'Hacia la derecha, luego hacia abajo']]))) },
  ];
  const body = await tabbed('Configurar página', tabs, { width: '600px', start });
  if (!body) return;
  const v = (n) => { const el = body.querySelector(`[name="${n}"]`); return el.type === 'checkbox' ? el.checked : el.value; };
  const pa = v('printArea').trim().toUpperCase();
  if (pa && !parseRange(pa)) { toast(t('Área de impresión no válida'), { error: true }); return; }
  const inch = (n) => Math.max(0, Number(v(n)) || 0) / 2.54;
  const fw = Number(v('fitW')) || 0, fh = Number(v('fitH')) || 0;
  const hf = (k) => { const o = { l: v(`${k}L`), c: v(`${k}C`), r: v(`${k}R`) }; return o.l || o.c || o.r ? o : undefined; };
  C.act('Configurar página', () => {
    s.printArea = pa || null;
    s.pageSetup = { ...p, orientation: v('orientation'), paper: v('paper') === 'letter' ? undefined : v('paper'), scale: Number(v('scale')) !== 100 && !fw && !fh ? Number(v('scale')) : undefined, fit: fw === 1 && fh === 1 ? 'page' : fw === 1 && !fh ? 'width' : 'none', fitW: fw > 1 || (fw && fh > 1) ? fw : 0, fitH: fh && !(fw === 1 && fh === 1) ? fh : 0,
      firstPage: Number(v('firstPage')) > 1 ? Number(v('firstPage')) : undefined, margins: { l: inch('ml'), r: inch('mr'), t: inch('mt'), b: inch('mb'), h: inch('mh'), f: inch('mf') }, centerH: v('centerH') || undefined, centerV: v('centerV') || undefined,
      header: hf('header'), footer: hf('footer'), titleRows: v('titleRows').trim(), titleCols: v('titleCols').trim().toUpperCase(), gridlines: v('gridlines'), printHeadings: v('printHeadings') || undefined, order: v('order') === 'over' ? 'over' : undefined };
  }, { hf: false });
  C.grid.draw(); refreshLayout();
}
export async function printTitlesDialog() { return pageSetupDialog(3); }
export async function headerFooterDialog() { return pageSetupDialog(2); }

// ================================================================ impresión por páginas
function hfText(tpl, page, pages) {
  const d = new Date();
  return String(tpl || '').replace(/\{pagina\}/g, page).replace(/\{paginas\}/g, pages).replace(/\{fecha\}/g, d.toLocaleDateString('es-MX')).replace(/\{hora\}/g, d.toLocaleTimeString('es-MX', { hour: '2-digit', minute: '2-digit' })).replace(/\{archivo\}/g, C.docName()).replace(/\{hoja\}/g, C.wb.sheet.name).replace(/\{ruta\}/g, C.docName());
}
const lineSpec = (spec) => { if (!spec) return ''; const [col, sty = 'thin'] = String(spec).split(' '); return `${sty === 'thick' ? 3 : sty === 'medium' ? 2 : sty === 'double' ? 3 : 1}px ${sty === 'dashed' ? 'dashed' : sty === 'dotted' || sty === 'hair' ? 'dotted' : sty === 'double' ? 'double' : 'solid'} ${col}`; };
export function pages(s = C.wb.sheet) {
  const geo = pageGeometry(s); const a = geo.area;
  const cs = [a.c1, ...geo.colBreaks.map((b) => b.at), a.c2 + 1], rs = [a.r1, ...geo.rowBreaks.map((b) => b.at), a.r2 + 1];
  const list = [];
  const p = ps(s);
  if (p.order === 'over') { for (let i = 0; i < rs.length - 1; i++) for (let j = 0; j < cs.length - 1; j++) list.push({ r1: rs[i], r2: rs[i + 1] - 1, c1: cs[j], c2: cs[j + 1] - 1 }); }
  else for (let j = 0; j < cs.length - 1; j++) for (let i = 0; i < rs.length - 1; i++) list.push({ r1: rs[i], r2: rs[i + 1] - 1, c1: cs[j], c2: cs[j + 1] - 1 });
  return { geo, list };
}
// construye las páginas impresas (hoja activa) dentro de root
export function buildPages(root, { preview = false } = {}) {
  const wb = C.wb, s = wb.sheet, g = C.grid, P = g.prefix();
  const p = ps(s); const [pw0, ph0] = PAPERS[p.paper || 'letter'] || PAPERS.letter;
  const { geo, list } = pages(s);
  const land = geo.land; const pw = land ? ph0 : pw0, ph = land ? pw0 : ph0;
  const mg = { ...MARGINS.normal, ...(p.margins || {}) };
  const k = geo.k;
  const tr = /^(\d+):(\d+)$/.exec(p.titleRows || ''); const tc = /^([A-Z]+):([A-Z]+)$/i.exec(p.titleCols || '');
  const titleRows = tr ? [Number(tr[1]) - 1, Number(tr[2]) - 1] : null;
  const titleCols = tc ? [parseRange(`${tc[1]}1`).c1, parseRange(`${tc[2]}1`).c1] : null;
  const covered = (m, r, c) => m && (m.r1 !== r || m.c1 !== c);
  const first = p.firstPage || 1; const total = list.length;
  const out = [];
  list.forEach((pg, idx) => {
    const rows = []; if (titleRows && pg.r1 > titleRows[1]) for (let r = titleRows[0]; r <= titleRows[1]; r++) rows.push(r);
    for (let r = pg.r1; r <= pg.r2; r++) rows.push(r);
    const cols = []; if (titleCols && pg.c1 > titleCols[1]) for (let c = titleCols[0]; c <= titleCols[1]; c++) cols.push(c);
    for (let c = pg.c1; c <= pg.c2; c++) cols.push(c);
    const table = h('table', { class: `ptable${p.gridlines === false ? ' nogrid' : ''}` });
    const cg = h('colgroup'); if (p.printHeadings) cg.append(h('col', { style: { width: '32px' } }));
    for (const c of cols) cg.append(h('col', { style: { width: `${s.cw(c)}px` } }));
    table.append(cg);
    if (p.printHeadings) { const trh = h('tr', { class: 'phead' }, h('td', {})); for (const c of cols) trh.append(h('td', {}, colName(c))); table.append(trh); }
    for (const r of rows) {
      if (!s.rh(r)) continue;
      const trEl = h('tr', { style: { height: `${s.rh(r)}px` } });
      if (p.printHeadings) trEl.append(h('td', { class: 'phead' }, String(r + 1)));
      for (const c of cols) {
        if (!s.cw(c)) continue;
        const m = s.mergeAt(r, c);
        if (covered(m, r, c) && !(m && r === rows[0] && c === cols[0])) {
          // la combinada empieza fuera de esta página: se pinta la celda vacía
          if (m && ((m.r1 < rows[0] && c === m.c1) || (m.c1 < cols[0] && r === m.r1))) { /* */ } else continue;
        }
        const st = g.eff(r, c) || {};
        const d = wb.display(r, c);
        const td = h('td', {}, st.chk ? (wb.value(r, c) === true ? '☑' : '☐') : d.text);
        if (m && m.r1 === r && m.c1 === c) { td.rowSpan = Math.min(m.r2, rows[rows.length - 1]) - r + 1; td.colSpan = cols.filter((x) => x >= m.c1 && x <= m.c2).length; }
        if (st.bar) td.style.backgroundImage = `linear-gradient(90deg, ${st.bar.color} ${Math.round(st.bar.pct * 100)}%, transparent ${Math.round(st.bar.pct * 100)}%)`;
        Object.assign(td.style, {
          fontWeight: st.b ? '700' : '', fontStyle: st.i ? 'italic' : '', textDecoration: [st.u && 'underline', st.s && 'line-through'].filter(Boolean).join(' '),
          color: d.error ? '#C62828' : (d.color || st.color || ''), background: st.bg || '', textAlign: st.align || d.align || 'left', verticalAlign: { top: 'top', middle: 'middle' }[st.valign] || 'bottom',
          fontSize: `${st.size || 11}pt`, fontFamily: st.font ? `"${st.font}", Carlito, sans-serif` : '', whiteSpace: st.wrap ? 'pre-wrap' : 'nowrap', paddingLeft: st.indent ? `${4 + st.indent * 9}px` : '',
          borderTop: lineSpec(st.border?.t), borderBottom: lineSpec(st.border?.b), borderLeft: lineSpec(st.border?.l), borderRight: lineSpec(st.border?.r),
        });
        if (d.lead != null && !st.wrap) { td.textContent = ''; td.append(h('span', { style: { float: 'left' } }, d.lead), d.text.slice(d.lead.length)); }
        trEl.append(td);
      }
      table.append(trEl);
    }
    const area = h('div', { class: 'parea', style: { zoom: String(k) } }, table);
    // gráficos y formas que caen en esta página
    const x0 = P.cx[pg.c1], y0 = P.ry[pg.r1], x1 = P.cx[pg.c2 + 1], y1 = P.ry[pg.r2 + 1];
    const offX = (titleCols && pg.c1 > titleCols[1] ? P.cx[titleCols[1] + 1] - P.cx[titleCols[0]] : 0) + (p.printHeadings ? 32 : 0);
    const offY = (titleRows && pg.r1 > titleRows[1] ? P.ry[titleRows[1] + 1] - P.ry[titleRows[0]] : 0) + (p.printHeadings ? 20 : 0);
    const place = (o, el) => { if (o.x + o.w <= x0 || o.x >= x1 || o.y + o.h <= y0 || o.y >= y1) return; el.style.cssText += `;position:absolute;left:${o.x - x0 + offX}px;top:${o.y - y0 + offY}px;width:${o.w}px;height:${o.h}px;`; area.append(el); };
    for (const ch of s.charts) { const inst = C.charts().get(ch.id); if (inst) place(ch, h('img', { src: inst.getDataURL({ pixelRatio: 2, backgroundColor: '#fff' }) })); }
    for (const o of shapes(s)) { const el = shapeEl(o); el.classList.remove('sel'); el.style.transform = ''; place(o, el); }
    const head = p.header ? h('div', { class: 'phf ph-top', style: { top: `${mg.h}in` } }, ...['l', 'c', 'r'].map((x) => h('span', {}, hfText(p.header[x], first + idx, total + first - 1)))) : null;
    const foot = p.footer ? h('div', { class: 'phf ph-bot', style: { bottom: `${mg.f}in` } }, ...['l', 'c', 'r'].map((x) => h('span', {}, hfText(p.footer[x], first + idx, total + first - 1)))) : null;
    const page = h('div', { class: `ppage${preview ? ' preview' : ''}`, style: { width: `${pw}in`, height: `${ph}in`, padding: `${mg.t}in ${mg.r}in ${mg.b}in ${mg.l}in` }, 'data-page': String(idx + 1) },
      ...(head ? [head] : []), h('div', { class: 'pbody', style: { justifyContent: p.centerH ? 'center' : 'flex-start', alignItems: p.centerV ? 'center' : 'flex-start' } }, area), ...(foot ? [foot] : []));
    page.dataset.r1 = pg.r1; page.dataset.c1 = pg.c1;
    out.push(page);
  });
  root.append(...out);
  return { pw, ph, land, count: out.length };
}
export function buildPrint() {
  const root = document.querySelector('#printRoot'); root.replaceChildren();
  const info = buildPages(root);
  root.dataset.landscape = info.land ? '1' : '';
  let style = document.querySelector('#pagestyle'); if (!style) { style = h('style', { id: 'pagestyle' }); document.head.append(style); }
  style.textContent = `@page { size: ${info.pw}in ${info.ph}in; margin: 0; }`;
  return info;
}

// ================================================================ vista Diseño de página
let layoutEl = null; let layoutTimer = 0; let layoutKey = ''; let edits = 0;
// la vista sigue el modo guardado en la hoja; mientras está activa se redibuja tras cada cambio
function syncLayout() {
  const on = C.wb.sheet.x3?.view?.mode === 'layout';
  if (on !== !!layoutEl) { setLayoutView(on); return; }
  if (!on) return;
  const key = `${C.wb.sid}|${edits}`;
  if (key === layoutKey) return;
  layoutKey = key; clearTimeout(layoutTimer); layoutTimer = setTimeout(refreshLayout, 120);
}
export function setLayoutView(on) {
  const host = C.grid.host;
  if (layoutEl) { layoutEl.remove(); layoutEl = null; }
  if (!on) return;
  layoutEl = h('div', { class: 'x2-layout', tabindex: 0 });
  host.append(layoutEl);
  refreshLayout();
}
export function refreshLayout() {
  if (!layoutEl) return;
  const sc = layoutEl.scrollTop;
  layoutEl.replaceChildren();
  const info = buildPages(layoutEl, { preview: true });
  C.afterLayout?.(layoutEl, info);
  if (!info.count) layoutEl.append(h('p', { class: 'x1-muted' }, t('La hoja está vacía.')));
  for (const pg of layoutEl.querySelectorAll('.ppage')) {
    pg.title = t('Doble clic para editar esta parte de la hoja');
    pg.addEventListener('dblclick', (e) => {
      if (e.target.closest('.phf')) { headerFooterDialog(); return; }
      const r = Number(pg.dataset.r1), c = Number(pg.dataset.c1);
      C.setViewMode('normal'); C.grid.select(r, c); C.grid.canvas.focus();
    });
    const addHf = (cls, label) => { if (!pg.querySelector(`.${cls}`)) pg.append(h('div', { class: `phf ${cls} x2-addhf`, onclick: () => headerFooterDialog() }, t(label))); };
    addHf('ph-top', 'Agregar encabezado'); addHf('ph-bot', 'Agregar pie de página');
  }
  layoutEl.scrollTop = sc;
}
export { esc, api, rangeStr };
