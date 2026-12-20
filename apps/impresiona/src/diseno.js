// Impresiona — fase 2 de PowerPoint (diseño): variantes de color y fuente del tema, Formato del fondo
// (degradado, imagen, trama, ocultar gráficos de fondo), SmartArt editable (se guarda como formas de
// verdad para PowerPoint), iconos, Diseñador (ideas de diseño), Zoom de diapositiva y de resumen,
// botones de acción, estilos rápidos y efectos de forma, cambiar forma, cuentagotas y guías. GPL-3.0
import { h, toast, modal, t, tf, esc, icon, closeDropdown, api } from '../../shared/office.js';
import { tabbed, field, sel, chk } from '../../shared/dialogs.js';
import { THEMES } from './themes.js';
import { ICONS } from './iconos-data.js';

let C = null; // { getPres, cur, slide, commit, select, selObjs, center, uid, renderSlide, renderAll, theme, goto, newSlide, stopEditing, shell, stageWrap, shapes }
export function init(ctx) { C = ctx; }
const P = () => C.getPres();
const clone = (o) => JSON.parse(JSON.stringify(o));
const plain = (html) => new DOMParser().parseFromString(`<body>${html || ''}</body>`, 'text/html').body.textContent || '';

// ================================================================ variantes del tema
export const COLOR_SETS = [
  ['Office', '#4472C4', '#ED7D31'], ['Azul', '#1F6FD6', '#00A3C4'], ['Verde', '#2E9E5B', '#9BC53D'], ['Naranja', '#E8772E', '#F4B400'],
  ['Rojo', '#C8102E', '#F05A28'], ['Violeta', '#7B3FB8', '#D14CB0'], ['Marina', '#0B3D91', '#C9A227'], ['Escala de grises', '#4D4D4D', '#9A9A9A'],
  ['Cálido', '#D9480F', '#F59F00'], ['Frío', '#3B5BDB', '#12B886'],
];
export const FONT_SETS = [['Inter', 'Inter'], ['Montserrat', 'Open Sans'], ['Georgia', 'Inter'], ['EB Garamond', 'Lato'], ['Roboto', 'Roboto'], ['Source Serif Pro', 'Source Sans Pro'], ['Rubik', 'Karla'], ['Liberation Serif', 'Liberation Sans']];
export function setColorVariant(i) { C.commit('Colores del tema', () => { const p = P(); p.themeVar ||= {}; if (i < 0) delete p.themeVar.colors; else { const [, a, b] = COLOR_SETS[i]; p.themeVar.colors = { accent: a, accent2: b }; } if (!Object.keys(p.themeVar).length) delete p.themeVar; }); }
export function setFontVariant(i) { C.commit('Fuentes del tema', () => { const p = P(); p.themeVar ||= {}; if (i < 0) delete p.themeVar.fonts; else { const [a, b] = FONT_SETS[i]; p.themeVar.fonts = { titleFont: a, bodyFont: b }; } if (!Object.keys(p.themeVar).length) delete p.themeVar; }); }
export const colorsMenu = () => [...COLOR_SETS.map(([n, a, b], i) => ({ label: n, swatch: [a, b], run: () => setColorVariant(i) })), '-', { label: 'Colores originales del tema', run: () => setColorVariant(-1) }];
export const fontsMenu = () => [...FONT_SETS.map(([a, b], i) => ({ label: `${a} / ${b}`, style: { fontFamily: a }, run: () => setFontVariant(i) })), '-', { label: 'Fuentes originales del tema', run: () => setFontVariant(-1) }];

// ================================================================ Formato del fondo
const PATTERNS = [['rayas', 'Rayas diagonales'], ['puntos', 'Puntos'], ['cuadros', 'Cuadrícula'], ['horiz', 'Rayas horizontales']];
export function bgCss(fx) {
  if (!fx) return '';
  if (fx.type === 'grad') return fx.radial ? `radial-gradient(circle at center, ${fx.c1}, ${fx.c2})` : `linear-gradient(${fx.angle ?? 135}deg, ${fx.c1}, ${fx.c2})`;
  if (fx.type === 'pattern') {
    const a = fx.fg || '#C9CCDA'; const b = fx.bg || '#FFFFFF';
    if (fx.kind === 'puntos') return `radial-gradient(${a} 2px, transparent 2.5px) 0 0 / 18px 18px, ${b}`;
    if (fx.kind === 'cuadros') return `linear-gradient(${a} 1px, transparent 1px) 0 0 / 24px 24px, linear-gradient(90deg, ${a} 1px, ${b} 1px) 0 0 / 24px 24px`;
    if (fx.kind === 'horiz') return `repeating-linear-gradient(0deg, ${a} 0 3px, ${b} 3px 16px)`;
    return `repeating-linear-gradient(45deg, ${a} 0 4px, ${b} 4px 16px)`;
  }
  return '';
}
// imagen del fondo especial para PowerPoint y LibreOffice
export function bgPng(fx, W, H) {
  const cv = document.createElement('canvas'); cv.width = Math.round(W); cv.height = Math.round(H); const g = cv.getContext('2d');
  if (fx.type === 'grad') {
    let gr;
    if (fx.radial) gr = g.createRadialGradient(W / 2, H / 2, 0, W / 2, H / 2, Math.hypot(W, H) / 2);
    else { const a = ((fx.angle ?? 135) - 90) * Math.PI / 180; const r = (Math.abs(W * Math.cos(a)) + Math.abs(H * Math.sin(a))) / 2; gr = g.createLinearGradient(W / 2 - Math.cos(a) * r, H / 2 - Math.sin(a) * r, W / 2 + Math.cos(a) * r, H / 2 + Math.sin(a) * r); }
    gr.addColorStop(0, fx.c1); gr.addColorStop(1, fx.c2); g.fillStyle = gr; g.fillRect(0, 0, W, H);
  } else if (fx.type === 'pattern') {
    g.fillStyle = fx.bg || '#FFFFFF'; g.fillRect(0, 0, W, H); g.fillStyle = fx.fg || '#C9CCDA'; g.strokeStyle = fx.fg || '#C9CCDA';
    if (fx.kind === 'puntos') for (let y = 9; y < H; y += 18) for (let x = 9; x < W; x += 18) { g.beginPath(); g.arc(x, y, 2, 0, 7); g.fill(); }
    else if (fx.kind === 'cuadros') { g.lineWidth = 1; for (let x = 0; x < W; x += 24) g.fillRect(x, 0, 1, H); for (let y = 0; y < H; y += 24) g.fillRect(0, y, W, 1); }
    else if (fx.kind === 'horiz') for (let y = 0; y < H; y += 16) g.fillRect(0, y, W, 3);
    else { g.lineWidth = 4 / Math.SQRT2 * 2; for (let k = -H; k < W + H; k += 16 * Math.SQRT2) { g.beginPath(); g.moveTo(k, 0); g.lineTo(k + H, H); g.stroke(); } }
  }
  return cv.toDataURL('image/png');
}
const readImage = async () => { const f = await api?.openImage?.(); if (!f) return null; return `data:${f.mime};base64,${btoa(Array.from(f.bytes, (c) => String.fromCharCode(c)).join(''))}`; };
export async function backgroundDialog() {
  const s = C.slide(); const th = C.theme(); const fx = s.bgFx || {};
  const kind = s.bgImage ? 'image' : fx.type === 'grad' ? 'grad' : fx.type === 'pattern' ? 'pattern' : 'solid';
  let img = s.bgImage || null;
  const color = (n, v) => h('input', { type: 'color', name: n, value: /^#[0-9a-f]{6}$/i.test(v || '') ? v : '#FFFFFF' });
  const prev = h('div', { class: 'bg-prev' });
  const body = h('div', { class: 'fx-grid' },
    field('Relleno', sel('kind', kind, [['solid', 'Relleno sólido'], ['grad', 'Relleno degradado'], ['image', 'Relleno con imagen'], ['pattern', 'Relleno de trama']])),
    field('Color', color('c1', s.bg || fx.c1 || th.bg)), field('Segundo color', color('c2', fx.c2 || th.accent)),
    field('Tipo de degradado', sel('radial', fx.radial ? '1' : '0', [['0', 'Lineal'], ['1', 'Radial']])), field('Ángulo', h('input', { type: 'number', name: 'angle', min: 0, max: 360, step: 15, value: fx.angle ?? 135 })),
    field('Trama', sel('pat', fx.kind || 'rayas', PATTERNS)),
    field('Imagen', h('button', { type: 'button', class: 'btn', onclick: async () => { const d = await readImage(); if (d) { img = d; upd(); } } }, t('Insertar desde archivo…'))),
    chk('hideMaster', 'Ocultar gráficos de fondo (los del patrón)', !!s.hideMaster), chk('all', 'Aplicar a todas las diapositivas', false), prev);
  const val = () => { const q = (n) => body.querySelector(`[name=${n}]`); return { kind: q('kind').value, c1: q('c1').value, c2: q('c2').value, radial: q('radial').value === '1', angle: Number(q('angle').value) || 0, pat: q('pat').value, hideMaster: q('hideMaster').checked, all: q('all').checked }; };
  const specOf = (v) => (v.kind === 'grad' ? { bg: v.c1, bgFx: { type: 'grad', c1: v.c1, c2: v.c2, radial: v.radial, angle: v.angle }, bgImage: null } : v.kind === 'pattern' ? { bg: v.c1, bgFx: { type: 'pattern', kind: v.pat, fg: v.c2, bg: v.c1 }, bgImage: null } : v.kind === 'image' ? { bg: null, bgFx: null, bgImage: img } : { bg: v.c1, bgFx: null, bgImage: null });
  const upd = () => { const sp = specOf(val()); prev.style.background = sp.bgImage ? `center/cover url("${sp.bgImage}")` : sp.bgFx ? bgCss(sp.bgFx) : sp.bg; };
  body.addEventListener('input', upd); body.addEventListener('change', upd); upd();
  const ok = await modal({ title: t('Formato del fondo'), body, width: '520px', buttons: [{ label: 'Restablecer fondo', value: 'reset' }, { label: 'Cancelar', value: null }, { label: 'Aplicar', value: true, primary: true }] });
  if (!ok) return;
  const v = val(); const sp = ok === 'reset' ? { bg: null, bgFx: null, bgImage: null } : specOf(v);
  if (sp.bgImage === null && v.kind === 'image' && ok !== 'reset') { toast('Elige una imagen.'); return; }
  C.commit('Formato del fondo', () => { for (const sl of v.all ? P().slides : [C.slide()]) { Object.assign(sl, clone(sp)); if (!sl.bgFx) delete sl.bgFx; if (ok === 'reset') delete sl.hideMaster; else if (v.hideMaster) sl.hideMaster = true; else delete sl.hideMaster; } });
}

// ================================================================ SmartArt
export const SA_TYPES = [['lista', 'Lista de bloques'], ['proceso', 'Proceso'], ['ciclo', 'Ciclo'], ['jerarquia', 'Jerarquía (organigrama)'], ['piramide', 'Pirámide'], ['matriz', 'Matriz'], ['relacion', 'Relación (Venn)'], ['radial', 'Radial'], ['escalera', 'Escalera ascendente'], ['linea', 'Línea de tiempo']];
const shade = (hex, f) => { const n = parseInt(String(hex).slice(1, 7), 16) || 0; const c = [n >> 16, (n >> 8) & 255, n & 255].map((v) => Math.round(f > 0 ? v + (255 - v) * f : v * (1 + f))); return `#${c.map((v) => Math.max(0, Math.min(255, v)).toString(16).padStart(2, '0')).join('')}`; };
export const parseItems = (text) => String(text).split('\n').map((l) => ({ lvl: Math.floor(/^[\s\-•]*/.exec(l)[0].replace(/\t/g, '  ').length / 2), text: l.replace(/^[\s\-•]+/, '') })).filter((i) => i.text.trim());
export const itemsText = (items) => items.map((i) => `${'  '.repeat(i.lvl || 0)}${i.text}`).join('\n');
// geometría: lista de partes en un lienzo de 1000 × H (se escala a la caja del objeto)
export function smartArtParts(o) {
  const its = (o.items || []).filter((x) => x.text.trim()); const n = Math.max(1, its.length);
  const base = o.color || '#4472C4'; const W = 1000; const parts = []; let H = 560;
  const fill = (i) => (o.saStyle === 'mono' ? base : shade(base, (i / Math.max(1, n - 1)) * 0.5 - 0.1));
  const tx = (o.saStyle === 'outline') ? base : '#FFFFFF';
  const box = (shape, x, y, w, hh, text, i, extra = {}) => parts.push({ shape, x, y, w, h: hh, text, fill: o.saStyle === 'outline' ? '#FFFFFF' : fill(i), stroke: o.saStyle === 'outline' ? base : null, color: tx, ...extra });
  const top = its.filter((x) => !x.lvl);
  switch (o.kind) {
    case 'proceso': { const m = top.length || 1; const gap = 40; const bw = (W - gap * (m - 1)) / m; const bh = 260; const y = (H - bh) / 2;
      top.forEach((it, i) => { const x = i * (bw + gap); const kids = its.slice(its.indexOf(it) + 1).filter((k, j, arr) => k.lvl && arr.slice(0, j).every((z) => z.lvl)).map((k) => k.text); box('roundRect', x, y, bw, bh, [it.text, ...kids].join('\n'), i); if (i < m - 1) parts.push({ shape: 'arrow', x: x + bw + 6, y: H / 2 - 22, w: gap - 12, h: 44, fill: shade(base, 0.55), text: '' }); }); break; }
    case 'ciclo': { const R = 200; const r = Math.min(110, 560 / n); const cx = W / 2; const cy = H / 2;
      parts.push({ shape: 'ring', x: cx - R, y: cy - R, w: 2 * R, h: 2 * R, fill: null, stroke: shade(base, 0.6), text: '' });
      its.forEach((it, i) => { const a = -Math.PI / 2 + (i * 2 * Math.PI) / n; box('ellipse', cx + R * Math.cos(a) - r, cy + R * Math.sin(a) - r, 2 * r, 2 * r, it.text, i); }); break; }
    case 'jerarquia': {
      const roots = []; const stack = [];
      for (const it of its) { const nd = { text: it.text, kids: [] }; while (stack.length && stack.at(-1).lvl >= it.lvl) stack.pop(); if (stack.length) stack.at(-1).nd.kids.push(nd); else roots.push(nd); stack.push({ lvl: it.lvl, nd }); }
      const levels = []; const walk = (nd, d) => { (levels[d] ||= []).push(nd); nd.kids.forEach((k) => walk(k, d + 1)); }; roots.forEach((r) => walk(r, 0));
      const bh = Math.min(110, (H - 40 * (levels.length - 1)) / Math.max(1, levels.length)); const vgap = levels.length > 1 ? (H - bh * levels.length) / (levels.length - 1) : 0;
      levels.forEach((row, d) => { const bw = Math.min(260, (W - 24 * (row.length - 1)) / row.length); const tot = row.length * bw + (row.length - 1) * 24; row.forEach((nd, i) => { nd.x = (W - tot) / 2 + i * (bw + 24); nd.y = d * (bh + vgap); nd.w = bw; }); });
      levels.forEach((row) => row.forEach((nd) => nd.kids.forEach((k) => { const x1 = nd.x + nd.w / 2; const y1 = nd.y + bh; const x2 = k.x + k.w / 2; const ym = (y1 + k.y) / 2; parts.push({ shape: 'elbow', pts: [[x1, y1], [x1, ym], [x2, ym], [x2, k.y]], stroke: shade(base, 0.3), text: '' }); })));
      levels.forEach((row, d) => row.forEach((nd) => box('roundRect', nd.x, nd.y, nd.w, bh, nd.text, d * Math.max(1, n - 1) / Math.max(1, levels.length - 1))));
      break; }
    case 'piramide': { const lh = H / n;
      its.forEach((it, i) => { const w0 = (i / n) * W; const w1 = ((i + 1) / n) * W; parts.push({ shape: 'trap', x: (W - w1) / 2, y: i * lh, w: w1, h: lh - 6, top: w0 / Math.max(1, w1), text: it.text, fill: o.saStyle === 'outline' ? '#FFFFFF' : fill(i), stroke: o.saStyle === 'outline' ? base : null, color: tx }); }); break; }
    case 'matriz': { const q = its.slice(0, 4); const g = 16; const bw = (W - g) / 2; const bh = (H - g) / 2;
      q.forEach((it, i) => box('roundRect', (i % 2) * (bw + g), Math.floor(i / 2) * (bh + g), bw, bh, it.text, i)); break; }
    case 'relacion': { const m = Math.min(n, 4); const r = Math.min(260, W / (m + 1)); const cy = H / 2; const step = m > 1 ? (W - 2 * r) / (m - 1) : 0;
      its.slice(0, m).forEach((it, i) => box('ellipse', (m > 1 ? i * step : W / 2 - r), cy - r, 2 * r, 2 * r, it.text, i, { alpha: 0.7 })); break; }
    case 'radial': { const R = 200; const cx = W / 2; const cy = H / 2; const r0 = 105; const kids = its.slice(1); const m = Math.max(1, kids.length); const r = Math.min(80, 600 / m);
      kids.forEach((it, i) => { const a = -Math.PI / 2 + (i * 2 * Math.PI) / m; parts.push({ shape: 'line', pts: [[cx, cy], [cx + R * Math.cos(a), cy + R * Math.sin(a)]], stroke: shade(base, 0.4), text: '' }); });
      if (its[0]) box('ellipse', cx - r0, cy - r0, 2 * r0, 2 * r0, its[0].text, 0);
      kids.forEach((it, i) => { const a = -Math.PI / 2 + (i * 2 * Math.PI) / m; box('ellipse', cx + R * Math.cos(a) - r, cy + R * Math.sin(a) - r, 2 * r, 2 * r, it.text, i + 1); }); break; }
    case 'escalera': { const bw = W / n; const st = (H - 120) / Math.max(1, n - 1);
      its.forEach((it, i) => box('rect', i * bw + 4, H - 120 - i * st, bw - 8, 120 + i * st, it.text, i, { valign: 'top' })); break; }
    case 'linea': { parts.push({ shape: 'line', pts: [[0, H / 2], [W, H / 2]], stroke: shade(base, 0.3), w: 6, text: '' }); const step = W / n; const r = 22;
      its.forEach((it, i) => { const cx = step * i + step / 2; parts.push({ shape: 'ellipse', x: cx - r, y: H / 2 - r, w: 2 * r, h: 2 * r, fill: fill(i), text: '' }); parts.push({ shape: 'text', x: cx - step / 2 + 6, y: i % 2 ? H / 2 + 40 : 40, w: step - 12, h: H / 2 - 80, text: it.text, color: '#333333', valign: i % 2 ? 'top' : 'bottom' }); }); break; }
    default: { const cols = n <= 3 ? n : n <= 4 ? 2 : 3; const rows = Math.ceil(n / cols); const g = 20; const bw = (W - g * (cols - 1)) / cols; const bh = (H - g * (rows - 1)) / rows;
      its.forEach((it, i) => box('roundRect', (i % cols) * (bw + g), Math.floor(i / cols) * (bh + g), bw, bh, it.text, i)); }
  }
  return { parts, W, H };
}
// dibujo SVG que llena la caja del objeto
export function smartArtSvg(o) {
  const { parts, W, H } = smartArtParts(o);
  const sx = o.w / W; const sy = o.h / H; const fs = Math.max(9, Math.min(28, (o.style?.size || 18)));
  let s = '';
  for (const p of parts) {
    const X = p.x * sx; const Y = p.y * sy; const w = p.w * sx; const hh = p.h * sy;
    const st = `fill="${p.fill || 'none'}"${p.alpha ? ` fill-opacity="${p.alpha}"` : ''}${p.stroke ? ` stroke="${p.stroke}" stroke-width="${p.shape === 'ring' ? 8 : p.w && p.shape === 'line' ? p.w : 2.5}"` : ''}`;
    if (p.shape === 'roundRect' || p.shape === 'rect') s += `<rect x="${X}" y="${Y}" width="${w}" height="${hh}" rx="${p.shape === 'rect' ? 0 : Math.min(w, hh) * 0.12}" ${st}/>`;
    else if (p.shape === 'ellipse' || p.shape === 'ring') s += `<ellipse cx="${X + w / 2}" cy="${Y + hh / 2}" rx="${w / 2}" ry="${hh / 2}" ${st}${p.shape === 'ring' ? ' stroke-dasharray="24 14"' : ''}/>`;
    else if (p.shape === 'trap') { const tw = w * p.top; s += `<path d="M${X + (w - tw) / 2} ${Y} H${X + (w + tw) / 2} L${X + w} ${Y + hh} H${X} Z" ${st}/>`; }
    else if (p.shape === 'arrow') s += `<path d="M${X} ${Y + hh * 0.25} H${X + w * 0.55} V${Y} L${X + w} ${Y + hh / 2} L${X + w * 0.55} ${Y + hh} V${Y + hh * 0.75} H${X} Z" ${st}/>`;
    else if (p.shape === 'elbow' || p.shape === 'line') s += `<polyline points="${p.pts.map(([a, b]) => `${a * sx},${b * sy}`).join(' ')}" fill="none" stroke="${p.stroke}" stroke-width="${p.w || 2.5}"/>`;
  }
  const svg = `<svg class="sa-svg" xmlns="http://www.w3.org/2000/svg" width="${o.w}" height="${o.h}" viewBox="0 0 ${o.w} ${o.h}">${s}</svg>`;
  const texts = parts.filter((p) => p.text).map((p) => `<div class="sa-t v-${p.valign || 'middle'}" style="left:${p.x * sx}px;top:${p.y * sy}px;width:${p.w * sx}px;height:${p.h * sy}px;color:${p.color || '#fff'};font-size:${fs}pt">${esc(p.text).replace(/\n/g, '<br>')}</div>`).join('');
  return svg + texts;
}
// formas nativas para PowerPoint (cada parte con su texto)
// SVG autónomo (con el texto dentro) para LibreOffice y para exportar imágenes
export function smartArtSvgFile(o, font = 'Inter') {
  const html = smartArtSvg(o); const end = html.indexOf('</svg>');
  const { parts, W, H } = smartArtParts(o); const sx = o.w / W; const sy = o.h / H; const fs = Math.max(9, Math.min(28, o.style?.size || 18)) * 1.333;
  const texts = parts.filter((p) => p.text).map((p) => {
    const lines = String(p.text).split('\n'); const cx = (p.x + p.w / 2) * sx; const lh = fs * 1.2;
    const y0 = p.valign === 'top' ? p.y * sy + fs : p.valign === 'bottom' ? (p.y + p.h) * sy - (lines.length - 1) * lh - fs * 0.3 : (p.y + p.h / 2) * sy - ((lines.length - 1) * lh) / 2 + fs * 0.35;
    return `<text x="${cx}" y="${y0}" text-anchor="middle" font-family="${esc(font)}, sans-serif" font-size="${fs}" font-weight="700" fill="${p.color || '#FFFFFF'}">${lines.map((l, k) => `<tspan x="${cx}" dy="${k ? lh : 0}">${esc(l)}</tspan>`).join('')}</text>`;
  }).join('');
  return `${html.slice(0, end).replace(' class="sa-svg"', '')}${texts}</svg>`;
}
export function smartArtPptx(slide, o, PX, th) {
  const { parts, W, H } = smartArtParts(o); const sx = o.w / W; const sy = o.h / H; const fs = Math.max(9, Math.min(28, o.style?.size || 18));
  const hex = (c) => (c ? c.replace('#', '').slice(0, 6) : undefined);
  for (const p of parts) {
    const pos = { x: (o.x + p.x * sx) * PX, y: (o.y + p.y * sy) * PX, w: Math.max(0.02, p.w * sx * PX), h: Math.max(0.02, p.h * sy * PX) };
    if (p.shape === 'elbow' || p.shape === 'line') {
      for (let k = 1; k < p.pts.length; k++) { const [a, b] = p.pts[k - 1]; const [c, d] = p.pts[k]; const x1 = o.x + a * sx; const y1 = o.y + b * sy; const x2 = o.x + c * sx; const y2 = o.y + d * sy; slide.addShape('line', { x: Math.min(x1, x2) * PX, y: Math.min(y1, y2) * PX, w: Math.max(0.001, Math.abs(x2 - x1) * PX), h: Math.max(0.001, Math.abs(y2 - y1) * PX), flipH: (x2 < x1) !== (y2 < y1) && x1 !== x2 && y1 !== y2, line: { color: hex(p.stroke), width: (p.w || 2.5) * 0.75 }, objectName: 'SmartArt' }); }
      continue;
    }
    const shape = { roundRect: 'roundRect', rect: 'rect', ellipse: 'ellipse', ring: 'ellipse', trap: 'trapezoid', arrow: 'rightArrow', text: 'rect' }[p.shape] || 'rect';
    const opts = { ...pos, shape, objectName: 'SmartArt', fill: p.fill ? { color: hex(p.fill), ...(p.alpha ? { transparency: Math.round((1 - p.alpha) * 100) } : {}) } : { type: 'none' }, line: p.stroke ? { color: hex(p.stroke), width: p.shape === 'ring' ? 6 : 2, ...(p.shape === 'ring' ? { dashType: 'dash' } : {}) } : { type: 'none' }, rectRadius: shape === 'roundRect' ? 0.1 : undefined };
    if (p.text) slide.addText(p.text, { ...opts, fontSize: fs, color: hex(p.color || '#FFFFFF'), fontFace: th.bodyFont, align: 'center', valign: p.valign === 'top' ? 'top' : p.valign === 'bottom' ? 'bottom' : 'middle', bold: true, fit: 'shrink' });
    else slide.addShape(shape, opts);
  }
}
async function smartArtDialog(o) {
  const ta = h('textarea', { name: 'text', rows: 8, class: 'sa-src', spellcheck: 'true' }, o ? itemsText(o.items) : [t('Planear'), t('Hacer'), t('Revisar'), t('Mejorar')].join('\n'));
  const prev = h('div', { class: 'sa-prev' });
  const colors = [C.theme().accent, C.theme().accent2, '#4472C4', '#2E9E5B', '#E8772E', '#C8102E', '#7B3FB8', '#4D4D4D'];
  const body = h('div', { class: 'sa-dlg' },
    h('div', { class: 'fx-grid' }, field('Tipo', sel('kind', o?.kind || 'proceso', SA_TYPES)), field('Color', sel('color', o?.color || colors[0], colors.map((c) => [c, c]))), field('Estilo', sel('saStyle', o?.saStyle || 'grad', [['grad', 'Tonos del color'], ['mono', 'Un solo color'], ['outline', 'Solo contorno']]))),
    h('div', { class: 'sa-main' }, h('div', {}, h('p', { class: 'fx-note' }, t('Panel de texto: un elemento por línea. Para un nivel inferior (organigrama, subpasos), empieza la línea con dos espacios o un guion.')), ta), prev));
  const val = () => ({ kind: body.querySelector('[name=kind]').value, color: body.querySelector('[name=color]').value, saStyle: body.querySelector('[name=saStyle]').value, items: parseItems(ta.value) });
  const upd = () => { const v = val(); prev.innerHTML = smartArtSvg({ ...v, w: 300, h: 180, style: { size: 9 } }); };
  body.addEventListener('input', upd); body.addEventListener('change', upd); upd();
  [...body.querySelectorAll('select[name=color] option')].forEach((op) => { op.style.background = op.value; op.style.color = '#fff'; });
  const ok = await modal({ title: t(o ? 'Editar SmartArt' : 'Insertar SmartArt'), body, width: '760px', buttons: [{ label: 'Cancelar', value: null }, { label: o ? 'Aplicar' : 'Insertar', value: true, primary: true }] });
  if (!ok) return null; const v = val(); if (!v.items.length) { toast('Escribe al menos un elemento.'); return null; }
  return v;
}
export async function insertSmartArt(preset) {
  const v = preset || await smartArtDialog(null); if (!v) return null;
  const o = { id: C.uid(), type: 'smartart', ...C.center(Math.min(820, P().size.w - 100), Math.min(420, P().size.h - 140)), rot: 0, kind: v.kind || 'proceso', color: v.color || C.theme().accent, saStyle: v.saStyle || 'grad', items: v.items, style: { size: 18 } };
  C.commit('SmartArt', () => C.slide().objects.push(o)); C.select([o.id]);
  return o;
}
export async function editSmartArt(o) {
  const v = await smartArtDialog(o); if (!v) return;
  C.commit('Editar SmartArt', () => { const x = C.slide().objects.find((y) => y.id === o.id); if (x) Object.assign(x, v); });
}
// Convertir en SmartArt: un cuadro de texto con viñetas pasa a ser diagrama
export function convertToSmartArt(kind = 'lista') {
  const o = C.selObjs().find((x) => x.html); if (!o) { toast('Selecciona un cuadro de texto con viñetas o párrafos.'); return null; }
  const d = new DOMParser().parseFromString(`<body>${o.html}</body>`, 'text/html');
  const items = []; const walk = (el, lvl) => { for (const c of el.children) { if (c.tagName === 'UL' || c.tagName === 'OL') walk(c, lvl + 1); else if (c.tagName === 'LI') { const own = [...c.childNodes].filter((n) => !(n.nodeType === 1 && /^(UL|OL)$/.test(n.tagName))).map((n) => n.textContent).join('').trim(); if (own) items.push({ lvl: Math.max(0, lvl - 1), text: own }); walk(c, lvl); } else if (c.textContent.trim()) items.push({ lvl, text: c.textContent.trim() }); } };
  walk(d.body, 0); if (!items.length && d.body.textContent.trim()) items.push(...d.body.textContent.split('\n').filter((x) => x.trim()).map((x) => ({ lvl: 0, text: x.trim() })));
  if (!items.length) { toast('El cuadro no tiene texto.'); return null; }
  const sa = { id: C.uid(), type: 'smartart', x: o.x, y: o.y, w: Math.max(300, o.w), h: Math.max(200, o.h), rot: 0, kind, color: C.theme().accent, saStyle: 'grad', items, style: { size: 18 } };
  C.commit('Convertir en SmartArt', () => { const l = C.slide().objects; l.splice(l.indexOf(l.find((x) => x.id === o.id)), 1, sa); });
  C.select([sa.id]); return sa;
}
export const smartArtMenu = () => SA_TYPES.map(([k, l]) => ({ label: l, run: () => insertSmartArt({ kind: k, color: C.theme().accent, saStyle: 'grad', items: parseItems([t('Planear'), t('Hacer'), t('Revisar'), t('Mejorar')].join('\n')) }) })).concat(['-', { label: 'Más opciones…', run: () => insertSmartArt() }]);
export const convertMenu = () => SA_TYPES.map(([k, l]) => ({ label: l, run: () => convertToSmartArt(k) }));

// ================================================================ iconos
export const iconSvg = (o, color) => { const it = Object.values(ICONS).flat().find((x) => x[0] === o.icon); return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="100%" height="100%" fill="none" stroke="${color}" stroke-width="${o.style?.iconW || 2}" stroke-linecap="round" stroke-linejoin="round" preserveAspectRatio="xMidYMid meet">${it ? it[2] : ''}</svg>`; };
export async function iconPng(o, color) {
  const img = new Image(); img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(iconSvg(o, color).replace('width="100%" height="100%"', 'width="512" height="512"'))}`;
  try { await img.decode(); const cv = document.createElement('canvas'); cv.width = 512; cv.height = 512; cv.getContext('2d').drawImage(img, 0, 0); return cv.toDataURL('image/png'); } catch { return ''; }
}
export async function iconsDialog() {
  const q = h('input', { class: 'rv-word', placeholder: t('Buscar iconos (en español)…'), autofocus: true });
  const grid = h('div', { class: 'ic-grid' }); const chosen = new Set();
  const color = C.theme().accent;
  const draw = () => {
    const term = q.value.trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
    grid.replaceChildren();
    for (const [cat, list] of Object.entries(ICONS)) {
      const l = list.filter(([n, es]) => !term || `${n} ${es}`.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').includes(term)); if (!l.length) continue;
      grid.append(h('div', { class: 'ic-cat' }, t(cat)));
      const g = h('div', { class: 'ic-row' });
      for (const [n, es, inner] of l) g.append(h('button', { type: 'button', class: `ic-it${chosen.has(n) ? ' on' : ''}`, title: es, 'data-icon': n, onclick: (e) => { if (chosen.has(n)) chosen.delete(n); else chosen.add(n); e.currentTarget.classList.toggle('on'); }, html: `<svg viewBox="0 0 24 24" width="30" height="30" fill="none" stroke="${color}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${inner}</svg>` }));
      grid.append(g);
    }
  };
  q.addEventListener('input', draw); draw();
  const ok = await modal({ title: t('Insertar iconos'), body: h('div', { class: 'ic-dlg' }, q, grid, h('p', { class: 'fx-note' }, t('Iconos de Lucide (licencia ISC). Elige uno o varios.'))), width: '640px', buttons: [{ label: 'Cancelar', value: null }, { label: 'Insertar', value: true, primary: true }] });
  if (!ok || !chosen.size) return [];
  return insertIcons([...chosen]);
}
export async function insertIcons(names) {
  const color = C.theme().accent; const out = [];
  let k = 0;
  for (const n of names) { const o = { id: C.uid(), type: 'icon', icon: n, ...C.center(120, 120), rot: 0, style: { color }, alt: { title: n } }; o.x += k * 30; o.y += k * 30; k++; o.src = await iconPng(o, color); out.push(o); }
  C.commit('Iconos', () => C.slide().objects.push(...out)); C.select(out.map((o) => o.id));
  return out;
}
// al cambiar el color de un icono se vuelve a crear su imagen para otros programas
export async function recolorIcons(color) {
  const l = C.selObjs().filter((o) => o.type === 'icon'); if (!l.length) return false;
  const srcs = await Promise.all(l.map((o) => iconPng(o, color)));
  C.commit('Color del icono', () => l.forEach((o, i) => { const x = C.slide().objects.find((y) => y.id === o.id); if (x) { x.style = { ...(x.style || {}), color }; x.src = srcs[i]; } }));
  return true;
}
export function iconBox(o, box, th) { box.innerHTML = iconSvg(o, o.style?.color || th.accent); }

// ================================================================ Zoom (diapositiva, resumen y sección)
export function zoomBox(o, box, mode, depth = 0) {
  const s = P().slides.find((x) => x.id === o.target);
  box.classList.add('zoom-obj');
  if (!s) { box.append(h('div', { class: 'zoom-missing' }, t('Diapositiva eliminada'))); return; }
  if (depth > 1) { box.append(h('div', { class: 'zoom-missing' }, String(P().slides.indexOf(s) + 1))); return; }
  const mini = C.renderSlide(s, 'thumb', depth + 1); const k = Math.min(o.w / P().size.w, o.h / P().size.h);
  mini.style.transform = `scale(${k})`; mini.style.transformOrigin = '0 0';
  box.append(h('div', { class: 'zoom-frame', style: { width: `${P().size.w * k}px`, height: `${P().size.h * k}px` } }, mini));
  if (mode === 'show') box.dataset.link = `#slide:${s.id}`;
}
export function insertZoom(targets) {
  const sl = P().slides; const list = (targets || []).map((i) => sl[i]).filter(Boolean); if (!list.length) return [];
  const n = list.length; const cols = Math.min(4, n); const rows = Math.ceil(n / cols); const W = P().size.w; const Hh = P().size.h;
  const gap = 20; const tw = Math.min(260, (W - 120 - gap * (cols - 1)) / cols); const th = tw * Hh / W;
  const x0 = (W - (cols * tw + (cols - 1) * gap)) / 2; const y0 = Math.max(130, (Hh - (rows * th + (rows - 1) * gap)) / 2 + 30);
  const objs = list.map((s, i) => ({ id: C.uid(), type: 'zoom', target: s.id, x: Math.round(x0 + (i % cols) * (tw + gap)), y: Math.round(y0 + Math.floor(i / cols) * (th + gap)), w: Math.round(tw), h: Math.round(th), rot: 0, style: { stroke: '#9AA0B4', strokeW: 1 }, alt: { title: tf('Zoom a la diapositiva {0}', String(sl.indexOf(s) + 1)) } }));
  C.commit('Zoom', () => C.slide().objects.push(...objs)); C.select(objs.map((o) => o.id));
  return objs;
}
async function pickSlides(title, preselect) {
  const sl = P().slides;
  const body = h('div', { class: 'zoom-pick' }, ...sl.map((s, i) => { const mini = C.renderSlide(s, 'thumb'); const k = 150 / P().size.w; mini.style.transform = `scale(${k})`; mini.style.transformOrigin = '0 0'; return h('label', { class: 'zp-item' }, h('input', { type: 'checkbox', value: String(i), checked: preselect(i, s) ? true : null }), h('div', { class: 'tframe', style: { width: '150px', height: `${P().size.h * k}px` } }, mini), h('span', {}, `${i + 1}`)); }));
  const ok = await modal({ title: t(title), body, width: '720px', buttons: [{ label: 'Cancelar', value: null }, { label: 'Insertar', value: true, primary: true }] });
  if (!ok) return null; return [...body.querySelectorAll('input:checked')].map((x) => Number(x.value));
}
export async function zoomDialog(kind) {
  if (kind === 'summary') {
    // Zoom de resumen: una diapositiva nueva al principio con la primera diapositiva de cada sección (o elegidas)
    const sec = P().slides.map((s, i) => (s.section || i === 0 ? i : -1)).filter((i) => i >= 0);
    const pick = await pickSlides('Zoom de resumen: elige las diapositivas', (i) => sec.length > 1 ? sec.includes(i) : true); if (!pick?.length) return null;
    const ns = C.newSlide('titleOnly'); const ti = ns.objects.find((o) => o.role === 'title'); if (ti) ti.html = esc(t('Resumen'));
    C.commit('Zoom de resumen', () => { P().slides.splice(Math.min(...pick), 0, ns); });
    C.goto(P().slides.indexOf(ns));
    return insertZoom(pick.map((i) => i + (i >= P().slides.indexOf(ns) ? 1 : 0)));
  }
  const pick = await pickSlides(kind === 'section' ? 'Zoom de sección: elige las secciones' : 'Zoom de diapositiva: elige las diapositivas', () => false);
  if (!pick?.length) return null;
  return insertZoom(pick);
}

// ================================================================ botones de acción
export const ACTION_BUTTONS = [['#prev', '◀', 'Anterior'], ['#next', '▶', 'Siguiente'], ['#first', '⏮', 'Inicio'], ['#last', '⏭', 'Fin'], ['#end', '■', 'Terminar'], ['home', '⌂', 'Ir a la primera diapositiva']];
export function insertActionButton(i) {
  const [link, glyph, label] = ACTION_BUTTONS[i] || ACTION_BUTTONS[1];
  const o = { id: C.uid(), type: 'shape', shape: 'roundRect', x: P().size.w - 110, y: P().size.h - 80, w: 70, h: 50, rot: 0, html: glyph, link: link === 'home' ? '#first' : link, name: t(label), style: { valign: 'middle', align: 'center', size: 20, bold: true } };
  C.commit('Botón de acción', () => C.slide().objects.push(o)); C.select([o.id]);
  return o;
}
export const actionMenu = () => ACTION_BUTTONS.map(([, g, l], i) => ({ label: `${g}  ${t(l)}`, run: () => insertActionButton(i) }));

// ================================================================ estilos rápidos, efectos, cambiar forma, cuentagotas
export function quickStyles() {
  const th = C.theme(); const a = th.accent; const b = th.accent2;
  return [
    { name: 'Relleno de color, sin contorno', st: { fill: a, stroke: null, strokeW: 0, color: '#FFFFFF', shadow: null } },
    { name: 'Relleno de color 2', st: { fill: b, stroke: null, strokeW: 0, color: '#FFFFFF', shadow: null } },
    { name: 'Contorno de color, sin relleno', st: { fill: null, stroke: a, strokeW: 3, color: a, shadow: null } },
    { name: 'Efecto sutil', st: { fill: shade(a, 0.75), stroke: a, strokeW: 1.5, color: shade(a, -0.4), shadow: null } },
    { name: 'Efecto moderado', st: { fill: a, stroke: shade(a, -0.3), strokeW: 2, color: '#FFFFFF', shadow: { dx: 2, dy: 3, blur: 6, alpha: 0.35 } } },
    { name: 'Efecto intenso', st: { fill: shade(a, -0.25), stroke: null, strokeW: 0, color: '#FFFFFF', shadow: { dx: 4, dy: 6, blur: 12, alpha: 0.5 } } },
    { name: 'Oscuro', st: { fill: '#1D2030', stroke: null, strokeW: 0, color: '#FFFFFF', shadow: null } },
    { name: 'Claro', st: { fill: '#F2F3F7', stroke: '#C9CCDA', strokeW: 1, color: '#1D2030', shadow: null } },
  ];
}
export function applyQuickStyle(i) {
  const l = C.selObjs().filter((o) => o.type === 'shape' || o.type === 'text'); if (!l.length) { toast('Selecciona una forma.'); return; }
  const q = quickStyles()[i]; if (!q) return;
  C.commit('Estilo de forma', () => l.forEach((o) => { const x = C.slide().objects.find((y) => y.id === o.id); x.style = { ...(x.style || {}), ...clone(q.st) }; for (const k of Object.keys(x.style)) if (x.style[k] === null && k !== 'fill') delete x.style[k]; }));
}
export const quickStyleMenu = () => quickStyles().map((q, i) => ({ label: q.name, swatch: [q.st.fill || '#FFFFFF', q.st.stroke || q.st.fill || '#FFFFFF'], run: () => applyQuickStyle(i) }));
export const GLOWS = [['Sin iluminado', 0], ['Iluminado de 5 pt', 5], ['Iluminado de 10 pt', 10], ['Iluminado de 18 pt', 18]];
export const SOFT = [['Sin bordes suaves', 0], ['2,5 pt', 2.5], ['5 pt', 5], ['10 pt', 10]];
export function setEffect(kind, v) {
  const l = C.selObjs(); if (!l.length) { toast('Selecciona un objeto.'); return; }
  C.commit('Efectos de forma', () => l.forEach((o) => { const x = C.slide().objects.find((y) => y.id === o.id); x.style ||= {}; if (kind === 'glow') { if (v) x.style.glow = { r: v, color: x.style.glowColor || C.theme().accent }; else delete x.style.glow; } if (kind === 'soft') { if (v) x.style.soft = v; else delete x.style.soft; } if (kind === 'reflect') { if (v) x.style.reflect = true; else delete x.style.reflect; } }));
}
export const effectsMenu = () => [{ header: t('Iluminado') }, ...GLOWS.map(([l, v]) => ({ label: l, run: () => setEffect('glow', v) })), '-', { header: t('Bordes suaves') }, ...SOFT.map(([l, v]) => ({ label: l, run: () => setEffect('soft', v) })), '-', { label: 'Reflejo', run: () => setEffect('reflect', true) }, { label: 'Sin reflejo', run: () => setEffect('reflect', false) }];
export function decorateFx(o, box) {
  const st = o.style || {}; const f = [];
  if (st.glow) f.push(`drop-shadow(0 0 ${st.glow.r}px ${st.glow.color})`, `drop-shadow(0 0 ${st.glow.r / 2}px ${st.glow.color})`);
  if (f.length) box.style.filter = `${box.style.filter || ''} ${f.join(' ')}`.trim();
  if (st.soft) { const r = st.soft * 1.33; box.style.webkitMaskImage = `linear-gradient(to right, transparent, #000 ${r}px, #000 calc(100% - ${r}px), transparent), linear-gradient(to bottom, transparent, #000 ${r}px, #000 calc(100% - ${r}px), transparent)`; box.style.webkitMaskComposite = 'source-in'; box.style.maskComposite = 'intersect'; }
  if (st.reflect) box.style.webkitBoxReflect = 'below 4px linear-gradient(transparent 55%, rgba(255,255,255,0.4))';
}
export const changeShapeMenu = () => C.shapes().filter(([k]) => k !== 'line' && k !== 'lineArrow').map(([k, l]) => ({ label: l, run: () => { const objs = C.selObjs().filter((o) => o.type === 'shape' && o.shape !== 'path'); if (!objs.length) { toast('Selecciona una forma.'); return; } C.commit('Cambiar forma', () => objs.forEach((o) => { C.slide().objects.find((y) => y.id === o.id).shape = k; })); } }));
// Cuentagotas: toma un color de la pantalla
export async function eyedropper(target = 'fill') {
  if (!window.EyeDropper) { toast('El cuentagotas no está disponible en este sistema.', { error: true }); return null; }
  let c; try { c = (await new window.EyeDropper().open()).sRGBHex; } catch { return null; }
  if (!c) return null;
  if (target === 'text') return C.onCommand('textColor', c);
  if (C.selObjs().some((o) => o.type === 'icon')) { await recolorIcons(c); return c; }
  C.onCommand(target === 'stroke' ? 'stroke' : 'fill', c); return c;
}

// ================================================================ guías (Vista > Guías)
export function toggleGuides() { const p = P(); p.guides ||= { on: false, v: [], h: [] }; p.guides.on = !p.guides.on; if (p.guides.on && !p.guides.v.length && !p.guides.h.length) { p.guides.v = [p.size.w / 2]; p.guides.h = [p.size.h / 2]; } C.renderAll(); return p.guides.on; }
export function addGuide(axis) { const p = P(); p.guides ||= { on: true, v: [], h: [] }; p.guides.on = true; (axis === 'v' ? p.guides.v : p.guides.h).push(axis === 'v' ? p.size.w / 2 : p.size.h / 2); C.renderAll(); }
export function clearGuides() { const p = P(); if (p.guides) { p.guides.v = []; p.guides.h = []; } C.renderAll(); }
export const guidesMenu = () => [{ label: 'Agregar guía vertical', run: () => addGuide('v') }, { label: 'Agregar guía horizontal', run: () => addGuide('h') }, { label: 'Quitar todas las guías', run: () => clearGuides() }];
// guías arrastrables sobre la diapositiva (fuera de la diapositiva, la guía se elimina)
export function drawGuides(layer, scale) {
  const g = P().guides; if (!g?.on) return;
  const add = (axis, k) => {
    const v = (axis === 'v' ? g.v : g.h)[k];
    const el = h('div', { class: `pguide ${axis}`, title: t('Arrastra para mover; fuera de la diapositiva para quitarla'), style: axis === 'v' ? { left: `${v * scale}px` } : { top: `${v * scale}px` } });
    el.addEventListener('mousedown', (e) => {
      e.preventDefault(); e.stopPropagation();
      const r = layer.getBoundingClientRect();
      const move = (ev) => { const nv = axis === 'v' ? (ev.clientX - r.left) / scale : (ev.clientY - r.top) / scale; (axis === 'v' ? g.v : g.h)[k] = Math.round(nv); el.style[axis === 'v' ? 'left' : 'top'] = `${nv * scale}px`; el.dataset.pos = String(Math.round(nv)); };
      const up = () => { removeEventListener('mousemove', move); removeEventListener('mouseup', up); const lim = axis === 'v' ? P().size.w : P().size.h; const arr = axis === 'v' ? g.v : g.h; if (arr[k] < 0 || arr[k] > lim) arr.splice(k, 1); C.renderAll(); };
      addEventListener('mousemove', move); addEventListener('mouseup', up);
    });
    layer.append(el);
  };
  g.v.forEach((_, k) => add('v', k)); g.h.forEach((_, k) => add('h', k));
}
export const guideSnaps = () => { const g = P().guides; return g?.on ? { xs: g.v, ys: g.h } : { xs: [], ys: [] }; };

// ================================================================ Diseñador (ideas de diseño)
function contentOf(s) {
  const title = s.objects.find((o) => o.role === 'title' && plain(o.html).trim()) || s.objects.find((o) => o.type === 'text' && plain(o.html).trim() && (o.style?.size || 20) >= 28);
  const texts = s.objects.filter((o) => o !== title && (o.type === 'text' || (o.type === 'shape' && o.html)) && plain(o.html).trim() && !o.deco);
  const media = s.objects.filter((o) => ['image', 'chart', 'smartart', 'icon', 'table', 'media'].includes(o.type));
  return { title, texts, media, rest: s.objects.filter((o) => o !== title && !texts.includes(o) && !media.includes(o) && !o.deco) };
}
// devuelve diapositivas candidatas (copias) con el contenido reacomodado
export function designIdeas(s = C.slide()) {
  const { w: W, h: H } = P().size; const th = C.theme(); const c = contentOf(s);
  if (!c.title && !c.texts.length && !c.media.length) return [];
  const ideas = [];
  const mk = (name, fn) => { const n = clone(s); n.objects = n.objects.filter((o) => !o.deco); const q = contentOf(n); fn(n, q); n.designIdea = name; ideas.push(n); };
  const deco = (o) => ({ id: C.uid(), type: 'shape', shape: 'rect', rot: 0, html: '', deco: true, style: { stroke: null, strokeW: 0 }, ...o });
  const place = (o, x, y, w, hh, extra = {}) => { if (!o) return; Object.assign(o, { x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(hh), rot: 0 }); if (o.style && extra.style) o.style = { ...o.style, ...extra.style }; };
  const order = (n, q, front) => { const decoObjs = n.objects.filter((o) => o.deco); n.objects = [...decoObjs, ...n.objects.filter((o) => !o.deco && !front.includes(o)), ...front.filter(Boolean)]; };
  const stackTexts = (q, x, y, w, hh, extra) => { const k = Math.max(1, q.texts.length); q.texts.forEach((o, i) => place(o, x, y + (i * hh) / k, w, hh / k - 8, extra)); };
  // 1) banda de color a la izquierda con el título
  mk('Banda lateral', (n, q) => { n.objects.unshift(deco({ x: 0, y: 0, w: W * 0.36, h: H, style: { fill: th.accent } })); place(q.title, 40, 60, W * 0.36 - 70, H - 120, { style: { color: '#FFFFFF', valign: 'middle', align: 'left' } }); const m = q.media[0]; if (m) { place(m, W * 0.4, 50, W * 0.56, q.texts.length ? H * 0.5 : H - 100); stackTexts(q, W * 0.4, H * 0.58, W * 0.56, H * 0.36); } else stackTexts(q, W * 0.41, 60, W * 0.55, H - 120); order(n, q, [q.title]); });
  // 2) título arriba con barra de acento y contenido en dos columnas
  mk('Barra de acento', (n, q) => { n.objects.unshift(deco({ x: 60, y: 118, w: 120, h: 8, style: { fill: th.accent } })); place(q.title, 60, 30, W - 120, 84, { style: { valign: 'bottom', align: 'left' } }); const m = q.media[0]; if (m && q.texts.length) { stackTexts(q, 60, 150, W * 0.44, H - 190); place(m, W * 0.52, 150, W * 0.48 - 60, H - 190); } else if (m) place(m, 60, 150, W - 120, H - 190); else stackTexts(q, 60, 150, W - 120, H - 190); order(n, q, [q.title]); });
  // 3) imagen a sangre (o color) con título encima
  mk('Portada de impacto', (n, q) => { const m = q.media.find((o) => o.type === 'image'); if (m) { place(m, 0, 0, W, H); n.objects.splice(n.objects.indexOf(m), 1); n.objects.unshift(m); n.objects.splice(1, 0, deco({ x: 0, y: H * 0.55, w: W, h: H * 0.45, style: { fill: '#000000', fillOpacity: 0.55 } })); } else n.objects.unshift(deco({ x: 0, y: 0, w: W, h: H, style: { fill: th.accent } })); place(q.title, 60, H * 0.58, W - 120, H * 0.22, { style: { color: '#FFFFFF', valign: 'bottom', align: 'left', size: Math.max(36, q.title?.style?.size || 36) } }); stackTexts(q, 60, H * 0.82, W - 120, H * 0.14, { style: { color: '#FFFFFF' } }); order(n, q, [q.title, ...q.texts]); });
  // 4) centrado y limpio
  mk('Centrado', (n, q) => { place(q.title, 80, q.media.length || q.texts.length ? 40 : H * 0.35, W - 160, 90, { style: { align: 'center', valign: 'middle' } }); n.objects.unshift(deco({ x: W / 2 - 40, y: (q.media.length || q.texts.length ? 134 : H * 0.35 + 96), w: 80, h: 5, style: { fill: th.accent2 } })); const m = q.media[0]; if (m) { const k = Math.min((W - 200) / m.w, (H - 200 - (q.texts.length ? 70 : 0)) / m.h); place(m, (W - m.w * k) / 2, 160, m.w * k, m.h * k); stackTexts(q, 100, H - 90, W - 200, 70, { style: { align: 'center' } }); } else stackTexts(q, 120, 160, W - 240, H - 200, { style: { align: 'center' } }); order(n, q, [q.title]); });
  // 5) tarjetas: cada texto en su tarjeta
  if (q2(c)) mk('Tarjetas', (n, q) => { place(q.title, 60, 30, W - 120, 80, { style: { valign: 'middle', align: 'left' } }); const items = q.texts.length === 1 ? splitList(n, q.texts[0]) : q.texts; const k = Math.min(4, Math.max(1, items.length)); const gw = (W - 120 - 24 * (k - 1)) / k; items.slice(0, 4).forEach((o, i) => { n.objects.unshift(deco({ shape: 'roundRect', x: 60 + i * (gw + 24), y: 140, w: gw, h: H - 190, style: { fill: shade(th.accent, 0.82), stroke: null } })); place(o, 60 + i * (gw + 24) + 14, 160, gw - 28, H - 230, { style: { align: 'left', list: false } }); }); order(n, q, [q.title, ...items]); });
  // 6) mitad imagen, mitad texto
  if (c.media.length) mk('Mitad y mitad', (n, q) => { const m = q.media[0]; place(m, W / 2, 0, W / 2, H); if (m.type !== 'image') place(m, W / 2 + 20, 40, W / 2 - 60, H - 80); n.objects.unshift(deco({ x: 0, y: 0, w: W / 2, h: H, style: { fill: shade(th.accent, 0.88) } })); place(q.title, 50, 60, W / 2 - 100, 120, { style: { align: 'left', valign: 'bottom' } }); stackTexts(q, 50, 200, W / 2 - 100, H - 250); order(n, q, [q.title]); });
  return ideas;
}
const q2 = (c) => c.texts.length >= 2 || (c.texts.length === 1 && (c.texts[0].html || '').includes('<li'));
// un cuadro con viñetas se reparte en varios cuadros (para tarjetas)
function splitList(n, o) {
  const d = new DOMParser().parseFromString(`<body>${o.html}</body>`, 'text/html'); const lis = [...d.querySelectorAll('li')].map((li) => li.innerHTML).filter((x) => x.trim()); if (lis.length < 2) return [o];
  const objs = lis.slice(0, 4).map((html) => ({ ...clone(o), id: C.uid(), html, role: undefined }));
  n.objects.splice(n.objects.indexOf(o), 1, ...objs); return objs;
}
let ideasBody = null;
export function designerPane() {
  C.stopEditing();
  const panel = C.openPanel('designer', 'Diseñador', (ideasBody = h('div', { class: 'ap-body ds-ideas' })), () => { ideasBody = null; });
  renderIdeas(); return panel;
}
export function renderIdeas() {
  if (!ideasBody) return;
  const ideas = designIdeas();
  if (!ideas.length) { ideasBody.replaceChildren(h('p', { class: 'sp-empty' }, t('Agrega un título, texto o una imagen a la diapositiva para ver ideas de diseño.'))); return; }
  const tw = 270; const k = tw / P().size.w;
  ideasBody.replaceChildren(h('p', { class: 'sp-empty' }, t('Ideas de diseño para esta diapositiva. Haz clic en una para aplicarla.')), ...ideas.map((n) => { const mini = C.renderSlide(n, 'thumb'); mini.style.transform = `scale(${k})`; mini.style.transformOrigin = '0 0'; return h('button', { class: 'ds-idea', title: t(n.designIdea), onclick: () => applyIdea(n) }, h('div', { class: 'tframe', style: { width: `${tw}px`, height: `${P().size.h * k}px` } }, mini), h('small', {}, t(n.designIdea))); }));
}
export function applyIdea(n) {
  C.commit('Diseñador', () => { const s = C.slide(); s.objects = clone(n.objects); });
  renderIdeas();
}

// ================================================================ pestaña Dibujar (entintado)
export const PENS = [['Bolígrafo negro', '#1D2030', 3], ['Bolígrafo rojo', '#D32F2F', 3], ['Bolígrafo azul', '#1F6FD6', 3], ['Lápiz verde', '#2E9E5B', 2], ['Marcador amarillo', '#FFE600', 18, 0.45], ['Marcador verde', '#7CFC00', 18, 0.45], ['Marcador rosa', '#FF4FA3', 18, 0.45]];
let inkMode = null; let eraser = null;
export const inkActive = () => inkMode;
export function pen(i, custom) {
  stopInk();
  const [name, stroke, strokeW, strokeOpacity] = custom || PENS[i] || PENS[0];
  inkMode = { name, ink: { stroke, strokeW, ...(strokeOpacity ? { strokeOpacity } : {}) } };
  C.startTool('freehand', { ink: inkMode.ink, onEsc: () => stopInk() });
  C.shell.ribbon.setOn('inkSelect', false); C.shell.ribbon.setOn('inkEraser', false);
  PENS.forEach((_, k) => C.shell.ribbon.setOn(`pen${k}`, k === i));
  toast(tf('Dibujando con {0}. Pulsa Esc o «Seleccionar» para terminar.', t(name)));
  return inkMode;
}
export function stopInk() {
  inkMode = null; C.cancelTool(); eraser?.remove(); eraser = null;
  PENS.forEach((_, k) => C.shell.ribbon.setOn(`pen${k}`, false)); C.shell.ribbon.setOn('inkEraser', false);
}
export function startEraser() {
  stopInk();
  const layer = h('div', { class: 'draw-layer eraser-layer', tabindex: -1 }); C.stage().append(layer); eraser = layer;
  C.shell.ribbon.setOn('inkEraser', true);
  let down = false; const gone = new Set();
  const hit = (e) => { layer.style.pointerEvents = 'none'; const els = document.elementsFromPoint(e.clientX, e.clientY); layer.style.pointerEvents = ''; for (const el of els) { const ob = el.closest?.('.slide.m-edit .obj[data-id]'); if (ob) { const o = C.slide().objects.find((x) => x.id === ob.dataset.id); if (o?.ink && !gone.has(o.id)) { gone.add(o.id); ob.style.opacity = '0.15'; } return; } } };
  layer.addEventListener('pointerdown', (e) => { down = true; layer.setPointerCapture?.(e.pointerId); hit(e); });
  layer.addEventListener('pointermove', (e) => { if (down) hit(e); });
  layer.addEventListener('pointerup', () => { down = false; if (gone.size) { const ids = new Set(gone); gone.clear(); C.commit('Borrador', () => { C.slide().objects = C.slide().objects.filter((o) => !ids.has(o.id)); }); C.renderAll(); C.stage().append(layer); } });
  layer.addEventListener('keydown', (e) => { if (e.key === 'Escape') stopInk(); });
  layer.focus();
}
export function clearInk(all = false) { C.commit('Borrar entintado', () => { for (const s of all ? P().slides : [C.slide()]) s.objects = s.objects.filter((o) => !o.ink); }); }
export const penMenu = () => PENS.map(([n, c], i) => ({ label: n, swatch: [c], run: () => pen(i) }));
