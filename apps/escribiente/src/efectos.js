// Escribiente — Efectos de texto y tipografía como en Word (Inicio > Fuente > A): estilos
// prediseñados, contorno, sombra, iluminado, reflejo y relleno degradado. Todo se guarda como CSS del
// texto (text-shadow, -webkit-text-stroke, -webkit-box-reflect, background-clip:text), de donde se
// leen al guardar en .docx (w14:glow, w14:shadow, w14:reflection, w14:textOutline, w14:textFill). GPL-3.0
import { h, t } from '../../shared/office.js';

let C = null; // { editor, applySpanStyles, restoreSelection, saveSelection, shell }
export function init(ctx) { C = ctx; }

export const SHADOWS = {
  'abajo-der': { name: 'Exterior: abajo a la derecha', dx: 2, dy: 2, blur: 3 },
  abajo: { name: 'Exterior: abajo', dx: 0, dy: 3, blur: 3 },
  centro: { name: 'Exterior: centrada', dx: 0, dy: 0, blur: 5 },
  'arriba-izq': { name: 'Exterior: arriba a la izquierda', dx: -2, dy: -2, blur: 3 },
  lejana: { name: 'Exterior: lejana', dx: 4, dy: 4, blur: 2 },
};
export const GLOW_COLORS = ['#675CDC', '#4472C4', '#2E7D32', '#F28C28', '#D81B60', '#FFC000'];
export const OUTLINE_COLORS = ['#000000', '#FFFFFF', '#2F2496', '#C00000', '#2E75B6'];
export const GRADIENTS = [['#675CDC', '#2F2496'], ['#F28C28', '#C2410C'], ['#20BAC5', '#0B4F6C'], ['#FFC000', '#D81B60'], ['#9E9E9E', '#212121']];
export const REFLECTIONS = { cerca: { name: 'Reflejo cercano', gap: 0, fade: 55 }, media: { name: 'Reflejo medio', gap: 2, fade: 40 }, lejos: { name: 'Reflejo lejano', gap: 5, fade: 25 } };
// estilos prediseñados (combinan relleno, contorno, sombra e iluminado)
export const PRESETS = [
  { name: 'Relleno negro con sombra', fx: { color: '#000000', shadow: { dx: 2, dy: 2, blur: 3, color: 'rgba(0,0,0,0.35)' } } },
  { name: 'Relleno del tema con contorno blanco', fx: { color: '#675CDC', outline: { w: 0.75, color: '#FFFFFF' }, shadow: { dx: 0, dy: 0, blur: 2, color: 'rgba(0,0,0,0.5)' } } },
  { name: 'Contorno del tema, sin relleno', fx: { color: '#FFFFFF', outline: { w: 1, color: '#2F2496' } } },
  { name: 'Iluminado del tema', fx: { color: '#2F2496', glow: { r: 6, color: 'rgba(103,92,220,0.6)' } } },
  { name: 'Relleno degradado azul', fx: { grad: ['#20BAC5', '#0B4F6C'] } },
  { name: 'Relleno degradado cálido con sombra', fx: { grad: ['#FFC000', '#D81B60'], shadow: { dx: 2, dy: 2, blur: 2, color: 'rgba(0,0,0,0.3)' } } },
  { name: 'Relleno blanco con sombra lejana', fx: { color: '#FFFFFF', outline: { w: 0.5, color: '#404040' }, shadow: { dx: 4, dy: 4, blur: 2, color: 'rgba(0,0,0,0.45)' } } },
  { name: 'Relleno oscuro con reflejo', fx: { color: '#1F2130', refl: 'cerca' } },
];

// ---------------------------------------------------------------- CSS ↔ efectos
const rgbaOf = (c, a) => { const m = /^#?([0-9a-f]{6})$/i.exec(c || ''); if (!m) return c; const n = parseInt(m[1], 16); return `rgba(${n >> 16},${(n >> 8) & 255},${n & 255},${a})`; };
export function cssOf(fx) {
  const css = { textShadow: '', webkitTextStroke: '', webkitBoxReflect: '', display: '', backgroundImage: '', webkitBackgroundClip: '', backgroundClip: '' };
  const sh = [];
  if (fx.shadow) sh.push(`${fx.shadow.dx}px ${fx.shadow.dy}px ${fx.shadow.blur}px ${fx.shadow.color || 'rgba(0,0,0,0.45)'}`);
  if (fx.glow) { const c = fx.glow.color; sh.push(`0px 0px ${fx.glow.r}px ${c}`, `0px 0px ${Math.max(1, fx.glow.r / 2)}px ${c}`); }
  if (sh.length) css.textShadow = sh.join(', ');
  if (fx.outline) css.webkitTextStroke = `${fx.outline.w}pt ${fx.outline.color}`;
  if (fx.refl) { const r = REFLECTIONS[fx.refl] || REFLECTIONS.cerca; css.display = 'inline-block'; css.webkitBoxReflect = `below ${r.gap}px linear-gradient(transparent ${100 - r.fade}%, rgba(255, 255, 255, 0.45))`; }
  if (fx.grad) { css.backgroundImage = `linear-gradient(${fx.grad[0]}, ${fx.grad[1]})`; css.webkitBackgroundClip = 'text'; css.backgroundClip = 'text'; css.color = 'transparent'; }
  else if (fx.color) css.color = fx.color;
  return css;
}
const COLOR_RE = /(rgba?\([^)]*\)|#[0-9a-f]{3,8}|transparent|[a-z]+)/i;
const hex6 = (c) => {
  if (!c) return null; let m = /^#([0-9a-f]{6})/i.exec(c); if (m) return m[1].toUpperCase();
  m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(c); if (m) return `${m[1]}${m[1]}${m[2]}${m[2]}${m[3]}${m[3]}`.toUpperCase();
  m = /rgba?\(\s*(\d+)[ ,]+(\d+)[ ,]+(\d+)/i.exec(c); if (m) return [m[1], m[2], m[3]].map((x) => Number(x).toString(16).padStart(2, '0')).join('').toUpperCase();
  if (/^white$/i.test(c)) return 'FFFFFF'; if (/^black$/i.test(c)) return '000000'; return null;
};
const alphaOf = (c) => { const m = /rgba\([^)]*?,\s*([\d.]+)\s*\)|rgba?\([^)]*\/\s*([\d.]+)/i.exec(c || ''); return m ? Number(m[1] ?? m[2]) : 1; };
// lee los efectos de un estilo CSS (style de un elemento)
export function fxOf(st) {
  if (!st) return null;
  const fx = {};
  const ts = st.textShadow && st.textShadow !== 'none' ? st.textShadow : '';
  if (ts && !/#fff\b|255, 255, 255\) -?1px -?1px 0/i.test(ts)) {
    // separa las sombras por comas que no estén dentro de paréntesis
    const parts = []; let depth = 0; let cur = '';
    for (const ch of ts) { if (ch === '(') depth++; if (ch === ')') depth--; if (ch === ',' && !depth) { parts.push(cur); cur = ''; } else cur += ch; }
    parts.push(cur);
    for (const p of parts) {
      const color = (/rgba?\([^)]*\)|#[0-9a-f]{3,8}\b/i.exec(p) || [])[0] || (/\b(?!px\b|pt\b)[a-z]{3,}\b/i.exec(p.replace(/rgba?\([^)]*\)/gi, '')) || [])[0] || 'rgba(0,0,0,0.45)';
      const nums = (p.replace(/rgba?\([^)]*\)/i, '').match(/-?[\d.]+(?=px|pt|\b)/g) || []).map(Number);
      const [dx = 0, dy = 0, blur = 0] = nums;
      if (!dx && !dy) { if (blur >= 3 || fx.glow) { if (!fx.glow) fx.glow = { r: blur, color }; } else fx.shadow = { dx, dy, blur, color }; } else if (!fx.shadow) fx.shadow = { dx, dy, blur, color };
    }
  }
  const sw = st.webkitTextStroke || ''; const swW = parseFloat(st.webkitTextStrokeWidth || sw);
  if (swW > 0) { const m = /(pt|px)/.exec(st.webkitTextStrokeWidth || sw); fx.outline = { w: m?.[1] === 'px' ? swW * 0.75 : swW, color: (COLOR_RE.exec((st.webkitTextStrokeColor || sw).replace(/[\d.]+(px|pt)/, '')) || [])[1] || '#000000' }; }
  if (st.webkitBoxReflect && st.webkitBoxReflect !== 'none') { const g = parseFloat(/below\s+(-?[\d.]+)px/.exec(st.webkitBoxReflect)?.[1] || '0'); fx.refl = g >= 4 ? 'lejos' : g >= 1 ? 'media' : 'cerca'; }
  const bi = st.backgroundImage || '';
  if (/linear-gradient/.test(bi) && /text/.test(st.webkitBackgroundClip || st.backgroundClip || '')) { const cs = bi.match(/rgba?\([^)]*\)|#[0-9a-f]{3,8}/gi) || []; if (cs.length >= 2) fx.grad = [cs[0], cs[cs.length - 1]]; }
  return Object.keys(fx).length ? fx : null;
}
// XML de Word 2010 (w14) para los efectos, en el orden del esquema
export function w14Xml(fx) {
  if (!fx) return '';
  const clr = (c, a = alphaOf(c)) => `<w14:srgbClr w14:val="${hex6(c) || '000000'}">${a < 1 ? `<w14:alpha w14:val="${Math.round((1 - a) * 100000)}"/>` : ''}</w14:srgbClr>`;
  let o = '';
  if (fx.glow) o += `<w14:glow w14:rad="${Math.round(fx.glow.r * 0.75 * 12700)}">${clr(fx.glow.color)}</w14:glow>`;
  if (fx.shadow) {
    const { dx, dy, blur } = fx.shadow; const dist = Math.round(Math.hypot(dx, dy) * 0.75 * 12700); const dir = Math.round((((Math.atan2(dy, dx) * 180) / Math.PI + 360) % 360) * 60000);
    o += `<w14:shadow w14:blurRad="${Math.round(blur * 0.75 * 12700)}" w14:dist="${dist}" w14:dir="${dir}" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl">${clr(fx.shadow.color)}</w14:shadow>`;
  }
  if (fx.refl) { const r = REFLECTIONS[fx.refl] || REFLECTIONS.cerca; o += `<w14:reflection w14:blurRad="6350" w14:stA="${r.fade * 1000}" w14:stPos="0" w14:endA="300" w14:endPos="${r.fade * 1000}" w14:dist="${Math.round(r.gap * 0.75 * 12700)}" w14:dir="5400000" w14:fadeDir="5400000" w14:sx="100000" w14:sy="-100000" w14:kx="0" w14:ky="0" w14:algn="bl"/>`; }
  if (fx.outline) o += `<w14:textOutline w14:w="${Math.round(fx.outline.w * 12700)}" w14:cap="flat" w14:cmpd="sng" w14:algn="ctr"><w14:solidFill>${clr(fx.outline.color, 1)}</w14:solidFill><w14:prstDash w14:val="solid"/><w14:round/></w14:textOutline>`;
  if (fx.grad) o += `<w14:textFill><w14:gradFill><w14:gsLst><w14:gs w14:pos="0">${clr(fx.grad[0], 1)}</w14:gs><w14:gs w14:pos="100000">${clr(fx.grad[1], 1)}</w14:gs></w14:gsLst><w14:lin w14:ang="5400000" w14:scaled="0"/></w14:gradFill></w14:textFill>`;
  return o;
}
// efectos de Word (rPr con w14) → CSS del texto
export function cssFromW14(rPr) {
  const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
  const g = (n) => rPr?.getElementsByTagNameNS(W14, n)[0];
  const A = (el, a) => el?.getAttributeNS(W14, a) ?? el?.getAttribute(`w14:${a}`);
  const colorOf = (el) => { const c = el?.getElementsByTagNameNS(W14, 'srgbClr')[0]; if (!c) { const s = el?.getElementsByTagNameNS(W14, 'schemeClr')[0]; return s ? '#4472C4' : null; } const al = c.getElementsByTagNameNS(W14, 'alpha')[0]; const a = al ? 1 - Number(A(al, 'val')) / 100000 : 1; const hx = `#${A(c, 'val')}`; return a < 1 ? rgbaOf(hx, +a.toFixed(2)) : hx; };
  const fx = {};
  const gl = g('glow'); if (gl) fx.glow = { r: Math.round(Number(A(gl, 'rad') || 0) / 12700 / 0.75), color: colorOf(gl) || 'rgba(103,92,220,0.6)' };
  const sh = g('shadow'); if (sh) { const d = Number(A(sh, 'dist') || 0) / 12700 / 0.75; const ang = (Number(A(sh, 'dir') || 0) / 60000) * Math.PI / 180; fx.shadow = { dx: Math.round(Math.cos(ang) * d), dy: Math.round(Math.sin(ang) * d), blur: Math.round(Number(A(sh, 'blurRad') || 0) / 12700 / 0.75), color: colorOf(sh) || 'rgba(0,0,0,0.45)' }; }
  const rf = g('reflection'); if (rf) { const d = Number(A(rf, 'dist') || 0) / 12700 / 0.75; fx.refl = d >= 4 ? 'lejos' : d >= 1 ? 'media' : 'cerca'; }
  const ol = g('textOutline'); if (ol && !ol.getElementsByTagNameNS(W14, 'noFill')[0]) fx.outline = { w: +(Number(A(ol, 'w') || 9525) / 12700).toFixed(2), color: colorOf(ol) || '#000000' };
  const tf = g('textFill'); const gs = tf ? [...tf.getElementsByTagNameNS(W14, 'gs')] : [];
  if (gs.length >= 2) fx.grad = [colorOf(gs[0]), colorOf(gs[gs.length - 1])];
  if (!Object.keys(fx).length) return '';
  const css = cssOf(fx);
  const kebab = (k) => k.replace(/[A-Z]/g, (m) => `-${m.toLowerCase()}`).replace(/^webkit/, '-webkit');
  return Object.entries(css).filter(([k, v]) => v && !(k === 'color' && !fx.grad)).map(([k, v]) => `${kebab(k)}:${v}`).join(';');
}

// ---------------------------------------------------------------- aplicar
function currentFx() {
  C.restoreSelection(); const s = getSelection(); let n = s.rangeCount ? s.getRangeAt(0).startContainer : null; if (n?.nodeType === 3) n = n.parentElement;
  for (let x = n; x && x !== C.editor; x = x.parentElement) { const f = fxOf(x.style); if (f) return f; }
  return {};
}
export function apply(change) {
  const cur = currentFx(); const fx = change === null ? {} : { ...cur, ...change };
  for (const k of Object.keys(fx)) if (fx[k] == null) delete fx[k];
  const css = cssOf(fx);
  if (!fx.grad && !fx.color) delete css.color;
  if (change === null || (cur.grad && !fx.grad)) css.color = css.color || '';
  C.applySpanStyles(css);
}
export const clear = () => apply(null);
export function applyPreset(i) { const p = PRESETS[i]; if (!p) return; apply({ shadow: null, glow: null, outline: null, refl: null, grad: null, ...p.fx }); }

// ---------------------------------------------------------------- panel del menú
const sample = (fx, label) => h('button', { class: 'fx-s', title: t(label), 'aria-label': t(label), onclick: () => { document.querySelector('.dropdown')?.remove(); apply(fx); } },
  h('span', { style: Object.fromEntries(Object.entries(cssOf({ color: '#1F2130', ...fx })).filter(([, v]) => v !== '').map(([k, v]) => [k, v])) }, 'A'));
export function panel() {
  const box = h('div', { class: 'fx-panel' });
  const sec = (title, ...kids) => box.append(h('div', { class: 'hdr' }, t(title)), h('div', { class: 'fx-row' }, ...kids));
  sec('Estilos de texto', ...PRESETS.map((p, i) => { const b = sample(p.fx, p.name); b.onclick = () => { document.querySelector('.dropdown')?.remove(); applyPreset(i); }; return b; }));
  sec('Contorno', ...OUTLINE_COLORS.map((c) => sample({ outline: { w: 0.75, color: c } }, 'Contorno')), sample({ outline: null }, 'Sin contorno'));
  sec('Sombra', ...Object.entries(SHADOWS).map(([, s]) => sample({ shadow: { dx: s.dx, dy: s.dy, blur: s.blur, color: 'rgba(0,0,0,0.45)' } }, s.name)), sample({ shadow: null }, 'Sin sombra'));
  sec('Iluminado', ...GLOW_COLORS.map((c) => sample({ glow: { r: 6, color: rgbaOf(c, 0.6) } }, 'Iluminado')), sample({ glow: null }, 'Sin iluminado'));
  sec('Reflejo', ...Object.entries(REFLECTIONS).map(([k, r]) => sample({ refl: k }, r.name)), sample({ refl: null }, 'Sin reflejo'));
  sec('Relleno degradado', ...GRADIENTS.map((g) => sample({ grad: g }, 'Relleno degradado')), sample({ grad: null }, 'Sin degradado'));
  box.append(h('hr'), h('button', { class: 'mi', onclick: () => { document.querySelector('.dropdown')?.remove(); clear(); } }, t('Borrar efectos de texto')));
  return box;
}
