// Impresiona — fase 3 de PowerPoint: animaciones de entrada, énfasis y salida con opciones de efecto
// (dirección, repetición, texto por párrafos), desencadenadores (al hacer clic en otro objeto), copiar
// animación, más transiciones con dirección y avance automático; y todo eso escrito en el .pptx como
// animaciones y transiciones de PowerPoint de verdad (p:timing y p:transition). GPL-3.0
import { toast } from '../../shared/office.js';

// ---------------------------------------------------------------- catálogo
export const ENTR = [['appear', 'Aparecer'], ['fade', 'Desvanecer'], ['fly', 'Desplazar hacia dentro'], ['float', 'Flotar hacia dentro'], ['split', 'Dividir'], ['wipe', 'Barrido'], ['zoom', 'Acercar'], ['wheel', 'Rueda'], ['bounce', 'Rebote']];
export const EMPH = [['pulse', 'Pulso'], ['spin', 'Girar'], ['grow', 'Aumentar o reducir'], ['teeter', 'Balancín'], ['blink', 'Parpadeo'], ['transparency', 'Transparencia']];
export const EXIT = [['fadeOut', 'Desvanecer'], ['flyOut', 'Desplazar hacia fuera'], ['floatOut', 'Flotar hacia fuera'], ['wipeOut', 'Barrido'], ['zoomOut', 'Alejar'], ['splitOut', 'Dividir']];
export const EMPH_TYPES = EMPH.map(([k]) => k);
export const EXIT_TYPES = EXIT.map(([k]) => k);
export const ENTR_TYPES = ENTR.map(([k]) => k);
export const classOf = (type) => (EMPH_TYPES.includes(type) ? 'emph' : EXIT_TYPES.includes(type) ? 'exit' : ENTR_TYPES.includes(type) ? 'entr' : /^path/.test(type) ? 'path' : '');
// opciones de efecto (dirección) de cada tipo
const SIDES = [['bottom', 'Desde abajo'], ['top', 'Desde arriba'], ['left', 'Desde la izquierda'], ['right', 'Desde la derecha']];
const SIDES_OUT = [['bottom', 'Hacia abajo'], ['top', 'Hacia arriba'], ['left', 'Hacia la izquierda'], ['right', 'Hacia la derecha']];
const ORIENT = [['vertical', 'Vertical'], ['horizontal', 'Horizontal']];
export const DIRS = { fly: SIDES, float: [['bottom', 'Hacia arriba'], ['top', 'Hacia abajo']], wipe: SIDES, split: ORIENT, flyOut: SIDES_OUT, floatOut: [['top', 'Hacia arriba'], ['bottom', 'Hacia abajo']], wipeOut: SIDES_OUT, splitOut: ORIENT, spin: [['cw', 'En el sentido de las agujas del reloj'], ['ccw', 'En sentido contrario']], grow: [['150', 'Más grande (150 %)'], ['200', 'Mucho más grande (200 %)'], ['50', 'Más pequeño (50 %)']] };
export const defaultDir = (type) => DIRS[type]?.[0][0];

// ---------------------------------------------------------------- reproducción (Web Animations)
const V = { bottom: [0, 1], top: [0, -1], left: [-1, 0], right: [1, 0] };
const inset = { bottom: 'inset(100% 0 0 0)', top: 'inset(0 0 100% 0)', left: 'inset(0 100% 0 0)', right: 'inset(0 0 0 100%)' };
// fotogramas de cada efecto; base = la transformación propia del objeto (giro, volteo)
export function frames(type, dir, base = '') {
  const d = dir || defaultDir(type); const tf = (x) => `${x} ${base}`.trim();
  const flyFrom = () => { const [x, y] = V[d] || V.bottom; return tf(`translate(${x * 900}px, ${y * 700}px)`); };
  switch (type) {
    case 'fade': return [{ opacity: 0 }, { opacity: 1 }];
    case 'fly': return [{ transform: flyFrom() }, { transform: tf('') }];
    case 'float': return [{ opacity: 0, transform: tf(`translateY(${d === 'top' ? -70 : 70}px)`) }, { opacity: 1, transform: tf('') }];
    case 'split': return [{ clipPath: d === 'horizontal' ? 'inset(50% 0 50% 0)' : 'inset(0 50% 0 50%)' }, { clipPath: 'inset(0 0 0 0)' }];
    case 'wipe': return [{ clipPath: inset[d] || inset.bottom }, { clipPath: 'inset(0 0 0 0)' }];
    case 'zoom': return [{ opacity: 0, transform: tf('scale(.3)') }, { opacity: 1, transform: tf('') }];
    case 'wheel': return [{ opacity: 0, transform: tf('rotate(-200deg) scale(.4)') }, { opacity: 1, transform: tf('') }];
    case 'bounce': return [{ opacity: 0, transform: tf('translateY(-420px)'), offset: 0 }, { opacity: 1, transform: tf(''), offset: 0.55, easing: 'ease-out' }, { transform: tf('translateY(-60px)'), offset: 0.72, easing: 'ease-in' }, { transform: tf(''), offset: 0.86, easing: 'ease-out' }, { transform: tf('translateY(-14px)'), offset: 0.93, easing: 'ease-in' }, { transform: tf(''), offset: 1 }];
    case 'fadeOut': return [{ opacity: 1 }, { opacity: 0 }];
    case 'flyOut': return [{ transform: tf('') }, { transform: flyFrom() }];
    case 'floatOut': return [{ opacity: 1, transform: tf('') }, { opacity: 0, transform: tf(`translateY(${d === 'bottom' ? 70 : -70}px)`) }];
    case 'wipeOut': return [{ clipPath: 'inset(0 0 0 0)' }, { clipPath: inset[{ bottom: 'top', top: 'bottom', left: 'right', right: 'left' }[d] || 'top'] }];
    case 'zoomOut': return [{ opacity: 1, transform: tf('') }, { opacity: 0, transform: tf('scale(.3)') }];
    case 'splitOut': return [{ clipPath: 'inset(0 0 0 0)' }, { clipPath: d === 'horizontal' ? 'inset(50% 0 50% 0)' : 'inset(0 50% 0 50%)' }];
    case 'pulse': return [{ transform: tf('') }, { transform: tf('scale(1.1)') }, { transform: tf('') }];
    case 'spin': return [{ transform: tf('rotate(0deg)') }, { transform: tf(`rotate(${d === 'ccw' ? -360 : 360}deg)`) }];
    case 'grow': return [{ transform: tf('') }, { transform: tf(`scale(${(Number(d) || 150) / 100})`) }];
    case 'teeter': return [0, 6, -6, 6, -6, 0].map((a) => ({ transform: tf(`rotate(${a}deg)`) }));
    case 'blink': return [{ opacity: 1 }, { opacity: 0, offset: 0.5 }, { opacity: 1 }];
    case 'transparency': return [{ opacity: 1 }, { opacity: 0.5 }];
    default: return [{ opacity: 1 }, { opacity: 1 }];
  }
}
const KEEP = ['grow', 'transparency']; // énfasis que se quedan al terminar
const parasOf = (el) => { const tin = el.querySelector('.tin'); if (!tin) return []; const l = [...tin.querySelectorAll(':scope > p, :scope > div, :scope > ul > li, :scope > ol > li, :scope > h1, :scope > h2')]; return l.length > 1 ? l : []; };
// reproduce el efecto de un objeto; devuelve cuánto dura en segundos
export function playEl(o, el, startAt = 0, animate = true) {
  const a = o.anim; const cls = classOf(a.type); const dur = Number(a.dur) || 0.6; const rep = Math.max(1, Number(a.repeat) || 1);
  const base = el.style.transform || '';
  if (!animate) {
    if (cls === 'entr') el.classList.remove('anim-wait');
    if (cls === 'exit') el.classList.add('gone');
    if (cls === 'emph' && KEEP.includes(a.type)) { const f = frames(a.type, a.dir, base).at(-1); Object.assign(el.style, { transform: f.transform ?? el.style.transform, opacity: f.opacity ?? '' }); }
    return 0;
  }
  const opts = { duration: dur * 1000, delay: startAt * 1000, iterations: rep, easing: a.type === 'bounce' ? 'linear' : 'ease-out', fill: cls === 'exit' || KEEP.includes(a.type) ? 'both' : 'backwards' };
  if (a.type === 'appear') { setTimeout(() => el.classList.remove('anim-wait'), startAt * 1000); return 0; }
  const paras = a.by === 'para' && cls !== 'emph' ? parasOf(el) : [];
  if (cls === 'entr') el.classList.remove('anim-wait');
  if (paras.length) {
    const step = dur * 0.7;
    paras.forEach((p, k) => p.animate(frames(a.type, a.dir, ''), { ...opts, fill: cls === 'exit' ? 'both' : 'backwards', delay: (startAt + k * step) * 1000 }));
    const total = startAt + (paras.length - 1) * step + dur * rep;
    if (cls === 'exit') setTimeout(() => el.classList.add('gone'), total * 1000);
    return (paras.length - 1) * step + dur * rep;
  }
  const an = el.animate(frames(a.type, a.dir, base), opts);
  if (cls === 'exit') an.finished.then(() => el.classList.add('gone')).catch(() => {});
  return dur * rep;
}

// ---------------------------------------------------------------- desencadenadores
// objetos cuya animación empieza al hacer clic en otro objeto (no entran en la secuencia de clics)
export const triggered = (slide, id) => slide.objects.filter((o) => o.anim?.trigger === id && o.anim.type && o.anim.type !== 'none').sort((a, b) => (a.anim.order || 0) - (b.anim.order || 0));
export const triggerIds = (slide) => new Set(slide.objects.filter((o) => o.anim?.trigger && o.anim.type !== 'none').map((o) => o.anim.trigger));

// ---------------------------------------------------------------- copiar animación
let painter = null;
export const painterActive = () => !!painter;
export function startPainter(o) { if (!o?.anim || o.anim.type === 'none') { toast('El objeto seleccionado no tiene animación.'); return false; } painter = JSON.parse(JSON.stringify(o.anim)); delete painter.order; delete painter.trigger; toast('Haz clic en el objeto al que quieres copiarle la animación.'); return true; }
export function takePainter() { const p = painter; painter = null; return p; }
export function stopPainter() { painter = null; }

// ---------------------------------------------------------------- transiciones
export const TRANS = [['none', 'Ninguna'], ['morph', 'Transformación'], ['fade', 'Desvanecer'], ['push', 'Empujar'], ['wipe', 'Barrido'], ['split', 'Dividir'], ['uncover', 'Revelar'], ['cover', 'Cubrir'], ['shape', 'Forma (círculo)'], ['dissolve', 'Disolver'], ['flash', 'Destello'], ['zoom', 'Zoom'], ['cube', 'Cubo'], ['flip', 'Voltear'], ['gallery', 'Galería']];
export const TRANS_DIRS = { push: SIDES, wipe: SIDES, cover: SIDES, uncover: SIDES, split: ORIENT, flip: [['right', 'Derecha'], ['left', 'Izquierda']], gallery: [['right', 'Desde la derecha'], ['left', 'Desde la izquierda']], cube: [['right', 'Desde la derecha'], ['left', 'Desde la izquierda']] };
const opp = { left: 'right', right: 'left', top: 'bottom', bottom: 'top' };
// anima la entrada de la diapositiva nueva (layer) sobre las anteriores (old)
export function transition(layer, old, type, dir, ms, fwd = true) {
  let d = dir || TRANS_DIRS[type]?.[0][0] || 'right'; if (!fwd && V[d]) d = opp[d];
  const [vx, vy] = V[d] || V.right; const o = { duration: ms, easing: 'cubic-bezier(.3,.7,.2,1)', fill: 'both' };
  const pct = (x, y) => `translate(${x * 100}%, ${y * 100}%)`;
  const oldAll = (kf, op = o) => old.forEach((l) => l.animate(kf, op));
  switch (type) {
    case 'fade': layer.animate([{ opacity: 0 }, { opacity: 1 }], o); break;
    case 'dissolve': layer.animate([{ opacity: 0 }, { opacity: 1 }], { ...o, easing: 'steps(9, end)' }); break;
    case 'push': layer.animate([{ transform: pct(vx, vy) }, { transform: 'none' }], o); oldAll([{ transform: 'none' }, { transform: pct(-vx, -vy) }]); break;
    case 'cover': layer.animate([{ transform: pct(vx, vy) }, { transform: 'none' }], o); break;
    case 'uncover': old.forEach((l) => { l.style.zIndex = '2'; }); oldAll([{ transform: 'none' }, { transform: pct(-vx, -vy) }]); break;
    case 'wipe': layer.animate([{ clipPath: inset[d] ? { bottom: 'inset(100% 0 0 0)', top: 'inset(0 0 100% 0)', left: 'inset(0 100% 0 0)', right: 'inset(0 0 0 100%)' }[d] : 'inset(0 0 0 100%)' }, { clipPath: 'inset(0 0 0 0)' }], { ...o, easing: 'ease-in-out' }); break;
    case 'split': layer.animate([{ clipPath: d === 'horizontal' ? 'inset(50% 0 50% 0)' : 'inset(0 50% 0 50%)' }, { clipPath: 'inset(0 0 0 0)' }], { ...o, easing: 'ease-in-out' }); break;
    case 'shape': layer.animate([{ clipPath: 'circle(0% at 50% 50%)' }, { clipPath: 'circle(75% at 50% 50%)' }], { ...o, easing: 'ease-in' }); break;
    case 'flash': layer.animate([{ opacity: 0, filter: 'brightness(4)' }, { opacity: 1, filter: 'brightness(4)', offset: 0.35 }, { opacity: 1, filter: 'brightness(1)' }], o); break;
    case 'zoom': layer.animate([{ transform: 'scale(.6)', opacity: 0 }, { transform: 'none', opacity: 1 }], o); break;
    case 'cube': { const s = vx >= 0 ? 1 : -1; layer.style.transformOrigin = s > 0 ? 'left center' : 'right center'; layer.animate([{ transform: `perspective(1600px) translateX(${s * 100}%) rotateY(${s * 90}deg)` }, { transform: 'perspective(1600px) none' }], o); old.forEach((l) => { l.style.transformOrigin = s > 0 ? 'right center' : 'left center'; }); oldAll([{ transform: 'perspective(1600px) none' }, { transform: `perspective(1600px) translateX(${-s * 100}%) rotateY(${-s * 90}deg)` }]); break; }
    case 'flip': { const s = d === 'left' ? -1 : 1; oldAll([{ transform: 'perspective(1600px) rotateY(0deg)' }, { transform: `perspective(1600px) rotateY(${s * 90}deg)` }], { duration: ms / 2, easing: 'ease-in', fill: 'forwards' }); layer.animate([{ transform: `perspective(1600px) rotateY(${-s * 90}deg)`, opacity: 1 }, { transform: 'perspective(1600px) rotateY(0deg)' }], { duration: ms / 2, delay: ms / 2, easing: 'ease-out', fill: 'both' }); break; }
    case 'gallery': layer.animate([{ transform: `${pct(vx, 0)} scale(.75)` }, { transform: `${pct(vx * 0.12, 0)} scale(.75)`, offset: 0.55 }, { transform: 'none' }], o); oldAll([{ transform: 'none' }, { transform: `${pct(-vx * 0.12, 0)} scale(.75)`, offset: 0.45 }, { transform: `${pct(-vx, 0)} scale(.75)` }]); break;
    default: break;
  }
}

// ---------------------------------------------------------------- PowerPoint: p:transition
const SIDE_PPT = { left: 'r', right: 'l', top: 'd', bottom: 'u' }; // "desde la izquierda" = se mueve hacia la derecha
export function pptxTransition(s) {
  const tr = s.transition || {}; const type = tr.type || 'none'; const ms = Math.round((Number(tr.dur) || 0.6) * 1000);
  const adv = `${s.noClick ? ' advClick="0"' : ''}${s.advanceAfter > 0 ? ` advTm="${Math.round(s.advanceAfter * 1000)}"` : ''}`;
  if (type === 'none') return adv ? `<p:transition${adv}/>` : '';
  const spd = ms <= 500 ? 'fast' : ms <= 900 ? 'med' : 'slow';
  const d = tr.dir || TRANS_DIRS[type]?.[0][0];
  const base = { fade: '<p:fade/>', dissolve: '<p:dissolve/>', push: `<p:push dir="${SIDE_PPT[d] || 'l'}"/>`, cover: `<p:cover dir="${SIDE_PPT[d] || 'l'}"/>`, uncover: `<p:pull dir="${SIDE_PPT[d] || 'l'}"/>`, wipe: `<p:wipe dir="${SIDE_PPT[d] || 'l'}"/>`, split: `<p:split orient="${d === 'horizontal' ? 'horz' : 'vert'}" dir="out"/>`, shape: '<p:circle/>', zoom: '<p:zoom/>' }[type];
  if (base) return `<p:transition spd="${spd}"${adv}>${base}</p:transition>`;
  // transiciones de PowerPoint 2010 y posteriores, con una de respaldo para programas antiguos
  const p14 = { flash: '<p14:flash/>', flip: `<p14:flip dir="${d === 'left' ? 'l' : 'r'}"/>`, gallery: `<p14:gallery dir="${d === 'left' ? 'r' : 'l'}"/>`, cube: `<p14:prism dir="${d === 'left' ? 'r' : 'l'}"/>` }[type];
  const fb = `<mc:Fallback><p:transition spd="${spd}"${adv}><p:fade/></p:transition></mc:Fallback>`;
  if (type === 'morph') return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p159"><p:transition spd="slow" p14:dur="${ms}"${adv}><p159:morph option="byObject"/></p:transition></mc:Choice>${fb}</mc:AlternateContent>`;
  if (p14) return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:transition spd="${spd}" p14:dur="${ms}"${adv}>${p14}</p:transition></mc:Choice>${fb}</mc:AlternateContent>`;
  return `<p:transition spd="${spd}"${adv}><p:fade/></p:transition>`;
}

// ---------------------------------------------------------------- PowerPoint: p:timing (animaciones)
const PRESET = { appear: 1, fade: 10, fly: 2, float: 42, split: 16, wipe: 22, zoom: 53, wheel: 21, bounce: 26, fadeOut: 10, flyOut: 2, floatOut: 42, wipeOut: 22, zoomOut: 53, splitOut: 16, pulse: 26, spin: 8, grow: 6, teeter: 32, blink: 35, transparency: 9 };
const SUB = { bottom: 4, top: 1, left: 8, right: 2 };
const WIPE_IN = { bottom: 'up', top: 'down', left: 'right', right: 'left' };
const WIPE_OUT = { bottom: 'down', top: 'up', left: 'left', right: 'right' };
// pathPoints: función de show.js (puntos de la trayectoria en px); size: tamaño de la diapositiva
export function pptxTiming(slide, spids, { size, pathPoints, steps }) {
  let id = 2; const nid = () => ++id;
  const anims = slide.objects.filter((o) => o.anim?.type && o.anim.type !== 'none' && spids.has(o.id));
  if (!anims.length) return '';
  const tgt = (o) => `<p:tgtEl><p:spTgt spid="${spids.get(o.id)}"/></p:tgtEl>`;
  const setVis = (o, vis, delay = 0) => `<p:set><p:cBhvr><p:cTn id="${nid()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst></p:cTn>${tgt(o)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${vis}"/></p:to></p:set>`;
  const eff = (o, inOut, filter, ms, extra = '') => `<p:animEffect transition="${inOut}" filter="${filter}"><p:cBhvr><p:cTn id="${nid()}" dur="${ms}"${extra}/>${tgt(o)}</p:cBhvr></p:animEffect>`;
  const prop = (o, attr, a, b, ms) => `<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="${nid()}" dur="${ms}" fill="hold"/>${tgt(o)}<p:attrNameLst><p:attrName>${attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="${a}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="${b}"/></p:val></p:tav></p:tavLst></p:anim>`;
  const behaviors = (o) => {
    const a = o.anim; const ms = Math.round((Number(a.dur) || 0.6) * 1000); const d = a.dir || defaultDir(a.type);
    const fly = { bottom: ['ppt_y', '1+#ppt_h/2', '#ppt_y'], top: ['ppt_y', '0-#ppt_h/2', '#ppt_y'], left: ['ppt_x', '0-#ppt_w/2', '#ppt_x'], right: ['ppt_x', '1+#ppt_w/2', '#ppt_x'] }[d] || ['ppt_y', '1+#ppt_h/2', '#ppt_y'];
    switch (a.type) {
      case 'appear': return setVis(o, 'visible');
      case 'fade': return setVis(o, 'visible') + eff(o, 'in', 'fade', ms);
      case 'fly': return setVis(o, 'visible') + prop(o, fly[0], fly[1], fly[2], ms);
      case 'float': return setVis(o, 'visible') + eff(o, 'in', 'fade', ms) + prop(o, 'ppt_y', d === 'top' ? '#ppt_y-.1' : '#ppt_y+.1', '#ppt_y', ms);
      case 'split': return setVis(o, 'visible') + eff(o, 'in', d === 'horizontal' ? 'barn(outHorizontal)' : 'barn(outVertical)', ms);
      case 'wipe': return setVis(o, 'visible') + eff(o, 'in', `wipe(${WIPE_IN[d] || 'up'})`, ms);
      case 'zoom': return setVis(o, 'visible') + prop(o, 'ppt_w', '0', '#ppt_w', ms) + prop(o, 'ppt_h', '0', '#ppt_h', ms) + eff(o, 'in', 'fade', ms);
      case 'wheel': return setVis(o, 'visible') + eff(o, 'in', 'wheel(1)', ms);
      case 'bounce': return setVis(o, 'visible') + prop(o, 'ppt_y', '#ppt_y-.25', '#ppt_y', ms) + eff(o, 'in', 'fade', Math.round(ms / 2));
      case 'fadeOut': return eff(o, 'out', 'fade', ms) + setVis(o, 'hidden', ms - 1);
      case 'flyOut': return prop(o, fly[0], fly[2], { ppt_y: d === 'top' ? '0-#ppt_h/2' : '1+#ppt_h/2', ppt_x: d === 'left' ? '0-#ppt_w/2' : '1+#ppt_w/2' }[fly[0]], ms) + setVis(o, 'hidden', ms - 1);
      case 'floatOut': return eff(o, 'out', 'fade', ms) + prop(o, 'ppt_y', '#ppt_y', d === 'bottom' ? '#ppt_y+.1' : '#ppt_y-.1', ms) + setVis(o, 'hidden', ms - 1);
      case 'wipeOut': return eff(o, 'out', `wipe(${WIPE_OUT[d] || 'up'})`, ms) + setVis(o, 'hidden', ms - 1);
      case 'zoomOut': return prop(o, 'ppt_w', '#ppt_w', '0', ms) + prop(o, 'ppt_h', '#ppt_h', '0', ms) + eff(o, 'out', 'fade', ms) + setVis(o, 'hidden', ms - 1);
      case 'splitOut': return eff(o, 'out', d === 'horizontal' ? 'barn(inHorizontal)' : 'barn(inVertical)', ms) + setVis(o, 'hidden', ms - 1);
      case 'spin': return `<p:animRot by="${d === 'ccw' ? -21600000 : 21600000}"><p:cBhvr><p:cTn id="${nid()}" dur="${ms}" fill="hold"/>${tgt(o)}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>`;
      case 'grow': { const k = (Number(d) || 150) * 1000; return `<p:animScale><p:cBhvr><p:cTn id="${nid()}" dur="${ms}" fill="hold"/>${tgt(o)}</p:cBhvr><p:by x="${k}" y="${k}"/></p:animScale>`; }
      case 'pulse': return `<p:animScale><p:cBhvr><p:cTn id="${nid()}" dur="${Math.round(ms / 2)}" autoRev="1" fill="hold"/>${tgt(o)}</p:cBhvr><p:by x="110000" y="110000"/></p:animScale>`;
      case 'teeter': return `<p:animRot by="360000"><p:cBhvr><p:cTn id="${nid()}" dur="${Math.round(ms / 4)}" autoRev="1" repeatCount="2000" fill="hold"/>${tgt(o)}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>`;
      case 'blink': return eff(o, 'out', 'fade', Math.round(ms / 2), ' autoRev="1"');
      case 'transparency': return `<p:set><p:cBhvr><p:cTn id="${nid()}" dur="${ms}" fill="hold"/>${tgt(o)}<p:attrNameLst><p:attrName>style.opacity</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="0.5"/></p:to></p:set>`;
      default: {
        if (/^path/.test(a.type) && pathPoints) { const pts = pathPoints(a.type, Number(a.dist) || 200); const p = pts.map(([x, y], k) => `${k ? 'L' : 'M'} ${(x / size.w).toFixed(4)} ${(y / size.h).toFixed(4)}`).join(' '); return `<p:animMotion origin="layout" path="${p} E" pathEditMode="relative" ptsTypes=""><p:cBhvr><p:cTn id="${nid()}" dur="${ms}" fill="hold"/>${tgt(o)}<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>`; }
        return setVis(o, 'visible');
      }
    }
  };
  const cls = (o) => ({ entr: 'entr', exit: 'exit', emph: 'emph', path: 'path' })[classOf(o.anim.type)] || 'entr';
  const effect = (o, node) => { const a = o.anim; const rep = Number(a.repeat) > 1 ? ` repeatCount="${Number(a.repeat) * 1000}"` : ''; const sub = SUB[a.dir || defaultDir(a.type)] ?? 0; const cid = nid(); return `<p:par><p:cTn id="${cid}" presetID="${PRESET[a.type] ?? 0}" presetClass="${cls(o)}" presetSubtype="${/^(fly|wipe|flyOut|wipeOut)$/.test(a.type) ? sub : 0}"${rep} fill="hold" grpId="0" nodeType="${node}"><p:stCondLst><p:cond delay="${Math.round((Number(a.delay) || 0) * 1000)}"/></p:stCondLst><p:childTnLst>${behaviors(o)}</p:childTnLst></p:cTn></p:par>`; };
  const len = (o) => Math.round(((Number(o.anim.delay) || 0) + (Number(o.anim.dur) || 0.6) * Math.max(1, Number(o.anim.repeat) || 1)) * 1000);
  // un grupo de clic: pares internos por cada "después de la anterior"
  const clickPar = (list, conds) => {
    const inner = []; let cur = null; let tEnd = 0;
    list.forEach((o, k) => {
      const st = o.anim.start || 'click';
      if (!cur || (st === 'after' && k > 0)) { const at = cur ? tEnd : 0; cur = { at, items: [], end: at }; inner.push(cur); }
      cur.items.push([o, k === 0 ? (st === 'after' ? 'afterEffect' : st === 'with' ? 'withEffect' : 'clickEffect') : st === 'after' ? 'afterEffect' : 'withEffect']);
      cur.end = Math.max(cur.end, cur.at + len(o)); tEnd = cur.end;
    });
    return `<p:par><p:cTn id="${nid()}" fill="hold"><p:stCondLst>${conds}</p:stCondLst><p:childTnLst>${inner.map((g) => `<p:par><p:cTn id="${nid()}" fill="hold"><p:stCondLst><p:cond delay="${g.at}"/></p:stCondLst><p:childTnLst>${g.items.map(([o, n]) => effect(o, n)).join('')}</p:childTnLst></p:cTn></p:par>`).join('')}</p:childTnLst></p:cTn></p:par>`;
  };
  const st = steps(slide);
  const main = [];
  if (st.auto.length) main.push(clickPar(st.auto, '<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>'));
  st.groups.forEach((g) => main.push(clickPar(g, '<p:cond delay="indefinite"/>')));
  const mainIds = new Set([...st.auto, ...st.groups.flat()].map((o) => o.id));
  // desencadenadores: secuencias interactivas
  const trig = [...triggerIds(slide)].filter((tid) => spids.has(tid)).map((tid) => {
    const list = triggered(slide, tid).filter((o) => spids.has(o.id) && !mainIds.has(o.id)); if (!list.length) return '';
    const sp = spids.get(tid); const cid = nid();
    const body = clickPar(list, '<p:cond delay="0"/>');
    return `<p:seq concurrent="1" nextAc="seek"><p:cTn id="${cid}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="${sp}"/></p:tgtEl></p:cond></p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst>${body}</p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="${sp}"/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`;
  }).join('');
  const mainSeq = main.length ? `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${main.join('')}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>` : '';
  if (!mainSeq && !trig) return '';
  return `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${mainSeq}${trig}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
}
