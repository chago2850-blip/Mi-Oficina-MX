// Abrir y guardar .pptx para Impresiona (pptxtojson para leer, PptxGenJS para escribir). GPL-3.0
import JSZip from 'jszip';
import { cellLook } from './tablas.js';
import { pptxPoints, parseSvgPath } from './trazos.js';
import { parse } from 'pptxtojson';
import PptxGenJS from 'pptxgenjs';
import { themeById, themeOf } from './themes.js';
import { chartKind } from './charts.js';
import { pptxTextFx } from './texto.js';
import { writePptxComments, readPptxComments } from './revisar.js';
import { bgPng, smartArtPptx } from './diseno.js';
import { pptxTransition, pptxTiming } from './animacion.js';
import { buildSteps, pathPoints } from './show.js';
// cada objeto lleva un nombre provisional para saber su número de forma (spid) en el .pptx
const tag = (o) => ({ objectName: `imp-${o.id}` });
const KIND_NAME = { text: 'Cuadro de texto', shape: 'Forma', image: 'Imagen', chart: 'Gráfico', table: 'Tabla', media: 'Multimedia', zoom: 'Zoom', equation: 'Ecuación', icon: 'Icono' };
const xmlAttr = (v) => String(v).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
// nombres de verdad, transiciones (p:transition) y animaciones (p:timing) de PowerPoint
async function nativeTiming(zip, pres) {
  const files = slideFiles(zip);
  for (let i = 0; i < files.length && i < pres.slides.length; i++) {
    const s = pres.slides[i]; let x = await zip.file(files[i]).async('string');
    const all = new Map([...(s.hideMaster ? [] : pres.master?.objects || []), ...s.objects].map((o, k) => [o.id, [o, k]]));
    const spids = new Map();
    x = x.replace(/<p:cNvPr id="(\d+)" name="imp-([^"]+)"/g, (m, id, oid) => { if (!spids.has(oid)) spids.set(oid, id); const [o, k] = all.get(oid) || [null, 0]; return `<p:cNvPr id="${id}" name="${xmlAttr(o?.name || `${KIND_NAME[o?.type] || 'Objeto'} ${k + 1}`)}"`; });
    let tm = ''; try { tm = pptxTiming(s, spids, { size: pres.size, pathPoints, steps: buildSteps }); } catch (e) { console.warn('timing', e); }
    const tr = pptxTransition(s);
    if (tr || tm) x = x.replace(/<\/p:sld>\s*$/, `${tr}${tm}</p:sld>`);
    zip.file(files[i], x);
  }
}

const PT_PX = 4 / 3;
const PX_IN = 1 / 96;

function sanitizeHtml(html) {
  const d = new DOMParser().parseFromString(`<body>${html || ''}</body>`, 'text/html');
  d.querySelectorAll('script,style,iframe,object,embed').forEach((n) => n.remove());
  d.querySelectorAll('*').forEach((el) => { for (const a of [...el.attributes]) if (/^on/i.test(a.name) || (a.name === 'href' && /^\s*javascript:/i.test(a.value))) el.removeAttribute(a.name); });
  return d.body.innerHTML.replace(/&nbsp;/g, (m, i, str) => (/\S/.test(str[i - 1] || '') && /\S/.test(str[i + 6] || '') ? ' ' : m));
}
const fillColor = (f) => (f && f.type === 'color' ? f.value : null);
const SHAPES = { rect: 'rect', roundRect: 'roundRect', ellipse: 'ellipse', triangle: 'triangle', rightArrow: 'arrow', line: 'line', star5: 'star', star: 'star', star4: 'star4', rtTriangle: 'rtTriangle', diamond: 'diamond', parallelogram: 'parallelogram', trapezoid: 'trapezoid', pentagon: 'pentagon', hexagon: 'hexagon', octagon: 'octagon', plus: 'plus', heart: 'heart', wedgeRectCallout: 'callout', wedgeRoundRectCallout: 'callout', cloud: 'cloud', cloudCallout: 'cloud', leftArrow: 'leftArrow', upArrow: 'upArrow', downArrow: 'downArrow', leftRightArrow: 'leftRightArrow', chevron: 'chevron', homePlate: 'homePlate', straightConnector1: 'line' };
const DASH_IN = { dashed: 'dash', dotted: 'dot' };

export async function readPptx(bytes, uid) {
  const buf = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
  const json = await parse(buf, { imageMode: 'base64', videoMode: 'blob', audioMode: 'blob' });
  const media = [];
  const W = Math.round(json.size.width * PT_PX), H = Math.round(json.size.height * PT_PX);
  const warnings = new Set();
  const conv = (el, ox = 0, oy = 0) => {
    const base = { id: uid(), x: (el.left + ox) * PT_PX, y: (el.top + oy) * PT_PX, w: el.width * PT_PX, h: el.height * PT_PX, rot: el.rotate || 0, ...(el.isFlipH ? { flipH: true } : {}), ...(el.isFlipV ? { flipV: true } : {}) };
    if (el.type === 'text') return [{ ...base, type: 'text', html: sanitizeHtml(el.content), style: { valign: { mid: 'middle', ctr: 'middle', b: 'bottom', bottom: 'bottom' }[el.vAlign] || 'top', fill: fillColor(el.fill), stroke: el.borderWidth ? el.borderColor : null, strokeW: el.borderWidth || 0, raw: true } }];
    if (el.type === 'shape' && !fillColor(el.fill) && !el.borderWidth && el.content && (el.shapType === 'rect' || !el.shapType)) {
      // Cuadro de texto guardado como rectángulo sin relleno ni borde
      return [{ ...base, type: 'text', html: sanitizeHtml(el.content), style: { valign: { mid: 'middle', ctr: 'middle', b: 'bottom', bottom: 'bottom' }[el.vAlign] || 'top', raw: true } }];
    }
    if (el.type === 'shape' && el.shapType === 'custom' && el.path) {
      // geometría libre (curvas, polígonos, formas de otros programas)
      const g = parseSvgPath(el.path, `0 0 ${el.width} ${el.height}`, { w: base.w, h: base.h });
      if (g.pts.length >= 2) {
        const fc = fillColor(el.fill); const open = !g.closed;
        return [{ ...base, type: 'shape', shape: 'path', pts: g.pts.map(([x, y]) => [Math.round((x / Math.max(1, base.w)) * 10000) / 10000, Math.round((y / Math.max(1, base.h)) * 10000) / 10000]), closed: !open, smooth: false, html: el.content ? sanitizeHtml(el.content) : '', style: { fill: open ? undefined : (fc || null), ...(el.borderColor && el.borderWidth ? { stroke: el.borderColor, strokeW: Math.max(1, Math.round(el.borderWidth * PT_PX)) } : {}), valign: 'middle', align: 'center' } }];
      }
    }
    if (el.type === 'shape') {
      const sh = SHAPES[el.shapType];
      if (!sh) warnings.add('algunas formas especiales se convirtieron en rectángulos');
      const gv = el.fill?.type === 'gradient' ? el.fill.value : null; const gcols = (gv?.colors || []).map((c) => c.color).filter(Boolean);
      const a8 = (c) => (typeof c === 'string' && /^#[0-9a-f]{8}$/i.test(c) ? c.slice(0, 7) : c); const alpha = [fillColor(el.fill), gcols[0]].map((c) => (typeof c === 'string' && /^#[0-9a-f]{8}$/i.test(c) ? parseInt(c.slice(7), 16) / 255 : null)).find((v) => v != null);
      const sty = { fill: a8(fillColor(el.fill) || gcols[0]) || null, ...(alpha != null && alpha < 1 ? { fillOpacity: Math.round(alpha * 100) / 100 } : {}), ...(gcols.length > 1 ? { grad: { c2: a8(gcols[gcols.length - 1]), type: gv.path && gv.path !== 'line' ? 'radial' : 'linear', angle: Number(gv.rot) || 0 } } : {}), stroke: el.borderWidth ? el.borderColor : null, strokeW: el.borderWidth * PT_PX || 0, valign: { mid: 'middle', ctr: 'middle', b: 'bottom' }[el.vAlign] || 'middle', align: 'center', raw: true };
      if (DASH_IN[el.borderType]) sty.dash = DASH_IN[el.borderType];
      if (sh === 'line') {
        sty.fill = undefined; if (el.borderColor) sty.stroke = el.borderColor;
        // en PowerPoint la línea va de una esquina a la otra de su caja: aquí, línea horizontal girada
        const cx = base.x + base.w / 2, cy = base.y + base.h / 2; const len = Math.hypot(base.w, base.h);
        let ang = (Math.atan2(base.h, base.w) * 180) / Math.PI; if (base.flipV !== base.flipH && base.h > 1 && base.w > 1) ang = -ang;
        const rot = (((base.rot || 0) + ang) % 360 + 360) % 360;
        return [{ ...base, flipH: undefined, flipV: undefined, x: Math.round(cx - len / 2), y: Math.round(cy - 10), w: Math.round(len), h: 20, rot: Math.round(rot * 10) / 10, type: 'shape', shape: 'line', html: '', style: sty }];
      }
      return [{ ...base, type: 'shape', shape: sh || 'rect', html: sanitizeHtml(el.content), style: sty }];
    }
    if (el.type === 'image' && el.base64) return [{ ...base, type: 'image', src: el.base64 }];
    if (el.type === 'table') return [{ ...base, type: 'table', rows: el.data.map((row) => row.map((c) => ({ text: c.text || '', bg: c.fillColor || null, color: c.fontColor || null, bold: !!c.fontBold, hidden: !!(c.vMerge || c.hMerge), rs: c.rowSpan || 1, cs: c.colSpan || 1 }))), style: {} }];
    if (el.type === 'group') return el.elements.flatMap((e) => conv(e, el.left + ox, el.top + oy));
    if (el.type === 'chart') {
      const ct = String(el.chartType || '');
      const type = /bar/i.test(ct) ? (el.barDir === 'bar' ? 'bar' : 'column') : /doughnut/i.test(ct) ? 'doughnut' : /pie/i.test(ct) ? 'pie' : /area/i.test(ct) ? 'area' : /scatter/i.test(ct) ? 'scatter' : 'line';
      const series = Array.isArray(el.data) ? el.data : [];
      if (type === 'scatter' && el.data?.length) {
        const xs = el.data[0] || [], ys = el.data[1] || [];
        return [{ ...base, type: 'chart', chartType: 'scatter', title: '', data: { cats: xs.map((_, i) => String(i + 1)), series: [{ name: 'X', values: xs }, { name: 'Y', values: ys }] } }];
      }
      const first = series[0] || { values: [], xlabels: {} };
      const cats = first.values.map((v, i) => String(first.xlabels?.[i] ?? first.xlabels?.[v.x] ?? v.x ?? i + 1));
      return [{ ...base, type: 'chart', chartType: type, ...(/bar/i.test(ct) && !/3D/i.test(ct) ? { fx3d: false } : {}), title: '', data: { cats, series: series.map((sr) => ({ name: String(sr.key ?? 'Serie'), values: sr.values.map((v) => (typeof v.y === 'number' ? v.y : Number(v.y) || null)) })) } }];
    }
    else if (el.type === 'diagram') warnings.add('los diagramas SmartArt no se pudieron editar');
    else if ((el.type === 'video' || el.type === 'audio') && el.blob) { const o = { ...base, type: 'media', kind: el.type, src: el.blob, autoplay: false, loop: false, captions: [], style: {} }; media.push(o); return [o]; }
    else if (el.type === 'video' || el.type === 'audio') warnings.add('algunos videos o audios vinculados (no incrustados) no se incluyeron');
    return [];
  };
  const slides = json.slides.map((s) => {
    const objects = [...(s.layoutElements || []).filter((e) => e.type === 'image' || e.type === 'shape'), ...s.elements].flatMap((e) => conv(e));
    const bg = fillColor(s.fill);
    const bgImage = s.fill?.type === 'image' ? s.fill.value?.picBase64 : null;
    return { id: uid(), layout: 'blank', bg: bg || null, bgImage: bgImage || null, notes: noteText(s.note), transition: s.transition ? { type: mapTransition(s.transition.type), dur: Math.max(0.3, (s.transition.duration || 700) / 1000) } : { type: 'none', dur: 0.6 }, objects };
  });
  // los videos y audios incrustados llegan como blob: se guardan como datos dentro de la presentación
  for (const o of media) {
    try { const b = await (await fetch(o.src)).blob(); o.src = await new Promise((res) => { const rd = new FileReader(); rd.onload = () => res(rd.result); rd.readAsDataURL(b); }); } catch { o.src = ''; }
  }
  for (const s of slides) s.objects = s.objects.filter((o) => o.type !== 'media' || o.src);
  const imported = { size: { w: W, h: H }, theme: 'claro', slides: slides.length ? slides : [] };
  try {
    const z = await JSZip.loadAsync(bytes); const px = await z.file('ppt/presentation.xml')?.async('string'); const m = /<p:presentation\b[^>]*\sfirstSlideNum="(\d+)"/.exec(px || ''); if (m) imported.firstNum = Number(m[1]);
    // diapositivas ocultas (show="0"), en el orden de la presentación
    const rels = await z.file('ppt/_rels/presentation.xml.rels')?.async('string') || '';
    const ids = [...(px || '').matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)].map((x) => x[1]);
    const target = (rid) => (new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"`).exec(rels) || new RegExp(`Target="([^"]+)"[^>]*Id="${rid}"`).exec(rels) || [])[1];
    const HEAD = { triangle: 'triangle', arrow: 'open', stealth: 'triangle', oval: 'circle', diamond: 'diamond' };
    for (let i = 0; i < ids.length && i < imported.slides.length; i++) {
      const t = target(ids[i]); const f = t && z.file(`ppt/${t.replace(/^\/?ppt\//, '')}`); const sx = f ? await f.async('string') : '';
      if (/<p:sld\b[^>]*\sshow="(0|false)"/.test(sx)) imported.slides[i].hidden = true;
      // puntas de flecha y guiones de las líneas (pptxtojson no los da): en el mismo orden que las líneas importadas
      const lines = [...sx.matchAll(/<p:(sp|cxnSp)>([\s\S]*?)<\/p:\1>/g)].map((m) => m[2]).filter((b2) => /prst="(line|straightConnector1)"/.test(b2));
      const objs = imported.slides[i].objects.filter((o) => o.type === 'shape' && o.shape === 'line');
      lines.forEach((b2, k) => {
        const o = objs[k]; if (!o) return;
        const he = /<a:headEnd[^>]*type="(\w+)"/.exec(b2)?.[1], te = /<a:tailEnd[^>]*type="(\w+)"/.exec(b2)?.[1];
        if (HEAD[he]) o.style.arrowStart = HEAD[he]; if (HEAD[te]) o.style.arrowEnd = HEAD[te];
        const pd = /<a:prstDash val="(\w+)"/.exec(b2)?.[1];
        const DM = { dash: 'dash', sysDash: 'dash', lgDash: 'longDash', sysDot: 'dot', dot: 'dot', dashDot: 'dashDot', sysDashDot: 'dashDot', lgDashDot: 'dashDot' };
        if (DM[pd]) o.style.dash = DM[pd]; else if (/<a:custDash>/.test(b2)) { const ds = [...b2.matchAll(/<a:ds d="(\d+)" sp="(\d+)"/g)]; o.style.dash = ds.length > 1 && ds[0][1] !== ds[1][1] ? 'dashDot' : ds.length && Number(ds[0][1]) <= 150000 ? 'dot' : 'dash'; }
      });
    }
  } catch { /* */ }
  try { const z = await JSZip.loadAsync(bytes); await readPptxComments(z, slideFiles, imported.slides, uid); } catch { /* sin comentarios */ }
  const merged = await applySuiteMeta(bytes, imported);
  return { pres: merged || imported, warnings: merged ? [] : [...warnings] };
}
function noteText(n) {
  if (!n) return '';
  if (!/[<>]/.test(n)) return n;
  const d = new DOMParser().parseFromString(`<body>${n}</body>`, 'text/html');
  d.querySelectorAll('p,br,li').forEach((el) => el.append('\n'));
  return d.body.textContent.replace(/\n{3,}/g, '\n\n').trim();
}
const mapTransition = (t) => ({ fade: 'fade', push: 'push', wipe: 'wipe', cover: 'cover', zoom: 'zoom', split: 'zoom' }[t] || (t ? 'fade' : 'none'));

// HTML del cuadro de texto -> párrafos con fragmentos para PptxGenJS
function htmlToRuns(html, defaults) {
  const d = new DOMParser().parseFromString(`<body>${html || ''}</body>`, 'text/html');
  const out = [];
  const pushPara = (el, bullet, level = 0) => {
    const runs = [];
    const walk = (n, fmt) => {
      for (const c of n.childNodes) {
        if (c.nodeType === 3) { if (c.nodeValue) runs.push({ text: c.nodeValue, options: { ...fmt } }); continue; }
        if (c.nodeType !== 1) continue;
        if (c.tagName === 'BR') { runs.push({ text: '', options: { ...fmt, breakLine: true } }); continue; }
        if (c.tagName === 'UL' || c.tagName === 'OL') continue;
        const f = { ...fmt };
        if (['B', 'STRONG'].includes(c.tagName)) f.bold = true;
        if (['I', 'EM'].includes(c.tagName)) f.italic = true;
        if (c.tagName === 'U') f.underline = { style: 'sng' };
        if (['S', 'STRIKE'].includes(c.tagName)) f.strike = 'sngStrike';
        if (c.tagName === 'SUP') f.superscript = true;
        if (c.tagName === 'SUB') f.subscript = true;
        if (c.tagName === 'MARK') f.highlight = 'FFFF00';
        const st = c.style;
        if (st.fontWeight === 'bold' || Number(st.fontWeight) >= 600) f.bold = true;
        if (st.fontStyle === 'italic') f.italic = true;
        if (st.color) f.color = toHex(st.color);
        if (st.fontSize) f.fontSize = st.fontSize.endsWith('pt') ? parseFloat(st.fontSize) : parseFloat(st.fontSize) * 0.75;
        if (st.verticalAlign === 'super') f.superscript = true;
        if (st.verticalAlign === 'sub') f.subscript = true;
        if (st.backgroundColor && !/transparent|rgba\([^)]*,\s*0\)/.test(st.backgroundColor)) f.highlight = toHex(st.backgroundColor);
        if (st.letterSpacing) f.charSpacing = st.letterSpacing.endsWith('pt') ? parseFloat(st.letterSpacing) : parseFloat(st.letterSpacing) * 0.75;
        if (st.textDecorationLine?.includes('line-through') || st.textDecoration?.includes('line-through')) f.strike = 'sngStrike';
        if (st.textDecorationLine?.includes('underline') || st.textDecoration?.includes('underline')) f.underline = { style: 'sng' };
        if (st.fontFamily) f.fontFace = st.fontFamily.split(',')[0].replace(/["']/g, '').trim();
        if (c.tagName === 'A' && c.getAttribute('href')) f.hyperlink = { url: c.getAttribute('href') };
        walk(c, f);
      }
    };
    walk(el, {});
    const align = el.style?.textAlign || defaults.align;
    if (!runs.length) runs.push({ text: '', options: {} });
    runs[0].options = { ...runs[0].options, ...(bullet ? { bullet: bullet === 'num' ? { type: 'number' } : true, indentLevel: level } : {}), align };
    runs[runs.length - 1].options.breakLine = true;
    out.push(...runs);
  };
  const BLOCK = /^(P|DIV|H[1-6]|BLOCKQUOTE|UL|OL|LI|TABLE|PRE)$/;
  const walkBlocks = (n, level = 0) => {
    // el texto suelto y los elementos en línea (b, span, sup…) entre bloques forman un párrafo
    let inline = null;
    const flush = () => { if (inline && (inline.textContent || inline.querySelector('br'))) pushPara(inline, null); inline = null; };
    for (const c of [...(n.childNodes || n.children)]) {
      if (c.nodeType === 1 && (c.tagName === 'UL' || c.tagName === 'OL')) { flush(); for (const li of c.children) { pushPara(li, c.tagName === 'OL' ? 'num' : 'bullet', level); for (const sub of li.children) if (sub.tagName === 'UL' || sub.tagName === 'OL') walkBlocks({ childNodes: [sub] }, level + 1); } }
      else if (c.nodeType === 1 && BLOCK.test(c.tagName)) { flush(); pushPara(c, null); }
      else if (c.nodeType === 1 || c.nodeType === 3) { inline ||= d.createElement('div'); inline.append(c.cloneNode(true)); }
    }
    flush();
  };
  if (!d.body.children.length && d.body.textContent) pushPara(d.body, null);
  else walkBlocks(d.body);
  if (out.length) delete out[out.length - 1].options.breakLine;
  return out;
}
function toHex(c) {
  if (!c) return undefined;
  if (c.startsWith('#')) return c.slice(1, 7).toUpperCase();
  const m = c.match(/rgba?\(([^)]+)\)/); if (!m) return undefined;
  return m[1].split(',').slice(0, 3).map((x) => Math.round(parseFloat(x)).toString(16).padStart(2, '0')).join('').toUpperCase();
}
const SHAPE_OUT = { rect: 'rect', roundRect: 'roundRect', ellipse: 'ellipse', triangle: 'triangle', arrow: 'rightArrow', line: 'line', lineArrow: 'line', star: 'star5', star4: 'star4', rtTriangle: 'rtTriangle', diamond: 'diamond', parallelogram: 'parallelogram', trapezoid: 'trapezoid', pentagon: 'pentagon', hexagon: 'hexagon', octagon: 'octagon', plus: 'plus', heart: 'heart', callout: 'wedgeRectCallout', cloud: 'cloud', leftArrow: 'leftArrow', upArrow: 'upArrow', downArrow: 'downArrow', leftRightArrow: 'leftRightArrow', chevron: 'chevron', homePlate: 'homePlate' };
const DASH_OUT = { dash: 'dash', dot: 'sysDot', dashDot: 'dashDot', longDash: 'lgDash' };
const HEAD_OUT = { triangle: 'triangle', open: 'arrow', circle: 'oval', diamond: 'diamond' };
// relleno, línea, sombra y efectos de un objeto en las opciones de PptxGenJS
function fillOpt(st, th, def) {
  if (st.fill === null) return { type: 'none' };
  const c = st.fill || def; if (!c) return undefined;
  return { color: c.replace('#', ''), ...(st.fillOpacity != null || st.opacity != null ? { transparency: Math.round((1 - (st.fillOpacity ?? 1) * (st.opacity ?? 1)) * 100) } : {}) };
}
function lineOpt(o, st, th) {
  const isLine = o.shape === 'line' || o.shape === 'lineArrow' || (o.shape === 'path' && !o.closed);
  const col = st.stroke || (isLine ? th.accent : null); if (!col) return { type: 'none' };
  const L = { color: col.replace('#', ''), width: (st.strokeW || (isLine ? (o.shape === 'path' ? 3 : 4) : 1)) * 0.75 };
  if (DASH_OUT[st.dash]) L.dashType = DASH_OUT[st.dash];
  if (st.strokeOpacity != null) L.transparency = Math.round((1 - st.strokeOpacity) * 100);
  if (isLine) { const a = st.arrowStart, b = st.arrowEnd || (o.shape === 'lineArrow' ? 'triangle' : null); if (HEAD_OUT[a]) L.beginArrowType = HEAD_OUT[a]; if (HEAD_OUT[b]) L.endArrowType = HEAD_OUT[b]; }
  return L;
}
function fxOpt(o, st) {
  const x = {};
  if (o.flipH) x.flipH = true; if (o.flipV) x.flipV = true;
  if (st.shadow) { const s = st.shadow; x.shadow = { type: 'outer', color: (s.color || '#000000').replace('#', ''), blur: Math.round((s.blur ?? 6) * 0.75), offset: Math.round(Math.hypot(s.dx ?? 4, s.dy ?? 4) * 0.75), angle: 45, opacity: s.alpha ?? 0.45 }; }
  if (o.link) { if (/^(https?:|mailto:)/i.test(o.link)) x.hyperlink = { url: o.link }; }
  return x;
}

export async function writePptx(pres, renderSlideImage, props = {}) {
  const p = new PptxGenJS();
  const W = pres.size.w * PX_IN, H = pres.size.h * PX_IN;
  p.defineLayout({ name: 'MIOFICINA', width: W, height: H });
  p.layout = 'MIOFICINA';
  p.author = props.author || 'Impresiona · Mi Oficina MX';
  if (props.title) p.title = props.title;
  if (props.subject) p.subject = props.subject;
  p.company = 'Mi Oficina MX';
  const th = themeOf(pres);
  for (const s of pres.slides) {
    const slide = p.addSlide(); if (s.hidden) slide.hidden = true;
    if (s.bgImage) slide.background = { data: s.bgImage };
    else if (s.bgFx) slide.background = { data: bgPng(s.bgFx, pres.size.w, pres.size.h) };
    else slide.background = { color: (s.bg || th.bg).replace('#', '') };
    const masterObjs = s.hideMaster ? [] : pres.master?.objects || [];
    for (const o of [...masterObjs, ...s.objects]) {
      const pos = { x: o.x * PX_IN, y: o.y * PX_IN, w: Math.max(0.05, o.w * PX_IN), h: Math.max(0.05, o.h * PX_IN), rotate: o.rot || 0 };
      const st = o.style || {};
      const defaults = { align: st.align || 'left' };
      if (o.type === 'text' || (o.type === 'shape' && o.html)) {
        const runs = htmlToRuns(o.html, defaults);
        if (!runs.some((r) => r.text) && o.type === 'text') continue; // marcador vacío
        const opts = {
          ...pos, valign: { middle: 'middle', bottom: 'bottom' }[st.valign] || 'top', margin: 4,
          fontFace: st.font || (o.role === 'title' ? th.titleFont : th.bodyFont), fontSize: st.size || 18, color: (st.color || (o.role === 'title' ? th.title : th.text)).replace('#', ''), bold: !!st.bold,
          fit: st.autofit === 'shrink' ? 'shrink' : 'none', ...fxOpt(o, st),
          ...(st.pad ? { margin: [st.pad.l, st.pad.r, st.pad.b, st.pad.t].map((v) => Math.round(v * 0.75)) } : {}),
          ...(st.lineH ? { lineSpacingMultiple: st.lineH / 1.2 } : {}), ...(st.paraSp != null ? { paraSpaceAfter: st.paraSp } : {}),
          ...pptxTextFx(st), italic: !!st.italic,
        };
        if (o.type === 'shape' && o.shape === 'path') Object.assign(opts, { shape: 'custGeom', points: pptxPoints(o, PX_IN), fill: o.closed ? fillOpt(st, th, th.accent) : { type: 'none' }, line: lineOpt(o, st, th), color: (st.color || (o.closed ? '#FFFFFF' : th.text)).replace('#', '') });
        else if (o.type === 'shape') Object.assign(opts, { shape: SHAPE_OUT[o.shape] || 'rect', fill: fillOpt(st, th, th.accent), line: lineOpt(o, st, th), rectRadius: o.shape === 'roundRect' ? 0.15 : undefined, color: (st.color || '#FFFFFF').replace('#', '') });
        else if (st.fill) opts.fill = fillOpt(st, th);
        slide.addText(runs, { ...opts, ...tag(o) });
      } else if (o.type === 'shape') {
        const isLn = o.shape === 'line' || o.shape === 'lineArrow';
        if (isLn) Object.assign(pos, { y: (o.y + o.h / 2) * PX_IN, h: 0 });
        if (o.shape === 'path') { slide.addShape('custGeom', { ...pos, ...tag(o), points: pptxPoints(o, PX_IN), fill: o.closed ? (fillOpt(st, th, th.accent) || { type: 'none' }) : { type: 'none' }, line: lineOpt(o, st, th), ...fxOpt(o, st) }); continue; }
        slide.addShape(SHAPE_OUT[o.shape] || 'rect', { ...pos, ...tag(o), fill: o.shape === 'line' || o.shape === 'lineArrow' ? undefined : (fillOpt(st, th, th.accent) || { type: 'none' }), line: lineOpt(o, st, th), rectRadius: o.shape === 'roundRect' ? 0.15 : undefined, ...fxOpt(o, st) });
      } else if (o.type === 'smartart') {
        smartArtPptx(slide, o, PX_IN, th);
      } else if (o.type === 'zoom') {
        // Zoom: un marco con vínculo a la diapositiva (Impresiona lo vuelve a mostrar en miniatura)
        const n = pres.slides.findIndex((x) => x.id === o.target);
        if (n < 0) continue;
        const ti = pres.slides[n].objects.find((x) => x.role === 'title');
        const label = `${n + 1}${ti?.html ? `. ${htmlToRuns(ti.html, {}).map((r) => r.text).join('').trim()}` : ''}`;
        slide.addText([{ text: label, options: { hyperlink: { slide: n + 1, tooltip: label } } }], { ...pos, ...tag(o), shape: 'rect', fill: { color: (pres.slides[n].bg || th.bg).replace('#', '') }, line: { color: '9AA0B4', width: 1 }, align: 'center', valign: 'middle', fontSize: 14, color: th.text.replace('#', ''), fontFace: th.bodyFont });
      } else if (o.type === 'chart') {
        const d = o.data || { cats: [], series: [] };
        const [fam, dir, grp, marks] = chartKind(o.chartType);
        const CT = { bar: 'bar', line: 'line', area: 'area', pie: 'pie', doughnut: 'doughnut', scatter: 'scatter', radar: 'radar' };
        const data = o.chartType === 'scatter'
          ? [{ name: 'X', values: d.series[0]?.values || [] }, ...d.series.slice(1).map((sr) => ({ name: sr.name, values: sr.values }))]
          : d.series.map((sr) => ({ name: sr.name, labels: d.cats, values: sr.values.map((v) => v ?? 0) }));
        if (!data.length) continue;
        const bar3 = fam === 'bar' && o.fx3d !== false;
        slide.addChart(bar3 ? 'bar3D' : CT[fam] || 'bar', data, { ...pos, ...(bar3 ? { bar3DShape: 'box', v3DRotX: 15, v3DRotY: 20, v3DRAngAx: true, v3DPerspective: 30 } : {}), barDir: dir || 'col', ...(grp ? { barGrouping: grp } : {}), ...(fam === 'line' ? { lineDataSymbol: marks || o.chartType === 'line' ? 'circle' : 'none' } : {}), ...(fam === 'radar' ? { radarStyle: 'marker' } : {}), ...(o.labels ? { showValue: true } : {}), ...tag(o), title: o.title || undefined, showTitle: !!o.title, showLegend: o.legend === false ? false : !!(o.legend || d.series.length > 1 || ['pie', 'doughnut', 'radar'].includes(o.chartType)), legendPos: 'b', chartColors: [th.accent, th.accent2, 'F08A24', '1F8FD6', '2FB4A8', '8E6CD9'].map((c) => c.replace('#', '')), catAxisLabelColor: th.text.replace('#', ''), valAxisLabelColor: th.text.replace('#', ''), titleColor: th.title.replace('#', ''), dataLabelColor: th.text.replace('#', '') });
      } else if ((o.type === 'image' || o.type === 'equation' || o.type === 'icon') && o.src) {
        const c = o.crop; const io = { data: o.src, ...pos, ...tag(o), ...(o.alt?.desc || o.alt?.title ? { altText: o.alt.desc || o.alt.title } : {}), ...fxOpt(o, st), ...(st.opacity != null ? { transparency: Math.round((1 - st.opacity) * 100) } : {}) };
        if (c) { const fw = (100 - c.l - c.r) / 100, fh = (100 - c.t - c.b) / 100; Object.assign(io, { w: pos.w / fw, h: pos.h / fh, sizing: { type: 'crop', x: (pos.w / fw) * (c.l / 100), y: (pos.h / fh) * (c.t / 100), w: pos.w, h: pos.h } }); }
        slide.addImage(io);
      } else if (o.type === 'media' && o.src?.startsWith('data:')) {
        slide.addMedia({ type: o.kind === 'audio' ? 'audio' : 'video', data: o.src.replace(/^data:/, ''), ...pos, ...tag(o) });
      } else if (o.type === 'table') {
        const rows = o.rows.map((r, ri) => r.map((c, ci) => [c, ci]).filter(([c]) => !c.hidden).map(([c, ci]) => { const L = cellLook(o, ri, ci, th); return { text: c.text, options: { fill: L.bg ? { color: L.bg.replace('#', '') } : undefined, color: L.color ? L.color.replace('#', '') : undefined, bold: L.bold, align: L.align || undefined, colspan: c.cs > 1 ? c.cs : undefined, rowspan: c.rs > 1 ? c.rs : undefined } }; }));
        slide.addTable(rows, { ...pos, ...tag(o), fontSize: st.size || 14, border: { type: 'solid', pt: 0.75, color: '9AA0B4' }, autoPage: false });
      }
    }
    const idx = pres.slides.indexOf(s);
    if (pres.master?.footer) slide.addText(pres.master.footer, { x: 0.4, y: H - 0.45, w: W * 0.6, h: 0.3, fontSize: 10, color: th.text.replace('#', ''), fontFace: th.bodyFont });
    if (pres.master?.showNumber) slide.addText(String(idx + (pres.firstNum ?? 1)), { x: W - 1.2, y: H - 0.45, w: 0.8, h: 0.3, fontSize: 10, align: 'right', color: th.text.replace('#', ''), fontFace: th.bodyFont });
    if (s.notes) slide.addNotes(s.notes);
  }
  void renderSlideImage;
  const ab = await p.write({ outputType: 'arraybuffer' });
  return addSuiteMeta(new Uint8Array(ab), pres);
}

// ------------------------------------------------------------------ datos propios de Impresiona dentro del .pptx
// PowerPoint no guarda todo lo que usa Impresiona (animaciones, trayectorias, Transformación, intervalos,
// patrón, secciones, subtítulos). Se guardan en docProps/impresiona.json junto con una huella de cada
// diapositiva; al abrir, solo se usan para las diapositivas que nadie cambió en otro programa.
const fnv = (str) => { let h = 0x811c9dc5; for (let i = 0; i < str.length; i++) { h ^= str.charCodeAt(i); h = Math.imul(h, 0x01000193); } return (h >>> 0).toString(16); };
const slideFiles = (zip) => Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f)).sort((a, b) => Number(/(\d+)\.xml/.exec(a)[1]) - Number(/(\d+)\.xml/.exec(b)[1]));
// presentaciones personalizadas y bucle, como los guarda PowerPoint (p:custShowLst y p:showPr)
async function nativeShows(zip, pres) {
  const cs = (pres.customShows || []).filter((c) => c.ids?.length); const ss = pres.showSettings || {};
  const pf = zip.file('ppt/presentation.xml'); if (!pf) return;
  let px = await pf.async('string');
  if (cs.length) {
    const rids = [...px.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)].map((m) => m[1]);
    const xml = `<p:custShowLst>${cs.map((c, k) => `<p:custShow name="${c.name.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')}" id="${k}"><p:sldLst>${c.ids.map((id) => rids[pres.slides.findIndex((s) => s.id === id)]).filter(Boolean).map((r) => `<p:sld r:id="${r}"/>`).join('')}</p:sldLst></p:custShow>`).join('')}</p:custShowLst>`;
    px = px.replace(/<p:custShowLst>[\s\S]*?<\/p:custShowLst>/, '');
    px = /<p:defaultTextStyle/.test(px) ? px.replace('<p:defaultTextStyle', `${xml}<p:defaultTextStyle`) : px.replace('</p:presentation>', `${xml}</p:presentation>`);
    zip.file('ppt/presentation.xml', px);
  }
  const pp = zip.file('ppt/presProps.xml');
  if (pp && (ss.loop || ss.manual || (ss.range === 'custom' && ss.custom) || (ss.range === 'from' && ss.from > 0))) {
    let x = await pp.async('string');
    const inner = ss.range === 'custom' && cs.findIndex((c) => c.name === ss.custom) >= 0 ? `<p:custShow id="${cs.findIndex((c) => c.name === ss.custom)}"/>` : ss.range === 'from' && ss.from > 0 ? `<p:sldRg st="${ss.from + 1}" end="${pres.slides.length}"/>` : '<p:sldAll/>';
    const show = `<p:showPr${ss.loop ? ' loop="1"' : ''} showNarration="1"${ss.manual ? ' useTimings="0"' : ''}><p:present/>${inner}</p:showPr>`;
    x = x.replace(/<p:showPr\b[\s\S]*?(<\/p:showPr>|\/>)/, '');
    x = /<p:presentationPr\b[^>]*\/>/.test(x) ? x.replace(/<p:presentationPr\b([^>]*?)\s*\/>/, `<p:presentationPr$1>${show}</p:presentationPr>`) : x.replace(/(<p:presentationPr\b[^>]*>)/, `$1${show}`);
    zip.file('ppt/presProps.xml', x);
  }
}
async function addSuiteMeta(bytes, pres) {
  try {
    const zip = await JSZip.loadAsync(bytes);
    await nativeTiming(zip, pres);
    const hashes = await Promise.all(slideFiles(zip).map(async (f) => fnv(await zip.file(f).async('string'))));
    const strip = (o) => (o.src ? { ...o, src: '@' } : o);
    const meta = { app: 'Impresiona', v: 1, hashes, pres: { ...pres, master: pres.master ? { ...pres.master, objects: pres.master.objects.map(strip) } : pres.master, slides: pres.slides.map((s) => ({ ...s, bgImage: s.bgImage ? '@' : s.bgImage, objects: s.objects.map(strip) })) } };
    zip.file('docProps/impresiona.json', JSON.stringify(meta));
    // "Numerar desde" también para PowerPoint
    const pf = zip.file('ppt/presentation.xml');
    if (pf && (pres.firstNum ?? 1) !== 1) { let px = await pf.async('string'); px = px.replace(/\sfirstSlideNum="\d+"/, '').replace(/<p:presentation\b/, `<p:presentation firstSlideNum="${pres.firstNum}"`); zip.file('ppt/presentation.xml', px); }
    await nativeShows(zip, pres);
    await writePptxComments(zip, pres, slideFiles);
    let ct = await zip.file('[Content_Types].xml').async('string');
    if (!/Extension="json"/.test(ct)) ct = ct.replace(/(<Types[^>]*>)/, '$1<Default Extension="json" ContentType="application/json"/>');
    zip.file('[Content_Types].xml', ct);
    return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  } catch (e) { console.warn('meta', e); return bytes; }
}
async function applySuiteMeta(bytes, imported) {
  try {
    const zip = await JSZip.loadAsync(bytes);
    const f = zip.file('docProps/impresiona.json'); if (!f) return null;
    const meta = JSON.parse(await f.async('string'));
    const hashes = await Promise.all(slideFiles(zip).map(async (x) => fnv(await zip.file(x).async('string'))));
    if (!meta?.pres?.slides || hashes.length !== imported.slides.length) return null;
    const mp = meta.pres; const mCount = (mp.master?.objects || []).filter((o) => o.src).length;
    const fill = (objs, srcs) => { let k = 0; for (const o of objs) if (o.src === '@') o.src = srcs[k++] || ''; };
    if (mp.master) fill(mp.master.objects, (imported.slides[0]?.objects || []).filter((o) => o.src).map((o) => o.src).slice(0, mCount));
    const out = [];
    for (let i = 0; i < hashes.length; i++) {
      const ms = mp.slides[i];
      if (ms && meta.hashes[i] === hashes[i]) {
        fill(ms.objects, imported.slides[i].objects.filter((o) => o.src).map((o) => o.src).slice(mCount));
        if (ms.bgImage === '@') ms.bgImage = imported.slides[i].bgImage || null;
        ms.objects = ms.objects.filter((o) => o.src !== '');
        out.push(ms);
      } else {
        // diapositiva cambiada fuera de Impresiona: se usa lo importado (sin el patrón horneado)
        const s = imported.slides[i]; if (mCount) s.objects = s.objects.slice((mp.master?.objects || []).length); out.push(s);
      }
    }
    return { ...mp, size: imported.size, firstNum: imported.firstNum ?? mp.firstNum, slides: out };
  } catch (e) { console.warn('meta', e); return null; }
}
