// Impresiona — presentaciones de Mi Oficina MX. GPL-3.0-or-later
import { OfficeShell, h, $, $$, icon, toast, modal, form, dropdown, closeDropdown, esc, api, colorPicker, t, localizeHtml } from '../../shared/office.js';
import { THEMES, LAYOUTS, themeById, themeOf, layoutObjects, PLACEHOLDER } from './themes.js';
import { PRO_TEMPLATES, isPro, proThumb, buildPro } from './plantillas.js';
import { readPptx, writePptx } from './pptx.js';
import { readCoreProps } from '../../shared/coreprops.js';
import { CHART_TYPES, parseChartData, chartDataText, chartSvg } from './charts.js';
import { runShow, runPresenter, runAudience, EXIT_TYPES, PATH_TYPES, buildSteps, ShowEngine, pathPoints } from './show.js';
import * as NV from './navegador.js';
import * as TZ from './trazos.js';
import { FONT_NAMES, fontStack, SYSTEM_FONTS, onSystemFonts, addFontOptions } from '../../shared/fuentes.js';
import * as F3 from './fase3.js';
import * as F4 from './fase4.js';
import * as SZ from './slidesize.js';
import { readOdp, writeOdp } from './odp.js';
import * as OB from './objetos.js';
import * as DS from './diapositivas.js';
import * as TBL from './tablas.js';
import * as RV from './revisar.js';
import * as TX from './texto.js';
import * as DZ from './diseno.js';
import * as AN from './animacion.js';
import { dataGrid } from '../../escribiente/src/graficos.js';
import * as CXI from './complementos.js';

const uid = () => Math.random().toString(36).slice(2, 10);
const clone = (o) => JSON.parse(JSON.stringify(o));
const FONTS = ['Inter', ...FONT_NAMES.filter((n) => n !== 'Inter')];
const SIZES = [10, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 54, 60, 72, 96];
const TRANSITIONS = AN.TRANS;
const ANIMS = [['none', 'Ninguna'], ...AN.ENTR, ...AN.EMPH.map(([k, l]) => [k, `Énfasis: ${l.toLowerCase()}`]), ...AN.EXIT.map(([k, l]) => [k, `Salida: ${l.toLowerCase()}`]), ['pathRight', 'Trayectoria: derecha'], ['pathLeft', 'Trayectoria: izquierda'], ['pathUp', 'Trayectoria: arriba'], ['pathDown', 'Trayectoria: abajo'], ['pathArc', 'Trayectoria: arco'], ['pathCircle', 'Trayectoria: círculo'], ['pathWave', 'Trayectoria: onda']];
const ANIM_NAMES = Object.fromEntries(ANIMS);

// ------------------------------------------------------------------ estado
let pres = null; // { size:{w,h}, theme, slides:[...] }
let cur = 0;
let selected = new Set();
let editing = null; // id del objeto en edición
let shell, stageWrap, stage, slideEl, selLayer, thumbs, notesEl, zoomCtl, statusSlide;
let scale = 1, fitMode = true;
const undoStack = [], redoStack = [];

let masterMode = false, sorterMode = false;
const slide = () => (masterMode ? (pres.master ||= { objects: [], footer: '', showNumber: false, showDate: false }) : pres.slides[cur]);
const objById = (id) => slide().objects.find((o) => o.id === id);
const theme = () => themeOf(pres);

function commit(label, fn) {
  undoStack.push(JSON.stringify({ pres, cur }));
  if (undoStack.length > 80) undoStack.shift();
  redoStack.length = 0;
  fn?.();
  shell.markDirty();
  renderAll();
  void label;
}
function undo() { if (editing) { document.execCommand('undo'); return; } const s = undoStack.pop(); if (!s) return; redoStack.push(JSON.stringify({ pres, cur })); const j = JSON.parse(s); pres = j.pres; cur = Math.min(j.cur, pres.slides.length - 1); selected.clear(); renderAll(); shell.markDirty(); }
function redo() { const s = redoStack.pop(); if (!s) return; undoStack.push(JSON.stringify({ pres, cur })); const j = JSON.parse(s); pres = j.pres; cur = Math.min(j.cur, pres.slides.length - 1); selected.clear(); renderAll(); shell.markDirty(); }

// ------------------------------------------------------------------ dibujar una diapositiva
function objStyle(o, th) {
  const st = o.style || {};
  const isTitle = o.role === 'title';
  const color = st.color || (o.type === 'shape' ? '#FFFFFF' : (isTitle ? th.title : th.text));
  const font = st.font || (isTitle || o.role === 'subtitle' ? th.titleFont : th.bodyFont);
  return { color, font, size: st.size || (o.type === 'shape' ? 18 : 20) };
}
function shapeSvg(o, th) { return OB.shapeSvg(o, th); }

// mode: 'edit' | 'thumb' | 'show' | 'print'
function renderSlide(s, mode = 'thumb', depth = 0) {
  const th = theme();
  const { w: W, h: H } = pres.size;
  const el = h('div', { class: `slide m-${mode}`, style: { width: `${W}px`, height: `${H}px`, background: s.bgImage ? `center/cover url("${s.bgImage}")` : s.bgFx ? DZ.bgCss(s.bgFx) : (s.bg || th.band || th.bg) } });
  const isMaster = s === pres.master;
  const master = !isMaster && !s.hideMaster && pres.master ? pres.master : null;
  if (!isMaster) TZ.updateConnectors(s);
  const list = master ? [...master.objects.map((o) => ({ ...o, __m: true })), ...s.objects] : s.objects;
  for (const o of list) {
    const st = o.style || {};
    const box = h('div', { class: `obj t-${o.type}${o.role ? ` r-${o.role}` : ''}${o.__m ? ' mobj' : ''}`, 'data-id': o.__m ? null : o.id, style: { left: `${o.x}px`, top: `${o.y}px`, width: `${o.w}px`, height: `${o.h}px`, transform: o.rot ? `rotate(${o.rot}deg)` : '' } });
    if (o.anim && o.anim.type !== 'none' && !EXIT_TYPES.includes(o.anim.type) && !AN.EMPH_TYPES.includes(o.anim.type) && !PATH_TYPES.includes(o.anim.type) && mode === 'show' && !o.__m) box.classList.add('anim-wait');
    if (mode === 'show' && !o.__m && s.objects.some((x) => x.anim?.trigger === o.id)) box.classList.add('is-trigger');
    if (o.type === 'media') F3.mediaBox(o, mode, box);
    if (o.type === 'camera') F4.cameraBox(o, mode, box);
    if (mode === 'edit' && o.anim && !o.__m) F3.pathPreview(o, box);
    if (o.type === 'chart') box.innerHTML = chartSvg(o, th);
    if (o.anim && o.anim.type !== 'none' && mode === 'edit') box.append(h('span', { class: `anim-badge ab-${AN.classOf(o.anim.type)}${o.anim.trigger ? ' ab-trig' : ''}`, title: ANIM_NAMES[o.anim.type] }, o.anim.trigger ? '⚡' : String(o.anim.order || '')));
    if (o.type === 'image') box.append(h('img', { src: o.src, alt: '', draggable: 'false' }));
    if (o.type === 'equation') TX.equationBox(o, box, th);
    if (o.type === 'smartart') box.innerHTML = DZ.smartArtSvg(o);
    if (o.type === 'icon') DZ.iconBox(o, box, th);
    if (o.type === 'zoom') DZ.zoomBox(o, box, mode, depth);
    if (o.type === 'shape') box.innerHTML = shapeSvg(o, th);
    if (o.type === 'table') {
      const t = h('table', { class: 'stable', style: { fontSize: `${st.size || 14}pt`, color: th.text } });
      const hdr = TBL.opts(o).header;
      o.rows.forEach((row, ri) => {
        const tr = h('tr');
        row.forEach((c, ci) => { if (c.hidden) return; const L = TBL.cellLook(o, ri, ci, th); tr.append(h(ri === 0 && hdr ? 'th' : 'td', { 'data-r': ri, 'data-c': ci, rowspan: c.rs > 1 ? c.rs : null, colspan: c.cs > 1 ? c.cs : null, style: { background: L.bg, color: L.color, fontWeight: L.bold ? '600' : '400', textAlign: L.align || '', borderColor: L.border, borderTop: L.borderTop || '' } }, c.text)); });
        t.append(tr);
      });
      box.append(t);
    }
    if (o.type === 'text' || (o.type === 'shape' && (o.html || mode === 'edit'))) {
      const os = objStyle(o, th);
      const txt = h('div', { class: `otxt v-${st.valign || 'top'}${st.list ? ' list' : ''}`, style: { color: os.color, fontFamily: fontStack(os.font || 'Inter'), fontSize: `${os.size}pt`, textAlign: st.align || (o.type === 'shape' ? 'center' : 'left'), fontWeight: st.bold ? '700' : '', fontStyle: st.italic ? 'italic' : '', background: o.type === 'text' && st.fill ? st.fill : '', border: o.type === 'text' && st.stroke ? `${st.strokeW || 1}px solid ${st.stroke}` : '' } });
      const inner = h('div', { class: 'tin', html: o.html || '' });
      if (o.role && !o.html) { inner.dataset.ph = t(PLACEHOLDER[o.role] || ''); if (mode !== 'edit') inner.classList.add('ph-hidden'); }
      txt.append(inner);
      box.append(txt);
    }
    OB.decorate(o, box, mode);
    DZ.decorateFx(o, box);
    TX.decorateText(o, box);
    if (o.group && mode === 'edit') box.dataset.group = o.group;
    el.append(box);
  }
  const mst = pres.master;
  if (mst && !isMaster) {
    const idx = pres.slides.indexOf(s);
    if (mst.footer) el.append(h('div', { class: 'master-footer', style: { color: th.text } }, mst.footer));
    if (mst.showNumber && idx >= 0) el.append(h('div', { class: 'master-num', style: { color: th.text } }, String(idx + (pres.firstNum ?? 1))));
    if (mst.showDate) el.append(h('div', { class: 'master-date', style: { color: th.text } }, new Date().toLocaleDateString('es-MX')));
  }
  if (mode === 'edit' && pres.grid?.on) { el.classList.add('show-grid'); el.style.setProperty('--grid', `${pres.grid.size || 20}px`); }
  if (isMaster && mode === 'edit') el.append(h('div', { class: 'master-banner' }, 'Patrón: lo que pongas aquí aparece en todas las diapositivas'));
  DS.updateFields(el, s);
  RV.decorateSlide(el, s, mode);
  return el;
}

// ------------------------------------------------------------------ espacio de trabajo
function buildWorkspace(ws) {
  ws.classList.add('pres');
  thumbs = h('aside', { class: 'thumbs', 'aria-label': 'Diapositivas' });
  stageWrap = h('div', { class: 'stagewrap' });
  stage = h('div', { class: 'stage' });
  selLayer = h('div', { class: 'sellayer' });
  stageWrap.append(stage);
  notesEl = h('textarea', { class: 'notes', placeholder: 'Haz clic para agregar notas del orador', 'aria-label': 'Notas del orador' });
  const center = h('div', { class: 'center' }, stageWrap, h('div', { class: 'notesbar' }, notesEl));
  ws.append(thumbs, center, h('div', { id: 'printRoot' }));
  notesEl.addEventListener('focus', () => { notesEl.dataset.before = slide().notes || ''; });
  notesEl.addEventListener('input', () => { slide().notes = notesEl.value; shell.markDirty(); });
  notesEl.addEventListener('blur', () => { if ((notesEl.dataset.before || '') !== notesEl.value) { const v = notesEl.value; slide().notes = notesEl.dataset.before; commit('Notas', () => { slide().notes = v; }); } });
  new ResizeObserver(() => fit()).observe(stageWrap);
  stageWrap.addEventListener('mousedown', onStageDown);
  stageWrap.addEventListener('dblclick', onStageDbl);
  stageWrap.addEventListener('contextmenu', onStageContext);
  addEventListener('keydown', onKey);
  document.addEventListener('copy', onCopy); document.addEventListener('cut', (e) => onCopy(e, true)); document.addEventListener('paste', onPaste);
}

function fit() {
  if (!pres) return;
  const { w: W, h: H } = pres.size;
  if (fitMode) {
    const avW = stageWrap.clientWidth - 64, avH = stageWrap.clientHeight - 48;
    scale = Math.max(0.1, Math.min(avW / W, avH / H));
  }
  const zl = zoomCtl?.querySelector('span'); if (zl) zl.textContent = `${Math.round(scale * 100)}%`;
  stage.style.width = `${W * scale}px`; stage.style.height = `${H * scale}px`;
  if (slideEl) slideEl.style.transform = `scale(${scale})`;
  drawSelection();
}

function renderAll() {
  if (!pres) return;
  cur = Math.max(0, Math.min(cur, pres.slides.length - 1));
  renderStage();
  renderThumbs();
  notesEl.value = slide()?.notes || '';
  statusSlide.textContent = masterMode ? 'Vista Patrón' : `Diapositiva ${cur + 1} de ${pres.slides.length}`;
  renderAnimPanel();
  RV.refresh();
  if (RV.panelOpen('designer')) DZ.renderIdeas();
  reflect();
}
function renderStage() {
  stage.replaceChildren();
  if (!slide()) return;
  slideEl = renderSlide(slide(), 'edit');
  slideEl.style.transformOrigin = '0 0';
  stage.append(slideEl, selLayer);
  if (editing) { const o = objById(editing); if (o) startEditing(o.id, false); else editing = null; }
  fit();
}
function renderThumbs() {
  const scroll = thumbs.scrollTop;
  thumbs.replaceChildren();
  const tw = 172, ts = tw / pres.size.w;
  pres.slides.forEach((s, i) => {
    const mini = renderSlide(s, 'thumb');
    mini.style.transform = `scale(${ts})`; mini.style.transformOrigin = '0 0';
    const frame = h('div', { class: 'tframe', style: { width: `${tw}px`, height: `${pres.size.h * ts}px` } }, mini);
    if (s.section) thumbs.append(h('div', { class: 'thumb-sec', ondblclick: () => renameSection(i) }, s.section));
    const item = h('div', { class: `thumb${i === cur ? ' on' : ''}${s.hidden ? ' hidden-slide' : ''}`, draggable: 'true', 'data-i': i, tabindex: 0 }, h('span', { class: 'n' }, String(i + 1), s.transition?.type && s.transition.type !== 'none' ? h('i', { class: 'tr', title: 'Tiene transición' }, '★') : null), frame);
    item.addEventListener('click', () => goto(i));
    item.addEventListener('contextmenu', (e) => { e.preventDefault(); goto(i); dropdown(item, [{ label: 'Nueva diapositiva', icon: 'slideAdd', run: () => addSlide() }, { label: 'Duplicar diapositiva', icon: 'slideDup', run: duplicateSlide }, { label: 'Eliminar diapositiva', icon: 'slideDel', run: deleteSlide }, { label: s.hidden ? 'Mostrar diapositiva' : 'Ocultar diapositiva', icon: 'eye', run: () => OB.toggleHidden(i) }, '-', { label: 'Presentar desde aquí', icon: 'presentCur', run: () => present(i) }]); });
    item.addEventListener('dragstart', (e) => { e.dataTransfer.setData('text/x-slide', String(i)); item.classList.add('dragging'); });
    item.addEventListener('dragend', () => item.classList.remove('dragging'));
    item.addEventListener('dragover', (e) => { if ([...e.dataTransfer.types].includes('text/x-slide')) { e.preventDefault(); item.classList.add('over'); } });
    item.addEventListener('dragleave', () => item.classList.remove('over'));
    item.addEventListener('drop', (e) => { e.preventDefault(); e.stopPropagation(); item.classList.remove('over'); const from = Number(e.dataTransfer.getData('text/x-slide')); if (Number.isNaN(from) || from === i) return; commit('Mover diapositiva', () => { const [s2] = pres.slides.splice(from, 1); pres.slides.splice(i, 0, s2); cur = i; }); });
    thumbs.append(item);
  });
  thumbs.append(h('button', { class: 'addslide', html: `${icon('plus', 16)} Nueva diapositiva`, onclick: () => addSlide() }));
  thumbs.scrollTop = scroll;
  thumbs.querySelector('.thumb.on')?.scrollIntoView({ block: 'nearest' });
}
const thumbLater = () => { clearTimeout(thumbLater.t); thumbLater.t = setTimeout(renderThumbs, 250); };

function goto(i) {
  if (editing) stopEditing();
  if (i < 0 || i >= pres.slides.length) return;
  cur = i; selected.clear(); renderAll();
}

// ------------------------------------------------------------------ selección y manipulación
function stagePoint(e) { const r = stage.getBoundingClientRect(); return { x: (e.clientX - r.left) / scale, y: (e.clientY - r.top) / scale }; }
function drawSelection(guides = []) {
  selLayer.replaceChildren();
  selLayer.style.width = stage.style.width; selLayer.style.height = stage.style.height;
  for (const id of selected) {
    const o = objById(id); if (!o) continue;
    const box = h('div', { class: `selbox${editing === id ? ' editing' : ''}`, style: { left: `${o.x * scale}px`, top: `${o.y * scale}px`, width: `${o.w * scale}px`, height: `${o.h * scale}px`, transform: o.rot ? `rotate(${o.rot}deg)` : '' } });
    if (selected.size === 1 && editing !== id) {
      for (const hd of ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']) box.append(h('div', { class: `hd ${hd}`, 'data-h': hd }));
      box.append(h('div', { class: 'rot', 'data-h': 'rot', title: 'Girar' }));
    }
    selLayer.append(box);
  }
  DZ.drawGuides(selLayer, scale);
  for (const g of guides) selLayer.append(h('div', { class: `guide ${g.axis}`, style: g.axis === 'v' ? { left: `${g.v * scale}px` } : { top: `${g.v * scale}px` } }));
}
function select(ids, add = false) {
  if (!add) selected.clear();
  ids.forEach((id) => selected.add(id));
  drawSelection(); reflect();
}

function onStageDown(e) {
  if (e.button !== 0) return;
  closeDropdown();
  const handle = e.target.dataset?.h;
  const objEl = e.target.closest('.obj');
  if (editing && objEl && objEl.dataset.id === editing) return; // clic dentro del texto en edición
  if (editing) stopEditing();
  const p0 = stagePoint(e);
  if (handle) { if (selObjs().some((o) => o.locked)) return; startTransform(e, handle, p0); return; }
  if (objEl && slideEl.contains(objEl) && AN.painterActive()) { const a = AN.takePainter(); const id = objEl.dataset.id; commit('Copiar animación', () => { const n = Math.max(0, ...slide().objects.map((o) => o.anim?.order || 0)); objById(id).anim = { ...a, order: n + 1 }; }); shell.ribbon.setOn('animPainter', false); select([id]); return; }
  if (objEl && slideEl.contains(objEl) && OB.painterActive()) { OB.applyPainter(objEl.dataset.id); shell.ribbon.setOn('painter', false); select([objEl.dataset.id]); return; }
  if (objEl && slideEl.contains(objEl)) {
    const id = objEl.dataset.id;
    if (e.shiftKey || e.ctrlKey) { if (selected.has(id)) selected.delete(id); else selected.add(id); drawSelection(); reflect(); return; }
    if (!selected.has(id)) select(OB.expandGroups([id]));
    if (selObjs().some((o) => o.locked)) return;
    startMove(e, p0);
    return;
  }
  // selección por recuadro
  select([]);
  const band = h('div', { class: 'band' }); selLayer.append(band);
  const move = (ev) => {
    const p = stagePoint(ev);
    const x = Math.min(p.x, p0.x), y = Math.min(p.y, p0.y), w = Math.abs(p.x - p0.x), hh = Math.abs(p.y - p0.y);
    Object.assign(band.style, { left: `${x * scale}px`, top: `${y * scale}px`, width: `${w * scale}px`, height: `${hh * scale}px` });
    band.rect = { x, y, w, h: hh };
  };
  const up = () => {
    removeEventListener('mousemove', move); removeEventListener('mouseup', up);
    const r = band.rect; band.remove();
    if (r && (r.w > 3 || r.h > 3)) select(slide().objects.filter((o) => o.x < r.x + r.w && o.x + o.w > r.x && o.y < r.y + r.h && o.y + o.h > r.y).map((o) => o.id));
  };
  addEventListener('mousemove', move); addEventListener('mouseup', up);
}

function snap(o, dx, dy, ids) {
  const { w: W, h: H } = pres.size, th = 6 / scale;
  const others = slide().objects.filter((x) => !ids.has(x.id));
  const gs = DZ.guideSnaps();
  const xs = [0, W / 2, W, ...gs.xs, ...others.flatMap((x) => [x.x, x.x + x.w / 2, x.x + x.w])];
  const ys = [0, H / 2, H, ...gs.ys, ...others.flatMap((x) => [x.y, x.y + x.h / 2, x.y + x.h])];
  const guides = [];
  const best = (cands, vals) => { let b = null; for (const c of cands) for (const v of vals) { const d = c - v.p; if (Math.abs(d) < th && (!b || Math.abs(d) < Math.abs(b.d))) b = { d, c }; } return b; };
  const nx = o.x + dx, ny = o.y + dy;
  const bx = best(xs, [{ p: nx }, { p: nx + o.w / 2 }, { p: nx + o.w }]);
  const by = best(ys, [{ p: ny }, { p: ny + o.h / 2 }, { p: ny + o.h }]);
  if (bx) { dx += bx.d; guides.push({ axis: 'v', v: bx.c }); }
  if (by) { dy += by.d; guides.push({ axis: 'h', v: by.c }); }
  return { dx, dy, guides };
}
function startMove(e, p0) {
  const ids = new Set(selected);
  const start = [...ids].map((id) => ({ o: objById(id), x: objById(id).x, y: objById(id).y }));
  const snapshot = JSON.stringify({ pres, cur });
  let moved = false;
  const lead = start[0];
  const move = (ev) => {
    const p = stagePoint(ev);
    let dx = p.x - p0.x, dy = p.y - p0.y;
    if (!moved && Math.hypot(dx, dy) * scale < 3) return;
    moved = true;
    if (ev.shiftKey) { if (Math.abs(dx) > Math.abs(dy)) dy = 0; else dx = 0; }
    const sn = ev.altKey ? { dx, dy, guides: [] } : snap({ ...lead.o, x: lead.x, y: lead.y }, dx, dy, ids);
    if (pres.grid?.snap && !ev.altKey) { sn.dx = OB.snapToGrid(lead.x + sn.dx) - lead.x; sn.dy = OB.snapToGrid(lead.y + sn.dy) - lead.y; }
    start.forEach((s) => { s.o.x = Math.round(s.x + sn.dx); s.o.y = Math.round(s.y + sn.dy); const el = slideEl.querySelector(`[data-id="${s.o.id}"]`); if (el) { el.style.left = `${s.o.x}px`; el.style.top = `${s.o.y}px`; } });
    drawSelection(sn.guides);
  };
  const up = () => {
    removeEventListener('mousemove', move); removeEventListener('mouseup', up);
    if (moved) { undoStack.push(snapshot); redoStack.length = 0; shell.markDirty(); drawSelection(); thumbLater(); }
  };
  addEventListener('mousemove', move); addEventListener('mouseup', up);
}
function startTransform(e, handle, p0) {
  e.preventDefault();
  const o = objById([...selected][0]); if (!o) return;
  const s0 = { x: o.x, y: o.y, w: o.w, h: o.h, rot: o.rot || 0 };
  const snapshot = JSON.stringify({ pres, cur });
  const keepRatio = o.type === 'image';
  const move = (ev) => {
    const p = stagePoint(ev);
    if (handle === 'rot') {
      const cx = s0.x + s0.w / 2, cy = s0.y + s0.h / 2;
      let a = (Math.atan2(p.y - cy, p.x - cx) * 180) / Math.PI + 90;
      if (ev.shiftKey || Math.abs(a % 90) < 4 || Math.abs(a % 90) > 86) a = Math.round(a / (ev.shiftKey ? 15 : 90)) * (ev.shiftKey ? 15 : 90);
      o.rot = Math.round(((a % 360) + 360) % 360);
    } else {
      let { x, y, w, h: hh } = s0;
      const dx = p.x - p0.x, dy = p.y - p0.y;
      if (handle.includes('e')) w = Math.max(10, s0.w + dx);
      if (handle.includes('s')) hh = Math.max(10, s0.h + dy);
      if (handle.includes('w')) { w = Math.max(10, s0.w - dx); x = s0.x + s0.w - w; }
      if (handle.includes('n')) { hh = Math.max(10, s0.h - dy); y = s0.y + s0.h - hh; }
      if ((keepRatio || ev.shiftKey) && handle.length === 2) { const r = s0.h / s0.w; if (Math.abs(dx) > Math.abs(dy)) { hh = w * r; if (handle.includes('n')) y = s0.y + s0.h - hh; } else { w = hh / r; if (handle.includes('w')) x = s0.x + s0.w - w; } }
      Object.assign(o, { x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(hh) });
    }
    const el = slideEl.querySelector(`[data-id="${o.id}"]`);
    if (el) { Object.assign(el.style, { left: `${o.x}px`, top: `${o.y}px`, width: `${o.w}px`, height: `${o.h}px`, transform: o.rot ? `rotate(${o.rot}deg)` : '' }); if (o.type === 'shape') { const n = renderSlide({ ...slide(), objects: [o] }, 'edit').querySelector('.obj'); el.innerHTML = n.innerHTML; } }
    drawSelection();
  };
  const up = () => { removeEventListener('mousemove', move); removeEventListener('mouseup', up); undoStack.push(snapshot); redoStack.length = 0; shell.markDirty(); renderStage(); thumbLater(); };
  addEventListener('mousemove', move); addEventListener('mouseup', up);
}

// ------------------------------------------------------------------ edición de texto
function onStageDbl(e) {
  const objEl = e.target.closest('.obj'); if (!objEl) return;
  const o = objById(objEl.dataset.id);
  if (o?.type === 'chart') { editChart(o); return; }
  if (o?.type === 'equation') { TX.editEquation(o); return; }
  if (o?.type === 'smartart') { DZ.editSmartArt(o); return; }
  if (o?.type === 'zoom') { const i = pres.slides.findIndex((x) => x.id === o.target); if (i >= 0) goto(i); return; }
  if (o && (o.type === 'text' || o.type === 'shape' || o.type === 'table')) startEditing(o.id, true, e);
}
function startEditing(id, placeCaret = true, ev = null) {
  const o = objById(id); if (!o) return;
  editing = id; selected = new Set([id]);
  let el = slideEl.querySelector(`[data-id="${id}"]`);
  if (o.type === 'table') {
    el.querySelectorAll('td,th').forEach((c) => { c.contentEditable = 'true'; c.addEventListener('focus', () => TBL.setCurrent(id, Number(c.dataset.r), Number(c.dataset.c))); });
    const first = ev ? ev.target.closest('td,th') : el.querySelector('td,th');
    first?.focus();
    el.addEventListener('focusout', () => setTimeout(() => { if (editing === id && !el.contains(document.activeElement)) stopEditing(); }, 0));
    drawSelection(); reflect(); return;
  }
  let tin = el.querySelector('.tin');
  if (!tin) { renderStage(); el = slideEl.querySelector(`[data-id="${id}"]`); tin = el.querySelector('.tin'); }
  if (!tin) return;
  tin.contentEditable = 'true'; tin.spellcheck = true;
  tin.dataset.before = o.html || '';
  tin.focus();
  if (o.style?.list && !o.html) { document.execCommand('insertUnorderedList'); }
  if (placeCaret) {
    const s = document.getSelection(); s.removeAllRanges();
    let r = null;
    if (ev && document.caretRangeFromPoint) r = document.caretRangeFromPoint(ev.clientX, ev.clientY);
    if (!r || !tin.contains(r.startContainer)) { r = document.createRange(); r.selectNodeContents(tin); r.collapse(false); }
    s.addRange(r);
  }
  tin.oninput = () => { o.html = cleanHtml(tin.innerHTML); shell.markDirty(); thumbLater(); };
  tin.onkeydown = (e) => { if (e.key === 'Escape') { e.preventDefault(); stopEditing(); } e.stopPropagation(); if ((e.ctrlKey || e.metaKey) && ['b', 'i', 'u'].includes(e.key.toLowerCase())) { e.preventDefault(); document.execCommand({ b: 'bold', i: 'italic', u: 'underline' }[e.key.toLowerCase()]); o.html = cleanHtml(tin.innerHTML); } };
  drawSelection(); reflect();
}
const cleanHtml = (s) => (s.replace(/<br>$/, '').trim() === '' || s === '<ul><li><br></li></ul>' ? '' : s);
function stopEditing() {
  const id = editing; if (!id) return;
  const o = objById(id); editing = null;
  const el = slideEl?.querySelector(`[data-id="${id}"]`);
  if (o && el) {
    if (o.type === 'table') {
      const before = JSON.stringify(o.rows);
      const cells = [...el.querySelectorAll('td,th')]; let k = 0;
      o.rows.forEach((row) => row.forEach((c) => { if (!c.hidden) c.text = cells[k++]?.innerText.trim() ?? c.text; }));
      if (JSON.stringify(o.rows) !== before) { const after = clone(o.rows); o.rows = JSON.parse(before); commit('Editar tabla', () => { objById(id).rows = after; }); return; }
    } else {
      const tin = el.querySelector('.tin');
      const after = cleanHtml(tin?.innerHTML || '');
      const before = tin?.dataset.before ?? '';
      if (after !== before) { o.html = before; commit('Editar texto', () => { objById(id).html = after; }); return; }
    }
  }
  renderStage(); renderThumbs();
}

// ------------------------------------------------------------------ teclado y portapapeles
let clipboard = null;
function onKey(e) {
  if (!pres || $('.backstage:not([hidden])') || $('.modal-back') || $('.show')) return;
  const tag = document.activeElement?.tagName;
  if (editing || tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || document.activeElement?.isContentEditable) return;
  const mod = e.ctrlKey || e.metaKey;
  if ((e.key === 'Delete' || e.key === 'Backspace') && selected.size) { e.preventDefault(); deleteSelected(); return; }
  if (e.key.startsWith('Arrow') && selected.size) {
    e.preventDefault();
    const d = e.shiftKey ? 10 : 1;
    const [dx, dy] = { ArrowLeft: [-d, 0], ArrowRight: [d, 0], ArrowUp: [0, -d], ArrowDown: [0, d] }[e.key];
    if (!onKey.nudging) { undoStack.push(JSON.stringify({ pres, cur })); redoStack.length = 0; onKey.nudging = true; setTimeout(() => { onKey.nudging = false; }, 800); }
    selected.forEach((id) => { const o = objById(id); o.x += dx; o.y += dy; });
    shell.markDirty(); renderStage(); thumbLater(); return;
  }
  if (!selected.size && (e.key === 'ArrowDown' || e.key === 'PageDown')) { e.preventDefault(); goto(cur + 1); return; }
  if (!selected.size && (e.key === 'ArrowUp' || e.key === 'PageUp')) { e.preventDefault(); goto(cur - 1); return; }
  if (e.key === 'Escape') { select([]); return; }
  if (e.key === 'Enter' && selected.size === 1) { e.preventDefault(); startEditing([...selected][0]); return; }
  if (mod && e.key.toLowerCase() === 'a') { e.preventDefault(); select(slide().objects.map((o) => o.id)); return; }
  if (mod && e.key.toLowerCase() === 'd' && selected.size) { e.preventDefault(); duplicateObjects(); return; }
  if (e.key === 'F5') { e.preventDefault(); present(e.shiftKey ? cur : 0); return; }
  if (e.key === 'F4' && selected.size) { e.preventDefault(); OB.posSizeDialog(); return; }
  if (e.key === 'F3' && e.shiftKey && selected.size) { e.preventDefault(); DS.duplicateDialog(); return; }
  if (e.key === 'F8' && selected.size) { e.preventDefault(); TZ.editPoints(); return; }
  if (e.key === 'F5' && e.shiftKey && (e.ctrlKey || e.metaKey)) { e.preventDefault(); NV.navigator(); return; }
  if (mod && e.key.toLowerCase() === 'k' && selected.size) { e.preventDefault(); OB.linkDialog(); return; }
  if (mod && e.shiftKey && e.key.toLowerCase() === 'g') { e.preventDefault(); if (e.altKey) OB.ungroup(); else OB.group(); return; }
  if (mod && (e.key === '+' || e.key === '=') && selected.size) { e.preventDefault(); OB.zStep(e.shiftKey ? 9 : 1); return; }
  if (mod && e.key === '-' && selected.size) { e.preventDefault(); OB.zStep(-1); return; }
  if (!mod && !e.altKey && e.key.length === 1 && selected.size === 1) {
    const o = objById([...selected][0]);
    if (o.type === 'text' || o.type === 'shape') { startEditing(o.id); }
  }
}
function onCopy(e, cut = false) {
  if (editing || !pres || !selected.size || ['INPUT', 'TEXTAREA'].includes(document.activeElement?.tagName) || document.activeElement?.isContentEditable) return;
  clipboard = slide().objects.filter((o) => selected.has(o.id)).map(clone);
  e.clipboardData.setData('text/plain', clipboard.map((o) => (o.html ? new DOMParser().parseFromString(o.html, 'text/html').body.innerText : '')).join('\n'));
  e.clipboardData.setData('application/x-impresiona', JSON.stringify(clipboard));
  e.preventDefault();
  if (cut) deleteSelected();
}
function onPaste(e) {
  if (editing || !pres || ['INPUT', 'TEXTAREA'].includes(document.activeElement?.tagName) || document.activeElement?.isContentEditable) return;
  const data = e.clipboardData.getData('application/x-impresiona');
  if (data) { e.preventDefault(); pasteObjects(JSON.parse(data)); return; }
  const img = [...e.clipboardData.items].find((i) => i.type.startsWith('image/'));
  if (img) { e.preventDefault(); const rd = new FileReader(); rd.onload = () => addImage(rd.result); rd.readAsDataURL(img.getAsFile()); return; }
  const text = e.clipboardData.getData('text/plain');
  if (text) { e.preventDefault(); addTextBox(esc(text).replace(/\n/g, '<br>')); }
}
function pasteObjects(list) {
  const fresh = list.map((o) => ({ ...clone(o), id: uid(), x: o.x + 20, y: o.y + 20, role: undefined }));
  commit('Pegar', () => { slide().objects.push(...fresh); });
  select(fresh.map((o) => o.id));
}
function deleteSelected() { const ids = new Set(selected); commit('Eliminar', () => { slide().objects = slide().objects.filter((o) => !ids.has(o.id)); selected.clear(); }); }
function duplicateObjects() { pasteObjects(slide().objects.filter((o) => selected.has(o.id))); }

// ------------------------------------------------------------------ insertar
function center(w, hh) { return { x: Math.round((pres.size.w - w) / 2), y: Math.round((pres.size.h - hh) / 2), w, h: hh }; }
function addTextBox(html = '') {
  const o = { id: uid(), type: 'text', ...center(420, 70), rot: 0, html, style: { size: 24 } };
  commit('Cuadro de texto', () => slide().objects.push(o));
  select([o.id]);
  if (!html) setTimeout(() => startEditing(o.id), 30);
}
function addShape(shape) {
  const sz = shape === 'line' || shape === 'lineArrow' ? [300, 20] : /Arrow$|^arrow$|chevron|homePlate/.test(shape) && !/up|down/.test(shape) ? [220, 120] : [220, 160];
  const o = { id: uid(), type: 'shape', shape, ...center(...sz), rot: 0, html: '', style: { valign: 'middle', align: 'center' } };
  commit('Forma', () => slide().objects.push(o));
  select([o.id]);
}
function addImage(src) {
  const img = new Image();
  img.onload = () => {
    const max = Math.min(pres.size.w * 0.7, img.naturalWidth), r = img.naturalHeight / img.naturalWidth;
    let w = max, hh = w * r; if (hh > pres.size.h * 0.8) { hh = pres.size.h * 0.8; w = hh / r; }
    const o = { id: uid(), type: 'image', src, ...center(Math.round(w), Math.round(hh)), rot: 0 };
    commit('Imagen', () => slide().objects.push(o)); select([o.id]);
  };
  img.src = src;
}
async function insertImage() { const f = await api?.openImage(); if (!f) return; const b64 = btoa(Array.from(f.bytes, (c) => String.fromCharCode(c)).join('')); addImage(`data:${f.mime};base64,${b64}`); }
async function insertTable() {
  const v = await form('Insertar tabla', [{ name: 'cols', label: 'Columnas', type: 'number', value: 3, min: 1, max: 12 }, { name: 'rows', label: 'Filas', type: 'number', value: 4, min: 1, max: 20 }], 'Insertar');
  if (!v) return;
  const rows = Array.from({ length: v.rows }, (_, r) => Array.from({ length: v.cols }, (_, c) => ({ text: r === 0 ? `Encabezado ${c + 1}` : '', rs: 1, cs: 1 })));
  const o = { id: uid(), type: 'table', ...center(Math.min(pres.size.w - 120, v.cols * 160), v.rows * 44), rot: 0, rows, style: { size: 16 } };
  commit('Tabla', () => slide().objects.push(o)); select([o.id]);
}

// ------------------------------------------------------------------ gráficos
function insertChart(opts) {
  const data = typeof opts.data === 'string' ? parseChartData(opts.data) : opts.data;
  const o = { id: uid(), type: 'chart', ...center(Math.min(640, pres.size.w - 120), Math.min(380, pres.size.h - 120)), rot: 0, chartType: opts.type || 'column', title: opts.title || '', data };
  commit('Gráfico', () => slide().objects.push(o)); select([o.id]);
  return o;
}
// Insertar o editar un gráfico con su hoja de datos (como en PowerPoint)
async function chartDialog(o) {
  const m = o ? { cats: [...(o.data?.cats || [])], series: clone(o.data?.series || []) } : { cats: ['Ene', 'Feb', 'Mar', 'Abr'], series: [{ name: 'Serie 1', values: [10, 12, 9, 15] }, { name: 'Serie 2', values: [14, 18, 20, 22] }] };
  const type = h('select', { name: 'type' }, ...CHART_TYPES.map(([v, l]) => h('option', { value: v, selected: v === (o?.chartType || 'column') ? true : null }, t(l))));
  const title = h('input', { name: 'title', value: o?.title || '' });
  const labels = h('input', { type: 'checkbox', name: 'labels', checked: o?.labels ? true : null });
  const fx3d = h('input', { type: 'checkbox', name: 'fx3d', checked: o?.fx3d !== false ? true : null });
  const legend = h('select', { name: 'legend' }, ...[['auto', 'Automática'], ['on', 'Mostrar'], ['off', 'Ocultar']].map(([v, l]) => h('option', { value: v, selected: v === (o?.legend === true ? 'on' : o?.legend === false ? 'off' : 'auto') ? true : null }, t(l))));
  const g = dataGrid(m);
  const prev = h('div', { class: 'gx-prev' });
  const spec = () => ({ chartType: type.value, title: title.value, labels: labels.checked || undefined, fx3d: fx3d.checked ? undefined : false, legend: legend.value === 'on' ? true : legend.value === 'off' ? false : undefined, data: { cats: m.cats, series: m.series } });
  const refresh = () => { g.read(); prev.innerHTML = chartSvg(spec(), theme(), 330, 210); };
  const btn = (label, fn) => h('button', { class: 'btn', type: 'button', onclick: () => { g.read(); fn(); g.build(); refresh(); } }, t(label));
  const tools = h('div', { class: 'gx-tools' },
    btn('Agregar categoría', () => { m.cats.push(`${t('Categoría')} ${m.cats.length + 1}`); m.series.forEach((sr) => sr.values.push(null)); }),
    btn('Quitar categoría', () => { if (m.cats.length > 1) { m.cats.pop(); m.series.forEach((sr) => sr.values.pop()); } }),
    btn('Agregar serie', () => { m.series.push({ name: `${t('Serie')} ${m.series.length + 1}`, values: m.cats.map(() => null) }); }),
    btn('Quitar serie', () => { if (m.series.length > 1) m.series.pop(); }),
    btn('Cambiar filas y columnas', () => { const cats = m.series.map((sr) => sr.name); const series = m.cats.map((c, i) => ({ name: c, values: m.series.map((sr) => sr.values[i]) })); m.cats = cats; m.series = series; }));
  const body = h('div', { class: 'gx-dlg', oninput: refresh, onchange: refresh },
    h('div', { class: 'gx-row' }, h('label', { class: 'field' }, h('span', {}, t('Tipo de gráfico')), type), h('label', { class: 'field' }, h('span', {}, t('Título del gráfico')), title), h('label', { class: 'field' }, h('span', {}, t('Leyenda')), legend), h('label', { class: 'chk' }, labels, h('span', {}, t('Etiquetas de datos'))), h('label', { class: 'chk' }, fx3d, h('span', {}, t('Efecto 3D')))),
    h('div', { class: 'gx-main' }, h('div', { class: 'gx-data' }, h('p', { class: 'gx-hint' }, t('Escriba o pegue los datos: la primera fila son los nombres de las series y la primera columna, las categorías. En Dispersión (XY), la primera serie son los valores de X.')), h('div', { class: 'gx-scroll' }, g.el), tools), prev));
  refresh();
  const ok = await modal({ title: t(o ? 'Editar datos del gráfico' : 'Insertar gráfico'), body, width: '900px', buttons: [{ label: 'Cancelar', value: null }, { label: o ? 'Aceptar' : 'Insertar', value: true, primary: true }] });
  if (!ok) return null;
  refresh();
  if (!m.series.length || !m.cats.length) { toast('El gráfico no tiene datos.'); return null; }
  return spec();
}
async function addChartUI() { const v = await chartDialog(null); if (v) { const o = insertChart({ type: v.chartType, title: v.title, data: v.data }); commit('Gráfico', () => { const x = objById(o.id); if (v.labels) x.labels = true; if (v.legend != null) x.legend = v.legend; if (v.fx3d === false) x.fx3d = false; }); } }
async function editChart(o) { const v = await chartDialog(o); if (!v) return; commit('Editar gráfico', () => { const x = objById(o.id); x.chartType = v.chartType; x.title = v.title; x.data = clone(v.data); if (v.labels) x.labels = true; else delete x.labels; if (v.legend != null) x.legend = v.legend; else delete x.legend; if (v.fx3d === false) x.fx3d = false; else delete x.fx3d; }); }

// ------------------------------------------------------------------ patrón de diapositivas
function toggleMaster(on = !masterMode) {
  if (editing) stopEditing();
  masterMode = on; selected.clear();
  pres.master ||= { objects: [], footer: '', showNumber: false, showDate: false };
  shell.workspace.classList.toggle('master-mode', on);
  shell.ribbon.setOn('master', on);
  renderAll();
  if (on) toast('Vista Patrón: inserta logotipos, formas o texto que deban repetirse. Pulsa de nuevo para salir.');
}
async function footerDialog() {
  pres.master ||= { objects: [], footer: '', showNumber: false, showDate: false };
  const m = pres.master;
  const v = await form('Encabezado y pie de página', [{ name: 'footer', label: 'Pie de página (en todas las diapositivas)', value: m.footer }, { name: 'showNumber', label: 'Número de diapositiva', type: 'checkbox', value: m.showNumber }, { name: 'showDate', label: 'Fecha', type: 'checkbox', value: m.showDate }], 'Aplicar a todas');
  if (!v) return;
  commit('Pie de página', () => Object.assign(pres.master, v));
}

// ------------------------------------------------------------------ clasificador y secciones
function toggleSorter(on = !sorterMode) {
  if (editing) stopEditing();
  sorterMode = on;
  shell.workspace.classList.toggle('sorting', on);
  shell.ribbon.setOn('sorter', on);
  if (on) renderSorter(); else { sorterEl?.replaceChildren(); renderAll(); }
}
let sorterEl = null;
function renderSorter() {
  if (!sorterEl) { sorterEl = h('div', { class: 'sorter' }); shell.workspace.append(sorterEl); }
  sorterEl.replaceChildren();
  const tw = 220, ts = tw / pres.size.w;
  let grid = null;
  pres.slides.forEach((s, i) => {
    if (s.section || i === 0) {
      sorterEl.append(h('div', { class: 'sec-head' }, h('b', {}, s.section || 'Sección predeterminada'), h('small', {}, `${countSection(i)} diapositivas`), h('button', { class: 'rb sm', title: 'Cambiar nombre', html: icon('textbox', 15), onclick: () => renameSection(i) })));
      if (!s.section) sorterEl.lastChild.classList.add('default');
      grid = h('div', { class: 'sgrid' }); sorterEl.append(grid);
    }
    const mini = renderSlide(s, 'thumb'); mini.style.transform = `scale(${ts})`; mini.style.transformOrigin = '0 0';
    const item = h('div', { class: `sitem${i === cur ? ' on' : ''}`, draggable: 'true', tabindex: 0 }, h('div', { class: 'tframe', style: { width: `${tw}px`, height: `${pres.size.h * ts}px` } }, mini), h('span', {}, String(i + 1)));
    item.addEventListener('click', () => { cur = i; renderSorter(); });
    item.addEventListener('dblclick', () => { cur = i; toggleSorter(false); });
    item.addEventListener('dragstart', (e) => e.dataTransfer.setData('text/x-slide', String(i)));
    item.addEventListener('dragover', (e) => { e.preventDefault(); item.classList.add('over'); });
    item.addEventListener('dragleave', () => item.classList.remove('over'));
    item.addEventListener('drop', (e) => { e.preventDefault(); const from = Number(e.dataTransfer.getData('text/x-slide')); if (Number.isNaN(from) || from === i) return; commit('Mover diapositiva', () => { const [m] = pres.slides.splice(from, 1); pres.slides.splice(i, 0, m); cur = i; }); renderSorter(); });
    grid.append(item);
  });
}
function countSection(start) { let n = 1; for (let k = start + 1; k < pres.slides.length && !pres.slides[k].section; k++) n++; return n; }
async function addSection() {
  const v = await form('Agregar sección', [{ name: 'n', label: 'Nombre de la sección (empieza en la diapositiva actual)', value: 'Nueva sección' }], 'Agregar');
  if (v?.n?.trim()) { commit('Sección', () => { pres.slides[cur].section = v.n.trim(); }); if (sorterMode) renderSorter(); }
}
async function renameSection(i) {
  const v = await form('Cambiar nombre de sección', [{ name: 'n', label: 'Nombre (vacío para quitar la sección)', value: pres.slides[i].section || '' }], 'Aceptar');
  if (!v) return;
  commit('Sección', () => { if (v.n.trim()) pres.slides[i].section = v.n.trim(); else delete pres.slides[i].section; });
  if (sorterMode) renderSorter();
}

// ------------------------------------------------------------------ panel de animación
let animPanel = null;
function toggleAnimPanel(force) {
  if (!animPanel) { animPanel = h('aside', { class: 'animpanel', hidden: true }); stageWrap.parentElement.append(animPanel); }
  animPanel.hidden = force !== undefined ? !force : !animPanel.hidden;
  shell.ribbon.setOn('animPanel', !animPanel.hidden);
  renderAnimPanel();
}
function renderAnimPanel() {
  if (!animPanel || animPanel.hidden) return;
  const s = slide();
  const items = s.objects.filter((o) => o.anim && o.anim.type !== 'none').sort((a, b) => (a.anim.order || 0) - (b.anim.order || 0));
  const label = (o) => { const t = o.html ? new DOMParser().parseFromString(o.html, 'text/html').body.textContent.trim() : ''; return t ? t.slice(0, 26) : ({ image: 'Imagen', shape: 'Forma', chart: 'Gráfico', table: 'Tabla', text: 'Cuadro de texto' }[o.type]); };
  const head = h('div', { class: 'sp-head' }, h('b', {}, 'Panel de animación'), h('button', { class: 'rb sm', html: icon('close', 16), onclick: () => toggleAnimPanel(false) }));
  const body = h('div', { class: 'ap-body' });
  if (!items.length) body.append(h('p', { class: 'sp-empty' }, 'Selecciona un objeto y elige una animación en la pestaña Animaciones.'));
  items.forEach((o, k) => {
    const start = h('select', {}, ...[['click', 'Al hacer clic'], ['with', 'Con la anterior'], ['after', 'Después de la anterior']].map(([v, l]) => h('option', { value: v, selected: (o.anim.start || 'click') === v ? true : null }, l)));
    const dur = h('input', { type: 'number', step: 0.1, min: 0.1, max: 10, value: o.anim.dur || 0.6, title: 'Duración (s)' });
    const delay = h('input', { type: 'number', step: 0.1, min: 0, max: 30, value: o.anim.delay || 0, title: 'Retraso (s)' });
    const upd = (patch) => commit('Animación', () => { const a = objById(o.id).anim; Object.assign(a, patch); for (const k of Object.keys(patch)) if (patch[k] === undefined || patch[k] === '') delete a[k]; });
    const dirs = AN.DIRS[o.anim.type];
    const dirSel = dirs ? h('select', { title: 'Opciones de efecto' }, ...dirs.map(([v, l]) => h('option', { value: v, selected: (o.anim.dir || AN.defaultDir(o.anim.type)) === v ? true : null }, l))) : null;
    dirSel?.addEventListener('change', () => upd({ dir: dirSel.value }));
    const rep = h('select', { title: 'Repetir' }, ...[['1', 'Sin repetir'], ['2', '2 veces'], ['3', '3 veces'], ['5', '5 veces'], ['10', '10 veces']].map(([v, l]) => h('option', { value: v, selected: String(o.anim.repeat || 1) === v ? true : null }, l)));
    rep.addEventListener('change', () => upd({ repeat: rep.value === '1' ? undefined : Number(rep.value) }));
    const trig = o.anim.trigger ? objById(o.anim.trigger) : null;
    start.addEventListener('change', () => upd({ start: start.value }));
    dur.addEventListener('change', () => upd({ dur: Number(dur.value) }));
    delay.addEventListener('change', () => upd({ delay: Number(delay.value) }));
    const move = (d) => { const j = k + d; if (j < 0 || j >= items.length) return; commit('Orden', () => { const a = objById(items[k].id).anim, b = objById(items[j].id).anim; [a.order, b.order] = [b.order, a.order]; }); };
    body.append(h('div', { class: `ap-item${selected.has(o.id) ? ' on' : ''}`, onclick: (e) => { if (e.target.tagName === 'DIV' || e.target.tagName === 'B') select([o.id]); } },
      h('div', { class: 'ap-row' }, h('span', { class: 'anim-num' }, String(k + 1)), h('b', {}, label(o)), h('small', {}, ANIM_NAMES[o.anim.type] || o.anim.type)),
      h('div', { class: 'ap-row' }, start, h('label', {}, 'Dur. ', dur), h('label', {}, 'Ret. ', delay)),
      h('div', { class: 'ap-row' }, dirSel, rep, o.html ? h('label', { class: 'chk' }, h('input', { type: 'checkbox', checked: o.anim.by === 'para' ? true : null, onchange: (e) => upd({ by: e.target.checked ? 'para' : undefined }) }), 'Por párrafo') : null),
      trig ? h('div', { class: 'ap-row ap-trig' }, `⚡ ${t('Al hacer clic en')} ${NV.objName(trig, slide().objects.indexOf(trig))}`) : null,
      h('div', { class: 'ap-row end' }, h('button', { class: 'rb sm', title: 'Antes', html: icon('chevronDown', 15).replace('M6 9l6 6 6-6', 'M6 15l6-6 6 6'), onclick: () => move(-1) }), h('button', { class: 'rb sm', title: 'Después', html: icon('chevronDown', 15), onclick: () => move(1) }), h('button', { class: 'rb sm', title: 'Quitar', html: icon('trash', 15), onclick: () => commit('Quitar animación', () => { delete objById(o.id).anim; }) }))));
  });
  body.append(h('button', { class: 'btn', style: { marginTop: '8px' }, onclick: () => present(cur) }, 'Reproducir desde esta diapositiva'));
  animPanel.replaceChildren(head, body);
}

// ------------------------------------------------------------------ exportar imágenes
async function exportImages() {
  if (!api?.renderSlides) return;
  toast('Creando las imágenes…');
  const r = await api.renderSlides({ pres: JSON.parse(JSON.stringify(pres)), base: 'Diapositiva' });
  if (r) toast(`${r.files.length} imágenes guardadas`, { action: { label: 'Mostrar', run: () => api.showInFolder(r.files[0]) } });
}

// ------------------------------------------------------------------ diapositivas
function newSlide(layout = 'content') { return { id: uid(), layout, bg: null, notes: '', transition: { type: 'none', dur: 0.6 }, objects: layoutObjects(layout, pres.size.w, pres.size.h, uid) }; }
function addSlide(layout) {
  const lay = layout || (slide()?.layout === 'title' ? 'content' : slide()?.layout || 'content');
  commit('Nueva diapositiva', () => { pres.slides.splice(cur + 1, 0, newSlide(lay === 'blank' && !layout ? 'content' : lay)); cur += 1; selected.clear(); });
}
function duplicateSlide() { commit('Duplicar diapositiva', () => { const c = clone(slide()); c.id = uid(); c.objects.forEach((o) => { o.mk = o.mk || o.id; o.id = uid(); }); pres.slides.splice(cur + 1, 0, c); cur += 1; }); }
function deleteSlide() {
  if (pres.slides.length === 1) { commit('Eliminar diapositiva', () => { pres.slides[0] = newSlide('title'); }); return; }
  commit('Eliminar diapositiva', () => { pres.slides.splice(cur, 1); cur = Math.min(cur, pres.slides.length - 1); selected.clear(); });
}
function setLayout(layout) {
  commit('Diseño', () => {
    const s = slide();
    const old = s.objects.filter((o) => o.role);
    const fresh = layoutObjects(layout, pres.size.w, pres.size.h, uid);
    fresh.forEach((f) => { const prev = old.find((o) => o.role === f.role && !o.used); if (prev) { f.html = prev.html; prev.used = true; } });
    s.objects = [...fresh, ...s.objects.filter((o) => !o.role)];
    s.layout = layout;
  });
}

// ------------------------------------------------------------------ formato
const selObjs = () => slide().objects.filter((o) => selected.has(o.id));
function textCmd(cmd, val) {
  if (editing) {
    document.execCommand('styleWithCSS', false, true);
    document.execCommand(cmd, false, val);
    const o = objById(editing); const tin = slideEl.querySelector(`[data-id="${editing}"] .tin`); if (o && tin) { o.html = cleanHtml(tin.innerHTML); shell.markDirty(); }
    reflect(); return true;
  }
  return false;
}
function syncEditing() { const o = editing && objById(editing); const tin = o && slideEl.querySelector(`[data-id="${editing}"] .tin`); if (o && tin) { o.html = cleanHtml(tin.innerHTML); shell.markDirty(); thumbLater(); } reflect(); }
function styleObjs(patch) {
  if (!selected.size) { toast('Selecciona primero un objeto.'); return; }
  commit('Formato', () => selObjs().forEach((o) => { o.style = { ...(o.style || {}), ...patch }; for (const k of Object.keys(patch)) if (patch[k] === undefined) delete o.style[k]; }));
}
function applyFontSize(size) {
  if (editing) {
    document.execCommand('styleWithCSS', false, true); document.execCommand('fontSize', false, '7');
    slideEl.querySelectorAll('[data-id] .tin span[style*="xxx-large"], [data-id] .tin font[size="7"]').forEach((el) => { const sp = document.createElement('span'); sp.style.fontSize = `${size}pt`; sp.innerHTML = el.innerHTML; el.replaceWith(sp); });
    const o = objById(editing); const tin = slideEl.querySelector(`[data-id="${editing}"] .tin`); if (o && tin) { o.html = cleanHtml(tin.innerHTML); shell.markDirty(); }
    return;
  }
  styleObjs({ size: Number(size) });
}
function arrange(kind, toSlide = false) {
  if (!toSlide && kind !== 'front' && kind !== 'back' && selected.size > 1) return OB.alignSel(kind);
  commit('Organizar', () => {
    const objs = slide().objects; const sel = objs.filter((o) => selected.has(o.id)); const rest = objs.filter((o) => !selected.has(o.id));
    if (kind === 'front') slide().objects = [...rest, ...sel];
    if (kind === 'back') slide().objects = [...sel, ...rest];
    const { w: W, h: H } = pres.size;
    sel.forEach((o) => {
      if (kind === 'left') o.x = 0; if (kind === 'hcenter') o.x = Math.round((W - o.w) / 2); if (kind === 'right') o.x = W - o.w;
      if (kind === 'top') o.y = 0; if (kind === 'vcenter') o.y = Math.round((H - o.h) / 2); if (kind === 'bottom') o.y = H - o.h;
    });
  });
}
function reflect() {
  if (!shell || !pres) return;
  const rb = shell.ribbon;
  const one = selected.size === 1 ? objById([...selected][0]) : null;
  const q = (c) => { try { return editing && document.queryCommandState(c); } catch { return false; } };
  rb.setOn('bold', editing ? q('bold') : one?.style?.bold);
  rb.setOn('italic', editing ? q('italic') : one?.style?.italic);
  rb.setOn('underline', q('underline')); rb.setOn('strike', q('strikeThrough')); rb.setOn('sup', q('superscript')); rb.setOn('sub', q('subscript'));
  rb.setOn('justify', editing ? q('justifyFull') : one?.style?.align === 'justify'); rb.setOn('textShadow', !!one?.style?.tshadow);
  const al = one?.style?.align || 'left';
  rb.setOn('alignLeft', al === 'left'); rb.setOn('alignCenter', al === 'center'); rb.setOn('alignRight', al === 'right');
  if (one) { rb.setValue('fontSize', String(one.style?.size || 20)); rb.setValue('fontName', one.style?.font || (one.role === 'title' ? theme().titleFont : theme().bodyFont)); }
  rb.setContextual('format', selected.size > 0);
  rb.setOn('hideSlide', !!slide()?.hidden); rb.setOn('grid', !!pres.grid?.on); rb.setOn('snapGrid', !!pres.grid?.snap);
  rb.setContextual('media', selObjs().some((o) => o.type === 'media'));
  rb.setContextual('tableDesign', selObjs().some((o) => o.type === 'table'));
  rb.setContextual('camera', selObjs().some((o) => o.type === 'camera'));
  rb.setOn('useNarration', pres.useNarration !== false && pres.slides.some((s) => s.narration));
  rb.setOn('useTimings', pres.useTimings !== false && pres.slides.some((s) => s.advanceAfter > 0));
  rb.setOn('advClick', !slide()?.noClick); rb.setOn('animPainter', AN.painterActive());
  $$('.themegal .gi').forEach((g) => g.classList.toggle('on', g.dataset.theme === pres.theme));
  $$('.transgal .gi').forEach((g) => g.classList.toggle('on', g.dataset.t === (slide()?.transition?.type || 'none')));
  $$('.animgal .gi').forEach((g) => g.classList.toggle('on', g.dataset.a === (one?.anim?.type || 'none')));
}

// menú contextual de un objeto (como PowerPoint: tamaño, formato, recorte, cambiar imagen…)
function objectContextItems() {
  const l = selObjs(); const one = l.length === 1 ? l[0] : null; const img = one?.type === 'image';
  const shapeLike = l.some((o) => ['shape', 'text', 'image'].includes(o.type));
  return [
    { label: 'Cortar', icon: 'cut', kbd: 'Ctrl+X', run: () => document.execCommand('cut') }, { label: 'Copiar', icon: 'copy', kbd: 'Ctrl+C', run: () => document.execCommand('copy') },
    { label: 'Pegar', icon: 'paste', kbd: 'Ctrl+V', run: () => { if (clipboard) pasteObjects(clipboard); } }, { label: 'Duplicar', icon: 'slideDup', kbd: 'Ctrl+D', run: duplicateObjects },
    ...(img ? ['-', { label: 'Cambiar imagen…', icon: 'changePic', run: changePicture }] : []),
    '-', ...(l.length > 1 ? [{ label: 'Agrupar', icon: 'group', run: () => onCommand('group') }] : []), ...(one?.type === 'group' ? [{ label: 'Desagrupar', icon: 'close', run: () => onCommand('ungroup') }] : []),
    { label: 'Traer al frente', icon: 'front', run: () => arrange('front') }, { label: 'Traer adelante', icon: 'front', kbd: 'Ctrl++', run: () => OB.zStep(1) },
    { label: 'Enviar al fondo', icon: 'back', run: () => arrange('back') }, { label: 'Enviar atrás', icon: 'back', kbd: 'Ctrl+-', run: () => OB.zStep(-1) },
    '-', { label: 'Hipervínculo…', icon: 'link', run: () => onCommand('objLink') }, ...(img ? [{ label: 'Guardar como imagen…', icon: 'saveAs', run: savePictureAs }] : []),
    '-', { label: 'Nombre y texto alternativo…', icon: 'altText', run: () => onCommand('objName') },
    ...(img ? [{ label: 'Recortar', icon: 'crop', run: () => onCommand('crop') }, { label: 'Restablecer tamaño original', icon: 'image', run: () => onCommand('origSize') }] : []),
    { label: 'Tamaño y posición…', icon: 'layout', kbd: 'F4', run: () => onCommand('posSize') },
    ...(img ? [{ label: 'Formato de imagen…', icon: 'picColor', run: () => onCommand('imgAdjust') }] : []),
    ...(shapeLike ? [{ label: img ? 'Relleno y borde…' : 'Formato de forma…', icon: 'fill', run: () => onCommand('areaDlg') }, { label: 'Línea…', icon: 'line', run: () => onCommand('lineDlg') }] : []),
    '-', { label: 'Nuevo comentario', icon: 'comment', run: () => onCommand('newComment') },
    '-', { label: 'Eliminar', icon: 'trash', kbd: 'Supr', run: deleteSelected },
  ];
}
async function changePicture() {
  const o = selObjs()[0]; if (o?.type !== 'image') return;
  const f = await api?.openImage(); if (!f) return;
  const src = `data:${f.mime};base64,${btoa(Array.from(f.bytes, (c) => String.fromCharCode(c)).join(''))}`;
  const im = new Image(); im.src = src; try { await im.decode(); } catch {}
  commit('Cambiar imagen', () => { const x = slide().objects.find((y) => y.id === o.id); x.src = src; delete x.crop;
    // conserva el ancho y la posición; ajusta el alto a la proporción de la nueva imagen (como PowerPoint)
    if (im.naturalWidth && im.naturalHeight) x.h = Math.round(x.w * im.naturalHeight / im.naturalWidth); });
}
async function savePictureAs() {
  const o = selObjs()[0]; const m = /^data:([^;,]+)(;base64)?,(.*)$/s.exec(o?.src || ''); if (!m) return;
  const ext = ({ 'image/jpeg': 'jpg', 'image/png': 'png', 'image/gif': 'gif', 'image/webp': 'webp', 'image/svg+xml': 'svg', 'image/bmp': 'bmp' })[m[1]] || 'png';
  const bytes = m[2] ? Uint8Array.from(atob(m[3]), (c) => c.charCodeAt(0)) : new TextEncoder().encode(decodeURIComponent(m[3]));
  const r = await api.save({ bytes, ask: true, ext, filterName: t('Imagen'), suggestedName: `${o.name || t('Imagen')}.${ext}` });
  if (r) toast(`${t('Imagen guardada')}: ${r.name}`);
}

function onStageContext(e) {
  e.preventDefault();
  const objEl = e.target.closest('.obj');
  if (objEl && !selected.has(objEl.dataset.id)) select([objEl.dataset.id]);
  const anchor = h('div', { style: { position: 'fixed', left: `${e.clientX}px`, top: `${e.clientY}px`, width: '1px', height: '1px' } }); document.body.append(anchor);
  const items = selected.size ? objectContextItems() : [
    { label: 'Pegar', icon: 'paste', run: () => { if (clipboard) pasteObjects(clipboard); } }, { label: 'Nueva diapositiva', icon: 'slideAdd', run: () => addSlide() }, { label: 'Fondo…', icon: 'background', run: () => colorPicker(anchor, (c) => commit('Fondo', () => { slide().bg = c === 'transparent' ? null : c; slide().bgImage = null; })) },
  ];
  dropdown(anchor, items); setTimeout(() => anchor.remove(), 0);
}

// ------------------------------------------------------------------ presentar
function prepareShow() { if (editing) stopEditing(); if (masterMode) toggleMaster(false); }
// presentación sin las diapositivas ocultas (los índices se traducen de ida y vuelta)
function showView() { const vis = pres.slides.filter((s) => !s.hidden); return { pres: vis.length === pres.slides.length ? pres : { ...pres, slides: vis }, vis }; }
function present(from = 0, opts = {}) {
  prepareShow();
  const ss = pres.showSettings || {};
  const vis = DS.showSlides(opts); if (!vis.length) { toast('Todas las diapositivas están ocultas.'); return; }
  const P = vis.length === pres.slides.length && vis.every((x, k) => x === pres.slides[k]) ? pres : { ...pres, slides: vis };
  let start = from === 0 && !opts.current ? 0 : vis.indexOf(pres.slides[from]); if (start < 0) start = Math.max(0, vis.findIndex((s) => pres.slides.indexOf(s) > from));
  runShow({ renderSlide, getPres: () => P, from: start, loop: !!ss.loop, pauseSec: ss.pause ?? 5, manual: !!ss.manual, clickBg: ss.clickBg !== false, pen: !!ss.pen, laserOn: !!ss.laser, onEnd: (i) => goto(Math.max(0, pres.slides.indexOf(vis[Math.min(i, vis.length - 1)]))) });
}
async function presenter(from = cur) {
  if (editing) stopEditing();
  if (!api?.openAudience) { present(from); return; }
  const r = await api.openAudience({ pres: JSON.parse(JSON.stringify(pres)), i: from, step: 0 });
  if (r?.sameScreen) toast('Solo hay una pantalla: la presentación se abrió en otra ventana. Conecta un proyector para verla ahí.');
  runPresenter({ renderSlide, getPres: () => pres, from, api, onEnd: (i) => goto(Math.min(i, pres.slides.length - 1)) });
}

// ------------------------------------------------------------------ PDF / imprimir
function buildPrint() {
  const root = $('#printRoot'); root.replaceChildren();
  DS.buildPrintPages(root);
  const ps = DS.printPageSize();
  let st = $('#pagestyle'); if (!st) { st = h('style', { id: 'pagestyle' }); document.head.append(st); }
  st.textContent = `@page { size: ${ps.w / 96}in ${ps.h / 96}in; margin: 0; }`;
}

// ------------------------------------------------------------------ plantillas
function makePres(tpl) {
  const p = { size: { w: 960, h: 540 }, theme: { negocio: 'noche', clase: 'jade', proyecto: 'indigo', blank: 'claro' }[tpl] || 'claro', slides: [] };
  pres = p;
  const S = (layout, texts = [], extra = {}) => { const s = newSlide(layout); const ph = s.objects.filter((o) => o.role); texts.forEach((t, k) => { if (ph[k]) ph[k].html = t; }); return Object.assign(s, extra); };
  const ul = (...items) => `<ul>${items.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>`;
  if (isPro(tpl)) {
    p.theme = PRO_TEMPLATES.find((x) => x.id === tpl).theme;
    const r = buildPro(tpl, { S, uid, W: p.size.w, H: p.size.h, theme: (id) => THEMES.find((x) => x.id === id) || THEMES[0] });
    p.theme = r.theme; p.slides = r.slides;
  } else if (tpl === 'negocio') {
    p.slides = [
      S('title', ['Plan de negocio 2027', 'Tu empresa · Acapulco, Guerrero'], { transition: { type: 'fade', dur: 0.8 } }),
      S('content', ['El problema', ul('Qué necesidad no está resuelta', 'A quién le afecta y cuánto le cuesta', 'Por qué ahora es el momento')], { transition: { type: 'push', dur: 0.6 } }),
      S('two', ['Nuestra propuesta', ul('Producto o servicio', 'Lo que nos hace diferentes'), ul('Precio y modelo de ingresos', 'Canales de venta')], { transition: { type: 'push', dur: 0.6 } }),
      S('section', ['Gracias', 'Contacto: tu correo · tu teléfono'], { transition: { type: 'zoom', dur: 0.7 } }),
    ];
  } else if (tpl === 'clase') {
    p.slides = [
      S('title', ['El ciclo del agua', 'Ciencias Naturales · 5.º grado']),
      S('content', ['¿Qué vamos a aprender?', ul('Las etapas del ciclo del agua', 'Por qué es importante para la vida', 'Cómo cuidar el agua en casa')]),
      S('content', ['Etapas', ul('Evaporación', 'Condensación', 'Precipitación', 'Escurrimiento e infiltración')]),
      S('titleOnly', ['Actividad en equipo']),
    ];
  } else if (tpl === 'proyecto') {
    p.slides = [
      S('title', ['Avance del proyecto', 'Reunión semanal']),
      S('content', ['Lo que logramos', ul('Entregable 1 terminado', 'Pruebas con 10 usuarios', 'Presupuesto dentro de lo planeado')]),
      S('content', ['Siguientes pasos', ul('Corregir los hallazgos de las pruebas', 'Preparar el lanzamiento', 'Definir responsables y fechas')]),
    ];
  } else p.slides = [S('title')];
  // plantillas en el idioma de la interfaz
  for (const s of p.slides) for (const o of s.objects) {
    if (o.html) o.html = localizeHtml(o.html);
    if (o.type === 'table') for (const row of o.rows) for (const c of row) c.text = t(c.text);
    if (o.type === 'chart') { o.title = t(o.title); o.data.cats = o.data.cats.map((x) => t(x)); for (const sr of o.data.series) sr.name = t(sr.name); }
  }
  return p;
}
const tplThumb = (bg, fg, acc) => `<div style="height:100%;background:${bg};display:flex;flex-direction:column;justify-content:center;align-items:center;gap:6px"><div style="width:62%;height:9px;border-radius:3px;background:${fg}"></div><div style="width:40%;height:5px;border-radius:3px;background:${acc}"></div></div>`;

// ------------------------------------------------------------------ adaptador
const adapter = {
  i18nSkip: '.stage .slide, .thumb .slide, .sorter .slide, .show-stage, .presenter .slide, .tin',
  exts: ['pptx', 'odp'],
  writable: ['pptx', 'odp'],
  saveExt: 'pptx',
  docIcon: 'slides',
  homeHint: 'Crea presentaciones con temas, transiciones y animaciones.',
  templates: [
    { id: 'blank', name: 'Presentación en blanco', blank: true, thumb: tplThumb('#fff', '#1D2030', '#DC3A63') },
    { id: 'negocio', name: 'Plan de negocio', thumb: tplThumb('linear-gradient(135deg,#1F2337,#151827)', '#fff', '#FFB547') },
    { id: 'clase', name: 'Clase', thumb: tplThumb('#F0FAF6', '#0A4A3A', '#0E9C74') },
    { id: 'proyecto', name: 'Avance de proyecto', thumb: tplThumb('linear-gradient(135deg,#5B48E8,#2A1C8F)', '#fff', '#FFD38A') },
    ...PRO_TEMPLATES.map((x) => ({ id: x.id, name: x.name, thumb: proThumb(x.id) })),
  ],
  exportFormats: [{ ext: 'pptx', ic: 'slides', label: 'Presentación de PowerPoint (.pptx)', desc: 'Para abrir en otros programas de presentaciones.' }, { ext: 'odp', ic: 'slides', label: 'Presentación ODF (.odp)', desc: 'Formato abierto, compatible con LibreOffice Impress.' }, { ic: 'image', label: 'Imágenes PNG', desc: 'Una imagen por diapositiva, para redes sociales o documentos.', run: () => { shell.hideBackstage(); exportImages(); } }, { ic: 'link', label: 'Página web (.html)', desc: 'Un solo archivo que se abre en cualquier navegador, con índice, notas y navegación con el teclado.', run: () => { shell.hideBackstage(); NV.exportHtml(); } }],
  async newDoc(tpl) { makePres(tpl); cur = 0; selected.clear(); editing = null; undoStack.length = 0; redoStack.length = 0; fitMode = true; renderAll(); },
  async load(f) {
    if (f.ext === 'odp') {
      const r = await readOdp(f.bytes, uid);
      pres = r.pres; if (!pres.slides.length) pres.slides = [newSlide('title')];
      cur = 0; selected.clear(); editing = null; masterMode = false; undoStack.length = 0; redoStack.length = 0; fitMode = true;
      renderAll(); return { warnings: r.warnings, props: r.props };
    }
    const r = await readPptx(f.bytes, uid);
    pres = r.pres; if (!pres.slides.length) pres.slides = [newSlide('title')];
    cur = 0; selected.clear(); editing = null; undoStack.length = 0; redoStack.length = 0; fitMode = true;
    renderAll();
    return { warnings: r.warnings, props: await readCoreProps(f.bytes) };
  },
  async serialize(ext) { if (editing) stopEditing(); if (ext === 'odp') return writeOdp(pres, shell.docProps()); return writePptx(pres, null, shell.docProps()); },
  snapshot() { return JSON.stringify(pres); },
  async restore(s) { pres = JSON.parse(s); cur = 0; selected.clear(); renderAll(); },
  isPristine() { return !shell.doc.dirty && pres.slides.length === 1 && pres.slides[0].objects.every((o) => !o.html); },
  pdfOptions() { const ps = DS.printPageSize(); return { pageSize: { width: ps.w / 96, height: ps.h / 96 } }; },
  printChoices: () => DS.printChoices(),
  setPrintChoice: (n, v) => DS.setPrintChoice(n, v),
  currentPage: () => ((pres.printOpts?.content || 'slides') === 'slides' || pres.printOpts?.content === 'notes' ? cur + 1 : 1),
  beforePrint() { if (editing) stopEditing(); buildPrint(); },
  afterPrint() { $('#printRoot').replaceChildren(); },
  focus() {},
  stats() { return [['Diapositivas', pres.slides.length], ['Tamaño', SZ.sizeLabel(pres)], ['Tema', theme().name]]; },
  onDropFile(file) { if (file.type.startsWith('image/')) { const rd = new FileReader(); rd.onload = () => addImage(rd.result); rd.readAsDataURL(file); return true; } return false; },
  onCommand,
};

async function onCommand(cmd, arg) {
  if (typeof Element !== 'undefined' && arg instanceof Element) arg = undefined; // los botones de la cinta se pasan a sí mismos
  switch (cmd) {
    case 'addinsManage': return CXI.AD.managerDialog();
    case 'undo': return undo();
    case 'redo': return redo();
    case 'selectAll': if (editing) { document.execCommand('selectAll'); return; } return select(slide().objects.map((o) => o.id));
    case 'cut': case 'copy': document.execCommand(cmd); return;
    case 'paste': if (clipboard && !editing) pasteObjects(clipboard); else toast('Usa Ctrl+V para pegar.'); return;
    case 'newSlide': return addSlide();
    case 'posSize': return OB.posSizeDialog();
    case 'areaDlg': return OB.areaDialog();
    case 'lineDlg': return OB.lineDialog();
    case 'textDlg': return OB.textDialog();
    case 'painter': if (OB.startPainter()) shell.ribbon.setOn('painter', true); return;
    case 'group': return OB.group();
    case 'ungroup': return OB.ungroup();
    case 'rotateMenu': return;
    case 'crop': return OB.cropDialog();
    case 'imgAdjust': return OB.imageDialog();
    case 'origSize': return OB.originalSize();
    case 'objLink': if (editing) { const u = await form('Hipervínculo', [{ name: 'url', label: 'Dirección', value: 'https://' }], 'Insertar'); if (u?.url) textCmd('createLink', u.url); return; } return OB.linkDialog();
    case 'hideSlide': return OB.toggleHidden(cur);
    case 'grid': shell.ribbon.setOn('grid', OB.toggleGrid()); return;
    case 'snapGrid': shell.ribbon.setOn('snapGrid', OB.toggleSnapGrid()); return;
    case 'gridOpts': await OB.gridDialog(); shell.ribbon.setOn('grid', !!pres.grid?.on); shell.ribbon.setOn('snapGrid', !!pres.grid?.snap); return;
    case 'duplicateSlide': return duplicateSlide();
    case 'deleteSlide': return deleteSlide();
    case 'present': return present(0);
    case 'customShows': return DS.customShowsDialog();
    case 'drawCurve': return TZ.startTool('curve');
    case 'drawPolygon': return TZ.startTool('polygon');
    case 'drawPolyline': return TZ.startTool('polyline');
    case 'drawFreehand': return TZ.startTool('freehand');
    case 'connector': { const tl = TZ.startTool('connector'); TZ.setConnectorKind(arg || 'elbow'); return tl; }
    case 'connStraight': return TZ.setKind('straight');
    case 'connElbow': return TZ.setKind('elbow');
    case 'connCurved': return TZ.setKind('curved');
    case 'editPoints': return TZ.editPoints();
    case 'closeObj': return TZ.toggleClosed();
    case 'smoothObj': return TZ.toggleSmooth();
    case 'photoAlbum': return NV.photoAlbumDialog();
    case 'navigator': return NV.navigator();
    case 'objName': return NV.nameDialog();
    case 'exportHtml': return NV.exportHtml();
    case 'tblRowAbove': return TBL.insertRow(false);
    case 'tblRowBelow': return TBL.insertRow(true);
    case 'tblColLeft': return TBL.insertCol(false);
    case 'tblColRight': return TBL.insertCol(true);
    case 'tblDelRow': return TBL.deleteRow();
    case 'tblDelCol': return TBL.deleteCol();
    case 'tblMerge': return TBL.mergeDialog();
    case 'tblSplit': return TBL.splitCell();
    case 'tblFill': return TBL.cellFormat({ bg: arg === 'transparent' ? null : arg });
    case 'tblColor': return TBL.cellFormat({ color: arg === 'transparent' ? null : arg });
    case 'tblBold': { const o = selObjs().find((x) => x.type === 'table'); const cc = TBL.current(); const cell = o?.rows[cc.r]?.[cc.c]; return TBL.cellFormat({ bold: !(cell?.bold ?? TBL.cellLook(o, cc.r, cc.c, theme()).bold) }); }
    case 'tblLeft': return TBL.cellFormat({ align: 'left' });
    case 'tblCenter': return TBL.cellFormat({ align: 'center' });
    case 'tblRight': return TBL.cellFormat({ align: 'right' });
    case 'showSettings': return DS.showSettingsDialog();
    case 'outline': return DS.outlineView();
    case 'summarySlide': return DS.summarySlide();
    case 'expandSlide': return DS.expandSlide();
    case 'insertSlidesFile': return DS.insertFromFileDialog();
    case 'duplicateObj': return DS.duplicateDialog();
    case 'field': return DS.insertField(arg || 'date');
    case 'insertVideo': return F3.insertMedia('video');
    case 'insertCamera': return F4.insertCamera();
    case 'cameraOptions': return F4.cameraOptions(selObjs()[0]);
    case 'recordShow': return F4.recordShow();
    case 'useNarration': return F4.setUseNarration(pres.useNarration === false);
    case 'clearNarration': return F4.clearNarration(true);
    case 'insertAudio': return F3.insertMedia('audio');
    case 'captions': return F3.captionsDialog(selObjs()[0]);
    case 'mediaOptions': return F3.mediaOptions(selObjs()[0]);
    case 'pathDistance': return F3.pathDistance(selObjs());
    case 'rehearse': return F3.rehearse();
    case 'useTimings': return F3.setUseTimings(pres.useTimings === false);
    case 'clearTimings': return F3.clearTimings();
    case 'exportVideo': return F3.exportVideoDialog();
    case 'presentCurrent': return present(cur, { current: true });
    case 'textbox': return addTextBox();
    case 'insertImage': return insertImage();
    case 'insertTable': return insertTable();
    case 'bold': if (!textCmd('bold')) styleObjs({ bold: !objById([...selected][0])?.style?.bold || undefined }); return;
    case 'italic': if (!textCmd('italic')) styleObjs({ italic: !objById([...selected][0])?.style?.italic || undefined }); return;
    case 'underline': textCmd('underline'); return;
    case 'strike': textCmd('strikeThrough'); return;
    case 'bullets': if (!textCmd('insertUnorderedList')) styleObjs({ list: !objById([...selected][0])?.style?.list || undefined }); return;
    case 'numbers': textCmd('insertOrderedList'); return;
    case 'alignLeft': if (!textCmd('justifyLeft')) styleObjs({ align: 'left' }); return;
    case 'alignCenter': if (!textCmd('justifyCenter')) styleObjs({ align: 'center' }); return;
    case 'alignRight': if (!textCmd('justifyRight')) styleObjs({ align: 'right' }); return;
    case 'fontName': if (!textCmd('fontName', arg)) styleObjs({ font: arg }); return;
    case 'fontSize': return applyFontSize(arg);
    case 'grow': return applyFontSize(SIZES.find((s) => s > (objById([...selected][0])?.style?.size || 20)) || 96);
    case 'shrink': return applyFontSize([...SIZES].reverse().find((s) => s < (objById([...selected][0])?.style?.size || 20)) || 10);
    case 'textColor': if (!textCmd('foreColor', arg)) styleObjs({ color: arg === 'transparent' ? undefined : arg }); return;
    case 'fill': if (arg !== 'transparent' && selObjs().length && selObjs().every((o) => o.type === 'icon')) return DZ.recolorIcons(arg); return styleObjs({ fill: arg === 'transparent' ? null : arg });
    case 'stroke': return styleObjs({ stroke: arg === 'transparent' ? null : arg, strokeW: arg === 'transparent' ? 0 : (objById([...selected][0])?.style?.strokeW || 2) });
    case 'front': case 'back': case 'left': case 'hcenter': case 'right': case 'top': case 'vcenter': case 'bottom': return arrange(cmd);
    case 'delete': return deleteSelected();
    case 'background': return commit('Fondo', () => { slide().bg = arg === 'transparent' ? null : arg; slide().bgImage = null; delete slide().bgFx; });
    case 'bgAll': return commit('Fondo', () => { const { bg, bgImage, bgFx, hideMaster } = slide(); pres.slides.forEach((s) => { s.bg = bg; s.bgImage = bgImage || null; if (bgFx) s.bgFx = clone(bgFx); else delete s.bgFx; if (hideMaster) s.hideMaster = true; else delete s.hideMaster; }); });
    // ---- fase 2 de PowerPoint: diseño, ilustraciones, dibujar
    case 'bgFormat': return DZ.backgroundDialog();
    case 'designer': return RV.panelOpen('designer') ? RV.closePanel() : DZ.designerPane();
    case 'smartArt': return DZ.insertSmartArt();
    case 'icons': return DZ.iconsDialog();
    case 'zoomSummary': return DZ.zoomDialog('summary');
    case 'zoomSlide': return DZ.zoomDialog('slide');
    case 'zoomSection': return DZ.zoomDialog('section');
    case 'convertSmartArt': return DZ.convertToSmartArt(arg || 'lista');
    case 'editSmartArt': { const o = selObjs().find((x) => x.type === 'smartart'); return o ? DZ.editSmartArt(o) : toast('Selecciona un SmartArt.'); }
    case 'eyedropper': return DZ.eyedropper(arg || 'fill');
    case 'guides': shell.ribbon.setOn('guides', DZ.toggleGuides()); return;
    case 'inkSelect': DZ.stopInk(); shell.ribbon.setOn('inkSelect', true); setTimeout(() => shell.ribbon.setOn('inkSelect', false), 400); return;
    case 'inkEraser': return DZ.startEraser();
    case 'inkClear': return DZ.clearInk(false);
    case 'inkClearAll': return DZ.clearInk(true);
    case 'pen0': case 'pen1': case 'pen2': case 'pen3': case 'pen4': case 'pen5': case 'pen6': return DZ.pen(Number(cmd.slice(3)));
    case 'iconColor': return DZ.recolorIcons(arg);
    case 'size169': return setSize(pres.size.w >= pres.size.h ? 960 : 540, pres.size.w >= pres.size.h ? 540 : 960, { sizeName: 'screen169' });
    case 'size43': return setSize(pres.size.w >= pres.size.h ? 960 : 720, pres.size.w >= pres.size.h ? 720 : 960, { sizeName: 'screen43' });
    case 'slideSize': return slideSizeDialog();
    case 'applyTransAll': return commit('Transición', () => { const t = clone(slide().transition || { type: 'none', dur: 0.6 }); pres.slides.forEach((s) => { s.transition = clone(t); }); toast('Transición aplicada a todas las diapositivas'); });
    case 'transDur': { const v = await form('Duración de la transición', [{ name: 'd', label: 'Segundos', type: 'number', step: 0.1, value: slide().transition?.dur || 0.6, min: 0.1, max: 5 }]); if (v) commit('Duración', () => { slide().transition = { ...(slide().transition || { type: 'fade' }), dur: v.d }; }); return; }
    case 'previewTrans': return present(cur);
    case 'chart': return addChartUI();
    case 'master': return toggleMaster();
    case 'footer': return footerDialog();
    case 'sorter': return toggleSorter();
    case 'addSection': return addSection();
    case 'renameSection': { let i = cur; while (i > 0 && !pres.slides[i].section) i--; return renameSection(i); }
    case 'animPanel': return toggleAnimPanel();
    // ---- fase 3 de PowerPoint: animaciones y transiciones
    case 'previewAnim': return previewAnimations();
    case 'animPainter': { const o = selObjs().find((x) => x.anim); if (AN.painterActive()) { AN.stopPainter(); shell.ribbon.setOn('animPainter', false); return; } if (AN.startPainter(o)) shell.ribbon.setOn('animPainter', true); return; }
    case 'animStart': return commit('Inicio', () => selObjs().forEach((o) => { if (o.anim) o.anim.start = arg; }));
    case 'animDur': { const o = selObjs().find((x) => x.anim); if (!o) { toast('Selecciona un objeto animado.'); return; } const v = await form('Intervalos', [{ name: 'dur', label: 'Duración (segundos)', type: 'number', step: 0.1, min: 0.1, max: 30, value: o.anim.dur || 0.6 }, { name: 'delay', label: 'Retraso (segundos)', type: 'number', step: 0.1, min: 0, max: 60, value: o.anim.delay || 0 }]); if (v) commit('Intervalos', () => selObjs().forEach((x) => { if (x.anim) { x.anim.dur = Number(v.dur); x.anim.delay = Number(v.delay); } })); return; }
    case 'animEarlier': case 'animLater': { const o = selObjs().find((x) => x.anim && !x.anim.trigger); if (!o) return; const list = slide().objects.filter((x) => x.anim && x.anim.type !== 'none' && !x.anim.trigger).sort((a, b) => (a.anim.order || 0) - (b.anim.order || 0)); const k = list.indexOf(o); const j = k + (cmd === 'animEarlier' ? -1 : 1); if (j < 0 || j >= list.length) return; commit('Orden', () => { const a = objById(list[k].id).anim, b = objById(list[j].id).anim; [a.order, b.order] = [b.order, a.order]; }); return; }
    case 'transDir': return commit('Opciones de efecto', () => { slide().transition = { ...(slide().transition || { type: 'push', dur: 0.6 }), dir: arg }; });
    case 'advClick': { const v = !slide().noClick; commit('Avanzar', () => { if (v) slide().noClick = true; else delete slide().noClick; }); return; }
    case 'advAfter': { const v = await form('Avanzar a la diapositiva', [{ name: 's', label: 'Después de (segundos, 0 = no avanzar solo)', type: 'number', step: 0.5, min: 0, max: 3600, value: slide().advanceAfter || 0 }]); if (v) commit('Avanzar', () => { const n = Number(v.s) || 0; if (n > 0) slide().advanceAfter = n; else delete slide().advanceAfter; }); return; }
    case 'presenter': return presenter(cur);
    case 'exportImages': return exportImages();
    case 'exportOdp': return shell.saveAsFormat('odp', 'Presentación ODF');
    case 'zoomIn': fitMode = false; scale = Math.min(4, scale * 1.15); fit(); return;
    case 'zoomOut': fitMode = false; scale = Math.max(0.1, scale / 1.15); fit(); return;
    case 'zoomReset': fitMode = true; fit(); return;
    case 'find': case 'findText': return findText(arg);
    // ---- fase 1 (PowerPoint): Fuente y Párrafo
    case 'sup': return TX.supSub('sup');
    case 'sub': return TX.supSub('sub');
    case 'highlight': return TX.highlight(arg || '#FFFF00');
    case 'clearFormat': return TX.clearFormat();
    case 'textShadow': return TX.toggleTextShadow();
    case 'justify': if (!textCmd('justifyFull')) styleObjs({ align: 'justify' }); return;
    case 'indent': return TX.indent(true);
    case 'outdent': return TX.indent(false);
    case 'charSpacing': return TX.setSpacing(Number(arg) || 0);
    case 'changeCase': return TX.changeCase(arg || 'upper');
    case 'lineSpacing': return styleObjs({ lineH: Number(arg) && Math.abs(Number(arg) - 1.2) > 0.001 ? Number(arg) : undefined });
    case 'textDirection': return styleObjs({ vert: arg && arg !== 'horz' ? arg : undefined });
    case 'textCols': return styleObjs({ cols: Number(arg) > 1 ? Number(arg) : undefined });
    // ---- Insertar: WordArt, símbolos y ecuaciones
    case 'wordArt': return TX.insertWordArt(Number(arg) || 0);
    case 'wordArtStyle': return TX.applyWordArt(arg == null ? 0 : Number(arg));
    case 'symbol': if (arg) return TX.insertSymbol(arg); return;
    case 'equation': return TX.insertEquation(arg);
    // ---- Revisar
    case 'spell': return RV.spelling();
    case 'thesaurus': return RV.thesaurus(arg);
    case 'translate': return RV.translate(arg);
    case 'readAloud': return RV.readAloud();
    case 'a11yCheck': return RV.panelOpen('a11y') ? RV.closePanel() : RV.accessibilityPane();
    case 'newComment': return RV.newComment();
    case 'deleteComment': return RV.deleteComment();
    case 'deleteAllComments': return RV.deleteAllComments();
    case 'prevComment': return RV.navComment(-1);
    case 'nextComment': return RV.navComment(1);
    case 'showComments': return RV.showComments();
    case 'wordCount': return RV.wordCount();
    case 'replace': return findText(null, true);
    default: return undefined;
  }
}
function setSize(w, hh, { sizeName = null, firstNum, mode = 'fit' } = {}) {
  const numChange = firstNum != null && firstNum !== (pres.firstNum ?? 1);
  if (pres.size.w === w && pres.size.h === hh && !numChange && (!sizeName || sizeName === pres.sizeName)) return;
  commit('Tamaño de diapositiva', () => {
    SZ.resizePres(pres, w, hh, mode, objStyle, theme());
    if (sizeName) pres.sizeName = sizeName; else delete pres.sizeName;
    if (firstNum != null) pres.firstNum = firstNum;
  });
  fitMode = true; fit();
}
async function slideSizeDialog() {
  const v = await SZ.slideSizeDialog(pres);
  if (v) setSize(v.w, v.h, v);
}
function sizeMenu() {
  const cur = SZ.currentPreset(pres).id;
  const mark = (on) => (on ? 'check' : 'blank');
  return [
    { label: 'Estándar (4:3)', icon: mark(cur === 'screen43'), run: () => onCommand('size43') },
    { label: 'Panorámica (16:9)', icon: mark(cur === 'screen169'), run: () => onCommand('size169') },
    '-',
    { label: 'Ajustes avanzados…', icon: 'pageSetup', run: () => onCommand('slideSize') },
  ];
}
async function findText(q, replace = false) {
  const v = q ? { q } : await form(replace ? 'Reemplazar' : 'Buscar', [{ name: 'q', label: 'Buscar' }, ...(replace ? [{ name: 'r', label: 'Reemplazar con' }] : [])]);
  if (!v || !v.q) return;
  const n = (s) => s.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
  if (replace) {
    let count = 0;
    const re = new RegExp(v.q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
    commit('Reemplazar', () => pres.slides.forEach((s) => s.objects.forEach((o) => { if (o.html && re.test(o.html)) { re.lastIndex = 0; o.html = o.html.replace(/>([^<]*)</g, (m, t) => `>${t.replace(re, () => { count++; return esc(v.r); })}<`); } re.lastIndex = 0; })));
    toast(`${count} reemplazos`); return;
  }
  for (let k = 1; k <= pres.slides.length; k++) {
    const i = (cur + k) % pres.slides.length;
    const o = pres.slides[i].objects.find((x) => x.html && n(new DOMParser().parseFromString(x.html, 'text/html').body.textContent).includes(n(v.q)));
    if (o) { goto(i); select([o.id]); return; }
  }
  toast(`No se encontró "${v.q}"`);
}

// ------------------------------------------------------------------ cinta
const layoutMenu = (apply) => LAYOUTS.map((l) => ({ label: l.name, icon: 'layout', run: () => (apply ? setLayout(l.id) : addSlide(l.id)) }));
const SHAPE_ICONS = { rect: 'rect', roundRect: 'rect', ellipse: 'ellipse', triangle: 'triangle', rtTriangle: 'triangle', arrow: 'arrow', leftArrow: 'arrow', upArrow: 'arrow', downArrow: 'arrow', leftRightArrow: 'arrow', chevron: 'arrow', homePlate: 'arrow', star: 'star', star4: 'star', line: 'line', lineArrow: 'line' };
const shapeMenu = () => [...OB.SHAPES.map(([k, l]) => ({ label: l, icon: SHAPE_ICONS[k] || 'rect', run: () => addShape(k) })), '-', ...drawMenu()];
const drawMenu = () => [{ label: 'Curva', icon: 'line', run: () => onCommand('drawCurve') }, { label: 'Polígono', icon: 'star', run: () => onCommand('drawPolygon') }, { label: 'Polilínea', icon: 'line', run: () => onCommand('drawPolyline') }, { label: 'Forma libre', icon: 'brush', run: () => onCommand('drawFreehand') }, '-', { label: 'Conector en ángulo', icon: 'arrow', run: () => onCommand('connector', 'elbow') }, { label: 'Conector recto', icon: 'arrow', run: () => onCommand('connector', 'straight') }, { label: 'Conector curvo', icon: 'arrow', run: () => onCommand('connector', 'curved') }];
const rotateMenu = () => [{ label: 'Girar 90° a la derecha', run: () => OB.rotate(90) }, { label: 'Girar 90° a la izquierda', run: () => OB.rotate(-90) }, '-', { label: 'Voltear horizontalmente', run: () => OB.flip('h') }, { label: 'Voltear verticalmente', run: () => OB.flip('v') }];
const arrangeMenu = () => [{ label: 'Traer al frente', icon: 'front', run: () => arrange('front') }, { label: 'Enviar al fondo', icon: 'back', run: () => arrange('back') }, '-', { label: 'Alinear a la izquierda', icon: 'alignLeft', run: () => arrange('left') }, { label: 'Centrar horizontalmente', icon: 'alignCenter', run: () => arrange('hcenter') }, { label: 'Alinear a la derecha', icon: 'alignRight', run: () => arrange('right') }, { label: 'Alinear arriba', icon: 'alignObj', run: () => arrange('top') }, { label: 'Centrar verticalmente', icon: 'alignCenter', run: () => arrange('vcenter') }, { label: 'Alinear abajo', icon: 'footer', run: () => arrange('bottom') }, '-', { label: 'Distribuir horizontalmente', icon: 'distCols', run: () => OB.distribute('h') }, { label: 'Distribuir verticalmente', icon: 'distRows', run: () => OB.distribute('v') }];

function themeGallery() {
  const g = h('div', { class: 'gallery themegal' });
  THEMES.forEach((t) => {
    const b = h('button', { class: 'gi', 'data-theme': t.id, title: t.name, style: { background: t.band || t.bg, width: '86px' }, html: `<b style="font:600 15px ${t.titleFont},sans-serif;color:${t.title}">Aa</b><i style="display:block;width:46px;height:4px;border-radius:2px;background:${t.accent}"></i><small style="color:${t.text}">${t.name}</small>` });
    b.addEventListener('click', () => commit('Tema', () => { pres.theme = t.id; }));
    g.append(b);
  });
  return g;
}
function transGallery() {
  const g = h('div', { class: 'gallery transgal' });
  TRANSITIONS.forEach(([k, l]) => { const b = h('button', { class: 'gi', 'data-t': k, html: `${icon(k === 'none' ? 'close' : 'transition', 22)}<small>${l}</small>`, style: { alignItems: 'center', minWidth: '74px' } }); b.addEventListener('click', () => { commit('Transición', () => { const old = slide().transition || {}; slide().transition = { type: k, dur: old.dur || (k === 'morph' ? 1 : 0.6), ...(AN.TRANS_DIRS[k]?.some(([d]) => d === old.dir) ? { dir: old.dir } : {}) }; }); }); g.append(b); });
  return g;
}
function setAnim(k, add = false) {
  commit('Animación', () => {
    let n = Math.max(0, ...slide().objects.map((o) => o.anim?.order || 0));
    selObjs().forEach((o) => {
      if (k === 'none') { delete o.anim; return; }
      const keep = o.anim && !add ? o.anim : {};
      o.anim = { start: 'click', dur: AN.EMPH_TYPES.includes(k) ? 1 : 0.6, delay: 0, ...keep, type: k, order: keep.order || ++n };
      if (o.anim.dir && !AN.DIRS[k]?.some(([d]) => d === o.anim.dir)) delete o.anim.dir;
    });
  });
}
// Opciones de efecto: dirección de la animación seleccionada
function effectOptionsMenu() {
  const o = selObjs().find((x) => x.anim); if (!o) return [{ label: 'Selecciona un objeto animado', run: () => {} }];
  const list = AN.DIRS[o.anim.type];
  const items = list ? list.map(([d, l]) => ({ label: l, icon: (o.anim.dir || AN.defaultDir(o.anim.type)) === d ? 'check' : null, run: () => commit('Opciones de efecto', () => { selObjs().filter((x) => x.anim?.type === o.anim.type).forEach((x) => { x.anim.dir = d; }); }) })) : [{ label: 'Este efecto no tiene opciones de dirección', run: () => {} }];
  if (o.html) items.push('-', { label: 'Como un objeto', icon: o.anim.by !== 'para' ? 'check' : null, run: () => commit('Secuencia', () => { selObjs().forEach((x) => { if (x.anim) delete x.anim.by; }); }) }, { label: 'Por párrafo', icon: o.anim.by === 'para' ? 'check' : null, run: () => commit('Secuencia', () => { selObjs().forEach((x) => { if (x.anim) x.anim.by = 'para'; }); }) });
  return items;
}
// Desencadenador: al hacer clic en otro objeto de la diapositiva
function triggerMenu() {
  const o = selObjs().find((x) => x.anim); if (!o) return [{ label: 'Selecciona un objeto animado', run: () => {} }];
  const others = slide().objects.filter((x) => x.id !== o.id);
  return [{ label: 'En la secuencia de clics', icon: !o.anim.trigger ? 'check' : null, run: () => commit('Desencadenador', () => { selObjs().forEach((x) => { if (x.anim) delete x.anim.trigger; }); }) }, '-', { header: 'Al hacer clic en' }, ...others.map((x) => ({ label: NV.objName(x, slide().objects.indexOf(x)), icon: o.anim.trigger === x.id ? 'check' : null, run: () => commit('Desencadenador', () => { selObjs().forEach((y) => { if (y.anim) y.anim.trigger = x.id; }); }) }))];
}
// Vista previa de las animaciones de la diapositiva actual, en el área de trabajo
function previewAnimations() {
  if (editing) stopEditing();
  const box = h('div', { class: 'anim-preview' }); stageWrap.append(box);
  const eng = new ShowEngine(box, { renderSlide, getPres: () => ({ ...pres, slides: [slide()] }), mode: 'preview' });
  eng.mount(0, { animate: false });
  const groups = [...eng.steps.groups]; let k = 0; let tmr = 0;
  const step = () => { if (k >= groups.length) { tmr = setTimeout(close, 900); return; } const g = groups[k++]; eng.play(g); eng.step = k; const len = Math.max(...g.map((o) => (Number(o.anim.delay) || 0) + (Number(o.anim.dur) || 0.6) * Math.max(1, Number(o.anim.repeat) || 1))); tmr = setTimeout(step, len * 1000 + 250); };
  const close = () => { clearTimeout(tmr); box.remove(); shell.ribbon.setOn('previewAnim', false); };
  box.addEventListener('click', close);
  shell.ribbon.setOn('previewAnim', true);
  tmr = setTimeout(step, 300);
  window.__preview = { close, groups: groups.length };
}
// menús por categoría (como la galería desplegada de PowerPoint): entrada, énfasis, salida y trayectorias
function animCatMenu(cls) {
  const l = ANIMS.filter(([k]) => k !== 'none' && (AN.classOf(k) || (/^path/.test(k) ? 'path' : '')) === cls);
  const cur = selObjs().find((o) => o.anim)?.anim?.type;
  return l.map(([k, lb]) => ({ label: lb.replace(/^(Énfasis|Salida|Trayectoria): /, ''), icon: cur === k ? 'check' : 'animate', run: () => { if (!selected.size) { toast('Selecciona un objeto para animarlo.'); return; } setAnim(k); } }));
}
function animGallery() {
  const g = h('div', { class: 'gallery animgal' });
  ANIMS.forEach(([k, l]) => { const b = h('button', { class: `gi an-k-${AN.classOf(k) || 'none'}`, 'data-a': k, html: `${icon(k === 'none' ? 'close' : 'animate', 22)}<small>${l}</small>`, style: { alignItems: 'center', minWidth: '74px' } }); b.addEventListener('click', () => { if (!selected.size) { toast('Selecciona un objeto para animarlo.'); return; } setAnim(k); }); g.append(b); });
  return g;
}

const TABS = [
  { id: 'home', label: 'Inicio', groups: [
    { label: 'Portapapeles', items: [{ cmd: 'paste', label: 'Pegar', icon: 'paste', size: 'lg' }, { stack: [{ cmd: 'cut', label: 'Cortar', icon: 'cut' }, { cmd: 'copy', label: 'Copiar', icon: 'copy' }] }] },
    { label: 'Diapositivas', items: [{ cmd: 'newSlide', label: 'Nueva diapositiva', icon: 'slideAdd', size: 'lg', kbd: 'Ctrl+M' }, { stack: [{ cmd: 'layout', label: 'Diseño', icon: 'layout', showLabel: true, menu: () => layoutMenu(true) }, { cmd: 'duplicateSlide', label: 'Duplicar', icon: 'slideDup', showLabel: true }, { cmd: 'deleteSlide', label: 'Eliminar', icon: 'slideDel', showLabel: true }] }, { stack: [{ cmd: 'hideSlide', label: 'Ocultar diapositiva', icon: 'eye', showLabel: true }] }] },
    { label: 'Fuente', items: [{ stack: [
      { row: [{ cmd: 'fontName', label: 'Fuente', select: { options: FONTS.filter((n) => !SYSTEM_FONTS.includes(n)), width: '150px', after: (sl) => addFontOptions(sl, SYSTEM_FONTS) } }, { cmd: 'fontSize', label: 'Tamaño', select: { options: SIZES.map(String), width: '58px' } }, { cmd: 'grow', label: 'Aumentar', icon: 'grow' }, { cmd: 'shrink', label: 'Reducir', icon: 'shrink' }] },
      { row: [{ cmd: 'bold', label: 'Negrita', icon: 'bold' }, { cmd: 'italic', label: 'Cursiva', icon: 'italic' }, { cmd: 'underline', label: 'Subrayado', icon: 'underline' }, { cmd: 'strike', label: 'Tachado', icon: 'strike' }, { cmd: 'textColor', label: 'Color de fuente', icon: 'textColor', color: true, colorValue: '#DC3A63', colorOpts: { allowNone: false } }] },
      { row: [{ cmd: 'sup', label: 'Superíndice', icon: 'sup' }, { cmd: 'sub', label: 'Subíndice', icon: 'sub' }, { cmd: 'highlight', label: 'Color de resaltado', icon: 'highlight', color: true, colorValue: '#FFFF00', colorOpts: { noneLabel: 'Sin color' } }, { cmd: 'charSpacing', label: 'Espaciado entre caracteres', icon: 'fontLetters', menu: () => TX.spacingMenu() }, { cmd: 'changeCase', label: 'Cambiar mayúsculas y minúsculas', icon: 'changeCase', menu: () => TX.caseMenu() }, { cmd: 'textShadow', label: 'Sombra de texto', icon: 'textFx' }, { cmd: 'clearFormat', label: 'Borrar todo el formato', icon: 'clear' }] },
    ] }] },
    { label: 'Párrafo', items: [{ stack: [{ row: [{ cmd: 'bullets', label: 'Viñetas', icon: 'bullets' }, { cmd: 'numbers', label: 'Numeración', icon: 'numbers' }] }, { row: [{ cmd: 'alignLeft', label: 'Izquierda', icon: 'alignLeft' }, { cmd: 'alignCenter', label: 'Centrar', icon: 'alignCenter' }, { cmd: 'alignRight', label: 'Derecha', icon: 'alignRight' }, { cmd: 'justify', label: 'Justificar', icon: 'justify' }] }, { row: [{ cmd: 'outdent', label: 'Disminuir nivel de lista', icon: 'outdent' }, { cmd: 'indent', label: 'Aumentar nivel de lista', icon: 'indent' }, { cmd: 'lineSpacing', label: 'Interlineado', icon: 'lineSpacing', menu: () => TX.lineSpacingMenu(() => OB.textDialog()) }, { cmd: 'textCols', label: 'Columnas', icon: 'columns', menu: () => TX.columnsMenu(() => OB.textDialog()) }] }] }, { stack: [{ cmd: 'textDirection', label: 'Dirección del texto', icon: 'rotate', showLabel: true, menu: () => TX.directionMenu() }, { cmd: 'alignText', label: 'Alinear texto', icon: 'vaMiddle', showLabel: true, menu: () => TX.valignMenu() }] }] },
    { label: 'Dibujo', items: [{ cmd: 'shapes', label: 'Formas', icon: 'star', size: 'lg', menu: shapeMenu }, { cmd: 'arrange', label: 'Organizar', icon: 'front', size: 'lg', menu: arrangeMenu }, { stack: [{ cmd: 'fill', label: 'Relleno', icon: 'fill', color: true, colorValue: '#DC3A63' }, { cmd: 'stroke', label: 'Contorno', icon: 'rect', color: true, colorValue: '#1D2030' }] }] },
    { label: 'Edición', items: [{ stack: [{ cmd: 'find', label: 'Buscar', icon: 'find', showLabel: true }, { cmd: 'replace', label: 'Reemplazar', icon: 'replace', showLabel: true }] }] },
  ] },
  { id: 'insert', label: 'Insertar', groups: [
    { label: 'Diapositivas', items: [{ cmd: 'newSlideMenu', label: 'Nueva diapositiva', icon: 'slideAdd', size: 'lg', menu: () => layoutMenu(false) }, { stack: [{ cmd: 'insertSlidesFile', label: 'Diapositivas desde archivo…', icon: 'open', showLabel: true }, { cmd: 'summarySlide', label: 'Diapositiva de resumen', icon: 'bullets', showLabel: true }, { cmd: 'expandSlide', label: 'Expandir diapositiva', icon: 'slideDup', showLabel: true }] }] },
    { label: 'Tablas', items: [{ cmd: 'insertTable', label: 'Tabla', icon: 'table', size: 'lg' }] },
    { label: 'Imágenes', items: [{ cmd: 'insertImage', label: 'Imagen', icon: 'image', size: 'lg' }, { cmd: 'photoAlbum', label: 'Álbum fotográfico', icon: 'slideDup', size: 'lg' }] },
    { label: 'Multimedia', items: [{ cmd: 'insertVideo', label: 'Video', icon: 'present', size: 'lg' }, { cmd: 'insertAudio', label: 'Audio', icon: 'notes', size: 'lg' }, { cmd: 'insertCamera', label: 'Cámara en vivo', icon: 'image', size: 'lg' }] },
    { label: 'Ilustraciones', items: [{ cmd: 'shapes', label: 'Formas', icon: 'star', size: 'lg', menu: shapeMenu }, { cmd: 'drawMenu', label: 'Líneas y conectores', icon: 'line', size: 'lg', menu: drawMenu }, { cmd: 'icons', label: 'Iconos', icon: 'icons', size: 'lg' }, { cmd: 'smartArt', label: 'SmartArt', icon: 'smartart', size: 'lg', split: () => DZ.smartArtMenu() }, { cmd: 'chart', label: 'Gráfico', icon: 'chart', size: 'lg' }] },
    { label: 'Vínculos y acciones', items: [{ cmd: 'zoomMenu', label: 'Zoom', icon: 'zoomIn', size: 'lg', menu: () => [{ label: 'Zoom de resumen', run: () => onCommand('zoomSummary') }, { label: 'Zoom de sección', run: () => onCommand('zoomSection') }, { label: 'Zoom de diapositiva', run: () => onCommand('zoomSlide') }] }, { cmd: 'actionMenu', label: 'Botones de acción', icon: 'present', size: 'lg', menu: () => DZ.actionMenu() }] },
    { label: 'Encabezado y pie', items: [{ cmd: 'footer', label: 'Pie y número', icon: 'footer', size: 'lg' }] },
    { label: 'Texto', items: [{ cmd: 'textbox', label: 'Cuadro de texto', icon: 'textbox', size: 'lg' }, { cmd: 'wordArtMenu', label: 'WordArt', icon: 'textFx', size: 'lg', menu: () => TX.wordArtMenu() }, { cmd: 'fieldMenu', label: 'Campo', icon: 'func', size: 'lg', menu: () => DS.fieldMenu() }] },
    { label: 'Símbolos', items: [{ cmd: 'equation', label: 'Ecuación', icon: 'func', size: 'lg' }, { cmd: 'symbolMenu', label: 'Símbolo', icon: 'symbol', size: 'lg', menu: () => TX.symbolMenu() }] },
    { label: 'Complementos', items: [{ cmd: 'addinsManage', label: 'Obtener complementos', icon: 'addins', size: 'lg' }, { cmd: 'myAddins', label: 'Mis complementos', icon: 'addins', size: 'lg', menu: () => CXI.AD.addinsMenu() }] },
    { label: 'Comentarios', items: [{ cmd: 'newComment', label: 'Comentario', icon: 'comment', size: 'lg' }] },
    { label: 'Vínculos', items: [{ cmd: 'objLink', label: 'Hipervínculo', icon: 'link', size: 'lg', kbd: 'Ctrl+K' }] },
  ] },
  { id: 'draw', label: 'Dibujar', groups: [
    { label: 'Herramientas de dibujo', items: [{ cmd: 'inkSelect', label: 'Seleccionar', icon: 'cursor', size: 'lg' }, { cmd: 'inkEraser', label: 'Goma de borrar', icon: 'eraser', size: 'lg' }, ...DZ.PENS.map(([n, c], i) => ({ cmd: `pen${i}`, title: n, label: ['Negro', 'Rojo', 'Azul', 'Lápiz', 'Amarillo', 'Verde', 'Rosa'][i], icon: i >= 4 ? 'highlight' : 'pen', size: 'lg', swatch: c }))] },
    { label: 'Editar', items: [{ cmd: 'inkClear', label: 'Borrar entintado', icon: 'trash', size: 'lg', split: () => [{ label: 'Borrar el entintado de esta diapositiva', run: () => onCommand('inkClear') }, { label: 'Borrar todo el entintado de la presentación', run: () => onCommand('inkClearAll') }] }] },
    { label: 'Convertir', items: [{ cmd: 'drawFreehand', label: 'Forma libre', icon: 'brush', size: 'lg' }] },
  ] },
  { id: 'design', label: 'Diseño', groups: [
    { label: 'Temas', items: [{ render: themeGallery }] },
    { label: 'Variantes', items: [{ stack: [{ cmd: 'themeColors', label: 'Colores', icon: 'fill', showLabel: true, menu: () => DZ.colorsMenu() }, { cmd: 'themeFonts', label: 'Fuentes', icon: 'fontLetters', showLabel: true, menu: () => DZ.fontsMenu() }] }] },
    { label: 'Personalizar', items: [{ cmd: 'size', label: 'Tamaño de diapositiva', icon: 'pageSetup', size: 'lg', menu: sizeMenu }, { cmd: 'bgFormat', label: 'Formato del fondo', icon: 'background', size: 'lg' }, { stack: [{ cmd: 'background', label: 'Color de fondo', icon: 'fill', showLabel: true, color: true, colorValue: '#FFFFFF', colorOpts: { noneLabel: 'Fondo del tema' } }, { cmd: 'bgAll', label: 'Aplicar fondo a todas', icon: 'slideDup', showLabel: true }] }] },
    { label: 'Diseñador', items: [{ cmd: 'designer', label: 'Ideas de diseño', icon: 'designer', size: 'lg' }] },
  ] },
  { id: 'trans', label: 'Transiciones', groups: [
    { label: 'Vista previa', items: [{ cmd: 'previewTrans', label: 'Vista previa', icon: 'present', size: 'lg' }] },
    { label: 'Transición a esta diapositiva', items: [{ render: transGallery }, { cmd: 'transDirMenu', label: 'Opciones de efecto', icon: 'settings', size: 'lg', menu: () => { const tr = slide().transition || {}; const l = AN.TRANS_DIRS[tr.type]; return l ? l.map(([d, lb]) => ({ label: lb, icon: (tr.dir || l[0][0]) === d ? 'check' : null, run: () => onCommand('transDir', d) })) : [{ label: 'Esta transición no tiene opciones', run: () => {} }]; } }] },
    { label: 'Efectos de salida', items: [{ cmd: 'transExitMenu', label: 'Salida del objeto', icon: 'animate', size: 'lg', menu: () => animCatMenu('exit') }] },
    { label: 'Intervalos', items: [{ cmd: 'transDur', label: 'Duración', icon: 'recover', size: 'lg' }, { cmd: 'applyTransAll', label: 'Aplicar a todas', icon: 'slideDup', size: 'lg' }, { stack: [{ cmd: 'advClick', label: 'Al hacer clic con el mouse', icon: 'check', showLabel: true }, { cmd: 'advAfter', label: 'Después de…', icon: 'recover', showLabel: true }] }] },
  ] },
  { id: 'anim', label: 'Animaciones', groups: [
    { label: 'Vista previa', items: [{ cmd: 'previewAnim', label: 'Vista previa', icon: 'present', size: 'lg' }] },
    { label: 'Animación (entrada, énfasis, salida y trayectorias)', items: [{ render: animGallery }, { stack: [{ cmd: 'animEntrMenu', label: 'Efectos de entrada', icon: 'animate', showLabel: true, menu: () => animCatMenu('entr') }, { cmd: 'animEmphMenu', label: 'Efectos de énfasis', icon: 'animate', showLabel: true, menu: () => animCatMenu('emph') }, { cmd: 'animExitMenu', label: 'Efectos de salida', icon: 'animate', showLabel: true, menu: () => animCatMenu('exit') }] }, { cmd: 'animPathMenu', label: 'Trayectorias', icon: 'arrow', size: 'lg', menu: () => animCatMenu('path') }, { cmd: 'effectOptions', label: 'Opciones de efecto', icon: 'settings', size: 'lg', menu: effectOptionsMenu }] },
    { label: 'Animación avanzada', items: [{ cmd: 'animPanel', label: 'Panel de animación', icon: 'layout', size: 'lg' }, { stack: [{ cmd: 'animTrigger', label: 'Desencadenar', icon: 'link', showLabel: true, menu: triggerMenu }, { cmd: 'animPainter', label: 'Copiar animación', icon: 'brush', showLabel: true }, { cmd: 'pathDistance', label: 'Distancia de la trayectoria', icon: 'arrow', showLabel: true }] }] },
    { label: 'Intervalos', items: [{ stack: [{ cmd: 'animStartMenu', label: 'Inicio', icon: 'present', showLabel: true, menu: () => [['click', 'Al hacer clic'], ['with', 'Con la anterior'], ['after', 'Después de la anterior']].map(([v, l]) => ({ label: l, icon: selObjs().find((x) => x.anim)?.anim.start === v || (v === 'click' && !selObjs().find((x) => x.anim)?.anim.start) ? 'check' : null, run: () => onCommand('animStart', v) })) }, { cmd: 'animDur', label: 'Duración y retraso…', icon: 'recover', showLabel: true }] }, { stack: [{ cmd: 'animEarlier', label: 'Mover antes', icon: 'olUp', showLabel: true }, { cmd: 'animLater', label: 'Mover después', icon: 'olDown', showLabel: true }] }] },
  ] },
  { id: 'show', label: 'Presentación', groups: [
    { label: 'Iniciar', items: [{ cmd: 'present', label: 'Desde el principio', icon: 'present', size: 'lg', kbd: 'F5' }, { cmd: 'presentCurrent', label: 'Desde la actual', icon: 'presentCur', size: 'lg', kbd: 'Mayús+F5' }, { cmd: 'presenter', label: 'Vista del moderador', icon: 'notes', size: 'lg', kbd: 'Alt+F5' }] },
    { label: 'Grabar', items: [{ cmd: 'recordShow', label: 'Grabar con narración', icon: 'present', size: 'lg' }, { stack: [{ cmd: 'useNarration', label: 'Reproducir narración', icon: 'check', showLabel: true }, { cmd: 'clearNarration', label: 'Borrar narración', icon: 'trash', showLabel: true }] }] },
    { label: 'Configuración', items: [{ cmd: 'showSettings', label: 'Configurar la presentación', icon: 'pageSetup', size: 'lg' }, { cmd: 'customShows', label: 'Presentación personalizada', icon: 'columns', size: 'lg' }] },
    { label: 'Configurar', items: [{ cmd: 'rehearse', label: 'Ensayar intervalos', icon: 'recover', size: 'lg' }, { stack: [{ cmd: 'useTimings', label: 'Usar intervalos', icon: 'check', showLabel: true }, { cmd: 'clearTimings', label: 'Borrar intervalos', icon: 'trash', showLabel: true }] }] },
    { label: 'Exportar', items: [{ cmd: 'exportImages', label: 'Imágenes PNG', icon: 'image', size: 'lg' }, { cmd: 'exportHtml', label: 'Página web', icon: 'link', size: 'lg' }, { cmd: 'exportVideo', label: 'Video', icon: 'present', size: 'lg' }] },
  ] },
  { id: 'record', label: 'Grabar', groups: [
    { label: 'Grabar', items: [{ cmd: 'recordShow', label: 'Grabar presentación', icon: 'present', size: 'lg' }, { cmd: 'rehearse', label: 'Ensayar intervalos', icon: 'recover', size: 'lg' }] },
    { label: 'Insertar contenido', items: [{ cmd: 'insertCamera', label: 'Cámara en vivo', icon: 'image', size: 'lg' }, { cmd: 'insertAudio', label: 'Audio', icon: 'readAloud', size: 'lg' }, { cmd: 'insertVideo', label: 'Video', icon: 'present', size: 'lg' }] },
    { label: 'Narración e intervalos', items: [{ stack: [{ cmd: 'useNarration', label: 'Reproducir narración', icon: 'check', showLabel: true }, { cmd: 'clearNarration', label: 'Borrar narración', icon: 'trash', showLabel: true }] }, { stack: [{ cmd: 'useTimings', label: 'Usar intervalos', icon: 'check', showLabel: true }, { cmd: 'clearTimings', label: 'Borrar intervalos', icon: 'trash', showLabel: true }] }] },
    { label: 'Guardar', items: [{ cmd: 'exportVideo', label: 'Exportar a video', icon: 'saveAs', size: 'lg' }] },
  ] },
  { id: 'review', label: 'Revisar', groups: [
    { label: 'Revisión', items: [{ cmd: 'spell', label: 'Ortografía', icon: 'spell', size: 'lg', kbd: 'F7' }, { cmd: 'thesaurus', label: 'Sinónimos', icon: 'thesaurus', size: 'lg', kbd: 'Mayús+F7' }] },
    { label: 'Estadísticas', items: [{ cmd: 'wordCount', label: 'Contar palabras', icon: 'words', size: 'lg' }] },
    { label: 'Accesibilidad', items: [{ cmd: 'a11yCheck', label: 'Comprobar accesibilidad', icon: 'a11y', size: 'lg' }] },
    { label: 'Voz', items: [{ cmd: 'readAloud', label: 'Leer en voz alta', icon: 'readAloud', size: 'lg' }] },
    { label: 'Idioma', items: [{ cmd: 'translate', label: 'Traducir', icon: 'translate', size: 'lg' }] },
    { label: 'Comentarios', items: [{ cmd: 'newComment', label: 'Nuevo comentario', icon: 'comment', size: 'lg' }, { cmd: 'deleteComment', label: 'Eliminar', icon: 'trash', size: 'lg', split: () => [{ label: 'Eliminar comentario', run: () => onCommand('deleteComment') }, { label: 'Eliminar todos los comentarios de la presentación', run: () => onCommand('deleteAllComments') }] }, { stack: [{ cmd: 'prevComment', label: 'Anterior', icon: 'olUp', showLabel: true }, { cmd: 'nextComment', label: 'Siguiente', icon: 'olDown', showLabel: true }, { cmd: 'showComments', label: 'Mostrar comentarios', icon: 'comment', showLabel: true }] }] },
  ] },
  { id: 'view', label: 'Vista', groups: [
    { label: 'Vistas', items: [{ cmd: 'sorter', label: 'Clasificador', icon: 'columns', size: 'lg' }, { cmd: 'outline', label: 'Esquema', icon: 'bullets', size: 'lg' }, { cmd: 'navigator', label: 'Navegador', icon: 'find', size: 'lg', kbd: 'Ctrl+Mayús+F5' }, { cmd: 'master', label: 'Patrón de diapositivas', icon: 'layout', size: 'lg' }] },
    { label: 'Secciones', items: [{ stack: [{ cmd: 'addSection', label: 'Agregar sección', icon: 'plus', showLabel: true }, { cmd: 'renameSection', label: 'Cambiar nombre', icon: 'textbox', showLabel: true }] }] },
    { label: 'Cuadrícula', items: [{ stack: [{ cmd: 'grid', label: 'Mostrar cuadrícula', icon: 'table', showLabel: true }, { cmd: 'snapGrid', label: 'Ajustar a la cuadrícula', icon: 'alignObj', showLabel: true }, { cmd: 'gridOpts', label: 'Opciones…', icon: 'pageSetup', showLabel: true }] }, { stack: [{ cmd: 'guides', label: 'Guías', icon: 'alignObj', showLabel: true, split: () => DZ.guidesMenu() }] }] },
    { label: 'Zoom', items: [{ cmd: 'zoomReset', label: 'Ajustar', icon: 'zoomIn', size: 'lg' }, { cmd: 'zoomIn', label: 'Acercar', icon: 'zoomIn', size: 'lg' }, { cmd: 'zoomOut', label: 'Alejar', icon: 'zoomOut', size: 'lg' }] },
  ] },
  { id: 'camera', label: 'Cámara', contextual: true, groups: [
    { label: 'Cámara', items: [{ cmd: 'cameraOptions', label: 'Opciones de la cámara', icon: 'image', size: 'lg' }] },
  ] },
  { id: 'tableDesign', label: 'Diseño de tabla', contextual: true, groups: [
    { label: 'Filas y columnas', items: [{ stack: [{ cmd: 'tblRowAbove', label: 'Insertar fila arriba', icon: 'rowAdd', showLabel: true }, { cmd: 'tblRowBelow', label: 'Insertar fila abajo', icon: 'rowAdd', showLabel: true }, { cmd: 'tblDelRow', label: 'Eliminar fila', icon: 'rowDel', showLabel: true }] }, { stack: [{ cmd: 'tblColLeft', label: 'Insertar columna a la izquierda', icon: 'colAdd', showLabel: true }, { cmd: 'tblColRight', label: 'Insertar columna a la derecha', icon: 'colAdd', showLabel: true }, { cmd: 'tblDelCol', label: 'Eliminar columna', icon: 'colDel', showLabel: true }] }] },
    { label: 'Combinar', items: [{ cmd: 'tblMerge', label: 'Combinar celdas…', icon: 'merge', size: 'lg' }, { cmd: 'tblSplit', label: 'Dividir celda', icon: 'columns', size: 'lg' }] },
    { label: 'Estilos de tabla', items: [{ cmd: 'tblPreset', label: 'Estilo', icon: 'table', size: 'lg', menu: () => TBL.presetMenu() }, { cmd: 'tblOptions', label: 'Opciones', icon: 'check', size: 'lg', menu: () => TBL.optionsMenu() }] },
    { label: 'Celda', items: [{ cmd: 'tblFill', label: 'Relleno de celda', icon: 'fill', size: 'lg', color: true, colorValue: '#FFF2CC' }, { stack: [{ row: [{ cmd: 'tblLeft', label: 'Izquierda', icon: 'alignLeft' }, { cmd: 'tblCenter', label: 'Centrar', icon: 'alignCenter' }, { cmd: 'tblRight', label: 'Derecha', icon: 'alignRight' }] }, { row: [{ cmd: 'tblBold', label: 'Negrita', icon: 'bold' }, { cmd: 'tblColor', label: 'Color del texto', icon: 'textColor', color: true, colorValue: '#C00000', colorOpts: { allowNone: true } }] }] }] },
  ] },
  { id: 'media', label: 'Reproducción', contextual: true, groups: [
    { label: 'Opciones', items: [{ cmd: 'mediaOptions', label: 'Opciones de reproducción', icon: 'present', size: 'lg' }, { cmd: 'captions', label: 'Subtítulos', icon: 'textbox', size: 'lg' }] },
  ] },
  { id: 'format', label: 'Formato de forma', contextual: true, groups: [
    { label: 'Insertar formas', items: [{ cmd: 'changeShape', label: 'Cambiar forma', icon: 'star', size: 'lg', menu: () => DZ.changeShapeMenu() }, { cmd: 'convertSmartArtMenu', label: 'Convertir en SmartArt', icon: 'smartart', size: 'lg', menu: () => DZ.convertMenu() }] },
    { label: 'Estilos rápidos', items: [{ cmd: 'quickStyles', label: 'Estilos de forma', icon: 'fill', size: 'lg', menu: () => DZ.quickStyleMenu() }, { cmd: 'shapeEffects', label: 'Efectos', icon: 'textFx', size: 'lg', menu: () => DZ.effectsMenu() }, { cmd: 'eyedropper', label: 'Cuentagotas', icon: 'eyedropper', size: 'lg', split: () => [{ label: 'Color de relleno', run: () => onCommand('eyedropper', 'fill') }, { label: 'Color de contorno', run: () => onCommand('eyedropper', 'stroke') }, { label: 'Color de fuente', run: () => onCommand('eyedropper', 'text') }] }] },
    { label: 'Estilos', items: [{ cmd: 'fill', label: 'Relleno', icon: 'fill', size: 'lg', color: true, colorValue: '#DC3A63' }, { cmd: 'stroke', label: 'Contorno', icon: 'rect', size: 'lg', color: true, colorValue: '#1D2030' }, { stack: [{ cmd: 'areaDlg', label: 'Área…', icon: 'fill', showLabel: true }, { cmd: 'lineDlg', label: 'Línea…', icon: 'line', showLabel: true }, { cmd: 'textDlg', label: 'Texto…', icon: 'textbox', showLabel: true }] }, { cmd: 'painter', label: 'Clonar formato', icon: 'brush', size: 'lg' }] },
    { label: 'Organizar', items: [{ cmd: 'front', label: 'Al frente', icon: 'front', size: 'lg', split: () => [{ label: 'Traer al frente', run: () => arrange('front') }, { label: 'Traer adelante', kbd: 'Ctrl++', run: () => OB.zStep(1) }] }, { cmd: 'back', label: 'Al fondo', icon: 'back', size: 'lg', split: () => [{ label: 'Enviar al fondo', run: () => arrange('back') }, { label: 'Enviar atrás', kbd: 'Ctrl+-', run: () => OB.zStep(-1) }] }, { cmd: 'align', label: 'Alinear', icon: 'alignObj', size: 'lg', menu: arrangeMenu }, { stack: [{ cmd: 'group', label: 'Agrupar', icon: 'group', showLabel: true }, { cmd: 'ungroup', label: 'Desagrupar', icon: 'close', showLabel: true }, { cmd: 'rotateMenu', label: 'Girar y voltear', icon: 'recover', showLabel: true, menu: rotateMenu }, { cmd: 'duplicateObj', label: 'Duplicar…', icon: 'copy', showLabel: true, kbd: 'Mayús+F3' }] }, { cmd: 'delete', label: 'Eliminar', icon: 'trash', size: 'lg' }] },
    { label: 'Puntos y conectores', items: [{ stack: [{ cmd: 'editPoints', label: 'Editar puntos', icon: 'alignObj', showLabel: true, kbd: 'F8' }, { cmd: 'closeObj', label: 'Cerrar objeto', icon: 'rect', showLabel: true }, { cmd: 'smoothObj', label: 'Suavizar', icon: 'line', showLabel: true }] }, { cmd: 'connKind', label: 'Tipo de conector', icon: 'arrow', size: 'lg', menu: () => [{ label: 'En ángulo', run: () => onCommand('connElbow') }, { label: 'Recto', run: () => onCommand('connStraight') }, { label: 'Curvo', run: () => onCommand('connCurved') }] }] },
    { label: 'Tamaño', items: [{ cmd: 'posSize', label: 'Posición y tamaño…', icon: 'pageSetup', size: 'lg', kbd: 'F4' }] },
    { label: 'Imagen', items: [{ stack: [{ cmd: 'crop', label: 'Recortar…', icon: 'image', showLabel: true }, { cmd: 'imgAdjust', label: 'Ajustes de imagen…', icon: 'brush', showLabel: true }, { cmd: 'origSize', label: 'Tamaño original', icon: 'zoomIn', showLabel: true }] }] },
    { label: 'Accesibilidad', items: [{ cmd: 'objName', label: 'Nombre y texto alternativo…', icon: 'textbox', size: 'lg' }] },
    { label: 'Vínculo', items: [{ cmd: 'objLink', label: 'Acción al hacer clic…', icon: 'link', size: 'lg', kbd: 'Ctrl+K' }] },
  ] },
];

// ------------------------------------------------------------------ arranque
const MODE = new URLSearchParams(location.search);
if (MODE.get('audience') === '1' || MODE.get('render') === '1') {
  runAudience({ renderSlide, setPres: (p) => { pres = p; }, getPres: () => pres, api, render: MODE.get('render') === '1' });
} else {
TZ.init({ get stage() { return stage; }, stagePoint, slide: () => slide(), commit, select, selObjs: () => selObjs(), uid, renderAll, objById, scale: () => scale, size: () => pres.size });
NV.init({ getPres: () => pres, cur: () => cur, setCur: (i) => { cur = i; }, goto, slide: () => slide(), commit, select, selObjs: () => selObjs(), newSlide, uid, buildSteps, docName: () => shell.doc?.name || '', docProps: () => shell.docProps() });
TBL.init({ slide: () => slide(), commit, selObjs: () => selObjs(), stopEditing: () => { if (editing) stopEditing(); } });
DS.init({ getPres: () => pres, cur: () => cur, setCur: (i) => { cur = i; }, slide: () => slide(), commit, renderAll, renderSlide, uid, newSlide, stopEditing: () => { if (editing) stopEditing(); }, selObjs: () => selObjs(), select, present, readPptx, readOdp, docName: () => shell.doc?.name || '', docProps: () => shell.docProps() });
OB.init({ getPres: () => pres, slide: () => slide(), commit, select, selObjs: () => selObjs(), renderAll, cur: () => cur, uid, arrange: (k) => arrange(k, true) });
F4.init({ getPres: () => pres, slide: () => slide(), commit, select, center, uid, runShow, renderSlide, prepareShow, goto: (i) => goto(Math.min(i, pres.slides.length - 1)) });
F3.init({ getPres: () => pres, slide: () => slide(), commit, select, center, uid, renderAll, runShow, renderSlide, prepareShow, goto: (i) => goto(Math.min(i, pres.slides.length - 1)), docName: () => shell.doc.name });
RV.init({ getPres: () => pres, cur: () => cur, goto, slide: () => slide(), commit, select, selObjs: () => selObjs(), renderAll, theme, get shell() { return shell; }, stageWrap: () => stageWrap, uid, stopEditing: () => { if (editing) stopEditing(); }, objName: (o) => NV.objName(o, slide().objects.indexOf(o)), nameDialog: () => NV.nameDialog(), tblOpts: (o) => TBL.opts(o) });
TX.init({ slide: () => slide(), commit, select, selObjs: () => selObjs(), center, uid, editingId: () => editing, textCmd, tinOf: () => editing && slideEl.querySelector(`[data-id="${editing}"] .tin`), syncEditing, renderAll, styleObjs, theme });
DZ.init({ getPres: () => pres, cur: () => cur, slide: () => slide(), commit, select, selObjs: () => selObjs(), center, uid, renderSlide, renderAll, theme, goto, newSlide, stopEditing: () => { if (editing) stopEditing(); }, get shell() { return shell; }, stageWrap: () => stageWrap, shapes: () => OB.SHAPES, openPanel: (...a) => RV.openPanel(...a), onCommand: (c, a) => onCommand(c, a), startTool: (k, o) => TZ.startTool(k, o), cancelTool: () => TZ.cancel(), stage: () => stage });
shell = new OfficeShell({ appId: 'impresiona', appName: 'Impresiona', logo: '../shared/img/impresiona.svg', tabs: TABS, adapter });
shell.ribbon.onRender = () => setTimeout(reflect, 0);
buildWorkspace(shell.workspace);
onSystemFonts((added) => { for (const n of added) if (!FONTS.includes(n)) FONTS.push(n); addFontOptions(shell.ribbon.controls.get('fontName'), added); });

statusSlide = h('span', {}, '');
zoomCtl = h('div', { class: 'zoom' }, h('button', { title: 'Alejar', html: icon('minus', 14), onclick: () => onCommand('zoomOut') }), h('span', { style: { minWidth: '44px', textAlign: 'center' } }, '100%'), h('button', { title: 'Acercar', html: icon('plus', 14), onclick: () => onCommand('zoomIn') }), h('button', { class: 'sb-btn', title: 'Ajustar a la ventana', onclick: () => onCommand('zoomReset') }, 'Ajustar'));
zoomCtl.set = true;
shell.status.append(statusSlide, h('span', {}, 'Español (México)'), h('div', { class: 'grow' }), h('button', { class: 'sb-btn', html: `${icon('present', 14)} Presentar`, style: { display: 'flex', gap: '6px', alignItems: 'center' }, onclick: () => present(cur) }), zoomCtl);
const origFit = fit;
void origFit;
makePres('blank'); renderAll();
shell.start();
addEventListener('keydown', (e) => { if (e.altKey && e.key === 'F5') { e.preventDefault(); presenter(cur); } if (e.key === 'F7' && !$('.modal-back') && !$('.show')) { e.preventDefault(); if (e.shiftKey) RV.thesaurus(); else RV.spelling(); } });
document.addEventListener('selectionchange', () => TX.saveRange());
}
CXI.init({ shell, isEditing: () => !!editing, addTextBox: (html) => addTextBox(html), slides: () => pres.slides, esc });
window.__impresiona = { CXI, RV, TX, DZ, AN, AN_set: (k) => setAnim(k), effectOptionsMenu, triggerMenu, buildSteps, DS, TBL, NV, TZ, theme, get pres() { return pres; }, set pres(p) { pres = p; }, get cur() { return cur; }, F: { insertChart }, F3, F4, presenter, renderAll, present, onCommand, buildPrint, select, startEditing, stopEditing, goto, OB, selected: () => [...selected] };
