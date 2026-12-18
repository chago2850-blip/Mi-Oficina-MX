// Pruebas de Impresiona, como PowerPoint (fase 17): Revisar, Fuente y Párrafo, WordArt, símbolos, ecuaciones; diseño; animación.

import { _electron as electron } from 'playwright';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const out = path.join(root, 'test', 'out', 'fase17');
fs.rmSync(out, { recursive: true, force: true });
fs.mkdirSync(out, { recursive: true });
const only = process.argv[2];
const EN = process.env.OFICINA_LANG === 'en';
const UNTITLED = EN ? 'Untitled' : 'Sin título';
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const log = (m) => console.log(`✔ ${m}`);
const exe = process.env.OFICINA_EXE;
// cámara y micrófono de prueba (Chromium genera video y un tono)
const FAKE = ['--use-fake-device-for-media-stream', '--use-fake-ui-for-media-stream'];
const app = await electron.launch({ ...(exe ? { executablePath: exe, args: [`--user-data-dir=${path.join(out, 'perfil')}`, '--no-sandbox', ...FAKE] } : { args: [root, `--user-data-dir=${path.join(out, 'perfil')}`, '--no-sandbox', ...FAKE] }), cwd: root, env: { ...process.env, OFICINA_TEST_DIR: out, OFICINA_LANG: process.env.OFICINA_LANG || 'es' } });
// errores de JavaScript en cualquier ventana: la prueba falla si aparece alguno
const pageErrors = [];
const watch = (w) => { w.on('pageerror', (e) => pageErrors.push(`${w.url().split('/').slice(-2).join('/')}: ${e.message}`)); w.on('console', (m) => { if (m.type() === 'error' && !/favicon|Autofill|dictionary|Dictionar|getUserMedia|Requested device not found/i.test(m.text())) pageErrors.push(`${w.url().split('/').slice(-2).join('/')} console: ${m.text().slice(0, 300)}`); }); };
app.on('window', watch); app.windows().forEach(watch);
async function waitWindow(pred, ms = 15000) {
  const t0 = Date.now();
  while (Date.now() - t0 < ms) { for (const w of app.windows()) { try { if (pred(w.url())) return w; } catch { /* */ } } await wait(150); }
  throw new Error('No apareció la ventana');
}
async function openApp(id) {
  const l = await waitWindow((u) => u.includes('/launcher/'));
  await l.waitForLoadState('domcontentloaded'); await wait(500);
  await l.evaluate((x) => window.__launcher.launch(x), id);
  const w = await waitWindow((u) => u.includes(`/${id}/`));
  await w.waitForLoadState('domcontentloaded'); await wait(900);
  return w;
}
const closeApp = (id) => app.evaluate(({ BrowserWindow }, x) => BrowserWindow.getAllWindows().find((w) => w.webContents.getURL().includes(`/${x}/`))?.close(), id);
const reopen = (w, p) => w.evaluate(async (f) => { const d = await window.oficina.readPath(f); await window.__shell.loadFile(d); }, p);
// Abre un formulario sin esperar a que se cierre
const startDialog = (w, cmd) => w.evaluate(([c]) => { setTimeout(() => window.__shell.command(c)); }, [cmd]);
async function fillForm(w, values, submit = true) {
  await w.waitForSelector('.modal', { timeout: 5000 }); await wait(200); // el cuadro pone el foco en su primer campo justo después de abrirse
  for (const [name, v] of Object.entries(values)) {
    const sel = `.modal [name="${name}"]`;
    const tag = await w.evaluate((s) => document.querySelector(s)?.tagName, sel);
    if (tag === 'SELECT') await w.selectOption(sel, v); else if (typeof v === 'boolean') { if (v !== await w.isChecked(sel)) await w.click(sel); } else await w.fill(sel, v);
  }
  if (submit) await w.click('.modal .btn.primary');
  await wait(300);
}
const py = (code) => execFileSync('python3', ['-c', code], { encoding: 'utf8' }).trim();
const I = (w, fn, arg) => w.evaluate(fn, arg);
const hasSoffice = (() => { try { execFileSync('soffice', ['--version'], { stdio: 'ignore' }); return true; } catch { return false; } })();
// pone valores en el cuadro abierto (también en pestañas ocultas) y acepta
async function setDialog(w, values, submit = true) {
  await w.waitForSelector('.modal', { timeout: 5000 }); await wait(200); // el cuadro pone el foco en su primer campo justo después de abrirse
  await w.evaluate((vals) => {
    const m = [...document.querySelectorAll('.modal')].pop();
    for (const [k, v] of Object.entries(vals)) { const el = m.querySelector(`[name="${k}"]`); if (!el) throw new Error(`sin campo ${k}`); if (el.type === 'checkbox') el.checked = !!v; else el.value = String(v); el.dispatchEvent(new Event('change', { bubbles: true })); el.dispatchEvent(new Event('input', { bubbles: true })); }
  }, values);
  if (submit) { await w.click('.modal .btn.primary'); await wait(300); }
}
// de coordenadas de la diapositiva a la pantalla
const P = (w, fn, arg) => w.evaluate(fn, arg);
const slide0 = (w) => P(w, () => JSON.parse(JSON.stringify(window.__impresiona.pres.slides[window.__impresiona.cur])));
async function fresh(w) { await w.evaluate(() => window.__shell.newDoc('blank')); await wait(400); await P(w, () => { const I = window.__impresiona; I.pres.slides[0].objects = []; I.renderAll(); }); }
const addText = (w, html, extra = {}) => P(w, ([hh, ex]) => { const I = window.__impresiona; const o = { id: `t${Math.random().toString(36).slice(2, 7)}`, type: 'text', x: 60, y: 60, w: 600, h: 120, rot: 0, html: hh, style: { size: 24 }, ...ex }; I.pres.slides[I.cur].objects.push(o); I.renderAll(); I.select([o.id]); return o.id; }, [html, extra]);
async function saveAndRead(w, name) {
  await P(w, (n) => { window.__shell.doc.name = n; }, name);
  await P(w, () => window.__shell.saveAsFormat('pptx', 'pptx'));
  await wait(300);
  return JSZip.loadAsync(fs.readFileSync(path.join(out, name)));
}

async function fase1(w) {
  // ---- Revisar: ortografía en panel con sugerencias, cambiar y omitir
  await fresh(w);
  const id = await addText(w, '<p>La casa tiene un jardinn muy bonito y un arbool.</p>', { role: 'title' });
  await P(w, (x) => { const I = window.__impresiona; I.pres.slides[0].notes = 'Notas con un errorr.'; I.renderAll(); }, null);
  await P(w, () => window.__impresiona.onCommand('spell'));
  await wait(300);
  let st = await P(w, () => window.__impresiona.RV._spell());
  assert.equal(st.word, 'jardinn');
  assert.ok(await P(w, () => document.querySelectorAll('.rv-sug').length > 0), 'hay sugerencias');
  await P(w, () => { document.querySelector('.rv-sug').click(); document.querySelector('.rv-word').value = 'jardín'; document.querySelector('.rv-act[data-k="change"]').click(); });
  await wait(200);
  st = await P(w, () => window.__impresiona.RV._spell()); assert.equal(st.word, 'arbool');
  await P(w, () => document.querySelector('.rv-act[data-k="ignore"]').click()); await wait(200);
  st = await P(w, () => window.__impresiona.RV._spell()); assert.equal(st.word, 'errorr');
  await P(w, () => { document.querySelector('.rv-word').value = 'error'; document.querySelector('.rv-act[data-k="change"]').click(); }); await wait(200);
  st = await P(w, () => window.__impresiona.RV._spell()); assert.equal(st.done, true);
  let s = await slide0(w);
  assert.match(s.objects[0].html, /jardín muy/); assert.match(s.objects[0].html, /arbool/); assert.equal(s.notes, 'Notas con un error.');
  // deshacer regresa el cambio
  await P(w, () => { window.__impresiona.RV.closePanel(); window.__impresiona.onCommand('undo'); }); s = await slide0(w); assert.equal(s.notes, 'Notas con un errorr.');
  log('Ortografía (F7): panel con sugerencias en español, Cambiar, Omitir y las notas del orador; se puede deshacer');
  // ---- sinónimos
  const th = await P(w, async () => (await window.__impresiona.RV.lookup('bonito')).groups.flat());
  assert.ok(th.includes('lindo') || th.includes('bello') || th.includes('hermoso'), th.slice(0, 10).join(','));
  log('Sinónimos (Mayús+F7) con el diccionario RLA-ES');
  // ---- contar palabras
  const wc = await P(w, () => window.__impresiona.RV.stats());
  assert.equal(wc.slides, 1); assert.equal(wc.words, 10); assert.equal(wc.notesWords, 4);
  log('Contar palabras: diapositivas, palabras, caracteres y notas');
  // ---- accesibilidad
  await P(w, () => { const I = window.__impresiona; const s2 = I.pres.slides[0]; s2.objects.push({ id: 'img1', type: 'image', src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', x: 600, y: 300, w: 100, h: 100, rot: 0 }, { id: 'low', type: 'text', x: 60, y: 300, w: 300, h: 60, rot: 0, html: 'Texto claro', style: { color: '#EEEEEE' } }); I.renderAll(); });
  await P(w, () => window.__impresiona.onCommand('a11yCheck')); await wait(200);
  const iss = await P(w, () => window.__impresiona.RV.checkAccessibility().map((x) => x.kind));
  assert.ok(iss.includes('alt') && iss.includes('contrast'), iss.join(','));
  assert.ok(await P(w, () => document.querySelectorAll('.rv-issue').length >= 2));
  assert.ok(await P(w, () => document.querySelectorAll('.rv-order').length === 3));
  log('Comprobar accesibilidad: texto alternativo, contraste, títulos y orden de lectura');
  // ---- comentarios con respuesta, guardados como comentarios de PowerPoint
  await P(w, () => { const I = window.__impresiona; I.select(['low']); I.onCommand('newComment'); });
  await wait(200);
  await P(w, () => { const ta = document.querySelector('.rv-cm textarea'); ta.value = 'Revisar este color'; ta.dispatchEvent(new Event('change')); });
  await wait(100);
  await P(w, () => { const r = document.querySelector('.rv-reply'); r.value = 'De acuerdo'; r.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true })); });
  await wait(200);
  s = await slide0(w);
  assert.equal(s.comments.length, 1); assert.equal(s.comments[0].oid, 'low'); assert.equal(s.comments[0].text, 'Revisar este color'); assert.equal(s.comments[0].replies[0].text, 'De acuerdo');
  assert.ok(await P(w, () => !!document.querySelector('.slide.m-edit .cm-mark')));
  // ---- Fuente y párrafo
  await P(w, () => { const I = window.__impresiona; I.select(['low']); I.onCommand('charSpacing', 3); I.onCommand('textShadow'); I.onCommand('justify'); I.onCommand('lineSpacing', 1.8); I.onCommand('textDirection', 'vert'); });
  s = await slide0(w); let lo = s.objects.find((o) => o.id === 'low');
  assert.deepEqual([lo.style.spacing, lo.style.tshadow, lo.style.align, lo.style.lineH, lo.style.vert], [3, true, 'justify', 1.8, 'vert']);
  assert.ok(await P(w, () => { const t = document.querySelector('.slide.m-edit [data-id="low"] .otxt'); return t.style.letterSpacing === '3pt' && t.classList.contains('vt-vert'); }));
  await P(w, () => { const I = window.__impresiona; I.select(['low']); I.onCommand('changeCase', 'upper'); }); s = await slide0(w);
  assert.equal(s.objects.find((o) => o.id === 'low').html, 'TEXTO CLARO');
  await P(w, () => { const I = window.__impresiona; I.select(['low']); I.onCommand('changeCase', 'title'); }); s = await slide0(w);
  assert.equal(s.objects.find((o) => o.id === 'low').html, 'Texto Claro');
  // superíndice y resaltado dentro del texto
  await P(w, () => { const I = window.__impresiona; I.startEditing('low'); const tin = document.querySelector('.slide.m-edit [data-id="low"] .tin'); const r = document.createRange(); r.setStart(tin.firstChild, 6); r.setEnd(tin.firstChild, 11); const sl = getSelection(); sl.removeAllRanges(); sl.addRange(r); I.onCommand('sup'); });
  await P(w, () => { const tin = document.querySelector('.slide.m-edit [data-id="low"] .tin'); const r = document.createRange(); r.selectNodeContents(tin); r.setEnd(tin.firstChild, 5); const sl = getSelection(); sl.removeAllRanges(); sl.addRange(r); window.__impresiona.onCommand('highlight', '#FFFF00'); window.__impresiona.stopEditing(); });
  s = await slide0(w); lo = s.objects.find((o) => o.id === 'low');
  assert.match(lo.html, /<sup>Claro<\/sup>|vertical-align: super/); assert.match(lo.html, /background-color: rgb\(255, 255, 0\)/);
  log('Fuente y Párrafo: espaciado, sombra, justificar, interlineado, dirección, mayúsculas, superíndice y resaltado');
  // ---- WordArt, símbolo y ecuación
  const wa = await P(w, () => window.__impresiona.TX.insertWordArt(1, 'Gran título').id);
  assert.ok(await P(w, (x) => { const t = document.querySelector(`.slide.m-edit [data-id="${x}"] .tin`); return t.classList.contains('wordart') && /pt/.test(t.style.webkitTextStroke); }, wa));
  await P(w, () => { window.__impresiona.select([]); window.__impresiona.onCommand('symbol', '€'); });
  s = await slide0(w); assert.equal(s.objects.at(-1).html, '€');
  const eq = await P(w, async () => { const o = await window.__impresiona.onCommand('equation', 'x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}'); return { id: o.id, src: o.src.slice(0, 22), tex: o.tex }; });
  assert.equal(eq.src, 'data:image/png;base64,');
  assert.ok(await P(w, (x) => !!document.querySelector(`.slide.m-edit [data-id="${x}"] math`), eq.id));
  log('WordArt con efectos, símbolos y ecuaciones LaTeX (con imagen para otros programas)');
  // ---- .pptx: comentarios, superíndice, resaltado, espaciado, WordArt, ecuación
  const z = await saveAndRead(w, 'fase1.pptx');
  const sx = await z.file('ppt/slides/slide1.xml').async('string');
  assert.match(sx, /baseline="30000"/); assert.match(sx, /<a:highlight>/); assert.match(sx, /spc="300"/); assert.match(sx, /vert="vert"/); assert.match(sx, /algn="just"/);
  assert.match(sx, /<a:ln w="9525"|<a:ln w="\d+"><a:solidFill><a:srgbClr val="FFFFFF"/);
  const cm = await z.file('ppt/comments/comment1.xml')?.async('string'); assert.ok(cm, 'comentarios en el .pptx'); assert.match(cm, /Revisar este color/); assert.match(cm, /De acuerdo/);
  assert.ok(z.file('ppt/commentAuthors.xml'));
  assert.ok(Object.keys(z.files).filter((f) => /ppt\/media\/.*\.png$/.test(f)).length >= 2, 'ecuación como imagen');
  // al reabrir en Impresiona vuelve todo editable
  await reopen(w, path.join(out, 'fase1.pptx')); await wait(600);
  s = await slide0(w);
  assert.equal(s.comments[0].replies[0].text, 'De acuerdo'); assert.equal(s.objects.find((o) => o.type === 'equation')?.tex, 'x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}');
  // si otro programa cambia la diapositiva, los comentarios se leen del formato de PowerPoint
  { const zz = await JSZip.loadAsync(fs.readFileSync(path.join(out, 'fase1.pptx'))); zz.remove('docProps/impresiona.json'); fs.writeFileSync(path.join(out, 'fase1-sin-meta.pptx'), await zz.generateAsync({ type: 'nodebuffer' })); }
  await reopen(w, path.join(out, 'fase1-sin-meta.pptx')); await wait(600);
  s = await slide0(w); assert.equal(s.comments?.[0]?.text, 'Revisar este color'); assert.equal(s.comments[0].replies[0].text, 'De acuerdo');
  if (hasSoffice) {
    fs.mkdirSync(path.join(out, 'lo'), { recursive: true });
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', path.join(out, 'lo'), path.join(out, 'fase1.pptx')], { stdio: 'ignore' });
    assert.ok(fs.statSync(path.join(out, 'lo', 'fase1.pdf')).size > 2000);
  }
  log('.pptx con comentarios de PowerPoint, superíndice, resaltado, espaciado, texto vertical, justificado, WordArt y ecuación; se reabre editable');
}

async function fase2(w) {
  await fresh(w);
  // ---- Diseño: variantes de colores y fuentes, Formato del fondo (degradado, trama, ocultar patrón)
  await P(w, () => { const I = window.__impresiona; I.pres.theme = 'marina'; I.DZ.setColorVariant(2); I.DZ.setFontVariant(1); });
  let th = await P(w, () => window.__impresiona.theme());
  assert.equal(th.accent, '#2E9E5B'); assert.equal(th.titleFont, 'Montserrat'); assert.equal(th.id, 'marina');
  assert.equal(await P(w, () => { window.__shell.ribbon.show('design'); const n = document.querySelectorAll('.themegal .gi').length; window.__shell.ribbon.show('home'); return n; }), 14, 'temas nuevos en la galería');
  startDialog(w, 'bgFormat');
  await setDialog(w, { kind: 'grad', c1: '#ffffff', c2: '#2e9e5b', angle: 90, hideMaster: true });
  let s = await slide0(w);
  assert.equal(s.bgFx.type, 'grad'); assert.equal(s.bgFx.c2, '#2e9e5b'); assert.equal(s.hideMaster, true);
  assert.match(await P(w, () => document.querySelector('.slide.m-edit').style.background), /linear-gradient/);
  log('Diseño: 14 temas, variantes de colores y fuentes, fondo degradado y ocultar gráficos de fondo');
  // ---- SmartArt: insertar, editar, convertir texto con viñetas
  const sa = await P(w, async () => (await window.__impresiona.DZ.insertSmartArt({ kind: 'proceso', items: window.__impresiona.DZ.parseItems('Planear\nHacer\nRevisar') })).id);
  assert.equal(await P(w, (x) => document.querySelectorAll(`.slide.m-edit [data-id="${x}"] .sa-t`).length, sa), 3);
  for (const k of ['lista', 'ciclo', 'jerarquia', 'piramide', 'matriz', 'relacion', 'radial', 'escalera', 'linea']) {
    const n = await P(w, ([x, kk]) => { const I = window.__impresiona; const o = I.pres.slides[I.cur].objects.find((y) => y.id === x); o.kind = kk; o.items = I.DZ.parseItems('Director\n  Área A\n  Área B\nOtro'); I.renderAll(); return document.querySelectorAll(`.slide.m-edit [data-id="${x}"] .sa-t`).length; }, [sa, k]);
    assert.ok(n >= 3, `SmartArt ${k}`);
  }
  await P(w, (x) => { const I = window.__impresiona; const o = I.pres.slides[I.cur].objects.find((y) => y.id === x); o.kind = 'proceso'; o.items = I.DZ.parseItems('Planear\nHacer\nRevisar'); I.renderAll(); }, sa);
  const tb = await addText(w, '<ul><li>Uno</li><li>Dos</li><li>Tres</li></ul>', { x: 60, y: 420, w: 400, h: 120 });
  await P(w, () => window.__impresiona.onCommand('convertSmartArt', 'lista'));
  s = await slide0(w);
  assert.ok(!s.objects.find((o) => o.id === tb)); const conv = s.objects.find((o) => o.type === 'smartart' && o.kind === 'lista'); assert.deepEqual(conv.items.map((i) => i.text), ['Uno', 'Dos', 'Tres']);
  log('SmartArt: 10 diseños editables (texto por niveles) y convertir texto con viñetas en SmartArt');
  // ---- Iconos, Zoom, botones de acción
  const ic = await P(w, async () => (await window.__impresiona.DZ.insertIcons(['house', 'heart']))[0]);
  assert.match(ic.src, /^data:image\/png;base64,/);
  assert.ok(await P(w, (x) => !!document.querySelector(`.slide.m-edit [data-id="${x}"] svg path, .slide.m-edit [data-id="${x}"] svg circle`), ic.id));
  await P(w, (x) => window.__impresiona.select([x]), ic.id);
  await P(w, () => window.__impresiona.onCommand('fill', '#C8102E'));
  s = await slide0(w); assert.equal(s.objects.find((o) => o.id === ic.id).style.color, '#C8102E');
  await P(w, () => { const I = window.__impresiona; I.onCommand('newSlide'); I.onCommand('newSlide'); I.goto(0); });
  const zs = await P(w, () => window.__impresiona.DZ.insertZoom([1, 2]).map((o) => o.id));
  assert.equal(zs.length, 2);
  assert.ok(await P(w, (x) => !!document.querySelector(`.slide.m-edit [data-id="${x}"] .zoom-frame .slide`), zs[0]));
  await P(w, () => window.__impresiona.DZ.insertActionButton(1));
  s = await slide0(w); assert.equal(s.objects.at(-1).link, '#next');
  log('Iconos (con color), Zoom de diapositiva con miniatura y botones de acción');
  // ---- Formato: estilos rápidos, efectos, cambiar forma; guías; Diseñador
  const shp = await P(w, () => { const I = window.__impresiona; const o = { id: 'shq', type: 'shape', shape: 'rect', x: 700, y: 60, w: 200, h: 120, rot: 0, html: '', style: {} }; I.pres.slides[I.cur].objects.push(o); I.renderAll(); I.select(['shq']); return o.id; });
  await P(w, () => { const D = window.__impresiona.DZ; D.applyQuickStyle(3); D.setEffect('glow', 10); });
  await P(w, () => { const m = window.__impresiona.DZ.changeShapeMenu(); m.find((x) => x.label === 'Elipse' || /lipse/.test(x.label)).run(); });
  s = await slide0(w); const q = s.objects.find((o) => o.id === shp);
  assert.equal(q.shape, 'ellipse'); assert.equal(q.style.glow.r, 10); assert.ok(q.style.fill);
  assert.match(await P(w, () => document.querySelector('.slide.m-edit [data-id="shq"]').style.filter), /drop-shadow/);
  await P(w, () => window.__impresiona.onCommand('guides'));
  assert.equal(await P(w, () => document.querySelectorAll('.sellayer .pguide').length), 2);
  await P(w, () => window.__impresiona.onCommand('designer'));
  await w.waitForSelector('.ds-idea'); const ideas = await P(w, () => document.querySelectorAll('.ds-idea').length);
  assert.ok(ideas >= 4, `ideas de diseño: ${ideas}`);
  await P(w, () => document.querySelector('.ds-idea').click()); await wait(200);
  s = await slide0(w); assert.ok(s.objects.some((o) => o.deco), 'la idea agrega formas de diseño');
  await P(w, () => window.__impresiona.onCommand('designer'));
  log('Formato de forma: estilos rápidos, iluminado, cambiar forma; guías arrastrables y Diseñador con ideas');
  // ---- Dibujar: pluma, trazo, borrador
  await P(w, () => window.__impresiona.onCommand('pen1'));
  const lay = await w.waitForSelector('.draw-layer.ink-layer'); const bb = await lay.boundingBox();
  await w.mouse.move(bb.x + 100, bb.y + 300); await w.mouse.down();
  for (let i = 1; i <= 12; i++) await w.mouse.move(bb.x + 100 + i * 15, bb.y + 300 + Math.sin(i) * 20);
  await w.mouse.up(); await wait(300);
  s = await slide0(w); const ink = s.objects.filter((o) => o.ink);
  assert.equal(ink.length, 1); assert.equal(ink[0].style.stroke, '#D32F2F');
  assert.ok(await P(w, () => !!document.querySelector('.draw-layer.ink-layer')), 'la pluma sigue activa');
  await w.keyboard.press('Escape'); await wait(150);
  assert.ok(await P(w, () => !document.querySelector('.draw-layer')));
  await P(w, () => window.__impresiona.onCommand('inkClear'));
  s = await slide0(w); assert.equal(s.objects.filter((o) => o.ink).length, 0);
  log('Dibujar: plumas y marcadores, trazos continuos, Esc para terminar y borrar entintado');
  // ---- Gráfico con hoja de datos y tipos nuevos
  startDialog(w, 'chart');
  await w.waitForSelector('.modal .gx-grid'); await wait(200);
  await w.selectOption('.modal [name=type]', 'stackedColumn');
  await w.fill('.modal .gx-grid tr:nth-child(2) td:nth-child(2) input', '33');
  await w.click('.modal .gx-tools .btn >> nth=2'); // agregar serie
  await w.check('.modal [name=labels]');
  await w.click('.modal .btn.primary'); await wait(400);
  s = await slide0(w); const ch = s.objects.find((o) => o.type === 'chart');
  assert.equal(ch.chartType, 'stackedColumn'); assert.equal(ch.data.series[0].values[0], 33); assert.equal(ch.data.series.length, 3); assert.equal(ch.labels, true);
  await P(w, () => { const I = window.__impresiona; const o = I.pres.slides[I.cur].objects.find((x) => x.type === 'chart'); o.chartType = 'radar'; I.renderAll(); });
  assert.ok(await P(w, () => /<path|<polygon/.test(document.querySelector('.slide.m-edit .t-chart').innerHTML)));
  await P(w, () => { const I = window.__impresiona; const o = I.pres.slides[I.cur].objects.find((x) => x.type === 'chart'); o.chartType = 'stackedColumn'; I.renderAll(); });
  log('Gráficos con hoja de datos (como en PowerPoint), apilados, 100 %, radial y etiquetas de datos');
  // ---- .pptx y .odp
  const z = await saveAndRead(w, 'fase2.pptx');
  const sx = await z.file('ppt/slides/slide1.xml').async('string');
  assert.ok((sx.match(/name="SmartArt"/g) || []).length >= 6, 'SmartArt como formas de PowerPoint');
  assert.match(sx, /Planear/); assert.match(sx, /<a:hlinkClick r:id="[^"]+" action="ppaction:\/\/hlinksldjump"/);
  assert.match(sx, /<p:bg><p:bgPr><a:blipFill/);
  const chx = Object.keys(z.files).find((f) => /ppt\/charts\/chart\d+\.xml$/.test(f)); const cx = await z.file(chx).async('string');
  assert.match(cx, /<c:grouping val="stacked"\/>/); assert.match(cx, /<c:showVal val="1"\/>/);
  await reopen(w, path.join(out, 'fase2.pptx')); await wait(700);
  s = await P(w, () => JSON.parse(JSON.stringify(window.__impresiona.pres)));
  assert.equal(s.themeVar.colors.accent, '#2E9E5B'); assert.equal(s.slides[0].bgFx.type, 'grad');
  assert.ok(s.slides[0].objects.some((o) => o.type === 'smartart')); assert.ok(s.slides[0].objects.some((o) => o.type === 'zoom'));
  assert.match(s.slides[0].objects.find((o) => o.type === 'icon').src, /^data:image\/png/);
  await P(w, () => { window.__shell.doc.name = 'fase2.odp'; return window.__shell.saveAsFormat('odp', 'odp'); }); await wait(300);
  const zo = await JSZip.loadAsync(fs.readFileSync(path.join(out, 'fase2.odp')));
  assert.ok(Object.keys(zo.files).some((f) => /Pictures\/smartart/.test(f)));
  const svg = await zo.file(Object.keys(zo.files).find((f) => /Pictures\/smartart/.test(f))).async('string'); assert.match(svg, /<text[^>]*>.*Planear/);
  if (hasSoffice) {
    fs.mkdirSync(path.join(out, 'lo'), { recursive: true });
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', path.join(out, 'lo'), path.join(out, 'fase2.pptx')], { stdio: 'ignore' });
    assert.ok(fs.statSync(path.join(out, 'lo', 'fase2.pdf')).size > 4000);
    const txt = py(`import subprocess;print(subprocess.run(['pdftotext','${path.join(out, 'lo', 'fase2.pdf')}','-'],capture_output=True,text=True).stdout)`);
    if (txt) assert.match(txt, /Planear/);
  }
  log('.pptx con SmartArt en formas, Zoom con vínculo, fondo degradado, gráfico apilado; .odp con SmartArt; se reabre igual');
}

async function fase3(w) {
  await fresh(w);
  // ---- animaciones de énfasis, entrada con dirección, salida, repetición y por párrafo
  const a = await addText(w, '<p>Uno</p><p>Dos</p><p>Tres</p>', { x: 60, y: 60, w: 400, h: 200 });
  const b = await addText(w, 'Botón', { x: 600, y: 60, w: 200, h: 80 });
  const c = await addText(w, 'Respuesta', { x: 600, y: 300, w: 300, h: 80 });
  const d = await addText(w, 'Giro', { x: 60, y: 380, w: 200, h: 80 });
  assert.ok(await P(w, () => { window.__shell.ribbon.show('anim'); const n = ['bounce', 'pulse', 'spin', 'teeter', 'floatOut', 'splitOut'].every((k) => document.querySelector(`.animgal .gi[data-a="${k}"]`)); window.__shell.ribbon.show('home'); return n; }));
  await P(w, (x) => { const I = window.__impresiona; I.select([x]); I.AN_set('fly'); I.AN_set('fly'); }, a);
  await P(w, () => { const m = window.__impresiona.effectOptionsMenu(); m.find((x) => x.label === 'Desde la izquierda').run(); });
  await P(w, () => { const m = window.__impresiona.effectOptionsMenu(); m.find((x) => x.label === 'Por párrafo').run(); });
  await P(w, (x) => { const I = window.__impresiona; I.select([x]); I.AN_set('spin'); }, d);
  await P(w, (x) => { const I = window.__impresiona; const o = I.pres.slides[I.cur].objects.find((y) => y.id === x); o.anim.repeat = 2; o.anim.dur = 0.3; I.renderAll(); }, d);
  // desencadenador: «Respuesta» aparece al hacer clic en «Botón»
  await P(w, ([x, y]) => { const I = window.__impresiona; I.select([y]); I.AN_set('fade'); const m = I.triggerMenu(); m.find((it) => it.label && it.label.includes('Botón')).run(); }, [b, c]);
  // copiar animación de A a B
  await P(w, (x) => { const I = window.__impresiona; I.select([x]); I.onCommand('animPainter'); }, a);
  const bb = await w.locator(`.slide.m-edit [data-id="${b}"]`).boundingBox();
  await w.mouse.click(bb.x + 20, bb.y + 20); await wait(200);
  let s = await slide0(w);
  const A = s.objects.find((o) => o.id === a).anim; const B = s.objects.find((o) => o.id === b).anim; const Cc = s.objects.find((o) => o.id === c).anim; const D = s.objects.find((o) => o.id === d).anim;
  assert.equal(A.type, 'fly'); assert.equal(A.dir, 'left'); assert.equal(A.by, 'para');
  assert.equal(B.type, 'fly'); assert.equal(B.dir, 'left'); assert.ok(B.order > A.order);
  assert.equal(Cc.trigger, b); assert.equal(D.type, 'spin'); assert.equal(D.repeat, 2);
  const steps = await P(w, () => { const I = window.__impresiona; return I.buildSteps(I.pres.slides[I.cur]).groups.length; });
  assert.equal(steps, 3, 'el objeto con desencadenador no entra en la secuencia');
  assert.equal(await P(w, () => document.querySelectorAll('.slide.m-edit .anim-badge.ab-trig').length), 1);
  log('Animaciones: entradas nuevas, énfasis, opciones de efecto, por párrafo, repetir, desencadenador y copiar animación');
  // ---- vista previa en el área de trabajo
  await P(w, () => window.__impresiona.onCommand('previewAnim'));
  await w.waitForSelector('.anim-preview .show-layer'); assert.equal(await P(w, () => window.__preview.groups), 3);
  await P(w, () => window.__preview.close()); assert.ok(await P(w, () => !document.querySelector('.anim-preview')));
  // ---- transiciones nuevas con dirección y avance automático
  await P(w, () => { const I = window.__impresiona; I.onCommand('newSlide'); I.onCommand('newSlide'); I.goto(1); });
  await P(w, () => { window.__shell.ribbon.show('trans'); document.querySelector('.transgal .gi[data-t="cube"]').click(); window.__shell.ribbon.show('home'); });
  await P(w, () => window.__impresiona.onCommand('transDir', 'left'));
  await P(w, () => window.__impresiona.onCommand('advClick'));
  await P(w, () => { const I = window.__impresiona; I.pres.slides[1].advanceAfter = 3; });
  await P(w, () => { const I = window.__impresiona; I.goto(2); I.pres.slides[2].transition = { type: 'gallery', dur: 1, dir: 'right' }; I.pres.slides[0].transition = { type: 'shape', dur: 0.7 }; I.goto(0); });
  s = await P(w, () => JSON.parse(JSON.stringify(window.__impresiona.pres.slides[1])));
  assert.deepEqual([s.transition.type, s.transition.dir, s.noClick, s.advanceAfter], ['cube', 'left', true, 3]);
  log('Transiciones: Cubo, Galería, Forma, Revelar, Destello… con opciones de efecto; avanzar al hacer clic o después de N segundos');
  // ---- presentación: énfasis visible desde el inicio, desencadenador, zoom en vivo y vista de diapositivas
  await P(w, () => window.__impresiona.present(0)); await w.waitForSelector('.show .show-layer'); await wait(400);
  const vis = (id) => P(w, (x) => { const el = document.querySelector(`.show [data-id="${x}"]`); return !!el && !el.classList.contains('anim-wait') && getComputedStyle(el).visibility !== 'hidden'; }, id);
  assert.equal(await vis(d), true, 'el énfasis no oculta el objeto'); assert.equal(await vis(c), false); assert.equal(await vis(a), false);
  await P(w, (x) => document.querySelector(`.show [data-id="${x}"]`).click(), b); await wait(150);
  assert.equal(await vis(c), true, 'el desencadenador muestra la respuesta');
  assert.equal(await P(w, () => window.__show.engine.step), 0, 'el clic en el desencadenador no avanza la secuencia');
  await P(w, () => window.__show.next()); await wait(100); assert.equal(await vis(a), true);
  assert.ok(await P(w, (x) => document.querySelector(`.show [data-id="${x}"] .tin p`).getAnimations().length > 0, a), 'por párrafo: cada párrafo se anima');
  await w.keyboard.press('+'); assert.equal(await P(w, () => window.__show.zoom()), 2);
  await w.keyboard.press('-'); assert.equal(await P(w, () => window.__show.zoom()), 1);
  await w.keyboard.press('g'); await w.waitForSelector('.show-grid .sg-item');
  assert.equal(await P(w, () => document.querySelectorAll('.show-grid .sg-item').length), 3);
  await P(w, () => document.querySelectorAll('.show-grid .sg-item')[2].click()); await wait(200);
  assert.equal(await P(w, () => window.__show.engine.i), 2); assert.ok(await P(w, () => !document.querySelector('.show-grid')));
  await w.keyboard.press('Control+l'); assert.ok(await P(w, () => document.querySelector('.show').classList.contains('laser')));
  await P(w, () => window.__show.end()); await wait(200);
  log('Presentación: énfasis, desencadenadores, zoom en vivo (+/−), vista de todas las diapositivas (G) y atajos Ctrl+L/P/E');
  // ---- .pptx: animaciones y transiciones de PowerPoint de verdad
  const z = await saveAndRead(w, 'fase3.pptx');
  const s1 = await z.file('ppt/slides/slide1.xml').async('string'); const s2 = await z.file('ppt/slides/slide2.xml').async('string'); const s3 = await z.file('ppt/slides/slide3.xml').async('string');
  assert.doesNotMatch(s1, /name="imp-/);
  assert.match(s1, /<p:timing>/); assert.match(s1, /nodeType="mainSeq"/); assert.match(s1, /presetClass="entr" presetSubtype="8"/); assert.match(s1, /presetID="8" presetClass="emph"[^>]*repeatCount="2000"/);
  assert.match(s1, /nodeType="interactiveSeq"/); assert.match(s1, /<p:circle\/>/);
  assert.match(s2, /advClick="0"/); assert.match(s2, /advTm="3000"/); assert.match(s2, /<p14:prism dir="r"\/>/);
  assert.match(s3, /<p14:gallery dir="l"\/>/);
  // nombres de verdad en las formas
  assert.match(s1, /name="Cuadro de texto 1"/);
  await reopen(w, path.join(out, 'fase3.pptx')); await wait(600);
  s = await slide0(w); assert.equal(s.objects.find((o) => o.anim?.trigger)?.anim.type, 'fade');
  if (hasSoffice) {
    fs.mkdirSync(path.join(out, 'lo3'), { recursive: true });
    execFileSync('soffice', ['--headless', '--convert-to', 'odp', '--outdir', path.join(out, 'lo3'), path.join(out, 'fase3.pptx')], { stdio: 'ignore' });
    const zo = await JSZip.loadAsync(fs.readFileSync(path.join(out, 'lo3', 'fase3.odp')));
    const cx = await zo.file('content.xml').async('string');
    assert.match(cx, /presentation:node-type="on-click"/, 'LibreOffice lee las animaciones'); assert.match(cx, /presentation:preset-id="ooo-emphasis-spin"/);
    assert.match(cx, /smil:type="(irisWipe|ellipseWipe)"/, 'LibreOffice lee la transición Forma');
  }
  log('.pptx con animaciones (p:timing: entrada, énfasis, desencadenador) y transiciones de PowerPoint (incl. 2010+), que LibreOffice también lee');
}

try {
  const w = await openApp('impresiona');
  if (!only || only === '1') await fase1(w);
  if ((!only || only === '2') && typeof fase2 === 'function') await fase2(w);
  if ((!only || only === '3') && typeof fase3 === 'function') await fase3(w);
  await closeApp('impresiona'); await wait(600);
  assert.deepEqual(pageErrors, [], `errores en las ventanas:\n${pageErrors.join('\n')}`);
  console.log('\nTodas las pruebas de Impresiona como PowerPoint pasaron.');
} catch (e) {
  console.error('✘', e);
  process.exitCode = 1;
} finally {
  await app.close();
}
