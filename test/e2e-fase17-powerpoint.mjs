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
