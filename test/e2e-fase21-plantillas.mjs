// Pruebas de la fase 21 (0.23): plantillas profesionales de Escribiente, Impresiona y Calcula Datos y gráficos 3D.
// Cada plantilla se crea sin errores, con su contenido y estilos, y se guarda en el formato nativo y se vuelve a abrir.
// Linux sin pantalla:  xvfb-run -a node test/e2e-fase21-plantillas.mjs
import { _electron as electron } from 'playwright';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const out = path.join(root, 'test', 'out', 'fase21');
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

const hasSoffice = (() => { try { execFileSync('soffice', ['--version'], { stdio: 'ignore' }); return true; } catch { return false; } })();

const save = async (w, ext, label) => { for (const f of fs.readdirSync(out)) if (f.startsWith(UNTITLED)) fs.rmSync(path.join(out, f)); await w.evaluate(async ([e, l]) => window.__shell.saveAsFormat(e, l), [ext, label]); await wait(900); const f = path.join(out, `${UNTITLED}.${ext}`); assert.ok(fs.existsSync(f), `no se guardó ${ext}`); return f; };
const clean = (w) => w.evaluate(() => window.__shell.markClean?.());

try {
  // 1) Escribiente: 10 plantillas, vista previa real, estilos de tabla aplicados y .docx
  if (!only || only === '1') {
    const w = await openApp('escribiente');
    const ids = ['cv-moderno', 'carta-presentacion', 'factura', 'memorandum', 'informe-portada', 'acta', 'propuesta', 'oficio', 'boletin', 'agenda'];
    await w.evaluate(() => window.__shell.showBackstage('new')); await wait(300);
    assert.ok(await w.evaluate(() => document.querySelectorAll('.tpl .thumb .tprev-in').length) >= 10, 'faltan vistas previas');
    await w.evaluate(() => window.__shell.hideBackstage?.());
    for (const id of ids) {
      await w.evaluate((x) => window.__shell.newDoc(x), id); await wait(300);
      const info = await w.evaluate(() => ({ len: document.querySelector('#editor').innerText.trim().length, styled: [...document.querySelectorAll('#editor table[data-tstyle]')].every((t) => t.querySelector('td,th').style.borderTop) }));
      assert.ok(info.len > 200, `${id} sin contenido`); assert.ok(info.styled, `${id}: tablas sin estilo aplicado`);
      const f = await save(w, 'docx', 'Word');
      const d = await (await JSZip.loadAsync(fs.readFileSync(f))).file('word/document.xml').async('string');
      await clean(w);
    }
    // la factura: bordes de celda en la celda (no repetidos en el párrafo) y márgenes de la plantilla
    await w.evaluate(() => window.__shell.newDoc('factura')); await wait(300);
    const f = await save(w, 'docx', 'Word');
    const d = await (await JSZip.loadAsync(fs.readFileSync(f))).file('word/document.xml').async('string');
    const cell = /<w:tc>(?:(?!<\/w:tc>).)*?Manual de identidad|<w:tc>(?:(?!<\/w:tc>).)*?Brand guidelines/s.exec(d)?.[0] || '';
    assert.ok(cell.includes('<w:tcBorders>') && !cell.includes('<w:pBdr>'), 'los bordes de la celda se repiten en el párrafo');
    assert.match(d, /w:left="1134"|w:left="113\d"/, 'márgenes de 2 cm');
    await clean(w);
    if (EN) { await w.evaluate(() => window.__shell.newDoc('memorandum')); await wait(300); assert.match(await w.evaluate(() => document.querySelector('#editor').innerText), /MEMORANDUM[\s\S]*TO:[\s\S]*SUBJECT:/); await clean(w); }
    log('Escribiente: 10 plantillas con vista previa, estilos de tabla y .docx correcto');
    await closeApp('escribiente'); await wait(600);
  }
  // 2) Impresiona: 6 plantillas con tema, gráficos, tablas y transiciones; .pptx con gráfico 3D
  if (!only || only === '2') {
    const w = await openApp('impresiona');
    const ids = ['ventas', 'trimestral', 'taller', 'lanzamiento', 'propuesta', 'academica'];
    for (const id of ids) {
      await w.evaluate((x) => window.__shell.newDoc(x), id); await wait(300);
      const p = await w.evaluate(() => { const p = window.__impresiona.pres; return { n: p.slides.length, theme: p.theme, kinds: [...new Set(p.slides.flatMap((s) => s.objects.map((o) => o.type)))], tr: p.slides.filter((s) => s.transition).length }; });
      assert.equal(p.n, 6, `${id}: diapositivas`); assert.notEqual(p.theme, 'claro'); assert.ok(p.kinds.includes('chart') || p.kinds.includes('table') || p.kinds.includes('shape'), `${id}: sin objetos`); assert.ok(p.tr >= 5, `${id}: transiciones`);
      for (let i = 0; i < 6; i++) { await w.evaluate((k) => window.__impresiona.goto(k), i); await wait(80); }
      await clean(w);
    }
    await w.evaluate(() => window.__shell.newDoc('ventas')); await wait(300);
    const f = await save(w, 'pptx', 'PowerPoint');
    const z = await JSZip.loadAsync(fs.readFileSync(f));
    const charts = Object.keys(z.files).filter((n) => /ppt\/charts\/chart\d+\.xml$/.test(n));
    assert.ok(charts.length >= 1); assert.match(await z.file(charts[0]).async('string'), /<c:bar3DChart>/);
    await reopen(w, f); await wait(800);
    assert.equal(await w.evaluate(() => window.__impresiona.pres.slides.length), 6);
    await clean(w);
    // tabla con bandas claras en tema oscuro: texto oscuro legible
    await w.evaluate(() => window.__shell.newDoc('ventas')); await wait(300);
    await w.evaluate(() => window.__impresiona.goto(4)); await wait(300);
    const ink = await w.evaluate(() => { const td = [...document.querySelectorAll('.stage .slide td')][5]; return td && getComputedStyle(td).color; });
    assert.equal(ink, 'rgb(29, 32, 48)');
    await clean(w);
    log('Impresiona: 6 plantillas con tema, gráficos, tablas y transiciones; .pptx con gráfico 3D');
    await closeApp('impresiona'); await wait(600);
  }
  // 3) Calcula Datos: 6 plantillas con fórmulas sin errores, formato condicional, listas y gráficos; .xlsx
  if (!only || only === '3') {
    const w = await openApp('calcula');
    const ids = ['factura', 'presupuesto-proyecto', 'inventario', 'nomina', 'flujo', 'gastos'];
    for (const id of ids) {
      await w.evaluate((x) => window.__shell.newDoc(x), id); await wait(400);
      const r = await w.evaluate(() => { const wb = window.__calcula.wb; const errs = []; let formulas = 0; for (let r = 0; r < 60; r++) for (let c = 0; c < 12; c++) { const v = wb.value(r, c); if (typeof v === 'object' && v) errs.push(`${r},${c}`); if (typeof v === 'string' && /^#[A-Z/0!?]+/.test(v)) errs.push(`${r},${c}:${v}`); if (wb.hf.doesCellHaveFormula?.({ sheet: wb.sheet.id, row: r, col: c })) formulas++; } return { errs, formulas, charts: wb.sheet.charts.length, styled: wb.sheet.styles.size }; });
      assert.deepEqual(r.errs, [], `${id}: errores en fórmulas`); assert.ok(r.formulas >= 5, `${id}: fórmulas`); assert.ok(r.styled > 20, `${id}: sin formato`);
      if (id !== 'factura') assert.equal(r.charts, 1, `${id}: gráfico`);
      assert.equal(await w.evaluate(() => document.querySelectorAll('.chartbox').length), r.charts);
      await clean(w);
    }
    await w.evaluate(() => window.__shell.newDoc('inventario')); await wait(400);
    const st = await w.evaluate(() => { const wb = window.__calcula.wb; return { status: wb.display(4, 7).text, total: wb.value(11, 6), val: (wb.sheet.validations || []).length, cf: (wb.sheet.cf || []).length }; });
    assert.equal(st.total, 52700); assert.equal(st.val, 1); assert.equal(st.cf, 3); assert.match(st.status, EN ? /Reorder/ : /Reabastecer/);
    const f = await save(w, 'xlsx', 'Excel');
    const z = await JSZip.loadAsync(fs.readFileSync(f));
    const sheet = await z.file('xl/worksheets/sheet1.xml').async('string');
    assert.match(sheet, /<dataValidation /); assert.match(sheet, /<conditionalFormatting /);
    assert.match(await z.file('xl/charts/chart1.xml').async('string'), /<c:bar3DChart>/);
    await reopen(w, f); await wait(800);
    assert.equal(await w.evaluate(() => window.__calcula.wb.value(11, 6)), 52700);
    await clean(w);
    log('Calcula Datos: 6 plantillas con fórmulas, formato condicional, listas y gráficos 3D; .xlsx');
    await closeApp('calcula'); await wait(600);
  }
  assert.deepEqual(pageErrors, [], `errores en las ventanas:\n${pageErrors.join('\n')}`);
  console.log('\nTodas las pruebas de plantillas pasaron.');
} catch (e) {
  console.error('✘', e);
  process.exitCode = 1;
} finally {
  await app.close();
}
