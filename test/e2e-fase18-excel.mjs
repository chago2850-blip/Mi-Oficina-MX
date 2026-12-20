// Pruebas de Calcula Datos como Excel (0.22): partes 1, 2 y 3.


import { _electron as electron } from 'playwright';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const out = path.join(root, 'test', 'out', 'fase18');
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


// pone valores en el cuadro abierto (también en pestañas ocultas) y acepta
async function setDialog(w, values, submit = true) {
  await w.waitForSelector('.modal', { timeout: 5000 }); await wait(200); // el cuadro pone el foco en su primer campo justo después de abrirse
  await w.evaluate((vals) => {
    const m = [...document.querySelectorAll('.modal')].pop();
    for (const [k, v] of Object.entries(vals)) { const el = m.querySelector(`[name="${k}"]`); if (!el) throw new Error(`sin campo ${k}`); if (el.type === 'checkbox') el.checked = !!v; else el.value = String(v); el.dispatchEvent(new Event('change', { bubbles: true })); el.dispatchEvent(new Event('input', { bubbles: true })); }
  }, values);
  if (submit) { await w.click('.modal .btn.primary'); await wait(300); }
}
const set = (w, cells) => w.evaluate((cs) => { const { wb } = window.__calcula; wb.action('datos', () => cs.forEach(([r, c, v]) => wb.setInput(r, c, String(v))), { batch: true }); window.__calcula.refresh(); }, cells);
const val = (w, r, c) => w.evaluate(([a, b]) => window.__calcula.wb.value(a, b), [r, c]);
const raw = (w, r, c) => w.evaluate(([a, b]) => window.__calcula.wb.raw(a, b), [r, c]);
const style = (w, r, c) => w.evaluate(([a, b]) => window.__calcula.wb.sheet.style(a, b), [r, c]);
const selR = (w, r1, c1, r2 = r1, c2 = c1) => w.evaluate(([a, b, c, d]) => { const { grid } = window.__calcula; grid.select(a, b); if (c !== a || d !== b) grid.select(c, d, true); }, [r1, c1, r2, c2]);
const cmd = (w, c) => w.evaluate((x) => window.__calcula.onCommand(x), c);

const near = (a, b, eps = 1e-6) => assert.ok(Math.abs(a - b) < eps, `${a} ≈ ${b}`);
const col = (w, c, r1, r2) => w.evaluate(([cc, a, b]) => { const o = []; for (let r = a; r <= b; r++) o.push(window.__calcula.wb.value(r, cc)); return o; }, [c, r1, r2]);
const opt = (w, i = 0) => w.evaluate((k) => { const { wb, chartOption } = window.__calcula; const o = chartOption(wb.sheet.charts[k]); return JSON.parse(JSON.stringify(o, (key, v) => (typeof v === 'function' ? 'fn' : v))); }, i);
const chart = (w, i = 0) => w.evaluate((k) => JSON.parse(JSON.stringify(window.__calcula.wb.sheet.charts[k] || null)), i);
const zipText = async (file, name) => { const z = await JSZip.loadAsync(fs.readFileSync(file)); return z.file(name) ? z.file(name).async('string') : null; };
const fx = (w, r, c, f) => w.evaluate(([a, b, x]) => { const { wb } = window.__calcula; wb.action('f', () => wb.setInput(a, b, x)); return wb.value(a, b); }, [r, c, f]);
const closeModal = (w) => w.evaluate(() => { [...document.querySelectorAll('.modal-back')].forEach((m) => m.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))); document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })); });

try {
  const w = await openApp('calcula');
  await w.evaluate(() => window.__shell.newDoc('blank')); await wait(300);

  if (!only || only === '1') {
    // ---- funciones nuevas
    const rows = [['Nombre completo', 'Correo', 'Ventas', 'Zona'], ['ana lópez', 'ana@x.mx', 10, 'Norte'], ['Bruno Díaz', 'bruno@x.mx', 5, 'Sur'], ['Carla Ruiz', 'carla@x.mx', 7, 'Norte'], ['Diego Mora', 'diego@x.mx', 3, 'Sur']];
    await set(w, rows.flatMap((row, r) => row.map((v, c) => [r, c, v])));
    assert.equal(await fx(w, 10, 0, '=DIVIDIRTEXTO("a-b-c","-")'), 'a');
    assert.equal(await val(w, 10, 2), 'c');
    assert.equal(await fx(w, 11, 0, '=REGEXPRUEBA(B2,"@x\\.mx$")'), true);
    assert.equal(await fx(w, 12, 0, '=REGEXEXTRAE("pedido 4521","\\d+")'), '4521');
    assert.equal(await fx(w, 13, 0, '=REGEXREEMPLAZAR("a1b2","\\d","#")'), 'a#b#');
    assert.equal(await fx(w, 14, 0, '=PORCENTAJEDE(C2,C2:C5)'), 0.4);
    assert.equal(await fx(w, 15, 0, '=SUMA(INDIRECTO("C2:C5"))'), 25);
    assert.equal(await fx(w, 16, 0, '=COINCIDIRX("Sur",D2:D5)'), 2);
    await fx(w, 17, 0, '=AGRUPARPOR(D2:D5,C2:C5,SUMA)');
    assert.deepEqual(await col(w, 0, 17, 19), ['Norte', 'Sur', 'Total']); assert.deepEqual(await col(w, 1, 17, 19), [17, 8, 25]);
    assert.equal(await fx(w, 21, 0, '=JERARQUIA.EQV(7,C2:C5)'), 2);
    assert.equal(await fx(w, 22, 0, '=CONCAT(D2:D3,"!")'), 'NorteSur!');
    near(await fx(w, 23, 0, '=PRONOSTICO.ETS(7,{2;4;6;8;10;12},{1;2;3;4;5;6})'), 14, 0.5);
    assert.equal(await w.evaluate(() => window.__calcula.wb.editText(23, 0)), EN ? '=FORECAST.ETS(7,{2;4;6;8;10;12},{1;2;3;4;5;6})' : '=PRONOSTICO.ETS(7,{2;4;6;8;10;12},{1;2;3;4;5;6})');
    log('Funciones nuevas: DIVIDIRTEXTO, REGEX…, PORCENTAJEDE, INDIRECTO, COINCIDIRX, AGRUPARPOR, JERARQUIA, CONCAT, PRONOSTICO.ETS');
    await w.evaluate(() => { const { wb } = window.__calcula; wb.action('x', () => { for (let r = 10; r < 25; r++) for (let c = 0; c < 4; c++) wb.setRaw(r, c, null); }); });

    // ---- Relleno rápido
    await set(w, [[1, 4, 'Ana'], [2, 4, 'Bruno']]);
    await selR(w, 3, 4); await w.evaluate(() => window.__calcula.grid.canvas.focus()); await w.keyboard.press('Control+e'); await wait(300);
    assert.deepEqual(await col(w, 4, 1, 4), ['Ana', 'Bruno', 'Carla', 'Diego']);
    await set(w, [[1, 5, 'ANA']]); await selR(w, 2, 5); await cmd(w, 'flashFill');
    assert.deepEqual(await col(w, 5, 1, 4), ['ANA', 'BRUNO', 'CARLA', 'DIEGO']);
    await set(w, [[1, 6, 'López, Ana']]); await selR(w, 2, 6); await cmd(w, 'flashFill');
    assert.deepEqual(await col(w, 6, 1, 4), ['López, Ana', 'Díaz, Bruno', 'Ruiz, Carla', 'Mora, Diego']);
    log('Relleno rápido (Ctrl+E): nombre, mayúsculas y «Apellido, Nombre»');

    // ---- Copiar formato
    await w.evaluate(() => { const { wb } = window.__calcula; wb.action('f', () => { wb.setStyle(0, 0, { b: true, bg: '#FFEB9C' }); wb.setStyle(0, 1, { i: true }); }); });
    await selR(w, 0, 0, 0, 1); await cmd(w, 'formatPainter');
    await w.evaluate(() => { const { grid } = window.__calcula; grid.select(6, 0); grid.onSelectEnd(); });
    assert.deepEqual([await style(w, 6, 0), await style(w, 6, 1)], [{ b: true, bg: '#FFEB9C' }, { i: true }]);
    assert.equal(await w.evaluate(() => window.__calcula.grid.painter), false);
    log('Copiar formato');

    // ---- selección múltiple + Ir a Especial
    await w.evaluate(() => { const { wb } = window.__calcula; wb.action('f', () => wb.setInput(7, 2, '=SUMA(C2:C5)')); });
    await selR(w, 0, 0); await w.evaluate(() => window.__calcula.X1.goToSpecial('formulas'));
    let areas = await w.evaluate(() => window.__calcula.grid.allRanges());
    assert.deepEqual(areas, [{ r1: 7, c1: 2, r2: 7, c2: 2 }]);
    await w.evaluate(() => { window.__calcula.X1._types?.(); });
    await w.evaluate(() => window.__calcula.X1.goToSpecial('constants'));
    areas = await w.evaluate(() => window.__calcula.grid.allRanges());
    assert.ok(areas.length >= 2, JSON.stringify(areas));
    await cmd(w, 'bold');
    assert.equal((await style(w, 1, 2))?.b, true);
    assert.ok(!(await style(w, 7, 2))?.b, 'la fórmula no se toca');
    log('Ir a Especial (fórmulas, constantes) y formato aplicado a una selección de varias áreas');

    // ---- ocultar columnas y filas
    await selR(w, 0, 1); await w.evaluate(() => window.__calcula.X1.hideCols(true));
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.cw(1)), 0);
    await selR(w, 0, 0, 0, 2); await w.evaluate(() => window.__calcula.X1.hideCols(false));
    assert.ok(await w.evaluate(() => window.__calcula.wb.sheet.cw(1)) > 0);
    log('Ocultar y mostrar columnas');

    // ---- contabilidad
    await set(w, [[30, 0, 1234.5]]); await selR(w, 30, 0); await cmd(w, 'accounting');
    assert.equal((await w.evaluate(() => window.__calcula.wb.display(30, 0))).lead, ' $');
    log('Formato de contabilidad ($ a la izquierda y número a la derecha)');

    // ---- cálculo manual
    await set(w, [[40, 0, 2], [40, 1, '=A41*10']]);
    await cmd(w, 'calcManual');
    assert.equal(await val(w, 40, 1), 20);
    await set(w, [[40, 0, 5]]);
    assert.equal(await val(w, 40, 1), 20, 'en manual no cambia');
    await w.keyboard.press('F9'); await wait(100);
    assert.equal(await val(w, 40, 1), 50);
    await cmd(w, 'calcAuto');
    log('Cálculo manual y F9');

    // ---- Evaluar fórmula
    await selR(w, 40, 1); await startDialog(w, 'evalFormula'); await w.waitForSelector('.x1-eval');
    const ev = async () => w.evaluate(() => document.querySelector('.x1-eval').textContent);
    assert.equal(await ev(), '=A41*10');
    await w.click('.modal .x1-row .btn.primary'); assert.equal(await ev(), '=5*10');
    await w.click('.modal .x1-row .btn.primary'); assert.equal(await ev(), '=50');
    await closeModal(w); await wait(200);
    log('Evaluar fórmula paso a paso');

    // ---- Argumentos de función
    await selR(w, 42, 0); await w.evaluate(() => { setTimeout(() => window.__calcula.X1.functionArgs('SUM')); }); await w.waitForSelector('.x1-args input');
    await w.fill('.x1-args input >> nth=0', 'C2:C5'); await wait(100);
    assert.match(await w.evaluate(() => document.querySelector('.x1-result').textContent), /25/);
    await w.click('.modal .btn.primary'); await wait(200);
    assert.equal(await raw(w, 42, 0), '=SUM(C2:C5)');
    log('Argumentos de función');

    // ---- Ventana Inspección y comprobación de errores
    await selR(w, 42, 0); await w.evaluate(() => window.__calcula.X1.addWatch());
    assert.match(await w.evaluate(() => document.querySelector('.x1-panel').textContent), /A43.*25/);
    await set(w, [[44, 0, '=1/0'], [45, 0, "'12"]]);
    await w.evaluate(() => { setTimeout(() => window.__calcula.onCommand('errorCheck')); }); await w.waitForSelector('.x1-errcheck');
    assert.match(await w.evaluate(() => document.querySelector('.x1-errcheck').textContent), /DIV\/0/);
    await closeModal(w); await wait(200);
    await selR(w, 45, 0); await w.evaluate(() => window.__calcula.X1.convertToNumber());
    assert.equal(await raw(w, 45, 0), 12);
    await w.evaluate(() => window.__calcula.X1.watchWindow());
    log('Ventana Inspección, Comprobación de errores y Convertir en número');

    // ---- buscar todos
    await w.evaluate(() => { setTimeout(() => window.__calcula.X1.findDialog(false)); }); await w.waitForSelector('.x1-find');
    await w.fill('.x1-find [name=q]', 'norte'); await w.click(`.x1-find button:has-text("${EN ? 'Find All' : 'Buscar todos'}")`); await wait(200);
    assert.equal(await w.evaluate(() => document.querySelectorAll('.x1-finditem').length), 2);
    await closeModal(w); await wait(200);
    log('Buscar todos');

    // ---- vista: cuadrícula, encabezados, saltos de página; se guardan en .xlsx
    await cmd(w, 'viewGrid'); await cmd(w, 'viewHeadings');
    await selR(w, 20, 0); await cmd(w, 'insertPageBreak'); await cmd(w, 'viewPageBreak');
    await w.screenshot({ path: path.join(out, 'vista-saltos.png') });
    await selR(w, 0, 3); await w.evaluate(() => window.__calcula.X1.hideCols(true));
    await w.evaluate(() => { window.__shell.doc.name = 'parte1.xlsx'; }); await w.evaluate(() => window.__shell.saveAsFormat('xlsx', 'xlsx'));
    const sx = await zipText(path.join(out, 'parte1.xlsx'), 'xl/worksheets/sheet1.xml');
    assert.match(sx, /showGridLines="0"/); assert.match(sx, /showRowColHeaders="0"/); assert.match(sx, /<rowBreaks[^>]*><brk id="20"/); assert.match(sx, /<col min="4" max="4"[^>]*hidden="1"/);
    await reopen(w, path.join(out, 'parte1.xlsx')); await wait(500);
    const x3 = await w.evaluate(() => window.__calcula.wb.sheet.x3);
    assert.equal(x3.view.grid, false); assert.equal(x3.view.headings, false); assert.deepEqual(x3.breaks.rows, [20]); assert.deepEqual(x3.hiddenCols, [3]);
    await fx(w, 50, 0, '=AGRUPARPOR(D2:D5,C2:C5,SUMA)'); assert.equal(await raw(w, 50, 0), '=GROUPBY(D2:D5,C2:C5,SUM)'); assert.equal(await w.evaluate(() => window.__calcula.wb.editText(50, 0)), EN ? '=GROUPBY(D2:D5,C2:C5,SUM)' : '=AGRUPARPOR(D2:D5,C2:C5,SUMA)');
    await cmd(w, 'viewNormal'); await cmd(w, 'viewGrid'); await cmd(w, 'viewHeadings');
    log('Vista: cuadrícula, encabezados y vista previa de saltos de página');
  }

  if (!only || only === '2') {
    await w.evaluate(() => window.__shell.newDoc('blank')); await wait(400);
    const PNG = await w.evaluate(() => { const c = document.createElement('canvas'); c.width = 40; c.height = 30; const x = c.getContext('2d'); x.fillStyle = '#d33'; x.fillRect(0, 0, 40, 30); return c.toDataURL('image/png'); });
    // --- formas, cuadro de texto, WordArt, imagen e icono
    await selR(w, 1, 5);
    await w.evaluate(() => window.__calcula.X2.insertShape('rightArrow'));
    await w.evaluate(() => { const { X2 } = window.__calcula; X2.insertShape('textbox'); });
    await wait(200); await w.evaluate(() => document.activeElement?.blur?.());
    await w.evaluate(() => window.__calcula.X2.insertWordArt()); await wait(200); await w.evaluate(() => document.activeElement?.blur?.());
    await w.evaluate((src) => window.__calcula.X2.addImage(src, 'cuadro rojo'), PNG); await wait(400);
    let shapes = await w.evaluate(() => window.__calcula.wb.sheet.x3.shapes.map((o) => ({ kind: o.kind, shape: o.shape, text: o.text, alt: o.alt, w: o.w })));
    assert.deepEqual(shapes.map((o) => o.kind), ['shape', 'text', 'text', 'image']);
    assert.equal(shapes[0].shape, 'rightArrow'); assert.equal(shapes[3].alt, 'cuadro rojo'); assert.equal(shapes[3].w, 40);
    assert.equal(await w.locator('.x2-shape').count(), 4);
    // mover con el teclado y deshacer
    const x0 = await w.evaluate(() => window.__calcula.wb.sheet.x3.shapes[0].x);
    await w.locator('.x2-shape').first().focus(); await w.keyboard.press('Shift+ArrowRight'); await wait(100);
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.x3.shapes[0].x), x0 + 10);
    await cmd(w, 'undo'); await wait(100);
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.x3.shapes[0].x), x0);
    assert.equal(await w.locator('.x2-shape').count(), 4);
    log('Formas, cuadro de texto, WordArt e imagen sobre la hoja (mover y deshacer)');

    // --- casillas de verificación
    await set(w, [[0, 0, 'Hecho'], [0, 1, 'Tarea'], [1, 1, 'Comprar'], [2, 1, 'Pagar'], [3, 1, 'Llamar'], [5, 0, '=CONTAR.SI(A2:A4,VERDADERO)']]);
    await selR(w, 1, 0, 3, 0); await cmd(w, 'insertCheckbox');
    assert.equal((await style(w, 1, 0)).chk, true); assert.equal(await val(w, 1, 0), false);
    await selR(w, 2, 0); await w.evaluate(() => window.__calcula.grid.canvas.focus()); await w.keyboard.press('Space'); await wait(100);
    assert.equal(await val(w, 2, 0), true); assert.equal(await val(w, 5, 0), 1);
    log('Casillas de verificación (barra espaciadora) que cuentan en fórmulas');

    // --- gráficos nuevos
    await set(w, [[10, 0, 'Mes'], [10, 1, 'Cambio'], [11, 0, 'Inicio'], [11, 1, 100], [12, 0, 'Ventas'], [12, 1, 40], [13, 0, 'Gastos'], [13, 1, -25], [14, 0, 'Otros'], [14, 1, 10]]);
    await selR(w, 10, 0, 14, 1);
    for (const tp of ['waterfall', 'pareto', 'funnel', 'treemap', 'histogram', 'boxplot']) await w.evaluate((x) => window.__calcula.onCommand('insertChart', x), tp);
    await wait(300);
    const types = await w.evaluate(() => window.__calcula.wb.sheet.charts.map((c) => c.type));
    assert.ok(['waterfall', 'pareto', 'funnel', 'treemap', 'histogram', 'boxplot'].every((t) => types.includes(t)), types.join());
    const oW = await opt(w, types.indexOf('waterfall'));
    assert.deepEqual(oW.series[0].data, [0, 100, 115, 115, 0]); // base invisible: 0, 100, 140-25, 115 y total desde 0
    assert.equal(oW.xAxis.data.at(-1), EN ? 'Total' : 'Total');
    const oP = await opt(w, types.indexOf('pareto'));
    assert.deepEqual(oP.series[1].data.at(-1), 100);
    const oB = await opt(w, types.indexOf('boxplot'));
    assert.equal(oB.series[0].type, 'boxplot');
    const oT = await opt(w, types.indexOf('treemap')); assert.equal(oT.series[0].type, 'treemap');
    await w.evaluate(() => { const { wb, act } = window.__calcula; act('quitar', () => { wb.sheet.charts = wb.sheet.charts.filter((c) => c.type === 'waterfall' || c.type === 'funnel'); }, { hf: false }); window.__calcula.mountCharts(); });
    log('Gráficos de cascada, Pareto, embudo, rectángulos, histograma y cajas');

    // --- configurar página y encabezado/pie
    await startDialog(w, 'pageSetup');
    await setDialog(w, { paper: 'a4', orientation: 'landscape', footerC: `${EN ? 'Page' : 'Página'} {pagina} ${EN ? 'of' : 'de'} {paginas}`, headerL: '{hoja}', titleRows: '1:1', printHeadings: true, mt: '2', centerH: true });
    const ps = await w.evaluate(() => window.__calcula.wb.sheet.pageSetup);
    assert.equal(ps.paper, 'a4'); assert.equal(ps.orientation, 'landscape'); assert.equal(ps.titleRows, '1:1'); assert.equal(ps.printHeadings, true); assert.ok(Math.abs(ps.margins.t - 2 / 2.54) < 1e-6); assert.equal(ps.footer.c.includes('{pagina}'), true);
    // filas suficientes para varias páginas
    await w.evaluate(() => { const { wb } = window.__calcula; wb.action('muchos', () => { for (let r = 20; r < 140; r++) wb.setRaw(r, 0, r); }, { batch: true }); });
    const info = await w.evaluate(() => { const i = window.__calcula.buildPrint(); const pg = [...document.querySelectorAll('#printRoot .ppage')]; return { n: pg.length, foot: pg[1]?.querySelector('.ph-bot')?.textContent, head: pg[0]?.querySelector('.ph-top')?.textContent, firstRow2: pg[1]?.querySelector('tr:nth-of-type(2) td.phead')?.textContent, w: i.pw, h: i.ph, css: document.querySelector('#pagestyle').textContent }; });
    assert.ok(info.n >= 2, `páginas: ${info.n}`); assert.ok(info.foot.includes(`2 ${EN ? 'of' : 'de'} ${info.n}`), info.foot); assert.ok(info.head.includes('Hoja1') || info.head.includes('Sheet1'), info.head);
    assert.equal(info.firstRow2, '1', 'la fila 1 se repite arriba de cada página'); assert.ok(Math.abs(info.w - 11.69) < 0.01 && Math.abs(info.h - 8.27) < 0.01); assert.ok(info.css.includes('11.69in 8.27in'));
    await w.evaluate(() => document.querySelector('#printRoot').replaceChildren());
    const pdfB64 = await w.evaluate(async () => { const b = await window.__shell.withPrintLayout(() => window.oficina.pdfBytes(window.__shell.adapter.pdfOptions())); let s = ''; const u = new Uint8Array(b); for (let i = 0; i < u.length; i += 8192) s += String.fromCharCode(...u.subarray(i, i + 8192)); return btoa(s); });
    fs.writeFileSync(path.join(out, 'paginas.pdf'), Buffer.from(pdfB64, 'base64'));
    const pdfInfo = JSON.parse(py(`import pypdf,json;r=pypdf.PdfReader('${path.join(out, 'paginas.pdf')}');b=r.pages[0].mediabox;print(json.dumps([len(r.pages),float(b.width),float(b.height),r.pages[1].extract_text()]))`));
    assert.equal(pdfInfo[0], info.n); assert.ok(Math.abs(pdfInfo[1] - 841.9) < 2 && Math.abs(pdfInfo[2] - 595.3) < 2, `${pdfInfo[1]}×${pdfInfo[2]}`);
    assert.ok(pdfInfo[3].includes(`2 ${EN ? 'of' : 'de'} ${info.n}`), pdfInfo[3].slice(0, 200));
    log(`Configurar página (A4 horizontal, márgenes, títulos, encabezado y pie) e impresión en ${info.n} páginas`);

    // --- vista Diseño de página
    await cmd(w, 'viewPageLayout'); await wait(400);
    assert.ok(await w.locator('.x2-layout .ppage').count() >= 2);
    await set(w, [[20, 1, 'nuevo']]); await wait(500);
    assert.ok(await w.evaluate(() => document.querySelector('.x2-layout').textContent.includes('nuevo')));
    await cmd(w, 'viewNormal'); await wait(200);
    assert.equal(await w.locator('.x2-layout').count(), 0);
    log('Vista Diseño de página que se actualiza al escribir');

    // --- fondo
    await w.evaluate((src) => window.__calcula.X2.setBackground(false, src), PNG);
    assert.ok((await w.evaluate(() => window.__calcula.wb.sheet.x3.background)).startsWith('data:image/png'));

    // --- Revisar: comentarios con respuestas, notas, accesibilidad, estadísticas, sinónimos y ortografía
    await selR(w, 1, 1);
    await w.evaluate(() => window.__calcula.RV.newComment('¿Ya se compró?'));
    const cid = await w.evaluate(() => window.__calcula.wb.sheet.x3.comments[0].id);
    await w.evaluate((id) => window.__calcula.RV.reply(id, 'Sí, ayer'), cid);
    await w.evaluate((id) => window.__calcula.RV.resolve(id), cid);
    const cm = await w.evaluate(() => window.__calcula.wb.sheet.x3.comments[0]);
    assert.equal(cm.text, '¿Ya se compró?'); assert.equal(cm.replies[0].text, 'Sí, ayer'); assert.equal(cm.resolved, true); assert.equal(cm.r, 1);
    assert.equal(await w.locator('.x3-cm').count(), 1);
    await cmd(w, 'showComments');
    await w.evaluate(() => { const { wb, act } = window.__calcula; act('n', () => { wb.sheet.notes.set('3,1', 'Nota de prueba'); }, { hf: false }); });
    await cmd(w, 'showNotes'); assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.x3.view.notes), true); await cmd(w, 'showNotes');
    // insertar una fila arriba mueve el comentario
    await selR(w, 0, 0); await cmd(w, 'insertRowAbove');
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.x3.comments[0].r), 2); await cmd(w, 'undo');
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.x3.comments[0].r), 1);
    const issues = await w.evaluate(() => window.__calcula.RV.checkAccessibility().map((x) => x.msg));
    assert.ok(issues.includes('Falta texto alternativo'), issues.join()); // el WordArt no, pero los gráficos sin título sí
    const st = await w.evaluate(() => window.__calcula.RV.workbookStats()); await closeModal(w);
    assert.equal(st['Comentarios'][1], 1); assert.equal(st['Imágenes, formas y cuadros de texto'][0], 4);
    const syn = await w.evaluate(async () => { const p = window.__calcula.RV.thesaurus('casa'); await new Promise((r) => setTimeout(r, 600)); const n = document.querySelectorAll('.modal .th-w').length; document.querySelector('.modal .btn')?.click(); await p; return n; });
    assert.ok(syn > 3, `sinónimos: ${syn}`);
    await set(w, [[30, 2, 'Reunion con el diretor']]);
    await selR(w, 30, 2);
    const sp = await w.evaluate(async () => {
      const p = window.__calcula.RV.spelling(); await new Promise((r) => setTimeout(r, 300));
      const first = document.querySelector('.modal .rv-ctx mark')?.textContent;
      document.querySelector('.modal .rv-word').value = 'Reunión'; [...document.querySelectorAll('.modal .rv-act')].find((b) => b.dataset.k === 'change').click();
      await new Promise((r) => setTimeout(r, 200));
      const second = document.querySelector('.modal .rv-ctx mark')?.textContent;
      document.querySelector('.modal .rv-word').value = 'director'; [...document.querySelectorAll('.modal .rv-act')].find((b) => b.dataset.k === 'change').click();
      await new Promise((r) => setTimeout(r, 200));
      if (document.querySelector('.modal')) [...document.querySelectorAll('.modal .btn')].pop().click();
      await p; return { first, second };
    });
    const fixed = await val(w, 30, 2);
    assert.equal(fixed, 'Reunión con el director', `${JSON.stringify(sp)} → ${fixed}`); assert.equal(sp.second, 'diretor');
    log(`Revisar: comentarios con respuestas, notas visibles, accesibilidad, estadísticas, sinónimos y ortografía (${sp.first}, ${sp.second})`);

    // --- guardar como .xlsx: dibujos de verdad + reabrir
    await w.evaluate(() => { window.__shell.doc.name = 'parte2.xlsx'; }); await w.evaluate(() => window.__shell.saveAsFormat('xlsx', 'xlsx'));
    const f2 = path.join(out, 'parte2.xlsx');
    const z = await JSZip.loadAsync(fs.readFileSync(f2));
    const dfiles = Object.keys(z.files).filter((f) => /^xl\/drawings\/drawing\d+\.xml$/.test(f));
    const dx = (await Promise.all(dfiles.map((f) => z.file(f).async('string')))).join('');
    assert.ok(dx.includes('prst="rightArrow"') && dx.includes('txBox="1"') && dx.includes('<xdr:pic>') && dx.includes('descr="cuadro rojo"'), 'dibujos en el .xlsx');
    assert.ok(Object.keys(z.files).some((f) => /^xl\/media\/calcula\d+\.png$/.test(f)));
    assert.ok((await z.file('[Content_Types].xml').async('string')).includes('Extension="png"'));
    const sh1 = await z.file('xl/worksheets/sheet1.xml').async('string');
    assert.ok(/<pageSetup[^>]*paperSize="9"/.test(sh1) && /orientation="landscape"/.test(sh1), 'A4 horizontal');
    assert.ok(/<oddFooter>[^<]*&amp;P[^<]*&amp;N/.test(sh1), 'pie con &P y &N');
    // LibreOffice lo abre y ve las formas
    if (hasSoffice) {
      execFileSync('soffice', ['--headless', '--convert-to', 'ods', '--outdir', out, f2], { stdio: 'ignore', timeout: 120000 });
      const zo = await JSZip.loadAsync(fs.readFileSync(path.join(out, 'parte2.ods')));
      const co = await zo.file('content.xml').async('string');
      assert.ok(co.includes('draw:custom-shape') || co.includes('draw:frame'), 'LibreOffice ve las formas');
    }
    await reopen(w, f2); await wait(600);
    shapes = await w.evaluate(() => window.__calcula.wb.sheet.x3.shapes.map((o) => ({ kind: o.kind, src: !!o.src, wordart: !!o.wordart })));
    assert.equal(shapes.length, 4); assert.ok(shapes[3].src, 'la imagen recupera sus bytes'); assert.ok(shapes[2].wordart);
    assert.equal((await style(w, 2, 0)).chk, true); assert.equal(await val(w, 2, 0), true);
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.x3.comments[0].replies.length), 1);
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.notes.get('1,1') || null), null, 'el comentario no se duplica como nota');
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.pageSetup.paper), 'a4');
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.pageSetup.footer.c), `${EN ? 'Page' : 'Página'} {pagina} ${EN ? 'of' : 'de'} {paginas}`);
    // y un .xlsx sin datos de Calcula (como uno de Excel) también trae las formas
    shapes = await w.evaluate(async (f) => { const { wb, X2 } = window.__calcula; const d = await window.oficina.readPath(f); wb.sheet.x3.shapes = []; await X2.readXlsxShapes(d.bytes, wb); return wb.sheet.x3.shapes.map((o) => ({ kind: o.kind, shape: o.shape, text: o.text, src: !!o.src })); }, f2);
    assert.equal(shapes.length, 4, JSON.stringify(shapes)); assert.equal(shapes[0].shape, 'rightArrow'); assert.ok(shapes[3].src);
    log('Formas, imágenes, casillas, comentarios y configuración de página en .xlsx (Excel y LibreOffice)');
  }

  if (!only || only === '3') {
    await w.evaluate(() => window.__shell.newDoc('blank')); await wait(400);
    const rows = [['Fecha', 'Región', 'Producto', 'Ventas']];
    const reg = ['Norte', 'Sur', 'Centro'], prod = ['Café', 'Té'];
    for (let i = 0; i < 24; i++) rows.push([`${String((i % 28) + 1).padStart(2, '0')}/${String((i % 12) + 1).padStart(2, '0')}/${2024 + Math.floor(i / 12)}`, reg[i % 3], prod[i % 2], 100 + i * 10]);
    await set(w, rows.flatMap((row, r) => row.map((v, c) => [r, c, v])));
    assert.ok(typeof (await val(w, 1, 0)) === 'number', 'fecha');
    // --- tabla con Ctrl+T y pestaña Diseño de tabla
    await selR(w, 0, 0); await w.evaluate(() => window.__calcula.grid.canvas.focus()); await w.keyboard.press('Control+t'); await wait(200);
    let tb = await w.evaluate(() => window.__calcula.wb.sheet.x3.tables[0]);
    assert.equal(tb.name, 'Tabla_1'); assert.deepEqual([tb.r1, tb.c1, tb.r2, tb.c2], [0, 0, 24, 3]); assert.equal(tb.header, true);
    assert.equal(await w.evaluate(() => !document.querySelector('#rtab-tableDesign').hidden), true, `pestaña Diseño de tabla visible ${await w.evaluate(() => JSON.stringify({ cur: !!window.__calcula.XD.currentTable(), sel: window.__calcula.grid.sel, vis: [...window.__shell.ribbon.visibleContextual], n: document.querySelectorAll('#rtab-tableDesign').length }))}`);
    assert.equal((await style(w, 0, 0)).color, '#FFFFFF');
    assert.ok(typeof (await fx(w, 0, 8, '=CONTARA(Tabla_1)')) === 'number');
    await cmd(w, 'tbl_total'); await wait(200);
    tb = await w.evaluate(() => window.__calcula.wb.sheet.x3.tables[0]);
    assert.equal(tb.r2, 25); assert.equal(await raw(w, 25, 3), '=SUBTOTAL(109,D2:D25)'); assert.equal(await val(w, 25, 3), 24 * 100 + 10 * 276);
    await cmd(w, 'tbl_banded'); assert.equal((await style(w, 2, 1)).bg, undefined);
    await cmd(w, 'tbl_firstCol'); assert.equal((await style(w, 5, 0)).b, true);
    assert.equal(await w.evaluate(() => window.__calcula.XD.renameTable('Ventas2024')), null);
    await w.evaluate(() => window.__calcula.XD.renameTable('Ventas_2024'));
    await fx(w, 0, 9, '=SUMA(Ventas_2024)');
    assert.ok(typeof (await val(w, 0, 9)) === 'number');
    await cmd(w, 'tbl_total'); assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.x3.tables[0].r2), 24); assert.equal(await raw(w, 25, 3), null);
    await selR(w, 30, 8); await wait(100);
    assert.equal(await w.evaluate(() => document.querySelector('#rtab-tableDesign').hidden), true);
    log('Tabla (Ctrl+T) con Diseño de tabla: fila de totales, bandas, primera columna y nombre en fórmulas');

    // --- Análisis rápido
    await selR(w, 0, 2, 24, 3);
    await w.evaluate(() => window.__calcula.grid.canvas.focus()); await w.keyboard.press('Control+q'); await wait(200);
    assert.equal(await w.locator('.x3-qa').count(), 1);
    await w.click('.x3-qa .x3-qbtn:first-child'); await wait(100);
    const cf = await w.evaluate(() => window.__calcula.wb.sheet.cf.map((r) => [r.type, r.range]));
    assert.deepEqual(cf.at(-1), ['bar', 'D2:D25']);
    await w.evaluate(() => window.__calcula.XD.quickAnalysis('totals')); await w.click('.x3-qa .x3-qbtn:first-child'); await wait(100);
    assert.equal(await raw(w, 25, 3), '=SUM(D2:D25)'); await cmd(w, 'undo');
    await w.evaluate(() => window.__calcula.XD.quickAnalysis('charts')); await w.click('.x3-qa .x3-qbtn:first-child'); await wait(200);
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.charts.at(-1).type), 'column');
    await w.keyboard.press('Escape');
    log('Análisis rápido (Ctrl+Q): barras de datos, totales y gráfico');

    // --- escala de tiempo
    await selR(w, 3, 1);
    const tl = await w.evaluate(() => window.__calcula.XD.insertTimeline(0));
    assert.equal(tl.level, 'month'); await wait(200);
    assert.ok(await w.locator('.x3-timeline .x3-tlp').count() >= 12, await w.evaluate(() => JSON.stringify({ n: document.querySelectorAll('.x3-timeline').length, tl: window.__calcula.wb.sheet.x3.timelines, f: window.__calcula.wb.sheet.filter?.range, v: window.__calcula.wb.value(1, 0), fmt: window.__calcula.wb.sheet.style(1, 0) })));
    await w.evaluate((id) => window.__calcula.XD.setTimeline(id, null, null, 'year'), tl.id);
    assert.equal(await w.locator('.x3-timeline .x3-tlp').count(), 2);
    await w.click('.x3-timeline .x3-tlp[data-k="2025"]'); await wait(200);
    const hid = await w.evaluate(() => [...window.__calcula.wb.sheet.hiddenRows].sort((a, b) => a - b));
    assert.equal(hid.length, 12); assert.equal(hid[0], 1); assert.equal(hid[11], 12);
    await w.evaluate((id) => window.__calcula.XD.setTimeline(id, null), tl.id);
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.hiddenRows.size), 0);
    log('Escala de tiempo por años, trimestres y meses que filtra la tabla');

    // --- vistas personalizadas
    await w.evaluate((id) => window.__calcula.XD.setTimeline(id, '2024', '2024'), tl.id);
    await w.evaluate(() => window.__calcula.XD.saveView('Solo 2024'));
    await w.evaluate((id) => window.__calcula.XD.setTimeline(id, null), tl.id);
    await w.evaluate(() => { const { X1 } = window.__calcula; window.__calcula.grid.select(0, 2); X1.hideCols(true); });
    await w.evaluate(() => window.__calcula.XD.showView('Solo 2024'));
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.hiddenRows.size), 12);
    assert.deepEqual(await w.evaluate(() => window.__calcula.wb.sheet.x3.hiddenCols), []);
    await w.evaluate((id) => window.__calcula.XD.setTimeline(id, null), tl.id);
    log('Vistas personalizadas (filtros, columnas ocultas, impresión)');

    // --- formulario de datos
    await selR(w, 1, 0);
    const fr = await w.evaluate(() => window.__calcula.XD.dataForm([{ do: 'next' }, { set: { Ventas: '999' }, do: 'next' }, { do: 'new' }, { set: { Región: 'Oeste', Producto: 'Café', Ventas: '50' } }]));
    assert.equal(await val(w, 2, 3), 999); assert.equal(await val(w, 25, 1), 'Oeste'); assert.equal(await val(w, 25, 3), 50);
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.x3.tables[0].r2), 25, 'la tabla crece con el registro nuevo');
    log('Formulario de datos: editar, navegar y agregar registros');

    // --- tablas dinámicas recomendadas y gráfico dinámico
    await selR(w, 1, 1);
    const cands = await w.evaluate(() => window.__calcula.XD.pivotCandidates({ r1: 0, c1: 0, r2: 25, c2: 3 }).list);
    assert.ok(cands.some((c) => c.rows === 'Región' && c.value === 'Ventas' && c.agg === 'sum'), JSON.stringify(cands));
    const idx = cands.findIndex((c) => c.rows === 'Región' && c.value === 'Ventas');
    await w.evaluate((i) => window.__calcula.XD.recommendedPivots({ r1: 0, c1: 0, r2: 25, c2: 3 }, i), idx); await wait(300);
    assert.ok(await w.evaluate(() => !!window.__calcula.wb.sheet.pivot));
    const pc = await w.evaluate(() => window.__calcula.XD.pivotChart().then((c) => JSON.parse(JSON.stringify(c))));
    assert.equal(pc.pivotChart, true); assert.ok(pc.range.startsWith('A2:'), pc.range);
    const cats = await opt(w, 0); assert.ok(cats.xAxis.data.includes('Norte'), JSON.stringify(cats.xAxis.data));
    log('Tablas dinámicas recomendadas y gráfico dinámico');

    // --- hoja de previsión
    await cmd(w, 'newSheet'); await wait(200);
    const serie = [['Mes', 'Ventas']]; for (let i = 0; i < 24; i++) serie.push([`01/${String((i % 12) + 1).padStart(2, '0')}/${2023 + Math.floor(i / 12)}`, 100 + i * 5 + (i % 12 < 6 ? 20 : -20)]);
    await set(w, serie.flatMap((row, r) => row.map((v, c) => [r, c, v])));
    await selR(w, 0, 0, 24, 1);
    const fs2 = await w.evaluate(() => window.__calcula.XD.forecastSheet({ periods: 6, conf: 95, season: 0, chart: 'line' }).then((s) => s.name));
    assert.ok(/^(Previsión|Forecast)1$/.test(fs2), fs2);
    const f1 = await val(w, 25, 2), lo = await val(w, 25, 3), hi = await val(w, 25, 4);
    assert.ok(typeof f1 === 'number' && lo < f1 && f1 < hi, `${lo} < ${f1} < ${hi}`);
    assert.ok(/^=FORECAST\.ETS\(A26,/.test(await raw(w, 25, 2)), await raw(w, 25, 2));
    assert.ok((await w.evaluate(() => window.__calcula.wb.editText(25, 2))).startsWith(EN ? '=FORECAST.ETS(' : '=PRONOSTICO.ETS('));
    assert.equal(await w.evaluate(() => window.__calcula.wb.sheet.charts.length), 1);
    log(`Hoja de previsión con intervalo de confianza (${Math.round(lo)} < ${Math.round(f1)} < ${Math.round(hi)})`);

    // --- guardar y reabrir: tablas, escala de tiempo y vistas
    await w.evaluate(() => { window.__shell.doc.name = 'parte3.xlsx'; }); await w.evaluate(() => window.__shell.saveAsFormat('xlsx', 'xlsx'));
    const f3 = path.join(out, 'parte3.xlsx');
    await reopen(w, f3); await wait(600);
    const back = await w.evaluate(() => { const { wb } = window.__calcula; const s0 = wb.sheets[0]; return { tables: s0.x3?.tables?.map((x) => x.name), tl: s0.x3?.timelines?.length, views: (wb.x22?.customViews || []).map((v) => v.name), names: (wb.names || []).map((n) => n.name) }; });
    assert.deepEqual(back.tables, ['Ventas_2024']); assert.equal(back.tl, 1); assert.deepEqual(back.views, ['Solo 2024']); assert.ok(back.names.includes('Ventas_2024'));
    if (hasSoffice) execFileSync('soffice', ['--headless', '--convert-to', 'csv', '--outdir', out, f3], { stdio: 'ignore', timeout: 120000 });
    log('Tablas, escalas de tiempo y vistas se conservan al guardar en .xlsx');
  }

  await closeApp('calcula'); await wait(600);
  assert.deepEqual(pageErrors, [], `errores en las ventanas:\n${pageErrors.join('\n')}`);
  console.log('\nTodas las pruebas de Calcula como Excel pasaron.');
} catch (e) {
  console.error('✘', e);
  process.exitCode = 1;
} finally {
  await app.close();
}
