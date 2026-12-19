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
    assert.equal(await w.evaluate(() => window.__calcula.wb.editText(23, 0)), '=PRONOSTICO.ETS(7,{2;4;6;8;10;12},{1;2;3;4;5;6})'.replace(/,/g, ','));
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
    await w.fill('.x1-find [name=q]', 'norte'); await w.click('.x1-find button:has-text("Buscar todos")'); await wait(200);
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
    await fx(w, 50, 0, '=AGRUPARPOR(D2:D5,C2:C5,SUMA)'); assert.equal(await raw(w, 50, 0), '=GROUPBY(D2:D5,C2:C5,SUM)'); assert.equal(await w.evaluate(() => window.__calcula.wb.editText(50, 0)), '=AGRUPARPOR(D2:D5,C2:C5,SUMA)');
    await cmd(w, 'viewNormal'); await cmd(w, 'viewGrid'); await cmd(w, 'viewHeadings');
    log('Vista: cuadrícula, encabezados y vista previa de saltos de página');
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
