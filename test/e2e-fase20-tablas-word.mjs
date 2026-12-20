// Pruebas de la fase 20 (0.23): pestañas Diseño de tabla y Disposición de tabla de Escribiente, como en Word.
// Opciones de estilo, galería, sombreado, bordes con pluma, Copiar borde, Dibujar tabla, Borrador, tamaños, alineación, dirección, márgenes.
// Linux sin pantalla:  xvfb-run -a node test/e2e-fase20-tablas-word.mjs
import { _electron as electron } from 'playwright';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const out = path.join(root, 'test', 'out', 'fase20');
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
const BASE = '<table><tbody><tr><th>Producto</th><th>Cantidad</th><th>Precio</th></tr><tr><td>Peras</td><td>3</td><td>10.5</td></tr><tr><td>Manzanas</td><td>12</td><td>4</td></tr><tr><td>Uvas</td><td>7</td><td>25</td></tr></tbody></table><p>fin</p>';
// la cuadrícula de cada tabla: cada fila cubre todas las columnas exactamente una vez
const shape = (w, i = 0) => w.evaluate((k) => { const TB = window.__escribiente.TB; const tb = document.querySelectorAll('#editor table')[k]; const G = TB.grid(tb); const ok = G.m.every((r) => r.length === G.cols && r.every(Boolean)); return { ok, rows: G.rows.length, cols: G.cols, cells: G.cells.map((x) => `${x.td.textContent.trim() || '·'}${x.cs > 1 ? `/c${x.cs}` : ''}${x.rs > 1 ? `/r${x.rs}` : ''}`).join('|') }; }, i);
const cellRect = (w, r, c) => w.evaluate(([R, Cc]) => { const tb = document.querySelector('#editor table'); const G = window.__escribiente.TB.grid(tb); const b = G.m[R][Cc].td.getBoundingClientRect(); return { x: b.left + b.width / 2, y: b.top + b.height / 2, l: b.left, r: b.right }; }, [r, c]);
const caretIn = (w, r, c) => w.evaluate(([R, Cc]) => { const tb = document.querySelector('#editor table'); const G = window.__escribiente.TB.grid(tb); const td = G.m[R][Cc].td; const rg = document.createRange(); rg.selectNodeContents(td); rg.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(rg); window.__escribiente.saveSelection(); }, [r, c]);
const cmd = (w, c) => w.evaluate((x) => window.__shell.command(x), c);
const rgb = (w, sel, prop) => w.evaluate(([s, p]) => getComputedStyle(document.querySelector(s))[p], [sel, prop]);
const tdAt = (r, c) => `#editor table tr:nth-child(${r + 1}) > :nth-child(${c + 1})`;

try {
  const w = await openApp('escribiente');
  await w.evaluate(() => window.__shell.newDoc('blank')); await wait(300);
  await w.evaluate((h) => window.__escribiente.setContent(h), BASE); await wait(300);
  // 1) las dos pestañas contextuales aparecen con el cursor en la tabla y desaparecen fuera
  await caretIn(w, 1, 1); await w.evaluate(() => document.dispatchEvent(new Event('selectionchange'))); await wait(300);
  await w.evaluate(() => window.__shell.ribbon.onRender?.()); await wait(100);
  const vis = () => w.evaluate(() => ['tableDesign', 'tableLayout'].map((k) => !document.querySelector(`#rtab-${k}`).hidden));
  assert.deepEqual(await vis(), [true, true]);
  await w.evaluate(() => { const p = [...document.querySelectorAll('#editor > p')].pop(); const r = document.createRange(); r.selectNodeContents(p); getSelection().removeAllRanges(); getSelection().addRange(r); window.__escribiente.saveSelection(); window.__shell.ribbon.onRender?.(); }); await wait(200);
  assert.deepEqual(await vis(), [false, false]);
  await caretIn(w, 1, 1); await w.evaluate(() => window.__shell.ribbon.onRender?.()); await wait(200);
  await w.click('#rtab-tableDesign'); await wait(200);
  assert.equal(await w.evaluate(() => document.querySelectorAll('.rck').length), 6);
  assert.ok(await w.evaluate(() => document.querySelectorAll('.tgal .tgi').length) >= 7);
  log('Diseño de tabla y Disposición de tabla aparecen solo con el cursor en una tabla');
  // reglas como Word: regla vertical con números, marcas de columnas de la tabla que se arrastran
  assert.ok(await w.evaluate(() => document.querySelectorAll('.vruler .lab').length) >= 10, 'regla vertical con números');
  assert.ok(await w.evaluate(() => [...document.querySelectorAll('.ruler .lab')].some((l) => l.textContent === '1' && parseFloat(l.style.left) < parseFloat(document.querySelector('.ruler .indent.first').style.left))), 'números también dentro del margen izquierdo');
  assert.equal(await w.evaluate(() => document.querySelectorAll('.ruler .tcolmark').length), 4);
  const mk = await w.evaluate(() => { const b = document.querySelectorAll('.ruler .tcolmark')[1].getBoundingClientRect(); return { x: b.left + b.width / 2, y: b.top + b.height / 2, w: document.querySelector('#editor table tr > *').offsetWidth }; });
  await w.mouse.move(mk.x, mk.y); await w.mouse.down(); await w.mouse.move(mk.x + 40, mk.y, { steps: 4 }); await w.mouse.up(); await wait(150);
  const w2 = await w.evaluate(() => document.querySelector('#editor table tr > *').offsetWidth);
  assert.ok(Math.abs(w2 - mk.w - 40) < 4, `columna ${mk.w} → ${w2}`);
  assert.equal(await w.evaluate(() => getComputedStyle(document.querySelector('.scroller'), '::-webkit-scrollbar').width), '14px');
  log('Reglas como Word: regla vertical, números a ambos lados del margen y marcas de columnas de tabla arrastrables');
  // 2) galería: Tabla de cuadrícula 4 - Azul, con opciones de estilo
  await w.click('.tgal .tgi[data-tstyle="grid4-azul"]'); await wait(200);
  assert.equal(await rgb(w, tdAt(0, 0), 'backgroundColor'), 'rgb(68, 114, 196)');
  assert.equal(await rgb(w, tdAt(0, 0), 'color'), 'rgb(255, 255, 255)');
  assert.equal(await rgb(w, tdAt(1, 1), 'backgroundColor'), 'rgb(218, 227, 243)', 'primera fila de datos con banda');
  assert.equal(await rgb(w, tdAt(2, 1), 'backgroundColor'), 'rgba(0, 0, 0, 0)');
  assert.equal(await rgb(w, tdAt(1, 0), 'fontWeight'), '700', 'primera columna en negrita');
  // casillas: quitar encabezado, poner fila de totales y columnas con bandas
  await w.click('.rck[data-opt="header"]'); await wait(150);
  assert.notEqual(await rgb(w, tdAt(0, 0), 'backgroundColor'), 'rgb(68, 114, 196)');
  for (const k of ['header', 'total', 'banded', 'bandedCols']) { await w.click(`.rck[data-opt="${k}"]`); await wait(150); }
  const opts = await w.evaluate(() => document.querySelector('#editor table').dataset.topts);
  assert.equal(opts, 'header,total,firstCol,bandedCols');
  assert.equal(await rgb(w, tdAt(3, 1), 'fontWeight'), '700', 'fila de totales en negrita');
  assert.equal(await rgb(w, tdAt(3, 1), 'borderTopStyle'), 'double');
  assert.equal(await rgb(w, tdAt(1, 1), 'backgroundColor'), 'rgb(218, 227, 243)', 'columna con banda');
  assert.equal(await rgb(w, tdAt(1, 2), 'backgroundColor'), 'rgba(0, 0, 0, 0)');
  // galería completa y Borrar
  await w.click('.tgal-more'); await wait(200);
  assert.equal(await w.evaluate(() => document.querySelectorAll('.tgal-all .tgi').length), 54);
  await w.click('.tgal-all .tgi[data-tstyle="list6-verde"]'); await wait(150);
  assert.equal(await w.evaluate(() => document.querySelector('#editor table').dataset.tstyle), 'list6-verde');
  log('Galería de estilos (54 estilos) y opciones: encabezado, totales, bandas, primera columna');
  // 3) sombreado
  await caretIn(w, 2, 2); await w.evaluate(() => window.__shell.command('cellShade', '#FFC000')); await wait(100);
  assert.equal(await rgb(w, tdAt(2, 2), 'backgroundColor'), 'rgb(255, 192, 0)');
  // 4) pluma de bordes y menú Bordes
  await w.evaluate(() => { window.__escribiente.TB.applyTableStyle('plain'); }); await wait(100);
  await w.evaluate(() => { const TC = window.__escribiente.TC; TC.setPen({ style: 'double', width: 1.5, color: '#C00000' }, { paint: false }); });
  await caretIn(w, 1, 1); await w.evaluate(() => window.__escribiente.TC.applyBorder('outer')); await wait(100);
  assert.equal(await rgb(w, tdAt(1, 1), 'borderTopStyle'), 'double'); assert.equal(await rgb(w, tdAt(1, 1), 'borderTopColor'), 'rgb(192, 0, 0)');
  assert.equal(await rgb(w, tdAt(0, 1), 'borderBottomStyle'), 'double', 'la celda vecina comparte el borde');
  await w.evaluate(() => { const G = window.__escribiente.TB.grid(document.querySelector('#editor table')); G.cells.forEach((x) => x.td.classList.add('csel')); });
  await w.evaluate(() => window.__escribiente.TC.setPen({ style: 'solid', width: 0.5, color: '#000000' }, { paint: false }));
  await w.evaluate(() => window.__escribiente.TC.applyBorder('insideH')); await wait(100);
  assert.equal(await rgb(w, tdAt(1, 0), 'borderTopStyle'), 'solid'); assert.equal(await rgb(w, tdAt(1, 0), 'borderLeftStyle'), 'none');
  await w.evaluate(() => window.__escribiente.TB.clearSel());
  // Copiar borde: clic cerca del borde derecho de una celda
  await caretIn(w, 2, 0); await w.evaluate(() => window.__escribiente.TC.setPen({ style: 'dashed', width: 2.25, color: '#2E9A8C' })); await wait(100);
  assert.equal(await w.evaluate(() => window.__escribiente.TC.mode), 'paint');
  const r20 = await cellRect(w, 2, 0); await w.mouse.click(r20.r - 2, r20.y); await wait(150);
  assert.equal(await rgb(w, tdAt(2, 0), 'borderRightStyle'), 'dashed'); assert.equal(await rgb(w, tdAt(2, 1), 'borderLeftColor'), 'rgb(46, 154, 140)');
  // Muestreo de bordes toma la pluma de un borde
  await w.evaluate(() => window.__escribiente.TC.setMode('sample')); const r11 = await cellRect(w, 1, 1); await w.mouse.click(r11.l + 1, r11.y); await wait(150);
  assert.deepEqual(await w.evaluate(() => ({ ...window.__escribiente.TC.pen })), { style: 'double', width: 1.5, color: '#C00000' });
  await w.evaluate(() => window.__escribiente.TC.setMode(null));
  log('Sombreado, pluma (estilo, grosor y color), menú Bordes, Copiar borde y Muestreo de bordes');
  // 5) Disposición: insertar, eliminar celdas, combinar con el Borrador, dividir con Dibujar tabla
  await w.evaluate((h) => window.__escribiente.setContent(h), BASE); await wait(200);
  await caretIn(w, 1, 1); await cmd(w, 'rowAbove'); await cmd(w, 'colRight'); await wait(100);
  let s = await shape(w); assert.equal(s.rows, 5); assert.equal(s.cols, 4);
  await w.evaluate(() => window.__escribiente.TC.deleteCells('left', [document.querySelector('#editor table tr:nth-child(3) > :nth-child(1)')])); await wait(100);
  s = await shape(w); assert.ok(s.ok); assert.match(s.cells, /\|3\|·\|10\.5\|·\|/, s.cells);
  await w.evaluate(() => window.__escribiente.TC.deleteCells('up', [document.querySelector('#editor table tr:nth-child(4) > :nth-child(1)')])); await wait(100);
  assert.equal(await w.evaluate(() => [...document.querySelectorAll('#editor table tr')].map((r) => r.children[0].textContent).join(',')), 'Producto,,3,Uvas,');
  await w.evaluate((h) => window.__escribiente.setContent(h), BASE); await wait(200);
  await caretIn(w, 1, 0); await w.evaluate(() => window.__escribiente.TC.setMode('erase'));
  const e1 = await cellRect(w, 1, 0); await w.mouse.click(e1.r - 1, e1.y); await wait(150);
  s = await shape(w); assert.ok(s.ok); assert.match(s.cells, /Peras3\/c2/, s.cells);
  await w.evaluate(() => window.__escribiente.TC.setMode('draw'));
  const d1 = await cellRect(w, 2, 1); await w.mouse.move(d1.x, d1.y - 8); await w.mouse.down(); await w.mouse.move(d1.x, d1.y + 2, { steps: 3 }); await w.mouse.move(d1.x + 1, d1.y + 12, { steps: 3 }); await w.mouse.up(); await wait(150);
  s = await shape(w); assert.ok(s.ok); assert.equal(s.cols, 4, s.cells);
  await w.evaluate(() => window.__escribiente.TC.setMode(null));
  assert.equal(await w.evaluate(() => document.querySelectorAll('#editor .terase').length), 0);
  log('Insertar arriba/derecha, Eliminar celdas (izquierda y arriba), Borrador que combina y Dibujar tabla que divide');
  // 6) tamaño: alto y ancho en cm, Autoajustar
  await w.evaluate((h) => window.__escribiente.setContent(h), BASE); await wait(200);
  await caretIn(w, 1, 1); await w.evaluate(() => { window.__escribiente.TC.setRowHeight(1.5); window.__escribiente.TC.setColWidth(5); }); await wait(150);
  const sz = await w.evaluate(() => { const td = document.querySelector('#editor table tr:nth-child(2) > :nth-child(2)'); return [td.parentElement.offsetHeight * 2.54 / 96, td.offsetWidth * 2.54 / 96]; });
  assert.ok(Math.abs(sz[0] - 1.5) < 0.05, `alto ${sz[0]}`); assert.ok(Math.abs(sz[1] - 5) < 0.1, `ancho ${sz[1]}`);
  await w.evaluate(() => window.__escribiente.TC.autofit('window')); assert.equal(await w.evaluate(() => document.querySelector('#editor table').style.width), '100%');
  await w.evaluate(() => window.__escribiente.TC.autofit('content')); await wait(100);
  assert.notEqual(await w.evaluate(() => document.querySelector('#editor table').style.width), '100%');
  // 7) alineación, dirección del texto, márgenes de celda y repetir encabezado
  await caretIn(w, 2, 1); await w.evaluate(() => window.__escribiente.TC.cellAlign('bottom', 'right'));
  assert.equal(await rgb(w, tdAt(2, 1), 'verticalAlign'), 'bottom'); assert.equal(await rgb(w, tdAt(2, 1), 'textAlign'), 'right');
  await cmd(w, 'textDir'); assert.equal(await w.evaluate(() => document.querySelector('#editor table tr:nth-child(3) > :nth-child(2)').dataset.tdir), 'tbRl');
  await cmd(w, 'textDir'); assert.equal(await rgb(w, `${tdAt(2, 1)} > p`, 'transform') !== 'none', true);
  await w.evaluate(() => window.__escribiente.TC.setCellMargins(document.querySelector('#editor table'), { mt: 0.1, mb: 0.1, ml: 0.3, mr: 0.3, spOn: true, sp: 0.1 }));
  assert.ok(Math.abs(parseFloat(await rgb(w, tdAt(1, 1), 'paddingLeft')) - 0.3 / 2.54 * 96) < 0.6);
  assert.equal(await w.evaluate(() => document.querySelector('#editor table').style.borderCollapse), 'separate');
  await caretIn(w, 1, 0); await cmd(w, 'repeatHeader'); assert.equal(await w.evaluate(() => document.querySelectorAll('#editor table th').length), 0, 'ya estaba activado: se quita');
  await caretIn(w, 1, 0); await cmd(w, 'repeatHeader');
  assert.equal(await w.evaluate(() => [...document.querySelectorAll('#editor table tr')].map((r) => r.children[0].tagName).join()), 'TH,TH,TD,TD', 'filas 1 y 2 como encabezado');
  await cmd(w, 'tblGridlines'); assert.equal(await w.evaluate(() => document.querySelector('#editor').classList.contains('tgridlines')), true); await cmd(w, 'tblGridlines');
  log('Alto y ancho en cm, Autoajustar, alineación en 9 posiciones, dirección del texto, márgenes de celda, repetir filas de encabezado y líneas de división');
  // 8) guardar en .docx: estilo, dirección del texto, espaciado y negrita de la celda
  await caretIn(w, 2, 1); await w.evaluate(() => window.__escribiente.TB.applyTableStyle('grid4-turquesa'));
  await w.evaluate(async () => window.__shell.saveAsFormat('docx', 'Word')); await wait(800);
  const z = await JSZip.loadAsync(fs.readFileSync(path.join(out, `${UNTITLED}.docx`))); const d = await z.file('word/document.xml').async('string');
  assert.match(d, /<w:textDirection w:val="btLr"\/>/); assert.match(d, /w:fill="2E9A8C"/); assert.match(d, /<w:tblCellSpacing/); assert.match(d, /<w:tblHeader\/>/);
  await reopen(w, path.join(out, `${UNTITLED}.docx`)); await wait(600);
  assert.equal(await w.evaluate(() => document.querySelector('#editor td[data-tdir="btLr"], #editor th[data-tdir="btLr"]') != null), true);
  assert.equal(await w.evaluate(() => getComputedStyle(document.querySelector('#editor table tr > *')).backgroundColor), 'rgb(46, 154, 140)');
  log('Guardar en .docx conserva estilo, dirección del texto, espaciado entre celdas y filas de encabezado');
  await closeApp('escribiente'); await wait(600);
  assert.deepEqual(pageErrors, [], `errores en las ventanas:\n${pageErrors.join('\n')}`);
  console.log('\nTodas las pruebas de Diseño y Disposición de tabla pasaron.');
} catch (e) {
  console.error('✘', e);
  process.exitCode = 1;
} finally {
  await app.close();
}
