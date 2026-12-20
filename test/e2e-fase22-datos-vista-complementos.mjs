// Pruebas de 0.24: Obtener datos desde SQLite (parte 1), pestaña Vista de Calcula Datos como la de
// Excel (parte 2) y complementos de la suite (parte 3).
import { _electron as electron } from 'playwright';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const out = path.join(root, 'test', 'out', 'fase22');
fs.rmSync(out, { recursive: true, force: true });
fs.mkdirSync(out, { recursive: true });
const only = process.argv[2];
const EN = process.env.OFICINA_LANG === 'en';
const UNTITLED = EN ? 'Untitled' : 'Sin título';
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const log = (m) => console.log(`✔ ${m}`);
const exe = process.env.OFICINA_EXE;
const app = await electron.launch({ ...(exe ? { executablePath: exe, args: [`--user-data-dir=${path.join(out, 'perfil')}`, '--no-sandbox'] } : { args: [root, `--user-data-dir=${path.join(out, 'perfil')}`, '--no-sandbox'] }), cwd: root, env: { ...process.env, OFICINA_TEST_DIR: out, OFICINA_LANG: process.env.OFICINA_LANG || 'es' } });
const pageErrors = [];
const watch = (w) => { w.on('pageerror', (e) => pageErrors.push(`${w.url().split('/').slice(-2).join('/')}: ${e.message}`)); w.on('console', (m) => { if (m.type() === 'error' && !/favicon|Autofill|dictionary|Dictionar/i.test(m.text())) pageErrors.push(`${w.url().split('/').slice(-2).join('/')}: ${m.text()}`); }); };
app.on('window', watch); app.windows().forEach(watch);
async function waitWindow(pred, ms = 15000, not = []) {
  const t0 = Date.now();
  while (Date.now() - t0 < ms) { for (const w of app.windows()) { try { if (!not.includes(w) && pred(w.url())) return w; } catch { /* */ } } await wait(150); }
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
const closeApp = (id) => app.evaluate(({ BrowserWindow }, x) => BrowserWindow.getAllWindows().filter((w) => w.webContents.getURL().includes(`/${x}/`)).forEach((w) => w.close()), id);
const save = async (w, ext, label) => { for (const f of fs.readdirSync(out)) if (f.startsWith(UNTITLED)) fs.rmSync(path.join(out, f)); await w.evaluate(async ([e, l]) => window.__shell.saveAsFormat(e, l), [ext, label]); await wait(900); const f = path.join(out, `${UNTITLED}.${ext}`); assert.ok(fs.existsSync(f), `no se guardó ${ext}`); return f; };
const reopen = (w, p) => w.evaluate(async (f) => { const d = await window.oficina.readPath(f); await window.__shell.loadFile(d); }, p);
const C = (w, f, a) => w.evaluate(f, a);
const cmd = (w, c, a) => w.evaluate(([x, y]) => window.__calcula.onCommand(x, y), [c, a]);
const later = (w, c, a) => w.evaluate(([x, y]) => { setTimeout(() => window.__calcula.onCommand(x, y)); }, [c, a]);
const val = (w, r, c) => w.evaluate(([a, b]) => window.__calcula.wb.value(a, b), [r, c]);
const set = (w, cells) => w.evaluate((cs) => { const { wb } = window.__calcula; wb.action('datos', () => cs.forEach(([r, c, v]) => wb.setInput(r, c, String(v))), { batch: true }); window.__calcula.refresh(); }, cells);
const lastModalPrimary = (w) => w.evaluate(() => { const m = [...document.querySelectorAll('.modal')].pop(); [...m.querySelectorAll('.btn.primary')].pop().click(); });

// base de datos de ejemplo
const db = path.join(out, 'ventas.db');
execFileSync('python3', ['-c', `
import sqlite3; c = sqlite3.connect(${JSON.stringify(db)})
c.execute('create table clientes(id integer primary key, nombre text, ciudad text)')
c.execute('create table ventas(id integer primary key, cliente_id int, fecha text, importe real, foto blob)')
c.executemany('insert into clientes values(?,?,?)', [(1,'Ana','CDMX'),(2,'Luis','Monterrey'),(3,'Sofía','Guadalajara')])
c.executemany('insert into ventas values(?,?,?,?,?)', [(i, i % 3 + 1, '2026-%02d-%02d' % (i % 12 + 1, i % 27 + 1), 100.5 * i, b'\\x00\\x01') for i in range(1, 31)])
c.execute('create view resumen as select c.nombre, round(sum(v.importe), 2) total, count(*) n from ventas v join clientes c on c.id = v.cliente_id group by c.nombre')
c.commit()`]);

try {
  const w = await openApp('calcula');
  await C(w, () => window.__shell.newDoc('blank')); await wait(300);

  if (!only || only === '1') {
    // ---- navegador: tablas y vistas con su número de filas
    await C(w, (p) => { setTimeout(() => window.__calcula.Q.getData('sqlite', p)); }, db);
    await w.waitForSelector('.sq-item', { timeout: 15000 });
    const items = await C(w, () => [...document.querySelectorAll('.sq-item .sq-name')].map((x) => x.textContent));
    assert.deepEqual(items, ['clientes', 'ventas', 'resumen']);
    assert.match(await C(w, () => document.querySelector('.sq-info').textContent), /3/);
    // marcar dos tablas y cargarlas: una hoja por tabla
    await w.click('.sq-item:nth-child(2) input'); await wait(200);
    assert.match(await C(w, () => document.querySelector('.sq-info').textContent), /30/);
    await lastModalPrimary(w); await wait(900);
    const q = await C(w, () => { const { wb } = window.__calcula; return { sheets: wb.sheets.map((s) => s.name), queries: wb.queries.map((x) => [x.name, x.source.kind, x.source.table, x.lastRows]) }; });
    assert.ok(q.sheets.includes('clientes') && q.sheets.includes('ventas'));
    assert.deepEqual(q.queries.map((x) => x.slice(1)), [['sqlite', 'clientes', 3], ['sqlite', 'ventas', 30]]);
    await C(w, () => { const c = window.__calcula; c.onCommand('noop'); });
    const ventas = await C(w, () => { const { wb } = window.__calcula; const s = wb.sheets.find((x) => x.name === 'ventas'); return [wb.value(0, 0, s), wb.value(0, 3, s), wb.value(1, 3, s), wb.display(1, 2, s).text, wb.value(1, 4, s)]; });
    assert.deepEqual(ventas.slice(0, 3), ['id', 'importe', 100.5]);
    assert.match(ventas[3], /\d{2}\/\d{2}\/2026/); // las fechas ISO se cargan como fechas
    assert.match(String(ventas[4]), /BLOB 2 bytes/);
    log('SQLite: navegador con tablas y vistas, varias tablas a la vez (una hoja por tabla), fechas y BLOB');

    // ---- consulta SQL con vista previa, pasando por el editor de consultas
    await C(w, (p) => { setTimeout(() => window.__calcula.Q.getData('sqlite', p)); }, db);
    await w.waitForSelector('.sq-item');
    await w.click('.sq-tabs .btn:nth-child(2)');
    await w.fill('.sq-sql', 'SELECT nombre, total, n FROM resumen ORDER BY total DESC');
    await w.click('.sq-run'); await wait(300);
    assert.match(await C(w, () => document.querySelector('.sq-info').textContent), /3 .*3/);
    // error de SQL: se muestra en la vista previa, no rompe nada
    await w.fill('.sq-sql', 'SELECT * FROM no_existe'); await w.click('.sq-run'); await wait(200);
    assert.match(await C(w, () => document.querySelector('.sq-prev .qe-err')?.textContent || ''), /no_existe/);
    await w.fill('.sq-sql', 'SELECT nombre, total, n FROM resumen ORDER BY total DESC');
    await C(w, () => { const m = [...document.querySelectorAll('.modal')].pop(); [...m.querySelectorAll('.modal-foot .btn, .btn')].find((b) => /Transformar|Transform/.test(b.textContent)).click(); });
    await w.waitForSelector('.qe-step'); await wait(300);
    assert.match(await C(w, () => document.querySelector('.qe-step small').textContent), /ventas\.db › SQL/);
    await lastModalPrimary(w); await wait(900);
    const res = await C(w, () => { const { wb } = window.__calcula; return [wb.sheet.name, wb.value(0, 0), wb.value(1, 0), wb.value(1, 2), wb.queries.length]; });
    assert.equal(res[1], 'nombre'); assert.equal(res[3], 10); assert.equal(res[4], 3);
    // actualizar después de cambiar la base de datos
    execFileSync('python3', ['-c', `import sqlite3; c = sqlite3.connect(${JSON.stringify(db)}); c.execute("insert into clientes values(4,'Raúl','Puebla')"); c.execute("insert into ventas values(99,4,'2026-12-20',5000,null)"); c.commit()`]);
    await cmd(w, 'refreshAll'); await wait(1200);
    const after = await C(w, () => { const { wb } = window.__calcula; const s = wb.sheets.find((x) => x.name === 'clientes'); return [wb.value(4, 1, s), wb.queries.map((q) => q.lastRows)]; });
    assert.equal(after[0], 'Raúl'); assert.deepEqual(after[1], [4, 31, 4]);
    // se guarda en .xlsx y se puede actualizar al volver a abrir
    const f = await save(w, 'xlsx', 'Excel'); await reopen(w, f); await wait(900);
    assert.deepEqual(await C(w, () => window.__calcula.wb.queries.map((q) => [q.source.kind, q.source.table || q.source.sql.slice(0, 6)])), [['sqlite', 'clientes'], ['sqlite', 'ventas'], ['sqlite', 'SELECT']]);
    await cmd(w, 'refreshAll'); await wait(1200);
    assert.deepEqual(await C(w, () => window.__calcula.wb.queries.map((q) => q.lastRows)), [4, 31, 4]);
    // un archivo que no es SQLite
    fs.writeFileSync(path.join(out, 'falso.db'), 'hola');
    await C(w, (p) => window.__calcula.Q.getData('sqlite', p), path.join(out, 'falso.db')); await wait(300);
    assert.equal(await C(w, () => document.querySelectorAll('.sq-item').length), 0);
    log('SQLite: consulta SQL con vista previa y errores, editor de consultas, actualizar, guardar en .xlsx y no-SQLite');
    await C(w, () => window.__shell.newDoc('blank')); await wait(300);
  }

  if (!only || only === '2') {
    await set(w, Array.from({ length: 80 }, (_, i) => [[i, 0, `Fila ${i + 1}`], [i, 1, i * 3]]).flat());
    // ---- botones de la pestaña Vista
    const cmds = await C(w, () => [...document.querySelectorAll('#rpanel [data-cmd]')].map((b) => b.dataset.cmd));
    await C(w, () => document.querySelector('[data-tab="view"]').click()); await wait(200);
    const vcmds = await C(w, () => [...document.querySelectorAll('#rpanel [data-cmd]')].map((b) => b.dataset.cmd));
    for (const k of ['viewRuler', 'focusCell', 'navPane', 'arrangeAll', 'split', 'hideWindow', 'unhideWindow', 'sideBySide', 'syncScroll', 'resetWindow', 'switchWindows', 'fullScreen', 'macros', 'freezeTopRow', 'freezeFirstCol', 'recordMacro', 'relRefs']) assert.ok(vcmds.includes(k), `falta ${k}`);
    void cmds;
    // ---- inmovilizar fila superior / primera columna y referencias relativas (botones como en Excel)
    await cmd(w, 'freezeTopRow');
    assert.deepEqual(await C(w, () => window.__calcula.wb.sheet.freeze), { rows: 1, cols: 0 });
    await cmd(w, 'freezeFirstCol');
    assert.deepEqual(await C(w, () => window.__calcula.wb.sheet.freeze), { rows: 0, cols: 1 });
    await C(w, () => { window.__calcula.wb.sheet.freeze = { rows: 0, cols: 0 }; window.__calcula.grid.draw(); });
    const relBefore = await C(w, () => document.querySelector('[data-cmd="relRefs"]').classList.contains('on'));
    await cmd(w, 'relRefs');
    assert.equal(await C(w, () => document.querySelector('[data-cmd="relRefs"]').classList.contains('on')), !relBefore);
    await cmd(w, 'relRefs');
    log('Vista: Inmovilizar fila superior y primera columna, Usar referencias relativas');
    // ---- celda de enfoque
    await C(w, () => window.__calcula.grid.select(5, 1));
    await cmd(w, 'focusCell');
    assert.ok(await C(w, () => document.querySelector('[data-cmd="focusCell"]').classList.contains('on')));
    await cmd(w, 'focusCell');
    // ---- regla en Diseño de página
    await cmd(w, 'viewPageLayout'); await wait(900);
    assert.ok(await C(w, () => document.querySelectorAll('.x-ruler.hz').length) >= 1);
    await cmd(w, 'viewRuler');
    assert.equal(await C(w, () => getComputedStyle(document.querySelector('.x-ruler')).display), 'none');
    await cmd(w, 'viewRuler'); await cmd(w, 'viewNormal'); await wait(300);
    log('Vista: botones como en Excel, Celda de enfoque y Regla en Diseño de página');
    // ---- navegación
    await C(w, () => { const c = window.__calcula; c.XD.createTable?.(); });
    await cmd(w, 'navPane'); await wait(300);
    const nav = await C(w, () => [...document.querySelectorAll('.x-nav-item')].map((x) => x.textContent));
    assert.ok(nav.some((x) => /A1:B80/.test(x)), nav.join('|'));
    await C(w, () => { const c = window.__calcula; c.grid.select(0, 5); }); await C(w, () => document.querySelector('.x-nav-item').click());
    assert.deepEqual(await C(w, () => window.__calcula.grid.range), { r1: 0, c1: 0, r2: 79, c2: 1 });
    assert.ok(await C(w, () => document.body.classList.contains('has-taskpane')));
    await cmd(w, 'navPane');
    assert.ok(!(await C(w, () => document.body.classList.contains('has-taskpane'))));
    log('Vista: panel de Navegación con hojas, rangos y tablas');
    // ---- dividir: dos paneles con desplazamiento propio; escribir en el de abajo cambia el libro
    await C(w, () => window.__calcula.grid.select(40, 0));
    await cmd(w, 'split', 'h'); await wait(500);
    assert.equal(await C(w, () => document.querySelectorAll('.x-split canvas.grid-canvas').length), 2);
    const sy = await C(w, () => { const g = window.__calcula.grid; g.scroller.scrollTop = 0; return new Promise((r) => setTimeout(() => r([g.scrollY, window.__calcula.V.isSplit()]), 150)); });
    assert.deepEqual(sy, [0, true]); // la principal vuelve arriba y el panel de abajo sigue en la fila 41
    await C(w, () => { const pane = document.querySelector('.x-pane .grid-canvas'); const r = pane.getBoundingClientRect(); pane.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, clientX: r.left + 70, clientY: r.top + 40, button: 0 })); window.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); });
    await wait(200);
    const paneSel = await C(w, () => window.__calcula.grid.sel);
    assert.ok(paneSel.r > 30, `la selección del panel de abajo pasa a la principal (${paneSel.r})`);
    await w.keyboard.type('Dividido'); await w.keyboard.press('Enter'); await wait(200);
    assert.equal(await val(w, paneSel.r, paneSel.c), 'Dividido');
    await cmd(w, 'split');
    assert.equal(await C(w, () => !!document.querySelector('.x-split')), false);
    log('Vista: Dividir (paneles con desplazamiento propio, se edita en cualquiera) y quitar división');
    // ---- macros: grabar con referencias relativas y repetir en otra celda
    await C(w, () => window.__calcula.grid.select(0, 4)); await C(w, () => window.__calcula.grid.canvas.focus());
    await later(w, 'recordMacro');
    await w.waitForSelector('.modal [name=name]'); await w.fill('.modal [name=name]', 'Encabezado'); await w.fill('.modal [name=key]', 'e');
    await C(w, () => { document.querySelector('.modal [name=relative]').checked = true; }); await lastModalPrimary(w); await wait(200);
    assert.ok(await C(w, () => !!document.querySelector('.x-recbadge')));
    await C(w, () => window.__calcula.grid.canvas.focus());
    await w.keyboard.type('Total'); await w.keyboard.press('Enter'); await wait(100);
    await C(w, () => window.__calcula.grid.select(0, 4));
    await cmd(w, 'bold');
    await cmd(w, 'stopMacro'); await wait(200);
    const mac = await C(w, () => window.__calcula.wb.x22.macros[0]);
    assert.equal(mac.name, 'Encabezado'); assert.equal(mac.key, 'E'); assert.ok(mac.relative);
    assert.deepEqual(mac.steps.map((s) => s.t), ['set', 'sel', 'cmd']);
    await C(w, () => window.__calcula.grid.select(10, 6));
    await later(w, 'macros'); await w.waitForSelector('.x-mitem'); await lastModalPrimary(w); await wait(400);
    assert.equal(await val(w, 10, 6), 'Total');
    assert.ok(await C(w, () => window.__calcula.wb.sheet.style(10, 6)?.b));
    // atajo Ctrl+Mayús+Alt+E
    await C(w, () => window.__calcula.grid.select(20, 7)); await C(w, () => window.__calcula.grid.canvas.focus());
    await w.keyboard.press('Control+Shift+Alt+KeyE'); await wait(300);
    assert.equal(await val(w, 20, 7), 'Total');
    // se guardan en el .xlsx
    const f = await save(w, 'xlsx', 'Excel'); await reopen(w, f); await wait(900);
    assert.equal(await C(w, () => window.__calcula.wb.x22?.macros?.[0]?.steps.length), 3);
    log('Vista: Macros (grabar con referencias relativas, ejecutar, atajo de teclado, se guardan en el libro)');
    // ---- ventanas: lista, organizar, ver en paralelo y desplazamiento sincrónico, ocultar y mostrar
    await C(w, () => window.oficina.newWindow({ app: 'calcula' })); await wait(300);
    const w2 = await waitWindow((u) => u.includes('/calcula/'), 15000, [w]); await w2.waitForLoadState('domcontentloaded'); await wait(1500);
    await C(w2, () => window.__shell.newDoc('blank')); await wait(300);
    const list = await C(w, () => window.oficina.win('list'));
    assert.equal(list.filter((x) => x.app === 'calcula').length, 2);
    assert.equal(await C(w, () => window.oficina.win('arrange', { mode: 'vertical', onlyApp: true })), 2);
    const b = await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows().filter((x) => x.webContents.getURL().includes('/calcula/')).map((x) => x.getBounds()));
    assert.notEqual(b[0].x, b[1].x);
    const menu = await C(w, () => window.__calcula.V.switchMenu());
    assert.equal(menu.length, 2);
    for (const x of [w, w2]) await C(x, () => document.querySelector('[data-tab="view"]').click());
    await cmd(w, 'sideBySide'); await wait(500);
    assert.ok(await C(w, () => document.querySelector('[data-cmd="sideBySide"]').classList.contains('on')));
    assert.ok(await C(w2, () => document.querySelector('[data-cmd="syncScroll"]').classList.contains('on')));
    await C(w, () => { window.__calcula.grid.scroller.scrollTop = 24 * 30; }); await wait(700);
    assert.ok(await C(w2, () => window.__calcula.grid.scrollY) > 600);
    await cmd(w, 'syncScroll'); await wait(200);
    await C(w, () => { window.__calcula.grid.scroller.scrollTop = 0; }); await wait(500);
    assert.ok(await C(w2, () => window.__calcula.grid.scrollY) > 600, 'sin sincronía la otra ventana no se mueve');
    await cmd(w, 'sideBySide'); await wait(200);
    await C(w2, () => window.oficina.win('hide')); await wait(500);
    assert.equal((await C(w, () => window.oficina.win('list'))).filter((x) => !x.visible).length, 1);
    await later(w, 'unhideWindow'); await w.waitForSelector('.modal [name=id]'); await lastModalPrimary(w); await wait(500);
    assert.equal((await C(w, () => window.oficina.win('list'))).filter((x) => !x.visible).length, 0);
    const myId = (await C(w, () => window.oficina.win('list'))).find((x) => x.me).id;
    await app.evaluate(({ BrowserWindow }, id) => BrowserWindow.getAllWindows().filter((x) => x.webContents.getURL().includes('/calcula/') && x.id !== id).forEach((x) => { x.__forceClose = true; x.close(); }), myId);
    await wait(500);
    log('Vista: Organizar todo, Cambiar ventanas, Ver en paralelo con desplazamiento sincrónico, Ocultar y Mostrar');
    await C(w, () => window.__shell.newDoc('blank')); await wait(300);
  }

  if (!only || only === '3') {
    // ---- funciones del complemento incluido
    await set(w, [[0, 0, 1234.56], [1, 0, '=NUMLETRAS(A1)'], [2, 0, '=VALIDARRFC("SAT970701NN3")'], [3, 0, '=VALIDARRFC("SAT970701NN4")'], [4, 0, '=NUMLETRAS(21,"DÓLARES","USD")']]);
    assert.equal(await val(w, 1, 0), 'MIL DOSCIENTOS TREINTA Y CUATRO PESOS 56/100 M.N.');
    assert.equal(await val(w, 2, 0), true); assert.equal(await val(w, 3, 0), false);
    assert.equal(await val(w, 4, 0), 'VEINTIÚN DÓLARES 00/100 USD');
    // administrador: desactivar el complemento deja las funciones sin nombre
    await later(w, 'addinsManage'); await w.waitForSelector('.ad-item');
    assert.equal(await C(w, () => document.querySelectorAll('.ad-item').length), 4);
    await w.click('.ad-item:first-child .ad-sw input'); await lastModalPrimary(w); await wait(300);
    await set(w, [[1, 0, '=NUMLETRAS(A1)']]);
    assert.match(await C(w, () => window.__calcula.wb.display(1, 0).text), /#/);
    await later(w, 'addinsManage'); await w.waitForSelector('.ad-item'); await w.click('.ad-item:first-child .ad-sw input'); await lastModalPrimary(w); await wait(300);
    await set(w, [[1, 0, '=NUMLETRAS(A1)']]);
    assert.match(String(await val(w, 1, 0)), /^MIL DOSCIENTOS/);
    // herramientas de texto, selector de fecha y datos de ejemplo
    await set(w, [[6, 0, '  Árbol   Peñón  ']]); await C(w, () => window.__calcula.grid.select(6, 0));
    const run = (label) => C(w, (l) => window.__addins.addinsMenu().find((x) => x.label === l).run(), label);
    await run('Quitar acentos'); await run('Quitar espacios de más');
    assert.equal(await val(w, 6, 0), 'Arbol Peñon');
    await C(w, () => window.__calcula.grid.select(8, 0));
    await run('Selector de fecha'); await wait(300);
    assert.ok(await C(w, () => !!document.querySelector('.taskpane .ad-cal')));
    await w.click('.ad-day.hoy'); await wait(200);
    assert.match(await C(w, () => window.__calcula.wb.display(8, 0).text), /^\d{2}\/\d{2}\/\d{4}$/);
    await C(w, () => window.__calcula.grid.select(12, 0)); await run('Insertar datos de ejemplo');
    assert.equal(await val(w, 12, 6), 'Total'); assert.equal(typeof await val(w, 13, 6), 'number');
    log('Complementos incluidos de Calcula: NUMLETRAS/VALIDARRFC (se apagan al desactivarlos), texto, fecha y datos de ejemplo');

    // ---- complemento instalado desde un .html: panel aislado que usa la API MiOficina
    const html = path.join(out, 'duplicar.html');
    fs.writeFileSync(html, `<!doctype html><html><head><meta charset="utf-8"><title>Duplicar selección</title><meta name="description" content="Escribe al lado el doble."><meta name="mioficina-apps" content="calcula,escribiente"></head><body>
<button id="go">Duplicar</button><button id="txt">Texto</button><p id="out">…</p>
<script>
const o = document.getElementById('out');
MiOficina.info().then((i) => { o.textContent = i.app; });
MiOficina.on('selectionChanged', (s) => { o.dataset.sel = s.address || s.text; });
document.getElementById('go').onclick = async () => { const s = await MiOficina.getSelection(); const v = s.values.map((r) => r.map((x) => x * 2)); await MiOficina.setValues('C' + s.row, v); o.textContent = 'ok'; };
document.getElementById('txt').onclick = async () => { await MiOficina.insertText('desde complemento'); o.textContent = 'txt'; };
</script></body></html>`);
    await set(w, [[60, 1, 5], [61, 1, 7]]); await C(w, () => { const g = window.__calcula.grid; g.select(60, 1); g.select(61, 1, true); });
    const ins = await C(w, (p) => window.__addins.install(p), html); await wait(1500);
    assert.equal(ins.id, 'duplicar');
    const fr = w.frames().find((x) => x.url().includes('/complementos/duplicar/'));
    assert.ok(fr, 'se abrió el panel del complemento');
    await fr.waitForFunction(() => document.getElementById('out').textContent === 'calcula');
    // aislado: no ve la app ni el puente con el sistema
    assert.equal(await fr.evaluate(() => { try { return typeof parent.document; } catch { return 'bloqueado'; } }), 'bloqueado');
    assert.equal(await fr.evaluate(() => typeof window.oficina), 'undefined');
    await fr.click('#go'); await fr.waitForFunction(() => document.getElementById('out').textContent === 'ok');
    assert.deepEqual([await val(w, 60, 2), await val(w, 61, 2)], [10, 14]);
    await C(w, () => window.__calcula.grid.select(3, 3)); await wait(200);
    assert.equal(await fr.evaluate(() => document.getElementById('out').dataset.sel), 'D4');
    // aparece en Mis complementos y se puede quitar
    assert.ok(await C(w, () => window.__addins.addinsMenu().some((x) => x.label === 'Duplicar selección')));
    log('Complemento instalado (.html): panel aislado, API MiOficina (info, selección, escribir, eventos)');

    // ---- Escribiente: incluidos y el mismo complemento instalado
    const e = await openApp('escribiente');
    await C(e, () => window.__shell.newDoc('blank')); await wait(400);
    await C(e, () => { const ed = document.querySelector('#editor'); ed.focus(); const p = ed.querySelector('p') || ed; const r = document.createRange(); r.selectNodeContents(p); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); window.__escribiente.saveSelection(); });
    await e.keyboard.type('Importe: '); await C(e, () => window.__escribiente.saveSelection());
    await C(e, () => { setTimeout(() => window.__escribiente.CXE.AD.addinsMenu().find((x) => /cantidad con letra|amount in words/i.test(x.label)).run()); });
    await e.waitForSelector('.modal [name=n]'); await e.fill('.modal [name=n]', '1500.5'); await C(e, () => { const m = [...document.querySelectorAll('.modal')].pop(); m.querySelector('.btn.primary').click(); }); await wait(300);
    assert.match(await C(e, () => document.querySelector('#editor').innerText), /Importe: \$1,500\.50 \(MIL QUINIENTOS PESOS 50\/100 M\.N\.\)/);
    assert.ok(await C(e, () => window.__escribiente.CXE.AD.all().some((a) => a.id === 'duplicar')));
    await C(e, () => window.__escribiente.CXE.AD.openPane(window.__escribiente.CXE.AD.all().find((a) => a.id === 'duplicar'))); await wait(1200);
    const fe = e.frames().find((x) => x.url().includes('/complementos/duplicar/'));
    await fe.waitForFunction(() => document.getElementById('out').textContent === 'escribiente');
    await fe.click('#txt'); await fe.waitForFunction(() => document.getElementById('out').textContent === 'txt');
    assert.match(await C(e, () => document.querySelector('#editor').innerText), /desde complemento/);
    log('Escribiente: Cantidad con letra y complemento instalado que inserta texto');
    await closeApp('escribiente'); await wait(400);

    // ---- Impresiona: el administrador muestra los incluidos para presentaciones
    const p = await openApp('impresiona');
    await C(p, () => window.__shell.newDoc('blank')); await wait(400);
    const ids = await C(p, () => window.__impresiona.CXI.AD.all().map((a) => a.id));
    assert.ok(ids.includes('cantidad-letra') && ids.includes('selector-fecha-esc') && !ids.includes('duplicar'));
    const n0 = await C(p, () => window.__impresiona.pres.slides[window.__impresiona.cur ?? 0].objects.length);
    await C(p, () => window.__impresiona.CXI.AD.hostCall('insertText', 'Hola desde complemento')); await wait(300);
    assert.equal(await C(p, () => window.__impresiona.pres.slides[window.__impresiona.cur ?? 0].objects.length), n0 + 1);
    log('Impresiona: complementos incluidos y cuadro de texto nuevo desde la API');
    await closeApp('impresiona'); await wait(400);

    // quitar el instalado
    assert.equal(await C(w, () => window.oficina.addins('remove', { id: 'duplicar' })), true);
    assert.equal((await C(w, () => window.oficina.addins('list'))).length, 0);
    log('Complementos: quitar un complemento instalado');
  }
  assert.deepEqual(pageErrors, [], `errores en las ventanas:\n${pageErrors.join('\n')}`);
  console.log('\nTodas las pruebas de SQLite, Vista y complementos pasaron.');
} catch (e) {
  console.error('✘', e);
  process.exitCode = 1;
} finally {
  await app.close();
}
