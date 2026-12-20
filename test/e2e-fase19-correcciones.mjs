// Correcciones de 0.22 tras las pruebas del usuario (Impresiona y modo oscuro).


import { _electron as electron } from 'playwright';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const out = path.join(root, 'test', 'out', 'fase19');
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
const P = (w, fn, arg) => w.evaluate(fn, arg);
// contraste WCAG entre dos colores rgb(a) de getComputedStyle
const contrast = (a, b) => { const L = (s) => { const [r, g, bb] = s.match(/[\d.]+/g).slice(0, 3).map(Number).map((v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; }); return 0.2126 * r + 0.7152 * g + 0.0722 * bb; }; const [x, y] = [L(a), L(b)].sort((p, q) => q - p); return (x + 0.05) / (y + 0.05); };

try {
  // ---------------------------------------------------------------- Impresiona
  const w = await openApp('impresiona');
  await P(w, () => window.__shell.newDoc('blank')); await wait(500);
  // diapositiva en blanco: sin la franja de color a la izquierda
  assert.equal(await P(w, () => document.querySelectorAll('#stage .slide .deco, .slide > .deco').length), 0, 'sin franja lateral');
  await P(w, () => window.__impresiona.onCommand('newSlide')); await wait(300);
  assert.equal(await P(w, () => document.querySelectorAll('.slide > .deco').length), 0, 'diapositiva nueva sin franja');
  log('Las diapositivas en blanco no tienen la franja de color');

  // imagen: menú contextual completo
  const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAAEUlEQVR4nGP4z8DwHwyBBgA3+Qf5w2Nv8AAAAABJRU5ErkJggg==';
  await P(w, (src) => { const I = window.__impresiona; const s = I.pres.slides[I.cur]; s.objects = [{ id: 'img1', type: 'image', x: 100, y: 100, w: 300, h: 150, rot: 0, src, style: {} }]; I.renderAll(); I.select(['img1']); }, png);
  await wait(300);
  const box = await w.locator('.stage .obj[data-id="img1"]').boundingBox();
  await w.mouse.click(box.x + box.width / 2, box.y + box.height / 2, { button: 'right' }); await wait(300);
  const labels = await P(w, () => [...document.querySelectorAll('.dropdown .mi')].map((b) => b.textContent.trim()));
  const want = EN ? ['Change Picture…', 'Size and Position…F4', 'Format Picture…', 'Crop', 'Save as Picture…', 'Bring forward', 'Send backward', 'Link…', 'Name and alt text…', 'New comment'] : ['Cambiar imagen…', 'Tamaño y posición…F4', 'Formato de imagen…', 'Recortar', 'Guardar como imagen…', 'Traer adelante', 'Enviar atrás', 'Hipervínculo…', 'Nombre y texto alternativo…', 'Nuevo comentario'];
  for (const l of want) assert.ok(labels.some((x) => x.replace(/\s+/g, '') === l.replace(/\s+/g, '') || x.startsWith(l)), `falta «${l}» en ${JSON.stringify(labels)}`);
  // «Tamaño y posición…» abre el cuadro
  await w.locator('.dropdown .mi', { hasText: EN ? 'Size and Position' : 'Tamaño y posición' }).click();
  await w.waitForSelector('.modal', { timeout: 5000 }); await w.keyboard.press('Escape'); await wait(300);
  // guardar como imagen escribe el archivo
  await P(w, () => { window.__impresiona.select(['img1']); }); await wait(100);
  await w.mouse.click(box.x + 20, box.y + 20, { button: 'right' }); await wait(300);
  await w.locator('.dropdown .mi', { hasText: EN ? 'Save as Picture' : 'Guardar como imagen' }).click(); await wait(800);
  const saved = fs.readdirSync(out).filter((f) => f.endsWith('.png'));
  assert.equal(saved.length, 1, 'se guardó la imagen'); assert.ok(fs.readFileSync(path.join(out, saved[0])).subarray(1, 4).toString() === 'PNG');
  log('El menú contextual de una imagen tiene tamaño, formato, recorte, cambiar y guardar imagen');

  // efectos de salida: menú en Animaciones y en Transiciones
  await P(w, () => { window.__shell.ribbon.show('anim'); });
  const exitMenu = await P(w, () => { const I = window.__impresiona; I.select(['img1']); const b = window.__shell.ribbon.controls.get('animExitMenu'); b.click(); return [...document.querySelectorAll('.dropdown .mi')].map((x) => x.textContent.trim()); });
  assert.ok(exitMenu.length >= 5, `efectos de salida: ${exitMenu}`);
  await w.locator('.dropdown .mi').first().click(); await wait(200);
  const animType = await P(w, () => window.__impresiona.pres.slides[window.__impresiona.cur].objects[0].anim?.type);
  assert.ok(await P(w, (k) => window.__impresiona.AN.EXIT_TYPES?.includes(k) ?? true, animType), `animación de salida: ${animType}`);
  assert.ok(await P(w, () => { window.__shell.ribbon.show('trans'); return !!window.__shell.ribbon.controls.get('transExitMenu'); }), 'Transiciones tiene efectos de salida');
  log('Efectos de salida en Animaciones y en Transiciones');

  // pestaña Grabar antes de Revisar
  const tabs = await P(w, () => [...document.querySelectorAll('.tab')].map((x) => x.textContent.trim()));
  const iRec = tabs.indexOf(EN ? 'Record' : 'Grabar'); const iRev = tabs.indexOf(EN ? 'Review' : 'Revisar');
  assert.ok(iRec > 0 && iRec === iRev - 1, `Grabar antes de Revisar: ${tabs}`);
  log('Pestaña Grabar antes de Revisar');
  await closeApp('impresiona'); await wait(600);

  // ---------------------------------------------------------------- Calcula Datos en modo oscuro
  const c = await openApp('calcula');
  await P(c, () => { document.body.dataset.theme = 'dark'; }); await wait(200);
  const r = await P(c, () => { window.__shell.ribbon.show('page'); const b = window.__shell.ribbon.controls.get('margins'); b.click(); const items = [...document.querySelectorAll('.dropdown .mi')]; items[0].focus(); const it = items[0]; const cs = getComputedStyle(it); const bg = getComputedStyle(it).backgroundColor; return { color: cs.color, bg, n: items.length }; });
  assert.ok(r.n >= 3, 'menú de márgenes');
  const ratio = contrast(r.color, r.bg);
  assert.ok(ratio >= 4.5, `contraste del menú en modo oscuro: ${ratio.toFixed(2)} (${r.color} sobre ${r.bg})`);
  log(`Menú emergente legible en modo oscuro (contraste ${ratio.toFixed(1)}:1)`);
  await closeApp('calcula'); await wait(600);

  assert.deepEqual(pageErrors, [], `errores en las ventanas:\n${pageErrors.join('\n')}`);
  console.log('\nTodas las pruebas de las correcciones pasaron.');
} catch (e) {
  console.error('✘', e);
  process.exitCode = 1;
} finally {
  await app.close();
}
