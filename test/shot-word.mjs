// Capturas de Escribiente 0.18 (formato de imagen, letra capital, accesibilidad) para revisar a ojo
import { _electron as electron } from 'playwright';
import path from 'node:path';
import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const out = path.join(root, 'test', 'out', 'shot-word'); fs.mkdirSync(out, { recursive: true });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const app = await electron.launch({ args: [root, `--user-data-dir=${path.join(out, 'perfil')}`, '--no-sandbox'], cwd: root, env: { ...process.env, OFICINA_TEST_DIR: out, OFICINA_LANG: process.env.OFICINA_LANG || 'es' } });
try {
  let l; for (let i = 0; i < 100 && !l; i++) { l = app.windows().find((x) => x.url().includes('/launcher/')); await wait(150); }
  await wait(600); await l.evaluate(() => window.__launcher.launch('escribiente'));
  let w; for (let i = 0; i < 100 && !w; i++) { w = app.windows().find((x) => x.url().includes('/escribiente/')); await wait(150); }
  await w.waitForLoadState('domcontentloaded'); await wait(1200);
  await w.setViewportSize({ width: 1400, height: 900 });
  await w.evaluate(() => window.__shell.newDoc('blank')); await wait(300);
  const IMG = await w.evaluate(() => { const c = document.createElement('canvas'); c.width = 400; c.height = 260; const g = c.getContext('2d'); const gr = g.createLinearGradient(0, 0, 400, 260); gr.addColorStop(0, '#3D30B5'); gr.addColorStop(1, '#4FC3F7'); g.fillStyle = gr; g.fillRect(0, 0, 400, 260); g.fillStyle = '#fff'; g.beginPath(); g.arc(300, 80, 40, 0, 7); g.fill(); g.fillStyle = '#2E7D32'; g.beginPath(); g.moveTo(0, 260); g.lineTo(140, 120); g.lineTo(260, 260); g.fill(); return c.toDataURL(); });
  const L = 'El procesador de textos ahora rodea las imágenes con el texto, como en Word: cuadrado, estrecho, arriba y abajo, detrás o delante del texto. Las imágenes se mueven arrastrando y se giran, se recortan y se les pone un marco con sombra. ';
  await w.evaluate(([img, L]) => window.__escribiente.setContent(`<h1>Informe de actividades</h1><p id="d1">Este informe resume ${L}${L}</p><p id="p1"><img id="im" src="${img}" width="240">${L}${L}${L}</p><p>${L}</p>`), [IMG, L]); await wait(400);
  await w.evaluate(() => { const I = window.__escribiente.IM; document.getElementById('im').click(); I.setWrap('square'); I.setPos('right'); I.styleMenu()[2].run(); window.__escribiente.WD.setDropCap('drop', { lines: 3, font: 'EB Garamond' }, document.getElementById('d1')); }); await wait(300);
  await w.evaluate(() => document.getElementById('im').click()); await wait(300);
  await w.click('#rtab-picture').catch(() => {}); await wait(500);
  await w.screenshot({ path: path.join(out, '1-imagen.png') });
  await w.click('#rtab-insert').catch(() => {}); await wait(400);
  await w.screenshot({ path: path.join(out, '2-insertar.png') });
  await w.evaluate(() => window.__shell.command('a11y')); await wait(400);
  await w.click('#rtab-review').catch(() => {}); await wait(400);
  await w.screenshot({ path: path.join(out, '3-accesibilidad.png') });
} finally { await app.close(); }
