// Pruebas de Escribiente 0.18 (Escribiente como Word, fase 1): formato de imagen (ajuste del texto,
// mover, girar, voltear, recortar, correcciones, estilos, texto alternativo) guardado en .docx y .odt,
// letra capital, portada, página en blanco, elementos rápidos, Ir a, buscar con ^p/^t, resaltar todo,
// leer en voz alta y comprobar accesibilidad.

import { _electron as electron } from 'playwright';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const out = path.join(root, 'test', 'out', 'fase16');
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
const app = await electron.launch({ ...(exe ? { executablePath: exe, args: [`--user-data-dir=${path.join(out, 'perfil')}`, '--no-sandbox', ...FAKE] } : { args: [root, `--user-data-dir=${path.join(out, 'perfil')}`, '--no-sandbox', ...FAKE] }), cwd: root, env: { ...process.env, OFICINA_TEST_DIR: out, OFICINA_LANG: process.env.OFICINA_LANG || 'es', OFICINA_FAKE_TRANSLATE: '1' } });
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

// pone valores en el cuadro abierto (también en pestañas ocultas) y acepta
async function setDialog(w, values, submit = true) {
  await w.waitForSelector('.modal', { timeout: 5000 }); await wait(200); // el cuadro pone el foco en su primer campo justo después de abrirse
  await w.evaluate((vals) => {
    const m = [...document.querySelectorAll('.modal')].pop();
    for (const [k, v] of Object.entries(vals)) { const el = m.querySelector(`[name="${k}"]`); if (!el) throw new Error(`sin campo ${k}`); if (el.type === 'checkbox') el.checked = !!v; else el.value = String(v); el.dispatchEvent(new Event('change', { bubbles: true })); el.dispatchEvent(new Event('input', { bubbles: true })); }
  }, values);
  if (submit) { await w.click('.modal .btn.primary'); await wait(300); }
}
const E = (w, fn, a) => w.evaluate(fn, a);
const CM = 96 / 2.54;
const box = (w, s) => E(w, (q) => { const r = document.querySelector(q)?.getBoundingClientRect(); return r ? { x: r.left + r.width / 2, y: r.top + r.height / 2, l: r.left, r: r.right } : null; }, s);
async function drag(w, sel, dx) {
  const b = await box(w, sel); assert.ok(b, `no existe ${sel}`);
  await w.mouse.move(b.x, b.y); await w.mouse.down(); await w.mouse.move(b.x + dx / 2, b.y, { steps: 4 }); await w.mouse.move(b.x + dx, b.y, { steps: 4 }); await w.mouse.up(); await wait(400);
}
const caretIn = (w) => E(w, () => { const s = getSelection(); const n = s.anchorNode; const el = n?.nodeType === 3 ? n.parentElement : n; return { inEditor: document.getElementById('editor').contains(n), tag: el?.closest('p,h1,h2,h3,li,td')?.tagName || el?.tagName, idx: [...document.getElementById('editor').children].indexOf(el?.closest('#editor > *')) }; });
const hasSoffice = (() => { try { execFileSync('soffice', ['--version'], { stdio: 'ignore' }); return true; } catch { return false; } })();
const caretEnd = (w, sel) => E(w, (s) => { document.getElementById('editor').focus(); const el = document.querySelector(s); const r = document.createRange(); r.selectNodeContents(el); r.collapse(false); const g = getSelection(); g.removeAllRanges(); g.addRange(r); window.__escribiente.saveSelection(); }, sel);
const LOREM = 'Texto de relleno para que el párrafo ocupe varias líneas alrededor de la imagen y se pueda ver cómo el texto la rodea por un lado. ';
try {
  const w = await openApp('escribiente');
  await w.evaluate(() => window.__shell.newDoc('blank')); await wait(300);
  const setDoc = (html) => E(w, (x) => window.__escribiente.setContent(x), html);
  const IMG = await E(w, () => { const c = document.createElement('canvas'); c.width = 200; c.height = 100; const g = c.getContext('2d'); g.fillStyle = '#C62828'; g.fillRect(0, 0, 100, 100); g.fillStyle = '#1565C0'; g.fillRect(100, 0, 100, 100); return c.toDataURL('image/png'); });
  const only = process.argv[2];
  const part = (k) => !only || only === k;

  if (part('img')) {
    // ---------------------------------------------------------------- formato de imagen
    await setDoc(`<p id="p1"><img id="im" src="${IMG}" width="200">${LOREM.repeat(4)}</p><p id="p2">${LOREM.repeat(3)}</p>`); await wait(400);
    const sel = () => E(w, () => { const i = document.getElementById('im'); i.click(); });
    await sel(); await wait(200);
    assert.ok(await E(w, () => document.getElementById('im').classList.contains('sel')));
    // el ajuste «Cuadrado» hace flotar la imagen: el texto queda a su derecha
    await E(w, () => window.__shell.command('imgWrap', 'square')); await wait(300);
    let st = await E(w, () => { const i = document.getElementById('im'); const cs = getComputedStyle(i); const p = document.getElementById('p1'); const r = document.createRange(); r.setStart(p.childNodes[1], 0); r.setEnd(p.childNodes[1], 1); return { fl: cs.float, wrap: i.dataset.wrap, txtLeft: r.getBoundingClientRect().left, imgRight: i.getBoundingClientRect().right }; });
    assert.equal(st.fl, 'left'); assert.equal(st.wrap, 'square'); assert.ok(st.txtLeft >= st.imgRight - 1, 'el texto rodea la imagen');
    await E(w, () => window.__shell.command('imgRight')); await wait(200);
    assert.equal(await E(w, () => getComputedStyle(document.getElementById('im')).float), 'right');
    // detrás del texto: no ocupa espacio y queda debajo
    await E(w, () => window.__escribiente.IM.setWrap('behind')); await wait(200);
    st = await E(w, () => { const i = document.getElementById('im'); const cs = getComputedStyle(i); return { z: cs.zIndex, pos: cs.position }; });
    assert.equal(st.z, '-1'); assert.equal(st.pos, 'relative');
    // se mueve arrastrando
    const b0 = await E(w, () => { const r = document.getElementById('im').getBoundingClientRect(); return { x: r.left + 30, y: r.top + 30 }; });
    await E(w, () => window.__escribiente.IM.setWrap('front')); await wait(150);
    await w.mouse.move(b0.x, b0.y); await w.mouse.down(); await w.mouse.move(b0.x - 40, b0.y + 20, { steps: 5 }); await w.mouse.move(b0.x - 60, b0.y + 30, { steps: 5 }); await w.mouse.up(); await wait(300);
    st = await E(w, () => ({ ...document.getElementById('im').dataset }));
    assert.ok(Math.abs(Number(st.dx) + 60) <= 3 && Math.abs(Number(st.dy) - 30) <= 3, `arrastrar: ${JSON.stringify(st)}`);
    // girar, voltear, correcciones, color, estilo, borde
    await sel();
    await E(w, () => { const I = window.__escribiente.IM; I.rotate(90); I.rotate(90); I.flip('h'); }); await wait(100);
    await E(w, () => { const I = window.__escribiente.IM; I.colorMenu()[1].run(); I.styleMenu()[2].run(); I.correctionsMenu()[0].run(); }); await wait(100);
    st = await E(w, () => { const i = document.getElementById('im'); const cs = getComputedStyle(i); return { d: { ...i.dataset }, tr: cs.transform, f: cs.filter, b: cs.borderTopWidth, sh: cs.boxShadow }; });
    assert.equal(st.d.rot, '180'); assert.equal(st.d.flip, 'h'); assert.match(st.f, /grayscale\(1\)/); assert.match(st.f, /brightness\(0\.6\)/); assert.equal(st.b, '7px'); assert.notEqual(st.sh, 'none'); assert.notEqual(st.tr, 'none');
    // texto alternativo
    await startDialog(w, 'imgAlt'); await setDialog(w, { alt: 'Bandera roja y azul', title: 'Logotipo' });
    assert.equal(await E(w, () => document.getElementById('im').alt), 'Bandera roja y azul');
    log('Imagen: ajuste del texto (cuadrado, derecha, detrás, delante), mover arrastrando, girar, voltear, color, correcciones, estilo y texto alternativo');
    // recortar a 1:1 conserva el original para restablecer
    await E(w, () => window.__escribiente.IM.cropAspect(1)); await wait(400);
    st = await E(w, () => { const i = document.getElementById('im'); return { nw: i.naturalWidth, nh: i.naturalHeight, orig: !!i.dataset.orig }; });
    assert.deepEqual(st, { nw: 100, nh: 100, orig: true });
    await E(w, () => window.__escribiente.IM.resetPicture(false)); await wait(300);
    st = await E(w, () => { const i = document.getElementById('im'); return { nw: i.naturalWidth, rot: i.dataset.rot || '', wrap: i.dataset.wrap, alt: i.alt }; });
    assert.deepEqual(st, { nw: 200, rot: '', wrap: 'front', alt: 'Bandera roja y azul' });
    log('Recortar (relación 1:1) y restablecer la imagen');
    // guardar en .docx y .odt
    await E(w, () => { const I = window.__escribiente.IM; I.setWrap('square'); I.setPos('right'); I.rotate(90); I.borderMenu()[0].run(); }); await wait(200);
    for (const [ext, lab] of [['docx', 'Word'], ['odt', 'ODT']]) {
      await w.evaluate(async ([e, l]) => window.__shell.saveAsFormat(e, l), [ext, lab]); await wait(900);
      const file = path.join(out, `${UNTITLED}.${ext}`);
      const z = await JSZip.loadAsync(fs.readFileSync(file));
      if (ext === 'docx') { const d = await z.file('word/document.xml').async('string'); assert.match(d, /<wp:anchor[^>]*>/); assert.match(d, /<wp:wrapSquare/); assert.match(d, /<wp:align>right<\/wp:align>/); assert.match(d, /rot="5400000"/); assert.match(d, /descr="Bandera roja y azul"/); assert.match(d, /<a:ln w="19050"/); }
      else { const d = await z.file('content.xml').async('string'); assert.match(d, /style:wrap="parallel"/); assert.match(d, /style:horizontal-pos="right"/); assert.match(d, /<svg:desc>Bandera roja y azul<\/svg:desc>/); }
      await reopen(w, file); await wait(900);
      const r = await E(w, () => { const i = document.querySelector('#editor img'); return { wrap: i.dataset.wrap, pos: i.dataset.pos, alt: i.alt, rot: i.dataset.rot || '', fl: getComputedStyle(i).float }; });
      assert.equal(r.wrap, 'square', `${ext}: ${JSON.stringify(r)}`); assert.equal(r.pos, 'right'); assert.equal(r.alt, 'Bandera roja y azul'); assert.equal(r.fl, 'right');
      if (ext === 'docx') assert.equal(r.rot, '90');
      if (hasSoffice) {
        const lo = path.join(out, `lo-${ext}`); fs.mkdirSync(lo, { recursive: true }); const to = ext === 'docx' ? 'odt' : 'docx';
        execFileSync('soffice', ['--headless', '--convert-to', to, '--outdir', lo, file], { stdio: 'ignore', timeout: 120000 });
        await reopen(w, path.join(lo, `${UNTITLED}.${to}`)); await wait(1000);
        const q = await E(w, () => { const i = document.querySelector('#editor img'); return i && { wrap: i.dataset.wrap, pos: i.dataset.pos, alt: i.alt }; });
        console.log(`  LibreOffice ${ext}→${to}: ${JSON.stringify(q)}`);
        assert.ok(q && q.wrap === 'square' && q.pos === 'right' && q.alt === 'Bandera roja y azul', `LO ${ext}→${to}`);
      }
      // la imagen guardada vuelve a ser la de partida para el siguiente formato
      await reopen(w, file); await wait(600);
    }
    log(`Formato de imagen se guarda en .docx y .odt${hasSoffice ? ' y sobrevive a LibreOffice' : ''}`);
  }

  if (part('dropcap')) {
    // ---------------------------------------------------------------- letra capital
    await setDoc(`<p id="d1">Érase una vez ${LOREM.repeat(3)}</p><p id="d2">Otro párrafo.</p>`); await wait(300);
    await caretEnd(w, '#d1');
    await E(w, () => window.__escribiente.WD.setDropCap('drop', { lines: 3 }));
    let st = await E(w, () => { const s = document.querySelector('#d1 > .dropcap'); const cs = getComputedStyle(s); const p = document.getElementById('d1'); const lh = parseFloat(getComputedStyle(p).lineHeight); return { txt: s.textContent, fl: cs.float, h: s.getBoundingClientRect().height, lh, first: s === p.firstChild }; });
    assert.equal(st.txt, 'É'); assert.equal(st.fl, 'left'); assert.ok(st.first); assert.ok(st.h > st.lh * 2.2 && st.h < st.lh * 3.6, `alto de la capital ${st.h} vs línea ${st.lh}`);
    await E(w, () => window.__escribiente.WD.setDropCap('margin', { lines: 2 }, document.getElementById('d1')));
    st = await E(w, () => { const s = document.querySelector('#d1 > .dropcap'); return { n: document.querySelectorAll('#d1 .dropcap').length, mode: s.dataset.mode, left: s.getBoundingClientRect().right <= document.getElementById('d1').getBoundingClientRect().left + 1, text: document.getElementById('d1').textContent.slice(0, 10) }; });
    assert.deepEqual(st, { n: 1, mode: 'margin', left: true, text: 'Érase una ' });
    await E(w, () => window.__escribiente.WD.setDropCap('drop', { lines: 3 }, document.getElementById('d1')));
    for (const [ext, lab] of [['docx', 'Word'], ['odt', 'ODT']]) {
      await w.evaluate(async ([e, l]) => window.__shell.saveAsFormat(e, l), [ext, lab]); await wait(900);
      const file = path.join(out, `${UNTITLED}.${ext}`);
      const z = await JSZip.loadAsync(fs.readFileSync(file));
      if (ext === 'docx') assert.match(await z.file('word/document.xml').async('string'), /<w:framePr[^>]*w:dropCap="drop"[^>]*w:lines="3"/);
      else assert.match(await z.file('content.xml').async('string'), /<style:drop-cap style:lines="3" style:length="1"/);
      await reopen(w, file); await wait(800);
      const r = await E(w, () => { const s = document.querySelector('#editor .dropcap'); return s && { t: s.textContent, l: s.dataset.lines, p: s.parentElement.textContent.slice(0, 10), n: document.querySelectorAll('#editor > p').length }; });
      assert.deepEqual(r, { t: 'É', l: '3', p: 'Érase una ', n: 2 }, `${ext}: ${JSON.stringify(r)}`);
      if (hasSoffice) {
        const lo = path.join(out, `lo-dc-${ext}`); fs.mkdirSync(lo, { recursive: true }); const to = ext === 'docx' ? 'odt' : 'docx';
        execFileSync('soffice', ['--headless', '--convert-to', to, '--outdir', lo, file], { stdio: 'ignore', timeout: 120000 });
        await reopen(w, path.join(lo, `${UNTITLED}.${to}`)); await wait(1000);
        const q = await E(w, () => { const s = document.querySelector('#editor .dropcap'); return s && { t: s.textContent, l: s.dataset.lines }; });
        console.log(`  LibreOffice ${ext}→${to}: ${JSON.stringify(q)}`);
        // LibreOffice lee la letra capital de Word, pero al exportar a .docx no la escribe (limitación de LibreOffice)
        if (ext === 'docx') assert.deepEqual(q, { t: 'É', l: '3' }, `LO ${ext}→${to}`);
        await reopen(w, file); await wait(600);
      }
    }
    log(`Letra capital (en texto y en margen) se guarda en .docx y .odt${hasSoffice ? ' y sobrevive a LibreOffice' : ''}`);
  }

  if (part('pages')) {
    // ---------------------------------------------------------------- portada, página en blanco, elementos rápidos
    await setDoc('<p id="q1">Contenido del informe.</p><p id="q2">Segundo párrafo.</p>'); await wait(300);
    await E(w, () => { window.__shell.props.title = 'Informe anual'; });
    await E(w, () => window.__escribiente.WD.insertCover('banda')); await wait(500);
    let st = await E(w, () => ({ cover: document.querySelectorAll('#editor > [data-cover]').length, first: document.querySelector('#editor > p').textContent, page: window.__escribiente.IN.pageOfNode(document.getElementById('q1')) }));
    assert.ok(st.cover >= 4); assert.equal(st.page, 2, 'el contenido empieza en la página 2');
    await E(w, () => window.__escribiente.WD.insertCover('clasica')); await wait(300);
    assert.equal(await E(w, () => document.querySelectorAll('#editor > .pb[data-cover]').length), 1, 'una sola portada');
    await E(w, () => window.__escribiente.WD.removeCover()); await wait(300);
    assert.equal(await E(w, () => document.querySelectorAll('#editor > [data-cover]').length), 0);
    await caretEnd(w, '#q1'); await E(w, () => window.__escribiente.WD.insertBlankPage()); await wait(500);
    assert.equal(await E(w, () => window.__escribiente.IN.pageOfNode(document.getElementById('q2'))), 3, 'página en blanco');
    log('Portada (cuatro diseños, reemplazar y quitar) y página en blanco');
    await setDoc('<p id="q1">Atentamente, <b>Lic. Juan Pérez</b></p><p id="q2">Fin: </p>'); await wait(200);
    await E(w, () => { localStorage.removeItem('escribiente.quickparts'); const r = document.createRange(); r.selectNodeContents(document.getElementById('q1')); getSelection().removeAllRanges(); getSelection().addRange(r); window.__escribiente.saveSelection(); });
    assert.ok(await E(w, () => window.__escribiente.WD.saveSelectionAsQuickPart('firma')));
    await caretEnd(w, '#q2'); await E(w, () => window.__escribiente.WD.insertQuickPart('firma')); await wait(200);
    assert.match(await E(w, () => document.getElementById('q2').innerHTML), /Fin: Atentamente, <b>Lic\. Juan Pérez<\/b>/);
    // autotexto: escribir el nombre y pulsar F3
    await setDoc('<p id="q3">Saludos</p>'); await caretEnd(w, '#q3'); await w.keyboard.type(' ');
    await w.keyboard.type('firma'); await w.keyboard.press('F3'); await wait(200);
    assert.match(await E(w, () => document.getElementById('q3').innerHTML), /Saludos Atentamente, <b>Lic\. Juan Pérez<\/b>/);
    log('Elementos rápidos: guardar la selección, insertar y autotexto con F3');
  }

  if (part('find')) {
    // ---------------------------------------------------------------- Ir a, buscar con ^p ^t ^#, resaltar todo
    const paras = (a, b) => Array.from({ length: b - a }, (_, i) => `<p id="g${a + i}">Párrafo ${a + i + 1} ${LOREM}</p>`).join('');
    await setDoc(`<h1 id="h1">Uno</h1>${paras(0, 30)}<h2 id="h2">Dos</h2><table id="t1"><tr><th>a</th></tr><tr><td>1</td></tr></table>${paras(30, 60)}<p id="bm1"><a class="bm" id="fin"></a>Final</p>`); await wait(600);
    const pages = await E(w, () => window.__escribiente.state.pages);
    assert.ok(pages >= 3, `páginas ${pages}`);
    assert.equal(await E(w, () => window.__escribiente.WD.goTo('page', '3')), 3);
    await wait(200);
    const vis = await E(w, () => { const sc = document.querySelector('.scroller'); return sc.scrollTop; });
    assert.ok(vis > 1000, `desplazado ${vis}`);
    assert.equal(await E(w, () => window.__escribiente.WD.goTo('heading', '2')), 2);
    assert.equal(await E(w, () => getSelection().anchorNode.parentElement.closest('h2')?.id || getSelection().anchorNode.closest?.('h2')?.id), 'h2');
    assert.ok(await E(w, () => window.__escribiente.WD.goTo('bookmark', 'fin')));
    assert.equal(await E(w, () => window.__escribiente.WD.goTo('table', '1')), 1);
    log('Ir a (Ctrl+G): página, título, tabla y marcador');
    await setDoc('<p id="f1">Uno 12</p><p id="f2">Dos\tcon tabulador 7</p><p id="f3">Tres</p>'); await wait(200);
    await E(w, () => window.__shell.command('find')); await wait(200);
    const count = async (q) => { await w.fill('.findbar input', q); await wait(150); return E(w, () => document.querySelector('.findbar .count').textContent); };
    assert.match(await count('12^pDos'), /^1 (de|of) 1$/);
    assert.match(await count('^t'), /^1 (de|of) 1$/);
    assert.match(await count('^#'), /(de|of) 3$/);
    assert.match(await count('T^$es'), /^1 (de|of) 1$/);
    await count('^#');
    await E(w, () => document.querySelector('.findbar .hi-all').click()); await wait(200);
    // cada dígito queda resaltado y nada más
    assert.equal(await E(w, () => { const tw = document.createTreeWalker(document.getElementById('editor'), NodeFilter.SHOW_TEXT); let o = ''; while (tw.nextNode()) { const n = tw.currentNode; if (n.parentElement.closest('[style*="background"]')) o += n.nodeValue; } return o; }), '127');
    await E(w, () => document.querySelector('.findbar .rb:last-of-type')?.click());
    log('Buscar con caracteres especiales (^p, ^t, ^#, ^$) y resaltar todo');
  }

  if (part('voz')) {
    // ---------------------------------------------------------------- leer en voz alta (con un sintetizador simulado)
    await setDoc('<p id="v1">Hola mundo.</p><p id="v2">Segundo párrafo leído.</p>'); await wait(200);
    await E(w, () => {
      window.__spoken = [];
      const fake = { speaking: false, paused: false, getVoices: () => [{ name: 'Prueba ES', lang: 'es-MX' }], cancel() {}, pause() { this.paused = true; }, resume() { this.paused = false; },
        speak(u) { window.__spoken.push(u.text); setTimeout(() => { u.onboundary?.({ name: 'word', charIndex: 0, charLength: 4 }); setTimeout(() => u.onend?.(), 30); }, 30); } };
      Object.defineProperty(window, 'speechSynthesis', { value: fake, configurable: true });
      window.SpeechSynthesisUtterance = window.SpeechSynthesisUtterance || function (t) { this.text = t; };
    });
    await caretEnd(w, '#v1'); await E(w, () => { const r = document.createRange(); r.setStart(document.getElementById('v1').firstChild, 0); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); });
    await w.keyboard.press('Control+Alt+Space'); await wait(80);
    assert.ok(await E(w, () => !!document.querySelector('.readbar')), 'barra de lectura');
    await wait(400);
    assert.deepEqual(await E(w, () => window.__spoken), ['Hola mundo.', 'Segundo párrafo leído.']);
    assert.ok(await E(w, () => !document.querySelector('.readbar')), 'al terminar se cierra');
    log('Leer en voz alta (Ctrl+Alt+Espacio): lee desde el cursor párrafo por párrafo, resalta la palabra y se detiene al final');
  }

  if (part('a11y')) {
    // ---------------------------------------------------------------- comprobar accesibilidad
    await setDoc(`<h1>Informe</h1><h3 id="h3">Salto</h3><p><img id="ai" src="${IMG}" width="100"></p><table id="at"><tr><td>a</td><td>b</td></tr><tr><td>1</td><td>2</td></tr></table><p><a href="https://example.com">https://example.com</a></p><p><span style="color:#DDDDDD">Texto muy claro</span></p><p></p><p></p><p></p><p>Fin</p>`); await wait(300);
    await E(w, () => window.__shell.command('a11y')); await wait(300);
    const iss = await E(w, () => window.__escribiente.WD.checkAccessibility().map((x) => `${x.level}:${x.kind}`));
    for (const k of ['error:alt', 'error:table', 'warn:head', 'warn:link', 'warn:contrast', 'tip:space']) assert.ok(iss.includes(k), `falta ${k} en ${iss}`);
    assert.ok(await E(w, () => document.querySelectorAll('.a11y-panel .a11y-item').length >= 6));
    // «Usar la primera fila como encabezado» lo corrige
    await E(w, () => [...document.querySelectorAll('.a11y-panel .a11y-item .btn')].find((b) => /encabezado|header/i.test(b.textContent)).click()); await wait(500);
    assert.equal(await E(w, () => document.querySelectorAll('#at tr:first-child th').length), 2);
    assert.ok(!(await E(w, () => window.__escribiente.WD.checkAccessibility().some((x) => x.kind === 'table' && x.level === 'error'))));
    await E(w, () => window.__escribiente.WD.toggleA11y(false));
    log('Comprobar accesibilidad: texto alternativo, encabezados de tabla, niveles de título, vínculos, contraste y párrafos vacíos, con corrección rápida');
  }

  if (part('sec')) {
    // ---------------------------------------------------------------- saltos de sección con página propia
    const LONG = LOREM.repeat(2);
    await setDoc(`<p id="s1">Primera sección. ${LONG}</p><p id="s2">Fin de la primera.</p><p id="s3">Tabla ancha. ${LONG}</p><p id="s4">Más.</p>`); await wait(300);
    await caretEnd(w, '#s2');
    await E(w, () => window.__escribiente.SC.insertBreak('next')); await wait(300);
    // la sección 2 en horizontal, con márgenes estrechos y numeración en romanos desde i
    await E(w, () => { const SC = window.__escribiente.SC; SC.setSectionPage(1, { landscape: true, ml: 48, mr: 48 }); SC.applySection(1, { type: 'next', restart: true, start: 1, fmt: 'lowerRoman', linkH: false, header: 'Anexo {pagina}', linkF: true }); });
    await E(w, () => { window.__escribiente.state.pageNumbers = 'footer-center'; window.__escribiente.state.header = 'Informe'; window.__escribiente.paginate(); }); await wait(300);
    let st = await E(w, () => { const S = window.__escribiente.state; const sh = [...document.querySelectorAll('#pages .sheet, .pages .sheet')]; return { pages: S.pages, geo: S.pageGeo.map((g) => `${Math.round(g.w)}x${Math.round(g.h)}`), labels: S.pageLabels, hdr: sh.map((x) => x.querySelector('.hf.top')?.textContent || ''), s3w: Math.round(document.getElementById('s3').getBoundingClientRect().width), s1w: Math.round(document.getElementById('s1').getBoundingClientRect().width), s3page: window.__escribiente.IN.pageOfNode(document.getElementById('s3')) }; });
    console.log('  ', JSON.stringify(st));
    assert.equal(st.pages, 2); assert.deepEqual(st.geo, ['816x1056', '1056x816']); assert.deepEqual(st.labels, ['1', 'i']);
    assert.equal(st.s3page, 2); assert.ok(st.s3w > st.s1w + 300, 'el texto de la sección horizontal es más ancho');
    assert.match(st.hdr[0], /Informe/); assert.match(st.hdr[1], /Anexo i/);
    // página impar: agrega una página en blanco si hace falta
    await caretEnd(w, '#s3'); await E(w, () => window.__escribiente.SC.insertBreak('odd')); await wait(400);
    st = await E(w, () => ({ pages: window.__escribiente.state.pages, p4: window.__escribiente.IN.pageOfNode(document.getElementById('s4')) }));
    assert.deepEqual(st, { pages: 3, p4: 3 }, JSON.stringify(st));
    await E(w, () => window.__escribiente.SC.setBreakType(document.querySelectorAll('#editor > .sb')[1], 'cont')); await wait(300);
    assert.equal(await E(w, () => window.__escribiente.IN.pageOfNode(document.getElementById('s4'))), 2, 'continua: en la misma página');
    log('Saltos de sección: página siguiente con orientación, márgenes, numeración y encabezado propios; página impar y continua');
    // guardar y volver a abrir
    const snap = () => E(w, () => { const S = window.__escribiente.state; return { pages: S.pages, geo: S.pageGeo.map((g) => `${Math.round(g.w)}x${Math.round(g.h)}`).join(','), labels: S.pageLabels.join(','), types: [...document.querySelectorAll('#editor > .sb')].map((x) => x.dataset.type).join(','), hdr: [...document.querySelectorAll('.pages .sheet .hf.top')].map((x) => x.textContent).join('|') }; });
    const exp = await snap();
    for (const [ext, lab] of [['docx', 'Word'], ['odt', 'ODT']]) {
      await w.evaluate(async ([e, l]) => window.__shell.saveAsFormat(e, l), [ext, lab]); await wait(900);
      const file = path.join(out, `${UNTITLED}.${ext}`);
      const z = await JSZip.loadAsync(fs.readFileSync(file));
      if (ext === 'docx') { const d = await z.file('word/document.xml').async('string'); assert.match(d, /<w:pgSz[^>]*w:orient="landscape"/); assert.match(d, /<w:pgNumType[^>]*w:fmt="lowerRoman"[^>]*\/>|<w:pgNumType[^>]*w:start="1"[^>]*w:fmt="lowerRoman"/); assert.match(d, /<w:type w:val="continuous"\/>/); }
      else { const d = await z.file('styles.xml').async('string'); assert.match(d, /style:print-orientation="landscape"/); }
      await reopen(w, file); await wait(900);
      const r = await snap();
      assert.deepEqual(r, exp, `${ext}: ${JSON.stringify(r)}`);
      if (hasSoffice) {
        const lo = path.join(out, `lo-sec-${ext}`); fs.mkdirSync(lo, { recursive: true }); const to = ext === 'docx' ? 'odt' : 'docx';
        execFileSync('soffice', ['--headless', '--convert-to', to, '--outdir', lo, file], { stdio: 'ignore', timeout: 120000 });
        await reopen(w, path.join(lo, `${UNTITLED}.${to}`)); await wait(1000);
        const q = await snap();
        console.log(`  LibreOffice ${ext}→${to}: ${JSON.stringify(q)}`);
        assert.equal(q.geo, exp.geo, `LO ${ext}→${to} geometría`); assert.equal(q.labels, exp.labels, `LO ${ext}→${to} numeración`);
        await reopen(w, file); await wait(600);
      }
    }
    log(`Secciones se guardan en .docx y .odt${hasSoffice ? ' y sobreviven a LibreOffice' : ''}`);
  }
  if (part('cc')) {
    // ---------------------------------------------------------------- controles de contenido y restringir edición
    await setDoc('<p id="f1">Nombre: </p><p id="f2">Acepto: </p><p id="f3">País: </p><p id="f4">Fecha: </p><p id="f5">Texto libre.</p>'); await wait(200);
    const CCi = (sel, type) => E(w, ([s2, ty]) => { const ed = document.getElementById('editor'); ed.focus(); const el = document.querySelector(s2); const r = document.createRange(); r.selectNodeContents(el); r.collapse(false); getSelection().removeAllRanges(); getSelection().addRange(r); window.__escribiente.saveSelection(); const c = window.__escribiente.CC.insertControl(ty); return !!c; }, [sel, type]);
    for (const [s2, ty] of [['#f1', 'text'], ['#f2', 'check'], ['#f3', 'drop'], ['#f4', 'date']]) assert.ok(await CCi(s2, ty), ty);
    await E(w, () => { const c = document.querySelector('#f1 .cc'); c.dataset.title = 'Nombre'; c.dataset.tag = 'nombre'; const d = document.querySelector('#f3 .cc'); d.dataset.items = JSON.stringify([['México', 'MX'], ['España', 'ES']]); });
    assert.equal(await E(w, () => document.querySelector('#f1 .cc').dataset.empty), '1', 'marcador de posición');
    // escribir en el control de texto (el marcador se reemplaza)
    await w.click('#f1 .cc'); await w.keyboard.type('Ana López'); await wait(100);
    assert.equal(await E(w, () => document.querySelector('#f1 .cc').textContent.replace(/\u200B/g, '')), 'Ana López');
    // casilla y lista desplegable
    await w.click('#f2 .cc'); await wait(80);
    assert.deepEqual(await E(w, () => { const c = document.querySelector('#f2 .cc'); return [c.dataset.checked, c.textContent]; }), ['1', '☒']);
    await w.click('#f3 .cc'); await wait(120);
    assert.equal(await E(w, () => document.querySelectorAll('.dropdown .mi').length), 2);
    await E(w, () => [...document.querySelectorAll('.dropdown .mi')].find((b) => b.textContent === 'España').click()); await wait(80);
    assert.deepEqual(await E(w, () => { const c = document.querySelector('#f3 .cc'); return [c.dataset.value, c.textContent]; }), ['ES', 'España']);
    // selector de fecha
    await w.click('#f4 .cc'); await wait(120);
    await E(w, () => { const i = document.querySelector('.cc-datebox input'); i.value = '2026-12-17'; i.dispatchEvent(new Event('change')); }); await wait(80);
    await E(w, () => { const c = document.querySelector('#f4 .cc'); c.dataset.fmt = "d 'de' MMMM 'de' yyyy"; window.__escribiente.CC.render(c); });
    assert.match(await E(w, () => document.querySelector('#f4 .cc').textContent), EN ? /^17 de December de 2026$/ : /^17 de diciembre de 2026$/);
    log('Controles de contenido: texto con marcador de posición, casilla, lista desplegable y selector de fecha');
    // restringir edición: solo se llenan los campos
    await E(w, () => window.__escribiente.CC.protect('forms', 'secreto')); await wait(100);
    await caretEnd(w, '#f5'); await w.keyboard.type('XYZ'); await wait(80);
    assert.equal(await E(w, () => document.getElementById('f5').textContent), 'Texto libre.', 'fuera de los campos no se escribe');
    await E(w, () => window.__escribiente.onCommand('insertTable')); await wait(80);
    assert.equal(await E(w, () => document.querySelectorAll('#editor table').length), 0, 'los comandos de edición se bloquean');
    await w.click('#f2 .cc'); await wait(60);
    assert.equal(await E(w, () => document.querySelector('#f2 .cc').dataset.checked), '0', 'la casilla sí se puede marcar');
    await w.click('#f1 .cc'); await w.keyboard.press('End'); await w.keyboard.type(' R.'); await wait(80);
    assert.match(await E(w, () => document.querySelector('#f1 .cc').textContent), /Ana López R\.$/);
    // Tab pasa al siguiente campo
    await w.keyboard.press('Tab'); await wait(60);
    assert.ok(await E(w, () => { const s2 = getSelection(); const n = s2.anchorNode; const el = n && (n.nodeType === 3 ? n.parentElement : n); return !!(el?.closest?.('#f2') || el?.querySelector?.('#f2 .cc') || el?.id === 'f2'); }), 'Tab lleva a la casilla');
    assert.equal(await E(w, () => window.__escribiente.CC.unprotect('mala')), false);
    assert.ok(await E(w, () => !!window.__escribiente.state.protect));
    await E(w, () => window.__escribiente.CC.protect('forms', '')); await wait(50);
    log('Restringir edición (rellenando formularios): solo se llenan los campos, Tab avanza y la contraseña se comprueba');
    // guardar y volver a abrir
    const snap = () => E(w, () => ({ cc: [...document.querySelectorAll('#editor .cc')].map((c) => [c.dataset.cc, c.dataset.empty ? '' : c.textContent.replace(/\u200B/g, '').trim(), c.dataset.checked || '', c.dataset.value || '', c.dataset.date || '', c.dataset.title || ''].join(':')).join('|'), prot: window.__escribiente.state.protect?.mode || '' }));
    const exp = await snap();
    for (const [ext, lab] of [['docx', 'Word'], ['odt', 'ODT']]) {
      await w.evaluate(async ([e, l]) => window.__shell.saveAsFormat(e, l), [ext, lab]); await wait(900);
      const file = path.join(out, `${UNTITLED}.${ext}`);
      const z = await JSZip.loadAsync(fs.readFileSync(file));
      if (ext === 'docx') { const d = await z.file('word/document.xml').async('string'); for (const re of [/<w:sdt>/, /<w14:checkbox>/, /<w:dropDownList/, /<w:date w:fullDate="2026-12-17/, /<w:alias w:val="Nombre"\/>/]) assert.match(d, re); assert.match(await z.file('word/settings.xml').async('string'), /<w:documentProtection w:edit="forms" w:enforcement="1"\/>/); }
      else { const d = await z.file('content.xml').async('string'); assert.match(d, /<loext:content-control[^>]*loext:checkbox="true"/); assert.match(d, /loext:dropdown="true"/); }
      await reopen(w, file); await wait(900);
      assert.deepEqual(await snap(), exp, ext);
      if (hasSoffice) {
        const lo = path.join(out, `lo-cc-${ext}`); fs.mkdirSync(lo, { recursive: true }); const to = ext === 'docx' ? 'odt' : 'docx';
        execFileSync('soffice', ['--headless', '--convert-to', to, '--outdir', lo, file], { stdio: 'ignore', timeout: 120000 });
        await reopen(w, path.join(lo, `${UNTITLED}.${to}`)); await wait(1000);
        const q = await snap();
        console.log(`  LibreOffice ${ext}→${to}: ${JSON.stringify(q)}`);
        assert.equal(q.cc.split('|').map((c) => c.split(':').slice(0, 3).join(':')).join('|'), exp.cc.split('|').map((c) => c.split(':').slice(0, 3).join(':')).join('|'), `LO ${ext}→${to}`);
        await reopen(w, file); await wait(600);
      }
    }
    await E(w, () => window.__escribiente.CC.unprotect('')); 
    log(`Controles y protección se guardan en .docx y .odt${hasSoffice ? ' y sobreviven a LibreOffice' : ''}`);
  }
  if (part('vistas')) {
    // ---------------------------------------------------------------- vistas: borrador, web, esquema y varias páginas
    const LONG2 = LOREM.repeat(16);
    await setDoc(`<h1 id="hA">Capítulo A</h1><p id="a1">${LONG2}</p><h2 id="hA1">Sección A.1</h2><p id="a11">${LONG2}</p><h1 id="hB">Capítulo B</h1><p id="b1">${LONG2}</p>`); await wait(400);
    const pages0 = await E(w, () => window.__escribiente.state.pages);
    assert.ok(pages0 >= 2, `páginas: ${pages0}`);
    assert.ok(await E(w, () => !!document.querySelector('#editor > [data-push]')), 'en diseño de impresión hay empujes de página');
    await E(w, () => window.__shell.command('viewDraft')); await wait(300);
    assert.deepEqual(await E(w, () => ({ v: window.__escribiente.state.view, push: !!document.querySelector('#editor > [data-push]'), sheet: getComputedStyle(document.querySelector('.pages .sheet')).display })), { v: 'draft', push: false, sheet: 'none' });
    await E(w, () => window.__shell.command('viewWeb')); await wait(300);
    assert.ok(await E(w, () => document.getElementById('editor').offsetWidth > 700), 'diseño web: todo el ancho');
    log('Vistas Borrador y Diseño web: texto continuo sin páginas');
    await E(w, () => window.__shell.command('viewOutline')); await wait(300);
    assert.ok(await E(w, () => !document.getElementById('rtab-outline').hidden), 'pestaña Esquema');
    assert.deepEqual(await E(w, () => ['hA', 'a1', 'hA1', 'a11'].map((id) => document.getElementById(id).dataset.ol)), ['1', '0', '2', '0']);
    const inEl = (id) => E(w, (x) => { const el = document.getElementById(x); document.getElementById('editor').focus(); const r = document.createRange(); r.selectNodeContents(el); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); window.__escribiente.saveSelection(); }, id);
    const hidden = () => E(w, () => [...document.querySelectorAll('#editor > .ol-hide')].map((x) => x.id).join(','));
    await inEl('hA'); await E(w, () => window.__shell.command('olCollapse')); await wait(150);
    assert.equal(await hidden(), 'a1,hA1,a11', 'contraer A');
    await inEl('hB'); await E(w, () => window.__shell.command('olCollapse')); await wait(150);
    await E(w, () => window.__shell.command('olUp')); await wait(150);
    assert.equal(await E(w, () => [...document.querySelectorAll('#editor > *')].map((x) => x.id).join(',')), 'hB,b1,hA,a1,hA1,a11', 'mover B arriba con su contenido');
    await inEl('hA'); await E(w, () => window.__shell.command('olExpand')); await wait(150);
    await inEl('hB'); await E(w, () => window.__shell.command('olExpand')); await wait(150);
    assert.equal(await hidden(), '');
    // subir y bajar de nivel (con la ribbon y con el teclado)
    await inEl('hA1'); await E(w, () => window.__shell.command('olPromote')); await wait(100);
    assert.equal(await E(w, () => document.getElementById('hA1').tagName), 'H1');
    await w.keyboard.press('Alt+Shift+ArrowRight'); await wait(100);
    assert.equal(await E(w, () => document.getElementById('hA1').tagName), 'H2');
    await E(w, () => window.__shell.command('olBody')); await wait(100);
    assert.equal(await E(w, () => document.getElementById('hA1').tagName), 'P');
    await E(w, () => window.__shell.command('olPromote')); await wait(100);
    assert.equal(await E(w, () => document.getElementById('hA1').tagName), 'H1', 'texto → título del nivel anterior');
    await E(w, () => window.__escribiente.VW.setShowLevel(1)); await wait(100);
    assert.equal(await hidden(), 'b1,a1,a11', 'mostrar nivel 1');
    await E(w, () => window.__escribiente.VW.setShowLevel(9));
    log('Vista Esquema: niveles, contraer y expandir, mover con el contenido, subir y bajar de nivel, mostrar nivel');
    await E(w, () => window.__shell.command('olClose')); await wait(300);
    assert.deepEqual(await E(w, () => ({ v: window.__escribiente.state.view || 'print', ol: !!document.querySelector('#editor > [data-ol]'), tab: document.getElementById('rtab-outline').hidden })), { v: 'print', ol: false, tab: true });
    // varias páginas
    const n = await E(w, () => window.__shell.command('multiPage')); await wait(300);
    const cnt = await E(w, () => document.querySelectorAll('.mp-page').length);
    assert.equal(cnt, await E(w, () => window.__escribiente.state.pages)); assert.ok(cnt >= 2 && (n == null || n === cnt));
    await E(w, () => document.querySelectorAll('.mp-page')[1].click()); await wait(300);
    assert.ok(await E(w, () => !document.querySelector('.mp-wrap') && document.querySelector('.scroller').scrollTop > 200), 'clic en una página vuelve a editar en esa página');
    log('Varias páginas: vista previa de todas las páginas; clic para editar una');
  }
  if (part('diseno')) {
    // ---------------------------------------------------------------- temas, conjuntos de estilos, colores, fuentes y espaciado
    await setDoc('<p class="title" id="ti">Informe</p><h1 id="d1">Introducción</h1><p id="dp">Texto normal del documento con varias palabras.</p><h2 id="d2">Detalle</h2><blockquote id="dq">Una cita.</blockquote>'); await wait(200);
    await E(w, () => { const D = window.__escribiente.DZ; D.setTheme('elegante'); D.setSet('lineas'); D.setSpacing('doble'); }); await wait(300);
    const look = () => E(w, () => { const SEL = { d1: '#editor h1', dp: '#editor h1 + p', ti: '#editor > :first-child' }; const g = (id) => getComputedStyle(document.querySelector(SEL[id])); return { h1font: g('d1').fontFamily.split(',')[0].replace(/["']/g, ''), h1color: g('d1').color, h1border: g('d1').borderBottomStyle, pfont: g('dp').fontFamily.split(',')[0].replace(/["']/g, ''), plh: Math.round(parseFloat(g('dp').lineHeight) / parseFloat(g('dp').fontSize) * 10) / 10, title: g('ti').color }; });
    const exp = await look();
    assert.deepEqual(exp, { h1font: 'EB Garamond', h1color: 'rgb(142, 36, 96)', h1border: 'solid', pfont: 'EB Garamond', plh: 2, title: 'rgb(106, 27, 77)' });
    // la galería muestra los temas y marca el actual
    await E(w, () => document.body.append(window.__escribiente.DZ.themeGallery()));
    assert.equal(await E(w, () => document.querySelectorAll('.dz-gal .dz-card').length), 8);
    assert.equal(await E(w, () => document.querySelector('.dz-gal .dz-card.on')?.title), EN ? 'Elegant' : 'Elegante');
    await E(w, () => document.querySelector('.dz-gal').remove());
    await E(w, () => window.__escribiente.DZ.reset()); await wait(200);
    assert.notEqual(await E(w, () => getComputedStyle(document.querySelector('#editor h1')).fontFamily.split(',')[0].replace(/["']/g, '')), 'EB Garamond', 'restablecer');
    await E(w, () => { const D = window.__escribiente.DZ; D.setTheme('elegante'); D.setSet('lineas'); D.setSpacing('doble'); }); await wait(300);
    assert.deepEqual(await look(), exp);
    log('Diseño: temas (colores + fuentes), conjuntos de estilos y espaciado entre párrafos cambian los estilos del documento');
    for (const [ext, lab] of [['docx', 'Word'], ['odt', 'ODT']]) {
      await w.evaluate(async ([e, l]) => window.__shell.saveAsFormat(e, l), [ext, lab]); await wait(900);
      const file = path.join(out, `${UNTITLED}.${ext}`);
      const z = await JSZip.loadAsync(fs.readFileSync(file));
      if (ext === 'docx') { const st = await z.file('word/styles.xml').async('string'); const h1 = /<w:style [^>]*w:styleId="Heading1"[\s\S]*?<\/w:style>/.exec(st)?.[0] || ''; assert.match(h1, /EB Garamond/); assert.match(h1, /8E2460/i); assert.match(h1, /<w:pBdr>/); }
      await reopen(w, file); await wait(900);
      assert.deepEqual(await look(), exp, ext);
      assert.equal(await E(w, () => window.__escribiente.state.design?.set), 'lineas');
    }
    log('Diseño: se guarda en .docx y .odt como estilos del documento');
  }
  if (part('efectos')) {
    // ---------------------------------------------------------------- efectos de texto
    await setDoc('<p id="x1">Texto con efectos especiales aquí.</p><p id="x2">Otro párrafo.</p>'); await wait(200);
    const selWord = (id, a, b) => E(w, ([i, s0, s1]) => { const t0 = document.getElementById(i).firstChild; document.getElementById('editor').focus(); const r = document.createRange(); r.setStart(t0, s0); r.setEnd(t0, s1); getSelection().removeAllRanges(); getSelection().addRange(r); window.__escribiente.saveSelection(); }, [id, a, b]);
    await selWord('x1', 0, 5);
    await E(w, () => window.__escribiente.FXT.apply({ glow: { r: 6, color: 'rgba(103,92,220,0.6)' } })); await wait(80);
    await E(w, () => { const sp = [...document.querySelectorAll('#x1 span')].find((x) => x.textContent.replace(/\u200B/g, '') === 'Texto'); const r = document.createRange(); r.selectNodeContents(sp); getSelection().removeAllRanges(); getSelection().addRange(r); window.__escribiente.saveSelection(); });
    await E(w, () => window.__escribiente.FXT.apply({ shadow: { dx: 2, dy: 2, blur: 3, color: 'rgba(0,0,0,0.45)' }, outline: { w: 0.75, color: '#2F2496' } })); await wait(80);
    const fx1 = () => E(w, () => { const sp = [...document.querySelectorAll('#editor span')].find((x) => x.textContent.startsWith('Texto') && x.style.textShadow); return sp ? window.__escribiente.FXT.fxOf(sp.style) : null; });
    const f1 = await fx1();
    assert.ok(f1?.glow && f1?.shadow && f1?.outline, JSON.stringify(f1));
    assert.equal(f1.shadow.dx, 2); assert.equal(f1.glow.r, 6);
    // panel de la ribbon
    await E(w, () => document.body.append(window.__escribiente.FXT.panel()));
    assert.ok(await E(w, () => document.querySelectorAll('.fx-panel .fx-s').length) >= 30);
    await E(w, () => document.querySelector('.fx-panel').remove());
    await selWord('x2', 0, 4); await E(w, () => window.__escribiente.FXT.applyPreset(4)); await wait(80);
    assert.ok(await E(w, () => { const sp = [...document.querySelectorAll('#x2 span')].find((x) => x.style.backgroundImage); return !!sp && /gradient/.test(sp.style.backgroundImage); }), 'degradado');
    log('Efectos de texto: iluminado, sombra y contorno combinados; estilos prediseñados con relleno degradado');
    await w.evaluate(async () => window.__shell.saveAsFormat('docx', 'Word')); await wait(900);
    const file = path.join(out, `${UNTITLED}.docx`);
    const d = await (await JSZip.loadAsync(fs.readFileSync(file))).file('word/document.xml').async('string');
    for (const re of [/<w14:glow w14:rad="57150"><w14:srgbClr w14:val="675CDC"><w14:alpha w14:val="40000"\/>/, /<w14:shadow [^>]*w14:dir="2700000"/, /<w14:textOutline w14:w="9525"/, /<w14:textFill><w14:gradFill>/]) assert.match(d, re);
    assert.ok(!/\uE050/.test(d), 'sin marcas');
    await reopen(w, file); await wait(900);
    const f2 = await fx1();
    assert.deepEqual({ g: f2?.glow?.r, s: [f2?.shadow?.dx, f2?.shadow?.dy, f2?.shadow?.blur], o: f2?.outline?.w }, { g: 6, s: [2, 2, 3], o: 0.75 }, JSON.stringify(f2));
    assert.ok(await E(w, () => [...document.querySelectorAll('#editor span')].some((x) => /gradient/.test(x.style.backgroundImage))), 'degradado al reabrir');
    log('Efectos de texto: se guardan en .docx como efectos de Word 2010 y se leen igual');
  }
  if (part('graficos')) {
    // ---------------------------------------------------------------- gráficos editables
    await setDoc('<p id="g0">Ventas del trimestre:</p><p id="g1"><br></p>'); await wait(200);
    await E(w, () => { const p = document.getElementById('g1'); document.getElementById('editor').focus(); const r = document.createRange(); r.setStart(p, 0); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); window.__escribiente.saveSelection(); });
    await E(w, () => { window.__shell.command('chart'); }); await wait(500);
    assert.ok(await E(w, () => !!document.querySelector('.gx-grid') && !!document.querySelector('.gx-prev svg')), 'cuadro de datos con vista previa');
    // datos nuevos: se pegan desde una hoja (tabuladores)
    await E(w, () => {
      const inp = document.querySelector('.gx-grid tr:first-child td:first-child input'); inp.focus();
      const dt = new DataTransfer(); dt.setData('text/plain', '\tNorte\tSur\nEne\t10\t14\nFeb\t12\t18\nMar\t9\t20');
      inp.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
    });
    await E(w, () => { const tt = document.querySelector('.gx-dlg input[name=title]'); tt.value = 'Ventas por región'; tt.dispatchEvent(new Event('input', { bubbles: true })); });
    assert.equal(await E(w, () => document.querySelectorAll('.gx-grid tr').length), 5, 'filas tras pegar (4 categorías y encabezado)');
    // quita la cuarta categoría que traía el ejemplo
    await E(w, () => [...document.querySelectorAll('.gx-tools .btn')][1].click());
    await E(w, () => [...document.querySelectorAll('.gx-tools .btn')][3].click()); // quita la tercera serie del ejemplo
    await E(w, () => [...document.querySelectorAll('.modal footer .btn')].pop().click()); await wait(400);
    const model = () => E(w, () => { const g = document.querySelector('#editor img.chart'); return g ? JSON.parse(g.dataset.chart) : null; });
    const exp = { type: 'column', title: 'Ventas por región', cats: ['Ene', 'Feb', 'Mar'], series: [{ name: 'Norte', values: [10, 12, 9] }, { name: 'Sur', values: [14, 18, 20] }] };
    assert.deepEqual(await model(), exp);
    assert.ok(await E(w, () => document.querySelector('#editor img.chart').src.startsWith('data:image/svg+xml')), 'imagen SVG');
    // pestaña contextual y cambio de tipo
    await E(w, () => window.__escribiente.IM && document.querySelector('#editor img.chart').click()); await wait(200);
    await E(w, () => { const g = document.querySelector('#editor img.chart'); const m = JSON.parse(g.dataset.chart); m.type = 'line'; window.__escribiente.GX.rerender(g, m); });
    assert.equal((await model()).type, 'line');
    await E(w, () => { const g = document.querySelector('#editor img.chart'); const m = JSON.parse(g.dataset.chart); m.type = 'column'; window.__escribiente.GX.rerender(g, m); });
    log('Gráficos: insertar con hoja de datos (pegar celdas, agregar y quitar series), vista previa y cambio de tipo');
    for (const [ext, lab] of [['docx', 'Word'], ['odt', 'ODT']]) {
      await w.evaluate(async ([e, l]) => window.__shell.saveAsFormat(e, l), [ext, lab]); await wait(1000);
      const file = path.join(out, `${UNTITLED}.${ext}`);
      const z = await JSZip.loadAsync(fs.readFileSync(file));
      if (ext === 'docx') {
        const d = await z.file('word/document.xml').async('string');
        assert.match(d, /<c:chart [^>]*r:id="rIdEscChart0"\/>/); assert.ok(!/EscChart0"/.test(d.replace(/rIdEscChart0/g, '')), 'sin nombre provisional');
        const cx = await z.file('word/charts/chart1.xml').async('string');
        for (const re of [/<c:bar3DChart><c:barDir val="col"\/>/, /<c:v>Norte<\/c:v>/, /<c:v>20<\/c:v>/, /Ventas por región/, /<c:externalData r:id="rId1">/]) assert.match(cx, re);
        assert.match(await z.file('[Content_Types].xml').async('string'), /drawingml\.chart\+xml/);
        assert.ok(z.file('word/embeddings/Hoja_de_datos1.xlsx'), 'libro incrustado');
        const xz = await JSZip.loadAsync(await z.file('word/embeddings/Hoja_de_datos1.xlsx').async('uint8array'));
        assert.match(await xz.file('xl/worksheets/sheet1.xml').async('string'), /<c r="C4"><v>20<\/v><\/c>/);
      }
      await reopen(w, file); await wait(1000);
      assert.deepEqual(await model(), exp, ext);
      if (hasSoffice && ext === 'docx') {
        // LibreOffice abre el gráfico de Word y lo vuelve a guardar: sus datos se leen de la caché
        const lo = path.join(out, 'lo-chart'); fs.mkdirSync(lo, { recursive: true });
        execFileSync('soffice', ['--headless', '--convert-to', 'odt', '--outdir', lo, file], { stdio: 'ignore', timeout: 120000 });
        const odt = path.join(lo, `${UNTITLED}.odt`);
        const oz = await JSZip.loadAsync(fs.readFileSync(odt));
        assert.ok(Object.keys(oz.files).some((f) => /^Object \d+\/content\.xml$/.test(f) || /\/content\.xml$/.test(f) && f !== 'content.xml'), 'LibreOffice lo convirtió en gráfico nativo');
        fs.mkdirSync(path.join(lo, 'b'), { recursive: true });
        execFileSync('soffice', ['--headless', '--convert-to', 'docx', '--outdir', path.join(lo, 'b'), odt], { stdio: 'ignore', timeout: 120000 });
        await reopen(w, path.join(lo, 'b', `${UNTITLED}.docx`)); await wait(1000);
        const q = await model();
        console.log(`  LibreOffice docx→odt→docx: ${JSON.stringify(q)}`);
        assert.deepEqual({ c: q?.cats, s: q?.series.map((x) => [x.name, x.values]) }, { c: exp.cats, s: exp.series.map((x) => [x.name, x.values]) }, 'datos tras LibreOffice');
        assert.equal(q.title, exp.title);
        await reopen(w, file); await wait(700);
      }
    }
    log(`Gráficos: se guardan en .docx como gráficos nativos con su libro de datos y en .odt, y se vuelven a editar${hasSoffice ? '; sobreviven a LibreOffice' : ''}`);
  }
  if (part('espacio')) {
    // ---------------------------------------------------------------- espacio después del párrafo (Intro) y Mayús+Intro
    await setDoc('<p id="e1">Primera línea</p><p id="e2">Segunda línea</p>'); await wait(200);
    const mb = () => E(w, () => parseFloat(getComputedStyle(document.getElementById('e1')).marginBottom));
    assert.ok(await mb() > 5, 'Normal deja espacio después');
    await E(w, () => { const r = document.createRange(); r.selectNodeContents(document.getElementById('e1')); getSelection().removeAllRanges(); getSelection().addRange(r); window.__escribiente.saveSelection(); });
    await w.click('#rtab-home').catch(() => {}); await wait(200);
    await E(w, () => window.__escribiente.saveSelection()); 
    await w.click('[data-cmd="lineSpacing"]:visible'); await wait(300);
    const labels = await E(w, () => [...document.querySelectorAll('.dropdown .mi')].map((x) => x.textContent.trim()));
    const QS = labels.find((x) => /^(Quitar espacio después del párrafo|Remove Space After Paragraph)$/.test(x));
    assert.ok(QS, JSON.stringify(labels));
    await E(w, () => [...document.querySelectorAll('.dropdown .mi')].find((x) => /^(Quitar espacio después del párrafo|Remove Space After Paragraph)$/.test(x.textContent.trim())).click()); await wait(200);
    assert.equal(await mb(), 0);
    await w.evaluate(async () => window.__shell.saveAsFormat('docx', 'Word')); await wait(900);
    const file = path.join(out, `${UNTITLED}.docx`);
    const d = await (await JSZip.loadAsync(fs.readFileSync(file))).file('word/document.xml').async('string');
    assert.match(d, /<w:spacing [^>]*w:after="0"/);
    await reopen(w, file); await wait(800);
    assert.equal(await E(w, () => parseFloat(getComputedStyle(document.querySelector('#editor p')).marginBottom)), 0, 'se conserva al reabrir');
    // Mayús+Intro: salto de línea dentro del mismo párrafo (sin espacio extra)
    await setDoc('<p id="e3">Línea uno</p>'); await wait(200);
    await E(w, () => { const n = document.getElementById('e3').firstChild; const r = document.createRange(); r.setStart(n, n.length); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); document.getElementById('editor').focus(); });
    await w.keyboard.press('Shift+Enter'); await w.keyboard.type('Línea dos');
    assert.deepEqual(await E(w, () => ({ ps: document.querySelectorAll('#editor p').length, br: !!document.querySelector('#e3 br') })), { ps: 1, br: true });
    log('Interlineado: quitar o agregar el espacio después del párrafo (se guarda en .docx); Mayús+Intro hace salto de línea');
  }
  // @@MAS@@
  await closeApp('escribiente'); await wait(600);
  assert.deepEqual(pageErrors, [], `errores en las ventanas:\n${pageErrors.join('\n')}`);
  console.log('\nTodas las pruebas de Escribiente 0.18 pasaron.');
} catch (e) {
  console.error('✘', e);
  process.exitCode = 1;
} finally {
  await app.close();
}
