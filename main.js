// Mi Oficina MX — proceso principal de Electron
// Copyright (C) 2026 Santiago Miguel <chago2850@gmail.com>
//
// Este programa es software libre: puedes redistribuirlo y/o modificarlo bajo los
// términos de la Licencia Pública General GNU publicada por la Free Software
// Foundation, ya sea la versión 3 de la Licencia o (a tu elección) cualquier
// versión posterior. Se distribuye SIN NINGUNA GARANTÍA. Ver el archivo LICENSE.
//
// Sin telemetría, sin cuentas, sin red.

const { app, BrowserWindow, ipcMain, dialog, Menu, shell, protocol, Tray, nativeImage, screen, session } = require('electron');
const path = require('path');
const fs = require('fs/promises');
const fss = require('fs');

const isMac = process.platform === 'darwin';
const ROOT = __dirname;
const TEST_DIR = process.env.OFICINA_TEST_DIR || null;
if (TEST_DIR) process.env.PAPELPDF_TEST_DIR = TEST_DIR;

const papel = require('./main/papelpdf');
const i18n = require('./main/i18n');
const ORT = require('./main/ortografia');
i18n.patchElectron({ Menu, dialog });

// ---------------------------------------------------------------- apps
const APPS = {
  escribiente: {
    name: 'Escribiente', color: '#5B48E8', bg: '#F3F1FB',
    exts: ['docx', 'odt', 'doc', 'rtf', 'txt', 'html', 'htm', 'md'],
    saveExt: 'docx', saveName: 'Documento de texto',
  },
  calcula: {
    name: 'Calcula Datos', color: '#0E9C74', bg: '#F0F8F5',
    exts: ['xlsx', 'xlsm', 'ods', 'csv', 'tsv'],
    saveExt: 'xlsx', saveName: 'Libro de hojas de cálculo',
  },
  impresiona: {
    name: 'Impresiona', color: '#DC3A63', bg: '#FBF1F3',
    exts: ['pptx', 'odp'],
    saveExt: 'pptx', saveName: 'Presentación',
  },
  papelpdf: { name: 'PapelPDF', exts: ['pdf'] },
};
const appForFile = (p) => {
  const ext = path.extname(p).slice(1).toLowerCase();
  return Object.keys(APPS).find((k) => APPS[k].exts.includes(ext)) || null;
};

// ---------------------------------------------------------------- protocolo app://
protocol.registerSchemesAsPrivileged([
  { scheme: 'app', privileges: { standard: true, secure: true, supportFetchAPI: true, corsEnabled: true, stream: true } },
]);
const MIME = {
  '.html': 'text/html; charset=utf-8', '.js': 'text/javascript', '.mjs': 'text/javascript', '.css': 'text/css',
  '.json': 'application/json', '.wasm': 'application/wasm', '.png': 'image/png', '.svg': 'image/svg+xml',
  '.gz': 'application/gzip', '.bcmap': 'application/octet-stream', '.pfb': 'application/octet-stream',
  '.ttf': 'font/ttf', '.woff2': 'font/woff2', '.jpg': 'image/jpeg',
};
// Complementos instalados por el usuario: se sirven desde la carpeta de datos con una política de
// seguridad propia y la API MiOficina agregada; la app los abre en un iframe aislado (sandbox).
const addinsDir = () => path.join(app.getPath('userData'), 'complementos');
const ADDIN_CSP = "default-src 'self' app:; script-src 'self' app: 'unsafe-inline'; style-src 'self' app: 'unsafe-inline'; img-src * data: blob:; font-src * data:; connect-src https: data: blob:; media-src * data: blob:; frame-src 'none'; object-src 'none'; base-uri 'none'";
async function serveAddin(rel) {
  const base = addinsDir();
  const file = path.normalize(path.join(base, rel.replace(/^complementos\//, '')));
  if (!file.startsWith(base + path.sep)) return new Response('Prohibido', { status: 403 });
  try {
    let data = await fs.readFile(file);
    const ext = path.extname(file).toLowerCase();
    if (ext === '.html' || ext === '.htm') {
      const html = data.toString('utf8'); const tag = '<script src="app://suite/apps/shared/addin-api.js"></script>';
      data = Buffer.from(/<head[^>]*>/i.test(html) ? html.replace(/<head[^>]*>/i, (m) => `${m}\n${tag}`) : `${tag}\n${html}`, 'utf8');
    }
    return new Response(data, { headers: { 'content-type': MIME[ext] || 'application/octet-stream', 'content-security-policy': ADDIN_CSP } });
  } catch { return new Response('No encontrado', { status: 404 }); }
}
function registerAppProtocol() {
  protocol.handle('app', async (req) => {
    const url = new URL(req.url);
    const rel = decodeURIComponent(url.pathname).replace(/^\/+/, '');
    if (rel.startsWith('complementos/')) return serveAddin(rel);
    const file = path.normalize(path.join(ROOT, rel));
    if (!file.startsWith(ROOT + path.sep)) return new Response('Prohibido', { status: 403 });
    try {
      const data = await fs.readFile(file);
      return new Response(data, { headers: { 'content-type': MIME[path.extname(file).toLowerCase()] || 'application/octet-stream' } });
    } catch {
      return new Response('No encontrado', { status: 404 });
    }
  });
}

// ---------------------------------------------------------------- archivos pasados por el sistema
const fileArgs = (argv) => argv.slice(app.isPackaged ? 1 : 2).filter((a) => !a.startsWith('-') && appForFile(a) && fss.existsSync(a));
let pendingFiles = fileArgs(process.argv);
let ready = false;

// Actualizaciones: si ya hay una copia abierta de una versión más antigua, esa copia se cierra
// y esta toma su lugar (antes, al instalar una versión nueva con la vieja abierta, seguía la vieja).
const newer = (a, b) => { const x = String(a || '').split('.').map(Number); const y = String(b || '').split('.').map(Number); for (let i = 0; i < 3; i++) { if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) > (y[i] || 0); } return false; };
let gotLock = app.requestSingleInstanceLock({ version: app.getVersion() });
if (!gotLock) {
  const until = Date.now() + 4000; const pause = new Int32Array(new SharedArrayBuffer(4));
  while (!gotLock && Date.now() < until) { Atomics.wait(pause, 0, 0, 250); gotLock = app.requestSingleInstanceLock({ version: app.getVersion() }); }
}
if (!gotLock) {
  app.quit();
} else {
  app.on('second-instance', (_e, argv, _cwd, data) => {
    if (data?.version && newer(data.version, app.getVersion())) { app.quit(); return; }
    const files = fileArgs(argv);
    if (files.length) files.forEach((f) => openApp(appForFile(f), f));
    else showLauncher();
  });
}
// macOS: si la app se reemplazó en disco por otra versión mientras seguía abierta, se reinicia sola
function replacedOnDisk() {
  if (process.platform !== 'darwin' || !app.isPackaged) return false;
  try {
    const plist = fss.readFileSync(path.join(process.resourcesPath, '..', 'Info.plist'), 'utf8');
    const v = /<key>CFBundleShortVersionString<\/key>\s*<string>([^<]+)<\/string>/.exec(plist)?.[1];
    if (v && v !== app.getVersion()) { app.relaunch(); app.quit(); return true; }
  } catch { /* sin Info.plist */ }
  return false;
}
app.on('open-file', (e, file) => {
  e.preventDefault();
  if (ready) openApp(appForFile(file), file); else pendingFiles.push(file);
});

// ---------------------------------------------------------------- Launcher (dona)
let launcher = null;
let tray = null;
let quitting = false;

function createLauncher({ minimized = false } = {}) {
  const size = 440;
  const { workArea } = screen.getPrimaryDisplay();
  launcher = new BrowserWindow({
    width: size, height: size + 60,
    x: Math.round(workArea.x + (workArea.width - size) / 2),
    y: Math.round(workArea.y + (workArea.height - size) / 2),
    frame: false, transparent: true, resizable: false, maximizable: false, fullscreenable: false,
    hasShadow: false, backgroundColor: '#00000000', show: false, skipTaskbar: false,
    title: 'Mi Oficina MX',
    icon: path.join(ROOT, 'build', 'icon.png'),
    webPreferences: {
      preload: path.join(ROOT, 'preload', 'launcher.js'),
      contextIsolation: true, nodeIntegration: false, sandbox: true,
    },
  });
  launcher.loadURL(i18n.withLang('app://suite/apps/launcher/index.html'));
  launcher.once('ready-to-show', () => { if (minimized) launcher.minimize(); else launcher.show(); });
  launcher.on('close', async (e) => {
    if (quitting) return;
    // Cerrar la dona cierra la suite: primero las apps (cada una pregunta si hay cambios sin guardar).
    e.preventDefault();
    await quitSuite();
  });
  launcher.on('closed', () => { launcher = null; });
}

function showLauncher() {
  if (!launcher) { createLauncher(); return; }
  if (launcher.isMinimized()) launcher.restore();
  launcher.show();
  launcher.focus();
  launcher.webContents.send('launcher:restored');
}

function minimizeLauncher() {
  if (!launcher || launcher.isDestroyed()) return;
  launcher.webContents.send('launcher:minimizing');
  // En Linux algunos gestores de ventanas no minimizan ventanas sin marco: se oculta y queda la bandeja.
  launcher.minimize();
  // Sin gestor de ventanas que minimice (algunos escritorios Linux), se oculta y la bandeja o el menú la vuelven a mostrar.
  setTimeout(() => { if (launcher && !launcher.isDestroyed() && !launcher.isMinimized() && appWindows().length) launcher.hide(); }, 400);
}

function appWindows() {
  return BrowserWindow.getAllWindows().filter((w) => w.__app && !w.isDestroyed());
}

function onAppWindowClosed() {
  // La dona vuelve cuando se cierra la última app.
  setTimeout(() => {
    if (quitting) return;
    if (appWindows().length === 0) showLauncher();
    broadcastRunning();
  }, 50);
}

function broadcastRunning() {
  if (!launcher || launcher.isDestroyed()) return;
  const running = [...new Set(appWindows().map((w) => w.__app))];
  launcher.webContents.send('launcher:running', running);
}

async function quitSuite() {
  const wins = appWindows();
  for (const w of wins) {
    if (w.isDestroyed()) continue;
    const closed = new Promise((res) => w.once('closed', () => res(true)));
    w.close();
    // Si el usuario cancela en el diálogo de cambios sin guardar, la ventana sigue viva.
    const ok = await Promise.race([closed, new Promise((res) => setTimeout(() => res(false), 60000))]);
    if (!ok || !w.isDestroyed()) return false;
  }
  quitting = true;
  app.quit();
  return true;
}

function createTray() {
  try {
    const img = nativeImage.createFromPath(path.join(ROOT, 'build', 'icons', isMac ? '16x16.png' : '32x32.png'));
    tray = new Tray(img);
    tray.setToolTip('Mi Oficina MX');
    const menu = Menu.buildFromTemplate([
      { label: 'Mostrar Mi Oficina MX', click: () => showLauncher() },
      { type: 'separator' },
      { label: 'Escribiente', click: () => openApp('escribiente') },
      { label: 'Calcula Datos', click: () => openApp('calcula') },
      { label: 'Impresiona', click: () => openApp('impresiona') },
      { label: 'PapelPDF', click: () => openApp('papelpdf') },
      { type: 'separator' },
      { label: 'Salir', click: () => quitSuite() },
    ]);
    tray.setContextMenu(menu);
    tray.on('click', () => showLauncher());
  } catch { tray = null; }
}

// ---------------------------------------------------------------- ventanas de las apps
function openApp(id, filePath) {
  if (!id || !APPS[id]) return null;
  let win;
  if (id === 'papelpdf') {
    win = papel.openPath(filePath, { onClosed: onAppWindowClosed });
  } else if (!filePath) {
    // Desde la dona: si la app ya está abierta, se enfoca en vez de abrir otra.
    const existing = appWindows().find((w) => w.__app === id);
    if (existing) {
      if (existing.isMinimized()) existing.restore();
      if (!existing.isVisible()) existing.show();
      existing.focus();
      win = existing;
    } else win = createOfficeWindow(id, null);
  } else {
    win = createOfficeWindow(id, filePath);
  }
  minimizeLauncher();
  setTimeout(broadcastRunning, 200);
  return win;
}

function createOfficeWindow(id, filePath) {
  const meta = APPS[id];
  const { workArea } = screen.getPrimaryDisplay();
  const win = new BrowserWindow({
    width: Math.min(1400, workArea.width), height: Math.min(900, workArea.height),
    minWidth: 860, minHeight: 560,
    title: meta.name, backgroundColor: meta.bg, show: false,
    icon: path.join(ROOT, 'build', 'apps', `${id}.png`),
    webPreferences: {
      preload: path.join(ROOT, 'preload', 'office.js'),
      contextIsolation: true, nodeIntegration: false, sandbox: true, spellcheck: true,
    },
  });
  win.__app = id;
  win.__dirty = false;
  win.__filePath = filePath || null;
  win.__menu = buildOfficeMenu(win, id);
  if (isMac) { win.on('focus', () => Menu.setApplicationMenu(win.__menu)); Menu.setApplicationMenu(win.__menu); } else win.setMenu(win.__menu);
  win.webContents.session.setSpellCheckerLanguages?.(['es-MX', 'es', 'en-US'].filter((l) => win.webContents.session.availableSpellCheckerLanguages?.includes(l)));
  win.loadURL(i18n.withLang(`app://suite/apps/${id}/index.html`));
  win.once('ready-to-show', () => { win.show(); if (TEST_DIR) win.blur(); });
  win.webContents.on('did-finish-load', () => { if (filePath) win.webContents.send('open-path', filePath); });
  win.webContents.setWindowOpenHandler(({ url }) => { if (/^https?:|^mailto:/.test(url)) shell.openExternal(url); return { action: 'deny' }; });
  win.webContents.on('will-navigate', (e, url) => { if (!url.startsWith('app://')) e.preventDefault(); });
  win.webContents.on('context-menu', (_e, params) => editContextMenu(win, params));
  win.on('close', async (e) => {
    if (win.__forceClose) return;
    if (!win.__dirty || TEST_DIR) { cleanupRecovery(win); return; }
    e.preventDefault();
    const { response } = await dialog.showMessageBox(win, {
      type: 'warning', buttons: ['Guardar', 'No guardar', 'Cancelar'], defaultId: 0, cancelId: 2,
      message: i18n.t('¿Guardar los cambios en "{0}"?').replace('{0}', win.__docName || i18n.t('Sin título')),
      detail: 'Si no los guardas, se perderán.',
    });
    if (response === 2) return;
    if (response === 0) {
      const saved = await win.webContents.executeJavaScript('window.__oficinaSave ? window.__oficinaSave() : false').catch(() => false);
      if (!saved) return;
    }
    cleanupRecovery(win);
    win.__forceClose = true;
    win.close();
  });
  win.on('closed', onAppWindowClosed);
  return win;
}

function editContextMenu(win, p) {
  const items = [];
  if (p.misspelledWord) {
    // sugerencias del diccionario propio de español (el corrector de macOS y Windows no da en español)
    let own = []; try { own = ORT.suggest(p.misspelledWord); } catch (e) { console.warn('[ortografía]', e.message); }
    const sugs = [...new Set([...own, ...(p.dictionarySuggestions || [])])].slice(0, 6);
    sugs.forEach((s) => items.push({ label: s, click: () => win.webContents.replaceMisspelling(s) }));
    if (!sugs.length) items.push({ label: i18n.t('Sin sugerencias'), enabled: false });
    items.push({ label: i18n.t('Agregar al diccionario'), click: () => { win.webContents.session.addWordToSpellCheckerDictionary(p.misspelledWord); ORT.addWord(p.misspelledWord); } });
    items.push({ type: 'separator' });
  }
  if (p.isEditable || p.selectionText) {
    items.push(
      { role: 'cut', label: 'Cortar', enabled: p.editFlags.canCut },
      { role: 'copy', label: 'Copiar', enabled: p.editFlags.canCopy },
      { role: 'paste', label: 'Pegar', enabled: p.editFlags.canPaste },
      { role: 'pasteAndMatchStyle', label: 'Pegar solo texto', enabled: p.editFlags.canPaste },
    );
  }
  if (items.length) Menu.buildFromTemplate(items).popup({ window: win });
}

function buildOfficeMenu(win, id) {
  const send = (cmd) => { if (!win.isDestroyed()) win.webContents.send('menu', cmd); };
  const meta = APPS[id];
  const extra = {
    escribiente: [
      { label: 'Insertar', submenu: [
        { label: 'Tabla…', click: () => send('insertTable') },
        { label: 'Imagen…', click: () => send('insertImage') },
        { label: 'Vínculo…', accelerator: 'CmdOrCtrl+K', click: () => send('insertLink') },
        { label: 'Salto de página', accelerator: 'CmdOrCtrl+Return', click: () => send('pageBreak') },
      ] },
      { label: 'Formato', submenu: [
        { label: 'Negrita', accelerator: 'CmdOrCtrl+B', click: () => send('bold') },
        { label: 'Cursiva', accelerator: 'CmdOrCtrl+I', click: () => send('italic') },
        { label: 'Subrayado', accelerator: 'CmdOrCtrl+U', click: () => send('underline') },
        { type: 'separator' },
        { label: 'Configurar página…', click: () => send('pageSetup') },
      ] },
    ],
    calcula: [
      { label: 'Insertar', submenu: [
        { label: 'Gráfico…', click: () => send('insertChart') },
        { label: 'Función…', accelerator: 'Shift+F3', click: () => send('insertFunction') },
        { label: 'Hoja nueva', accelerator: 'Shift+F11', click: () => send('newSheet') },
      ] },
      { label: 'Datos', submenu: [
        { label: 'Ordenar A → Z', click: () => send('sortAsc') },
        { label: 'Ordenar Z → A', click: () => send('sortDesc') },
        { label: 'Filtro', accelerator: 'CmdOrCtrl+Shift+L', click: () => send('filter') },
      ] },
    ],
    impresiona: [
      { label: 'Diapositiva', submenu: [
        { label: 'Nueva diapositiva', accelerator: 'CmdOrCtrl+M', click: () => send('newSlide') },
        { label: 'Duplicar diapositiva', accelerator: 'CmdOrCtrl+D', click: () => send('duplicateSlide') },
        { type: 'separator' },
        { label: 'Presentar desde el principio', accelerator: 'F5', click: () => send('present') },
        { label: 'Presentar desde la actual', accelerator: 'Shift+F5', click: () => send('presentCurrent') },
      ] },
    ],
  }[id] || [];
  return Menu.buildFromTemplate([
    ...(isMac ? [{ role: 'appMenu', label: 'Mi Oficina MX' }] : []),
    { label: 'Archivo', submenu: [
      { label: 'Nuevo', accelerator: 'CmdOrCtrl+N', click: () => send('new') },
      { label: 'Abrir…', accelerator: 'CmdOrCtrl+O', click: () => send('open') },
      { type: 'separator' },
      { label: 'Guardar', accelerator: 'CmdOrCtrl+S', click: () => send('save') },
      { label: 'Guardar como…', accelerator: 'CmdOrCtrl+Shift+S', click: () => send('saveAs') },
      { label: 'Exportar como PDF…', accelerator: 'CmdOrCtrl+Shift+E', click: () => send('exportPdf') },
      { label: 'Exportar directamente como PDF', click: () => send('exportPdfDirect') },
      { type: 'separator' },
      { label: 'Vista previa de impresión', accelerator: 'CmdOrCtrl+Shift+O', click: () => send('printPreview') },
      { label: 'Imprimir…', accelerator: 'CmdOrCtrl+P', click: () => send('print') },
      { type: 'separator' },
      { label: 'Propiedades…', click: () => send('docProperties') },
      { label: 'Opciones…', click: () => send('options') },
      { type: 'separator' },
      { label: 'Mostrar Mi Oficina MX', click: () => showLauncher() },
      { label: 'Cerrar ventana', accelerator: 'CmdOrCtrl+W', click: () => win.close() },
    ] },
    { label: 'Editar', submenu: [
      { label: 'Deshacer', accelerator: 'CmdOrCtrl+Z', click: () => send('undo') },
      { label: 'Rehacer', accelerator: isMac ? 'Cmd+Shift+Z' : 'Ctrl+Y', click: () => send('redo') },
      { type: 'separator' },
      { role: 'cut', label: 'Cortar' }, { role: 'copy', label: 'Copiar' }, { role: 'paste', label: 'Pegar' },
      { label: 'Seleccionar todo', accelerator: 'CmdOrCtrl+A', click: () => send('selectAll') },
      { type: 'separator' },
      { label: 'Buscar…', accelerator: 'CmdOrCtrl+F', click: () => send('find') },
      { label: 'Reemplazar…', accelerator: 'CmdOrCtrl+H', click: () => send('replace') },
    ] },
    ...extra,
    { label: 'Ver', submenu: [
      { label: 'Acercar', accelerator: 'CmdOrCtrl+=', click: () => send('zoomIn') },
      { label: 'Alejar', accelerator: 'CmdOrCtrl+-', click: () => send('zoomOut') },
      { label: 'Tamaño real', accelerator: 'CmdOrCtrl+0', click: () => send('zoomReset') },
      { type: 'separator' },
      { role: 'togglefullscreen', label: 'Pantalla completa' },
      { role: 'toggleDevTools', label: 'Herramientas de desarrollo' },
    ] },
    { label: 'Ayuda', submenu: [
      { label: i18n.t('Acerca de {0}').replace('{0}', meta.name), click: () => send('about') },
      { label: 'Código fuente (GitHub)', click: () => shell.openExternal('https://github.com/chago2850-blip/Mi-Oficina-MX') },
    ] },
  ]);
}

// ---------------------------------------------------------------- preferencias de la suite
const DEFAULT_PREFS = { lang: 'auto', theme: 'auto', author: '', autosaveSec: 20, defaultFormat: 'office', spellcheck: true };
let prefs = { ...DEFAULT_PREFS };
const prefsFile = () => path.join(app.getPath('userData'), 'preferencias.json');
function loadPrefs() { try { prefs = { ...DEFAULT_PREFS, ...JSON.parse(fss.readFileSync(prefsFile(), 'utf8')) }; } catch { prefs = { ...DEFAULT_PREFS }; } }
function savePrefs(p) {
  prefs = { ...prefs, ...p };
  try { fss.mkdirSync(path.dirname(prefsFile()), { recursive: true }); fss.writeFileSync(prefsFile(), JSON.stringify(prefs, null, 2)); } catch { /* sin permiso */ }
  const { nativeTheme } = require('electron');
  nativeTheme.themeSource = prefs.theme === 'auto' ? 'system' : prefs.theme;
  const before = i18n.getLang();
  applyLang();
  if (i18n.getLang() !== before) rebuildMenus();
  for (const w of BrowserWindow.getAllWindows()) if (!w.isDestroyed()) w.webContents.send('prefs', publicPrefs());
}
const publicPrefs = () => ({ ...prefs, uiLang: i18n.getLang() });
function applyLang() { i18n.setLang(i18n.resolve(prefs.lang, process.env.OFICINA_LANG || app.getLocale())); }
function rebuildMenus() {
  for (const w of appWindows()) {
    if (w.__app === 'papelpdf') { papel.rebuildMenu?.(w); continue; }
    w.__menu = buildOfficeMenu(w, w.__app);
    if (isMac) { if (w.isFocused()) Menu.setApplicationMenu(w.__menu); } else w.setMenu(w.__menu);
  }
  if (tray) { tray.destroy(); tray = null; createTray(); }
}
ipcMain.handle('of:prefs', () => publicPrefs());
ipcMain.handle('of:set-prefs', (_e, p) => { savePrefs(p); return publicPrefs(); });

// ---------------------------------------------------------------- recientes y recuperación
const dataDir = () => app.getPath('userData');
const recentsFile = (id) => path.join(dataDir(), `recientes-${id}.json`);
async function getRecents(id) {
  try {
    const list = JSON.parse(await fs.readFile(recentsFile(id), 'utf8'));
    return list.filter((r) => fss.existsSync(r.path));
  } catch { return []; }
}
async function addRecent(id, p) {
  if (!p || !APPS[id]) return;
  const list = (await getRecents(id)).filter((r) => r.path !== p);
  list.unshift({ path: p, name: path.basename(p), openedAt: Date.now() });
  await fs.mkdir(dataDir(), { recursive: true });
  await fs.writeFile(recentsFile(id), JSON.stringify(list.slice(0, 15), null, 2));
  if (!process.env.OFICINA_TEST_DIR && (isMac || process.platform === 'win32')) app.addRecentDocument(p);
}
const recoveryDir = () => path.join(dataDir(), 'recuperacion');
function cleanupRecovery(win) {
  if (win.__recoveryId) fs.rm(path.join(recoveryDir(), `${win.__recoveryId}.json`), { force: true }).catch(() => {});
}

// ---------------------------------------------------------------- IPC del Launcher
ipcMain.handle('launcher:open', (_e, id) => { openApp(id); return true; });
ipcMain.handle('launcher:quit', () => quitSuite());
ipcMain.handle('launcher:hide', () => { minimizeLauncher(); return true; });
ipcMain.handle('launcher:info', () => ({ version: app.getVersion(), platform: process.platform }));
ipcMain.handle('launcher:menu', (e) => {
  const w = BrowserWindow.fromWebContents(e.sender);
  Menu.buildFromTemplate([
    { label: 'Preferencias…', click: () => e.sender.send('launcher:prefs') },
    { label: 'Acerca de Mi Oficina MX', click: () => e.sender.send('launcher:about') },
    { label: 'Código fuente (GitHub)', click: () => shell.openExternal('https://github.com/chago2850-blip/Mi-Oficina-MX') },
    { label: 'Licencia GPL-3.0', click: () => shell.openExternal('https://www.gnu.org/licenses/gpl-3.0.html') },
    { type: 'separator' },
    { label: 'Minimizar', click: () => minimizeLauncher() },
    { label: 'Salir', click: () => quitSuite() },
  ]).popup({ window: w });
  return true;
});

// ---------------------------------------------------------------- IPC de las apps de oficina
const winOf = (e) => BrowserWindow.fromWebContents(e.sender);

async function readDoc(id, p) {
  const buf = await fs.readFile(p);
  await addRecent(id, p);
  const ext = path.extname(p).slice(1).toLowerCase();
  const base = { path: p, name: path.basename(p), ext };
  // Archivos de Office protegidos con contraseña (cifrado ECMA-376): la interfaz pide la contraseña
  if (['docx', 'xlsx', 'xlsm', 'pptx'].includes(ext) && isEncrypted(buf)) return { ...base, encrypted: true };
  // Documento binario antiguo de Word (.doc): se extrae el texto (modo compatibilidad)
  if (ext === 'doc') return { ...base, doc: await readBinaryDoc(buf) };
  return { ...base, bytes: new Uint8Array(buf) };
}
function isEncrypted(buf) { try { return require('officecrypto-tool').isEncrypted(buf); } catch { return false; } }
async function readBinaryDoc(buf) {
  return require('./main/doc-reader').readDocRich(buf);
}
ipcMain.handle('of:decrypt', async (e, { path: p, password }) => {
  const buf = await fs.readFile(p);
  try {
    const out = await require('officecrypto-tool').decrypt(buf, { password });
    return { path: p, name: path.basename(p), ext: path.extname(p).slice(1).toLowerCase(), bytes: new Uint8Array(out), password };
  } catch { return { error: 'password' }; }
});

ipcMain.handle('of:open-dialog', async (e, { filters, title } = {}) => {
  const w = winOf(e);
  const id = w.__app;
  const r = await dialog.showOpenDialog(w, {
    title: title || `Abrir — ${APPS[id].name}`,
    properties: ['openFile'],
    filters: filters || [{ name: APPS[id].saveName, extensions: APPS[id].exts }, { name: 'Todos los archivos', extensions: ['*'] }],
  });
  if (r.canceled || !r.filePaths[0]) return null;
  const p = r.filePaths[0];
  const owner = appForFile(p);
  if (owner && owner !== id) { openApp(owner, p); return { redirected: owner }; }
  return readDoc(id, p);
});

ipcMain.handle('of:open-image', async (e) => {
  const r = await dialog.showOpenDialog(winOf(e), {
    title: 'Insertar imagen', properties: ['openFile'],
    filters: [{ name: 'Imágenes', extensions: ['png', 'jpg', 'jpeg', 'gif', 'webp', 'bmp', 'svg'] }],
  });
  if (r.canceled || !r.filePaths[0]) return null;
  const p = r.filePaths[0];
  const ext = path.extname(p).slice(1).toLowerCase();
  const mime = { jpg: 'image/jpeg', jpeg: 'image/jpeg', svg: 'image/svg+xml' }[ext] || `image/${ext}`;
  return { name: path.basename(p), mime, bytes: new Uint8Array(await fs.readFile(p)) };
});

ipcMain.handle('of:read-path', async (e, p) => readDoc(winOf(e).__app, p));
// Orígenes de datos (Obtener y transformar): se eligen y leen sin abrirlos en otra app ni agregarlos a recientes
ipcMain.handle('of:pick-data', async (e, { filters, title } = {}) => {
  const r = await dialog.showOpenDialog(winOf(e), { title: title || 'Obtener datos', properties: ['openFile'], filters: [...(filters || []), { name: 'Todos los archivos', extensions: ['*'] }] });
  if (r.canceled || !r.filePaths[0]) return null;
  const p = r.filePaths[0];
  return { path: p, name: path.basename(p), bytes: new Uint8Array(await fs.readFile(p)) };
});
ipcMain.handle('of:read-data', async (_e, p) => { try { return { path: p, name: path.basename(p), bytes: new Uint8Array(await fs.readFile(p)) }; } catch { return null; } });

ipcMain.handle('of:save', async (e, { bytes, text, path: target, ask, suggestedName, ext, filterName, password }) => {
  const w = winOf(e);
  const id = w.__app;
  let out = target;
  const useExt = ext || APPS[id].saveExt;
  if (TEST_DIR && (ask || !out)) out = path.join(TEST_DIR, suggestedName || `salida.${useExt}`);
  else if (ask || !out) {
    const r = await dialog.showSaveDialog(w, {
      title: 'Guardar como',
      defaultPath: suggestedName || `Sin título.${useExt}`,
      filters: [{ name: filterName || APPS[id].saveName, extensions: [useExt] }],
    });
    if (r.canceled || !r.filePath) return null;
    out = r.filePath;
    if (!path.extname(out)) out += `.${useExt}`;
  }
  let data = text != null ? text : Buffer.from(bytes);
  if (password && text == null && ['docx', 'xlsx', 'xlsm', 'pptx'].includes(path.extname(out).slice(1).toLowerCase())) data = await require('officecrypto-tool').encrypt(data, { password });
  await fs.writeFile(out, data);
  if (APPS[id].exts.includes(path.extname(out).slice(1).toLowerCase())) await addRecent(id, out);
  return { path: out, name: path.basename(out) };
});

// PDF con las opciones de exportación (como el diálogo «Exportar como PDF» de LibreOffice)
async function makePdf(sender, { landscape = false, pageSize = 'Letter', pageRanges, tagged, outline } = {}) {
  const o = { printBackground: true, landscape, pageSize, preferCSSPageSize: true, margins: { marginType: 'none' } };
  if (pageRanges) o.pageRanges = String(pageRanges);
  if (tagged || outline) o.generateTaggedPDF = true;
  if (outline) o.generateDocumentOutline = true;
  return sender.printToPDF(o);
}
async function finishPdf(data, opts = {}) {
  const { meta, watermark, initialView, layout, displayTitle, fitWindow, password } = opts;
  if (!meta && !watermark && !initialView && !layout && !displayTitle && !fitWindow && !password?.user && !password?.owner) return data;
  const { PDFDocument, PDFName, StandardFonts, rgb, degrees } = require('pdf-lib');
  const doc = await PDFDocument.load(data, { updateMetadata: false });
  if (meta) {
    if (meta.title) doc.setTitle(meta.title, { showInWindowTitleBar: !!displayTitle });
    if (meta.author) doc.setAuthor(meta.author);
    if (meta.subject) doc.setSubject(meta.subject);
    if (meta.keywords) doc.setKeywords(String(meta.keywords).split(/[,;]\s*/).filter(Boolean));
    doc.setCreator(meta.creator || 'Mi Oficina MX'); doc.setProducer('Mi Oficina MX (pdf-lib)');
    doc.setCreationDate(new Date()); doc.setModificationDate(new Date());
  }
  if (watermark?.text) {
    const font = await doc.embedFont(StandardFonts.HelveticaBold);
    const hex = (watermark.color || '#c0c0c0').replace('#', '');
    const col = rgb(parseInt(hex.slice(0, 2), 16) / 255, parseInt(hex.slice(2, 4), 16) / 255, parseInt(hex.slice(4, 6), 16) / 255);
    const txt = String(watermark.text).replace(/[^\x20-\x7E -ÿ]/g, '?');
    for (const pg of doc.getPages()) {
      const { width, height } = pg.getSize();
      const ang = Math.atan2(height, width);
      const diag = Math.hypot(width, height);
      const size = Math.min(watermark.size || 200, (diag * 0.8) / Math.max(1, font.widthOfTextAtSize(txt, 1)));
      const tw = font.widthOfTextAtSize(txt, size);
      const x = width / 2 - (Math.cos(ang) * tw) / 2 + (Math.sin(ang) * size * 0.35);
      const y = height / 2 - (Math.sin(ang) * tw) / 2 - (Math.cos(ang) * size * 0.35);
      pg.drawText(txt, { x, y, size, font, color: col, opacity: watermark.opacity ?? 0.35, rotate: degrees((ang * 180) / Math.PI) });
    }
  }
  const cat = doc.catalog;
  if (initialView) cat.set(PDFName.of('PageMode'), PDFName.of({ outline: 'UseOutlines', thumbs: 'UseThumbs', full: 'FullScreen' }[initialView] || 'UseNone'));
  if (layout) cat.set(PDFName.of('PageLayout'), PDFName.of({ single: 'SinglePage', continuous: 'OneColumn', facing: 'TwoColumnRight', book: 'TwoColumnLeft' }[layout] || 'OneColumn'));
  if (fitWindow || displayTitle) {
    const vp = doc.context.obj({});
    if (fitWindow) vp.set(PDFName.of('FitWindow'), doc.context.obj(true));
    if (displayTitle) vp.set(PDFName.of('DisplayDocTitle'), doc.context.obj(true));
    cat.set(PDFName.of('ViewerPreferences'), vp);
  }
  let out = await doc.save();
  if (password?.user || password?.owner) out = (await papel.qpdf({ op: 'encrypt', bytes: out, user: password.user || '', owner: password.owner || password.user, print: password.print !== false, copy: password.copy !== false, modify: !!password.modify })).bytes;
  return out;
}

ipcMain.handle('of:export-pdf', async (e, { suggestedName, open = false, ...opts } = {}) => {
  const w = winOf(e);
  let out;
  if (TEST_DIR) out = path.join(TEST_DIR, suggestedName || 'salida.pdf');
  else {
    const r = await dialog.showSaveDialog(w, {
      title: 'Exportar a PDF', defaultPath: suggestedName || 'documento.pdf',
      filters: [{ name: 'Documento PDF', extensions: ['pdf'] }],
    });
    if (r.canceled || !r.filePath) return null;
    out = r.filePath;
  }
  const data = await finishPdf(await makePdf(e.sender, opts), opts);
  await fs.writeFile(out, data);
  if (open) openApp('papelpdf', out);
  return { path: out, name: path.basename(out) };
});
// páginas en PDF para la vista previa de impresión
ipcMain.handle('of:pdf-bytes', async (e, opts = {}) => new Uint8Array(await makePdf(e.sender, opts)));
ipcMain.handle('of:translate', async (e, o = {}) => { try { return { ok: true, ...(await require('./main/traducir').translate(o)) }; } catch (err) { return { ok: false, error: String(err?.message || err), offline: /ENOTFOUND|ERR_INTERNET_DISCONNECTED|ERR_NAME_NOT_RESOLVED|ENETUNREACH|ECONNREFUSED|fetch failed|ERR_NETWORK|aborted/i.test(String(err?.message || err)) }; } });
ipcMain.handle('of:add-word', (e, w) => { ORT.addWord(w); try { return e.sender.session.addWordToSpellCheckerDictionary(String(w || '')); } catch { return false; } });
// revisión ortográfica (F7): síncrona para recorrer el documento palabra por palabra
ipcMain.on('of:spell', (e, op, arg) => {
  try { e.returnValue = op === 'suggest' ? ORT.suggest(arg) : op === 'check' ? ORT.check(arg) : !ORT.correct(arg); } catch (err) { console.warn('[ortografía]', err.message); e.returnValue = op === 'suggest' || op === 'check' ? [] : false; }
});
ipcMain.handle('of:system-fonts', async () => { try { return await require('./main/fuentes-sistema').systemFonts(dataDir()); } catch { return []; } });
ipcMain.handle('of:printers', async (e) => {
  try { return (await e.sender.getPrintersAsync()).map((p) => ({ name: p.name, displayName: p.displayName || p.name, isDefault: !!p.isDefault })); } catch { return []; }
});

ipcMain.handle('of:print', (e, opts = {}) => new Promise((resolve) => {
  // en pruebas no se imprime: se guardan las opciones que se habrían enviado a la impresora
  if (TEST_DIR) { fs.writeFile(path.join(TEST_DIR, 'impresion.json'), JSON.stringify(opts)).then(() => resolve({ ok: true, test: true })); return; }
  const o = { printBackground: true, ...opts };
  if (!o.deviceName) delete o.deviceName;
  e.sender.print(o, (ok, reason) => resolve({ ok, reason }));
}));

ipcMain.handle('of:recents', async (e) => getRecents(winOf(e).__app));
ipcMain.handle('of:clear-recents', async (e) => { await fs.rm(recentsFile(winOf(e).__app), { force: true }); return []; });

ipcMain.handle('of:confirm', async (e, { message, detail, buttons }) => {
  if (TEST_DIR) return 0;
  const { response } = await dialog.showMessageBox(winOf(e), {
    type: 'question', message, detail, buttons, defaultId: 0, cancelId: buttons.length - 1,
  });
  return response;
});

// ---------------------------------------------------------------- complementos instalados
const ADDIN_ID = /^[a-z0-9][a-z0-9._-]{0,63}$/;
async function readManifest(dir) { try { const m = JSON.parse(await fs.readFile(path.join(dir, 'manifest.json'), 'utf8')); return m && typeof m === 'object' ? m : null; } catch { return null; } }
const cleanManifest = (m, id) => ({
  id, name: String(m.name || id).slice(0, 80), description: String(m.description || '').slice(0, 400), version: String(m.version || '1.0').slice(0, 20),
  author: String(m.author || '').slice(0, 80), entry: String(m.entry || 'index.html').replace(/^[\\/]+/, ''), width: Number(m.width) || 320,
  apps: (Array.isArray(m.apps) ? m.apps : String(m.apps || '').split(',')).map((x) => String(x).trim()).filter((x) => ['calcula', 'escribiente', 'impresiona'].includes(x)),
});
async function dirSize(d) { let n = 0; for (const e of await fs.readdir(d, { withFileTypes: true })) { const p = path.join(d, e.name); if (e.isDirectory()) n += await dirSize(p); else if (e.isFile()) n += (await fs.stat(p)).size; } return n; }
ipcMain.handle('of:addins', async (e, { op, id, path: given } = {}) => {
  const base = addinsDir(); await fs.mkdir(base, { recursive: true });
  if (op === 'list') {
    const out = [];
    for (const d of await fs.readdir(base, { withFileTypes: true })) { if (!d.isDirectory() || !ADDIN_ID.test(d.name)) continue; const m = await readManifest(path.join(base, d.name)); if (m) out.push(cleanManifest(m, d.name)); }
    return out.sort((a, b) => a.name.localeCompare(b.name, 'es'));
  }
  if (op === 'remove') {
    if (!ADDIN_ID.test(String(id || ''))) return { error: 'Complemento no válido' };
    await fs.rm(path.join(base, id), { recursive: true, force: true }); return true;
  }
  if (op === 'install') {
    let file = TEST_DIR && given ? given : null;
    if (!file) {
      const r = await dialog.showOpenDialog(winOf(e), { title: i18n.t('Instalar complemento'), properties: ['openFile'], filters: [{ name: i18n.t('Complemento de Mi Oficina MX'), extensions: ['html', 'htm', 'json'] }] });
      if (r.canceled || !r.filePaths[0]) return null; file = r.filePaths[0];
    }
    try {
      const ext = path.extname(file).toLowerCase();
      if (ext === '.json') {
        const srcDir = path.dirname(file); const m = await readManifest(srcDir);
        if (!m) return { error: i18n.t('El archivo manifest.json no es válido.') };
        const nid = String(m.id || path.basename(srcDir)).toLowerCase().replace(/[^a-z0-9._-]+/g, '-').replace(/^-+/, '').slice(0, 64);
        if (!ADDIN_ID.test(nid)) return { error: i18n.t('El complemento necesita un id válido.') };
        const man = cleanManifest(m, nid);
        if (!fss.existsSync(path.join(srcDir, man.entry))) return { error: i18n.t('No se encontró la página del complemento ({0}).').replace('{0}', man.entry) };
        if (await dirSize(srcDir) > 20 * 1024 * 1024) return { error: i18n.t('La carpeta del complemento pesa más de 20 MB.') };
        const dst = path.join(base, nid); await fs.rm(dst, { recursive: true, force: true });
        await fs.cp(srcDir, dst, { recursive: true, dereference: false, filter: (src) => !path.basename(src).startsWith('.') });
        await fs.writeFile(path.join(dst, 'manifest.json'), JSON.stringify({ ...m, ...man }, null, 2));
        return man;
      }
      if (ext === '.html' || ext === '.htm') {
        const html = await fs.readFile(file, 'utf8');
        if (html.length > 5 * 1024 * 1024) return { error: i18n.t('El archivo del complemento es demasiado grande.') };
        const meta = (n) => (new RegExp(`<meta[^>]+name=["']${n}["'][^>]*content=["']([^"']*)["']`, 'i').exec(html) || new RegExp(`<meta[^>]+content=["']([^"']*)["'][^>]*name=["']${n}["']`, 'i').exec(html))?.[1];
        const title = (/<title[^>]*>([^<]*)<\/title>/i.exec(html)?.[1] || path.basename(file, ext)).trim();
        const nid = (meta('mioficina-id') || path.basename(file, ext)).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9._-]+/g, '-').replace(/^-+/, '').slice(0, 64) || 'complemento';
        const man = cleanManifest({ name: title, description: meta('description') || '', version: meta('mioficina-version') || '1.0', author: meta('author') || '', apps: meta('mioficina-apps') || '', width: meta('mioficina-width') }, nid);
        const dst = path.join(base, nid); await fs.rm(dst, { recursive: true, force: true }); await fs.mkdir(dst, { recursive: true });
        await fs.writeFile(path.join(dst, 'index.html'), html); await fs.writeFile(path.join(dst, 'manifest.json'), JSON.stringify(man, null, 2));
        return man;
      }
      return { error: i18n.t('Elige un archivo .html o un manifest.json.') };
    } catch (err) { return { error: err.message }; }
  }
  return null;
});

// ---------------------------------------------------------------- Vista → Ventana (como Excel)
// Lista, enfoca, oculta y muestra ventanas de la suite; las organiza en mosaico o cascada; pone dos
// una junto a la otra y reenvía el desplazamiento entre ellas (desplazamiento sincrónico).
const winInfo = (w, me) => ({ id: w.id, app: w.__app, appName: APPS[w.__app]?.name || w.__app, doc: w.__docName || i18n.t('Sin título'), visible: w.isVisible(), me: w === me, minimized: w.isMinimized() });
function tileWindows(wins, mode, area) {
  const n = wins.length; if (!n) return;
  const { x, y, width: W, height: H } = area;
  wins.forEach((w, i) => {
    if (w.isMinimized()) w.restore(); if (w.isMaximized()) w.unmaximize(); if (w.isFullScreen()) w.setFullScreen(false);
    let b;
    if (mode === 'horizontal') { const hh = Math.floor(H / n); b = { x, y: y + i * hh, width: W, height: hh }; }
    else if (mode === 'vertical') { const ww = Math.floor(W / n); b = { x: x + i * ww, y, width: ww, height: H }; }
    else if (mode === 'cascade') { const off = 32 * i; b = { x: x + off, y: y + off, width: Math.max(860, W - 32 * (n - 1)), height: Math.max(560, H - 32 * (n - 1)) }; }
    else { const cols = Math.ceil(Math.sqrt(n)); const rows = Math.ceil(n / cols); const ww = Math.floor(W / cols), hh = Math.floor(H / rows); b = { x: x + (i % cols) * ww, y: y + Math.floor(i / cols) * hh, width: ww, height: hh }; }
    w.setMinimumSize(320, 240); w.setBounds(b); w.show();
  });
}
ipcMain.handle('of:win', (e, { op, id, mode, onlyApp, on, data } = {}) => {
  const me = winOf(e); if (!me) return null;
  const all = appWindows().filter((w) => w.__app !== 'papelpdf' || op === 'list');
  const byId = (x) => all.find((w) => w.id === x);
  const area = screen.getDisplayMatching(me.getBounds()).workArea;
  switch (op) {
    case 'list': return all.map((w) => winInfo(w, me));
    case 'focus': { const w = byId(id); if (!w) return false; if (w.isMinimized()) w.restore(); w.show(); w.focus(); return true; }
    case 'hide': me.hide(); if (!appWindows().some((w) => w.isVisible())) showLauncher(); return true;
    case 'show': { const w = byId(id); if (!w) return false; w.show(); w.focus(); return true; }
    case 'arrange': { const ws = all.filter((w) => w.isVisible() && (!onlyApp || w.__app === me.__app)); const order = [me, ...ws.filter((w) => w !== me)].filter((w) => ws.includes(w)); tileWindows(order, mode || 'tile', area); me.focus(); return order.length; }
    case 'sideBySide': {
      const other = byId(id); if (!other || other === me) return false;
      me.__partner = other.id; other.__partner = me.id; me.__sync = other.__sync = on !== false;
      tileWindows([me, other], 'vertical', area); me.focus(); other.webContents.send('win-event', { type: 'side', partner: me.id, on: true }); return true;
    }
    case 'endSideBySide': { const other = byId(me.__partner); me.__partner = null; me.__sync = false; if (other) { other.__partner = null; other.__sync = false; other.webContents.send('win-event', { type: 'side', on: false }); } return true; }
    case 'resetSideBySide': { const other = byId(me.__partner); if (!other) return false; tileWindows([me, other], 'vertical', area); me.focus(); return true; }
    case 'sync': { const other = byId(me.__partner); me.__sync = !!on; if (other) { other.__sync = !!on; other.webContents.send('win-event', { type: 'sync', on: !!on }); } return true; }
    case 'scroll': { if (!me.__sync) return false; const other = byId(me.__partner); if (other && !other.isDestroyed()) other.webContents.send('win-event', { type: 'scroll', data }); return true; }
    case 'fullscreen': me.setFullScreen(on == null ? !me.isFullScreen() : !!on); return me.isFullScreen();
    default: return null;
  }
});

ipcMain.handle('of:state', (e, { dirty, name, path: p }) => {
  const w = winOf(e);
  if (dirty !== undefined) { w.__dirty = !!dirty; if (isMac) w.setDocumentEdited(!!dirty); }
  if (name !== undefined) w.__docName = name;
  if (p !== undefined) { w.__filePath = p; if (isMac && p) w.setRepresentedFilename(p); }
  const title = `${w.__dirty ? '● ' : ''}${w.__docName || 'Sin título'} — ${APPS[w.__app].name}`;
  w.setTitle(title);
  return true;
});

ipcMain.handle('of:new-window', (e, { app: id, path: p } = {}) => {
  const target = id || winOf(e).__app;
  if (p) openApp(appForFile(p) || target, p); else createOfficeWindow(target, null);
  return true;
});

ipcMain.handle('of:open-in-suite', (_e, p) => { openApp(appForFile(p), p); return true; });
ipcMain.handle('of:show-in-folder', (_e, p) => { shell.showItemInFolder(p); return true; });
ipcMain.handle('of:show-launcher', () => { showLauncher(); return true; });
ipcMain.handle('of:app-info', (e) => ({
  version: app.getVersion(), platform: process.platform, arch: process.arch, app: winOf(e).__app,
  electron: process.versions.electron,
}));

// Recuperación automática
ipcMain.handle('of:autosave', async (e, { id, name, data }) => {
  const w = winOf(e);
  w.__recoveryId = id;
  await fs.mkdir(recoveryDir(), { recursive: true });
  await fs.writeFile(path.join(recoveryDir(), `${id}.json`), JSON.stringify({ app: w.__app, name, savedAt: Date.now(), path: w.__filePath, data }));
  return true;
});
ipcMain.handle('of:recovered', async (e) => {
  const id = winOf(e).__app;
  const open = new Set(BrowserWindow.getAllWindows().map((w) => w.__recoveryId).filter(Boolean));
  try {
    const files = await fs.readdir(recoveryDir());
    const out = [];
    for (const f of files) {
      if (!f.endsWith('.json') || open.has(f.slice(0, -5))) continue;
      try {
        const j = JSON.parse(await fs.readFile(path.join(recoveryDir(), f), 'utf8'));
        if (j.app === id) out.push({ id: f.slice(0, -5), name: j.name, savedAt: j.savedAt, path: j.path });
      } catch { /* dañado */ }
    }
    return out.sort((a, b) => b.savedAt - a.savedAt);
  } catch { return []; }
});
ipcMain.handle('of:recover', async (e, rid) => {
  const j = JSON.parse(await fs.readFile(path.join(recoveryDir(), `${path.basename(rid)}.json`), 'utf8'));
  winOf(e).__recoveryId = path.basename(rid);
  return j;
});
ipcMain.handle('of:discard-recovered', async (_e, rid) => {
  await fs.rm(path.join(recoveryDir(), `${path.basename(rid)}.json`), { force: true });
  return true;
});

// ---------------------------------------------------------------- Impresiona: público y exportar imágenes
const audiences = new Map(); // webContents del moderador -> ventana del público
ipcMain.handle('of:audience-open', (e, { pres, i = 0, step = 0 }) => {
  const presenter = BrowserWindow.fromWebContents(e.sender);
  const displays = screen.getAllDisplays();
  const here = screen.getDisplayMatching(presenter.getBounds());
  const target = displays.find((d) => d.id !== here.id) || here;
  const aud = new BrowserWindow({
    x: target.bounds.x, y: target.bounds.y, width: Math.min(1280, target.bounds.width), height: Math.min(800, target.bounds.height),
    fullscreen: !TEST_DIR && target.id !== here.id, backgroundColor: '#000000', title: 'Presentación — Impresiona', autoHideMenuBar: true,
    icon: path.join(ROOT, 'build', 'apps', 'impresiona.png'),
    webPreferences: { preload: path.join(ROOT, 'preload', 'office.js'), contextIsolation: true, nodeIntegration: false, sandbox: true },
  });
  aud.setMenu(null);
  aud.loadURL(i18n.withLang('app://suite/apps/impresiona/index.html?audience=1'));
  aud.webContents.on('did-finish-load', () => aud.webContents.send('audience-msg', { type: 'load', pres, i, step }));
  aud.on('closed', () => { audiences.delete(e.sender.id); if (!e.sender.isDestroyed()) e.sender.send('audience-closed'); });
  audiences.set(e.sender.id, aud);
  return { sameScreen: target.id === here.id };
});
ipcMain.handle('of:audience-send', (e, msg) => { const a = audiences.get(e.sender.id); if (a && !a.isDestroyed()) a.webContents.send('audience-msg', msg); return true; });
ipcMain.handle('of:audience-close', (e) => { const a = audiences.get(e.sender.id); if (a && !a.isDestroyed()) a.close(); audiences.delete(e.sender.id); return true; });

const renderWaiters = new Map();
ipcMain.handle('of:render-ready', (e, i) => { const w = renderWaiters.get(e.sender.id); if (w) w(i); return true; });
ipcMain.handle('of:render-slides', async (e, { pres, base = 'Diapositiva' }) => {
  let folder = TEST_DIR;
  if (!folder) {
    const r = await dialog.showOpenDialog(BrowserWindow.fromWebContents(e.sender), { title: 'Elige la carpeta para las imágenes', properties: ['openDirectory', 'createDirectory'] });
    if (r.canceled || !r.filePaths[0]) return null;
    folder = r.filePaths[0];
  }
  const { w, h } = pres.size;
  const win = new BrowserWindow({ width: w, height: h, show: false, useContentSize: true, frame: false, webPreferences: { preload: path.join(ROOT, 'preload', 'office.js'), contextIsolation: true, sandbox: true, offscreen: true } });
  await win.loadURL(i18n.withLang('app://suite/apps/impresiona/index.html?render=1'));
  win.webContents.send('audience-msg', { type: 'load', pres });
  const files = [];
  try {
    for (let i = 0; i < pres.slides.length; i++) {
      const ready = new Promise((res) => renderWaiters.set(win.webContents.id, res));
      win.webContents.send('audience-msg', { type: 'render', i });
      await Promise.race([ready, new Promise((res) => setTimeout(res, 4000))]);
      const img = await win.webContents.capturePage({ x: 0, y: 0, width: w, height: h });
      const out = path.join(folder, `${base}-${i + 1}.png`);
      await fs.writeFile(out, img.toPNG());
      files.push(out);
    }
  } finally { renderWaiters.delete(win.webContents.id); win.destroy(); }
  return { folder, files };
});

// Cuadros para exportar a video: cada estado {i, step} como PNG del tamaño pedido
ipcMain.handle('of:render-frames', async (e, { pres, states, width }) => {
  const { w, h } = pres.size; const z = (width || w) / w; const W = Math.round(w * z), H = Math.round(h * z);
  const win = new BrowserWindow({ width: W, height: H, show: false, useContentSize: true, frame: false, webPreferences: { preload: path.join(ROOT, 'preload', 'office.js'), contextIsolation: true, sandbox: true, offscreen: true, zoomFactor: z } });
  await win.loadURL(i18n.withLang('app://suite/apps/impresiona/index.html?render=1'));
  win.webContents.setZoomFactor(z);
  win.webContents.send('audience-msg', { type: 'load', pres });
  const frames = [];
  try {
    for (const st of states) {
      const ready = new Promise((res) => renderWaiters.set(win.webContents.id, res));
      win.webContents.send('audience-msg', { type: 'render', i: st.i, step: st.step });
      await Promise.race([ready, new Promise((res) => setTimeout(res, 4000))]);
      const img = await win.webContents.capturePage({ x: 0, y: 0, width: W, height: H });
      frames.push(new Uint8Array(img.resize({ width: W, height: H }).toPNG()));
    }
  } finally { renderWaiters.delete(win.webContents.id); win.destroy(); }
  return { width: W, height: H, frames };
});

// ---------------------------------------------------------------- arranque
// Diccionarios de ortografía incluidos en el instalador: se copian al perfil para que Chromium no
// tenga que descargarlos (revisión ortográfica sin internet en Windows y Linux)
function installDictionaries() {
  try {
    const src = app.isPackaged ? path.join(process.resourcesPath, 'dict') : path.join(__dirname, 'build', 'dict');
    if (!fss.existsSync(src)) return;
    const dst = path.join(app.getPath('userData'), 'Dictionaries');
    fss.mkdirSync(dst, { recursive: true });
    for (const f of fss.readdirSync(src)) {
      if (!f.endsWith('.bdic')) continue;
      const to = path.join(dst, f);
      const a = fss.statSync(path.join(src, f));
      if (!fss.existsSync(to) || fss.statSync(to).size !== a.size) fss.copyFileSync(path.join(src, f), to);
    }
  } catch (e) { console.warn('diccionarios', e.message); }
}
app.whenReady().then(() => {
  installDictionaries();
  ORT.init(dataDir());
  loadPrefs();
  applyLang();
  // Permisos: solo cámara y micrófono (Impresiona), pantalla completa y portapapeles, y solo para la suite
  const okPerm = new Set(['media', 'fullscreen', 'clipboard-read', 'clipboard-sanitized-write']);
  const fromSuite = (u) => /^app:\/\/suite\//.test(u || '');
  session.defaultSession.setPermissionRequestHandler((wc, perm, cb, details) => cb(okPerm.has(perm) && fromSuite(details?.requestingUrl || wc?.getURL())));
  session.defaultSession.setPermissionCheckHandler((wc, perm, origin) => okPerm.has(perm) && (fromSuite(origin) || fromSuite(wc?.getURL())));
  require('electron').nativeTheme.themeSource = prefs.theme === 'auto' ? 'system' : prefs.theme;
  registerAppProtocol();
  if (!isMac) Menu.setApplicationMenu(null);
  else Menu.setApplicationMenu(Menu.buildFromTemplate([{ role: 'appMenu', label: 'Mi Oficina MX' }, { role: 'editMenu', label: 'Editar' }, { role: 'windowMenu', label: 'Ventana' }]));
  if (!TEST_DIR) createTray();
  const files = pendingFiles;
  pendingFiles = [];
  createLauncher({ minimized: files.length > 0 });
  ready = true;
  files.forEach((f) => openApp(appForFile(f), f));
  if (process.env.OFICINA_OPEN) openApp(process.env.OFICINA_OPEN);
  app.on('activate', () => { if (!replacedOnDisk()) showLauncher(); });
});

app.on('before-quit', () => { quitting = true; });
app.on('window-all-closed', () => { if (!isMac || quitting) app.quit(); });

module.exports = { APPS, appForFile };
