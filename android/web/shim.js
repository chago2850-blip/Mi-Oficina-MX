// Mi Oficina MX para Android: el mismo puente (window.oficina, window.launcher y window.papel) que da
// Electron en escritorio, hecho con los diálogos de Android (AndroidOficina en MainActivity.java). GPL-3.0
(() => {
  const A = window.AndroidOficina; if (!A) return;
  const calls = new Map(); let seq = 0;
  window.__ofDone = (id, res) => { const f = calls.get(id); if (f) { calls.delete(id); f(res); } };
  const call = (fn, ...args) => new Promise((resolve) => { const id = `c${++seq}`; calls.set(id, resolve); A[fn](id, ...args); });
  const fromB64 = (b) => { const s = atob(b); const u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u; };
  const toB64 = (u8) => { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); };
  const extOf = (n) => (String(n).includes('.') ? String(n).split('.').pop().toLowerCase() : '');
  const APP = (location.pathname.match(/\/apps\/([^/]+)\//) || [])[1] || 'launcher';
  const EXTS = {
    escribiente: ['docx', 'dotx', 'odt', 'doc', 'rtf', 'txt', 'md', 'html', 'htm'],
    calcula: ['xlsx', 'xlsm', 'xltx', 'ods', 'csv', 'tsv', 'xls'],
    impresiona: ['pptx', 'potx', 'odp'],
    papelpdf: ['pdf'],
  };
  const appFor = (name) => Object.keys(EXTS).find((k) => EXTS[k].includes(extOf(name))) || null;
  const MIME = {
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', dotx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.template',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12', xltx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.template',
    pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', potx: 'application/vnd.openxmlformats-officedocument.presentationml.template',
    odt: 'application/vnd.oasis.opendocument.text', ods: 'application/vnd.oasis.opendocument.spreadsheet', odp: 'application/vnd.oasis.opendocument.presentation',
    doc: 'application/msword', xls: 'application/vnd.ms-excel', rtf: 'application/rtf', pdf: 'application/pdf', csv: 'text/csv', tsv: 'text/tab-separated-values',
    txt: 'text/plain', md: 'text/markdown', html: 'text/html', htm: 'text/html', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', svg: 'image/svg+xml',
    webm: 'video/webm', mp4: 'video/mp4', json: 'application/json', zip: 'application/zip',
  };
  const mimesFor = (exts) => [...new Set((exts || []).map((e) => MIME[e]).filter(Boolean))].join(',');
  const filterExts = (filters) => (filters || []).flatMap((f) => f.extensions || []).filter((e) => e !== '*');
  // ---- preferencias, recientes y recuperación (en el almacenamiento de la app)
  const LS = { get: (k, d) => { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch { return d; } }, set: (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* lleno */ } } };
  const DEFAULT_PREFS = { lang: 'auto', theme: 'auto', author: '', autosaveSec: 20, defaultFormat: 'office', spellcheck: true };
  const prefs = () => { const p = { ...DEFAULT_PREFS, ...LS.get('of-prefs', {}) }; const nav = (navigator.language || 'es').slice(0, 2); return { ...p, uiLang: p.lang === 'auto' ? (nav === 'en' ? 'en' : 'es') : p.lang }; };
  const prefsCbs = [];
  const setPrefs = (p) => { LS.set('of-prefs', { ...LS.get('of-prefs', {}), ...p }); const v = prefs(); prefsCbs.forEach((f) => f(v)); return v; };
  const recentsKey = (id) => `of-recents-${id}`;
  const addRecent = (id, d) => { if (!d?.path) return; const l = LS.get(recentsKey(id), []).filter((r) => r.path !== d.path); l.unshift({ path: d.path, name: d.name, openedAt: Date.now() }); LS.set(recentsKey(id), l.slice(0, 15)); };
  const asDoc = (r) => (r ? { path: r.uri, name: r.name, ext: extOf(r.name), bytes: fromB64(r.b64) } : null);
  const goApp = (id, uri) => { if (uri) sessionStorage.setItem('of-open', uri); location.href = `../${id}/index.html`; };
  // archivo con el que se abrió esta pantalla (Abrir con… o desde otra app de la suite)
  const takeOpen = () => { const s = sessionStorage.getItem('of-open'); if (s) { sessionStorage.removeItem('of-open'); return s; } return A.takeLaunchUri() || null; };
  const openCbs = [];
  const flushOpen = () => { const u = takeOpen(); if (u && openCbs.length) setTimeout(() => openCbs.forEach((f) => f(u)), 400); };
  // ---- ortografía (el mismo diccionario de español de México que en escritorio)
  const sp = () => window.__ortografia;
  async function save({ bytes, text, path, ask, suggestedName, ext }) {
    const data = text != null ? new TextEncoder().encode(String(text)) : (bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
    const b64 = toB64(data);
    const name = suggestedName || `Sin título.${ext || 'bin'}`;
    let r = null;
    if (path && !ask && /^content:/.test(path)) r = await call('write', path, b64);
    if (!r) r = await call('create', /\.[a-z0-9]+$/i.test(name) ? name : `${name}.${ext}`, MIME[ext || extOf(name)] || 'application/octet-stream', b64);
    if (!r) return null;
    const out = { path: r.uri, name: r.name };
    if (EXTS[APP]?.includes(extOf(r.name))) addRecent(APP, out);
    return out;
  }
  const print = () => { A.print(document.title || 'Mi Oficina MX'); return Promise.resolve(true); };
  const confirm = ({ message, detail, buttons } = {}) => call('confirm', String(message || ''), String(detail || ''), JSON.stringify(buttons || ['Aceptar', 'Cancelar'])).then((n) => Number(n) || 0);
  const appInfo = () => Promise.resolve({ version: A.version(), platform: 'android', arch: '', app: APP, electron: '' });
  const nope = (v = null) => () => Promise.resolve(v);

  window.oficina = {
    openDialog: async ({ filters } = {}) => {
      const list = await call('open', mimesFor(filterExts(filters).length ? filterExts(filters) : EXTS[APP]), false); const r = list?.[0]; if (!r) return null;
      const owner = appFor(r.name);
      if (owner && owner !== APP) { goApp(owner, r.uri); return { redirected: owner }; }
      const d = asDoc(r); addRecent(APP, d); return d;
    },
    openImage: async () => { const r = (await call('open', 'image/*', false))?.[0]; if (!r) return null; const e = extOf(r.name); return { name: r.name, mime: MIME[e] || `image/${e || 'png'}`, bytes: fromB64(r.b64) }; },
    readPath: async (p) => { const r = await call('read', p); const d = asDoc(r); if (d) addRecent(APP, d); return d; },
    pickData: async ({ filters } = {}) => { const r = (await call('open', mimesFor(filterExts(filters)), false))?.[0]; return r ? { path: r.uri, name: r.name, bytes: fromB64(r.b64) } : null; },
    readData: async (p) => { const r = await call('read', p); return r ? { path: r.uri, name: r.name, bytes: fromB64(r.b64) } : null; },
    decrypt: nope({ error: 'password' }),
    pathForFile: () => null,
    save,
    exportPdf: () => print().then(() => null),
    print,
    pdfBytes: nope(null),
    printers: nope([]),
    systemFonts: nope([]),
    translate: nope({ error: 'El traductor no está disponible en Android.' }),
    spell: {
      misspelled: (w) => { try { return !sp().correct(w); } catch { return false; } },
      check: (words) => { try { return sp().check(words || []); } catch { return []; } },
      suggest: (w) => { try { return sp().suggest(w); } catch { return []; } },
      addWord: (w) => { try { return Promise.resolve(sp().addWord(w)); } catch { return Promise.resolve(false); } },
    },
    recents: () => Promise.resolve(LS.get(recentsKey(APP), [])),
    clearRecents: () => { LS.set(recentsKey(APP), []); return Promise.resolve([]); },
    confirm,
    setState: ({ name, dirty } = {}) => { if (name !== undefined) document.title = `${dirty ? '● ' : ''}${name}`; return Promise.resolve(true); },
    newWindow: ({ app, path } = {}) => { goApp(path ? appFor(path) || app || APP : app || APP, path); return Promise.resolve(true); },
    openInSuite: (p) => { if (p) goApp(appFor(p) || 'papelpdf', p); return Promise.resolve(true); },
    showInFolder: nope(true),
    showLauncher: () => { location.href = '../launcher/index.html'; return Promise.resolve(true); },
    appInfo,
    autosave: ({ id, name, data }) => { LS.set(`of-rec-${id}`, { app: APP, name, savedAt: Date.now(), data }); sessionStorage.setItem('of-rec-id', id); return Promise.resolve(true); },
    recovered: () => { const mine = sessionStorage.getItem('of-rec-id'); const out = []; for (let i = 0; i < localStorage.length; i++) { const k = localStorage.key(i); if (!k.startsWith('of-rec-') || k === `of-rec-${mine}`) continue; const j = LS.get(k, null); if (j?.app === APP) out.push({ id: k.slice(7), name: j.name, savedAt: j.savedAt }); } return Promise.resolve(out.sort((a, b) => b.savedAt - a.savedAt)); },
    recover: (id) => { sessionStorage.setItem('of-rec-id', id); return Promise.resolve(LS.get(`of-rec-${id}`, null)); },
    discardRecovered: (id) => { localStorage.removeItem(`of-rec-${id}`); return Promise.resolve(true); },
    onMenu: () => {},
    onOpenPath: (fn) => { openCbs.push(fn); flushOpen(); },
    prefs: () => Promise.resolve(prefs()),
    setPrefs: (p) => Promise.resolve(setPrefs(p)),
    onPrefs: (fn) => prefsCbs.push(fn),
    openAudience: nope(null), sendAudience: nope(true), closeAudience: nope(true),
    onAudience: () => {}, onAudienceClosed: () => {},
    renderSlides: nope(null), renderFrames: nope(null), renderReady: nope(true),
    // En Android cada app ocupa toda la pantalla: solo hay una "ventana"
    win: (op) => Promise.resolve(op === 'list' ? [{ id: 1, app: APP, appName: APP, doc: document.title, visible: true, me: true }] : op === 'fullscreen' ? true : null),
    onWinEvent: () => {},
    // Complementos: en Android solo están los incluidos (no se pueden instalar archivos de complemento)
    addins: (op) => Promise.resolve(op === 'list' ? [] : { error: 'android' }),
    openExternal: (u) => A.openExternal(String(u)),
  };
  // al cerrar el documento ya no se necesita su copia de recuperación
  addEventListener('pagehide', () => { const id = sessionStorage.getItem('of-rec-id'); if (id && !document.title.startsWith('●')) localStorage.removeItem(`of-rec-${id}`); });

  window.launcher = {
    open: (id) => { goApp(id); return Promise.resolve(true); },
    quit: () => { A.quit(); return Promise.resolve(true); },
    hide: () => { A.background(); return Promise.resolve(true); },
    menu: () => { A.openExternal('https://github.com/chago2850-blip/Mi-Oficina-MX'); return Promise.resolve(true); },
    info: () => Promise.resolve({ version: A.version(), platform: 'android' }),
    onRunning: () => {}, onRestored: () => {}, onMinimizing: () => {}, onAbout: () => {},
    prefs: () => Promise.resolve(prefs()),
    setPrefs: (p) => Promise.resolve(setPrefs(p)),
    onPrefs: () => {}, onPrefsChanged: (fn) => prefsCbs.push(fn),
  };

  const pdfOf = (r) => ({ path: r.uri, name: r.name, bytes: fromB64(r.b64) });
  window.papel = {
    openDialog: async (multi = false) => { const l = await call('open', 'application/pdf', !!multi); const out = (l || []).map(pdfOf); out.forEach((d) => addRecent('papelpdf', d)); return out; },
    openImages: async () => ((await call('open', 'image/*', true)) || []).map((r) => ({ name: r.name, bytes: fromB64(r.b64) })),
    chooseFolder: nope(null),
    writeInto: async (_folder, name, bytes) => (await save({ bytes, suggestedName: name, ext: extOf(name) }))?.path || null,
    readPath: async (p) => { const r = await call('read', p); if (!r) return null; const d = pdfOf(r); addRecent('papelpdf', d); return d; },
    pathForFile: () => null,
    recents: () => Promise.resolve(LS.get(recentsKey('papelpdf'), [])),
    clearRecents: () => { LS.set(recentsKey('papelpdf'), []); return Promise.resolve([]); },
    saveFile: ({ bytes, path, suggestedName, ask, kind = 'pdf' }) => save({ bytes, path, ask, suggestedName, ext: kind }),
    printPdf: async (bytes) => { await save({ bytes, suggestedName: 'imprimir.pdf', ext: 'pdf' }); return true; },
    qpdf: () => Promise.reject(new Error('No disponible en Android')),
    makeDocx: () => Promise.reject(new Error('No disponible en Android')),
    showInFolder: nope(true),
    confirm,
    appInfo,
    onMenu: () => {},
    onOpenPath: (fn) => { openCbs.push(fn); flushOpen(); },
    prefs: () => Promise.resolve(prefs()),
    onPrefsChanged: (fn) => prefsCbs.push(fn),
  };
  // los vínculos externos se abren en el navegador del teléfono
  document.addEventListener('click', (e) => { const a = e.target.closest?.('a[href^="http"]'); if (a && !a.download) { e.preventDefault(); A.openExternal(a.href); } }, true);
  document.documentElement.classList.add('android');
})();
