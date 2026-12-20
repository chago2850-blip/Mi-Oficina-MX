// Complementos de Mi Oficina MX (0.24), parecidos a los de Office:
//  • Incluidos: vienen con la suite y se activan o desactivan en Complementos → Mis complementos.
//  • Instalados por el usuario: una página HTML (o una carpeta con manifest.json e index.html) que
//    se abre en un panel de tareas aislado (iframe sin acceso a archivos ni a la suite) y habla con
//    el documento solo por la API MiOficina (leer y escribir la selección, insertar texto, avisos).
// GPL-3.0
import { h, toast, modal, api, t, tf, icon, esc, openTaskPane, closeTaskPane, currentTaskPane } from './office.js';
import { MESES } from './addins-lib.js';

const BUILTIN = [];
let HOST = null; // { app, name, api: { método: fn }, onEnable?(id, on) }
let installed = []; // manifiestos de los complementos instalados
let paneFrame = null; let paneAddin = null;
const OFF_KEY = 'mioficina.addins.off';
const off = () => { try { return new Set(JSON.parse(localStorage.getItem(OFF_KEY) || '[]')); } catch { return new Set(); } };
const setOff = (s) => { try { localStorage.setItem(OFF_KEY, JSON.stringify([...s])); } catch { /* */ } };
export const isEnabled = (id) => !off().has(id);

// def: { id, name, desc, author, version, apps: ['calcula'], icon, commands: [{ label, icon, run }], pane?: () => Element, paneTitle, onToggle?(on) }
export function registerBuiltin(def) { BUILTIN.push({ ...def, builtin: true }); }
export async function initAddins(host) {
  HOST = host;
  for (const a of BUILTIN) if (forMe(a)) a.onToggle?.(isEnabled(a.id));
  await reload();
  addEventListener('message', onMessage);
  // si otra ventana activa o desactiva un complemento, se aplica aquí también
  addEventListener('storage', (e) => { if (e.key === OFF_KEY) { for (const a of BUILTIN) if (forMe(a)) a.onToggle?.(isEnabled(a.id)); host.onChange?.(); } });
}
const forMe = (a) => !a.apps?.length || a.apps.includes(HOST.app);
async function reload() { try { const r = await api?.addins?.('list'); installed = Array.isArray(r) ? r : []; } catch { installed = []; } }
export const all = () => [...BUILTIN.filter(forMe), ...installed.filter(forMe)];
export const enabledAddins = () => all().filter((a) => isEnabled(a.id));

function setEnabled(a, on) {
  const s = off(); if (on) s.delete(a.id); else s.add(a.id); setOff(s);
  a.onToggle?.(on);
  if (!on && paneAddin?.id === a.id) closeTaskPane();
  HOST.onChange?.();
}

// ---------------------------------------------------------------- menú "Mis complementos" de la cinta
export function addinsMenu() {
  const items = [];
  for (const a of enabledAddins()) {
    if (a.pane || !a.builtin) items.push({ label: a.paneTitle || a.name, icon: a.icon || 'addins', run: () => openPane(a) });
    for (const c of a.commands || []) items.push({ label: c.label, icon: c.icon || 'addins', run: () => c.run() });
  }
  if (items.length) items.push('-');
  items.push({ label: 'Administrar complementos…', icon: 'settings', run: () => managerDialog() });
  items.push({ label: 'Instalar complemento desde archivo…', icon: 'open', run: () => install() });
  return items;
}

// ---------------------------------------------------------------- administrador
export async function managerDialog() {
  await reload();
  const list = h('div', { class: 'ad-list' });
  const draw = () => {
    const mine = all();
    list.replaceChildren(...mine.map((a) => {
      const on = isEnabled(a.id);
      const sw = h('input', { type: 'checkbox', checked: on ? true : null, 'aria-label': tf('Activar {0}', a.name) });
      sw.addEventListener('change', () => { setEnabled(a, sw.checked); draw(); });
      return h('div', { class: `ad-item${on ? '' : ' off'}` },
        h('span', { class: 'ad-ic', html: icon(a.icon || 'addins', 26) }),
        h('div', { class: 'ad-txt' }, h('b', { class: a.builtin ? '' : 'no-i18n' }, a.builtin ? t(a.name) : a.name), h('small', { class: a.builtin ? '' : 'no-i18n' }, a.builtin ? t(a.desc) : (a.description || '')),
          h('small', { class: 'ad-meta' }, `${a.builtin ? t('Incluido en Mi Oficina MX') : tf('Instalado · versión {0}', a.version || '1.0')}${a.author ? ` · ${a.author}` : ''}`)),
        h('div', { class: 'ad-act' },
          h('label', { class: 'ad-sw' }, sw, h('span', {}, on ? t('Activado') : t('Desactivado'))),
          on && (a.pane || !a.builtin) ? h('button', { class: 'btn', onclick: () => { list.closest('.modal')?.querySelector('.btn.primary')?.click(); setTimeout(() => openPane(a), 50); } }, t('Abrir')) : null,
          a.builtin ? null : h('button', { class: 'btn ghost', onclick: async () => { const r = await api.addins('remove', { id: a.id }); if (r?.error) { toast(r.error, { error: true }); return; } if (paneAddin?.id === a.id) closeTaskPane(); await reload(); draw(); HOST.onChange?.(); toast(tf('Complemento {0} quitado', a.name)); } }, t('Quitar'))));
    }));
    if (!mine.length) list.append(h('p', { class: 'muted' }, t('No hay complementos.')));
  };
  draw();
  const canInstall = !!api?.addins && navigator.userAgent.indexOf('Android') < 0;
  const foot = h('div', { class: 'ad-foot' },
    canInstall ? h('button', { class: 'btn', onclick: async () => { await install(); await reload(); draw(); } }, h('span', { html: icon('open', 16) }), ` ${t('Instalar desde archivo…')}`) : h('small', { class: 'muted' }, t('En Android solo están disponibles los complementos incluidos.')),
    h('details', { class: 'ad-help' }, h('summary', {}, t('¿Cómo hago mi propio complemento?')),
      h('p', {}, t('Un complemento es una página HTML. Puede ser un solo archivo .html o una carpeta con manifest.json e index.html. Se abre en un panel a la derecha y usa la API MiOficina:')),
      h('pre', { class: 'no-i18n' }, `const sel = await MiOficina.getSelection();   // { address, values }
await MiOficina.setValues('B2', [[1, 2], [3, 4]]);
await MiOficina.insertText('Hola');              // celda activa o cursor
const txt = await MiOficina.getSelectedText();
MiOficina.on('selectionChanged', (s) => …);
await MiOficina.notify('Listo');`),
      h('p', {}, t('En manifest.json: id, name, description, version, author, apps (["calcula", "escribiente"]) y entry (index.html). Por seguridad, el complemento no puede leer tus archivos ni usar el resto de la suite.'))));
  await modal({ title: t('Complementos'), body: h('div', { class: 'ad-box' }, list, foot), width: '680px', buttons: [{ label: 'Cerrar', value: true, primary: true }] });
}

export async function install(path) {
  if (!api?.addins) { toast(t('No disponible aquí.'), { error: true }); return null; }
  const ok = path || await modal({ title: t('Instalar complemento'), body: h('div', {}, h('p', {}, t('Elige el archivo .html del complemento o el manifest.json de su carpeta.')), h('p', { class: 'muted' }, t('Instala solo complementos de personas en las que confías. Se ejecutan aislados: no pueden abrir tus archivos, pero sí ver y cambiar el documento abierto cuando los usas.'))), buttons: [{ label: 'Cancelar', value: null }, { label: 'Elegir archivo…', primary: true, value: true }] });
  if (!ok) return null;
  const r = await api.addins('install', path ? { path } : {});
  if (!r) return null;
  if (r.error) { toast(r.error, { error: true, ms: 7000 }); return null; }
  await reload(); HOST.onChange?.();
  const a = installed.find((x) => x.id === r.id);
  toast(tf('Complemento {0} instalado', r.name));
  if (a && forMe(a)) { const s = off(); s.delete(a.id); setOff(s); openPane(a); } else if (a) toast(t('Este complemento es para otra app de la suite.'));
  return r;
}

// ---------------------------------------------------------------- panel de tareas
export function openPane(a) {
  if (!isEnabled(a.id)) return;
  closeTaskPane(); // primero se cierra el panel anterior (su onClose limpia paneFrame)
  let body;
  if (a.builtin) body = a.pane();
  else {
    paneFrame = h('iframe', { src: `app://suite/complementos/${encodeURIComponent(a.id)}/${(a.entry || 'index.html').split('/').map(encodeURIComponent).join('/')}`, sandbox: 'allow-scripts allow-forms allow-modals allow-popups', title: a.name, referrerpolicy: 'no-referrer' });
    body = paneFrame;
  }
  paneAddin = a;
  openTaskPane({ id: `addin:${a.id}`, title: a.builtin ? (a.paneTitle || a.name) : a.name, body, width: Math.max(260, Math.min(520, Number(a.width) || 320)), onClose: () => { paneFrame = null; paneAddin = null; HOST.onChange?.(); } });
  HOST.onChange?.();
}
// llama a la API de la app activa (la usan los complementos incluidos que sirven en varias apps)
export const hostCall = async (method, ...args) => HOST?.api?.[method]?.(...args);
export const paneOpen = () => !!currentTaskPane()?.startsWith('addin:');

// API para los complementos instalados (postMessage desde su iframe)
const METHODS = ['info', 'getSelection', 'getValues', 'setValues', 'getSelectedText', 'insertText', 'getDocumentText', 'notify'];
async function onMessage(e) {
  if (!paneFrame || e.source !== paneFrame.contentWindow) return;
  const m = e.data || {}; if (m.__mo !== 'call') return;
  const reply = (x) => paneFrame?.contentWindow?.postMessage({ __mo: 'res', id: m.id, ...x }, '*');
  if (!METHODS.includes(m.method)) { reply({ error: tf('Método desconocido: {0}', m.method) }); return; }
  try {
    let result;
    if (m.method === 'notify') { toast(String(m.args?.[0] ?? '').slice(0, 300)); result = true; }
    else if (m.method === 'info') result = { app: HOST.app, appName: HOST.name, addin: paneAddin?.id, lang: document.documentElement.lang || 'es', ...(HOST.api.info?.() || {}) };
    else if (!HOST.api[m.method]) throw new Error(tf('{0} no está disponible en esta app', m.method));
    else result = await HOST.api[m.method](...(Array.isArray(m.args) ? m.args : []));
    reply({ result: JSON.parse(JSON.stringify(result ?? null)) });
  } catch (err) { reply({ error: String(err?.message || err) }); }
}
// avisa al complemento abierto (p. ej. cuando cambia la selección)
export function emit(type, data) { paneFrame?.contentWindow?.postMessage({ __mo: 'event', type, data: JSON.parse(JSON.stringify(data ?? null)) }, '*'); }
// calendario sencillo de los complementos "Selector de fecha"
export function datePicker(onPick, hint = 'Haz clic en un día para escribirlo en la celda activa.') {
  const now = new Date(); let y = now.getFullYear(), m = now.getMonth();
  const box = h('div', { class: 'ad-cal' });
  const draw = () => {
    const first = new Date(y, m, 1).getDay(); const days = new Date(y, m + 1, 0).getDate(); const startPad = (first + 6) % 7; // lunes primero
    const cells = []; for (let i = 0; i < startPad; i++) cells.push(h('span'));
    for (let d = 1; d <= days; d++) { const today = y === now.getFullYear() && m === now.getMonth() && d === now.getDate(); cells.push(h('button', { class: `ad-day${today ? ' hoy' : ''}`, onclick: () => onPick(y, m, d) }, String(d))); }
    box.replaceChildren(
      h('div', { class: 'ad-cal-head' }, h('button', { class: 'btn ghost', 'aria-label': t('Mes anterior'), onclick: () => { m--; if (m < 0) { m = 11; y--; } draw(); } }, '‹'), h('b', {}, `${t(MESES[m][0].toUpperCase() + MESES[m].slice(1))} ${y}`), h('button', { class: 'btn ghost', 'aria-label': t('Mes siguiente'), onclick: () => { m++; if (m > 11) { m = 0; y++; } draw(); } }, '›')),
      h('div', { class: 'ad-cal-grid' }, ...['L', 'M', 'M', 'J', 'V', 'S', 'D'].map((x) => h('i', {}, x)), ...cells),
      h('button', { class: 'btn', onclick: () => onPick(now.getFullYear(), now.getMonth(), now.getDate()) }, t('Hoy')),
      h('p', { class: 'muted small' }, t(hint)));
  };
  draw();
  return box;
}
export { esc };
