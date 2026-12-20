// Calcula Datos — Obtener datos desde una base de datos SQLite (.sqlite, .db, .sqlite3).
// El motor (sql.js, WebAssembly) vive en apps/calcula/sqlite.js y se carga solo la primera vez.
// La base se abre en memoria a partir de una copia del archivo: nunca se modifica el original. GPL-3.0
import { h, modal, toast, t, tf } from '../../shared/office.js';

let loading = null;
export function loadEngine() {
  if (window.__miOficinaSqlite) return window.__miOficinaSqlite();
  return (loading ||= new Promise((res, rej) => {
    const s = document.createElement('script'); s.src = 'sqlite.js';
    s.onload = () => (window.__miOficinaSqlite ? window.__miOficinaSqlite().then(res, rej) : rej(new Error(t('No se pudo cargar el motor SQLite'))));
    s.onerror = () => { loading = null; rej(new Error(t('No se pudo cargar el motor SQLite'))); };
    document.head.append(s);
  }));
}
export const isSqlite = (bytes) => bytes?.length >= 16 && new TextDecoder().decode(bytes.subarray(0, 15)) === 'SQLite format 3';
export const quoteId = (n) => `"${String(n).replace(/"/g, '""')}"`;
const cell = (v) => (v instanceof Uint8Array ? `[BLOB ${v.length} bytes]` : typeof v === 'bigint' ? Number(v) : v);

export async function openDb(bytes) {
  if (!isSqlite(bytes)) throw new Error(t('El archivo no es una base de datos SQLite'));
  const SQL = await loadEngine();
  return new SQL.Database(bytes);
}
// Tablas y vistas (sin las internas de SQLite), con número de filas y columnas
export function listObjects(db) {
  const r = db.exec("SELECT name, type FROM sqlite_master WHERE type IN ('table','view') AND name NOT LIKE 'sqlite_%' ORDER BY type, name");
  return (r[0]?.values || []).map(([name, type]) => {
    let rows = null; let cols = [];
    try { rows = db.exec(`SELECT COUNT(*) FROM ${quoteId(name)}`)[0].values[0][0]; } catch { /* vista con error */ }
    try { cols = (db.exec(`PRAGMA table_info(${quoteId(name)})`)[0]?.values || []).map((x) => ({ name: x[1], type: x[2] })); } catch { /* */ }
    return { name, type, rows, cols };
  });
}
// Ejecuta una consulta y la devuelve como { cols, rows }; con varias sentencias usa la última que da filas
export function runSql(db, sql, limit = Infinity) {
  const stmt = db.prepare(sql);
  try {
    const cols = stmt.getColumnNames(); const rows = [];
    while (rows.length < limit && stmt.step()) rows.push(stmt.get().map(cell));
    // nombres de columna únicos (SELECT a.id, b.id …)
    const seen = {}; const names = cols.map((c, i) => { const n = c || `${t('Columna')}${i + 1}`; if (seen[n] == null) { seen[n] = 1; return n; } seen[n]++; return `${n}_${seen[n]}`; });
    return { cols: names, rows };
  } finally { stmt.free(); }
}
export const sourceSql = (src) => (src.sql && src.sql.trim()) || `SELECT * FROM ${quoteId(src.table)}`;
export async function readSqlite(src, bytes) {
  const db = await openDb(bytes);
  try { return runSql(db, sourceSql(src)); } finally { db.close(); }
}

// Navegador: elegir una o varias tablas/vistas, o escribir una consulta SQL, con vista previa.
// Devuelve [{ table } …] o [{ sql }] o null.
export async function navigator(bytes, fileName) {
  let db; try { db = await openDb(bytes); } catch (e) { toast(e.message, { error: true, ms: 7000 }); return null; }
  try {
    const objs = listObjects(db);
    if (!objs.length) toast(t('La base de datos no tiene tablas; puedes escribir una consulta SQL.'));
    let mode = objs.length ? 'table' : 'sql'; let current = objs[0]?.name || null;
    const checked = new Set(current ? [current] : []);
    const preview = h('div', { class: 'qe-grid sq-prev no-i18n' });
    const info = h('div', { class: 'muted small sq-info' });
    const sqlIn = h('textarea', { class: 'sq-sql no-i18n', rows: 6, spellcheck: 'false', placeholder: 'SELECT * FROM …' }, objs[0] ? `SELECT *\nFROM ${quoteId(objs[0].name)}\nLIMIT 1000` : '');
    const showTable = (tb, total) => {
      const tbl = h('table', {}, h('thead', {}, h('tr', {}, ...tb.cols.map((c) => h('th', {}, c)))), h('tbody', {}, ...tb.rows.map((r) => h('tr', {}, ...r.map((v) => h('td', { class: typeof v === 'number' ? 'num' : v == null ? 'nul' : '' }, v == null ? 'null' : String(v)))))));
      preview.replaceChildren(tbl);
      info.textContent = tf('{0} columnas · {1} filas', tb.cols.length, total ?? tb.rows.length) + (tb.rows.length < (total ?? 0) ? ` · ${tf('vista previa de {0}', tb.rows.length)}` : '');
    };
    const showErr = (msg) => { preview.replaceChildren(h('div', { class: 'qe-err' }, msg)); info.textContent = ''; };
    const previewTable = (name) => { try { const o = objs.find((x) => x.name === name); showTable(runSql(db, `SELECT * FROM ${quoteId(name)}`, 100), o?.rows); } catch (e) { showErr(e.message); } };
    const previewSql = () => { try { const tb = runSql(db, sqlIn.value, 200); showTable(tb); if (tb.rows.length === 200) info.textContent += ` · ${t('vista previa de 200')}`; } catch (e) { showErr(e.message); } };
    const list = h('div', { class: 'sq-list no-i18n' });
    const drawList = () => list.replaceChildren(...objs.map((o) => h('label', { class: `sq-item${mode === 'table' && current === o.name ? ' on' : ''}`, onclick: (e) => { if (e.target.tagName === 'INPUT') return; mode = 'table'; current = o.name; sync(); } },
      h('input', { type: 'checkbox', checked: checked.has(o.name) ? true : null, onchange: (e) => { if (e.target.checked) checked.add(o.name); else checked.delete(o.name); current = o.name; mode = 'table'; sync(); } }),
      h('span', { class: 'sq-ic' }, o.type === 'view' ? '◫' : '▦'),
      h('span', { class: 'sq-name' }, o.name),
      h('small', { class: 'muted' }, o.rows == null ? '' : tf('{0} filas', o.rows)))));
    const tabTable = h('button', { class: 'btn', onclick: () => { mode = 'table'; sync(); } }, t('Tablas y vistas'));
    const tabSql = h('button', { class: 'btn', onclick: () => { mode = 'sql'; sync(); } }, t('Consulta SQL'));
    const runBtn = h('button', { class: 'btn sq-run', onclick: previewSql }, t('Ejecutar vista previa'));
    const sqlBox = h('div', { class: 'sq-sqlbox' }, sqlIn, h('div', { class: 'sq-row' }, runBtn, h('span', { class: 'muted small' }, t('Solo lectura: la consulta trabaja sobre una copia; el archivo original no cambia.'))));
    const sync = () => {
      tabTable.classList.toggle('primary', mode === 'table'); tabSql.classList.toggle('primary', mode === 'sql');
      sqlBox.hidden = mode !== 'sql'; drawList();
      if (mode === 'table' && current) previewTable(current); else if (mode === 'sql' && sqlIn.value.trim()) previewSql(); else { preview.replaceChildren(); info.textContent = ''; }
    };
    sqlIn.addEventListener('keydown', (e) => { if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') { e.preventDefault(); previewSql(); } });
    const body = h('div', { class: 'sq-nav' },
      h('div', { class: 'sq-head' }, h('b', { class: 'no-i18n' }, fileName), h('div', { class: 'sq-tabs' }, tabTable, tabSql)),
      h('div', { class: 'sq-main' }, h('div', { class: 'sq-side' }, h('div', { class: 'muted small' }, t('Marca una o varias tablas para cargarlas')), list), h('div', { class: 'sq-right' }, sqlBox, info, preview)));
    sync();
    const r = await modal({ title: t('Navegador SQLite'), body, width: 'min(1100px, 94vw)', buttons: [{ label: 'Cancelar', value: null }, { label: 'Transformar datos', value: 'edit' }, { label: 'Cargar', primary: true, value: 'load' }] });
    if (!r) return null;
    if (mode === 'sql') { if (!sqlIn.value.trim()) return null; try { runSql(db, sqlIn.value, 1); } catch (e) { toast(e.message, { error: true, ms: 7000 }); return null; } return { action: r, items: [{ sql: sqlIn.value.trim() }] }; }
    const items = [...checked].map((table) => ({ table }));
    if (!items.length && current) items.push({ table: current });
    return items.length ? { action: r, items } : null;
  } finally { db.close(); }
}
