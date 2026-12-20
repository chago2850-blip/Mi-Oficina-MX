// Calcula Datos — complementos (0.24): la API que ven los complementos instalados (selección, leer y
// escribir valores) y los complementos incluidos: Funciones para México, Herramientas de texto,
// Selector de fecha y Datos de ejemplo. GPL-3.0
import { h, toast, form, t, tf } from '../../shared/office.js';
import * as AD from '../../shared/complementos.js';
import { sinAcentos } from '../../shared/addins-lib.js';
import { setMxFunctions } from './fx5.js';
import { parseRange, rangeStr } from './workbook.js';

let C = null; // { wb, grid, shell, act, refresh, refreshCharts, onCommand }
const toSerial = (y, m, d) => Math.round((Date.UTC(y, m, d) - Date.UTC(1899, 11, 30)) / 864e5);

export async function init(ctx) {
  C = ctx;
  await AD.initAddins({
    app: 'calcula', name: 'Calcula Datos',
    onChange: () => { C.wb.calcCache?.clear?.(); C.grid.invalidate?.(); C.grid.draw(); },
    api: {
      info: () => ({ doc: C.shell.doc.name, sheet: C.wb.sheet.name, sheets: C.wb.sheets.map((s) => s.name) }),
      getSelection: () => { const g = C.grid.range; return { address: rangeStr(g), sheet: C.wb.sheet.name, row: g.r1 + 1, col: g.c1 + 1, values: values(g) }; },
      getValues: (ref) => { const g = range(ref); return values(g); },
      setValues: (ref, data) => {
        if (!Array.isArray(data)) data = [[data]]; else if (!Array.isArray(data[0])) data = [data];
        if (data.length > 5000 || data.some((r) => r.length > 500)) throw new Error(t('Demasiados datos'));
        const g = ref ? range(ref) : C.grid.range;
        C.act(t('Complemento'), () => data.forEach((row, i) => row.forEach((v, j) => C.wb.setInput(g.r1 + i, g.c1 + j, v == null ? '' : typeof v === 'string' ? v : String(v)))));
        C.refreshCharts?.(); C.grid.draw(); C.refresh(); C.shell.markDirty();
        return rangeStr({ r1: g.r1, c1: g.c1, r2: g.r1 + data.length - 1, c2: g.c1 + Math.max(...data.map((r) => r.length)) - 1 });
      },
      getSelectedText: () => { const d = C.wb.display(C.grid.sel.r, C.grid.sel.c); return d?.text ?? ''; },
      insertText: (text) => { const { r, c } = C.grid.sel; C.act(t('Complemento'), () => C.wb.setInput(r, c, String(text ?? ''))); C.grid.draw(); C.refresh(); C.shell.markDirty(); return true; },
      getDocumentText: () => { const u = C.wb.usedRange(); return values(u).map((r) => r.map((v) => v ?? '').join('\t')).join('\n'); },
    },
  });
}
function range(ref) {
  const g = parseRange(String(ref || '').replace(/\$/g, '').toUpperCase());
  if (!g) throw new Error(tf('Rango no válido: {0}', ref));
  if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > 200000) throw new Error(t('El rango es demasiado grande'));
  return g;
}
function values(g) {
  const out = [];
  for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 4999); r++) { const row = []; for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 499); c++) { const v = C.wb.value(r, c); row.push(v && typeof v === 'object' ? (C.wb.display(r, c)?.text ?? null) : v ?? null); } out.push(row); }
  return out;
}
export const selectionChanged = () => { if (AD.paneOpen()) { const g = C.grid.range; AD.emit('selectionChanged', { address: rangeStr(g), sheet: C.wb.sheet.name }); } };

// ================================================================ complementos incluidos
// transforma el texto de las celdas seleccionadas (las fórmulas no se tocan)
function mapText(label, fn) {
  const g = C.grid.range; const u = C.wb.usedRange(); let n = 0;
  const r2 = Math.min(g.r2, u.r2), c2 = Math.min(g.c2, u.c2);
  C.act(t(label), () => {
    for (let r = g.r1; r <= r2; r++) for (let c = g.c1; c <= c2; c++) {
      const raw = C.wb.raw(r, c); if (raw == null || (typeof raw === 'string' && raw.startsWith('='))) continue;
      const v = String(raw); const nv = fn(v); if (nv !== v && nv != null) { C.wb.setInput(r, c, nv); n++; }
    }
  });
  C.grid.draw(); C.refresh(); C.refreshCharts?.(); C.shell.markDirty();
  toast(tf('{0} celdas cambiadas', n));
}

AD.registerBuiltin({
  id: 'mx-funciones', name: 'Funciones para México', icon: 'currency', apps: ['calcula'],
  desc: 'Agrega NUMLETRAS (cantidad con letra para cheques y facturas), VALIDARRFC y VALIDARCURP a las fórmulas.',
  onToggle: (on) => setMxFunctions(on),
  commands: [{ label: 'Cantidad con letra en la celda de al lado', icon: 'func', run: () => {
    const { r, c } = C.grid.sel; const v = C.wb.value(r, c);
    if (typeof v !== 'number') { toast(t('Selecciona una celda con una cantidad.'), { error: true }); return; }
    const ref = rangeStr({ r1: r, c1: c, r2: r, c2: c });
    C.act(t('Cantidad con letra'), () => C.wb.setInput(r, c + 1, `=NUMLETRAS(${ref})`)); C.grid.select(r, c + 1); C.refresh(); C.shell.markDirty();
  } }],
});
AD.registerBuiltin({
  id: 'herramientas-texto', name: 'Herramientas de texto', icon: 'changeCase', apps: ['calcula'],
  desc: 'Limpia el texto de las celdas seleccionadas: quitar acentos, espacios de más, extraer números y agregar texto al inicio o al final.',
  commands: [
    { label: 'Quitar acentos', icon: 'changeCase', run: () => mapText('Quitar acentos', sinAcentos) },
    { label: 'Quitar espacios de más', icon: 'clear', run: () => mapText('Quitar espacios de más', (v) => v.replace(/\s+/g, ' ').trim()) },
    { label: 'Dejar solo los números', icon: 'decInc', run: () => mapText('Dejar solo los números', (v) => v.replace(/[^\d.,-]/g, '')) },
    { label: 'Agregar texto al inicio o al final…', icon: 'textbox', run: async () => {
      const v = await form('Agregar texto', [{ name: 'pre', label: 'Al inicio', value: '' }, { name: 'post', label: 'Al final', value: '' }], 'Aceptar');
      if (v && (v.pre || v.post)) mapText('Agregar texto', (x) => `${v.pre}${x}${v.post}`);
    } },
  ],
});
AD.registerBuiltin({
  id: 'selector-fecha', name: 'Selector de fecha', paneTitle: 'Selector de fecha', icon: 'recover', apps: ['calcula'],
  desc: 'Un calendario en un panel para escribir fechas en la celda activa con un clic.',
  pane: () => AD.datePicker((y, m, d) => {
    const { r, c } = C.grid.sel;
    C.act(t('Insertar fecha'), () => { C.wb.setInput(r, c, String(toSerial(y, m, d))); C.wb.setStyle(r, c, { fmt: 'dd/mm/yyyy' }); });
    C.grid.select(r + 1, c); C.refresh(); C.shell.markDirty(); C.grid.canvas.focus();
  }),
});
AD.registerBuiltin({
  id: 'datos-ejemplo', name: 'Datos de ejemplo', icon: 'table', apps: ['calcula'],
  desc: 'Inserta una tabla de ventas de ejemplo para practicar fórmulas, tablas dinámicas y gráficos.',
  commands: [{ label: 'Insertar datos de ejemplo', icon: 'table', run: () => {
    const g = C.grid.sel; const prods = ['Papel bond', 'Tóner', 'Bolígrafos', 'Carpetas', 'Engrapadora', 'Memoria USB'];
    const zonas = ['Norte', 'Centro', 'Sur', 'Occidente']; const vend = ['Ana', 'Luis', 'Sofía', 'Carlos', 'María'];
    let seed = 7; const rnd = () => { seed = (seed * 9301 + 49297) % 233280; return seed / 233280; };
    const rows = [['Fecha', 'Zona', 'Vendedor', 'Producto', 'Cantidad', 'Precio', 'Total']];
    for (let i = 0; i < 40; i++) { const q = 1 + Math.floor(rnd() * 20); const p = [95, 1350, 120, 45, 145, 180][i % 6]; rows.push([String(toSerial(2026, Math.floor(i / 4) % 12, 1 + Math.floor(rnd() * 27))), zonas[Math.floor(rnd() * 4)], vend[Math.floor(rnd() * 5)], prods[i % 6], String(q), String(p), null]); }
    C.act(t('Datos de ejemplo'), () => rows.forEach((row, i) => row.forEach((v, j) => {
      const r = g.r + i, c = g.c + j;
      if (i && j === 6) C.wb.setInput(r, c, `=${rangeStr({ r1: r, c1: g.c + 4, r2: r, c2: g.c + 4 })}*${rangeStr({ r1: r, c1: g.c + 5, r2: r, c2: g.c + 5 })}`); else C.wb.setInput(r, c, v);
      if (!i) C.wb.setStyle(r, c, { b: true, fill: '#DFF5EE', color: '#0A4A3A' });
      else if (j === 0) C.wb.setStyle(r, c, { fmt: 'dd/mm/yyyy' }); else if (j >= 5) C.wb.setStyle(r, c, { fmt: '"$"#,##0.00' });
    })));
    C.grid.selectRange({ r1: g.r, c1: g.c, r2: g.r + rows.length - 1, c2: g.c + 6 }); C.refreshCharts?.(); C.refresh(); C.shell.markDirty();
  } }],
});

export { AD };
