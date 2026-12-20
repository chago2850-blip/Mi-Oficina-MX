// Complementos incluidos para Escribiente e Impresiona (0.24): Cantidad con letra, Selector de fecha
// y Herramientas de texto. Trabajan con la API de la app (texto seleccionado e insertar texto). GPL-3.0
import { toast, form, t, tf } from './office.js';
import * as AD from './complementos.js';
import { cantidadConLetra, sinAcentos, MESES } from './addins-lib.js';

const fechaLarga = (y, m, d) => `${d} de ${MESES[m]} de ${y}`;

AD.registerBuiltin({
  id: 'cantidad-letra', name: 'Cantidad con letra', icon: 'currency', apps: ['escribiente', 'impresiona'],
  desc: 'Escribe una cantidad con letra, como en cheques, recibos y oficios: $1,234.56 (MIL DOSCIENTOS TREINTA Y CUATRO PESOS 56/100 M.N.).',
  commands: [{ label: 'Insertar cantidad con letra…', icon: 'currency', run: async () => {
    const sel = String((await AD.hostCall('getSelectedText')) || '').replace(/[$,\s]/g, '');
    const v = await form('Cantidad con letra', [
      { name: 'n', label: 'Cantidad', value: /^-?\d+(\.\d+)?$/.test(sel) ? sel : '' },
      { name: 'mon', label: 'Moneda', type: 'select', value: 'PESOS', options: [['PESOS', 'Pesos (M.N.)'], ['DÓLARES', 'Dólares (USD)'], ['', 'Solo el número']] },
      { name: 'num', label: 'Escribir también la cantidad con número', type: 'checkbox', value: true },
    ], 'Insertar');
    if (!v) return;
    const n = Number(String(v.n).replace(/[$,\s]/g, ''));
    if (!String(v.n).trim() || !Number.isFinite(n)) { toast(t('Escribe una cantidad válida.'), { error: true }); return; }
    const letras = cantidadConLetra(n, v.mon, v.mon === 'PESOS' ? 'M.N.' : v.mon ? 'USD' : '');
    const num = `$${n.toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    AD.hostCall('insertText', v.num ? `${num} (${letras})` : letras);
  } }],
});
AD.registerBuiltin({
  id: 'selector-fecha-esc', name: 'Selector de fecha', paneTitle: 'Selector de fecha', icon: 'recover', apps: ['escribiente', 'impresiona'],
  desc: 'Un calendario en un panel para escribir fechas completas (20 de diciembre de 2026) donde está el cursor.',
  pane: () => AD.datePicker((y, m, d) => AD.hostCall('insertText', fechaLarga(y, m, d)), 'Haz clic en un día para escribirlo donde está el cursor.'),
});
const SPACES = /[ \t\u00a0]+/g;
AD.registerBuiltin({
  id: 'herramientas-texto-esc', name: 'Herramientas de texto', icon: 'changeCase', apps: ['escribiente', 'impresiona'],
  desc: 'Quita acentos o espacios de más en el texto seleccionado.',
  commands: [
    { label: 'Quitar acentos de la selección', icon: 'changeCase', run: () => replaceSel(sinAcentos) },
    { label: 'Quitar espacios de más en la selección', icon: 'clear', run: () => replaceSel((s) => s.replace(SPACES, ' ')) },
  ],
});
async function replaceSel(fn) {
  const txt = (await AD.hostCall('getSelectedText')) || ''; if (!txt) { toast(t('Selecciona el texto primero.')); return; }
  const out = fn(txt); if (out === txt) { toast(t('No hubo cambios.')); return; }
  AD.hostCall('insertText', out); toast(tf('Se cambió el texto seleccionado ({0} caracteres).', out.length));
}
