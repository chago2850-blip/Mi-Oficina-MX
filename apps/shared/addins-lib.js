// Utilidades de los complementos incluidos en Mi Oficina MX: cantidad con letra (como en cheques y
// facturas de México), validación de RFC y CURP con su dígito verificador, y texto sin acentos. GPL-3.0

const UNI = ['', 'UNO', 'DOS', 'TRES', 'CUATRO', 'CINCO', 'SEIS', 'SIETE', 'OCHO', 'NUEVE', 'DIEZ', 'ONCE', 'DOCE', 'TRECE', 'CATORCE', 'QUINCE', 'DIECISÉIS', 'DIECISIETE', 'DIECIOCHO', 'DIECINUEVE', 'VEINTE', 'VEINTIUNO', 'VEINTIDÓS', 'VEINTITRÉS', 'VEINTICUATRO', 'VEINTICINCO', 'VEINTISÉIS', 'VEINTISIETE', 'VEINTIOCHO', 'VEINTINUEVE'];
const DEC = ['', '', '', 'TREINTA', 'CUARENTA', 'CINCUENTA', 'SESENTA', 'SETENTA', 'OCHENTA', 'NOVENTA'];
const CEN = ['', 'CIENTO', 'DOSCIENTOS', 'TRESCIENTOS', 'CUATROCIENTOS', 'QUINIENTOS', 'SEISCIENTOS', 'SETECIENTOS', 'OCHOCIENTOS', 'NOVECIENTOS'];
function hasta999(n) {
  if (n === 0) return '';
  if (n === 100) return 'CIEN';
  const c = Math.floor(n / 100), r = n % 100;
  let s = CEN[c];
  if (r) { const t = r < 30 ? UNI[r] : `${DEC[Math.floor(r / 10)]}${r % 10 ? ` Y ${UNI[r % 10]}` : ''}`; s = s ? `${s} ${t}` : t; }
  return s;
}
// apócope ante sustantivo: "UNO" → "UN", "VEINTIUNO" → "VEINTIÚN"
const apocope = (s) => s.replace(/VEINTIUNO$/, 'VEINTIÚN').replace(/(^|\s)UNO$/, '$1UN');
export function enteroALetras(n) {
  n = Math.floor(Math.abs(n));
  if (n === 0) return 'CERO';
  if (n >= 1e15) return String(n);
  const grupos = [];
  let x = n; while (x > 0) { grupos.push(x % 1000); x = Math.floor(x / 1000); }
  const partes = [];
  for (let i = grupos.length - 1; i >= 0; i--) {
    const g = grupos[i]; if (!g) continue;
    if (i === 0) partes.push(hasta999(g));
    else if (i === 1) partes.push(g === 1 ? 'MIL' : `${apocope(hasta999(g))} MIL`);
    else if (i === 2) partes.push(g === 1 ? 'UN MILLÓN' : `${apocope(hasta999(g))} MILLONES`);
    else if (i === 3) partes.push(g === 1 ? 'MIL' : `${apocope(hasta999(g))} MIL`); // miles de millones
    else if (i === 4) partes.push(g === 1 ? 'UN BILLÓN' : `${apocope(hasta999(g))} BILLONES`);
  }
  // "MIL MILLONES": si el grupo de millones es 0 y hay miles de millones, se agrega MILLONES
  if (grupos.length > 3 && grupos[3] && !grupos[2]) { const k = partes.findIndex((p) => /MIL$/.test(p)); if (k >= 0) partes[k] += ' MILLONES'; }
  return partes.join(' ').replace(/\s+/g, ' ').trim();
}
// 1234.5 → "MIL DOSCIENTOS TREINTA Y CUATRO PESOS 50/100 M.N."
export function cantidadConLetra(v, moneda = 'PESOS', sufijo = 'M.N.') {
  const neg = v < 0; v = Math.abs(Number(v) || 0);
  let ent = Math.floor(v); let cent = Math.round((v - ent) * 100); if (cent === 100) { ent += 1; cent = 0; }
  let letras = enteroALetras(ent);
  if (!moneda) return `${neg ? 'MENOS ' : ''}${letras}${cent ? ` PUNTO ${enteroALetras(cent)}` : ''}`;
  letras = apocope(letras);
  const mon = String(moneda).toUpperCase();
  const de = /(MILLÓN|MILLONES|BILLÓN|BILLONES)$/.test(letras) ? ' DE' : '';
  const singular = ent === 1 ? mon.replace(/ES$/, '').replace(/S$/, '') : mon;
  return `${neg ? 'MENOS ' : ''}${letras}${de} ${singular} ${String(cent).padStart(2, '0')}/100${sufijo ? ` ${sufijo}` : ''}`.replace(/\s+/g, ' ').trim();
}

// RFC (persona moral 12 caracteres, física 13) con fecha válida y dígito verificador del SAT
const RFC_DIC = '0123456789ABCDEFGHIJKLMN&OPQRSTUVWXYZ Ñ';
export function validarRFC(rfc) {
  const s = String(rfc || '').trim().toUpperCase();
  if (s === 'XAXX010101000' || s === 'XEXX010101000') return true; // RFC genéricos del SAT (público en general, extranjeros)
  const m = /^([A-ZÑ&]{3,4})(\d{2})(\d{2})(\d{2})([A-Z\d]{2})([A\d])$/.exec(s);
  if (!m) return false;
  const mes = +m[3], dia = +m[4]; if (mes < 1 || mes > 12 || dia < 1 || dia > 31) return false;
  const base = (s.length === 12 ? ` ${s}` : s).slice(0, 12);
  let suma = 0; for (let i = 0; i < 12; i++) { const k = RFC_DIC.indexOf(base[i]); if (k < 0) return false; suma += k * (13 - i); }
  const r = 11 - (suma % 11); const dv = r === 11 ? '0' : r === 10 ? 'A' : String(r);
  return dv === s[s.length - 1];
}
// CURP de 18 caracteres con dígito verificador de RENAPO
const CURP_DIC = '0123456789ABCDEFGHIJKLMNÑOPQRSTUVWXYZ';
export function validarCURP(curp) {
  const s = String(curp || '').trim().toUpperCase();
  if (!/^[A-Z][AEIOUX][A-Z]{2}\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])[HMX](AS|BC|BS|CC|CL|CM|CS|CH|DF|DG|GT|GR|HG|JC|MC|MN|MS|NT|NL|OC|PL|QT|QR|SP|SL|SR|TC|TS|TL|VZ|YN|ZS|NE)[B-DF-HJ-NP-TV-Z]{3}[A-Z\d]\d$/.test(s)) return false;
  let suma = 0; for (let i = 0; i < 17; i++) suma += CURP_DIC.indexOf(s[i]) * (18 - i);
  return (10 - (suma % 10)) % 10 === Number(s[17]);
}
export const sinAcentos = (s) => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, (c, i, all) => (c === '\u0303' && /[nN]/.test(all[i - 1]) ? c : '')).normalize('NFC');
export const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
