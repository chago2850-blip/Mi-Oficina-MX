// Mi Oficina MX — corrector ortográfico propio (Hunspell de español de México, el mismo diccionario
// de LibreOffice, con nspell). En macOS y Windows Chromium usa el corrector del sistema, que subraya
// pero no da sugerencias en español ni deja revisar palabras sueltas; en Linux su diccionario se
// descarga de Internet. Con este diccionario incluido la revisión y las sugerencias funcionan igual
// en los tres sistemas y sin conexión. GPL-3.0
const fs = require('node:fs');
const path = require('node:path');

let sp = null; let loading = null; let userFile = null;
const userWords = new Set();

function dictDir() {
  // dictionary-es-mx es un módulo ES: se leen sus archivos directamente
  return path.join(__dirname, '..', 'node_modules', 'dictionary-es-mx');
}
function load() {
  if (sp) return sp;
  const nspell = require('nspell');
  const dir = dictDir();
  sp = nspell(fs.readFileSync(path.join(dir, 'index.aff')), fs.readFileSync(path.join(dir, 'index.dic')));
  for (const w of userWords) sp.add(w);
  return sp;
}
// carga en segundo plano (tarda menos de un segundo) para que la primera revisión sea inmediata
function warm() { if (!loading) loading = new Promise((r) => setTimeout(() => { try { load(); } catch (e) { console.warn('[ortografía]', e.message); } r(); }, 1500)); return loading; }

function init(dataDir) {
  userFile = path.join(dataDir, 'diccionario-usuario.txt');
  try { fs.readFileSync(userFile, 'utf8').split(/\r?\n/).map((w) => w.trim()).filter(Boolean).forEach((w) => userWords.add(w)); } catch { /* sin archivo */ }
  warm();
}

const LETTER = /^[\p{L}][\p{L}\p{M}'’]*$/u;
function correct(w) {
  w = String(w || '').replace(/’/g, "'");
  if (!LETTER.test(w) || w.length < 2) return true;
  if (userWords.has(w) || userWords.has(w.toLowerCase())) return true;
  const s = load();
  if (s.correct(w)) return true;
  // TODO EN MAYÚSCULAS: se revisa como palabra normal
  if (w === w.toUpperCase() && s.correct(w[0] + w.slice(1).toLowerCase())) return true;
  return s.correct(w.toLowerCase());
}

const strip = (w) => w.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
function lev(a, b) {
  const m = a.length, n = b.length; const d = Array.from({ length: m + 1 }, (_, i) => [i]);
  for (let j = 1; j <= n; j++) d[0][j] = j;
  for (let i = 1; i <= m; i++) for (let j = 1; j <= n; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
  return d[m][n];
}
const ACC = { a: 'á', e: 'é', i: 'í', o: 'ó', u: 'ú', n: 'ñ', A: 'Á', E: 'É', I: 'Í', O: 'Ó', U: 'Ú', N: 'Ñ' };
function suggest(w) {
  w = String(w || '').trim(); if (!w || correct(w)) return [];
  const s = load();
  const out = [];
  // en español el error más común es la tilde o la eñe que falta: esas van primero
  const chars = [...w];
  chars.forEach((c, i) => { if (ACC[c]) { const v = chars.slice(); v[i] = ACC[c]; const cand = v.join(''); if (s.correct(cand)) out.push(cand); } });
  for (const c of s.suggest(w)) if (!out.includes(c)) out.push(c);
  const base = strip(w);
  const ranked = out.map((c, i) => ({ c, k: (strip(c) === base ? 0 : 10) + lev(c.toLowerCase(), w.toLowerCase()) + i * 0.01 })).sort((a, b) => a.k - b.k).map((x) => x.c);
  // respeta las mayúsculas de la palabra original
  const up = w === w.toUpperCase() && w.length > 1; const cap = w[0] === w[0].toUpperCase() && w[0] !== w[0].toLowerCase();
  const fix = (c) => (up ? c.toUpperCase() : cap ? c[0].toUpperCase() + c.slice(1) : c);
  return [...new Set(ranked.map(fix))].slice(0, 8);
}
function addWord(w) {
  w = String(w || '').trim(); if (!w) return false;
  userWords.add(w); if (sp) sp.add(w);
  try { if (userFile) fs.appendFileSync(userFile, `${w}\n`); } catch { /* sin permiso */ }
  return true;
}
function check(words) { return (Array.isArray(words) ? words : []).map((w) => !correct(w)); }

module.exports = { init, warm, correct, suggest, addWord, check };
