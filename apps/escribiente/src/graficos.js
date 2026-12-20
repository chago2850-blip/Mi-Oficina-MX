// Escribiente — gráficos editables como en Word: se insertan desde Insertar → Gráfico, los datos se
// editan en una pequeña hoja (doble clic sobre el gráfico) y se guardan en .docx como gráficos de
// verdad (DrawingML, con su libro de Excel incrustado para que Word pueda editar los datos). Al abrir
// un .docx con gráficos de Word o de LibreOffice se leen sus datos y vuelven a ser editables. GPL-3.0
import JSZip from 'jszip';
import { h, modal, esc, t, toast } from '../../shared/office.js';
import { chartSvg, svgDataUrl } from '../../impresiona/src/charts.js';
import { chartSpaceXml } from '../../calcula/src/graficos.js';

export const TYPES = [['column', 'Columnas'], ['bar', 'Barras'], ['line', 'Líneas'], ['area', 'Área'], ['pie', 'Circular'], ['doughnut', 'Anillo'], ['scatter', 'Dispersión (XY)']];
export const COLORS = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478', '#9E480E'];
const THEME = { id: 'word', palette: COLORS, accent: COLORS[0], accent2: COLORS[1], text: '#404040', title: '#262626' };
const W0 = 480, H0 = 288;

let C = null;
export function init(ctx) {
  C = ctx;
  C.editor.addEventListener('dblclick', (e) => { const g = e.target.closest('img.chart'); if (g) { e.preventDefault(); edit(g); } });
}

export const sample = () => ({ type: 'column', title: t('Título del gráfico'), cats: [t('Categoría 1'), t('Categoría 2'), t('Categoría 3'), t('Categoría 4')], series: [{ name: t('Serie 1'), values: [4.3, 2.5, 3.5, 4.5] }, { name: t('Serie 2'), values: [2.4, 4.4, 1.8, 2.8] }, { name: t('Serie 3'), values: [2, 2, 3, 5] }] });
export const modelOf = (img) => { try { return JSON.parse(img.dataset.chart); } catch { return null; } };

// SVG del gráfico al tamaño dado
export function svgOf(m, w = W0, hh = H0) {
  return chartSvg({ chartType: m.type, title: m.title, fx3d: m.fx3d, data: { cats: m.cats, series: m.series } }, THEME, w, hh);
}
export function imgHtml(m, w = W0, hh = H0, extra = '') {
  return `<img class="chart" width="${Math.round(w)}" height="${Math.round(hh)}" alt="${esc(m.title || t('Gráfico'))}" data-chart="${esc(JSON.stringify(m))}" src="${svgDataUrl(svgOf(m, w, hh))}"${extra}>`;
}
export function rerender(img, m = modelOf(img)) {
  if (!m) return;
  const w = img.width || W0, hh = img.height || H0;
  img.dataset.chart = JSON.stringify(m); img.src = svgDataUrl(svgOf(m, w, hh)); img.alt = m.title || t('Gráfico');
}

// ------------------------------------------------------------------ cuadro de datos (como la hoja de Word)
export function dataGrid(m) {
  const tbl = h('table', { class: 'gx-grid' });
  const cell = (v, cls) => h('td', {}, h('input', { value: v ?? '', class: cls || '', spellcheck: 'false' }));
  const build = () => {
    tbl.innerHTML = '';
    tbl.append(h('tr', {}, cell('', 'gx-corner'), ...m.series.map((s) => cell(s.name, 'gx-head'))));
    m.cats.forEach((c, i) => tbl.append(h('tr', {}, cell(c, 'gx-cat'), ...m.series.map((s) => cell(s.values[i], 'gx-num')))));
  };
  // lee la tabla de vuelta al modelo
  const read = () => {
    const rows = [...tbl.rows].map((r) => [...r.cells].map((c) => c.querySelector('input')?.value ?? ''));
    const head = rows[0].slice(1); const body = rows.slice(1);
    m.cats = body.map((r) => r[0]);
    m.series = head.map((name, k) => ({ name, values: body.map((r) => { const v = String(r[k + 1] ?? '').trim().replace(/[$%\s]/g, '').replace(/,(?=\d{1,2}$)/, '.').replace(/,/g, ''); const n = Number(v); return v === '' || !Number.isFinite(n) ? null : n; }) }));
    return m;
  };
  // pegar varias celdas (desde Calcula Datos, Excel o texto con tabuladores)
  tbl.addEventListener('paste', (e) => {
    const txt = e.clipboardData?.getData('text/plain') || ''; if (!/[\t\n]/.test(txt.trim())) return;
    e.preventDefault(); read();
    const td = e.target.closest('td'); const r0 = td.parentElement.rowIndex, c0 = td.cellIndex;
    const rows = txt.replace(/\r/g, '').replace(/\n$/, '').split('\n').map((l) => l.split('\t'));
    const matrix = [['', ...m.series.map((s) => s.name)], ...m.cats.map((c, i) => [c, ...m.series.map((s) => s.values[i] ?? '')])];
    rows.forEach((r, i) => r.forEach((v, j) => { const R = r0 + i, Cc = c0 + j; while (matrix.length <= R) matrix.push(['']); while (matrix[R].length <= Cc) matrix[R].push(''); matrix[R][Cc] = v; }));
    const cols = Math.max(...matrix.map((r) => r.length));
    m.series = Array.from({ length: cols - 1 }, (_, k) => ({ name: matrix[0][k + 1] || `${t('Serie')} ${k + 1}`, values: matrix.slice(1).map((r) => { const n = Number(String(r[k + 1] ?? '').replace(/[$,%\s]/g, '')); return r[k + 1] === '' || r[k + 1] == null || !Number.isFinite(n) ? null : n; }) }));
    m.cats = matrix.slice(1).map((r, i) => r[0] || `${t('Categoría')} ${i + 1}`);
    build(); tbl.dispatchEvent(new Event('input', { bubbles: true }));
  });
  build();
  return { el: tbl, read, build };
}

export async function chartDialog(m0) {
  const m = JSON.parse(JSON.stringify(m0 || sample()));
  const type = h('select', { name: 'type' }, ...TYPES.map(([v, l]) => h('option', { value: v, selected: v === m.type ? true : null }, t(l))));
  const title = h('input', { name: 'title', value: m.title || '' });
  const fx3d = h('input', { type: 'checkbox', name: 'fx3d', checked: m.fx3d !== false ? true : null });
  const g = dataGrid(m);
  const prev = h('div', { class: 'gx-prev' });
  const refresh = () => { g.read(); m.type = type.value; m.title = title.value; if (fx3d.checked) delete m.fx3d; else m.fx3d = false; prev.innerHTML = svgOf(m, 330, 210); };
  const btn = (label, fn) => h('button', { class: 'btn', type: 'button', onclick: () => { g.read(); fn(); g.build(); refresh(); } }, t(label));
  const tools = h('div', { class: 'gx-tools' },
    btn('Agregar categoría', () => { m.cats.push(`${t('Categoría')} ${m.cats.length + 1}`); m.series.forEach((s) => s.values.push(null)); }),
    btn('Quitar categoría', () => { if (m.cats.length > 1) { m.cats.pop(); m.series.forEach((s) => s.values.pop()); } }),
    btn('Agregar serie', () => { m.series.push({ name: `${t('Serie')} ${m.series.length + 1}`, values: m.cats.map(() => null) }); }),
    btn('Quitar serie', () => { if (m.series.length > 1) m.series.pop(); }),
    btn('Cambiar filas y columnas', () => { const cats = m.series.map((s) => s.name); const series = m.cats.map((c, i) => ({ name: c, values: m.series.map((s) => s.values[i]) })); m.cats = cats; m.series = series; }));
  const body = h('div', { class: 'gx-dlg', oninput: refresh, onchange: refresh },
    h('div', { class: 'gx-row' }, h('label', { class: 'field' }, h('span', {}, t('Tipo de gráfico')), type), h('label', { class: 'field' }, h('span', {}, t('Título del gráfico')), title), h('label', { class: 'chk' }, fx3d, h('span', {}, t('Efecto 3D')))),
    h('div', { class: 'gx-main' }, h('div', { class: 'gx-data' }, h('p', { class: 'gx-hint' }, t('Escriba o pegue los datos: la primera fila son los nombres de las series y la primera columna, las categorías. En Dispersión (XY), la primera serie son los valores de X.')), h('div', { class: 'gx-scroll' }, g.el), tools), prev));
  refresh();
  const ok = await modal({ title: m0 ? t('Editar datos del gráfico') : t('Insertar gráfico'), body, width: '860px', buttons: [{ label: t('Cancelar'), value: null }, { label: m0 ? t('Aceptar') : t('Insertar'), value: true, primary: true }] });
  if (!ok) return null;
  refresh();
  if (!m.series.length || !m.cats.length) { toast(t('El gráfico no tiene datos.')); return null; }
  return m;
}

export async function insert() {
  C.saveSelection();
  const m = await chartDialog(null); if (!m) return;
  const cw = C.contentWidth?.() || 600; const w = Math.min(W0, cw); const hh = Math.round((w * H0) / W0);
  C.restoreSelection();
  C.insertHTMLAtCursor(`<p style="text-align:center">${imgHtml(m, w, hh)}</p>`);
  C.shell.markDirty(); C.schedulePaginate();
}
export async function edit(img) {
  img = img || C.selImg?.();
  if (!img?.classList.contains('chart')) return;
  const m = await chartDialog(modelOf(img)); if (!m) return;
  rerender(img, m); C.shell.markDirty(); C.schedulePaginate();
}
// el tamaño cambió (tiradores de la imagen): se vuelve a dibujar nítido
export function resized(img) { if (img?.classList.contains('chart')) rerender(img); }

// ------------------------------------------------------------------ .docx: gráfico nativo
const X = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const col = (n) => { let s = ''; n += 1; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; };
export function toggle3d(img) { const m = modelOf(img); if (!m) return; if (m.fx3d === false) delete m.fx3d; else m.fx3d = false; rerender(img, m); C.shell.markDirty(); return m.fx3d !== false; }
export function chartPartXml(m) {
  const L = {
    catCells: m.cats.map((_, i) => ({ r: i + 1, c: 0 })), cats: m.cats.map(String),
    series: m.series.map((s, k) => ({ name: s.name, nameAt: { r: 0, c: k + 1 }, cells: m.cats.map((_, i) => ({ r: i + 1, c: k + 1 })), data: s.values })),
  };
  const xml = chartSpaceXml({ type: m.type, title: m.title, colors: COLORS, fx3d: m.fx3d }, L, 'Hoja1');
  if (!xml) return null;
  return xml.replace('</c:chartSpace>', '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>');
}
// libro de Excel mínimo con los datos (Word lo abre con "Editar datos")
export async function dataXlsx(m) {
  const z = new JSZip();
  const rows = [['', ...m.series.map((s) => s.name)], ...m.cats.map((c, i) => [c, ...m.series.map((s) => s.values[i])])];
  const cell = (v, r, c) => (v == null || v === '' ? '' : typeof v === 'number' ? `<c r="${col(c)}${r + 1}"><v>${v}</v></c>` : `<c r="${col(c)}${r + 1}" t="inlineStr"><is><t>${X(v)}</t></is></c>`);
  z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  z.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Hoja1" sheetId="1" r:id="rId1"/></sheets></workbook>');
  z.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
  z.file('xl/worksheets/sheet1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows.map((r, i) => `<row r="${i + 1}">${r.map((v, c) => cell(v, i, c)).join('')}</row>`).join('')}</sheetData></worksheet>`);
  return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
// cambia las imágenes de respaldo marcadas EscChart{k} por gráficos nativos dentro del paquete
export async function embedDocxCharts(zip, models) {
  let d = await zip.file('word/document.xml').async('string');
  let rels = await zip.file('word/_rels/document.xml.rels').async('string');
  let ct = await zip.file('[Content_Types].xml').async('string');
  for (const [k, m] of models.entries()) {
    const xml = chartPartXml(m); if (!xml) continue;
    const re = new RegExp(`(<wp:docPr\\b[^>]*?)name="EscChart${k}"([^>]*>(?:</wp:docPr>)?)(?:<wp:cNvGraphicFramePr>[\\s\\S]*?</wp:cNvGraphicFramePr>|<wp:cNvGraphicFramePr/>)?<a:graphic\\b[\\s\\S]*?</a:graphic>`);
    if (!re.test(d)) continue;
    d = d.replace(re, (_, a, b) => `${a}name="${X(m.title || `${t('Gráfico')} ${k + 1}`)}"${b}<wp:cNvGraphicFramePr/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdEscChart${k}"/></a:graphicData></a:graphic>`);
    zip.file(`word/charts/chart${k + 1}.xml`, xml);
    zip.file(`word/embeddings/Hoja_de_datos${k + 1}.xlsx`, await dataXlsx(m));
    zip.file(`word/charts/_rels/chart${k + 1}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Hoja_de_datos${k + 1}.xlsx"/></Relationships>`);
    rels = rels.replace('</Relationships>', `<Relationship Id="rIdEscChart${k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart${k + 1}.xml"/></Relationships>`);
    ct = ct.replace('</Types>', `<Override PartName="/word/charts/chart${k + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`);
  }
  if (!/Extension="xlsx"/.test(ct)) ct = ct.replace(/(<Types[^>]*>)/, '$1<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>');
  zip.file('word/document.xml', d); zip.file('word/_rels/document.xml.rels', rels); zip.file('[Content_Types].xml', ct);
}

// lee un gráfico de DrawingML (Word, LibreOffice, Calcula) con los datos guardados en su caché
const CNS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
export function chartFromXml(xml) {
  const d = new DOMParser().parseFromString(xml, 'application/xml');
  const plotArea = d.getElementsByTagNameNS(CNS, 'plotArea')[0]; if (!plotArea) return null;
  const plots = [...plotArea.children].filter((e) => /Chart$/.test(e.localName)); if (!plots.length) return null;
  const kid = (el, name) => [...(el?.children || [])].find((e) => e.localName === name);
  const p0 = plots[0];
  const type = { barChart: kid(p0, 'barDir')?.getAttribute('val') === 'bar' ? 'bar' : 'column', bar3DChart: kid(p0, 'barDir')?.getAttribute('val') === 'bar' ? 'bar' : 'column', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area', pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter', bubbleChart: 'scatter', radarChart: 'line' }[p0.localName];
  if (!type) return null;
  const pts = (el) => {
    if (!el) return [];
    const cache = el.getElementsByTagNameNS(CNS, 'strCache')[0] || el.getElementsByTagNameNS(CNS, 'numCache')[0] || el.getElementsByTagNameNS(CNS, 'strLit')[0] || el.getElementsByTagNameNS(CNS, 'numLit')[0];
    if (!cache) { const v = el.getElementsByTagNameNS(CNS, 'v')[0]; return v ? [v.textContent] : []; }
    const n = Number(kid(cache, 'ptCount')?.getAttribute('val') || 0); const out = Array(n).fill(null);
    for (const p of cache.getElementsByTagNameNS(CNS, 'pt')) out[Number(p.getAttribute('idx'))] = p.getElementsByTagNameNS(CNS, 'v')[0]?.textContent ?? null;
    return out;
  };
  const nums = (a) => a.map((v) => (v == null || v === '' || !Number.isFinite(Number(v)) ? null : Number(v)));
  const m = { type, title: '', cats: [], series: [] };
  const titleEl = kid(d.getElementsByTagNameNS(CNS, 'chart')[0], 'title');
  if (titleEl) m.title = [...titleEl.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 't')].map((e) => e.textContent).join('');
  for (const p of plots) for (const ser of [...p.children].filter((e) => e.localName === 'ser')) {
    const name = pts(kid(ser, 'tx'))[0] || `${t('Serie')} ${m.series.length + 1}`;
    if (type === 'scatter') {
      if (!m.series.length) { const xs = nums(pts(kid(ser, 'xVal'))); m.series.push({ name: 'X', values: xs }); m.cats = xs.map((_, i) => String(i + 1)); }
      m.series.push({ name, values: nums(pts(kid(ser, 'yVal'))) });
    } else {
      if (!m.cats.length) m.cats = pts(kid(ser, 'cat')).map((v, i) => v ?? String(i + 1));
      m.series.push({ name, values: nums(pts(kid(ser, 'val'))) });
    }
  }
  if (!m.series.length) return null;
  const n = Math.max(m.cats.length, ...m.series.map((s) => s.values.length));
  while (m.cats.length < n) m.cats.push(String(m.cats.length + 1));
  m.series.forEach((s) => { while (s.values.length < n) s.values.push(null); });
  return m;
}
