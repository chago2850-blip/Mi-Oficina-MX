// Leer y escribir .xlsx (ExcelJS) y .csv para Calcula Datos. GPL-3.0
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { dateToSerial, isDateFormat } from './format.js';
import { DEF_W, DEF_H, parseRange, colName } from './workbook.js';
import { errorEnglish } from './i18n.js';

// 0.22: tamaños de papel, encabezado y pie de página (&L &C &R) y otros datos de la hoja
export const PAPER_CODE = { letter: 1, tabloid: 3, legal: 5, executive: 7, a3: 8, a4: 9, a5: 11 };
// funciones posteriores a Excel 2007: en el archivo llevan el prefijo _xlfn. (si no, Excel muestra #¿NOMBRE?)
const XLFN = new Set(('XLOOKUP XMATCH SORTBY UNIQUE SEQUENCE RANDARRAY LET LAMBDA MAP REDUCE SCAN BYROW BYCOL MAKEARRAY ISOMITTED TAKE DROP VSTACK HSTACK TOCOL TOROW WRAPROWS WRAPCOLS CHOOSECOLS CHOOSEROWS EXPAND TEXTSPLIT TEXTBEFORE TEXTAFTER VALUETOTEXT ARRAYTOTEXT IFS SWITCH MAXIFS MINIFS CONCAT TEXTJOIN IFNA XOR DAYS ISOWEEKNUM NUMBERVALUE AGGREGATE IMAGE REGEXTEST REGEXEXTRACT REGEXREPLACE GROUPBY PIVOTBY PERCENTOF TRIMRANGE ENCODEURL SHEET SHEETS FORMULATEXT ISFORMULA BITAND BITOR BITXOR BITLSHIFT BITRSHIFT COMBINA ARABIC BASE DECIMAL ACOT ACOTH COT COTH CSC CSCH SEC SECH UNICHAR UNICODE RRI PDURATION GAMMA GAUSS PHI SKEW.P ' +
  'STDEV.S STDEV.P VAR.S VAR.P MODE.SNGL MODE.MULT RANK.EQ RANK.AVG PERCENTILE.INC PERCENTILE.EXC QUARTILE.INC QUARTILE.EXC PERCENTRANK.INC PERCENTRANK.EXC NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV LOGNORM.DIST LOGNORM.INV T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST BETA.DIST BETA.INV BINOM.DIST BINOM.INV BINOM.DIST.RANGE EXPON.DIST GAMMA.DIST GAMMA.INV GAMMALN.PRECISE HYPGEOM.DIST NEGBINOM.DIST POISSON.DIST WEIBULL.DIST Z.TEST CONFIDENCE.NORM CONFIDENCE.T COVARIANCE.P COVARIANCE.S ' +
  'FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR CEILING.MATH CEILING.PRECISE FLOOR.MATH FLOOR.PRECISE ISO.CEILING NETWORKDAYS.INTL WORKDAY.INTL ERF.PRECISE ERFC.PRECISE').split(' '));
const XLWS = new Set(['FILTER', 'SORT']);
export function xlfn(f) { return f.split(/("(?:[^"]|"")*")/).map((p, i) => (i % 2 ? p : p.replace(/(?<![\w.])([A-Z][A-Z0-9.]*)(\s*\()/g, (m, n, b) => (XLWS.has(n) ? `_xlfn._xlws.${n}${b}` : XLFN.has(n) ? `_xlfn.${n}${b}` : m)).replace(/([,(]\s*)(SUM|AVERAGE|COUNT|COUNTA|MAX|MIN|PRODUCT|MEDIAN|STDEV\.S|VAR\.S|PERCENTOF|ARRAYTOTEXT)(\s*[,)])/g, (m, a, n, b) => `${a}_xleta.${n}${b}`))).join(''); }
export const unxlfn = (f) => String(f).replace(/_xlfn\._xlws\.|_xlfn\.|_xlws\.|_xleta\./g, '');
const X22_KEYS = ['view', 'hiddenCols', 'breaks', 'shapes', 'comments', 'checkboxes', 'customViews', 'tableDesign', 'timelines', 'background'];
const HF_TOK = [['{pagina}', '&P'], ['{paginas}', '&N'], ['{fecha}', '&D'], ['{hora}', '&T'], ['{archivo}', '&F'], ['{hoja}', '&A'], ['{ruta}', '&Z']];
function hfCode(p) { const enc = (x) => HF_TOK.reduce((s, [a, b]) => s.split(a).join(b), String(x || '').replace(/&/g, '&&')); return `${p.l ? `&L${enc(p.l)}` : ''}${p.c ? `&C${enc(p.c)}` : ''}${p.r ? `&R${enc(p.r)}` : ''}`; }
function hfParse(code) {
  const out = { l: '', c: '', r: '' }; let cur = 'c';
  const dec = (x) => HF_TOK.reduce((s, [a, b]) => s.split(b).join(a), x).replace(/&"[^"]*"/g, '').replace(/&\d+/g, '').replace(/&[BIUSEXYKO]/g, '').replace(/&&/g, '&');
  String(code).split(/(&[LCR])/).forEach((part) => { const m = /^&([LCR])$/.exec(part); if (m) cur = m[1].toLowerCase(); else if (part) out[cur] += part; });
  return { l: dec(out.l), c: dec(out.c), r: dec(out.r) };
}

const META_SHEET = '_calcula_datos';
const argbToHex = (argb) => (argb && /^[0-9A-F]{8}$/i.test(argb) ? `#${argb.slice(2)}` : (argb && /^[0-9A-F]{6}$/i.test(argb) ? `#${argb}` : null));
const hexToArgb = (hex) => (hex && hex.startsWith('#') ? `FF${hex.slice(1).toUpperCase().padEnd(6, '0').slice(0, 6)}` : undefined);
const THEME = ['#FFFFFF', '#000000', '#E7E6E6', '#44546A', '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'];
const colorOf = (c) => (!c ? null : c.argb ? argbToHex(c.argb) : (c.theme !== undefined ? THEME[c.theme] || null : null));

export async function readXlsx(wb, bytes) {
  const x = new ExcelJS.Workbook();
  await x.xlsx.load(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
  wb.reset();
  const warnings = [];
  let meta = null;
  const metaWs = x.getWorksheet(META_SHEET);
  if (metaWs) { try { meta = JSON.parse(metaWs.getCell('A1').value); } catch { meta = null; } }
  for (const ws of x.worksheets) {
    if (ws.name === META_SHEET) continue;
    const s = wb.addSheet(ws.name);
    const rows = [];
    ws.eachRow({ includeEmpty: false }, (row, rn) => {
      row.eachCell({ includeEmpty: false }, (cell, cn) => {
        const r = rn - 1, c = cn - 1;
        let v = cell.value;
        let fmt = cell.numFmt && cell.numFmt !== 'General' ? cell.numFmt : null;
        if (v && typeof v === 'object') {
          if (v instanceof Date) { v = dateToSerial(v); if (!fmt || !isDateFormat(fmt)) fmt = 'dd/mm/yyyy'; }
          else if ('formula' in v || 'sharedFormula' in v) { const f = cell.formula; v = f ? `=${unxlfn(f)}` : (v.result ?? null); }
          else if ('richText' in v) v = v.richText.map((t) => t.text).join('');
          else if ('text' in v && 'hyperlink' in v) v = v.text;
          else if ('error' in v) v = v.error;
          else v = String(v.result ?? '');
        }
        (rows[r] ||= [])[c] = v;
        const st = {};
        const f = cell.font || {};
        if (f.bold) st.b = true; if (f.italic) st.i = true; if (f.underline) st.u = true; if (f.strike) st.s = true;
        if (f.size && f.size !== 11) st.size = f.size;
        if (f.name && !/^Calibri$/i.test(f.name)) st.font = f.name;
        const fc = colorOf(f.color); if (fc && fc !== '#000000') st.color = fc;
        const fill = cell.fill;
        if (fill && fill.type === 'pattern' && fill.pattern === 'solid') { const bg = colorOf(fill.fgColor); if (bg) st.bg = bg; }
        const al = cell.alignment || {};
        if (al.horizontal && ['left', 'center', 'right', 'justify', 'fill'].includes(al.horizontal)) st.align = al.horizontal;
        if (al.indent) st.indent = al.indent;
        if (al.textRotation === 'vertical' || al.textRotation === 255) st.rot = 'v'; else if (al.textRotation) st.rot = al.textRotation > 90 ? 90 - al.textRotation : al.textRotation;
        if (al.shrinkToFit) st.shrink = true;
        if (al.vertical && ['top', 'middle', 'bottom'].includes(al.vertical)) st.valign = al.vertical;
        if (al.wrapText) st.wrap = true;
        if (fmt) st.fmt = fmt;
        const bd = cell.border || {};
        const b = {};
        const BS = { thin: '', medium: ' medium', thick: ' thick', dashed: ' dashed', mediumDashed: ' dashed', dotted: ' dotted', hair: ' hair', double: ' double', dashDot: ' dashed', mediumDashDot: ' dashed', dashDotDot: ' dotted', slantDashDot: ' dashed', mediumDashDotDot: ' dashed' };
        for (const side of ['top', 'bottom', 'left', 'right']) if (bd[side]?.style) b[side[0]] = `${colorOf(bd[side].color) || '#000000'}${BS[bd[side].style] ?? ''}`;
        if (Object.keys(b).length) st.border = b;
        if (cell.protection && cell.protection.locked === false) st.unlocked = true;
        if (cell.protection?.hidden) st.hidef = true;
        if (cell.hyperlink || cell.value?.hyperlink) { s.x3 ||= {}; s.x3.links = { ...(s.x3.links || {}), [`${r},${c}`]: cell.hyperlink || cell.value.hyperlink }; }
        if (Object.keys(st).length) s.styles.set(`${r},${c}`, Object.freeze(st));
        if (cell.note) { const t = typeof cell.note === 'string' ? cell.note : (cell.note.texts || []).map((x) => x.text).join(''); if (t) s.notes.set(`${r},${c}`, t); }
      });
    });
    // Rellena huecos para HyperFormula
    const data = Array.from({ length: rows.length }, (_, i) => rows[i] || []);
    wb.hf.setSheetContent(s.id, data);
    // tamaños
    (ws.columns || []).forEach((col, i) => { if (col && col.width && Math.abs(col.width - 8.43) > 0.2) s.colW.set(i, Math.round(col.width * 7 + 5)); if (col?.hidden) { if (col.outlineLevel) s.colW.set(i, 0); else { s.x3 ||= {}; s.x3.hiddenCols = [...(s.x3.hiddenCols || []), i]; } } });
    ws.eachRow({ includeEmpty: true }, (row, rn) => { if (row.height && Math.abs(row.height - 15) > 0.5) s.rowH.set(rn - 1, Math.round(row.height * 4 / 3)); if (row.hidden) s.hiddenRows.add(rn - 1); });
    // combinadas
    const merges = ws.model?.merges || [];
    s.merges = merges.map((m) => parseRange(m)).filter(Boolean);
    // inmovilizar
    const v = (ws.views || [])[0];
    if (v && v.state === 'frozen') s.freeze = { rows: v.ySplit || 0, cols: v.xSplit || 0 };
    if (v && (v.showGridLines === false || v.showRowColHeaders === false || v.style === 'pageBreakPreview')) { s.x3 ||= {}; s.x3.view = { ...(v.showGridLines === false ? { grid: false } : {}), ...(v.showRowColHeaders === false ? { headings: false } : {}), ...(v.style === 'pageBreakPreview' ? { mode: 'pagebreak' } : {}) }; }
    const rb = ws.rowBreaks || ws.model?.rowBreaks || []; if (rb.length) { s.x3 ||= {}; s.x3.breaks = { rows: rb.map((b) => Number(b.id)).filter((n) => n > 0), cols: [] }; }
    const tc = ws.properties?.tabColor?.argb; if (tc) { s.x3 ||= {}; s.x3.tabColor = `#${tc.slice(-6)}`; }
    if (ws.state === 'hidden' || ws.state === 'veryHidden') { s.x3 ||= {}; s.x3.hidden = true; }
    const u = wb.usedRange(s); s.nRows = Math.max(1000, u.r2 + 200); s.nCols = Math.max(52, u.c2 + 20);
    if (meta?.sheets?.[ws.name]) { const ms = meta.sheets[ws.name]; s.charts = ms.charts || []; if (ms.pivot) s.pivot = ms.pivot; if (ms.cf) s.cf = ms.cf; if (ms.x3) s.x3 = { ...s.x3, ...ms.x3 }; for (const k of ms.chk || []) s.styles.set(k, Object.freeze({ ...(s.styles.get(k) || {}), chk: true })); for (const cm of s.x3?.comments || []) if (s.notes.get(`${cm.r},${cm.c}`)?.startsWith('[Comentario]')) s.notes.delete(`${cm.r},${cm.c}`); }
    // esquema (filas y columnas agrupadas) de Excel
    if (!s.x3.rowGroups.length && !s.x3.colGroups.length) {
      const grp = (levels, hiddenAt) => { const out = []; let a = null; levels.forEach((lv, i) => { if (lv > 0 && a == null) a = i; if ((lv === 0 || i === levels.length - 1) && a != null) { const b = lv > 0 ? i : i - 1; const coll = hiddenAt(a); out.push({ id: Math.random().toString(36).slice(2, 9), a, b, collapsed: coll }); a = null; } }); return out; };
      const rl = []; ws.eachRow({ includeEmpty: true }, (row, rn) => { rl[rn - 1] = row.outlineLevel || 0; });
      s.x3.rowGroups = grp(Array.from(rl, (v) => v || 0), (a) => s.hiddenRows.has(a));
      const cl = (ws.columns || []).map((col) => col?.outlineLevel || 0);
      s.x3.colGroups = grp(cl, (a) => s.colW.get(a) === 0);
    }
    // formato condicional nativo (si no venía de Calcula Datos)
    if (!s.cf.length) s.cf = readCf(ws);
    // validaciones
    s.validations = readValidations(ws);
    // protección e impresión
    if (ws.sheetProtection?.sheet) s.protected = { password: '' };
    const pg = ws.pageSetup || {};
    s.pageSetup = { orientation: pg.orientation || 'auto', fit: pg.fitToPage ? (pg.fitToHeight === 0 && pg.fitToWidth === 1 ? 'width' : pg.fitToHeight === 1 && pg.fitToWidth === 1 ? 'page' : 'none') : 'none', titleRows: pg.printTitlesRow || '', gridlines: !!pg.showGridLines || true };
    if (pg.fitToPage && s.pageSetup.fit === 'none') { s.pageSetup.fitW = pg.fitToWidth || 0; s.pageSetup.fitH = pg.fitToHeight || 0; }
    const paper = Object.entries(PAPER_CODE).find(([, n]) => n === pg.paperSize)?.[0]; if (paper && paper !== 'letter') s.pageSetup.paper = paper;
    if (pg.scale && pg.scale !== 100 && !pg.fitToPage) s.pageSetup.scale = pg.scale;
    if (pg.margins) { const m = pg.margins; const mm = { l: m.left, r: m.right, t: m.top, b: m.bottom, h: m.header, f: m.footer }; if (Object.entries(mm).some(([k, x]) => x != null && Math.abs(x - ({ l: 0.7, r: 0.7, t: 0.75, b: 0.75, h: 0.3, f: 0.3 })[k]) > 0.01)) s.pageSetup.margins = mm; }
    if (pg.horizontalCentered) s.pageSetup.centerH = true; if (pg.verticalCentered) s.pageSetup.centerV = true;
    const hfx = ws.headerFooter || {}; if (hfx.oddHeader) s.pageSetup.header = hfParse(hfx.oddHeader); if (hfx.oddFooter) s.pageSetup.footer = hfParse(hfx.oddFooter);
    if (pg.printArea) s.printArea = String(pg.printArea).split(',')[0].replace(/\$/g, '');
    if ((ws.getImages?.() || []).length) warnings.push('las imágenes de la hoja no se muestran todavía');
  }
  if (!wb.sheets.length) wb.addSheet('Hoja1');
  // nombres definidos
  for (const dn of x.definedNames?.model || []) {
    if (!dn.name || dn.name.startsWith('_xlnm')) continue;
    const ref = (dn.ranges || [])[0]; if (!ref) continue;
    try { wb.hf.addNamedExpression(dn.name, `=${ref}`); wb.names.push({ name: dn.name, expr: `=${ref}` }); } catch { /* */ }
  }
  if (meta?.protectedStructure) wb.protectedStructure = true;
  if (meta?.manualCalc) wb.manualCalc = true;
  if (meta?.x22) wb.x22 = meta.x22;
  if (Array.isArray(meta?.queries)) wb.queries = meta.queries.map((q) => ({ ...q, sheetId: undefined }));
  // macros: se guardan tal cual para no perderlas al guardar como .xlsm
  try { const z = await JSZip.loadAsync(bytes); const vba = z.file('xl/vbaProject.bin'); if (vba) { wb.vba = await vba.async('uint8array'); warnings.push('las macros se conservan, pero no se ejecutan'); } } catch { /* */ }
  wb.active = 0;
  wb.hf.clearUndoStack?.(); wb.undoStack = []; wb.redoStack = [];
  return { warnings, props: { title: x.title || '', author: x.creator || '', subject: x.subject || '', keywords: x.keywords || '' } };
}

export async function writeXlsx(wb, props = {}) {
  const x = new ExcelJS.Workbook();
  x.creator = props.author || 'Calcula Datos · Mi Oficina MX';
  x.lastModifiedBy = props.author || '';
  if (props.title) x.title = props.title;
  if (props.subject) x.subject = props.subject;
  if (props.keywords) x.keywords = props.keywords;
  x.created = new Date();
  const meta = { app: 'Calcula Datos', v: 1, sheets: {} };
  for (const s of wb.sheets) {
    const vw = s.x3?.view || {}; const vflags = { ...(vw.grid === false ? { showGridLines: false } : {}), ...(vw.headings === false ? { showRowColHeaders: false } : {}), ...(vw.mode === 'pagebreak' ? { style: 'pageBreakPreview' } : vw.mode === 'layout' ? { style: 'pageLayout' } : {}) };
    const ws = x.addWorksheet(s.name, { views: s.freeze.rows || s.freeze.cols ? [{ state: 'frozen', xSplit: s.freeze.cols, ySplit: s.freeze.rows, ...vflags }] : Object.keys(vflags).length ? [{ ...vflags }] : [], ...(s.x3?.tabColor ? { properties: { tabColor: { argb: hexToArgb(s.x3.tabColor) } } } : {}), ...(s.x3?.hidden ? { state: 'hidden' } : {}) });
    const dims = wb.hf.getSheetDimensions(s.id);
    const used = wb.usedRange(s);
    for (let r = 0; r <= Math.max(dims.height - 1, used.r2); r++) {
      for (let c = 0; c <= Math.max(dims.width - 1, used.c2); c++) {
        const raw = wb.raw(r, c, s);
        const st = s.style(r, c);
        if (raw == null && !st) continue;
        const cell = ws.getCell(r + 1, c + 1);
        const note = s.notes.get(`${r},${c}`); if (note) cell.note = note;
        if (st?.unlocked || st?.hidef) cell.protection = { locked: !st.unlocked, hidden: !!st.hidef };
        if (typeof raw === 'string' && raw.startsWith('=')) {
          const res = wb.value(r, c, s);
          cell.value = { formula: xlfn(raw.slice(1)), result: wb.isError(res) ? { error: errorEnglish(res) } : (res ?? undefined) };
        } else if (raw != null) cell.value = raw;
        const link = s.x3?.links?.[`${r},${c}`];
        if (link && !(typeof raw === 'string' && raw.startsWith('='))) cell.value = { text: String(wb.display(r, c, s).text ?? raw ?? link), hyperlink: link };
        if (st) {
          const font = {};
          if (st.b) font.bold = true; if (st.i) font.italic = true; if (st.u) font.underline = true; if (st.s) font.strike = true;
          if (st.size) font.size = st.size; if (st.font) font.name = st.font; if (st.color) font.color = { argb: hexToArgb(st.color) };
          if (Object.keys(font).length) cell.font = { name: 'Calibri', size: 11, ...font };
          if (st.bg) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: hexToArgb(st.bg) } };
          const al = {};
          if (st.align) al.horizontal = st.align; if (st.valign) al.vertical = st.valign; if (st.wrap) al.wrapText = true;
          if (st.indent) al.indent = st.indent; if (st.shrink) al.shrinkToFit = true; if (st.rot) al.textRotation = st.rot === 'v' ? 'vertical' : Number(st.rot) < 0 ? 90 - Number(st.rot) : Number(st.rot);
          if (Object.keys(al).length) cell.alignment = al;
          if (st.fmt) cell.numFmt = st.fmt;
          if (st.border) {
            const b = {};
            for (const [k, side] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']]) if (st.border[k]) { const [col, sty = 'thin'] = String(st.border[k]).split(' '); b[side] = { style: sty, color: { argb: hexToArgb(col) } }; }
            cell.border = b;
          }
        }
      }
    }
    for (const [c, w] of s.colW) { const col = ws.getColumn(c + 1); if (w === 0) col.hidden = true; else col.width = Math.max(1, (w - 5) / 7); }
    for (const [r, hgt] of s.rowH) ws.getRow(r + 1).height = hgt * 0.75;
    for (const r of s.hiddenRows) ws.getRow(r + 1).hidden = true;
    for (const c of s.x3?.hiddenCols || []) ws.getColumn(c + 1).hidden = true;
    for (const r of s.x3?.breaks?.rows || []) if (r > 0) ws.getRow(r).addPageBreak();
    for (const m of s.merges) ws.mergeCells(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1);
    if (s.filter) ws.autoFilter = `${colName(s.filter.range.c1)}${s.filter.range.r1 + 1}:${colName(s.filter.range.c2)}${s.filter.range.r2 + 1}`;
    for (const [k, note] of s.notes) { const [r, c] = k.split(',').map(Number); const cell = ws.getCell(r + 1, c + 1); if (!cell.note) cell.note = note; }
    // los comentarios con respuestas también van como notas, para que Excel y LibreOffice los muestren
    for (const cm of s.x3?.comments || []) { if (s.notes.has(`${cm.r},${cm.c}`)) continue; const cell = ws.getCell(cm.r + 1, cm.c + 1); if (!cell.note) cell.note = [`[Comentario] ${cm.author}: ${cm.text}`, ...(cm.replies || []).map((rp) => `— ${rp.author}: ${rp.text}`), ...(cm.resolved ? ['(Resuelto)'] : [])].join('\n'); }
    writeCf(ws, s.cf);
    for (const v of s.validations) writeValidation(ws, v);
    const ps = s.pageSetup || {};
    const mg = { l: 0.7, r: 0.7, t: 0.75, b: 0.75, h: 0.3, f: 0.3, ...(ps.margins || {}) };
    const fitAny = ps.fit === 'width' || ps.fit === 'page' || !!ps.fitW || !!ps.fitH;
    ws.pageSetup = { paperSize: PAPER_CODE[ps.paper || 'letter'] || 1, orientation: ps.orientation === 'landscape' ? 'landscape' : 'portrait', fitToPage: fitAny, fitToWidth: ps.fit === 'width' || ps.fit === 'page' ? 1 : ps.fitW || 0, fitToHeight: ps.fit === 'page' ? 1 : ps.fitH || 0, ...(ps.scale && !fitAny ? { scale: ps.scale } : {}), margins: { left: mg.l, right: mg.r, top: mg.t, bottom: mg.b, header: mg.h, footer: mg.f }, ...(ps.centerH ? { horizontalCentered: true } : {}), ...(ps.centerV ? { verticalCentered: true } : {}), ...(ps.printHeadings ? { showRowColHeaders: true } : {}), ...(ps.firstPage ? { firstPageNumber: ps.firstPage } : {}), ...(ps.order === 'over' ? { pageOrder: 'overThenDown' } : {}), showGridLines: ps.gridlines !== false, ...(s.printArea ? { printArea: s.printArea } : {}), ...(ps.titleRows ? { printTitlesRow: ps.titleRows } : {}) };
    if (ps.header || ps.footer) ws.headerFooter = { ...(ps.header ? { oddHeader: hfCode(ps.header) } : {}), ...(ps.footer ? { oddFooter: hfCode(ps.footer) } : {}) };
    if (s.protected) await ws.protect(s.protected.password || '', { selectLockedCells: true, selectUnlockedCells: true });
    for (const g of s.x3?.rowGroups || []) for (let r = g.a; r <= g.b; r++) ws.getRow(r + 1).outlineLevel = 1;
    for (const g of s.x3?.colGroups || []) for (let c = g.a; c <= g.b; c++) ws.getColumn(c + 1).outlineLevel = 1;
    const x3 = s.x3 && (s.x3.sparklines.length || s.x3.slicers.length || s.x3.rowGroups.length || s.x3.colGroups.length || s.x3.solver || s.x3.stdFilter || s.x3.scenarios?.length || X22_KEYS.some((k) => s.x3[k] != null)) ? s.x3 : undefined;
    const chk = [...s.styles].filter(([, st]) => st?.chk).map(([k]) => k);
    if (s.charts.length || s.pivot || x3 || chk.length || s.cf.some((r) => r.type === 'dup' || r.type === 'text')) meta.sheets[s.name] = { charts: s.charts, pivot: s.pivot || undefined, cf: s.cf, x3: x3?.shapes?.length ? { ...x3, shapes: x3.shapes.map((o) => (o.kind === 'image' ? { ...o, src: undefined } : o)) } : x3, chk: chk.length ? chk : undefined };
  }
  for (const n of wb.names || []) { try { x.definedNames.add(n.expr.replace(/^=/, ''), n.name); } catch { /* */ } }
  if (wb.protectedStructure) meta.protectedStructure = true;
  if (wb.manualCalc) meta.manualCalc = true;
  if (wb.x22) meta.x22 = wb.x22;
  if (wb.queries?.length) meta.queries = wb.queries;
  if (Object.keys(meta.sheets).length || meta.protectedStructure || meta.queries || meta.manualCalc || meta.x22) {
    // Los gráficos se guardan en una hoja oculta para que Calcula Datos los recupere al abrir el archivo.
    const ms = x.addWorksheet(META_SHEET, { state: 'veryHidden' });
    ms.getCell('A1').value = JSON.stringify(meta);
  }
  if (wb.active < x.worksheets.length) x.views = [{ activeTab: wb.active }];
  const buf = await x.xlsx.writeBuffer();
  return new Uint8Array(buf);
}

// Inserta las macros originales en un .xlsx para guardarlo como .xlsm
export async function injectVba(xlsxBytes, vba) {
  const z = await JSZip.loadAsync(xlsxBytes);
  z.file('xl/vbaProject.bin', vba);
  let ct = await z.file('[Content_Types].xml').async('string');
  if (!ct.includes('Extension="bin"')) ct = ct.replace('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>');
  ct = ct.replace('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml');
  z.file('[Content_Types].xml', ct);
  let rels = await z.file('xl/_rels/workbook.xml.rels').async('string');
  if (!rels.includes('vbaProject')) rels = rels.replace('</Relationships>', '<Relationship Id="rIdVba1" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>');
  z.file('xl/_rels/workbook.xml.rels', rels);
  return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

// ---------------- CSV
import { parseCsv } from './csv.js';
export { parseCsv };
export function toCsv(wb, s = wb.sheet, delim = ',') {
  const u = wb.usedRange(s);
  const out = [];
  for (let r = 0; r <= u.r2; r++) {
    const row = [];
    for (let c = 0; c <= u.c2; c++) {
      const d = wb.display(r, c, s).text;
      row.push(/[",\n;]/.test(d) ? `"${d.replace(/"/g, '""')}"` : d);
    }
    out.push(row.join(delim));
  }
  return `﻿${out.join('\r\n')}`;
}
export { DEF_W, DEF_H };

// ---------------- formato condicional y validación (ExcelJS)
const argb = (hex) => (hex ? `FF${hex.replace('#', '').toUpperCase().slice(0, 6)}` : undefined);
const fromArgb = (c) => (c?.argb ? `#${c.argb.slice(-6)}` : null);
function writeCf(ws, rules) {
  for (const r of rules || []) {
    const style = r.style ? { ...(r.style.bg ? { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: argb(r.style.bg) } } } : {}), ...(r.style.color ? { font: { color: { argb: argb(r.style.color) } } } : {}) } : undefined;
    let rule = null;
    const op = { gt: 'greaterThan', lt: 'lessThan', eq: 'equal', between: 'between' }[r.type];
    if (op) rule = { type: 'cellIs', operator: op, formulae: r.type === 'between' ? [Number(r.value) || r.value, Number(r.value2) || r.value2] : [isNaN(Number(r.value)) ? `"${r.value}"` : Number(r.value)], style };
    else if (r.type === 'text') rule = { type: 'containsText', operator: 'containsText', text: r.text || '', style };
    else if (r.type === 'dup') rule = { type: 'duplicateValues', style };
    else if (r.type === 'top' || r.type === 'bottom') rule = { type: 'top10', rank: Number(r.n) || 10, bottom: r.type === 'bottom', style };
    else if (r.type === 'above' || r.type === 'below') rule = { type: 'aboveAverage', aboveAverage: r.type === 'above', style };
    else if (r.type === 'bar') rule = { type: 'dataBar', cfvo: [{ type: 'min' }, { type: 'max' }], color: { argb: argb(r.color || '#5B9BD5') } };
    else if (r.type === 'scale2' || r.type === 'scale3') { const cols = r.colors || (r.type === 'scale3' ? ['#F8696B', '#FFEB84', '#63BE7B'] : ['#FFFFFF', '#63BE7B']); rule = { type: 'colorScale', cfvo: r.type === 'scale3' ? [{ type: 'min' }, { type: 'percentile', value: 50 }, { type: 'max' }] : [{ type: 'min' }, { type: 'max' }], color: cols.map((c) => ({ argb: argb(c) })) }; }
    else if (r.type === 'icons') rule = { type: 'iconSet', iconSet: r.set === 'lights' ? '3TrafficLights1' : '3Arrows', cfvo: [{ type: 'percent', value: 0 }, { type: 'percent', value: 33 }, { type: 'percent', value: 67 }] };
    if (rule) { try { ws.addConditionalFormatting({ ref: r.range, rules: [{ priority: 1, ...rule }] }); } catch { /* */ } }
  }
}
function readCf(ws) {
  const out = [];
  for (const cf of ws.conditionalFormattings || []) {
    for (const rule of cf.rules || []) {
      const style = rule.style ? { bg: fromArgb(rule.style.fill?.bgColor) || fromArgb(rule.style.fill?.fgColor) || undefined, color: fromArgb(rule.style.font?.color) || undefined } : undefined;
      const base = { id: Math.random().toString(36).slice(2, 9), range: cf.ref.split(' ')[0] };
      const op = { greaterThan: 'gt', lessThan: 'lt', equal: 'eq', between: 'between' }[rule.operator];
      if (rule.type === 'cellIs' && op) out.push({ ...base, type: op, value: String(rule.formulae?.[0] ?? '').replace(/^"|"$/g, ''), value2: rule.formulae?.[1], style });
      else if (rule.type === 'containsText') out.push({ ...base, type: 'text', text: rule.text, style });
      else if (rule.type === 'duplicateValues') out.push({ ...base, type: 'dup', style });
      else if (rule.type === 'top10') out.push({ ...base, type: rule.bottom ? 'bottom' : 'top', n: rule.rank, style });
      else if (rule.type === 'aboveAverage') out.push({ ...base, type: rule.aboveAverage === false ? 'below' : 'above', style });
      else if (rule.type === 'dataBar') out.push({ ...base, type: 'bar', color: fromArgb(rule.color) || '#5B9BD5' });
      else if (rule.type === 'colorScale') out.push({ ...base, type: (rule.color || []).length === 3 ? 'scale3' : 'scale2', colors: (rule.color || []).map(fromArgb).filter(Boolean) });
      else if (rule.type === 'iconSet') out.push({ ...base, type: 'icons', set: /Traffic/i.test(rule.iconSet || '') ? 'lights' : 'arrows' });
    }
  }
  return out;
}
function writeValidation(ws, v) {
  const g = parseRange(v.range); if (!g) return;
  let dv;
  if (v.type === 'list') dv = { type: 'list', allowBlank: true, formulae: [`"${v.list.join(',').replace(/"/g, '')}"`] };
  else if (v.type === 'length') dv = { type: 'textLength', operator: 'between', allowBlank: true, formulae: [Number(v.min) || 0, Number(v.max) || 32767] };
  else dv = { type: v.type === 'whole' ? 'whole' : v.type === 'date' ? 'date' : 'decimal', operator: 'between', allowBlank: true, formulae: [v.min === '' || v.min == null ? -1e15 : v.min, v.max === '' || v.max == null ? 1e15 : v.max] };
  Object.assign(dv, { showErrorMessage: true, errorStyle: 'stop', errorTitle: 'Valor no válido', error: v.message || 'El valor no cumple la validación de datos.' });
  try { ws.dataValidations.add(v.range, dv); } catch { /* */ }
}
function readValidations(ws) {
  const model = ws.dataValidations?.model || {};
  const groups = new Map();
  for (const [ref, dv] of Object.entries(model)) {
    if (!dv || !dv.type) continue;
    const key = JSON.stringify(dv);
    const rg = ref.replace(/^range:/, '');
    if (!groups.has(key)) groups.set(key, { dv, refs: [] });
    groups.get(key).refs.push(rg);
  }
  const out = [];
  for (const { dv, refs } of groups.values()) {
    // une celdas sueltas en un rango que las contenga
    const gs = refs.map((r) => parseRange(r)).filter(Boolean);
    if (!gs.length) continue;
    const g = { r1: Math.min(...gs.map((x) => x.r1)), c1: Math.min(...gs.map((x) => x.c1)), r2: Math.max(...gs.map((x) => x.r2)), c2: Math.max(...gs.map((x) => x.c2)) };
    const range = `${colName(g.c1)}${g.r1 + 1}:${colName(g.c2)}${g.r2 + 1}`;
    const base = { id: Math.random().toString(36).slice(2, 9), range, message: dv.error && dv.error !== 'El valor no cumple la validación de datos.' ? dv.error : undefined };
    if (dv.type === 'list') { const f = String(dv.formulae?.[0] ?? ''); out.push({ ...base, type: 'list', list: f.replace(/^"|"$/g, '').split(',').map((x) => x.trim()).filter(Boolean) }); }
    else if (dv.type === 'textLength') out.push({ ...base, type: 'length', min: dv.formulae?.[0], max: dv.formulae?.[1] });
    else out.push({ ...base, type: dv.type === 'whole' ? 'whole' : dv.type === 'date' ? 'date' : 'decimal', min: Number(dv.formulae?.[0]) <= -1e14 ? '' : dv.formulae?.[0], max: Number(dv.formulae?.[1]) >= 1e14 ? '' : dv.formulae?.[1] });
  }
  return out;
}
