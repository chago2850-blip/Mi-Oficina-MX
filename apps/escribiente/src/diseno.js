// Escribiente — pestaña Diseño como en Word: temas (colores + fuentes), conjuntos de estilos,
// colores, fuentes y espaciado entre párrafos. Aplicarlos rehace el formato de los estilos
// predeterminados (Normal, Título, Subtítulo, Título 1…6 y Cita), así que se guarda en .docx y .odt
// como estilos del documento. state.design = { theme, colors, fonts, set, spacing }. GPL-3.0
import { h, t, tf, toast } from '../../shared/office.js';
import { fontStack } from '../../shared/fuentes.js';

let C = null; // { state, shell, ES, schedulePaginate }
export function init(ctx) { C = ctx; }

export const COLORS = {
  oficina: { name: 'Mi Oficina', title: '#2F2496', h1: '#2F2496', h2: '#3D30B5', h3: '#5548C8', accent: '#675CDC', sub: '#6B6F80', text: '#1F2130' },
  azul: { name: 'Azul', title: '#1F3864', h1: '#2E5597', h2: '#2E75B6', h3: '#1F4E79', accent: '#4472C4', sub: '#5A6B85', text: '#1B1E28' },
  verde: { name: 'Verde', title: '#1E4D2B', h1: '#2E7D32', h2: '#388E3C', h3: '#33691E', accent: '#66BB6A', sub: '#5F7161', text: '#1C2A1F' },
  violeta: { name: 'Rojo violeta', title: '#6A1B4D', h1: '#8E2460', h2: '#AD1457', h3: '#7B1F5A', accent: '#D81B60', sub: '#7D6573', text: '#2A1C24' },
  naranja: { name: 'Naranja', title: '#7A3410', h1: '#C2410C', h2: '#D9560F', h3: '#9A3412', accent: '#F28C28', sub: '#7C6A5D', text: '#2B1E16' },
  oceano: { name: 'Océano', title: '#0B4F6C', h1: '#01738F', h2: '#0E8FA8', h3: '#145374', accent: '#20BAC5', sub: '#5B7680', text: '#16262D' },
  atardecer: { name: 'Atardecer', title: '#5B2A86', h1: '#B5446E', h2: '#E07A5F', h3: '#81396F', accent: '#F2A65A', sub: '#7D6B7A', text: '#2A2030' },
  grises: { name: 'Escala de grises', title: '#111111', h1: '#262626', h2: '#404040', h3: '#595959', accent: '#7F7F7F', sub: '#6E6E6E', text: '#1A1A1A' },
};
export const FONTS = {
  calibri: { name: 'Calibri', head: 'Calibri Light', body: 'Calibri' },
  cambria: { name: 'Cambria y Calibri', head: 'Cambria', body: 'Calibri' },
  moderna: { name: 'Montserrat y Open Sans', head: 'Montserrat', body: 'Open Sans' },
  garamond: { name: 'EB Garamond', head: 'EB Garamond', body: 'EB Garamond' },
  lato: { name: 'Lato', head: 'Lato', body: 'Lato' },
  source: { name: 'Source Serif y Source Sans', head: 'Source Serif Pro', body: 'Source Sans Pro' },
  roboto: { name: 'Roboto', head: 'Roboto', body: 'Roboto' },
  georgia: { name: 'Georgia y Verdana', head: 'Georgia', body: 'Verdana' },
  arial: { name: 'Arial', head: 'Arial', body: 'Arial' },
  times: { name: 'Times New Roman', head: 'Times New Roman', body: 'Times New Roman' },
};
export const THEMES = {
  oficina: { name: 'Mi Oficina', colors: 'oficina', fonts: 'calibri' },
  clasico: { name: 'Clásico', colors: 'azul', fonts: 'cambria' },
  moderno: { name: 'Moderno', colors: 'oceano', fonts: 'moderna' },
  elegante: { name: 'Elegante', colors: 'violeta', fonts: 'garamond' },
  natural: { name: 'Natural', colors: 'verde', fonts: 'lato' },
  ejecutivo: { name: 'Ejecutivo', colors: 'grises', fonts: 'source' },
  atardecer: { name: 'Atardecer', colors: 'atardecer', fonts: 'roboto' },
  energia: { name: 'Energía', colors: 'naranja', fonts: 'arial' },
};
// conjuntos de estilos: formato de los títulos según los colores del tema (c)
export const SETS = {
  basico: { name: 'Básico', make: (c) => ({
    Title: { 'font-size': '28pt', color: c.title, 'margin-bottom': '6pt' }, Subtitle: { 'font-size': '14pt', color: c.sub },
    Heading1: { 'font-size': '16pt', color: c.h1, 'margin-top': '12pt', 'margin-bottom': '4pt' }, Heading2: { 'font-size': '13pt', color: c.h2, 'margin-top': '10pt', 'margin-bottom': '4pt' }, Heading3: { 'font-size': '12pt', color: c.h3, 'margin-top': '8pt', 'margin-bottom': '2pt' },
    Quote: { 'font-style': 'italic', color: c.sub } }) },
  sencillo: { name: 'Sencillo', make: (c) => ({
    Title: { 'font-size': '26pt', color: c.text, 'font-weight': 'bold' }, Subtitle: { 'font-size': '13pt', color: c.sub },
    Heading1: { 'font-size': '15pt', color: c.text, 'font-weight': 'bold', 'margin-top': '12pt' }, Heading2: { 'font-size': '13pt', color: c.text, 'font-weight': 'bold' }, Heading3: { 'font-size': '11pt', color: c.text, 'font-weight': 'bold', 'font-style': 'italic' },
    Quote: { 'font-style': 'italic', color: c.text } }) },
  lineas: { name: 'Con líneas', make: (c) => ({
    Title: { 'font-size': '28pt', color: c.title, 'border-bottom': `1.5pt solid ${c.accent}`, 'padding-bottom': '4pt' }, Subtitle: { 'font-size': '14pt', color: c.sub },
    Heading1: { 'font-size': '16pt', color: c.h1, 'border-bottom': `1pt solid ${c.accent}`, 'padding-bottom': '2pt', 'margin-top': '14pt' }, Heading2: { 'font-size': '13pt', color: c.h2, 'border-bottom': `0.5pt solid ${c.accent}`, 'padding-bottom': '1pt' }, Heading3: { 'font-size': '12pt', color: c.h3 },
    Quote: { 'font-style': 'italic', color: c.sub, 'border-left': `3pt solid ${c.accent}`, 'padding-left': '8pt' } }) },
  elegante: { name: 'Elegante', make: (c) => ({
    Title: { 'font-size': '30pt', color: c.title, 'text-align': 'center', 'letter-spacing': '1.5pt' }, Subtitle: { 'font-size': '13pt', color: c.sub, 'text-align': 'center', 'font-style': 'italic' },
    Heading1: { 'font-size': '14pt', color: c.h1, 'text-transform': 'uppercase', 'letter-spacing': '1pt', 'margin-top': '16pt' }, Heading2: { 'font-size': '12pt', color: c.h2, 'font-variant': 'small-caps', 'letter-spacing': '0.5pt' }, Heading3: { 'font-size': '11pt', color: c.h3, 'font-style': 'italic' },
    Quote: { 'font-style': 'italic', color: c.sub, 'text-align': 'center' } }) },
  banda: { name: 'Banda', make: (c) => ({
    Title: { 'font-size': '28pt', color: '#FFFFFF', 'background-color': c.title, 'padding-top': '6pt', 'padding-bottom': '6pt', 'padding-left': '8pt' }, Subtitle: { 'font-size': '14pt', color: c.sub },
    Heading1: { 'font-size': '15pt', color: '#FFFFFF', 'background-color': c.h1, 'padding-left': '6pt', 'padding-top': '2pt', 'padding-bottom': '2pt', 'margin-top': '14pt' }, Heading2: { 'font-size': '13pt', color: c.h2, 'border-left': `4pt solid ${c.accent}`, 'padding-left': '6pt' }, Heading3: { 'font-size': '12pt', color: c.h3 },
    Quote: { 'font-style': 'italic', color: c.text, 'background-color': '#F3F3F7', 'padding-left': '8pt' } }) },
  centrado: { name: 'Centrado', make: (c) => ({
    Title: { 'font-size': '28pt', color: c.title, 'text-align': 'center' }, Subtitle: { 'font-size': '14pt', color: c.sub, 'text-align': 'center' },
    Heading1: { 'font-size': '16pt', color: c.h1, 'text-align': 'center', 'margin-top': '14pt' }, Heading2: { 'font-size': '13pt', color: c.h2, 'text-align': 'center' }, Heading3: { 'font-size': '12pt', color: c.h3 },
    Quote: { 'font-style': 'italic', color: c.sub, 'text-align': 'center' } }) },
  minimalista: { name: 'Minimalista', make: (c) => ({
    Title: { 'font-size': '32pt', color: c.text, 'font-weight': 'normal', 'letter-spacing': '-0.5pt' }, Subtitle: { 'font-size': '12pt', color: c.sub, 'text-transform': 'uppercase', 'letter-spacing': '2pt' },
    Heading1: { 'font-size': '18pt', color: c.text, 'font-weight': 'normal', 'margin-top': '18pt' }, Heading2: { 'font-size': '13pt', color: c.accent, 'font-weight': 'normal', 'text-transform': 'uppercase', 'letter-spacing': '1pt' }, Heading3: { 'font-size': '11pt', color: c.sub, 'font-weight': 'bold' },
    Quote: { color: c.sub } }) },
};
export const SPACING = {
  set: { name: 'Del conjunto de estilos', css: null },
  none: { name: 'Sin espacio entre párrafos', css: { 'margin-bottom': '0pt', 'line-height': '1' } },
  compacto: { name: 'Compacto', css: { 'margin-bottom': '4pt', 'line-height': '1' } },
  estrecho: { name: 'Estrecho', css: { 'margin-bottom': '6pt', 'line-height': '1.15' } },
  abierto: { name: 'Abierto', css: { 'margin-bottom': '10pt', 'line-height': '1.15' } },
  relajado: { name: 'Relajado', css: { 'margin-bottom': '6pt', 'line-height': '1.5' } },
  doble: { name: 'Doble', css: { 'margin-bottom': '8pt', 'line-height': '2' } },
};
const IDS = ['Normal', 'Title', 'Subtitle', 'Heading1', 'Heading2', 'Heading3', 'Heading4', 'Heading5', 'Heading6', 'Quote'];
const NAMES = { Normal: 'Normal', Title: 'Título', Subtitle: 'Subtítulo', Heading1: 'Título 1', Heading2: 'Título 2', Heading3: 'Título 3', Heading4: 'Título 4', Heading5: 'Título 5', Heading6: 'Título 6', Quote: 'Cita' };
export const design = () => C.state.design || null;

// formato de cada estilo para una combinación de diseño
export function compose(d) {
  const c = COLORS[d.colors] || COLORS.oficina; const f = FONTS[d.fonts] || FONTS.calibri;
  const set = (SETS[d.set] || SETS.basico).make(c); const sp = (SPACING[d.spacing] || SPACING.set).css;
  const head = fontStack(f.head); const body = fontStack(f.body);
  const out = {};
  out.Normal = { 'font-family': body, color: c.text, ...(sp || { 'margin-bottom': '8pt', 'line-height': '1.15' }) };
  for (const id of IDS.slice(1)) {
    const base = set[id] || (id.startsWith('Heading') ? { 'font-size': '11pt', color: c.h3, 'font-weight': 'bold', ...(id === 'Heading4' ? { 'font-style': 'italic' } : {}) } : {});
    out[id] = { 'font-family': id === 'Quote' || id === 'Subtitle' ? body : head, ...base };
  }
  return out;
}
export function apply(d) {
  const st = C.state.styles ||= {};
  const css = compose(d);
  for (const id of IDS) {
    const rec = st[id] || { id, name: NAMES[id], kind: 'p' };
    // se conserva lo que el usuario puso en el estilo y no es parte del diseño (sangrías, alineación propia…)
    const keep = Object.fromEntries(Object.entries(rec.css || {}).filter(([k]) => !/^(font-family|color|font-size|font-weight|font-style|font-variant|letter-spacing|text-transform|border-|padding-|background-color|margin-top|margin-bottom|line-height|text-align)/.test(k)));
    st[id] = { ...rec, kind: 'p', css: { ...keep, ...css[id] } };
  }
  C.state.design = { ...d };
  C.ES.render(); C.shell.markDirty(); C.schedulePaginate();
}
const cur = () => ({ theme: 'oficina', colors: 'oficina', fonts: 'calibri', set: 'basico', spacing: 'set', ...(design() || {}) });
export const setTheme = (k) => { const th = THEMES[k]; if (th) apply({ ...cur(), theme: k, colors: th.colors, fonts: th.fonts }); };
export const setColors = (k) => apply({ ...cur(), colors: k, theme: null });
export const setFonts = (k) => apply({ ...cur(), fonts: k, theme: null });
export const setSet = (k) => apply({ ...cur(), set: k });
export const setSpacing = (k) => apply({ ...cur(), spacing: k });
export function reset() {
  const st = C.state.styles || {};
  for (const id of IDS) { if (st[id]) { const keep = Object.fromEntries(Object.entries(st[id].css || {}).filter(([k]) => !/^(font-family|color|font-size|font-weight|font-style|font-variant|letter-spacing|text-transform|border-|padding-|background-color|margin-top|margin-bottom|line-height|text-align)/.test(k))); if (Object.keys(keep).length) st[id].css = keep; else delete st[id]; } }
  C.state.design = null; C.ES.render(); C.shell.markDirty(); C.schedulePaginate();
}
// predeterminado para documentos nuevos
const KEY = 'escribiente.design';
export function saveDefault() { const d = design(); if (d) localStorage.setItem(KEY, JSON.stringify(d)); else localStorage.removeItem(KEY); toast('Los documentos nuevos usarán este diseño.'); }
export function applyDefault() { try { const d = JSON.parse(localStorage.getItem(KEY) || 'null'); if (d) apply(d); } catch { /* */ } }

// ---------------------------------------------------------------- galerías (vista previa)
const css = (o) => Object.entries(o).map(([k, v]) => `${k}:${v}`).join(';');
function card(label, d, on, run, kind = 'set') {
  const s = compose(d); const c = COLORS[d.colors] || COLORS.oficina;
  const prev = kind === 'theme'
    ? h('div', { class: 'dz-prev' }, h('div', { class: 'dz-aa', style: { fontFamily: s.Heading1['font-family'], color: c.h1 } }, 'Aa'), h('div', { class: 'dz-sw' }, ...['title', 'h1', 'h2', 'accent', 'sub'].map((k) => h('i', { style: { background: c[k] } }))))
    : h('div', { class: 'dz-prev doc-mini' },
      h('div', { style: css({ ...s.Title, 'font-size': '13px', margin: '0 0 2px', 'padding-top': '1px', 'padding-bottom': '1px' }) }, t('Título')),
      h('div', { style: css({ ...s.Heading1, 'font-size': '9px', margin: '2px 0 1px', 'padding-top': '0', 'padding-bottom': '0' }) }, t('Título 1')),
      h('div', { style: css({ ...s.Normal, 'font-size': '6px', margin: '0', 'line-height': '1.3' }) }, 'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor.'));
  return h('button', { class: `dz-card${on ? ' on' : ''}`, title: t(label), 'aria-pressed': on ? 'true' : 'false', onclick: () => { document.querySelector('.dropdown')?.remove(); run(); } }, prev, h('span', {}, t(label)));
}
export function themeGallery() {
  const d = cur(); const box = h('div', { class: 'dz-gal' }, h('div', { class: 'hdr' }, t('Temas')));
  const grid = h('div', { class: 'dz-grid' });
  for (const [k, th] of Object.entries(THEMES)) grid.append(card(th.name, { ...d, colors: th.colors, fonts: th.fonts }, design()?.theme === k, () => setTheme(k), 'theme'));
  box.append(grid, h('hr'), h('button', { class: 'mi', onclick: () => { document.querySelector('.dropdown')?.remove(); reset(); } }, t('Restablecer al tema de la plantilla')), h('button', { class: 'mi', onclick: () => { document.querySelector('.dropdown')?.remove(); saveDefault(); } }, t('Establecer como predeterminado')));
  return box;
}
export function setGallery() {
  const d = cur(); const box = h('div', { class: 'dz-gal' }, h('div', { class: 'hdr' }, t('Conjuntos de estilos')));
  const grid = h('div', { class: 'dz-grid' });
  for (const [k, st] of Object.entries(SETS)) grid.append(card(st.name, { ...d, set: k }, design()?.set === k, () => setSet(k)));
  box.append(grid); return box;
}
export const colorsMenu = () => Object.entries(COLORS).map(([k, c]) => ({ label: c.name, swatch: [c.title, c.h1, c.h2, c.accent], icon: design()?.colors === k ? 'check' : 'blank', run: () => setColors(k) }));
export const fontsMenu = () => Object.entries(FONTS).map(([k, f]) => ({ label: `${f.name}  ·  ${f.head} / ${f.body}`, icon: design()?.fonts === k ? 'check' : 'blank', run: () => setFonts(k) }));
export const spacingMenu = () => Object.entries(SPACING).map(([k, s]) => ({ label: s.name, icon: (design()?.spacing || 'set') === k ? 'check' : 'blank', run: () => setSpacing(k) }));
void tf;
