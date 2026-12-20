// Plantillas profesionales de Calcula Datos (0.23): factura, presupuesto de proyecto, control de
// inventario, nómina quincenal, flujo de efectivo y control de gastos. Fórmulas vivas, formatos de
// moneda, formato condicional, listas desplegables y gráficos. Datos de ejemplo originales. GPL-3.0

const MONEY = '"$"#,##0.00';
const MONEY0 = '"$"#,##0';
const B = (c) => ({ t: c, b: c, l: c, r: c });

export const PRO_TEMPLATES = [
  { id: 'factura', name: 'Factura', colors: ['#1F3864', '#DDEBF7'], chart: ['#2E75B6', '#9DC3E6'] },
  { id: 'presupuesto-proyecto', name: 'Presupuesto de proyecto', colors: ['#C55A11', '#FBE5D6'], chart: ['#ED7D31', '#5B6770'] },
  { id: 'inventario', name: 'Control de inventario', colors: ['#2E75B6', '#DDEBF7'], chart: ['#2E75B6', '#ED7D31'] },
  { id: 'nomina', name: 'Nómina quincenal', colors: ['#375623', '#E2EFDA'], chart: ['#70AD47', '#FFC000', '#4472C4'] },
  { id: 'flujo', name: 'Flujo de efectivo', colors: ['#0F4C5C', '#D9EEF2'], chart: ['#2E9A8C', '#FB8B24', '#0F4C5C'] },
  { id: 'gastos', name: 'Control de gastos', colors: ['#7030A0', '#EDE1F5'], chart: ['#7030A0', '#ED7D31', '#4472C4', '#70AD47', '#FFC000', '#5B9BD5', '#A5A5A5'] },
];
export const isPro = (id) => PRO_TEMPLATES.some((x) => x.id === id);

// Miniatura: barra de título, encabezado de tabla y filas con bandas, más un gráfico pequeño
export function proThumb(id) {
  const [a, l] = PRO_TEMPLATES.find((x) => x.id === id).colors;
  const rows = Array.from({ length: 6 }, (_, i) => `<div style="height:7px;background:${i % 2 ? l : '#fff'};border-bottom:1px solid #E2E4EA"></div>`).join('');
  const bars = [40, 65, 50, 80, 60].map((v) => `<div style="flex:1;height:${v}%;background:${a};opacity:.85;border-radius:1px 1px 0 0"></div>`).join('');
  return `<div style="height:100%;background:#fff;padding:8px 10px;box-sizing:border-box;display:flex;flex-direction:column;gap:4px"><div style="width:55%;height:8px;background:${a};border-radius:2px"></div><div style="display:flex;gap:8px;flex:1"><div style="flex:1.6;display:flex;flex-direction:column"><div style="height:9px;background:${a}"></div>${rows}</div><div style="flex:1;display:flex;align-items:flex-end;gap:3px;border-bottom:1px solid #C8CBD5;padding:0 2px">${bars}</div></div></div>`;
}

// Arma la hoja activa del libro. ctx = { wb, s, uid, t, L }
export function buildPro(id, { wb, s, uid, t, L }) {
  const [A, LIGHT] = PRO_TEMPLATES.find((x) => x.id === id).colors;
  const st = (r, c, patch) => wb.setStyle(r, c, { ...(wb.sheet.style(r, c) || {}), ...patch });
  const rowStyle = (r, c1, c2, patch) => { for (let c = c1; c <= c2; c++) st(r, c, patch); };
  const title = (txt, sub, cols) => {
    s.merges.push({ r1: 0, c1: 0, r2: 0, c2: cols - 1 });
    st(0, 0, { b: true, size: 18, color: A }); s.rowH.set(0, 36);
    if (sub) { s.merges.push({ r1: 1, c1: 0, r2: 1, c2: cols - 1 }); st(1, 0, { color: '#6B7280', i: true }); }
    return [[txt, ...Array(cols - 1).fill('')], [sub || '', ...Array(cols - 1).fill('')]];
  };
  const header = (r, c1, c2) => { rowStyle(r, c1, c2, { b: true, color: '#FFFFFF', bg: A, align: 'center', valign: 'middle', border: B(A) }); s.rowH.set(r, 26); };
  const body = (r1, r2, c1, c2) => { for (let r = r1; r <= r2; r++) rowStyle(r, c1, c2, { bg: (r - r1) % 2 ? LIGHT : undefined, border: B('#C8CBD5') }); };
  const total = (r, c1, c2) => rowStyle(r, c1, c2, { b: true, border: { t: A, b: A, l: '#C8CBD5', r: '#C8CBD5' }, bg: LIGHT });
  const fmt = (r1, r2, c1, c2, f) => { for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) st(r, c, { fmt: f }); };
  const widths = (...w) => w.forEach((x, i) => s.colW.set(i, x));
  const chart = (o) => s.charts.push({ id: uid(), colors: PRO_TEMPLATES.find((x) => x.id === id).chart, ...o, title: t(o.title) });

  if (id === 'factura') {
    const rows = [
      ...title('FACTURA', 'Nombre de tu negocio · RFC XAXX010101000 · 744 000 0000 · ventas@tunegocio.mx', 5),
      ['', '', '', '', ''],
      ['Facturar a', '', '', 'Folio', 'A-0001'],
      ['Nombre del cliente', '', '', 'Fecha', '=TODAY()'],
      ['Dirección del cliente', '', '', 'Vence', '=E5+30'],
      ['RFC del cliente', '', '', '', ''],
      ['Cant.', 'Descripción', '', 'Precio unitario', 'Importe'],
    ];
    const items = [[2, 'Diseño de logotipo', 3500], [1, 'Manual de identidad', 4200], [10, 'Horas de consultoría', 650], [3, 'Tarjetas de presentación (millar)', 890], ['', '', '']];
    items.forEach(([q, d, p], i) => { const r = rows.length + 1; rows.push([q, d, '', p, `=IF(A${r}="","",A${r}*D${r})`]); void i; });
    const r0 = 9, rN = r0 + items.length - 1; // filas 1-base de los conceptos
    rows.push(['', '', '', 'Subtotal', `=SUM(E${r0}:E${rN})`], ['', '', '', 'IVA 16 %', `=E${rN + 1}*0.16`], ['', '', '', 'Total', `=E${rN + 1}+E${rN + 2}`], ['', '', '', '', ''], ['Forma de pago: transferencia a la CLABE 000 000 0000000000 0. Gracias por tu compra.', '', '', '', '']);
    wb.hf.setSheetContent(s.id, L(rows));
    st(0, 0, { size: 24, align: 'right' }); s.merges.splice(0, 1, { r1: 0, c1: 0, r2: 0, c2: 4 });
    st(1, 0, { align: 'right', i: false });
    rowStyle(3, 0, 2, { b: true, color: '#FFFFFF', bg: A }); s.merges.push({ r1: 3, c1: 0, r2: 3, c2: 2 });
    for (let r = 4; r <= 6; r++) { s.merges.push({ r1: r, c1: 0, r2: r, c2: 2 }); rowStyle(r, 0, 2, { bg: LIGHT }); }
    for (let r = 3; r <= 5; r++) { st(r, 3, { b: true, align: 'right', color: A }); st(r, 4, { align: 'right' }); }
    st(4, 4, { fmt: 'dd/mm/yyyy', align: 'right' }); st(5, 4, { fmt: 'dd/mm/yyyy', align: 'right' });
    header(7, 0, 4); s.merges.push({ r1: 7, c1: 1, r2: 7, c2: 2 });
    body(8, rN - 1, 0, 4); for (let r = 8; r < rN; r++) { s.merges.push({ r1: r, c1: 1, r2: r, c2: 2 }); st(r, 0, { align: 'center' }); }
    fmt(8, rN + 2, 3, 4, MONEY);
    for (let r = rN; r <= rN + 2; r++) { st(r, 3, { b: true, align: 'right' }); }
    total(rN + 2, 3, 4); st(rN + 2, 4, { size: 13, color: A });
    s.merges.push({ r1: rN + 4, c1: 0, r2: rN + 4, c2: 4 }); st(rN + 4, 0, { i: true, color: '#6B7280' });
    widths(70, 220, 60, 130, 130);
  } else if (id === 'presupuesto-proyecto') {
    const rows = [...title('Presupuesto del proyecto', 'Proyecto: Remodelación de oficinas · Responsable: Nombre Apellido', 6), ['Categoría', 'Estimado', 'Real', 'Diferencia', '% usado', 'Estado']];
    const cats = [['Mano de obra', 85000, 79200], ['Materiales', 62000, 68350], ['Mobiliario', 48000, 45100], ['Equipo de cómputo', 54000, 51800], ['Instalación eléctrica', 23000, 24900], ['Permisos y trámites', 8000, 6500], ['Imprevistos', 12000, 4300]];
    cats.forEach(([c, e, r]) => { const n = rows.length + 1; rows.push([c, e, r, `=B${n}-C${n}`, `=C${n}/B${n}`, `=IF(C${n}>B${n},"${t('Excedido')}","${t('En presupuesto')}")`]); });
    const tr = rows.length + 1;
    rows.push(['Total', `=SUM(B4:B${tr - 1})`, `=SUM(C4:C${tr - 1})`, `=B${tr}-C${tr}`, `=C${tr}/B${tr}`, `=IF(C${tr}>B${tr},"${t('Excedido')}","${t('En presupuesto')}")`]);
    wb.hf.setSheetContent(s.id, L(rows));
    header(2, 0, 5); body(3, tr - 2, 0, 5); total(tr - 1, 0, 5);
    fmt(3, tr - 1, 1, 3, MONEY0); fmt(3, tr - 1, 4, 4, '0%');
    for (let r = 3; r < tr; r++) st(r, 5, { align: 'center' });
    s.cf = [
      { id: uid(), type: 'bar', range: `E4:E${tr - 1}`, color: '#F4B183' },
      { id: uid(), type: 'text', range: `F4:F${tr}`, text: t('Excedido'), style: { bg: '#FFC7CE', color: '#9C0006' } },
      { id: uid(), type: 'lt', range: `D4:D${tr}`, value: 0, style: { color: '#C00000' } },
    ];
    widths(180, 110, 110, 110, 90, 130); s.freeze = { rows: 3, cols: 0 };
    chart({ type: 'column', range: `A3:C${tr - 1}`, title: 'Estimado vs. real', x: 760, y: 100, w: 480, h: 300 });
  } else if (id === 'inventario') {
    const rows = [...title('Control de inventario', 'Almacén central · Actualiza las existencias y revisa la columna Estado', 8), ['Código', 'Categoría', 'Producto', 'Existencia', 'Mínimo', 'Costo unitario', 'Valor', 'Estado']];
    const items = [['P-001', 'Papelería', 'Papel bond carta (caja)', 42, 20, 520], ['P-002', 'Consumibles', 'Tóner negro', 6, 8, 1350], ['P-003', 'Papelería', 'Bolígrafo azul (caja)', 15, 10, 95], ['P-004', 'Mobiliario', 'Silla operativa', 4, 2, 2390], ['P-005', 'Tecnología', 'Memoria USB 64 GB', 9, 12, 180], ['P-006', 'Papelería', 'Engrapadora', 11, 5, 145], ['P-007', 'Tecnología', 'Cable HDMI 2 m', 3, 6, 120], ['P-008', 'Mobiliario', 'Archivero 4 cajones', 2, 1, 4100]];
    items.forEach(([a, b, c, d, e, f]) => { const n = rows.length + 1; rows.push([a, b, c, d, e, f, `=D${n}*F${n}`, `=IF(D${n}<E${n},"${t('Reabastecer')}","${t('Suficiente')}")`]); });
    const tr = rows.length + 1;
    rows.push(['', '', 'Total', `=SUM(D4:D${tr - 1})`, '', '', `=SUM(G4:G${tr - 1})`, `=COUNTIF(H4:H${tr - 1},"${t('Reabastecer')}")`]);
    wb.hf.setSheetContent(s.id, L(rows));
    header(2, 0, 7); body(3, tr - 2, 0, 7); total(tr - 1, 0, 7);
    fmt(3, tr - 1, 5, 6, MONEY); for (let r = 3; r < tr; r++) { st(r, 0, { align: 'center' }); st(r, 7, { align: 'center' }); }
    st(tr - 1, 7, { fmt: '0 "' + t('por surtir') + '"' });
    s.cf = [
      { id: uid(), type: 'text', range: `H4:H${tr - 1}`, text: t('Reabastecer'), style: { bg: '#FFC7CE', color: '#9C0006', b: true } },
      { id: uid(), type: 'text', range: `H4:H${tr - 1}`, text: t('Suficiente'), style: { bg: '#C6EFCE', color: '#006100' } },
      { id: uid(), type: 'bar', range: `G4:G${tr - 1}`, color: '#9DC3E6' },
    ];
    s.validations = [{ id: uid(), range: `B4:B${tr + 40}`, type: 'list', list: ['Papelería', 'Consumibles', 'Mobiliario', 'Tecnología'].map(t) }];
    widths(70, 110, 200, 85, 70, 110, 110, 110); s.freeze = { rows: 3, cols: 3 };
    chart({ type: 'bar', range: `C3:E${tr - 1}`, title: 'Existencia y mínimo por producto', x: 960, y: 100, w: 430, h: 340 });
  } else if (id === 'nomina') {
    const rows = [...title('Nómina quincenal', 'Periodo: 1 al 15 del mes · Cálculo de referencia: ajusta los porcentajes a tu caso', 9), ['Empleado', 'Puesto', 'Salario diario', 'Días', 'Percepciones', 'Bono', 'ISR (aprox.)', 'IMSS (aprox.)', 'Neto a pagar']];
    const emp = [['Ana López', 'Administración', 520, 15, 800], ['Bruno Díaz', 'Ventas', 480, 15, 1200], ['Carla Ruiz', 'Contabilidad', 610, 15, 0], ['Diego Mora', 'Almacén', 390, 14, 0], ['Elena Paz', 'Atención a clientes', 430, 15, 500], ['Fernando Gil', 'Sistemas', 700, 15, 1000]];
    emp.forEach(([a, b, c, d, e]) => { const n = rows.length + 1; rows.push([a, b, c, d, `=C${n}*D${n}`, e, `=ROUND((E${n}+F${n})*$C$${emp.length + 5},2)`, `=ROUND(E${n}*$C$${emp.length + 6},2)`, `=E${n}+F${n}-G${n}-H${n}`]); });
    const tr = rows.length + 1;
    rows.push(['Total', '', '', '', `=SUM(E4:E${tr - 1})`, `=SUM(F4:F${tr - 1})`, `=SUM(G4:G${tr - 1})`, `=SUM(H4:H${tr - 1})`, `=SUM(I4:I${tr - 1})`]);
    rows.push(['Tasa ISR', '', 0.1], ['Tasa IMSS', '', 0.025], [''], ['Resumen', 'Monto'], ['Neto a empleados', `=I${tr}`], ['ISR retenido', `=G${tr}`], ['IMSS', `=H${tr}`]);
    wb.hf.setSheetContent(s.id, L(rows));
    const rs = tr + 3; header(rs, 0, 1); body(rs + 1, rs + 3, 0, 1); fmt(rs + 1, rs + 3, 1, 1, MONEY);
    header(2, 0, 8); body(3, tr - 2, 0, 8); total(tr - 1, 0, 8);
    fmt(3, tr - 1, 2, 2, MONEY); fmt(3, tr - 1, 4, 8, MONEY); for (let r = 3; r < tr; r++) st(r, 3, { align: 'center' });
    for (const r of [tr, tr + 1]) { st(r, 0, { b: true, color: A }); st(r, 2, { fmt: '0.0%', bg: '#FFF2CC', border: B('#BF9000') }); }
    st(tr - 1, 8, { color: A, size: 12 });
    widths(150, 160, 110, 55, 120, 90, 110, 110, 130); s.freeze = { rows: 3, cols: 1 };
    chart({ type: 'doughnut', range: `A${tr + 4}:B${tr + 7}`, title: '¿A dónde va la nómina?', x: 1080, y: 100, w: 380, h: 300 });
  } else if (id === 'flujo') {
    const M = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun'];
    const cols = M.length + 2; const C = (i) => String.fromCharCode(66 + i); const last = C(M.length - 1); const TC = C(M.length);
    const rows = [...title('Flujo de efectivo', 'Primer semestre · Cifras en pesos', cols), ['Concepto', ...M, 'Total']];
    const line = (name, vals) => { rows.push([name, ...vals, `=SUM(B${rows.length + 1}:${last}${rows.length + 1})`]); };
    rows.push(['Saldo inicial', 50000, ...M.slice(1).map((_, i) => `=${C(i)}21`), '']);
    rows.push(['Ingresos', ...Array(cols - 1).fill('')]);
    line('Ventas de contado', [82000, 79000, 91000, 88000, 97000, 104000]);
    line('Cobranza a clientes', [24000, 31000, 27000, 35000, 33000, 38000]);
    line('Otros ingresos', [1500, 0, 2200, 800, 0, 1800]);
    rows.push(['Total ingresos', ...M.map((_, i) => `=SUM(${C(i)}6:${C(i)}8)`), `=SUM(B9:${last}9)`]);
    rows.push(['Egresos', ...Array(cols - 1).fill('')]);
    line('Proveedores', [48000, 51000, 55000, 53000, 58000, 61000]);
    line('Sueldos', [32000, 32000, 32000, 33500, 33500, 33500]);
    line('Renta', [12000, 12000, 12000, 12000, 12000, 12000]);
    line('Servicios', [4200, 3900, 4400, 4100, 4600, 4800]);
    line('Impuestos', [6500, 6100, 7300, 7000, 7900, 8600]);
    line('Publicidad', [3000, 5000, 2500, 2500, 6000, 3500]);
    rows.push(['Total egresos', ...M.map((_, i) => `=SUM(${C(i)}11:${C(i)}16)`), `=SUM(B17:${last}17)`]);
    rows.push(Array(cols).fill(''));
    rows.push(['Flujo neto', ...M.map((_, i) => `=${C(i)}9-${C(i)}17`), `=SUM(B19:${last}19)`]);
    rows.push(Array(cols).fill(''));
    rows.push(['Saldo final', ...M.map((_, i) => `=${C(i)}4+${C(i)}19`), `=${last}21`]);
    rows.push(Array(cols).fill(''), ['Datos de la gráfica', ...M.map((_, i) => `=${C(i)}3`)], ['Ingresos', ...M.map((_, i) => `=${C(i)}9`)], ['Egresos', ...M.map((_, i) => `=${C(i)}17`)], ['Saldo final', ...M.map((_, i) => `=${C(i)}21`)]);
    wb.hf.setSheetContent(s.id, L(rows));
    rowStyle(22, 0, cols - 2, { i: true, color: '#9AA0B4', size: 9 }); for (let r = 23; r <= 25; r++) rowStyle(r, 0, cols - 2, { color: '#9AA0B4', size: 9, fmt: MONEY0 });
    header(2, 0, cols - 1);
    for (const r of [4, 9]) rowStyle(r, 0, cols - 1, { b: true, color: A, border: { b: A } });
    body(5, 7, 0, cols - 1); body(10, 15, 0, cols - 1);
    for (const r of [8, 16]) total(r, 0, cols - 1);
    rowStyle(3, 0, cols - 1, { i: true, color: '#6B7280' });
    rowStyle(18, 0, cols - 1, { b: true, bg: '#FFF2CC', border: B('#BF9000') });
    rowStyle(20, 0, cols - 1, { b: true, color: '#FFFFFF', bg: A }); s.rowH.set(20, 26);
    fmt(3, 20, 1, cols - 1, MONEY0);
    s.cf = [{ id: uid(), type: 'lt', range: `B19:${TC}19`, value: 0, style: { color: '#C00000' } }];
    widths(170, ...M.map(() => 95), 110); s.freeze = { rows: 3, cols: 1 };
    chart({ type: 'combo', range: `A23:${last}26`, byRows: true, headers: true, catCol: true, lineSeries: [2], title: 'Ingresos, egresos y saldo', x: 860, y: 100, w: 520, h: 320 });
  } else if (id === 'gastos') {
    const cats = ['Vivienda', 'Comida', 'Transporte', 'Salud', 'Entretenimiento', 'Educación', 'Otros'];
    const rows = [...title('Control de gastos', 'Registra cada gasto; el resumen y la gráfica se actualizan solos', 9), ['Fecha', 'Concepto', 'Categoría', 'Monto', '', 'Categoría', 'Total', 'Presupuesto', 'Disponible']];
    const g = [[3, 'Renta', 'Vivienda', 7500], [4, 'Supermercado', 'Comida', 1850], [5, 'Gasolina', 'Transporte', 900], [7, 'Consulta médica', 'Salud', 650], [9, 'Cine', 'Entretenimiento', 340], [10, 'Mercado', 'Comida', 620], [12, 'Colegiatura', 'Educación', 2800], [14, 'Luz', 'Vivienda', 480], [16, 'Restaurante', 'Comida', 760], [18, 'Transporte público', 'Transporte', 260], [21, 'Farmacia', 'Salud', 310], [24, 'Regalo', 'Otros', 450]];
    const n0 = 4; const nLast = n0 + 40; // espacio para 40 movimientos
    for (let i = 0; i < 40; i++) {
      const r = n0 + i; const x = g[i];
      const row = x ? [`=DATE(2027,1,${x[0]})`, x[1], x[2], x[3]] : ['', '', '', ''];
      const k = i < cats.length ? [cats[i], `=SUMIF($C$${n0}:$C$${nLast},F${r},$D$${n0}:$D$${nLast})`, [8000, 4000, 1500, 1200, 800, 2800, 600][i], `=H${r}-G${r}`] : i === cats.length ? ['Total', `=SUM(G${n0}:G${r - 1})`, `=SUM(H${n0}:H${r - 1})`, `=H${r}-G${r}`] : ['', '', '', ''];
      rows.push([...row, '', ...k]);
    }
    wb.hf.setSheetContent(s.id, L(rows));
    header(2, 0, 3); header(2, 5, 8); st(2, 4, { bg: undefined, border: undefined });
    body(3, nLast - 1, 0, 3); fmt(3, nLast - 1, 0, 0, 'dd/mm/yyyy'); fmt(3, nLast - 1, 3, 3, MONEY);
    const kr = 3 + cats.length; body(3, kr - 1, 5, 8); total(kr, 5, 8); fmt(3, kr, 6, 8, MONEY);
    s.cf = [{ id: uid(), type: 'lt', range: `I4:I${kr + 1}`, value: 0, style: { bg: '#FFC7CE', color: '#9C0006' } }, { id: uid(), type: 'bar', range: `G4:G${kr}`, color: '#B4A7D6' }];
    s.validations = [{ id: uid(), range: `C${n0}:C${nLast}`, type: 'list', list: cats.map(t) }];
    widths(95, 190, 130, 100, 24, 130, 100, 110, 110); s.freeze = { rows: 3, cols: 0 };
    chart({ type: 'pie', range: `F3:G${kr}`, title: 'Gastos por categoría', x: 1070, y: 100, w: 400, h: 320 });
  }
}
