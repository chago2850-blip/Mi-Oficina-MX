// Efecto 3D para los gráficos de la suite (ECharts sin WebGL): columnas y barras como prismas con cara
// superior y lateral, sectores circulares con grosor y luz, líneas y áreas con sombra y degradado,
// burbujas como esferas. Recibe una opción de ECharts ya armada y devuelve otra con el efecto. GPL-3.0

const DEF = ['#5B48E8', '#0E9C74', '#F08A24', '#1F8FD6', '#2FB4A8', '#8E6CD9', '#E0B000', '#DC3A63'];
function rgbOf(c) {
  if (typeof c !== 'string') return null;
  if (c[0] === '#') { let x = c.slice(1); if (x.length === 3) x = [...x].map((k) => k + k).join(''); const n = parseInt(x.slice(0, 6), 16); return Number.isNaN(n) ? null : [n >> 16, (n >> 8) & 255, n & 255]; }
  const m = /rgba?\(([^)]+)\)/.exec(c); return m ? m[1].split(',').slice(0, 3).map((v) => parseFloat(v)) : null;
}
// f > 0 aclara hacia blanco, f < 0 oscurece hacia negro
export function tone(c, f) {
  const rgb = rgbOf(c); if (!rgb) return c;
  const out = rgb.map((v) => Math.round(f >= 0 ? v + (255 - v) * f : v * (1 + f)));
  return `#${out.map((v) => Math.max(0, Math.min(255, v)).toString(16).padStart(2, '0')).join('')}`;
}
const vOf = (d) => (d && typeof d === 'object' && !Array.isArray(d) ? d.value : d);
const lin = (x2, y2, stops) => ({ type: 'linear', x: 0, y: 0, x2, y2, colorStops: stops.map(([o, c]) => ({ offset: o, color: c })) });
const SH = { shadowColor: 'rgba(20, 24, 40, 0.28)', shadowBlur: 10, shadowOffsetX: 3, shadowOffsetY: 5 };

export function apply3d(opt) {
  if (!opt || !Array.isArray(opt.series) || !opt.series.length) return opt;
  const pal = Array.isArray(opt.color) && opt.color.length ? opt.color : DEF;
  const colorOf = (s, k) => (typeof s.itemStyle?.color === 'string' ? s.itemStyle.color : pal[k % pal.length]);
  const axis0 = (a) => (Array.isArray(a) ? a[0] : a);
  const horizontal = axis0(opt.yAxis)?.type === 'category';
  // columnas y barras: posición de cada serie en el grupo y base de las apiladas
  const bars = opt.series.map((s, k) => ({ s, k })).filter(({ s }) => s.type === 'bar');
  const slots = []; for (const { s, k } of bars) { const key = s.stack || `#${k}`; if (!slots.includes(key)) slots.push(key); }
  const posBase = new Map(); const negBase = new Map();
  const series = [];
  opt.series.forEach((s, k) => {
    const c = colorOf(s, k);
    if (s.type === 'bar') {
      const slot = slots.indexOf(s.stack || `#${k}`); const nSlots = slots.length; const maxW = s.barMaxWidth || 56;
      const pb = s.stack ? (posBase.get(s.stack) || []) : []; const nb = s.stack ? (negBase.get(s.stack) || []) : [];
      const data = (s.data || []).map((d, i) => {
        const v = Number(vOf(d)); if (d == null || !Number.isFinite(v)) return null;
        const base = s.stack ? (v >= 0 ? pb[i] || 0 : nb[i] || 0) : 0; const top = base + v;
        if (s.stack) { if (v >= 0) pb[i] = top; else nb[i] = top; }
        return horizontal ? [top, i, base, v] : [i, top, base, v];
      });
      if (s.stack) { posBase.set(s.stack, pb); negBase.set(s.stack, nb); }
      const label = s.label?.show ? s.label : null;
      series.push({
        type: 'custom', name: s.name, yAxisIndex: s.yAxisIndex, xAxisIndex: s.xAxisIndex, z: 2, itemStyle: { color: c },
        encode: horizontal ? { x: [0, 2], y: 1, tooltip: 3 } : { x: 0, y: [1, 2], tooltip: 3 },
        data: data.map((d) => d || [NaN, NaN, NaN, NaN]),
        renderItem: (params, api) => {
          const i = api.value(horizontal ? 1 : 0); const top = api.value(horizontal ? 0 : 1); const base = api.value(2); const v = api.value(3);
          if (!Number.isFinite(top) || !Number.isFinite(base)) return null;
          const band = horizontal ? api.size([0, 1])[1] : api.size([1, 0])[0];
          const groupW = band * 0.74; const bw = Math.max(4, Math.min(maxW, (groupW / nSlots) * 0.84));
          const off = (slot - (nSlots - 1) / 2) * (groupW / nSlots);
          const d = Math.max(3, Math.min(16, bw * 0.3)); const dx = d, dy = -d * 0.8;
          const p1 = api.coord(horizontal ? [top, i] : [i, top]); const p0 = api.coord(horizontal ? [base, i] : [i, base]);
          let x, y, w, hh;
          if (horizontal) { x = Math.min(p0[0], p1[0]); w = Math.abs(p1[0] - p0[0]); y = p1[1] + off - bw / 2; hh = bw; }
          else { x = p1[0] + off - bw / 2; w = bw; y = Math.min(p0[1], p1[1]); hh = Math.abs(p1[1] - p0[1]); }
          const front = { type: 'rect', shape: { x, y, width: w, height: hh }, style: { fill: lin(1, 0, [[0, tone(c, 0.18)], [0.55, c], [1, tone(c, -0.12)]]) } };
          const topFace = { type: 'polygon', shape: { points: [[x, y], [x + dx, y + dy], [x + w + dx, y + dy], [x + w, y]] }, style: { fill: tone(c, 0.38) } };
          const side = { type: 'polygon', shape: { points: [[x + w, y], [x + w + dx, y + dy], [x + w + dx, y + hh + dy], [x + w, y + hh]] }, style: { fill: tone(c, -0.3) } };
          const kids = [side, topFace, front];
          if (label) {
            const txt = typeof label.formatter === 'function' ? label.formatter({ value: v, seriesName: s.name }) : String(Math.round(v * 100) / 100);
            const inside = label.position === 'inside';
            kids.push({ type: 'text', z2: 10, style: { text: txt, fill: inside ? '#FFFFFF' : (label.color || '#333744'), fontSize: label.fontSize || 12, align: horizontal && !inside ? 'left' : 'center', verticalAlign: horizontal || inside ? 'middle' : 'bottom', x: horizontal ? (inside ? x + w / 2 : x + w + dx + 4) : x + w / 2 + dx / 2, y: horizontal ? y + hh / 2 + dy / 2 : (inside ? y + hh / 2 : y + dy - 3) } });
          }
          return { type: 'group', children: kids };
        },
      });
      return;
    }
    if (s.type === 'line') {
      const a = (x) => Math.round(Math.max(0, Math.min(1, x)) * 255).toString(16).padStart(2, '0');
      const area = s.areaStyle ? { ...s.areaStyle, opacity: 1, color: lin(0, 1, [[0, `${tone(c, 0)}${a((s.areaStyle.opacity ?? 0.3) * 1.5)}`], [1, `${tone(c, 0.3)}${a(0.06)}`]]) } : undefined;
      series.push({ ...s, areaStyle: area, lineStyle: { width: 3.2, ...(s.lineStyle || {}), color: c, shadowColor: 'rgba(20, 24, 40, 0.30)', shadowBlur: 8, shadowOffsetY: 7 }, itemStyle: { ...(s.itemStyle || {}), color: c, borderColor: '#FFFFFF', borderWidth: 1.5, ...SH }, symbolSize: s.symbolSize || 8 });
      return;
    }
    if (s.type === 'pie') {
      const items = (s.data || []).map((d, i) => { const col = typeof d?.itemStyle?.color === 'string' ? d.itemStyle.color : pal[i % pal.length]; return { ...(typeof d === 'object' ? d : { value: d }), itemStyle: { ...(d?.itemStyle || {}), color: lin(0, 1, [[0, tone(col, 0.28)], [1, tone(col, -0.1)]]) } }; });
      const ctr = s.center || ['50%', '50%'];
      const down = (p) => (typeof p === 'string' && p.endsWith('%') ? `${parseFloat(p) + 3}%` : (Number(p) || 0) + 10);
      // grosor del disco: la misma figura más oscura, un poco más abajo (va después para que la leyenda tome los colores buenos)
      series.push({ ...s, z: 2, data: items, itemStyle: { ...(s.itemStyle || {}), borderColor: 'rgba(255,255,255,0.85)', borderWidth: 1.5 } });
      const under = { type: 'pie', name: '\u200b', silent: true, legendHoverLink: false, tooltip: { show: false }, radius: s.radius, center: [ctr[0], down(ctr[1])], label: { show: false }, labelLine: { show: false }, z: 1, itemStyle: { borderWidth: 0 }, data: (s.data || []).map((d, i) => ({ name: (typeof d === 'object' ? d.name : '') || String(i), value: vOf(d), itemStyle: { color: tone(typeof d?.itemStyle?.color === 'string' ? d.itemStyle.color : pal[i % pal.length], -0.38) } })) };
      if (s.startAngle != null) under.startAngle = s.startAngle; if (s.clockwise != null) under.clockwise = s.clockwise;
      series.push(under);
      return;
    }
    if (s.type === 'scatter' || s.type === 'effectScatter') {
      series.push({ ...s, itemStyle: { ...(s.itemStyle || {}), ...SH, color: { type: 'radial', x: 0.35, y: 0.32, r: 0.75, colorStops: [{ offset: 0, color: tone(c, 0.65) }, { offset: 0.45, color: c }, { offset: 1, color: tone(c, -0.3) }] } } });
      return;
    }
    if (s.type === 'radar') {
      series.push({ ...s, lineStyle: { width: 2.5, shadowColor: 'rgba(20,24,40,.3)', shadowBlur: 8, shadowOffsetY: 5 }, areaStyle: { opacity: 0.35 }, data: (s.data || []).map((d, i) => ({ ...d, areaStyle: { ...(d.areaStyle || {}), opacity: d.areaStyle?.opacity ?? 0.22 } })), symbolSize: 7 });
      return;
    }
    series.push(s);
  });
  const legend = opt.legend && series.some((x) => x.type === 'pie') ? { ...opt.legend, data: undefined } : opt.legend;
  return { ...opt, legend, series };
}
// tipos que admiten el efecto
export const CAN_3D = ['column', 'bar', 'stackedColumn', 'percentColumn', 'stackedBar', 'line', 'lineMarkers', 'area', 'stackedArea', 'pie', 'doughnut', 'scatter', 'bubble', 'radar', 'combo'];
