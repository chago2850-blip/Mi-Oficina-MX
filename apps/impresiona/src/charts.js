// Gráficos para Impresiona: se dibujan como SVG estático (ECharts en modo servidor). GPL-3.0
import * as echarts from 'echarts/dist/echarts.esm.min.mjs';
import { apply3d, CAN_3D } from '../../shared/chart3d.js';

export const CHART_TYPES = [['column', 'Columnas'], ['stackedColumn', 'Columnas apiladas'], ['percentColumn', 'Columnas 100 % apiladas'], ['bar', 'Barras'], ['stackedBar', 'Barras apiladas'], ['line', 'Líneas'], ['lineMarkers', 'Líneas con marcadores'], ['area', 'Área'], ['stackedArea', 'Área apilada'], ['pie', 'Circular'], ['doughnut', 'Anillo'], ['scatter', 'Dispersión'], ['radar', 'Radial']];
// familia de cada tipo: barras/columnas, líneas, área (y si se apilan)
export const chartKind = (ct) => ({ column: ['bar', 'col'], stackedColumn: ['bar', 'col', 'stacked'], percentColumn: ['bar', 'col', 'percentStacked'], bar: ['bar', 'bar'], stackedBar: ['bar', 'bar', 'stacked'], line: ['line'], lineMarkers: ['line', null, null, true], area: ['area'], stackedArea: ['area', null, 'stacked'] })[ct] || [ct];

// "Mes,2025,2026\nEne,10,14" -> { cats, series:[{name, values}] }
export function parseChartData(text) {
  const rows = String(text || '').trim().split(/\r?\n/).map((l) => l.split(/[,;\t]/).map((x) => x.trim()));
  if (rows.length < 2) return { cats: [], series: [] };
  const head = rows[0];
  const cats = rows.slice(1).map((r) => r[0]);
  const series = head.slice(1).map((name, i) => ({ name: name || `Serie ${i + 1}`, values: rows.slice(1).map((r) => { const n = Number(String(r[i + 1] ?? '').replace(/[$,%]/g, '')); return Number.isFinite(n) ? n : null; }) }));
  return { cats, series };
}
export function chartDataText(d) {
  return [['', ...d.series.map((s) => s.name)].join(','), ...d.cats.map((c, i) => [c, ...d.series.map((s) => s.values[i] ?? '')].join(','))].join('\n');
}

const cache = new Map();
export function chartSvg(o, theme, w = o.w, h = o.h) {
  const key = JSON.stringify([o.fx3d, o.chartType, o.title, o.data, o.labels, o.legend, theme.id, theme.accent, theme.accent2, Math.round(w), Math.round(h)]);
  if (cache.has(key)) return cache.get(key);
  const d = o.data || { cats: [], series: [] };
  const palette = theme.palette || [theme.accent, theme.accent2, '#F08A24', '#1F8FD6', '#2FB4A8', '#8E6CD9', '#E0B000', '#DC3A63'];
  const txt = theme.text, axis = { axisLabel: { color: txt, fontSize: 13 }, axisLine: { lineStyle: { color: `${txt}66` } }, splitLine: { lineStyle: { color: `${txt}22` } } };
  const base = {
    animation: false, color: palette, backgroundColor: 'transparent', textStyle: { fontFamily: 'Inter, Carlito, sans-serif' },
    title: o.title ? { text: o.title, left: 'center', top: 6, textStyle: { color: theme.title, fontSize: 18, fontWeight: 600 } } : undefined,
    legend: o.legend === false ? undefined : (o.legend || d.series.length > 1 || o.chartType === 'pie' || o.chartType === 'doughnut' || o.chartType === 'radar') ? { bottom: 4, textStyle: { color: txt, fontSize: 13 } } : undefined,
    grid: { left: 16, right: 20, top: o.title ? 50 : 20, bottom: d.series.length > 1 ? 40 : 16, containLabel: true },
  };
  let opt;
  if (o.chartType === 'pie' || o.chartType === 'doughnut') opt = { ...base, series: [{ type: 'pie', radius: o.chartType === 'doughnut' ? ['40%', '66%'] : ['0%', '66%'], center: ['50%', '52%'], label: { color: txt, formatter: o.labels ? '{b}: {c} ({d}%)' : '{b}: {d}%' }, data: d.cats.map((c, i) => ({ name: c, value: d.series[0]?.values[i] })) }] };
  else if (o.chartType === 'radar') { const max = Math.max(1, ...d.series.flatMap((sr) => sr.values.filter((v) => v != null))); opt = { ...base, radar: { indicator: d.cats.map((c) => ({ name: c, max: max * 1.1 })), axisName: { color: txt }, splitLine: { lineStyle: { color: `${txt}33` } }, splitArea: { show: false }, radius: '62%' }, series: [{ type: 'radar', label: o.labels ? { show: true, color: txt } : undefined, data: d.series.map((sr) => ({ name: sr.name, value: sr.values.map((v) => v ?? 0) })) }] }; }
  else if (o.chartType === 'scatter') opt = { ...base, xAxis: { type: 'value', ...axis }, yAxis: { type: 'value', ...axis }, series: d.series.slice(1).map((s) => ({ type: 'scatter', name: s.name, symbolSize: 10, data: s.values.map((v, i) => [d.series[0].values[i], v]) })) };
  else {
    const [fam, dir, grp, marks] = chartKind(o.chartType);
    const horiz = dir === 'bar';
    const pct = grp === 'percentStacked';
    const tot = d.cats.map((_, i) => d.series.reduce((a, sr) => a + Math.abs(sr.values[i] || 0), 0) || 1);
    const cat = { type: 'category', data: d.cats, ...axis }, val = { type: 'value', ...axis, ...(pct ? { max: 100, axisLabel: { ...axis.axisLabel, formatter: '{value} %' } } : {}) };
    opt = { ...base, xAxis: horiz ? val : cat, yAxis: horiz ? cat : val, series: d.series.map((s) => ({ type: fam === 'bar' ? 'bar' : 'line', name: s.name, data: pct ? s.values.map((v, i) => Math.round(((v || 0) / tot[i]) * 1000) / 10) : s.values, stack: grp ? 'total' : undefined, barMaxWidth: 56, smooth: false, symbolSize: 7, showSymbol: fam === 'line' ? (marks || o.chartType === 'line') : false, areaStyle: fam === 'area' ? { opacity: grp ? 0.85 : 0.3 } : undefined, label: o.labels ? { show: true, color: txt, position: grp ? 'inside' : 'top', fontSize: 12 } : undefined })) };
  }
  // efecto 3D (activado salvo que el gráfico diga lo contrario)
  if (o.fx3d !== false && CAN_3D.includes(o.chartType)) opt = apply3d(opt);
  const chart = echarts.init(null, null, { renderer: 'svg', ssr: true, width: Math.max(80, Math.round(w)), height: Math.max(60, Math.round(h)) });
  chart.setOption(opt);
  const svg = chart.renderToSVGString();
  chart.dispose();
  if (cache.size > 200) cache.clear();
  cache.set(key, svg);
  return svg;
}
export const svgDataUrl = (svg) => `data:image/svg+xml;base64,${btoa(unescape(encodeURIComponent(svg)))}`;
