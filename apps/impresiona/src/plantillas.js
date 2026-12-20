// Plantillas profesionales de Impresiona (0.23): presentación de ventas, informe trimestral, taller de
// capacitación, lanzamiento de producto, propuesta de proyecto y exposición académica. Cada una usa un
// tema, transiciones, formas, tablas y gráficos editables. Todo el contenido es original. GPL-3.0
import { esc } from '../../shared/office.js';

export const PRO_TEMPLATES = [
  { id: 'ventas', name: 'Presentación de ventas', theme: 'ion', thumb: ['#0F4C5C', '#FFFFFF', '#FB8B24'] },
  { id: 'trimestral', name: 'Informe trimestral', theme: 'marina', thumb: ['#FFFFFF', '#0B3D91', '#C9A227'] },
  { id: 'taller', name: 'Taller de capacitación', theme: 'faceta', thumb: ['#FFFFFF', '#1E5631', '#5FA34B'] },
  { id: 'lanzamiento', name: 'Lanzamiento de producto', theme: 'berlin', thumb: ['#1B1B1B', '#FFFFFF', '#E85D04'] },
  { id: 'propuesta', name: 'Propuesta de proyecto', theme: 'galeria', thumb: ['#F4F4F4', '#111111', '#B08D57'] },
  { id: 'academica', name: 'Exposición académica', theme: 'retrospectiva', thumb: ['#FAF7F2', '#2B2B2B', '#C0392B'] },
];
export const isPro = (id) => PRO_TEMPLATES.some((t) => t.id === id);
export const proThumb = (id) => {
  const [bg, fg, acc] = PRO_TEMPLATES.find((t) => t.id === id).thumb;
  return `<div style="height:100%;background:${bg};position:relative;display:flex;flex-direction:column;justify-content:center;padding:0 16px;gap:6px"><div style="position:absolute;left:0;top:0;bottom:0;width:8px;background:${acc}"></div><div style="width:70%;height:9px;border-radius:3px;background:${fg}"></div><div style="width:45%;height:5px;border-radius:3px;background:${acc}"></div><div style="display:flex;gap:4px;margin-top:6px">${[0, 1, 2].map(() => `<div style="flex:1;height:16px;border-radius:3px;background:${acc};opacity:.35"></div>`).join('')}</div></div>`;
};

// S(layout, textos, extra) crea una diapositiva con sus marcadores; uid() da identificadores
export function buildPro(tpl, { S, uid, W = 960, H = 540, theme }) {
  const th = theme(PRO_TEMPLATES.find((t) => t.id === tpl).theme);
  const ul = (...items) => `<ul>${items.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>`;
  const P = (txt, extra = '') => `<p${extra}>${esc(txt)}</p>`;
  const text = (x, y, w, h, html, style = {}) => ({ id: uid(), type: 'text', rot: 0, x, y, w, h, html, style });
  const card = (x, y, w, h, html, fill, style = {}) => ({ id: uid(), type: 'shape', shape: 'roundRect', rot: 0, x, y, w, h, html, style: { fill, valign: 'middle', align: 'center', size: 18, color: '#FFFFFF', ...style } });
  const bar = (x, y, w, h, fill) => ({ id: uid(), type: 'shape', shape: 'rect', rot: 0, x, y, w, h, html: '', style: { fill } });
  const chart = (x, y, w, h, chartType, data, title = '') => ({ id: uid(), type: 'chart', rot: 0, x, y, w, h, chartType, title, data });
  const table = (x, y, w, h, rows, size = 15, tbl = {}) => ({ id: uid(), type: 'table', rot: 0, x, y, w, h, rows: rows.map((r) => r.map((c) => ({ text: String(c), rs: 1, cs: 1 }))), style: { size }, tbl: { header: true, banded: true, ...tbl } });
  const kpi = (x, y, w, num, lbl, fill) => card(x, y, w, 120, `${P(num, ' style="font-size:36pt;font-weight:700"')}${P(lbl, ' style="font-size:14pt"')}`, fill);
  const add = (s, ...objs) => { s.objects.push(...objs); return s; };
  const fade = { type: 'fade', dur: 0.7 }; const push = { type: 'push', dur: 0.6 }; const morph = { type: 'morph', dur: 1 };
  const A = th.accent, B = th.accent2;
  const slides = [];
  if (tpl === 'ventas') {
    slides.push(S('title', ['Soluciones que hacen crecer tu negocio', 'Propuesta comercial · Nombre de tu empresa'], { transition: fade }));
    slides.push(add(S('two', ['El reto de nuestros clientes', ul('Procesos manuales que consumen horas', 'Información dispersa en varios sistemas', 'Decisiones tomadas sin datos a tiempo'), ul('Una plataforma que centraliza todo', 'Automatización de tareas repetitivas', 'Reportes en tiempo real desde cualquier lugar')], { transition: push })));
    slides.push(add(S('titleOnly', ['Resultados que puedes medir'], { transition: push }),
      kpi(70, 170, 250, '35 %', 'menos tiempo operativo', A), kpi(355, 170, 250, '2.4×', 'retorno en el primer año', B), kpi(640, 170, 250, '98 %', 'clientes satisfechos', A),
      text(70, 330, 820, 120, P('Cifras de referencia obtenidas con clientes de la región durante 2026. Reemplázalas con tus propios datos.', ' style="text-align:center"'), { size: 16, align: 'center' })));
    slides.push(add(S('titleOnly', ['Crecimiento de clientes'], { transition: push }), chart(80, 130, 800, 360, 'column', { cats: ['T1', 'T2', 'T3', 'T4'], series: [{ name: '2025', values: [120, 150, 180, 210] }, { name: '2026', values: [190, 240, 300, 360] }] })));
    slides.push(add(S('titleOnly', ['Planes y precios'], { transition: push }), table(80, 140, 800, 260, [['Plan', 'Usuarios', 'Soporte', 'Precio mensual'], ['Básico', 'Hasta 5', 'Correo', '$990'], ['Profesional', 'Hasta 25', 'Correo y teléfono', '$2,490'], ['Empresarial', 'Ilimitados', 'Dedicado 24/7', 'A la medida']], 17)));
    slides.push(S('section', ['Empecemos hoy', 'ventas@tuempresa.mx · 744 000 0000'], { transition: morph }));
  } else if (tpl === 'trimestral') {
    slides.push(S('title', ['Informe trimestral', 'Tercer trimestre 2026 · Dirección de Finanzas'], { transition: fade }));
    slides.push(S('content', ['Agenda', ul('Resumen ejecutivo', 'Indicadores principales', 'Ventas por región', 'Resultados financieros', 'Prioridades del siguiente trimestre')], { transition: push }));
    slides.push(add(S('titleOnly', ['Indicadores principales'], { transition: push }),
      kpi(60, 160, 200, '$18.4 M', 'ingresos', A), kpi(280, 160, 200, '+12 %', 'vs. trimestre anterior', B), kpi(500, 160, 200, '31 %', 'margen bruto', A), kpi(720, 160, 180, '1,240', 'clientes activos', B),
      text(60, 320, 840, 140, ul('Los ingresos superaron la meta en 4 %.', 'El costo de adquisición bajó por tercer trimestre consecutivo.', 'La región Sur concentra el mayor crecimiento.'), { size: 18 })));
    slides.push(add(S('titleOnly', ['Ventas por región (millones)'], { transition: push }), chart(70, 130, 820, 370, 'line', { cats: ['Jul', 'Ago', 'Sep'], series: [{ name: 'Norte', values: [2.1, 2.3, 2.4] }, { name: 'Centro', values: [2.6, 2.5, 2.9] }, { name: 'Sur', values: [1.4, 1.8, 2.4] }] })));
    slides.push(add(S('titleOnly', ['Resultados financieros'], { transition: push }), table(70, 140, 520, 300, [['Concepto', 'T2', 'T3'], ['Ingresos', '$16.4 M', '$18.4 M'], ['Costos', '$11.6 M', '$12.7 M'], ['Utilidad bruta', '$4.8 M', '$5.7 M'], ['Margen', '29 %', '31 %']], 16), chart(610, 140, 290, 300, 'doughnut', { cats: ['Productos', 'Servicios', 'Licencias'], series: [{ name: 'Ingresos', values: [55, 30, 15] }] }, 'Mezcla de ingresos')));
    slides.push(S('content', ['Prioridades del cuarto trimestre', ul('Abrir dos puntos de venta en la región Sur', 'Reducir 5 % los costos de logística', 'Lanzar el programa de lealtad', 'Cerrar el año con 1,400 clientes activos')], { transition: push }));
  } else if (tpl === 'taller') {
    slides.push(S('title', ['Taller de atención al cliente', 'Sesión de capacitación · 3 horas'], { transition: fade }));
    slides.push(add(S('titleOnly', ['Objetivos de la sesión'], { transition: push }),
      card(60, 150, 260, 220, `${P('1', ' style="font-size:40pt;font-weight:700"')}${P('Entender qué espera el cliente')}`, A), card(350, 150, 260, 220, `${P('2', ' style="font-size:40pt;font-weight:700"')}${P('Comunicar con empatía y claridad')}`, B), card(640, 150, 260, 220, `${P('3', ' style="font-size:40pt;font-weight:700"')}${P('Resolver quejas en un solo contacto')}`, A)));
    slides.push(add(S('titleOnly', ['Agenda'], { transition: push }), table(100, 140, 760, 300, [['Hora', 'Tema', 'Dinámica'], ['9:00', 'Bienvenida y expectativas', 'Ronda de presentación'], ['9:30', 'El ciclo del cliente', 'Exposición'], ['10:30', 'Escucha activa', 'Juego de roles'], ['11:15', 'Manejo de quejas', 'Casos reales'], ['11:45', 'Cierre y compromisos', 'Plenaria']], 16)));
    slides.push(S('two', ['Lo que sí y lo que no', ul('Saludar por su nombre', 'Confirmar lo que entendimos', 'Dar fecha y responsable'), ul('Interrumpir al cliente', 'Prometer sin poder cumplir', 'Pasar la llamada sin contexto')], { transition: push }));
    slides.push(add(S('titleOnly', ['Actividad en equipos'], { transition: push }), bar(60, 140, 8, 300, A), text(90, 140, 800, 300, `${P('Formen equipos de 4 personas.')}${P('Cada equipo recibe un caso real de queja y tiene 15 minutos para:')}${ul('Identificar la necesidad del cliente', 'Proponer una respuesta en tres pasos', 'Presentarla al grupo en 2 minutos')}`, { size: 20 })));
    slides.push(S('section', ['¿Preguntas?', 'Gracias por tu participación'], { transition: morph }));
  } else if (tpl === 'lanzamiento') {
    slides.push(S('title', ['Presentamos Nova', 'El asistente que organiza tu día'], { transition: fade }));
    slides.push(S('content', ['¿Por qué Nova?', ul('Une calendario, tareas y correo en una sola vista', 'Sugiere el mejor momento para cada actividad', 'Funciona sin conexión y sincroniza al volver')], { transition: push }));
    slides.push(add(S('titleOnly', ['Tres beneficios clave'], { transition: push }),
      card(60, 160, 260, 260, `${P('Ahorra tiempo', ' style="font-size:22pt;font-weight:700"')}${P('Hasta 5 horas a la semana en tareas administrativas')}`, A), card(350, 160, 260, 260, `${P('Menos estrés', ' style="font-size:22pt;font-weight:700"')}${P('Recordatorios inteligentes que no interrumpen')}`, B, { color: '#1B1B1B' }), card(640, 160, 260, 260, `${P('Siempre contigo', ' style="font-size:22pt;font-weight:700"')}${P('En el teléfono, la computadora y el reloj')}`, A)));
    slides.push(add(S('titleOnly', ['Calendario de lanzamiento'], { transition: push }),
      ...[['Oct', 'Beta privada'], ['Nov', 'Preventa'], ['Dic', 'Lanzamiento'], ['Ene', 'Versión empresas']].map(([m, l], i) => ({ id: uid(), type: 'shape', shape: 'homePlate', rot: 0, x: 50 + i * 218, y: 210, w: 210, h: 110, html: `${P(m, ' style="font-weight:700;font-size:20pt"')}${P(l)}`, style: { fill: i % 2 ? B : A, color: i % 2 ? '#1B1B1B' : '#FFFFFF', size: 14, valign: 'middle', align: 'center' } }))));
    slides.push(add(S('titleOnly', ['Precio de lanzamiento'], { transition: push }), table(160, 150, 640, 220, [['Edición', 'Precio normal', 'Preventa'], ['Personal', '$149 / mes', '$99 / mes'], ['Familiar (5)', '$299 / mes', '$199 / mes'], ['Empresas', 'Por usuario', '20 % de descuento']], 17)));
    slides.push(S('section', ['Disponible el 1 de diciembre', 'nova.ejemplo.mx'], { transition: morph }));
  } else if (tpl === 'propuesta') {
    slides.push(S('title', ['Propuesta de proyecto', 'Modernización del sistema de inventarios'], { transition: fade }));
    slides.push(S('two', ['Situación actual y propuesta', ul('Inventarios en hojas de cálculo separadas', 'Diferencias de hasta 8 % en conteos', 'Sin alertas de existencias mínimas'), ul('Sistema único con lector de códigos', 'Conteos cíclicos semanales', 'Alertas automáticas y reportes')], { transition: push }));
    slides.push(add(S('titleOnly', ['Alcance'], { transition: push }), bar(60, 150, 840, 4, A),
      ...[['Fase 1', 'Diagnóstico y diseño'], ['Fase 2', 'Implementación'], ['Fase 3', 'Capacitación y arranque']].map(([f, d], i) => text(60 + i * 290, 175, 260, 200, `${P(f, ` style="font-size:24pt;font-weight:700;color:${A}"`)}${P(d)}`, { size: 18 }))));
    slides.push(add(S('titleOnly', ['Duración de cada fase'], { transition: push }), chart(70, 130, 820, 360, 'bar', { cats: ['Diagnóstico', 'Diseño', 'Implementación', 'Pruebas', 'Capacitación'], series: [{ name: 'Duración (semanas)', values: [2, 3, 6, 2, 2] }] })));
    slides.push(add(S('titleOnly', ['Inversión'], { transition: push }), table(60, 140, 500, 280, [['Concepto', 'Monto'], ['Licencias', '$120,000'], ['Equipo (lectores)', '$45,000'], ['Implementación', '$180,000'], ['Capacitación', '$35,000'], ['Total', '$380,000']], 16, { lastRow: true }), chart(580, 140, 330, 320, 'doughnut', { cats: ['Licencias', 'Equipo', 'Implementación', 'Capacitación'], series: [{ name: 'Inversión', values: [120, 45, 180, 35] }] })));
    slides.push(S('section', ['Siguiente paso', 'Aprobar el arranque de la fase 1 esta semana'], { transition: morph }));
  } else if (tpl === 'academica') {
    slides.push(S('title', ['El agua en la ciudad', 'Consumo responsable y alternativas de captación · Equipo 3'], { transition: fade }));
    slides.push(S('content', ['Introducción', ul('El consumo doméstico creció 18 % en diez años', 'Una de cada cuatro colonias tiene cortes frecuentes', 'Pregunta: ¿qué medidas reducen más el consumo en casa?')], { transition: push }));
    slides.push(S('two', ['Metodología', ul('Encuesta a 120 hogares', 'Registro del medidor durante 8 semanas', 'Tres grupos: sin cambios, ahorro y captación'), ul('Análisis de promedios por grupo', 'Comparación antes y después', 'Entrevistas a 10 familias')], { transition: push }));
    slides.push(add(S('titleOnly', ['Consumo semanal por persona (litros)'], { transition: push }), chart(70, 130, 820, 360, 'column', { cats: ['Semana 1', 'Semana 4', 'Semana 8'], series: [{ name: 'Sin cambios', values: [980, 990, 1000] }, { name: 'Ahorro', values: [970, 820, 760] }, { name: 'Captación', values: [990, 700, 610] }] })));
    slides.push(S('content', ['Conclusiones', ul('Captar agua de lluvia redujo el consumo 38 %', 'Los hábitos de ahorro solos lo redujeron 22 %', 'Las dos medidas juntas son las más efectivas')], { transition: push }));
    slides.push(add(S('titleOnly', ['Referencias'], { transition: push }), text(60, 130, 840, 340, `${P('Comisión Nacional del Agua (2025). Estadísticas del agua en México.')}${P('Organización Mundial de la Salud (2024). Agua, saneamiento e higiene.')}${P('Datos propios del equipo, encuesta y registro de medidores, 2026.')}`, { size: 18 })));
  }
  return { theme: th.id, slides };
}
