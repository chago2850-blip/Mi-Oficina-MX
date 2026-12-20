// Plantillas profesionales de Escribiente (0.23): currículum moderno, carta de presentación, factura,
// memorándum, informe con portada, acta de reunión, propuesta comercial, oficio, boletín y agenda.
// Todo el contenido es original y de ejemplo; los datos se reemplazan escribiendo encima. GPL-3.0
import { longDate } from '../../shared/i18n.js';
const today = () => longDate();
const CM = 96 / 2.54;

// tabla sin bordes para maquetar (columnas, encabezados)
const lay = (cells, widths, extra = '') => `<table style="width:100%;border-collapse:collapse${extra}"><colgroup>${widths.map((w) => `<col style="width:${w}%">`).join('')}</colgroup><tbody>${cells}</tbody></table>`;
const td = (html, st = '') => `<td style="border:none;padding:6px 10px;vertical-align:top;${st}">${html}</td>`;
const head = (txt, color) => `<p style="margin:14px 0 4px;padding-bottom:3px;border-bottom:2px solid ${color};color:${color};font-size:12pt;font-weight:bold;letter-spacing:1px">${txt}</p>`;
// tabla de datos con un estilo de la galería (se aplica al crear el documento)
const grid = (style, rows, opts = 'header,banded', widths = null) => `<table data-tstyle="${style}" data-topts="${opts}" style="width:100%;border-collapse:collapse">${widths ? `<colgroup>${widths.map((w) => `<col style="width:${w}%">`).join('')}</colgroup>` : ''}<tbody>${rows.map((r, i) => `<tr>${r.map((c) => (i === 0 && opts.includes('header') ? `<th>${c}</th>` : `<td>${c}</td>`)).join('')}</tr>`).join('')}</tbody></table>`;
const pb = '<div class="pb" contenteditable="false"></div>';

export const PRO_TEMPLATES = [
  {
    id: 'cv-moderno', name: 'Currículum moderno', page: { mt: 1.5, mb: 1.5, ml: 1.5, mr: 1.5 },
    html: () => {
      const C = '#1F4E5F', L = '#E7F0F2';
      const side = `
<p style="font-size:24pt;font-weight:bold;color:#FFFFFF;line-height:1.1">Nombre<br>Apellido</p>
<p style="color:#BFE3EA;font-size:12pt">Diseñadora de producto</p>
<p style="margin-top:18px;color:#FFFFFF;font-weight:bold;letter-spacing:1px;border-bottom:1px solid #7FB3BF">CONTACTO</p>
<p style="color:#FFFFFF;font-size:10pt">744 000 0000<br>correo@ejemplo.com<br>Acapulco, Guerrero<br>linkedin.com/in/tu-nombre</p>
<p style="margin-top:18px;color:#FFFFFF;font-weight:bold;letter-spacing:1px;border-bottom:1px solid #7FB3BF">HABILIDADES</p>
<ul style="color:#FFFFFF;font-size:10pt"><li>Investigación con usuarios</li><li>Prototipos interactivos</li><li>Sistemas de diseño</li><li>Análisis de datos</li><li>Presentaciones ejecutivas</li></ul>
<p style="margin-top:18px;color:#FFFFFF;font-weight:bold;letter-spacing:1px;border-bottom:1px solid #7FB3BF">IDIOMAS</p>
<p style="color:#FFFFFF;font-size:10pt">Español (nativo)<br>Inglés (avanzado)</p>`;
      const main = `
${head('PERFIL', C)}
<p style="text-align:justify">Profesional con 6 años de experiencia creando productos digitales centrados en las personas. Me gusta convertir problemas complejos en soluciones simples, medir los resultados y trabajar de cerca con equipos de ingeniería y negocio.</p>
${head('EXPERIENCIA', C)}
<p style="margin-bottom:0"><b>Diseñadora de producto sénior</b> · Empresa Uno</p>
<p style="margin-top:0;color:#6B7A80;font-size:10pt">Enero 2023 – actual · Ciudad de México</p>
<ul><li>Rediseñé el proceso de pago y aumenté la conversión 18 %.</li><li>Formé y guié a un equipo de cuatro diseñadores.</li></ul>
<p style="margin-bottom:0"><b>Diseñadora de interfaces</b> · Empresa Dos</p>
<p style="margin-top:0;color:#6B7A80;font-size:10pt">2020 – 2022 · Guadalajara</p>
<ul><li>Creé el sistema de diseño usado en tres aplicaciones.</li><li>Reduje 30 % el tiempo de entrega de pantallas nuevas.</li></ul>
${head('EDUCACIÓN', C)}
<p style="margin-bottom:0"><b>Licenciatura en Diseño Gráfico</b></p>
<p style="margin-top:0;color:#6B7A80;font-size:10pt">Universidad, 2015 – 2019</p>
${head('CERTIFICACIONES', C)}
<p style="background:${L};padding:6px 8px">Diseño centrado en el usuario · Gestión ágil de proyectos</p>`;
      return lay(`<tr>${td(side, `background:${C};padding:18px 16px`)}${td(main, 'padding:8px 6px 8px 22px')}</tr>`, [34, 66]);
    },
  },
  {
    id: 'carta-presentacion', name: 'Carta de presentación',
    html: () => `
<p style="font-size:26pt;font-weight:bold;color:#2E4A7D;margin-bottom:0">Nombre Apellido</p>
<p style="color:#6B7280;margin-top:0;padding-bottom:6px;border-bottom:3px solid #C9A227">Contador público · 744 000 0000 · correo@ejemplo.com · Acapulco, Guerrero</p>
<p><br></p>
<p>${today()}</p>
<p><b>Lic. Nombre del reclutador</b><br>Recursos Humanos<br>Nombre de la empresa</p>
<p><br></p>
<p>Estimado(a) Lic. Apellido:</p>
<p style="text-align:justify">Le escribo para postularme a la vacante de <b>[puesto]</b> publicada en [medio]. Cuento con cinco años de experiencia en contabilidad corporativa, cierres mensuales y declaraciones fiscales, y me interesa sumar ese conocimiento a su equipo.</p>
<p style="text-align:justify">En mi puesto actual automaticé la conciliación bancaria, lo que redujo el cierre mensual de ocho a cinco días, y coordiné la auditoría externa sin observaciones relevantes. Me considero una persona ordenada, con buena comunicación y gusto por aprender.</p>
<p style="text-align:justify">Le agradeceré la oportunidad de una entrevista para platicar cómo puedo contribuir a los objetivos de su empresa. Adjunto mi currículum y quedo a sus órdenes.</p>
<p><br></p>
<p>Atentamente,</p>
<p><br></p>
<p style="color:#2E4A7D"><b>Nombre Apellido</b></p>`,
  },
  {
    id: 'factura', name: 'Factura', page: { mt: 1.8, mb: 1.8, ml: 2, mr: 2 },
    html: () => {
      const C = '#1F3864';
      return `
${lay(`<tr>${td(`<p style="font-size:20pt;font-weight:bold;color:${C};margin:0">Nombre de tu negocio</p><p style="color:#6B7280;font-size:10pt;margin:0">Calle y número, colonia · Ciudad, Estado, C.P.<br>RFC: XAXX010101000 · 744 000 0000 · ventas@tunegocio.mx</p>`)}${td(`<p style="font-size:26pt;font-weight:bold;color:#2E75B6;text-align:right;margin:0;letter-spacing:2px">FACTURA</p><p style="text-align:right;font-size:10pt;margin:0">Folio: <b>A-0001</b><br>Fecha: <span>${today()}</span><br>Vence: 30 días</p>`)}</tr>`, [60, 40])}
<p><br></p>
${lay(`<tr>${td(`<p style="color:#FFFFFF;font-weight:bold;margin:0">FACTURAR A</p>`, `background:${C}`)}${td(`<p style="color:#FFFFFF;font-weight:bold;margin:0">ENVIAR A</p>`, `background:${C}`)}</tr><tr>${td('<p style="margin:0">Nombre del cliente<br>Empresa del cliente<br>Dirección completa<br>RFC del cliente</p>', 'background:#EEF3FA')}${td('<p style="margin:0">Nombre de quien recibe<br>Dirección de entrega<br>Teléfono</p>', 'background:#EEF3FA')}</tr>`, [50, 50])}
<p><br></p>
${grid('grid4-azul', [['Cant.', 'Descripción', 'Precio unitario', 'Importe'], ['2', 'Servicio de diseño de logotipo', '$3,500.00', '$7,000.00'], ['1', 'Manual de identidad', '$4,200.00', '$4,200.00'], ['10', 'Horas de consultoría', '$650.00', '$6,500.00'], ['', '', '', '']], 'header,banded', [12, 48, 20, 20])}
${lay(`<tr>${td('')}${td('<p style="text-align:right;margin:0">Subtotal<br>IVA 16 %<br><b>Total</b></p>')}${td('<p style="text-align:right;margin:0">$17,700.00<br>$2,832.00<br><b>$20,532.00</b></p>', 'border-top:2px solid #2E75B6')}</tr>`, [60, 20, 20])}
<p><br></p>
<p style="color:${C};font-weight:bold;margin-bottom:2px">Forma de pago</p>
<p style="margin-top:0;font-size:10pt">Transferencia a la cuenta CLABE 000 000 0000000000 0 · Banco · A nombre de Tu negocio</p>
<p style="color:${C};font-weight:bold;margin-bottom:2px">Notas</p>
<p style="margin-top:0;font-size:10pt">Gracias por tu compra. Para cualquier aclaración escríbenos indicando el folio.</p>`;
    },
  },
  {
    id: 'memorandum', name: 'Memorándum',
    html: () => `
<p style="font-size:30pt;font-weight:bold;color:#7F1D1D;letter-spacing:3px;margin-bottom:6px">MEMORÁNDUM</p>
${lay(`<tr>${td('<b>PARA:</b>', 'width:18%')}${td('Nombre y cargo del destinatario')}</tr><tr>${td('<b>DE:</b>')}${td('Nombre y cargo del remitente')}</tr><tr>${td('<b>CC:</b>')}${td('Otras personas que deben enterarse')}</tr><tr>${td('<b>FECHA:</b>')}${td(today())}</tr><tr>${td('<b>ASUNTO:</b>')}${td('Cambio en el horario de atención a partir del lunes')}</tr>`, [18, 82])}
<p style="border-bottom:3px solid #7F1D1D;margin:6px 0 14px"></p>
<p style="text-align:justify">Por medio del presente se informa a todo el personal que, a partir del próximo lunes, el horario de atención al público será de 8:00 a 16:00 horas, de lunes a viernes.</p>
<p style="text-align:justify">El cambio responde a la nueva distribución de turnos acordada en la reunión de coordinación. Las guardias de fin de semana seguirán igual.</p>
<p><b>Acciones solicitadas</b></p>
<ol><li>Actualizar los letreros de cada área antes del viernes.</li><li>Avisar a los clientes con citas programadas fuera del nuevo horario.</li><li>Reportar cualquier duda a la coordinación administrativa.</li></ol>
<p>Gracias por su apoyo.</p>`,
  },
  {
    id: 'informe-portada', name: 'Informe con portada',
    html: () => `
<p><br></p><p><br></p><p><br></p>
<p style="background:#1F3864;color:#FFFFFF;font-size:12pt;letter-spacing:2px;padding:8px 14px;margin:0">INFORME ANUAL 2026</p>
<p style="background:#1F3864;color:#FFFFFF;font-size:34pt;font-weight:bold;padding:10px 14px 4px;margin:0;line-height:1.1">Resultados y metas de la organización</p>
<p style="background:#1F3864;color:#BDD7EE;font-size:14pt;padding:4px 14px 18px;margin:0">Dirección General · <span>${today()}</span></p>
<p style="border-bottom:6px solid #C9A227;margin:0 0 20px"></p>
<p><br></p><p><br></p><p><br></p><p><br></p><p><br></p>
<p style="color:#6B7280">Preparado por: Nombre Apellido<br>Área: Planeación y Evaluación<br>Versión 1.0</p>
${pb}
<h1>1. Resumen ejecutivo</h1>
<p style="text-align:justify">Durante 2026 la organización superó sus metas principales: los ingresos crecieron 14 %, la satisfacción de los clientes llegó a 92 % y se abrieron dos sucursales nuevas. Este informe resume los resultados, explica las causas y propone las prioridades del siguiente año.</p>
<p style="background:#EEF3FA;border-left:4px solid #2E75B6;padding:8px 12px;font-style:italic">«El crecimiento vino de clientes que regresan: siete de cada diez ventas fueron de personas que ya nos conocían.»</p>
<h1>2. Indicadores clave</h1>
${grid('grid4-azul', [['Indicador', '2025', '2026', 'Variación'], ['Ingresos (millones)', '$48.2', '$55.0', '+14 %'], ['Clientes activos', '3,120', '3,680', '+18 %'], ['Satisfacción', '88 %', '92 %', '+4 pts'], ['Sucursales', '5', '7', '+2']], 'header,banded,firstCol')}
<h1>3. Análisis</h1>
<h2>3.1 Lo que funcionó</h2>
<ul><li>El programa de lealtad aumentó las compras repetidas.</li><li>La capacitación redujo las quejas a la mitad.</li></ul>
<h2>3.2 Lo que hay que mejorar</h2>
<ul><li>Los tiempos de entrega en la región Sur.</li><li>El control de inventario en temporada alta.</li></ul>
<h1>4. Prioridades para 2027</h1>
<ol><li>Digitalizar el inventario en todas las sucursales.</li><li>Abrir un centro de distribución en la región Sur.</li><li>Lanzar la tienda en línea.</li></ol>`,
  },
  {
    id: 'acta', name: 'Acta de reunión',
    html: () => `
<p style="font-size:22pt;font-weight:bold;color:#375623;margin-bottom:0">Acta de reunión</p>
<p style="color:#6B7280;margin-top:0;border-bottom:2px solid #70AD47;padding-bottom:6px">Comité de seguimiento · Sesión ordinaria núm. 12</p>
${grid('list4-verde', [['Dato', 'Detalle'], ['Fecha', today()], ['Hora', '10:00 – 11:30 h'], ['Lugar', 'Sala de juntas, planta alta'], ['Moderó', 'Nombre Apellido'], ['Redactó', 'Nombre Apellido']], 'header,firstCol', [25, 75])}
<h2 style="color:#375623">Asistentes</h2>
<p>Nombre Apellido (Dirección) · Nombre Apellido (Finanzas) · Nombre Apellido (Operaciones) · Nombre Apellido (Recursos Humanos)</p>
<h2 style="color:#375623">Orden del día</h2>
<ol><li>Lectura y aprobación del acta anterior.</li><li>Avance del presupuesto trimestral.</li><li>Plan de mantenimiento de instalaciones.</li><li>Asuntos generales.</li></ol>
<h2 style="color:#375623">Desarrollo</h2>
<p style="text-align:justify">Se aprobó el acta anterior sin cambios. Finanzas presentó un avance de 72 % del presupuesto, dentro de lo planeado. Operaciones propuso adelantar el mantenimiento del área de almacén a la primera quincena del mes.</p>
<h2 style="color:#375623">Acuerdos</h2>
${grid('grid4-verde', [['Núm.', 'Acuerdo', 'Responsable', 'Fecha límite'], ['1', 'Enviar el informe de gastos actualizado', 'Finanzas', '15 de enero'], ['2', 'Cotizar el mantenimiento del almacén', 'Operaciones', '20 de enero'], ['3', 'Programar la capacitación de seguridad', 'Recursos Humanos', '31 de enero']], 'header,banded', [10, 48, 22, 20])}
<p><br></p>
<p>Próxima reunión: [fecha y hora]. Sin más asuntos que tratar, se cerró la sesión a las 11:30 h.</p>
<p><br></p>
${lay(`<tr>${td('<p style="text-align:center">______________________<br>Nombre Apellido<br>Moderó</p>')}${td('<p style="text-align:center">______________________<br>Nombre Apellido<br>Redactó</p>')}</tr>`, [50, 50])}`,
  },
  {
    id: 'propuesta', name: 'Propuesta comercial',
    html: () => `
<p style="color:#C55A11;font-weight:bold;letter-spacing:2px;margin-bottom:0">PROPUESTA COMERCIAL</p>
<p style="font-size:28pt;font-weight:bold;color:#262626;margin:0;line-height:1.15">Sitio web y tienda en línea para Nombre del cliente</p>
<p style="color:#6B7280;border-bottom:3px solid #ED7D31;padding-bottom:6px">Preparada por Tu empresa · <span>${today()}</span> · Vigencia: 30 días</p>
<h1 style="color:#C55A11">Entendemos tu necesidad</h1>
<p style="text-align:justify">Hoy la mayoría de tus ventas se hacen por teléfono y redes sociales, lo que hace difícil dar seguimiento a los pedidos y llegar a clientes nuevos. Proponemos una tienda en línea sencilla de administrar, con pagos seguros y envíos a todo el país.</p>
<h1 style="color:#C55A11">Qué incluye</h1>
${lay(`<tr>${td('<p style="font-weight:bold;color:#C55A11;margin:0">Diseño</p><p style="margin:0;font-size:10pt">Imagen a la medida de tu marca, adaptable a teléfono y computadora.</p>', 'background:#FBE5D6')}${td('<p style="font-weight:bold;color:#C55A11;margin:0">Tienda</p><p style="margin:0;font-size:10pt">Catálogo, carrito, pagos con tarjeta y transferencia.</p>', 'background:#FBE5D6')}${td('<p style="font-weight:bold;color:#C55A11;margin:0">Acompañamiento</p><p style="margin:0;font-size:10pt">Capacitación y tres meses de soporte incluidos.</p>', 'background:#FBE5D6')}</tr>`, [33, 34, 33], ';border-collapse:separate;border-spacing:6px')}
<h1 style="color:#C55A11">Inversión</h1>
${grid('grid4-naranja', [['Concepto', 'Tiempo', 'Precio'], ['Diseño y contenido', '2 semanas', '$18,000'], ['Desarrollo de la tienda', '4 semanas', '$42,000'], ['Capacitación y lanzamiento', '1 semana', '$6,000'], ['Total', '7 semanas', '$66,000']], 'header,banded,total', [50, 25, 25])}
<h1 style="color:#C55A11">Siguientes pasos</h1>
<ol><li>Aprobar esta propuesta y el calendario.</li><li>Anticipo de 50 % para iniciar.</li><li>Reunión de arranque la semana siguiente.</li></ol>
<p><br></p>
<p>Aceptado por: ______________________ &nbsp;&nbsp; <span>Fecha: ______________</span></p>`,
  },
  {
    id: 'oficio', name: 'Oficio institucional',
    html: () => `
${lay(`<tr>${td('<p style="font-weight:bold;margin:0">NOMBRE DE LA DEPENDENCIA</p><p style="margin:0;font-size:10pt">Unidad administrativa<br>Sección o departamento</p>', 'border-bottom:2px solid #6B1D2E')}${td('<p style="text-align:right;margin:0;font-size:10pt">Oficio núm.: <b>000/2026</b><br>Expediente: 0.0/00<br><b>Asunto:</b> Solicitud de información</p>', 'border-bottom:2px solid #6B1D2E')}</tr>`, [55, 45])}
<p style="text-align:right">Acapulco, Guerrero, a <span>${today()}</span></p>
<p><br></p>
<p><b>C. NOMBRE APELLIDO</b><br>CARGO DEL DESTINATARIO<br>DEPENDENCIA O UNIDAD<br>P R E S E N T E</p>
<p><br></p>
<p style="text-align:justify;text-indent:1.25cm">Por instrucciones superiores y con fundamento en [disposición aplicable], me permito solicitar a usted la información relativa a [tema], correspondiente al periodo [periodo], a fin de integrar el expediente respectivo.</p>
<p style="text-align:justify;text-indent:1.25cm">Mucho agradeceré que dicha información sea remitida a esta oficina a más tardar el día [fecha], por los conductos establecidos.</p>
<p style="text-align:justify;text-indent:1.25cm">Sin otro particular, aprovecho la ocasión para enviarle un cordial saludo.</p>
<p><br></p>
<p style="text-align:center"><b>A T E N T A M E N T E</b></p>
<p><br></p><p><br></p>
<p style="text-align:center">______________________________<br><b>GRADO O TÍTULO Y NOMBRE</b><br>CARGO</p>
<p style="font-size:9pt">C.c.p. Superior jerárquico. Para su superior conocimiento.<br>C.c.p. Archivo.</p>
<p style="font-size:8pt;color:#6B7280">INICIALES/iniciales</p>`,
  },
  {
    id: 'boletin', name: 'Boletín informativo',
    html: () => `
<p style="background:#2E9A8C;color:#FFFFFF;font-size:30pt;font-weight:bold;padding:12px 16px 2px;margin:0">El Boletín</p>
<p style="background:#2E9A8C;color:#D7F2EE;padding:0 16px 10px;margin:0">Noticias de nuestra comunidad · Número 8 · <span>${today()}</span></p>
<p><br></p>
${lay(`<tr>${td(`<h2 style="color:#1E6B61;margin-top:0">Inauguramos la nueva biblioteca</h2>
<p style="text-align:justify">Después de seis meses de trabajo, la biblioteca abre sus puertas con más de 2,000 libros, una sala de cómputo y un espacio para niños. Gracias a las familias que donaron libros y tiempo.</p>
<h2 style="color:#1E6B61">Calendario del mes</h2>
<ul><li><b>Día 5:</b> taller de lectura en voz alta.</li><li><b>Día 12:</b> jornada de limpieza del parque.</li><li><b>Día 20:</b> torneo de ajedrez.</li></ul>
<h2 style="color:#1E6B61">Reconocimiento</h2>
<p style="text-align:justify">Felicitamos al equipo de voluntarios del mercado por organizar la colecta de útiles escolares.</p>`)}${td(`<p style="font-weight:bold;color:#1E6B61;margin-top:0">EN ESTE NÚMERO</p>
<p style="font-size:10pt">Nueva biblioteca<br>Calendario<br>Reconocimiento<br>Avisos</p>
<p style="font-weight:bold;color:#1E6B61">DATO DEL MES</p>
<p style="font-size:22pt;font-weight:bold;color:#2E9A8C;margin:0">2,000</p>
<p style="font-size:10pt;margin-top:0">libros disponibles para préstamo</p>
<p style="font-weight:bold;color:#1E6B61">CONTACTO</p>
<p style="font-size:10pt">comite@ejemplo.mx<br>744 000 0000</p>`, 'background:#E6F4F2')}</tr>`, [68, 32])}`,
  },
  {
    id: 'agenda', name: 'Agenda de evento',
    html: () => `
<p style="text-align:center;color:#2F75B5;font-weight:bold;letter-spacing:3px;margin-bottom:0">FORO REGIONAL 2026</p>
<p style="text-align:center;font-size:28pt;font-weight:bold;margin:0">Innovación para el turismo</p>
<p style="text-align:center;color:#6B7280;border-bottom:2px solid #2F75B5;padding-bottom:8px"><span>${today()}</span> · Centro de Convenciones · Acapulco, Guerrero</p>
<p><br></p>
${grid('grid4-azulclaro', [['Hora', 'Actividad', 'Ponente', 'Sala'], ['9:00', 'Registro y café de bienvenida', '—', 'Vestíbulo'], ['9:30', 'Inauguración', 'Comité organizador', 'Principal'], ['10:00', 'Conferencia: el visitante digital', 'Nombre Apellido', 'Principal'], ['11:00', 'Panel: destinos sostenibles', 'Cuatro invitados', 'Principal'], ['12:30', 'Talleres simultáneos', 'Varios', 'Salas A y B'], ['14:00', 'Comida', '—', 'Terraza'], ['15:30', 'Casos de éxito locales', 'Empresarios de la región', 'Principal'], ['17:00', 'Conclusiones y clausura', 'Comité organizador', 'Principal']], 'header,banded,firstCol', [12, 46, 26, 16])}
<p><br></p>
<p style="background:#DDEBF7;border-left:4px solid #2F75B5;padding:8px 12px"><b>Informes:</b> foro@ejemplo.mx · 744 000 0000. Cupo limitado; registra tu asistencia antes del evento.</p>`,
  },
];

export const isPro = (id) => PRO_TEMPLATES.some((t) => t.id === id);
export const pageCm = (p) => ({ mt: p.mt * CM, mb: p.mb * CM, ml: p.ml * CM, mr: p.mr * CM });

// Vista previa real (el documento a escala) para la galería de «Nuevo»
export function proThumb(t) {
  return `<div style="position:absolute;inset:0;overflow:hidden;background:#fff;pointer-events:none"><div class="tprev-in" style="width:816px;padding:${(t.page?.mt ?? 2.5) * CM}px ${(t.page?.mr ?? 3) * CM}px 0 ${(t.page?.ml ?? 3) * CM}px;box-sizing:border-box;transform:scale(${150 / 816});transform-origin:0 0;font-family:Calibri,Carlito,'Inter',sans-serif;font-size:11pt;color:#1D2030;line-height:1.3">${t.html().split(pb)[0]}</div></div>`;
}
