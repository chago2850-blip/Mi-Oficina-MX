// Genera apps/impresiona/src/iconos-data.js con una selección de iconos de Lucide (ISC) con nombres en
// español para buscarlos. Uso: node scripts/make-iconos.mjs <carpeta de lucide-static>/icons
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const dir = process.argv[2];
if (!dir) { console.error('uso: node scripts/make-iconos.mjs <lucide-static>/icons'); process.exit(1); }
const CATS = {
  'Personas': 'user:persona,users:personas grupo equipo,user-round:usuario perfil,baby:bebé,contact:contacto,handshake:acuerdo saludo,person-standing:persona de pie,graduation-cap:graduación,heart-handshake:ayuda apoyo,accessibility:accesibilidad',
  'Negocios': 'briefcase:portafolio trabajo,building-2:empresa oficina,chart-line:gráfica línea,chart-column:gráfica columnas,chart-pie:gráfica circular,trending-up:crecimiento sube,trending-down:baja disminución,target:meta objetivo,dollar-sign:dinero peso,wallet:cartera,credit-card:tarjeta,piggy-bank:ahorro alcancía,receipt:recibo,shopping-cart:carrito compras,store:tienda,banknote:billete,calculator:calculadora,presentation:presentación,award:premio,trophy:trofeo,badge-check:verificado,rocket:cohete lanzamiento,lightbulb:idea foco,puzzle:rompecabezas,scale:balanza justicia,handshake:trato,file-chart-column:reporte',
  'Comunicación': 'mail:correo,phone:teléfono,message-circle:mensaje,message-square:chat,send:enviar,megaphone:anuncio,bell:aviso campana,at-sign:arroba,share-2:compartir,globe:mundo internet,wifi:wifi,video:video,mic:micrófono,camera:cámara,radio:radio,newspaper:noticias periódico',
  'Tecnología': 'laptop:laptop computadora,monitor:monitor,smartphone:celular,tablet:tableta,server:servidor,database:base de datos,cloud:nube,cpu:procesador,code:código,bot:robot,shield:seguridad escudo,lock:candado,key:llave,settings:configuración engrane,wrench:herramienta,hard-drive:disco,printer:impresora,usb:usb,battery-full:batería,plug:enchufe',
  'Educación': 'book:libro,book-open:libro abierto,library:biblioteca,notebook-pen:cuaderno,pencil:lápiz,ruler:regla,school:escuela,flask-conical:laboratorio,microscope:microscopio,atom:átomo ciencia,brain:cerebro,earth:tierra planeta,languages:idiomas,backpack:mochila,palette:arte pintura',
  'Salud': 'heart:corazón,heart-pulse:pulso,stethoscope:estetoscopio médico,pill:pastilla medicina,syringe:jeringa vacuna,hospital:hospital,activity:actividad,thermometer:termómetro,ambulance:ambulancia,cross:cruz,bandage:curita,dumbbell:ejercicio pesas',
  'Naturaleza': 'leaf:hoja,tree-pine:pino árbol,trees:bosque,flower:flor,sun:sol,moon:luna,cloud-rain:lluvia,snowflake:nieve,mountain:montaña,waves:olas mar,droplet:gota agua,flame:fuego,sprout:brote planta,recycle:reciclar,bug:insecto,fish:pez,bird:pájaro,dog:perro,cat:gato',
  'Lugares y transporte': 'car:auto coche,bus:autobús camión,truck:camión carga,plane:avión,ship:barco,bike:bicicleta,train-front:tren,map:mapa,map-pin:ubicación,navigation:navegación,compass:brújula,house:casa,building:edificio,landmark:gobierno monumento,hotel:hotel,anchor:ancla marina,flag:bandera',
  'Flechas': 'arrow-right:flecha derecha,arrow-left:flecha izquierda,arrow-up:flecha arriba,arrow-down:flecha abajo,arrow-up-right:flecha diagonal,move:mover,refresh-cw:actualizar,rotate-cw:girar,repeat:repetir ciclo,chevrons-right:avanzar,corner-down-right:esquina,undo-2:deshacer,redo-2:rehacer,maximize:ampliar,minimize:reducir,arrow-right-left:intercambio',
  'Símbolos': 'check:palomita,x:tache,plus:más,minus:menos,circle-check:correcto,circle-x:incorrecto,circle-alert:alerta,info:información,circle-question-mark:pregunta ayuda,star:estrella,bookmark:marcador,calendar:calendario,clock:reloj hora,timer:cronómetro,hourglass:reloj de arena,search:buscar lupa,filter:filtro,eye:ver ojo,thumbs-up:me gusta,thumbs-down:no me gusta,smile:feliz,frown:triste,zap:energía rayo,sparkles:brillo,gift:regalo,music:música,image:imagen,file-text:documento,folder:carpeta,clipboard-list:lista tareas,list-checks:pendientes,layers:capas,link:vínculo,paperclip:clip,download:descargar,upload:subir,trash-2:basura,quote:cita,hash:número',
  'Comida y fiestas': 'coffee:café,utensils:comida cubiertos,pizza:pizza,apple:manzana,cake:pastel,wine:vino copa,party-popper:fiesta,cookie:galleta,ice-cream-cone:helado,sandwich:torta,soup:sopa,beer:cerveza',
};
const out = {}; const missing = [];
for (const [cat, list] of Object.entries(CATS)) {
  out[cat] = [];
  for (const pair of list.split(',')) {
    const [name, es] = pair.split(':');
    const f = path.join(dir, `${name}.svg`);
    if (!fs.existsSync(f)) { missing.push(name); continue; }
    const svg = fs.readFileSync(f, 'utf8');
    const inner = svg.slice(svg.indexOf('>', svg.indexOf('<svg')) + 1, svg.lastIndexOf('</svg>')).replace(/\s*\n\s*/g, '').replace(/\s+\/>/g, '/>').trim();
    out[cat].push([name, es, inner]);
  }
}
const js = `// Iconos de Lucide (https://lucide.dev, licencia ISC) con nombres en español para buscarlos.\n// Copyright (c) Lucide Icons and Contributors. Licencia ISC completa en apps/impresiona/licencias/LUCIDE-LICENSE.txt\n// Archivo generado por scripts/make-iconos.mjs: no se edita a mano.\nexport const ICONS = ${JSON.stringify(out)};\n`;
fs.writeFileSync(path.join(root, 'apps', 'impresiona', 'src', 'iconos-data.js'), js);
console.log('iconos:', Object.values(out).reduce((a, l) => a + l.length, 0), 'faltan:', missing.join(' ') || 'ninguno');
