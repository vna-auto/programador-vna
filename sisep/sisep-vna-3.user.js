// ==UserScript==
// @name         SISEP VNA 3 · Carga desde el Excel
// @namespace    vna-auto.sisep
// @version      3.3.1
// @description  Completa el formulario VENTA NO AUTORIZADA con el Excel del conversor v3 y las fotos del chat. Basado en el script v2.0.6 de search00-sketch/urbetrack-carga. No envía salvo que se tilde ENVIAR.
// @match        https://sisep.seguridadciudad.gob.ar/v3.0/apps/formularios/*
// @require      https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js
// @grant        none
// @updateURL    https://raw.githubusercontent.com/vna-auto/programador-vna/main/sisep/sisep-vna-3.user.js
// @downloadURL  https://raw.githubusercontent.com/vna-auto/programador-vna/main/sisep/sisep-vna-3.user.js
// @run-at       document-idle
// ==/UserScript==

(function () {
'use strict';
// ---------- Lógica pura: chat de WhatsApp → filas del formulario (sin DOM ni red) ----------
// Estructura según la hoja MAPA de "DESARROLLO FORMULARIO SISEP.xlsx" (ítems 4, 5, 8, 15, 16 y 18).

// Operativo → subnivel → zona. Clave '' = el operativo no tiene subnivel.
// Patrulla y Patrulla 4 AM son hojas: no piden zona (la comuna la toma el sistema por geolocalización).
// "Otros" (Evento y Partido) abre en el formulario un campo de texto libre que el script todavía no completa.
const VNA_POLIGONOS = ['Avellaneda', 'Once', 'Retiro', 'Caminito', 'San Telmo', 'Corrientes Cultural',
  'Constitución', 'Liniers', 'Barrio Chino', 'Boulevard Cerviño', 'Parque Centenario',
  'Parque Patricios', 'Parque Los Andes', 'Mataderos', 'Florida', 'Plaza Francia', 'Plaza Serrano',
  'Parque 3 de Febrero', 'Parque Saavedra', 'Obelisco', 'Teatros', 'Parque Mujica', 'Plaza Arenales'];
// SISEP muestra las zonas sin el sufijo "Polígono". Si el Excel o el JSON lo traen, se quita.
const vnaZonaSISEP = (z) => String(z || '').replace(/\s*pol[ií]gono$/i, '').trim();

const VNA_MAPA = {
  'Venta ilegal': {
    'Polígono': VNA_POLIGONOS,
    'Patrulla': [],
    'Patrulla 4 AM': [],
  },
  'Evento masivo': {
    '': ['Argentinos Juniors Estadio', 'Boca Juniors Estadio', 'River Plate Estadio', 'Campo Argentino de Polo',
      'Ferro Estadio', 'Huracán Estadio', 'Luna Park', 'Movistar Arena', 'All Boys Estadio', 'Parque de la Ciudad',
      'Riestra Estadio', 'San Lorenzo Estadio', 'Teatro de Flores', 'Vélez Sarsfield Estadio', 'Parque Roca',
      'La Rural', 'Parque Sarmiento', 'Microcentro', 'Otros'],
  },
  'Partido de fútbol': {
    '': ['Argentinos Juniors Estadio', 'Boca Juniors Estadio', 'River Plate Estadio', 'Ferro Estadio',
      'Huracán Estadio', 'All Boys Estadio', 'Riestra Estadio', 'San Lorenzo Estadio', 'Vélez Sarsfield Estadio', 'Otros'],
  },
  'Fuera de operatoria': { '': [] },
};
const VNA_SUBNIVELES = ['Polígono', 'Patrulla', 'Patrulla 4 AM'];
const VNA_TIPOS = ['Secuestro', 'No secuestro'];
// En el Excel, como en Urbetrack: "Oficio / Disuasión" es un No secuestro con la acción Disuasión (vnaDesdeOficio).
const VNA_TIPOS_EXCEL = ['No secuestro', 'Oficio', 'Secuestro'];
const VNA_CLASIF_EXCEL = ['Relevamiento', 'Disuasión'];
const VNA_PUESTO_AMBULANTE = 'PUESTO DE VENTA AMBULANTE';
// Campo Turno del formulario (se completa igual en todas las filas del chat, salvo que se cambie en el Excel).
const VNA_TURNOS = ['Turno mañana', 'Turno tarde', 'Turno noche', 'Turno diurno SADOFE', 'Turno nocturno SADOFE', 'Patrulla 4 AM'];
const VNA_MAX_FOTOS = 30;

// Opciones de "¿Qué encontré?" del formulario de SISEP, en el orden de la pantalla.
const VNA_ENCONTRADO_LISTA = ['SIN INCIDENCIAS', 'MANTERO', 'PARRILLA', 'PUESTO SIN PERMISO', 'PUESTO CON PERMISO',
  'VENDEDOR AMBULANTE', 'ARTESANO', 'COMERCIO', 'COMIDA ARTESANAL', 'CARRO CARTONERO', 'FOOD TRUCK', VNA_PUESTO_AMBULANTE];
// Listas para los desplegables del Excel (ítems 4, 5 y 16 de la hoja MAPA).
const VNA_ZONAS = [...new Set(Object.values(VNA_MAPA).flatMap((g) => Object.values(g).flat()))];

const VNA_HORA = '\\d{1,2}:\\d{2}(?::\\d{2})?(?:\\s?[ap]\\.?\\s?m\\.?)?';
const VNA_RE_ANDROID = new RegExp('^(\\d{1,2}/\\d{1,2}/\\d{2,4}), (' + VNA_HORA + ') - (.*)$', 'i');
const VNA_RE_IOS = new RegExp('^\\[(\\d{1,2}/\\d{1,2}/\\d{2,4}), (' + VNA_HORA + ')\\] (.*)$', 'i');
const VNA_RE_INVISIBLES = /[‎‏‪-‮⁦-⁩﻿]/g;
const VNA_RE_ADJUNTO = /archivo adjunto|file attached|<adjunto:|<attached:/i;
const VNA_RE_ARCHIVO = /([^\s<>():]+\.[A-Za-z0-9]{2,5})/;
const VNA_RE_RUIDO = /^<?(multimedia omitido|media omitted|mensaje eliminado|se elimin[oó] este mensaje|this message was deleted)/i;
const VNA_RE_EDITADO = /\s*<Se editó este mensaje\.?>/i;
// Desde el 22/12/2026 SISEP pide el acta solo con números (hasta 8 dígitos). El chat puede traerla con o sin "AS".
const VNA_RE_ACTA = /\bAS\s?:?\s?(\d{5,})\b/i;
// "as 12345" → "12345"; "AS :00012345" → "00012345". Los ceros se respetan.
function cleanActaNumber(texto) {
  const x = String(texto == null ? '' : texto).toUpperCase().replace(/[\s:.\/]/g, '');
  return /^(AS)?\d+$/.test(x) ? x.replace(/^AS/, '') : x;
}
// Para comparar actas: sin "AS" ni ceros a la izquierda (conviven el formato viejo y el nuevo).
const vnaActaClave = (a) => cleanActaNumber(a).replace(/^0+/, '');
const VNA_RE_ACTA_SUELTA = /\bacta\s+(?:de\s+)?secuestro:?\s*(\d{5,})\b/i;
const VNA_RE_ARTICULOS = /Art[ií]culos?:\s*(\d+)/i;
const VNA_RE_BULTOS = /Bultos?:\s*(\d+)/i;
const VNA_RE_DIRECCION = /\d|^(av\.?|avenida|calle)\s/i;
// Frases de conversación que a veces quedan como dirección.
const VNA_RE_CONVERSACION = /\b(asistiendo|pasan|fiscaliz\w*|se constata|personal policial|oficiales?|junto al personal)\b/i;
// Subclasificación de la tabla → casilla de "¿Qué encontré?".
const VNA_ENCONTRADO = {
  'SIN INCIDENCIAS': 'SIN INCIDENCIAS', 'Relevamiento sin incidencia': 'SIN INCIDENCIAS',
  'MANTERO': 'Mantero', 'PARRILLA': 'Parrilla', 'PUESTO SIN PERMISO': 'Puesto sin permiso',
  'PUESTO CON PERMISO': 'Puesto con permiso', 'VENDEDOR AMBULANTE': 'Vendedor ambulante', 'ARTESANO': 'Artesano',
  'COMERCIO': 'Comercio', 'COMIDA ARTESANAL': 'Comida artesanal', 'CARRO CARTONERO': 'Carro cartonero',
  'FOOD TRUCK': 'Food truck',
  // Nombre de Urbetrack: SISEP no tiene esa opción.
  [VNA_PUESTO_AMBULANTE]: 'Puesto sin permiso',
};
const VNA_RE_SIN_INCIDENCIAS = /(sin|libre de) incidencias?/i;
const VNA_RE_EXPLICATIVO = /secuest|dep[oó]sito|descarg/i;
// "Dirección (observación) texto extra" → [dirección, observación, texto extra]
const VNA_RE_PARENTESIS = /^(.*?)\s*\(([^)]*)\)\s*(.*)$/;
const VNA_EXT_IMAGEN = ['.jpg', '.jpeg', '.png', '.webp', '.heic', '.gif'];

function vnaFechaHora(fecha, hora, dmy) {
  let [d, m, y] = fecha.split('/').map(Number);
  if (!dmy) { const t = d; d = m; m = t; }
  if (y < 100) y += 2000;
  // iPhone separa la hora del "p. m." con un espacio especial (U+202F): hay que quitar cualquier espacio.
  const h = hora.trim().toLowerCase().replace(/\./g, '').replace(/\s+/g, '');
  const mt = h.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?(am|pm)?/);
  let hh = Number(mt[1]);
  const mi = Number(mt[2]);
  const ss = Number(mt[3] || 0);
  if (mt[4] === 'pm' && hh < 12) hh += 12;
  if (mt[4] === 'am' && hh === 12) hh = 0;
  return new Date(y, m - 1, d, hh, mi, ss);
}

// Devuelve mensajes de usuario. Las líneas sin encabezado se pegan al mensaje anterior.
function vnaLeerMensajes(texto, dmy = true) {
  const mensajes = [];
  let ultimo = null;
  for (const crudo of texto.replace(/^﻿/, '').split(/\r?\n/)) {
    const linea = crudo.replace(VNA_RE_INVISIBLES, '').replace(/\s+$/, '');
    const m = linea.match(VNA_RE_ANDROID) || linea.match(VNA_RE_IOS);
    if (m) {
      const dt = vnaFechaHora(m[1], m[2], dmy);
      const autor = m[3].match(/^([^:]+?): ([\s\S]*)$/);
      if (autor) {
        ultimo = { dt, remitente: autor[1].trim(), texto: autor[2] };
        mensajes.push(ultimo);
      } else {
        ultimo = null; // mensaje de sistema
      }
    } else if (ultimo) {
      ultimo.texto += '\n' + linea;
    }
  }
  return mensajes;
}

// [nombreArchivo | null, pieDeFoto]
// iPhone escribe el pie en la misma línea, antes del adjunto: "Rivadavia 11600 <adjunto: 0001-PHOTO.jpg>".
function vnaSepararAdjunto(texto) {
  const lineas = texto.split('\n');
  if (!VNA_RE_ADJUNTO.test(lineas[0])) return [null, texto.trim()];
  const enlace = lineas[0].match(/<(?:adjunto|attached):\s*([^\s>]+)[^>]*>?/i);
  const archivo = enlace ? enlace[1] : (lineas[0].match(VNA_RE_ARCHIVO) || [])[1];
  if (!archivo) return [null, texto.trim()];
  const enLinea = lineas[0]
    .replace(enlace ? enlace[0] : archivo, ' ')
    .replace(/archivo adjunto|file attached/gi, ' ')
    .replace(/[<>()]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return [archivo, [enLinea, ...lineas.slice(1)].filter(Boolean).join('\n').trim()];
}

const vnaLimpiarLinea = (s) => s.replace(/\*/g, '').trim();

// Dirección dentro de un mensaje sin encabezado: "Punto crítico Lugar - Av. X al 1234 - sin incidencias",
// "… Dirección: Av. X 1234 - …", "Acción operativa - Av. X al 2700 - …". Devuelve la dirección normalizada o ''.
function vnaDireccionDeTexto(linea) {
  let candidato = '';
  const dir = linea.match(/direcci[oó]n:\s*(.+)$/i);
  if (dir) {
    candidato = dir[1];
  } else {
    candidato = linea.split(/\s+[-–]\s+/).slice(1)
      .find((p) => /\d|^(av\.?|avenida|calle)\s/i.test(p)) || '';
  }
  if (!candidato) {
    // Sin guiones ni "Dirección:": la dirección es lo último que empieza con Av/Avenida/Calle.
    const re = /\b(av\.?|avenida|calle)\s/gi;
    let ultimo = -1;
    for (let m = re.exec(linea); m; m = re.exec(linea)) ultimo = m.index;
    if (ultimo >= 0) candidato = linea.slice(ultimo);
  }
  if (!candidato) {
    // Sin Av/Calle: el tramo con número, después del último "en" o del último punto ("Dr. Ramón Carrillo. Sanche de Bustamante 2529").
    const tramo = linea.split(/\s+[-–]\s+/).find((p) => /\d/.test(p)) || '';
    // El punto de una abreviatura ("Gral. Paz", "Dr. Ramos") no separa frases.
    candidato = tramo.split(/\s+en\s+/i).pop().split(/(?<!\b(?:gral|dr|dra|pte|tte|cnel|ing|prof|av|avda|sgto|cap|sta|san))\.\s+/i).pop().trim();
  }
  candidato = candidato.split(/\s*[-–]\s*/)[0].replace(/[.;]+$/, '').trim();
  if (!/\d/.test(candidato)) return '';
  return candidato
    .replace(/\s+al\s+(\d+)/i, ' $1') // "Av. Santa Fe al 4200" → "Av. Santa Fe 4200"
    .replace(/^(av|avda|avenida)(\.|\s)\s*/i, 'Av. '); // "Av.Las Heras" y "Avenida X" → "Av. X"
}

// Comentario que sigue a la dirección: "Suarez 122. Sin incidencias." o "Suarez 122 sin incidencias" → "Suarez 122".
// "sin …" corta todo lo que sigue. "bien", "ok" o "normal" solo si están al final: dentro de una frase no son comentario.
const VNA_RE_COMENTARIO_SIN = /(?:[.,;]\s*|\s+)sin\s+(?:incidencias?|novedades?|inconvenientes?|personas?|mercader[ií]as?|secuestros?|cambios?|movimientos?)\b.*$/i;
const VNA_RE_COMENTARIO_FINAL = /(?:[.,;]\s*|\s+)(?:todo\s+(?:bien|ok|normal|tranquilo)|normal|tranquilo|ok|bien)\.?\s*$/i;
// "Las heras 1800 esquina callao" → "Las heras 1800": con altura, el cruce sobra. Sin altura no se toca: es el cruce.
const VNA_RE_CRUCE = /(?<=\d)(?:[.,;]\s*|\s+)(?:esquina|esq)\b\.?.*$/i;
// Número de reclamo / expediente ("S01234567/26"): no es una dirección.
const VNA_RE_RECLAMO = /\b[A-Z]{1,3}\d{6,}\s*\/\s*\d{2,4}\b/gi;
// "Reclamo", "Reclamo.", "Reclamo Nº" al empezar un renglón: dice que es un reclamo, no es parte de la dirección.
const VNA_RE_RENGLON_RECLAMO = /^[\s*_•-]*(?:por\s+|atenci[oó]n\s+(?:de\s+)?)?reclamos?\b(?:\s+n(?:ro|[º°])?\.?(?=[\s:\d]))?[\s*_.:,;–-]*/i;
const vnaDiceReclamo = (texto) => String(texto || '').split('\n').some((l) => VNA_RE_RENGLON_RECLAMO.test(l));
// Números de reclamo del mensaje: "S01234567/26" o "Reclamo 1234567" (con 6 cifras o más no es una altura).
function vnaNumerosReclamo(texto) {
  const con = (texto.match(VNA_RE_RECLAMO) || []).map((x) => x.replace(/\s+/g, ''));
  const solo = con.length ? [] : texto.split('\n').filter((l) => VNA_RE_RENGLON_RECLAMO.test(l))
    .map((l) => (l.replace(VNA_RE_RENGLON_RECLAMO, '').match(/^\d{6,}(?:\/\d{2,4})?\b/) || [])[0]).filter(Boolean);
  return [...new Set(con.concat(solo))];
}
// ¿La fila se carga como reclamo? Los Excel anteriores no traen la columna: vale el número o lo que dice el mensaje.
const vnaEsReclamo = (f) => (f.esReclamo ? /^s[ií]$/i.test(f.esReclamo) : !!f.reclamo || vnaDiceReclamo(f.texto));

// "Av Saenz 774 Estacion Saenz belgrano sur" → "Av Saenz 774": solo calle y altura.
// Un número seguido de otro número ("Calle 10 3500") o de " de " ("25 de Mayo 500") es parte del nombre de la calle.
function vnaSoloDireccion(d) {
  const re = /\s(\d{1,6})(?=$|[\s,.;)])/g;
  for (let m = re.exec(d); m; m = re.exec(d)) {
    const fin = m.index + m[0].length;
    const resto = d.slice(fin);
    if (/^\s+de\s/i.test(resto) || /^\s+\d/.test(resto)) continue;
    return { direccion: d.slice(0, fin).trim(), resto: resto.replace(/^[\s,.;:()\-–]+/, '').trim() };
  }
  return { direccion: d, resto: '' };
}

const vnaQuitarComentario = (s) => s.replace(VNA_RE_COMENTARIO_SIN, '').replace(VNA_RE_COMENTARIO_FINAL, '')
  .replace(VNA_RE_CRUCE, '').replace(/[.,;]+$/, '').trim();

// ---------- Cruces de calles ----------
// SISEP solo entiende "Humboldt y Murillo". Se aceptan "esq.", "esquina", "&", "/", "con", "e Yrigoyen", "esquina de X y Z".
// Calles que llevan un número en el nombre: "25 de Mayo", "9 de Julio".
const VNA_RE_CALLE_CON_NUMERO = /\b\d{1,2}\s+de\s+(?:enero|febrero|marzo|abril|mayo|junio|julio|agosto|sep?tiembre|octubre|noviembre|diciembre)\b|\b33\s+orientales\b/gi;
const VNA_RE_UNION = /\s+(?:y|esquina|esq\.?|con|c\/|x)\s+|\s+e\s+(?=h?[iy])|\s*[&\/+]\s*/i;
// Palabras de conversación o de lo que se encontró: "Sinclair" o "Buenos" no lo son.
const VNA_RE_NO_ES_CALLE = /\b(sin|se|secuest\w*|operativo|personal|todo|ok|polic[ií]a|gracias|buen|buenas|manter\w*|parrillas?|puestos?|vendedor\w*|artesan\w*|comercios?|carros?|carritos?|cartoner\w*|food|ropa|frutas?|verduras?|comidas?|bebidas?|medias|juguetes|disua\w*|desaloj\w*|retira\w*|acta)\b/i;

// "Rivadavia entre Jujuy y Misiones", sin altura: es una cuadra, no una esquina.
const vnaEsCuadra = (s) => /\S\s+(?:entre|e\/)\s*\S+.*\s(?:y|e)\s+\S/i.test(s) && !/\d/.test(String(s).replace(VNA_RE_CALLE_CON_NUMERO, ''));

// Texto → "Calle A y Calle B", o '' si no es un cruce.
function vnaInterseccion(linea) {
  const t = String(linea || '').trim()
    .replace(/^(?:en\s+)?(?:la\s+)?(?:esquina|esq\.?|intersecci[oó]n|cruce)\s+(?:de\s+)?(?:las\s+calles\s+)?/i, '')
    .replace(/[.,;]+$/, '').trim();
  if (!t || vnaEsCuadra(t) || /\b(entre|e\/)/i.test(t)) return '';
  if (/[\d,;()]/.test(t.replace(VNA_RE_CALLE_CON_NUMERO, 'x'))) return '';
  if (VNA_RE_NO_ES_CALLE.test(t)) return '';
  const partes = t.split(VNA_RE_UNION).map((x) => x.trim());
  if (partes.length < 2 || partes.some((x) => x.length < 3 || x.split(/\s+/).length > 5)) return '';
  // Más de dos partes: solo si es una calle que lleva "y" en el nombre ("Treinta y Tres Orientales y México").
  if (partes.length > 2 && !/(treinta\s+y\s+tres|ortega\s+y\s+gasset|ram[oó]n\s+y\s+cajal)/i.test(t)) return '';
  return partes.join(' y ');
}

// ---------- General Paz ----------
// SISEP la tiene como "Colectora Av Gral Paz" y solo la encuentra con "colectora paz 10600": ni "general" ni el lado dan resultados.
const VNA_LADOS = '(?:lado\\s+)?(este|oeste|norte|sur|provincia|capital)';
const VNA_RE_GRAL_PAZ = new RegExp('(?:\\b(colectora)\\s+(?:' + VNA_LADOS + '\\s+)?(?:de\\s+(?:la\\s+)?)?)?' +
  '(?:\\b(?:av|avda|avenida|autopista|au|acceso)\\b\\.?\\s*)?\\b(?:general|gral|grl)\\b\\.?\\s*paz\\b(?:\\s+(colectora)\\b)?(?:\\s+' + VNA_LADOS + '\\b)?', 'i');
// "colectora oeste general paz 10600" → "Colectora Paz 10600". En un cruce, solo si dice colectora (la avenida también está).
function vnaBuscarGralPaz(direccion) {
  const m = direccion.match(VNA_RE_GRAL_PAZ);
  if (!m) return direccion;
  const resto = direccion.slice(m.index + m[0].length);
  return m[1] || m[3] || /^\s*(?:al\s+)?\d/i.test(resto) ? 'Colectora Paz' + resto : direccion;
}
// El lado no entra en la dirección de SISEP: va a Observaciones para que no se pierda.
function vnaLadoColectora(texto) {
  const m = String(texto || '').match(VNA_RE_GRAL_PAZ);
  const suelto = m && String(texto).match(new RegExp('\\bcolectora\\s+' + VNA_LADOS + '\\b', 'i'));
  const lado = m && ((m[1] && m[2]) || (m[3] && m[4]) || (suelto && suelto[1]));
  return lado ? 'Colectora ' + lado.toLowerCase() : '';
}
function vnaSumarLado(observacion, texto) {
  const lado = vnaLadoColectora(texto);
  return !lado || observacion.toLowerCase().includes(lado.toLowerCase()) ? observacion : [observacion, lado].filter(Boolean).join(' · ');
}

// Zona por defecto de un chat de eventos: el estadio que figura en el encabezado del chat ("*MOVISTAR ARENA 05/11/2026*").
function vnaZonaDeEncabezado(textoChat, operativo) {
  return vnaZonaDeTexto(String(textoChat || '').split(/\r?\n/).slice(0, 3).join('\n'), operativo);
}

// Zona de eventos y partidos: el nombre del estadio o cancha que aparece en el texto del reporte.
const VNA_ALIAS_ZONA = {
  'Argentinos Juniors Estadio': ['argentinos'], 'Boca Juniors Estadio': ['boca'], 'River Plate Estadio': ['river'],
  'Campo Argentino de Polo': ['campo argentino', 'polo'], 'Ferro Estadio': ['ferro'], 'Huracán Estadio': ['huracan'],
  'Luna Park': ['luna park'], 'Movistar Arena': ['movistar'], 'All Boys Estadio': ['all boys'],
  'Parque de la Ciudad': ['parque de la ciudad'], 'Riestra Estadio': ['riestra'], 'San Lorenzo Estadio': ['san lorenzo'],
  'Teatro de Flores': ['teatro de flores'], 'Vélez Sarsfield Estadio': ['velez'], 'Parque Roca': ['parque roca'],
  'La Rural': ['la rural'], 'Parque Sarmiento': ['parque sarmiento'], 'Microcentro': ['microcentro'],
};
const vnaSinAcentos = (s) => s.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
function vnaZonaDeTexto(texto, operativo) {
  const zonas = (VNA_MAPA[operativo] || {})[''] || [];
  const t = vnaSinAcentos(texto);
  for (const z of zonas) {
    if (z === 'Otros') continue;
    const claves = VNA_ALIAS_ZONA[z] || [vnaSinAcentos(z.replace(/ Estadio$/, ''))];
    if (claves.some((c) => t.includes(c))) return z;
  }
  return '';
}

// Líneas que no son dirección: acta ("As 12345"), comentario ("Sin incidencias") y números sueltos ("1234567").
const vnaEsActa = (l) => /^as\s*:?\s*\d+/i.test(l) || VNA_RE_ACTA.test(l) || VNA_RE_ACTA_SUELTA.test(l);
const vnaEsComentario = (l) => /^(sin incidencias?|sin novedades?|todo bien|ok|normal)\.?$/i.test(l.trim());

// Dirección de un encabezado sin dirección en la misma línea (bloque = hasta 4 líneas siguientes):
// 1) la primera línea con letras y números que no sea acta ni comentario ("Barrio chino" sin números se saltea);
// 2) si no hay ninguna, la línea sin números que va justo antes de un comentario ("Constitución / Centro de trasbordo / Sin incidencias").
function vnaDireccionDeEncabezado(bloque) {
  // Un cruce antes de la primera línea con números es la dirección ("Bacacay y Argerich / 2 manteros").
  for (const l of bloque) {
    const x = vnaEsActa(l) ? '' : vnaInterseccion(vnaQuitarComentario(l));
    if (x) return x;
    if (/[a-záéíóúñ]/i.test(l) && /\d/.test(l) && !vnaEsActa(l)) break;
  }
  const conLetrasYNumeros = bloque.find((l) => /[a-záéíóúñ]/i.test(l) && /\d/.test(l) && !vnaEsActa(l) && !vnaEsComentario(l));
  if (conLetrasYNumeros) return conLetrasYNumeros;
  const c = bloque.findIndex((l) => vnaEsComentario(l));
  if (c > 0 && !/\d/.test(bloque[c - 1]) && !vnaEsActa(bloque[c - 1])) return bloque[c - 1];
  return '';
}

// true si después de la dirección no hay ningún comentario (o solo "sin incidencias").
// Se mira solo lo que viene después de la línea de la dirección: lo anterior son lugares o el encabezado.
function vnaSinComentario(texto, direccion) {
  const lineas = texto.split('\n').map((l) => l.trim()).filter(Boolean);
  const resto = lineas.length && /^(secuestro|relevamiento)\b/i.test(lineas[0]) ? lineas.slice(1) : lineas;
  const nd = vnaNormalizarTexto(direccion);
  const idx = nd ? resto.findIndex((l) => {
    const nl = vnaNormalizarTexto(l);
    return nl && (nl === nd || nl.includes(nd));
  }) : -1;
  const despues = (idx >= 0 ? resto.slice(idx + 1) : resto)
    .map((l) => l.replace(VNA_RE_RENGLON_RECLAMO, '').replace(VNA_RE_RECLAMO, '').trim())
    .filter((l) => l && !vnaEsActa(l) && !/^[\d\s]+$/.test(l));
  return despues.every((l) => VNA_RE_SIN_INCIDENCIAS.test(l) || vnaEsComentario(l));
}

// Comentario pegado a la altura: "Ramos Mejía 1430, estación belgrano" o "Av. X 2700 junto al turno tarde"
// → solo la calle y la altura. Sin números no se toca (las intersecciones quedan igual).
const VNA_RE_COMA_COMENTARIO = /^(.*?\d+)\s*[,;]\s+\S.*$/;
const VNA_RE_JUNTO_A = /^(.*?\d+)\s+(?:junto|frente|enfrente|al\s+lado|cerca|a\s+la\s+altura|entre)\b.*$/i;
function vnaCortarComentarioDireccion(s) {
  return s.replace(VNA_RE_COMA_COMENTARIO, '$1').replace(VNA_RE_JUNTO_A, '$1').trim();
}

function vnaClasificar(texto, conFotos) {
  const datos = { tipo: '', clasif: '', direccion: '', observacion: '', acta: '', articulos: '', bultos: '' };
  const limpioConReclamo = texto.replace(VNA_RE_EDITADO, '').trim();
  const reclamos = limpioConReclamo.match(VNA_RE_RECLAMO) || [];
  const limpio = limpioConReclamo.replace(VNA_RE_RECLAMO, ' ').replace(/[ \t]+/g, ' ').trim();
  const sinReclamo = (l) => (VNA_RE_RENGLON_RECLAMO.test(l)
    ? l.replace(VNA_RE_RENGLON_RECLAMO, '').replace(/^\d{6,}(?:\/\d{2,4})?\b[\s.,;-]*/, '') : l);
  const lineas = limpio.split('\n').map((l) => vnaLimpiarLinea(sinReclamo(l))).filter(Boolean);
  if (reclamos.length) datos.observacion = 'Reclamo ' + [...new Set(reclamos.map((r) => r.replace(/\s+/g, '')))].join(' ');
  if (lineas.length) {
    // El encabezado es la primera línea que empieza con la palabra (sin importar mayúsculas).
    const primera = lineas[0];
    let resto = null;
    if (/^secuestro\b/i.test(primera)) {
      datos.tipo = 'Secuestro';
      resto = primera.replace(/^secuestro\b/i, '').trim();
    } else if (/^relevamiento\b/i.test(primera)) {
      datos.tipo = 'No secuestro';
      datos.clasif = 'Relevamiento';
      resto = primera.replace(/^relevamiento\b/i, '').trim();
    }
    if (resto !== null) {
      if (resto && vnaInterseccion(vnaQuitarComentario(resto))) datos.direccion = vnaInterseccion(vnaQuitarComentario(resto));
      else if (resto && /\d/.test(resto)) datos.direccion = resto;
      else if (resto) datos.direccion = ''; // encabezado sin altura ni cruce: no es una dirección
      else datos.direccion = vnaDireccionDeEncabezado(lineas.slice(1, 5));
    }
  }
  // Con acta de secuestro, o con una línea que dice solo "Secuestro", es un secuestro esté donde esté en el mensaje.
  if (!datos.tipo && (lineas.some((l) => /^secuestro$/i.test(l)) || VNA_RE_ACTA.test(limpio) || VNA_RE_ACTA_SUELTA.test(limpio))) {
    datos.tipo = 'Secuestro';
  }
  if (!datos.tipo && conFotos && VNA_RE_SIN_INCIDENCIAS.test(limpio)) {
    // Foto de control de un punto con "Sin incidencias": es un relevamiento.
    datos.tipo = 'No secuestro';
    datos.clasif = 'Relevamiento';
  }
  if (!datos.direccion) {
    // Sin encabezado: la dirección va después de "Dirección:" o después del lugar, separada por guiones.
    for (const linea of lineas) {
      // Una línea con el número de acta ("As 64527") no es la dirección.
      if (VNA_RE_ACTA.test(linea) || VNA_RE_ACTA_SUELTA.test(linea)) continue;
      const d = vnaDireccionDeTexto(linea);
      if (d) { datos.direccion = d; break; }
    }
  }
  if (!datos.direccion) {
    // Pie de foto que parece dirección (tiene altura o empieza con Av/Calle).
    for (const linea of lineas) {
      // Una línea con el número de acta nunca es la dirección ("AS12345").
      if (VNA_RE_ACTA.test(linea) || VNA_RE_ACTA_SUELTA.test(linea)) continue;
      if (linea.length <= 80 && VNA_RE_DIRECCION.test(linea) && !VNA_RE_EXPLICATIVO.test(linea)) {
        datos.direccion = linea;
        break;
      }
    }
  }
  if (!datos.direccion) {
    // Sin número: una intersección ("Humboldt y murillo") también es dirección.
    for (const linea of lineas) {
      const x = vnaInterseccion(vnaQuitarComentario(linea));
      if (x) { datos.direccion = x; break; }
    }
  }
  datos.direccion = vnaCortarComentarioDireccion(vnaQuitarComentario(datos.direccion));
  // "Av. Warnes 2175 (estación paternal)": lo de paréntesis es observación.
  const p = datos.direccion.match(VNA_RE_PARENTESIS);
  if (p) {
    datos.direccion = p[1].trim();
    datos.observacion = [datos.observacion, p[2].trim(), p[3].trim()].filter(Boolean).join(' ');
  }
  // Solo calle y altura: lo que sigue ("Estacion Saenz belgrano sur") pasa a la observación.
  const solo = vnaSoloDireccion(datos.direccion);
  datos.direccion = solo.direccion;
  if (solo.resto) datos.observacion = [datos.observacion, solo.resto].filter(Boolean).join(' · ');
  const a = limpio.match(VNA_RE_ACTA) || limpio.match(VNA_RE_ACTA_SUELTA);
  if (a) datos.acta = a[1];
  const ar = limpio.match(VNA_RE_ARTICULOS);
  if (ar) datos.articulos = ar[1];
  const b = limpio.match(VNA_RE_BULTOS);
  if (b) datos.bultos = b[1];
  return datos;
}

// Ráfagas: las fotos de Android ("IMG-20260825-WA0041.jpg") con numeración consecutiva se mandaron juntas y
// el texto (la dirección) puede estar en cualquiera de ellas: la primera, la del medio o la última.
// Devuelve Map mensaje -> texto de su ráfaga (solo si la ráfaga tiene un único texto distinto).
function vnaTextosDeRafaga(mensajes) {
  const porRem = new Map();
  for (const msg of mensajes) {
    const [archivo, pie] = vnaSepararAdjunto(msg.texto);
    const m = archivo && archivo.match(/-WA(\d+)\.[A-Za-z0-9]+$/i);
    if (!m) continue;
    if (!porRem.has(msg.remitente)) porRem.set(msg.remitente, []);
    porRem.get(msg.remitente).push({ msg, n: Number(m[1]), pie: pie.replace(VNA_RE_EDITADO, '').trim() });
  }
  const mapa = new Map();
  const cerrar = (grupo) => {
    const textos = [...new Set(grupo.map((x) => vnaNormalizarTexto(x.pie)).filter(Boolean))];
    if (textos.length !== 1) return; // sin texto (se une al reporte anterior) o con varios (se respeta cada uno)
    const texto = grupo.find((x) => x.pie).pie;
    grupo.forEach((x) => mapa.set(x.msg, texto));
  };
  for (const lista of porRem.values()) {
    const orden = [...lista].sort((a, b) => a.n - b.n);
    let grupo = [];
    orden.forEach((x, i) => {
      if (i && x.n - orden[i - 1].n > 1) { cerrar(grupo); grupo = []; }
      grupo.push(x);
    });
    cerrar(grupo);
  }
  return mapa;
}

// Agrupa mensajes en reportes: las fotos del mismo remitente dentro de la ventana van al reporte abierto.
function vnaAgrupar(mensajes, ventanaMin) {
  const reportes = [];
  const abiertos = new Map(); // remitente -> { rep, dt }
  const ventana = ventanaMin * 60 * 1000;
  const textoRafaga = vnaTextosDeRafaga(mensajes);
  const nuevo = (dt, remitente, texto) => {
    const rep = { id: reportes.length + 1, dt, remitente, texto, fotos: [], videos: [] };
    reportes.push(rep);
    return rep;
  };
  for (const msg of mensajes) {
    const [archivo, pie] = vnaSepararAdjunto(msg.texto);
    const rem = msg.remitente;
    const dt = msg.dt;
    if (archivo === null) {
      if (VNA_RE_RUIDO.test(pie)) continue;
      const texto = pie.replace(VNA_RE_EDITADO, '').trim();
      const ab = abiertos.get(rem);
      // Un mensaje que solo trae el acta ("Acta secuestro 0012345…") va al reporte abierto de la misma persona.
      // Rótulos de fotos ("Durante", "Después") siguen al reporte abierto. Una intersección sin números no es un rótulo.
      const esSoloRotulo = /^(durante|despu[eé]s|antes|previo|posterior|luego)\.?$/i.test(texto);
      if ((VNA_RE_ACTA.test(texto) || VNA_RE_ACTA_SUELTA.test(texto) || esSoloRotulo) && ab && dt - ab.dt <= ventana) {
        ab.rep.texto += '\n' + texto;
        continue;
      }
      const rep = nuevo(dt, rem, texto);
      abiertos.set(rem, { rep, dt });
      continue;
    }
    const ab = abiertos.get(rem);
    const textoFoto = pie.replace(VNA_RE_EDITADO, '').trim() || textoRafaga.get(msg) || '';
    // Otra foto del mismo remitente con el mismo texto (o sin texto) dentro de la ventana: es el mismo reporte.
    const mismoReporte = !!ab && dt - ab.dt <= ventana &&
      (!textoFoto || vnaNormalizarTexto(textoFoto) === vnaNormalizarTexto(ab.rep.texto));
    const rep = mismoReporte ? ab.rep : nuevo(dt, rem, textoFoto);
    abiertos.set(rem, { rep, dt });
    const ext = archivo.slice(archivo.lastIndexOf('.')).toLowerCase();
    if (VNA_EXT_IMAGEN.includes(ext)) rep.fotos.push(archivo);
    else rep.videos.push(archivo);
  }
  return vnaExpandirActas(reportes);
}

// Todas las actas del texto, en orden y sin repetir: "AS12345", "AS0067890"…
function vnaActas(texto) {
  const encontradas = [];
  for (const m of texto.matchAll(new RegExp(VNA_RE_ACTA.source, 'gi'))) encontradas.push([m.index, m[1]]);
  for (const m of texto.matchAll(new RegExp(VNA_RE_ACTA_SUELTA.source, 'gi'))) encontradas.push([m.index, m[1]]);
  const orden = encontradas.sort((a, b) => a[0] - b[0]).map((x) => x[1]);
  return [...new Set(orden)];
}

// Un reporte con varias actas se separa: una fila por acta, con las mismas fotos.
function vnaExpandirActas(reportes) {
  const salida = [];
  for (const rep of reportes) {
    const actas = vnaActas(rep.texto);
    if (actas.length < 2) { salida.push(rep); continue; }
    for (const acta of actas) salida.push(Object.assign({}, rep, { acta }));
  }
  salida.forEach((r, i) => { r.id = i + 1; });
  return salida;
}

// Feriados (dd/mm/aaaa separados por coma) → Set de 'aaaa-mm-dd'.
function vnaFeriados(texto) {
  const p = (n) => String(n).padStart(2, '0');
  return new Set(Array.from(String(texto || '').matchAll(/(\d{1,2})\/(\d{1,2})\/(\d{4})/g)).map((m) => `${m[3]}-${p(m[2])}-${p(m[1])}`));
}

// Turno según el día y la hora del mensaje. Semana: mañana 07-13, tarde 13-19, noche 19-07.
// SADOFE: sábado, domingo y feriado. Diurno 07-19. Nocturno: su noche, la de la víspera desde las 19
// y la madrugada siguiente hasta las 7 (misma regla que el conversor de Urbetrack).
function vnaTurnoPorHora(dt, subnivel, feriados) {
  if (subnivel === 'Patrulla 4 AM') return 'Patrulla 4 AM';
  const h = dt.getHours();
  const sadofe = (mas) => {
    const x = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate() + mas);
    return x.getDay() === 0 || x.getDay() === 6 || !!(feriados && feriados.has(vnaFechaISO(x)));
  };
  if (sadofe(0) && h >= 7 && h < 19) return 'Turno diurno SADOFE';
  if (h < 7) return sadofe(-1) || sadofe(0) ? 'Turno nocturno SADOFE' : 'Turno noche';
  if (h >= 19) return sadofe(0) || sadofe(1) ? 'Turno nocturno SADOFE' : 'Turno noche';
  return h < 13 ? 'Turno mañana' : 'Turno tarde';
}

// Texto para comparar: sin mayúsculas, tildes, puntuación ni espacios repetidos.
const vnaNormalizarTexto = (s) => String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '')
  .replace(/[^a-z0-9]+/g, ' ').trim();

// ---------- Formulario del 22/12/2026: campos nuevos ----------
// [clave de la fila, columna del Excel]
const VNA_CAMPOS_V3 = [['inspector', 'Inspector'], ['esReclamo', '¿Es reclamo?'], ['reclamo', 'Nº de reclamo o expediente'], ['policia', 'Policía'],
  ['conexion', 'Conexión food truck'], ['infractor', 'Infractor identificado'], ['accion', 'Acción'],
  ['accionDetalle', 'Detalle de la acción'], ['secuestroTipo', 'Tipo de secuestro'], ['precintos', 'Precintos'],
  ['speech', 'Speech del secuestro'], ['comprobacion', 'Nº de acta de comprobación'], ['speechComp', 'Speech de la comprobación'],
  ['intimacion', 'Nº de acta de intimación'], ['paso', '¿Pasó algo más?']];
const VNA_POLICIA = ['NINGUNO', 'DIR', 'DOUC', 'BARRIAL', 'COMUNAL'];
const VNA_CONEXION = ['Clandestina', 'Toma a tierra', 'No posee'];
const VNA_INFRACTOR = ['NO (NN)', 'SI'];
const VNA_ACCIONES = ['Disuasión', 'Desalojo', 'Derivé a', 'Control sin acción', 'No se pudo actuar', 'Labrar acta'];
const VNA_DERIVE = ['Ferias', 'Higiene', 'Ordenamiento', 'GOIEP', 'Tránsito', 'Logística', 'Otros'];
const VNA_NO_ACTUO = ['Falta apoyo policial', 'Terceros entorpecen el procedimiento'];
const VNA_SECUESTRO_TIPO = ['SI, con otros elementos', 'SI, solo alimentos y bebidas'];
const VNA_SPEECH = ['Se comprueba persona ofreciendo en la vía pública la venta de (artículo).',
  'Se comprueba ocupación indebida del espacio público de (artículo) sin permiso otorgado por el GCABA.'];
// Rubro del precinto → categoría y campo donde se elige.
const VNA_PRECINTO_RUBROS = {
  'No comestibles': ['Bazar', 'Bijouterie', 'Blanquería', 'Carro cartonero', 'Electrónica', 'Estructuras', 'Indumentaria',
    'Materiales de construcción', 'Perfumería', 'Parrillas/Elementos'],
  'Alimentos y bebidas': ['Bebidas', 'Bebida alcohólica', 'Alimentos'],
};
// "1234567 | Bazar | vasos | 20; 1234568" → [{ numero, categoria, rubro, articulo, cantidad }]
function vnaPrecintos(s) {
  return vnaLista(s).map((x) => {
    const [numero = '', rubro = '', articulo = '', cantidad = ''] = x.split('|').map((y) => y.trim());
    const categoria = Object.keys(VNA_PRECINTO_RUBROS).find((c) => VNA_PRECINTO_RUBROS[c].some((r) => vnaNormalizarTexto(r) === vnaNormalizarTexto(rubro))) || '';
    const oficial = categoria ? VNA_PRECINTO_RUBROS[categoria].find((r) => vnaNormalizarTexto(r) === vnaNormalizarTexto(rubro)) : rubro;
    return { numero: numero.replace(/^G/i, ''), categoria, rubro: oficial, articulo, cantidad };
  });
}
const VNA_PASO = ['Agresión', 'Terceros entorpecen', 'Consulta fiscalía', 'SAME', 'Otro'];
// "MANTERO; PARRILLA" → ['MANTERO', 'PARRILLA']
const vnaLista = (s) => String(s || '').split(';').map((x) => x.trim()).filter(Boolean);

// Qué se encontró, según el texto. Lo negado ("sin manteros", "no se observan puestos") no cuenta.
const VNA_RE_NEGADO = /\b(?:sin(?!\s+(?:permiso|autorizaci[oó]n|habilitaci[oó]n))|no\s+(?:hay|hab[ií]a|se\s+\S+)|libre\s+de|ausencia\s+de)\b[^.,;\n]*/gi;
function vnaRubros(texto, direccion) {
  let t = String(texto || '');
  if (direccion) t = t.split(direccion).join(' ');
  const sinInc = VNA_RE_SIN_INCIDENCIAS.test(t);
  t = t.replace(/(sin|libre de) incidencias?/gi, ' ');
  const negado = (t.match(VNA_RE_NEGADO) || []).some((x) => /manter|parrilla|puesto|vendedor|artesan|comercio|cartoner|food/i.test(x));
  t = t.replace(VNA_RE_NEGADO, ' ');
  const rubros = [];
  const avisos = [];
  const si = (re, r) => { if (re.test(t)) rubros.push(r); };
  si(/manter/i, 'MANTERO');
  si(/parrilla/i, 'PARRILLA');
  si(/puestos?\s+sin\s+(?:permiso|autorizaci[oó]n|habilitaci[oó]n)/i, 'PUESTO SIN PERMISO');
  si(/puestos?\s+con\s+permiso/i, 'PUESTO CON PERMISO');
  const RE_AMBULANTE = /\b(?:puestos?\s+(?:de\s+)?)?(?:venta|puestos?)\s+ambulantes?\b/gi;
  if (!rubros.some((r) => /^PUESTO/.test(r))) si(new RegExp(RE_AMBULANTE.source, 'i'), VNA_PUESTO_AMBULANTE);
  t = t.replace(RE_AMBULANTE, ' ');
  if (/\bpuestos?\b(?!\s+(?:sin|con)\s+(?:permiso|autorizaci|habilitaci))/i.test(t) && !rubros.some((r) => /^PUESTO/.test(r))) {
    rubros.push('PUESTO SIN PERMISO');
    avisos.push('dice "puesto" sin aclarar el permiso');
  }
  si(/vendedor/i, 'VENDEDOR AMBULANTE');
  si(/artesan[oa]s?\b/i, 'ARTESANO');
  si(/\bcomercios?\b/i, 'COMERCIO');
  si(/comidas?\s+artesanal/i, 'COMIDA ARTESANAL');
  si(/cartoner/i, 'CARRO CARTONERO');
  si(/food\s?truck/i, 'FOOD TRUCK');
  if (/\bcarr(?:o|ito)s?\b(?!\s+cartoner)/i.test(t)) avisos.push('nombra un carro: ver si es cartonero');
  return { rubros, sinInc, negado, avisos };
}

// Acción según el texto. Con más de una posible queda vacía: el formulario admite una sola.
function vnaAccionDeTexto(t) {
  const halladas = [];
  // En los chats se escribe de muchas formas: disuasión, disuación, disuacion, disuadió, dissuasión.
  if (/\bdis+u+a/i.test(t)) halladas.push('Disuasión');
  if (/desaloj/i.test(t)) halladas.push('Desalojo');
  if (/\bderiv(?:ado|ada|[oóeé]|a)\b/i.test(t)) halladas.push('Derivé a');
  if (/no\s+se\s+pudo\s+(?:actuar|intervenir|proceder)/i.test(t)) halladas.push('No se pudo actuar');
  return halladas;
}

function vnaPoliciaDeTexto(t) {
  const r = [];
  if (/\bDIR\b/.test(t)) r.push('DIR');
  if (/\bDOUC\b/i.test(t)) r.push('DOUC');
  if (/polic[ií]a\s+barrial|brigada\s+barrial/i.test(t)) r.push('BARRIAL');
  if (/polic[ií]a\s+comunal|comisar[ií]a\s+comunal/i.test(t)) r.push('COMUNAL');
  return r.join('; ');
}

// ¿La fila lleva infractor y acción? (todo menos SIN INCIDENCIAS)
const vnaLlevaInfractor = (f) => f.tipo === 'Secuestro' ||
  (vnaLista(f.subclasif).length > 0 && !vnaLista(f.subclasif).some((r) => VNA_ENCONTRADO[r] === 'SIN INCIDENCIAS'));

// Fila como la escribe Urbetrack (Oficio / Disuasión / rubro) → campos de SISEP (No secuestro + acción Disuasión).
function vnaDesdeOficio(f) {
  const n = vnaNormalizarTexto;
  const oficio = n(f.tipo) === 'oficio';
  const disuasion = n(f.clasif) === 'disuasion';
  if (oficio) f.tipo = 'No secuestro';
  if (disuasion && f.tipo === 'No secuestro') {
    if (f.accion && f.accion !== 'Disuasión') f.contradice = `La clasificación dice Disuasión y la acción dice "${f.accion}": dejá una sola`;
    f.accion = f.accion || 'Disuasión';
    f.clasif = 'Relevamiento';
  } else if (oficio && !f.accion) f.contradice = 'Dice Oficio pero no Disuasión: elegí Disuasión en la clasificación';
  // Excel anteriores: "Reclamo. Córdoba 1710" → "Córdoba 1710".
  f.direccion = f.direccion.replace(VNA_RE_RENGLON_RECLAMO, '') || f.direccion;
  f.observacion = vnaSumarLado(f.observacion || '', `${f.direccion}\n${f.texto || ''}`);
  // De verde a roja: lo que solo va con un rubro no se carga.
  if (vnaLista(f.subclasif).join() === 'SIN INCIDENCIAS') f.conexion = '';
  return f;
}

// Excel ya convertido con la acción vacía: se vuelve a buscar en el texto del mensaje.
function vnaCompletarAccion(f) {
  if (f.accion || f.tipo !== 'No secuestro' || !vnaLlevaInfractor(f)) return f;
  const halladas = vnaAccionDeTexto(f.texto || '');
  if (halladas.length === 1 && ['Disuasión', 'Desalojo'].includes(halladas[0])) f.accion = halladas[0];
  return f;
}

// Reglas de filas. opciones: { feriados: Set, inspector: bool, infractor: '' | 'NO (NN)', accion: '' | 'Disuasión' }
function vnaPrepararFila(rep, operativo, subnivel, opciones = {}) {
  const tieneFotos = rep.fotos.length > 0;
  const texto = rep.texto || '';
  const d = vnaClasificar(texto, tieneFotos);
  if (rep.acta) d.acta = rep.acta; // reporte con varias actas: esta fila es una de ellas
  const avisos = [];
  if (!d.tipo && tieneFotos && d.direccion) d.tipo = 'No secuestro';
  const incluir = !!d.direccion && tieneFotos;
  let motivo = '';
  if (!incluir) {
    motivo = !texto && tieneFotos ? 'foto sin texto'
      : !tieneFotos && rep.videos.length ? 'solo tiene video: la foto es obligatoria'
      : !tieneFotos && d.direccion ? 'sin foto (obligatoria)'
      : !tieneFotos ? 'mensaje sin foto ni dirección' : 'sin dirección reconocida';
  }

  // El texto para clasificar va sin la dirección, para no leer rubros en el nombre de una calle.
  const { rubros, sinInc, negado, avisos: dudas } = vnaRubros(texto, d.direccion);
  avisos.push(...dudas);
  let subclasif = rubros.join('; ');
  if (d.tipo === 'No secuestro') {
    if (rubros.length && sinInc) {
      subclasif = ''; // la fila no se carga hasta que se elija
      avisos.push(`dice "sin incidencias" y también ${rubros.join(', ').toLowerCase()}: elegí qué se encontró`);
    } else if (!rubros.length && !dudas.length && incluir && (sinInc || vnaSinComentario(texto, d.direccion))) {
      subclasif = 'SIN INCIDENCIAS';
    } else if (!rubros.length && !dudas.length && incluir && negado) {
      subclasif = 'SIN INCIDENCIAS';
      avisos.push('no dice "sin incidencias", pero aclara que no había puestos ni vendedores');
    }
  }

  const esSecuestro = d.tipo === 'Secuestro';
  const conRubro = esSecuestro || (d.tipo === 'No secuestro' && subclasif && subclasif !== 'SIN INCIDENCIAS');
  const halladas = vnaAccionDeTexto(texto);
  let accion = '';
  if (esSecuestro || (/\b(?:comprobaci[oó]n|intimaci[oó]n)\b[^\n]{0,20}\d{3,}/i.test(texto) && subclasif !== 'SIN INCIDENCIAS')) accion = 'Labrar acta';
  else if (d.tipo === 'No secuestro' && subclasif !== 'SIN INCIDENCIAS') {
    if (halladas.length === 1) accion = halladas[0];
    if (!halladas.length && subclasif) accion = opciones.accion || '';
    if (halladas.length > 1) avisos.push(`nombra varias acciones (${halladas.join(', ')}) y el formulario admite una`);
  } else if (halladas.length) {
    avisos.push(`nombra una acción (${halladas.join(', ')}) pero quedó sin incidencias`);
  }
  let accionDetalle = '';
  if (accion === 'Derivé a') {
    accionDetalle = VNA_DERIVE.find((x) => x !== 'Otros' && vnaNormalizarTexto(texto).includes(vnaNormalizarTexto(x))) || '';
  }
  if (accion === 'No se pudo actuar' && /apoyo\s+policial/i.test(texto)) accionDetalle = VNA_NO_ACTUO[0];

  const conexion = !rubros.includes('FOOD TRUCK') ? '' : /clandestin/i.test(texto) ? 'Clandestina'
    : /toma\s+a\s+tierra/i.test(texto) ? 'Toma a tierra' : /no\s+posee\s+conexi|sin\s+conexi/i.test(texto) ? 'No posee' : '';
  const reclamos = vnaNumerosReclamo(texto);
  if (reclamos.length > 1) avisos.push('trae varios números de reclamo: quedó el primero');
  const prec = (texto.match(/precintos?\s*(?:n[º°ro.]*)?\s*:?\s*((?:G?\d{4,}[\s,;yY\/-]*)+)/i) || [])[1] || '';
  const paso = [];
  if (/agresi[oó]n|agredi/i.test(texto)) paso.push('Agresión');
  if (/entorpec/i.test(texto)) paso.push('Terceros entorpecen');
  if (/fiscal[ií]a/i.test(texto)) paso.push('Consulta fiscalía');
  if (/\bSAME\b/.test(texto)) paso.push('SAME');
  const comprobacion = (texto.match(/comprobaci[oó]n[^\d\n]{0,20}(\d{9})\b/i) || [])[1] || '';
  const intimacion = (texto.match(/intimaci[oó]n[^\d\n]{0,20}(\d{3,})\b/i) || [])[1] || '';
  if (/comprobaci[oó]n/i.test(texto) && !comprobacion) avisos.push('nombra una comprobación pero no hay un número de 9 dígitos');
  if (comprobacion || intimacion) avisos.push('trae acta de comprobación o intimación: SISEP exige identificar al infractor');

  // Observaciones: lo del paréntesis, lo que sobra de la dirección y artículos/bultos.
  const obs = [d.observacion.replace(/^Reclamo [^ ]+(?: [A-Z]{1,3}\d{6,}\/\d+)*\s*(?:·\s*)?/, '')];
  if (d.articulos) obs.push('Artículos: ' + d.articulos);
  if (d.bultos) obs.push('Bultos: ' + d.bultos);

  // El remitente vale como inspector solo si es un nombre (no un teléfono).
  const nombre = String(rep.remitente || '').replace(/^~\s*/, '').trim();
  const inspector = opciones.inspector && /[a-záéíóúñ]{2}/i.test(nombre) && !/\d{5,}/.test(nombre) ? nombre : '';
  const esEvento = operativo === 'Evento masivo' || operativo === 'Partido de fútbol';
  return {
    id: rep.id, incluir, motivo, avisos: avisos.join(' · '), fecha: rep.dt,
    direccion: d.direccion,
    observacion: vnaSumarLado(obs.map((x) => x.trim()).filter(Boolean).join(' · '), texto),
    operativo,
    subnivel: operativo === 'Venta ilegal' ? subnivel : '',
    turno: vnaTurnoPorHora(rep.dt, subnivel, opciones.feriados),
    zona: esEvento ? vnaZonaDeTexto(texto, operativo) : '', // solo para control: el formulario ya no la pide
    tipo: d.tipo, clasif: d.tipo === 'No secuestro' ? 'Relevamiento' : '', subclasif,
    acta: d.acta, articulos: d.articulos, bultos: d.bultos,
    inspector, reclamo: reclamos[0] || '', esReclamo: reclamos.length || vnaDiceReclamo(texto) ? 'SI' : 'NO', policia: vnaPoliciaDeTexto(texto), conexion,
    infractor: conRubro ? (opciones.infractor || '') : '',
    accion, accionDetalle, secuestroTipo: '', speech: '', comprobacion, speechComp: '', intimacion, precintos: (prec.match(/\d{4,}/g) || []).join('; '), paso: paso.join('; '),
    fotos: rep.fotos, videos: rep.videos, remitente: rep.remitente, texto,
  };
}

function vnaFechaISO(dt) {
  const p = (n) => String(n).padStart(2, '0');
  return `${dt.getFullYear()}-${p(dt.getMonth() + 1)}-${p(dt.getDate())}`;
}

function vnaHoraHHMM(dt) {
  return `${String(dt.getHours()).padStart(2, '0')}:${String(dt.getMinutes()).padStart(2, '0')}`;
}

const VNA_FALTA_RECLAMO = 'Es un reclamo: falta el Nº de reclamo o expediente';
const VNA_FALTA_INFRACTOR = 'Falta decir si el infractor se identificó: SI o NO (NN)';

// Valida una fila antes de tocar el formulario. nombresFotos: Set de nombres en minúsculas cargados.
function vnaValidarFila(f, nombresFotos) {
  const errores = [];
  const enLista = (v, lista, que) => { if (v && !lista.includes(v)) errores.push(`${que}: "${v}" no es una opción de SISEP`); };
  if (f.contradice) errores.push(f.contradice);
  if (vnaEsReclamo(f) && !f.reclamo) errores.push(VNA_FALTA_RECLAMO);
  if (!VNA_MAPA[f.operativo]) errores.push(`Operativo inválido: "${f.operativo}"`);
  if (f.operativo === 'Venta ilegal' && !VNA_SUBNIVELES.includes(f.subnivel)) errores.push('Falta el subnivel: Polígono o Patrulla');
  if (!f.turno) errores.push('Falta el turno');
  enLista(f.turno, VNA_TURNOS, 'Turno');
  if (f.fecha > new Date()) errores.push('La fecha es futura');
  if (!VNA_TIPOS.includes(f.tipo)) errores.push(`Tipo de procedimiento inválido: "${f.tipo}"`);
  if (f.clasif && !['Relevamiento', 'Evento'].includes(f.clasif)) errores.push(`Clasificación "${f.clasif}": ahora va en la columna Acción`);

  const rubros = vnaLista(f.subclasif);
  if (f.tipo === 'No secuestro' && !rubros.length) errores.push('Falta qué se encontró');
  rubros.forEach((r) => { if (!VNA_ENCONTRADO[r]) errores.push(`"${r}" no es una opción de "¿Qué encontré?"`); });
  const sinInc = rubros.some((r) => VNA_ENCONTRADO[r] === 'SIN INCIDENCIAS');
  if (sinInc && rubros.length > 1) errores.push('SIN INCIDENCIAS no puede ir junto con otro rubro');
  if (sinInc && (f.accion || f.infractor || f.tipo !== 'No secuestro')) errores.push('Con SIN INCIDENCIAS no van infractor, acción ni acta');
  if (rubros.includes('FOOD TRUCK') && !f.conexion) errores.push('Food truck: falta el tipo de conexión');
  enLista(f.conexion, VNA_CONEXION, 'Conexión');
  enLista(f.infractor, VNA_INFRACTOR, 'Infractor identificado');
  if (!sinInc && !f.infractor) errores.push(VNA_FALTA_INFRACTOR);
  enLista(f.accion, VNA_ACCIONES, 'Acción');
  if (f.accion === 'Derivé a') { if (f.accionDetalle) enLista(f.accionDetalle, VNA_DERIVE, 'Derivé a'); else errores.push('Falta a quién se derivó'); }
  if (f.accion === 'No se pudo actuar') { if (f.accionDetalle) enLista(f.accionDetalle, VNA_NO_ACTUO, 'Motivo'); else errores.push('Falta el motivo de "No se pudo actuar"'); }
  if (f.accion === 'Control sin acción' && !f.accionDetalle) errores.push('Falta el Nº de expediente del permiso');
  vnaLista(f.policia).forEach((x) => enLista(x, VNA_POLICIA, 'Policía'));
  if (vnaLista(f.policia).includes('NINGUNO') && vnaLista(f.policia).length > 1) errores.push('Policía: NINGUNO no puede ir con otro');
  vnaLista(f.paso).forEach((x) => enLista(x, VNA_PASO, '¿Pasó algo más?'));

  if (f.tipo === 'Secuestro') {
    if (!f.acta) errores.push('Falta el Nº de acta de secuestro');
    else if (!/^\d{1,8}$/.test(f.acta)) errores.push(`Acta "${f.acta}": SISEP pide solo números, hasta 8 dígitos`);
    if (f.accion !== 'Labrar acta') errores.push('Un secuestro lleva la acción "Labrar acta"');
    if (!f.secuestroTipo) errores.push('Falta el tipo de secuestro: con otros elementos o solo alimentos y bebidas');
    enLista(f.secuestroTipo, VNA_SECUESTRO_TIPO, 'Tipo de secuestro');
    vnaPrecintos(f.precintos).forEach((x) => {
      if (!/^\d+$/.test(x.numero)) errores.push(`Precinto "${x.numero}": van solo números`);
      if (x.rubro && !x.categoria) errores.push(`Precinto ${x.numero}: el rubro "${x.rubro}" no es una opción de SISEP`);
      if (x.cantidad && !/^\d+$/.test(x.cantidad)) errores.push(`Precinto ${x.numero}: la cantidad va en números`);
    });
    enLista(f.speech, VNA_SPEECH, 'Speech');
  } else if (f.acta) errores.push('Tiene acta de secuestro pero el tipo no es Secuestro');

  if (f.comprobacion || f.intimacion) {
    if (f.comprobacion && !/^\d{9}$/.test(f.comprobacion)) errores.push(`Comprobación "${f.comprobacion}": son 9 dígitos, solo números`);
    if (f.intimacion && !/^\d+$/.test(f.intimacion)) errores.push('Intimación: van solo números');
    if (f.accion !== 'Labrar acta') errores.push('Comprobación e intimación llevan la acción "Labrar acta"');
    if (f.infractor !== 'SI') errores.push('Comprobación e intimación piden el infractor identificado (SI)');
    enLista(f.speechComp, VNA_SPEECH, 'Speech de la comprobación');
  }

  // Lo que no parece una dirección se revisa a mano antes de cargar.
  if (!f.direccion) errores.push('Falta la dirección');
  else {
    if (/^(oficial|of\b|lp\b|legajo|poc\b)/i.test(f.direccion)) errores.push('Parece un dato del operativo, no una dirección: revisar');
    if (VNA_RE_CONVERSACION.test(f.direccion)) errores.push('Parece texto de conversación, no una dirección: revisar');
    if (/\s0\s*$/.test(f.direccion)) errores.push('Altura 0: revisar la dirección');
    if (vnaEsCuadra(f.direccion)) errores.push('Dice entre qué calles pero no la altura: poné la altura o una esquina');
    else if (!/\d/.test(f.direccion) && !vnaInterseccion(f.direccion)) errores.push('Dirección sin altura ni cruce: revisar');
  }
  if (!f.fotos.length) errores.push('Falta la foto (obligatoria)');
  if (f.fotos.length > VNA_MAX_FOTOS) errores.push(`Más de ${VNA_MAX_FOTOS} fotos (${f.fotos.length})`);
  if (nombresFotos) {
    const faltan = f.fotos.filter((n) => !nombresFotos.has(n.toLowerCase()));
    if (faltan.length) errores.push(`Fotos no cargadas en el panel: ${faltan.join(', ')}`);
  }
  return errores;
}

// ---------- Contrato JSON entre la página de conversión y el script de SISEP ----------
// Versión "vna-filas-v3": campos del formulario del 22/12/2026.

const VNA_SCHEMA = 'vna-filas-v3';
const VNA_SCHEMAS_ACEPTADOS = ['vna-filas-v3'];

function vnaFechaLocalISO(dt) {
  const p = (n) => String(n).padStart(2, '0');
  return `${dt.getFullYear()}-${p(dt.getMonth() + 1)}-${p(dt.getDate())}T${p(dt.getHours())}:${p(dt.getMinutes())}:00`;
}

// todas: filas de vnaPrepararFila (con zona y tipo ya resueltos en la página)
function vnaFilasAJson(todas, meta) {
  return {
    schema: VNA_SCHEMA,
    generado: new Date().toISOString(),
    chat: meta.chat || '',
    filas: todas.map((f) => ({
      id: f.id,
      incluir: !!f.incluir,
      fecha: vnaFechaLocalISO(f.fecha),
      direccion: f.direccion,
      observacion: f.observacion,
      operativo: f.operativo,
      subnivel: f.subnivel,
      turno: f.turno || '',
      zona: f.zona,
      tipo: f.tipo,
      clasif: f.clasif,
      subclasif: f.subclasif || '',
      acta: f.acta,
      articulos: f.articulos,
      bultos: f.bultos,
      fotos: f.fotos,
      videos: f.videos,
      remitente: f.remitente,
      texto: f.texto,
      ...Object.fromEntries(VNA_CAMPOS_V3.map(([k]) => [k, f[k] || ''])),
    })),
  };
}

// Devuelve las filas a cargar (incluir = true) con fecha como Date, listas para vnaCargarFila.
function vnaFilasDesdeJson(obj) {
  if (!obj || !VNA_SCHEMAS_ACEPTADOS.includes(obj.schema) || !Array.isArray(obj.filas)) {
    throw new Error('El archivo no es del conversor v3: volvé a convertir el chat con conversor-sisep-v3.html');
  }
  return obj.filas
    .filter((f) => f.incluir)
    .map((f) => Object.assign({}, f, { subclasif: f.subclasif || '', zona: vnaZonaSISEP(f.zona), fecha: new Date(f.fecha) }));
}

// ---------- Registro de errores (para seguimiento en una hoja de Drive) ----------
// Solo datos del reporte, nunca el texto del chat ni el nombre de quien lo envió (el repo es público).
function vnaPayloadError(fila, mensaje, version) {
  const f = fila || {};
  const msg = String(mensaje || '');
  // Etapa: dónde falló, para filtrar la planilla.
  const etapa = /prueba de conexi/i.test(msg) ? 'Prueba'
    : /direcci[oó]n|sugerencia|calle/i.test(msg) ? 'Dirección'
    : /foto|galer/i.test(msg) ? 'Fotos'
    : /corrida se detuvo|no se abri[oó] el formulario/i.test(msg) ? 'Corrida'
    : 'Formulario';
  return {
    version: version || '',
    registrado: new Date().toISOString(),
    id: f.id != null ? String(f.id) : '',
    fechaReporte: Object.prototype.toString.call(f.fecha) === '[object Date]' ? vnaFechaISO(f.fecha) + ' ' + vnaHoraHHMM(f.fecha) : '',
    turno: f.turno || '',
    operativo: f.operativo || '',
    zona: f.zona || '',
    encontrado: f.subclasif || '',
    direccion: f.direccion || '',
    etapa,
    error: msg.slice(0, 300),
  };
}

// ---------- Duplicados de acta ----------

// Línea de CSV separada por ";" con comillas (formato de la grilla de SISEP).
function vnaParsearLineaCsv(linea) {
  const out = [];
  let cur = '';
  let comillas = false;
  for (let i = 0; i < linea.length; i++) {
    const c = linea[i];
    if (comillas) {
      if (c === '"' && linea[i + 1] === '"') { cur += '"'; i++; }
      else if (c === '"') comillas = false;
      else cur += c;
    } else if (c === '"') comillas = true;
    else if (c === ';') { out.push(cur); cur = ''; }
    else cur += c;
  }
  out.push(cur);
  return out;
}

// Actas ya cargadas en SISEP, según la grilla de formularios exportada (CSV).
function vnaActasDeGrillaSISEP(csvTexto) {
  const lineas = String(csvTexto || '').replace(/^﻿/, '').split(/\r?\n/).filter(Boolean);
  if (!lineas.length) return new Set();
  const cabecera = vnaParsearLineaCsv(lineas[0]);
  const col = cabecera.findIndex((c) => /n.{0,2} de acta de secuestro/i.test(c));
  if (col < 0) throw new Error('La grilla no tiene la columna "Nº de acta de secuestro"');
  const actas = new Set();
  for (const linea of lineas.slice(1)) {
    const acta = vnaActaClave(vnaParsearLineaCsv(linea)[col]);
    if (acta) actas.add(acta);
  }
  return actas;
}

// Marca como no cargables las filas con acta repetida: ya en SISEP, o repetida dentro del chat.
// Solo se mira la primera aparición de cada acta. Devuelve cuántas filas marcó.
function vnaMarcarDuplicadas(filas, actasSISEP) {
  const vistas = new Set();
  let marcadas = 0;
  for (const f of filas) {
    f.dupMotivo = '';
    if (!f.incluir || f.tipo !== 'Secuestro' || !f.acta) continue;
    const clave = vnaActaClave(f.acta);
    if (actasSISEP && actasSISEP.has(clave)) { f.dupMotivo = 'el acta ya está en SISEP'; f.incluir = false; marcadas++; }
    else if (vistas.has(clave)) { f.dupMotivo = 'acta repetida en el chat'; f.incluir = false; marcadas++; }
    else vistas.add(clave);
  }
  return marcadas;
}

// Mismo reporte mandado dos veces, sin mirar el horario: misma dirección, mismo hallazgo, misma acción y mismas actas.
// Falta comparar la foto, que es lo que lo confirma (vnaMismaFoto).
function vnaMismosDatos(a, b) {
  const clave = (f) => [
    vnaNormalizarTexto(f.direccion).replace(/^(av|avda|avenida|calle) /, ''),
    vnaLista(f.subclasif).sort().join(';'), f.tipo, f.accion, f.accionDetalle,
    vnaActaClave(f.acta), f.comprobacion, f.intimacion,
  ].map((x) => x || '').join('|');
  return !!a.direccion && clave(a) === clave(b);
}

// ---------- Excel (hoja "Reportes" exportada por la página) → filas ----------
// objs: filas tal como las lee SheetJS (sheet_to_json). ssf: XLSX.SSF (opcional, para fechas como número).

function vnaTexto(v) {
  return v == null ? '' : String(v).trim();
}

function vnaFechaCelda(v, ssf) {
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  if (typeof v === 'number' && ssf) {
    const d = ssf.parse_date_code(v);
    return new Date(d.y, d.m - 1, d.d);
  }
  const m = vnaTexto(v).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])) : null;
}

function vnaHoraCelda(v) {
  if (v instanceof Date) return [v.getHours(), v.getMinutes()];
  if (typeof v === 'number') {
    const total = Math.round((v - Math.floor(v)) * 1440);
    return [Math.floor(total / 60) % 24, total % 60];
  }
  const m = vnaTexto(v).match(/^(\d{1,2}):(\d{2})/);
  return m ? [Number(m[1]), Number(m[2])] : null;
}

function vnaSeparar(s) {
  return vnaTexto(s).split(';').map((x) => x.trim()).filter(Boolean);
}

function vnaFilasDesdeHoja(objs, ssf) {
  const filas = [];
  if (objs.length && !('Acción' in objs[0])) throw new Error('Este Excel es del conversor viejo: volvé a convertir el chat con conversor-sisep-v3.html');
  objs.forEach((r) => {
    if (!/^si$/i.test(vnaTexto(r['Incluir']))) return;
    const fecha = vnaFechaCelda(r['Fecha'], ssf);
    const hora = vnaHoraCelda(r['Hora']);
    if (!fecha || !hora) {
      throw new Error(`Reporte ${vnaTexto(r['ID'])}: fecha u hora no válidas (usar dd/mm/aaaa y hh:mm)`);
    }
    fecha.setHours(hora[0], hora[1], 0, 0);
    filas.push({
      id: r['ID'],
      incluir: true,
      fecha,
      direccion: vnaTexto(r['Dirección']),
      observacion: vnaTexto(r['Observación']),
      operativo: vnaTexto(r['Operativo']),
      subnivel: vnaTexto(r['Subnivel']),
      turno: vnaTexto(r['Turno']),
      zona: vnaZonaSISEP(vnaTexto(r['Zona'])),
      tipo: vnaTexto(r['Tipo de procedimiento']),
      clasif: vnaTexto(r['Clasificación de servicio']),
      subclasif: vnaTexto(r['Subclasificación']),
      acta: cleanActaNumber(vnaTexto(r['Nº de acta de secuestro'])),
      articulos: vnaTexto(r['Artículos']),
      bultos: vnaTexto(r['Bultos']),
      fotos: vnaSeparar(r['Fotos']),
      videos: vnaSeparar(r['Videos (no se cargan)']),
      remitente: vnaTexto(r['Remitente']),
      texto: vnaTexto(r['Texto']),
      revisar: vnaTexto(r['Revisar']),
      ...Object.fromEntries(VNA_CAMPOS_V3.map(([k, col]) => [k, vnaTexto(r[col])])),
    });
  });
  return filas;
}

// ---------- Automatización del formulario SISEP "Venta no autorizada" (nuevo/37, versión del 22/12/2026). ----------
// Solo DOM. Nunca pulsa "Enviar" salvo que el panel lo pida (vnaEnviar).
// Estructura real (capturada con el explorador): cada campo es <div class="field"> con <label> y un <ng-select>,
// un <input> o casillas <label class="check-single">. Los campos dependientes aparecen/desaparecen del DOM.

const VNA_TIMEOUT = 5000;
// Con la pestaña en segundo plano, Chrome demora los setTimeout de la página hasta un minuto y las esperas se vencen
// sin haber mirado. Los de un Worker siguen a tiempo; si no se puede crear, se usa el común.
const vnaReloj = { worker: null, pendientes: new Map(), n: 0 };
try {
  const url = URL.createObjectURL(new Blob(['onmessage=(e)=>setTimeout(()=>postMessage(e.data[0]),e.data[1])'], { type: 'text/javascript' }));
  vnaReloj.worker = new Worker(url);
  vnaReloj.worker.onmessage = (e) => { const r = vnaReloj.pendientes.get(e.data); vnaReloj.pendientes.delete(e.data); if (r) r(); };
  vnaReloj.worker.onerror = () => {
    vnaReloj.worker = null;
    vnaReloj.pendientes.forEach((r) => setTimeout(r, 150));
    vnaReloj.pendientes.clear();
  };
} catch (e) { vnaReloj.worker = null; }
const vnaSleep = (ms) => new Promise((r) => {
  if (!vnaReloj.worker) { setTimeout(r, ms); return; }
  const id = ++vnaReloj.n;
  vnaReloj.pendientes.set(id, r);
  vnaReloj.worker.postMessage([id, ms]);
});

async function vnaEsperar(fn, ms = VNA_TIMEOUT) {
  const t0 = Date.now();
  while (Date.now() - t0 < ms) {
    const v = fn();
    if (v) return v;
    await vnaSleep(150);
  }
  return fn() || null; // última mirada: la espera pudo vencerse sin controlar
}

const vnaNormalizar = (s) => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
// Las etiquetas traen "*" (obligatorio) y a veces el nombre del icono delante ("image Galería").
const vnaLimpiarTexto = (s) => s.replace(/\*/g, '').replace(/\s+/g, ' ').trim();
const vnaEsEtiqueta = (l, texto) => {
  const t = vnaNormalizar(vnaLimpiarTexto(l.textContent));
  const x = vnaNormalizar(texto);
  return t === x || t.endsWith(' ' + x);
};

const vnaForm = () => document.querySelector('form');
const vnaEtiquetas = () => (vnaForm() ? Array.from(vnaForm().querySelectorAll('label')) : []);

// Contenedor <div class="field"> de un campo, por el texto de su etiqueta (exacto).
function vnaCampoOpt(texto) {
  const l = vnaEtiquetas().find((x) => !x.classList.contains('check-single') && vnaEsEtiqueta(x, texto));
  return l ? (l.closest('.field') || l.parentElement) : null;
}
function vnaCampo(texto) {
  const c = vnaCampoOpt(texto);
  if (!c) throw new Error(`No encuentro el campo "${texto}"`);
  return c;
}

function vnaSetValue(el, valor) {
  const proto = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
  Object.getOwnPropertyDescriptor(proto, 'value').set.call(el, valor);
  el.dispatchEvent(new Event('input', { bubbles: true }));
  el.dispatchEvent(new Event('change', { bubbles: true }));
}

// El ng-select reacciona a mousedown/mouseup/click, no solo a click().
function vnaPulsar(el) {
  ['mousedown', 'mouseup', 'click'].forEach((t) =>
    el.dispatchEvent(new MouseEvent(t, { bubbles: true, cancelable: true })));
}

const vnaOpciones = () => Array.from(document.querySelectorAll('[role="option"]')).filter((o) => o.offsetParent !== null);
const vnaOpcionVisible = (texto) => vnaOpciones().find((o) => vnaNormalizar(o.textContent) === vnaNormalizar(texto)) || null;

function vnaCerrarLista() {
  const a = document.activeElement;
  if (a) a.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', keyCode: 27, bubbles: true }));
}

const vnaValorSelect = (campo) => {
  // El buscador de direcciones muestra el valor directo en .ng-value, sin .ng-value-label.
  const v = campo.querySelector('.ng-value-label') || campo.querySelector('.ng-value');
  return v ? v.textContent.trim() : '';
};

// Elige una opción en el ng-select del campo. Verifica que haya quedado elegida.
async function vnaElegirEn(campo, valor, nombre) {
  if (vnaNormalizar(vnaValorSelect(campo)) === vnaNormalizar(valor)) return;
  const input = campo.querySelector('ng-select input');
  if (!input) throw new Error(`"${nombre}" no tiene desplegable`);
  input.focus();
  vnaPulsar(input);
  const opcion = await vnaEsperar(() => vnaOpcionVisible(valor));
  if (!opcion) {
    const vistas = vnaOpciones().slice(0, 6).map((o) => o.textContent.trim()).join(' | ') || 'ninguna';
    vnaCerrarLista();
    throw new Error(`No encuentro la opción "${valor}" en "${nombre}". Opciones: ${vistas}`);
  }
  vnaPulsar(opcion);
  const ok = await vnaEsperar(() => vnaNormalizar(vnaValorSelect(campo)) === vnaNormalizar(valor), 2000);
  if (!ok) throw new Error(`"${nombre}": no quedó elegido "${valor}"`);
  await vnaSleep(250);
}

// Desplegable por etiqueta. esperar=true: el campo puede tardar en aparecer (cascada).
async function vnaElegir(etiqueta, valor, esperar = false) {
  const campo = esperar ? await vnaEsperar(() => vnaCampoOpt(etiqueta)) : vnaCampoOpt(etiqueta);
  if (!campo) throw new Error(`No ${esperar ? 'apareció' : 'encuentro'} el campo "${etiqueta}" (esperaba elegir "${valor}")`);
  await vnaElegirEn(campo, valor, etiqueta);
}

// Casilla por el texto de su etiqueta (<label class="check-single">). Devuelve null si no existe.
function vnaCasilla(texto) {
  const l = vnaEtiquetas().find((x) => x.classList.contains('check-single') && vnaNormalizar(vnaLimpiarTexto(x.textContent)) === vnaNormalizar(texto));
  return l ? l.querySelector('input[type="checkbox"]') : null;
}

async function vnaMarcar(texto) {
  const c = await vnaEsperar(() => vnaCasilla(texto));
  if (!c) throw new Error(`No encuentro la casilla "${texto}"`);
  if (!c.checked) { c.click(); await vnaSleep(300); }
  if (!c.checked) throw new Error(`La casilla "${texto}" no quedó marcada`);
}

function vnaAdjuntarFotos(inputFile, archivos) {
  const dt = new DataTransfer();
  archivos.forEach((f) => dt.items.add(f));
  inputFile.files = dt.files;
  inputFile.dispatchEvent(new Event('change', { bubbles: true }));
}

// ---------- Dirección ----------
const VNA_PALABRAS_VACIAS = ['de', 'del', 'la', 'las', 'el', 'los', 'y'];
const vnaPalabras = (s) => vnaNormalizar(s).replace(/[^a-z0-9 ]+/g, ' ').split(/\s+/).filter(Boolean);
const VNA_TIPOS_VIA = ['av', 'avda', 'avenida', 'calle', 'pasaje', 'pje', 'bv', 'bvard', 'boulevard', 'diagonal', 'diag', 'au', 'autopista'];
const VNA_ABREVIATURAS = { pte: 'presidente', pres: 'presidente', gral: 'general', grl: 'general', tte: 'teniente', dr: 'doctor', cnel: 'coronel',
  ing: 'ingeniero', prof: 'profesor', sgto: 'sargento', cap: 'capitan', sta: 'santa', int: 'intendente', alte: 'almirante', cte: 'comandante' };
const VNA_TITULOS = ['presidente', 'general', 'teniente', 'doctor', 'coronel', 'ingeniero', 'profesor', 'sargento', 'capitan', 'intendente',
  'almirante', 'comandante', 'fray', 'padre'];
const vnaClaves = (s) => vnaPalabras(s)
  .map((w) => VNA_ABREVIATURAS[w] || w)
  .filter((w) => !VNA_TIPOS_VIA.includes(w) && !VNA_PALABRAS_VACIAS.includes(w));

// Errores de tipeo entre dos palabras: letras de más, de menos, cambiadas o dadas vuelta.
function vnaDistanciaEdicion(a, b) {
  const d = Array.from({ length: a.length + 1 }, (_, i) => [i]);
  for (let j = 1; j <= b.length; j++) d[0][j] = j;
  for (let i = 1; i <= a.length; i++) {
    for (let j = 1; j <= b.length; j++) {
      d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) d[i][j] = Math.min(d[i][j], d[i - 2][j - 2] + 1);
    }
  }
  return d[a.length][b.length];
}

// Cuánto se parece la calle escrita a la de SISEP:
// 4 la misma · 3 la misma sin contar títulos o iniciales ("Ramos Mejía" = "Dr Ramos Mejia") · 2 el nombre está incompleto
// ("Aranguren" → "Dr Juan F Aranguren") · 1 hay un error de tipeo ("Avelaneda" → "Avellaneda") · 0 es otra calle.
function vnaParecido(escrita, oficial) {
  const e = vnaClaves(escrita);
  const o = vnaClaves(oficial);
  if (!e.length || !o.length) return 0;
  const titulo = (l) => l.filter((w) => VNA_TITULOS.includes(w));
  const sin = (l) => { const x = l.filter((w) => !VNA_TITULOS.includes(w)); return x.length ? x : l; };
  if ([...e].sort().join(' ') === [...o].sort().join(' ')) return 4;
  // "Coronel Díaz" no es "General César Díaz".
  if (titulo(e).length && titulo(o).length && !titulo(e).some((t) => titulo(o).includes(t))) return 0;
  const se = sin(e);
  const so = sin(o);
  const inicial = (a, b) => (a.length === 1 && b.startsWith(a)) || (b.length === 1 && a.startsWith(b));
  // Cada palabra escrita se empareja con una distinta de la oficial; al menos una tiene que ser entera.
  const emparejar = (igual) => {
    const libres = [...so];
    return se.every((w) => { const k = libres.findIndex((x) => igual(w, x)); if (k < 0) return false; libres.splice(k, 1); return true; });
  };
  const entera = se.some((w) => w.length > 1 && so.includes(w));
  if (entera && emparejar((a, b) => a === b || inicial(a, b))) return se.length === so.length ? 3 : 2;
  const pegada = (t) => vnaPalabras(t).filter((w) => !VNA_TIPOS_VIA.includes(w)).join('');
  if (pegada(escrita) === pegada(oficial) && pegada(escrita).length >= 6) return 3; // "La fuente" = "Lafuente"
  const tipeo = (a, b) => a === b || inicial(a, b) ||
    (Math.min(a.length, b.length) >= 5 && !/\d/.test(a + b) && vnaDistanciaEdicion(a, b) <= (Math.min(a.length, b.length) >= 8 ? 2 : 1));
  return se.some((w) => w.length >= 5) && emparejar(tipeo) ? 1 : 0;
}

// "al 2700" → 2700. Altura que termina en 00: primero la tal cual y, si no aparece, la anterior (2100 → 2099).
function vnaAlturasCandidatas(textoOriginal) {
  // Calle + altura, con o sin espacio ("Lujan3778"), con "al" como palabra ("al 2700") y con texto de más detrás
  // ("Luna 309 colectivo abandonado", "Cruz Osvaldo 3601 3689", "Alvarado 3201 al 3257"): vale la primera altura.
  const m = textoOriginal.match(/^(.*?[^\d\s])(?:\s+al\s+|\s*)(\d+)(?:\s.*)?$/i);
  if (!m) return { calle: textoOriginal.replace(/\s*\d.*$/, '').trim() || textoOriginal, alturas: [] };
  const n = Number(m[2]);
  return { calle: m[1].trim(), alturas: n % 100 === 0 ? [n, n - 1] : [n] };
}

// El buscador no encuentra "Av.Santa fe" pero sí "Av Santa fe".
const vnaNormalizarInicioCalle = (texto) => texto.replace(/^(avenida|avda|av)(\.|\s)\s*/i, 'Av ');
// La base de SISEP no lleva tildes ("Hipolito Yrigoyen", "Belisario Roldan"): escribir la tilde puede dar "ninguna".
const vnaSinTildes = (s) => s.replace(/ñ/g, '\u0001').replace(/Ñ/g, '\u0002').normalize('NFD').replace(/[̀-ͯ]/g, '')
  .replace(/\u0001/g, 'ñ').replace(/\u0002/g, 'Ñ');
// Muchas calles están sin "Av" ("Bernardo De Irigoyen"): si con "Av" no hay resultados, se prueba sin el tipo de vía.
const vnaSinTipoVia = (s) => s.replace(/^(avenida|avda|av|calle|pasaje|pje|bv|boulevard|diagonal|diag)\.?\s+/i, '');

function vnaInputDireccion() {
  return document.querySelector('ng-select.buscador-direcciones input') ||
    (vnaCampoOpt('Dirección y altura') || document).querySelector('ng-select input');
}

// Estado de la lista del buscador: 'hay' (sugerencias), 'cargando' ("Buscando…"), 'vacio' ("Sin resultados") o 'nada'.
function vnaEstadoLista() {
  if (vnaOpciones().length) return 'hay';
  const avisos = Array.from(document.querySelectorAll('.ng-dropdown-panel .ng-option, ng-dropdown-panel .ng-option'))
    .filter((o) => o.offsetParent !== null).map((o) => o.textContent);
  if (avisos.some((t) => /buscando/i.test(t))) return 'cargando';
  if (avisos.some((t) => /sin resultados/i.test(t))) return 'vacio';
  return 'nada';
}

// Espera la respuesta del buscador: mientras dice "Buscando…" sigue esperando (hasta maxMs); "Sin resultados" sostenido
// 3 s es una respuesta vacía; sin ningún indicio durante 9 s, se da por no respondido. Devuelve el estado final.
async function vnaEsperarSugerencias(maxMs = 20000) {
  const t0 = Date.now();
  let vacioDesde = 0;
  let vioCargando = false;
  while (Date.now() - t0 < maxMs) {
    const e = vnaEstadoLista();
    if (e === 'hay') { await vnaSleep(600); return 'hay'; }
    if (e === 'cargando') vioCargando = true;
    if (e === 'vacio') {
      vacioDesde = vacioDesde || Date.now();
      if (Date.now() - vacioDesde > 3000) return 'vacio';
    } else vacioDesde = 0;
    if (e === 'nada' && !vioCargando && Date.now() - t0 > 9000) return 'nada';
    await vnaSleep(150);
  }
  return vnaEstadoLista() === 'hay' ? 'hay' : 'agotado';
}

// Sugerencia de SISEP → { calles: ['Av Rivadavia'] o ['Bacacay', 'Argerich'], altura, texto }, o null si no es una dirección de CABA.
function vnaLeerSugerencia(textoOpcion) {
  const texto = textoOpcion.replace(/\s+/g, ' ').trim().replace(/(Ciudad De Buenos Aires).*$/, '$1');
  if (/\(pba\)|^(km|palo)\s/i.test(texto)) return null;
  const conAltura = texto.match(/^(.+?) (\d+) \(([^)]+)\)/);
  if (conAltura) return { calles: [conAltura[1]], altura: Number(conAltura[2]), texto };
  const cruce = texto.match(/^(.+? y .+?) \([^()]+\)(?:$|,|\s)/i);
  return cruce ? { calles: cruce[1].split(/ y /i), altura: null, texto } : null;
}
// Todas las formas de partir "Treinta y Tres Orientales y Mexico" en dos calles.
const vnaDosCalles = (partes) => partes.slice(1).map((_, i) => [partes.slice(0, i + 1).join(' y '), partes.slice(i + 1).join(' y ')]);

function vnaPuntajeCruce(escritas, oficiales) {
  let mejor = 0;
  for (const [a, b] of vnaDosCalles(escritas)) {
    for (const [x, y] of vnaDosCalles(oficiales)) {
      mejor = Math.max(mejor, Math.min(vnaParecido(a, x), vnaParecido(b, y)), Math.min(vnaParecido(a, y), vnaParecido(b, x)));
    }
  }
  return mejor;
}

// Entre varias calles posibles, la que más se parece. Si hay empate, decide el tipo de vía escrito; si sigue, { dudosas }.
function vnaMejorSugerencia(candidatas, escrita) {
  const nivel = Math.max(0, ...candidatas.map((c) => c.puntaje));
  if (!nivel) return null;
  const nombre = (c) => vnaNormalizar(c.calles.join(' y '));
  // "Argerich y Bacacay" y "Bacacay y Argerich" son la misma esquina: queda la primera que apareció.
  const distintas = (l) => {
    const m = new Map();
    l.forEach((c) => { const k = c.calles.map(vnaNormalizar).sort().join('|'); if (!m.has(k)) m.set(k, c); });
    return [...m.values()];
  };
  let l = distintas(candidatas.filter((c) => c.puntaje === nivel));
  if (l.length > 1) {
    const av = /^av\b/.test(vnaNormalizar(escrita));
    const mismas = l.filter((c) => /^av\b/.test(nombre(c)) === av);
    if (mismas.length) l = mismas;
  }
  return l.length === 1 ? l[0] : { dudosas: l };
}

// Escribe la dirección en el buscador y elige la sugerencia. Corrige sola la escritura cuando hay una única calle posible;
// si hay dos, si la calle existe pero no con esa altura, o si no hay ninguna, lanza un error y la elige la persona.
// Devuelve { texto, correccion, completada }.
async function vnaElegirDireccion(input, textoOriginal) {
  const original = textoOriginal.trim();
  const pedida = vnaBuscarGralPaz(original);
  if (vnaEsCuadra(original)) throw new Error('Dice entre qué calles pero no la altura');
  const cruce = vnaInterseccion(vnaSinTildes(pedida));
  const partes = cruce ? cruce.split(/ y /i) : [];
  if (cruce && vnaDosCalles(partes).every(([a, b]) => vnaClaves(a).join() === vnaClaves(b).join())) {
    throw new Error(`"${original}" cruza una calle con ella misma`);
  }
  const { calle, alturas } = cruce ? { calle: cruce, alturas: [] } : vnaAlturasCandidatas(vnaSinTildes(vnaNormalizarInicioCalle(pedida)));
  if (!vnaClaves(calle).length) throw new Error(`No se reconoce la calle en "${original}"`);
  if (!cruce && !alturas.length) throw new Error(`"${original}" no tiene altura ni cruce`);

  const limite = Date.now() + 120000; // tope por dirección
  let intentos = 0;
  let estado = '';
  const escribir = async (texto) => {
    for (let i = 0; i < 3; i++) {
      intentos++;
      input.focus();
      vnaSetValue(input, texto);
      estado = await vnaEsperarSugerencias(20000);
      // Si el buscador no contestó (no es lo mismo que "Sin resultados") se vuelve a preguntar lo mismo, hasta dos veces.
      if (estado !== 'agotado' && estado !== 'nada') break;
      vnaSetValue(input, '');
      await vnaSleep(1000);
    }
    return vnaOpciones().map((o) => vnaLeerSugerencia(o.textContent)).filter(Boolean);
  };

  // Formas de preguntar por la calle: tal cual, sin puntos, desde la última "Av", sin "Av", sin títulos ni iniciales, solo la palabra más larga.
  const formas = (c) => {
    const desdeVia = (c.match(/\b(?:av|avda|avenida|calle|pasaje|pje)\b\.?\s+.+$/i) || [c])[0];
    const palabras = vnaSinTipoVia(desdeVia).replace(/[.,]/g, ' ').split(/\s+/).filter(Boolean);
    const nucleo = palabras.filter((w) => w.length > 1 && !VNA_TITULOS.includes(vnaClaves(w)[0]));
    const larga = [...nucleo].sort((a, b) => b.length - a.length)[0] || '';
    return [c, desdeVia, palabras.join(' '), nucleo.join(' '), larga.length >= 5 ? larga : ''];
  };
  const variantes = [...new Set(formas(cruce ? '' : calle).map((v) => v.trim()).filter((v) => v && vnaClaves(v).length))];
  // "Centro comercial Av Rabanal": vale lo que sigue al tipo de vía.
  const escrita = cruce ? cruce : (calle.match(/\b(?:av|avda|avenida)\b\.?\s+.+$/i) || [calle])[0];

  const buscar = async (consultas, puntaje) => {
    const candidatas = [];
    for (const q of consultas) {
      if (Date.now() > limite) break;
      const nuevas = (await escribir(q)).map((c) => ({ ...c, consulta: q, puntaje: puntaje(c) })).filter((c) => c.puntaje);
      candidatas.push(...nuevas);
      const m = vnaMejorSugerencia(candidatas, escrita);
      if (m && !m.dudosas && m.puntaje >= 3) return m;
    }
    return vnaMejorSugerencia(candidatas, escrita);
  };

  let elegida = null;
  let altura = null;
  if (cruce) {
    const inverso = vnaDosCalles(partes).map(([a, b]) => `${b} y ${a}`);
    const limpias = partes.map((p) => vnaSinTipoVia(p).replace(/[.,]/g, ' ').split(/\s+/)
      .filter((w) => w.length > 1 && !VNA_TITULOS.includes(vnaClaves(w)[0])).join(' ')).join(' y ');
    elegida = await buscar([...new Set([cruce, limpias, ...inverso])], (c) => (c.calles.length > 1 ? vnaPuntajeCruce(partes, c.calles) : 0));
  } else {
    for (const n of alturas) {
      const puntaje = (c) => (c.altura === n ? vnaParecido(escrita, c.calles.join(' y ')) : 0);
      const m = await buscar(variantes.map((v) => `${v} ${n}`), puntaje);
      if (m && (m.dudosas || m.puntaje >= 2 || !elegida)) { elegida = m; altura = n; }
      if (m && (m.dudosas || m.puntaje >= 2)) break;
    }
  }

  const aviso = { vacio: 'SISEP respondió "Sin resultados"', nada: 'sin respuesta del buscador', agotado: 'el buscador no terminó de responder', hay: 'ninguna es esa' }[estado] || '';
  if (!elegida) throw new Error(`SISEP no encuentra "${original}" [${intentos} intentos; ${aviso}]`);
  if (elegida.dudosas) throw new Error(`"${original}" puede ser más de una: ${elegida.dudosas.slice(0, 5).map((c) => c.texto).join(' | ')}`);

  // Error de tipeo: antes de cambiar el nombre se controla que la calle escrita no exista ("Zelaya" con mala altura no es "Zelada").
  if (elegida.puntaje === 1 && !cruce) {
    const n = altura;
    const cerca = [n - 200, n + 200, n - 1000, n + 1000, 100, 500, 1000, 2000, 3000, 4000, 5000].filter((x, i, l) => x > 0 && l.indexOf(x) === i);
    for (const x of cerca) {
      const existe = (await escribir(`${escrita} ${x}`)).some((c) => c.calles.length === 1 && vnaParecido(escrita, c.calles[0]) >= 2);
      if (existe) throw new Error(`"${original}": la calle existe pero SISEP no tiene esa altura`);
      if (Date.now() > limite) throw new Error(`"${original}" parece ser ${elegida.texto}, pero no se pudo confirmar`);
    }
  }

  // La lista en pantalla puede ser la de otra consulta: se vuelve a pedir la de la elegida.
  const opcion = () => vnaOpciones().find((o) => (vnaLeerSugerencia(o.textContent) || {}).texto === elegida.texto);
  if (!opcion()) await escribir(elegida.consulta);
  const o = opcion();
  if (!o) throw new Error(`SISEP dejó de mostrar "${elegida.texto}"`);
  vnaPulsar(o);
  await vnaSleep(400);
  const oficial = elegida.calles.join(' y ') + (altura == null ? '' : ` ${altura}`);
  const cambioAltura = altura != null && altura !== alturas[0];
  return {
    texto: elegida.texto,
    correccion: elegida.puntaje === 1 || cambioAltura || pedida !== original ? `${original} → ${oficial}` : '',
    completada: elegida.puntaje === 2 ? `${escrita} → ${elegida.calles.join(' y ')}` : '',
  };
}

// ---------- Mapa fila → formulario (22/12/2026) ----------
// En el formulario, la patrulla es un subnivel "Patrulla"; "Patrulla 4 AM" se identifica por el Turno.
const vnaSubnivelForm = (s) => (s === 'Patrulla 4 AM' ? 'Patrulla' : s);

// Campo por su clave interna (data-field-key) y, si SISEP la cambia, por el texto de la etiqueta.
function vnaCampoK(clave, etiqueta) {
  const slot = document.querySelector(`form [data-field-key="${clave}"]`);
  return (slot && slot.querySelector('.field')) || (etiqueta ? vnaCampoOpt(etiqueta) : null);
}
// Campo que se está completando: el panel lo muestra, para saber dónde quedó si SISEP tarda.
let vnaAlPaso = () => {};
async function vnaElegirK(clave, etiqueta, valor) {
  vnaAlPaso(etiqueta);
  const campo = await vnaEsperar(() => vnaCampoK(clave, etiqueta));
  if (!campo) throw new Error(`No apareció el campo "${etiqueta}" (esperaba elegir "${valor}")`);
  await vnaElegirEn(campo, valor, etiqueta);
}
async function vnaEscribirK(clave, etiqueta, texto) {
  vnaAlPaso(etiqueta);
  const buscar = () => {
    const campo = vnaCampoK(clave, etiqueta);
    return campo && campo.querySelector('textarea, input:not([type="file"]):not([type="checkbox"])');
  };
  let el = await vnaEsperar(buscar);
  if (!el) throw new Error(`No encuentro el campo "${etiqueta}"`);
  // Un campo de una sola línea no admite saltos: se pasan a espacio, como hace el navegador.
  const valor = el.tagName === 'TEXTAREA' ? texto : String(texto).replace(/\s+/g, ' ').trim();
  // SISEP puede redibujar el campo mientras se escribe: si no quedó, se busca de nuevo y se reintenta.
  for (let i = 0; i < 3; i++) {
    el = buscar() || el;
    vnaSetValue(el, valor);
    el.dispatchEvent(new Event('blur', { bubbles: true }));
    await vnaSleep(300);
    el = buscar() || el;
    if (el.value === valor) break;
  }
  if (el.value !== valor) throw new Error(`"${etiqueta}": quedó "${el.value}" y se esperaba "${valor}"`);
  if (el.classList.contains('ng-invalid')) throw new Error(`"${etiqueta}": SISEP no acepta "${valor}"`);
}

// Las casillas pueden estar dentro de una sección cerrada ("¿Pasó algo más?"): se abre y se marca.
async function vnaMarcarEn(texto, seccion) {
  if (!vnaCasilla(texto) && seccion) {
    const b = Array.from(document.querySelectorAll('form button')).find((x) => vnaNormalizar(x.textContent).includes(vnaNormalizar(seccion)));
    if (b) { vnaPulsar(b); await vnaSleep(500); }
  }
  await vnaMarcar(texto);
}

// Con SIN INCIDENCIAS, el formulario debe ocultar "¿Se identifica al infractor?". Reintenta hasta 3 veces.
async function vnaAsegurarSinIncidencias() {
  const texto = 'SIN INCIDENCIAS';
  const visible = () => !!vnaCampoK('infractor_select_1', '¿Se identifica al infractor?');
  for (let i = 0; i < 3; i++) {
    let c = vnaCasilla(texto);
    if (!c) return false;
    if (!c.checked) c.click();
    else if (visible()) {
      c.click();
      await vnaSleep(500);
      c = vnaCasilla(texto);
      if (c && !c.checked) c.click();
    }
    await vnaSleep(700);
    c = vnaCasilla(texto);
    if (c && c.checked && !visible()) return true;
  }
  return false;
}

// Campos con * que siguen vacíos o que SISEP marca como inválidos. Sirve también si mañana agregan un campo nuevo.
function vnaObligatoriosPendientes(fotosEnviadas) {
  const faltan = [];
  if (!vnaForm()) return faltan;
  Array.from(vnaForm().querySelectorAll('.field')).forEach((campo) => {
    const l = campo.querySelector('label:not(.check-single)');
    if (!l || campo.offsetParent === null || campo.querySelector('.field')) return; // los precintos se miran uno por uno
    const nombre = vnaLimpiarTexto(l.textContent);
    const obligatorio = /\*/.test(l.textContent);
    if (campo.querySelector('input[type="file"]')) { if (obligatorio && !fotosEnviadas) faltan.push(nombre); return; }
    const sel = campo.querySelector('ng-select');
    if (sel) { if (obligatorio && !vnaValorSelect(campo)) faltan.push(nombre); return; }
    const el = campo.querySelector('textarea, input:not([type="checkbox"])');
    if (!el) return;
    if (obligatorio && !String(el.value).trim()) faltan.push(nombre);
    else if (el.value && el.classList.contains('ng-invalid')) faltan.push(`${nombre} (SISEP no acepta "${el.value}")`);
  });
  return [...new Set(faltan)];
}

// Actas. Nunca se envían solas. Datos del infractor, firma y puntos de la intimación los completa la persona.
async function vnaCargarActas(fila, intentar, avisos) {
  const esSecuestro = fila.tipo === 'Secuestro';
  await intentar(() => vnaElegirK('acta_secuestro_select_1', '¿Acta de secuestro?', esSecuestro ? fila.secuestroTipo : 'NO'));
  if (esSecuestro) {
    await intentar(() => vnaEscribirK('nro_acta_secuestro_input_1', 'Nº de acta de secuestro', fila.acta));
    await intentar(() => vnaCargarPrecintos(vnaPrecintos(fila.precintos), avisos));
    if (fila.speech) await intentar(() => vnaElegirK('speech_select_1', 'Speech', fila.speech));
  }
  if (fila.intimacion) {
    await intentar(async () => {
      await vnaElegirK('acta_intimacion_select_1', '¿Acta de intimación?', 'SI');
      await vnaEscribirK('nro_acta_intimacion_input_1', 'Nº de acta de intimación', fila.intimacion);
    });
    avisos.push('Intimación: marcá a mano los puntos del Speech, el objeto fiscalizado y el plazo');
  }
  if (fila.comprobacion) {
    await intentar(async () => {
      await vnaElegirK('acta_comprobacion_select_1', '¿Acta de comprobación?', 'SI');
      await vnaEscribirK('nro_acta_comprobacion_input_1', 'Nº de acta de comprobación', fila.comprobacion);
      if (fila.speechComp) await vnaElegirK('speech_select_2', 'Speech de la comprobación', fila.speechComp);
    });
  }
  if (fila.infractor === 'SI') avisos.push('Completá a mano los datos y la firma del infractor');
}

// Precintos: uno por vez. Si a uno le falta un dato, se carga lo que hay y el resto queda para completar a mano.
async function vnaCargarPrecintos(lista, avisos) {
  if (!lista.length) { avisos.push('No tiene precintos en el Excel: si los hubo, agregalos a mano'); return; }
  const texto = (x) => [x.numero, x.rubro, x.articulo, x.cantidad].filter(Boolean).join(' | ');
  for (let i = 0; i < lista.length; i++) {
    const x = lista[i];
    const boton = Array.from(document.querySelectorAll('[data-field-key="precintos_repeat_1"] button')).find((b) => /agregar/i.test(b.textContent));
    if (!boton) throw new Error('No encuentro "Agregar precintos"');
    boton.click();
    await vnaSleep(500);
    await vnaEscribirK('nro_precinto_input_1', 'Nº de precinto', x.numero);
    if (x.categoria) {
      await vnaElegirK('categoria_select_1', 'Categoría', x.categoria);
      await vnaElegirK(x.categoria === 'No comestibles' ? 'no_comestibles_select_1' : 'alimentos_bebidas_select_1', x.categoria, x.rubro);
    }
    if (x.articulo) await vnaEscribirK('articulo_input_1', 'Artículo', x.articulo);
    if (x.cantidad) await vnaEscribirK('cantidad_elementos_input_1', 'Cantidad de elementos', x.cantidad);
    if (!(x.categoria && x.articulo && x.cantidad)) {
      avisos.push(`Al precinto ${x.numero} le faltan datos: completalo a mano` +
        (i < lista.length - 1 ? `. Quedan sin cargar: ${lista.slice(i + 1).map(texto).join('; ')}` : ''));
      return;
    }
  }
}

// Carga una fila en el formulario abierto. Lo que no se puede completar se informa en "avisos" y se termina a mano.
// Solo frena la fila si falla el contexto básico. Devuelve { direccion, avisos, resumen }.
async function vnaCargarFila(fila, archivosPorNombre) {
  if (!vnaForm()) throw new Error('No está abierto el formulario de VNA');
  const avisos = [];
  const intentar = async (paso) => { try { await paso(); } catch (e) { vnaCerrarLista(); avisos.push(e.message); } };

  // Contexto
  await vnaEscribirK('fecha_datetime_1', 'Fecha', vnaFechaISO(fila.fecha));
  await vnaEscribirK('hora_time_1', 'Horario del procedimiento', vnaHoraHHMM(fila.fecha));
  await vnaElegirK('turno_select_1', 'Turno', fila.turno);
  await vnaElegirK('operativo_select_1', 'Operativo', fila.operativo);
  if (fila.operativo === 'Venta ilegal') await vnaElegirK('venta_ilegal_select_1', 'Venta ilegal', vnaSubnivelForm(fila.subnivel));
  if (fila.inspector) await intentar(() => vnaEscribirK('inspector_input_1', 'Inspector que realizó el procedimiento', fila.inspector));
  for (const p of vnaLista(fila.policia)) await intentar(() => vnaMarcarEn(p, 'Policía'));
  await vnaElegirK('es_reclamo_select_1', '¿Se origina en un reclamo?', vnaEsReclamo(fila) ? 'SI' : 'NO');
  if (vnaEsReclamo(fila) && !fila.reclamo) avisos.push('Es un reclamo y el Excel no trae el número: escribí el Nº de expediente en SISEP');
  else if (vnaEsReclamo(fila)) await intentar(() => vnaEscribirK('expediente_reclamo_input_1', 'Nº de expediente', fila.reclamo));

  // Relevamiento
  const casillas = [...new Set(vnaLista(fila.subclasif).map((r) => VNA_ENCONTRADO[r]))];
  const sinInc = casillas.includes('SIN INCIDENCIAS');
  for (const c of casillas) await vnaMarcarEn(c, '¿Qué encontré?');
  if (fila.conexion) await intentar(() => vnaElegirK('tipo_conexion_select_1', 'Tipo de conexión del food truck', fila.conexion));

  // Infractor y acción (con SIN INCIDENCIAS el formulario no los muestra)
  if (!sinInc) {
    if (fila.infractor) await intentar(() => vnaElegirK('infractor_select_1', '¿Se identifica al infractor?', fila.infractor));
    if (fila.accion) {
      await intentar(async () => {
        await vnaMarcarEn(fila.accion, '¿Qué hice?');
        const det = fila.accionDetalle;
        if (fila.accion === 'Derivé a') await vnaElegirK('derivado_a_select_1', 'Derivé a', det);
        if (fila.accion === 'No se pudo actuar') await vnaElegirK('no_actuo_motivo_select_1', 'Motivo', det);
        if (fila.accion === 'Control sin acción') await vnaEscribirK('control_expediente_permiso_input_1', 'Nº de expediente del permiso', det);
      });
    } else avisos.push('No tiene acción en "¿Qué hice?": marcala a mano');
    if (fila.accion === 'Labrar acta') await vnaCargarActas(fila, intentar, avisos);
  }

  // Cierre
  for (const x of vnaLista(fila.paso)) await intentar(() => vnaMarcarEn(x, '¿Pasó algo más?'));
  if (fila.observacion) await intentar(() => vnaEscribirK('comentarios_inputbig_1', 'Observaciones', fila.observacion));
  await intentar(async () => {
    const etiqueta = vnaEtiquetas().find((l) => vnaEsEtiqueta(l, 'Galería'));
    const input = etiqueta && etiqueta.querySelector('input[type="file"]');
    if (!input) throw new Error('No encuentro el botón Galería de fotos');
    const archivos = fila.fotos.map((n) => archivosPorNombre.get(n.toLowerCase()));
    vnaAdjuntarFotos(input, archivos);
    await vnaSleep(600 + 150 * archivos.length);
  });

  // La dirección va al final: si SISEP no la encuentra, el resto ya está cargado.
  let direccion = `(sin cargar) ${fila.direccion}`;
  let correccion = '';
  let completada = '';
  await intentar(async () => {
    vnaAlPaso('Dirección y altura');
    const input = vnaInputDireccion();
    if (!input) throw new Error('No encuentro el buscador de direcciones');
    try { ({ texto: direccion, correccion, completada } = await vnaElegirDireccion(input, fila.direccion)); }
    catch (e) { throw new Error(`Dirección sin cargar: ${e.message}. Elegila a mano`); }
  });

  // Control final: el formulario puede desmarcar casillas al subir fotos o elegir la dirección.
  if (sinInc && !(await vnaAsegurarSinIncidencias())) avisos.push('SIN INCIDENCIAS no quedó bien tomada: revisala a mano');
  for (const c of casillas) { const x = vnaCasilla(c); if (!x || !x.checked) avisos.push(`"${c}" no quedó marcada`); }
  if (!sinInc && fila.accion) { const x = vnaCasilla(fila.accion); if (!x || !x.checked) avisos.push(`La acción "${fila.accion}" no quedó marcada`); }
  const faltan = vnaObligatoriosPendientes(fila.fotos.length);
  if (faltan.length) avisos.push('Falta completar a mano: ' + faltan.join(', '));

  const resumen = [
    `Turno: ${fila.turno}`,
    `Operativo: ${fila.operativo}${fila.subnivel ? ' / ' + vnaSubnivelForm(fila.subnivel) : ''}`,
    `Inspector: ${fila.inspector || 'el usuario que carga'}`,
    `Reclamo: ${vnaEsReclamo(fila) ? 'SI · ' + (fila.reclamo || 'falta el número') : 'NO'}`,
    `Qué encontré: ${casillas.join(', ') || '—'}`,
    ...(sinInc ? [] : [`Infractor: ${fila.infractor || '—'} · Acción: ${[fila.accion, fila.accionDetalle].filter(Boolean).join(' ') || '—'}`]),
    ...(fila.observacion ? [`Observaciones: ${fila.observacion}`] : []),
    `Fotos: ${fila.fotos.length}`,
  ].join('\n');
  return { direccion, correccion, completada, avisos, resumen };
}

// Envía el reporte (carga real). Solo se llama si el usuario tildó "Enviar" en el panel.
async function vnaEnviar() {
  const buscar = () => Array.from(document.querySelectorAll('button'))
    .filter((b) => b.offsetParent !== null && vnaEsEtiqueta(b, 'Enviar')).pop() || null;
  const boton = await vnaEsperar(() => {
    const b = buscar();
    return b && !b.disabled ? b : null;
  });
  if (!boton) {
    throw new Error(buscar() ? 'El botón "Enviar" está deshabilitado' : 'No encuentro el botón "Enviar"');
  }
  boton.click();
}

// ---------- Panel en SISEP: carga el JSON de la página de conversión + la carpeta de fotos ----------

// Filas ya cargadas en este navegador: no se vuelven a cargar hasta tocar "Olvidar cargadas".
const VNA_LS_CARGADAS = 'vna_cargadas_v1';

const VNA_VERSION = '3.3.1';
const VNA_CONVERSOR = 'https://vna-auto.github.io/programador-vna/sisep/conversor.html';
// Apps Script que escribe cada error en una hoja de Drive (ver registro_errores_apps_script.gs).
// Registro de errores en una planilla: en esta copia viene apagado. Se prende desde el panel pegando una dirección.
const VNA_LS_REGISTRO = 'vna3_url_registro';
const vnaUrlRegistro = () => {
  try { const v = localStorage.getItem(VNA_LS_REGISTRO) || ''; return /^https:/i.test(v) ? v : ''; } catch (e) { return ''; }
};

// Envía el error al registro. No bloquea la carga: si falla la red, el error igual queda en el panel.
function vnaRegistrarError(fila, mensaje) {
  const url = vnaUrlRegistro();
  if (!url) return;
  // El mismo error de la misma fila no se registra dos veces desde este navegador.
  const clave = [fila && fila.fecha ? String(fila.fecha) : '', fila && fila.direccion || '', mensaje].join('|');
  let vistos = [];
  try { vistos = JSON.parse(localStorage.getItem('vna_errores_enviados_v1') || '[]'); } catch (e) { vistos = []; }
  if (vistos.includes(clave)) return;
  vistos = [...vistos.slice(-299), clave];
  try { localStorage.setItem('vna_errores_enviados_v1', JSON.stringify(vistos)); } catch (e) { /* sin almacenamiento */ }
  try {
    fetch(url, { method: 'POST', mode: 'no-cors', body: JSON.stringify(vnaPayloadError(fila, mensaje, VNA_VERSION)) })
      .catch(() => {});
  } catch (e) { /* sin registro */ }
}

function vnaLeerCargadas() {
  try { return new Set(JSON.parse(localStorage.getItem(VNA_LS_CARGADAS) || '[]')); } catch (e) { return new Set(); }
}

function vnaGuardarCargadas(conjunto) {
  try { localStorage.setItem(VNA_LS_CARGADAS, JSON.stringify([...conjunto])); } catch (e) { /* sin almacenamiento: se pierde al recargar */ }
}

// Actas guardadas o enviadas desde este navegador. Se registran apenas se toca Enviar,
// para que un error o un "Reintentar" posterior no vuelva a cargar la misma acta.
const VNA_LS_ACTAS = 'vna_actas_v1';

function vnaLeerActas() {
  try { return new Set(JSON.parse(localStorage.getItem(VNA_LS_ACTAS) || '[]').map(vnaActaClave)); } catch (e) { return new Set(); }
}

function vnaGuardarActas(conjunto) {
  try { localStorage.setItem(VNA_LS_ACTAS, JSON.stringify([...conjunto])); } catch (e) { /* sin almacenamiento */ }
}

function vnaRegistrarActa(acta) {
  if (!acta) return;
  VNA_ESTADO.actas.add(vnaActaClave(acta));
  vnaGuardarActas(VNA_ESTADO.actas);
}

// Identidad de un reporte: no cambia si se corrige dirección, zona o clasificación en el Excel.
// Si el reporte tiene varias actas, cada fila se distingue por su acta.
const vnaHuella = (f) => [vnaFechaISO(f.fecha), vnaHoraHHMM(f.fecha), f.remitente, f.texto.slice(0, 120),
  ...(vnaActas(f.texto).length > 1 ? [f.acta] : [])].join('|');

// "Hora dudosa" es solo para mirar: no frena y se lista al final. El "posible duplicado" que traen los Excel viejos
// salía del horario de los mensajes y se ignora: ahora se comparan los datos y la foto (vnaRepetidaDe). El resto de los avisos del conversor habla de datos que pueden estar mal elegidos y sí frena.
const VNA_RE_SOLO_MIRAR = /^(hora dudosa|posible duplicado del reporte)/i;
const vnaAvisosConversor = (f) => String(f.revisar || '').split(' · ').map((x) => x.trim()).filter(Boolean);
const vnaHoraDudosa = (f) => vnaAvisosConversor(f).some((x) => /^hora dudosa/i.test(x));
const vnaAvisosQueFrenan = (f) => vnaAvisosConversor(f).filter((x) => !VNA_RE_SOLO_MIRAR.test(x));

const VNA_ESTADO = {
  filas: [],          // filas a cargar (desde el JSON)
  hechas: new Set(),  // ids cargados u omitidos en esta sesión
  cargadas: vnaLeerCargadas(), // huellas de las filas cargadas en este navegador
  actas: vnaLeerActas(),       // actas ya guardadas o enviadas desde este navegador
  omitidas: new Set(), // ids omitidos por el usuario (también están en hechas)
  cambios: new Map(), // id -> dirección corregida o completada por el script
  errores: new Map(), // id -> mensaje del último error de esa fila
  corriendo: false,
  frenar: false,
  gate: null,         // resolución de la pausa "revisar cada fila"
  fotos: new Map(),   // nombre en minúsculas -> File
  nombreJson: '',
};

const vnaEl = (id) => document.getElementById(id);
const vnaPendientes = () => VNA_ESTADO.filas.filter((f) => !VNA_ESTADO.hechas.has(f.id));

function vnaMostrar(texto) {
  const e = vnaEl('vna3-estado');
  if (e) e.textContent = texto;
}

const vnaEsc = (s) => String(s == null ? '' : s).replace(/[&<>"]/g, (c) =>
  ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);

const VNA_CSS = `
#vna3-panel{position:fixed;top:8px;left:8px;width:min(340px,94vw);height:calc(100vh - 16px);min-width:260px;min-height:140px;max-width:98vw;max-height:calc(100vh - 16px);
  resize:both;z-index:99999;overflow:auto;display:none;
  background:#f4f6f3;color:#1c231f;font:13px/1.35 'IBM Plex Sans',system-ui,sans-serif;border-radius:12px;padding:14px;
  box-shadow:0 8px 30px rgba(0,0,0,.35);box-sizing:border-box;border:1px solid #d3d8cd}
@media (prefers-color-scheme: dark){#vna3-panel{background:#151b16;color:#e7ede6;border-color:#374035}}
#vna3-panel *{box-sizing:border-box}
#vna3-panel .eyebrow{text-transform:uppercase;letter-spacing:.09em;font-size:11px;font-weight:600;color:#0f6e5c}
#vna3-panel h1{margin:2px 0 8px;font-size:18px;font-weight:700}
#vna3-panel .card{background:#fff;border:1px solid #d3d8cd;border-radius:10px;padding:10px;margin-bottom:10px}
@media (prefers-color-scheme: dark){#vna3-panel .card{background:#1c231e;border-color:#374035}
  #vna3-panel pre.estado,#vna3-panel .dropzone,#vna3-panel .hint,#vna3-panel th{color:#cdd6cb!important}}
#vna3-panel .card h2{margin:0 0 6px;font-size:13px;font-weight:600}
#vna3-panel .hint{font-size:11px;color:#8a9689}
#vna3-panel .dropzone{border:1.5px dashed #d3d8cd;border-radius:8px;padding:12px;text-align:center;color:#5c6b5e;display:block;cursor:pointer;font-size:12px}
#vna3-panel .dropzone:hover{border-color:#0f6e5c;background:#e2f1ec}
#vna3-panel .fname{margin-top:4px;font-weight:600;font-size:11.5px;word-break:break-all}
#vna3-panel button{font:inherit;font-size:12px;font-weight:600;padding:6px 10px;border-radius:7px;border:1px solid #d3d8cd;background:#eaede6;color:#1c231f;cursor:pointer;margin:2px}
#vna3-panel button.primary{background:#0f6e5c;border-color:#0f6e5c;color:#fff}
#vna3-panel button.danger{color:#a3352a}
#vna3-panel button:disabled{opacity:.45;cursor:not-allowed}
#vna3-panel label.check{display:flex;gap:6px;align-items:center;font-size:12px;margin:3px 0}
#vna3-panel table{border-collapse:collapse;width:100%;font-size:11.5px}
#vna3-panel th{text-align:left;font-size:10px;text-transform:uppercase;color:#5c6b5e;padding:4px;border-bottom:1px solid #d3d8cd}
#vna3-panel td{padding:4px;border-bottom:1px solid #d3d8cd;vertical-align:top}
#vna3-panel .table-wrap{max-height:max(230px,34vh);overflow:auto;border:1px solid #d3d8cd;border-radius:8px}
#vna3-panel .pill{display:inline-block;padding:1px 7px;border-radius:100px;font-size:10px;font-weight:600;border:1px solid transparent}
#vna3-panel .pill.ok{background:#e0f3e2;color:#1e6b34;border-color:#b7ddb9}
#vna3-panel .pill.warn{background:#fdf1d6;color:#8a5a09;border-color:#f0d693}
#vna3-panel .pill.err{background:#fbe4e1;color:#a3352a;border-color:#f0b7af}
#vna3-panel pre.estado{margin:0;white-space:pre-wrap;font:12px/1.4 'IBM Plex Mono',monospace;color:#5c6b5e;overflow:visible}
#vna3-panel .pausa{display:none;gap:6px;align-items:center;flex-wrap:wrap;padding:6px;border:1px dashed #0f6e5c;border-radius:8px;background:#e2f1ec}
#vna3-panel .cabecera{display:flex;justify-content:space-between;align-items:center;gap:6px;margin-bottom:6px}
#vna3-panel.mini{height:auto!important;width:min(260px,94vw)!important;min-height:0;padding:8px;resize:none}
#vna3-panel.mini > :not(.cabecera){display:none}
#vna3-panel.mini .cabecera{margin-bottom:0}
#vna3-panel .cabecera a{font-size:12px;font-weight:600;background:#0f6e5c;color:#fff;text-decoration:none;white-space:nowrap;padding:6px 9px;border-radius:7px}
#vna3-panel .cabecera > span{white-space:nowrap}
#vna3-lanzador{position:fixed;left:12px;bottom:12px;z-index:99999;font:600 12px 'IBM Plex Sans',system-ui,sans-serif;
  background:#0f6e5c;color:#fff;border:0;border-radius:999px;padding:8px 14px;cursor:pointer;box-shadow:0 4px 14px rgba(0,0,0,.3)}
#vna3-lanzador.aviso{background:#a3352a}
`;

function vnaInstalarCss() {
  if (vnaEl('vna3-css')) return;
  const s = document.createElement('style');
  s.id = 'vna3-css';
  s.textContent = VNA_CSS;
  document.head.appendChild(s);
}

// ---------- Tabla y estado ----------

// [clase, texto, detalle] para la tabla
function vnaEstadoFila(f) {
  if (VNA_ESTADO.omitidas.has(f.id)) return ['warn', 'omitida', VNA_ESTADO.errores.get(f.id) || ''];
  if (VNA_ESTADO.hechas.has(f.id)) return ['ok', 'cargada', ''];
  if (VNA_ESTADO.errores.has(f.id)) return ['err', 'error', VNA_ESTADO.errores.get(f.id)];
  const falta = [];
  if (f.fotos.length && !VNA_ESTADO.fotos.size) falta.push('carpeta de fotos');
  else if (f.fotos.some((n) => !VNA_ESTADO.fotos.has(n.toLowerCase()))) falta.push('fotos');
  if (vnaLlevaInfractor(f) && !f.infractor) falta.push('infractor');
  if (vnaLlevaInfractor(f) && !f.accion) falta.push('acción');
  if (falta.length) return ['warn', 'falta ' + falta.join(', '), ''];
  return ['ok', 'lista', ''];
}

function vnaRenderTabla() {
  const t = vnaEl('vna3-tbody');
  if (!t) return;
  if (!VNA_ESTADO.filas.length) {
    t.innerHTML = '<tr><td colspan="6">Elegí el Excel que bajaste del conversor.</td></tr>';
  } else {
    t.innerHTML = VNA_ESTADO.filas.map((f, i) => {
      const e = vnaEstadoFila(f);
      const fecha = f.fecha.toLocaleDateString('es-AR') + ' ' + f.fecha.toLocaleTimeString('es-AR', { hour: '2-digit', minute: '2-digit' });
      return `<tr><td>${i + 1}</td><td>${vnaEsc(fecha)}</td><td>${vnaEsc(f.direccion)}</td>` +
        `<td>${vnaEsc(f.tipo)}</td><td>${vnaEsc(f.subclasif)}</td>` +
        `<td><span class="pill ${e[0]}" title="${vnaEsc(e[2])}">${vnaEsc(e[1])}</span></td></tr>`;
    }).join('');
  }
  vnaActualizarBotones();
}

// Filas que vinieron sin infractor o sin acción: se elige una vez para todas, en vez de frenar en cada una.
// No toca las que ya traían el dato ni las que tienen comprobación o intimación (piden infractor identificado).
const VNA_FALTANTES = [
  { campo: 'infractor', titulo: 'no dicen si el infractor se identificó', opciones: VNA_INFRACTOR, vale: (f) => !f.comprobacion && !f.intimacion },
  { campo: 'accion', titulo: 'no dicen qué se hizo', opciones: ['Disuasión', 'Desalojo'], vale: (f) => f.tipo === 'No secuestro' && !vnaAccionDeTexto(f.texto || '').length },
];
function vnaRenderFaltantes() {
  const card = vnaEl('vna3-faltantes');
  if (!card) return;
  const partes = VNA_FALTANTES.map((d) => {
    const filas = VNA_ESTADO.filas.filter((f) => vnaLlevaInfractor(f) && !f[d.campo] && d.vale(f));
    return { ...d, filas };
  }).filter((d) => d.filas.length);
  card.style.display = partes.length ? '' : 'none';
  const lista = card.querySelector('div');
  lista.textContent = '';
  partes.forEach((d) => {
    const l = document.createElement('label');
    l.style.cssText = 'display:block;font-size:12px;margin:4px 0';
    l.textContent = `${d.filas.length} fila(s) ${d.titulo}. Poner en todas: `;
    const s = document.createElement('select');
    s.dataset.campo = d.campo;
    ['', ...d.opciones].forEach((o) => s.add(new Option(o || 'elegir en cada una', o)));
    s.addEventListener('change', () => {
      d.filas.forEach((f) => { if (!VNA_ESTADO.hechas.has(f.id)) f[d.campo] = s.value; });
      vnaRenderTabla();
    });
    l.appendChild(s);
    lista.appendChild(l);
  });
}

// Dice, antes de empezar, si la carga va a frenar en cada fila y por qué.
function vnaRenderModo() {
  const e = vnaEl('vna3-modo');
  if (!e) return;
  e.textContent = !vnaEl('vna3-enviar').checked
    ? 'Con ENVIAR sin tildar frena en cada fila, para que guardes el borrador.'
    : vnaEl('vna3-revisar').checked ? 'Frena en cada fila antes de enviar.'
      : 'Envía sola. Frena solo si hay algo para corregir o si es un acta.';
}

function vnaActualizarBotones() {
  const hay = vnaPendientes().length > 0;
  const libre = !VNA_ESTADO.corriendo;
  const set = (id, v) => { const e = vnaEl(id); if (e) e.disabled = v; };
  set('vna3-siguiente', !hay || !libre);
  set('vna3-todas', !hay || !libre);
  set('vna3-saltar', !hay || !libre);
  set('vna3-frenar', !VNA_ESTADO.corriendo);
}

// ---------- Carga ----------

// Abre un formulario nuevo: sale a la lista y vuelve (así se limpia lo que quedó cargado).
async function vnaNuevoFormulario() {
  for (let intento = 1; intento <= 2; intento++) {
    location.hash = '#/app/lista';
    await vnaSleep(intento === 1 ? 800 : 2000);
    location.hash = '#/app/nuevo/37';
    const ok = await vnaEsperar(() => vnaForm() && vnaEtiquetas().length > 3, intento === 1 ? 15000 : 25000);
    if (ok) { await vnaSleep(500); return; }
  }
  throw new Error('No se abrió el formulario nuevo');
}

// Muestra u oculta el panel. Oculto, queda el botón VNA (en rojo si hay algo que revisar).
function vnaMostrarPanel(v) {
  const p = vnaEl('vna3-panel');
  const l = vnaEl('vna3-lanzador');
  if (p) p.style.display = v ? 'block' : 'none';
  if (l) l.style.display = v ? 'none' : 'block';
}

// Pausa la corrida hasta que el usuario elija. conError: ofrece Reintentar y no Continuar.
function vnaPausa(texto, conError = false) {
  return new Promise((ok) => {
    VNA_ESTADO.gate = ok;
    vnaMostrar(texto);
    vnaEl('vna3-continuar').style.display = conError ? 'none' : '';
    vnaEl('vna3-reintentar').style.display = conError ? '' : 'none';
    vnaEl('vna3-hecha').style.display = conError ? '' : 'none';
    vnaEl('vna3-pausa').style.display = 'flex';
    vnaMostrarPanel(true); // en la pausa hay que ver los botones
    setTimeout(() => vnaEl('vna3-pausa').scrollIntoView({ block: 'start' }), 50);
    vnaEl('vna3-panel')?.classList.remove('mini'); // y el panel no puede quedar minimizado
  });
}

function vnaResolverPausa(valor) {
  if (!VNA_ESTADO.gate) return;
  const g = VNA_ESTADO.gate;
  VNA_ESTADO.gate = null;
  vnaEl('vna3-pausa').style.display = 'none';
  g(valor);
}

// ---------- La misma foto, aunque el archivo no sea idéntico ----------

// Miniatura gris de 32x32 sin brillo ni contraste. Reenviar por WhatsApp achica y recomprime la foto: el archivo cambia, la miniatura casi no.
const vnaMiniaturas = new WeakMap();
async function vnaMiniatura(archivo) {
  if (vnaMiniaturas.has(archivo)) return vnaMiniaturas.get(archivo);
  let mini = null;
  try {
    const img = await createImageBitmap(archivo);
    const LADO = 32;
    const c = document.createElement('canvas');
    const g = c.getContext('2d', { willReadFrequently: true });
    // Primero a 256 y después promedio de 8x8: achicar de una vez deja ruido.
    c.width = c.height = LADO * 8;
    g.imageSmoothingQuality = 'high';
    g.drawImage(img, 0, 0, c.width, c.height);
    const d = g.getImageData(0, 0, c.width, c.height).data;
    const v = new Float64Array(LADO * LADO);
    for (let i = 0; i < d.length; i += 4) {
      const p = i / 4;
      const x = Math.floor((p % c.width) / 8);
      const y = Math.floor(p / c.width / 8);
      v[y * LADO + x] += (0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2]) / 64;
    }
    const media = v.reduce((a, b) => a + b, 0) / v.length;
    const desvio = Math.sqrt(v.reduce((a, b) => a + (b - media) ** 2, 0) / v.length);
    // Una foto casi lisa (toda negra) no alcanza para comparar.
    if (desvio >= 3) mini = { proporcion: img.width / img.height, v: v.map((x) => (x - media) / desvio) };
    img.close();
  } catch (e) { /* no se puede abrir como imagen: solo vale si el archivo es idéntico */ }
  vnaMiniaturas.set(archivo, mini);
  return mini;
}

async function vnaMismaFoto(a, b) {
  if (a === b) return true;
  if (a.size === b.size) {
    const [x, y] = (await Promise.all([a.arrayBuffer(), b.arrayBuffer()])).map((z) => new Uint8Array(z));
    if (x.every((n, i) => n === y[i])) return true;
  }
  const [m, n] = [await vnaMiniatura(a), await vnaMiniatura(b)];
  if (!m || !n || Math.abs(m.proporcion / n.proporcion - 1) > 0.02) return false;
  return m.v.reduce((s, x, i) => s + x * n.v[i], 0) / m.v.length >= VNA_FOTO_IGUAL;
}
const VNA_FOTO_IGUAL = 0.995; // parecido de 0 a 1: exigente, para no confundir dos fotos distintas del mismo lugar

// Número de la fila ya cargada que es el mismo reporte (mismos datos y al menos una foto en común), o 0.
async function vnaRepetidaDe(fila) {
  const archivos = (f) => f.fotos.map((n) => VNA_ESTADO.fotos.get(n.toLowerCase())).filter(Boolean);
  for (const [i, otra] of VNA_ESTADO.filas.entries()) {
    if (otra === fila || !VNA_ESTADO.hechas.has(otra.id) || VNA_ESTADO.omitidas.has(otra.id) || !vnaMismosDatos(fila, otra)) continue;
    for (const a of archivos(fila)) for (const b of archivos(otra)) if (await vnaMismaFoto(a, b)) return i + 1;
  }
  return 0;
}

// Carga una fila. Devuelve 'ok', 'omitida' o 'frenada'.
async function vnaUnaFila(fila) {
  const numero = VNA_ESTADO.filas.indexOf(fila) + 1;
  const nombre = `Fila ${numero} de ${VNA_ESTADO.filas.length} (reporte ${fila.id})`;
  // Sin el dato del infractor se carga todo lo demás y se elige a mano en la pausa.
  const errores = vnaValidarFila(fila, new Set(VNA_ESTADO.fotos.keys()))
    .filter((e) => e !== VNA_FALTA_RECLAMO && !(e === VNA_FALTA_INFRACTOR && !fila.comprobacion && !fila.intimacion));
  if (errores.length) {
    // Dato faltante o mal cargado en la tabla: no es un error del script, no se registra.
    const e = new Error(`${nombre}: ${errores.join(' | ')}`);
    e.validacion = true;
    throw e;
  }
  if (fila.acta && VNA_ESTADO.actas.has(vnaActaClave(fila.acta))) {
    throw new Error(`${nombre}: el acta ${fila.acta} ya se guardó o envió desde este navegador. ` +
      'No se vuelve a cargar. Si realmente hay que cargarla, tocá "Olvidar cargadas".');
  }

  vnaMostrar(`${nombre}: cargando…`);
  vnaAlPaso = (campo) => vnaMostrar(`${nombre}: cargando… (${campo})`);
  const { direccion, correccion, completada, avisos, resumen } = await vnaCargarFila(fila, VNA_ESTADO.fotos);
  VNA_ESTADO.cambios.set(fila.id, { correccion, completada });
  const delConversor = vnaAvisosQueFrenan(fila);
  if (delConversor.length) avisos.unshift('Del conversor: ' + delConversor.join(' · '));
  const repetida = await vnaRepetidaDe(fila);
  if (repetida) avisos.unshift(`Posible duplicado de la fila ${repetida}: misma dirección, mismos datos y misma foto`);
  if (avisos.length) vnaRegistrarError(fila, avisos.join(' | '));

  // Un secuestro nunca lo envía el script: lo termina y lo envía la persona.
  const esActa = fila.accion === 'Labrar acta';
  const enviar = vnaEl('vna3-enviar').checked && !esActa;
  if (vnaEl('vna3-revisar').checked || !enviar || avisos.length) {
    // Primero el motivo y qué hacer; el detalle de lo cargado va después, para que no se confunda con un error.
    const motivo = avisos.length ? `FRENA POR ESTO:\n${avisos.map((a) => `⚠ ${a}`).join('\n')}`
      : esActa ? 'FRENA porque es un acta: la terminás y la enviás vos.'
        : !enviar ? 'FRENA porque ENVIAR no está tildado: el borrador se guarda a mano.' : 'FRENA porque está tildado "Revisar cada fila".';
    const revisar = (repetida ? 'Si es repetida, tocá OMITIR FILA. Si no, ' : '') +
      (avisos.length > (repetida ? 1 : 0) ? 'corregilo en el formulario de SISEP' : 'revisá el formulario');
    const queHacer = enviar ? `${revisar} y tocá CONTINUAR para ENVIAR.`
      : `${revisar} y GUARDÁ el borrador en SISEP. Recién después tocá CONTINUAR: si no guardaste, la fila se pierde.`;
    let extra = '';
    for (;;) {
      const v = await vnaPausa(`${extra}${motivo}\n\nQUÉ HACER: ${queHacer[0].toUpperCase() + queHacer.slice(1)}\n\n${nombre}, completada así:\nDirección: ${direccion}\n` +
        `${correccion ? `Dirección corregida: ${correccion}\n` : ''}${resumen}` +
        (vnaHoraDudosa(fila) ? '\nPara mirar: hora dudosa, se mandaron varias direcciones en el mismo minuto.' : ''));
      if (v === 'frenar') return 'frenada';
      if (v === 'omitir') { VNA_ESTADO.hechas.add(fila.id); VNA_ESTADO.omitidas.add(fila.id); return 'omitida'; }
      const faltan = enviar ? vnaObligatoriosPendientes(fila.fotos.length) : [];
      if (!faltan.length) break;
      extra = `⛔ No se envía todavía. Falta: ${faltan.join(', ')}\n\n`;
    }
  }
  if (enviar) {
    // Si ya lo enviaste vos durante la pausa, el formulario ya no está: no hay nada más que enviar.
    if (vnaForm()) await vnaEnviar();
    vnaRegistrarActa(fila.acta); // registrada antes de cualquier otro paso que pueda fallar
    await vnaSleep(1500);
    // Si SISEP pide una confirmación (botón Confirmar / Aceptar / Sí), se responde a mano antes de seguir.
    const confirmacion = () => Array.from(document.querySelectorAll('button'))
      .some((b) => b.offsetParent !== null && /^(confirmar|aceptar|s[ií])$/i.test(b.textContent.trim()));
    if (confirmacion()) {
      await vnaPausa(`${nombre}: se tocó ENVIAR y SISEP pide confirmación. Confirmala a mano y tocá CONTINUAR.`);
    }
    // Si el formulario sigue abierto, no se sabe si se envió: decide la persona. Nunca se reintenta solo.
    if (!(await vnaEsperar(() => !vnaForm(), 12000))) {
      const v = await vnaPausa(`${nombre}: se tocó ENVIAR pero el formulario sigue abierto. Fijate en SISEP si quedó enviada. ` +
        'Si se envió, tocá CONTINUAR. Si no, enviala a mano o tocá OMITIR.');
      if (v === 'frenar') return 'frenada';
      if (v === 'omitir') { VNA_ESTADO.hechas.add(fila.id); VNA_ESTADO.omitidas.add(fila.id); return 'omitida'; }
    }
  } else vnaRegistrarActa(fila.acta);
  VNA_ESTADO.hechas.add(fila.id);
  VNA_ESTADO.errores.delete(fila.id);
  VNA_ESTADO.cargadas.add(vnaHuella(fila));
  vnaGuardarCargadas(VNA_ESTADO.cargadas);
  const resultado = enviar ? '\nEnviado.' : '';
  vnaMostrar(`${nombre}: OK\nDirección: ${direccion}${resultado}`);
  return 'ok';
}

// Carga una fila; si falla, la registra y frena la corrida hasta que el usuario decida.
// Devuelve 'ok' | 'omitida' | 'reintentar' | 'frenada'.
async function vnaFilaSegura(fila) {
  try {
    return await vnaUnaFila(fila);
  } catch (e) {
    const numero = VNA_ESTADO.filas.indexOf(fila) + 1;
    VNA_ESTADO.errores.set(fila.id, e.message);
    if (!e.validacion) vnaRegistrarError(fila, e.message);
    // El formulario queda como estaba: podés corregir la fila a mano (dirección, guardar o enviar).
    const v = await vnaPausa(`ERROR en fila ${numero} (reporte ${fila.id}):\n${e.message}\n\n` +
      'Corregila a mano en el formulario y tocá "Lo completé a mano: seguir". ' +
      'Reintentar: vuelve a cargar la fila desde un formulario nuevo (se pierde lo que hayas hecho a mano). ' +
      'Omitir: deja la fila sin cargar. Frenar: corta la corrida.', true);
    if (v === 'hecha') {
      VNA_ESTADO.hechas.add(fila.id);
      VNA_ESTADO.errores.delete(fila.id);
      VNA_ESTADO.cargadas.add(vnaHuella(fila));
      vnaGuardarCargadas(VNA_ESTADO.cargadas);
      return 'ok';
    }
    if (v === 'reintentar') return 'reintentar';
    if (v === 'omitir') {
      VNA_ESTADO.hechas.add(fila.id);
      VNA_ESTADO.omitidas.add(fila.id);
      return 'omitida';
    }
    return 'frenada';
  }
}

// Al terminar: cada dirección que el script corrigió (cómo estaba → cómo quedó) y los nombres que completó.
function vnaResumenDirecciones() {
  const corregidas = [];
  const completadas = new Map();
  VNA_ESTADO.filas.forEach((f, i) => {
    const c = VNA_ESTADO.cambios.get(f.id);
    if (!c || !VNA_ESTADO.hechas.has(f.id) || VNA_ESTADO.omitidas.has(f.id)) return;
    if (c.correccion) corregidas.push(`fila ${i + 1}: ${c.correccion}`);
    else if (c.completada) completadas.set(c.completada, [...(completadas.get(c.completada) || []), i + 1]);
  });
  return (corregidas.length ? `\nDirecciones corregidas (${corregidas.length}):\n${corregidas.join('\n')}` : '') +
    (completadas.size ? `\nCalles escritas incompletas:\n${[...completadas].map(([k, v]) => `${k} (filas ${v.join(', ')})`).join('\n')}` : '');
}

async function vnaCorrer(soloUna) {
  if (VNA_ESTADO.corriendo) return;
  if (!vnaPendientes().length) { vnaMostrar('Terminaron las filas.'); return; }
  const cantidad = soloUna ? 1 : vnaPendientes().length;
  const enviar = vnaEl('vna3-enviar').checked;
  if (enviar) {
    // Envío real: se pide confirmación aunque sea una sola fila.
    if (!confirm(`ENVÍO REAL: hasta ${cantidad} reporte(s) se ENVÍAN a SISEP. No se puede deshacer desde el script. ¿Seguir?`)) return;
  } else if (!soloUna && !confirm(`Se completan ${cantidad} fila(s) en el formulario ` +
    `sin enviar (revisás y guardás cada una a mano). ¿Seguir?`)) return;

  VNA_ESTADO.corriendo = true;
  VNA_ESTADO.frenar = false;
  vnaActualizarBotones();
  try {
    await vnaNuevoFormulario();
    let fila = vnaPendientes()[0];
    while (fila && !VNA_ESTADO.frenar) {
      const r = await vnaFilaSegura(fila);
      vnaRenderTabla();
      if (r === 'frenada') break;
      if (r === 'reintentar') { await vnaNuevoFormulario(); continue; }
      if (soloUna) break;
      await vnaNuevoFormulario();
      fila = vnaPendientes()[0];
    }
    const conError = VNA_ESTADO.errores.size;
    const dudosas = VNA_ESTADO.filas.map((f, i) => (VNA_ESTADO.hechas.has(f.id) && !VNA_ESTADO.omitidas.has(f.id) && vnaHoraDudosa(f) ? i + 1 : 0)).filter(Boolean);
    const resumen = (conError ? ` Filas con error: ${conError} (ver la tabla).` : '') +
      vnaResumenDirecciones() +
      (dudosas.length ? `\nPara mirar, cargadas con hora dudosa (${dudosas.length}): filas ${dudosas.join(', ')}.` : '');
    if (VNA_ESTADO.frenar) vnaMostrar('Corrida frenada. Seguí con "Cargar siguiente fila".' + resumen);
    else if (!vnaPendientes().length) vnaMostrar('Terminaron las filas.' + resumen);
    else vnaMostrar('Corrida terminada.' + resumen);
  } catch (e) {
    vnaEl('vna3-lanzador')?.classList.add('aviso'); // el botón VNA queda en rojo aunque el panel esté oculto
    vnaRegistrarError(null, 'La corrida se detuvo: ' + e.message);
    vnaMostrar(`ERROR: ${e.message}\nLa corrida se detuvo. Corregí el formulario y volvé a tocar "Cargar todas".`);
  } finally {
    VNA_ESTADO.corriendo = false;
    VNA_ESTADO.frenar = false;
    vnaResolverPausa('frenar');
    vnaRenderTabla();
  }
}

// ---------- Panel ----------

function vnaCrearPanel() {
  if (vnaEl('vna3-panel')) return;
  vnaInstalarCss();
  const p = document.createElement('div');
  p.id = 'vna3-panel';
  p.innerHTML =
    '<div class="cabecera"><a id="vna3-conversor" href="' + VNA_CONVERSOR + '" target="_blank" rel="noopener">Abrir el conversor</a>' +
      '<span>' +
      '<button id="vna3-comprimir" class="small">Minimizar</button> ' +
      '<button id="vna3-ocultar" class="small">Ocultar</button></span></div>' +
    '<h1>Carga desde el Excel <small style="font-size:11px;font-weight:400;opacity:.6">v' + VNA_VERSION + '</small></h1>' +
    '<div class="card"><h2>1 · Excel del conversor</h2>' +
      '<input type="file" id="vna3-json" accept=".xlsx,.xls,.json" style="width:100%">' +
      '<div class="hint" id="vna3-json-nombre"></div></div>' +
    '<div class="card"><h2>2 · Carpeta de fotos</h2>' +
      '<label class="dropzone" for="vna3-fotos">Elegí la CARPETA con las fotos del chat<div class="fname" id="vna3-fotos-n"></div>' +
      '<input type="file" id="vna3-fotos" webkitdirectory multiple style="display:none"></label></div>' +
    '<div class="card" id="vna3-faltantes" style="display:none;border-color:#b7791f"><h2>Faltan datos en el Excel</h2><div></div></div>' +
    '<div class="card"><h2>Filas</h2><div class="table-wrap"><table>' +
      '<thead><tr><th>#</th><th>Fecha</th><th>Dirección</th><th>Tipo</th><th>Qué encontré</th><th>Estado</th></tr></thead>' +
      '<tbody id="vna3-tbody"></tbody></table></div></div>' +
    '<div class="card"><h2>Carga en SISEP</h2>' +
      '<label class="check"><input type="checkbox" id="vna3-enviar"> ENVIAR (carga real)</label>' +
      '<label class="check"><input type="checkbox" id="vna3-revisar" checked> Revisar cada fila antes de seguir</label>' +
      '<div class="hint" id="vna3-modo"></div>' +
      '<div>' +
        '<button id="vna3-siguiente" class="primary" disabled>Cargar siguiente fila</button>' +
        '<button id="vna3-todas" class="primary" disabled>Cargar todas</button>' +
        '<button id="vna3-saltar" disabled>Saltar fila</button>' +
        '<button id="vna3-frenar" class="danger" disabled>Frenar</button></div>' +
      '<div><button id="vna3-olvidar" class="danger">Olvidar cargadas (cargar todo de nuevo)</button> ' +
      '<button id="vna3-registro">📄 Registro de errores</button></div>' +
      '<div id="vna3-pausa" class="pausa"><button id="vna3-continuar" class="primary">Continuar</button>' +
        '<button id="vna3-hecha" class="primary" style="display:none">Lo completé a mano: seguir</button>' +
        '<button id="vna3-reintentar" class="primary" style="display:none">Reintentar fila</button>' +
        '<button id="vna3-omitir">Omitir fila</button></div>' +
      '<pre class="estado" id="vna3-estado">Elegí el Excel y la carpeta de fotos.</pre></div>';
  document.body.appendChild(p);

  // Botón flotante: el panel empieza oculto para no tapar el formulario.
  const lanzador = document.createElement('button');
  lanzador.id = 'vna3-lanzador';
  lanzador.textContent = 'VNA 3 ▸';
  lanzador.addEventListener('click', () => vnaMostrarPanel(true));
  document.body.appendChild(lanzador);
  vnaEl('vna3-ocultar').addEventListener('click', () => vnaMostrarPanel(false));

  // Minimizar: deja solo la barra del título. Se recuerda entre cargas; un error o una pausa lo vuelve a abrir.
  const aplicarMini = (v) => {
    vnaEl('vna3-panel').classList.toggle('mini', v);
    vnaEl('vna3-comprimir').textContent = v ? 'Expandir' : 'Minimizar';
    try { localStorage.setItem('vna_mini_v1', v ? '1' : '0'); } catch (e) { /* sin almacenamiento */ }
  };
  vnaEl('vna3-comprimir').addEventListener('click', () => aplicarMini(!vnaEl('vna3-panel').classList.contains('mini')));
  try { if (localStorage.getItem('vna_mini_v1') === '1') aplicarMini(true); } catch (e) { /* sin almacenamiento */ }

  // Tamaño: se cambia arrastrando la esquina inferior derecha del panel. Se recuerda entre cargas;
  // doble clic en el título lo devuelve al tamaño original.
  const LS_TAM = 'vna_tam_v1';
  const aplicarTam = (w, h) => {
    const ancho = Math.min(Math.max(w, 260), window.innerWidth - 16);
    const alto = Math.min(Math.max(h, 140), window.innerHeight - 16);
    p.style.width = ancho + 'px';
    p.style.height = alto + 'px';
  };
  try {
    const t = JSON.parse(localStorage.getItem(LS_TAM) || 'null');
    if (t && t.w && t.h) aplicarTam(t.w, t.h);
  } catch (e) { /* sin almacenamiento */ }
  let temporizador = null;
  if (typeof ResizeObserver !== 'undefined') {
    new ResizeObserver(() => {
      if (p.classList.contains('mini') || !p.offsetWidth) return; // minimizado u oculto: no es un tamaño elegido
      clearTimeout(temporizador);
      temporizador = setTimeout(() => {
        try { localStorage.setItem(LS_TAM, JSON.stringify({ w: Math.round(p.offsetWidth), h: Math.round(p.offsetHeight) })); } catch (e) { /* sin almacenamiento */ }
      }, 300);
    }).observe(p);
  }
  p.querySelector('h1').title = 'Doble clic: tamaño original. Arrastrá la esquina inferior derecha para agrandar o achicar.';
  p.querySelector('h1').addEventListener('dblclick', () => {
    p.style.width = '';
    p.style.height = '';
    try { localStorage.removeItem(LS_TAM); } catch (e) { /* sin almacenamiento */ }
  });

  vnaEl('vna3-json').addEventListener('change', async (ev) => {
    const archivo = ev.target.files[0];
    if (!archivo) return;
    try {
      let filas;
      let afuera = 0;
      let chat = '';
      if (/\.json$/i.test(archivo.name)) {
        const obj = JSON.parse(await archivo.text());
        filas = vnaFilasDesdeJson(obj);
        afuera = obj.filas.length - filas.length;
        chat = obj.chat || '';
      } else {
        if (typeof XLSX === 'undefined') throw new Error('falta la librería de Excel: instalá el script con Tampermonkey');
        const wb = XLSX.read(await archivo.arrayBuffer(), { type: 'array', cellDates: true });
        const objs = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '', raw: true });
        filas = vnaFilasDesdeHoja(objs, XLSX.SSF);
        afuera = objs.length - filas.length;
      }
      filas.forEach(vnaDesdeOficio);
      filas.forEach(vnaCompletarAccion);
      VNA_ESTADO.filas = filas;
      // Las que ya se cargaron en este navegador quedan como cargadas y no se repiten.
      VNA_ESTADO.hechas = new Set(filas.filter((f) => VNA_ESTADO.cargadas.has(vnaHuella(f))).map((f) => f.id));
      VNA_ESTADO.omitidas = new Set();
      VNA_ESTADO.errores = new Map();
      VNA_ESTADO.cambios = new Map();
      VNA_ESTADO.nombreJson = archivo.name;
      vnaEl('vna3-json-nombre').textContent = `${archivo.name} · ${VNA_ESTADO.filas.length} filas a cargar` +
        (afuera ? ` · ${afuera} NO se cargan (ver el motivo en el conversor)` : '') + (chat ? ` · chat ${chat}` : '');
      vnaRenderFaltantes();
      vnaMostrar(VNA_ESTADO.filas.length ? 'Listo. Elegí la carpeta de fotos y cargá.' : 'El archivo no tiene filas para cargar.');
      vnaRenderTabla();
    } catch (e) {
      vnaMostrar('No pude leer el archivo: ' + e.message);
    }
  });

  vnaEl('vna3-fotos').addEventListener('change', (ev) => {
    VNA_ESTADO.fotos = new Map();
    Array.from(ev.target.files)
      .filter((f) => /\.(jpe?g|png|webp|heic|gif)$/i.test(f.name))
      .forEach((f) => VNA_ESTADO.fotos.set(f.name.toLowerCase(), f));
    vnaEl('vna3-fotos-n').textContent = `${VNA_ESTADO.fotos.size} fotos`;
    vnaRenderTabla();
  });

  ['vna3-enviar', 'vna3-revisar'].forEach((id) => vnaEl(id).addEventListener('change', vnaRenderModo));
  vnaRenderModo();
  vnaEl('vna3-siguiente').addEventListener('click', () => vnaCorrer(true));
  vnaEl('vna3-todas').addEventListener('click', () => vnaCorrer(false));
  vnaEl('vna3-saltar').addEventListener('click', () => {
    const f = vnaPendientes()[0];
    if (VNA_ESTADO.corriendo || !f) return;
    VNA_ESTADO.hechas.add(f.id);
    VNA_ESTADO.omitidas.add(f.id);
    vnaMostrar(`Saltada: reporte ${f.id}.`);
    vnaRenderTabla();
  });
  vnaEl('vna3-frenar').addEventListener('click', () => {
    VNA_ESTADO.frenar = true;
    vnaResolverPausa('frenar');
    vnaMostrar('Frenando después de la fila en curso…');
  });
  vnaEl('vna3-olvidar').addEventListener('click', () => {
    if (VNA_ESTADO.corriendo) return;
    if (!confirm('Se olvidan las filas ya cargadas en este navegador. La próxima carga vuelve a cargar TODAS. ¿Seguir?')) return;
    VNA_ESTADO.cargadas = new Set();
    vnaGuardarCargadas(VNA_ESTADO.cargadas);
    VNA_ESTADO.actas = new Set();
    vnaGuardarActas(VNA_ESTADO.actas);
    VNA_ESTADO.hechas = new Set();
    VNA_ESTADO.omitidas = new Set();
    VNA_ESTADO.errores = new Map();
    vnaMostrar('Se olvidaron las cargadas. "Cargar todas" vuelve a cargar todo.');
    vnaRenderTabla();
  });
  vnaEl('vna3-registro').addEventListener('click', () => {
    const actual = vnaUrlRegistro();
    const v = prompt('Dirección de la planilla de errores (aplicación web de Apps Script).\nVacía = no registrar.', actual);
    if (v === null) return;
    try { localStorage.setItem(VNA_LS_REGISTRO, v.trim()); } catch (e) { /* sin almacenamiento */ }
    if (vnaUrlRegistro()) {
      vnaRegistrarError({ id: 0, operativo: 'PRUEBA', direccion: 'Prueba de conexión' }, 'Prueba de conexión: si ves esta fila en la planilla, el registro funciona.');
      vnaMostrar('Registro configurado. Se envió una fila de prueba a la planilla.');
    } else vnaMostrar('Registro de errores desactivado.');
  });
  vnaEl('vna3-continuar').addEventListener('click', () => vnaResolverPausa('continuar'));
  vnaEl('vna3-reintentar').addEventListener('click', () => vnaResolverPausa('reintentar'));
  vnaEl('vna3-hecha').addEventListener('click', () => vnaResolverPausa('hecha'));
  vnaEl('vna3-omitir').addEventListener('click', () => vnaResolverPausa('omitir'));
  vnaRenderTabla();
}

// El script anterior (v2) puede seguir instalado: se tapa su panel para que no trabajen los dos a la vez.
function vnaTaparViejo() {
  if (vnaEl('vna3-tapar')) return;
  const s = document.createElement('style');
  s.id = 'vna3-tapar';
  s.textContent = '#vna-panel,#vna-lanzador{display:none!important}';
  document.head.appendChild(s);
}

// SISEP cambia de pantalla sin recargar la página y sin avisar (ni 'hashchange' ni 'popstate'): el botón se pone
// en todas las pantallas de Formularios y se controla cada un segundo que siga ahí.
let vnaNodos = [];
function vnaIniciar() {
  if (!document.body) return;
  vnaTaparViejo();
  if (!vnaNodos.length) {
    if (vnaEl('vna3-panel')) return; // ya lo puso otra copia del script
    vnaCrearPanel();
    vnaNodos = [vnaEl('vna3-panel'), vnaEl('vna3-lanzador')];
    return;
  }
  vnaInstalarCss();
  // Se vuelve a poner el mismo panel, con sus filas y su pausa, si SISEP lo sacó de la página.
  vnaNodos.forEach((n) => { if (!n.isConnected) document.body.appendChild(n); });
}

vnaIniciar();
setInterval(vnaIniciar, 1000);

})();
