/** @OnlyCurrentDoc */
/**
 * Invitación de Isidora y Martín: lista de invitados y confirmaciones.
 *
 * Hojas:
 *  - Invitados: una fila por invitación (persona sola o con acompañante). Si las columnas de
 *    acompañante están vacías, la persona fue invitada sola. Si no se sabe el nombre del
 *    acompañante, escribir "Acompañante". El código, el link y el botón "Enviar" se crean solos.
 *  - Confirmaciones: una fila por persona que responde.
 *  - Mensaje: textos de WhatsApp (se pueden editar).
 *  - Resumen: totales, alimentación y canciones.
 *
 * La invitación usa esta planilla como "aplicación web":
 *  - doGet(?id=código)  -> quién invita, nombre del invitado y del acompañante, y su respuesta si ya respondió.
 *  - doPost(respuesta)  -> guarda la confirmación de cada persona.
 */

const LINK_BASE = 'https://isidoraymartin.cl/?i=';

const H_INV = ['Código', 'Invitado de', 'Nombre', 'Apellido', 'Nombre acompañante', 'Apellido acompañante',
  'Teléfono', 'Link personal', 'Enviar por WhatsApp', 'Respondió', 'Asiste invitado', 'Asiste acompañante',
  'Personas confirmadas'];
const H_CONF = ['Fecha', 'Código', 'Invitado de', 'Tipo', 'Nombre', 'Apellido', 'Asiste', 'Alimentación',
  'Canción infaltable'];

const FIN = ' a celebrar con nosotros el sábado 10 de abril de 2027 en Parque Lo Arcaya, Pirque. ';
const MSJ_SOLO = '¡Hola, {nombre}! ¡Nos casamos! {novio} y yo queremos invitarte' + FIN +
  'Abre tu invitación y confírmanos aquí: {link}';
const MSJ_PAREJA = '¡Hola, {nombre} y {acompañante}! ¡Nos casamos! {novio} y yo queremos invitarlos' + FIN +
  'Abran su invitación y confírmennos aquí: {link}';
const MSJ_SIN_NOMBRE = '¡Hola, {nombre} y acompañante! ¡Nos casamos! {novio} y yo queremos invitarlos' + FIN +
  'Abran su invitación y confírmennos aquí: {link}';

/* ---------- Menú ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Invitación')
    .addItem('Crear códigos que falten', 'codigosFaltantes')
    .addToUi();
}

/* ---------- Armar la planilla ---------- */
function configurar() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone('America/Santiago');
  ss.setSpreadsheetLocale('en_US');   // las fórmulas de abajo usan comas como separador

  // Si las hojas tienen el formato anterior, se limpian. Con el formato nuevo no se borra nada.
  const previa = ss.getSheetByName('Invitados');
  const nuevoFormato = previa && previa.getRange('B1').getValue() === 'Invitado de';
  if (!nuevoFormato) {
    ['Invitados', 'Confirmaciones', 'Mensaje'].forEach(n => {
      const s = ss.getSheetByName(n);
      if (s) { s.clear(); s.getRange(1, 1, s.getMaxRows(), s.getMaxColumns()).clearDataValidations().clearNote(); }
    });
  }

  const inv = hoja_(ss, 'Invitados', H_INV);
  const conf = hoja_(ss, 'Confirmaciones', H_CONF);
  const men = ss.getSheetByName('Mensaje') || ss.insertSheet('Mensaje');
  const res = ss.getSheetByName('Resumen') || ss.insertSheet('Resumen');

  // Textos de WhatsApp (editables)
  if (!nuevoFormato) {
    men.getRange('A1:B4').setValues([
      ['Invitado solo', MSJ_SOLO],
      ['Con acompañante (con nombre)', MSJ_PAREJA],
      ['Con acompañante (sin nombre)', MSJ_SIN_NOMBRE],
      ['Cómo funciona', '{nombre} y {acompañante} salen de la hoja Invitados. {novio} es "Martín" si la persona ' +
        'es invitada de Isidora, e "Isidora" si es invitada de Martín. {link} es el link personal. ' +
        'Para un acompañante sin nombre, escribe "Acompañante" en "Nombre acompañante".']
    ]);
    men.getRange('A1:A4').setFontWeight('bold');
    men.setColumnWidth(1, 220); men.setColumnWidth(2, 640);
    men.getRange('B1:B4').setWrap(true);
  }

  // Invitados: link personal y botón de WhatsApp
  inv.getRange('H1').setFormula('={"Link personal"; ARRAYFORMULA(IF(C2:C="",, "' + LINK_BASE + '"&A2:A))}');
  const tel = 'REGEXREPLACE(TO_TEXT(G2:G),"[^0-9]","")';
  const texto = 'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(' +
    'IF(E2:E="",Mensaje!$B$1,IF(REGEXMATCH(LOWER(E2:E),"^acompa"),Mensaje!$B$3,Mensaje!$B$2)),' +
    '"{nombre}",C2:C),"{acompañante}",E2:E),"{novio}",IF(B2:B="Isidora","Martín","Isidora")),"{link}",H2:H)';
  inv.getRange('I1').setFormula('={"Enviar por WhatsApp"; ARRAYFORMULA(IF((C2:C="")+(G2:G=""),, IF(B2:B="", "Falta: Invitado de", ' +
    'HYPERLINK("https://wa.me/"&IF(LEN(' + tel + ')=9,"56","")&' + tel + '&"?text="&ENCODEURL(' + texto + '),"Enviar"))))}');
  inv.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Isidora', 'Martín'], true).setAllowInvalid(false).build());
  inv.getRange('G2:G').setNumberFormat('@');
  inv.getRange('J2:J').setNumberFormat('dd-mm-yyyy hh:mm');
  [80, 100, 130, 130, 140, 140, 120, 300, 130, 120, 100, 120, 100].forEach((w, i) => inv.setColumnWidth(i + 1, w));
  inv.getRange('A1:M1').setBackground('#6F1D2B').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
  inv.getRange('B1').setNote('Elige Isidora o Martín: cambia quién firma el mensaje.');
  inv.getRange('E1').setNote('Vacío = invitado solo. Si no sabes el nombre, escribe "Acompañante".');
  inv.getRange('G1').setNote('Con código de país, ej.: +56 9 1234 5678. Si pones solo 9 dígitos, se agrega el 56.');

  if (inv.getLastRow() < 2) {
    inv.getRange('B2:G4').setValues([
      ['Isidora', 'Juan (ejemplo)', 'Pérez', 'María', 'Soto', ''],
      ['Martín', 'Carmen (ejemplo)', 'Rojas', 'Acompañante', '', ''],
      ['Martín', 'Pedro (ejemplo)', 'Díaz', '', '', '']
    ]);
    codigosFaltantes();
  }

  // Confirmaciones
  conf.getRange('A2:A').setNumberFormat('dd-mm-yyyy hh:mm');
  [130, 70, 100, 100, 130, 130, 60, 160, 240].forEach((w, i) => conf.setColumnWidth(i + 1, w));
  conf.getRange('A1:I1').setBackground('#7B7D58').setFontColor('#ffffff').setFontWeight('bold');

  // Resumen
  res.clear();
  const asisten = extra => '=COUNTIFS(Confirmaciones!G2:G,"Sí"' + extra + ')';
  const dieta = t => asisten(',Confirmaciones!H2:H,"' + t + '"');
  res.getRange('A1:B18').setValues([
    ['Invitaciones', '=COUNTA(Invitados!C2:C)'],
    ['Invitaciones de Isidora', '=COUNTIF(Invitados!B2:B,"Isidora")'],
    ['Invitaciones de Martín', '=COUNTIF(Invitados!B2:B,"Martín")'],
    ['Personas invitadas', '=B1+COUNTIF(Invitados!E2:E,"?*")'],
    ['Invitaciones con respuesta', '=COUNTA(Invitados!J2:J)'],
    ['Invitaciones sin respuesta', '=B1-B5'],
    ['Personas que asisten', asisten('')],
    ['… invitadas de Isidora', asisten(',Confirmaciones!C2:C,"Isidora"')],
    ['… invitadas de Martín', asisten(',Confirmaciones!C2:C,"Martín"')],
    ['Personas que no asisten', '=COUNTIF(Confirmaciones!G2:G,"No")'],
    ['', ''],
    ['Alimentación de quienes asisten', 'Personas'],
    ['Ninguna', dieta('Ninguna')],
    ['Vegetariano', dieta('Vegetariano')],
    ['Vegano', dieta('Vegano')],
    ['Celíaco', dieta('Celíaco')],
    ['Otro', dieta('Otro*')],
    ['', '']
  ]);
  res.getRange('D1:F1').setValues([['Alergias y restricciones (detalle)', '', 'Canciones pedidas']]);
  res.getRange('D2').setFormula('=IFERROR(ARRAYFORMULA(FILTER({Confirmaciones!E2:E&" "&Confirmaciones!F2:F, Confirmaciones!H2:H}, ' +
    'Confirmaciones!G2:G="Sí", Confirmaciones!H2:H<>"Ninguna", Confirmaciones!H2:H<>"")), "")');
  res.getRange('F2').setFormula('=IFERROR(FILTER(Confirmaciones!I2:I, Confirmaciones!I2:I<>""), "")');
  res.getRange('A1:A17').setFontWeight('bold');
  res.getRange('A12:B12').setBackground('#F1EDE4');
  res.getRange('D1:F1').setFontWeight('bold').setBackground('#F1EDE4');
  res.setColumnWidth(1, 260); res.setColumnWidth(2, 90); res.setColumnWidth(3, 40);
  res.setColumnWidth(4, 200); res.setColumnWidth(5, 220); res.setColumnWidth(6, 260);

  colorearCampos();
  ss.setActiveSheet(inv);
  return 'Planilla lista';
}

function hoja_(ss, nombre, encabezados) {
  const sh = ss.getSheetByName(nombre) || ss.insertSheet(nombre);
  sh.getRange(1, 1, 1, encabezados.length).setValues([encabezados]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return sh;
}

/* ---------- Códigos y teléfonos ---------- */
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== 'Invitados' || e.range.getRow() < 2) return;
  const c1 = e.range.getColumn(), c2 = e.range.getLastColumn();
  if (c1 <= 7 && c2 >= 7) arreglaTelefonos_(sh.getRange(e.range.getRow(), 7, e.range.getNumRows(), 1));
  // Cualquier cambio en las columnas celestes (B a G) completa los códigos que falten. Si se escribe muy
  // rápido, Google junta varias ediciones y puede no avisar la del nombre; la siguiente edición lo arregla.
  if (c1 <= 7 && c2 >= 2) codigosFaltantes();
}

// Un teléfono escrito como "+56 9 ..." se lee como fórmula: lo dejamos como texto.
function arreglaTelefonos_(rg) {
  const f = rg.getFormulas();
  if (!f.some(r => r[0])) return;
  const v = rg.getDisplayValues();
  rg.setNumberFormat('@').setValues(f.map((r, i) => [r[0] ? r[0].replace(/^=/, '') : v[i][0]]));
}

function codigosFaltantes() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Invitados');
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const vals = sh.getRange(2, 1, n, 3).getValues();
  const usados = new Set(vals.map(v => String(v[0])).filter(String));
  let cambio = false;
  const out = vals.map(v => {
    if (String(v[0]).trim() || !String(v[2]).trim()) return [v[0]];
    let c;
    do { c = nuevoCodigo_(); } while (usados.has(c));
    usados.add(c);
    cambio = true;
    return [c];
  });
  if (cambio) sh.getRange(2, 1, n, 1).setValues(out);
}

function nuevoCodigo_() {
  const a = 'abcdefghjkmnpqrstuvwxyz23456789';
  let s = '';
  for (let i = 0; i < 6; i++) s += a.charAt(Math.floor(Math.random() * a.length));
  return s;
}

/* ---------- Aplicación web (la usa la invitación) ---------- */
function doGet(e) {
  const id = String((e && e.parameter && e.parameter.id) || '').trim().toLowerCase();
  let out = { ok: false };
  if (id) {
    const inv = buscaInvitado_(id);
    if (inv) {
      const d = inv.datos.map(x => String(x).trim());
      const conAcompanante = d[4] !== '' || d[5] !== '';
      const sinNombre = conAcompanante && (d[4] === '' || /^acompa/i.test(d[4]));
      out = {
        ok: true,
        de: d[1],
        nombre: d[2],
        apellido: d[3],
        acompanante: conAcompanante ? { nombre: sinNombre ? '' : d[4], apellido: sinNombre ? '' : d[5] } : null,
        respuesta: respuestaPrevia_(id)
      };
    }
  }
  return json_(out);
}

// Respuesta ya guardada para este código (para mostrarla como respondida y poder cambiarla), o null.
function respuestaPrevia_(codigo) {
  const conf = SpreadsheetApp.getActive().getSheetByName('Confirmaciones');
  const m = conf.getLastRow() - 1;
  if (m < 1) return null;
  const filas = conf.getRange(2, 1, m, H_CONF.length).getValues()
    .filter(r => String(r[1]).trim().toLowerCase() === codigo);
  if (!filas.length) return null;
  filas.sort((a, b) => (a[3] === 'Invitado' ? 0 : 1) - (b[3] === 'Invitado' ? 0 : 1));
  return {
    fecha: filas[0][0] instanceof Date ? filas[0][0].toISOString() : '',
    cancion: String(filas[0][8] || ''),
    personas: filas.map(r => ({
      tipo: String(r[3]), nombre: String(r[4]), apellido: String(r[5]),
      asiste: String(r[6]) === 'No' ? 'no' : 'si', dieta: String(r[7])
    }))
  };
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const personas = (Array.isArray(d.personas) ? d.personas : []).slice(0, 2);
    if (!personas.length || !String(personas[0].nombre || '').trim()) return json_({ ok: false, error: 'Falta el nombre' });

    const ss = SpreadsheetApp.getActive();
    const conf = ss.getSheetByName('Confirmaciones');
    const codigo = limpia_(d.codigo, 20).toLowerCase();
    const inv = codigo ? buscaInvitado_(codigo) : null;
    const de = inv ? String(inv.datos[1]) : '';
    const ahora = new Date();
    const cancion = limpia_(d.cancion, 150);

    const nuevas = personas.map((p, i) => {
      const asiste = p.asiste === 'no' ? 'No' : 'Sí';
      return [ahora, codigo, de, i === 0 ? 'Invitado' : 'Acompañante', limpia_(p.nombre, 80), limpia_(p.apellido, 80),
        asiste, asiste === 'Sí' ? limpia_(p.dieta, 80) : '', i === 0 ? cancion : ''];
    });

    // Una nueva respuesta reemplaza a la anterior del mismo link (o de la misma persona sin link).
    const m = conf.getLastRow() - 1;
    const previas = m > 0 ? conf.getRange(2, 1, m, H_CONF.length).getValues() : [];
    const clave = r => (String(r[4]) + ' ' + String(r[5])).toLowerCase();
    const quedan = previas.filter(r => String(r[0]) !== '' &&
      (codigo ? String(r[1]) !== codigo : !(String(r[1]) === '' && clave(r) === clave(nuevas[0]))));
    const todo = quedan.concat(nuevas);
    if (m > 0) conf.getRange(2, 1, m, H_CONF.length).clearContent();
    conf.getRange(2, 1, todo.length, H_CONF.length).setValues(todo);

    if (inv) {
      const titular = nuevas[0][6];
      const acomp = nuevas[1] ? nuevas[1][6] : '';
      const total = nuevas.filter(r => r[6] === 'Sí').length;
      const hoja = ss.getSheetByName('Invitados');
      hoja.getRange(inv.fila, 10, 1, 4).setValues([[ahora, titular, acomp, total]]);
      try { completaNombres_(hoja, inv, nuevas); } catch (e) { /* la respuesta ya quedó guardada */ }
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Copia a Invitados el nombre y apellido que el invitado completó en la invitación, solo donde faltaban:
// el apellido del invitado (D) y el nombre y apellido del acompañante (E, F) si decía "Acompañante" o estaba vacío.
// Nunca reemplaza un nombre o apellido que ya estaba escrito.
function completaNombres_(sh, inv, nuevas) {
  const d = inv.datos.map(x => String(x).trim());       // A Código … F Apellido acompañante
  const t = nuevas[0], a = nuevas[1];                     // filas de Confirmaciones: [4] nombre, [5] apellido
  const sinNombre = s => !s || /^acompa/i.test(s);
  if (!d[3] && t && t[5]) sh.getRange(inv.fila, 4).setValue(t[5]);
  if (a && (d[4] !== '' || d[5] !== '')) {               // la invitación es con acompañante
    const nom = a[4] && !/^acompa/i.test(a[4]) ? a[4] : '';
    const ponNombre = sinNombre(d[4]) && nom;
    if (ponNombre) sh.getRange(inv.fila, 5).setValue(nom);
    if (!d[5] && a[5] && (ponNombre || !sinNombre(d[4]))) sh.getRange(inv.fila, 6).setValue(a[5]);
  }
}

function buscaInvitado_(codigo) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Invitados');
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const vals = sh.getRange(2, 1, n, 6).getValues();
  const i = vals.findIndex(v => String(v[0]).trim().toLowerCase() === codigo);
  return i < 0 ? null : { fila: i + 2, datos: vals[i] };
}

function limpia_(s, max) {
  s = String(s == null ? '' : s).trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;   // evita que un texto se lea como fórmula
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Columnas que se escriben a mano, en celeste ---------- */
function colorearCampos() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Invitados');
  const n = sh.getMaxRows() - 1;
  sh.getRange('B1:G1').setBackground('#A9D8F5').setFontColor('#0B3A5B');
  sh.getRange(2, 2, n, 6).setBackground('#E3F3FD')
    .setBorder(true, true, true, true, true, true, '#B5D9F0', SpreadsheetApp.BorderStyle.SOLID);
}
