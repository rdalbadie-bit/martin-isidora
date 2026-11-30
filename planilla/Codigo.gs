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
    .addSeparator()
    .addItem('Borrar respuestas de invitaciones borradas', 'borrarRespuestasHuerfanas')
    .addToUi();
}

// Borra de Confirmaciones las respuestas cuyo código ya no está en Invitados (las que dicen "Invitación borrada").
// Primero muestra cuáles son y pide confirmar. Las respuestas del link general no se tocan.
function borrarRespuestasHuerfanas() {
  const ui = SpreadsheetApp.getUi();
  const antes = respuestasHuerfanas_();
  if (!antes.length) { ui.alert('No hay respuestas de invitaciones borradas.'); return; }
  const nombres = antes.map(h => '• ' + h.nombre + ' (' + h.codigo + ')');
  const lista = nombres.slice(0, 15).join('\n') + (nombres.length > 15 ? '\n… y ' + (nombres.length - 15) + ' más' : '');
  const resp = ui.alert('Borrar respuestas de invitaciones borradas',
    (antes.length === 1 ? 'Esta respuesta es de una invitación que' : 'Estas ' + antes.length + ' respuestas son de invitaciones que') +
    ' ya no está' + (antes.length === 1 ? '' : 'n') + ' en Invitados:\n\n' + lista +
    '\n\n' + (antes.length === 1 ? '¿Borrarla? Si fue un error, se recupera' : '¿Borrarlas? Si fue un error, se recuperan') +
    ' en Archivo → Historial de versiones.', ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;
  const lock = LockService.getScriptLock();             // el mismo candado que usa doPost al guardar
  if (!lock.tryLock(15000)) { ui.alert('Se está guardando una confirmación. Intenta de nuevo en un momento.'); return; }
  let n = 0;
  try {
    // Se vuelve a revisar con el candado puesto: solo se borra lo que se mostró y sigue sin invitación.
    const mostrados = new Set(antes.map(h => h.codigo));
    const filas = respuestasHuerfanas_().filter(h => mostrados.has(h.codigo)).map(h => h.fila);
    const conf = SpreadsheetApp.getActive().getSheetByName('Confirmaciones');
    if (filas.length && conf.getMaxRows() - 1 <= filas.length) conf.insertRowsAfter(conf.getMaxRows(), 10);
    for (let k = filas.length - 1; k >= 0;) {            // de abajo hacia arriba, juntando filas seguidas
      let j = k;
      while (j > 0 && filas[j - 1] === filas[j] - 1) j--;
      conf.deleteRows(filas[j], k - j + 1);
      n += k - j + 1;
      k = j - 1;
    }
  } finally {
    lock.releaseLock();
  }
  ui.alert(n === 1 ? 'Listo: se borró 1 respuesta.' : 'Listo: se borraron ' + n + ' respuestas.');
}

// Respuestas de Confirmaciones cuyo código no está en Invitados (la misma regla de la columna "Estado").
function respuestasHuerfanas_() {
  const ss = SpreadsheetApp.getActive();
  const inv = ss.getSheetByName('Invitados'), conf = ss.getSheetByName('Confirmaciones');
  const ni = inv.getLastRow() - 1, nc = conf.getLastRow() - 1;
  if (nc < 1) return [];
  const codigos = new Set(ni > 0 ? inv.getRange(2, 1, ni, 1).getValues().map(r => normaliza_(r[0])).filter(String) : []);
  const out = [];
  conf.getRange(2, 1, nc, 6).getValues().forEach((r, i) => {
    const c = normaliza_(r[1]);
    if (String(r[0]).trim() === '' || !c || c.indexOf('general-') === 0 || codigos.has(c)) return;
    out.push({ fila: i + 2, codigo: c, nombre: (String(r[4]).trim() + ' ' + String(r[5]).trim()).trim() || '(sin nombre)' });
  });
  return out;
}

/* ---------- Armar la planilla ---------- */
function configurar() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone('America/Santiago');
  ss.setSpreadsheetLocale('en_US');   // las fórmulas de abajo usan comas como separador

  // Si las hojas tienen el formato anterior y están vacías, se limpian. Con el formato nuevo no se borra nada.
  // Si el encabezado no calza pero hay invitados o respuestas, se detiene sin tocar nada.
  const previa = ss.getSheetByName('Invitados');
  const nuevoFormato = previa && previa.getRange('B1').getValue() === 'Invitado de';
  if (!nuevoFormato) {
    const conDatos = ['Invitados', 'Confirmaciones'].filter(n => { const s = ss.getSheetByName(n); return s && s.getLastRow() > 1; });
    if (conDatos.length) {
      throw new Error('configurar(): ' + conDatos.join(' y ') + ' tiene(n) datos y el encabezado de Invitados!B1 no es ' +
        '"Invitado de". No se borró nada. Revisa los encabezados antes de volver a ejecutar.');
    }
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
  formulasInvitados_(inv);
  inv.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Isidora', 'Martín'], true).setAllowInvalid(false).build());
  inv.getRange('G2:G').setNumberFormat('@');
  inv.getRange('J2:J').setNumberFormat('dd-mm-yyyy hh:mm');
  [80, 100, 130, 130, 140, 140, 120, 300, 130, 120, 100, 120, 100].forEach((w, i) => inv.setColumnWidth(i + 1, w));
  inv.getRange('A1:M1').setBackground('#6F1D2B').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
  inv.getRange('B1').setNote('Elige Isidora o Martín: cambia quién firma el mensaje.');
  inv.getRange('E1').setNote('Vacío = invitado solo. Si no sabes el nombre, escribe "Acompañante".');

  if (inv.getLastRow() < 2) {
    inv.getRange('B2:G4').setValues([
      ['Isidora', 'Juan (ejemplo)', 'Pérez', 'María', 'Soto', ''],
      ['Martín', 'Carmen (ejemplo)', 'Rojas', 'Acompañante', '', ''],
      ['Martín', 'Pedro (ejemplo)', 'Díaz', '', '', '']
    ]);
    codigosFaltantes();
  }

  formulasConfirmaciones_(conf);
  armaResumen_(res);
  avisosAutomaticas_(ss);

  colorearCampos();
  ss.setActiveSheet(inv);
  return 'Planilla lista';
}

// Aplica las fórmulas, formatos y el Resumen actuales SIN tocar los datos. Se ejecuta una vez desde el editor
// cuando cambia el programa (configurar() hace lo mismo al armar la planilla).
function actualizarPlanilla() {
  const ss = SpreadsheetApp.getActive();
  formulasInvitados_(ss.getSheetByName('Invitados'));
  formulasConfirmaciones_(ss.getSheetByName('Confirmaciones'));
  armaResumen_(ss.getSheetByName('Resumen'));
  avisosAutomaticas_(ss);
  return 'Planilla actualizada';
}

// Columnas que se llenan solas: si alguien escribe ahí a mano, Google avisa antes (se puede seguir igual).
// Un dato escrito a mano en esas columnas bloquea la fórmula del título y aparece #REF!.
// Solo es un aviso: no bloquea a nadie ni al programa, así que las respuestas se siguen guardando.
function avisosAutomaticas_(ss) {
  const MARCA = 'Se llena sola';
  const quita = (sh, tipo) => sh.getProtections(tipo).forEach(p => {
    if (String(p.getDescription()).indexOf(MARCA) === 0) p.remove();
  });
  [['Invitados', 'H1:M', 'link personal, botón Enviar y respuestas'],
   ['Confirmaciones', 'J1:J', 'estado de cada respuesta']].forEach(([nombre, rango, que]) => {
    const sh = ss.getSheetByName(nombre);
    quita(sh, SpreadsheetApp.ProtectionType.RANGE);
    sh.getRange(rango).protect().setDescription(MARCA + ': ' + que + '. No escribir aquí.').setWarningOnly(true);
  });
  const res = ss.getSheetByName('Resumen');
  quita(res, SpreadsheetApp.ProtectionType.SHEET);
  res.protect().setDescription(MARCA + ': todo el Resumen se calcula solo.').setWarningOnly(true);
}

// Regla de formato condicional que reemplaza a la anterior con la misma marca (para no duplicarla).
function reglaFormato_(sh, marca, formula, rango, fondo, letra) {
  const reglas = sh.getConditionalFormatRules().filter(r => {
    const c = r.getBooleanCondition();
    return !(c && String(c.getCriteriaValues()[0] || '').indexOf(marca) >= 0);
  });
  let b = SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(formula).setBackground(fondo).setRanges([rango]);
  if (letra) b = b.setFontColor(letra);
  reglas.push(b.build());
  sh.setConditionalFormatRules(reglas);
}

// Invitados: link personal (H) y botón "Enviar" (I). "Enviar" aparece solo con código y un teléfono que calce:
// celular chileno (9 dígitos que empiezan con 9, o 56 9 + 8 dígitos) o un número extranjero con su código de país
// (10 a 15 dígitos que no empiezan con 56). Si no calza, dice "Revisar teléfono" y la celda G se pinta.
function formulasInvitados_(inv) {
  inv.getRange('H1').setFormula('={"Link personal"; ARRAYFORMULA(IF((C2:C="")+(A2:A=""),, "' + LINK_BASE + '"&A2:A))}');
  const t = 'REGEXREPLACE(TO_TEXT(G2:G),"[^0-9]","")', L = 'LEN(' + t + ')';
  const calza = '((' + L + '=9)*(LEFT(' + t + ',1)="9")+(' + L + '=11)*(LEFT(' + t + ',3)="569")' +
    '+(LEFT(' + t + ',2)<>"56")*(' + L + '>=10)*(' + L + '<=15)*(1-(' + L + '=10)*(LEFT(' + t + ',1)="9")))';
  const texto = 'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(' +
    'IF(E2:E="",Mensaje!$B$1,IF(REGEXMATCH(LOWER(E2:E),"^acompa"),Mensaje!$B$3,Mensaje!$B$2)),' +
    '"{nombre}",C2:C),"{acompañante}",E2:E),"{novio}",IF(B2:B="Isidora","Martín","Isidora")),"{link}",H2:H)';
  inv.getRange('I1').setFormula('={"Enviar por WhatsApp"; ARRAYFORMULA(IF((C2:C="")+(G2:G=""),, IF(B2:B="", "Falta: Invitado de", ' +
    'IF(A2:A="", "Falta el código", IF(' + calza + '=0, "Revisar teléfono", ' +
    'HYPERLINK("https://wa.me/"&IF(' + L + '=9,"56","")&' + t + '&"?text="&ENCODEURL(' + texto + '),"Enviar"))))))}');
  inv.getRange('G1').setNote('Celular chileno: 9 1234 5678 o +56 9 1234 5678. Extranjero: con su código de país ' +
    '(ej.: +54 9 11 1234 5678). Si el número no calza, en vez de "Enviar" aparece "Revisar teléfono" y la celda se pinta.');
  const t1 = 'REGEXREPLACE(TO_TEXT($G2),"[^0-9]","")', L1 = 'LEN(' + t1 + ')';
  reglaFormato_(inv, 'TO_TEXT($G2)',
    '=AND($G2<>"",NOT(OR(AND(' + L1 + '=9,LEFT(' + t1 + ',1)="9"),AND(' + L1 + '=11,LEFT(' + t1 + ',3)="569"),' +
    'AND(LEFT(' + t1 + ',2)<>"56",' + L1 + '>=10,' + L1 + '<=15,NOT(AND(' + L1 + '=10,LEFT(' + t1 + ',1)="9"))))))',
    inv.getRange('G2:G'), '#F8D7DA', '#8A1C2B');
}

// Confirmaciones: columna J "Estado". Si el código ya no está en Invitados (se borró o se cambió esa fila),
// dice "Invitación borrada", la fila se pinta y el Resumen no la cuenta.
function formulasConfirmaciones_(conf) {
  conf.getRange('J1').setFormula('={"Estado"; ARRAYFORMULA(IF(A2:A="",, IF((B2:B="")+(LEFT(B2:B,8)="general-"), "Vigente", ' +
    'IF(COUNTIF(Invitados!A2:A, B2:B), "Vigente", "Invitación borrada"))))}');
  conf.getRange('J1').setNote('"Invitación borrada" = el código ya no está en Invitados (se borró o se cambió esa fila). ' +
    'Esa respuesta no se cuenta en Resumen. Para borrarlas todas: menú Invitación → Borrar respuestas de invitaciones borradas.');
  conf.getRange('A2:A').setNumberFormat('dd-mm-yyyy hh:mm');
  [130, 70, 100, 100, 130, 130, 60, 160, 240, 130].forEach((w, i) => conf.setColumnWidth(i + 1, w));
  conf.getRange('A1:J1').setBackground('#7B7D58').setFontColor('#ffffff').setFontWeight('bold');
  reglaFormato_(conf, '$J2="Invitación borrada"', '=$J2="Invitación borrada"', conf.getRange('A2:J'), '#F8D7DA', '#8A1C2B');
}

// Resumen: totales que cuentan solo las respuestas vigentes (de invitaciones que siguen en la lista).
function armaResumen_(res) {
  res.clear();
  const vig = ',Confirmaciones!J2:J,"Vigente"';
  const asisten = extra => '=COUNTIFS(Confirmaciones!G2:G,"Sí"' + vig + extra + ')';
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
    ['Personas que no asisten', '=COUNTIFS(Confirmaciones!G2:G,"No"' + vig + ')'],
    ['Respuestas de invitaciones borradas (no se cuentan)', '=COUNTIF(Confirmaciones!J2:J,"Invitación borrada")'],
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
    'Confirmaciones!G2:G="Sí", Confirmaciones!H2:H<>"Ninguna", Confirmaciones!H2:H<>"", Confirmaciones!J2:J="Vigente")), "")');
  res.getRange('F2').setFormula('=IFERROR(FILTER(Confirmaciones!I2:I, Confirmaciones!I2:I<>"", Confirmaciones!J2:J="Vigente"), "")');
  res.getRange('A1:A17').setFontWeight('bold');
  res.getRange('A12:B12').setBackground('#F1EDE4');
  res.getRange('D1:F1').setFontWeight('bold').setBackground('#F1EDE4');
  res.setColumnWidth(1, 330); res.setColumnWidth(2, 90); res.setColumnWidth(3, 40);
  res.setColumnWidth(4, 200); res.setColumnWidth(5, 220); res.setColumnWidth(6, 260);
  reglaFormato_(res, '$B$11>0', '=$B$11>0', res.getRange('A11:B11'), '#F8D7DA', '#8A1C2B');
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

// Pone un código a cada fila con nombre y sin código. Solo escribe celdas vacías de la columna A, así que
// nunca cambia un código ya creado (aunque dos ediciones rápidas la ejecuten al mismo tiempo).
function codigosFaltantes() {
  let lock = null;
  try { lock = LockService.getDocumentLock(); if (!lock.tryLock(10000)) lock = null; } catch (e) { lock = null; }
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName('Invitados');
    const n = sh.getLastRow() - 1;
    if (n < 1) return;
    const vals = sh.getRange(2, 1, n, 3).getValues();
    const usados = new Set(vals.map(v => normaliza_(v[0])).filter(String));
    vals.forEach((v, i) => {
      if (String(v[0]).trim() || !String(v[2]).trim()) return;
      let c;
      do { c = nuevoCodigo_(); } while (usados.has(c));
      usados.add(c);
      sh.getRange(i + 2, 1).setValue(c);
    });
  } finally {
    if (lock) lock.releaseLock();
  }
}

// 8 caracteres al azar (azar criptográfico de Utilities.getUuid). Los códigos de 6 ya enviados siguen valiendo.
function nuevoCodigo_() {
  const a = 'abcdefghjkmnpqrstuvwxyz23456789';
  const hex = Utilities.getUuid().replace(/-/g, '');
  let s = '';
  for (let i = 0; i < 8; i++) s += a.charAt(parseInt(hex.substr(i * 2, 2), 16) % a.length);
  return s;
}

/* ---------- Aplicación web (la usa la invitación) ---------- */
const DIETAS = ['Ninguna', 'Vegetariano', 'Vegano', 'Celíaco'];
const MAX_CUERPO = 4000;             // tamaño máximo de una respuesta, en caracteres

function doGet(e) {
  const id = normaliza_(e && e.parameter && e.parameter.id);
  if (!/^[a-z0-9]{4,20}$/.test(id)) return json_({ ok: false });
  // Si en 10 minutos llegan muchos códigos que no existen, alguien está probando al azar: se pausa la consulta.
  if (contador_('get-falla') > 60) return json_({ ok: false, error: 'ocupado' });
  const inv = buscaInvitado_(id);
  if (!inv) { suma_('get-falla'); return json_({ ok: false }); }
  const d = inv.datos.map(x => String(x).trim());
  const conAcompanante = d[4] !== '' || d[5] !== '';
  const sinNombre = conAcompanante && (d[4] === '' || /^acompa/i.test(d[4]));
  return json_({
    ok: true,
    de: d[1],
    nombre: d[2],
    apellido: d[3],
    acompanante: conAcompanante ? { nombre: sinNombre ? '' : d[4], apellido: sinNombre ? '' : d[5] } : null,
    respuesta: respuestaPrevia_(id)
  });
}

// Respuesta ya guardada para este código, sin alimentación ni alergias (datos de salud: no viajan por el link).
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
      asiste: String(r[6]) === 'No' ? 'no' : 'si'
    }))
  };
}

// Guarda una confirmación. Errores que ve la invitación: datos, plazas, nombre, invitacion, ocupado, interno.
function doPost(e) {
  let lock = null;
  try {
    // 1) Revisar el envío antes de tocar la planilla
    const cuerpo = String((e && e.postData && e.postData.contents) || '');
    if (!cuerpo || cuerpo.length > MAX_CUERPO) return json_({ ok: false, error: 'datos' });
    if (suma_('post') > 150) return json_({ ok: false, error: 'ocupado' });
    let d;
    try { d = JSON.parse(cuerpo); } catch (x) { return json_({ ok: false, error: 'datos' }); }
    if (!d || typeof d !== 'object') return json_({ ok: false, error: 'datos' });
    const codigo = normaliza_(d.codigo);
    const clave = normaliza_(d.clave);
    if (codigo && !/^[a-z0-9]{4,20}$/.test(codigo)) return json_({ ok: false, error: 'invitacion' });
    if (!codigo && !/^[a-z0-9]{12,40}$/.test(clave)) return json_({ ok: false, error: 'datos' });
    if (!codigo && suma_('post-general') > 30) return json_({ ok: false, error: 'ocupado' });
    const lista = Array.isArray(d.personas) ? d.personas : [];
    if (lista.length < 1 || lista.length > 2) return json_({ ok: false, error: 'plazas' });
    const personas = lista.map(leePersona_);
    if (personas.some(p => !p)) return json_({ ok: false, error: 'datos' });
    const cancion = limpia_(d.cancion, 150);

    // 2) Escribir con el candado puesto (una respuesta a la vez)
    lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) { lock = null; return json_({ ok: false, error: 'ocupado' }); }
    const ss = SpreadsheetApp.getActive();
    const ahora = new Date();
    let filas, inv = null;
    if (codigo) {
      inv = buscaInvitado_(codigo);
      if (!inv) return json_({ ok: false, error: 'invitacion' });
      const r = filasInvitacion_(inv, codigo, personas, cancion, ahora);
      if (r.error) return json_({ ok: false, error: r.error });
      filas = r.filas;
    } else {
      // Link general: una persona, identificada por la clave al azar que guarda su celular
      const p = personas[0];
      if (lista.length !== 1) return json_({ ok: false, error: 'plazas' });
      if (!p.nombre || !p.apellido) return json_({ ok: false, error: 'nombre' });
      filas = [[ahora, 'general-' + clave, '', 'Invitado', limpia_(p.nombre, 80), limpia_(p.apellido, 80), p.asiste, p.dieta, cancion]];
    }
    guardaFilas_(ss.getSheetByName('Confirmaciones'), filas[0][1], filas);

    // 3) Resumen en Invitados. Si falla, la respuesta ya quedó guardada: se anota el error y se responde que sí.
    if (inv) {
      try {
        const hoja = ss.getSheetByName('Invitados');
        const actual = buscaInvitado_(codigo) || inv;
        hoja.getRange(actual.fila, 10, 1, 4).setValues([[ahora, filas[0][6], filas[1] ? filas[1][6] : '',
          filas.filter(f => f[6] === 'Sí').length]]);
        completaNombres_(hoja, actual, filas);
      } catch (err) {
        console.error('No se pudo actualizar Invitados para ' + codigo + ': ' + err);
      }
    }
    return json_({ ok: true });
  } catch (err) {
    console.error('doPost: ' + err);
    return json_({ ok: false, error: 'interno' });
  } finally {
    if (lock) lock.releaseLock();
  }
}

// Una ficha del formulario: asistencia "si"/"no" y alimentación de la lista (u "Otro: …" con detalle).
function leePersona_(p) {
  if (!p || typeof p !== 'object') return null;
  const asiste = p.asiste === 'si' ? 'Sí' : p.asiste === 'no' ? 'No' : null;
  if (!asiste) return null;
  let dieta = '';
  if (asiste === 'Sí') {
    dieta = String(p.dieta || '').trim();
    const otro = /^Otro:\s*(\S.*)$/.exec(dieta);
    if (otro) dieta = limpia_('Otro: ' + otro[1].trim(), 130);
    else if (DIETAS.indexOf(dieta) < 0) return null;
  }
  return { asiste, dieta, nombre: String(p.nombre || '').trim().slice(0, 80), apellido: String(p.apellido || '').trim().slice(0, 80) };
}

// Filas de Confirmaciones para una invitación con código. Los nombres que ya están en Invitados mandan;
// del formulario solo se toma lo que falta (apellido, o nombre y apellido de un acompañante sin nombre).
function filasInvitacion_(inv, codigo, personas, cancion, ahora) {
  const d = inv.datos.map(x => String(x).trim());
  const conAcomp = d[4] !== '' || d[5] !== '';
  if (personas.length !== (conAcomp ? 2 : 1)) return { error: 'plazas' };
  const de = limpia_(d[1], 20);
  const t = personas[0];
  const tApe = d[3] || t.apellido;
  if (!tApe) return { error: 'nombre' };
  const filas = [[ahora, codigo, de, 'Invitado', limpia_(d[2], 80), limpia_(tApe, 80), t.asiste, t.dieta, cancion]];
  if (conAcomp) {
    const a = personas[1];
    let nom = !d[4] || /^acompa/i.test(d[4]) ? a.nombre : d[4];
    if (/^acompa/i.test(nom)) nom = '';
    const ape = nom ? (d[5] || a.apellido) : '';
    if (a.asiste === 'Sí' && (!nom || !ape)) return { error: 'nombre' };
    filas.push([ahora, codigo, de, 'Acompañante', nom ? limpia_(nom, 80) : 'Acompañante', limpia_(ape, 80), a.asiste, a.dieta, '']);
  }
  return { filas };
}

// Reemplaza, en su mismo lugar, las filas de Confirmaciones de esta invitación; agrega o quita las que sobren.
// No borra ni reescribe el resto de la tabla.
function guardaFilas_(conf, clave, filas) {
  const ultima = conf.getLastRow();
  const claves = ultima > 1 ? conf.getRange(2, 2, ultima - 1, 1).getValues().map(r => normaliza_(r[0])) : [];
  const previas = [];
  claves.forEach((c, i) => { if (c === clave) previas.push(i + 2); });
  let fin = Math.max(ultima, 1);
  filas.forEach((fila, k) => {
    let r = previas[k];
    if (!r) {
      r = ++fin;
      if (r > conf.getMaxRows()) conf.insertRowsAfter(conf.getMaxRows(), 50);
    }
    conf.getRange(r, 1, 1, fila.length).setValues([fila]);
  });
  for (let k = previas.length - 1; k >= filas.length; k--) conf.deleteRow(previas[k]);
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

function normaliza_(s) {
  return String(s == null ? '' : s).trim().toLowerCase().slice(0, 40);
}

// Contadores aproximados por ventana de 10 minutos (caché del script), para frenar abusos.
function ventana_(tipo) { return 'cnt-' + tipo + '-' + Math.floor(Date.now() / 600000); }
function contador_(tipo) {
  try { return Number(CacheService.getScriptCache().get(ventana_(tipo)) || 0); } catch (e) { return 0; }
}
function suma_(tipo) {
  try {
    const cache = CacheService.getScriptCache(), k = ventana_(tipo);
    const n = Number(cache.get(k) || 0) + 1;
    cache.put(k, String(n), 900);
    return n;
  } catch (e) { return 0; }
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
