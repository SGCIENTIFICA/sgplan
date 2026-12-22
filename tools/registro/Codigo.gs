/**
 * SG · Registro de usuarios y estadísticas de uso (SGVial + SGPlan) — Google Apps Script
 *
 * Una sola planilla para las dos aplicaciones. La columna "Aplicación" indica
 * qué programa usa cada perito (SGVial o SGPlan).
 *
 * Instalación / actualización:
 *   1. En la planilla: Extensiones → Apps Script.
 *   2. Reemplazar TODO el código por este y Guardar.
 *   3. Implementar → Administrar implementaciones → ✏️ (editar) → Versión: "Nueva versión" → Implementar.
 *      (Así la URL /exec sigue siendo la misma y SGVial no necesita cambios.)
 *   Para comprobarlo: abrir la URL /exec en el navegador; tiene que decir "estadisticas":true.
 *
 * Hojas:
 *   "Usuarios": una fila por perito y por aplicación (se actualiza si vuelve a enviar sus datos).
 *   "Ingresos": una fila por día de uso de cada perito en cada aplicación.
 *   "Planos" (SGPlan): una fila por plano: si se terminó, qué pasos tiene, minutos de uso y herramientas.
 *       El nombre y la dependencia salen de la hoja "Usuarios". No cambiar el orden de sus columnas.
 *   "Resumen" (SGPlan): totales del período, con fórmulas que se actualizan solas.
 *       Se crea sola con el primer plano. Si se rompe, borrar la hoja: vuelve a aparecer con el próximo plano.
 * Si la planilla viene de la versión anterior (sin columna "Aplicación"), la agrega sola
 * y marca las filas existentes como "SGVial".
 * No recibe ningún dato de los hechos: solo los datos del perito y, de cada plano, cantidades, sí/no y minutos.
 */

const HOJA_USUARIOS = 'Usuarios';
const HOJA_INGRESOS = 'Ingresos';
const HOJA_PLANOS = 'Planos';
const HOJA_RESUMEN = 'Resumen';
const COLS_USUARIOS = ['Fecha de registro', 'Última actualización', 'Jerarquía', 'Apellido y nombre', 'Legajo', 'Dependencia', 'Contacto', 'Plataforma', 'Versión', 'ID', 'Aplicación'];
const COLS_INGRESOS = ['Fecha', 'Apellido y nombre', 'Legajo', 'Plataforma', 'Versión', 'ID', 'Aplicación'];
const COLS_PLANOS = ['Inicio', 'Apellido y nombre', 'Dependencia', 'Estado', 'Pasos hechos', 'Le faltó', 'Lo último que hizo', 'Minutos de uso',
  'Muros y líneas', 'Símbolos', 'Cotas', 'Herramientas especiales', 'Deshacer (veces)', 'Errores del programa',
  'Textos', 'Zonas', 'Impresiones', 'Origen', 'Escala', 'Última actualización', 'Detalle del error',
  'Plataforma', 'Versión', 'ID usuario', 'ID del plano', 'Aplicación'];
// Los 6 pasos de un plano completo (el programa envía sí/no de cada uno)
const PASOS = [['encabezado', 'Encabezado'], ['ubicacion', 'Ubicación'], ['dibujo', 'Dibujo'], ['simbolos', 'Símbolos'], ['cotas', 'Cotas'], ['referencias', 'Referencias']];
const APLICACIONES = ['SGVial', 'SGPlan'];

function formatearEncabezado_(h, ancho) {
  h.getRange(1, 1, 1, ancho).setFontWeight('bold').setBackground('#14324f').setFontColor('#ffffff');
}

function hoja_(nombre, columnas) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  let h = libro.getSheetByName(nombre);
  if (!h) {
    h = libro.insertSheet(nombre);
    h.appendRow(columnas);
    formatearEncabezado_(h, columnas.length);
    h.setFrozenRows(1);
    return h;
  }
  // Planilla de la versión anterior: agregar la columna "Aplicación" al final
  const encabezado = h.getRange(1, 1, 1, Math.max(h.getLastColumn(), 1)).getValues()[0];
  if (encabezado.indexOf('Aplicación') < 0) {
    const col = encabezado.length + 1;
    h.getRange(1, col).setValue('Aplicación');
    formatearEncabezado_(h, col);
    const filas = h.getLastRow() - 1;
    if (filas > 0) h.getRange(2, col, filas, 1).setValue('SGVial');
  }
  return h;
}

function columna_(h, titulo) {
  const encabezado = h.getRange(1, 1, 1, h.getLastColumn()).getValues()[0];
  return encabezado.indexOf(titulo) + 1; // 0 si no existe
}

const texto_ = (v, max) => String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max || 120);
const respuesta_ = (obj) => ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
// SGVial no envía el campo: si falta o no es válido, se asume SGVial
const aplicacion_ = (d) => (APLICACIONES.indexOf(texto_(d.app, 20)) >= 0 ? texto_(d.app, 20) : 'SGVial');
// Texto tal cual: el apóstrofo evita que la planilla lo convierta en fecha, hora, número o fórmula (ej. "1:100")
const literal_ = (v, max) => { const t = texto_(v, max); return t ? "'" + t : ''; };
const numero_ = (v, max) => Math.max(0, Math.min(max || 100000, Math.round(Number(v) || 0)));
const fecha_ = (v) => { const f = v ? new Date(v) : null; return f && !isNaN(f.getTime()) ? f : null; };

function doPost(e) {
  const bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const id = texto_(d.id, 60);
    if (!id) return respuesta_({ ok: false, error: 'sin id' });
    const ahora = new Date();
    const app = aplicacion_(d);

    if (d.tipo === 'registro') {
      if (!texto_(d.nombre) || !texto_(d.legajo)) return respuesta_({ ok: false, error: 'faltan datos' });
      const h = hoja_(HOJA_USUARIOS, COLS_USUARIOS);
      const fila = [d.registrado ? new Date(d.registrado) : ahora, ahora, texto_(d.jerarquia), texto_(d.nombre), texto_(d.legajo, 30),
        texto_(d.dependencia), texto_(d.contacto), texto_(d.plataforma), texto_(d.version, 20), id, app];
      const colId = columna_(h, 'ID') || 10;
      const ids = h.getLastRow() > 1 ? h.getRange(2, colId, h.getLastRow() - 1, 1).getValues().map((r) => r[0]) : [];
      const i = ids.indexOf(id);
      if (i >= 0) h.getRange(i + 2, 1, 1, fila.length).setValues([[h.getRange(i + 2, 1).getValue(), ...fila.slice(1)]]);
      else h.appendRow(fila);
      return respuesta_({ ok: true });
    }

    if (d.tipo === 'ingreso') {
      hoja_(HOJA_INGRESOS, COLS_INGRESOS).appendRow([ahora, texto_(d.nombre), texto_(d.legajo, 30), texto_(d.plataforma), texto_(d.version, 20), id, app]);
      return respuesta_({ ok: true });
    }

    if (d.tipo === 'plano') {
      const idPlano = texto_(d.idPlano, 60);
      if (!idPlano) return respuesta_({ ok: false, error: 'sin id de plano' });
      const libro = SpreadsheetApp.getActiveSpreadsheet();
      const h = hojaPlanos_(libro);
      const pasos = d.pasos || {};
      const faltan = PASOS.filter(([k]) => pasos[k] !== true).map(([, t]) => t);
      const muros = numero_(d.muros), simbolos = numero_(d.simbolos), cotas = numero_(d.cotas);
      const textos = numero_(d.textos), zonas = numero_(d.zonas), impresiones = numero_(d.impresiones, 1000);
      const estado = impresiones > 0 ? 'Terminado'
        : d.guardado === true ? 'Guardado sin imprimir'
        : muros + simbolos + cotas + textos + zonas > 0 ? 'A medias' : 'Sin dibujar';
      const especiales = (Array.isArray(d.especiales) ? d.especiales : []).slice(0, 8).map((x) => texto_(x, 40)).filter((x) => x).join(' · ');
      const perito = peritoPorId_(libro, id) || { nombre: texto_(d.nombre), dependencia: texto_(d.dependencia) };
      // El mismo plano se actualiza en su fila (se envía al imprimir, al guardar y al cerrar)
      const colPlano = columna_(h, 'ID del plano') || COLS_PLANOS.indexOf('ID del plano') + 1;
      const celda = h.getLastRow() > 1 ? h.getRange(2, colPlano, h.getLastRow() - 1, 1).createTextFinder(idPlano).matchEntireCell(true).findNext() : null;
      const inicio = fecha_(d.inicio) || (celda ? h.getRange(celda.getRow(), 1).getValue() : ahora);
      const fila = [inicio, literal_(perito.nombre), literal_(perito.dependencia), literal_(estado),
        literal_((PASOS.length - faltan.length) + ' de ' + PASOS.length), literal_(faltan.join(' · ') || '—'), literal_(d.ultimo, 60),
        Math.max(0, Math.min(10000, Math.round((Number(d.minutos) || 0) * 10) / 10)),
        muros, simbolos, cotas, literal_(especiales || '—'), numero_(d.deshacer), numero_(d.errores), textos, zonas, impresiones,
        literal_(d.cargado === true ? 'Proyecto cargado' : 'Nuevo'), literal_(d.escala, 20), ahora, literal_(d.error, 150),
        literal_(d.plataforma), literal_(d.version, 20), literal_(id, 60), literal_(idPlano, 60), app];
      if (celda) h.getRange(celda.getRow(), 1, 1, fila.length).setValues([fila]);
      else h.appendRow(fila);
      try { resumen_(libro); } catch (err) { /* el resumen nunca impide guardar el plano */ }
      return respuesta_({ ok: true });
    }
    return respuesta_({ ok: false, error: 'tipo desconocido' });
  } catch (err) {
    return respuesta_({ ok: false, error: String(err) });
  } finally {
    bloqueo.releaseLock();
  }
}

/** Nombre y dependencia del perito, tomados de la hoja "Usuarios" por su ID. */
function peritoPorId_(libro, id) {
  const h = libro.getSheetByName(HOJA_USUARIOS);
  if (!h || h.getLastRow() < 2) return null;
  const col = columna_(h, 'ID');
  if (!col) return null;
  const celda = h.getRange(2, col, h.getLastRow() - 1, 1).createTextFinder(id).matchEntireCell(true).findNext();
  if (!celda) return null;
  const encabezado = h.getRange(1, 1, 1, h.getLastColumn()).getValues()[0];
  const fila = h.getRange(celda.getRow(), 1, 1, encabezado.length).getValues()[0];
  const nombre = texto_(fila[encabezado.indexOf('Apellido y nombre')]);
  return nombre ? { nombre: nombre, dependencia: texto_(fila[encabezado.indexOf('Dependencia')]) } : null;
}

/** Hoja "Planos": la primera vez se le da formato (fechas, minutos y colores del estado). */
function hojaPlanos_(libro) {
  const nueva = !libro.getSheetByName(HOJA_PLANOS);
  const h = hoja_(HOJA_PLANOS, COLS_PLANOS);
  if (nueva) {
    h.getRange('A2:A').setNumberFormat('dd/MM/yyyy HH:mm');
    h.getRange('T2:T').setNumberFormat('dd/MM/yyyy HH:mm');
    h.getRange('H2:H').setNumberFormat('0.0');
    const estado = h.getRange('D2:D');
    const regla = (texto, fondo, letra) => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(texto)
      .setBackground(fondo).setFontColor(letra).setRanges([estado]).build();
    h.setConditionalFormatRules([regla('Terminado', '#d9f2e1', '#1e6b3a'), regla('Guardado sin imprimir', '#dbe7ff', '#1f4fb3'),
      regla('A medias', '#fff1c7', '#8a5a00'), regla('Sin dibujar', '#e8eaee', '#4a5163')]);
    h.getRange(1, 1, 1, COLS_PLANOS.length).setWrap(true).setVerticalAlignment('middle');
    h.setColumnWidths(1, COLS_PLANOS.length, 105);
    h.setColumnWidth(6, 230); h.setColumnWidth(7, 190); h.setColumnWidth(12, 210); h.setColumnWidth(21, 230);
    h.setFrozenColumns(2);
  }
  return h;
}

/** Hoja "Resumen": se arma una sola vez; las fórmulas leen la hoja "Planos" y se actualizan solas. */
function resumen_(libro) {
  if (libro.getSheetByName(HOJA_RESUMEN)) return;
  const h = libro.insertSheet(HOJA_RESUMEN);
  // Planos del período elegido (Desde: B3, Hasta: D3)
  const P = 'Planos!$A:$A,">="&$B$3,Planos!$A:$A,"<"&($D$3+1)';
  const f = (celda, formula) => h.getRange(celda).setFormula(formula);
  h.getRange('A1').setValue('Resumen de uso · SGPlan').setFontSize(15).setFontWeight('bold');
  h.getRange('A2').setValue('Se actualiza solo con cada plano. Para ver otro período, escribí otras fechas en «Desde» y «Hasta».')
    .setFontStyle('italic').setFontColor('#5f6b7a');
  h.getRange('A3').setValue('Desde'); f('B3', '=EOMONTH(TODAY(),-1)+1');
  h.getRange('C3').setValue('Hasta'); f('D3', '=TODAY()');
  h.getRange('A3:D3').setFontWeight('bold');
  h.getRange('B3').setNumberFormat('dd/MM/yyyy').setBackground('#fff7d6').setFontWeight('normal');
  h.getRange('D3').setNumberFormat('dd/MM/yyyy').setBackground('#fff7d6').setFontWeight('normal');

  h.getRange('A5:G5').setValues([['Planos empezados', 'Terminados (impresos o en PDF)', '% terminados', 'Guardados sin imprimir',
    'Quedaron a medias', 'Abrieron y no dibujaron', 'Minutos promedio de un plano terminado']]);
  f('A6', '=COUNTIFS(' + P + ')');
  f('B6', '=COUNTIFS(' + P + ',Planos!$D:$D,"Terminado")');
  f('C6', '=IFERROR(B6/A6,0)');
  f('D6', '=COUNTIFS(' + P + ',Planos!$D:$D,"Guardado sin imprimir")');
  f('E6', '=COUNTIFS(' + P + ',Planos!$D:$D,"A medias")');
  f('F6', '=COUNTIFS(' + P + ',Planos!$D:$D,"Sin dibujar")');
  f('G6', '=IFERROR(AVERAGEIFS(Planos!$H:$H,' + P + ',Planos!$D:$D,"Terminado"),0)');
  h.getRange('A6:G6').setFontSize(18).setFontWeight('bold').setHorizontalAlignment('left');
  h.getRange('C6').setNumberFormat('0%');
  h.getRange('G6').setNumberFormat('0');

  h.getRange('A8').setValue('Los que no terminaron: ¿qué les faltó?');
  h.getRange('E8').setValue('Planos terminados: ¿qué herramientas usaron?');
  h.getRange('A9:B9').setValues([['Paso', 'Planos']]);
  h.getRange('E9:F9').setValues([['Herramienta', '% de los terminados']]);
  PASOS.forEach(([, nombre], i) => {
    const r = 10 + i;
    h.getRange('A' + r).setValue(nombre);
    f('B' + r, '=COUNTIFS(' + P + ',Planos!$D:$D,"<>Terminado",Planos!$F:$F,"*"&A' + r + '&"*")');
    f('C' + r, '=SPARKLINE(B' + r + ',{"charttype","bar";"max",MAX(1,MAX($B$10:$B$15));"color1","#d89b1d"})');
  });
  [['Símbolos', 'Planos!$J:$J,">0"'], ['Muros y líneas', 'Planos!$I:$I,">0"'], ['Cotas', 'Planos!$K:$K,">0"'],
    ['Plantillas', 'Planos!$L:$L,"*Plantilla*"'], ['Dibujo por medida', 'Planos!$L:$L,"*medida*"'], ['Croquis de fondo', 'Planos!$L:$L,"*Croquis*"'],
    ['Zonas', 'Planos!$P:$P,">0"'], ['Textos', 'Planos!$O:$O,">0"']].forEach(([nombre, criterio], i) => {
    const r = 10 + i;
    h.getRange('E' + r).setValue(nombre);
    f('F' + r, '=IFERROR(COUNTIFS(' + P + ',Planos!$D:$D,"Terminado",' + criterio + ')/$B$6,0)');
    f('G' + r, '=SPARKLINE(F' + r + ',{"charttype","bar";"max",1;"color1","#2563eb"})');
  });
  h.getRange('F10:F17').setNumberFormat('0%');

  h.getRange('A19').setValue('Por perito (sirve para ver a quién conviene darle una mano)');
  h.getRange('A20:F20').setValues([['Apellido y nombre', 'Dependencia', 'Planos', 'Terminados', '% terminados', 'Minutos promedio']]);
  f('A21', '=IFERROR(SORT(UNIQUE(FILTER(Planos!$B$2:$B,Planos!$B$2:$B<>"",Planos!$A$2:$A>=$B$3,Planos!$A$2:$A<$D$3+1))),"")');
  f('B21', '=ARRAYFORMULA(IF(A21:A="","",IFERROR(VLOOKUP(A21:A,Planos!$B:$C,2,FALSE),"")))');
  f('C21', '=ARRAYFORMULA(IF(A21:A="","",COUNTIFS(Planos!$B:$B,A21:A,' + P + ')))');
  f('D21', '=ARRAYFORMULA(IF(A21:A="","",COUNTIFS(Planos!$B:$B,A21:A,' + P + ',Planos!$D:$D,"Terminado")))');
  f('E21', '=ARRAYFORMULA(IF(A21:A="","",IFERROR(D21:D/C21:C,0)))');
  f('F21', '=ARRAYFORMULA(IF(A21:A="","",IFERROR(ROUND(SUMIFS(Planos!$H:$H,Planos!$B:$B,A21:A,' + P + ')/C21:C,0),0)))');
  h.getRange('E21:E').setNumberFormat('0%');
  h.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($A21<>"",$E21<0.5)')
    .setBackground('#fff1c7').setFontColor('#8a5a00').setRanges([h.getRange('A21:F')]).build()]);

  [5, 9, 20].forEach((r) => h.getRange(r, 1, 1, 7).setFontWeight('bold').setWrap(true).setVerticalAlignment('middle'));
  h.getRange('A5:G5').setBackground('#14324f').setFontColor('#ffffff');
  h.getRange('A20:F20').setBackground('#14324f').setFontColor('#ffffff');
  h.getRange('A9:C9').setBackground('#e8eaee');
  h.getRange('E9:G9').setBackground('#e8eaee');
  h.getRange('A8').setFontWeight('bold').setFontSize(12);
  h.getRange('E8').setFontWeight('bold').setFontSize(12);
  h.getRange('A19').setFontWeight('bold').setFontSize(12);
  [230, 150, 120, 150, 190, 150, 160].forEach((ancho, i) => h.setColumnWidth(i + 1, ancho));
}

/** Para comprobar que está publicado: abrir la URL /exec en el navegador. */
function doGet() {
  return respuesta_({ ok: true, servicio: 'SG · registro de usuarios', aplicaciones: APLICACIONES, estadisticas: true });
}
