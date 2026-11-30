/**
 * SG · Registro de usuarios (SGVial + SGPlan) — Google Apps Script
 *
 * Una sola planilla para las dos aplicaciones. La columna "Aplicación" indica
 * qué programa usa cada perito (SGVial o SGPlan).
 *
 * Instalación / actualización:
 *   1. En la planilla: Extensiones → Apps Script.
 *   2. Reemplazar TODO el código por este y Guardar.
 *   3. Implementar → Administrar implementaciones → ✏️ (editar) → Versión: "Nueva versión" → Implementar.
 *      (Así la URL /exec sigue siendo la misma y SGVial no necesita cambios.)
 *
 * Hojas:
 *   "Usuarios": una fila por perito y por aplicación (se actualiza si vuelve a enviar sus datos).
 *   "Ingresos": una fila por día de uso de cada perito en cada aplicación.
 * Si la planilla viene de la versión anterior (sin columna "Aplicación"), la agrega sola
 * y marca las filas existentes como "SGVial".
 * No recibe ningún dato de los hechos: solo los datos del perito.
 */

const HOJA_USUARIOS = 'Usuarios';
const HOJA_INGRESOS = 'Ingresos';
const COLS_USUARIOS = ['Fecha de registro', 'Última actualización', 'Jerarquía', 'Apellido y nombre', 'Legajo', 'Dependencia', 'Contacto', 'Plataforma', 'Versión', 'ID', 'Aplicación'];
const COLS_INGRESOS = ['Fecha', 'Apellido y nombre', 'Legajo', 'Plataforma', 'Versión', 'ID', 'Aplicación'];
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
    return respuesta_({ ok: false, error: 'tipo desconocido' });
  } catch (err) {
    return respuesta_({ ok: false, error: String(err) });
  } finally {
    bloqueo.releaseLock();
  }
}

/** Para comprobar que está publicado: abrir la URL /exec en el navegador. */
function doGet() {
  return respuesta_({ ok: true, servicio: 'SG · registro de usuarios', aplicaciones: APLICACIONES });
}
