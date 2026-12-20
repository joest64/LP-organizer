/**
 * Puente entre la app «Archivo de Vinilos» y la pestaña «Catálogo» de esta planilla.
 *
 * Instalación (una sola vez):
 *  1. Crea un proyecto en script.google.com (o Extensiones > Apps Script en la planilla) y pega este archivo.
 *  2. Elige la función «crearToken» en el desplegable de arriba y pulsa Ejecutar.
 *     Acepta los permisos. El token aparece en el Registro de ejecución: cópialo.
 *  3. Implementar > Nueva implementación > Tipo: Aplicación web.
 *     Ejecutar como: Yo. Quién tiene acceso: Cualquier persona. Implementar.
 *  4. Copia la URL de la aplicación web (termina en /exec).
 *  5. En la app: Archivo > Sincronización con Google Sheets. Pega la URL y el token.
 *
 * Si cambias este código, usa Implementar > Gestionar implementaciones > Editar > Nueva versión,
 * para que la URL siga siendo la misma.
 */

const PLANILLA_ID = '1j69W79i11GS8PoLWJFOHq_DQPVVrDSVTwzTuKyR1J4o'; // «Vinilos LPs»
const HOJA = 'Catálogo';

// Columnas A–R: las que ya usa la planilla. S–W: datos propios de la app.
const COLUMNAS = [
  ['artista', 'Artista'],
  ['album', 'Álbum'],
  ['lanz', 'Año Lanzamiento'],
  ['ed', 'Año Edición'],
  ['cat', 'Nº Catálogo'],
  ['sello', 'Sello Discográfico'],
  ['pais', 'País Edición'],
  ['discos', 'Nº Discos'],
  ['v', 'Condición Vinilo'],
  ['f', 'Condición Funda'],
  ['orig', 'Origen Condición'],
  ['nc', 'Notas Condición'],
  ['gen', 'Género'],
  ['ubic', 'Ubicación'],
  ['ot', 'Otros / Extras'],
  ['rid', 'Release ID (Discogs)'],
  ['url', 'URL Búsqueda Discogs'],
  ['rev', 'Estado Revisión'],
  ['id', 'ID App'],
  ['notas', 'Notas Personales'],
  ['tracks', 'Canciones Favoritas'],
  ['fav', 'Favorito'],
  ['cover', 'Portada (URL)'],
];
const N = COLUMNAS.length;
// Columnas que deben quedarse como texto (si no, «00123» pasa a 123 o «1973?» a fecha).
const TEXTO = ['ed', 'cat', 'pais', 'rid', 'ubic'];

function crearToken() {
  const token = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
  PropertiesService.getScriptProperties().setProperty('TOKEN', token);
  Logger.log('Token para la app: ' + token);
  return token;
}

function doGet(e) {
  return responder_(() => {
    comprobarToken_(e.parameter.token);
    return { ok: true, rows: leer_() };
  });
}

function doPost(e) {
  return responder_(() => {
    const body = JSON.parse(e.postData.contents);
    comprobarToken_(body.token);
    if (!Array.isArray(body.rows)) throw new Error('Faltan filas');
    const escritas = escribir_(body.rows);
    return { ok: true, written: escritas };
  });
}

function responder_(fn) {
  let out;
  try { out = fn(); } catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function comprobarToken_(token) {
  const t = PropertiesService.getScriptProperties().getProperty('TOKEN');
  if (!t) throw new Error('El script no tiene token: ejecuta crearToken() en Apps Script');
  if (token !== t) throw new Error('Token incorrecto');
}

function hoja_() {
  const sh = SpreadsheetApp.openById(PLANILLA_ID).getSheetByName(HOJA);
  if (!sh) throw new Error('No existe la pestaña «' + HOJA + '»');
  return sh;
}

function leer_() {
  const sh = hoja_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, N).getDisplayValues();
  return vals
    .filter(r => r[0] || r[1])
    .map(r => {
      const o = {};
      COLUMNAS.forEach(([k], i) => { o[k] = r[i]; });
      return o;
    });
}

function escribir_(rows) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = hoja_();
    if (sh.getMaxColumns() < N) sh.insertColumnsAfter(sh.getMaxColumns(), N - sh.getMaxColumns());
    // Cabeceras de las columnas propias de la app (S–W), con el estilo de la cabecera existente.
    const extra = sh.getRange(1, 19, 1, N - 18);
    extra.setValues([COLUMNAS.slice(18).map(c => c[1])]);
    sh.getRange(1, 18).copyTo(extra, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);

    const needed = rows.length + 1;
    if (sh.getMaxRows() < needed) sh.insertRowsAfter(sh.getMaxRows(), needed - sh.getMaxRows());
    const last = Math.max(sh.getLastRow(), 2);
    sh.getRange(2, 1, last - 1, N).clearContent();
    if (!rows.length) return 0;

    TEXTO.forEach(k => {
      const col = COLUMNAS.findIndex(c => c[0] === k) + 1;
      sh.getRange(2, col, rows.length, 1).setNumberFormat('@');
    });
    const data = rows.map(o => COLUMNAS.map(([k]) => {
      const v = o[k];
      if (v === null || v === undefined) return '';
      if (k === 'lanz' || k === 'discos') return Number(v) || '';
      return String(v);
    }));
    sh.getRange(2, 1, data.length, N).setValues(data);
    return data.length;
  } finally {
    lock.releaseLock();
  }
}
