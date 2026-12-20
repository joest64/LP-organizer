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
 *  6. Curiosidades con Gemini: crea una clave gratuita en https://aistudio.google.com/apikey y guárdala
 *     en Configuración del proyecto > Propiedades del script, con el nombre GEMINI_KEY.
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
  ['curios', 'Curiosidades'],
  ['curiosSrc', 'Fuentes Curiosidades'],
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
    if (body.action === 'curiosidades') return curiosidades_(body);
    if (body.action === 'guardarClave') return guardarClave_(body.key);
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

function asegurarCabeceras_(sh) {
  if (sh.getMaxColumns() < N) sh.insertColumnsAfter(sh.getMaxColumns(), N - sh.getMaxColumns());
  // Cabeceras de las columnas propias de la app (S en adelante), con el estilo de la cabecera existente.
  const extra = sh.getRange(1, 19, 1, N - 18);
  extra.setValues([COLUMNAS.slice(18).map(c => c[1])]);
  sh.getRange(1, 18).copyTo(extra, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
}

function col_(k) { return COLUMNAS.findIndex(c => c[0] === k); }
function norm_(t) {
  return String(t || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]+/g, ' ').trim();
}
// Fila (índice 0 = fila 2 de la hoja) del disco, por ID de la app o por artista + álbum.
function buscarFila_(vals, b) {
  const iId = col_('id');
  if (b.id !== undefined && b.id !== null && b.id !== '') {
    const i = vals.findIndex(r => String(r[iId]) === String(b.id));
    if (i >= 0) return i;
  }
  const a = norm_(b.artista), t = norm_(b.album);
  return vals.findIndex(r => norm_(r[0]) === a && norm_(r[1]) === t);
}
function fuentesTexto_(sources) { return (sources || []).map(x => (x.title || '') + ' <' + x.uri + '>').join('\n'); }
function fuentesLista_(txt) {
  return String(txt || '').split('\n').map(l => l.match(/^(.*)<(\S+)>\s*$/)).filter(Boolean).map(m => ({ title: m[1].trim(), uri: m[2] }));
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
    asegurarCabeceras_(sh);

    const needed = rows.length + 1;
    if (sh.getMaxRows() < needed) sh.insertRowsAfter(sh.getMaxRows(), needed - sh.getMaxRows());
    const last = Math.max(sh.getLastRow(), 2);
    // Las curiosidades de la planilla mandan: la app nunca las sobrescribe con su copia.
    const prev = sh.getRange(2, 1, last - 1, N).getValues();
    const iId = col_('id'), iC = col_('curios'), iS = col_('curiosSrc');
    const guardadas = {};
    prev.forEach(r => { if (r[iC]) { guardadas['id:' + r[iId]] = [r[iC], r[iS]]; guardadas['k:' + norm_(r[0]) + '|' + norm_(r[1])] = [r[iC], r[iS]]; } });
    rows.forEach(o => {
      const g = guardadas['id:' + o.id] || guardadas['k:' + norm_(o.artista) + '|' + norm_(o.album)];
      if (g) { o.curios = g[0]; o.curiosSrc = g[1]; }
    });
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

/* ---------- Curiosidades con Gemini (búsqueda en Google) ---------- */

// La app envía la clave una sola vez; queda guardada en las propiedades del script.
function guardarClave_(key) {
  key = String(key || '').trim();
  if (!/^\S{30,}$/.test(key) || /^[0-9a-f]{20}$/.test(key)) throw new Error('Eso no parece una clave de Gemini');
  PropertiesService.getScriptProperties().setProperty('GEMINI_KEY', key);
  PropertiesService.getScriptProperties().deleteProperty('GEMINI_MODEL');
  return { ok: true };
}

// Orden de preferencia. En el plan gratuito, la búsqueda en Google solo está disponible en Gemini 2.5
// (cupo diario pequeño); los modelos 3.x Lite tienen mucho más cupo pero responden sin buscar en la web.
const MODELOS = [
  { id: 'gemini-2.5-flash-lite', web: true },
  { id: 'gemini-2.5-flash', web: true },
  { id: 'gemini-3.5-flash-lite', web: false },
  { id: 'gemini-3.1-flash-lite', web: false },
  { id: 'gemini-flash-lite-latest', web: false },
];

function curiosidades_(b) {
  // 1) Si el disco ya tiene curiosidades en la planilla, se devuelven sin volver a buscar.
  const sh = hoja_();
  const last = sh.getLastRow();
  const vals = last >= 2 ? sh.getRange(2, 1, last - 1, Math.min(N, sh.getMaxColumns())).getValues() : [];
  const fila = buscarFila_(vals, b);
  const iC = col_('curios'), iS = col_('curiosSrc');
  if (fila >= 0 && !b.force && vals[fila][iC]) {
    return { ok: true, text: String(vals[fila][iC]), sources: fuentesLista_(vals[fila][iS]), cached: true };
  }
  // 2) Si no, se buscan con Gemini y se guardan en la fila del disco.
  const r = generarCuriosidades_(b);
  if (fila >= 0) {
    asegurarCabeceras_(sh);
    sh.getRange(fila + 2, iC + 1, 1, 2).setValues([[r.text, fuentesTexto_(r.sources)]]);
  }
  r.saved = fila >= 0;
  return r;
}

function generarCuriosidades_(b) {
  const props = PropertiesService.getScriptProperties();
  const cache = CacheService.getScriptCache();
  const key = props.getProperty('GEMINI_KEY');
  if (!key || key.length < 30) throw new Error('Falta la clave de Gemini: pégala en la app (Archivo › Sincronización)');
  const edicion = [b.sello, b.cat, b.pais].filter(x => x && x !== 'Por confirmar').join(', ');
  const base =
    'Eres un experto en historia del rock y en coleccionismo de vinilos. Escribe en español ' +
    'entre 4 y 6 curiosidades breves sobre el LP «' + b.album + '» de ' + b.artista +
    (b.lanz ? ' (' + b.lanz + ')' : '') + (edicion ? '. Edición del coleccionista: ' + edicion : '') + '.\n' +
    'Prioriza: la historia de la portada y quién la hizo (detalles ocultos, dónde se expone la obra original), ' +
    'anécdotas de la grabación o de la sesión de fotos, récords o datos sorprendentes, y algo propio de esa edición si es relevante.\n' +
    'Reglas: cada curiosidad en una línea que empiece por «• »; datos concretos (nombres, cifras, lugares); ' +
    'si un dato popular es un mito o está en duda, dilo; no inventes nada; sin introducción ni conclusión.';
  let ultimoError = '';
  for (const m of MODELOS) {
    if (cache.get('agotado_' + m.id)) { ultimoError += m.id + ': en pausa | '; continue; }
    const prompt = m.web ? 'Busca en internet. ' + base
      : base + '\nNo tienes acceso a internet: incluye solo datos muy documentados de los que estés seguro.';
    const payload = { contents: [{ role: 'user', parts: [{ text: prompt }] }], generationConfig: { temperature: m.web ? 1.0 : 0.4 } };
    if (m.web) payload.tools = [{ google_search: {} }];
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + m.id + ':generateContent', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-goog-api-key': key }, payload: JSON.stringify(payload)
    });
    const code = res.getResponseCode();
    let j = {};
    try { j = JSON.parse(res.getContentText() || '{}'); } catch (e) {}
    const msg = ((j.error && j.error.message) || '').slice(0, 200);
    if (code === 429) {
      // Cupo agotado: este modelo se salta durante un rato (6 h si es el límite diario).
      cache.put('agotado_' + m.id, '1', /per ?day|daily|RPD|PerDay/i.test(msg) ? 21600 : 120);
      ultimoError += m.id + ': cupo agotado (' + msg.slice(0, 120) + ') | '; continue;
    }
    if (code === 404 || code === 400 || code === 403) { ultimoError += m.id + ': ' + (msg || code) + ' | '; continue; }
    if (code !== 200) throw new Error('Gemini ' + code + ': ' + (msg || 'error'));
    const cand = (j.candidates || [])[0] || {};
    const text = ((cand.content && cand.content.parts) || []).map(p => p.text || '').join('').trim();
    if (!text) { ultimoError += m.id + ': sin texto | '; continue; }
    const chunks = (cand.groundingMetadata && cand.groundingMetadata.groundingChunks) || [];
    const vistos = {};
    const sources = chunks.map(c => c.web).filter(w => w && w.uri && !vistos[w.uri] && (vistos[w.uri] = 1))
      .map(w => ({ title: w.title || '', uri: w.uri })).slice(0, 6);
    const nota = m.web ? '' : '\n(Sin búsqueda web: generado de memoria por ' + m.id + '; conviene verificar.)';
    return { ok: true, text: text + nota, sources: sources, model: m.id, web: m.web, saltados: ultimoError };
  }
  throw new Error('Gemini: límite de uso alcanzado en todos los modelos gratuitos (' + ultimoError + ')');
}

// Ejecútala desde el editor para comprobar la clave de Gemini (y autorizar el acceso a internet).
function probarGemini() {
  const r = generarCuriosidades_({ artista: 'Santana', album: 'Abraxas', lanz: 1970 });
  Logger.log('Modelo: ' + r.model + '\n' + r.text);
}
