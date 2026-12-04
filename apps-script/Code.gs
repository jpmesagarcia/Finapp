// ═══════════════════════════════════════════════════════════
//  MesaSánchez — Apps Script v2 (solo formulario de gastos)
//
//  Lee las respuestas del formulario de Google y las entrega a la app.
//  Una respuesta solo se marca como importada cuando la app lo confirma.
//
//  Hoja de respuestas (columnas):
//    A Marca temporal | B Concepto | C Tipo Gastos | D Importe | E Cuenta | F Importado
//
//  Configuración (una sola vez):
//    1. Pega en SHEET_ID_FORM el id de la hoja de respuestas (el texto largo de su URL,
//       entre /d/ y /edit). No lo subas a GitHub.
//    2. Configuración del proyecto → Propiedades de la secuencia de comandos → añade
//       API_KEY con una clave larga inventada. La misma clave se pega en Ajustes de la app.
//    3. Implementar → Gestionar implementaciones → editar la activa → Versión: Nueva versión.
//       (Así la URL no cambia.)
// ═══════════════════════════════════════════════════════════

const SHEET_ID_FORM = 'PEGA_AQUI_EL_ID_DE_LA_HOJA_DE_RESPUESTAS';
const FORM_SHEET    = 'Respuestas de formulario 1';
const TZ            = 'Europe/Madrid';
const COL_IMPORTED  = 6;   // columna F

const CAT_MAP = {
  'Comida':      'Comida',
  'Transporte':  'Transporte',
  'Niños':       'Niños',
  'Gasolina':    'Gasolina',
  'Gastos Casa': 'Gastos Casa',
  'Vida Social': 'Vida Social',
  'Otros':       'Otros'
};

// ─── Entrada ────────────────────────────────────────────────
function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    if (!checkKey_(p.key)) return respond_({ ok: false, error: 'unauthorized' });
    if (p.action === 'loadForm')     return respond_(loadForm_());
    if (p.action === 'markImported') return respond_(markImported_(p.ids));
    return respond_({ ok: false, error: 'acción desconocida' });
  } catch (err) {
    return respond_({ ok: false, error: String(err && err.message || err) });
  }
}

// ─── Lectura: respuestas pendientes ─────────────────────────
function loadForm_() {
  const sheet = getSheet_();
  ensureHeader_(sheet);
  const lastRow = sheet.getLastRow();
  const movimientos = [];
  let ignored = 0;
  if (lastRow < 2) return { ok: true, movimientos: movimientos, ignored: ignored };

  const rows = sheet.getRange(2, 1, lastRow - 1, COL_IMPORTED).getValues();
  rows.forEach(function (row) {
    const d = toDate_(row[0]);
    if (!d) return;                                              // fila vacía
    if (isYes_(row[COL_IMPORTED - 1])) return;                   // ya importada (marca actual, columna F)
    if (isYes_(row[4])) return;                                  // ya importada (marca antigua, que pisaba Cuenta)

    const concepto = String(row[1] || '').trim();
    const importe  = parseImporte_(row[3]);
    if (!concepto || !importe) { ignored++; return; }            // importe o concepto inválido: se avisa

    const tipo = String(row[2] || '').trim();
    movimientos.push({
      formId:    String(d.getTime()),
      fecha:     Utilities.formatDate(d, TZ, 'yyyy-MM-dd'),
      concepto:  concepto,
      categoria: CAT_MAP[tipo] || 'Otros',
      importe:   -Math.abs(importe),
      tipo:      'gasto',
      cuenta:    String(row[4] || '').trim().toLowerCase() === 'banco' ? 'banco' : 'efectivo'
    });
  });
  return { ok: true, movimientos: movimientos, ignored: ignored };
}

// ─── Escritura: marcar como importadas (por marca temporal) ─
function markImported_(idsParam) {
  const ids = String(idsParam || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean);
  if (!ids.length) return { ok: true, marked: 0 };
  if (ids.length > 500) return { ok: false, error: 'demasiados ids' };

  const want = {};
  ids.forEach(function (id) { want[id] = true; });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_();
    ensureHeader_(sheet);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { ok: true, marked: 0 };
    const stamps = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    let marked = 0;
    stamps.forEach(function (r, i) {
      const d = toDate_(r[0]);
      if (d && want[String(d.getTime())]) {
        sheet.getRange(i + 2, COL_IMPORTED).setValue('SI');
        marked++;
      }
    });
    return { ok: true, marked: marked };
  } finally {
    lock.releaseLock();
  }
}

// ─── Utilidades ─────────────────────────────────────────────
function checkKey_(key) {
  const real = PropertiesService.getScriptProperties().getProperty('API_KEY');
  return !!real && typeof key === 'string' && key === real;   // sin API_KEY configurada, nada funciona
}

function getSheet_() {
  const sheet = SpreadsheetApp.openById(SHEET_ID_FORM).getSheetByName(FORM_SHEET);
  if (!sheet) throw new Error('No existe la hoja "' + FORM_SHEET + '"');
  return sheet;
}

function ensureHeader_(sheet) {
  const cell = sheet.getRange(1, COL_IMPORTED);
  if (!cell.getValue()) cell.setValue('Importado');
}

function toDate_(v) {
  const d = (v instanceof Date) ? v : new Date(v);
  return (v === '' || v === null || isNaN(d.getTime())) ? null : d;
}

function isYes_(v) {
  return String(v == null ? '' : v).trim().toUpperCase() === 'SI';
}

// "57", "13,46", "4.5", "1.234,50", "12 €" → número (0 si no se entiende)
function parseImporte_(v) {
  if (typeof v === 'number') return v;
  let s = String(v == null ? '' : v).replace(/[^\d,.\-]/g, '');
  if (!s) return 0;
  const lc = s.lastIndexOf(','), ld = s.lastIndexOf('.');
  if (lc > -1 && ld > -1) {
    s = lc > ld ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
  } else if (lc > -1) {
    s = s.replace(',', '.');
  } else if (ld > -1 && /^-?\d{1,3}(\.\d{3})+$/.test(s)) {
    s = s.replace(/\./g, '');                                  // 1.234 = mil doscientos treinta y cuatro
  }
  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function respond_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Para probar desde el editor (Ejecutar → probarLectura): no marca nada.
function probarLectura() {
  const r = loadForm_();
  Logger.log('Pendientes: ' + r.movimientos.length + ' · Ignoradas: ' + r.ignored);
  Logger.log(JSON.stringify(r.movimientos.slice(0, 3)));
}
