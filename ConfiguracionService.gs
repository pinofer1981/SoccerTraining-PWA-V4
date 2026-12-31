/**
 * ============================================================================
 * SOCCERTRAINING PWA — MÓDULO DE CONFIGURACIÓN EXCLUSIVA DEL PROPIETARIO
 * Archivo: ConfiguracionService.gs
 * Hoja destino: 🟢SoccerTraining → "Configuracion" (gid=666276908)
 * Sincronización 100% Bidireccional (Formulario PWA ↔ Google Sheet) de las 13 tablas.
 * Seguridad: Validación de Propietario + PIN cifrado SHA-256 en PropertiesService.
 * Respuestas normalizadas: { status: 'ok' | 'error', ok: boolean, message: string, data: any }
 * ============================================================================
 */

const CFG_DEFAULT_PROPS = {
  ST_SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  ST_SHEET_CONFIG: 'Configuracion',
  ST_OWNER_EMAIL: 'cunfutbol@gmail.com'
};

/**
 * Definición exacta de las 13 tablas en la hoja "Configuracion" (columnas 1-based).
 * Nota: Se respetan todas las columnas con fórmula (por ej. Concatenar o fórmulas internas).
 */
const CFG_TABLES_SPEC = {
  club:        { label: 'Datos del Club',                cols: [19, 20, 21, 22], maxRows: 2,   headers: ['Club', 'Dirección', 'Correo', 'Web'] },
  categorias:  { label: 'Categorías y Cuerpo Técnico',   cols: [1, 2, 3, 4, 5, 6], maxRows: 60, headers: ['Categorias', 'Entrenador', 'Asistente Técnico', 'Preparador Fisico', 'Fisioterapeuta', 'Delegado'] },
  perfiles:    { label: 'Perfil Dominante',              cols: [9],              maxRows: 20,  headers: ['Perfil'] },
  posiciones:  { label: 'Posiciones',                    cols: [11, 12],         maxRows: 40,  headers: ['Posición', 'Posición Abrev'] },
  sexo:        { label: 'Sexo',                          cols: [15, 16],         maxRows: 10,  headers: ['Sexo', 'Sex Abrev'] },
  periodos:    { label: 'Periodo de Entrenamiento',      cols: [25],             maxRows: 20,  headers: ['Periodo de Entrenamiento'] },
  estados:     { label: 'Estados del Deportista',        cols: [53],             maxRows: 30,  headers: ['Estado'] },
  grados:      { label: 'Grados Escolares',              cols: [56],             maxRows: 30,  headers: ['Grado'] },
  tests:       { label: 'Catálogo de Tests',             cols: [28, 29, 30, 31, 32, 33, 34, 35], maxRows: 30, headers: ['Control_Motor', 'Velocidad', 'Fuerza', 'Resistencia', 'Flexibilidad', 'Agilidad', 'Conducción', 'Equilibrio'] },
  actividad:   { label: 'Nivel de Actividad / GET',      cols: [59, 60, 61],     maxRows: 7,   headers: ['Nivel de Actividad', 'TMB X Factor', 'Descripción'] },
  baremoFlex:  { label: 'Baremo Flexibilidad Sit&Reach', cols: [64, 65, 66, 67, 68, 69, 70, 71], maxRows: 40, headers: ['Clave', 'Sexo', 'P5', 'P25', 'P50', 'P75', 'P95', 'Edad'] },
  yoyo:        { label: 'Yoyo Test R1 Baremo',           cols: [40, 41, 42, 43, 44], maxRows: 130, headers: ['Nivel', 'total distance (m)', 'Tiempo Cada 40 M', 'Velocidad Km/h', 'Tiempo Acumulado'] },
  edadSexo:    { label: '% Edad / Sexo',                 cols: [47, 48, 49, 50], maxRows: 140, headers: ['EDAD / Masculino', '% Edad / Sexo', 'Sexo', 'Concatenar'] }
};

function cfgGetProp_(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val || CFG_DEFAULT_PROPS[key] || '';
}

function cfgSha256_(text) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text || ''), Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

/**
 * Ejecuta esta función UNA SOLA VEZ desde Apps Script (▶ Ejecutar) para registrar
 * el propietario y el PIN inicial (por defecto: 1234 — cámbialo desde la pestaña Seguridad).
 */
function configurarPropiedadesPropietario(pinInicial, correoPropietario) {
  try {
    var props = PropertiesService.getScriptProperties();
    var ss = SpreadsheetApp.openById(cfgGetProp_('ST_SPREADSHEET_ID'));
    var ownerEmail = String(correoPropietario || '').trim().toLowerCase();
    if (!ownerEmail) {
      try {
        var owner = ss.getOwner();
        if (owner && owner.getEmail()) ownerEmail = String(owner.getEmail()).trim().toLowerCase();
      } catch (e) {}
    }
    if (!ownerEmail) ownerEmail = CFG_DEFAULT_PROPS.ST_OWNER_EMAIL;

    var pin = String(pinInicial || '1234').trim();
    var current = props.getProperties();
    var toSet = {};
    if (!current.ST_SPREADSHEET_ID) toSet.ST_SPREADSHEET_ID = CFG_DEFAULT_PROPS.ST_SPREADSHEET_ID;
    if (!current.ST_SHEET_CONFIG) toSet.ST_SHEET_CONFIG = CFG_DEFAULT_PROPS.ST_SHEET_CONFIG;
    toSet.ST_OWNER_EMAIL = ownerEmail;
    if (!current.ST_OWNER_PIN_HASH || pinInicial) {
      toSet.ST_OWNER_PIN_HASH = cfgSha256_(pin);
    }
    props.setProperties(toSet, false);

    return {
      status: 'ok',
      ok: true,
      message: 'Propiedades del Propietario configuradas correctamente.',
      data: {
        ownerEmail: ownerEmail,
        pinConfigured: true,
        sheet: cfgGetProp_('ST_SHEET_CONFIG')
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  }
}

function cfgGetOwnerEmail_(ss) {
  var saved = String(PropertiesService.getScriptProperties().getProperty('ST_OWNER_EMAIL') || '').trim().toLowerCase();
  if (saved) return saved;
  try {
    var owner = ss.getOwner();
    if (owner && owner.getEmail()) return String(owner.getEmail()).trim().toLowerCase();
  } catch (e) {}
  return CFG_DEFAULT_PROPS.ST_OWNER_EMAIL;
}

function cfgGetOwnerPinHash_() {
  var h = PropertiesService.getScriptProperties().getProperty('ST_OWNER_PIN_HASH');
  return h || cfgSha256_('1234');
}

function cfgValidateOwnerCredentials_(email, pin) {
  var ss = SpreadsheetApp.openById(cfgGetProp_('ST_SPREADSHEET_ID'));
  var expectedEmail = cfgGetOwnerEmail_(ss);
  var expectedHash = cfgGetOwnerPinHash_();

  var cleanEmail = String(email || '').trim().toLowerCase();
  var cleanPin = String(pin || '').trim();

  // Si se ejecuta directamente desde GAS autenticado como el propietario sin enviar PIN, permitir si coincide sesión
  var activeEmail = '';
  try {
    activeEmail = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  } catch (e) {}

  var emailOk = (cleanEmail && cleanEmail === expectedEmail) || (!cleanEmail && activeEmail && activeEmail === expectedEmail);
  var pinOk = Boolean(cleanPin && cfgSha256_(cleanPin) === expectedHash);

  return {
    valid: Boolean(emailOk && pinOk),
    expectedEmail: expectedEmail,
    activeEmail: activeEmail
  };
}

function cfgGetSheet_(ss) {
  var sh = ss.getSheetByName(cfgGetProp_('ST_SHEET_CONFIG'));
  if (!sh) {
    var sheets = ss.getSheets();
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i].getSheetId() === 666276908 || sheets[i].getName().toLowerCase() === 'configuracion') {
        sh = sheets[i];
        break;
      }
    }
  }
  return sh;
}

function cfgReadAllTables_(sh) {
  var lastRow = Math.min(Math.max(sh.getLastRow(), 2), 180);
  var lastCol = Math.max(sh.getLastColumn(), 71);
  var values = sh.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  var result = {};

  Object.keys(CFG_TABLES_SPEC).forEach(function (key) {
    var spec = CFG_TABLES_SPEC[key];
    var limit = Math.min(values.length, spec.maxRows);
    var rows = [];
    for (var r = 1; r < limit; r++) {
      var row = spec.cols.map(function (c1) {
        return (c1 - 1 < values[r].length) ? String(values[r][c1 - 1] || '').trim() : '';
      });
      if (key === 'actividad') {
        // Evitar la fila 8 de nota informativa que no tiene factor ni descripción
        if (!row[1] && !row[2]) continue;
      }
      if (row.some(function (v) { return v !== ''; })) {
        rows.push(row);
      }
    }
    if (key === 'club') {
      var c0 = rows[0] || ['', '', '', ''];
      result.club = {
        nombre: c0[0] || '',
        direccion: c0[1] || '',
        correo: c0[2] || '',
        web: c0[3] || ''
      };
    } else {
      result[key] = rows;
    }
  });

  return result;
}

/**
 * Verifica credenciales del propietario y devuelve las 13 tablas vivas de Configuracion.
 */
function verificarPropietarioConfiguracion(payload) {
  try {
    var p = payload || {};
    var auth = cfgValidateOwnerCredentials_(p.email, p.pin);
    if (!auth.valid) {
      return {
        status: 'error',
        ok: false,
        message: 'Acceso denegado. Verifica el correo y el PIN del propietario.',
        data: null
      };
    }
    var ss = SpreadsheetApp.openById(cfgGetProp_('ST_SPREADSHEET_ID'));
    var sh = cfgGetSheet_(ss);
    if (!sh) throw new Error('No se encontró la hoja "Configuracion".');
    var tables = cfgReadAllTables_(sh);
    return {
      status: 'ok',
      ok: true,
      message: 'Propietario verificado. 13 tablas sincronizadas desde Configuracion.',
      data: {
        ownerEmail: auth.expectedEmail,
        tables: tables
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  }
}

/**
 * GET cfgBootstrap: devuelve únicamente metadatos públicos mínimos (correo enmascarado + datos públicos del club)
 * para mantener protegido el panel hasta que el propietario se autentique.
 */
function getConfiguracionPublica() {
  try {
    var ss = SpreadsheetApp.openById(cfgGetProp_('ST_SPREADSHEET_ID'));
    var sh = cfgGetSheet_(ss);
    if (!sh) throw new Error('No se encontró la hoja "Configuracion".');
    var clubVals = sh.getRange(2, 19, 1, 4).getDisplayValues()[0];
    return {
      status: 'ok',
      ok: true,
      message: 'Metadatos de configuración listos.',
      data: {
        club: {
          nombre: String(clubVals[0] || '').trim(),
          direccion: String(clubVals[1] || '').trim(),
          correo: String(clubVals[2] || '').trim(),
          web: String(clubVals[3] || '').trim()
        },
        ownerProtected: true
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  }
}

/**
 * Guarda los datos institucionales del club en Configuracion!S2:V2 (requiere credenciales de propietario).
 */
function guardarConfiguracionClub(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var p = payload || {};
    var auth = cfgValidateOwnerCredentials_(p.ownerEmail, p.ownerPin);
    if (!auth.valid) {
      return { status: 'error', ok: false, message: 'No autorizado. Solo el propietario puede modificar la configuración.', data: null };
    }
    var club = p.club || {};
    var ss = SpreadsheetApp.openById(cfgGetProp_('ST_SPREADSHEET_ID'));
    var sh = cfgGetSheet_(ss);
    if (!sh) throw new Error('No se encontró la hoja "Configuracion".');

    var rowVals = [[
      String(club.nombre || '').trim(),
      String(club.direccion || '').trim(),
      String(club.correo || '').trim(),
      String(club.web || '').trim()
    ]];
    sh.getRange(2, 19, 1, 4).setValues(rowVals);
    SpreadsheetApp.flush();

    return {
      status: 'ok',
      ok: true,
      message: 'Datos del Club guardados en Configuracion (S2:V2).',
      data: { club: club }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Guarda una o varias tablas completas en la hoja "Configuracion" respetando fórmulas activas.
 * payload: { ownerEmail, ownerPin, tableKey, rows } o { ownerEmail, ownerPin, batch: { key: rows, ... } }
 */
function guardarTablaConfiguracion(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var p = payload || {};
    var auth = cfgValidateOwnerCredentials_(p.ownerEmail, p.ownerPin);
    if (!auth.valid) {
      return { status: 'error', ok: false, message: 'No autorizado. Solo el propietario puede editar las tablas.', data: null };
    }

    var ss = SpreadsheetApp.openById(cfgGetProp_('ST_SPREADSHEET_ID'));
    var sh = cfgGetSheet_(ss);
    if (!sh) throw new Error('No se encontró la hoja "Configuracion".');

    var batch = p.batch || {};
    if (p.tableKey && Array.isArray(p.rows)) {
      batch[p.tableKey] = p.rows;
    }

    var updatedKeys = [];
    Object.keys(batch).forEach(function (key) {
      var spec = CFG_TABLES_SPEC[key];
      if (!spec || key === 'club') return;
      var newRows = Array.isArray(batch[key]) ? batch[key] : [];
      // Filtrar filas completamente vacías
      var cleanRows = newRows.filter(function (r) {
        return Array.isArray(r) && r.some(function (v) { return String(v === null || v === undefined ? '' : v).trim() !== ''; });
      });

      var startCol = spec.cols[0];
      var numCols = spec.cols.length;
      var maxDataRows = spec.maxRows - 1;
      var writeLimit = Math.min(cleanRows.length, maxDataRows);

      // Leer fórmulas existentes para NO sobrescribir columnas calculadas (ej. Concatenar)
      var existingFormulas = sh.getRange(2, startCol, maxDataRows, numCols).getFormulas();
      var currentVals = sh.getRange(2, startCol, maxDataRows, numCols).getValues();

      for (var r = 0; r < maxDataRows; r++) {
        for (var c = 0; c < numCols; c++) {
          if (existingFormulas[r][c] && String(existingFormulas[r][c]).charAt(0) === '=') {
            // Preservar fórmula intacta
            continue;
          }
          var targetVal = (r < writeLimit && cleanRows[r] && cleanRows[r][c] !== undefined)
            ? cleanRows[r][c]
            : '';
          if (String(currentVals[r][c]) !== String(targetVal)) {
            sh.getRange(2 + r, startCol + c).setValue(targetVal);
          }
        }
      }
      updatedKeys.push(key);
    });

    SpreadsheetApp.flush();
    var freshTables = cfgReadAllTables_(sh);

    return {
      status: 'ok',
      ok: true,
      message: 'Tablas guardadas y sincronizadas en Google Sheet Configuracion.',
      data: {
        updatedKeys: updatedKeys,
        tables: freshTables
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Actualiza el correo autorizado y/o el PIN SHA-256 del Propietario en PropertiesService.
 */
function actualizarSeguridadPropietario(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var p = payload || {};
    var auth = cfgValidateOwnerCredentials_(p.ownerEmail, p.ownerPin);
    if (!auth.valid) {
      return { status: 'error', ok: false, message: 'PIN o correo actual incorrectos.', data: null };
    }
    var props = PropertiesService.getScriptProperties();
    var toSet = {};
    var newEmail = String(p.newEmail || '').trim().toLowerCase();
    var newPin = String(p.newPin || '').trim();
    if (newEmail && newEmail.indexOf('@') !== -1) {
      toSet.ST_OWNER_EMAIL = newEmail;
    }
    if (newPin) {
      if (newPin.length < 4) throw new Error('El nuevo PIN debe tener al menos 4 caracteres.');
      toSet.ST_OWNER_PIN_HASH = cfgSha256_(newPin);
    }
    if (!Object.keys(toSet).length) {
      throw new Error('Ingresa un nuevo correo o un nuevo PIN para actualizar.');
    }
    props.setProperties(toSet, false);
    return {
      status: 'ok',
      ok: true,
      message: 'Credenciales de Propietario actualizadas con cifrado SHA-256.',
      data: {
        ownerEmail: toSet.ST_OWNER_EMAIL || auth.expectedEmail,
        pinChanged: Boolean(toSet.ST_OWNER_PIN_HASH)
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
