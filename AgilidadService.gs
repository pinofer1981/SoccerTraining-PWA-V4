/**
 * ============================================================================
 * SOCCERTRAINING PWA — FASE 2 (EVALUACIÓN 05/09): AGILIDAD (TEST 505)
 * Archivo: AgilidadService.gs
 * Hoja destino: 🟢SoccerTraining → "Agilidad" (Tabla Cambiodireccion, gid=422832515)
 * Carpeta Drive PDFs: "Agilidad" (ID resguardado en PropertiesService)
 * Respuestas normalizadas: { status: 'ok' | 'error', message: string, data: any }
 * ============================================================================
 */

const AGI_DEFAULT_PROPS = {
  ST_SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  ST_SHEET_AGILIDAD: 'Agilidad',
  ST_SHEET_DEPORTISTAS: 'Deportistas',
  ST_SHEET_PESOS: 'Control Peso',
  ST_FOLDER_AGILIDAD_ID: '1XmAzEwu6N_ryZ2mL94NR7_gKFfPqI4UZ',
  ST_AGI_PREFIX: 'AGL'
};

/**
 * Ejecuta esta función UNA SOLA VEZ desde el editor de Google Apps Script (▶ Ejecutar)
 * para registrar los IDs de hoja y carpeta Drive "Agilidad" en PropertiesService.
 */
function configurarPropiedadesAgilidad() {
  try {
    var props = PropertiesService.getScriptProperties();
    var current = props.getProperties();
    var toSet = {};
    Object.keys(AGI_DEFAULT_PROPS).forEach(function (k) {
      if (!current[k]) toSet[k] = AGI_DEFAULT_PROPS[k];
    });
    if (Object.keys(toSet).length) {
      props.setProperties(toSet, false);
    }
    var ss = SpreadsheetApp.openById(agiGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(agiGetProp_('ST_SHEET_AGILIDAD'));
    var folder = DriveApp.getFolderById(agiGetProp_('ST_FOLDER_AGILIDAD_ID'));
    return {
      status: 'ok',
      message: 'Propiedades de Agilidad (Test 505) configuradas correctamente.',
      data: {
        spreadsheet: ss.getName(),
        sheetAgilidad: sh ? sh.getName() : 'No encontrada',
        folderAgilidad: folder.getName(),
        prefix: agiGetProp_('ST_AGI_PREFIX')
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

function agiGetProp_(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val || AGI_DEFAULT_PROPS[key] || '';
}

function agiNormHeader_(h) {
  return String(h || '')
    .replace(/\r?\n/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function agiNormNuip_(val) {
  var d = String(val === null || val === undefined ? '' : val).replace(/\D/g, '');
  if (!d) return '';
  return d.length < 10 ? d.padStart(10, '0') : d.slice(0, 10);
}

function agiToInt_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n);
}

function agiToDec1_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n * 10) / 10;
}

function agiToDec2_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n * 100) / 100;
}

function agiParseDate_(isoStr) {
  if (!isoStr) return '';
  if (Object.prototype.toString.call(isoStr) === '[object Date]' && !isNaN(isoStr.getTime())) {
    return isoStr;
  }
  var s = String(isoStr).trim();
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  var m2 = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m2) return new Date(Number(m2[3]), Number(m2[2]) - 1, Number(m2[1]));
  return s;
}

function agiFormatISO_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  return s;
}

function agiExtractDriveId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  return m ? m[1] : '';
}

function agiBuildColIndexMap_(headers) {
  var map = {};
  (headers || []).forEach(function (h, idx) {
    var k = agiNormHeader_(h);
    if (k && map[k] === undefined) map[k] = idx;
  });
  return map;
}

function agiFindHeaderRowIndex_(values) {
  var maxScan = Math.min(values.length, 10);
  for (var r = 0; r < maxScan; r++) {
    var row = values[r] || [];
    var norm = row.map(agiNormHeader_);
    var hasNuip = norm.indexOf('nuip') !== -1;
    var hasCod = norm.indexOf('codigo test') !== -1 || norm.indexOf('código test') !== -1 || norm.indexOf('cod evaluación') !== -1 || norm.indexOf('cod evaluacion') !== -1;
    var has505 = norm.indexOf('505 izq (s)') !== -1;
    if (hasNuip && (hasCod || has505)) return r;
  }
  return 0;
}

function agiGetCell_(row, colMap, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var idx = colMap[agiNormHeader_(aliases[i])];
    if (idx !== undefined && idx < row.length) {
      return row[idx];
    }
  }
  return '';
}

function agiFindColIdx_(colMap, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var idx = colMap[agiNormHeader_(aliases[i])];
    if (idx !== undefined) return idx;
  }
  return -1;
}

function agiGetSheet_(ss) {
  var name = agiGetProp_('ST_SHEET_AGILIDAD');
  var sh = ss.getSheetByName(name) || ss.getSheetByName('Agilidad') || ss.getSheetByName('Cambiodireccion');
  if (!sh) throw new Error('No se encontró la hoja "' + name + '" en 🟢SoccerTraining.');
  return sh;
}

function agiFindLastDataRow_(sh, headerRow1, colIdxNuip, colIdxCod) {
  var lastRow = sh.getLastRow();
  if (lastRow <= headerRow1) return headerRow1;
  var numRows = lastRow - headerRow1;
  var nuipVals = colIdxNuip >= 0 ? sh.getRange(headerRow1 + 1, colIdxNuip + 1, numRows, 1).getValues() : [];
  var codVals = colIdxCod >= 0 ? sh.getRange(headerRow1 + 1, colIdxCod + 1, numRows, 1).getValues() : [];
  for (var i = numRows - 1; i >= 0; i--) {
    var n = nuipVals[i] ? String(nuipVals[i][0] || '').trim() : '';
    var c = codVals[i] ? String(codVals[i][0] || '').trim() : '';
    if (n || c) return headerRow1 + 1 + i;
  }
  return headerRow1;
}

function agiNextCodigo_(sh, headerRow1, colIdxCod) {
  var prefix = agiGetProp_('ST_AGI_PREFIX') || 'AGL';
  var lastRow = sh.getLastRow();
  var maxNum = 0;
  if (lastRow > headerRow1 && colIdxCod >= 0) {
    var vals = sh.getRange(headerRow1 + 1, colIdxCod + 1, lastRow - headerRow1, 1).getValues();
    vals.forEach(function (r) {
      var s = String(r[0] || '').trim().toUpperCase();
      var m = s.match(/^(?:AGL|AGI)\s*0*(\d+)$/);
      if (m) {
        var n = parseInt(m[1], 10);
        if (!isNaN(n) && n > maxNum) maxNum = n;
      }
    });
  }
  return prefix + String(maxNum + 1).padStart(4, '0');
}

function agiMapRowToRecord_(row, colMap, rowNumber, depByNuip) {
  var nuip = agiNormNuip_(agiGetCell_(row, colMap, ['NUIP']));
  var cod = String(agiGetCell_(row, colMap, ['Codigo Test', 'Código Test', 'Cod Evaluación', 'Cod Evaluacion']) || '').trim();
  if (!nuip && !cod) return null;

  var dep = depByNuip[nuip] || {};
  return {
    rowNumber: rowNumber,
    codEvaluacion: cod,
    nuip: nuip,
    deportistas: String(agiGetCell_(row, colMap, ['Deportistas', 'Deportista']) || dep.deportistas || '').trim(),
    equipo: String(agiGetCell_(row, colMap, ['Equipo']) || dep.equipo || '').trim(),
    posicionPrincipal: String(agiGetCell_(row, colMap, ['Posición Principal', 'Posicion Principal']) || dep.posicionPrincipal || '').trim(),
    fechaNacimiento: agiFormatISO_(agiGetCell_(row, colMap, ['Fecha de Nacimiento', 'Fecha Nacimiento']) || dep.fechaNacimiento || ''),
    edad: agiToDec2_(agiGetCell_(row, colMap, ['Edad', 'Edad Decimal']) || dep.edadDecimal || ''),
    pesoKg: agiToDec2_(agiGetCell_(row, colMap, ['Peso (kg)', 'Peso (Kg)']) || dep.pesoKg || ''),
    tallaCm: agiToInt_(agiGetCell_(row, colMap, ['Talla (Cm)', 'Talla(Cm)']) || dep.tallaCm || ''),
    sexo: String(agiGetCell_(row, colMap, ['Sexo']) || dep.sexo || '').trim(),
    fotoUrl: dep.fotoUrl || '',
    correoDeportista: dep.correoDeportista || '',
    whatsappDeportista: dep.whatsappDeportista || '',
    acudiente: dep.acudiente || '',
    correoAcudiente: dep.correoAcudiente || '',
    whatsappAcudiente: dep.whatsappAcudiente || '',
    fechaEvaluacion: agiFormatISO_(agiGetCell_(row, colMap, ['Fecha Evaluación', 'Fecha de Evaluación', 'Fecha Evaluacion'])),
    piernaDominante: String(agiGetCell_(row, colMap, ['Pierna dominante', 'Pierna Dominante']) || '').trim(),
    t505Izq: agiToDec2_(agiGetCell_(row, colMap, ['505 Izq (s)', '505 Izq'])),
    t505Der: agiToDec2_(agiGetCell_(row, colMap, ['505 Der (s)', '505 Der'])),
    mejorTiempo: agiToDec2_(agiGetCell_(row, colMap, ['Mejor Tiempo (s)', 'Mejor Tiempo'])),
    asimetria: agiToDec1_(agiGetCell_(row, colMap, ['Asimetría (%)', 'Asimetria (%)'])),
    percentil: agiToInt_(agiGetCell_(row, colMap, ['Percentil'])),
    perfil: String(agiGetCell_(row, colMap, ['Perfil']) || '').trim(),
    recomendacion: String(agiGetCell_(row, colMap, ['Recomendación', 'Recomendacion']) || '').trim()
  };
}

function agiReadLatestPesosByNuip_(ss) {
  var map = {};
  var sh = ss.getSheetByName(agiGetProp_('ST_SHEET_PESOS')) || ss.getSheetByName('Control Peso');
  if (!sh || sh.getLastRow() < 2) return map;
  var vals = sh.getDataRange().getValues();
  var hMap = agiBuildColIndexMap_(vals[0] || []);
  for (var r = 1; r < vals.length; r++) {
    var row = vals[r];
    var nuip = agiNormNuip_(agiGetCell_(row, hMap, ['NUIP']));
    if (!nuip) continue;
    var fecha = agiFormatISO_(agiGetCell_(row, hMap, ['Fecha de Evaluación', 'Fecha Evaluación']));
    var peso = agiToDec2_(agiGetCell_(row, hMap, ['Peso (kg)', 'Peso (Kg)']));
    var talla = agiToInt_(agiGetCell_(row, hMap, ['Talla (Cm)', 'Talla(Cm)']));
    if (!map[nuip] || (fecha && (!map[nuip].fecha || fecha >= map[nuip].fecha))) {
      map[nuip] = {
        fecha: fecha,
        pesoKg: peso !== '' ? peso : (map[nuip] ? map[nuip].pesoKg : ''),
        tallaCm: talla !== '' ? talla : (map[nuip] ? map[nuip].tallaCm : '')
      };
    }
  }
  return map;
}

/**
 * Carga inicial del módulo Agilidad (Test 505).
 */
function getAgilidadBootstrap() {
  try {
    var ss = SpreadsheetApp.openById(agiGetProp_('ST_SPREADSHEET_ID'));
    var shDep = ss.getSheetByName(agiGetProp_('ST_SHEET_DEPORTISTAS'));
    var shAgi = agiGetSheet_(ss);
    var latestPesos = agiReadLatestPesosByNuip_(ss);

    var deportistas = [];
    var depByNuip = {};
    var equiposSet = {};

    if (shDep && shDep.getLastRow() >= 2) {
      var depVals = shDep.getDataRange().getValues();
      var depMap = agiBuildColIndexMap_(depVals[0] || []);
      for (var r = 1; r < depVals.length; r++) {
        var row = depVals[r];
        var nuip = agiNormNuip_(agiGetCell_(row, depMap, ['NUIP']));
        var nombre = String(agiGetCell_(row, depMap, ['Deportistas', 'Deportista']) || '').trim();
        var equipo = String(agiGetCell_(row, depMap, ['Equipo']) || '').trim();
        if (!nuip && !nombre) continue;
        if (equipo) equiposSet[equipo] = true;

        var linkFoto = String(agiGetCell_(row, depMap, ['Link de foto', 'Link Foto', 'Foto']) || '').trim();
        var fid = agiExtractDriveId_(linkFoto);
        var fotoUrl = fid ? ('https://drive.google.com/thumbnail?id=' + fid + '&sz=w400') : linkFoto;
        var bio = latestPesos[nuip] || {};

        var item = {
          nuip: nuip,
          deportistas: nombre,
          equipo: equipo,
          posicionPrincipal: String(agiGetCell_(row, depMap, ['Posición Principal', 'Posicion Principal']) || '').trim(),
          fechaNacimiento: agiFormatISO_(agiGetCell_(row, depMap, ['Fecha Nacimiento', 'Fecha de Nacimiento'])),
          edadDecimal: agiToDec2_(agiGetCell_(row, depMap, ['Edad Decimal', 'Edad'])),
          pesoKg: bio.pesoKg !== undefined ? bio.pesoKg : '',
          tallaCm: bio.tallaCm !== undefined ? bio.tallaCm : '',
          sexo: String(agiGetCell_(row, depMap, ['Sexo']) || '').trim(),
          fotoUrl: fotoUrl,
          correoDeportista: String(agiGetCell_(row, depMap, ['Correo Electronico Deportista', 'Correo Electrónico Deportista']) || '').trim(),
          whatsappDeportista: String(agiGetCell_(row, depMap, ['Whatsaap Deportista', 'Whatsapp Deportista', 'WhatsApp Deportista']) || '').replace(/\D/g, ''),
          acudiente: String(agiGetCell_(row, depMap, ['Acudiente']) || '').trim(),
          correoAcudiente: String(agiGetCell_(row, depMap, ['Correo Electronico', 'Correo Electrónico', 'Correo Acudiente']) || '').trim(),
          whatsappAcudiente: String(agiGetCell_(row, depMap, ['Whatsaap Acudiente', 'Whatsapp Acudiente', 'WhatsApp Acudiente']) || '').replace(/\D/g, '')
        };
        deportistas.push(item);
        if (nuip) depByNuip[nuip] = item;
      }
    }

    var registros = [];
    var nextCodigo = (agiGetProp_('ST_AGI_PREFIX') || 'AGL') + '0001';
    if (shAgi && shAgi.getLastRow() >= 1) {
      var agVals = shAgi.getDataRange().getValues();
      var headerRowIdx = agiFindHeaderRowIndex_(agVals);
      var colMap = agiBuildColIndexMap_(agVals[headerRowIdx] || []);
      var colIdxCod = agiFindColIdx_(colMap, ['Codigo Test', 'Código Test', 'Cod Evaluación', 'Cod Evaluacion']);

      for (var i = headerRowIdx + 1; i < agVals.length; i++) {
        var rec = agiMapRowToRecord_(agVals[i], colMap, i + 1, depByNuip);
        if (rec) {
          if (rec.equipo) equiposSet[rec.equipo] = true;
          registros.push(rec);
        }
      }
      nextCodigo = agiNextCodigo_(shAgi, headerRowIdx + 1, colIdxCod);
    }

    var props = PropertiesService.getScriptProperties();
    var wabaConfigured = !!(props.getProperty('ST_WABA_PHONE_ID') && props.getProperty('ST_WABA_TOKEN'));

    return {
      status: 'ok',
      message: 'Datos de Agilidad (Test 505) cargados.',
      data: {
        nextCodigo: nextCodigo,
        equipos: Object.keys(equiposSet).sort(),
        deportistas: deportistas,
        registros: registros,
        wabaConfigured: wabaConfigured
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

/**
 * Construye únicamente las columnas editables de la hoja "Agilidad" (tabla Cambiodireccion).
 * Preserva intactas las 14 columnas de fórmulas (Cols 2–10 y Cols 16–20).
 */
function agiBuildEditableColumnWrites_(colMap, payload, isNew, nextCod) {
  var writes = [];
  function pushCol(aliases, value) {
    var idx = agiFindColIdx_(colMap, aliases);
    if (idx >= 0) writes.push({ col1: idx + 1, value: value });
  }

  pushCol(['NUIP'], agiNormNuip_(payload.nuip));
  if (isNew) {
    pushCol(['Codigo Test', 'Código Test', 'Cod Evaluación', 'Cod Evaluacion'], nextCod);
  }
  pushCol(['Fecha Evaluación', 'Fecha de Evaluación', 'Fecha Evaluacion'], agiParseDate_(payload.fechaEvaluacion));
  pushCol(['Pierna dominante', 'Pierna Dominante'], String(payload.piernaDominante || '').trim());
  pushCol(['505 Izq (s)', '505 Izq'], agiToDec2_(payload.t505Izq));
  pushCol(['505 Der (s)', '505 Der'], agiToDec2_(payload.t505Der));
  return writes;
}

function agiApplyWrites_(sh, rowNumber, writes) {
  if (!writes || !writes.length) return;
  writes.sort(function (a, b) { return a.col1 - b.col1; });
  var i = 0;
  while (i < writes.length) {
    var startCol = writes[i].col1;
    var vals = [writes[i].value];
    var j = i + 1;
    while (j < writes.length && writes[j].col1 === startCol + vals.length) {
      vals.push(writes[j].value);
      j++;
    }
    sh.getRange(rowNumber, startCol, 1, vals.length).setValues([vals]);
    i = j;
  }
}

function agiValidatePayload_(payload) {
  if (!agiNormNuip_(payload.nuip)) return 'El campo NUIP es obligatorio.';
  var pierna = String(payload.piernaDominante || '').trim();
  if (pierna !== 'Derecha' && pierna !== 'Izquierda') return 'Debe seleccionar Pierna dominante (Derecha o Izquierda).';
  var izq = agiToDec2_(payload.t505Izq);
  var der = agiToDec2_(payload.t505Der);
  if (izq === '' || izq <= 0) return 'El campo "505 Izq (s)" es obligatorio y debe ser mayor a 0.';
  if (der === '' || der <= 0) return 'El campo "505 Der (s)" es obligatorio y debe ser mayor a 0.';
  return '';
}

function guardarAgilidad(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var errMsg = agiValidatePayload_(payload || {});
    if (errMsg) return { status: 'error', message: errMsg, data: null };

    var ss = SpreadsheetApp.openById(agiGetProp_('ST_SPREADSHEET_ID'));
    var sh = agiGetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = agiFindHeaderRowIndex_(allVals);
    var headerRow1 = headerRowIdx + 1;
    var headers = allVals[headerRowIdx] || [];
    var colMap = agiBuildColIndexMap_(headers);
    var colIdxNuip = agiFindColIdx_(colMap, ['NUIP']);
    var colIdxCod = agiFindColIdx_(colMap, ['Codigo Test', 'Código Test', 'Cod Evaluación', 'Cod Evaluacion']);

    var lastDataRow = agiFindLastDataRow_(sh, headerRow1, colIdxNuip, colIdxCod);
    var targetRow = lastDataRow + 1;

    if (targetRow > sh.getMaxRows()) {
      sh.insertRowAfter(lastDataRow);
    }

    if (lastDataRow > headerRow1) {
      var totalCols = headers.length;
      var templateFormulas = sh.getRange(lastDataRow, 1, 1, totalCols).getFormulas()[0];
      var targetFormulas = sh.getRange(targetRow, 1, 1, totalCols).getFormulas()[0];
      for (var c = 0; c < totalCols; c++) {
        if (templateFormulas[c] && !targetFormulas[c]) {
          sh.getRange(lastDataRow, c + 1).copyTo(sh.getRange(targetRow, c + 1), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
        }
      }
    }

    var nextCod = agiNextCodigo_(sh, headerRow1, colIdxCod);
    var writes = agiBuildEditableColumnWrites_(colMap, payload, true, nextCod);
    agiApplyWrites_(sh, targetRow, writes);
    SpreadsheetApp.flush();

    var refreshed = getAgilidadBootstrap();
    var savedRec = null;
    if (refreshed.status === 'ok' && refreshed.data && refreshed.data.registros) {
      savedRec = refreshed.data.registros.filter(function (x) { return x.codEvaluacion === nextCod; })[0] || null;
    }

    return {
      status: 'ok',
      message: 'Evaluación Agilidad 505 ' + nextCod + ' guardada con éxito.',
      data: {
        codEvaluacion: nextCod,
        registro: savedRec,
        bootstrap: refreshed.status === 'ok' ? refreshed.data : null
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  } finally {
    lock.releaseLock();
  }
}

function editarAgilidadPorCodigo(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cod = String((payload && payload.codEvaluacion) || '').trim().toUpperCase();
    if (!cod) return { status: 'error', message: 'Debe seleccionar un Cod Evaluación válido para editar.', data: null };

    var errMsg = agiValidatePayload_(payload || {});
    if (errMsg) return { status: 'error', message: errMsg, data: null };

    var ss = SpreadsheetApp.openById(agiGetProp_('ST_SPREADSHEET_ID'));
    var sh = agiGetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = agiFindHeaderRowIndex_(allVals);
    var colMap = agiBuildColIndexMap_(allVals[headerRowIdx] || []);
    var colIdxCod = agiFindColIdx_(colMap, ['Codigo Test', 'Código Test', 'Cod Evaluación', 'Cod Evaluacion']);
    if (colIdxCod < 0) return { status: 'error', message: 'No se encontró la columna Codigo Test en Agilidad.', data: null };

    var targetRow = -1;
    for (var r = headerRowIdx + 1; r < allVals.length; r++) {
      if (String(allVals[r][colIdxCod] || '').trim().toUpperCase() === cod) {
        targetRow = r + 1;
        break;
      }
    }
    if (targetRow < 0) {
      return { status: 'error', message: 'No se encontró el registro ' + cod + ' en Agilidad.', data: null };
    }

    var writes = agiBuildEditableColumnWrites_(colMap, payload, false, cod);
    agiApplyWrites_(sh, targetRow, writes);
    SpreadsheetApp.flush();

    var refreshed = getAgilidadBootstrap();
    var updatedRec = null;
    if (refreshed.status === 'ok' && refreshed.data && refreshed.data.registros) {
      updatedRec = refreshed.data.registros.filter(function (x) { return x.codEvaluacion === cod; })[0] || null;
    }

    return {
      status: 'ok',
      message: 'Evaluación Agilidad 505 ' + cod + ' editada y guardada con éxito.',
      data: {
        codEvaluacion: cod,
        registro: updatedRec,
        bootstrap: refreshed.status === 'ok' ? refreshed.data : null
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  } finally {
    lock.releaseLock();
  }
}

function eliminarAgilidadPorCodigo(codEvaluacion) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cod = String(codEvaluacion || '').trim().toUpperCase();
    if (!cod) return { status: 'error', message: 'Cod Evaluación requerido para eliminar.', data: null };

    var ss = SpreadsheetApp.openById(agiGetProp_('ST_SPREADSHEET_ID'));
    var sh = agiGetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = agiFindHeaderRowIndex_(allVals);
    var colMap = agiBuildColIndexMap_(allVals[headerRowIdx] || []);
    var colIdxCod = agiFindColIdx_(colMap, ['Codigo Test', 'Código Test', 'Cod Evaluación', 'Cod Evaluacion']);

    var targetRow = -1;
    for (var r = headerRowIdx + 1; r < allVals.length; r++) {
      if (String(allVals[r][colIdxCod] || '').trim().toUpperCase() === cod) {
        targetRow = r + 1;
        break;
      }
    }
    if (targetRow < 0) {
      return { status: 'error', message: 'No se encontró el registro ' + cod + ' para eliminar.', data: null };
    }

    sh.deleteRow(targetRow);
    SpreadsheetApp.flush();

    var refreshed = getAgilidadBootstrap();
    return {
      status: 'ok',
      message: 'Evaluación Agilidad 505 ' + cod + ' eliminada correctamente.',
      data: {
        codEvaluacion: cod,
        bootstrap: refreshed.status === 'ok' ? refreshed.data : null
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * GENERACIÓN DE INFORME PDF EN DRIVE (CARPETA "Agilidad") Y ENVÍO CORREO / WA
 * ============================================================================ */

function agiEscHtml_(str) {
  return String(str === null || str === undefined ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function agiBadgeStyle_(val) {
  var v = String(val || '').trim().toLowerCase();
  if (v === 'excelente' || v === 'mantener') {
    return 'background:#B7E0CD;color:#137333;border:1px solid #137333;';
  }
  if (v === 'bueno' || v.indexOf('trabajo unilateral') !== -1) {
    return 'background:#FBE8B1;color:#AF5F00;border:1px solid #AF5F00;';
  }
  if (v.indexOf('déficit') !== -1 || v.indexOf('deficit') !== -1 || v.indexOf('programa específico') !== -1 || v.indexOf('programa especifico') !== -1) {
    return 'background:#F4C6C3;color:#A40E0E;border:1px solid #A40E0E;';
  }
  return 'background:#EFF6FF;color:#0B2249;border:1px solid #DBE4F0;';
}

function agiBuildPdfHtml_(rec, club) {
  var primary = (club && club.primary) || '#0B2249';
  var secondary = (club && club.secondary) || '#153E7E';
  var accent = (club && club.accent) || '#0284C7';
  var clubName = (club && club.name) || 'SoccerTraining — SPORTACADEMY V4.1';
  var clubMotto = (club && club.motto) || 'Informe de Evaluación de Agilidad (Test 505)';
  var clubEmail = (club && club.email) || '';
  var clubWa = (club && club.whatsapp) || '';
  var logoHtml = (club && club.logo)
    ? '<img src="' + agiEscHtml_(club.logo) + '" style="width:52px;height:52px;border-radius:10px;object-fit:cover;border:2px solid rgba(255,255,255,0.4);" />'
    : '<div style="width:52px;height:52px;border-radius:10px;background:rgba(255,255,255,0.16);display:flex;align-items:center;justify-content:center;font-weight:900;font-size:17px;color:#fff;">505</div>';

  var fmt = function (v, suf) {
    if (v === '' || v === null || v === undefined) return '—';
    return agiEscHtml_(String(v) + (suf || ''));
  };

  return '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>'
    + '@page { size: letter portrait; margin: 14mm; }'
    + 'body { font-family: Arial, Helvetica, sans-serif; color: #0F172A; margin: 0; padding: 0; font-size: 12px; }'
    + '.hdr { background: linear-gradient(135deg, ' + primary + ', ' + secondary + '); color: #fff; padding: 16px 20px; border-radius: 12px; display: table; width: 100%; box-sizing: border-box; margin-bottom: 14px; }'
    + '.hdr-left { display: table-cell; vertical-align: middle; width: 64px; }'
    + '.hdr-mid { display: table-cell; vertical-align: middle; }'
    + '.hdr-right { display: table-cell; vertical-align: middle; text-align: right; }'
    + '.club-title { font-size: 17px; font-weight: 800; margin: 0 0 2px 0; }'
    + '.club-sub { font-size: 11px; opacity: 0.9; margin: 0; }'
    + '.cod-pill { display: inline-block; background: rgba(255,255,255,0.18); border: 1px solid rgba(255,255,255,0.35); padding: 6px 12px; border-radius: 999px; font-weight: 800; font-size: 12px; }'
    + '.card { border: 1px solid #DBE4F0; border-radius: 10px; padding: 12px 14px; margin-bottom: 12px; background: #fff; }'
    + '.card-title { font-size: 12px; font-weight: 800; color: ' + primary + '; text-transform: uppercase; letter-spacing: 0.5px; border-bottom: 2px solid ' + accent + '; padding-bottom: 5px; margin: 0 0 10px 0; }'
    + 'table.grid { width: 100%; border-collapse: collapse; }'
    + 'table.grid td { padding: 5px 8px; vertical-align: top; border-bottom: 1px solid #EFF6FF; }'
    + '.lbl { font-size: 10px; color: #475569; text-transform: uppercase; font-weight: 700; display: block; }'
    + '.val { font-size: 13px; color: #0F172A; font-weight: 700; margin-top: 2px; display: block; }'
    + '.kpi-row { width: 100%; border-collapse: separate; border-spacing: 8px 0; margin: 0 -8px; }'
    + '.kpi-box { background: #F4F7FC; border: 1px solid #DBE4F0; border-radius: 8px; padding: 10px; text-align: center; width: 33.3%; }'
    + '.kpi-num { font-size: 20px; font-weight: 900; color: ' + primary + '; margin: 4px 0; }'
    + '.badge { display: inline-block; padding: 5px 12px; border-radius: 999px; font-size: 11px; font-weight: 800; }'
    + '.footer { margin-top: 14px; padding-top: 8px; border-top: 1px solid #DBE4F0; font-size: 10px; color: #475569; text-align: center; }'
    + '</style></head><body>'
    + '<div class="hdr">'
    + '  <div class="hdr-left">' + logoHtml + '</div>'
    + '  <div class="hdr-mid"><div class="club-title">' + agiEscHtml_(clubName) + '</div><div class="club-sub">' + agiEscHtml_(clubMotto) + '</div></div>'
    + '  <div class="hdr-right"><span class="cod-pill">' + fmt(rec.codEvaluacion) + '</span><div style="font-size:10px;margin-top:4px;opacity:0.9;">Fecha: ' + fmt(rec.fechaEvaluacion) + '</div></div>'
    + '</div>'

    + '<div class="card">'
    + '  <div class="card-title">1. Datos Deportivos</div>'
    + '  <table class="grid">'
    + '    <tr>'
    + '      <td style="width:40%;"><span class="lbl">Deportista</span><span class="val">' + fmt(rec.deportistas) + '</span></td>'
    + '      <td style="width:30%;"><span class="lbl">Equipo</span><span class="val">' + fmt(rec.equipo) + '</span></td>'
    + '      <td style="width:30%;"><span class="lbl">Posición Principal</span><span class="val">' + fmt(rec.posicionPrincipal) + '</span></td>'
    + '    </tr>'
    + '    <tr>'
    + '      <td><span class="lbl">NUIP</span><span class="val">' + fmt(rec.nuip) + '</span></td>'
    + '      <td><span class="lbl">Edad / Sexo</span><span class="val">' + fmt(rec.edad, ' años') + ' · ' + fmt(rec.sexo) + '</span></td>'
    + '      <td><span class="lbl">Peso / Talla</span><span class="val">' + fmt(rec.pesoKg, ' kg') + ' · ' + fmt(rec.tallaCm, ' cm') + '</span></td>'
    + '    </tr>'
    + '  </table>'
    + '</div>'

    + '<div class="card">'
    + '  <div class="card-title">2. Resultados Test 505 (Cambio de Dirección 180°)</div>'
    + '  <table class="grid">'
    + '    <tr>'
    + '      <td style="width:33.3%;"><span class="lbl">Pierna Dominante</span><span class="val">' + fmt(rec.piernaDominante) + '</span></td>'
    + '      <td style="width:33.3%;"><span class="lbl">505 Izquierda (s)</span><span class="val">' + fmt(rec.t505Izq, ' s') + '</span></td>'
    + '      <td style="width:33.3%;"><span class="lbl">505 Derecha (s)</span><span class="val">' + fmt(rec.t505Der, ' s') + '</span></td>'
    + '    </tr>'
    + '  </table>'
    + '</div>'

    + '<div class="card">'
    + '  <div class="card-title">3. Índices de Agilidad y Diagnóstico COD</div>'
    + '  <table class="kpi-row">'
    + '    <tr>'
    + '      <td class="kpi-box"><span class="lbl">Mejor Tiempo</span><div class="kpi-num">' + fmt(rec.mejorTiempo, ' s') + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">Asimetría</span><div class="kpi-num">' + fmt(rec.asimetria, ' %') + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">Percentil</span><div class="kpi-num">P' + fmt(rec.percentil) + '</div></td>'
    + '    </tr>'
    + '  </table>'
    + '  <table class="grid" style="margin-top:12px;">'
    + '    <tr>'
    + '      <td style="width:50%;"><span class="lbl">Perfil COD</span><div style="margin-top:6px;"><span class="badge" style="' + agiBadgeStyle_(rec.perfil) + '">' + fmt(rec.perfil) + '</span></div></td>'
    + '      <td style="width:50%;"><span class="lbl">Recomendación</span><div style="margin-top:6px;"><span class="badge" style="' + agiBadgeStyle_(rec.recomendacion) + '">' + fmt(rec.recomendacion) + '</span></div></td>'
    + '    </tr>'
    + '  </table>'
    + '</div>'

    + '<div class="footer">'
    + '  Documento generado automáticamente por ' + agiEscHtml_(clubName)
    + (clubEmail ? ' · ' + agiEscHtml_(clubEmail) : '')
    + (clubWa ? ' · WhatsApp: ' + agiEscHtml_(clubWa) : '')
    + '</div>'
    + '</body></html>';
}

function generarInformeAgilidadPdf(payload) {
  try {
    var rec = (payload && payload.registro) || payload || {};
    var club = (payload && payload.club) || {};
    var cod = String(rec.codEvaluacion || 'AGL').trim();
    var nombre = String(rec.deportistas || 'Deportista').trim().replace(/[\\/:*?"<>|]+/g, '');
    var fileName = cod + ' - ' + nombre + '.pdf';

    var html = agiBuildPdfHtml_(rec, club);
    var pdfBlob = HtmlService.createHtmlOutput(html).getAs(MimeType.PDF).setName(fileName);

    var folderId = agiGetProp_('ST_FOLDER_AGILIDAD_ID');
    var folder = DriveApp.getFolderById(folderId);
    var existing = folder.getFilesByName(fileName);
    while (existing.hasNext()) {
      existing.next().setTrashed(true);
    }
    var file = folder.createFile(pdfBlob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return {
      status: 'ok',
      message: 'Informe PDF de Agilidad 505 generado y guardado en Drive (carpeta Agilidad).',
      data: {
        fileId: file.getId(),
        fileName: fileName,
        driveUrl: file.getUrl(),
        base64: Utilities.base64Encode(pdfBlob.getBytes())
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

function enviarInformeAgilidad(payload) {
  try {
    var rec = (payload && payload.registro) || {};
    var club = (payload && payload.club) || {};
    var canales = (payload && payload.canales) || {};
    var pdfInfo = payload && payload.pdfInfo ? payload.pdfInfo : null;

    if (!pdfInfo || !pdfInfo.fileId) {
      var gen = generarInformeAgilidadPdf({ registro: rec, club: club });
      if (gen.status !== 'ok') return gen;
      pdfInfo = gen.data;
    }

    var file = DriveApp.getFileById(pdfInfo.fileId);
    var pdfBlob = file.getBlob();
    var clubName = (club && club.name) || 'SoccerTraining';
    var asunto = 'Informe Agilidad Test 505 (' + (rec.codEvaluacion || '') + ') — ' + (rec.deportistas || '');

    var resumenTxt = '⚡ *INFORME AGILIDAD TEST 505 — ' + clubName + '*\n'
      + '• Deportista: ' + (rec.deportistas || '—') + '\n'
      + '• Equipo: ' + (rec.equipo || '—') + '\n'
      + '• Código: ' + (rec.codEvaluacion || '—') + ' | Fecha: ' + (rec.fechaEvaluacion || '—') + '\n'
      + '• Pierna dominante: ' + (rec.piernaDominante || '—') + '\n'
      + '• 505 Izq: ' + (rec.t505Izq || '—') + ' s | 505 Der: ' + (rec.t505Der || '—') + ' s\n'
      + '• Mejor Tiempo: ' + (rec.mejorTiempo || '—') + ' s | Asimetría: ' + (rec.asimetria || '—') + '% | Percentil: ' + (rec.percentil !== '' ? rec.percentil : '—') + '\n'
      + '• Perfil: ' + (rec.perfil || '—') + ' | Recomendación: ' + (rec.recomendacion || '—') + '\n'
      + '📄 Descargar PDF: ' + pdfInfo.driveUrl;

    var enviados = [];
    var waLinks = [];

    if (canales.emailAlumno && rec.correoDeportista) {
      MailApp.sendEmail({
        to: rec.correoDeportista,
        subject: asunto,
        body: 'Hola ' + (rec.deportistas || '') + ',\n\nAdjuntamos tu informe de Agilidad Test 505 (' + (rec.codEvaluacion || '') + ').\n\nEnlace en Drive: ' + pdfInfo.driveUrl + '\n\nAtentamente,\n' + clubName,
        attachments: [pdfBlob]
      });
      enviados.push('Correo Alumno (' + rec.correoDeportista + ')');
    }

    if (canales.emailAcudiente && rec.correoAcudiente) {
      MailApp.sendEmail({
        to: rec.correoAcudiente,
        subject: asunto,
        body: 'Cordial saludo ' + (rec.acudiente || 'Acudiente') + ',\n\nAdjuntamos el informe de Agilidad Test 505 de ' + (rec.deportistas || '') + ' (' + (rec.codEvaluacion || '') + ').\n\nEnlace en Drive: ' + pdfInfo.driveUrl + '\n\nAtentamente,\n' + clubName,
        attachments: [pdfBlob]
      });
      enviados.push('Correo Acudiente (' + rec.correoAcudiente + ')');
    }

    var props = PropertiesService.getScriptProperties();
    var wabaPhoneId = props.getProperty('ST_WABA_PHONE_ID');
    var wabaToken = props.getProperty('ST_WABA_TOKEN');

    function normWa_(num) {
      var d = String(num || '').replace(/\D/g, '');
      if (!d) return '';
      return d.length === 10 ? ('57' + d) : d;
    }

    function sendWa_(label, rawPhone) {
      var phone = normWa_(rawPhone);
      if (!phone) return;
      if (wabaPhoneId && wabaToken) {
        var url = 'https://graph.facebook.com/v19.0/' + wabaPhoneId + '/messages';
        var resp = UrlFetchApp.fetch(url, {
          method: 'post',
          contentType: 'application/json',
          headers: { Authorization: 'Bearer ' + wabaToken },
          payload: JSON.stringify({
            messaging_product: 'whatsapp',
            to: phone,
            type: 'text',
            text: { body: resumenTxt }
          }),
          muteHttpExceptions: true
        });
        if (resp.getResponseCode() >= 200 && resp.getResponseCode() < 300) {
          enviados.push('WhatsApp Business ' + label + ' (+' + phone + ')');
          return;
        }
      }
      waLinks.push({
        label: label,
        phone: phone,
        url: 'https://wa.me/' + phone + '?text=' + encodeURIComponent(resumenTxt)
      });
      enviados.push('WhatsApp ' + label + ' (+' + phone + ')');
    }

    if (canales.waAlumno && rec.whatsappDeportista) {
      sendWa_('Alumno', rec.whatsappDeportista);
    }
    if (canales.waAcudiente && rec.whatsappAcudiente) {
      sendWa_('Acudiente', rec.whatsappAcudiente);
    }

    return {
      status: 'ok',
      message: 'Enviado Correctamente',
      data: {
        enviados: enviados,
        waLinks: waLinks,
        pdfInfo: pdfInfo
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}
