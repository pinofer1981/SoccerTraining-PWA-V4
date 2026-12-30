/**
 * ============================================================================
 * SOCCERTRAINING PWA — FASE 2 (EVALUACIÓN 03/09): CONTROL SALTOS (SJ, CMJ, RSI Mod)
 * Archivo: SaltosService.gs
 * Hoja destino: 🟢SoccerTraining → "Saltos" (Tabla Saltos Verticales, gid=1022367637)
 * Carpeta Drive PDFs: "Saltos" (ID resguardado en PropertiesService)
 * Respuestas normalizadas: { status: 'ok' | 'error', message: string, data: any }
 * ============================================================================
 */

const SLT_DEFAULT_PROPS = {
  ST_SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  ST_SHEET_SALTOS: 'Saltos',
  ST_SHEET_DEPORTISTAS: 'Deportistas',
  ST_SHEET_PESOS: 'Control Peso',
  ST_FOLDER_SALTOS_ID: '1qLQ38hUxvSqI_QGzs8f9Y0xYu8Zjklgf',
  ST_SLT_PREFIX: 'SLT'
};

/**
 * Ejecuta esta función UNA SOLA VEZ desde el editor de Google Apps Script (▶ Ejecutar)
 * para registrar los IDs de hoja y carpeta Drive "Saltos" en PropertiesService.
 */
function configurarPropiedadesSaltos() {
  try {
    var props = PropertiesService.getScriptProperties();
    var current = props.getProperties();
    var toSet = {};
    Object.keys(SLT_DEFAULT_PROPS).forEach(function (k) {
      if (!current[k]) toSet[k] = SLT_DEFAULT_PROPS[k];
    });
    if (Object.keys(toSet).length) {
      props.setProperties(toSet, false);
    }
    var ss = SpreadsheetApp.openById(sltGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(sltGetProp_('ST_SHEET_SALTOS'));
    var folder = DriveApp.getFolderById(sltGetProp_('ST_FOLDER_SALTOS_ID'));
    return {
      status: 'ok',
      message: 'Propiedades de Control Saltos configuradas correctamente.',
      data: {
        spreadsheet: ss.getName(),
        sheetSaltos: sh ? sh.getName() : 'No encontrada',
        folderSaltos: folder.getName()
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

function sltGetProp_(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val || SLT_DEFAULT_PROPS[key] || '';
}

function sltNormHeader_(h) {
  return String(h || '')
    .replace(/\r?\n/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function sltNormNuip_(val) {
  var d = String(val === null || val === undefined ? '' : val).replace(/\D/g, '');
  if (!d) return '';
  return d.length < 10 ? d.padStart(10, '0') : d.slice(0, 10);
}

function sltToDec2_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n * 100) / 100;
}

function sltParseDate_(isoStr) {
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

function sltFormatISO_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  return s;
}

function sltExtractDriveId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  return m ? m[1] : '';
}

function sltBuildColIndexMap_(headers) {
  var map = {};
  (headers || []).forEach(function (h, idx) {
    var k = sltNormHeader_(h);
    if (k && map[k] === undefined) map[k] = idx;
  });
  return map;
}

/**
 * Detecta dinámicamente la fila real de encabezados en la hoja "Saltos"
 * (Fila 1 es banner de secciones, Fila 2 vacía, Fila 3 encabezados de tabla).
 */
function sltFindHeaderRowIndex_(displayVals) {
  var maxScan = Math.min(displayVals.length, 10);
  for (var r = 0; r < maxScan; r++) {
    var row = displayVals[r] || [];
    var hasNuip = false;
    var hasSj = false;
    for (var c = 0; c < row.length; c++) {
      var k = sltNormHeader_(row[c]);
      if (k === 'nuip') hasNuip = true;
      if (k === 'sj (cm)') hasSj = true;
    }
    if (hasNuip && hasSj) return r;
  }
  return 2; // Respaldo: Fila 3 (índice 2)
}

function sltComputeNextCodigo_(displayVals, headerRowIdx, codCol) {
  var prefix = sltGetProp_('ST_SLT_PREFIX') || 'SLT';
  var rx = new RegExp('^' + prefix + '(\\d+)$', 'i');
  var maxNum = 0;
  if (codCol !== undefined) {
    for (var r = headerRowIdx + 1; r < displayVals.length; r++) {
      var code = String(displayVals[r][codCol] || '').trim().toUpperCase();
      var m = code.match(rx);
      if (m) {
        var n = parseInt(m[1], 10);
        if (n > maxNum) maxNum = n;
      }
    }
  }
  return prefix + String(maxNum + 1).padStart(4, '0');
}

function sltFindLastDataRow_(displayVals, headerRowIdx, codCol, nuipCol) {
  var last = headerRowIdx + 1; // 1-based row number of header
  for (var r = displayVals.length - 1; r > headerRowIdx; r--) {
    var hasCod = codCol !== undefined && String(displayVals[r][codCol] || '').trim() !== '';
    var hasNuip = nuipCol !== undefined && String(displayVals[r][nuipCol] || '').trim() !== '';
    if (hasCod || hasNuip) {
      last = r + 1;
      break;
    }
  }
  return last;
}

function sltPickCol_(colMap, keys) {
  for (var i = 0; i < keys.length; i++) {
    if (colMap[keys[i]] !== undefined) return colMap[keys[i]];
  }
  return undefined;
}

/**
 * Carga inicial del módulo Control Saltos (SJ, CMJ, RSI Mod):
 * - Lee "Saltos" (encabezados detectados dinámicamente en Fila 3)
 * - Enriquece con "Deportistas" (foto, posición, nacimiento, edad, sexo, contactos)
 * - Enriquece con "Control Peso" (último Peso y Talla por NUIP para consultas nuevas)
 */
function getSaltosBootstrap() {
  try {
    var ss = SpreadsheetApp.openById(sltGetProp_('ST_SPREADSHEET_ID'));
    var shSlt = ss.getSheetByName(sltGetProp_('ST_SHEET_SALTOS'));
    var shDep = ss.getSheetByName(sltGetProp_('ST_SHEET_DEPORTISTAS'));
    var shPesos = ss.getSheetByName(sltGetProp_('ST_SHEET_PESOS'));

    if (!shSlt) throw new Error('No se encontró la hoja "' + sltGetProp_('ST_SHEET_SALTOS') + '".');
    if (!shDep) throw new Error('No se encontró la hoja "' + sltGetProp_('ST_SHEET_DEPORTISTAS') + '".');

    // 1. Último peso/talla por NUIP desde Control Peso (para mostrar en Sección 1 al digitar NUIP nuevo)
    var latestPesoByNuip = {};
    if (shPesos) {
      var pDisp = shPesos.getDataRange().getDisplayValues();
      var pMap = sltBuildColIndexMap_(pDisp[0] || []);
      for (var p = 1; p < pDisp.length; p++) {
        var pNuip = pMap['nuip'] !== undefined ? sltNormNuip_(pDisp[p][pMap['nuip']]) : '';
        if (!pNuip) continue;
        latestPesoByNuip[pNuip] = {
          pesoKg: pMap['peso (kg)'] !== undefined ? String(pDisp[p][pMap['peso (kg)']] || '').trim() : '',
          tallaCm: pMap['talla (cm)'] !== undefined ? String(pDisp[p][pMap['talla (cm)']] || '').trim() : ''
        };
      }
    }

    // 2. Índice de deportistas por NUIP
    var depRange = shDep.getDataRange();
    var depVals = depRange.getValues();
    var depDisp = depRange.getDisplayValues();
    var depMap = sltBuildColIndexMap_(depDisp[0] || []);

    var deportistasByNuip = {};
    var equiposSet = {};
    for (var d = 1; d < depDisp.length; d++) {
      var nuipKey = sltNormNuip_(depDisp[d][depMap['nuip']]);
      if (!nuipKey) continue;
      var eq = String(depDisp[d][depMap['equipo']] || '').trim();
      if (eq) equiposSet[eq] = true;
      var linkFoto = String(depDisp[d][depMap['link de foto']] || '').trim();
      var fileId = sltExtractDriveId_(linkFoto);
      var pt = latestPesoByNuip[nuipKey] || {};
      deportistasByNuip[nuipKey] = {
        nuip: nuipKey,
        deportista: String(depDisp[d][depMap['deportistas']] || '').trim(),
        equipo: eq,
        posicion: String(depDisp[d][depMap['posición principal']] || '').trim(),
        fechaNacimiento: sltFormatISO_(depVals[d][depMap['fecha nacimiento']]),
        edad: String(depDisp[d][depMap['edad decimal']] || '').trim(),
        pesoKg: pt.pesoKg || '',
        tallaCm: pt.tallaCm || '',
        sexo: String(depDisp[d][depMap['sexo']] || '').trim(),
        fotoFileId: fileId,
        fotoPreviewUrl: fileId ? 'https://lh3.googleusercontent.com/d/' + fileId + '=w400' : '',
        whatsappAlumno: String(depDisp[d][depMap['whatsaap deportista']] || '').replace(/\D/g, ''),
        correoAlumno: String(depDisp[d][depMap['correo electronico deportista']] || '').trim(),
        whatsappAcudiente: String(depDisp[d][depMap['whatsaap acudiente']] || '').replace(/\D/g, ''),
        correoAcudiente: String(depDisp[d][depMap['correo electronico acudiente']] || '').trim()
      };
    }

    // 3. Lectura de evaluaciones en "Saltos"
    var sRange = shSlt.getDataRange();
    var sVals = sRange.getValues();
    var sDisp = sRange.getDisplayValues();
    var headerRowIdx = sltFindHeaderRowIndex_(sDisp);
    var sMap = sltBuildColIndexMap_(sDisp[headerRowIdx] || []);

    var fechaCol = sltPickCol_(sMap, ['fecha evaluación', 'fecha de evaluación']);
    var getD = function (rowD, key) {
      var idx = sMap[key];
      return idx !== undefined ? String(rowD[idx] || '').trim() : '';
    };

    var evaluaciones = [];
    for (var r = headerRowIdx + 1; r < sDisp.length; r++) {
      var rowD = sDisp[r];
      var rowV = sVals[r];
      var cod = getD(rowD, 'cod evaluación');
      var nuip = sltNormNuip_(getD(rowD, 'nuip'));
      var sjVal = getD(rowD, 'sj (cm)');
      if (!cod && !nuip && !sjVal) continue;

      var depInfo = deportistasByNuip[nuip] || {};
      var eqVal = getD(rowD, 'equipo') || depInfo.equipo || '';
      if (eqVal) equiposSet[eqVal] = true;

      evaluaciones.push({
        rowNumber: r + 1,
        'Cod Evaluación': cod || ('ROW' + (r + 1)),
        'NUIP': nuip,
        'Deportistas': getD(rowD, 'deportistas') || depInfo.deportista || '',
        'Equipo': eqVal,
        'Posición Principal': getD(rowD, 'posición principal') || depInfo.posicion || '',
        'Fecha de Nacimiento': sMap['fecha de nacimiento'] !== undefined
          ? sltFormatISO_(rowV[sMap['fecha de nacimiento']]) : (depInfo.fechaNacimiento || ''),
        'Edad': getD(rowD, 'edad') || depInfo.edad || '',
        'Peso (kg)': getD(rowD, 'peso (kg)') || depInfo.pesoKg || '',
        'Talla (Cm)': getD(rowD, 'talla (cm)') || depInfo.tallaCm || '',
        'Sexo': getD(rowD, 'sexo') || depInfo.sexo || '',
        'Fecha de Evaluación': fechaCol !== undefined ? sltFormatISO_(rowV[fechaCol]) : '',
        'SJ (cm)': getD(rowD, 'sj (cm)'),
        'SJ Fuerza Relativa (N/kg)': getD(rowD, 'sj fuerza relativa (n/kg)'),
        'SJ Potencia Relativa (W/kg)': getD(rowD, 'sj potencia relativa (w/kg)'),
        'SJ Vel. Despegue (m/s)': getD(rowD, 'sj vel. despegue (m/s)'),
        'SJ Impulso (N·s)': getD(rowD, 'sj impulso (n·s)'),
        'CMJ (cm)': getD(rowD, 'cmj (cm)'),
        'CMJ Fuerza Relativa (N/kg)': getD(rowD, 'cmj fuerza relativa (n/kg)'),
        'CMJ Potencia Relativa (W/kg)': getD(rowD, 'cmj potencia relativa (w/kg)'),
        'CMJ Vel. Despegue (m/s)': getD(rowD, 'cmj vel. despegue (m/s)'),
        'CMJ Impulso (N·s)': getD(rowD, 'cmj impulso (n·s)'),
        'RSI MOD. (m/s)': getD(rowD, 'rsi mod. (m/s)'),
        'RSI Altura (cm)': getD(rowD, 'rsi altura (cm)'),
        "RSI T' Despegue": getD(rowD, "rsi t' despegue"),
        // Métricas calculadas por la tabla (solo lectura, usadas en el Informe PDF)
        deltaCmjSj: getD(rowD, 'δ cmj-sj (cm)') || getD(rowD, 'Δ cmj-sj (cm)'.toLowerCase()),
        indiceElasticidad: getD(rowD, 'indice de elasticidad'),
        interpretacion: getD(rowD, 'interpretación'),
        scoreNeuromuscular: getD(rowD, 'score neuromuscular'),
        perfil: getD(rowD, 'perfil'),
        recomendacion: getD(rowD, 'recomendación'),
        estadoEquipo: getD(rowD, 'estado vs equipo'),
        fotoFileId: depInfo.fotoFileId || '',
        fotoPreviewUrl: depInfo.fotoPreviewUrl || ''
      });
    }

    var props = PropertiesService.getScriptProperties();
    var wabaConfigured = Boolean(props.getProperty('ST_WABA_PHONE_ID') && props.getProperty('ST_WABA_TOKEN'));

    return {
      status: 'ok',
      message: 'Datos de Control Saltos cargados correctamente.',
      data: {
        nextCodigo: sltComputeNextCodigo_(sDisp, headerRowIdx, sMap['cod evaluación']),
        wabaConfigured: wabaConfigured,
        catalogs: {
          equipos: Object.keys(equiposSet).sort()
        },
        deportistasByNuip: deportistasByNuip,
        evaluaciones: evaluaciones
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

/**
 * Escribe ÚNICAMENTE las columnas editables en "Saltos" (Tabla Saltos Verticales),
 * preservando al 100% las 26 columnas gestionadas por fórmulas (Cols 2–10 y Cols 26–42).
 */
function sltWriteEditableFields_(sh, targetRow, colMap, payload, codigoParaInsertar) {
  var editableValues = {
    'nuip': Number(sltNormNuip_(payload['NUIP'])),
    'sj (cm)': sltToDec2_(payload['SJ (cm)']),
    'sj fuerza relativa (n/kg)': sltToDec2_(payload['SJ Fuerza Relativa (N/kg)']),
    'sj potencia relativa (w/kg)': sltToDec2_(payload['SJ Potencia Relativa (W/kg)']),
    'sj vel. despegue (m/s)': sltToDec2_(payload['SJ Vel. Despegue (m/s)']),
    'sj impulso (n·s)': sltToDec2_(payload['SJ Impulso (N·s)']),
    'cmj (cm)': sltToDec2_(payload['CMJ (cm)']),
    'cmj fuerza relativa (n/kg)': sltToDec2_(payload['CMJ Fuerza Relativa (N/kg)']),
    'cmj potencia relativa (w/kg)': sltToDec2_(payload['CMJ Potencia Relativa (W/kg)']),
    'cmj vel. despegue (m/s)': sltToDec2_(payload['CMJ Vel. Despegue (m/s)']),
    'cmj impulso (n·s)': sltToDec2_(payload['CMJ Impulso (N·s)']),
    'rsi mod. (m/s)': sltToDec2_(payload['RSI MOD. (m/s)']),
    'rsi altura (cm)': sltToDec2_(payload['RSI Altura (cm)']),
    "rsi t' despegue": sltToDec2_(payload["RSI T' Despegue"])
  };

  // Soporta tanto "Fecha Evaluación" (hoja real) como "Fecha de Evaluación"
  var fechaVal = sltParseDate_(payload['Fecha de Evaluación'] || payload['Fecha Evaluación']);
  if (colMap['fecha evaluación'] !== undefined) {
    editableValues['fecha evaluación'] = fechaVal;
  } else if (colMap['fecha de evaluación'] !== undefined) {
    editableValues['fecha de evaluación'] = fechaVal;
  }

  if (codigoParaInsertar) {
    editableValues['cod evaluación'] = codigoParaInsertar;
  }

  // Agrupa columnas contiguas para minimizar llamadas a SpreadsheetApp y nunca tocar columnas con fórmula
  var colPairs = [];
  Object.keys(editableValues).forEach(function (normKey) {
    if (colMap[normKey] !== undefined) {
      colPairs.push({ idx: colMap[normKey], val: editableValues[normKey] });
    }
  });
  colPairs.sort(function (a, b) { return a.idx - b.idx; });

  var i = 0;
  while (i < colPairs.length) {
    var startIdx = colPairs[i].idx;
    var vals = [colPairs[i].val];
    var j = i + 1;
    while (j < colPairs.length && colPairs[j].idx === colPairs[j - 1].idx + 1) {
      vals.push(colPairs[j].val);
      j++;
    }
    sh.getRange(targetRow, startIdx + 1, 1, vals.length).setValues([vals]);
    i = j;
  }
}

/**
 * GUARDAR NUEVA EVALUACIÓN DE SALTOS
 */
function guardarSaltos(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(sltGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(sltGetProp_('ST_SHEET_SALTOS'));
    var shDep = ss.getSheetByName(sltGetProp_('ST_SHEET_DEPORTISTAS'));
    if (!sh) throw new Error('No se encontró la hoja "' + sltGetProp_('ST_SHEET_SALTOS') + '".');

    var nuipNorm = sltNormNuip_(payload['NUIP']);
    if (!nuipNorm) {
      return { status: 'error', message: 'El campo NUIP es obligatorio.', data: null };
    }

    var depDisp = shDep.getDataRange().getDisplayValues();
    var depMap = sltBuildColIndexMap_(depDisp[0] || []);
    var exists = false;
    for (var d = 1; d < depDisp.length; d++) {
      if (sltNormNuip_(depDisp[d][depMap['nuip']]) === nuipNorm) {
        exists = true;
        break;
      }
    }
    if (!exists) {
      return { status: 'error', message: 'No se Encuentra Registrado', data: { notFound: true } };
    }

    var displayVals = sh.getDataRange().getDisplayValues();
    var headerRowIdx = sltFindHeaderRowIndex_(displayVals);
    var colMap = sltBuildColIndexMap_(displayVals[headerRowIdx] || []);
    var nextCod = sltComputeNextCodigo_(displayVals, headerRowIdx, colMap['cod evaluación']);
    var lastDataRow = sltFindLastDataRow_(displayVals, headerRowIdx, colMap['cod evaluación'], colMap['nuip']);

    sh.insertRowAfter(lastDataRow);
    var targetRow = lastDataRow + 1;
    var numCols = (displayVals[headerRowIdx] || []).length;

    // Copia formato, validaciones y fórmulas desde la fila de datos anterior
    if (lastDataRow > headerRowIdx + 1) {
      var srcRange = sh.getRange(lastDataRow, 1, 1, numCols);
      var dstRange = sh.getRange(targetRow, 1, 1, numCols);
      try {
        srcRange.copyTo(dstRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
        srcRange.copyTo(dstRange, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
        srcRange.copyTo(dstRange, SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
      } catch (cpErr) {}
    }

    sltWriteEditableFields_(sh, targetRow, colMap, payload, nextCod);
    SpreadsheetApp.flush();

    return {
      status: 'ok',
      message: 'Guardado con Éxito',
      data: {
        codigo: nextCod,
        rowInserted: targetRow
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  } finally {
    lock.releaseLock();
  }
}

/**
 * EDITAR EVALUACIÓN DE SALTOS POR COD EVALUACIÓN
 */
function editarSaltosPorCodigo(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var targetCod = String(payload['Cod Evaluación'] || payload.codEvaluacion || '').trim().toUpperCase();
    if (!targetCod) {
      return { status: 'error', message: 'No se indicó un Cod Evaluación válido para editar.', data: null };
    }

    var ss = SpreadsheetApp.openById(sltGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(sltGetProp_('ST_SHEET_SALTOS'));
    var displayVals = sh.getDataRange().getDisplayValues();
    var headerRowIdx = sltFindHeaderRowIndex_(displayVals);
    var colMap = sltBuildColIndexMap_(displayVals[headerRowIdx] || []);
    var codCol = colMap['cod evaluación'];

    var foundRow = -1;
    for (var r = headerRowIdx + 1; r < displayVals.length; r++) {
      if (String(displayVals[r][codCol] || '').trim().toUpperCase() === targetCod) {
        foundRow = r + 1;
        break;
      }
    }
    if (foundRow === -1) {
      return { status: 'error', message: 'No se encontró la evaluación ' + targetCod + '.', data: null };
    }

    sltWriteEditableFields_(sh, foundRow, colMap, payload, null);
    SpreadsheetApp.flush();

    return {
      status: 'ok',
      message: 'Editado y guardado Exitosamente',
      data: { codigo: targetCod, rowUpdated: foundRow }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ELIMINAR EVALUACIÓN DE SALTOS POR COD EVALUACIÓN
 */
function eliminarSaltosPorCodigo(codEvaluacion) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var targetCod = String(codEvaluacion || '').trim().toUpperCase();
    if (!targetCod) {
      return { status: 'error', message: 'Selecciona una evaluación para eliminar.', data: null };
    }

    var ss = SpreadsheetApp.openById(sltGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(sltGetProp_('ST_SHEET_SALTOS'));
    var displayVals = sh.getDataRange().getDisplayValues();
    var headerRowIdx = sltFindHeaderRowIndex_(displayVals);
    var colMap = sltBuildColIndexMap_(displayVals[headerRowIdx] || []);
    var codCol = colMap['cod evaluación'];

    var foundRow = -1;
    for (var r = headerRowIdx + 1; r < displayVals.length; r++) {
      if (String(displayVals[r][codCol] || '').trim().toUpperCase() === targetCod) {
        foundRow = r + 1;
        break;
      }
    }
    if (foundRow === -1) {
      return { status: 'error', message: 'No se encontró la evaluación ' + targetCod + '.', data: null };
    }

    sh.deleteRow(foundRow);
    SpreadsheetApp.flush();

    return {
      status: 'ok',
      message: 'Evaluación ' + targetCod + ' eliminada correctamente.',
      data: { codigo: targetCod }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  } finally {
    lock.releaseLock();
  }
}

function sltEsc_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function sltFormatWhatsAppDigits_(raw) {
  var digits = String(raw || '').replace(/\D/g, '');
  if (!digits) return '';
  if (digits.length === 10) return '57' + digits;
  return digits;
}

/**
 * GENERAR INFORME PDF DE CONTROL SALTOS Y GUARDAR EN CARPETA DRIVE "Saltos"
 * Utiliza colores dinámicos e identidad del club configurados por el propietario.
 */
function generarInformeSaltosPdf(params) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var ev = params.evaluacion || {};
    var club = params.club || {};
    var theme = params.theme || {};

    var codEval = String(ev['Cod Evaluación'] || '').trim() || 'SLT';
    var deportista = String(ev['Deportistas'] || '').trim();
    var equipo = String(ev['Equipo'] || '').trim();
    if (!deportista) {
      return { status: 'error', message: 'Falta el deportista para generar el informe PDF de Saltos.', data: null };
    }

    var cPrimary = theme.primary || '#0B2249';
    var cSecondary = theme.secondary || '#153E7E';
    var cAccent = theme.accent || '#0284C7';
    var clubNombre = club.nombre || 'SoccerTraining';
    var clubSub = club.lema || 'Evaluación Neuromuscular de Saltos Verticales';
    var clubContact = [club.email, club.whatsapp, club.direccion].filter(Boolean).join(' · ');

    var html =
      '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>' +
      '@page { size: letter portrait; margin: 0.45in; }' +
      'body { font-family: Roboto, Arial, sans-serif; font-size: 9pt; color: #0F172A; margin: 0; }' +
      '.hdr { background:' + cPrimary + '; color:#fff; padding:14px 18px; border-bottom:4px solid ' + cAccent + '; border-radius:8px; }' +
      '.hdr h1 { margin:0; font-size:15pt; letter-spacing:0.3px; }' +
      '.hdr p { margin:3px 0 0; font-size:9pt; opacity:0.88; }' +
      '.sec-title { background:' + cSecondary + '; color:#fff; font-weight:700; font-size:9.5pt; padding:6px 10px; border-radius:5px; margin:14px 0 8px; border-left:4px solid ' + cAccent + '; }' +
      'table { width:100%; border-collapse:collapse; margin-bottom:8px; }' +
      'th { background:#EFF6FF; color:' + cPrimary + '; text-align:left; padding:6px 8px; border:1px solid #DBE4F0; font-size:8.5pt; }' +
      'td { padding:6px 8px; border:1px solid #DBE4F0; font-size:8.8pt; }' +
      '.kpi-grid { width:100%; border-collapse:separate; border-spacing:8px 0; margin:8px -8px; }' +
      '.kpi-box { background:#F4F7FC; border:1px solid #DBE4F0; border-top:3px solid ' + cAccent + '; border-radius:6px; padding:8px 10px; text-align:center; }' +
      '.kpi-val { font-size:14pt; font-weight:900; color:' + cPrimary + '; }' +
      '.kpi-lbl { font-size:7.5pt; color:#475569; text-transform:uppercase; }' +
      '.diag-box { background:#EFF6FF; border-left:4px solid ' + cAccent + '; padding:10px 12px; border-radius:6px; margin-top:8px; }' +
      '.foot { margin-top:16px; border-top:1px solid #DBE4F0; padding-top:8px; font-size:7.8pt; color:#64748B; text-align:center; }' +
      '</style></head><body>' +
      '<div class="hdr">' +
        '<h1>' + sltEsc_(clubNombre) + '</h1>' +
        '<p>' + sltEsc_(clubSub) + ' · Informe ' + sltEsc_(codEval) + '</p>' +
      '</div>' +
      '<div class="sec-title">1. DATOS DEPORTIVOS</div>' +
      '<table>' +
        '<tr><th>Deportista</th><td><strong>' + sltEsc_(deportista) + '</strong></td><th>Equipo</th><td>' + sltEsc_(equipo) + '</td><th>Cod Evaluación</th><td><strong>' + sltEsc_(codEval) + '</strong></td></tr>' +
        '<tr><th>Posición Principal</th><td>' + sltEsc_(ev['Posición Principal'] || '—') + '</td><th>Fecha Evaluación</th><td>' + sltEsc_(ev['Fecha de Evaluación'] || '—') + '</td><th>Sexo / Edad</th><td>' + sltEsc_(ev['Sexo'] || '—') + ' · ' + sltEsc_(ev['Edad'] || '—') + '</td></tr>' +
        '<tr><th>Peso (kg)</th><td>' + sltEsc_(ev['Peso (kg)'] || '—') + ' kg</td><th>Talla (Cm)</th><td>' + sltEsc_(ev['Talla (Cm)'] || '—') + ' cm</td><th>Fecha Nacimiento</th><td>' + sltEsc_(ev['Fecha de Nacimiento'] || '—') + '</td></tr>' +
      '</table>' +
      '<table class="kpi-grid"><tr>' +
        '<td class="kpi-box"><div class="kpi-lbl">Squat Jump (SJ)</div><div class="kpi-val">' + sltEsc_(ev['SJ (cm)'] || '—') + ' cm</div></td>' +
        '<td class="kpi-box"><div class="kpi-lbl">Countermovement (CMJ)</div><div class="kpi-val">' + sltEsc_(ev['CMJ (cm)'] || '—') + ' cm</div></td>' +
        '<td class="kpi-box"><div class="kpi-lbl">RSI Modificado</div><div class="kpi-val">' + sltEsc_(ev['RSI MOD. (m/s)'] || '—') + ' m/s</div></td>' +
        '<td class="kpi-box"><div class="kpi-lbl">RSI Altura</div><div class="kpi-val">' + sltEsc_(ev['RSI Altura (cm)'] || '—') + ' cm</div></td>' +
      '</tr></table>' +
      '<div class="sec-title">2. SQUAT JUMP (SJ)</div>' +
      '<table>' +
        '<tr><th>SJ (cm)</th><th>Fuerza Relativa (N/kg)</th><th>Potencia Relativa (W/kg)</th><th>Vel. Despegue (m/s)</th><th>Impulso (N·s)</th></tr>' +
        '<tr><td><strong>' + sltEsc_(ev['SJ (cm)']) + '</strong></td><td>' + sltEsc_(ev['SJ Fuerza Relativa (N/kg)']) + '</td><td>' + sltEsc_(ev['SJ Potencia Relativa (W/kg)']) + '</td><td>' + sltEsc_(ev['SJ Vel. Despegue (m/s)']) + '</td><td>' + sltEsc_(ev['SJ Impulso (N·s)']) + '</td></tr>' +
      '</table>' +
      '<div class="sec-title">3. SALTO CMJ</div>' +
      '<table>' +
        '<tr><th>CMJ (cm)</th><th>Fuerza Relativa (N/kg)</th><th>Potencia Relativa (W/kg)</th><th>Vel. Despegue (m/s)</th><th>Impulso (N·s)</th></tr>' +
        '<tr><td><strong>' + sltEsc_(ev['CMJ (cm)']) + '</strong></td><td>' + sltEsc_(ev['CMJ Fuerza Relativa (N/kg)']) + '</td><td>' + sltEsc_(ev['CMJ Potencia Relativa (W/kg)']) + '</td><td>' + sltEsc_(ev['CMJ Vel. Despegue (m/s)']) + '</td><td>' + sltEsc_(ev['CMJ Impulso (N·s)']) + '</td></tr>' +
      '</table>' +
      '<div class="sec-title">4. SALTO RSI MODIFICADO</div>' +
      '<table>' +
        '<tr><th>RSI MOD. (m/s)</th><th>RSI Altura (cm)</th><th>RSI T\' Despegue</th></tr>' +
        '<tr><td><strong>' + sltEsc_(ev['RSI MOD. (m/s)']) + '</strong></td><td><strong>' + sltEsc_(ev['RSI Altura (cm)']) + '</strong></td><td>' + sltEsc_(ev["RSI T' Despegue"]) + '</td></tr>' +
      '</table>' +
      '<div class="sec-title">5. DIAGNÓSTICO NEUROMUSCULAR (TABLA SALTOS VERTICALES)</div>' +
      '<div class="diag-box">' +
        '<strong>Perfil:</strong> ' + sltEsc_(ev.perfil || 'Calculado en tabla') +
        ' &nbsp;|&nbsp; <strong>Estado vs Equipo:</strong> ' + sltEsc_(ev.estadoEquipo || '—') +
        ' &nbsp;|&nbsp; <strong>Índice Elasticidad:</strong> ' + sltEsc_(ev.indiceElasticidad || '—') + '<br>' +
        '<strong>Interpretación:</strong> ' + sltEsc_(ev.interpretacion || '—') + '<br>' +
        '<strong>Recomendación:</strong> ' + sltEsc_(ev.recomendacion || '—') +
      '</div>' +
      '<div class="foot">' + sltEsc_(clubNombre) + (clubContact ? ' · ' + sltEsc_(clubContact) : '') + ' · Generado por SoccerTraining PWA</div>' +
      '</body></html>';

    var safeFileName = (codEval + ' - ' + deportista).replace(/[\\/:*?"<>|]/g, '').trim() + '.pdf';
    var pdfBlob = Utilities.newBlob(html, 'text/html', safeFileName).getAs('application/pdf').setName(safeFileName);

    var folder = DriveApp.getFolderById(sltGetProp_('ST_FOLDER_SALTOS_ID'));
    var existing = folder.getFilesByName(safeFileName);
    while (existing.hasNext()) {
      existing.next().setTrashed(true);
    }
    var driveFile = folder.createFile(pdfBlob);
    driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return {
      status: 'ok',
      message: 'Informe PDF de Saltos generado y guardado en Drive (carpeta Saltos).',
      data: {
        fileName: safeFileName,
        fileId: driveFile.getId(),
        driveUrl: driveFile.getUrl(),
        pdfBase64: Utilities.base64Encode(pdfBlob.getBytes())
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ENVIAR INFORME PDF DE CONTROL SALTOS (Correo con PDF adjunto + WhatsApp Business / wa.me +57)
 */
function enviarInformeSaltos(req) {
  try {
    var fileId = String(req.fileId || '').trim();
    var driveUrl = String(req.driveUrl || '').trim();
    var clubNombre = String(req.clubNombre || 'SoccerTraining').trim();
    var codEval = String(req.codEvaluacion || '').trim();
    var deportista = String(req.deportista || '').trim();
    var equipo = String(req.equipo || '').trim();
    var sj = String(req.sjCm || '—').trim();
    var cmj = String(req.cmjCm || '—').trim();
    var rsiAlt = String(req.rsiAltura || '—').trim();

    var file = fileId ? DriveApp.getFileById(fileId) : null;
    var pdfBlob = file ? file.getBlob() : null;

    var msgTexto =
      'Hola! Compartimos el informe PDF de *Control Saltos (SJ, CMJ, RSI Mod)* de *' + deportista + '* (' + equipo + ').\n\n' +
      '• Código: ' + codEval + '\n' +
      '• SJ: ' + sj + ' cm | CMJ: ' + cmj + ' cm | RSI Altura: ' + rsiAlt + ' cm\n' +
      (driveUrl ? '• Descargar PDF: ' + driveUrl + '\n' : '') +
      '\n— ' + clubNombre;

    var report = { emailsSent: [], whatsappBusinessSent: [], whatsappLinks: [] };

    // 1. Correos electrónicos seleccionados (Alumno / Acudiente por separado)
    var emailTargets = [];
    if (req.sendEmailAlumno && req.correoAlumno) emailTargets.push({ label: 'Alumno', email: String(req.correoAlumno).trim() });
    if (req.sendEmailAcudiente && req.correoAcudiente) emailTargets.push({ label: 'Acudiente', email: String(req.correoAcudiente).trim() });

    emailTargets.forEach(function (t) {
      var opts = {
        to: t.email,
        subject: 'Informe Control Saltos (' + codEval + ') — ' + deportista,
        body: msgTexto
      };
      if (pdfBlob) opts.attachments = [pdfBlob];
      MailApp.sendEmail(opts);
      report.emailsSent.push(t.label + ': ' + t.email);
    });

    // 2. WhatsApp seleccionados (WhatsApp Business Cloud API si configurado, o wa.me con prefijo +57)
    var waTargets = [];
    if (req.sendWaAlumno && req.whatsappAlumno) waTargets.push({ label: 'Alumno', phone: sltFormatWhatsAppDigits_(req.whatsappAlumno) });
    if (req.sendWaAcudiente && req.whatsappAcudiente) waTargets.push({ label: 'Acudiente', phone: sltFormatWhatsAppDigits_(req.whatsappAcudiente) });

    var props = PropertiesService.getScriptProperties();
    var wabaPhoneId = props.getProperty('ST_WABA_PHONE_ID') || '';
    var wabaToken = props.getProperty('ST_WABA_TOKEN') || '';

    waTargets.forEach(function (t) {
      if (!t.phone) return;
      if (wabaPhoneId && wabaToken) {
        var wabaUrl = 'https://graph.facebook.com/v20.0/' + encodeURIComponent(wabaPhoneId) + '/messages';
        var payload = {
          messaging_product: 'whatsapp',
          to: t.phone,
          type: 'text',
          text: { body: msgTexto }
        };
        var res = UrlFetchApp.fetch(wabaUrl, {
          method: 'post',
          contentType: 'application/json',
          headers: { Authorization: 'Bearer ' + wabaToken },
          payload: JSON.stringify(payload),
          muteHttpExceptions: true
        });
        if (res.getResponseCode() >= 200 && res.getResponseCode() < 300) {
          report.whatsappBusinessSent.push(t.label + ': +' + t.phone);
          return;
        }
      }
      report.whatsappLinks.push({
        label: t.label,
        phone: t.phone,
        url: 'https://wa.me/' + t.phone + '?text=' + encodeURIComponent(msgTexto)
      });
    });

    return {
      status: 'ok',
      message: 'Enviado Correctamente',
      data: report
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}
