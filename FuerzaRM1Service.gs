/**
 * ============================================================================
 * SOCCERTRAINING PWA — FASE 2 (EVALUACIÓN 04/09): FUERZA RM1
 * Archivo: FuerzaRM1Service.gs
 * Hoja destino: 🟢SoccerTraining → "FX_RM_Est" (Tabla FXRM, gid=698645739)
 * Carpeta Drive PDFs: "RM1" (ID resguardado en PropertiesService)
 * Respuestas normalizadas: { status: 'ok' | 'error', message: string, data: any }
 * ============================================================================
 */

const RM1_DEFAULT_PROPS = {
  ST_SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  ST_SHEET_FXRM: 'FX_RM_Est',
  ST_SHEET_DEPORTISTAS: 'Deportistas',
  ST_SHEET_PESOS: 'Control Peso',
  ST_FOLDER_RM1_ID: '13CuqWdY2PHrYYne7p73RvJJYAfUGRYtq',
  ST_RM1_PREFIX: 'RM1'
};

/**
 * Ejecuta esta función UNA SOLA VEZ desde el editor de Google Apps Script (▶ Ejecutar)
 * para registrar los IDs de hoja y carpeta Drive "RM1" en PropertiesService.
 */
function configurarPropiedadesFuerzaRM1() {
  try {
    var props = PropertiesService.getScriptProperties();
    var current = props.getProperties();
    var toSet = {};
    Object.keys(RM1_DEFAULT_PROPS).forEach(function (k) {
      if (!current[k]) toSet[k] = RM1_DEFAULT_PROPS[k];
    });
    if (Object.keys(toSet).length) {
      props.setProperties(toSet, false);
    }
    var ss = SpreadsheetApp.openById(rm1GetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(rm1GetProp_('ST_SHEET_FXRM'));
    var folder = DriveApp.getFolderById(rm1GetProp_('ST_FOLDER_RM1_ID'));
    return {
      status: 'ok',
      message: 'Propiedades de Fuerza RM1 configuradas correctamente.',
      data: {
        spreadsheet: ss.getName(),
        sheetFXRM: sh ? sh.getName() : 'No encontrada',
        folderRM1: folder.getName()
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

function rm1GetProp_(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val || RM1_DEFAULT_PROPS[key] || '';
}

function rm1NormHeader_(h) {
  return String(h || '')
    .replace(/\r?\n/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function rm1NormNuip_(val) {
  var d = String(val === null || val === undefined ? '' : val).replace(/\D/g, '');
  if (!d) return '';
  return d.length < 10 ? d.padStart(10, '0') : d.slice(0, 10);
}

function rm1ToInt_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n);
}

function rm1ToDec1_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n * 10) / 10;
}

function rm1ToDec2_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n * 100) / 100;
}

function rm1ParseDate_(isoStr) {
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

function rm1FormatISO_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  return s;
}

function rm1ExtractDriveId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  return m ? m[1] : '';
}

function rm1BuildColIndexMap_(headers) {
  var map = {};
  (headers || []).forEach(function (h, idx) {
    var k = rm1NormHeader_(h);
    if (k && map[k] === undefined) map[k] = idx;
  });
  return map;
}

/**
 * Detecta dinámicamente la fila real de encabezados en la hoja "FX_RM_Est"
 * (Fila 1 es título, Fila 2 vacía, Fila 3 encabezados de la tabla FXRM).
 */
function rm1FindHeaderRowIndex_(values) {
  var maxScan = Math.min(values.length, 10);
  for (var r = 0; r < maxScan; r++) {
    var row = values[r] || [];
    var norm = row.map(rm1NormHeader_);
    var hasNuip = norm.indexOf('nuip') !== -1;
    var hasCod = norm.indexOf('cod evaluación') !== -1 || norm.indexOf('cod evaluacion') !== -1;
    var hasSquat = norm.indexOf('squat kg') !== -1;
    if (hasNuip && (hasCod || hasSquat)) return r;
  }
  return 2;
}

function rm1GetCell_(row, colMap, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var idx = colMap[rm1NormHeader_(aliases[i])];
    if (idx !== undefined && idx < row.length) {
      return row[idx];
    }
  }
  return '';
}

function rm1FindColIdx_(colMap, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var idx = colMap[rm1NormHeader_(aliases[i])];
    if (idx !== undefined) return idx;
  }
  return -1;
}

function rm1GetSheet_(ss) {
  var name = rm1GetProp_('ST_SHEET_FXRM');
  var sh = ss.getSheetByName(name) || ss.getSheetByName('FX_RM_Est') || ss.getSheetByName('FXRM');
  if (!sh) throw new Error('No se encontró la hoja "' + name + '" en 🟢SoccerTraining.');
  return sh;
}

function rm1FindLastDataRow_(sh, headerRow1, colIdxNuip, colIdxCod) {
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

function rm1NextCodigo_(sh, headerRow1, colIdxCod) {
  var prefix = rm1GetProp_('ST_RM1_PREFIX') || 'RM1';
  var lastRow = sh.getLastRow();
  var maxNum = 0;
  if (lastRow > headerRow1 && colIdxCod >= 0) {
    var vals = sh.getRange(headerRow1 + 1, colIdxCod + 1, lastRow - headerRow1, 1).getValues();
    vals.forEach(function (r) {
      var s = String(r[0] || '').trim().toUpperCase();
      var m = s.match(/RM1\s*0*(\d+)$/);
      if (m) {
        var n = parseInt(m[1], 10);
        if (!isNaN(n) && n > maxNum) maxNum = n;
      }
    });
  }
  return prefix + String(maxNum + 1).padStart(4, '0');
}

function rm1MapRowToRecord_(row, colMap, rowNumber, depByNuip) {
  var nuip = rm1NormNuip_(rm1GetCell_(row, colMap, ['NUIP']));
  var cod = String(rm1GetCell_(row, colMap, ['Cod Evaluación', 'Cod Evaluacion']) || '').trim();
  if (!nuip && !cod) return null;

  var dep = depByNuip[nuip] || {};
  var deportista = String(rm1GetCell_(row, colMap, ['Deportista', 'Deportistas']) || dep.deportistas || '').trim();
  var equipo = String(rm1GetCell_(row, colMap, ['Equipo']) || dep.equipo || '').trim();
  var posicion = String(rm1GetCell_(row, colMap, ['Posición Principal', 'Posicion Principal', 'Posición']) || dep.posicionPrincipal || '').trim();
  var fechaNac = rm1FormatISO_(rm1GetCell_(row, colMap, ['Fecha de Nacimiento', 'Fecha Nacimiento']) || dep.fechaNacimiento || '');
  var edad = rm1ToDec2_(rm1GetCell_(row, colMap, ['Edad', 'Edad Decimal']) || dep.edadDecimal || '');
  var peso = rm1ToDec2_(rm1GetCell_(row, colMap, ['Peso (kg)', 'Peso (Kg)']) || dep.pesoKg || '');
  var talla = rm1ToInt_(rm1GetCell_(row, colMap, ['Talla (Cm)', 'Talla(Cm)']) || dep.tallaCm || '');
  var sexo = String(rm1GetCell_(row, colMap, ['Sexo']) || dep.sexo || '').trim();

  var pesoDep = rm1ToDec2_(rm1GetCell_(row, colMap, ['Peso Deportista (Kg)', 'Peso Deportista (kg)']) || peso);

  return {
    rowNumber: rowNumber,
    codEvaluacion: cod,
    nuip: nuip,
    deportistas: deportista,
    equipo: equipo,
    posicionPrincipal: posicion,
    fechaNacimiento: fechaNac,
    edad: edad,
    pesoKg: peso,
    tallaCm: talla,
    sexo: sexo,
    fotoUrl: dep.fotoUrl || '',
    correoDeportista: dep.correoDeportista || '',
    whatsappDeportista: dep.whatsappDeportista || '',
    acudiente: dep.acudiente || '',
    correoAcudiente: dep.correoAcudiente || '',
    whatsappAcudiente: dep.whatsappAcudiente || '',
    fechaEvaluacion: rm1FormatISO_(rm1GetCell_(row, colMap, ['Fecha Evaluación', 'Fecha de Evaluación', 'Fecha Evaluacion'])),
    pesoDeportista: pesoDep,
    squatKg: rm1ToInt_(rm1GetCell_(row, colMap, ['Squat kg', 'Squat Kg'])),
    squatReps: rm1ToInt_(rm1GetCell_(row, colMap, ['Squat reps', 'Squat Reps'])),
    rmSquat: rm1ToInt_(rm1GetCell_(row, colMap, ['RM Squat'])),
    fuerzaRelTI: rm1ToDec2_(rm1GetCell_(row, colMap, ['Fuerza Relativa T.I', 'Fuerza Relativa TI'])),
    nivelTI: String(rm1GetCell_(row, colMap, ['Nivel TI']) || '').trim(),
    bancaKg: rm1ToInt_(rm1GetCell_(row, colMap, ['Banca kg', 'Banca Kg'])),
    bancaReps: rm1ToInt_(rm1GetCell_(row, colMap, ['Banca reps', 'Banca Reps'])),
    rmBanca: rm1ToDec1_(rm1GetCell_(row, colMap, ['RM Banca'])),
    fuerzaRelTS: rm1ToDec2_(rm1GetCell_(row, colMap, ['Fuerza Relativa T.S', 'Fuerza Relativa TS'])),
    nivelTS: String(rm1GetCell_(row, colMap, ['Nivel TS']) || '').trim(),
    indiceGlobal: rm1ToDec2_(rm1GetCell_(row, colMap, ['Indice Global de Fuerza Relativa', 'Índice Global de Fuerza Relativa'])),
    ratioTITS: rm1ToDec2_(rm1GetCell_(row, colMap, ['Ratio TI/TS'])),
    interpretacion: String(rm1GetCell_(row, colMap, ['Interpretación', 'Interpretacion']) || '').trim()
  };
}

/**
 * Lee el último Peso (kg) y Talla (Cm) de la hoja "Control Peso" por NUIP
 * para mostrarlos en la ficha del jugador al consultar por NUIP antes de guardar.
 */
function rm1ReadLatestAntroByNuip_(ss) {
  var map = {};
  var sh = ss.getSheetByName(rm1GetProp_('ST_SHEET_PESOS')) || ss.getSheetByName('Control Peso');
  if (!sh || sh.getLastRow() < 2) return map;
  var vals = sh.getDataRange().getValues();
  var hMap = rm1BuildColIndexMap_(vals[0] || []);
  for (var r = 1; r < vals.length; r++) {
    var row = vals[r];
    var nuip = rm1NormNuip_(rm1GetCell_(row, hMap, ['NUIP']));
    if (!nuip) continue;
    var fecha = rm1FormatISO_(rm1GetCell_(row, hMap, ['Fecha de Evaluación', 'Fecha Evaluación']));
    var peso = rm1ToDec2_(rm1GetCell_(row, hMap, ['Peso (kg)', 'Peso (Kg)']));
    var talla = rm1ToInt_(rm1GetCell_(row, hMap, ['Talla (Cm)', 'Talla(Cm)']));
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
 * Carga inicial del módulo Fuerza RM1:
 * deportistas (con foto, contactos y último peso/talla), evaluaciones existentes,
 * siguiente código RM1 y estado de WhatsApp Business.
 */
function getFuerzaRM1Bootstrap() {
  try {
    var ss = SpreadsheetApp.openById(rm1GetProp_('ST_SPREADSHEET_ID'));
    var shDep = ss.getSheetByName(rm1GetProp_('ST_SHEET_DEPORTISTAS'));
    var shRm1 = rm1GetSheet_(ss);
    var latestPesos = rm1ReadLatestAntroByNuip_(ss);

    var deportistas = [];
    var depByNuip = {};
    var equiposSet = {};

    if (shDep && shDep.getLastRow() >= 2) {
      var depVals = shDep.getDataRange().getValues();
      var depMap = rm1BuildColIndexMap_(depVals[0] || []);
      for (var r = 1; r < depVals.length; r++) {
        var row = depVals[r];
        var nuip = rm1NormNuip_(rm1GetCell_(row, depMap, ['NUIP']));
        var nombre = String(rm1GetCell_(row, depMap, ['Deportistas', 'Deportista']) || '').trim();
        var equipo = String(rm1GetCell_(row, depMap, ['Equipo']) || '').trim();
        if (!nuip && !nombre) continue;
        if (equipo) equiposSet[equipo] = true;

        var linkFoto = String(rm1GetCell_(row, depMap, ['Link de foto', 'Link Foto', 'Foto']) || '').trim();
        var fid = rm1ExtractDriveId_(linkFoto);
        var fotoUrl = fid ? ('https://drive.google.com/thumbnail?id=' + fid + '&sz=w400') : linkFoto;
        var bio = latestPesos[nuip] || {};

        var item = {
          nuip: nuip,
          deportistas: nombre,
          equipo: equipo,
          posicionPrincipal: String(rm1GetCell_(row, depMap, ['Posición Principal', 'Posicion Principal']) || '').trim(),
          fechaNacimiento: rm1FormatISO_(rm1GetCell_(row, depMap, ['Fecha Nacimiento', 'Fecha de Nacimiento'])),
          edadDecimal: rm1ToDec2_(rm1GetCell_(row, depMap, ['Edad Decimal', 'Edad'])),
          pesoKg: bio.pesoKg !== undefined ? bio.pesoKg : '',
          tallaCm: bio.tallaCm !== undefined ? bio.tallaCm : '',
          sexo: String(rm1GetCell_(row, depMap, ['Sexo']) || '').trim(),
          fotoUrl: fotoUrl,
          correoDeportista: String(rm1GetCell_(row, depMap, ['Correo Electronico Deportista', 'Correo Electrónico Deportista']) || '').trim(),
          whatsappDeportista: String(rm1GetCell_(row, depMap, ['Whatsaap Deportista', 'Whatsapp Deportista', 'WhatsApp Deportista']) || '').replace(/\D/g, ''),
          acudiente: String(rm1GetCell_(row, depMap, ['Acudiente']) || '').trim(),
          correoAcudiente: String(rm1GetCell_(row, depMap, ['Correo Electronico', 'Correo Electrónico', 'Correo Acudiente']) || '').trim(),
          whatsappAcudiente: String(rm1GetCell_(row, depMap, ['Whatsaap Acudiente', 'Whatsapp Acudiente', 'WhatsApp Acudiente']) || '').replace(/\D/g, '')
        };
        deportistas.push(item);
        if (nuip) depByNuip[nuip] = item;
      }
    }

    var registros = [];
    var nextCodigo = 'RM10001';
    if (shRm1 && shRm1.getLastRow() >= 1) {
      var rmVals = shRm1.getDataRange().getValues();
      var headerRowIdx = rm1FindHeaderRowIndex_(rmVals);
      var headers = rmVals[headerRowIdx] || [];
      var colMap = rm1BuildColIndexMap_(headers);
      var colIdxCod = rm1FindColIdx_(colMap, ['Cod Evaluación', 'Cod Evaluacion']);

      for (var i = headerRowIdx + 1; i < rmVals.length; i++) {
        var rec = rm1MapRowToRecord_(rmVals[i], colMap, i + 1, depByNuip);
        if (rec) {
          if (rec.equipo) equiposSet[rec.equipo] = true;
          registros.push(rec);
        }
      }
      nextCodigo = rm1NextCodigo_(shRm1, headerRowIdx + 1, colIdxCod);
    }

    var props = PropertiesService.getScriptProperties();
    var wabaConfigured = !!(props.getProperty('ST_WABA_PHONE_ID') && props.getProperty('ST_WABA_TOKEN'));

    return {
      status: 'ok',
      message: 'Datos de Fuerza RM1 cargados.',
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
 * Construye el mapa de columnas editables de FX_RM_Est para Guardar o Editar.
 * Regla de protección de fórmulas: RM Banca y Fuerza Relativa T.S solo se escriben
 * si la celda destino en la hoja NO contiene fórmula activa.
 */
function rm1BuildEditableColumnWrites_(colMap, payload, isNew, nextCod, sh, targetRow) {
  var writes = [];

  function pushCol(aliases, value, respectFormula) {
    var idx = rm1FindColIdx_(colMap, aliases);
    if (idx < 0) return;
    if (respectFormula && sh && targetRow) {
      var existingFormula = String(sh.getRange(targetRow, idx + 1).getFormula() || '').trim();
      if (existingFormula) return;
    }
    writes.push({ col1: idx + 1, value: value });
  }

  pushCol(['NUIP'], rm1NormNuip_(payload.nuip), false);
  if (isNew) {
    pushCol(['Cod Evaluación', 'Cod Evaluacion'], nextCod, false);
  }
  pushCol(['Fecha Evaluación', 'Fecha de Evaluación', 'Fecha Evaluacion'], rm1ParseDate_(payload.fechaEvaluacion), false);
  pushCol(['Squat kg', 'Squat Kg'], rm1ToInt_(payload.squatKg), false);
  pushCol(['Squat reps', 'Squat Reps'], rm1ToInt_(payload.squatReps), false);
  pushCol(['Banca kg', 'Banca Kg'], rm1ToInt_(payload.bancaKg), false);
  pushCol(['Banca reps', 'Banca Reps'], rm1ToInt_(payload.bancaReps), false);

  // Si la tabla FX_RM_Est tiene fórmulas en RM Banca / Fuerza Relativa T.S, se conservan intactas;
  // si no tienen fórmula, se escriben los valores ingresados en el formulario.
  if (payload.rmBanca !== undefined && payload.rmBanca !== '') {
    pushCol(['RM Banca'], rm1ToDec1_(payload.rmBanca), true);
  }
  if (payload.fuerzaRelTS !== undefined && payload.fuerzaRelTS !== '') {
    pushCol(['Fuerza Relativa T.S', 'Fuerza Relativa TS'], rm1ToDec2_(payload.fuerzaRelTS), true);
  }

  return writes;
}

/**
 * Escribe únicamente las columnas editables en bloques contiguos (respetando fórmulas y Structured Tables).
 */
function rm1ApplyWrites_(sh, rowNumber, writes) {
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

function rm1ValidatePayload_(payload) {
  var nuip = rm1NormNuip_(payload.nuip);
  if (!nuip) return 'El campo NUIP es obligatorio.';
  var reqInts = [
    ['squatKg', 'Squat kg'],
    ['squatReps', 'Squat reps'],
    ['bancaKg', 'Banca kg'],
    ['bancaReps', 'Banca reps']
  ];
  for (var i = 0; i < reqInts.length; i++) {
    var v = rm1ToInt_(payload[reqInts[i][0]]);
    if (v === '' || v <= 0) return 'El campo "' + reqInts[i][1] + '" es obligatorio y debe ser mayor a 0.';
  }
  return '';
}

/**
 * Guarda un nuevo registro de Fuerza RM1 debajo de la última fila con datos.
 */
function guardarFuerzaRM1(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var errMsg = rm1ValidatePayload_(payload || {});
    if (errMsg) return { status: 'error', message: errMsg, data: null };

    var ss = SpreadsheetApp.openById(rm1GetProp_('ST_SPREADSHEET_ID'));
    var sh = rm1GetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = rm1FindHeaderRowIndex_(allVals);
    var headerRow1 = headerRowIdx + 1;
    var headers = allVals[headerRowIdx] || [];
    var colMap = rm1BuildColIndexMap_(headers);
    var colIdxNuip = rm1FindColIdx_(colMap, ['NUIP']);
    var colIdxCod = rm1FindColIdx_(colMap, ['Cod Evaluación', 'Cod Evaluacion']);

    var lastDataRow = rm1FindLastDataRow_(sh, headerRow1, colIdxNuip, colIdxCod);
    var targetRow = lastDataRow + 1;

    // Si el destino supera las filas existentes, inserta una nueva fila heredando fórmulas de la tabla
    if (targetRow > sh.getMaxRows()) {
      sh.insertRowAfter(lastDataRow);
    }

    // Copiar fórmulas de la fila modelo (lastDataRow) únicamente en columnas con fórmula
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

    var nextCod = rm1NextCodigo_(sh, headerRow1, colIdxCod);
    var writes = rm1BuildEditableColumnWrites_(colMap, payload, true, nextCod, sh, targetRow);
    rm1ApplyWrites_(sh, targetRow, writes);
    SpreadsheetApp.flush();

    var refreshed = getFuerzaRM1Bootstrap();
    var savedRec = null;
    if (refreshed.status === 'ok' && refreshed.data && refreshed.data.registros) {
      savedRec = refreshed.data.registros.filter(function (x) { return x.codEvaluacion === nextCod; })[0] || null;
    }

    return {
      status: 'ok',
      message: 'Evaluación Fuerza RM1 ' + nextCod + ' guardada con éxito.',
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

/**
 * Edita un registro existente de Fuerza RM1 buscando por Cod Evaluación.
 * Actualiza únicamente los campos editables; preserva intactas todas las fórmulas.
 */
function editarFuerzaRM1PorCodigo(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cod = String((payload && payload.codEvaluacion) || '').trim().toUpperCase();
    if (!cod) return { status: 'error', message: 'Debe seleccionar un Cod Evaluación válido para editar.', data: null };

    var errMsg = rm1ValidatePayload_(payload || {});
    if (errMsg) return { status: 'error', message: errMsg, data: null };

    var ss = SpreadsheetApp.openById(rm1GetProp_('ST_SPREADSHEET_ID'));
    var sh = rm1GetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = rm1FindHeaderRowIndex_(allVals);
    var headers = allVals[headerRowIdx] || [];
    var colMap = rm1BuildColIndexMap_(headers);
    var colIdxCod = rm1FindColIdx_(colMap, ['Cod Evaluación', 'Cod Evaluacion']);
    if (colIdxCod < 0) return { status: 'error', message: 'No se encontró la columna Cod Evaluación en FX_RM_Est.', data: null };

    var targetRow = -1;
    for (var r = headerRowIdx + 1; r < allVals.length; r++) {
      if (String(allVals[r][colIdxCod] || '').trim().toUpperCase() === cod) {
        targetRow = r + 1;
        break;
      }
    }
    if (targetRow < 0) {
      return { status: 'error', message: 'No se encontró el registro ' + cod + ' en FX_RM_Est.', data: null };
    }

    var writes = rm1BuildEditableColumnWrites_(colMap, payload, false, cod, sh, targetRow);
    rm1ApplyWrites_(sh, targetRow, writes);
    SpreadsheetApp.flush();

    var refreshed = getFuerzaRM1Bootstrap();
    var updatedRec = null;
    if (refreshed.status === 'ok' && refreshed.data && refreshed.data.registros) {
      updatedRec = refreshed.data.registros.filter(function (x) { return x.codEvaluacion === cod; })[0] || null;
    }

    return {
      status: 'ok',
      message: 'Evaluación Fuerza RM1 ' + cod + ' editada y guardada con éxito.',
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

/**
 * Elimina un registro de Fuerza RM1 buscando por Cod Evaluación.
 */
function eliminarFuerzaRM1PorCodigo(codEvaluacion) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cod = String(codEvaluacion || '').trim().toUpperCase();
    if (!cod) return { status: 'error', message: 'Cod Evaluación requerido para eliminar.', data: null };

    var ss = SpreadsheetApp.openById(rm1GetProp_('ST_SPREADSHEET_ID'));
    var sh = rm1GetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = rm1FindHeaderRowIndex_(allVals);
    var colMap = rm1BuildColIndexMap_(allVals[headerRowIdx] || []);
    var colIdxCod = rm1FindColIdx_(colMap, ['Cod Evaluación', 'Cod Evaluacion']);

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

    var refreshed = getFuerzaRM1Bootstrap();
    return {
      status: 'ok',
      message: 'Evaluación Fuerza RM1 ' + cod + ' eliminada correctamente.',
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
 * GENERACIÓN DE INFORME PDF EN DRIVE (CARPETA "RM1") Y ENVÍO CORREO / WHATSAPP
 * ============================================================================ */

function rm1EscHtml_(str) {
  return String(str === null || str === undefined ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function rm1BadgeStyleNivel_(nivel) {
  var v = String(nivel || '').trim().toLowerCase();
  if (v === 'deficiente') return 'background:#FADAD8;color:#78281F;border:1px solid #F5B7B1;';
  if (v === 'a mejorar') return 'background:#FDEBD0;color:#7D5009;border:1px solid #FAD7A0;';
  if (v === 'bueno') return 'background:#FBF2CF;color:#7D6608;border:1px solid #F9E79F;';
  if (v === 'muy bueno') return 'background:#D5F5E3;color:#135932;border:1px solid #ABEBC6;';
  if (v === 'excelente') return 'background:#D5E9F7;color:#1B4E72;border:1px solid #AED6F1;';
  return 'background:#EFF6FF;color:#0B2249;border:1px solid #DBE4F0;';
}

function rm1BadgeStyleInterp_(interp) {
  var v = String(interp || '').trim().toLowerCase();
  if (v.indexOf('predominio del tren superior') !== -1) return 'background:#F9DADD;color:#6B1D2E;border:1px solid #F1AEB5;';
  if (v.indexOf('tendencia a tren superior') !== -1) return 'background:#FCE2C7;color:#793D00;border:1px solid #F8C491;';
  if (v.indexOf('perfil equilibrado') !== -1) return 'background:#D3EEDF;color:#135A31;border:1px solid #A3DFBE;';
  if (v.indexOf('tendencia a tren inferior') !== -1) return 'background:#FBF3CF;color:#7C6607;border:1px solid #F5E08E;';
  if (v.indexOf('predominio del tren inferior') !== -1) return 'background:#D5EAF8;color:#1B4F71;border:1px solid #A9D4F2;';
  return 'background:#EFF6FF;color:#0B2249;border:1px solid #DBE4F0;';
}

function rm1BuildPdfHtml_(rec, club) {
  var primary = (club && club.primary) || '#0B2249';
  var secondary = (club && club.secondary) || '#153E7E';
  var accent = (club && club.accent) || '#0284C7';
  var clubName = (club && club.name) || 'SoccerTraining — SPORTACADEMY V4.1';
  var clubMotto = (club && club.motto) || 'Informe de Evaluación de Fuerza Máxima Estimada (RM1)';
  var clubEmail = (club && club.email) || '';
  var clubWa = (club && club.whatsapp) || '';
  var logoHtml = (club && club.logo)
    ? '<img src="' + rm1EscHtml_(club.logo) + '" style="width:52px;height:52px;border-radius:10px;object-fit:cover;border:2px solid rgba(255,255,255,0.4);" />'
    : '<div style="width:52px;height:52px;border-radius:10px;background:rgba(255,255,255,0.16);display:flex;align-items:center;justify-content:center;font-weight:900;font-size:18px;color:#fff;">RM1</div>';

  var fmt = function (v, suf) {
    if (v === '' || v === null || v === undefined) return '—';
    return rm1EscHtml_(String(v) + (suf || ''));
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
    + '.badge { display: inline-block; padding: 4px 10px; border-radius: 999px; font-size: 11px; font-weight: 800; }'
    + '.footer { margin-top: 14px; padding-top: 8px; border-top: 1px solid #DBE4F0; font-size: 10px; color: #475569; text-align: center; }'
    + '</style></head><body>'
    + '<div class="hdr">'
    + '  <div class="hdr-left">' + logoHtml + '</div>'
    + '  <div class="hdr-mid"><div class="club-title">' + rm1EscHtml_(clubName) + '</div><div class="club-sub">' + rm1EscHtml_(clubMotto) + '</div></div>'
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
    + '      <td><span class="lbl">Peso / Talla</span><span class="val">' + fmt(rec.pesoDeportista || rec.pesoKg, ' kg') + ' · ' + fmt(rec.tallaCm, ' cm') + '</span></td>'
    + '    </tr>'
    + '  </table>'
    + '</div>'

    + '<div class="card">'
    + '  <div class="card-title">2. Evaluación Squat (Tren Inferior)</div>'
    + '  <table class="grid">'
    + '    <tr>'
    + '      <td style="width:20%;"><span class="lbl">Squat (kg)</span><span class="val">' + fmt(rec.squatKg, ' kg') + '</span></td>'
    + '      <td style="width:20%;"><span class="lbl">Squat (reps)</span><span class="val">' + fmt(rec.squatReps) + '</span></td>'
    + '      <td style="width:20%;"><span class="lbl">RM Squat</span><span class="val">' + fmt(rec.rmSquat, ' kg') + '</span></td>'
    + '      <td style="width:20%;"><span class="lbl">Fuerza Relativa T.I</span><span class="val">' + fmt(rec.fuerzaRelTI) + '</span></td>'
    + '      <td style="width:20%;"><span class="lbl">Nivel TI</span><span class="badge" style="' + rm1BadgeStyleNivel_(rec.nivelTI) + '">' + fmt(rec.nivelTI) + '</span></td>'
    + '    </tr>'
    + '  </table>'
    + '</div>'

    + '<div class="card">'
    + '  <div class="card-title">3. Evaluación Banca (Tren Superior)</div>'
    + '  <table class="grid">'
    + '    <tr>'
    + '      <td style="width:20%;"><span class="lbl">Banca (kg)</span><span class="val">' + fmt(rec.bancaKg, ' kg') + '</span></td>'
    + '      <td style="width:20%;"><span class="lbl">Banca (reps)</span><span class="val">' + fmt(rec.bancaReps) + '</span></td>'
    + '      <td style="width:20%;"><span class="lbl">RM Banca</span><span class="val">' + fmt(rec.rmBanca, ' kg') + '</span></td>'
    + '      <td style="width:20%;"><span class="lbl">Fuerza Relativa T.S</span><span class="val">' + fmt(rec.fuerzaRelTS) + '</span></td>'
    + '      <td style="width:20%;"><span class="lbl">Nivel TS</span><span class="badge" style="' + rm1BadgeStyleNivel_(rec.nivelTS) + '">' + fmt(rec.nivelTS) + '</span></td>'
    + '    </tr>'
    + '  </table>'
    + '</div>'

    + '<div class="card">'
    + '  <div class="card-title">4. Índices de Fuerza e Interpretación Neuromuscular</div>'
    + '  <table class="kpi-row">'
    + '    <tr>'
    + '      <td class="kpi-box"><span class="lbl">Índice Global Fuerza Relativa</span><div class="kpi-num">' + fmt(rec.indiceGlobal) + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">Ratio TI / TS</span><div class="kpi-num">' + fmt(rec.ratioTITS) + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">Interpretación</span><div style="margin-top:8px;"><span class="badge" style="' + rm1BadgeStyleInterp_(rec.interpretacion) + '">' + fmt(rec.interpretacion) + '</span></div></td>'
    + '    </tr>'
    + '  </table>'
    + '</div>'

    + '<div class="footer">'
    + '  Documento generado automáticamente por ' + rm1EscHtml_(clubName)
    + (clubEmail ? ' · ' + rm1EscHtml_(clubEmail) : '')
    + (clubWa ? ' · WhatsApp: ' + rm1EscHtml_(clubWa) : '')
    + '</div>'
    + '</body></html>';
}

/**
 * Genera el informe PDF de Fuerza RM1 y lo guarda en la carpeta Drive "RM1".
 */
function generarInformeRM1Pdf(payload) {
  try {
    var rec = (payload && payload.registro) || payload || {};
    var club = (payload && payload.club) || {};
    var cod = String(rec.codEvaluacion || 'RM1').trim();
    var nombre = String(rec.deportistas || 'Deportista').trim().replace(/[\\/:*?"<>|]+/g, '');
    var fileName = cod + ' - ' + nombre + '.pdf';

    var html = rm1BuildPdfHtml_(rec, club);
    var pdfBlob = HtmlService.createHtmlOutput(html).getAs(MimeType.PDF).setName(fileName);

    var folderId = rm1GetProp_('ST_FOLDER_RM1_ID');
    var folder = DriveApp.getFolderById(folderId);
    var existing = folder.getFilesByName(fileName);
    while (existing.hasNext()) {
      existing.next().setTrashed(true);
    }
    var file = folder.createFile(pdfBlob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return {
      status: 'ok',
      message: 'Informe PDF de Fuerza RM1 generado y guardado en Drive (carpeta RM1).',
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

/**
 * Envía el informe PDF de Fuerza RM1 por Correo Electrónico y/o WhatsApp (WABA o wa.me)
 * por separado al Alumno y/o al Acudiente.
 */
function enviarInformeRM1(payload) {
  try {
    var rec = (payload && payload.registro) || {};
    var club = (payload && payload.club) || {};
    var canales = (payload && payload.canales) || {};
    var pdfInfo = payload && payload.pdfInfo ? payload.pdfInfo : null;

    if (!pdfInfo || !pdfInfo.fileId) {
      var gen = generarInformeRM1Pdf({ registro: rec, club: club });
      if (gen.status !== 'ok') return gen;
      pdfInfo = gen.data;
    }

    var file = DriveApp.getFileById(pdfInfo.fileId);
    var pdfBlob = file.getBlob();
    var clubName = (club && club.name) || 'SoccerTraining';
    var asunto = 'Informe Fuerza RM1 (' + (rec.codEvaluacion || '') + ') — ' + (rec.deportistas || '');

    var resumenTxt = '🏋️ *INFORME FUERZA RM1 — ' + clubName + '*\n'
      + '• Deportista: ' + (rec.deportistas || '—') + '\n'
      + '• Equipo: ' + (rec.equipo || '—') + '\n'
      + '• Código: ' + (rec.codEvaluacion || '—') + ' | Fecha: ' + (rec.fechaEvaluacion || '—') + '\n'
      + '• RM Squat: ' + (rec.rmSquat || '—') + ' kg (F. Rel T.I: ' + (rec.fuerzaRelTI || '—') + ' · ' + (rec.nivelTI || '—') + ')\n'
      + '• RM Banca: ' + (rec.rmBanca || '—') + ' kg (F. Rel T.S: ' + (rec.fuerzaRelTS || '—') + ' · ' + (rec.nivelTS || '—') + ')\n'
      + '• Índice Global: ' + (rec.indiceGlobal || '—') + ' | Ratio TI/TS: ' + (rec.ratioTITS || '—') + '\n'
      + '• Interpretación: ' + (rec.interpretacion || '—') + '\n'
      + '📄 Descargar PDF: ' + pdfInfo.driveUrl;

    var enviados = [];
    var waLinks = [];

    if (canales.emailAlumno && rec.correoDeportista) {
      MailApp.sendEmail({
        to: rec.correoDeportista,
        subject: asunto,
        body: 'Hola ' + (rec.deportistas || '') + ',\n\nAdjuntamos tu informe de Evaluación de Fuerza RM1 (' + (rec.codEvaluacion || '') + ').\n\nEnlace en Drive: ' + pdfInfo.driveUrl + '\n\nAtentamente,\n' + clubName,
        attachments: [pdfBlob]
      });
      enviados.push('Correo Alumno (' + rec.correoDeportista + ')');
    }

    if (canales.emailAcudiente && rec.correoAcudiente) {
      MailApp.sendEmail({
        to: rec.correoAcudiente,
        subject: asunto,
        body: 'Cordial saludo ' + (rec.acudiente || 'Acudiente') + ',\n\nAdjuntamos el informe de Evaluación de Fuerza RM1 de ' + (rec.deportistas || '') + ' (' + (rec.codEvaluacion || '') + ').\n\nEnlace en Drive: ' + pdfInfo.driveUrl + '\n\nAtentamente,\n' + clubName,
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
