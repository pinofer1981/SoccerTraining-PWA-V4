/**
 * ============================================================================
 * SOCCERTRAINING PWA — FASE 2 (EVALUACIÓN 08/09): RESISTENCIA / VELOCIDAD (RSA)
 * Archivo: ResVelocidadService.gs
 * Hoja destino: 🟢SoccerTraining → "ResVelocidad" (Tabla resvelocidad, gid=2059251519)
 * Carpeta Drive PDFs: "Resistencia / Velocidad" (ID resguardado en PropertiesService)
 * Respuestas normalizadas: { status: 'ok' | 'error', message: string, data: any }
 * ============================================================================
 */

const RVL_DEFAULT_PROPS = {
  ST_SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  ST_SHEET_RESVEL: 'ResVelocidad',
  ST_SHEET_DEPORTISTAS: 'Deportistas',
  ST_SHEET_PESOS: 'Control Peso',
  ST_FOLDER_RESVEL_ID: '1hRB222ucHCbMfS_btkSn97CZNNZxMcFu',
  ST_RVL_PREFIX: 'RVL'
};

/**
 * Ejecuta esta función UNA SOLA VEZ desde el editor de Google Apps Script (▶ Ejecutar)
 * para registrar los IDs de hoja y carpeta Drive "Resistencia / Velocidad" en PropertiesService.
 */
function configurarPropiedadesResVelocidad() {
  try {
    var props = PropertiesService.getScriptProperties();
    var current = props.getProperties();
    var toSet = {};
    Object.keys(RVL_DEFAULT_PROPS).forEach(function (k) {
      if (!current[k]) toSet[k] = RVL_DEFAULT_PROPS[k];
    });
    if (Object.keys(toSet).length) {
      props.setProperties(toSet, false);
    }
    var ss = SpreadsheetApp.openById(rvlGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(rvlGetProp_('ST_SHEET_RESVEL'));
    var folder = DriveApp.getFolderById(rvlGetProp_('ST_FOLDER_RESVEL_ID'));
    return {
      status: 'ok',
      message: 'Propiedades de Resistencia / Velocidad configuradas correctamente.',
      data: {
        spreadsheet: ss.getName(),
        sheetResVel: sh ? sh.getName() : 'No encontrada',
        folderResVel: folder.getName(),
        prefix: rvlGetProp_('ST_RVL_PREFIX')
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

function rvlGetProp_(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val || RVL_DEFAULT_PROPS[key] || '';
}

function rvlNormHeader_(h) {
  return String(h || '')
    .replace(/\r?\n/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function rvlNormNuip_(val) {
  var d = String(val === null || val === undefined ? '' : val).replace(/\D/g, '');
  if (!d) return '';
  return d.length < 10 ? d.padStart(10, '0') : d.slice(0, 10);
}

function rvlToInt_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n);
}

function rvlToDec2_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n * 100) / 100;
}

function rvlParseDate_(isoStr) {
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

function rvlFormatISO_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  return s;
}

function rvlExtractDriveId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  return m ? m[1] : '';
}

function rvlBuildColIndexMap_(headers) {
  var map = {};
  (headers || []).forEach(function (h, idx) {
    var k = rvlNormHeader_(h);
    if (k && map[k] === undefined) map[k] = idx;
  });
  return map;
}

/**
 * Detecta dinámicamente la fila real de encabezados en "ResVelocidad" (Fila 2).
 */
function rvlFindHeaderRowIndex_(values) {
  var maxScan = Math.min(values.length, 10);
  for (var r = 0; r < maxScan; r++) {
    var row = values[r] || [];
    var norm = row.map(rvlNormHeader_);
    var hasNuip = norm.indexOf('nuip') !== -1;
    var hasCod = norm.indexOf('codigo') !== -1 || norm.indexOf('código') !== -1 || norm.indexOf('cod evaluación') !== -1;
    var hasS1 = norm.indexOf('sprint 1 (seg)') !== -1;
    if (hasNuip && (hasCod || hasS1)) return r;
  }
  return 1;
}

function rvlGetCell_(row, colMap, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var idx = colMap[rvlNormHeader_(aliases[i])];
    if (idx !== undefined && idx < row.length) {
      return row[idx];
    }
  }
  return '';
}

function rvlFindColIdx_(colMap, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var idx = colMap[rvlNormHeader_(aliases[i])];
    if (idx !== undefined) return idx;
  }
  return -1;
}

function rvlGetSheet_(ss) {
  var name = rvlGetProp_('ST_SHEET_RESVEL');
  var sh = ss.getSheetByName(name) || ss.getSheetByName('ResVelocidad') || ss.getSheetByName('resvelocidad');
  if (!sh) throw new Error('No se encontró la hoja "' + name + '" en 🟢SoccerTraining.');
  return sh;
}

function rvlFindLastDataRow_(sh, headerRow1, colIdxNuip, colIdxCod) {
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

function rvlNextCodigo_(sh, headerRow1, colIdxCod) {
  var prefix = rvlGetProp_('ST_RVL_PREFIX') || 'RVL';
  var lastRow = sh.getLastRow();
  var maxNum = 0;
  if (lastRow > headerRow1 && colIdxCod >= 0) {
    var vals = sh.getRange(headerRow1 + 1, colIdxCod + 1, lastRow - headerRow1, 1).getValues();
    vals.forEach(function (r) {
      var s = String(r[0] || '').trim().toUpperCase();
      var m = s.match(/^RVL\s*0*(\d+)$/);
      if (m) {
        var n = parseInt(m[1], 10);
        if (!isNaN(n) && n > maxNum) maxNum = n;
      }
    });
  }
  return prefix + String(maxNum + 1).padStart(4, '0');
}

function rvlReadLatestPesosByNuip_(ss) {
  var map = {};
  var sh = ss.getSheetByName(rvlGetProp_('ST_SHEET_PESOS')) || ss.getSheetByName('Control Peso');
  if (!sh || sh.getLastRow() < 2) return map;
  var vals = sh.getDataRange().getValues();
  var hMap = rvlBuildColIndexMap_(vals[0] || []);
  for (var r = 1; r < vals.length; r++) {
    var row = vals[r];
    var nuip = rvlNormNuip_(rvlGetCell_(row, hMap, ['NUIP']));
    if (!nuip) continue;
    var fecha = rvlFormatISO_(rvlGetCell_(row, hMap, ['Fecha de Evaluación', 'Fecha Evaluación']));
    var peso = rvlToDec2_(rvlGetCell_(row, hMap, ['Peso (kg)', 'Peso (Kg)']));
    var talla = rvlToInt_(rvlGetCell_(row, hMap, ['Talla (Cm)', 'Talla(Cm)']));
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

function rvlMapRowToRecord_(row, dispRow, colMap, rowNumber, depByNuip) {
  var nuip = rvlNormNuip_(rvlGetCell_(row, colMap, ['NUIP']));
  var cod = String(rvlGetCell_(row, colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']) || '').trim();
  if (!nuip && !cod) return null;

  var dep = depByNuip[nuip] || {};
  var depName = String(rvlGetCell_(row, colMap, ['Deportistas', 'Deportista']) || '').trim() || dep.deportistas || '';
  if (depName === 'No existe' || depName === ' No existe') depName = dep.deportistas || '';
  var equipo = String(rvlGetCell_(row, colMap, ['Equipo', 'Categoria', 'Categoría']) || '').trim() || dep.equipo || '';
  if (equipo === 'Asignar') equipo = dep.equipo || '';
  var pos = String(rvlGetCell_(row, colMap, ['Posición Principal', 'Posicion Principal', 'Posición']) || '').trim() || dep.posicionPrincipal || '';
  if (pos === '0' || pos === 'Diligencie en la Ficha') pos = dep.posicionPrincipal || '';
  var fechaNac = rvlFormatISO_(rvlGetCell_(row, colMap, ['Fecha de Nacimiento', 'Fecha Nacimiento'])) || dep.fechaNacimiento || '';
  var edad = rvlToDec2_(rvlGetCell_(row, colMap, ['Edad', 'Edad Decimal']));
  if ((edad === '' || edad === 0) && dep.edadDecimal !== undefined) edad = dep.edadDecimal;
  var sexo = String(rvlGetCell_(row, colMap, ['Sexo']) || '').trim() || dep.sexo || '';
  if (sexo === '0' || sexo === 'Diligencie en la ficha') sexo = dep.sexo || '';

  var pesoKg = rvlToDec2_(rvlGetCell_(row, colMap, ['Peso (kg)', 'Peso (Kg)']));
  if (pesoKg === '' && dep.pesoKg !== undefined) pesoKg = dep.pesoKg;
  var tallaCm = rvlToInt_(rvlGetCell_(row, colMap, ['Talla (Cm)', 'Talla(Cm)']));
  if (tallaCm === '' && dep.tallaCm !== undefined) tallaCm = dep.tallaCm;

  var fechaEval = rvlFormatISO_(rvlGetCell_(row, colMap, ['Fecha de Evaluación', 'Fecha Evaluación', 'Fecha Evaluacion']));

  var s1 = rvlToDec2_(rvlGetCell_(row, colMap, ['Sprint 1 (Seg)']));
  var s2 = rvlToDec2_(rvlGetCell_(row, colMap, ['Sprint 2 (Seg)']));
  var s3 = rvlToDec2_(rvlGetCell_(row, colMap, ['Sprint 3 (Seg)']));
  var s4 = rvlToDec2_(rvlGetCell_(row, colMap, ['Sprint 4 (Seg)']));
  var s5 = rvlToDec2_(rvlGetCell_(row, colMap, ['Sprint 5 (Seg)']));
  var s6 = rvlToDec2_(rvlGetCell_(row, colMap, ['Sprint 6 (Seg)']));
  var s7 = rvlToDec2_(rvlGetCell_(row, colMap, ['Sprint 7 (Seg)']));

  var tiempoTotal = rvlToDec2_(rvlGetCell_(row, colMap, ['Tiempo Total (Seg)']));
  var promedioTiempo = rvlToDec2_(rvlGetCell_(row, colMap, ['Promedio Tiempo (Seg)']));
  var mejorTiempo = rvlToDec2_(rvlGetCell_(row, colMap, ['Mejor Tiempo (Seg)']));
  var peorTiempo = rvlToDec2_(rvlGetCell_(row, colMap, ['Peor Tiempo (Seg)']));
  var ifBangsbo = rvlToDec2_(rvlGetCell_(row, colMap, ['Índice de Fatiga Bangsbo (IFB)', 'Indice de Fatiga Bangsbo (IFB)']));
  var ifFitzsimons = rvlToDec2_(rvlGetCell_(row, colMap, ['Índice de Fatiga Fistzsimons (IFF) %', 'Indice de Fatiga Fistzsimons (IFF) %']));
  var velMs = rvlToDec2_(rvlGetCell_(row, colMap, ['m/s']));
  var clasificacion = String(rvlGetCell_(dispRow, colMap, ['Clasificación', 'Clasificacion']) || rvlGetCell_(row, colMap, ['Clasificación', 'Clasificacion']) || '').trim();
  var interpretacion = String(rvlGetCell_(dispRow, colMap, ['Interpretación', 'Interpretacion']) || rvlGetCell_(row, colMap, ['Interpretación', 'Interpretacion']) || '').trim();

  return {
    rowNumber: rowNumber,
    nuip: nuip,
    deportistas: depName,
    equipo: equipo,
    posicionPrincipal: pos,
    fechaNacimiento: fechaNac,
    edad: edad,
    pesoKg: pesoKg,
    tallaCm: tallaCm,
    sexo: sexo,
    codEvaluacion: cod,
    fechaEvaluacion: fechaEval,
    sprint1: s1,
    sprint2: s2,
    sprint3: s3,
    sprint4: s4,
    sprint5: s5,
    sprint6: s6,
    sprint7: s7,
    tiempoTotal: tiempoTotal,
    promedioTiempo: promedioTiempo,
    mejorTiempo: mejorTiempo,
    peorTiempo: peorTiempo,
    ifBangsbo: ifBangsbo,
    ifFitzsimons: ifFitzsimons,
    velMs: velMs,
    clasificacion: clasificacion,
    interpretacion: interpretacion,
    fotoUrl: dep.fotoUrl || '',
    linkFoto: dep.linkFoto || '',
    whatsappDeportista: dep.whatsappDeportista || '',
    correoDeportista: dep.correoDeportista || '',
    acudiente: dep.acudiente || '',
    whatsappAcudiente: dep.whatsappAcudiente || '',
    correoAcudiente: dep.correoAcudiente || ''
  };
}

/**
 * Carga inicial completa para el módulo Resistencia / Velocidad:
 * - Directorio de deportistas con foto, contactos, último peso/talla
 * - Registros históricos de la tabla resvelocidad ("ResVelocidad")
 * - Siguiente código autonumérico RVLxxxx
 */
function getResVelocidadBootstrap() {
  try {
    var ss = SpreadsheetApp.openById(rvlGetProp_('ST_SPREADSHEET_ID'));
    var shDep = ss.getSheetByName(rvlGetProp_('ST_SHEET_DEPORTISTAS'));
    var shRvl = rvlGetSheet_(ss);
    var pesosByNuip = rvlReadLatestPesosByNuip_(ss);

    var deportistas = [];
    var depByNuip = {};
    var equiposSet = {};

    if (shDep && shDep.getLastRow() >= 2) {
      var depVals = shDep.getDataRange().getValues();
      var depMap = rvlBuildColIndexMap_(depVals[0] || []);
      for (var r = 1; r < depVals.length; r++) {
        var row = depVals[r];
        var nuip = rvlNormNuip_(rvlGetCell_(row, depMap, ['NUIP']));
        var nombre = String(rvlGetCell_(row, depMap, ['Deportistas', 'Deportista']) || '').trim();
        if (!nuip && !nombre) continue;
        var eq = String(rvlGetCell_(row, depMap, ['Equipo']) || '').trim();
        if (eq) equiposSet[eq] = true;

        var linkFoto = String(rvlGetCell_(row, depMap, ['Link de foto', 'Link de Foto', 'Link Foto']) || '').trim();
        var fId = rvlExtractDriveId_(linkFoto);
        var fotoUrl = fId ? ('https://drive.google.com/thumbnail?id=' + fId + '&sz=w400') : linkFoto;
        var pInfo = pesosByNuip[nuip] || {};

        var item = {
          nuip: nuip,
          deportistas: nombre,
          equipo: eq,
          posicionPrincipal: String(rvlGetCell_(row, depMap, ['Posición Principal', 'Posicion Principal']) || '').trim(),
          fechaNacimiento: rvlFormatISO_(rvlGetCell_(row, depMap, ['Fecha Nacimiento', 'Fecha de Nacimiento'])),
          edadDecimal: rvlToDec2_(rvlGetCell_(row, depMap, ['Edad Decimal', 'Edad'])),
          sexo: String(rvlGetCell_(row, depMap, ['Sexo']) || '').trim(),
          pesoKg: pInfo.pesoKg !== undefined ? pInfo.pesoKg : '',
          tallaCm: pInfo.tallaCm !== undefined ? pInfo.tallaCm : '',
          linkFoto: linkFoto,
          fotoUrl: fotoUrl,
          whatsappDeportista: String(rvlGetCell_(row, depMap, ['Whatsaap Deportista', 'Whatsapp Deportista', 'WhatsApp Deportista']) || '').replace(/\D/g, ''),
          correoDeportista: String(rvlGetCell_(row, depMap, ['Correo Electronico Deportista', 'Correo Electrónico Deportista']) || '').trim(),
          acudiente: String(rvlGetCell_(row, depMap, ['Acudiente']) || '').trim(),
          whatsappAcudiente: String(rvlGetCell_(row, depMap, ['Whatsaap Acudiente', 'Whatsapp Acudiente', 'WhatsApp Acudiente']) || '').replace(/\D/g, ''),
          correoAcudiente: String(rvlGetCell_(row, depMap, ['Correo Electronico', 'Correo Electrónico', 'Correo Electronico Acudiente']) || '').trim()
        };
        deportistas.push(item);
        if (nuip) depByNuip[nuip] = item;
      }
    }

    var registros = [];
    var nextCodigo = (rvlGetProp_('ST_RVL_PREFIX') || 'RVL') + '0001';

    if (shRvl && shRvl.getLastRow() >= 2) {
      var range = shRvl.getDataRange();
      var rVals = range.getValues();
      var rDisp = range.getDisplayValues();
      var headerRowIdx = rvlFindHeaderRowIndex_(rVals);
      var colMap = rvlBuildColIndexMap_(rVals[headerRowIdx] || []);
      var colIdxCod = rvlFindColIdx_(colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']);

      for (var i = headerRowIdx + 1; i < rVals.length; i++) {
        var rec = rvlMapRowToRecord_(rVals[i], rDisp[i], colMap, i + 1, depByNuip);
        if (rec) {
          if (rec.equipo) equiposSet[rec.equipo] = true;
          registros.push(rec);
        }
      }
      nextCodigo = rvlNextCodigo_(shRvl, headerRowIdx + 1, colIdxCod);
    }

    var props = PropertiesService.getScriptProperties();
    var wabaConfigured = !!(props.getProperty('ST_WABA_PHONE_ID') && props.getProperty('ST_WABA_TOKEN'));

    return {
      status: 'ok',
      message: 'Datos de Resistencia / Velocidad cargados.',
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
 * Construye únicamente las 10 columnas editables de "ResVelocidad" (tabla resvelocidad).
 * Respeta el 100% de las 19 columnas con fórmula.
 */
function rvlBuildEditableColumnWrites_(colMap, payload, isNew, nextCod) {
  var writes = [];
  function pushCol(aliases, value) {
    var idx = rvlFindColIdx_(colMap, aliases);
    if (idx < 0) return;
    writes.push({ col1: idx + 1, value: value });
  }

  pushCol(['NUIP'], rvlNormNuip_(payload.nuip));
  if (isNew) {
    pushCol(['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion'], nextCod);
  }
  pushCol(['Fecha de Evaluación', 'Fecha Evaluación', 'Fecha Evaluacion'], rvlParseDate_(payload.fechaEvaluacion));
  pushCol(['Sprint 1 (Seg)'], rvlToDec2_(payload.sprint1));
  pushCol(['Sprint 2 (Seg)'], rvlToDec2_(payload.sprint2));
  pushCol(['Sprint 3 (Seg)'], rvlToDec2_(payload.sprint3));
  pushCol(['Sprint 4 (Seg)'], rvlToDec2_(payload.sprint4));
  pushCol(['Sprint 5 (Seg)'], rvlToDec2_(payload.sprint5));
  pushCol(['Sprint 6 (Seg)'], rvlToDec2_(payload.sprint6));
  pushCol(['Sprint 7 (Seg)'], rvlToDec2_(payload.sprint7));

  return writes;
}

function rvlApplyWrites_(sh, rowNumber, writes) {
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

function rvlValidatePayload_(payload) {
  if (!rvlNormNuip_(payload.nuip)) return 'El campo NUIP es obligatorio.';
  if (!payload.fechaEvaluacion) return 'El campo Fecha Evaluación es obligatorio.';
  var sprints = [payload.sprint1, payload.sprint2, payload.sprint3, payload.sprint4, payload.sprint5, payload.sprint6, payload.sprint7];
  var validCount = sprints.filter(function (v) { return rvlToDec2_(v) !== '' && Number(rvlToDec2_(v)) > 0; }).length;
  if (validCount < 1) {
    return 'Debe ingresar al menos un tiempo de Sprint válido (Sprint 1 a Sprint 7).';
  }
  return '';
}

function guardarResVelocidad(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var errMsg = rvlValidatePayload_(payload || {});
    if (errMsg) return { status: 'error', message: errMsg, data: null };

    var ss = SpreadsheetApp.openById(rvlGetProp_('ST_SPREADSHEET_ID'));
    var sh = rvlGetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = rvlFindHeaderRowIndex_(allVals);
    var headerRow1 = headerRowIdx + 1;
    var headers = allVals[headerRowIdx] || [];
    var colMap = rvlBuildColIndexMap_(headers);
    var colIdxNuip = rvlFindColIdx_(colMap, ['NUIP']);
    var colIdxCod = rvlFindColIdx_(colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']);

    var lastDataRow = rvlFindLastDataRow_(sh, headerRow1, colIdxNuip, colIdxCod);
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

    var nextCod = rvlNextCodigo_(sh, headerRow1, colIdxCod);
    var writes = rvlBuildEditableColumnWrites_(colMap, payload, true, nextCod);
    rvlApplyWrites_(sh, targetRow, writes);
    SpreadsheetApp.flush();

    var refreshed = getResVelocidadBootstrap();
    var savedRec = null;
    if (refreshed.status === 'ok' && refreshed.data && refreshed.data.registros) {
      savedRec = refreshed.data.registros.filter(function (x) { return x.codEvaluacion === nextCod; })[0] || null;
    }

    return {
      status: 'ok',
      message: 'Evaluación Resistencia / Velocidad ' + nextCod + ' guardada con éxito.',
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

function editarResVelocidadPorCodigo(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cod = String((payload && payload.codEvaluacion) || '').trim().toUpperCase();
    if (!cod) return { status: 'error', message: 'Debe seleccionar un Cod Evaluación válido para editar.', data: null };

    var errMsg = rvlValidatePayload_(payload || {});
    if (errMsg) return { status: 'error', message: errMsg, data: null };

    var ss = SpreadsheetApp.openById(rvlGetProp_('ST_SPREADSHEET_ID'));
    var sh = rvlGetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = rvlFindHeaderRowIndex_(allVals);
    var colMap = rvlBuildColIndexMap_(allVals[headerRowIdx] || []);
    var colIdxCod = rvlFindColIdx_(colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']);
    if (colIdxCod < 0) return { status: 'error', message: 'No se encontró la columna Codigo en ResVelocidad.', data: null };

    var targetRow = -1;
    for (var r = headerRowIdx + 1; r < allVals.length; r++) {
      if (String(allVals[r][colIdxCod] || '').trim().toUpperCase() === cod) {
        targetRow = r + 1;
        break;
      }
    }
    if (targetRow < 0) {
      return { status: 'error', message: 'No se encontró el registro ' + cod + ' en ResVelocidad.', data: null };
    }

    var writes = rvlBuildEditableColumnWrites_(colMap, payload, false, cod);
    rvlApplyWrites_(sh, targetRow, writes);
    SpreadsheetApp.flush();

    var refreshed = getResVelocidadBootstrap();
    var updatedRec = null;
    if (refreshed.status === 'ok' && refreshed.data && refreshed.data.registros) {
      updatedRec = refreshed.data.registros.filter(function (x) { return x.codEvaluacion === cod; })[0] || null;
    }

    return {
      status: 'ok',
      message: 'Evaluación Resistencia / Velocidad ' + cod + ' editada y guardada con éxito.',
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

function eliminarResVelocidadPorCodigo(codEvaluacion) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cod = String(codEvaluacion || '').trim().toUpperCase();
    if (!cod) return { status: 'error', message: 'Cod Evaluación requerido para eliminar.', data: null };

    var ss = SpreadsheetApp.openById(rvlGetProp_('ST_SPREADSHEET_ID'));
    var sh = rvlGetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = rvlFindHeaderRowIndex_(allVals);
    var colMap = rvlBuildColIndexMap_(allVals[headerRowIdx] || []);
    var colIdxCod = rvlFindColIdx_(colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']);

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

    var refreshed = getResVelocidadBootstrap();
    return {
      status: 'ok',
      message: 'Evaluación Resistencia / Velocidad ' + cod + ' eliminada correctamente.',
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
 * GENERACIÓN DE INFORME PDF EN DRIVE ("Resistencia / Velocidad") Y ENVÍO
 * ============================================================================ */

function rvlEscHtml_(str) {
  return String(str === null || str === undefined ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function rvlClasifBadgeStyle_(val) {
  var v = String(val || '').trim().toUpperCase();
  if (v === 'EXCELENTE') return 'background:rgba(22,163,74,0.28);color:#15803D;border:1.5px solid #15803D;';
  if (v === 'MUY BUENO') return 'background:rgba(2,132,199,0.28);color:#0369A1;border:1.5px solid #0369A1;';
  if (v === 'BUENO') return 'background:rgba(249,115,22,0.28);color:#C2410C;border:1.5px solid #C2410C;';
  if (v === 'ACEPTABLE') return 'background:rgba(234,179,8,0.28);color:#A16207;border:1.5px solid #A16207;';
  if (v.indexOf('DEFICIENTE') !== -1) return 'background:rgba(220,38,38,0.28);color:#DC2626;border:1.5px solid #DC2626;';
  return 'background:#E0F2FE;color:#144382;border:1px solid #BAE6FD;';
}

function rvlBuildPdfHtml_(rec, club) {
  var primary = (club && club.primary) || '#144382';
  var secondary = (club && club.secondary) || '#0D2E5C';
  var accent = (club && club.accent) || '#0284C7';
  var clubName = (club && club.name) || 'SoccerTraining — SPORTACADEMY V4.1';
  var clubMotto = (club && club.motto) || 'Informe de Evaluación de Resistencia a la Velocidad (RSA — 7 Sprints)';
  var clubEmail = (club && club.email) || '';
  var clubWa = (club && club.whatsapp) || '';
  var logoHtml = (club && club.logo)
    ? '<img src="' + rvlEscHtml_(club.logo) + '" style="width:52px;height:52px;border-radius:10px;object-fit:contain;background:#fff;padding:3px;border:2px solid rgba(255,255,255,0.4);" />'
    : '<div style="width:52px;height:52px;border-radius:10px;background:rgba(255,255,255,0.16);display:flex;align-items:center;justify-content:center;font-weight:900;font-size:17px;color:#fff;">RVL</div>';

  var fmt = function (v, suf) {
    if (v === '' || v === null || v === undefined) return '—';
    return rvlEscHtml_(String(v) + (suf || ''));
  };

  return '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>'
    + '@page { size: letter portrait; margin: 14mm; }'
    + 'body { font-family: Arial, Helvetica, sans-serif; color: #0F172A; margin: 0; padding: 0; font-size: 12px; }'
    + '.hdr { background: ' + primary + '; color: #fff; padding: 16px 20px; border-radius: 12px; display: table; width: 100%; box-sizing: border-box; margin-bottom: 14px; border-bottom: 4px solid ' + secondary + '; }'
    + '.hdr-left { display: table-cell; vertical-align: middle; width: 64px; }'
    + '.hdr-mid { display: table-cell; vertical-align: middle; }'
    + '.hdr-right { display: table-cell; vertical-align: middle; text-align: right; }'
    + '.club-title { font-size: 17px; font-weight: 800; margin: 0 0 2px 0; }'
    + '.club-sub { font-size: 11px; opacity: 0.9; margin: 0; }'
    + '.cod-pill { display: inline-block; background: rgba(255,255,255,0.18); border: 1px solid rgba(255,255,255,0.35); padding: 6px 12px; border-radius: 999px; font-weight: 800; font-size: 12px; }'
    + '.card { border: 1px solid #BAE6FD; border-radius: 10px; padding: 12px 14px; margin-bottom: 12px; background: #fff; }'
    + '.card-title { font-size: 12px; font-weight: 800; color: ' + primary + '; text-transform: uppercase; letter-spacing: 0.5px; border-bottom: 2px solid ' + accent + '; padding-bottom: 5px; margin: 0 0 10px 0; }'
    + 'table.grid { width: 100%; border-collapse: collapse; }'
    + 'table.grid th { background: ' + primary + '; color: #fff; font-size: 10px; text-transform: uppercase; text-align: center; padding: 7px 6px; }'
    + 'table.grid td { padding: 7px 8px; vertical-align: middle; }'
    + '.lbl { font-size: 10px; color: #334155; text-transform: uppercase; font-weight: 700; display: block; }'
    + '.val { font-size: 13px; color: #0F172A; font-weight: 700; margin-top: 2px; display: block; }'
    + '.kpi-row { width: 100%; border-collapse: separate; border-spacing: 8px 0; margin: 0 -8px; }'
    + '.kpi-box { background: #F0F7FF; border: 1px solid #BAE6FD; border-radius: 8px; padding: 10px; text-align: center; width: 25%; }'
    + '.kpi-num { font-size: 18px; font-weight: 900; color: ' + primary + '; margin: 4px 0; }'
    + '.badge { display: inline-block; padding: 5px 14px; border-radius: 999px; font-size: 12px; font-weight: 800; }'
    + '.footer { margin-top: 14px; padding-top: 8px; border-top: 1px solid #BAE6FD; font-size: 10px; color: #334155; text-align: center; }'
    + '</style></head><body>'
    + '<div class="hdr">'
    + '  <div class="hdr-left">' + logoHtml + '</div>'
    + '  <div class="hdr-mid"><div class="club-title">' + rvlEscHtml_(clubName) + '</div><div class="club-sub">' + rvlEscHtml_(clubMotto) + '</div></div>'
    + '  <div class="hdr-right"><span class="cod-pill">' + fmt(rec.codEvaluacion) + '</span><div style="font-size:10px;margin-top:4px;opacity:0.9;">Fecha: ' + fmt(rec.fechaEvaluacion) + '</div></div>'
    + '</div>'

    + '<div class="card">'
    + '  <div class="card-title">1. Datos Deportivos</div>'
    + '  <table class="grid">'
    + '    <tr>'
    + '      <td style="width:40%;"><span class="lbl">Deportista</span><span class="val">' + fmt(rec.deportistas) + '</span></td>'
    + '      <td style="width:30%;"><span class="lbl">Equipo / Categoría</span><span class="val">' + fmt(rec.equipo) + '</span></td>'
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
    + '  <div class="card-title">2. Tiempos por Sprint (Segundos)</div>'
    + '  <table class="grid">'
    + '    <thead><tr><th>S1</th><th>S2</th><th>S3</th><th>S4</th><th>S5</th><th>S6</th><th>S7</th></tr></thead>'
    + '    <tbody><tr style="text-align:center;font-weight:700;font-size:13px;">'
    + '      <td>' + fmt(rec.sprint1, ' s') + '</td><td>' + fmt(rec.sprint2, ' s') + '</td><td>' + fmt(rec.sprint3, ' s') + '</td>'
    + '      <td>' + fmt(rec.sprint4, ' s') + '</td><td>' + fmt(rec.sprint5, ' s') + '</td><td>' + fmt(rec.sprint6, ' s') + '</td><td>' + fmt(rec.sprint7, ' s') + '</td>'
    + '    </tr></tbody>'
    + '  </table>'
    + '</div>'

    + '<div class="card">'
    + '  <div class="card-title">3. Indicadores de Fatiga y Clasificación RSA</div>'
    + '  <table class="kpi-row">'
    + '    <tr>'
    + '      <td class="kpi-box"><span class="lbl">Tiempo Total</span><div class="kpi-num">' + fmt(rec.tiempoTotal, ' s') + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">Promedio</span><div class="kpi-num">' + fmt(rec.promedioTiempo, ' s') + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">Mejor Tiempo</span><div class="kpi-num">' + fmt(rec.mejorTiempo, ' s') + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">Peor Tiempo</span><div class="kpi-num">' + fmt(rec.peorTiempo, ' s') + '</div></td>'
    + '    </tr>'
    + '  </table>'
    + '  <table class="grid" style="margin-top:12px;">'
    + '    <tr>'
    + '      <td style="width:28%;"><span class="lbl">Clasificación RSA</span><div style="margin-top:6px;"><span class="badge" style="' + rvlClasifBadgeStyle_(rec.clasificacion) + '">' + fmt(rec.clasificacion) + '</span></div></td>'
    + '      <td style="width:22%;"><span class="lbl">Fatiga IFF % / IFB</span><span class="val">' + fmt(rec.ifFitzsimons, '%') + ' · ' + fmt(rec.ifBangsbo, ' s') + '</span></td>'
    + '      <td style="width:50%;"><span class="lbl">Interpretación</span><span class="val" style="font-size:11.5px;margin-top:4px;">' + fmt(rec.interpretacion) + '</span></td>'
    + '    </tr>'
    + '  </table>'
    + '</div>'

    + '<div class="footer">'
    + '  Documento generado automáticamente por ' + rvlEscHtml_(clubName)
    + (clubEmail ? ' · ' + rvlEscHtml_(clubEmail) : '')
    + (clubWa ? ' · WhatsApp: ' + rvlEscHtml_(clubWa) : '')
    + '</div>'
    + '</body></html>';
}

function generarInformeResVelocidadPdf(payload) {
  try {
    var rec = (payload && payload.registro) || payload || {};
    var club = (payload && payload.club) || {};
    var cod = String(rec.codEvaluacion || 'RVL').trim();
    var nombre = String(rec.deportistas || 'Deportista').trim().replace(/[\\/:*?"<>|]+/g, '');
    var fileName = cod + ' - ' + nombre + '.pdf';

    var html = rvlBuildPdfHtml_(rec, club);
    var pdfBlob = HtmlService.createHtmlOutput(html).getAs(MimeType.PDF).setName(fileName);

    var folderId = rvlGetProp_('ST_FOLDER_RESVEL_ID');
    var folder = DriveApp.getFolderById(folderId);
    var existing = folder.getFilesByName(fileName);
    while (existing.hasNext()) {
      existing.next().setTrashed(true);
    }
    var file = folder.createFile(pdfBlob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return {
      status: 'ok',
      message: 'Informe PDF de Resistencia / Velocidad generado y guardado en Drive (carpeta Resistencia / Velocidad).',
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

function enviarInformeResVelocidad(payload) {
  try {
    var rec = (payload && payload.registro) || {};
    var club = (payload && payload.club) || {};
    var canales = (payload && payload.canales) || {};
    var pdfInfo = payload && payload.pdfInfo ? payload.pdfInfo : null;

    if (!pdfInfo || !pdfInfo.fileId) {
      var gen = generarInformeResVelocidadPdf({ registro: rec, club: club });
      if (gen.status !== 'ok') return gen;
      pdfInfo = gen.data;
    }

    var file = DriveApp.getFileById(pdfInfo.fileId);
    var pdfBlob = file.getBlob();
    var clubName = (club && club.name) || 'SoccerTraining';
    var asunto = 'Informe Resistencia / Velocidad (' + (rec.codEvaluacion || '') + ') — ' + (rec.deportistas || '');

    var resumenTxt = '⚡ *INFORME RESISTENCIA / VELOCIDAD — ' + clubName + '*\n'
      + '• Deportista: ' + (rec.deportistas || '—') + '\n'
      + '• Equipo: ' + (rec.equipo || '—') + '\n'
      + '• Código: ' + (rec.codEvaluacion || '—') + ' | Fecha: ' + (rec.fechaEvaluacion || '—') + '\n'
      + '• Tiempo Total: ' + (rec.tiempoTotal || '—') + ' s | Promedio: ' + (rec.promedioTiempo || '—') + ' s\n'
      + '• Mejor: ' + (rec.mejorTiempo || '—') + ' s | Peor: ' + (rec.peorTiempo || '—') + ' s\n'
      + '• Clasificación: ' + (rec.clasificacion || '—') + '\n'
      + '📄 Descargar PDF: ' + pdfInfo.driveUrl;

    var enviados = [];
    var waLinks = [];

    if (canales.emailAlumno && rec.correoDeportista) {
      MailApp.sendEmail({
        to: rec.correoDeportista,
        subject: asunto,
        body: 'Hola ' + (rec.deportistas || '') + ',\n\nAdjuntamos tu informe de Resistencia / Velocidad (' + (rec.codEvaluacion || '') + ').\n\nEnlace en Drive: ' + pdfInfo.driveUrl + '\n\nAtentamente,\n' + clubName,
        attachments: [pdfBlob]
      });
      enviados.push('Correo Alumno (' + rec.correoDeportista + ')');
    }

    if (canales.emailAcudiente && rec.correoAcudiente) {
      MailApp.sendEmail({
        to: rec.correoAcudiente,
        subject: asunto,
        body: 'Cordial saludo ' + (rec.acudiente || 'Acudiente') + ',\n\nAdjuntamos el informe de Resistencia / Velocidad de ' + (rec.deportistas || '') + ' (' + (rec.codEvaluacion || '') + ').\n\nEnlace en Drive: ' + pdfInfo.driveUrl + '\n\nAtentamente,\n' + clubName,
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
