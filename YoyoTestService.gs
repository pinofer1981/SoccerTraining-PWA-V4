/**
 * ============================================================================
 * SOCCERTRAINING PWA — FASE 2 (EVALUACIÓN 06/09): RESISTENCIA (YOYO TEST R1)
 * Archivo: YoyoTestService.gs
 * Hoja destino: 🟢SoccerTraining → "Yoyo TestR1" (Tabla yoyotestdatos, gid=1793644566)
 * Carpeta Drive PDFs: "Yoyo Test R1" (ID resguardado en PropertiesService)
 * Respuestas normalizadas: { status: 'ok' | 'error', message: string, data: any }
 * ============================================================================
 */

const YYT_DEFAULT_PROPS = {
  ST_SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  ST_SHEET_YOYO: 'Yoyo TestR1',
  ST_SHEET_DEPORTISTAS: 'Deportistas',
  ST_SHEET_PESOS: 'Control Peso',
  ST_SHEET_CONFIG: 'Configuracion',
  ST_FOLDER_YOYO_ID: '1xX-X_X-TY8uwunoAXIShRWEICtEtG6G4',
  ST_YYT_PREFIX: 'YYT'
};

/**
 * Ejecuta esta función UNA SOLA VEZ desde el editor de Google Apps Script (▶ Ejecutar)
 * para registrar los IDs de hoja y carpeta Drive "Yoyo Test R1" en PropertiesService.
 */
function configurarPropiedadesYoyoTest() {
  try {
    var props = PropertiesService.getScriptProperties();
    var current = props.getProperties();
    var toSet = {};
    Object.keys(YYT_DEFAULT_PROPS).forEach(function (k) {
      if (!current[k]) toSet[k] = YYT_DEFAULT_PROPS[k];
    });
    if (Object.keys(toSet).length) {
      props.setProperties(toSet, false);
    }
    var ss = SpreadsheetApp.openById(yytGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(yytGetProp_('ST_SHEET_YOYO'));
    var folder = DriveApp.getFolderById(yytGetProp_('ST_FOLDER_YOYO_ID'));
    return {
      status: 'ok',
      message: 'Propiedades de Yoyo Test R1 configuradas correctamente.',
      data: {
        spreadsheet: ss.getName(),
        sheetYoyo: sh ? sh.getName() : 'No encontrada',
        folderYoyo: folder.getName(),
        prefix: yytGetProp_('ST_YYT_PREFIX')
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

function yytGetProp_(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val || YYT_DEFAULT_PROPS[key] || '';
}

function yytNormHeader_(h) {
  return String(h || '')
    .replace(/\r?\n/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function yytNormNuip_(val) {
  var d = String(val === null || val === undefined ? '' : val).replace(/\D/g, '');
  if (!d) return '';
  return d.length < 10 ? d.padStart(10, '0') : d.slice(0, 10);
}

function yytToInt_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n);
}

function yytToDec1_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n * 10) / 10;
}

function yytToDec2_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n * 100) / 100;
}

function yytParseDate_(isoStr) {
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

function yytFormatISO_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  return s;
}

function yytFormatTiempo_(val, displayVal) {
  if (displayVal && String(displayVal).trim()) return String(displayVal).trim();
  if (!val && val !== 0) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'mm:ss.S');
  }
  return String(val).trim();
}

function yytFormatPct_(val, displayVal) {
  if (displayVal && String(displayVal).trim()) return String(displayVal).trim();
  if (val === '' || val === null || val === undefined) return '';
  var n = Number(String(val).replace(',', '.'));
  if (isNaN(n)) return String(val);
  return (n <= 1.5 ? Math.round(n * 100) : Math.round(n)) + '%';
}

function yytExtractDriveId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  return m ? m[1] : '';
}

function yytBuildColIndexMap_(headers) {
  var map = {};
  (headers || []).forEach(function (h, idx) {
    var k = yytNormHeader_(h);
    if (k && map[k] === undefined) map[k] = idx;
  });
  return map;
}

/**
 * Detecta dinámicamente la fila real de encabezados en "Yoyo TestR1" (Fila 2).
 */
function yytFindHeaderRowIndex_(values) {
  var maxScan = Math.min(values.length, 10);
  for (var r = 0; r < maxScan; r++) {
    var row = values[r] || [];
    var norm = row.map(yytNormHeader_);
    var hasNuip = norm.indexOf('nuip') !== -1;
    var hasCod = norm.indexOf('codigo') !== -1 || norm.indexOf('código') !== -1 || norm.indexOf('cod evaluación') !== -1;
    var hasDist = norm.indexOf('distancia (m)') !== -1;
    if (hasNuip && (hasCod || hasDist)) return r;
  }
  return 1;
}

function yytGetCell_(row, colMap, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var idx = colMap[yytNormHeader_(aliases[i])];
    if (idx !== undefined && idx < row.length) {
      return row[idx];
    }
  }
  return '';
}

function yytFindColIdx_(colMap, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var idx = colMap[yytNormHeader_(aliases[i])];
    if (idx !== undefined) return idx;
  }
  return -1;
}

function yytGetSheet_(ss) {
  var name = yytGetProp_('ST_SHEET_YOYO');
  var sh = ss.getSheetByName(name) || ss.getSheetByName('Yoyo TestR1') || ss.getSheetByName('yoyotestdatos');
  if (!sh) throw new Error('No se encontró la hoja "' + name + '" en 🟢SoccerTraining.');
  return sh;
}

function yytFindLastDataRow_(sh, headerRow1, colIdxNuip, colIdxCod) {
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

function yytNextCodigo_(sh, headerRow1, colIdxCod) {
  var prefix = yytGetProp_('ST_YYT_PREFIX') || 'YYT';
  var lastRow = sh.getLastRow();
  var maxNum = 0;
  if (lastRow > headerRow1 && colIdxCod >= 0) {
    var vals = sh.getRange(headerRow1 + 1, colIdxCod + 1, lastRow - headerRow1, 1).getValues();
    vals.forEach(function (r) {
      var s = String(r[0] || '').trim().toUpperCase();
      var m = s.match(/^YYT\s*0*(\d+)$/);
      if (m) {
        var n = parseInt(m[1], 10);
        if (!isNaN(n) && n > maxNum) maxNum = n;
      }
    });
  }
  return prefix + String(maxNum + 1).padStart(4, '0');
}

function yytReadLatestPesosByNuip_(ss) {
  var map = {};
  var sh = ss.getSheetByName(yytGetProp_('ST_SHEET_PESOS')) || ss.getSheetByName('Control Peso');
  if (!sh || sh.getLastRow() < 2) return map;
  var vals = sh.getDataRange().getValues();
  var hMap = yytBuildColIndexMap_(vals[0] || []);
  for (var r = 1; r < vals.length; r++) {
    var row = vals[r];
    var nuip = yytNormNuip_(yytGetCell_(row, hMap, ['NUIP']));
    if (!nuip) continue;
    var fecha = yytFormatISO_(yytGetCell_(row, hMap, ['Fecha de Evaluación', 'Fecha Evaluación']));
    var peso = yytToDec2_(yytGetCell_(row, hMap, ['Peso (kg)', 'Peso (Kg)']));
    var talla = yytToInt_(yytGetCell_(row, hMap, ['Talla (Cm)', 'Talla(Cm)']));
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
 * Lee los niveles de referencia del Yoyo Test R1 desde la hoja Configuracion (Refyoyotest)
 * para poblar la lista desplegable / autocompletado de "Etapa (test)".
 */
function yytReadEtapasRef_(ss) {
  var list = [];
  try {
    var shCfg = ss.getSheetByName(yytGetProp_('ST_SHEET_CONFIG')) || ss.getSheetByName('Configuracion');
    if (!shCfg) return list;
    var vals = shCfg.getRange('AN2:AQ92').getDisplayValues();
    for (var i = 0; i < vals.length; i++) {
      var nivel = String(vals[i][0] || '').trim();
      if (!nivel) continue;
      list.push({
        nivel: nivel.replace(',', '.'),
        distancia: String(vals[i][1] || '').trim(),
        tiempo: String(vals[i][2] || '').trim(),
        velocidad: String(vals[i][3] || '').trim()
      });
    }
  } catch (e) {}
  return list;
}

/**
 * Lee exactamente la lista desplegable configurada en la columna "Distancia (m)"
 * de la tabla yoyotestdatos (hoja Yoyo TestR1), en formato numérico entero (0 decimales).
 */
function yytReadDistanciaDropdown_(shYyt, headerRow1, colIdxDist, etapasRef) {
  var seen = {};
  var result = [];
  function pushNum(raw) {
    var n = yytToInt_(raw);
    if (n === '' || n < 0) return;
    var s = String(n);
    if (!seen[s]) {
      seen[s] = true;
      result.push(s);
    }
  }

  try {
    if (shYyt && colIdxDist >= 0 && shYyt.getLastRow() > headerRow1) {
      var dv = shYyt.getRange(headerRow1 + 1, colIdxDist + 1).getDataValidation();
      if (dv) {
        var cType = dv.getCriteriaType();
        var cVals = dv.getCriteriaValues();
        if (cType === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE && cVals && cVals[0]) {
          var rngVals = cVals[0].getValues();
          for (var r = 0; r < rngVals.length; r++) {
            for (var c = 0; c < rngVals[r].length; c++) {
              pushNum(rngVals[r][c]);
            }
          }
        } else if (cType === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST && cVals && Array.isArray(cVals[0])) {
          cVals[0].forEach(pushNum);
        }
      }
    }
  } catch (e) {}

  if (!result.length && etapasRef && etapasRef.length) {
    etapasRef.forEach(function (it) { pushNum(it.distancia); });
  }
  result.sort(function (a, b) { return Number(a) - Number(b); });
  return result;
}

function yytMapRowToRecord_(row, dispRow, colMap, rowNumber, depByNuip) {
  var nuip = yytNormNuip_(yytGetCell_(row, colMap, ['NUIP']));
  var cod = String(yytGetCell_(row, colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']) || '').trim();
  if (!nuip && !cod) return null;

  var dep = depByNuip[nuip] || {};
  var idxTiempo = yytFindColIdx_(colMap, ['Tiempo (Min)', 'Tiempo']);
  var idxVo2Ref = yytFindColIdx_(colMap, ['VO2 -Sexo / edad (Ref)', 'VO2 -Sexo/edad (Ref)']);

  return {
    rowNumber: rowNumber,
    codEvaluacion: cod,
    nuip: nuip,
    deportistas: String(yytGetCell_(row, colMap, ['Deportistas', 'Deportista']) || dep.deportistas || '').trim(),
    equipo: String(yytGetCell_(row, colMap, ['Categoria', 'Categoría', 'Equipo']) || dep.equipo || '').trim(),
    posicionPrincipal: String(yytGetCell_(row, colMap, ['Posición Principal', 'Posicion Principal']) || dep.posicionPrincipal || '').trim(),
    fechaNacimiento: yytFormatISO_(yytGetCell_(row, colMap, ['Fecha de Nacimiento', 'Fecha Nacimiento']) || dep.fechaNacimiento || ''),
    edad: yytToDec2_(yytGetCell_(row, colMap, ['Edad (Años)', 'Edad', 'Edad Decimal']) || dep.edadDecimal || ''),
    pesoKg: yytToDec2_(yytGetCell_(row, colMap, ['Peso (kg)', 'Peso (Kg)']) || dep.pesoKg || ''),
    tallaCm: yytToInt_(yytGetCell_(row, colMap, ['Talla (Cm)', 'Talla(Cm)']) || dep.tallaCm || ''),
    sexo: String(yytGetCell_(row, colMap, ['Sexo']) || dep.sexo || '').trim(),
    fotoUrl: dep.fotoUrl || '',
    correoDeportista: dep.correoDeportista || '',
    whatsappDeportista: dep.whatsappDeportista || '',
    acudiente: dep.acudiente || '',
    correoAcudiente: dep.correoAcudiente || '',
    whatsappAcudiente: dep.whatsappAcudiente || '',
    fechaEvaluacion: yytFormatISO_(yytGetCell_(row, colMap, ['Fecha de Evaluación', 'Fecha Evaluación', 'Fecha Evaluacion'])),
    etapaTest: String(yytGetCell_(row, colMap, ['Etapa (test)', 'Etapa']) || '').replace(',', '.').trim(),
    distanciaM: yytToInt_(yytGetCell_(row, colMap, ['Distancia (m)', 'Distancia'])),
    tiempoMin: yytFormatTiempo_(
      idxTiempo >= 0 ? row[idxTiempo] : '',
      idxTiempo >= 0 && dispRow ? dispRow[idxTiempo] : ''
    ),
    vo2Ref: yytFormatPct_(
      idxVo2Ref >= 0 ? row[idxVo2Ref] : '',
      idxVo2Ref >= 0 && dispRow ? dispRow[idxVo2Ref] : ''
    ),
    vo2Max: yytToInt_(yytGetCell_(row, colMap, ['VO2max(ml/kg/min)2', 'VO2max (ml/kg/min)2', 'VO2max'])),
    clasificacion: String(yytGetCell_(row, colMap, ['Clasificación', 'Clasificacion']) || '').trim()
  };
}

/**
 * Carga inicial del módulo Yoyo Test R1.
 */
function getYoyoTestBootstrap() {
  try {
    var ss = SpreadsheetApp.openById(yytGetProp_('ST_SPREADSHEET_ID'));
    var shDep = ss.getSheetByName(yytGetProp_('ST_SHEET_DEPORTISTAS'));
    var shYyt = yytGetSheet_(ss);
    var latestPesos = yytReadLatestPesosByNuip_(ss);
    var etapasRef = yytReadEtapasRef_(ss);

    var deportistas = [];
    var depByNuip = {};
    var equiposSet = {};

    if (shDep && shDep.getLastRow() >= 2) {
      var depVals = shDep.getDataRange().getValues();
      var depMap = yytBuildColIndexMap_(depVals[0] || []);
      for (var r = 1; r < depVals.length; r++) {
        var row = depVals[r];
        var nuip = yytNormNuip_(yytGetCell_(row, depMap, ['NUIP']));
        var nombre = String(yytGetCell_(row, depMap, ['Deportistas', 'Deportista']) || '').trim();
        var equipo = String(yytGetCell_(row, depMap, ['Equipo']) || '').trim();
        if (!nuip && !nombre) continue;
        if (equipo) equiposSet[equipo] = true;

        var linkFoto = String(yytGetCell_(row, depMap, ['Link de foto', 'Link Foto', 'Foto']) || '').trim();
        var fid = yytExtractDriveId_(linkFoto);
        var fotoUrl = fid ? ('https://drive.google.com/thumbnail?id=' + fid + '&sz=w400') : linkFoto;
        var bio = latestPesos[nuip] || {};

        var item = {
          nuip: nuip,
          deportistas: nombre,
          equipo: equipo,
          posicionPrincipal: String(yytGetCell_(row, depMap, ['Posición Principal', 'Posicion Principal']) || '').trim(),
          fechaNacimiento: yytFormatISO_(yytGetCell_(row, depMap, ['Fecha Nacimiento', 'Fecha de Nacimiento'])),
          edadDecimal: yytToDec2_(yytGetCell_(row, depMap, ['Edad Decimal', 'Edad'])),
          pesoKg: bio.pesoKg !== undefined ? bio.pesoKg : '',
          tallaCm: bio.tallaCm !== undefined ? bio.tallaCm : '',
          sexo: String(yytGetCell_(row, depMap, ['Sexo']) || '').trim(),
          fotoUrl: fotoUrl,
          correoDeportista: String(yytGetCell_(row, depMap, ['Correo Electronico Deportista', 'Correo Electrónico Deportista']) || '').trim(),
          whatsappDeportista: String(yytGetCell_(row, depMap, ['Whatsaap Deportista', 'Whatsapp Deportista', 'WhatsApp Deportista']) || '').replace(/\D/g, ''),
          acudiente: String(yytGetCell_(row, depMap, ['Acudiente']) || '').trim(),
          correoAcudiente: String(yytGetCell_(row, depMap, ['Correo Electronico', 'Correo Electrónico', 'Correo Acudiente']) || '').trim(),
          whatsappAcudiente: String(yytGetCell_(row, depMap, ['Whatsaap Acudiente', 'Whatsapp Acudiente', 'WhatsApp Acudiente']) || '').replace(/\D/g, '')
        };
        deportistas.push(item);
        if (nuip) depByNuip[nuip] = item;
      }
    }

    var registros = [];
    var distanciasList = [];
    var nextCodigo = (yytGetProp_('ST_YYT_PREFIX') || 'YYT') + '0001';
    if (shYyt && shYyt.getLastRow() >= 2) {
      var rng = shYyt.getDataRange();
      var yVals = rng.getValues();
      var yDisp = rng.getDisplayValues();
      var headerRowIdx = yytFindHeaderRowIndex_(yVals);
      var colMap = yytBuildColIndexMap_(yVals[headerRowIdx] || []);
      var colIdxCod = yytFindColIdx_(colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']);
      var colIdxDist = yytFindColIdx_(colMap, ['Distancia (m)', 'Distancia']);

      distanciasList = yytReadDistanciaDropdown_(shYyt, headerRowIdx + 1, colIdxDist, etapasRef);

      for (var i = headerRowIdx + 1; i < yVals.length; i++) {
        var rec = yytMapRowToRecord_(yVals[i], yDisp[i], colMap, i + 1, depByNuip);
        if (rec) {
          if (rec.equipo) equiposSet[rec.equipo] = true;
          registros.push(rec);
        }
      }
      nextCodigo = yytNextCodigo_(shYyt, headerRowIdx + 1, colIdxCod);
    }

    var props = PropertiesService.getScriptProperties();
    var wabaConfigured = !!(props.getProperty('ST_WABA_PHONE_ID') && props.getProperty('ST_WABA_TOKEN'));

    return {
      status: 'ok',
      message: 'Datos de Yoyo Test R1 cargados.',
      data: {
        nextCodigo: nextCodigo,
        equipos: Object.keys(equiposSet).sort(),
        deportistas: deportistas,
        registros: registros,
        etapasRef: etapasRef,
        distanciasList: distanciasList,
        wabaConfigured: wabaConfigured
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

/**
 * Construye únicamente las columnas editables de "Yoyo TestR1" (tabla yoyotestdatos).
 * Respeta absolutamente todas las columnas con fórmula.
 */
function yytBuildEditableColumnWrites_(colMap, payload, isNew, nextCod, sh, targetRow, depInfo) {
  var writes = [];
  function pushCol(aliases, value, respectFormula) {
    var idx = yytFindColIdx_(colMap, aliases);
    if (idx < 0) return;
    if (respectFormula && sh && targetRow) {
      var existingFormula = String(sh.getRange(targetRow, idx + 1).getFormula() || '').trim();
      if (existingFormula) return;
    }
    writes.push({ col1: idx + 1, value: value });
  }

  pushCol(['NUIP'], yytNormNuip_(payload.nuip), false);

  // Si Deportistas o Categoria no tienen fórmula en la fila, se sincronizan desde la tabla Deportistas
  // para que las fórmulas XLOOKUP(B3;...) de Posición/Nacimiento/Sexo funcionen automáticamente.
  if (depInfo && depInfo.deportistas) {
    pushCol(['Deportistas', 'Deportista'], depInfo.deportistas, true);
  }
  if (depInfo && depInfo.equipo) {
    pushCol(['Categoria', 'Categoría', 'Equipo'], depInfo.equipo, true);
  }

  if (isNew) {
    pushCol(['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion'], nextCod, false);
  }
  pushCol(['Fecha de Evaluación', 'Fecha Evaluación', 'Fecha Evaluacion'], yytParseDate_(payload.fechaEvaluacion), false);
  if (payload.etapaTest !== undefined && payload.etapaTest !== '') {
    var etapaNum = Number(String(payload.etapaTest).replace(',', '.'));
    pushCol(['Etapa (test)', 'Etapa'], isNaN(etapaNum) ? String(payload.etapaTest) : etapaNum, false);
  }
  return writes;
}

function yytApplyWrites_(sh, rowNumber, writes) {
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

function yytLookupDepByNuip_(ss, nuip) {
  var shDep = ss.getSheetByName(yytGetProp_('ST_SHEET_DEPORTISTAS'));
  if (!shDep || shDep.getLastRow() < 2) return null;
  var vals = shDep.getDataRange().getValues();
  var map = yytBuildColIndexMap_(vals[0] || []);
  for (var r = 1; r < vals.length; r++) {
    if (yytNormNuip_(yytGetCell_(vals[r], map, ['NUIP'])) === nuip) {
      return {
        deportistas: String(yytGetCell_(vals[r], map, ['Deportistas', 'Deportista']) || '').trim(),
        equipo: String(yytGetCell_(vals[r], map, ['Equipo']) || '').trim()
      };
    }
  }
  return null;
}

function yytValidatePayload_(payload) {
  if (!yytNormNuip_(payload.nuip)) return 'El campo NUIP es obligatorio.';
  if (!payload.fechaEvaluacion) return 'El campo Fecha Evaluación es obligatorio.';
  if (payload.etapaTest === undefined || String(payload.etapaTest).trim() === '') {
    return 'El campo Etapa (test) es obligatorio para calcular Distancia, Tiempo, VO2max y Clasificación.';
  }
  return '';
}

function guardarYoyoTest(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var errMsg = yytValidatePayload_(payload || {});
    if (errMsg) return { status: 'error', message: errMsg, data: null };

    var ss = SpreadsheetApp.openById(yytGetProp_('ST_SPREADSHEET_ID'));
    var sh = yytGetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = yytFindHeaderRowIndex_(allVals);
    var headerRow1 = headerRowIdx + 1;
    var headers = allVals[headerRowIdx] || [];
    var colMap = yytBuildColIndexMap_(headers);
    var colIdxNuip = yytFindColIdx_(colMap, ['NUIP']);
    var colIdxCod = yytFindColIdx_(colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']);

    var lastDataRow = yytFindLastDataRow_(sh, headerRow1, colIdxNuip, colIdxCod);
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

    var nextCod = yytNextCodigo_(sh, headerRow1, colIdxCod);
    var depInfo = yytLookupDepByNuip_(ss, yytNormNuip_(payload.nuip));
    var writes = yytBuildEditableColumnWrites_(colMap, payload, true, nextCod, sh, targetRow, depInfo);
    yytApplyWrites_(sh, targetRow, writes);
    SpreadsheetApp.flush();

    var refreshed = getYoyoTestBootstrap();
    var savedRec = null;
    if (refreshed.status === 'ok' && refreshed.data && refreshed.data.registros) {
      savedRec = refreshed.data.registros.filter(function (x) { return x.codEvaluacion === nextCod; })[0] || null;
    }

    return {
      status: 'ok',
      message: 'Evaluación Yoyo Test R1 ' + nextCod + ' guardada con éxito.',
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

function editarYoyoTestPorCodigo(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cod = String((payload && payload.codEvaluacion) || '').trim().toUpperCase();
    if (!cod) return { status: 'error', message: 'Debe seleccionar un Cod Evaluación válido para editar.', data: null };

    var errMsg = yytValidatePayload_(payload || {});
    if (errMsg) return { status: 'error', message: errMsg, data: null };

    var ss = SpreadsheetApp.openById(yytGetProp_('ST_SPREADSHEET_ID'));
    var sh = yytGetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = yytFindHeaderRowIndex_(allVals);
    var colMap = yytBuildColIndexMap_(allVals[headerRowIdx] || []);
    var colIdxCod = yytFindColIdx_(colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']);
    if (colIdxCod < 0) return { status: 'error', message: 'No se encontró la columna Codigo en Yoyo TestR1.', data: null };

    var targetRow = -1;
    for (var r = headerRowIdx + 1; r < allVals.length; r++) {
      if (String(allVals[r][colIdxCod] || '').trim().toUpperCase() === cod) {
        targetRow = r + 1;
        break;
      }
    }
    if (targetRow < 0) {
      return { status: 'error', message: 'No se encontró el registro ' + cod + ' en Yoyo TestR1.', data: null };
    }

    var depInfo = yytLookupDepByNuip_(ss, yytNormNuip_(payload.nuip));
    var writes = yytBuildEditableColumnWrites_(colMap, payload, false, cod, sh, targetRow, depInfo);
    yytApplyWrites_(sh, targetRow, writes);
    SpreadsheetApp.flush();

    var refreshed = getYoyoTestBootstrap();
    var updatedRec = null;
    if (refreshed.status === 'ok' && refreshed.data && refreshed.data.registros) {
      updatedRec = refreshed.data.registros.filter(function (x) { return x.codEvaluacion === cod; })[0] || null;
    }

    return {
      status: 'ok',
      message: 'Evaluación Yoyo Test R1 ' + cod + ' editada y guardada con éxito.',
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

function eliminarYoyoTestPorCodigo(codEvaluacion) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cod = String(codEvaluacion || '').trim().toUpperCase();
    if (!cod) return { status: 'error', message: 'Cod Evaluación requerido para eliminar.', data: null };

    var ss = SpreadsheetApp.openById(yytGetProp_('ST_SPREADSHEET_ID'));
    var sh = yytGetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = yytFindHeaderRowIndex_(allVals);
    var colMap = yytBuildColIndexMap_(allVals[headerRowIdx] || []);
    var colIdxCod = yytFindColIdx_(colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']);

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

    var refreshed = getYoyoTestBootstrap();
    return {
      status: 'ok',
      message: 'Evaluación Yoyo Test R1 ' + cod + ' eliminada correctamente.',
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
 * GENERACIÓN DE INFORME PDF EN DRIVE ("Yoyo Test R1") Y ENVÍO CORREO / WA
 * ============================================================================ */

function yytEscHtml_(str) {
  return String(str === null || str === undefined ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function yytBadgeStyle_(clasif) {
  var v = String(clasif || '').trim().toUpperCase();
  if (v === 'EXCELENTE') return 'background:#B7E1CD;color:#38761D;border:1px solid #38761D;';
  if (v === 'MUY BUENO') return 'background:#FFE599;color:#7F6000;border:1px solid #7F6000;';
  if (v === 'BUENO') return 'background:#D9D2E9;color:#674EA7;border:1px solid #674EA7;';
  if (v === 'REGULAR') return 'background:#CFE2F3;color:#1155CC;border:1px solid #1155CC;';
  if (v.indexOf('MALO') !== -1) return 'background:#FCE5CD;color:#E69138;border:1px solid #E69138;';
  if (v.indexOf('PESIMO') !== -1 || v.indexOf('PÉSIMO') !== -1) return 'background:#F4CCCC;color:#FF0000;border:1px solid #FF0000;';
  return 'background:#EFF6FF;color:#0B2249;border:1px solid #DBE4F0;';
}

function yytBuildPdfHtml_(rec, club) {
  var primary = (club && club.primary) || '#0B2249';
  var secondary = (club && club.secondary) || '#153E7E';
  var accent = (club && club.accent) || '#0284C7';
  var clubName = (club && club.name) || 'SoccerTraining — SPORTACADEMY V4.1';
  var clubMotto = (club && club.motto) || 'Informe de Evaluación de Resistencia (Yoyo Test R1)';
  var clubEmail = (club && club.email) || '';
  var clubWa = (club && club.whatsapp) || '';
  var logoHtml = (club && club.logo)
    ? '<img src="' + yytEscHtml_(club.logo) + '" style="width:52px;height:52px;border-radius:10px;object-fit:cover;border:2px solid rgba(255,255,255,0.4);" />'
    : '<div style="width:52px;height:52px;border-radius:10px;background:rgba(255,255,255,0.16);display:flex;align-items:center;justify-content:center;font-weight:900;font-size:17px;color:#fff;">YYT</div>';

  var fmt = function (v, suf) {
    if (v === '' || v === null || v === undefined) return '—';
    return yytEscHtml_(String(v) + (suf || ''));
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
    + '.kpi-box { background: #F4F7FC; border: 1px solid #DBE4F0; border-radius: 8px; padding: 10px; text-align: center; width: 25%; }'
    + '.kpi-num { font-size: 19px; font-weight: 900; color: ' + primary + '; margin: 4px 0; }'
    + '.badge { display: inline-block; padding: 6px 14px; border-radius: 999px; font-size: 12px; font-weight: 800; }'
    + '.footer { margin-top: 14px; padding-top: 8px; border-top: 1px solid #DBE4F0; font-size: 10px; color: #475569; text-align: center; }'
    + '</style></head><body>'
    + '<div class="hdr">'
    + '  <div class="hdr-left">' + logoHtml + '</div>'
    + '  <div class="hdr-mid"><div class="club-title">' + yytEscHtml_(clubName) + '</div><div class="club-sub">' + yytEscHtml_(clubMotto) + '</div></div>'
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
    + '  <div class="card-title">2. Resultados Yoyo Test Intermitente R1</div>'
    + '  <table class="kpi-row">'
    + '    <tr>'
    + '      <td class="kpi-box"><span class="lbl">Etapa (Test)</span><div class="kpi-num">' + fmt(rec.etapaTest) + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">Distancia</span><div class="kpi-num">' + fmt(rec.distanciaM, ' m') + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">Tiempo</span><div class="kpi-num">' + fmt(rec.tiempoMin) + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">VO2max</span><div class="kpi-num">' + fmt(rec.vo2Max) + '</div><div style="font-size:9px;color:#475569;">ml/kg/min</div></td>'
    + '    </tr>'
    + '  </table>'
    + '  <table class="grid" style="margin-top:12px;">'
    + '    <tr>'
    + '      <td style="width:50%;"><span class="lbl">VO2 - Sexo / Edad (Ref)</span><span class="val">' + fmt(rec.vo2Ref) + '</span></td>'
    + '      <td style="width:50%;"><span class="lbl">Clasificación Aeróbica</span><div style="margin-top:6px;"><span class="badge" style="' + yytBadgeStyle_(rec.clasificacion) + '">' + fmt(rec.clasificacion) + '</span></div></td>'
    + '    </tr>'
    + '  </table>'
    + '</div>'

    + '<div class="footer">'
    + '  Documento generado automáticamente por ' + yytEscHtml_(clubName)
    + (clubEmail ? ' · ' + yytEscHtml_(clubEmail) : '')
    + (clubWa ? ' · WhatsApp: ' + yytEscHtml_(clubWa) : '')
    + '</div>'
    + '</body></html>';
}

function generarInformeYoyoPdf(payload) {
  try {
    var rec = (payload && payload.registro) || payload || {};
    var club = (payload && payload.club) || {};
    var cod = String(rec.codEvaluacion || 'YYT').trim();
    var nombre = String(rec.deportistas || 'Deportista').trim().replace(/[\\/:*?"<>|]+/g, '');
    var fileName = cod + ' - ' + nombre + '.pdf';

    var html = yytBuildPdfHtml_(rec, club);
    var pdfBlob = HtmlService.createHtmlOutput(html).getAs(MimeType.PDF).setName(fileName);

    var folderId = yytGetProp_('ST_FOLDER_YOYO_ID');
    var folder = DriveApp.getFolderById(folderId);
    var existing = folder.getFilesByName(fileName);
    while (existing.hasNext()) {
      existing.next().setTrashed(true);
    }
    var file = folder.createFile(pdfBlob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return {
      status: 'ok',
      message: 'Informe PDF de Yoyo Test R1 generado y guardado en Drive (carpeta Yoyo Test R1).',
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

function enviarInformeYoyo(payload) {
  try {
    var rec = (payload && payload.registro) || {};
    var club = (payload && payload.club) || {};
    var canales = (payload && payload.canales) || {};
    var pdfInfo = payload && payload.pdfInfo ? payload.pdfInfo : null;

    if (!pdfInfo || !pdfInfo.fileId) {
      var gen = generarInformeYoyoPdf({ registro: rec, club: club });
      if (gen.status !== 'ok') return gen;
      pdfInfo = gen.data;
    }

    var file = DriveApp.getFileById(pdfInfo.fileId);
    var pdfBlob = file.getBlob();
    var clubName = (club && club.name) || 'SoccerTraining';
    var asunto = 'Informe Resistencia Yoyo Test R1 (' + (rec.codEvaluacion || '') + ') — ' + (rec.deportistas || '');

    var resumenTxt = '🏃 *INFORME YOYO TEST R1 — ' + clubName + '*\n'
      + '• Deportista: ' + (rec.deportistas || '—') + '\n'
      + '• Equipo: ' + (rec.equipo || '—') + '\n'
      + '• Código: ' + (rec.codEvaluacion || '—') + ' | Fecha: ' + (rec.fechaEvaluacion || '—') + '\n'
      + '• Etapa: ' + (rec.etapaTest || '—') + ' | Distancia: ' + (rec.distanciaM || '—') + ' m | Tiempo: ' + (rec.tiempoMin || '—') + '\n'
      + '• VO2 Ref: ' + (rec.vo2Ref || '—') + ' | VO2max: ' + (rec.vo2Max || '—') + ' ml/kg/min\n'
      + '• Clasificación: ' + (rec.clasificacion || '—') + '\n'
      + '📄 Descargar PDF: ' + pdfInfo.driveUrl;

    var enviados = [];
    var waLinks = [];

    if (canales.emailAlumno && rec.correoDeportista) {
      MailApp.sendEmail({
        to: rec.correoDeportista,
        subject: asunto,
        body: 'Hola ' + (rec.deportistas || '') + ',\n\nAdjuntamos tu informe de Resistencia Yoyo Test R1 (' + (rec.codEvaluacion || '') + ').\n\nEnlace en Drive: ' + pdfInfo.driveUrl + '\n\nAtentamente,\n' + clubName,
        attachments: [pdfBlob]
      });
      enviados.push('Correo Alumno (' + rec.correoDeportista + ')');
    }

    if (canales.emailAcudiente && rec.correoAcudiente) {
      MailApp.sendEmail({
        to: rec.correoAcudiente,
        subject: asunto,
        body: 'Cordial saludo ' + (rec.acudiente || 'Acudiente') + ',\n\nAdjuntamos el informe de Resistencia Yoyo Test R1 de ' + (rec.deportistas || '') + ' (' + (rec.codEvaluacion || '') + ').\n\nEnlace en Drive: ' + pdfInfo.driveUrl + '\n\nAtentamente,\n' + clubName,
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
