/**
 * ============================================================================
 * SOCCERTRAINING PWA — FASE 2 (EVALUACIÓN 07/09): VELOCIDAD 30 MT
 * Archivo: Velocidad30Service.gs
 * Hoja destino: 🟢SoccerTraining → "Vel 30M" (Tabla Vel30M, gid=2084531005)
 * Carpeta Drive PDFs: "Velocidad 30m" (ID resguardado en PropertiesService)
 * Respuestas normalizadas: { status: 'ok' | 'error', message: string, data: any }
 * ============================================================================
 */

const VEL30_DEFAULT_PROPS = {
  ST_SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  ST_SHEET_VEL30: 'Vel 30M',
  ST_SHEET_DEPORTISTAS: 'Deportistas',
  ST_SHEET_PESOS: 'Control Peso',
  ST_FOLDER_VEL30_ID: '1A_HCAriLzcvnYbhZ9cSueSVDsnCH7Hwz',
  ST_VEL30_PREFIX: 'VEL'
};

/**
 * Ejecuta esta función UNA SOLA VEZ desde el editor de Google Apps Script (▶ Ejecutar)
 * para registrar los IDs de hoja y carpeta Drive "Velocidad 30m" en PropertiesService.
 */
function configurarPropiedadesVelocidad30() {
  try {
    var props = PropertiesService.getScriptProperties();
    var current = props.getProperties();
    var toSet = {};
    Object.keys(VEL30_DEFAULT_PROPS).forEach(function (k) {
      if (!current[k]) toSet[k] = VEL30_DEFAULT_PROPS[k];
    });
    if (Object.keys(toSet).length) {
      props.setProperties(toSet, false);
    }
    var ss = SpreadsheetApp.openById(velGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(velGetProp_('ST_SHEET_VEL30'));
    var folder = DriveApp.getFolderById(velGetProp_('ST_FOLDER_VEL30_ID'));
    return {
      status: 'ok',
      message: 'Propiedades de Velocidad 30 Mt configuradas correctamente.',
      data: {
        spreadsheet: ss.getName(),
        sheetVel30: sh ? sh.getName() : 'No encontrada',
        folderVel30: folder.getName(),
        prefix: velGetProp_('ST_VEL30_PREFIX')
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

function velGetProp_(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val || VEL30_DEFAULT_PROPS[key] || '';
}

function velNormHeader_(h) {
  return String(h || '')
    .replace(/\r?\n/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function velNormNuip_(val) {
  var d = String(val === null || val === undefined ? '' : val).replace(/\D/g, '');
  if (!d) return '';
  return d.length < 10 ? d.padStart(10, '0') : d.slice(0, 10);
}

function velToInt_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n);
}

function velToDec2_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n * 100) / 100;
}

function velParseDate_(isoStr) {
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

function velFormatISO_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  return s;
}

function velFormatPct_(val, displayVal) {
  if (displayVal && String(displayVal).trim()) return String(displayVal).trim();
  if (val === '' || val === null || val === undefined) return '';
  var n = Number(String(val).replace(',', '.'));
  if (isNaN(n)) return String(val);
  return (n <= 1.5 ? Math.round(n * 100) : Math.round(n)) + '%';
}

function velExtractDriveId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  return m ? m[1] : '';
}

function velBuildColIndexMap_(headers) {
  var map = {};
  (headers || []).forEach(function (h, idx) {
    var k = velNormHeader_(h);
    if (k && map[k] === undefined) map[k] = idx;
  });
  return map;
}

/**
 * Detecta dinámicamente la fila real de encabezados en "Vel 30M" (Fila 1).
 */
function velFindHeaderRowIndex_(values) {
  var maxScan = Math.min(values.length, 10);
  for (var r = 0; r < maxScan; r++) {
    var row = values[r] || [];
    var norm = row.map(velNormHeader_);
    var hasNuip = norm.indexOf('nuip') !== -1;
    var hasCod = norm.indexOf('codigo') !== -1 || norm.indexOf('código') !== -1 || norm.indexOf('cod evaluación') !== -1;
    var hasS1 = norm.indexOf('sprint 1 0-10m (s) tiempo') !== -1;
    if (hasNuip && (hasCod || hasS1)) return r;
  }
  return 0;
}

function velGetCell_(row, colMap, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var idx = colMap[velNormHeader_(aliases[i])];
    if (idx !== undefined && idx < row.length) {
      return row[idx];
    }
  }
  return '';
}

function velFindColIdx_(colMap, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var idx = colMap[velNormHeader_(aliases[i])];
    if (idx !== undefined) return idx;
  }
  return -1;
}

function velGetSheet_(ss) {
  var name = velGetProp_('ST_SHEET_VEL30');
  var sh = ss.getSheetByName(name) || ss.getSheetByName('Vel 30M') || ss.getSheetByName('Vel30M');
  if (!sh) throw new Error('No se encontró la hoja "' + name + '" en 🟢SoccerTraining.');
  return sh;
}

function velFindLastDataRow_(sh, headerRow1, colIdxNuip, colIdxCod) {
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

function velNextCodigo_(sh, headerRow1, colIdxCod) {
  var prefix = velGetProp_('ST_VEL30_PREFIX') || 'VEL';
  var lastRow = sh.getLastRow();
  var maxNum = 0;
  if (lastRow > headerRow1 && colIdxCod >= 0) {
    var vals = sh.getRange(headerRow1 + 1, colIdxCod + 1, lastRow - headerRow1, 1).getValues();
    vals.forEach(function (r) {
      var s = String(r[0] || '').trim().toUpperCase();
      var m = s.match(/^VEL\s*0*(\d+)$/);
      if (m) {
        var n = parseInt(m[1], 10);
        if (!isNaN(n) && n > maxNum) maxNum = n;
      }
    });
  }
  return prefix + String(maxNum + 1).padStart(4, '0');
}

function velReadLatestPesosByNuip_(ss) {
  var map = {};
  var sh = ss.getSheetByName(velGetProp_('ST_SHEET_PESOS')) || ss.getSheetByName('Control Peso');
  if (!sh || sh.getLastRow() < 2) return map;
  var vals = sh.getDataRange().getValues();
  var hMap = velBuildColIndexMap_(vals[0] || []);
  for (var r = 1; r < vals.length; r++) {
    var row = vals[r];
    var nuip = velNormNuip_(velGetCell_(row, hMap, ['NUIP']));
    if (!nuip) continue;
    var fecha = velFormatISO_(velGetCell_(row, hMap, ['Fecha de Evaluación', 'Fecha Evaluación']));
    var peso = velToDec2_(velGetCell_(row, hMap, ['Peso (kg)', 'Peso (Kg)']));
    var talla = velToInt_(velGetCell_(row, hMap, ['Talla (Cm)', 'Talla(Cm)']));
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

function velMapRowToRecord_(row, dispRow, colMap, rowNumber, depByNuip) {
  var nuip = velNormNuip_(velGetCell_(row, colMap, ['NUIP']));
  var cod = String(velGetCell_(row, colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']) || '').trim();
  if (!nuip && !cod) return null;

  var dep = depByNuip[nuip] || {};
  var depName = String(velGetCell_(row, colMap, ['Deportistas', 'Deportista']) || '').trim() || dep.deportistas || '';
  if (depName === 'No existe' || depName === ' No existe') depName = dep.deportistas || '';
  var equipo = String(velGetCell_(row, colMap, ['Equipo', 'Categoria', 'Categoría']) || '').trim() || dep.equipo || '';
  if (equipo === 'Asignar') equipo = dep.equipo || '';
  var pos = String(velGetCell_(row, colMap, ['Posición Principal', 'Posicion Principal', 'Posición']) || '').trim() || dep.posicionPrincipal || '';
  if (pos === 'Diligencie en la Ficha') pos = dep.posicionPrincipal || '';
  var fechaNac = velFormatISO_(velGetCell_(row, colMap, ['Fecha de Nacimiento', 'Fecha Nacimiento'])) || dep.fechaNacimiento || '';
  var edad = velToDec2_(velGetCell_(row, colMap, ['Edad', 'Edad Decimal']));
  if (edad === '' && dep.edadDecimal !== undefined) edad = dep.edadDecimal;
  var sexo = String(velGetCell_(row, colMap, ['Sexo']) || '').trim() || dep.sexo || '';
  if (sexo === 'Diligencie en la ficha') sexo = dep.sexo || '';

  var pesoKg = velToDec2_(velGetCell_(row, colMap, ['Peso (kg)', 'Peso (Kg)']));
  if (pesoKg === '' && dep.pesoKg !== undefined) pesoKg = dep.pesoKg;
  var tallaCm = velToInt_(velGetCell_(row, colMap, ['Talla (Cm)', 'Talla(Cm)']));
  if (tallaCm === '' && dep.tallaCm !== undefined) tallaCm = dep.tallaCm;

  var fechaEval = velFormatISO_(velGetCell_(row, colMap, ['Fecha de Evaluación', 'Fecha Evaluación', 'Fecha Evaluacion']));

  var s1_0_10 = velToDec2_(velGetCell_(row, colMap, ['Sprint 1 0-10m (s) Tiempo']));
  var s1_10_20 = velToDec2_(velGetCell_(row, colMap, ['Sprint 1 10-20m (s) Tiempo', 'Sprint 1  10-20m (s) Tiempo']));
  var s1_20_30 = velToDec2_(velGetCell_(row, colMap, ['Sprint 1 20-30m (s) Tiempo', 'Sprint 1 20-30m (s)  Tiempo']));
  var s1Total = velToDec2_(velGetCell_(row, colMap, ['Sprint 1 Tiempo Total (Seg)', 'Sprint 1  Tiempo Total (Seg)', 'Tiempo Total Sprint 1 (Seg)']));
  var s1VelMax = velToDec2_(velGetCell_(row, colMap, ['Sprint 1 Velocidad Max. (Km/h)']));

  var s2_0_10 = velToDec2_(velGetCell_(row, colMap, ['Sprint 2 0-10m (s) Tiempo']));
  var s2_10_20 = velToDec2_(velGetCell_(row, colMap, ['Sprint 2 10-20m (s) Tiempo', 'Sprint 2  10-20m (s) Tiempo']));
  var s2_20_30 = velToDec2_(velGetCell_(row, colMap, ['Sprint 2 20-30m (s) Tiempo', 'Sprint 2 20-30m (s)  Tiempo']));
  var s2Total = velToDec2_(velGetCell_(row, colMap, ['Sprint 2 Tiempo Total (Seg)', 'Sprint 2  Tiempo Total (Seg)', 'Tiempo Total Sprint 2 (Seg)']));
  var s2VelMax = velToDec2_(velGetCell_(row, colMap, ['Sprint 2 Vel. Max. (Km/h)']));

  var mejorTiempoTotal = velToDec2_(velGetCell_(row, colMap, ['Mejor Tiempo Total (Seg)']));
  var mejorVelMax = velToDec2_(velGetCell_(row, colMap, ['Mejor Vel. Max (km/h)']));
  var velPromMs = velToDec2_(velGetCell_(row, colMap, ['Vel. Prom. (m/s)']));
  var resultadoBruto = String(velGetCell_(dispRow, colMap, ['Resultado bruto']) || velGetCell_(row, colMap, ['Resultado bruto']) || '').trim();
  var perfilVelocidad = String(velGetCell_(dispRow, colMap, ['Perfil Velocidad']) || velGetCell_(row, colMap, ['Perfil Velocidad']) || '').trim();
  var diagnostico = String(velGetCell_(dispRow, colMap, ['Diagnóstico', 'Diagnostico']) || velGetCell_(row, colMap, ['Diagnóstico', 'Diagnostico']) || '').trim();
  var pctAlMejor = velFormatPct_(velGetCell_(row, colMap, ['% al mejor']), velGetCell_(dispRow, colMap, ['% al mejor']));
  var dropOffPct = velFormatPct_(velGetCell_(row, colMap, ['Drop-off %']), velGetCell_(dispRow, colMap, ['Drop-off %']));
  var rankTotal = velToInt_(velGetCell_(row, colMap, ['Rank total']));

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
    s1_0_10: s1_0_10,
    s1_10_20: s1_10_20,
    s1_20_30: s1_20_30,
    s1Total: s1Total,
    s1VelMax: s1VelMax,
    s2_0_10: s2_0_10,
    s2_10_20: s2_10_20,
    s2_20_30: s2_20_30,
    s2Total: s2Total,
    s2VelMax: s2VelMax,
    mejorTiempoTotal: mejorTiempoTotal,
    mejorVelMax: mejorVelMax,
    velPromMs: velPromMs,
    resultadoBruto: resultadoBruto,
    perfilVelocidad: perfilVelocidad,
    diagnostico: diagnostico,
    pctAlMejor: pctAlMejor,
    dropOffPct: dropOffPct,
    rankTotal: rankTotal,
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
 * Carga inicial completa para el módulo Velocidad 30 Mt:
 * - Directorio de deportistas con foto, contactos, último peso/talla
 * - Registros históricos de la tabla Vel30M
 * - Siguiente código autonumérico VELxxxx
 */
function getVelocidad30Bootstrap() {
  try {
    var ss = SpreadsheetApp.openById(velGetProp_('ST_SPREADSHEET_ID'));
    var shDep = ss.getSheetByName(velGetProp_('ST_SHEET_DEPORTISTAS'));
    var shVel = velGetSheet_(ss);
    var pesosByNuip = velReadLatestPesosByNuip_(ss);

    var deportistas = [];
    var depByNuip = {};
    var equiposSet = {};

    if (shDep && shDep.getLastRow() >= 2) {
      var depVals = shDep.getDataRange().getValues();
      var depMap = velBuildColIndexMap_(depVals[0] || []);
      for (var r = 1; r < depVals.length; r++) {
        var row = depVals[r];
        var nuip = velNormNuip_(velGetCell_(row, depMap, ['NUIP']));
        var nombre = String(velGetCell_(row, depMap, ['Deportistas', 'Deportista']) || '').trim();
        if (!nuip && !nombre) continue;
        var eq = String(velGetCell_(row, depMap, ['Equipo']) || '').trim();
        if (eq) equiposSet[eq] = true;

        var linkFoto = String(velGetCell_(row, depMap, ['Link de foto', 'Link de Foto', 'Link Foto']) || '').trim();
        var fId = velExtractDriveId_(linkFoto);
        var fotoUrl = fId ? ('https://drive.google.com/thumbnail?id=' + fId + '&sz=w400') : linkFoto;
        var pInfo = pesosByNuip[nuip] || {};

        var item = {
          nuip: nuip,
          deportistas: nombre,
          equipo: eq,
          posicionPrincipal: String(velGetCell_(row, depMap, ['Posición Principal', 'Posicion Principal']) || '').trim(),
          fechaNacimiento: velFormatISO_(velGetCell_(row, depMap, ['Fecha Nacimiento', 'Fecha de Nacimiento'])),
          edadDecimal: velToDec2_(velGetCell_(row, depMap, ['Edad Decimal', 'Edad'])),
          sexo: String(velGetCell_(row, depMap, ['Sexo']) || '').trim(),
          pesoKg: pInfo.pesoKg !== undefined ? pInfo.pesoKg : '',
          tallaCm: pInfo.tallaCm !== undefined ? pInfo.tallaCm : '',
          linkFoto: linkFoto,
          fotoUrl: fotoUrl,
          whatsappDeportista: String(velGetCell_(row, depMap, ['Whatsaap Deportista', 'Whatsapp Deportista', 'WhatsApp Deportista']) || '').replace(/\D/g, ''),
          correoDeportista: String(velGetCell_(row, depMap, ['Correo Electronico Deportista', 'Correo Electrónico Deportista']) || '').trim(),
          acudiente: String(velGetCell_(row, depMap, ['Acudiente']) || '').trim(),
          whatsappAcudiente: String(velGetCell_(row, depMap, ['Whatsaap Acudiente', 'Whatsapp Acudiente', 'WhatsApp Acudiente']) || '').replace(/\D/g, ''),
          correoAcudiente: String(velGetCell_(row, depMap, ['Correo Electronico', 'Correo Electrónico', 'Correo Electronico Acudiente']) || '').trim()
        };
        deportistas.push(item);
        if (nuip) depByNuip[nuip] = item;
      }
    }

    var registros = [];
    var nextCodigo = (velGetProp_('ST_VEL30_PREFIX') || 'VEL') + '0001';

    if (shVel && shVel.getLastRow() >= 1) {
      var range = shVel.getDataRange();
      var vVals = range.getValues();
      var vDisp = range.getDisplayValues();
      var headerRowIdx = velFindHeaderRowIndex_(vVals);
      var colMap = velBuildColIndexMap_(vVals[headerRowIdx] || []);
      var colIdxCod = velFindColIdx_(colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']);

      for (var i = headerRowIdx + 1; i < vVals.length; i++) {
        var rec = velMapRowToRecord_(vVals[i], vDisp[i], colMap, i + 1, depByNuip);
        if (rec) {
          if (rec.equipo) equiposSet[rec.equipo] = true;
          registros.push(rec);
        }
      }
      nextCodigo = velNextCodigo_(shVel, headerRowIdx + 1, colIdxCod);
    }

    var props = PropertiesService.getScriptProperties();
    var wabaConfigured = !!(props.getProperty('ST_WABA_PHONE_ID') && props.getProperty('ST_WABA_TOKEN'));

    return {
      status: 'ok',
      message: 'Datos de Velocidad 30 Mt cargados.',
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
 * Construye únicamente las 9 columnas editables de "Vel 30M" (tabla Vel30M).
 * Respeta el 100% de las 42 columnas con fórmula.
 */
function velBuildEditableColumnWrites_(colMap, payload, isNew, nextCod) {
  var writes = [];
  function pushCol(aliases, value) {
    var idx = velFindColIdx_(colMap, aliases);
    if (idx < 0) return;
    writes.push({ col1: idx + 1, value: value });
  }

  pushCol(['NUIP'], velNormNuip_(payload.nuip));
  if (isNew) {
    pushCol(['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion'], nextCod);
  }
  pushCol(['Fecha de Evaluación', 'Fecha Evaluación', 'Fecha Evaluacion'], velParseDate_(payload.fechaEvaluacion));
  pushCol(['Sprint 1 0-10m (s) Tiempo'], velToDec2_(payload.s1_0_10));
  pushCol(['Sprint 1 10-20m (s) Tiempo', 'Sprint 1  10-20m (s) Tiempo'], velToDec2_(payload.s1_10_20));
  pushCol(['Sprint 1 20-30m (s) Tiempo', 'Sprint 1 20-30m (s)  Tiempo'], velToDec2_(payload.s1_20_30));
  pushCol(['Sprint 2 0-10m (s) Tiempo'], velToDec2_(payload.s2_0_10));
  pushCol(['Sprint 2 10-20m (s) Tiempo', 'Sprint 2  10-20m (s) Tiempo'], velToDec2_(payload.s2_10_20));
  pushCol(['Sprint 2 20-30m (s) Tiempo', 'Sprint 2 20-30m (s)  Tiempo'], velToDec2_(payload.s2_20_30));

  return writes;
}

function velApplyWrites_(sh, rowNumber, writes) {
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

function velValidatePayload_(payload) {
  if (!velNormNuip_(payload.nuip)) return 'El campo NUIP es obligatorio.';
  if (!payload.fechaEvaluacion) return 'El campo Fecha Evaluación es obligatorio.';
  var s1 = [payload.s1_0_10, payload.s1_10_20, payload.s1_20_30];
  var s2 = [payload.s2_0_10, payload.s2_10_20, payload.s2_20_30];
  var hasS1 = s1.every(function (v) { return velToDec2_(v) !== '' && Number(velToDec2_(v)) > 0; });
  var hasS2 = s2.every(function (v) { return velToDec2_(v) !== '' && Number(velToDec2_(v)) > 0; });
  if (!hasS1 && !hasS2) {
    return 'Debe diligenciar los parciales (0-10m, 10-20m y 20-30m) de al menos un Sprint.';
  }
  return '';
}

function guardarVelocidad30(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var errMsg = velValidatePayload_(payload || {});
    if (errMsg) return { status: 'error', message: errMsg, data: null };

    var ss = SpreadsheetApp.openById(velGetProp_('ST_SPREADSHEET_ID'));
    var sh = velGetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = velFindHeaderRowIndex_(allVals);
    var headerRow1 = headerRowIdx + 1;
    var headers = allVals[headerRowIdx] || [];
    var colMap = velBuildColIndexMap_(headers);
    var colIdxNuip = velFindColIdx_(colMap, ['NUIP']);
    var colIdxCod = velFindColIdx_(colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']);

    var lastDataRow = velFindLastDataRow_(sh, headerRow1, colIdxNuip, colIdxCod);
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

    var nextCod = velNextCodigo_(sh, headerRow1, colIdxCod);
    var writes = velBuildEditableColumnWrites_(colMap, payload, true, nextCod);
    velApplyWrites_(sh, targetRow, writes);
    SpreadsheetApp.flush();

    var refreshed = getVelocidad30Bootstrap();
    var savedRec = null;
    if (refreshed.status === 'ok' && refreshed.data && refreshed.data.registros) {
      savedRec = refreshed.data.registros.filter(function (x) { return x.codEvaluacion === nextCod; })[0] || null;
    }

    return {
      status: 'ok',
      message: 'Evaluación Velocidad 30 Mt ' + nextCod + ' guardada con éxito.',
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

function editarVelocidad30PorCodigo(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cod = String((payload && payload.codEvaluacion) || '').trim().toUpperCase();
    if (!cod) return { status: 'error', message: 'Debe seleccionar un Cod Evaluación válido para editar.', data: null };

    var errMsg = velValidatePayload_(payload || {});
    if (errMsg) return { status: 'error', message: errMsg, data: null };

    var ss = SpreadsheetApp.openById(velGetProp_('ST_SPREADSHEET_ID'));
    var sh = velGetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = velFindHeaderRowIndex_(allVals);
    var colMap = velBuildColIndexMap_(allVals[headerRowIdx] || []);
    var colIdxCod = velFindColIdx_(colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']);
    if (colIdxCod < 0) return { status: 'error', message: 'No se encontró la columna Codigo en Vel 30M.', data: null };

    var targetRow = -1;
    for (var r = headerRowIdx + 1; r < allVals.length; r++) {
      if (String(allVals[r][colIdxCod] || '').trim().toUpperCase() === cod) {
        targetRow = r + 1;
        break;
      }
    }
    if (targetRow < 0) {
      return { status: 'error', message: 'No se encontró el registro ' + cod + ' en Vel 30M.', data: null };
    }

    var writes = velBuildEditableColumnWrites_(colMap, payload, false, cod);
    velApplyWrites_(sh, targetRow, writes);
    SpreadsheetApp.flush();

    var refreshed = getVelocidad30Bootstrap();
    var updatedRec = null;
    if (refreshed.status === 'ok' && refreshed.data && refreshed.data.registros) {
      updatedRec = refreshed.data.registros.filter(function (x) { return x.codEvaluacion === cod; })[0] || null;
    }

    return {
      status: 'ok',
      message: 'Evaluación Velocidad 30 Mt ' + cod + ' editada y guardada con éxito.',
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

function eliminarVelocidad30PorCodigo(codEvaluacion) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cod = String(codEvaluacion || '').trim().toUpperCase();
    if (!cod) return { status: 'error', message: 'Cod Evaluación requerido para eliminar.', data: null };

    var ss = SpreadsheetApp.openById(velGetProp_('ST_SPREADSHEET_ID'));
    var sh = velGetSheet_(ss);
    var allVals = sh.getDataRange().getValues();
    var headerRowIdx = velFindHeaderRowIndex_(allVals);
    var colMap = velBuildColIndexMap_(allVals[headerRowIdx] || []);
    var colIdxCod = velFindColIdx_(colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']);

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

    var refreshed = getVelocidad30Bootstrap();
    return {
      status: 'ok',
      message: 'Evaluación Velocidad 30 Mt ' + cod + ' eliminada correctamente.',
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
 * GENERACIÓN DE INFORME PDF EN DRIVE ("Velocidad 30m") Y ENVÍO CORREO / WA
 * ============================================================================ */

function velEscHtml_(str) {
  return String(str === null || str === undefined ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function velResultadoBadgeStyle_(val) {
  var v = String(val || '').trim().toUpperCase();
  if (v === 'EXCELENTE') return 'background:#B7E1CD;color:#137333;border:1px solid #34A853;';
  if (v === 'MUY BUENO') return 'background:#CFE2F3;color:#1155CC;border:1px solid #1155CC;';
  if (v === 'BUENO') return 'background:#D9D2E9;color:#7C3AED;border:1px solid #9900FF;';
  if (v === 'SUFICIENTE') return 'background:#FFF2CC;color:#7F6000;border:1px solid #7F6000;';
  if (v.indexOf('DEBIL') !== -1 || v.indexOf('DÉBIL') !== -1 || v.indexOf('MUY BAJO') !== -1) {
    return 'background:#F4CCCC;color:#CC0000;border:1px solid #FF0000;';
  }
  return 'background:#EFF6FF;color:#0B2249;border:1px solid #DBE4F0;';
}

function velPerfilBadgeStyle_(val) {
  var v = String(val || '').trim().toUpperCase();
  if (v === 'EXCELENTE') return 'background:#B7E1CD;color:#137333;border:1px solid #137333;';
  if (v === 'MUY BUENO') return 'background:#CFE2F3;color:#0B57D0;border:1px solid #0B57D0;';
  if (v === 'BUENO') return 'background:#FCE5CD;color:#B45309;border:1px solid #FF9900;';
  if (v.indexOf('MEJORAR') !== -1) return 'background:#FFF2CC;color:#783F04;border:1px solid #783F04;';
  if (v.indexOf('DEFICIENTE') !== -1) return 'background:#F4CCCC;color:#CC0000;border:1px solid #FF0000;';
  return 'background:#EFF6FF;color:#0B2249;border:1px solid #DBE4F0;';
}

function velBuildPdfHtml_(rec, club) {
  var primary = (club && club.primary) || '#0B2249';
  var secondary = (club && club.secondary) || '#153E7E';
  var accent = (club && club.accent) || '#0284C7';
  var clubName = (club && club.name) || 'SoccerTraining — SPORTACADEMY V4.1';
  var clubMotto = (club && club.motto) || 'Informe de Evaluación de Velocidad Lineal 30 Metros';
  var clubEmail = (club && club.email) || '';
  var clubWa = (club && club.whatsapp) || '';
  var logoHtml = (club && club.logo)
    ? '<img src="' + velEscHtml_(club.logo) + '" style="width:52px;height:52px;border-radius:10px;object-fit:cover;border:2px solid rgba(255,255,255,0.4);" />'
    : '<div style="width:52px;height:52px;border-radius:10px;background:rgba(255,255,255,0.16);display:flex;align-items:center;justify-content:center;font-weight:900;font-size:17px;color:#fff;">30M</div>';

  var fmt = function (v, suf) {
    if (v === '' || v === null || v === undefined) return '—';
    return velEscHtml_(String(v) + (suf || ''));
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
    + 'table.grid th { background: #F4F7FC; color: ' + primary + '; font-size: 10px; text-transform: uppercase; text-align: left; padding: 6px 8px; border-bottom: 1px solid #DBE4F0; }'
    + 'table.grid td { padding: 6px 8px; vertical-align: middle; border-bottom: 1px solid #EFF6FF; }'
    + '.lbl { font-size: 10px; color: #475569; text-transform: uppercase; font-weight: 700; display: block; }'
    + '.val { font-size: 13px; color: #0F172A; font-weight: 700; margin-top: 2px; display: block; }'
    + '.kpi-row { width: 100%; border-collapse: separate; border-spacing: 8px 0; margin: 0 -8px; }'
    + '.kpi-box { background: #F4F7FC; border: 1px solid #DBE4F0; border-radius: 8px; padding: 10px; text-align: center; width: 25%; }'
    + '.kpi-num { font-size: 18px; font-weight: 900; color: ' + primary + '; margin: 4px 0; }'
    + '.badge { display: inline-block; padding: 5px 12px; border-radius: 999px; font-size: 11px; font-weight: 800; }'
    + '.footer { margin-top: 14px; padding-top: 8px; border-top: 1px solid #DBE4F0; font-size: 10px; color: #475569; text-align: center; }'
    + '</style></head><body>'
    + '<div class="hdr">'
    + '  <div class="hdr-left">' + logoHtml + '</div>'
    + '  <div class="hdr-mid"><div class="club-title">' + velEscHtml_(clubName) + '</div><div class="club-sub">' + velEscHtml_(clubMotto) + '</div></div>'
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
    + '  <div class="card-title">2. Tiempos Parciales — Sprint 1 y Sprint 2</div>'
    + '  <table class="grid">'
    + '    <thead><tr><th>Intento</th><th>0-10m (s)</th><th>10-20m (s)</th><th>20-30m (s)</th><th>Tiempo Total (s)</th><th>Vel. Max (km/h)</th></tr></thead>'
    + '    <tbody>'
    + '      <tr><td><strong>Sprint 1</strong></td><td>' + fmt(rec.s1_0_10, ' s') + '</td><td>' + fmt(rec.s1_10_20, ' s') + '</td><td>' + fmt(rec.s1_20_30, ' s') + '</td><td><strong>' + fmt(rec.s1Total, ' s') + '</strong></td><td>' + fmt(rec.s1VelMax, ' km/h') + '</td></tr>'
    + '      <tr><td><strong>Sprint 2</strong></td><td>' + fmt(rec.s2_0_10, ' s') + '</td><td>' + fmt(rec.s2_10_20, ' s') + '</td><td>' + fmt(rec.s2_20_30, ' s') + '</td><td><strong>' + fmt(rec.s2Total, ' s') + '</strong></td><td>' + fmt(rec.s2VelMax, ' km/h') + '</td></tr>'
    + '    </tbody>'
    + '  </table>'
    + '</div>'

    + '<div class="card">'
    + '  <div class="card-title">3. Indicadores de Rendimiento y Clasificación</div>'
    + '  <table class="kpi-row">'
    + '    <tr>'
    + '      <td class="kpi-box"><span class="lbl">Mejor Tiempo Total</span><div class="kpi-num">' + fmt(rec.mejorTiempoTotal, ' s') + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">Mejor Vel. Máx</span><div class="kpi-num">' + fmt(rec.mejorVelMax, ' km/h') + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">Vel. Promedio</span><div class="kpi-num">' + fmt(rec.velPromMs, ' m/s') + '</div></td>'
    + '      <td class="kpi-box"><span class="lbl">% al Mejor</span><div class="kpi-num">' + fmt(rec.pctAlMejor) + '</div></td>'
    + '    </tr>'
    + '  </table>'
    + '  <table class="grid" style="margin-top:12px;">'
    + '    <tr>'
    + '      <td style="width:33%;"><span class="lbl">Resultado Bruto</span><div style="margin-top:6px;"><span class="badge" style="' + velResultadoBadgeStyle_(rec.resultadoBruto) + '">' + fmt(rec.resultadoBruto) + '</span></div></td>'
    + '      <td style="width:33%;"><span class="lbl">Perfil Velocidad</span><div style="margin-top:6px;"><span class="badge" style="' + velPerfilBadgeStyle_(rec.perfilVelocidad) + '">' + fmt(rec.perfilVelocidad) + '</span></div></td>'
    + '      <td style="width:34%;"><span class="lbl">Diagnóstico</span><span class="val" style="font-size:12px;margin-top:6px;">' + fmt(rec.diagnostico) + '</span></td>'
    + '    </tr>'
    + '  </table>'
    + '</div>'

    + '<div class="footer">'
    + '  Documento generado automáticamente por ' + velEscHtml_(clubName)
    + (clubEmail ? ' · ' + velEscHtml_(clubEmail) : '')
    + (clubWa ? ' · WhatsApp: ' + velEscHtml_(clubWa) : '')
    + '</div>'
    + '</body></html>';
}

function generarInformeVelocidad30Pdf(payload) {
  try {
    var rec = (payload && payload.registro) || payload || {};
    var club = (payload && payload.club) || {};
    var cod = String(rec.codEvaluacion || 'VEL').trim();
    var nombre = String(rec.deportistas || 'Deportista').trim().replace(/[\\/:*?"<>|]+/g, '');
    var fileName = cod + ' - ' + nombre + '.pdf';

    var html = velBuildPdfHtml_(rec, club);
    var pdfBlob = HtmlService.createHtmlOutput(html).getAs(MimeType.PDF).setName(fileName);

    var folderId = velGetProp_('ST_FOLDER_VEL30_ID');
    var folder = DriveApp.getFolderById(folderId);
    var existing = folder.getFilesByName(fileName);
    while (existing.hasNext()) {
      existing.next().setTrashed(true);
    }
    var file = folder.createFile(pdfBlob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return {
      status: 'ok',
      message: 'Informe PDF de Velocidad 30 Mt generado y guardado en Drive (carpeta Velocidad 30m).',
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

function enviarInformeVelocidad30(payload) {
  try {
    var rec = (payload && payload.registro) || {};
    var club = (payload && payload.club) || {};
    var canales = (payload && payload.canales) || {};
    var pdfInfo = payload && payload.pdfInfo ? payload.pdfInfo : null;

    if (!pdfInfo || !pdfInfo.fileId) {
      var gen = generarInformeVelocidad30Pdf({ registro: rec, club: club });
      if (gen.status !== 'ok') return gen;
      pdfInfo = gen.data;
    }

    var file = DriveApp.getFileById(pdfInfo.fileId);
    var pdfBlob = file.getBlob();
    var clubName = (club && club.name) || 'SoccerTraining';
    var asunto = 'Informe Velocidad 30 Mt (' + (rec.codEvaluacion || '') + ') — ' + (rec.deportistas || '');

    var resumenTxt = '⏱️ *INFORME VELOCIDAD 30 MT — ' + clubName + '*\n'
      + '• Deportista: ' + (rec.deportistas || '—') + '\n'
      + '• Equipo: ' + (rec.equipo || '—') + '\n'
      + '• Código: ' + (rec.codEvaluacion || '—') + ' | Fecha: ' + (rec.fechaEvaluacion || '—') + '\n'
      + '• Sprint 1 Total: ' + (rec.s1Total || '—') + ' s | Sprint 2 Total: ' + (rec.s2Total || '—') + ' s\n'
      + '• Mejor Tiempo: ' + (rec.mejorTiempoTotal || '—') + ' s | Vel. Máx: ' + (rec.mejorVelMax || '—') + ' km/h\n'
      + '• Resultado Bruto: ' + (rec.resultadoBruto || '—') + ' | Perfil: ' + (rec.perfilVelocidad || '—') + '\n'
      + '📄 Descargar PDF: ' + pdfInfo.driveUrl;

    var enviados = [];
    var waLinks = [];

    if (canales.emailAlumno && rec.correoDeportista) {
      MailApp.sendEmail({
        to: rec.correoDeportista,
        subject: asunto,
        body: 'Hola ' + (rec.deportistas || '') + ',\n\nAdjuntamos tu informe de Velocidad 30 Mt (' + (rec.codEvaluacion || '') + ').\n\nEnlace en Drive: ' + pdfInfo.driveUrl + '\n\nAtentamente,\n' + clubName,
        attachments: [pdfBlob]
      });
      enviados.push('Correo Alumno (' + rec.correoDeportista + ')');
    }

    if (canales.emailAcudiente && rec.correoAcudiente) {
      MailApp.sendEmail({
        to: rec.correoAcudiente,
        subject: asunto,
        body: 'Cordial saludo ' + (rec.acudiente || 'Acudiente') + ',\n\nAdjuntamos el informe de Velocidad 30 Mt de ' + (rec.deportistas || '') + ' (' + (rec.codEvaluacion || '') + ').\n\nEnlace en Drive: ' + pdfInfo.driveUrl + '\n\nAtentamente,\n' + clubName,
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
