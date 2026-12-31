/**
 * ============================================================================
 * SOCCERTRAINING PWA — FASE 2 (EVALUACIÓN 09/09): FLEXIBILIDAD (SIT AND REACH)
 * Archivo: FlexibilidadService.gs
 * Hoja destino: 🟢SoccerTraining → "Flexibilidad" (gid=4729680)
 * Carpeta Drive PDFs: "Flexibilidad" (ID resguardado en PropertiesService)
 * Respuestas normalizadas: { status: 'ok' | 'error', message: string, data: any }
 * ============================================================================
 */

const FLE_DEFAULT_PROPS = {
  ST_SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  ST_SHEET_FLEXIBILIDAD: 'Flexibilidad',
  ST_SHEET_DEPORTISTAS: 'Deportistas',
  ST_SHEET_PESOS: 'Control Peso',
  ST_FOLDER_FLEXIBILIDAD_ID: '1Siuv5GqPPGTWj5dkQjnc11H7RCYrdvIm',
  ST_FLE_PREFIX: 'FLE'
};

/**
 * Ejecuta esta función UNA SOLA VEZ desde el editor de Google Apps Script (▶ Ejecutar)
 * para registrar los IDs de hoja y carpeta Drive "Flexibilidad" en PropertiesService.
 */
function configurarPropiedadesFlexibilidad() {
  try {
    var props = PropertiesService.getScriptProperties();
    var current = props.getProperties();
    var toSet = {};
    Object.keys(FLE_DEFAULT_PROPS).forEach(function (k) {
      if (!current[k]) toSet[k] = FLE_DEFAULT_PROPS[k];
    });
    if (Object.keys(toSet).length) {
      props.setProperties(toSet, false);
    }
    var ss = SpreadsheetApp.openById(fleGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(fleGetProp_('ST_SHEET_FLEXIBILIDAD'));
    var folder = DriveApp.getFolderById(fleGetProp_('ST_FOLDER_FLEXIBILIDAD_ID'));
    return {
      status: 'ok',
      message: 'Propiedades de Flexibilidad configuradas correctamente.',
      data: {
        spreadsheet: ss.getName(),
        sheetFlexibilidad: sh ? sh.getName() : 'No encontrada',
        folderFlexibilidad: folder.getName(),
        prefix: fleGetProp_('ST_FLE_PREFIX')
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

function fleGetProp_(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val || FLE_DEFAULT_PROPS[key] || '';
}

function fleNormHeader_(h) {
  return String(h || '')
    .replace(/\r?\n/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function fleNormNuip_(val) {
  var d = String(val === null || val === undefined ? '' : val).replace(/\D/g, '');
  if (!d) return '';
  return d.length < 10 ? d.padStart(10, '0') : d.slice(0, 10);
}

function fleToInt_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n);
}

function fleToDec2_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n * 100) / 100;
}

function fleParseDate_(isoStr) {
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

function fleFormatISO_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  return s;
}

function fleExtractDriveId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  return m ? m[1] : '';
}

function fleBuildColIndexMap_(headers) {
  var map = {};
  (headers || []).forEach(function (h, idx) {
    var k = fleNormHeader_(h);
    if (k && map[k] === undefined) map[k] = idx;
  });
  return map;
}

/**
 * Detecta dinámicamente la fila real de encabezados en "Flexibilidad" (Fila 4).
 */
function fleFindHeaderRowIndex_(values) {
  var maxScan = Math.min(values.length, 10);
  for (var r = 0; r < maxScan; r++) {
    var row = values[r] || [];
    var norm = row.map(fleNormHeader_);
    var hasNuip = norm.indexOf('nuip') !== -1;
    var hasCod = norm.indexOf('codigo') !== -1 || norm.indexOf('código') !== -1 || norm.indexOf('cod evaluación') !== -1;
    var hasRes = norm.indexOf('resultado (cm)') !== -1;
    if (hasNuip && (hasCod || hasRes)) return r;
  }
  return 3; // Fila 4 por defecto (0-based)
}

function fleGetCell_(row, colMap, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var idx = colMap[fleNormHeader_(aliases[i])];
    if (idx !== undefined && idx < row.length) {
      return row[idx];
    }
  }
  return '';
}

function fleFindColIdx_(colMap, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var idx = colMap[fleNormHeader_(aliases[i])];
    if (idx !== undefined) return idx;
  }
  return -1;
}

function fleGetSheet_(ss) {
  var sh = ss.getSheetByName(fleGetProp_('ST_SHEET_FLEXIBILIDAD'));
  if (!sh) {
    var sheets = ss.getSheets();
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i].getSheetId() === 4729680 || sheets[i].getName().toLowerCase() === 'flexibilidad') {
        sh = sheets[i];
        break;
      }
    }
  }
  return sh;
}

function fleReadDeportistasMap_(ss) {
  var sh = ss.getSheetByName(fleGetProp_('ST_SHEET_DEPORTISTAS'));
  var map = {};
  var list = [];
  var equiposSet = {};
  if (!sh || sh.getLastRow() < 2) {
    return { byNuip: map, list: list, equipos: [] };
  }
  var data = sh.getDataRange().getValues();
  var headers = data[0];
  var colMap = fleBuildColIndexMap_(headers);

  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    var nuip = fleNormNuip_(fleGetCell_(row, colMap, ['NUIP']));
    var nombre = String(fleGetCell_(row, colMap, ['Deportistas', 'Deportista']) || '').trim();
    if (!nuip && !nombre) continue;
    var equipo = String(fleGetCell_(row, colMap, ['Equipo', 'Equipos']) || '').trim();
    if (equipo) equiposSet[equipo] = true;
    var linkFoto = String(fleGetCell_(row, colMap, ['Link de foto', 'Link Foto', 'Foto']) || '').trim();
    var driveId = fleExtractDriveId_(linkFoto);
    var fotoUrl = driveId ? ('https://drive.google.com/thumbnail?id=' + driveId + '&sz=w400') : linkFoto;
    var dep = {
      nuip: nuip,
      deportistas: nombre,
      equipo: equipo,
      posicionPrincipal: String(fleGetCell_(row, colMap, ['Posición Principal', 'Posicion Principal', 'Posición']) || '').trim(),
      fechaNacimiento: fleFormatISO_(fleGetCell_(row, colMap, ['Fecha Nacimiento', 'Fecha de Nacimiento'])),
      edadDecimal: fleToDec2_(fleGetCell_(row, colMap, ['Edad Decimal', 'Edad'])),
      sexo: String(fleGetCell_(row, colMap, ['Sexo']) || '').trim(),
      fotoUrl: fotoUrl,
      linkFoto: linkFoto,
      whatsappDeportista: String(fleGetCell_(row, colMap, ['Whatsaap Deportista', 'WhatsApp Deportista', 'Whatsapp Deportista']) || '').replace(/\D/g, ''),
      correoDeportista: String(fleGetCell_(row, colMap, ['Correo Electronico Deportista', 'Correo Electrónico Deportista', 'Correo Deportista']) || '').trim(),
      nombreAcudiente: String(fleGetCell_(row, colMap, ['Acudiente', 'Nombre del Acudiente', 'Nombre Acudiente']) || '').trim(),
      whatsappAcudiente: String(fleGetCell_(row, colMap, ['Whatsaap Acudiente', 'WhatsApp Acudiente', 'Whatsapp Acudiente']) || '').replace(/\D/g, ''),
      correoAcudiente: String(fleGetCell_(row, colMap, ['Correo Electronico', 'Correo Electrónico', 'Correo Electronico Acudiente', 'Correo Electrónico Acudiente', 'Correo Acudiente']) || '').trim()
    };
    if (nuip) map[nuip] = dep;
    list.push(dep);
  }
  return {
    byNuip: map,
    list: list,
    equipos: Object.keys(equiposSet).sort()
  };
}

function fleReadLatestPesosMap_(ss) {
  var sh = ss.getSheetByName(fleGetProp_('ST_SHEET_PESOS')) || ss.getSheetByName('Pesos');
  var map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  var data = sh.getDataRange().getValues();
  var hdrIdx = 0;
  for (var i = 0; i < Math.min(data.length, 6); i++) {
    var norm = data[i].map(fleNormHeader_);
    if (norm.indexOf('nuip') !== -1 && (norm.indexOf('peso (kg)') !== -1 || norm.indexOf('talla (cm)') !== -1)) {
      hdrIdx = i;
      break;
    }
  }
  var colMap = fleBuildColIndexMap_(data[hdrIdx]);
  for (var r = hdrIdx + 1; r < data.length; r++) {
    var row = data[r];
    var nuip = fleNormNuip_(fleGetCell_(row, colMap, ['NUIP']));
    if (!nuip) continue;
    var peso = fleToDec2_(fleGetCell_(row, colMap, ['Peso (kg)', 'Peso Actual (kg)', 'Peso (Kg)']));
    var talla = fleToInt_(fleGetCell_(row, colMap, ['Talla (Cm)', 'Talla (cm)', 'Talla Actual (cm)']));
    if (peso !== '' || talla !== '') {
      map[nuip] = { pesoKg: peso, tallaCm: talla };
    }
  }
  return map;
}

function fleNextCode_(registros) {
  var prefix = fleGetProp_('ST_FLE_PREFIX') || 'FLE';
  var maxNum = 0;
  (registros || []).forEach(function (rec) {
    var c = String(rec.codEvaluacion || '').trim().toUpperCase();
    var m = c.match(/(\d+)$/);
    if (m) {
      var n = parseInt(m[1], 10);
      if (!isNaN(n) && n > maxNum) maxNum = n;
    }
  });
  return prefix + String(maxNum + 1).padStart(4, '0');
}

function fleRowToObject_(row, colMap, rowNumber, depByNuip, pesosByNuip) {
  var nuip = fleNormNuip_(fleGetCell_(row, colMap, ['NUIP']));
  var cod = String(fleGetCell_(row, colMap, ['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion']) || '').trim();
  if (!nuip && !cod) return null;

  var dep = depByNuip[nuip] || {};
  var pes = pesosByNuip[nuip] || {};

  var pesoVal = fleToDec2_(fleGetCell_(row, colMap, ['Peso (kg)', 'Peso (Kg)']));
  if (pesoVal === '' && pes.pesoKg !== undefined) pesoVal = pes.pesoKg;
  var tallaVal = fleToInt_(fleGetCell_(row, colMap, ['Talla (Cm)', 'Talla (cm)']));
  if (tallaVal === '' && pes.tallaCm !== undefined) tallaVal = pes.tallaCm;

  var rawDep = String(fleGetCell_(row, colMap, ['Deportistas', 'Deportista']) || '').trim();
  var rawEq = String(fleGetCell_(row, colMap, ['Equipo', 'Equipos']) || '').trim();
  var rawPos = String(fleGetCell_(row, colMap, ['Posición Principal', 'Posicion Principal', 'Posición']) || '').trim();
  var rawPosAlt = String(fleGetCell_(row, colMap, ['Posición Alternativa', 'Posicion Alternativa']) || '').trim();
  var rawFnac = fleFormatISO_(fleGetCell_(row, colMap, ['Fecha de Nacimiento', 'Fecha Nacimiento']));
  var rawEdad = fleToDec2_(fleGetCell_(row, colMap, ['Edad', 'Edad (años)', 'Edad Decimal']));
  var rawSexo = String(fleGetCell_(row, colMap, ['Sexo']) || '').trim();

  var rawPercentil = String(fleGetCell_(row, colMap, ['Percentil de referencia', 'Percentil de Referencia', 'Percentil']) || '').trim();
  var rawClasif = String(fleGetCell_(row, colMap, ['Clasificación', 'Clasificacion']) || '').trim();
  var rawP50 = fleToDec2_(fleGetCell_(row, colMap, ['P50 (cm)', 'P50']));
  var rawDifP50 = fleToDec2_(fleGetCell_(row, colMap, ['Diferencia con P50 (cm)', 'Diferencia con P50']));

  return {
    rowNumber: rowNumber,
    codEvaluacion: cod,
    nuip: nuip,
    deportistas: rawDep || dep.deportistas || '',
    equipo: rawEq || dep.equipo || '',
    posicionPrincipal: (rawPos && rawPos !== '0') ? rawPos : (dep.posicionPrincipal || ''),
    posicionAlternativa: (rawPosAlt && rawPosAlt !== '0') ? rawPosAlt : '',
    fechaNacimiento: rawFnac || dep.fechaNacimiento || '',
    edad: rawEdad !== '' ? rawEdad : (dep.edadDecimal !== undefined ? dep.edadDecimal : ''),
    pesoKg: pesoVal,
    tallaCm: tallaVal,
    sexo: (rawSexo && rawSexo !== '0') ? rawSexo : (dep.sexo || ''),
    fotoUrl: dep.fotoUrl || '',
    fechaEvaluacion: fleFormatISO_(fleGetCell_(row, colMap, ['Fecha de Evaluación', 'Fecha Evaluación', 'Fecha Evaluacion'])),
    resultadoCm: fleToDec2_(fleGetCell_(row, colMap, ['Resultado (cm)', 'Resultado'])),
    percentilReferencia: rawPercentil,
    clasificacion: rawClasif,
    p50Cm: rawP50,
    diferenciaP50Cm: rawDifP50,
    whatsappDeportista: dep.whatsappDeportista || '',
    correoDeportista: dep.correoDeportista || '',
    nombreAcudiente: dep.nombreAcudiente || '',
    whatsappAcudiente: dep.whatsappAcudiente || '',
    correoAcudiente: dep.correoAcudiente || ''
  };
}

function fleReadAll_(ss) {
  var sh = fleGetSheet_(ss);
  if (!sh) throw new Error('No se encontró la hoja "Flexibilidad" en el libro.');
  var depInfo = fleReadDeportistasMap_(ss);
  var pesosMap = fleReadLatestPesosMap_(ss);
  var lastRow = sh.getLastRow();
  var lastCol = Math.max(sh.getLastColumn(), 17);
  if (lastRow < 4) {
    return { sh: sh, hdrIdx: 3, colMap: {}, registros: [], depInfo: depInfo, pesosMap: pesosMap, lastDataRow: 4 };
  }
  var values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  var hdrIdx = fleFindHeaderRowIndex_(values);
  var colMap = fleBuildColIndexMap_(values[hdrIdx]);
  var registros = [];
  var lastDataRow = hdrIdx + 1; // 1-based header row

  for (var r = hdrIdx + 1; r < values.length; r++) {
    var rec = fleRowToObject_(values[r], colMap, r + 1, depInfo.byNuip, pesosMap);
    if (rec) {
      registros.push(rec);
      lastDataRow = r + 1;
    }
  }
  return {
    sh: sh,
    hdrIdx: hdrIdx,
    colMap: colMap,
    registros: registros,
    depInfo: depInfo,
    pesosMap: pesosMap,
    lastDataRow: lastDataRow
  };
}

/**
 * Bootstrap del módulo Flexibilidad (GET action=fleBootstrap).
 */
function getFlexibilidadBootstrap() {
  try {
    var ss = SpreadsheetApp.openById(fleGetProp_('ST_SPREADSHEET_ID'));
    var info = fleReadAll_(ss);
    var deportistas = info.depInfo.list.map(function (d) {
      var p = info.pesosMap[d.nuip] || {};
      return {
        nuip: d.nuip,
        deportistas: d.deportistas,
        equipo: d.equipo,
        posicionPrincipal: d.posicionPrincipal,
        fechaNacimiento: d.fechaNacimiento,
        edad: d.edadDecimal,
        pesoKg: p.pesoKg !== undefined ? p.pesoKg : '',
        tallaCm: p.tallaCm !== undefined ? p.tallaCm : '',
        sexo: d.sexo,
        fotoUrl: d.fotoUrl,
        whatsappDeportista: d.whatsappDeportista,
        correoDeportista: d.correoDeportista,
        nombreAcudiente: d.nombreAcudiente,
        whatsappAcudiente: d.whatsappAcudiente,
        correoAcudiente: d.correoAcudiente
      };
    });
    var wabaConfigured = Boolean(
      PropertiesService.getScriptProperties().getProperty('ST_WABA_PHONE_ID') &&
      PropertiesService.getScriptProperties().getProperty('ST_WABA_TOKEN')
    );
    return {
      status: 'ok',
      ok: true,
      message: 'Datos de Flexibilidad cargados correctamente.',
      data: {
        equipos: info.depInfo.equipos,
        deportistas: deportistas,
        registros: info.registros,
        nextCodigo: fleNextCode_(info.registros),
        wabaConfigured: wabaConfigured
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  }
}

/**
 * Escribe únicamente las columnas editables en la fila destino respetando TODAS las celdas con fórmula.
 * - Siempre escribe NUIP, Codigo, Fecha de Evaluación, Resultado (cm) si no tienen fórmula.
 * - Solo escribe Percentil de referencia si la celda destino NO tiene una fórmula activa y se envió un valor.
 */
function fleWriteEditableCells_(sh, rowNumber, colMap, payload, codigo) {
  var lastCol = Math.max(sh.getLastColumn(), 17);
  var existingFormulas = sh.getRange(rowNumber, 1, 1, lastCol).getFormulas()[0];

  function writeIfEditable(aliases, value) {
    var idx = fleFindColIdx_(colMap, aliases);
    if (idx < 0) return;
    if (existingFormulas[idx] && String(existingFormulas[idx]).charAt(0) === '=') {
      return; // Respetar fórmula activa en la hoja
    }
    sh.getRange(rowNumber, idx + 1).setValue(value);
  }

  writeIfEditable(['NUIP'], fleNormNuip_(payload.nuip));
  writeIfEditable(['Codigo', 'Código', 'Cod Evaluación', 'Cod Evaluacion'], codigo);
  writeIfEditable(['Fecha de Evaluación', 'Fecha Evaluación', 'Fecha Evaluacion'], fleParseDate_(payload.fechaEvaluacion));
  writeIfEditable(['Resultado (cm)', 'Resultado'], fleToDec2_(payload.resultadoCm));

  if (payload.percentilReferencia !== undefined && String(payload.percentilReferencia).trim() !== '') {
    writeIfEditable(['Percentil de referencia', 'Percentil de Referencia', 'Percentil'], String(payload.percentilReferencia).trim());
  }
}

/**
 * Copia fórmulas de la fila de referencia (primera fila de datos) a la nueva fila si las celdas de fórmula están vacías.
 */
function fleEnsureRowFormulas_(sh, templateRow, targetRow) {
  if (targetRow <= templateRow) return;
  var lastCol = Math.max(sh.getLastColumn(), 17);
  var tplFormulas = sh.getRange(templateRow, 1, 1, lastCol).getFormulas()[0];
  var curFormulas = sh.getRange(targetRow, 1, 1, lastCol).getFormulas()[0];
  for (var c = 0; c < lastCol; c++) {
    if (tplFormulas[c] && !curFormulas[c]) {
      sh.getRange(templateRow, c + 1).copyTo(sh.getRange(targetRow, c + 1), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
    }
  }
}

/**
 * Guarda una nueva evaluación de Flexibilidad (POST action=fleGuardar).
 */
function guardarFlexibilidad(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (!payload) throw new Error('Payload vacío.');
    var nuip = fleNormNuip_(payload.nuip);
    if (!nuip) throw new Error('El campo NUIP es obligatorio.');
    if (!payload.fechaEvaluacion) throw new Error('La Fecha Evaluación es obligatoria.');
    if (payload.resultadoCm === '' || payload.resultadoCm === null || payload.resultadoCm === undefined) {
      throw new Error('El campo Resultado (cm) es obligatorio.');
    }

    var ss = SpreadsheetApp.openById(fleGetProp_('ST_SPREADSHEET_ID'));
    var info = fleReadAll_(ss);
    if (!info.depInfo.byNuip[nuip]) {
      return { status: 'error', ok: false, message: 'No se Encuentra Registrado', data: null };
    }

    var codigo = fleNextCode_(info.registros);
    var templateRow = info.hdrIdx + 2; // Primera fila de datos (Fila 5)
    var targetRow = Math.max(info.lastDataRow + 1, templateRow);

    // Si la fila destino contiene una nota suelta (ej. fila 10 con texto en Col C sin NUIP), insertar antes
    var targetValCheck = info.sh.getRange(targetRow, 1, 1, Math.max(info.sh.getLastColumn(), 17)).getValues()[0];
    var hasStrayText = targetValCheck.some(function (v) { return String(v || '').trim() !== ''; });
    if (hasStrayText) {
      info.sh.insertRowBefore(targetRow);
    }

    fleEnsureRowFormulas_(info.sh, templateRow, targetRow);
    fleWriteEditableCells_(info.sh, targetRow, info.colMap, payload, codigo);
    SpreadsheetApp.flush();

    var freshRow = info.sh.getRange(targetRow, 1, 1, Math.max(info.sh.getLastColumn(), 17)).getValues()[0];
    var savedRec = fleRowToObject_(freshRow, info.colMap, targetRow, info.depInfo.byNuip, info.pesosMap);
    var refreshed = fleReadAll_(ss);

    return {
      status: 'ok',
      ok: true,
      message: 'Evaluación de Flexibilidad guardada correctamente (' + codigo + ').',
      data: {
        registro: savedRec,
        registros: refreshed.registros,
        nextCodigo: fleNextCode_(refreshed.registros)
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Edita una evaluación de Flexibilidad existente por código y/o número de fila (POST action=fleEditar).
 */
function editarFlexibilidadPorCodigo(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (!payload || !payload.codEvaluacion) throw new Error('Código de evaluación requerido para editar.');
    var nuip = fleNormNuip_(payload.nuip);
    if (!nuip) throw new Error('El campo NUIP es obligatorio.');

    var ss = SpreadsheetApp.openById(fleGetProp_('ST_SPREADSHEET_ID'));
    var info = fleReadAll_(ss);
    if (!info.depInfo.byNuip[nuip]) {
      return { status: 'error', ok: false, message: 'No se Encuentra Registrado', data: null };
    }

    var target = null;
    var reqRowNum = Number(payload.rowNumber || 0);
    if (reqRowNum > info.hdrIdx + 1) {
      target = info.registros.find(function (r) {
        return r.rowNumber === reqRowNum && r.codEvaluacion === payload.codEvaluacion;
      }) || null;
    }
    if (!target) {
      target = info.registros.find(function (r) {
        return r.codEvaluacion === payload.codEvaluacion;
      }) || null;
    }
    if (!target) {
      throw new Error('No se encontró la evaluación ' + payload.codEvaluacion + ' en la hoja Flexibilidad.');
    }

    fleWriteEditableCells_(info.sh, target.rowNumber, info.colMap, payload, target.codEvaluacion);
    SpreadsheetApp.flush();

    var freshRow = info.sh.getRange(target.rowNumber, 1, 1, Math.max(info.sh.getLastColumn(), 17)).getValues()[0];
    var updatedRec = fleRowToObject_(freshRow, info.colMap, target.rowNumber, info.depInfo.byNuip, info.pesosMap);
    var refreshed = fleReadAll_(ss);

    return {
      status: 'ok',
      ok: true,
      message: 'Evaluación ' + target.codEvaluacion + ' actualizada correctamente.',
      data: {
        registro: updatedRec,
        registros: refreshed.registros,
        nextCodigo: fleNextCode_(refreshed.registros)
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Elimina una evaluación de Flexibilidad por código y/o número de fila (POST action=fleEliminar).
 */
function eliminarFlexibilidadPorCodigo(codEvaluacion, rowNumber) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var cod = String(codEvaluacion || '').trim();
    if (!cod) throw new Error('Código de evaluación requerido para eliminar.');

    var ss = SpreadsheetApp.openById(fleGetProp_('ST_SPREADSHEET_ID'));
    var info = fleReadAll_(ss);
    var reqRowNum = Number(rowNumber || 0);
    var target = null;
    if (reqRowNum > info.hdrIdx + 1) {
      target = info.registros.find(function (r) {
        return r.rowNumber === reqRowNum && r.codEvaluacion === cod;
      }) || null;
    }
    if (!target) {
      target = info.registros.find(function (r) {
        return r.codEvaluacion === cod;
      }) || null;
    }
    if (!target) {
      throw new Error('No se encontró el registro ' + cod + ' para eliminar.');
    }

    info.sh.deleteRow(target.rowNumber);
    SpreadsheetApp.flush();

    var refreshed = fleReadAll_(ss);
    return {
      status: 'ok',
      ok: true,
      message: 'Evaluación ' + cod + ' eliminada correctamente.',
      data: {
        codEvaluacion: cod,
        registros: refreshed.registros,
        nextCodigo: fleNextCode_(refreshed.registros)
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function fleEscHtml_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function fleClasifColors_(clasif) {
  var v = String(clasif || '').trim().toLowerCase();
  if (v === 'muy alto' || v === '≥p95') return { bg: '#D1FAE5', fg: '#047857', bd: '#059669' };
  if (v === 'alto' || v === 'p75–p95' || v === 'p75-p95') return { bg: '#DCFCE7', fg: '#15803D', bd: '#16A34A' };
  if (v === 'intermedio' || v === 'p50–p75' || v === 'p25–p50') return { bg: '#FEF3C7', fg: '#B45309', bd: '#D97706' };
  if (v === 'bajo' || v === 'p5–p25' || v === 'p5-p25') return { bg: '#FFEDD5', fg: '#C2410C', bd: '#EA580C' };
  if (v === 'muy bajo' || v === '<p5') return { bg: '#FEE2E2', fg: '#B91C1C', bd: '#DC2626' };
  return { bg: '#E0F2FE', fg: '#144382', bd: '#0284C7' };
}

function fleBuildPdfHtml_(rec, club) {
  var primary = (club && club.primary) || '#144382';
  var accent = (club && club.accent) || '#0284C7';
  var clubName = (club && club.name) || 'SoccerTraining — SPORTACADEMY V4.1';
  var clubMotto = (club && club.motto) || 'Informe de Evaluación de Flexibilidad (Sit and Reach)';
  var logoHtml = (club && club.logo)
    ? '<img src="' + fleEscHtml_(club.logo) + '" style="width:52px;height:52px;border-radius:10px;object-fit:contain;background:#fff;padding:3px;" />'
    : '<div style="width:52px;height:52px;border-radius:10px;background:#fff;color:' + primary + ';display:flex;align-items:center;justify-content:center;font-weight:800;font-size:18px;">ST</div>';

  var fotoHtml = rec.fotoUrl
    ? '<img src="' + fleEscHtml_(rec.fotoUrl) + '" style="width:78px;height:78px;border-radius:50%;object-fit:cover;border:3px solid ' + primary + ';" />'
    : '<div style="width:78px;height:78px;border-radius:50%;background:#E0F2FE;color:' + primary + ';display:flex;align-items:center;justify-content:center;font-weight:800;font-size:24px;border:3px solid ' + primary + ';">' + fleEscHtml_((rec.deportistas || 'D').charAt(0).toUpperCase()) + '</div>';

  var cCol = fleClasifColors_(rec.clasificacion);
  var pCol = fleClasifColors_(rec.percentilReferencia);

  return '<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"/>'
    + '<style>'
    + '@page { size: letter portrait; margin: 14mm; }'
    + 'body { font-family: Arial, Helvetica, sans-serif; color: #0F172A; margin: 0; font-size: 12px; }'
    + '.hdr { background: ' + primary + '; color: #fff; padding: 14px 18px; border-radius: 10px; display: flex; justify-content: space-between; align-items: center; }'
    + '.hdr-left { display: flex; align-items: center; gap: 12px; }'
    + '.hdr h1 { margin: 0; font-size: 16px; letter-spacing: .3px; }'
    + '.hdr p { margin: 2px 0 0; font-size: 11px; opacity: .9; }'
    + '.code-pill { background: #fff; color: ' + primary + '; font-weight: 800; padding: 6px 12px; border-radius: 999px; font-size: 12px; }'
    + '.card { border: 1px solid #BAE6FD; border-radius: 10px; padding: 14px; margin-top: 14px; background: #fff; }'
    + '.sec-title { font-size: 13px; font-weight: 800; color: ' + primary + '; margin: 0 0 10px; border-bottom: 2px solid #E0F2FE; padding-bottom: 5px; }'
    + '.athlete-row { display: flex; align-items: center; gap: 16px; }'
    + '.grid { width: 100%; border-collapse: collapse; }'
    + '.grid td { padding: 6px 8px; vertical-align: top; }'
    + '.lbl { font-size: 10px; color: #475569; text-transform: uppercase; font-weight: 700; display: block; }'
    + '.val { font-size: 12.5px; color: #0F172A; font-weight: 700; margin-top: 2px; }'
    + '.kpi-row { display: flex; gap: 12px; margin-top: 10px; }'
    + '.kpi { flex: 1; border-radius: 10px; padding: 12px; text-align: center; border: 1.5px solid #BAE6FD; background: #F0F7FF; }'
    + '.kpi .k-lbl { font-size: 10px; text-transform: uppercase; font-weight: 700; color: #334155; }'
    + '.kpi .k-val { font-size: 20px; font-weight: 800; margin-top: 4px; color: ' + primary + '; }'
    + '.footer { margin-top: 18px; text-align: center; font-size: 10px; color: #64748B; border-top: 1px solid #E0F2FE; padding-top: 8px; }'
    + '</style></head><body>'
    + '<div class="hdr">'
    +   '<div class="hdr-left">' + logoHtml + '<div><h1>' + fleEscHtml_(clubName) + '</h1><p>' + fleEscHtml_(clubMotto) + '</p></div></div>'
    +   '<div class="code-pill">' + fleEscHtml_(rec.codEvaluacion || 'FLE') + '</div>'
    + '</div>'
    + '<div class="card">'
    +   '<div class="sec-title">Datos Deportivos</div>'
    +   '<div class="athlete-row">' + fotoHtml
    +     '<table class="grid">'
    +       '<tr><td><span class="lbl">Deportista</span><div class="val">' + fleEscHtml_(rec.deportistas) + '</div></td>'
    +           '<td><span class="lbl">Equipo</span><div class="val">' + fleEscHtml_(rec.equipo) + '</div></td>'
    +           '<td><span class="lbl">NUIP</span><div class="val">' + fleEscHtml_(rec.nuip) + '</div></td></tr>'
    +       '<tr><td><span class="lbl">Posición Principal</span><div class="val">' + fleEscHtml_(rec.posicionPrincipal || '—') + '</div></td>'
    +           '<td><span class="lbl">Fecha Nacimiento / Edad</span><div class="val">' + fleEscHtml_(rec.fechaNacimiento || '—') + ' (' + fleEscHtml_(rec.edad !== '' ? rec.edad + ' años' : '—') + ')</div></td>'
    +           '<td><span class="lbl">Sexo</span><div class="val">' + fleEscHtml_(rec.sexo || '—') + '</div></td></tr>'
    +       '<tr><td><span class="lbl">Peso (kg)</span><div class="val">' + fleEscHtml_(rec.pesoKg !== '' ? rec.pesoKg + ' kg' : '—') + '</div></td>'
    +           '<td><span class="lbl">Talla (Cm)</span><div class="val">' + fleEscHtml_(rec.tallaCm !== '' ? rec.tallaCm + ' cm' : '—') + '</div></td>'
    +           '<td><span class="lbl">Fecha Evaluación</span><div class="val">' + fleEscHtml_(rec.fechaEvaluacion || '—') + '</div></td></tr>'
    +     '</table>'
    +   '</div>'
    + '</div>'
    + '<div class="card">'
    +   '<div class="sec-title">Resultados — Test de Flexibilidad (Sit and Reach)</div>'
    +   '<div class="kpi-row">'
    +     '<div class="kpi"><div class="k-lbl">Resultado (cm)</div><div class="k-val">' + fleEscHtml_(rec.resultadoCm !== '' ? rec.resultadoCm + ' cm' : '—') + '</div></div>'
    +     '<div class="kpi" style="background:' + pCol.bg + ';border-color:' + pCol.bd + ';"><div class="k-lbl" style="color:' + pCol.fg + ';">Percentil de Referencia</div><div class="k-val" style="color:' + pCol.fg + ';">' + fleEscHtml_(rec.percentilReferencia || '—') + '</div></div>'
    +     '<div class="kpi" style="background:' + cCol.bg + ';border-color:' + cCol.bd + ';"><div class="k-lbl" style="color:' + cCol.fg + ';">Clasificación</div><div class="k-val" style="color:' + cCol.fg + ';">' + fleEscHtml_(rec.clasificacion || '—') + '</div></div>'
    +   '</div>'
    +   (rec.p50Cm !== '' && rec.p50Cm !== undefined
          ? '<div style="margin-top:12px;padding:10px 12px;border-radius:8px;background:#F8FAFC;border:1px solid #E0F2FE;font-size:11.5px;color:#334155;">'
            + '<strong>Referencia P50 (cm):</strong> ' + fleEscHtml_(rec.p50Cm) + ' cm &nbsp;|&nbsp; '
            + '<strong>Diferencia con P50:</strong> ' + fleEscHtml_(rec.diferenciaP50Cm !== '' ? (Number(rec.diferenciaP50Cm) >= 0 ? '+' + rec.diferenciaP50Cm : rec.diferenciaP50Cm) + ' cm' : '—')
            + '</div>'
          : '')
    + '</div>'
    + '<div class="footer">Generado automáticamente por SoccerTraining PWA · ' + fleEscHtml_(clubName) + ' · ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') + '</div>'
    + '</body></html>';
}

/**
 * Genera el informe PDF de Flexibilidad y lo guarda en la carpeta Drive "Flexibilidad".
 */
function generarInformeFlexibilidadPdf(payload) {
  try {
    if (!payload || !payload.registro) throw new Error('Faltan los datos de la evaluación para generar el PDF.');
    var rec = payload.registro;
    var club = payload.club || {};
    var folderId = fleGetProp_('ST_FOLDER_FLEXIBILIDAD_ID');
    var folder = DriveApp.getFolderById(folderId);

    var html = fleBuildPdfHtml_(rec, club);
    var safeDep = String(rec.deportistas || 'Deportista').replace(/[^a-zA-Z0-9áéíóúÁÉÍÓÚñÑ _-]/g, '').trim();
    var safeCod = String(rec.codEvaluacion || 'FLE').replace(/[^a-zA-Z0-9_-]/g, '');
    var fileName = 'Flexibilidad_' + safeCod + '_' + safeDep.replace(/\s+/g, '_') + '.pdf';

    var blob = Utilities.newBlob(html, 'text/html', fileName + '.html').getAs('application/pdf').setName(fileName);
    var file = folder.createFile(blob);
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) {}

    return {
      status: 'ok',
      ok: true,
      message: 'Informe PDF de Flexibilidad generado en Drive.',
      data: {
        fileId: file.getId(),
        fileName: file.getName(),
        pdfUrl: file.getUrl(),
        downloadUrl: 'https://drive.google.com/uc?export=download&id=' + file.getId()
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  }
}

/**
 * Genera (o reutiliza) y envía el informe de Flexibilidad por Correo y/o WhatsApp Business (o enlace wa.me +57)
 * respetando de forma independiente cada canal (waAlumno, emailAlumno, waAcudiente, emailAcudiente).
 */
function enviarInformeFlexibilidad(payload) {
  try {
    if (!payload || !payload.registro) throw new Error('Faltan datos de la evaluación para enviar.');
    var rec = payload.registro;
    var club = payload.club || {};
    var clubName = (club && club.name) || 'SoccerTraining — SPORTACADEMY V4.1';

    var pdfData = payload.pdfInfo || null;
    if (!pdfData || !pdfData.fileId) {
      var pdfRes = generarInformeFlexibilidadPdf({ registro: rec, club: club });
      if (pdfRes.status !== 'ok') return pdfRes;
      pdfData = pdfRes.data;
    }

    var pdfFile = DriveApp.getFileById(pdfData.fileId);
    var pdfBlob = pdfFile.getAs(MimeType.PDF);
    var pdfUrl = pdfData.pdfUrl || pdfData.driveUrl || pdfFile.getUrl();

    // Soportar tanto el objeto explícito `canales` (estándar PWA) como compatibilidad `channels`/`recipients`
    var c = payload.canales || null;
    var ch = payload.channels || {};
    var rp = payload.recipients || {};
    var canales = c ? {
      waAlumno: !!c.waAlumno,
      emailAlumno: !!c.emailAlumno,
      waAcudiente: !!c.waAcudiente,
      emailAcudiente: !!c.emailAcudiente
    } : {
      waAlumno: !!(ch.whatsapp && rp.alumno),
      emailAlumno: !!(ch.email && rp.alumno),
      waAcudiente: !!(ch.whatsapp && rp.acudiente),
      emailAcudiente: !!(ch.email && rp.acudiente)
    };

    var customMsg = String(payload.message || '').trim();
    var subject = 'Informe Flexibilidad (Sit and Reach) — ' + (rec.deportistas || '') + ' (' + (rec.codEvaluacion || '') + ')';
    var resumenTxt = '🏋️ *' + clubName + '*\n'
      + '📋 *Informe de Flexibilidad (Sit and Reach)*\n'
      + '• Deportista: ' + (rec.deportistas || '—') + ' (' + (rec.equipo || '—') + ')\n'
      + '• Código: ' + (rec.codEvaluacion || '—') + ' | Fecha: ' + (rec.fechaEvaluacion || '—') + '\n'
      + '• Resultado: ' + (rec.resultadoCm !== '' && rec.resultadoCm !== undefined ? rec.resultadoCm + ' cm' : '—') + '\n'
      + '• Percentil de referencia: ' + (rec.percentilReferencia || '—') + '\n'
      + '• Clasificación: ' + (rec.clasificacion || '—') + '\n'
      + (customMsg ? '• Nota: ' + customMsg + '\n' : '')
      + '📄 Descargar PDF: ' + pdfUrl;

    var enviados = [];
    var sentEmails = [];
    var waLinks = [];
    var wabaSent = [];
    var errores = [];

    if (canales.emailAlumno && rec.correoDeportista) {
      try {
        MailApp.sendEmail({
          to: String(rec.correoDeportista).trim(),
          subject: subject,
          body: 'Hola ' + (rec.deportistas || '') + ',\n\nAdjuntamos tu informe de evaluación de Flexibilidad (Sit and Reach) (' + (rec.codEvaluacion || '') + ').\n\n'
            + '• Resultado: ' + (rec.resultadoCm !== '' ? rec.resultadoCm + ' cm' : '—') + '\n'
            + '• Percentil de referencia: ' + (rec.percentilReferencia || '—') + '\n'
            + '• Clasificación: ' + (rec.clasificacion || '—') + '\n'
            + (customMsg ? '\nNota del entrenador: ' + customMsg + '\n' : '')
            + '\nEnlace en Drive: ' + pdfUrl + '\n\nAtentamente,\n' + clubName,
          attachments: [pdfBlob]
        });
        sentEmails.push(rec.correoDeportista);
        enviados.push('Correo Alumno (' + rec.correoDeportista + ')');
      } catch (eAlu) {
        errores.push('Correo Alumno: ' + (eAlu.message || String(eAlu)));
      }
    }

    if (canales.emailAcudiente && rec.correoAcudiente) {
      try {
        MailApp.sendEmail({
          to: String(rec.correoAcudiente).trim(),
          subject: subject,
          body: 'Cordial saludo ' + (rec.nombreAcudiente || 'Acudiente') + ',\n\nAdjuntamos el informe de evaluación de Flexibilidad (Sit and Reach) de ' + (rec.deportistas || '') + ' (' + (rec.codEvaluacion || '') + ').\n\n'
            + '• Resultado: ' + (rec.resultadoCm !== '' ? rec.resultadoCm + ' cm' : '—') + '\n'
            + '• Percentil de referencia: ' + (rec.percentilReferencia || '—') + '\n'
            + '• Clasificación: ' + (rec.clasificacion || '—') + '\n'
            + (customMsg ? '\nNota del entrenador: ' + customMsg + '\n' : '')
            + '\nEnlace en Drive: ' + pdfUrl + '\n\nAtentamente,\n' + clubName,
          attachments: [pdfBlob]
        });
        sentEmails.push(rec.correoAcudiente);
        enviados.push('Correo Acudiente (' + rec.correoAcudiente + ')');
      } catch (eAcu) {
        errores.push('Correo Acudiente: ' + (eAcu.message || String(eAcu)));
      }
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
        try {
          var resp = UrlFetchApp.fetch('https://graph.facebook.com/v19.0/' + wabaPhoneId + '/messages', {
            method: 'post',
            contentType: 'application/json',
            headers: { Authorization: 'Bearer ' + wabaToken },
            payload: JSON.stringify({
              messaging_product: 'whatsapp',
              to: phone,
              type: 'text',
              text: { preview_url: true, body: resumenTxt }
            }),
            muteHttpExceptions: true
          });
          if (resp.getResponseCode() >= 200 && resp.getResponseCode() < 300) {
            wabaSent.push(phone);
            enviados.push('WhatsApp Business ' + label + ' (+' + phone + ')');
            return;
          }
        } catch (wErr) {}
      }
      var waUrl = 'https://wa.me/' + phone + '?text=' + encodeURIComponent(resumenTxt);
      waLinks.push({ label: label, role: label, phone: phone, url: waUrl });
      enviados.push('WhatsApp ' + label + ' (+' + phone + ')');
    }

    if (canales.waAlumno && rec.whatsappDeportista) {
      sendWa_('Alumno', rec.whatsappDeportista);
    }
    if (canales.waAcudiente && rec.whatsappAcudiente) {
      sendWa_('Acudiente', rec.whatsappAcudiente);
    }

    if (!enviados.length && errores.length) {
      return { status: 'error', ok: false, message: errores.join(' | '), data: null };
    }

    return {
      status: 'ok',
      ok: true,
      message: 'Enviado Correctamente',
      data: {
        pdf: pdfData,
        enviados: enviados,
        sentEmails: sentEmails,
        waLinks: waLinks,
        wabaSent: wabaSent,
        errores: errores
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  }
}
