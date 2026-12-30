/**
 * ============================================================================
 * SOCCERTRAINING PWA — FASE 2 (EVALUACIÓN 02/09): CONTROL PESO / TALLA
 * Archivo: PesoTallaService.gs
 * Hoja destino: 🟢SoccerTraining → "Control Peso" (Tabla Pesos, gid=2135712767)
 * Seguridad: IDs y credenciales gestionados con PropertiesService (nunca en cliente)
 * Respuestas normalizadas: { status: 'ok' | 'error', message: string, data: any }
 * ============================================================================
 */

const CPT_DEFAULT_PROPS = {
  ST_SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  ST_SHEET_PESOS: 'Control Peso',
  ST_SHEET_DEPORTISTAS: 'Deportistas',
  ST_SHEET_ANTROPOMETRIA: 'Antropometria',
  ST_CPT_PREFIX: 'CPT'
};

/**
 * Ejecuta esta función UNA SOLA VEZ desde el editor de Google Apps Script (▶ Ejecutar)
 * para registrar las propiedades del módulo Control Peso / Talla en PropertiesService.
 */
function configurarPropiedadesPesoTalla() {
  try {
    var props = PropertiesService.getScriptProperties();
    var current = props.getProperties();
    var toSet = {};
    Object.keys(CPT_DEFAULT_PROPS).forEach(function (k) {
      if (!current[k]) toSet[k] = CPT_DEFAULT_PROPS[k];
    });
    if (Object.keys(toSet).length) {
      props.setProperties(toSet, false);
    }
    var ss = SpreadsheetApp.openById(cptGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(cptGetProp_('ST_SHEET_PESOS'));
    return {
      status: 'ok',
      message: 'Propiedades de Control Peso / Talla configuradas correctamente.',
      data: {
        spreadsheet: ss.getName(),
        sheetPesos: sh ? sh.getName() : 'No encontrada'
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

function cptGetProp_(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val || CPT_DEFAULT_PROPS[key] || '';
}

function cptNormHeader_(h) {
  return String(h || '')
    .replace(/\r?\n/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function cptNormNuip_(val) {
  var d = String(val === null || val === undefined ? '' : val).replace(/\D/g, '');
  if (!d) return '';
  return d.length < 10 ? d.padStart(10, '0') : d.slice(0, 10);
}

function cptToInt_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Math.round(Number(s));
  return isNaN(n) ? '' : n;
}

function cptToDec2_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n * 100) / 100;
}

function cptParseDate_(isoStr) {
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

function cptFormatISO_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  return s;
}

function cptExtractDriveId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  return m ? m[1] : '';
}

function cptBuildColIndexMap_(headers) {
  var map = {};
  (headers || []).forEach(function (h, idx) {
    var k = cptNormHeader_(h);
    if (k && map[k] === undefined) map[k] = idx;
  });
  return map;
}

function cptComputeNextCodigo_(displayVals, codCol) {
  var prefix = cptGetProp_('ST_CPT_PREFIX') || 'CPT';
  var rx = new RegExp('^' + prefix + '(\\d+)$', 'i');
  var maxNum = 0;
  for (var r = 1; r < displayVals.length; r++) {
    var code = String(displayVals[r][codCol] || '').trim().toUpperCase();
    var m = code.match(rx);
    if (m) {
      var n = parseInt(m[1], 10);
      if (n > maxNum) maxNum = n;
    }
  }
  return prefix + String(maxNum + 1).padStart(4, '0');
}

function cptFindLastDataRow_(displayVals, codCol, nuipCol) {
  var last = 1;
  for (var r = displayVals.length - 1; r >= 1; r--) {
    var hasCod = codCol !== undefined && String(displayVals[r][codCol] || '').trim() !== '';
    var hasNuip = nuipCol !== undefined && String(displayVals[r][nuipCol] || '').trim() !== '';
    if (hasCod || hasNuip) {
      last = r + 1;
      break;
    }
  }
  return last;
}

/**
 * Carga inicial del módulo Control Peso / Talla:
 * - Lee la hoja "Control Peso" (Tabla Pesos)
 * - Enriquece con "Deportistas" (foto, posición, nacimiento, edad, sexo, contactos)
 * - Enriquece con "Antropometria" (Clasificación Somatotipo por Ref Antropometrica o último por NUIP)
 */
function getPesoTallaBootstrap() {
  try {
    var ss = SpreadsheetApp.openById(cptGetProp_('ST_SPREADSHEET_ID'));
    var shPesos = ss.getSheetByName(cptGetProp_('ST_SHEET_PESOS'));
    var shDep = ss.getSheetByName(cptGetProp_('ST_SHEET_DEPORTISTAS'));
    var shAnt = ss.getSheetByName(cptGetProp_('ST_SHEET_ANTROPOMETRIA'));

    if (!shPesos) throw new Error('No se encontró la hoja "' + cptGetProp_('ST_SHEET_PESOS') + '".');
    if (!shDep) throw new Error('No se encontró la hoja "' + cptGetProp_('ST_SHEET_DEPORTISTAS') + '".');

    // 1. Índice de deportistas por NUIP
    var depRange = shDep.getDataRange();
    var depVals = depRange.getValues();
    var depDisp = depRange.getDisplayValues();
    var depMap = cptBuildColIndexMap_(depDisp[0] || []);

    var deportistasByNuip = {};
    var equiposSet = {};
    for (var d = 1; d < depDisp.length; d++) {
      var nuipKey = cptNormNuip_(depDisp[d][depMap['nuip']]);
      if (!nuipKey) continue;
      var eq = String(depDisp[d][depMap['equipo']] || '').trim();
      if (eq) equiposSet[eq] = true;
      var linkFoto = String(depDisp[d][depMap['link de foto']] || '').trim();
      var fileId = cptExtractDriveId_(linkFoto);
      deportistasByNuip[nuipKey] = {
        nuip: nuipKey,
        deportista: String(depDisp[d][depMap['deportistas']] || '').trim(),
        equipo: eq,
        posicion: String(depDisp[d][depMap['posición principal']] || '').trim(),
        fechaNacimiento: cptFormatISO_(depVals[d][depMap['fecha nacimiento']]),
        edad: String(depDisp[d][depMap['edad decimal']] || '').trim(),
        sexo: String(depDisp[d][depMap['sexo']] || '').trim(),
        fotoFileId: fileId,
        fotoPreviewUrl: fileId ? 'https://lh3.googleusercontent.com/d/' + fileId + '=w400' : '',
        whatsappAlumno: String(depDisp[d][depMap['whatsaap deportista']] || '').replace(/\D/g, ''),
        correoAlumno: String(depDisp[d][depMap['correo electronico deportista']] || '').trim(),
        whatsappAcudiente: String(depDisp[d][depMap['whatsaap acudiente']] || '').replace(/\D/g, ''),
        correoAcudiente: String(depDisp[d][depMap['correo electronico acudiente']] || '').trim()
      };
    }

    // 2. Índice de Clasificación Somatotipo desde Antropometria (por Cod Evaluación y último por NUIP)
    var somatoByRef = {};
    var somatoByNuip = {};
    if (shAnt) {
      var antDisp = shAnt.getDataRange().getDisplayValues();
      var antMap = cptBuildColIndexMap_(antDisp[0] || []);
      var refCol = antMap['cod evaluación'];
      var antNuipCol = antMap['nuip'];
      var somCol = antMap['clasificación somatotipo'];
      if (somCol !== undefined) {
        for (var a = 1; a < antDisp.length; a++) {
          var somVal = String(antDisp[a][somCol] || '').trim();
          if (!somVal) continue;
          if (refCol !== undefined) {
            var refKey = String(antDisp[a][refCol] || '').trim().toUpperCase();
            if (refKey) somatoByRef[refKey] = somVal;
          }
          if (antNuipCol !== undefined) {
            var aNuip = cptNormNuip_(antDisp[a][antNuipCol]);
            if (aNuip) somatoByNuip[aNuip] = somVal;
          }
        }
      }
    }

    // 3. Lectura de evaluaciones en "Control Peso" (Tabla Pesos)
    var pRange = shPesos.getDataRange();
    var pVals = pRange.getValues();
    var pDisp = pRange.getDisplayValues();
    var pMap = cptBuildColIndexMap_(pDisp[0] || []);

    var evaluaciones = [];
    for (var r = 1; r < pDisp.length; r++) {
      var rowD = pDisp[r];
      var rowV = pVals[r];
      var cod = pMap['cod evaluación'] !== undefined ? String(rowD[pMap['cod evaluación']] || '').trim() : '';
      var nuip = pMap['nuip'] !== undefined ? cptNormNuip_(rowD[pMap['nuip']]) : '';
      if (!cod && !nuip) continue;

      var depInfo = deportistasByNuip[nuip] || {};
      var eqVal = (pMap['equipo'] !== undefined ? String(rowD[pMap['equipo']] || '').trim() : '') || depInfo.equipo || '';
      if (eqVal) equiposSet[eqVal] = true;

      var refAnt = pMap['ref antropometrica'] !== undefined ? String(rowD[pMap['ref antropometrica']] || '').trim().toUpperCase() : '';
      var clasifSomato = (refAnt && somatoByRef[refAnt]) || somatoByNuip[nuip] || '';

      evaluaciones.push({
        rowNumber: r + 1,
        'Cod Evaluación': cod,
        'NUIP': nuip,
        'Deportistas': (pMap['deportistas'] !== undefined ? String(rowD[pMap['deportistas']] || '').trim() : '') || depInfo.deportista || '',
        'Equipo': eqVal,
        'Posición': depInfo.posicion || '',
        'Fecha de Nacimiento': depInfo.fechaNacimiento || '',
        'Edad': depInfo.edad || '',
        'Sexo': depInfo.sexo || '',
        'Ref Antropometrica': refAnt,
        'Fecha de Evaluación': pMap['fecha de evaluación'] !== undefined ? cptFormatISO_(rowV[pMap['fecha de evaluación']]) : '',
        'Peso (kg)': pMap['peso (kg)'] !== undefined ? String(rowD[pMap['peso (kg)']] || '').trim() : '',
        'Talla (Cm)': pMap['talla (cm)'] !== undefined ? String(rowD[pMap['talla (cm)']] || '').trim() : '',
        'Talla (Mt)': pMap['talla (mt)'] !== undefined ? String(rowD[pMap['talla (mt)']] || '').trim() : '',
        'IMC': pMap['imc'] !== undefined ? String(rowD[pMap['imc']] || '').trim() : '',
        'Clasificación IMC Actual': pMap['clasificación imc actual'] !== undefined ? String(rowD[pMap['clasificación imc actual']] || '').trim() : '',
        'Peso ideal Comp,C Kg': pMap['peso ideal comp,c kg'] !== undefined ? String(rowD[pMap['peso ideal comp,c kg']] || '').trim() : '',
        'Desviación Talla (Cm)': pMap['desviación talla (cm)'] !== undefined ? String(rowD[pMap['desviación talla (cm)']] || '').trim() : '',
        'Desviación Peso (Kg)': pMap['desviación peso (kg)'] !== undefined ? String(rowD[pMap['desviación peso (kg)']] || '').trim() : '',
        'Clasificación Somatotipo': clasifSomato,
        fotoFileId: depInfo.fotoFileId || '',
        fotoPreviewUrl: depInfo.fotoPreviewUrl || ''
      });
    }

    var props = PropertiesService.getScriptProperties();
    var wabaConfigured = Boolean(props.getProperty('ST_WABA_PHONE_ID') && props.getProperty('ST_WABA_TOKEN'));

    return {
      status: 'ok',
      message: 'Datos de Control Peso / Talla cargados correctamente.',
      data: {
        nextCodigo: cptComputeNextCodigo_(pDisp, pMap['cod evaluación']),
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
 * Escribe ÚNICAMENTE las columnas editables en "Control Peso" (Tabla Pesos),
 * preservando al 100% las 10 columnas gestionadas por fórmulas de la tabla
 * (Equipo, Deportistas, Ref Antropometrica, IMC, Clasificación IMC Actual,
 * Peso ideal Comp,C Kg, IMC Antropometria, Percentil Estandar Talla, Desviación Talla y Peso).
 */
function cptWriteEditableFields_(sh, targetRow, colMap, payload, codigoParaInsertar) {
  var editableValues = {
    'nuip': Number(cptNormNuip_(payload['NUIP'])),
    'fecha de evaluación': cptParseDate_(payload['Fecha de Evaluación']),
    'peso (kg)': cptToDec2_(payload['Peso (kg)']),
    'talla (cm)': cptToInt_(payload['Talla (Cm)']),
    'talla (mt)': cptToDec2_(payload['Talla (Mt)'])
  };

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
 * GUARDAR NUEVO CONTROL DE PESO / TALLA
 * Inserta o usa la siguiente fila debajo del último registro real, copia fórmulas/formato
 * y escribe SOLO las columnas editables (sin tocar nunca IMC, Clasificación IMC ni datos del deportista).
 */
function guardarPesoTalla(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(cptGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(cptGetProp_('ST_SHEET_PESOS'));
    var shDep = ss.getSheetByName(cptGetProp_('ST_SHEET_DEPORTISTAS'));
    if (!sh) throw new Error('No se encontró la hoja "' + cptGetProp_('ST_SHEET_PESOS') + '".');

    var nuipNorm = cptNormNuip_(payload['NUIP']);
    if (!nuipNorm) {
      return { status: 'error', message: 'El campo NUIP es obligatorio.', data: null };
    }

    // Verifica que el NUIP exista en Deportistas
    var depDisp = shDep.getDataRange().getDisplayValues();
    var depMap = cptBuildColIndexMap_(depDisp[0] || []);
    var exists = false;
    for (var d = 1; d < depDisp.length; d++) {
      if (cptNormNuip_(depDisp[d][depMap['nuip']]) === nuipNorm) {
        exists = true;
        break;
      }
    }
    if (!exists) {
      return { status: 'error', message: 'No se Encuentra Registrado', data: { notFound: true } };
    }

    var displayVals = sh.getDataRange().getDisplayValues();
    var colMap = cptBuildColIndexMap_(displayVals[0] || []);
    var codCol = colMap['cod evaluación'];
    var nuipCol = colMap['nuip'];
    var nextCod = cptComputeNextCodigo_(displayVals, codCol);
    var lastDataRow = cptFindLastDataRow_(displayVals, codCol, nuipCol);

    sh.insertRowAfter(lastDataRow);
    var targetRow = lastDataRow + 1;
    var numCols = (displayVals[0] || []).length;

    // Copia formato, validaciones y fórmulas de la fila superior para mantener las columnas calculadas intactas
    var srcRange = sh.getRange(lastDataRow, 1, 1, numCols);
    var dstRange = sh.getRange(targetRow, 1, 1, numCols);
    try {
      srcRange.copyTo(dstRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      srcRange.copyTo(dstRange, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
      srcRange.copyTo(dstRange, SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
    } catch (cpErr) {}

    // Escribe SOLO las columnas editables + Cod Evaluación
    cptWriteEditableFields_(sh, targetRow, colMap, payload, nextCod);
    SpreadsheetApp.flush();

    var imcVal = colMap['imc'] !== undefined ? sh.getRange(targetRow, colMap['imc'] + 1).getDisplayValue() : '';
    var clasifVal = colMap['clasificación imc actual'] !== undefined
      ? sh.getRange(targetRow, colMap['clasificación imc actual'] + 1).getDisplayValue() : '';

    return {
      status: 'ok',
      message: 'Guardado con Éxito',
      data: {
        codigo: nextCod,
        rowInserted: targetRow,
        imc: imcVal,
        clasificacionImc: clasifVal
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  } finally {
    lock.releaseLock();
  }
}

/**
 * EDITAR CONTROL DE PESO / TALLA POR COD EVALUACIÓN
 * Actualiza únicamente las columnas editables, preservando Cod Evaluación y las fórmulas de la tabla.
 */
function editarPesoTallaPorCodigo(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var targetCod = String(payload['Cod Evaluación'] || payload.codEvaluacion || '').trim().toUpperCase();
    if (!targetCod) {
      return { status: 'error', message: 'No se indicó un Cod Evaluación válido para editar.', data: null };
    }

    var ss = SpreadsheetApp.openById(cptGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(cptGetProp_('ST_SHEET_PESOS'));
    var displayVals = sh.getDataRange().getDisplayValues();
    var colMap = cptBuildColIndexMap_(displayVals[0] || []);
    var codCol = colMap['cod evaluación'];

    var foundRow = -1;
    for (var r = 1; r < displayVals.length; r++) {
      if (String(displayVals[r][codCol] || '').trim().toUpperCase() === targetCod) {
        foundRow = r + 1;
        break;
      }
    }
    if (foundRow === -1) {
      return { status: 'error', message: 'No se encontró el registro ' + targetCod + '.', data: null };
    }

    cptWriteEditableFields_(sh, foundRow, colMap, payload, null);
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
 * ELIMINAR CONTROL DE PESO / TALLA POR COD EVALUACIÓN
 */
function eliminarPesoTallaPorCodigo(codEvaluacion) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var targetCod = String(codEvaluacion || '').trim().toUpperCase();
    if (!targetCod) {
      return { status: 'error', message: 'Selecciona un registro para eliminar.', data: null };
    }

    var ss = SpreadsheetApp.openById(cptGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(cptGetProp_('ST_SHEET_PESOS'));
    var displayVals = sh.getDataRange().getDisplayValues();
    var colMap = cptBuildColIndexMap_(displayVals[0] || []);
    var codCol = colMap['cod evaluación'];

    var foundRow = -1;
    for (var r = 1; r < displayVals.length; r++) {
      if (String(displayVals[r][codCol] || '').trim().toUpperCase() === targetCod) {
        foundRow = r + 1;
        break;
      }
    }
    if (foundRow === -1) {
      return { status: 'error', message: 'No se encontró el registro ' + targetCod + '.', data: null };
    }

    sh.deleteRow(foundRow);
    SpreadsheetApp.flush();

    return {
      status: 'ok',
      message: 'Registro ' + targetCod + ' eliminado correctamente.',
      data: { codigo: targetCod }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Normaliza un número de WhatsApp asegurando el prefijo de país (+57 por defecto si son 10 dígitos).
 */
function cptFormatWhatsAppDigits_(raw) {
  var digits = String(raw || '').replace(/\D/g, '');
  if (!digits) return '';
  if (digits.length === 10) return '57' + digits;
  return digits;
}

/**
 * ENVIAR INFORME DE CONTROL PESO / TALLA
 * Envía el resumen del control al Correo Electrónico y/o WhatsApp del Alumno y/o Acudiente por separado.
 * Usa WhatsApp Business Cloud API si está configurado en PropertiesService; de lo contrario retorna
 * los enlaces directos wa.me listos para abrir desde el WhatsApp del usuario.
 */
function enviarInformePesoTalla(req) {
  try {
    var clubNombre = String(req.clubNombre || 'SoccerTraining').trim();
    var codEval = String(req.codEvaluacion || '').trim();
    var deportista = String(req.deportista || '').trim();
    var equipo = String(req.equipo || '').trim();
    var fecha = String(req.fechaEvaluacion || '').trim();
    var peso = String(req.pesoKg || '').trim();
    var tallaCm = String(req.tallaCm || '').trim();
    var tallaMt = String(req.tallaMt || '').trim();
    var imc = String(req.imc || '—').trim();
    var clasifImc = String(req.clasificacionImc || '—').trim();

    var msgTexto =
      'Hola! Compartimos el informe de *Control Peso / Talla* de *' + deportista + '* (' + equipo + ').\n\n' +
      '• Código: ' + codEval + '\n' +
      '• Fecha: ' + (fecha || 'Actual') + '\n' +
      '• Peso: ' + peso + ' kg\n' +
      '• Talla: ' + tallaCm + ' cm (' + tallaMt + ' m)\n' +
      '• IMC: ' + imc + '\n' +
      '• Clasificación IMC: ' + clasifImc + '\n\n' +
      '— ' + clubNombre;

    var htmlBody =
      '<div style="font-family:Roboto,Arial,sans-serif;max-width:560px;margin:0 auto;border:1px solid #DBE4F0;border-radius:12px;overflow:hidden;">' +
        '<div style="background:#0B2249;color:#FFFFFF;padding:16px 20px;border-bottom:3px solid #0284C7;">' +
          '<h2 style="margin:0;font-size:18px;">' + clubNombre + '</h2>' +
          '<p style="margin:4px 0 0;font-size:13px;opacity:0.85;">Informe de Control Peso / Talla · ' + codEval + '</p>' +
        '</div>' +
        '<div style="padding:18px 20px;color:#0F172A;font-size:14px;">' +
          '<p style="margin:0 0 12px;">Resultados registrados para <strong>' + deportista + '</strong> (' + equipo + '):</p>' +
          '<table style="width:100%;border-collapse:collapse;font-size:13px;">' +
            '<tr><td style="padding:7px;border-bottom:1px solid #E2E8F0;color:#475569;">Fecha de Evaluación</td><td style="padding:7px;border-bottom:1px solid #E2E8F0;font-weight:700;">' + (fecha || 'Actual') + '</td></tr>' +
            '<tr><td style="padding:7px;border-bottom:1px solid #E2E8F0;color:#475569;">Peso (kg)</td><td style="padding:7px;border-bottom:1px solid #E2E8F0;font-weight:700;">' + peso + ' kg</td></tr>' +
            '<tr><td style="padding:7px;border-bottom:1px solid #E2E8F0;color:#475569;">Talla</td><td style="padding:7px;border-bottom:1px solid #E2E8F0;font-weight:700;">' + tallaCm + ' cm (' + tallaMt + ' m)</td></tr>' +
            '<tr><td style="padding:7px;border-bottom:1px solid #E2E8F0;color:#475569;">IMC</td><td style="padding:7px;border-bottom:1px solid #E2E8F0;font-weight:700;">' + imc + '</td></tr>' +
            '<tr><td style="padding:7px;color:#475569;">Clasificación IMC Actual</td><td style="padding:7px;font-weight:700;color:#166534;">' + clasifImc + '</td></tr>' +
          '</table>' +
        '</div>' +
      '</div>';

    var report = { emailsSent: [], whatsappBusinessSent: [], whatsappLinks: [] };

    // 1. Correos electrónicos seleccionados (Alumno / Acudiente por separado)
    var emailTargets = [];
    if (req.sendEmailAlumno && req.correoAlumno) emailTargets.push({ label: 'Alumno', email: String(req.correoAlumno).trim() });
    if (req.sendEmailAcudiente && req.correoAcudiente) emailTargets.push({ label: 'Acudiente', email: String(req.correoAcudiente).trim() });

    emailTargets.forEach(function (t) {
      MailApp.sendEmail({
        to: t.email,
        subject: 'Control Peso / Talla (' + codEval + ') — ' + deportista,
        body: msgTexto,
        htmlBody: htmlBody
      });
      report.emailsSent.push(t.label + ': ' + t.email);
    });

    // 2. WhatsApp seleccionados (WhatsApp Business Cloud API si configurado, o wa.me con prefijo +57)
    var waTargets = [];
    if (req.sendWaAlumno && req.whatsappAlumno) waTargets.push({ label: 'Alumno', phone: cptFormatWhatsAppDigits_(req.whatsappAlumno) });
    if (req.sendWaAcudiente && req.whatsappAcudiente) waTargets.push({ label: 'Acudiente', phone: cptFormatWhatsAppDigits_(req.whatsappAcudiente) });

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
