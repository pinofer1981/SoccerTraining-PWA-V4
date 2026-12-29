/**
 * ============================================================================
 * SOCCERTRAINING PWA — FASE 2: SERVICIO DE FORMULARIO ANTROPOMETRÍA
 * Archivo: AntropometriaService.gs
 * Hoja principal: 🟢SoccerTraining → Antropometria
 * Hoja Carta PDF: 🟢SOMATOCARTAS → Somatocarta (B6:C6, B7:C7, B8:C8)
 * Carpeta Drive PDFs: Descarga Antropometria
 * Seguridad: IDs y credenciales gestionados mediante PropertiesService
 * Respuestas normalizadas: { status: 'ok' | 'error', message: string, data: any }
 * ============================================================================
 */

const ANT_DEFAULT_PROPS = {
  ST_SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  ST_SOMATOCARTAS_ID: '1sjfsWKfHsKCx7d0LqQTF0GgahenEqIe6VWBP37dI23E',
  ST_SOMATOCARTA_GID: '1587608365',
  ST_FOLDER_DESCARGA_ANTRO_ID: '1o_WYkcRsdGIxwF98SemNbx2cOMMcIYNa',
  ST_SHEET_ANTROPOMETRIA: 'Antropometria',
  ST_SHEET_DEPORTISTAS: 'Deportistas',
  ST_SHEET_CONFIG: 'Configuracion',
  ST_SHEET_SOMATOCARTA: 'Somatocarta'
};

/**
 * Ejecuta esta función UNA VEZ en Apps Script para inicializar los IDs seguros
 * en PropertiesService (y autorizar permisos de Sheets, Drive, MailApp y UrlFetchApp).
 */
function configurarPropiedadesAntropometria() {
  var props = PropertiesService.getScriptProperties();
  Object.keys(ANT_DEFAULT_PROPS).forEach(function (k) {
    if (!props.getProperty(k)) {
      props.setProperty(k, ANT_DEFAULT_PROPS[k]);
    }
  });
  return {
    status: 'ok',
    message: 'Propiedades de Antropometría configuradas correctamente en PropertiesService.',
    data: { configuredKeys: Object.keys(ANT_DEFAULT_PROPS) }
  };
}

/**
 * Permite al Propietario guardar credenciales opcionales de WhatsApp Business Cloud API
 * en PropertiesService sin exponerlas nunca en el navegador.
 */
function guardarConfigWhatsAppBusiness(phoneNumberId, accessToken) {
  try {
    var props = PropertiesService.getScriptProperties();
    props.setProperty('ST_WABA_PHONE_ID', String(phoneNumberId || '').trim());
    props.setProperty('ST_WABA_TOKEN', String(accessToken || '').trim());
    return {
      status: 'ok',
      message: 'Configuración de WhatsApp Business guardada de forma segura.',
      data: { wabaConfigured: Boolean(phoneNumberId && accessToken) }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

function antGetProp_(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val || ANT_DEFAULT_PROPS[key] || '';
}

function antNormHeader_(h) {
  return String(h || '').replace(/\s+/g, ' ').trim().toLowerCase();
}

function antNormNuip_(val) {
  var d = String(val === null || val === undefined ? '' : val).replace(/\D/g, '');
  if (!d) return '';
  return d.length < 10 ? d.padStart(10, '0') : d.slice(0, 10);
}

function antToInt_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = parseInt(Math.round(Number(s)), 10);
  return isNaN(n) ? '' : n;
}

function antToDec1_(val) {
  var s = String(val === null || val === undefined ? '' : val).replace(',', '.').trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? '' : Math.round(n * 10) / 10;
}

function antParseDate_(isoStr) {
  if (!isoStr) return '';
  if (Object.prototype.toString.call(isoStr) === '[object Date]') return isoStr;
  var s = String(isoStr).trim();
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  var m2 = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m2) return new Date(Number(m2[3]), Number(m2[2]) - 1, Number(m2[1]));
  return s;
}

function antFormatISO_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  return s;
}

function antExtractDriveId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  return m ? m[1] : '';
}

function antBuildColIndexMap_(headers) {
  var map = {};
  headers.forEach(function (h, idx) {
    var k = antNormHeader_(h);
    if (k && map[k] === undefined) map[k] = idx;
  });
  return map;
}

function antReadConfigList_(cfgData, headerName) {
  if (!cfgData || cfgData.length < 2) return [];
  var target = antNormHeader_(headerName);
  var colIdx = -1;
  for (var c = 0; c < cfgData[0].length; c++) {
    if (antNormHeader_(cfgData[0][c]) === target) {
      colIdx = c;
      break;
    }
  }
  if (colIdx === -1) return [];
  var seen = {};
  var out = [];
  for (var r = 1; r < cfgData.length; r++) {
    var v = String(cfgData[r][colIdx] || '').trim();
    if (v && !seen[v]) {
      seen[v] = true;
      out.push(v);
    }
  }
  return out;
}

function antComputeNextCodigo_(displayRows, codCol) {
  var maxNum = 0;
  for (var r = 1; r < displayRows.length; r++) {
    var c = String(displayRows[r][codCol] || '').trim().toUpperCase();
    var m = c.match(/^ANT(\d+)$/);
    if (m) {
      var n = parseInt(m[1], 10);
      if (n > maxNum) maxNum = n;
    }
  }
  return 'ANT' + String(maxNum + 1).padStart(4, '0');
}

function antFindLastDataRow_(displayRows, codCol, nuipCol) {
  var lastRow = 1;
  for (var r = displayRows.length - 1; r >= 1; r--) {
    var hasCod = codCol >= 0 && String(displayRows[r][codCol] || '').trim() !== '';
    var hasNuip = nuipCol >= 0 && String(displayRows[r][nuipCol] || '').trim() !== '';
    if (hasCod || hasNuip) {
      lastRow = r + 1;
      break;
    }
  }
  return lastRow;
}

/**
 * Carga inicial del módulo Antropometría:
 * - Catálogos reales desde Configuracion (Evaluador, Dias de Actividad, Periodo Entrenamiento)
 * - Mapa de deportistas desde hoja Deportistas (para buscar foto y contactos por NUIP)
 * - Evaluaciones existentes desde hoja Antropometria
 * - Siguiente código ANT####
 */
function getAntropometriaBootstrap() {
  try {
    var ss = SpreadsheetApp.openById(antGetProp_('ST_SPREADSHEET_ID'));
    var shAnt = ss.getSheetByName(antGetProp_('ST_SHEET_ANTROPOMETRIA'));
    var shDep = ss.getSheetByName(antGetProp_('ST_SHEET_DEPORTISTAS'));
    var shCfg = ss.getSheetByName(antGetProp_('ST_SHEET_CONFIG'));

    if (!shAnt) throw new Error('No se encontró la hoja "Antropometria".');

    // 1. Catálogos desde Configuracion (exactamente las validaciones de la tabla Antropometria)
    var cfgData = shCfg ? shCfg.getDataRange().getDisplayValues() : [];
    var evaluadores = antReadConfigList_(cfgData, 'Preparador Fisico');
    var diasActividad = antReadConfigList_(cfgData, 'Descripción');
    var periodos = antReadConfigList_(cfgData, 'Periodo de Entrenamiento');

    // 2. Índice de Deportistas por NUIP (Foto, Equipo, Posición, Fecha Nacimiento, Sexo, Contactos)
    var depByNuip = {};
    if (shDep) {
      var depRange = shDep.getDataRange();
      var depVals = depRange.getValues();
      var depDisp = depRange.getDisplayValues();
      var depMap = antBuildColIndexMap_(depDisp[0] || []);

      for (var d = 1; d < depDisp.length; d++) {
        var nuipD = antNormNuip_(depDisp[d][depMap['nuip']]);
        if (!nuipD) continue;
        var linkFoto = String(depDisp[d][depMap['link de foto']] || '').trim();
        var fileId = antExtractDriveId_(linkFoto);
        depByNuip[nuipD] = {
          nuip: nuipD,
          deportista: String(depDisp[d][depMap['deportistas']] || '').trim(),
          equipo: String(depDisp[d][depMap['equipo']] || '').trim(),
          posicion: String(depDisp[d][depMap['posición principal']] || '').trim(),
          fechaNacimiento: antFormatISO_(depVals[d][depMap['fecha nacimiento']]),
          edadDecimal: String(depDisp[d][depMap['edad decimal']] || '').trim(),
          sexo: String(depDisp[d][depMap['sexo']] || '').trim(),
          fotoPreviewUrl: fileId ? 'https://lh3.googleusercontent.com/d/' + fileId + '=w400' : '',
          fotoFileId: fileId,
          whatsappAlumno: String(depDisp[d][depMap['whatsaap deportista']] || '').replace(/\D/g, ''),
          correoAlumno: String(depDisp[d][depMap['correo electronico deportista']] || '').trim(),
          acudiente: String(depDisp[d][depMap['acudiente']] || '').trim(),
          whatsappAcudiente: String(depDisp[d][depMap['whatsaap acudiente']] || '').replace(/\D/g, ''),
          correoAcudiente: String(depDisp[d][depMap['correo electronico acudiente']] || '').trim()
        };
      }
    }

    // 3. Evaluaciones de la hoja Antropometria
    var antRange = shAnt.getDataRange();
    var antVals = antRange.getValues();
    var antDisp = antRange.getDisplayValues();
    var headers = antDisp[0] || [];
    var col = antBuildColIndexMap_(headers);

    var codCol = col['cod evaluación'];
    var evaluaciones = [];
    var equiposSet = {};

    for (var r = 1; r < antDisp.length; r++) {
      var cod = String(antDisp[r][codCol] || '').trim();
      var nuip = antNormNuip_(antDisp[r][col['nuip']]);
      if (!cod && !nuip) continue;

      var depInfo = depByNuip[nuip] || {};
      var eq = String(antDisp[r][col['equipo']] || depInfo.equipo || '').trim();
      if (eq) equiposSet[eq] = true;

      evaluaciones.push({
        rowNumber: r + 1,
        'Cod Evaluación': cod,
        'NUIP': nuip,
        'Deportistas': String(antDisp[r][col['deportistas']] || depInfo.deportista || '').trim(),
        'Equipo': eq,
        'Posición': String(antDisp[r][col['posición']] || depInfo.posicion || '').trim(),
        'Fecha de Nacimiento': antFormatISO_(antVals[r][col['fecha de nacimiento']]) || depInfo.fechaNacimiento || '',
        'Edad': String(antDisp[r][col['edad']] || depInfo.edadDecimal || '').trim(),
        'Sexo': String(antDisp[r][col['sexo']] || depInfo.sexo || '').trim(),
        'Fecha de Valoración': antFormatISO_(antVals[r][col['fecha de valoración']]),
        'Fecha de Valoración Display': String(antDisp[r][col['fecha de valoración']] || '').trim(),
        'Evaluador': String(antDisp[r][col['evaluador']] || '').trim(),
        'Dias de Actividad': String(antDisp[r][col['dias de actividad']] || '').trim(),
        'Periodo Entrenamiento': String(antDisp[r][col['periodo entrenamiento']] || '').trim(),
        'Talla(Cm)': String(antDisp[r][col['talla(cm)']] || '').trim(),
        'Talla (mt)': String(antDisp[r][col['talla (mt)']] || '').trim(),
        'Peso (Kg)': String(antDisp[r][col['peso (kg)']] || '').trim(),
        'Subescapular (mm)': String(antDisp[r][col['subescapular (mm)']] || '').trim(),
        'Tricipital (mm)': String(antDisp[r][col['tricipital (mm)']] || '').trim(),
        'Biceps (mm)': String(antDisp[r][col['biceps (mm)']] || '').trim(),
        'Supraespinal (mm)': String(antDisp[r][col['supraespinal (mm)']] || '').trim(),
        'Suprailiaco (mm)': String(antDisp[r][col['suprailiaco (mm)']] || '').trim(),
        'Abdominal (mm)': String(antDisp[r][col['abdominal (mm)']] || '').trim(),
        'Muslo Medio(mm)': String(antDisp[r][col['muslo medio(mm)']] || '').trim(),
        'Pantorrilla (mm)': String(antDisp[r][col['pantorrilla (mm)']] || '').trim(),
        'Biceps contraído (cm)': String(antDisp[r][col['biceps contraído (cm)']] || '').trim(),
        'Biceps relajado (cm)': String(antDisp[r][col['biceps relajado (cm)']] || '').trim(),
        'Antebrazo (cm)': String(antDisp[r][col['antebrazo (cm)']] || '').trim(),
        'Muñeca (cm)': String(antDisp[r][col['muñeca (cm)']] || '').trim(),
        'Pectoral (Cm)': String(antDisp[r][col['pectoral (cm)']] || '').trim(),
        'Cintura (cm)': String(antDisp[r][col['cintura (cm)']] || '').trim(),
        'Cadera (cm)': String(antDisp[r][col['cadera (cm)']] || '').trim(),
        'Muslo medio (cm)': String(antDisp[r][col['muslo medio (cm)']] || '').trim(),
        'Pantorrilla (cm)': String(antDisp[r][col['pantorrilla (cm)']] || '').trim(),
        'Tobillo (cm)': String(antDisp[r][col['tobillo (cm)']] || '').trim(),
        'Biep, Humero (cm)': String(antDisp[r][col['biep, humero (cm)']] || '').trim(),
        'Biestiloideo (cm)': String(antDisp[r][col['biestiloideo (cm)']] || '').trim(),
        'Biep, femur (cm)': String(antDisp[r][col['biep, femur (cm)']] || '').trim(),
        'Clasificación Somatotipo': String(antDisp[r][col['clasificación somatotipo']] || '').trim(),
        fotoPreviewUrl: depInfo.fotoPreviewUrl || '',
        fotoFileId: depInfo.fotoFileId || ''
      });
    }

    var props = PropertiesService.getScriptProperties();
    var wabaConfigured = Boolean(props.getProperty('ST_WABA_PHONE_ID') && props.getProperty('ST_WABA_TOKEN'));

    return {
      status: 'ok',
      message: 'Datos de Antropometría cargados correctamente.',
      data: {
        nextCodigo: antComputeNextCodigo_(antDisp, codCol),
        wabaConfigured: wabaConfigured,
        catalogs: {
          equipos: Object.keys(equiposSet).sort(),
          evaluadores: evaluadores.length ? evaluadores : ['Luis Fernando Pastrana', 'Manuel Simón Mora', 'Oswaldo Vergara', 'Santiago Velasquez', 'Aldair Vargas'],
          diasActividad: diasActividad.length ? diasActividad : ['Poco o ningún ejercicio', 'Ejercicio 1-3 días/semana', 'Ejercicio 3-5 días/semana', 'Ejercicio 6-7 días/semana', 'Entrenamiento alto rendimiento'],
          periodos: periodos.length ? periodos : ['Competitivo', 'Preparatorio', 'Transitorio', 'Control']
        },
        deportistasByNuip: depByNuip,
        evaluaciones: evaluaciones
      }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

/**
 * Busca un deportista por NUIP en Deportistas/Antropometria para autocompletar
 * la Sección 1 (solo lectura) y su Foto circular.
 */
function buscarDeportistaAntropometriaPorNuip(nuip) {
  try {
    var target = antNormNuip_(nuip);
    if (!target) {
      return { status: 'error', message: 'No se Encuentra Registrado', data: { found: false } };
    }
    var boot = getAntropometriaBootstrap();
    if (boot.status !== 'ok') return boot;
    var dep = boot.data.deportistasByNuip[target];
    if (!dep) {
      return { status: 'error', message: 'No se Encuentra Registrado', data: { found: false, nuip: target } };
    }
    return { status: 'ok', message: 'Deportista encontrado.', data: Object.assign({ found: true }, dep) };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}

/**
 * Escribe únicamente las columnas editables en la fila indicada de Antropometria,
 * preservando al 100% todas las columnas gestionadas por fórmulas de la tabla.
 */
function antWriteEditableFields_(sh, targetRow, colMap, payload, codigoParaInsertar) {
  var editableValues = {
    'nuip': Number(antNormNuip_(payload['NUIP'])),
    'fecha de valoración': antParseDate_(payload['Fecha de Valoración']),
    'evaluador': String(payload['Evaluador'] || '').trim(),
    'dias de actividad': String(payload['Dias de Actividad'] || '').trim(),
    'periodo entrenamiento': String(payload['Periodo Entrenamiento'] || '').trim(),
    'talla(cm)': antToInt_(payload['Talla(Cm)']),
    'peso (kg)': antToInt_(payload['Peso (Kg)']),
    'subescapular (mm)': antToInt_(payload['Subescapular (mm)']),
    'tricipital (mm)': antToInt_(payload['Tricipital (mm)']),
    'biceps (mm)': antToInt_(payload['Biceps (mm)']),
    'supraespinal (mm)': antToInt_(payload['Supraespinal (mm)']),
    'suprailiaco (mm)': antToInt_(payload['Suprailiaco (mm)']),
    'abdominal (mm)': antToInt_(payload['Abdominal (mm)']),
    'muslo medio(mm)': antToInt_(payload['Muslo Medio(mm)']),
    'pantorrilla (mm)': antToInt_(payload['Pantorrilla (mm)']),
    'biceps contraído (cm)': antToDec1_(payload['Biceps contraído (cm)']),
    'biceps relajado (cm)': antToDec1_(payload['Biceps relajado (cm)']),
    'antebrazo (cm)': antToDec1_(payload['Antebrazo (cm)']),
    'muñeca (cm)': antToDec1_(payload['Muñeca (cm)']),
    'pectoral (cm)': antToDec1_(payload['Pectoral (Cm)']),
    'cintura (cm)': antToDec1_(payload['Cintura (cm)']),
    'cadera (cm)': antToDec1_(payload['Cadera (cm)']),
    'muslo medio (cm)': antToDec1_(payload['Muslo medio (cm)']),
    'pantorrilla (cm)': antToDec1_(payload['Pantorrilla (cm)']),
    'tobillo (cm)': antToDec1_(payload['Tobillo (cm)']),
    'biep, humero (cm)': antToDec1_(payload['Biep, Humero (cm)']),
    'biestiloideo (cm)': antToDec1_(payload['Biestiloideo (cm)']),
    'biep, femur (cm)': antToDec1_(payload['Biep, femur (cm)'])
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
 * GUARDAR NUEVA EVALUACIÓN ANTROPOMÉTRICA
 * Inserta nueva fila debajo de la última fila real y pega SOLO los campos editables.
 */
function guardarAntropometria(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(antGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(antGetProp_('ST_SHEET_ANTROPOMETRIA'));
    var shDep = ss.getSheetByName(antGetProp_('ST_SHEET_DEPORTISTAS'));

    var nuipNorm = antNormNuip_(payload['NUIP']);
    if (!nuipNorm) {
      return { status: 'error', message: 'No se Encuentra Registrado', data: { code: 'NOT_FOUND' } };
    }

    // Verifica que el NUIP exista en Deportistas
    if (shDep) {
      var depDisp = shDep.getDataRange().getDisplayValues();
      var depMap = antBuildColIndexMap_(depDisp[0] || []);
      var exists = false;
      for (var d = 1; d < depDisp.length; d++) {
        if (antNormNuip_(depDisp[d][depMap['nuip']]) === nuipNorm) {
          exists = true;
          break;
        }
      }
      if (!exists) {
        return { status: 'error', message: 'No se Encuentra Registrado', data: { code: 'NOT_FOUND' } };
      }
    }

    var displayVals = sh.getDataRange().getDisplayValues();
    var headers = displayVals[0] || [];
    var colMap = antBuildColIndexMap_(headers);
    var codCol = colMap['cod evaluación'];
    var nuipCol = colMap['nuip'];

    var nextCodigo = antComputeNextCodigo_(displayVals, codCol);
    var lastDataRow = antFindLastDataRow_(displayVals, codCol, nuipCol);

    sh.insertRowAfter(lastDataRow);
    var targetRow = lastDataRow + 1;

    // Copia fórmulas de las columnas calculadas desde la última fila de la tabla si Google Sheets no las autopropagó
    try {
      sh.getRange(lastDataRow, 1, 1, headers.length).copyTo(
        sh.getRange(targetRow, 1, 1, headers.length),
        SpreadsheetApp.CopyPasteType.PASTE_FORMULA,
        false
      );
    } catch (e) {}

    antWriteEditableFields_(sh, targetRow, colMap, payload, nextCodigo);
    SpreadsheetApp.flush();

    return {
      status: 'ok',
      message: 'Guardado con Éxito',
      data: { codigo: nextCodigo, rowInserted: targetRow, nuip: nuipNorm }
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  } finally {
    lock.releaseLock();
  }
}

/**
 * GUARDAR EDICIÓN DE ANTROPOMETRÍA (búsqueda por Cod Evaluación)
 * Actualiza únicamente las columnas editables, preservando todas las fórmulas de la tabla.
 */
function editarAntropometriaPorCodigo(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var targetCod = String(payload['Cod Evaluación'] || '').trim().toUpperCase();
    if (!targetCod) {
      return { status: 'error', message: 'No se recibió un Cod Evaluación válido para editar.', data: null };
    }

    var ss = SpreadsheetApp.openById(antGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(antGetProp_('ST_SHEET_ANTROPOMETRIA'));
    var displayVals = sh.getDataRange().getDisplayValues();
    var headers = displayVals[0] || [];
    var colMap = antBuildColIndexMap_(headers);
    var codCol = colMap['cod evaluación'];

    var foundRow = -1;
    for (var r = 1; r < displayVals.length; r++) {
      if (String(displayVals[r][codCol] || '').trim().toUpperCase() === targetCod) {
        foundRow = r + 1;
        break;
      }
    }
    if (foundRow === -1) {
      return { status: 'error', message: 'No se encontró el registro ' + targetCod + ' en Antropometria.', data: null };
    }

    antWriteEditableFields_(sh, foundRow, colMap, payload, null);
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
 * ELIMINAR EVALUACIÓN ANTROPOMÉTRICA (búsqueda por Cod Evaluación)
 */
function eliminarAntropometriaPorCodigo(codEvaluacion) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var targetCod = String(codEvaluacion || '').trim().toUpperCase();
    if (!targetCod) {
      return { status: 'error', message: 'Selecciona una evaluación para eliminar.', data: null };
    }

    var ss = SpreadsheetApp.openById(antGetProp_('ST_SPREADSHEET_ID'));
    var sh = ss.getSheetByName(antGetProp_('ST_SHEET_ANTROPOMETRIA'));
    var displayVals = sh.getDataRange().getDisplayValues();
    var colMap = antBuildColIndexMap_(displayVals[0] || []);
    var codCol = colMap['cod evaluación'];

    var foundRow = -1;
    for (var r = 1; r < displayVals.length; r++) {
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

/**
 * Calcula el número serial de fecha/hora del sistema 1900 de Google Sheets
 * en la zona horaria del libro (requerido por printdate=true y printtime=true).
 */
function antComputeSheetsSerialTimestamp_(timeZone) {
  var tz = timeZone || 'America/Bogota';
  var parts = Utilities.formatDate(new Date(), tz, 'yyyy,MM,dd,HH,mm,ss').split(',');
  var localAsUtcMs = Date.UTC(
    Number(parts[0]),
    Number(parts[1]) - 1,
    Number(parts[2]),
    Number(parts[3]),
    Number(parts[4]),
    Number(parts[5])
  );
  var epoch1900Ms = Date.UTC(1899, 11, 30, 0, 0, 0);
  return ((localAsUtcMs - epoch1900Ms) / 86400000).toFixed(6);
}

/**
 * Construye la URL de exportación PDF de la hoja Somatocarta en Tamaño Carta Vertical
 * optimizada para garantizar CERO gráficos cortados en Página 1 y 2:
 * - Hoja actual (gid) · Tamaño Carta (8.5 × 11 in) · Orientación Vertical
 * - Escala: scale=2 (Ajustar al ancho ~92%, multipágina)
 * - Márgenes Estrechos: 0.20 in arriba/abajo, 0.25 in izq/der (+2.8 cm extra útiles en Página 1)
 * - Sin encabezados/pies redundantes de Google (se conserva el encabezado corporativo inmovilizado fzr=true)
 * - Sin cuadrícula · Sin notas · Orden: Abajo → Derecha · Alineación: Centro / Arriba
 */
function antBuildSomatocartaPdfExportUrl_(somId, somGid) {
  var params = [
    'format=pdf',
    'gid=' + encodeURIComponent(somGid),
    'size=letter',
    'portrait=true',
    'scale=2',
    'top_margin=0.20',
    'bottom_margin=0.20',
    'left_margin=0.25',
    'right_margin=0.25',
    'gridlines=false',
    'printnotes=false',
    'pageorder=1',
    'horizontal_alignment=CENTER',
    'vertical_alignment=TOP',
    'pagenumbers=false',
    'printtitle=false',
    'sheetnames=false',
    'fzr=true',
    'fzc=false'
  ];

  return 'https://docs.google.com/spreadsheets/d/' + somId + '/export?' + params.join('&');
}

/**
 * CARTA ANTROPOMÉTRICA:
 * 1. Escribe Equipo (B6:C6), Deportistas (B7:C7) y Cod Evaluación (B8:C8) en 🟢SOMATOCARTAS → Somatocarta.
 * 2. Ajusta temporalmente la fila vacía 61 (entre gráficos de Somatotipo y Clasificación Somatotipo)
 *    para garantizar un salto de página limpio sin cortar jamás los gráficos de Página 1 ni la tabla de Página 2,
 *    y restaura la altura original de la fila 61 en finally para dejar la hoja 100% intacta.
 * 3. Exporta la hoja Somatocarta en PDF Carta Vertical con nombre "<Cod Evaluación> - <Deportistas>.pdf".
 * 4. Guarda copia en la carpeta Drive "Descarga Antropometria" y devuelve Base64 + enlace Drive.
 */
function generarCartaAntropometricaPdf(params) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  var shSom = null;
  var origRow61Height = null;
  try {
    var equipo = String(params.equipo || '').trim();
    var deportista = String(params.deportista || '').trim();
    var codEval = String(params.codEvaluacion || '').trim();
    if (!equipo || !deportista || !codEval) {
      return { status: 'error', message: 'Faltan Equipo, Deportistas o Cod Evaluación para generar la Carta.', data: null };
    }

    var somId = antGetProp_('ST_SOMATOCARTAS_ID');
    var somGid = antGetProp_('ST_SOMATOCARTA_GID');
    var somSs = SpreadsheetApp.openById(somId);
    shSom = somSs.getSheetByName(antGetProp_('ST_SHEET_SOMATOCARTA'));
    if (!shSom) throw new Error('No se encontró la hoja "Somatocarta" en 🟢SOMATOCARTAS.');

    // Escribir en B6:C6, B7:C7, B8:C8 (esquina superior izquierda de cada rango combinado)
    shSom.getRange('B6').setValue(equipo);
    shSom.getRange('B7').setValue(deportista);
    shSom.getRange('B8').setValue(codEval);

    // Respiro temporal en la fila vacía 61 (justo entre los gráficos de Somatotipo y Clasificación en fila 62)
    // para que el salto de página caiga limpio y jamás queden gráficos mochos en Página 1.
    try {
      origRow61Height = shSom.getRowHeight(61);
      shSom.setRowHeight(61, 110);
    } catch (rowErr) {
      origRow61Height = null;
    }

    SpreadsheetApp.flush();
    Utilities.sleep(1200); // Permite recalcular gráficos y fórmulas en Somatocarta

    var token = ScriptApp.getOAuthToken();
    var exportUrl = antBuildSomatocartaPdfExportUrl_(somId, somGid);

    var resp = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    });

    if (resp.getResponseCode() !== 200) {
      throw new Error('Error exportando PDF de Somatocarta (HTTP ' + resp.getResponseCode() + ').');
    }

    var safeFileName = (codEval + ' - ' + deportista).replace(/[\\/:*?"<>|]/g, '').trim() + '.pdf';
    var pdfBlob = resp.getBlob().setName(safeFileName);

    var folder = DriveApp.getFolderById(antGetProp_('ST_FOLDER_DESCARGA_ANTRO_ID'));
    var existing = folder.getFilesByName(safeFileName);
    while (existing.hasNext()) {
      existing.next().setTrashed(true);
    }
    var driveFile = folder.createFile(pdfBlob);
    driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return {
      status: 'ok',
      message: 'Carta Antropométrica generada (Carta Vertical · Sin cortes) y guardada en Drive.',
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
    // Restaura la altura original de la fila 61 para dejar la hoja Somatocarta 100% intacta
    if (shSom && origRow61Height !== null) {
      try {
        shSom.setRowHeight(61, origRow61Height);
        SpreadsheetApp.flush();
      } catch (restoreErr) {}
    }
    lock.releaseLock();
  }
}

/**
 * Envía la Carta Antropométrica generada por Correo Electrónico (adjuntando PDF)
 * y/o por WhatsApp Business Cloud API si está configurado; de lo contrario retorna
 * los enlaces directos wa.me listos para abrir desde el WhatsApp del usuario.
 */
function enviarCartaAntropometrica(req) {
  try {
    var fileId = String(req.fileId || '').trim();
    var driveUrl = String(req.driveUrl || '').trim();
    var deportista = String(req.deportista || '').trim();
    var codEval = String(req.codEvaluacion || '').trim();
    var clubNombre = String(req.clubNombre || 'SoccerTraining').trim();
    var file = fileId ? DriveApp.getFileById(fileId) : null;
    var pdfBlob = file ? file.getBlob() : null;

    var msgTexto =
      'Hola, compartimos la Carta Antropométrica (' + codEval + ') de ' + deportista +
      ' — ' + clubNombre + '.\nDescargar PDF: ' + driveUrl;

    var resultados = { emailsEnviados: [], whatsappBusinessEnviados: [], whatsappLinks: [] };

    // 1. Envíos por Correo Electrónico (desde el correo del usuario del aplicativo)
    var emails = [];
    if (req.sendEmailAlumno && req.correoAlumno) emails.push({ rol: 'Alumno', email: req.correoAlumno });
    if (req.sendEmailAcudiente && req.correoAcudiente) emails.push({ rol: 'Acudiente', email: req.correoAcudiente });

    emails.forEach(function (item) {
      var opts = {
        name: clubNombre,
        htmlBody:
          '<p>Cordial saludo,</p>' +
          '<p>Adjuntamos la <strong>Carta Antropométrica (' + codEval + ')</strong> correspondiente al deportista <strong>' + deportista + '</strong>.</p>' +
          '<p>También puedes consultarla en línea aquí: <a href="' + driveUrl + '">Abrir Carta Antropométrica PDF</a>.</p>' +
          '<p>Atentamente,<br><strong>' + clubNombre + '</strong></p>'
      };
      if (pdfBlob) opts.attachments = [pdfBlob];
      MailApp.sendEmail(item.email, 'Carta Antropométrica ' + codEval + ' — ' + deportista, msgTexto, opts);
      resultados.emailsEnviados.push(item.rol + ': ' + item.email);
    });

    // 2. Envíos por WhatsApp (Business API si está configurado, o enlace directo wa.me)
    var props = PropertiesService.getScriptProperties();
    var wabaPhoneId = props.getProperty('ST_WABA_PHONE_ID') || '';
    var wabaToken = props.getProperty('ST_WABA_TOKEN') || '';
    var waTargets = [];
    if (req.sendWaAlumno && req.whatsappAlumno) waTargets.push({ rol: 'Alumno', phone: String(req.whatsappAlumno).replace(/\D/g, '') });
    if (req.sendWaAcudiente && req.whatsappAcudiente) waTargets.push({ rol: 'Acudiente', phone: String(req.whatsappAcudiente).replace(/\D/g, '') });

    waTargets.forEach(function (t) {
      if (wabaPhoneId && wabaToken && req.useWaba !== false) {
        var waRes = UrlFetchApp.fetch('https://graph.facebook.com/v19.0/' + wabaPhoneId + '/messages', {
          method: 'post',
          contentType: 'application/json',
          headers: { Authorization: 'Bearer ' + wabaToken },
          payload: JSON.stringify({
            messaging_product: 'whatsapp',
            to: t.phone,
            type: 'text',
            text: { body: msgTexto }
          }),
          muteHttpExceptions: true
        });
        if (waRes.getResponseCode() >= 200 && waRes.getResponseCode() < 300) {
          resultados.whatsappBusinessEnviados.push(t.rol + ': +' + t.phone);
        } else {
          resultados.whatsappLinks.push({
            rol: t.rol,
            url: 'https://wa.me/' + t.phone + '?text=' + encodeURIComponent(msgTexto)
          });
        }
      } else {
        resultados.whatsappLinks.push({
          rol: t.rol,
          url: 'https://wa.me/' + t.phone + '?text=' + encodeURIComponent(msgTexto)
        });
      }
    });

    return {
      status: 'ok',
      message: 'Enviado Correctamente',
      data: resultados
    };
  } catch (err) {
    return { status: 'error', message: err.message || String(err), data: null };
  }
}
