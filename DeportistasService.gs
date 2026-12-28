/**
 * ============================================================================
 * SOCCERTRAINING PWA — FASE 1: SERVICIO DE GESTIÓN DEPORTISTAS
 * Archivo: DeportistasService.gs
 * Libro destino: 🟢SoccerTraining (Hoja: Deportistas / Catálogos: Configuracion)
 * ============================================================================
 */

const ST_CONFIG = {
  SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  SHEET_DEPORTISTAS: 'Deportistas',
  SHEET_CONFIG: 'Configuracion',
  FOLDER_FOTOS_ID: '10T-0iGAX2wWjRJbq9Klrj2vufeYGY-OJ',
  FOLDER_DOCS_ID: '1SBUbvxDkdPnitEaBT8TiM2II5KcHD1NF',
  CODE_PREFIX: 'ACE'
};

/**
 * Mapa de alias para garantizar compatibilidad exacta con los encabezados reales
 * de la hoja "Deportistas" en 🟢SoccerTraining sin renombrar ninguna columna.
 */
const ST_HEADER_ALIASES = {
  'Valoración Física': 'Valoración Fisica',
  'Valoración Sicológica': 'Valoración Sicológia',
  'Correo Electronico': 'Correo Electronico Acudiente'
};

/**
 * Obtiene el libro activo o abre por ID si el script es independiente.
 */
function stGetSpreadsheet_() {
  try {
    var active = SpreadsheetApp.getActiveSpreadsheet();
    if (active && active.getId() === ST_CONFIG.SPREADSHEET_ID) return active;
  } catch (e) {}
  return SpreadsheetApp.openById(ST_CONFIG.SPREADSHEET_ID);
}

/**
 * Normaliza un NUIP a 10 dígitos rellenando con ceros a la izquierda.
 */
function stNormalizeNuip_(val) {
  var digits = String(val === null || val === undefined ? '' : val).replace(/\D/g, '');
  if (!digits) return '';
  return digits.length < 10 ? digits.padStart(10, '0') : digits.slice(0, 10);
}

/**
 * Formatea texto en Nombre Propio respetando tildes en español.
 */
function stToProperCase_(str) {
  return String(str || '')
    .trim()
    .replace(/\s+/g, ' ')
    .toLowerCase()
    .replace(/(^|\s)([a-záéíóúüñ])/g, function (m, space, ch) {
      return space + ch.toUpperCase();
    });
}

/**
 * Formatea fecha para input HTML YYYY-MM-DD.
 */
function stFormatDateISO_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  // Soporta dd/mm/yyyy
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) {
    return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  }
  return s;
}

/**
 * Lee una columna única de la hoja Configuracion por su encabezado exacto.
 */
function stReadConfigColumn_(cfgData, headerName) {
  if (!cfgData || cfgData.length < 2) return [];
  var headers = cfgData[0];
  var colIdx = -1;
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i] || '').trim().toLowerCase() === headerName.toLowerCase()) {
      colIdx = i;
      break;
    }
  }
  if (colIdx === -1) return [];
  var seen = {};
  var result = [];
  for (var r = 1; r < cfgData.length; r++) {
    var v = String(cfgData[r][colIdx] || '').trim();
    if (v && !seen[v]) {
      seen[v] = true;
      result.push(v);
    }
  }
  return result;
}

/**
 * Lee una columna de Configuracion preservando el texto exacto de la celda
 * (necesario para reglas de validación de Tablas Estructuradas como =Posiciones[Posición]).
 */
function stReadConfigColumnExact_(cfgData, headerName) {
  if (!cfgData || cfgData.length < 2) return [];
  var headers = cfgData[0];
  var colIdx = -1;
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i] || '').trim().toLowerCase() === headerName.toLowerCase()) {
      colIdx = i;
      break;
    }
  }
  if (colIdx === -1) return [];
  var seen = {};
  var result = [];
  for (var r = 1; r < cfgData.length; r++) {
    var raw = String(cfgData[r][colIdx] || '');
    var key = raw.trim();
    if (key && !seen[key]) {
      seen[key] = true;
      result.push(raw);
    }
  }
  return result;
}

/**
 * Calcula el siguiente código autonumérico ACE0001..ACE9999.
 */
function stComputeNextCodigo_(rows, codigoColIdx) {
  var maxNum = 0;
  for (var r = 1; r < rows.length; r++) {
    var code = String(rows[r][codigoColIdx] || '').trim().toUpperCase();
    var match = code.match(/^ACE(\d+)$/);
    if (match) {
      var n = parseInt(match[1], 10);
      if (n > maxNum) maxNum = n;
    }
  }
  return ST_CONFIG.CODE_PREFIX + String(maxNum + 1).padStart(4, '0');
}

/**
 * Verifica si el usuario en sesión es el propietario del libro.
 */
function stIsOwnerUser_() {
  try {
    var ss = stGetSpreadsheet_();
    var file = DriveApp.getFileById(ss.getId());
    var ownerEmail = file.getOwner() ? file.getOwner().getEmail().toLowerCase() : '';
    var activeEmail = (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').toLowerCase();
    return Boolean(ownerEmail && activeEmail && ownerEmail === activeEmail);
  } catch (e) {
    return true;
  }
}

/**
 * Extrae el ID de archivo de Google Drive desde cualquier URL de Drive.
 */
function stExtractDriveFileId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  return m ? m[1] : '';
}

/**
 * Genera URL directa de imagen visible en <img> para archivos compartidos en Google Drive.
 */
function stBuildDrivePreviewUrl_(fileId) {
  return fileId ? 'https://lh3.googleusercontent.com/d/' + fileId + '=w400' : '';
}

/**
 * Inserta una imagen real dentro de la celda de la columna Foto (sin pegar texto de link).
 */
function stSetCellImage_(sh, row, col, fileId, altTitle) {
  if (!fileId || col < 1) return;
  var imgUrl = stBuildDrivePreviewUrl_(fileId);
  var cell = sh.getRange(row, col);
  try {
    if (typeof SpreadsheetApp.newCellImage === 'function') {
      var cellImg = SpreadsheetApp.newCellImage()
        .setSourceUrl(imgUrl)
        .setAltTextTitle(String(altTitle || 'Foto Deportista'))
        .build();
      cell.setValue(cellImg);
      return;
    }
  } catch (e) {}
  // Respaldo: función nativa =IMAGE() que también renderiza la imagen en la celda (nunca texto plano)
  cell.setFormula('=IMAGE("' + imgUrl + '")');
}

/**
 * Escribe una fila completa respetando los encabezados SIN sobrescribir la columna
 * Edad Decimal (calculada por la tabla Deportistas) ni pegar texto en la columna Foto.
 */
function stWriteRowPreservingAutoCols_(sh, targetRow, headers, rowArray, skipColsZeroBased) {
  var skipMap = {};
  (skipColsZeroBased || []).forEach(function (idx) {
    if (idx >= 0) skipMap[idx] = true;
  });

  var start = 0;
  while (start < headers.length) {
    if (skipMap[start]) {
      start++;
      continue;
    }
    var end = start;
    while (end < headers.length && !skipMap[end]) {
      end++;
    }
    var slice = rowArray.slice(start, end);
    sh.getRange(targetRow, start + 1, 1, slice.length).setValues([slice]);
    start = end;
  }
}

/**
 * Carga inicial del módulo Gestión Deportistas:
 * catálogos desde Configuracion, lista de deportistas, acudientes y siguiente código.
 */
function getDeportistasBootstrap() {
  var ss = stGetSpreadsheet_();
  var shDep = ss.getSheetByName(ST_CONFIG.SHEET_DEPORTISTAS);
  var shCfg = ss.getSheetByName(ST_CONFIG.SHEET_CONFIG);

  if (!shDep) throw new Error('No se encontró la hoja "' + ST_CONFIG.SHEET_DEPORTISTAS + '".');

  var depRange = shDep.getDataRange();
  var depValues = depRange.getValues();
  var depDisplay = depRange.getDisplayValues();
  var headers = depValues[0] || [];

  var colMap = {};
  headers.forEach(function (h, idx) {
    colMap[String(h || '').trim()] = idx;
  });

  var cfgData = shCfg ? shCfg.getDataRange().getDisplayValues() : [];

  var equiposCfg = stReadConfigColumn_(cfgData, 'Categorias');
  var perfiles = stReadConfigColumn_(cfgData, 'Perfil');
  var posiciones = stReadConfigColumnExact_(cfgData, 'Posición');
  var estados = stReadConfigColumn_(cfgData, 'Estado');
  var grados = stReadConfigColumn_(cfgData, 'Grado');

  var equipoSet = {};
  equiposCfg.forEach(function (e) { equipoSet[e] = true; });
  var equiposTablaSet = {};
  var acudienteSet = {};
  var deportistas = [];

  for (var r = 1; r < depValues.length; r++) {
    var row = depValues[r];
    var disp = depDisplay[r];
    var nombre = String(disp[colMap['Deportistas']] || '').trim();
    var nuipRaw = disp[colMap['NUIP']];
    if (!nombre && !nuipRaw) continue;

    var eq = String(disp[colMap['Equipo']] || '').trim();
    if (eq) {
      equipoSet[eq] = true;
      equiposTablaSet[eq] = true;
    }

    var acud = String(disp[colMap['Acudiente']] || '').trim();
    if (acud) acudienteSet[acud] = true;

    var linkFotoVal = String(disp[colMap['Link de foto']] || '').trim();
    var fotoFileId = stExtractDriveFileId_(linkFotoVal) || stExtractDriveFileId_(disp[colMap['Foto']]);
    var fotoPreviewUrl = stBuildDrivePreviewUrl_(fotoFileId);

    deportistas.push({
      rowNumber: r + 1,
      'Codigo': String(disp[colMap['Codigo']] || '').trim(),
      'Equipo': eq,
      'Deportistas': nombre,
      'NUIP': stNormalizeNuip_(nuipRaw),
      'Fecha Nacimiento': stFormatDateISO_(row[colMap['Fecha Nacimiento']]),
      'Edad Decimal': String(disp[colMap['Edad Decimal']] || '').trim(),
      'Estado': String(disp[colMap['Estado']] || '').trim(),
      'Jugador Proyección': String(disp[colMap['Jugador Proyección']] || '').trim(),
      'Foto': fotoPreviewUrl,
      'fotoPreviewUrl': fotoPreviewUrl,
      'fotoFileId': fotoFileId,
      'Link de foto': linkFotoVal,
      'Whatsaap Deportista': String(disp[colMap['Whatsaap Deportista']] || '').replace(/\D/g, ''),
      'Correo Electronico Deportista': String(disp[colMap['Correo Electronico Deportista']] || '').trim(),
      'Instagram': String(disp[colMap['Instagram']] || '').trim(),
      'Dorsal': String(disp[colMap['Dorsal']] || '').trim(),
      'Perfil Dominante': String(disp[colMap['Perfil Dominante']] || '').trim(),
      'Posición Principal': String(disp[colMap['Posición Principal']] || '').trim(),
      'Posición Alternativa': String(disp[colMap['Posición Alternativa']] || '').trim(),
      'Sexo': String(disp[colMap['Sexo']] || '').trim(),
      'Valoración Técnica': Number(row[colMap['Valoración Técnica']]) || 5,
      'Valoración Táctica': Number(row[colMap['Valoración Táctica']]) || 5,
      'Valoración Fisica': Number(row[colMap['Valoración Fisica']]) || 5,
      'Valoración Sicológia': Number(row[colMap['Valoración Sicológia']]) || 5,
      'Valoración personalidad': Number(row[colMap['Valoración personalidad']]) || 5,
      'Institución Educativa': String(disp[colMap['Institución Educativa']] || '').trim(),
      'Grado': String(disp[colMap['Grado']] || '').trim(),
      'Calendario Escolar': String(disp[colMap['Calendario Escolar']] || '').trim(),
      'EPS': String(disp[colMap['EPS']] || '').trim(),
      'Clínica de Atención': String(disp[colMap['Clínica de Atención']] || '').trim(),
      'Grupo Sanguíneo': String(disp[colMap['Grupo Sanguíneo']] || '').trim(),
      'RH': String(disp[colMap['RH']] || '').trim(),
      'Acudiente': acud,
      'Whatsaap Acudiente': String(disp[colMap['Whatsaap Acudiente']] || '').replace(/\D/g, ''),
      'Correo Electronico Acudiente': String(disp[colMap['Correo Electronico Acudiente']] || '').trim(),
      'Contacto Adicional Celular': String(disp[colMap['Contacto Adicional Celular']] || '').replace(/\D/g, ''),
      'Serial Autenticado': String(disp[colMap['Serial Autenticado']] || '').trim(),
      'Tarjeta de Identidad': String(disp[colMap['Tarjeta de Identidad']] || '').trim(),
      'Certificado EPS': String(disp[colMap['Certificado EPS']] || '').trim(),
      'Certificado de Estudio': String(disp[colMap['Certificado de Estudio']] || '').trim()
    });
  }

  return {
    ok: true,
    isOwner: stIsOwnerUser_(),
    nextCodigo: stComputeNextCodigo_(depDisplay, colMap['Codigo']),
    catalogs: {
      equipos: Object.keys(equipoSet).sort(),
      equiposTabla: Object.keys(equiposTablaSet).sort(),
      perfiles: perfiles.length ? perfiles : ['Derecho', 'Zurdo', 'Ambidiestro'],
      posiciones: posiciones.length ? posiciones : ['Portero', 'Defensa Central', 'Lateral Derecho', 'Lateral Izquierdo', 'MedioCentro', 'Interior Derecho', 'Interior Izquierdo', 'Extremo Derecho', 'Extremo Izquierdo', 'Mediapunta', 'Punta'],
      estados: estados.length ? estados : ['Activo', 'Lesionado', 'Selección', 'Transferido', 'Suspendido', 'Retirado', 'Egresado'],
      grados: grados.length ? grados : ['3°', '4°', '5°', '6°', '7°', '8°', '9°', '10°', '11°', 'No Estudia', 'Técnico Laboral', 'Técnológo', 'Pregado'],
      acudientes: Object.keys(acudienteSet).sort()
    },
    deportistas: deportistas
  };
}

/**
 * Consulta directa de la columna Deportistas filtrada por la columna Equipo
 * de la tabla Deportistas en 🟢SoccerTraining.
 */
function obtenerDeportistasPorEquipo(equipoSeleccionado) {
  var equipoTarget = String(equipoSeleccionado || '').trim().toLowerCase();
  if (!equipoTarget) return { ok: true, deportistas: [] };
  var ss = stGetSpreadsheet_();
  var sh = ss.getSheetByName(ST_CONFIG.SHEET_DEPORTISTAS);
  var data = sh.getDataRange().getDisplayValues();
  var headers = data[0] || [];
  var eqCol = headers.indexOf('Equipo');
  var depCol = headers.indexOf('Deportistas');
  var nuipCol = headers.indexOf('NUIP');
  var estCol = headers.indexOf('Estado');
  if (eqCol === -1 || depCol === -1) return { ok: true, deportistas: [] };

  var list = [];
  for (var r = 1; r < data.length; r++) {
    var eq = String(data[r][eqCol] || '').trim();
    var dep = String(data[r][depCol] || '').trim();
    if (!dep) continue;
    if (eq.toLowerCase() === equipoTarget) {
      list.push({
        equipo: eq,
        deportista: dep,
        nuip: nuipCol !== -1 ? stNormalizeNuip_(data[r][nuipCol]) : '',
        estado: estCol !== -1 ? String(data[r][estCol] || '').trim() : ''
      });
    }
  }
  list.sort(function (a, b) { return a.deportista.localeCompare(b.deportista, 'es'); });
  return { ok: true, deportistas: list };
}

/**
 * Encuentra la última fila con datos reales en la tabla Deportistas
 * (evita escribir al final de filas vacías o plantillas sin datos).
 */
function stFindLastDataRow_(values, headers) {
  var codCol = headers.indexOf('Codigo');
  var depCol = headers.indexOf('Deportistas');
  var nuipCol = headers.indexOf('NUIP');
  var lastDataRow = 1;
  for (var r = values.length - 1; r >= 1; r--) {
    var hasCod = codCol !== -1 && String(values[r][codCol] || '').trim() !== '';
    var hasDep = depCol !== -1 && String(values[r][depCol] || '').trim() !== '';
    var hasNuip = nuipCol !== -1 && String(values[r][nuipCol] || '').trim() !== '';
    if (hasCod || hasDep || hasNuip) {
      lastDataRow = r + 1;
      break;
    }
  }
  return lastDataRow;
}

/**
 * Verifica si un NUIP ya existe en la tabla Deportistas.
 */
function verificarNuipDuplicado(nuip) {
  var target = stNormalizeNuip_(nuip);
  if (!target) return { exists: false, nuip: '' };
  var ss = stGetSpreadsheet_();
  var sh = ss.getSheetByName(ST_CONFIG.SHEET_DEPORTISTAS);
  var data = sh.getDataRange().getDisplayValues();
  var headers = data[0] || [];
  var nuipCol = headers.indexOf('NUIP');
  if (nuipCol === -1) return { exists: false, nuip: target };

  for (var r = 1; r < data.length; r++) {
    if (stNormalizeNuip_(data[r][nuipCol]) === target) {
      return {
        exists: true,
        nuip: target,
        rowNumber: r + 1,
        deportista: data[r][headers.indexOf('Deportistas')] || ''
      };
    }
  }
  return { exists: false, nuip: target };
}

/**
 * Guarda la foto del deportista en la carpeta Drive "Fotos" con nombre "<Equipo> - <Deportista>.jpg"
 */
function stUploadFotoToDrive_(fotoBase64, equipo, deportista) {
  if (!fotoBase64 || fotoBase64.indexOf('base64,') === -1) return null;
  var parts = fotoBase64.split('base64,');
  var mimeMatch = parts[0].match(/data:(.*?);/);
  var mimeType = mimeMatch ? mimeMatch[1] : 'image/jpeg';
  var ext = mimeType.indexOf('png') !== -1 ? 'png' : 'jpg';
  var safeName = (equipo + ' - ' + deportista).replace(/[\\/:*?"<>|]/g, '').trim() + '.' + ext;

  var folder = DriveApp.getFolderById(ST_CONFIG.FOLDER_FOTOS_ID);
  var existing = folder.getFilesByName(safeName);
  while (existing.hasNext()) {
    existing.next().setTrashed(true);
  }

  var blob = Utilities.newBlob(Utilities.base64Decode(parts[1]), mimeType, safeName);
  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return {
    fileId: file.getId(),
    viewUrl: 'https://drive.google.com/uc?export=view&id=' + file.getId(),
    shareUrl: file.getUrl()
  };
}

/**
 * Ejecuta esta función UNA SOLA VEZ desde el editor de Google Apps Script (botón ▶ Ejecutar)
 * para otorgar permisos de Google Drive (subida de Fotos y PDFs).
 */
function autorizarPermisosDrive() {
  var fFotos = DriveApp.getFolderById(ST_CONFIG.FOLDER_FOTOS_ID);
  var fDocs = DriveApp.getFolderById(ST_CONFIG.FOLDER_DOCS_ID);
  var ss = stGetSpreadsheet_();
  Logger.log('Permisos verificados OK -> Hoja: ' + ss.getName() + ' | Fotos: ' + fFotos.getName() + ' | Docs: ' + fDocs.getName());
  return {
    ok: true,
    spreadsheet: ss.getName(),
    fotosFolder: fFotos.getName(),
    docsFolder: fDocs.getName()
  };
}

/**
 * Obtiene o crea la subcarpeta "<Equipo> - <Deportista>" dentro de "Documentos Evolución"
 * y sube los PDFs adjuntos. NO invoca DriveApp si no hay archivos nuevos por subir.
 */
function stUploadDocsToDrive_(docsPayload, equipo, deportista) {
  var keys = ['Serial Autenticado', 'Tarjeta de Identidad', 'Certificado EPS', 'Certificado de Estudio'];
  var uploadedUrls = {};
  var hasAnyUpload = keys.some(function (k) {
    return docsPayload && docsPayload[k] && docsPayload[k].base64;
  });

  if (!hasAnyUpload) {
    return { folderUrl: '', files: uploadedUrls };
  }

  var rootFolder = DriveApp.getFolderById(ST_CONFIG.FOLDER_DOCS_ID);
  var folderName = (equipo + ' - ' + deportista).replace(/[\\/:*?"<>|]/g, '').trim();

  var subFolder = null;
  var it = rootFolder.getFoldersByName(folderName);
  if (it.hasNext()) {
    subFolder = it.next();
  } else {
    subFolder = rootFolder.createFolder(folderName);
    subFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  }

  keys.forEach(function (field) {
    var item = docsPayload[field];
    if (!item || !item.base64) return;
    var rawBase64 = item.base64.indexOf('base64,') !== -1 ? item.base64.split('base64,')[1] : item.base64;
    var fileName = field + ' - ' + deportista.replace(/[\\/:*?"<>|]/g, '').trim() + '.pdf';
    var oldFiles = subFolder.getFilesByName(fileName);
    while (oldFiles.hasNext()) {
      oldFiles.next().setTrashed(true);
    }
    var blob = Utilities.newBlob(Utilities.base64Decode(rawBase64), 'application/pdf', fileName);
    var f = subFolder.createFile(blob);
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    uploadedUrls[field] = f.getUrl();
  });

  return {
    folderUrl: subFolder ? subFolder.getUrl() : '',
    files: uploadedUrls
  };
}

/**
 * Consulta la URL de la subcarpeta de documentos de un deportista si ya existe.
 */
function obtenerLinkCarpetaDocumentos(equipo, deportista) {
  if (!equipo || !deportista) return { ok: true, folderUrl: '' };
  try {
    var rootFolder = DriveApp.getFolderById(ST_CONFIG.FOLDER_DOCS_ID);
    var folderName = (equipo + ' - ' + deportista).replace(/[\\/:*?"<>|]/g, '').trim();
    var it = rootFolder.getFoldersByName(folderName);
    return {
      ok: true,
      folderUrl: it.hasNext() ? it.next().getUrl() : ''
    };
  } catch (e) {
    return { ok: true, folderUrl: '' };
  }
}

/**
 * Construye una fila completa alineada 1:1 a los encabezados actuales de la hoja Deportistas.
 */
function stBuildRowByHeaders_(headers, dataObj, existingRow) {
  return headers.map(function (rawHeader, idx) {
    var h = String(rawHeader || '').trim();
    if (h === 'Edad Decimal') {
      return existingRow ? existingRow[idx] : '';
    }
    if (Object.prototype.hasOwnProperty.call(dataObj, h)) {
      return dataObj[h];
    }
    for (var alias in ST_HEADER_ALIASES) {
      if (ST_HEADER_ALIASES[alias] === h && Object.prototype.hasOwnProperty.call(dataObj, alias)) {
        return dataObj[alias];
      }
    }
    return existingRow ? existingRow[idx] : '';
  });
}

/**
 * Convierte YYYY-MM-DD a objeto Date nativo para la columna DATE de la tabla Deportistas.
 */
function stParseDateForSheet_(isoStr) {
  if (!isoStr) return '';
  if (Object.prototype.toString.call(isoStr) === '[object Date]') return isoStr;
  var s = String(isoStr).trim();
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  var m2 = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m2) return new Date(Number(m2[3]), Number(m2[2]) - 1, Number(m2[1]));
  return s;
}

/**
 * Convierte a número si el campo tiene contenido, o cadena vacía (para columnas DOUBLE de la tabla).
 */
function stToNumberOrEmpty_(val) {
  var s = String(val === null || val === undefined ? '' : val).trim();
  if (!s) return '';
  var n = Number(s);
  return isNaN(n) ? s : n;
}

/**
 * GUARDAR NUEVO DEPORTISTA
 * 1. PRIMERO inserta físicamente una fila en la parte inferior de la tabla Deportistas.
 * 2. Pega los datos SIN tocar la columna Edad Decimal (la calcula la tabla Deportistas).
 * 3. En la columna Foto inserta la IMAGEN real (no texto/link); el link queda en "Link de foto".
 */
function guardarDeportista(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = stGetSpreadsheet_();
    var sh = ss.getSheetByName(ST_CONFIG.SHEET_DEPORTISTAS);
    var values = sh.getDataRange().getDisplayValues();
    var headers = values[0] || [];
    var nuipCol = headers.indexOf('NUIP');
    var codigoCol = headers.indexOf('Codigo');
    var edadCol = headers.indexOf('Edad Decimal');
    var fotoCol = headers.indexOf('Foto');

    var nuipNorm = stNormalizeNuip_(payload['NUIP']);
    if (!nuipNorm) {
      return { ok: false, code: 'INVALID_NUIP', message: 'El NUIP es obligatorio.' };
    }

    // Validación de NUIP único
    for (var r = 1; r < values.length; r++) {
      if (stNormalizeNuip_(values[r][nuipCol]) === nuipNorm) {
        return { ok: false, code: 'DUPLICATE_NUIP', message: 'Jugador ya ha sido Registrado' };
      }
    }

    var equipo = String(payload['Equipo'] || '').trim();
    var nombre = stToProperCase_(payload['Deportistas']);
    var acudiente = stToProperCase_(payload['Acudiente']);
    var nextCodigo = stComputeNextCodigo_(values, codigoCol);

    // Subir foto a Drive (carpeta Fotos) si llegó en base64
    var linkFoto = String(payload['Link de foto'] || '').trim();
    var fotoFileId = stExtractDriveFileId_(linkFoto);
    if (payload.fotoBase64) {
      var fotoRes = stUploadFotoToDrive_(payload.fotoBase64, equipo, nombre);
      if (fotoRes) {
        linkFoto = fotoRes.shareUrl;
        fotoFileId = fotoRes.fileId;
      }
    }

    // Subir documentos PDF a subcarpeta "<Equipo> - <Deportista>"
    var docsRes = stUploadDocsToDrive_(payload.documentos || {}, equipo, nombre);

    var record = Object.assign({}, payload, {
      'Codigo': nextCodigo,
      'Equipo': equipo,
      'Deportistas': nombre,
      'NUIP': Number(nuipNorm),
      'Fecha Nacimiento': stParseDateForSheet_(payload['Fecha Nacimiento']),
      'Dorsal': stToNumberOrEmpty_(payload['Dorsal']),
      'Valoración Técnica': stToNumberOrEmpty_(payload['Valoración Técnica']),
      'Valoración Táctica': stToNumberOrEmpty_(payload['Valoración Táctica']),
      'Valoración Fisica': stToNumberOrEmpty_(payload['Valoración Fisica']),
      'Valoración Sicológia': stToNumberOrEmpty_(payload['Valoración Sicológia']),
      'Valoración personalidad': stToNumberOrEmpty_(payload['Valoración personalidad']),
      'Contacto Adicional Celular': stToNumberOrEmpty_(payload['Contacto Adicional Celular']),
      'Acudiente': acudiente,
      'Foto': '',
      'Link de foto': linkFoto,
      'Serial Autenticado': docsRes.files['Serial Autenticado'] || payload['Serial Autenticado'] || '',
      'Tarjeta de Identidad': docsRes.files['Tarjeta de Identidad'] || payload['Tarjeta de Identidad'] || '',
      'Certificado EPS': docsRes.files['Certificado EPS'] || payload['Certificado EPS'] || '',
      'Certificado de Estudio': docsRes.files['Certificado de Estudio'] || payload['Certificado de Estudio'] || ''
    });

    // PASO 1: Insertar físicamente una nueva fila debajo de la última fila con datos de la tabla Deportistas
    var lastDataRow = stFindLastDataRow_(values, headers);
    sh.insertRowAfter(lastDataRow);
    var targetRow = lastDataRow + 1;

    var srcRowRange = sh.getRange(lastDataRow, 1, 1, headers.length);
    var dstRowRange = sh.getRange(targetRow, 1, 1, headers.length);
    try {
      if (typeof srcRowRange.copyTo === 'function') {
        srcRowRange.copyTo(dstRowRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
        srcRowRange.copyTo(dstRowRange, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
      }
    } catch (fmtErr) {}

    // PASO 2: Pegar datos SIN sobrescribir Edad Decimal (calculada por la tabla) ni Foto (se inserta como imagen real)
    var rowArray = stBuildRowByHeaders_(headers, record, null);
    stWriteRowPreservingAutoCols_(sh, targetRow, headers, rowArray, [edadCol, fotoCol]);

    // PASO 3: Insertar imagen real en la columna Foto (nunca un link de texto)
    if (fotoCol !== -1 && fotoFileId) {
      stSetCellImage_(sh, targetRow, fotoCol + 1, fotoFileId, nombre);
    }

    SpreadsheetApp.flush();
    var edadCalculada = edadCol !== -1 ? sh.getRange(targetRow, edadCol + 1).getDisplayValue() : '';

    return {
      ok: true,
      message: 'Guardado Exitosamente',
      rowInserted: targetRow,
      codigo: nextCodigo,
      nuip: nuipNorm,
      edadDecimal: edadCalculada,
      linkFoto: linkFoto,
      fotoPreviewUrl: stBuildDrivePreviewUrl_(fotoFileId),
      folderDocsUrl: docsRes.folderUrl
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * GUARDAR EDICIÓN DE DEPORTISTA (búsqueda por NUIP)
 * Preserva intacta la columna Edad Decimal (calculada por la tabla) e inserta imagen real en Foto.
 */
function editarDeportistaPorNuip(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = stGetSpreadsheet_();
    var sh = ss.getSheetByName(ST_CONFIG.SHEET_DEPORTISTAS);
    var range = sh.getDataRange();
    var displayVals = range.getDisplayValues();
    var rawVals = range.getValues();
    var headers = displayVals[0] || [];
    var nuipCol = headers.indexOf('NUIP');
    var edadCol = headers.indexOf('Edad Decimal');
    var fotoCol = headers.indexOf('Foto');

    var searchNuip = stNormalizeNuip_(payload.searchNuip || payload['NUIP']);
    if (!searchNuip) {
      return { ok: false, message: 'No se recibió un NUIP válido para buscar el registro.' };
    }

    var foundRowIdx = -1;
    for (var r = 1; r < displayVals.length; r++) {
      if (stNormalizeNuip_(displayVals[r][nuipCol]) === searchNuip) {
        foundRowIdx = r;
        break;
      }
    }

    if (foundRowIdx === -1) {
      return { ok: false, message: 'No se encontró un deportista registrado con el NUIP ' + searchNuip + '.' };
    }

    var targetRow = foundRowIdx + 1;
    var existingRow = rawVals[foundRowIdx];
    var equipo = String(payload['Equipo'] || '').trim();
    var nombre = stToProperCase_(payload['Deportistas']);
    var acudiente = stToProperCase_(payload['Acudiente']);
    var newNuip = stNormalizeNuip_(payload['NUIP']);

    if (newNuip !== searchNuip) {
      for (var k = 1; k < displayVals.length; k++) {
        if (k !== foundRowIdx && stNormalizeNuip_(displayVals[k][nuipCol]) === newNuip) {
          return { ok: false, code: 'DUPLICATE_NUIP', message: 'Jugador ya ha sido Registrado' };
        }
      }
    }

    var linkFoto = String(payload['Link de foto'] || displayVals[foundRowIdx][headers.indexOf('Link de foto')] || '').trim();
    var fotoFileId = stExtractDriveFileId_(linkFoto);
    var fotoUpdated = false;
    if (payload.fotoBase64) {
      var fotoRes = stUploadFotoToDrive_(payload.fotoBase64, equipo, nombre);
      if (fotoRes) {
        linkFoto = fotoRes.shareUrl;
        fotoFileId = fotoRes.fileId;
        fotoUpdated = true;
      }
    }

    var docsRes = stUploadDocsToDrive_(payload.documentos || {}, equipo, nombre);

    var record = Object.assign({}, payload, {
      'Codigo': displayVals[foundRowIdx][headers.indexOf('Codigo')],
      'Equipo': equipo,
      'Deportistas': nombre,
      'NUIP': Number(newNuip),
      'Fecha Nacimiento': stParseDateForSheet_(payload['Fecha Nacimiento']),
      'Dorsal': stToNumberOrEmpty_(payload['Dorsal']),
      'Valoración Técnica': stToNumberOrEmpty_(payload['Valoración Técnica']),
      'Valoración Táctica': stToNumberOrEmpty_(payload['Valoración Táctica']),
      'Valoración Fisica': stToNumberOrEmpty_(payload['Valoración Fisica']),
      'Valoración Sicológia': stToNumberOrEmpty_(payload['Valoración Sicológia']),
      'Valoración personalidad': stToNumberOrEmpty_(payload['Valoración personalidad']),
      'Contacto Adicional Celular': stToNumberOrEmpty_(payload['Contacto Adicional Celular']),
      'Acudiente': acudiente,
      'Foto': '',
      'Link de foto': linkFoto,
      'Serial Autenticado': docsRes.files['Serial Autenticado'] || payload['Serial Autenticado'] || displayVals[foundRowIdx][headers.indexOf('Serial Autenticado')] || '',
      'Tarjeta de Identidad': docsRes.files['Tarjeta de Identidad'] || payload['Tarjeta de Identidad'] || displayVals[foundRowIdx][headers.indexOf('Tarjeta de Identidad')] || '',
      'Certificado EPS': docsRes.files['Certificado EPS'] || payload['Certificado EPS'] || displayVals[foundRowIdx][headers.indexOf('Certificado EPS')] || '',
      'Certificado de Estudio': docsRes.files['Certificado de Estudio'] || payload['Certificado de Estudio'] || displayVals[foundRowIdx][headers.indexOf('Certificado de Estudio')] || ''
    });

    // Actualiza campos SIN tocar Edad Decimal (calculada por la tabla) ni sobrescribir la imagen de Foto con texto
    var updatedRow = stBuildRowByHeaders_(headers, record, existingRow);
    stWriteRowPreservingAutoCols_(sh, targetRow, headers, updatedRow, [edadCol, fotoCol]);

    // Si se cargó nueva foto o existe fileId, coloca la imagen real en la celda Foto
    if (fotoCol !== -1 && fotoFileId && (fotoUpdated || !existingRow[fotoCol])) {
      stSetCellImage_(sh, targetRow, fotoCol + 1, fotoFileId, nombre);
    }

    SpreadsheetApp.flush();
    var edadCalculada = edadCol !== -1 ? sh.getRange(targetRow, edadCol + 1).getDisplayValue() : '';

    return {
      ok: true,
      message: 'Editado y guardado Exitosamente',
      nuip: newNuip,
      edadDecimal: edadCalculada,
      linkFoto: linkFoto,
      fotoPreviewUrl: stBuildDrivePreviewUrl_(fotoFileId),
      folderDocsUrl: docsRes.folderUrl
    };
  } finally {
    lock.releaseLock();
  }
}
