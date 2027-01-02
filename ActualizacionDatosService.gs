/**
 * ============================================================================
 * SOCCERTRAINING PWA — MÓDULO ACTUALIZACIÓN DE DATOS (ENLACE SEGURO EXTERNO)
 * Archivo: ActualizacionDatosService.gs
 * Hoja origen/destino: 🟢SoccerTraining → "Deportistas" (gid=0) y "Configuracion"
 * Carpetas Drive: "Fotos" y "Documentos Evolución" (PropertiesService)
 * Respuestas normalizadas: { status: 'ok' | 'error', ok: boolean, message: string, data: any }
 * ============================================================================
 */

const ACT_DEFAULT_PROPS = {
  ST_SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  ST_SHEET_DEPORTISTAS: 'Deportistas',
  ST_SHEET_CONFIG: 'Configuracion',
  ST_FOLDER_FOTOS_ID: '10T-0iGAX2wWjRJbq9Klrj2vufeYGY-OJ',
  ST_FOLDER_DOCS_ID: '1SBUbvxDkdPnitEaBT8TiM2II5KcHD1NF',
  ST_ACT_EXPIRATION_DAYS: '7',
  ST_PUBLIC_PWA_URL: 'https://pinofer1981.github.io/SoccerTraining-PWA-V4/a/'
};

const ACT_TOKEN_PREFIX = 'ST_ACT_TOK_';
const ACT_MAX_ATTEMPTS = 8;

const ACT_EXCLUDED_FIELDS = [
  'Jugador Proyección',
  'Link de foto',
  'Valoración Técnica',
  'Valoración Táctica',
  'Valoración Fisica',
  'Valoración Física',
  'Valoración Sicológia',
  'Valoración Sicológica',
  'Valoración personalidad'
];

const ACT_OPTIONAL_FIELDS = {
  'Instagram': true,
  'Serial Autenticado': true,
  'Tarjeta de Identidad': true,
  'Certificado EPS': true,
  'Certificado de Estudio': true
};

/**
 * Ejecuta esta función UNA SOLA VEZ desde Google Apps Script (▶ Ejecutar)
 * para asegurar los IDs, propiedades y permisos completos de escritura en Drive.
 */
function configurarPropiedadesActualizacion() {
  try {
    var props = PropertiesService.getScriptProperties();
    var current = props.getProperties();
    var toSet = {};
    Object.keys(ACT_DEFAULT_PROPS).forEach(function (k) {
      if (!current[k]) toSet[k] = ACT_DEFAULT_PROPS[k];
    });
    if (Object.keys(toSet).length) {
      props.setProperties(toSet, false);
    }
    var ss = SpreadsheetApp.openById(actGetProp_('ST_SPREADSHEET_ID'));
    var fFotos = DriveApp.getFolderById(actGetProp_('ST_FOLDER_FOTOS_ID'));
    var fDocs = DriveApp.getFolderById(actGetProp_('ST_FOLDER_DOCS_ID'));
    // Verificación ligera de permiso de escritura en Drive para activar el scope completo
    var probe = fDocs.createFile(Utilities.newBlob('ok', 'text/plain', '.st_auth_check.tmp'));
    try { probe.setTrashed(true); } catch (eTmp) {}
    return actOk_('Propiedades y permisos de Drive configurados correctamente.', {
      spreadsheet: ss.getName(),
      folderFotos: fFotos.getName(),
      folderDocs: fDocs.getName(),
      expirationDays: Number(actGetProp_('ST_ACT_EXPIRATION_DAYS')) || 7
    });
  } catch (err) {
    return actErr_(err.message || String(err));
  }
}

/**
 * Sube la foto a Drive de forma segura sin fallar por setTrashed/setSharing en archivos previos.
 */
function actSafeUploadFoto_(fotoBase64, equipo, deportista) {
  if (!fotoBase64 || fotoBase64.indexOf('base64,') === -1) return null;
  var parts = fotoBase64.split('base64,');
  var mimeMatch = parts[0].match(/data:(.*?);/);
  var mimeType = mimeMatch ? mimeMatch[1] : 'image/jpeg';
  var ext = mimeType.indexOf('png') !== -1 ? 'png' : 'jpg';
  var safeName = (String(equipo || '') + ' - ' + String(deportista || '')).replace(/[\\/:*?"<>|]/g, '').trim() + '.' + ext;

  var folder = DriveApp.getFolderById(actGetProp_('ST_FOLDER_FOTOS_ID'));
  try {
    var existing = folder.getFilesByName(safeName);
    while (existing.hasNext()) {
      try { existing.next().setTrashed(true); } catch (eTrash) {}
    }
  } catch (eList) {}

  var blob = Utilities.newBlob(Utilities.base64Decode(parts[1]), mimeType, safeName);
  var file = folder.createFile(blob);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (eShare) {}
  return {
    fileId: file.getId(),
    viewUrl: 'https://drive.google.com/uc?export=view&id=' + file.getId(),
    shareUrl: file.getUrl()
  };
}

/**
 * Sube documentos PDF opcionales a Drive de forma segura sin fallar por setTrashed/setSharing.
 */
function actSafeUploadDocs_(docsPayload, equipo, deportista) {
  var keys = ['Serial Autenticado', 'Tarjeta de Identidad', 'Certificado EPS', 'Certificado de Estudio'];
  var uploadedUrls = {};
  var hasAnyUpload = keys.some(function (k) {
    return docsPayload && docsPayload[k] && docsPayload[k].base64;
  });
  if (!hasAnyUpload) {
    return { folderUrl: '', files: uploadedUrls };
  }

  var rootFolder = DriveApp.getFolderById(actGetProp_('ST_FOLDER_DOCS_ID'));
  var folderName = (String(equipo || '') + ' - ' + String(deportista || '')).replace(/[\\/:*?"<>|]/g, '').trim();

  var subFolder = null;
  var it = rootFolder.getFoldersByName(folderName);
  if (it.hasNext()) {
    subFolder = it.next();
  } else {
    subFolder = rootFolder.createFolder(folderName);
    try { subFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (eShareF) {}
  }

  keys.forEach(function (field) {
    var item = docsPayload[field];
    if (!item || !item.base64) return;
    var rawBase64 = item.base64.indexOf('base64,') !== -1 ? item.base64.split('base64,')[1] : item.base64;
    var fileName = field + ' - ' + String(deportista || '').replace(/[\\/:*?"<>|]/g, '').trim() + '.pdf';
    try {
      var oldFiles = subFolder.getFilesByName(fileName);
      while (oldFiles.hasNext()) {
        try { oldFiles.next().setTrashed(true); } catch (eOld) {}
      }
    } catch (eListF) {}
    var blob = Utilities.newBlob(Utilities.base64Decode(rawBase64), 'application/pdf', fileName);
    var f = subFolder.createFile(blob);
    try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (eShareFile) {}
    uploadedUrls[field] = f.getUrl();
  });

  return {
    folderUrl: subFolder ? subFolder.getUrl() : '',
    files: uploadedUrls
  };
}

function actOk_(message, data) {
  return { status: 'ok', ok: true, message: message || 'OK', data: data === undefined ? null : data };
}

function actErr_(message, code, data) {
  return { status: 'error', ok: false, code: code || 'ERROR', message: message || 'Error inesperado.', data: data === undefined ? null : data };
}

function actGetProp_(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val || ACT_DEFAULT_PROPS[key] || '';
}

function actGetSpreadsheet_() {
  var id = actGetProp_('ST_SPREADSHEET_ID');
  try {
    var active = SpreadsheetApp.getActiveSpreadsheet();
    if (active && active.getId() === id) return active;
  } catch (e) {}
  return SpreadsheetApp.openById(id);
}

function actNormNuip_(val) {
  var d = String(val === null || val === undefined ? '' : val).replace(/\D/g, '');
  if (!d) return '';
  return d.length < 10 ? d.padStart(10, '0') : d.slice(0, 10);
}

function actSha256Hex_(input) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(input || ''), Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function actGenerateToken_() {
  var raw = Utilities.getUuid() + '|' + Date.now() + '|' + Math.random();
  return actSha256Hex_(raw).slice(0, 12);
}

function actExtractDeployId_(gasUrl) {
  var m = String(gasUrl || '').match(/\/macros\/s\/([^/?#]+)\//);
  return m ? m[1] : '';
}

/**
 * Acorta automáticamente el enlace seguro (TinyURL -> respaldo is.gd -> enlace PWA directo).
 * Compatible con cualquier navegador y sistema operativo (iOS, Android, Windows, macOS).
 */
function actShortenUrl_(longUrl) {
  var target = String(longUrl || '').trim();
  if (!target) return '';
  try {
    var r1 = UrlFetchApp.fetch('https://tinyurl.com/api-create.php?url=' + encodeURIComponent(target), {
      method: 'get',
      muteHttpExceptions: true
    });
    if (r1.getResponseCode() === 200) {
      var short1 = String(r1.getContentText() || '').trim();
      if (short1.indexOf('https://') === 0 && short1.length < target.length) return short1;
    }
  } catch (e1) {}
  try {
    var r2 = UrlFetchApp.fetch('https://is.gd/create.php?format=simple&url=' + encodeURIComponent(target), {
      method: 'get',
      muteHttpExceptions: true
    });
    if (r2.getResponseCode() === 200) {
      var short2 = String(r2.getContentText() || '').trim();
      if (short2.indexOf('https://') === 0 && short2.length < target.length) return short2;
    }
  } catch (e2) {}
  return target;
}

function actGeneratePin6_() {
  var n = Math.floor(100000 + Math.random() * 900000);
  return String(n);
}

function actEscHtml_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function actFormatPhoneCo_(raw) {
  var d = String(raw || '').replace(/\D/g, '');
  if (!d) return '';
  if (d.length === 10) return '57' + d;
  if (d.length === 12 && d.indexOf('57') === 0) return d;
  return d;
}

function actCleanExpiredTokens_() {
  try {
    var props = PropertiesService.getScriptProperties();
    var all = props.getProperties();
    var now = Date.now();
    Object.keys(all).forEach(function (k) {
      if (k.indexOf(ACT_TOKEN_PREFIX) !== 0) return;
      try {
        var obj = JSON.parse(all[k]);
        if (!obj || (obj.expiresAt && now > obj.expiresAt + 86400000)) {
          props.deleteProperty(k);
        }
      } catch (e) {
        props.deleteProperty(k);
      }
    });
  } catch (e) {}
}

function actFindHeaderIdx_(headers, names) {
  var list = Array.isArray(names) ? names : [names];
  var normList = list.map(function (n) { return String(n || '').trim().toLowerCase(); });
  for (var i = 0; i < headers.length; i++) {
    var h = String(headers[i] || '').trim().toLowerCase();
    if (normList.indexOf(h) !== -1) return i;
  }
  return -1;
}

/**
 * Obtiene la configuración corporativa y visual pública del club (sin datos sensibles)
 * para tematizar dinámicamente la pantalla de bloqueo y el encabezado de ActualizacionDatos.html.
 */
function actGetPublicBranding_() {
  var defaults = {
    nombre: 'SoccerTraining',
    direccion: '',
    correo: '',
    web: '',
    telefono: '',
    nit: '',
    logoUrl: 'https://pinofer1981.github.io/SoccerTraining-PWA-V4/icons/logo-soccertraining.png',
    primary: '#144382',
    secondary: '#0D2E5C',
    accent: '#0284C7'
  };

  // 1. Mezclar snapshot corporativo guardado desde Configuración PWA (logo subido, colores, etc.)
  try {
    var savedRaw = PropertiesService.getScriptProperties().getProperty('ST_CLUB_BRANDING_JSON');
    if (savedRaw) {
      var saved = JSON.parse(savedRaw);
      if (saved && typeof saved === 'object') {
        ['nombre', 'direccion', 'correo', 'web', 'telefono', 'nit', 'logoUrl', 'primary', 'secondary', 'accent'].forEach(function (k) {
          if (saved[k]) defaults[k] = String(saved[k]).trim();
        });
      }
    }
  } catch (e) {}

  // 2. Leer datos corporativos en vivo desde la hoja Configuracion (columnas R:V -> Logo, Club, Dirección, Correo, Web)
  try {
    var ss = actGetSpreadsheet_();
    var shCfg = ss.getSheetByName(actGetProp_('ST_SHEET_CONFIG'));
    if (shCfg) {
      var row12 = shCfg.getRange(1, 18, 2, 5).getDisplayValues();
      var hdr = row12[0] || [];
      var vals = row12[1] || [];
      var mapIdx = {};
      hdr.forEach(function (h, i) { mapIdx[String(h || '').trim().toLowerCase()] = i; });
      var vLogo = mapIdx['logo'] !== undefined ? String(vals[mapIdx['logo']] || '').trim() : '';
      var vClub = mapIdx['club'] !== undefined ? String(vals[mapIdx['club']] || '').trim() : '';
      var vDir = mapIdx['dirección'] !== undefined ? String(vals[mapIdx['dirección']] || '').trim()
               : (mapIdx['direccion'] !== undefined ? String(vals[mapIdx['direccion']] || '').trim() : '');
      var vCorreo = mapIdx['correo'] !== undefined ? String(vals[mapIdx['correo']] || '').trim() : '';
      var vWeb = mapIdx['web'] !== undefined ? String(vals[mapIdx['web']] || '').trim() : '';

      if (vClub) defaults.nombre = vClub;
      if (vDir) defaults.direccion = vDir;
      if (vCorreo) defaults.correo = vCorreo;
      if (vWeb) defaults.web = vWeb;
      if (vLogo && vLogo.indexOf('http') === 0) {
        var fid = typeof stExtractDriveFileId_ === 'function' ? stExtractDriveFileId_(vLogo) : '';
        defaults.logoUrl = fid ? ('https://lh3.googleusercontent.com/d/' + fid + '=w400') : vLogo;
      }
    }
  } catch (e2) {}

  return defaults;
}

/**
 * Lee catálogos desde Configuracion (reutilizando helpers de DeportistasService.gs si existen).
 */
function actReadCatalogs_() {
  var ss = actGetSpreadsheet_();
  var shDep = ss.getSheetByName(actGetProp_('ST_SHEET_DEPORTISTAS'));
  var shCfg = ss.getSheetByName(actGetProp_('ST_SHEET_CONFIG'));
  var cfgData = shCfg ? shCfg.getDataRange().getDisplayValues() : [];

  var readCol = function (headerName, exact) {
    if (exact && typeof stReadConfigColumnExact_ === 'function') {
      return stReadConfigColumnExact_(cfgData, headerName);
    }
    if (typeof stReadConfigColumn_ === 'function') {
      return stReadConfigColumn_(cfgData, headerName);
    }
    if (!cfgData || cfgData.length < 2) return [];
    var idx = actFindHeaderIdx_(cfgData[0], [headerName]);
    if (idx === -1) return [];
    var seen = {};
    var out = [];
    for (var r = 1; r < cfgData.length; r++) {
      var raw = String(cfgData[r][idx] || '');
      var key = raw.trim();
      if (key && !seen[key]) {
        seen[key] = true;
        out.push(exact ? raw : key);
      }
    }
    return out;
  };

  var equiposCfg = readCol('Categorias', false);
  var equipoSet = {};
  equiposCfg.forEach(function (e) { equipoSet[e] = true; });
  var acudienteSet = {};

  if (shDep) {
    var depDisp = shDep.getDataRange().getDisplayValues();
    var headers = depDisp[0] || [];
    var eqCol = actFindHeaderIdx_(headers, ['Equipo']);
    var acCol = actFindHeaderIdx_(headers, ['Acudiente']);
    for (var r = 1; r < depDisp.length; r++) {
      if (eqCol !== -1) {
        var eq = String(depDisp[r][eqCol] || '').trim();
        if (eq) equipoSet[eq] = true;
      }
      if (acCol !== -1) {
        var ac = String(depDisp[r][acCol] || '').trim();
        if (ac) acudienteSet[ac] = true;
      }
    }
  }

  var perfiles = readCol('Perfil', false);
  var posiciones = readCol('Posición', true);
  var estados = readCol('Estado', false);
  var grados = readCol('Grado', false);

  return {
    equipos: Object.keys(equipoSet).sort(),
    perfiles: perfiles.length ? perfiles : ['Derecho', 'Zurdo', 'Ambidiestro'],
    posiciones: posiciones.length ? posiciones : ['Portero', 'Defensa Central', 'Lateral Derecho', 'Lateral Izquierdo', 'MedioCentro', 'Interior Derecho', 'Interior Izquierdo', 'Extremo Derecho', 'Extremo Izquierdo', 'Mediapunta', 'Punta'],
    estados: estados.length ? estados : ['Activo', 'Lesionado', 'Selección', 'Transferido', 'Suspendido', 'Retirado', 'Egresado'],
    grados: grados.length ? grados : ['3°', '4°', '5°', '6°', '7°', '8°', '9°', '10°', '11°', 'No Estudia', 'Técnico Laboral', 'Técnológo', 'Pregado'],
    acudientes: Object.keys(acudienteSet).sort()
  };
}

/**
 * 1. GENERAR ENLACE SEGURO DE ACTUALIZACIÓN O ALUMNO NUEVO
 * payload: { mode: 'existente' | 'nuevo', nuip?: string, expirationDays?: number, baseUrl?: string }
 */
function generarLinkActualizacion(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    actCleanExpiredTokens_();
    var p = payload || {};
    if (p.clubProfile && typeof p.clubProfile === 'object') {
      try {
        var serialized = JSON.stringify(p.clubProfile);
        if (serialized.length < 8200) {
          PropertiesService.getScriptProperties().setProperty('ST_CLUB_BRANDING_JSON', serialized);
        }
      } catch (brandErr) {}
    }
    var mode = String(p.mode || 'existente').trim().toLowerCase() === 'nuevo' ? 'nuevo' : 'existente';
    var expDays = Math.max(1, Math.min(30, parseInt(p.expirationDays, 10) || parseInt(actGetProp_('ST_ACT_EXPIRATION_DAYS'), 10) || 7));
    var now = Date.now();
    var expiresAt = now + expDays * 86400000;
    var token = actGenerateToken_();
    var record = {
      token: token,
      mode: mode,
      createdAt: now,
      expiresAt: expiresAt,
      used: false,
      attempts: 0
    };

    var pin = '';
    var athleteMeta = null;

    if (mode === 'existente') {
      var nuip = actNormNuip_(p.nuip);
      if (!nuip) {
        return actErr_('Debe seleccionar un deportista con NUIP válido para generar el enlace de actualización.');
      }
      var ss = actGetSpreadsheet_();
      var sh = ss.getSheetByName(actGetProp_('ST_SHEET_DEPORTISTAS'));
      if (!sh) return actErr_('No se encontró la hoja Deportistas.');
      var disp = sh.getDataRange().getDisplayValues();
      var headers = disp[0] || [];
      var nuipCol = actFindHeaderIdx_(headers, ['NUIP']);
      var depCol = actFindHeaderIdx_(headers, ['Deportistas']);
      var eqCol = actFindHeaderIdx_(headers, ['Equipo']);
      var waDepCol = actFindHeaderIdx_(headers, ['Whatsaap Deportista', 'WhatsApp Deportista']);
      var mailDepCol = actFindHeaderIdx_(headers, ['Correo Electronico Deportista', 'Correo Electrónico Deportista']);
      var acudCol = actFindHeaderIdx_(headers, ['Acudiente']);
      var waAcCol = actFindHeaderIdx_(headers, ['Whatsaap Acudiente', 'WhatsApp Acudiente']);
      var mailAcCol = actFindHeaderIdx_(headers, ['Correo Electronico Acudiente', 'Correo Electronico', 'Correo Electrónico']);

      var found = -1;
      for (var r = 1; r < disp.length; r++) {
        if (actNormNuip_(disp[r][nuipCol]) === nuip) {
          found = r;
          break;
        }
      }
      if (found === -1) {
        return actErr_('No se encontró ningún deportista registrado con el NUIP indicado.');
      }

      record.nuip = nuip;
      record.nuipHash = actSha256Hex_(nuip + ':' + token);
      athleteMeta = {
        nuip: nuip,
        deportista: depCol !== -1 ? String(disp[found][depCol] || '').trim() : '',
        equipo: eqCol !== -1 ? String(disp[found][eqCol] || '').trim() : '',
        whatsappDeportista: waDepCol !== -1 ? String(disp[found][waDepCol] || '').replace(/\D/g, '') : '',
        correoDeportista: mailDepCol !== -1 ? String(disp[found][mailDepCol] || '').trim() : '',
        acudiente: acudCol !== -1 ? String(disp[found][acudCol] || '').trim() : '',
        whatsappAcudiente: waAcCol !== -1 ? String(disp[found][waAcCol] || '').replace(/\D/g, '') : '',
        correoAcudiente: mailAcCol !== -1 ? String(disp[found][mailAcCol] || '').trim() : ''
      };
    } else {
      pin = actGeneratePin6_();
      record.pinHash = actSha256Hex_(pin + ':' + token);
    }

    PropertiesService.getScriptProperties().setProperty(ACT_TOKEN_PREFIX + token, JSON.stringify(record));

    var gasBaseUrl = '';
    try {
      gasBaseUrl = ScriptApp.getService().getUrl() || '';
    } catch (e) {}
    if (!gasBaseUrl && p.baseUrl) {
      gasBaseUrl = String(p.baseUrl).split('?')[0];
    }

    var pwaBase = actGetProp_('ST_PUBLIC_PWA_URL') || 'https://pinofer1981.github.io/SoccerTraining-PWA-V4/a/';
    var deployId = actExtractDeployId_(gasBaseUrl);
    var longUrl = deployId
      ? pwaBase + '?t=' + encodeURIComponent(token) + '&g=' + encodeURIComponent(deployId)
      : (gasBaseUrl || pwaBase) + (mode === 'nuevo' ? '?view=actualizacion&mode=nuevo&token=' : '?view=actualizacion&token=') + encodeURIComponent(token);

    var shortUrl = actShortenUrl_(longUrl);

    return actOk_('Enlace seguro generado correctamente.', {
      token: token,
      mode: mode,
      url: shortUrl,
      fullUrl: longUrl,
      pin: pin,
      expirationDays: expDays,
      expiresAtISO: Utilities.formatDate(new Date(expiresAt), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'),
      athlete: athleteMeta
    });
  } catch (err) {
    return actErr_(err.message || String(err));
  } finally {
    lock.releaseLock();
  }
}

/**
 * Endpoint público (GET actPublicInfo): devuelve SOLO validez/modo del token y datos corporativos del club.
 * CERO datos personales del deportista hasta validar el NUIP o PIN.
 */
function obtenerInfoPublicaActualizacion(token) {
  try {
    return actOk_('OK', {
      tokenInfo: obtenerInfoPublicaTokenActualizacion_(token),
      branding: actGetPublicBranding_()
    });
  } catch (err) {
    return actErr_(err.message || String(err));
  }
}

/**
 * Consulta metadatos públicos mínimos de un token (SIN filtrar datos personales).
 */
function obtenerInfoPublicaTokenActualizacion_(token) {
  var t = String(token || '').trim();
  if (!t) {
    return { valid: false, expired: false, used: false, mode: 'existente', message: 'Enlace inválido o incompleto.' };
  }
  var raw = PropertiesService.getScriptProperties().getProperty(ACT_TOKEN_PREFIX + t);
  if (!raw) {
    return { valid: false, expired: true, used: false, mode: 'existente', message: 'Este enlace no existe o ha expirado.' };
  }
  try {
    var rec = JSON.parse(raw);
    if (rec.used && rec.mode === 'nuevo') {
      return { valid: false, expired: false, used: true, mode: rec.mode, message: 'Este enlace de registro ya fue utilizado.' };
    }
    if (rec.expiresAt && Date.now() > rec.expiresAt) {
      return { valid: false, expired: true, used: false, mode: rec.mode, message: 'Este enlace ha expirado. Solicita uno nuevo al club.' };
    }
    if ((rec.attempts || 0) >= ACT_MAX_ATTEMPTS) {
      return { valid: false, expired: true, used: false, mode: rec.mode, message: 'Enlace bloqueado por demasiados intentos fallidos. Solicita un nuevo enlace.' };
    }
    return {
      valid: true,
      expired: false,
      used: false,
      mode: rec.mode || 'existente',
      expiresAtISO: Utilities.formatDate(new Date(rec.expiresAt), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'),
      message: 'OK'
    };
  } catch (e) {
    return { valid: false, expired: true, used: false, mode: 'existente', message: 'Token corrupto o inválido.' };
  }
}

/**
 * 2. VALIDAR ACCESO (NUIP PARA EXISTENTE / PIN DE 6 DÍGITOS PARA ALUMNO NUEVO)
 * payload: { token: string, credencial: string }
 */
function validarAccesoActualizacion(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var p = payload || {};
    var token = String(p.token || '').trim();
    var credRaw = String(p.credencial || '').trim();

    if (!token) return actErr_('Enlace inválido. Falta el token de seguridad.', 'INVALID_TOKEN');
    var props = PropertiesService.getScriptProperties();
    var raw = props.getProperty(ACT_TOKEN_PREFIX + token);
    if (!raw) return actErr_('El enlace no es válido o ha expirado. Solicita un enlace nuevo al club.', 'EXPIRED_TOKEN');

    var rec = JSON.parse(raw);
    if (rec.used && rec.mode === 'nuevo') {
      return actErr_('Este enlace de registro inicial ya fue utilizado.', 'USED_TOKEN');
    }
    if (rec.expiresAt && Date.now() > rec.expiresAt) {
      return actErr_('Este enlace ha expirado. Solicita un enlace nuevo al club.', 'EXPIRED_TOKEN');
    }
    if ((rec.attempts || 0) >= ACT_MAX_ATTEMPTS) {
      return actErr_('Acceso bloqueado por seguridad tras múltiples intentos fallidos. Solicita un nuevo enlace.', 'LOCKED_TOKEN');
    }

    var catalogs = actReadCatalogs_();
    var ss = actGetSpreadsheet_();
    var sh = ss.getSheetByName(actGetProp_('ST_SHEET_DEPORTISTAS'));
    if (!sh) return actErr_('No se encontró la hoja Deportistas.');

    if (rec.mode === 'nuevo') {
      var pinClean = credRaw.replace(/\D/g, '');
      if (pinClean.length !== 6) {
        return actErr_('Ingresa el PIN de 6 dígitos enviado por correo o WhatsApp.', 'INVALID_PIN');
      }
      if (actSha256Hex_(pinClean + ':' + token) !== rec.pinHash) {
        rec.attempts = (rec.attempts || 0) + 1;
        props.setProperty(ACT_TOKEN_PREFIX + token, JSON.stringify(rec));
        return actErr_('El PIN ingresado es incorrecto. Verifica el mensaje recibido.', 'WRONG_PIN');
      }

      var dispNew = sh.getDataRange().getDisplayValues();
      var hdrNew = dispNew[0] || [];
      var codColNew = actFindHeaderIdx_(hdrNew, ['Codigo']);
      var nextCod = typeof stComputeNextCodigo_ === 'function' ? stComputeNextCodigo_(dispNew, codColNew) : 'ACE0001';

      return actOk_('Acceso verificado correctamente.', {
        mode: 'nuevo',
        nextCodigo: nextCod,
        catalogs: catalogs,
        deportista: null
      });
    }

    // Modo deportista existente: validar NUIP
    var nuipIn = actNormNuip_(credRaw);
    if (!nuipIn) {
      return actErr_('Ingresa un número de NUIP válido (hasta 10 dígitos).', 'INVALID_NUIP');
    }
    if (actSha256Hex_(nuipIn + ':' + token) !== rec.nuipHash) {
      rec.attempts = (rec.attempts || 0) + 1;
      props.setProperty(ACT_TOKEN_PREFIX + token, JSON.stringify(rec));
      return actErr_('El NUIP ingresado no coincide con este enlace de actualización.', 'WRONG_NUIP');
    }

    var range = sh.getDataRange();
    var rawVals = range.getValues();
    var dispVals = range.getDisplayValues();
    var headers = dispVals[0] || [];
    var nuipCol = actFindHeaderIdx_(headers, ['NUIP']);
    var found = -1;
    for (var r = 1; r < dispVals.length; r++) {
      if (actNormNuip_(dispVals[r][nuipCol]) === rec.nuip) {
        found = r;
        break;
      }
    }
    if (found === -1) {
      return actErr_('No se encontró el registro del deportista en la base de datos.', 'NOT_FOUND');
    }

    var getVal = function (names) {
      var idx = actFindHeaderIdx_(headers, names);
      return idx !== -1 ? String(dispVals[found][idx] || '').trim() : '';
    };
    var fechaCol = actFindHeaderIdx_(headers, ['Fecha Nacimiento']);
    var fechaIso = fechaCol !== -1 && typeof stFormatDateISO_ === 'function'
      ? stFormatDateISO_(rawVals[found][fechaCol])
      : getVal(['Fecha Nacimiento']);

    var linkFotoVal = getVal(['Link de foto']);
    var fotoFileId = typeof stExtractDriveFileId_ === 'function'
      ? (stExtractDriveFileId_(linkFotoVal) || stExtractDriveFileId_(getVal(['Foto'])))
      : '';
    var fotoPreviewUrl = fotoFileId ? 'https://lh3.googleusercontent.com/d/' + fotoFileId + '=w400' : '';

    var atleta = {
      'Codigo': getVal(['Codigo']),
      'Equipo': getVal(['Equipo']),
      'Deportistas': getVal(['Deportistas']),
      'NUIP': rec.nuip,
      'Fecha Nacimiento': fechaIso,
      'Edad': getVal(['Edad', 'Edad Decimal']),
      'Estado': getVal(['Estado']),
      'fotoPreviewUrl': fotoPreviewUrl,
      'hasExistingFoto': Boolean(fotoFileId || linkFotoVal),
      'Whatsaap Deportista': getVal(['Whatsaap Deportista', 'WhatsApp Deportista']).replace(/\D/g, ''),
      'Correo Electronico Deportista': getVal(['Correo Electronico Deportista', 'Correo Electrónico Deportista']),
      'Instagram': getVal(['Instagram']),
      'Dorsal': getVal(['Dorsal']),
      'Perfil Dominante': getVal(['Perfil Dominante']),
      'Posición Principal': getVal(['Posición Principal']),
      'Posición Alternativa': getVal(['Posición Alternativa']),
      'Sexo': getVal(['Sexo']),
      'Institución Educativa': getVal(['Institución Educativa']),
      'Grado': getVal(['Grado']),
      'Calendario Escolar': getVal(['Calendario Escolar']),
      'EPS': getVal(['EPS']),
      'Clínica de Atención': getVal(['Clínica de Atención']),
      'Grupo Sanguíneo': getVal(['Grupo Sanguíneo']),
      'RH': getVal(['RH']),
      'Acudiente': getVal(['Acudiente']),
      'Whatsaap Acudiente': getVal(['Whatsaap Acudiente', 'WhatsApp Acudiente']).replace(/\D/g, ''),
      'Correo Electronico Acudiente': getVal(['Correo Electronico Acudiente', 'Correo Electronico', 'Correo Electrónico']),
      'Contacto Adicional Celular': getVal(['Contacto Adicional Celular']).replace(/\D/g, ''),
      'Serial Autenticado': getVal(['Serial Autenticado']),
      'Tarjeta de Identidad': getVal(['Tarjeta de Identidad']),
      'Certificado EPS': getVal(['Certificado EPS']),
      'Certificado de Estudio': getVal(['Certificado de Estudio'])
    };

    return actOk_('Acceso verificado correctamente.', {
      mode: 'existente',
      catalogs: catalogs,
      deportista: atleta
    });
  } catch (err) {
    return actErr_(err.message || String(err));
  } finally {
    lock.releaseLock();
  }
}

/**
 * 3. GUARDAR DATOS ACTUALIZADOS O REGISTRAR ALUMNO NUEVO DESDE FORMULARIO EXTERNO
 * payload: { token, credencial, datos: {...}, fotoBase64?: string, documentos?: {...} }
 */
function guardarDatosActualizacion(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var p = payload || {};
    var token = String(p.token || '').trim();
    var credRaw = String(p.credencial || '').trim();
    var datos = p.datos || {};

    if (!token) return actErr_('Token de seguridad faltante.');
    var props = PropertiesService.getScriptProperties();
    var raw = props.getProperty(ACT_TOKEN_PREFIX + token);
    if (!raw) return actErr_('El enlace ha expirado o no es válido.');

    var rec = JSON.parse(raw);
    if (rec.used && rec.mode === 'nuevo') {
      return actErr_('Este enlace de registro ya fue utilizado anteriormente.');
    }
    if (rec.expiresAt && Date.now() > rec.expiresAt) {
      return actErr_('El enlace ha expirado. Solicita uno nuevo al club.');
    }

    // Re-validar credencial antes de cualquier escritura
    if (rec.mode === 'nuevo') {
      var pinClean = credRaw.replace(/\D/g, '');
      if (actSha256Hex_(pinClean + ':' + token) !== rec.pinHash) {
        return actErr_('PIN de seguridad inválido. Vuelve a autenticarte.');
      }
    } else {
      var nuipCred = actNormNuip_(credRaw);
      if (actSha256Hex_(nuipCred + ':' + token) !== rec.nuipHash) {
        return actErr_('NUIP de verificación inválido.');
      }
    }

    // Validación de campos obligatorios (todos excepto los 5 opcionales)
    var requiredFields = [
      'Equipo', 'Deportistas', 'NUIP', 'Fecha Nacimiento', 'Estado',
      'Whatsaap Deportista', 'Correo Electronico Deportista',
      'Dorsal', 'Perfil Dominante', 'Posición Principal', 'Posición Alternativa', 'Sexo',
      'Institución Educativa', 'Grado', 'Calendario Escolar',
      'EPS', 'Clínica de Atención', 'Grupo Sanguíneo', 'RH',
      'Acudiente', 'Whatsaap Acudiente', 'Correo Electronico Acudiente', 'Contacto Adicional Celular'
    ];
    for (var i = 0; i < requiredFields.length; i++) {
      var rf = requiredFields[i];
      if (!String(datos[rf] || '').trim()) {
        return actErr_('El campo "' + rf + '" es obligatorio.');
      }
    }

    var nuipNorm = actNormNuip_(datos['NUIP']);
    if (!nuipNorm) return actErr_('El NUIP ingresado no es válido.');

    var ss = actGetSpreadsheet_();
    var sh = ss.getSheetByName(actGetProp_('ST_SHEET_DEPORTISTAS'));
    if (!sh) return actErr_('No se encontró la hoja Deportistas.');

    var range = sh.getDataRange();
    var rawVals = range.getValues();
    var dispVals = range.getDisplayValues();
    var headers = dispVals[0] || [];
    var nuipCol = actFindHeaderIdx_(headers, ['NUIP']);
    var codCol = actFindHeaderIdx_(headers, ['Codigo']);
    var edadCol = actFindHeaderIdx_(headers, ['Edad', 'Edad Decimal']);
    var fotoCol = actFindHeaderIdx_(headers, ['Foto']);
    var linkFotoCol = actFindHeaderIdx_(headers, ['Link de foto']);

    var equipo = String(datos['Equipo'] || '').trim();
    var nombre = typeof stToProperCase_ === 'function' ? stToProperCase_(datos['Deportistas']) : String(datos['Deportistas'] || '').trim();
    var acudiente = typeof stToProperCase_ === 'function' ? stToProperCase_(datos['Acudiente']) : String(datos['Acudiente'] || '').trim();

    var parseDateFn = typeof stParseDateForSheet_ === 'function'
      ? stParseDateForSheet_
      : function (s) { return s; };
    var toNumFn = typeof stToNumberOrEmpty_ === 'function'
      ? stToNumberOrEmpty_
      : function (s) { var n = Number(s); return isNaN(n) ? s : n; };

    if (rec.mode === 'existente') {
      // Buscar fila por el NUIP asociado al token
      var foundIdx = -1;
      for (var r = 1; r < dispVals.length; r++) {
        if (actNormNuip_(dispVals[r][nuipCol]) === rec.nuip) {
          foundIdx = r;
          break;
        }
      }
      if (foundIdx === -1) {
        return actErr_('No se encontró el registro del deportista para actualizar.');
      }

      // Verificar si cambió NUIP y ya existe en otra fila
      if (nuipNorm !== rec.nuip) {
        for (var k = 1; k < dispVals.length; k++) {
          if (k !== foundIdx && actNormNuip_(dispVals[k][nuipCol]) === nuipNorm) {
            return actErr_('Jugador ya ha sido Registrado', 'DUPLICATE_NUIP');
          }
        }
      }

      var targetRow = foundIdx + 1;
      var existingRow = rawVals[foundIdx];
      var existingFormulas = sh.getRange(targetRow, 1, 1, headers.length).getFormulas()[0];

      // Foto nueva (si se adjuntó)
      var linkFoto = linkFotoCol !== -1 ? String(dispVals[foundIdx][linkFotoCol] || '').trim() : '';
      var fotoFileId = typeof stExtractDriveFileId_ === 'function' ? stExtractDriveFileId_(linkFoto) : '';
      var fotoUpdated = false;
      var driveWarn = '';
      if (p.fotoBase64) {
        try {
          var fotoRes = actSafeUploadFoto_(p.fotoBase64, equipo, nombre);
          if (fotoRes) {
            linkFoto = fotoRes.shareUrl;
            fotoFileId = fotoRes.fileId;
            fotoUpdated = true;
          }
        } catch (fotoErr) {
          driveWarn = 'Los datos fueron guardados, pero la foto no pudo subirse a Drive (' + (fotoErr.message || fotoErr) + ').';
        }
      }

      // Documentos opcionales (si se adjuntaron)
      var docsRes = { folderUrl: '', files: {} };
      if (p.documentos) {
        try {
          docsRes = actSafeUploadDocs_(p.documentos, equipo, nombre);
        } catch (docErr) {
          driveWarn = (driveWarn ? driveWarn + ' ' : '') + 'Los documentos PDF no pudieron subirse a Drive (' + (docErr.message || docErr) + ').';
        }
      }

      // Mapa de columnas editables permitidas (NUNCA toca Codigo, Edad, Proyección ni Valoraciones)
      var editableMap = {
        'Equipo': equipo,
        'Deportistas': nombre,
        'NUIP': Number(nuipNorm),
        'Fecha Nacimiento': parseDateFn(datos['Fecha Nacimiento']),
        'Estado': String(datos['Estado'] || '').trim(),
        'Link de foto': linkFoto,
        'Whatsaap Deportista': actFormatPhoneCo_(datos['Whatsaap Deportista']),
        'Correo Electronico Deportista': String(datos['Correo Electronico Deportista'] || '').trim(),
        'Instagram': String(datos['Instagram'] || '').trim(),
        'Dorsal': toNumFn(datos['Dorsal']),
        'Perfil Dominante': String(datos['Perfil Dominante'] || '').trim(),
        'Posición Principal': String(datos['Posición Principal'] || '').trim(),
        'Posición Alternativa': String(datos['Posición Alternativa'] || '').trim(),
        'Sexo': String(datos['Sexo'] || '').trim(),
        'Institución Educativa': String(datos['Institución Educativa'] || '').trim(),
        'Grado': String(datos['Grado'] || '').trim(),
        'Calendario Escolar': String(datos['Calendario Escolar'] || '').trim(),
        'EPS': String(datos['EPS'] || '').trim(),
        'Clínica de Atención': String(datos['Clínica de Atención'] || '').trim(),
        'Grupo Sanguíneo': String(datos['Grupo Sanguíneo'] || '').trim(),
        'RH': String(datos['RH'] || '').trim(),
        'Acudiente': acudiente,
        'Whatsaap Acudiente': actFormatPhoneCo_(datos['Whatsaap Acudiente']),
        'Correo Electronico Acudiente': String(datos['Correo Electronico Acudiente'] || '').trim(),
        'Correo Electronico': String(datos['Correo Electronico Acudiente'] || '').trim(),
        'Contacto Adicional Celular': toNumFn(String(datos['Contacto Adicional Celular'] || '').replace(/\D/g, '')),
        'Serial Autenticado': docsRes.files['Serial Autenticado'] || String(dispVals[foundIdx][actFindHeaderIdx_(headers, ['Serial Autenticado'])] || '').trim(),
        'Tarjeta de Identidad': docsRes.files['Tarjeta de Identidad'] || String(dispVals[foundIdx][actFindHeaderIdx_(headers, ['Tarjeta de Identidad'])] || '').trim(),
        'Certificado EPS': docsRes.files['Certificado EPS'] || String(dispVals[foundIdx][actFindHeaderIdx_(headers, ['Certificado EPS'])] || '').trim(),
        'Certificado de Estudio': docsRes.files['Certificado de Estudio'] || String(dispVals[foundIdx][actFindHeaderIdx_(headers, ['Certificado de Estudio'])] || '').trim()
      };

      var skipCols = [];
      var newRow = headers.map(function (rawH, idx) {
        var h = String(rawH || '').trim();
        var isProtected = (idx === codCol || idx === edadCol || idx === fotoCol)
          || (existingFormulas[idx] && String(existingFormulas[idx]).indexOf('=') === 0)
          || ACT_EXCLUDED_FIELDS.indexOf(h) !== -1 && h !== 'Link de foto';
        if (isProtected) {
          skipCols.push(idx);
          return existingRow[idx];
        }
        if (Object.prototype.hasOwnProperty.call(editableMap, h)) {
          return editableMap[h];
        }
        skipCols.push(idx);
        return existingRow[idx];
      });

      stWriteRowPreservingAutoCols_(sh, targetRow, headers, newRow, skipCols);

      if (fotoCol !== -1 && fotoFileId && (fotoUpdated || !existingRow[fotoCol])) {
        stSetCellImage_(sh, targetRow, fotoCol + 1, fotoFileId, nombre);
      }

      // Actualizar NUIP del token si el usuario lo corrigió
      if (nuipNorm !== rec.nuip) {
        rec.nuip = nuipNorm;
        rec.nuipHash = actSha256Hex_(nuipNorm + ':' + token);
        props.setProperty(ACT_TOKEN_PREFIX + token, JSON.stringify(rec));
      }

      SpreadsheetApp.flush();
      var edadActual = edadCol !== -1 ? sh.getRange(targetRow, edadCol + 1).getDisplayValue() : '';
      var codigoActual = codCol !== -1 ? sh.getRange(targetRow, codCol + 1).getDisplayValue() : '';

      return actOk_('Su formulario ha sido enviado exitosamente', {
        mode: 'existente',
        codigo: codigoActual,
        nuip: nuipNorm,
        edad: edadActual,
        fotoPreviewUrl: fotoFileId ? 'https://lh3.googleusercontent.com/d/' + fotoFileId + '=w400' : ''
      });
    }

    // ==================== MODO ALUMNO NUEVO ====================
    for (var j = 1; j < dispVals.length; j++) {
      if (actNormNuip_(dispVals[j][nuipCol]) === nuipNorm) {
        return actErr_('Jugador ya ha sido Registrado', 'DUPLICATE_NUIP');
      }
    }

    var nextCodigo = typeof stComputeNextCodigo_ === 'function' ? stComputeNextCodigo_(dispVals, codCol) : 'ACE0001';

    var linkFotoNew = '';
    var fotoFileIdNew = '';
    if (p.fotoBase64) {
      try {
        var fotoResNew = actSafeUploadFoto_(p.fotoBase64, equipo, nombre);
        if (fotoResNew) {
          linkFotoNew = fotoResNew.shareUrl;
          fotoFileIdNew = fotoResNew.fileId;
        }
      } catch (fotoNewErr) {}
    }

    var docsResNew = { folderUrl: '', files: {} };
    if (p.documentos) {
      try {
        docsResNew = actSafeUploadDocs_(p.documentos, equipo, nombre);
      } catch (docNewErr) {}
    }

    var lastDataRow = typeof stFindLastDataRow_ === 'function' ? stFindLastDataRow_(dispVals, headers) : sh.getLastRow();
    sh.insertRowAfter(lastDataRow);
    var newTargetRow = lastDataRow + 1;

    var srcRowRange = sh.getRange(lastDataRow, 1, 1, headers.length);
    var dstRowRange = sh.getRange(newTargetRow, 1, 1, headers.length);
    var srcFormulas = srcRowRange.getFormulas()[0];
    try {
      srcRowRange.copyTo(dstRowRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      srcRowRange.copyTo(dstRowRange, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
    } catch (fmtErr) {}

    // Copiar fórmulas automáticas de la fila anterior (como Edad y/o Codigo si tienen fórmula)
    var skipNewCols = [];
    for (var c = 0; c < headers.length; c++) {
      if (srcFormulas[c] && String(srcFormulas[c]).indexOf('=') === 0) {
        sh.getRange(lastDataRow, c + 1).copyTo(sh.getRange(newTargetRow, c + 1), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
        skipNewCols.push(c);
      }
    }
    if (edadCol !== -1 && skipNewCols.indexOf(edadCol) === -1) skipNewCols.push(edadCol);
    if (fotoCol !== -1 && skipNewCols.indexOf(fotoCol) === -1) skipNewCols.push(fotoCol);

    var newRecordMap = {
      'Codigo': nextCodigo,
      'Equipo': equipo,
      'Deportistas': nombre,
      'NUIP': Number(nuipNorm),
      'Fecha Nacimiento': parseDateFn(datos['Fecha Nacimiento']),
      'Estado': String(datos['Estado'] || '').trim(),
      'Link de foto': linkFotoNew,
      'Whatsaap Deportista': actFormatPhoneCo_(datos['Whatsaap Deportista']),
      'Correo Electronico Deportista': String(datos['Correo Electronico Deportista'] || '').trim(),
      'Instagram': String(datos['Instagram'] || '').trim(),
      'Dorsal': toNumFn(datos['Dorsal']),
      'Perfil Dominante': String(datos['Perfil Dominante'] || '').trim(),
      'Posición Principal': String(datos['Posición Principal'] || '').trim(),
      'Posición Alternativa': String(datos['Posición Alternativa'] || '').trim(),
      'Sexo': String(datos['Sexo'] || '').trim(),
      'Institución Educativa': String(datos['Institución Educativa'] || '').trim(),
      'Grado': String(datos['Grado'] || '').trim(),
      'Calendario Escolar': String(datos['Calendario Escolar'] || '').trim(),
      'EPS': String(datos['EPS'] || '').trim(),
      'Clínica de Atención': String(datos['Clínica de Atención'] || '').trim(),
      'Grupo Sanguíneo': String(datos['Grupo Sanguíneo'] || '').trim(),
      'RH': String(datos['RH'] || '').trim(),
      'Acudiente': acudiente,
      'Whatsaap Acudiente': actFormatPhoneCo_(datos['Whatsaap Acudiente']),
      'Correo Electronico Acudiente': String(datos['Correo Electronico Acudiente'] || '').trim(),
      'Correo Electronico': String(datos['Correo Electronico Acudiente'] || '').trim(),
      'Contacto Adicional Celular': toNumFn(String(datos['Contacto Adicional Celular'] || '').replace(/\D/g, '')),
      'Serial Autenticado': docsResNew.files['Serial Autenticado'] || '',
      'Tarjeta de Identidad': docsResNew.files['Tarjeta de Identidad'] || '',
      'Certificado EPS': docsResNew.files['Certificado EPS'] || '',
      'Certificado de Estudio': docsResNew.files['Certificado de Estudio'] || ''
    };

    var rowToWrite = headers.map(function (rawH, idx) {
      var h = String(rawH || '').trim();
      if (skipNewCols.indexOf(idx) !== -1) return '';
      if (Object.prototype.hasOwnProperty.call(newRecordMap, h)) return newRecordMap[h];
      return '';
    });

    stWriteRowPreservingAutoCols_(sh, newTargetRow, headers, rowToWrite, skipNewCols);

    if (fotoCol !== -1 && fotoFileIdNew) {
      stSetCellImage_(sh, newTargetRow, fotoCol + 1, fotoFileIdNew, nombre);
    }

    // Invalidar el token/PIN de un solo uso tras registro exitoso
    rec.used = true;
    rec.usedAt = Date.now();
    props.setProperty(ACT_TOKEN_PREFIX + token, JSON.stringify(rec));

    SpreadsheetApp.flush();
    var edadNueva = edadCol !== -1 ? sh.getRange(newTargetRow, edadCol + 1).getDisplayValue() : '';
    var codigoFinal = codCol !== -1 ? sh.getRange(newTargetRow, codCol + 1).getDisplayValue() : nextCodigo;

    return actOk_('Su formulario ha sido enviado exitosamente', {
      mode: 'nuevo',
      rowInserted: newTargetRow,
      codigo: codigoFinal,
      nuip: nuipNorm,
      edad: edadNueva,
      fotoPreviewUrl: fotoFileIdNew ? 'https://lh3.googleusercontent.com/d/' + fotoFileIdNew + '=w400' : ''
    });
  } catch (err) {
    return actErr_(err.message || String(err));
  } finally {
    lock.releaseLock();
  }
}

/**
 * Envío opcional por WhatsApp Business Cloud API si está configurado en PropertiesService.
 */
function actSendWhatsAppCloudApi_(toPhone, textMessage) {
  var phoneId = PropertiesService.getScriptProperties().getProperty('ST_WABA_PHONE_ID');
  var token = PropertiesService.getScriptProperties().getProperty('ST_WABA_TOKEN');
  if (!phoneId || !token || !toPhone) return { sent: false, reason: 'NO_WABA_CONFIG' };
  try {
    var url = 'https://graph.facebook.com/v19.0/' + encodeURIComponent(phoneId) + '/messages';
    var res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({
        messaging_product: 'whatsapp',
        to: toPhone,
        type: 'text',
        text: { preview_url: true, body: textMessage }
      }),
      muteHttpExceptions: true
    });
    var code = res.getResponseCode();
    return { sent: code >= 200 && code < 300, statusCode: code };
  } catch (e) {
    return { sent: false, reason: e.message || String(e) };
  }
}

/**
 * 4. ENVIAR ENLACE DE ACTUALIZACIÓN / REGISTRO POR CORREO Y/O WHATSAPP
 * payload: {
 *   mode, url, pin, expiresAtISO, deportista, equipo, clubNombre, clubPrimary,
 *   canales: { waAlumno, emailAlumno, waAcudiente, emailAcudiente },
 *   destinos: { waAlumno, emailAlumno, waAcudiente, emailAcudiente }
 * }
 */
function enviarEnlaceActualizacion(payload) {
  try {
    var p = payload || {};
    var mode = String(p.mode || 'existente').toLowerCase() === 'nuevo' ? 'nuevo' : 'existente';
    var url = String(p.url || '').trim();
    if (!url) return actErr_('Primero debes generar el enlace seguro antes de enviarlo.');

    var pin = String(p.pin || '').trim();
    var expTxt = String(p.expiresAtISO || '').trim();
    var clubName = String(p.clubNombre || 'SoccerTraining').trim();
    var primary = String(p.clubPrimary || '#144382').trim();
    var depName = String(p.deportista || '').trim();
    var equipo = String(p.equipo || '').trim();
    var canales = p.canales || {};
    var destinos = p.destinos || {};

    var anySelected = Boolean(canales.waAlumno || canales.emailAlumno || canales.waAcudiente || canales.emailAcudiente);
    if (!anySelected) {
      return actErr_('Selecciona al menos un canal de envío (WhatsApp o Correo de Deportista/Acudiente).');
    }

    var isNuevo = mode === 'nuevo';
    var titulo = isNuevo ? 'Registro Inicial de Deportista' : 'Actualización de Datos del Deportista';
    var waText = isNuevo
      ? '⚽ *' + clubName + ' — ' + titulo + '*\n\n'
        + 'Hola, te compartimos el enlace seguro para completar tu ficha de registro:\n'
        + url + '\n\n'
        + '🔐 *PIN de acceso (6 dígitos):* ' + pin + '\n'
        + (expTxt ? '⏳ Vigente hasta: ' + expTxt + '\n' : '')
        + '\nUna vez completado el formulario, el PIN se desactivará automáticamente.'
      : '⚽ *' + clubName + ' — ' + titulo + '*\n\n'
        + 'Hola' + (depName ? ' ' + depName : '') + (equipo ? ' (' + equipo + ')' : '') + ', te compartimos el enlace seguro para actualizar tus datos:\n'
        + url + '\n\n'
        + '🔐 *Clave de acceso:* Ingresa el número de *NUIP* del deportista (10 dígitos) para desbloquear el formulario.\n'
        + (expTxt ? '⏳ Vigente hasta: ' + expTxt : '');

    var htmlBody = ''
      + '<div style="font-family:Roboto,Arial,sans-serif;background:#F0F7FF;padding:24px;color:#0F172A;">'
      + '  <div style="max-width:560px;margin:0 auto;background:#FFFFFF;border:1px solid #BAE6FD;border-radius:16px;overflow:hidden;">'
      + '    <div style="background:' + actEscHtml_(primary) + ';color:#FFFFFF;padding:20px 24px;">'
      + '      <div style="font-size:12px;letter-spacing:.08em;text-transform:uppercase;opacity:.85;">' + actEscHtml_(clubName) + '</div>'
      + '      <h2 style="margin:4px 0 0;font-size:20px;">' + actEscHtml_(titulo) + '</h2>'
      + '    </div>'
      + '    <div style="padding:24px;line-height:1.6;font-size:14px;">'
      + (isNuevo
          ? '<p style="margin-top:0;">Te invitamos a completar el formulario seguro de <strong>Registro Inicial</strong> de deportista.</p>'
            + '<div style="background:#E0F2FE;border:1px solid #BAE6FD;border-radius:12px;padding:16px;text-align:center;margin:18px 0;">'
            + '  <div style="font-size:12px;color:#334155;text-transform:uppercase;font-weight:700;letter-spacing:.06em;">PIN de Seguridad (6 dígitos)</div>'
            + '  <div style="font-size:30px;font-weight:900;letter-spacing:6px;color:' + actEscHtml_(primary) + ';margin-top:4px;">' + actEscHtml_(pin) + '</div>'
            + '</div>'
          : '<p style="margin-top:0;">Hola' + (depName ? ' <strong>' + actEscHtml_(depName) + '</strong>' : '') + (equipo ? ' (' + actEscHtml_(equipo) + ')' : '') + ', te compartimos el enlace seguro para revisar y actualizar tus datos en nuestra plataforma.</p>'
            + '<div style="background:#E0F2FE;border:1px solid #BAE6FD;border-radius:12px;padding:14px 16px;margin:16px 0;font-size:13px;color:#0F172A;">'
            + '  <strong>Protección de acceso:</strong> Al abrir el enlace deberás ingresar el número de <strong>NUIP (10 dígitos)</strong> del deportista para desbloquear el formulario.'
            + '</div>')
      + '      <div style="text-align:center;margin:22px 0;">'
      + '        <a href="' + actEscHtml_(url) + '" style="display:inline-block;background:' + actEscHtml_(primary) + ';color:#FFFFFF;text-decoration:none;font-weight:700;padding:13px 26px;border-radius:10px;">Abrir Formulario Seguro</a>'
      + '      </div>'
      + '      <p style="font-size:12px;color:#475569;word-break:break-all;">Si el botón no abre, copia y pega este enlace en tu navegador:<br><a href="' + actEscHtml_(url) + '" style="color:#0284C7;">' + actEscHtml_(url) + '</a></p>'
      + (expTxt ? '<p style="font-size:12px;color:#64748B;margin-bottom:0;">Enlace vigente hasta: <strong>' + actEscHtml_(expTxt) + '</strong>.</p>' : '')
      + '    </div>'
      + '  </div>'
      + '</div>';

    var emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    var emailsSent = [];
    var waLinks = [];
    var waApiSent = [];
    var errores = [];

    var trySendEmail = function (label, addr) {
      var clean = String(addr || '').trim();
      if (!emailRegex.test(clean)) {
        errores.push('Correo inválido para ' + label + '.');
        return;
      }
      MailApp.sendEmail({
        to: clean,
        subject: clubName + ' — ' + titulo + (depName ? ' (' + depName + ')' : ''),
        htmlBody: htmlBody,
        body: waText.replace(/\*/g, '')
      });
      emailsSent.push({ label: label, email: clean });
    };

    var trySendWa = function (label, rawPhone) {
      var phone = actFormatPhoneCo_(rawPhone);
      if (!phone || phone.length < 10) {
        errores.push('Número de WhatsApp inválido para ' + label + '.');
        return;
      }
      var apiRes = actSendWhatsAppCloudApi_(phone, waText);
      if (apiRes.sent) {
        waApiSent.push({ label: label, phone: phone });
      }
      waLinks.push({
        label: label,
        phone: phone,
        viaApi: Boolean(apiRes.sent),
        url: 'https://wa.me/' + phone + '?text=' + encodeURIComponent(waText)
      });
    };

    if (canales.emailAlumno) trySendEmail('Deportista', destinos.emailAlumno);
    if (canales.emailAcudiente) trySendEmail('Acudiente', destinos.emailAcudiente);
    if (canales.waAlumno) trySendWa('Deportista', destinos.waAlumno);
    if (canales.waAcudiente) trySendWa('Acudiente', destinos.waAcudiente);

    if (!emailsSent.length && !waLinks.length) {
      return actErr_(errores.join(' ') || 'No se pudo enviar por ningún canal seleccionado.');
    }

    return actOk_('Enviado Correctamente', {
      emailsSent: emailsSent,
      waLinks: waLinks,
      waApiSent: waApiSent,
      warnings: errores
    });
  } catch (err) {
    return actErr_(err.message || String(err));
  }
}
