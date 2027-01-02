/**
 * ============================================================================
 * SOCCERTRAINING PWA — MÓDULO CARNET DE METODOLOGÍA (GESTIÓN DEPORTISTAS)
 * Archivo: CarnetService.gs
 * Hoja origen: 🟢SoccerTraining → "Deportistas" (gid=0) y "Configuracion"
 * Carpeta Drive Fotos: "Fotos" (ID resguardado en PropertiesService)
 * Respuestas normalizadas: { status: 'ok' | 'error', ok: boolean, message: string, data: any }
 * ============================================================================
 */

const CARNET_DEFAULT_PROPS = {
  ST_SPREADSHEET_ID: '1oVZ0yExXXWRtg7S0kUG3Bd4wujol4qwk4TPyqsGby4k',
  ST_SHEET_DEPORTISTAS: 'Deportistas',
  ST_SHEET_CONFIG: 'Configuracion',
  ST_FOLDER_FOTOS_ID: '10T-0iGAX2wWjRJbq9Klrj2vufeYGY-OJ',
  ST_FOLDER_CARNETS_ID: '10T-0iGAX2wWjRJbq9Klrj2vufeYGY-OJ'
};

/**
 * Ejecuta esta función UNA SOLA VEZ desde Google Apps Script (▶ Ejecutar)
 * para asegurar los IDs de la carpeta Fotos y hoja Deportistas en PropertiesService.
 */
function configurarPropiedadesCarnet() {
  try {
    var props = PropertiesService.getScriptProperties();
    var current = props.getProperties();
    var toSet = {};
    Object.keys(CARNET_DEFAULT_PROPS).forEach(function (k) {
      if (!current[k]) toSet[k] = CARNET_DEFAULT_PROPS[k];
    });
    if (Object.keys(toSet).length) {
      props.setProperties(toSet, false);
    }
    var ss = SpreadsheetApp.openById(carnetGetProp_('ST_SPREADSHEET_ID'));
    var fotosFolder = DriveApp.getFolderById(carnetGetProp_('ST_FOLDER_FOTOS_ID'));
    return {
      status: 'ok',
      ok: true,
      message: 'Propiedades del módulo Carnet configuradas correctamente.',
      data: {
        spreadsheet: ss.getName(),
        folderFotos: fotosFolder.getName()
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  }
}

function carnetGetProp_(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val || CARNET_DEFAULT_PROPS[key] || '';
}

function carnetNormNuip_(val) {
  var d = String(val === null || val === undefined ? '' : val).replace(/\D/g, '');
  if (!d) return '';
  return d.length < 10 ? d.padStart(10, '0') : d.slice(0, 10);
}

function carnetEscHtml_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function carnetSanitizeFilePart_(s) {
  return String(s || '')
    .replace(/[\\/:*?"<>|]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

function carnetExtractDriveId_(url) {
  var s = String(url || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  return m ? m[1] : '';
}

/**
 * Busca la fotografía del deportista en la carpeta Drive "Fotos" usando "<Equipo> - <Deportista>"
 * (y variantes sin guion), con respaldo a la columna "Link de foto".
 * Devuelve tanto URL pública de miniatura como Data URI base64 (para PDF/Canvas sin CORS).
 */
function carnetResolveFotoInfo_(equipo, deportista, linkFotoFallback) {
  var file = null;
  try {
    var folder = DriveApp.getFolderById(carnetGetProp_('ST_FOLDER_FOTOS_ID'));
    var eq = String(equipo || '').trim();
    var dep = String(deportista || '').trim();
    var candidates = [];
    if (eq && dep) {
      candidates.push((eq + ' - ' + dep).toLowerCase());
      candidates.push((eq + '_' + dep).toLowerCase());
      candidates.push((eq + ' ' + dep).toLowerCase());
    }
    if (dep) candidates.push(dep.toLowerCase());

    var files = folder.getFiles();
    while (files.hasNext()) {
      var f = files.next();
      var baseName = String(f.getName() || '').replace(/\.[^.]+$/, '').trim().toLowerCase();
      if (candidates.indexOf(baseName) !== -1) {
        file = f;
        break;
      }
    }
  } catch (e) {}

  if (!file && linkFotoFallback) {
    var fid = carnetExtractDriveId_(linkFotoFallback);
    if (fid) {
      try { file = DriveApp.getFileById(fid); } catch (e2) {}
    }
  }

  if (file) {
    try {
      var blob = file.getBlob();
      var mime = blob.getContentType() || 'image/jpeg';
      var b64 = Utilities.base64Encode(blob.getBytes());
      return {
        found: true,
        fileId: file.getId(),
        fotoUrl: 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w400',
        dataUri: 'data:' + mime + ';base64,' + b64
      };
    } catch (e3) {
      return {
        found: true,
        fileId: file.getId(),
        fotoUrl: 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w400',
        dataUri: ''
      };
    }
  }

  return {
    found: false,
    fileId: '',
    fotoUrl: linkFotoFallback || '',
    dataUri: ''
  };
}

/**
 * Endpoint ligero para resolver la foto desde Drive "Fotos" (y convertirla a Data URI
 * para que la exportación PNG en <canvas> nunca sufra bloqueos CORS).
 */
function resolverFotoCarnet(payload) {
  try {
    var p = payload || {};
    var info = carnetResolveFotoInfo_(p.equipo, p.deportista, p.linkFoto);
    return {
      status: 'ok',
      ok: true,
      message: info.found ? 'Foto encontrada en carpeta Fotos.' : 'Sin foto en Drive; se usará respaldo.',
      data: info
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  }
}

/**
 * Generador vectorial puro CODE128B en SVG (100% escaneable, sin librerías externas).
 */
const CARNET_CODE128_PATTERNS = [
  '212222','222122','222221','121223','121322','131222','122213','122312','132212','221213',
  '221312','231212','112232','122132','122231','113222','123122','123221','223211','221132',
  '221231','213212','223112','312131','311222','321122','321221','312212','322112','322211',
  '212123','212321','232121','111323','131123','131321','112313','132113','132311','211313',
  '231113','231311','112133','112331','132131','113123','113321','133121','313121','211331',
  '231131','213113','213311','213131','311123','311321','331121','312113','312311','332111',
  '314111','221411','431111','111224','111422','121124','121421','141122','141221','112214',
  '112412','122114','122411','142112','142211','241211','221114','413111','241112','134111',
  '111242','121142','121241','114212','124112','124211','411212','421112','421211','212141',
  '214121','412121','111143','111341','131141','114113','114311','411113','411311','113141',
  '114131','311141','411131','211412','211214','211232','2331112'
];

function carnetBuildCode128Svg_(text, height) {
  var str = String(text || '0000000000').replace(/[^\x20-\x7E]/g, '');
  if (!str) str = '0000000000';
  var codes = [104]; // Start Code B
  var checksum = 104;
  for (var i = 0; i < str.length; i++) {
    var val = str.charCodeAt(i) - 32;
    if (val < 0 || val > 94) val = 0;
    codes.push(val);
    checksum += val * (i + 1);
  }
  codes.push(checksum % 103);
  codes.push(106); // Stop

  var h = height || 46;
  var x = 10;
  var rects = [];
  codes.forEach(function (c) {
    var pat = CARNET_CODE128_PATTERNS[c] || '';
    for (var j = 0; j < pat.length; j++) {
      var w = parseInt(pat.charAt(j), 10) * 1.6;
      if (j % 2 === 0) {
        rects.push('<rect x="' + x.toFixed(1) + '" y="0" width="' + w.toFixed(1) + '" height="' + h + '" fill="#0F172A"/>');
      }
      x += w;
    }
  });
  var totalW = (x + 10).toFixed(1);
  return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + totalW + ' ' + h + '" width="100%" height="' + h + '" preserveAspectRatio="xMidYMid meet">'
    + '<rect width="' + totalW + '" height="' + h + '" fill="#FFFFFF"/>'
    + rects.join('')
    + '</svg>';
}

function carnetBuildPdfHtml_(dep, club, fotoDataUri) {
  var primary = (club && club.primary) || '#144382';
  var secondary = (club && club.secondary) || '#0D2E5C';
  var accent = (club && club.accent) || '#0284C7';
  var clubName = (club && club.name) || 'SoccerTraining';
  var nuip = carnetNormNuip_(dep.nuip);
  var barcodeSvg = carnetBuildCode128Svg_(nuip || dep.codigo || '0000000000', 48);

  var logoHtml = (club && club.logo)
    ? '<img src="' + carnetEscHtml_(club.logo) + '" style="width:44px;height:44px;object-fit:contain;border-radius:10px;background:#fff;padding:3px;" />'
    : '<div style="width:44px;height:44px;border-radius:10px;background:#fff;color:' + primary + ';display:flex;align-items:center;justify-content:center;font-weight:900;font-size:16px;">ST</div>';

  var fotoSrc = fotoDataUri || dep.fotoDataUri || dep.fotoUrl || '';
  var fotoHtml = fotoSrc
    ? '<img src="' + carnetEscHtml_(fotoSrc) + '" style="width:108px;height:108px;border-radius:50%;object-fit:cover;border:4px solid ' + accent + ';background:#E0F2FE;" />'
    : '<div style="width:108px;height:108px;border-radius:50%;background:#E0F2FE;color:' + primary + ';display:flex;align-items:center;justify-content:center;font-weight:900;font-size:38px;border:4px solid ' + accent + ';">' + carnetEscHtml_((dep.deportista || 'D').charAt(0).toUpperCase()) + '</div>';

  return '<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"/>'
    + '<style>'
    + '@page { size: 74mm 112mm; margin: 4mm; }'
    + 'body { margin: 0; padding: 0; font-family: Arial, Helvetica, sans-serif; background: #FFFFFF; display:flex; justify-content:center; align-items:center; }'
    + '.card { width: 64mm; border-radius: 14px; overflow: hidden; border: 1.5px solid #BAE6FD; background: #FFFFFF; box-shadow: 0 4px 12px rgba(20,67,130,0.12); }'
    + '.top { background: ' + primary + '; color: #FFFFFF; padding: 12px 12px 26px; text-align: center; position: relative; }'
    + '.top-brand { display: flex; align-items: center; justify-content: center; gap: 8px; }'
    + '.club-name { font-size: 11px; font-weight: 800; letter-spacing: 0.4px; text-transform: uppercase; text-align:left; line-height:1.15; }'
    + '.tag { display:inline-block; margin-top: 7px; padding: 3px 10px; border-radius: 999px; background: ' + secondary + '; border: 1px solid #38BDF8; font-size: 8.5px; font-weight: 800; letter-spacing: 1px; color: #FFFFFF; }'
    + '.photo-box { margin-top: -20px; text-align: center; position: relative; z-index: 2; }'
    + '.name { text-align: center; font-size: 13px; font-weight: 900; color: #0F172A; margin: 8px 10px 2px; line-height: 1.2; }'
    + '.code-pill { text-align:center; margin-bottom: 10px; }'
    + '.code-pill span { display:inline-block; background:#E0F2FE; color:' + primary + '; border:1px solid #BAE6FD; border-radius:999px; padding: 2px 10px; font-size: 9.5px; font-weight: 800; }'
    + '.meta { display: flex; margin: 0 10px 10px; border-radius: 10px; overflow: hidden; border: 1px solid #BAE6FD; }'
    + '.meta-left { flex: 1; background: #F0F7FF; padding: 8px 10px; }'
    + '.meta-right { width: 64px; background: ' + primary + '; color: #FFFFFF; padding: 6px; text-align: center; display:flex; flex-direction:column; justify-content:center; }'
    + '.m-lbl { font-size: 7.5px; text-transform: uppercase; font-weight: 700; opacity: 0.78; letter-spacing: 0.5px; }'
    + '.m-val { font-size: 11px; font-weight: 800; color: ' + primary + '; margin-top: 2px; }'
    + '.dorsal-val { font-size: 20px; font-weight: 900; color: #FFFFFF; line-height: 1.05; }'
    + '.barcode-box { margin: 0 10px 10px; padding: 8px 8px 6px; border-radius: 10px; border: 1px solid #BAE6FD; background: #FFFFFF; text-align: center; }'
    + '.nuip-txt { font-family: "Courier New", monospace; font-size: 11px; font-weight: 800; letter-spacing: 2px; color: #0F172A; margin-top: 3px; }'
    + '.foot { background: ' + secondary + '; color: #FFFFFF; text-align: center; font-size: 7.5px; font-weight: 700; padding: 5px; letter-spacing: 0.6px; }'
    + '</style></head><body>'
    + '<div class="card">'
    +   '<div class="top">'
    +     '<div class="top-brand">' + logoHtml + '<div class="club-name">' + carnetEscHtml_(clubName) + '</div></div>'
    +     '<div class="tag">CARNET DE METODOLOGÍA</div>'
    +   '</div>'
    +   '<div class="photo-box">' + fotoHtml + '</div>'
    +   '<div class="name">' + carnetEscHtml_(dep.deportista || 'Deportista') + '</div>'
    +   '<div class="code-pill"><span>' + carnetEscHtml_(dep.codigo || 'ACE0000') + '</span></div>'
    +   '<div class="meta">'
    +     '<div class="meta-left"><div class="m-lbl" style="color:#334155;">Equipo / Categoría</div><div class="m-val">' + carnetEscHtml_(dep.equipo || '—') + '</div></div>'
    +     '<div class="meta-right"><div class="m-lbl">Dorsal</div><div class="dorsal-val">' + carnetEscHtml_(dep.dorsal || '—') + '</div></div>'
    +   '</div>'
    +   '<div class="barcode-box">' + barcodeSvg + '<div class="nuip-txt">' + carnetEscHtml_(nuip || '0000000000') + '</div></div>'
    +   '<div class="foot">SOCCERTRAINING · SPORTACADEMY V4.1</div>'
    + '</div>'
    + '</body></html>';
}

function carnetGetOrCreateCarnetsFolder_() {
  var parent = DriveApp.getFolderById(carnetGetProp_('ST_FOLDER_CARNETS_ID'));
  var it = parent.getFoldersByName('Carnets_Metodologia');
  if (it.hasNext()) return it.next();
  return parent.createFolder('Carnets_Metodologia');
}

function carnetFileBaseName_(dep) {
  var c = carnetSanitizeFilePart_(dep.codigo || 'ACE');
  var eq = carnetSanitizeFilePart_(dep.equipo || 'Equipo');
  var n = carnetSanitizeFilePart_(dep.deportista || 'Deportista');
  return c + ' - ' + eq + ' - ' + n + ' - Carnet';
}

/**
 * Genera y guarda el Carnet en PDF dentro de Google Drive (POST action=carnetGenerarPdf).
 */
function generarCarnetPdf(payload) {
  try {
    if (!payload || !payload.deportista) throw new Error('Faltan los datos del deportista para generar el carnet.');
    var dep = payload.deportista;
    var club = payload.club || {};
    var fotoInfo = carnetResolveFotoInfo_(dep.equipo, dep.deportista, dep.linkFoto || dep.fotoUrl);
    var html = carnetBuildPdfHtml_(dep, club, fotoInfo.dataUri);
    var fileName = carnetFileBaseName_(dep) + '.pdf';

    var folder = carnetGetOrCreateCarnetsFolder_();
    var blob = Utilities.newBlob(html, 'text/html', fileName + '.html').getAs('application/pdf').setName(fileName);
    var file = folder.createFile(blob);
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (e) {}

    return {
      status: 'ok',
      ok: true,
      message: 'Carnet PDF generado correctamente en Drive.',
      data: {
        fileId: file.getId(),
        fileName: file.getName(),
        fileUrl: file.getUrl(),
        downloadUrl: 'https://drive.google.com/uc?export=download&id=' + file.getId(),
        format: 'pdf'
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  }
}

/**
 * Guarda el Carnet PNG enviado desde el canvas del cliente en Drive y/o lo usa para envío.
 */
function guardarCarnetPngEnDrive_(dep, pngDataUri) {
  var base64 = String(pngDataUri || '').replace(/^data:image\/png;base64,/, '');
  if (!base64) throw new Error('Imagen PNG vacía.');
  var bytes = Utilities.base64Decode(base64);
  var fileName = carnetFileBaseName_(dep) + '.png';
  var blob = Utilities.newBlob(bytes, 'image/png', fileName);
  var folder = carnetGetOrCreateCarnetsFolder_();
  var file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}
  return {
    file: file,
    blob: blob,
    fileId: file.getId(),
    fileName: file.getName(),
    fileUrl: file.getUrl(),
    downloadUrl: 'https://drive.google.com/uc?export=download&id=' + file.getId(),
    format: 'png'
  };
}

/**
 * Envía el Carnet de Metodología (PDF o PNG) al Deportista y/o Acudiente por Correo y/o WhatsApp.
 */
function enviarCarnetMetodologia(payload) {
  try {
    if (!payload || !payload.deportista) throw new Error('Faltan datos del deportista para enviar el carnet.');
    var dep = payload.deportista;
    var club = payload.club || {};
    var clubName = (club && club.name) || 'SoccerTraining — SPORTACADEMY V4.1';
    var format = String(payload.format || 'pdf').toLowerCase() === 'png' ? 'png' : 'pdf';
    var canales = payload.canales || {};

    var fileObj = null;
    var fileBlob = null;
    var fileUrl = '';
    var fileInfo = null;

    if (format === 'png' && payload.pngDataUri) {
      var savedPng = guardarCarnetPngEnDrive_(dep, payload.pngDataUri);
      fileObj = savedPng.file;
      fileBlob = savedPng.blob;
      fileUrl = savedPng.fileUrl;
      fileInfo = { fileId: savedPng.fileId, fileName: savedPng.fileName, fileUrl: savedPng.fileUrl, downloadUrl: savedPng.downloadUrl, format: 'png' };
    } else {
      var pdfRes = generarCarnetPdf({ deportista: dep, club: club });
      if (pdfRes.status !== 'ok') return pdfRes;
      fileInfo = pdfRes.data;
      fileObj = DriveApp.getFileById(fileInfo.fileId);
      fileBlob = fileObj.getAs(MimeType.PDF);
      fileUrl = fileInfo.fileUrl;
    }

    var subject = 'Carnet de Metodología — ' + (dep.deportista || '') + ' (' + (dep.codigo || '') + ')';
    var resumenTxt = '🪪 *' + clubName + '*\n'
      + '📋 *Carnet de Metodología*\n'
      + '• Deportista: ' + (dep.deportista || '—') + '\n'
      + '• Código: ' + (dep.codigo || '—') + ' | Dorsal: #' + (dep.dorsal || '—') + '\n'
      + '• Equipo: ' + (dep.equipo || '—') + '\n'
      + '• Formato: ' + format.toUpperCase() + '\n'
      + '📥 Descargar Carnet: ' + fileUrl;

    var enviados = [];
    var waLinks = [];
    var errores = [];

    if (canales.emailAlumno && dep.correoDeportista) {
      try {
        MailApp.sendEmail({
          to: String(dep.correoDeportista).trim(),
          subject: subject,
          body: 'Hola ' + (dep.deportista || '') + ',\n\nAdjuntamos tu Carnet de Metodología en formato ' + format.toUpperCase() + '.\n\nEnlace en Drive: ' + fileUrl + '\n\nAtentamente,\n' + clubName,
          attachments: [fileBlob]
        });
        enviados.push('Correo Deportista (' + dep.correoDeportista + ')');
      } catch (e1) { errores.push('Correo Deportista: ' + (e1.message || String(e1))); }
    }

    if (canales.emailAcudiente && dep.correoAcudiente) {
      try {
        MailApp.sendEmail({
          to: String(dep.correoAcudiente).trim(),
          subject: subject,
          body: 'Cordial saludo ' + (dep.acudiente || 'Acudiente') + ',\n\nAdjuntamos el Carnet de Metodología de ' + (dep.deportista || '') + ' en formato ' + format.toUpperCase() + '.\n\nEnlace en Drive: ' + fileUrl + '\n\nAtentamente,\n' + clubName,
          attachments: [fileBlob]
        });
        enviados.push('Correo Acudiente (' + dep.correoAcudiente + ')');
      } catch (e2) { errores.push('Correo Acudiente: ' + (e2.message || String(e2))); }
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
            enviados.push('WhatsApp Business ' + label + ' (+' + phone + ')');
            return;
          }
        } catch (wErr) {}
      }
      waLinks.push({
        label: label,
        phone: phone,
        url: 'https://wa.me/' + phone + '?text=' + encodeURIComponent(resumenTxt)
      });
      enviados.push('WhatsApp ' + label + ' (+' + phone + ')');
    }

    if (canales.waAlumno && dep.whatsappDeportista) {
      sendWa_('Deportista', dep.whatsappDeportista);
    }
    if (canales.waAcudiente && dep.whatsappAcudiente) {
      sendWa_('Acudiente', dep.whatsappAcudiente);
    }

    if (!enviados.length && errores.length) {
      return { status: 'error', ok: false, message: errores.join(' | '), data: null };
    }

    return {
      status: 'ok',
      ok: true,
      message: 'Enviado Correctamente',
      data: {
        file: fileInfo,
        enviados: enviados,
        waLinks: waLinks,
        errores: errores
      }
    };
  } catch (err) {
    return { status: 'error', ok: false, message: err.message || String(err), data: null };
  }
}
