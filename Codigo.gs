/**
 * ============================================================================
 * SOCCERTRAINING PWA — PUNTO DE ENTRADA GOOGLE APPS SCRIPT (Codigo.gs)
 * Soporta tanto la interfaz Web App directa como API JSON para GitHub Pages/PWA
 * ============================================================================
 */

function doGet(e) {
  var action = e && e.parameter ? String(e.parameter.action || '').trim() : '';

  if (action) {
    try {
      var data;
      if (action === 'bootstrap') {
        data = getDeportistasBootstrap();
      } else if (action === 'porEquipo') {
        data = obtenerDeportistasPorEquipo(e.parameter.equipo || '');
      } else if (action === 'checkNuip') {
        data = verificarNuipDuplicado(e.parameter.nuip || '');
      } else if (action === 'docsFolder') {
        data = obtenerLinkCarpetaDocumentos(e.parameter.equipo || '', e.parameter.deportista || '');
      } else if (action === 'antBootstrap') {
        data = getAntropometriaBootstrap();
      } else if (action === 'cptBootstrap') {
        data = getPesoTallaBootstrap();
      } else if (action === 'sltBootstrap') {
        data = getSaltosBootstrap();
      } else if (action === 'rm1Bootstrap') {
        data = getFuerzaRM1Bootstrap();
      } else if (action === 'agiBootstrap') {
        data = getAgilidadBootstrap();
      } else if (action === 'yytBootstrap') {
        data = getYoyoTestBootstrap();
      } else if (action === 'velBootstrap') {
        data = getVelocidad30Bootstrap();
      } else if (action === 'rvlBootstrap') {
        data = getResVelocidadBootstrap();
      } else if (action === 'fleBootstrap') {
        data = getFlexibilidadBootstrap();
      } else if (action === 'cfgBootstrap') {
        data = getConfiguracionPublica();
      } else if (action === 'actPublicInfo') {
        data = obtenerInfoPublicaActualizacion(e.parameter.token || '');
      } else if (action === 'actGenerarLink') {
        data = generarLinkActualizacion({
          mode: e.parameter.mode || 'existente',
          nuip: e.parameter.nuip || '',
          expirationDays: e.parameter.expirationDays || ''
        });
      } else if (action === 'actValidarAcceso') {
        data = validarAccesoActualizacion({
          token: e.parameter.token || '',
          credencial: e.parameter.credencial || ''
        });
      } else if (action === 'calGetConfig') {
        data = calGetConfig();
      } else if (action === 'calGetEventos') {
        data = calGetEventos({
          startISO: e.parameter.startISO || '',
          endISO: e.parameter.endISO || ''
        });
      } else {
        data = { ok: false, message: 'Acción GET no soportada: ' + action };
      }
      return ContentService.createTextOutput(JSON.stringify(data))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, message: err.message || String(err) }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  var viewParam = e && e.parameter ? String(e.parameter.view || '').trim().toLowerCase() : '';
  var modeParam = e && e.parameter ? String(e.parameter.mode || '').trim().toLowerCase() : '';
  if (viewParam === 'actualizacion' || modeParam === 'nuevo') {
    var tokenParam = e && e.parameter ? String(e.parameter.token || '').trim() : '';
    var tplAct = HtmlService.createTemplateFromFile('ActualizacionDatos');
    var tokInfo = typeof obtenerInfoPublicaTokenActualizacion_ === 'function'
      ? obtenerInfoPublicaTokenActualizacion_(tokenParam)
      : { valid: false, mode: modeParam === 'nuevo' ? 'nuevo' : 'existente', message: 'Servicio no inicializado.' };
    var branding = typeof actGetPublicBranding_ === 'function'
      ? actGetPublicBranding_()
      : { nombre: 'SoccerTraining', logoUrl: '', primary: '#144382', secondary: '#0D2E5C', accent: '#0284C7' };
    var webAppUrl = '';
    try { webAppUrl = ScriptApp.getService().getUrl() || ''; } catch (uErr) {}

    tplAct.initialToken = tokenParam;
    tplAct.initialMode = tokInfo.mode || (modeParam === 'nuevo' ? 'nuevo' : 'existente');
    tplAct.tokenInfoJson = JSON.stringify(tokInfo);
    tplAct.brandingJson = JSON.stringify(branding);
    tplAct.webAppUrl = webAppUrl;

    return tplAct.evaluate()
      .setTitle((branding.nombre || 'SoccerTraining') + ' — Actualización de Datos')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, viewport-fit=cover')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('SoccerTraining — PWA Gestión Deportiva')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Endpoint POST JSON para guardar o editar desde PWA externa (ej. GitHub Pages / Firebase)
 * manteniendo el 100% de los datos en 🟢SoccerTraining.
 */
function doPost(e) {
  try {
    var body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    var action = String(body.action || '').trim();
    var payload = body.payload || {};
    var res;

    if (action === 'guardar') {
      res = guardarDeportista(payload);
    } else if (action === 'editar') {
      res = editarDeportistaPorNuip(payload);
    } else if (action === 'antGuardar') {
      res = guardarAntropometria(payload);
    } else if (action === 'antEditar') {
      res = editarAntropometriaPorCodigo(payload);
    } else if (action === 'antEliminar') {
      res = eliminarAntropometriaPorCodigo(payload.codEvaluacion || '');
    } else if (action === 'antGenerarCarta') {
      res = generarCartaAntropometricaPdf(payload);
    } else if (action === 'antEnviarCarta') {
      res = enviarCartaAntropometrica(payload);
    } else if (action === 'cptGuardar') {
      res = guardarPesoTalla(payload);
    } else if (action === 'cptEditar') {
      res = editarPesoTallaPorCodigo(payload);
    } else if (action === 'cptEliminar') {
      res = eliminarPesoTallaPorCodigo(payload.codEvaluacion || '');
    } else if (action === 'cptEnviarPesos') {
      res = enviarInformePesoTalla(payload);
    } else if (action === 'sltGuardar') {
      res = guardarSaltos(payload);
    } else if (action === 'sltEditar') {
      res = editarSaltosPorCodigo(payload);
    } else if (action === 'sltEliminar') {
      res = eliminarSaltosPorCodigo(payload.codEvaluacion || '');
    } else if (action === 'sltGenerarPdf') {
      res = generarInformeSaltosPdf(payload);
    } else if (action === 'sltEnviarSaltos') {
      res = enviarInformeSaltos(payload);
    } else if (action === 'rm1Guardar') {
      res = guardarFuerzaRM1(payload);
    } else if (action === 'rm1Editar') {
      res = editarFuerzaRM1PorCodigo(payload);
    } else if (action === 'rm1Eliminar') {
      res = eliminarFuerzaRM1PorCodigo(payload.codEvaluacion || '');
    } else if (action === 'rm1GenerarPdf') {
      res = generarInformeRM1Pdf(payload);
    } else if (action === 'rm1EnviarRM1') {
      res = enviarInformeRM1(payload);
    } else if (action === 'agiGuardar') {
      res = guardarAgilidad(payload);
    } else if (action === 'agiEditar') {
      res = editarAgilidadPorCodigo(payload);
    } else if (action === 'agiEliminar') {
      res = eliminarAgilidadPorCodigo(payload.codEvaluacion || '');
    } else if (action === 'agiGenerarPdf') {
      res = generarInformeAgilidadPdf(payload);
    } else if (action === 'agiEnviarAgilidad') {
      res = enviarInformeAgilidad(payload);
    } else if (action === 'yytGuardar') {
      res = guardarYoyoTest(payload);
    } else if (action === 'yytEditar') {
      res = editarYoyoTestPorCodigo(payload);
    } else if (action === 'yytEliminar') {
      res = eliminarYoyoTestPorCodigo(payload.codEvaluacion || '');
    } else if (action === 'yytGenerarPdf') {
      res = generarInformeYoyoPdf(payload);
    } else if (action === 'yytEnviarYoyo') {
      res = enviarInformeYoyo(payload);
    } else if (action === 'velGuardar') {
      res = guardarVelocidad30(payload);
    } else if (action === 'velEditar') {
      res = editarVelocidad30PorCodigo(payload);
    } else if (action === 'velEliminar') {
      res = eliminarVelocidad30PorCodigo(payload.codEvaluacion || '');
    } else if (action === 'velGenerarPdf') {
      res = generarInformeVelocidad30Pdf(payload);
    } else if (action === 'velEnviarVelocidad') {
      res = enviarInformeVelocidad30(payload);
    } else if (action === 'rvlGuardar') {
      res = guardarResVelocidad(payload);
    } else if (action === 'rvlEditar') {
      res = editarResVelocidadPorCodigo(payload);
    } else if (action === 'rvlEliminar') {
      res = eliminarResVelocidadPorCodigo(payload.codEvaluacion || '');
    } else if (action === 'rvlGenerarPdf') {
      res = generarInformeResVelocidadPdf(payload);
    } else if (action === 'rvlEnviarResVelocidad') {
      res = enviarInformeResVelocidad(payload);
    } else if (action === 'fleGuardar') {
      res = guardarFlexibilidad(payload);
    } else if (action === 'fleEditar') {
      res = editarFlexibilidadPorCodigo(payload);
    } else if (action === 'fleEliminar') {
      res = eliminarFlexibilidadPorCodigo(payload.codEvaluacion || '', payload.rowNumber || 0);
    } else if (action === 'fleGenerarPdf') {
      res = generarInformeFlexibilidadPdf(payload);
    } else if (action === 'fleEnviarFlexibilidad') {
      res = enviarInformeFlexibilidad(payload);
    } else if (action === 'cfgVerificarPropietario') {
      res = verificarPropietarioConfiguracion(payload);
    } else if (action === 'cfgGuardarClub') {
      res = guardarConfiguracionClub(payload);
    } else if (action === 'cfgGuardarTabla') {
      res = guardarTablaConfiguracion(payload);
    } else if (action === 'cfgActualizarSeguridad') {
      res = actualizarSeguridadPropietario(payload);
    } else if (action === 'carnetResolverFoto') {
      res = resolverFotoCarnet(payload);
    } else if (action === 'carnetGenerarPdf') {
      res = generarCarnetPdf(payload);
    } else if (action === 'carnetEnviar') {
      res = enviarCarnetMetodologia(payload);
    } else if (action === 'actGenerarLink') {
      res = generarLinkActualizacion(payload);
    } else if (action === 'actValidarAcceso') {
      res = validarAccesoActualizacion(payload);
    } else if (action === 'actGuardarDatos') {
      res = guardarDatosActualizacion(payload);
    } else if (action === 'actEnviarEnlace') {
      res = enviarEnlaceActualizacion(payload);
    } else if (action === 'calGuardarConfig') {
      res = calGuardarConfig(payload);
    } else if (action === 'calGetEventos') {
      res = calGetEventos(payload);
    } else {
      res = { ok: false, message: 'Acción POST no soportada: ' + action };
    }

    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, message: err.message || String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Permite incluir archivos parciales HTML (Styles, DeportistasScript, etc.) con <?!= include('...'); ?>
 * @param {string} filename
 * @return {string}
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
