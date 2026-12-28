/**
 * ============================================================================
 * SOCCERTRAINING PWA — PUNTO DE ENTRADA GOOGLE APPS SCRIPT (Codigo.gs)
 * Compatible con SPORTACADEMY V4.1
 * ============================================================================
 */

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('SoccerTraining — PWA Gestión Deportiva')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Permite incluir archivos parciales HTML (Styles, scripts, etc.) con <?!= include('Styles'); ?>
 * @param {string} filename Nombre exacto del archivo HTML en Apps Script
 * @return {string}
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
