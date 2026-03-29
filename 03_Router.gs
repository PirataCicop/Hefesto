/**
 * ═══════════════════════════════════════════════════════════════
 * MOTOR DE PLANTILLAS — Proyecto Hefesto
 * Archivo: 03_Router.gs
 * Propósito: doGet, include, routing
 * ═══════════════════════════════════════════════════════════════
 */

function doGet(e) {
  const template = HtmlService.createTemplateFromFile('Index');
  return template.evaluate()
    .setTitle('Hefesto — Motor de Plantillas')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}