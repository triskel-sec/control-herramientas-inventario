/**
 * CONTROL DE HERRAMIENTAS E INVENTARIO — API Google Apps Script + Google Sheets
 * Desarrollado por Triskel
 */
const SHEET_MOV = 'Movimientos_Almacen';
const HEADERS_MOV = ['ID', 'Fecha_Hora', 'Accion', 'Codigo', 'Articulo', 'Cantidad', 'Responsable', 'Area', 'Estatus'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const sheet = getSheet_();
    const d = body.payload || {};
    sheet.appendRow([
      d.id || ('ALM-' + Date.now()),
      new Date().toISOString(),
      body.action || 'MOV',
      d.codigo || '',
      d.articulo || '',
      d.cantidad || 1,
      d.responsable || '',
      d.area || '',
      d.estatus || 'ACTIVO'
    ]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET_MOV);
  if (!s) {
    s = ss.insertSheet(SHEET_MOV);
    s.getRange(1, 1, 1, HEADERS_MOV.length).setValues([HEADERS_MOV])
      .setBackground('#1E293B').setFontColor('#FFFFFF').setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}
