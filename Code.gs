// Google Apps Script — Comida de equipo Veteranos Picanya
// Debe crearse desde una hoja de cálculo: Extensiones > Apps Script

const HOJA = 'Respuestas';

function getHoja_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HOJA);
  if (!sh) {
    sh = ss.insertSheet(HOJA);
    sh.appendRow(['Jugador', 'Respuesta', 'Fecha']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function leer_() {
  const filas = getHoja_().getDataRange().getValues().slice(1);
  const data = {};
  filas.forEach(f => { if (f[0] && f[1]) data[f[0]] = f[1]; });
  return data;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, data: leer_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const p = JSON.parse(e.postData.contents);
    const jugador = String(p.jugador || '').trim();
    const resp = String(p.respuesta || '');
    if (!jugador || jugador.length > 80 || ['si', 'no', ''].indexOf(resp) === -1) {
      return json_({ ok: false, error: 'datos no válidos' });
    }
    const sh = getHoja_();
    const nombres = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0]);
    const idx = nombres.indexOf(jugador);
    if (idx > 0) {
      sh.getRange(idx + 1, 2, 1, 2).setValues([[resp, new Date()]]);
    } else if (resp) {
      sh.appendRow([jugador, resp, new Date()]);
    }
    return json_({ ok: true, data: leer_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
