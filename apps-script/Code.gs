// Guarda las confirmaciones en esta hoja de Google y las entrega solo con tu clave.
var CLAVE = 'CAMBIA_ESTA_CLAVE'; // <- escribe aquí tu clave privada

function hoja_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('Confirmaciones') || ss.insertSheet('Confirmaciones');
  if (sh.getLastRow() === 0) sh.appendRow(['id', 'fecha', 'nombre', 'asiste', 'adultos', 'ninos']);
  return sh;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var d = JSON.parse(e.postData.contents);
    if (d.action === 'delete') {
      if (d.key !== CLAVE) return json_({ ok: false, error: 'clave' });
      var h = hoja_();
      var total = h.getLastRow() - 1;
      var col = total > 0 ? h.getRange(2, 1, total, 1).getValues() : [];
      for (var k = 0; k < col.length; k++) {
        if (col[k][0] === String(d.id)) { h.deleteRow(k + 2); break; }
      }
      return json_({ ok: true });
    }
    var id = String(d.id || '').slice(0, 40);
    var nombre = String(d.name || '').trim().slice(0, 400);
    if (!id || !nombre) return json_({ ok: false, error: 'datos' });
    var asiste = d.attending === true;
    var adultos = asiste ? Math.max(1, Math.min(8, parseInt(d.adults, 10) || 1)) : 0;
    var ninos = asiste ? Math.max(0, Math.min(8, parseInt(d.kids, 10) || 0)) : 0;
    var sh = hoja_();
    var ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
    var fila = -1;
    for (var i = 0; i < ids.length; i++) { if (ids[i][0] === id) { fila = i + 2; break; } }
    var valores = [id, new Date(), nombre, asiste ? 'SI' : 'NO', adultos, ninos];
    if (fila > 0) sh.getRange(fila, 1, 1, 6).setValues([valores]); else sh.appendRow(valores);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: 'error' });
  } finally {
    lock.releaseLock();
  }
}
function doGet(e) {
  if (!e.parameter || e.parameter.key !== CLAVE) return json_({ ok: false });
  var sh = hoja_();
  var n = sh.getLastRow() - 1;
  var datos = n > 0 ? sh.getRange(2, 1, n, 6).getValues() : [];
  var rows = datos.map(function (r) {
    return { id: r[0], name: r[2], attending: r[3] === 'SI', adults: r[4], kids: r[5] };
  }).reverse();
  return json_({ ok: true, rows: rows });
}
