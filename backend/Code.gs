// Sorteo Navideño Pintuferremás · boletos gratis · backend en Hoja de Google
// Hoja "Boletos": Folio | Nombre | Telefono | Origen | Registro | Fecha
const PIN = 'CAMBIAR'; // la clave real solo vive en Apps Script   // clave de caja (cámbiala aquí)

function hoja_() {
  const ss = SpreadsheetApp.openById('17Av_krHHTkHyiBLY3Hd6zVGKJELSJyACT7v-RdosDcA');
  let sh = ss.getSheetByName('Boletos');
  if (!sh) {
    sh = ss.insertSheet('Boletos');
    sh.appendRow(['Folio', 'Nombre', 'Telefono', 'Origen', 'Registro', 'Fecha']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function filas_() {
  const v = hoja_().getDataRange().getValues();
  v.shift();
  return v.filter(r => r[0] !== '').map(r => ({
    n: Number(r[0]), nombre: String(r[1]), tel: String(r[2]).replace(/\D/g, ''),
    origen: String(r[3]), quien: String(r[4]),
    fecha: r[5] ? Utilities.formatDate(new Date(r[5]), 'America/Mexico_City', 'dd/MM HH:mm') : ''
  }));
}

function corto_(nombre) {
  const p = String(nombre).trim().split(/\s+/);
  return p[0] ? p[0] + (p[1] ? ' ' + p[1][0] + '.' : '') : '';
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// GET: público = folio + nombre corto (sin teléfonos); con PIN = todo
function doGet(e) {
  const p = e.parameter || {};
  const full = p.pin === PIN;
  const rows = filas_().map(r => full ? r : { n: r.n, nombre: corto_(r.nombre), origen: r.origen });
  return out_({ ok: true, full: full, rows: rows });
}

// POST (texto JSON): registrar o borrar
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.pin !== PIN) return out_({ ok: false, error: 'pin' });
    const sh = hoja_();
    if (d.accion === 'registrar') {
      const nombre = String(d.nombre || '').slice(0, 80).trim();
      const tel = String(d.tel || '').replace(/\D/g, '').slice(-10);
      const origen = d.origen === 'Facebook' ? 'Facebook' : 'Tienda';
      if (!nombre) return out_({ ok: false, error: 'nombre' });
      if (origen === 'Tienda' && tel.length !== 10) return out_({ ok: false, error: 'tel' });
      const v = sh.getDataRange().getValues();
      let max = 0;
      for (let i = 1; i < v.length; i++) max = Math.max(max, Number(v[i][0]) || 0);
      const n = max + 1;
      sh.appendRow([n, nombre, tel ? "'" + tel : '', origen, String(d.quien || '').slice(0, 40), new Date()]);
      return out_({ ok: true, n: n });
    }
    if (d.accion === 'borrar') {
      const v = sh.getDataRange().getValues();
      for (let i = 1; i < v.length; i++) if (Number(v[i][0]) === Number(d.n)) { sh.deleteRow(i + 1); return out_({ ok: true }); }
      return out_({ ok: false, error: 'noexiste' });
    }
    return out_({ ok: false, error: 'accion' });
  } finally {
    lock.releaseLock();
  }
}
