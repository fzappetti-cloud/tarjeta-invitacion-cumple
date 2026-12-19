/* ============================================================
   BASE DE DATOS DEL CUMPLE (Google Sheets + Apps Script)
   1) Cambiá PANEL_KEY por una clave tuya (solo la conocés vos).
   2) Implementar > Nueva implementación > Aplicación web
      Ejecutar como: Yo   |   Quién tiene acceso: Cualquier persona
   ============================================================ */
const PANEL_KEY = 'CAMBIAR-ESTA-CLAVE';
const HOJA = 'Respuestas';
const ESTADOS = ['solo', 'acomp', 'no'];

function hoja_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(HOJA);
  if (!s) {
    s = ss.insertSheet(HOJA);
    s.appendRow(['Fecha', 'ID', 'Nombre', 'Estado', 'Adultos acompañantes', 'Niños', 'Edades', 'Comentario', 'Total personas']);
    s.setFrozenRows(1);
  }
  return s;
}
const txt_ = (v, n) => {
  let t = String(v == null ? '' : v).replace(/[\r\n]+/g, ' ').trim().slice(0, n);
  return /^[=+\-@]/.test(t) ? "'" + t : t;   // evita fórmulas inyectadas
};
const num_ = v => Math.max(0, Math.min(20, parseInt(v, 10) || 0));
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action !== 'add') return json_({ ok: false });
    const status = ESTADOS.indexOf(d.status) >= 0 ? d.status : 'no';
    const id = txt_(d.id, 30), name = txt_(d.name, 60);
    if (!id || !name) return json_({ ok: false });
    const s = hoja_();
    const ids = s.getLastRow() > 1 ? s.getRange(2, 2, s.getLastRow() - 1, 1).getValues().flat() : [];
    if (ids.indexOf(id) >= 0) return json_({ ok: true, dup: true });
    const adults = status === 'acomp' ? num_(d.adults) : 0;
    const kids = status === 'acomp' ? num_(d.kids) : 0;
    const total = status === 'no' ? 0 : 1 + adults + kids;
    s.appendRow([new Date(), id, name, status, adults, kids, txt_(d.ages, 40), txt_(d.note, 200), total]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== PANEL_KEY) return json_({ ok: false });
  const s = hoja_();
  if (p.action === 'delete') {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const n = s.getLastRow() - 1;
      if (n > 0) {
        const ids = s.getRange(2, 2, n, 1).getValues().flat();
        const i = ids.indexOf(String(p.id));
        if (i >= 0) s.deleteRow(i + 2);
      }
    } finally { lock.releaseLock(); }
    return json_({ ok: true });
  }
  const n = s.getLastRow() - 1;
  const rows = n > 0 ? s.getRange(2, 1, n, 9).getValues().map(r => ({
    ts: r[0] instanceof Date ? r[0].getTime() : 0, id: String(r[1]), name: String(r[2]),
    status: String(r[3]), adults: +r[4] || 0, kids: +r[5] || 0, ages: String(r[6]), note: String(r[7])
  })) : [];
  return json_({ ok: true, rows: rows });
}
