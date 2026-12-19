// Rendimiento de Combustible: respaldo en Hoja de Google + correo en cada recarga.
// Pega este código en script.google.com, implementa como "Aplicación web" (ejecutar como: yo, acceso: cualquiera).
const COLS = 5; // id, tipo, fecha, json, actualizado

function hoja_() {
  const p = PropertiesService.getScriptProperties();
  let id = p.getProperty("SHEET_ID");
  let ss;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create("Rendimiento de Combustible - Datos");
    p.setProperty("SHEET_ID", ss.getId());
    ss.getSheets()[0].setName("Datos").appendRow(["id", "tipo", "fecha", "json", "actualizado"]);
  }
  return ss.getSheetByName("Datos") || ss.getSheets()[0];
}
function todas_(sh) {
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, COLS).getValues().map(r => ({ id: String(r[0]), tipo: r[1], fecha: String(r[2]), json: r[3] }));
}
function upsert_(sh, r) {
  const n = sh.getLastRow();
  let fila = -1;
  if (n >= 2) {
    const ids = sh.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === r.id) { fila = i + 2; break; }
  }
  const vals = [r.id, r.tipo, r.data && r.data.fecha ? r.data.fecha : "", JSON.stringify(r.data), new Date()];
  if (fila > 0) sh.getRange(fila, 1, 1, COLS).setValues([vals]); else sh.appendRow(vals);
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents);
    const sh = hoja_();
    if (b.accion === "borrar") {
      const n = sh.getLastRow();
      if (n >= 2) {
        const ids = sh.getRange(2, 1, n - 1, 1).getValues();
        for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === b.id) sh.deleteRow(i + 2);
      }
    } else if (b.accion === "todo") {
      (b.records || []).forEach(r => upsert_(sh, r));
    } else if (b.accion === "guardar") {
      upsert_(sh, b);
      if (b.email && b.tipo === "recarga") correo_(sh, b);
    }
    return ContentService.createTextOutput("ok");
  } finally { lock.releaseLock(); }
}
function doGet(e) {
  const out = todas_(hoja_()).map(r => ({ id: r.id, tipo: r.tipo, data: JSON.parse(r.json) }));
  return ContentService.createTextOutput(JSON.stringify({ ok: true, records: out })).setMimeType(ContentService.MimeType.JSON);
}
function n_(x, d) { return Number(x).toLocaleString("en-US", { minimumFractionDigits: d || 0, maximumFractionDigits: d || 0 }); }
function correo_(sh, b) {
  const d = b.data;
  const rec = todas_(sh).filter(r => r.tipo === "recarga").map(r => Object.assign({ id: r.id }, JSON.parse(r.json))).sort((a, c) => a.fecha < c.fecha ? -1 : 1);
  const i = rec.findIndex(r => r.id === b.id);
  const prev = i > 0 ? rec[i - 1] : null;
  const gal = d.precio && d.monto ? d.monto / d.precio : null;
  const dkm = prev ? d.km - prev.km : null;
  const rend = gal && dkm > 0 ? dkm / gal : null;
  const f = d.fecha.split("-").reverse().join("/");
  const lines = [
    "Fecha: " + f,
    d.precio ? "Precio del galón: RD$ " + n_(d.precio, 2) : null,
    d.monto ? "Monto recargado: RD$ " + n_(d.monto, 2) : null,
    gal ? "Galones: " + n_(gal, 2) : null,
    "Odómetro: " + n_(d.mi) + " mi · " + n_(d.km) + " km",
    dkm != null ? "Km recorridos desde la recarga anterior: " + n_(dkm) : null,
    rend ? "Rendimiento: " + n_(rend, 2) + " km/gal" : null,
    rend ? "Costo por km: RD$ " + n_(d.monto / dkm, 2) : null
  ].filter(Boolean);
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: "Recarga " + f + (rend ? " · " + n_(rend, 2) + " km/gal" : ""),
    body: lines.join("\n")
  });
}
