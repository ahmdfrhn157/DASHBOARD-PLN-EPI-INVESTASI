/**
 * Penerima input dari dashboard PLN EPI Investasi.
 * Deploy: Extensions > Apps Script di spreadsheet hasil input mitra,
 * lalu Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Isi SHEET_ID dengan ID spreadsheet mode edit (bukan ID yang dipublish).
 */
const SHEET_ID = "1p7G9c5Pji2eMhx4EppuVhVUtH_21wi8LVKTOuvjnVvY";
const MAX_FIELD = 500;

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const row = body.row || {};
    const ss = SpreadsheetApp.openById(SHEET_ID);
    // Invoice ditulis ke tab pertama (dibaca rekap dashboard); realisasi ke tab REALISASI.
    const name = body.sheet === "invoice" ? ss.getSheets()[0].getName() : "REALISASI";
    const sh = body.sheet === "invoice" ? ss.getSheets()[0] : (ss.getSheetByName(name) || ss.insertSheet(name));
    const keys = Object.keys(row).slice(0, 30);
    if (sh.getLastRow() === 0) sh.appendRow(["waktu_input"].concat(keys));
    const values = keys.map(k => String(row[k] == null ? "" : row[k]).slice(0, MAX_FIELD));
    sh.appendRow([body.at || new Date().toISOString()].concat(values));
    // Urutan kolom harus sama dengan urutan field di form dashboard (lihat header di sheet).
    return json({ ok: true, sheet: name });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function doGet() {
  return json({ ok: true, info: "POST JSON {sheet: 'realisasi'|'invoice', row: {...}}" });
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
