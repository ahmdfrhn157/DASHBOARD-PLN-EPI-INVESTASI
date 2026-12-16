/**
 * Penerima input dari dashboard PLN EPI Investasi.
 * Deploy: Extensions > Apps Script di spreadsheet hasil input mitra,
 * lalu Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Isi SHEET_ID dengan ID spreadsheet mode edit (bukan ID yang dipublish).
 */
const SHEET_ID = "ISI_ID_SPREADSHEET_EDIT";
const MAX_FIELD = 500;

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const row = body.row || {};
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const name = body.sheet === "invoice" ? "INVOICE" : "REALISASI";
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    const keys = Object.keys(row).slice(0, 30);
    if (sh.getLastRow() === 0) sh.appendRow(["waktu_input"].concat(keys));
    const values = keys.map(k => String(row[k] == null ? "" : row[k]).slice(0, MAX_FIELD));
    sh.appendRow([body.at || new Date().toISOString()].concat(values));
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
