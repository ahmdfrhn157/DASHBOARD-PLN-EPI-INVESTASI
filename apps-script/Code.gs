/**
 * Penerima input dari dashboard PLN EPI Investasi.
 * Deploy: Extensions > Apps Script di spreadsheet hasil input mitra,
 * lalu Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Isi SHEET_ID dengan ID spreadsheet mode edit (bukan ID yang dipublish).
 * Isi ATTACH_FOLDER_ID dengan ID folder Google Drive untuk menyimpan lampiran.
 */
const SHEET_ID = "1p7G9c5Pji2eMhx4EppuVhVUtH_21wi8LVKTOuvjnVvY";
const ATTACH_FOLDER_ID = "";
const MAX_FIELD = 500;
const MAX_BYTES = 4 * 1024 * 1024;
const ALLOWED_MIME = ["application/pdf", "image/jpeg", "image/png"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const ss = SpreadsheetApp.openById(SHEET_ID);
    // Invoice ke tab pertama (dibaca rekap dashboard); realisasi ke tab REALISASI.
    const isInv = body.sheet === "invoice";
    const sh = isInv ? ss.getSheets()[0] : (ss.getSheetByName("REALISASI") || ss.insertSheet("REALISASI"));
    const row = Object.assign({}, body.row || {});
    if (body.file && body.file.data) row.lampiran = saveAttachment(body.file, row);

    // Tulis berdasarkan NAMA header, bukan urutan key. Kolom baru ditambahkan di kanan.
    let header = sh.getLastRow() > 0
      ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim())
      : [];
    if (!header.length) header = ["waktu_input"];
    Object.keys(row).slice(0, 30).forEach(k => { if (header.indexOf(k) < 0) header.push(k); });
    if (sh.getLastRow() === 0 || header.length !== sh.getLastColumn()) {
      sh.getRange(1, 1, 1, header.length).setValues([header]);
    }
    const line = header.map(h => h === "waktu_input"
      ? (body.at || new Date().toISOString())
      : String(row[h] == null ? "" : row[h]).slice(0, MAX_FIELD));
    sh.appendRow(line);
    return json({ ok: true, sheet: sh.getName() });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (ex) {}
  }
}

function saveAttachment(file, row) {
  if (!ATTACH_FOLDER_ID) throw new Error("ATTACH_FOLDER_ID belum diisi");
  if (ALLOWED_MIME.indexOf(file.mime) < 0) throw new Error("tipe file tidak diizinkan");
  const bytes = Utilities.base64Decode(file.data);
  if (bytes.length > MAX_BYTES) throw new Error("file terlalu besar");
  const stamp = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyyMMdd-HHmmss");
  const base = [row.mitra || "mitra", row.no_invoice || row.pltu || "", stamp, file.name || "lampiran"]
    .join("_").replace(/[^\w.\-]+/g, "_");
  const blob = Utilities.newBlob(bytes, file.mime, base);
  return DriveApp.getFolderById(ATTACH_FOLDER_ID).createFile(blob).getUrl();
}

function doGet() {
  return json({ ok: true, info: "POST JSON {sheet: 'realisasi'|'invoice', row: {...}, file?: {name, mime, data}}" });
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
