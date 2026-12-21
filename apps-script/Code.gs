/**
 * Penerima input dari dashboard PLN EPI Investasi.
 * Deploy: Extensions > Apps Script di spreadsheet hasil input mitra,
 * lalu Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * SHEET_ID: ID spreadsheet mode edit (bukan ID yang dipublish).
 * ATTACH_FOLDER_ID: folder Drive untuk lampiran dari mitra.
 * OUTPUT_FOLDER_ID: folder Drive untuk berkas PDF hasil isian (kosong = pakai ATTACH_FOLDER_ID).
 * Setelah ubah kode atau menambah izin, deploy ulang (Deploy > Manage deployments > Edit > New version).
 */
const SHEET_ID = "1p7G9c5Pji2eMhx4EppuVhVUtH_21wi8LVKTOuvjnVvY";
const ATTACH_FOLDER_ID = "1tBss1Fkyfk4Zd3PHB27pvQQBcAHWDL9B";
const OUTPUT_FOLDER_ID = "1tBss1Fkyfk4Zd3PHB27pvQQBcAHWDL9B";
const MAX_FIELD = 500;
const MAX_BYTES = 4 * 1024 * 1024;
const ALLOWED_MIME = ["application/pdf", "image/jpeg", "image/png"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const isInv = body.sheet === "invoice";
    const sh = isInv ? ss.getSheets()[0] : (ss.getSheetByName("REALISASI") || ss.insertSheet("REALISASI"));
    const stamp = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
    const row = Object.assign({}, body.row || {});
    if (body.file && body.file.data) row.lampiran = saveAttachment(body.file, row);
    row.berkas = makeBerkas(isInv ? "Invoice" : "Realisasi harian", row, stamp);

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
      ? (body.at || stamp)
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

// Berkas PDF berisi isian satu baris. Dibuat dari Google Doc sementara yang lalu dihapus.
function makeBerkas(judul, row, stamp) {
  const folderId = OUTPUT_FOLDER_ID || ATTACH_FOLDER_ID;
  if (!folderId) return "";
  try {
    const name = ("Berkas " + judul + " " + (row.mitra || "") + " " + stamp).replace(/[^\w .\-]+/g, "_");
    const doc = DocumentApp.create(name);
    const b = doc.getBody();
    b.appendParagraph(judul).setHeading(DocumentApp.ParagraphHeading.HEADING1);
    b.appendParagraph("Waktu input: " + stamp);
    Object.keys(row).forEach(k => {
      if (k === "lampiran" || k === "berkas") return;
      b.appendParagraph(k + ": " + String(row[k] == null ? "" : row[k]).slice(0, MAX_FIELD));
    });
    if (row.lampiran) b.appendParagraph("Lampiran: " + row.lampiran);
    doc.saveAndClose();
    const docFile = DriveApp.getFileById(doc.getId());
    const pdf = docFile.getAs(MimeType.PDF).setName(name + ".pdf");
    const out = DriveApp.getFolderById(folderId).createFile(pdf);
    docFile.setTrashed(true);
    return out.getUrl();
  } catch (ex) {
    return "gagal membuat berkas: " + String(ex);
  }
}

function doGet() {
  return json({ ok: true, info: "POST JSON {sheet: 'realisasi'|'invoice', row: {...}, file?: {name, mime, data}}" });
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
