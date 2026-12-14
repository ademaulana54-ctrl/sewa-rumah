/**
 * Penghubung Aplikasi Pendataan Kontrakan dengan Google Sheets.
 * Tempel seluruh isi file ini di Google Apps Script (Extensions > Apps Script)
 * pada spreadsheet yang akan dipakai.
 */

// GANTI dengan kata sandi buatan Anda sendiri (huruf/angka, minimal 12 karakter).
// Kata sandi yang sama harus diisi di menu Pengaturan aplikasi.
const KUNCI = "GANTI-DENGAN-KUNCI-RAHASIA-ANDA";
const NAMA_FOLDER = "Bukti Pembayaran Kontrakan";

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.key !== KUNCI) return ContentService.createTextOutput("ditolak");
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. Simpan foto bukti pembayaran ke Google Drive
    const urls = {};
    const folder = folder_();
    (d.payments || []).forEach(function (p) {
      if (p.bukti && String(p.bukti).indexOf("data:image") === 0) {
        const nama = "bukti-" + p.id + "-" + p.bukti.length + ".jpg";
        const ada = folder.getFilesByName(nama);
        if (ada.hasNext()) {
          urls[p.id] = ada.next().getUrl();
        } else {
          const lama = folder.searchFiles('title contains "bukti-' + p.id + '-"');
          while (lama.hasNext()) lama.next().setTrashed(true);
          const blob = Utilities.newBlob(Utilities.base64Decode(p.bukti.split(",")[1]), "image/jpeg", nama);
          urls[p.id] = folder.createFile(blob).getUrl();
        }
      } else if (p.buktiUrl) {
        urls[p.id] = p.buktiUrl;
      }
    });

    // 2. Tulis sheet Pengontrak dan Pembayaran
    const pay = d.rows.payments;
    for (let i = 1; i < pay.length; i++) {
      pay[i][7] = urls[pay[i][8]] || pay[i][7] || "";
    }
    tulis_(ss, "Pengontrak", d.rows.tenants, [2, 3]);
    tulis_(ss, "Pembayaran", pay, []);

    // 3. Cadangan data (tanpa foto) agar bisa dipulihkan dari aplikasi
    const salinan = {
      settings: d.settings,
      tenants: d.tenants,
      payments: (d.payments || []).map(function (p) {
        const c = Object.assign({}, p);
        delete c.bukti;
        if (urls[p.id]) c.buktiUrl = urls[p.id];
        return c;
      })
    };
    const json = JSON.stringify(salinan);
    const potongan = [];
    for (let i = 0; i < json.length; i += 40000) potongan.push([json.substring(i, i + 40000)]);
    let cad = ss.getSheetByName("_cadangan");
    if (!cad) cad = ss.insertSheet("_cadangan");
    cad.clear();
    cad.getRange(1, 1).setValue("JANGAN DIUBAH - cadangan data aplikasi kontrakan");
    if (potongan.length) cad.getRange(2, 1, potongan.length, 1).setValues(potongan);
    PropertiesService.getScriptProperties().setProperty("updated", new Date().toISOString());

    return ContentService.createTextOutput("ok");
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.key !== KUNCI) return json_({ ok: false, error: "kunci salah" });
  if (p.action === "status") {
    return json_({ ok: true, updated: PropertiesService.getScriptProperties().getProperty("updated") });
  }
  if (p.action === "load") {
    const cad = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("_cadangan");
    if (!cad || cad.getLastRow() < 2) return json_({ ok: true, data: null });
    const isi = cad.getRange(2, 1, cad.getLastRow() - 1, 1).getValues().map(function (r) { return r[0]; }).join("");
    return json_({ ok: true, data: JSON.parse(isi) });
  }
  return json_({ ok: true, info: "Web App kontrakan aktif" });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function folder_() {
  const it = DriveApp.getFoldersByName(NAMA_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(NAMA_FOLDER);
}

function tulis_(ss, nama, rows, kolomTeks) {
  let sh = ss.getSheetByName(nama);
  if (!sh) sh = ss.insertSheet(nama);
  sh.clear();
  const jml = rows.length, kol = rows[0].length;
  kolomTeks.forEach(function (k) { sh.getRange(1, k + 1, Math.max(jml, 500), 1).setNumberFormat("@"); });
  sh.getRange(1, 1, jml, kol).setValues(rows);
  sh.getRange(1, 1, 1, kol).setFontWeight("bold").setBackground("#e6f4f1");
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, kol);
}
