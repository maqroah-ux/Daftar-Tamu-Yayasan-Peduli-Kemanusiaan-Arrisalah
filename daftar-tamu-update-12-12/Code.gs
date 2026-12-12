/**
 * Daftar Tamu: backend Google Apps Script untuk Google Spreadsheet.
 * Password admin disimpan di Script Properties dengan nama SANDI_ADMIN.
 *
 * Setiap tamu disimpan di dua sheet dengan id yang sama:
 *  - "Tamu(bahasa indo)"  berisi nama, instansi, dan tujuan dalam bahasa Indonesia
 *  - "Tamu(bahasa arab)"  berisi nama, instansi, dan tujuan dalam bahasa Arab
 * Kolom hp, email, tanggal, dan dokumentasi sama di kedua sheet.
 */
const SHEET_INDO = 'Tamu(bahasa indo)';
const SHEET_ARAB = 'Tamu(bahasa arab)';
const KOLOM = ['id', 'nama', 'instansi', 'hp', 'email', 'tujuan', 'tanggal', 'dokumentasi', 'dicatat'];
const FIELD_DATA = ['nama', 'nama_ar', 'instansi', 'instansi_ar', 'hp', 'email', 'tujuan', 'tujuan_ar', 'tanggal', 'dokumentasi'];

function dapatkanSheet(nama) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nama);
  // Sheet lama bernama "Tamu" diganti namanya menjadi sheet bahasa Indonesia
  if (!sh && nama === SHEET_INDO) {
    const lama = ss.getSheetByName('Tamu');
    if (lama) { lama.setName(SHEET_INDO); sh = lama; }
  }
  if (!sh) {
    sh = ss.insertSheet(nama);
    sh.appendRow(KOLOM);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, KOLOM.length).setFontWeight('bold');
    sh.getRange('D:D').setNumberFormat('@'); // nomor HP sebagai teks
    sh.getRange('G:G').setNumberFormat('@'); // tanggal sebagai teks YYYY-MM-DD
  }
  return sh;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function sandiBenar(sandi) {
  return sandi === PropertiesService.getScriptProperties().getProperty('SANDI_ADMIN');
}

function bersihkan(data) {
  const d = {};
  FIELD_DATA.forEach(k => d[k] = String((data || {})[k] ?? '').trim());
  return d;
}

function cariBaris(sh, id) {
  const jumlah = sh.getLastRow() - 1;
  if (jumlah < 1) return 0;
  const ids = sh.getRange(2, 1, jumlah, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return 0;
}

function bacaSheet(nama) {
  const sh = dapatkanSheet(nama);
  const data = sh.getDataRange().getValues();
  return data.slice(1).filter(r => r[0]).map(r => {
    const o = {};
    KOLOM.forEach((k, i) => o[k] = r[i] instanceof Date
      ? Utilities.formatDate(r[i], 'Asia/Jakarta', 'yyyy-MM-dd')
      : String(r[i] ?? ''));
    return o;
  });
}

// Membaca semua data (publik, tanpa password)
// Setiap baris memuat versi Indonesia dan versi Arab (nama_ar, instansi_ar, tujuan_ar)
function doGet() {
  const indo = bacaSheet(SHEET_INDO);
  const arab = {};
  bacaSheet(SHEET_ARAB).forEach(r => arab[r.id] = r);
  const rows = indo.map(r => {
    const a = arab[r.id] || {};
    return {
      ...r,
      nama_ar: a.nama || r.nama,
      instansi_ar: a.instansi || r.instansi,
      tujuan_ar: a.tujuan || r.tujuan
    };
  });
  return json({ ok: true, rows: rows });
}

// Menulis data (wajib password admin)
function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return json({ ok: false, error: 'DATA_TIDAK_VALID' });
  }
  if (!sandiBenar(body.sandi)) return json({ ok: false, error: 'SANDI_SALAH' });
  if (body.aksi === 'cek') return json({ ok: true });

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const shI = dapatkanSheet(SHEET_INDO);
    const shA = dapatkanSheet(SHEET_ARAB);

    if (body.aksi === 'tambah') {
      const d = bersihkan(body.data);
      if (!d.nama) return json({ ok: false, error: 'NAMA_KOSONG' });
      const id = Utilities.getUuid();
      const waktu = new Date().toISOString();
      shI.appendRow([id, d.nama, d.instansi, d.hp, d.email, d.tujuan, d.tanggal, d.dokumentasi, waktu]);
      shA.appendRow([id, d.nama_ar || d.nama, d.instansi_ar || d.instansi, d.hp, d.email,
                     d.tujuan_ar || d.tujuan, d.tanggal, d.dokumentasi, waktu]);
      return json({ ok: true });
    }

    const bI = cariBaris(shI, body.id);
    if (!bI) return json({ ok: false, error: 'TIDAK_DITEMUKAN' });
    const bA = cariBaris(shA, body.id);

    if (body.aksi === 'ubah') {
      const d = bersihkan(body.data);
      if (!d.nama) return json({ ok: false, error: 'NAMA_KOSONG' });
      shI.getRange(bI, 2, 1, 7).setValues([[d.nama, d.instansi, d.hp, d.email,
                                            d.tujuan, d.tanggal, d.dokumentasi]]);
      const namaArab = d.nama_ar || d.nama;
      const instansiArab = d.instansi_ar || d.instansi;
      const tujuanArab = d.tujuan_ar || d.tujuan;
      if (bA) {
        shA.getRange(bA, 2, 1, 7).setValues([[namaArab, instansiArab, d.hp, d.email,
                                              tujuanArab, d.tanggal, d.dokumentasi]]);
      } else {
        shA.appendRow([body.id, namaArab, instansiArab, d.hp, d.email,
                       tujuanArab, d.tanggal, d.dokumentasi, new Date().toISOString()]);
      }
      return json({ ok: true });
    }

    if (body.aksi === 'hapus') {
      shI.deleteRow(bI);
      if (bA) shA.deleteRow(bA);
      return json({ ok: true });
    }

    return json({ ok: false, error: 'AKSI_TIDAK_DIKENAL' });
  } finally {
    lock.releaseLock();
  }
}
