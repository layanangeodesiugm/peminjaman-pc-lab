/**
 * API Log Penggunaan PC High-Spec Laboratorium DTGD UGM
 * Basis data: spreadsheet "Database rekap peminjaman Komputer", sheet "LogPenggunaan".
 * Frontend: https://layanangeodesiugm.github.io/peminjaman-pc-lab/
 *
 * Deploy: Deploy > New deployment > Web app
 *   Execute as: Me (layanangeodesiugm@gmail.com)
 *   Who has access: Anyone
 */

const SPREADSHEET_ID = '1zRX06C_06nnaOJsSn4-KwWlrEt_iYJNPNRc-5QOLodU';
const SHEET_NAME = 'LogPenggunaan';
const UPLOAD_FOLDER_NAME = 'Approval Log Penggunaan PC Lab';
const MAX_FILE_BYTES = 10 * 1024 * 1024;
const TZ = 'Asia/Jakarta';

// Daftar laboratorium & PC (sama dengan sistem lama).
const LABS = [
  { name: 'Lab Hidrografi', pcs: [
    { id: 'PC-HIDRO-01', spec: 'Intel Core Ultra 7 265F, NVIDIA Geforce RTX 5070, RAM 64 GB' },
    { id: 'PC-HIDRO-02', spec: 'Intel Core i7 13700F, NVIDIA Geforce RTX 4060 Ti, RAM 64 GB' },
    { id: 'PC-HIDRO-03', spec: 'Intel Core i9 10900, NVIDIA Geforce GTX 1650, RAM 64 GB' }
  ]},
  { name: 'Lab. Geoinformatika dan Infrastruktur Informasi Geospasial', pcs: [
    { id: 'PC-GIIG-01', spec: 'Intel Core Ultra 7 265F, NVIDIA Geforce RTX 5070, RAM 64 GB' },
    { id: 'PC-GIIG-02', spec: 'Intel Core i7 13700F, NVIDIA Geforce RTX 4060 Ti, RAM 128 GB' },
    { id: 'PC-GIIG-03', spec: 'Intel Core i7 13700F, NVIDIA Geforce RTX 4060 Ti, RAM 64 GB' },
    { id: 'PC-GIIG-04', spec: 'Intel Core Ultra 7 265K, NVIDIA Geforce RTX 5080, RAM 128 GB' },
    { id: 'PC-GIIG-05', spec: 'Intel Core Ultra 7 265K, NVIDIA Geforce RTX 5080, RAM 128 GB' },
    { id: 'PC-GIIG-06', spec: 'Mac Apple M4 512GB, RAM 16 GB, HDD 2TB' }
  ]},
  { name: 'Lab. Geodesi Geometri dan Geodesi Fisis', pcs: [
    { id: 'PC-GGGF-01', spec: 'Intel Core Ultra 7 265F, NVIDIA Geforce RTX 5070, RAM 64 GB' },
    { id: 'PC-GGGF-02', spec: 'Intel Core i7 13700F, NVIDIA Geforce RTX 4060 Ti, RAM 64 GB' },
    { id: 'PC-GGGF-03', spec: 'Intel Core i7 13700F, NVIDIA Geforce RTX 4060 Ti, RAM 64 GB' },
    { id: 'PC-GGGF-04', spec: 'Intel Core i7 12700F, NVIDIA Geforce GTX 750 Ti, RAM 64 GB' }
  ]},
  { name: 'Lab. Survei dan Pemetaan', pcs: [
    { id: 'PC-SP-01', spec: 'Intel Core Ultra 7 265F, NVIDIA Geforce RTX 5070, RAM 64 GB' },
    { id: 'PC-SP-02', spec: 'Intel Core i7 13700F, NVIDIA Geforce RTX 4060 Ti, RAM 64 GB' },
    { id: 'PC-SP-03', spec: 'Intel Core i7 13700F, NVIDIA Geforce RTX 4060 Ti, RAM 64 GB' }
  ]},
  { name: 'Lab. Fotogrametri dan Penginderaan Jauh', pcs: [
    { id: 'PC-FOTOPJ-01', spec: 'Intel Core Ultra 7 265F, NVIDIA Geforce RTX 5070, RAM 64 GB' },
    { id: 'PC-FOTOPJ-02', spec: 'Intel Core i7 13700F, NVIDIA Geforce RTX 4060 Ti, RAM 64 GB' },
    { id: 'PC-FOTOPJ-03', spec: 'Intel Core i7 13700F, NVIDIA Geforce RTX 4060 Ti, RAM 64 GB' }
  ]}
];

/* ---------------- Router ---------------- */

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    switch (p.action) {
      case 'config':       return json_({ ok: true, labs: LABS });
      case 'availability': return json_({ ok: true, date: p.date, status: getAvailability_(p.date) });
      case 'rekap':        return json_({ ok: true, rows: getRekap_(p.id) });
      default:             return json_({ ok: true, service: 'Log PC Lab DTGD API' });
    }
  } catch (err) {
    return json_({ ok: false, message: String(err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (Object.prototype.hasOwnProperty.call(ADMIN_ACTIONS, body.action)) {
      wajibAdmin_(body.token);
      if (body.action !== 'adminList') lock.waitLock(20000);
      return json_(ADMIN_ACTIONS[body.action](body.data || {}));
    }
    if (body.action !== 'submit') throw new Error('Aksi tidak dikenal.');
    lock.waitLock(20000);
    return json_(submitLog_(body.data || {}));
  } catch (err) {
    return json_({ ok: false, message: String(err.message || err), code: err.kode || '' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ---------------- Logic ---------------- */

function sheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
}

// Kolom: Timestamp | Email / NIM | Tanggal Mulai | Nama | Nomor PC | Laboratorium | Tanggal Selesai | File Approval
function readLogs_() {
  const values = sheet_().getDataRange().getValues();
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0] || String(r[0]).trim() === 'Timestamp') continue;
    out.push({
      timestamp: fmtDateTime_(r[0]),
      email: String(r[1]).trim(),
      mulai: fmtDate_(r[2]),
      nama: String(r[3]).trim(),
      pc: String(r[4]).trim(),
      lab: String(r[5]).trim(),
      selesai: fmtDate_(r[6]) || fmtDate_(r[2]),
      file: String(r[7] || '').trim()
    });
  }
  return out;
}

function getAvailability_(dateStr) {
  const d = dateStr || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const status = {};
  readLogs_().forEach(function (log) {
    if (log.mulai && log.mulai <= d && d <= log.selesai) {
      status[log.pc] = { nama: log.nama, mulai: log.mulai, selesai: log.selesai };
    }
  });
  return status;
}

function getRekap_(id) {
  const q = String(id || '').trim().toLowerCase();
  if (q.length < 3) throw new Error('Masukkan Email / NIM yang valid.');
  return readLogs_()
    .filter(function (l) { return l.email.toLowerCase() === q; })
    .reverse();
}

function submitLog_(d) {
  const email = String(d.email || '').trim();
  const nama = String(d.nama || '').trim();
  const lab = String(d.lab || '').trim();
  const pc = String(d.pc || '').trim();
  const mulai = String(d.mulai || '').trim();
  const selesai = String(d.selesai || '').trim();

  if (!email || !nama || !lab || !pc || !mulai || !selesai) throw new Error('Semua kolom wajib diisi.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(mulai) || !/^\d{4}-\d{2}-\d{2}$/.test(selesai)) throw new Error('Format tanggal tidak valid.');
  if (selesai < mulai) throw new Error('Tanggal selesai tidak boleh sebelum tanggal mulai.');

  const labObj = LABS.filter(function (l) { return l.name === lab; })[0];
  if (!labObj || !labObj.pcs.some(function (p) { return p.id === pc; })) throw new Error('Laboratorium / nomor PC tidak valid.');

  // Cek bentrok jadwal pada PC yang sama.
  const clash = readLogs_().filter(function (l) {
    return l.pc === pc && l.mulai <= selesai && mulai <= l.selesai;
  })[0];
  if (clash) {
    throw new Error(pc + ' sudah dipakai oleh ' + clash.nama + ' (' + clash.mulai + ' s.d. ' + clash.selesai + '). Silakan pilih PC atau tanggal lain.');
  }

  // Simpan file approval (PDF) ke Google Drive.
  let fileUrl = '';
  if (d.file && d.file.base64) {
    if (!/pdf$/i.test(d.file.type || '') && !/\.pdf$/i.test(d.file.name || '')) throw new Error('File approval harus berformat PDF.');
    const bytes = Utilities.base64Decode(d.file.base64);
    if (bytes.length > MAX_FILE_BYTES) throw new Error('Ukuran file maksimal 10 MB.');
    const safeName = (pc + '_' + mulai + '_' + nama).replace(/[^\w\-. ]+/g, '_') + '.pdf';
    const blob = Utilities.newBlob(bytes, 'application/pdf', safeName);
    fileUrl = uploadFolder_().createFile(blob).getUrl();
  } else {
    throw new Error('File approval peminjaman (PDF) wajib diunggah.');
  }

  sheet_().appendRow([new Date(), email, mulai, nama, pc, lab, selesai, fileUrl]);
  return { ok: true, message: 'Log penggunaan ' + pc + ' berhasil disimpan.' };
}

function uploadFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('UPLOAD_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) {}
  }
  const folder = DriveApp.createFolder(UPLOAD_FOLDER_NAME);
  props.setProperty('UPLOAD_FOLDER_ID', folder.getId());
  return folder;
}

/* ---------------- Helpers ---------------- */

function fmtDate_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const s = String(v).trim();
  const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  const dt = new Date(s);
  return isNaN(dt) ? s : Utilities.formatDate(dt, TZ, 'yyyy-MM-dd');
}

function fmtDateTime_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm');
  return String(v);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Jalankan sekali dari editor untuk memberi izin akses Spreadsheet & Drive.
function setup() {
  Logger.log('Baris data: ' + readLogs_().length);
  Logger.log('Folder upload: ' + uploadFolder_().getUrl());
  Logger.log('Server login: ' + UrlFetchApp.fetch(LOGIN_URL).getContentText());
}

/* ---------------- Admin ---------------- */

// Login dan daftar admin memakai server Dashboard Peminjaman (ADMIN_EMAILS di proyek "Kirim Pesan").
const LOGIN_URL = 'https://script.google.com/macros/s/AKfycbz4qwtpcKktiiCMB80yqnFrCMUS3luu2zx1TR0NQiB62OrGSeQbO3zzLeWaJgepmutW-g/exec';
const ADMIN_ACTIONS = { adminList: adminList_, adminSave: adminSave_, adminDelete: adminDelete_ };

function wajibAdmin_(token) {
  const gagal = function () {
    const err = new Error('Sesi berakhir. Silakan masuk kembali.');
    err.kode = 'AUTH';
    return err;
  };
  if (typeof token !== 'string' || !token || token.length > 200) throw gagal();
  const cache = CacheService.getScriptCache();
  const kunci = 'adm_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token));
  const tersimpan = cache.get(kunci);
  if (tersimpan) return tersimpan;

  let j = null;
  try {
    j = JSON.parse(UrlFetchApp.fetch(LOGIN_URL, {
      method: 'post', contentType: 'text/plain', muteHttpExceptions: true,
      payload: JSON.stringify({ action: 'cekSesi', token: token })
    }).getContentText());
  } catch (e) {
    console.error('Server login: ' + e.message);
    throw new Error('Server login tidak merespons. Coba kembali.');
  }
  if (j.code === 'AUTH') throw gagal();
  if (j.status !== 'success' || !j.data || !j.data.email) throw new Error('Server login tidak merespons. Coba kembali.');
  cache.put(kunci, j.data.email, 300);
  return j.data.email;
}

function kunciBaris_(r) {
  const waktu = Object.prototype.toString.call(r[0]) === '[object Date]' ? r[0].getTime() : String(r[0]);
  return [waktu, String(r[1]).trim(), String(r[4]).trim(), fmtDate_(r[2])].join('|');
}

function adminList_() {
  const values = sheet_().getDataRange().getValues();
  const rows = [];
  for (let i = values.length - 1; i > 0; i--) {
    const r = values[i];
    if (!r[0] || String(r[0]).trim() === 'Timestamp') continue;
    rows.push({
      row: i + 1, key: kunciBaris_(r), timestamp: fmtDateTime_(r[0]), email: String(r[1]).trim(),
      mulai: fmtDate_(r[2]), nama: String(r[3]).trim(), pc: String(r[4]).trim(), lab: String(r[5]).trim(),
      selesai: fmtDate_(r[6]) || fmtDate_(r[2]), file: String(r[7] || '').trim()
    });
  }
  return { ok: true, rows: rows, labs: LABS };
}

// Nomor baris dapat bergeser, sehingga isi baris selalu dicocokkan sebelum diubah atau dihapus.
function cariBaris_(d) {
  const values = sheet_().getDataRange().getValues();
  const n = Number(d.row);
  if (n > 1 && values[n - 1] && kunciBaris_(values[n - 1]) === d.key) return { row: n, data: values[n - 1] };
  const cocok = [];
  for (let i = 1; i < values.length; i++) if (kunciBaris_(values[i]) === d.key) cocok.push(i);
  if (cocok.length !== 1) throw new Error('Data ini sudah berubah atau dihapus. Segarkan data, lalu coba kembali.');
  return { row: cocok[0] + 1, data: values[cocok[0]] };
}

function adminSave_(d) {
  const s = function (k) { return String(d[k] || '').trim(); };
  const email = s('email'), nama = s('nama'), lab = s('lab'), pc = s('pc'), mulai = s('mulai'), selesai = s('selesai');
  if (!email || !nama || !lab || !pc || !mulai || !selesai) throw new Error('Semua kolom wajib diisi.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(mulai) || !/^\d{4}-\d{2}-\d{2}$/.test(selesai)) throw new Error('Format tanggal tidak valid.');
  if (selesai < mulai) throw new Error('Tanggal selesai tidak boleh sebelum tanggal mulai.');
  const labObj = LABS.filter(function (l) { return l.name === lab; })[0];
  if (!labObj || !labObj.pcs.some(function (p) { return p.id === pc; })) throw new Error('Laboratorium / nomor PC tidak valid.');

  const lama = d.key ? cariBaris_(d) : null;
  const clash = adminList_().rows.filter(function (l) {
    return (!lama || l.row !== lama.row) && l.pc === pc && l.mulai <= selesai && mulai <= l.selesai;
  })[0];
  if (clash) throw new Error(pc + ' sudah dipakai oleh ' + clash.nama + ' (' + clash.mulai + ' s.d. ' + clash.selesai + ').');

  let fileUrl = lama ? String(lama.data[7] || '') : '';
  if (d.file && d.file.base64) {
    const bytes = Utilities.base64Decode(d.file.base64);
    if (bytes.length > MAX_FILE_BYTES) throw new Error('Ukuran file maksimal 10 MB.');
    if (Utilities.newBlob(bytes.slice(0, 1024)).getDataAsString('ISO-8859-1').indexOf('%PDF-') < 0) throw new Error('File approval harus berformat PDF.');
    const safeName = (pc + '_' + mulai + '_' + nama).replace(/[^\w\-. ]+/g, '_') + '.pdf';
    fileUrl = uploadFolder_().createFile(Utilities.newBlob(bytes, 'application/pdf', safeName)).getUrl();
  }

  const aman = function (v) { return /^[=+\-@]/.test(v) ? "'" + v : v; };   // cegah rumus
  const isi = [aman(email), mulai, aman(nama), pc, lab, selesai, fileUrl];
  if (lama) sheet_().getRange(lama.row, 2, 1, 7).setValues([isi]);
  else sheet_().appendRow([new Date()].concat(isi));
  return { ok: true, message: 'Peminjaman ' + pc + ' atas nama ' + nama + (lama ? ' berhasil diperbarui.' : ' berhasil ditambahkan.') };
}

function adminDelete_(d) {
  const b = cariBaris_(d);
  sheet_().deleteRow(b.row);
  return { ok: true, message: 'Peminjaman ' + String(b.data[4]) + ' atas nama ' + String(b.data[3]) + ' berhasil dihapus.' };
}
