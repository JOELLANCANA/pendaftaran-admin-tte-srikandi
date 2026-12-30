// ============================================================
// Backend Pendaftaran Admin TTE & Admin Aplikasi SRIKANDI
// UIN Ar-Raniry Banda Aceh — Google Sheets + Apps Script
// Token admin di Script Properties: ADMIN_TOKEN (jangan di kode)
// ============================================================
var SHEET = 'Pendaftaran';
var SHEET_UNIT = 'Unit Kerja';
var SHEET_PENGUMUMAN = 'Pengumuman';
var HEADER_PENGUMUMAN = ['id','judul','isi','nama_file','file_id','url','download_url','ukuran','waktu'];
// Folder Drive tujuan PDF pengumuman (diberikan Joel 30 Des 2026): "Data TTe"
// Akun yang menjalankan Apps Script wajib punya akses Editor ke folder ini.
var FOLDER_PENGUMUMAN_ID = '1UvD29Yh9EpyIGkZMCbKeMxOWqoPaPwaG';
var HEADER = ['id','jenis','nama','nip','nik','pangkat_gol','jabatan','unit','hp','email','waktu'];

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (sh.getLastRow() === 0) sh.appendRow(HEADER);
  var shu = ss.getSheetByName(SHEET_UNIT) || ss.insertSheet(SHEET_UNIT);
  if (shu.getLastRow() === 0) shu.appendRow(['Unit Kerja']);
  var shp = ss.getSheetByName(SHEET_PENGUMUMAN) || ss.insertSheet(SHEET_PENGUMUMAN);
  if (shp.getLastRow() === 0) shp.appendRow(HEADER_PENGUMUMAN);
  // format kolom NIP/NIK/HP sebagai teks agar nol di depan tidak hilang
  ['D','E','I'].forEach(function(c){ sh.getRange(c + '2:' + c + '10000').setNumberFormat('@'); });
  return 'Siap. Set ADMIN_TOKEN di Project Settings > Script Properties, lalu Deploy > Web app.';
}
function izin() { SpreadsheetApp.getActiveSpreadsheet().getSheets(); DriveApp.getRootFolder().getName(); return 'izin ok'; }
function izinDrive() {
  var f = DriveApp.getFolderById(FOLDER_PENGUMUMAN_ID);
  return 'izin Drive ok, folder pengumuman: ' + f.getName();
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  if (action === 'unit_kerja') return json_({ ok: true, unit_kerja: unitKerja_() });
  if (action === 'pengumuman') return json_({ ok: true, pengumuman: pengumuman_() });
  return json_({ ok: true, app: 'pendaftaran-admin-tte-srikandi', versi: 4,
    aksi: ['daftar','unit_kerja','pengumuman','pengumuman_tambah','pengumuman_hapus','admin_data','admin_hapus'] });
}
function unitKerja_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_UNIT);
  if (!sh || sh.getLastRow() === 0) return [];
  var v = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  var out = [], seen = {};
  v.forEach(function(r) {
    var nama = String(r[0] == null ? '' : r[0]).trim();
    if (!nama || /^(unit kerja|nama unit|unit)$/i.test(nama) || seen[nama]) return;
    seen[nama] = true; out.push(nama);
  });
  return out;
}

function sheetPengumuman_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_PENGUMUMAN);
  if (!sh) { sh = ss.insertSheet(SHEET_PENGUMUMAN); sh.appendRow(HEADER_PENGUMUMAN); }
  return sh;
}
function pengumuman_() {
  var v = sheetPengumuman_().getDataRange().getValues();
  var out = [];
  for (var i = 1; i < v.length; i++) {
    var o = {}; HEADER_PENGUMUMAN.forEach(function(h, j){ o[h] = String(v[i][j] == null ? '' : v[i][j]); });
    o.baris = i + 1; out.push(o);
  }
  return out.reverse(); // terbaru di atas
}
function folderPengumuman_() {
  try {
    return DriveApp.getFolderById(FOLDER_PENGUMUMAN_ID);
  } catch (e) {
    throw new Error('Folder Drive pengumuman tidak dapat diakses. Pastikan akun Apps Script diberi akses Editor ke folder Data TTe.');
  }
}
function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(HEADER); }
  return sh;
}
function validasi_(d) {
  if (['TTE','SRIKANDI'].indexOf(d.jenis) < 0) return 'Jenis form tidak valid';
  if (!d.nama || String(d.nama).trim().length < 3) return 'Nama lengkap wajib diisi';
  if (!/^\d{18}$/.test(String(d.nip || ''))) return 'NIP harus 18 digit angka';
  if (!/^\d{16}$/.test(String(d.nik || ''))) return 'NIK harus 16 digit angka';
  if (!d.pangkat_gol) return 'Pangkat/Golongan wajib diisi';
  if (!d.jabatan) return 'Jabatan wajib diisi';
  if (!d.unit) return 'Unit kerja wajib dipilih';
  if (!/^(\+62|62|0)8\d{8,12}$/.test(String(d.hp || '').replace(/[\s-]/g, '')))
    return 'No HP/WhatsApp tidak valid';
  if (!/^[^\s@]+@([a-z0-9-]+\.)*(kemenag\.go\.id|ar-raniry\.ac\.id)$/i.test(String(d.email || '')))
    return 'E-mail harus E-mail Kemenag (@kemenag.go.id)';
  var daftarUnit = unitKerja_();
  if (daftarUnit.length && daftarUnit.indexOf(String(d.unit).trim()) < 0)
    return 'Unit kerja harus dipilih dari daftar Unit Kerja';
  return '';
}
function rows_() {
  var v = sheet_().getDataRange().getValues();
  var out = [];
  for (var i = 1; i < v.length; i++) {
    var o = {}; HEADER.forEach(function(h, j){ o[h] = String(v[i][j] == null ? '' : v[i][j]); });
    o.baris = i + 1; out.push(o);
  }
  return out;
}
function tokenOk_(t) {
  var asli = PropertiesService.getScriptProperties().getProperty('ADMIN_TOKEN');
  return !!asli && t === asli;
}
function doPost(e) {
  var d = {};
  try { d = JSON.parse(e.postData.contents || '{}'); } catch (err) {}
  try {
    if (d.action === 'unit_kerja') return json_({ ok: true, unit_kerja: unitKerja_() });
    if (d.action === 'daftar') {
      var err = validasi_(d);
      if (err) return json_({ ok: false, error: err });
      var lock = LockService.getScriptLock();
      if (!lock.tryLock(30000)) return json_({ ok: false, sibuk: true, error: 'Server sedang sibuk, coba lagi' });
      try {
        var ada = rows_().filter(function(r){ return r.jenis === d.jenis && r.nip === String(d.nip); })[0];
        if (ada) return json_({ ok: false, error: 'NIP ini sudah terdaftar sebagai Admin ' + d.jenis });
        var waktu = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
        sheet_().appendRow([Utilities.getUuid(), d.jenis, String(d.nama).trim(), "'" + d.nip,
          "'" + d.nik, d.pangkat_gol, d.jabatan, d.unit, "'" + d.hp,
          String(d.email).toLowerCase(), waktu]);
        return json_({ ok: true, pesan: 'Pendaftaran Admin ' + d.jenis + ' diterima' });
      } finally { lock.releaseLock(); }
    }

    if (d.action === 'pengumuman') return json_({ ok: true, pengumuman: pengumuman_() });
    if (d.action === 'pengumuman_tambah') {
      if (!tokenOk_(d.token)) return json_({ ok: false, error: 'Token admin salah' });
      var judul = String(d.judul || '').trim();
      if (judul.length < 3) return json_({ ok: false, error: 'Judul pengumuman wajib diisi' });
      var namaFile = String(d.nama_file || '').trim();
      if (!/\.pdf$/i.test(namaFile)) return json_({ ok: false, error: 'File surat harus PDF' });
      if (!d.file_base64) return json_({ ok: false, error: 'File PDF surat wajib dipilih' });
      // anti-duplikat agar retry aman: judul + nama file yang sama
      var sudah = pengumuman_().filter(function(x){ return x.judul === judul && x.nama_file === namaFile; })[0];
      if (sudah) return json_({ ok: true, pesan: 'Pengumuman sudah ada', pengumuman: sudah });
      var bytes;
      try { bytes = Utilities.base64Decode(String(d.file_base64)); }
      catch (e1) { return json_({ ok: false, error: 'File PDF tidak valid' }); }
      if (bytes.length > 20 * 1024 * 1024) return json_({ ok: false, error: 'File PDF maksimal 20 MB' });
      var blob = Utilities.newBlob(bytes, 'application/pdf', namaFile);
      var file;
      try { file = folderPengumuman_().createFile(blob); }
      catch (e3) {
        return json_({ ok: false, error: 'Gagal menyimpan PDF ke folder Drive Data TTe. Pastikan akun Apps Script punya akses Editor ke folder tersebut.' });
      }
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      var fid = file.getId();
      var waktuP = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
      var rowP = [Utilities.getUuid(), judul, String(d.isi || '').trim(), namaFile, fid,
        'https://drive.google.com/file/d/' + fid + '/view?usp=sharing',
        'https://drive.google.com/uc?export=download&id=' + fid, bytes.length, waktuP];
      sheetPengumuman_().appendRow(rowP);
      return json_({ ok: true, pesan: 'Pengumuman dan surat PDF berhasil diupload' });
    }
    if (d.action === 'pengumuman_hapus') {
      if (!tokenOk_(d.token)) return json_({ ok: false, error: 'Token admin salah' });
      var rp = pengumuman_().filter(function(x){ return x.id === d.id; })[0];
      if (!rp) return json_({ ok: false, error: 'Pengumuman tidak ditemukan' });
      sheetPengumuman_().deleteRow(rp.baris);
      try { if (rp.file_id) DriveApp.getFileById(rp.file_id).setTrashed(true); } catch (e2) {}
      return json_({ ok: true });
    }
    if (d.action === 'admin_data') {
      if (!tokenOk_(d.token)) return json_({ ok: false, error: 'Token admin salah' });
      return json_({ ok: true, data: rows_() });
    }
    if (d.action === 'admin_hapus') {
      if (!tokenOk_(d.token)) return json_({ ok: false, error: 'Token admin salah' });
      var lock2 = LockService.getScriptLock();
      if (!lock2.tryLock(30000)) return json_({ ok: false, sibuk: true, error: 'Server sedang sibuk' });
      try {
        var r = rows_().filter(function(x){ return x.id === d.id; })[0];
        if (!r) return json_({ ok: false, error: 'Data tidak ditemukan' });
        sheet_().deleteRow(r.baris);
        return json_({ ok: true });
      } finally { lock2.releaseLock(); }
    }
    return json_({ ok: false, error: 'Aksi tidak dikenal' });
  } catch (ex) {
    return json_({ ok: false, error: String(ex && ex.message || ex) });
  }
}
