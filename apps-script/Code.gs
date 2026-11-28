// Ruang Diskusi — backend Google Apps Script (tanpa hosting).
// Data pesan tersimpan di Google Sheet, file upload tersimpan di folder Google Drive.
// Dua cara pakai:
//   1) Halaman web Apps Script (doGet tanpa parameter) — pakai google.script.run.
//   2) API JSON untuk tampilan statis (mis. GitHub Pages) — doGet?action=... / doPost JSON.
// Deploy sebagai Web App: Execute as = Me, Access = Anyone.

var SHEET_ID = '1cWqkdIvbg6QOi-8OOBSWW89rebI08YUp_ooq57BPJSE';
var FOLDER_ID = '11W-AnEIDQEeawHQy-LYkipreVhtyIr8d';
var MAX_FILE_BYTES = 10 * 1024 * 1024; // 10 MB
var ALLOWED_EXT = ['jpg', 'jpeg', 'png', 'gif', 'webp', 'mp4', 'webm', 'mov',
  'pdf', 'doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx', 'txt', 'csv', 'zip'];
// Warna user: Koda hitam, Andi ungu (tetap). 8 warna lain dibagikan acak,
// satu warna untuk satu user (selama masih ada warna bebas).
var PALETTE_ = ['#dc2626', '#ea580c', '#b45309', '#15803d',
  '#0f766e', '#1d4ed8', '#be185d', '#92400e'];

function doGet(e) {
  e = e || {};
  var p = e.parameter || {};
  // Mode API: ?action=ping / getRooms / getMessages&room=umum (+ &callback= untuk JSONP)
  if (p.action) {
    var out;
    try {
      out = { ok: true, result: route_(p.action, p) };
    } catch (err) {
      out = { ok: false, error: String(err && err.message || err) };
    }
    var text = JSON.stringify(out);
    if (p.callback) {
      return ContentService.createTextOutput(p.callback + '(' + text + ');')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(text)
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Ruang Diskusi')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  var data = {};
  try {
    if (e && e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    }
  } catch (err) {
    data = {};
  }
  if (!data.action && e && e.parameter && e.parameter.action) data.action = e.parameter.action;
  var out;
  try {
    if (!data.action) throw new Error('Aksi tidak diisi.');
    out = { ok: true, result: route_(data.action, data) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

// Router API: dipakai doGet, doPost, dan google.script.run (via api* di bawah).
function route_(action, d) {
  d = d || {};
  switch (String(action)) {
    case 'ping': return apiPing();
    case 'getRooms': return apiGetRooms();
    case 'createRoom': return apiCreateRoom(d.nama || d.name);
    case 'getMessages': return apiGetMessages(d.room || d.roomId || 'umum');
    case 'sendMessage': return apiSendMessage(d.room || d.roomId, d.nama || d.name, d.teks || d.text);
    case 'uploadFile': return apiUploadFile(d);
    case 'heartbeat': return apiHeartbeat(d);
    case 'getOnline': return apiGetOnline();
    case 'getColors': return apiGetColors();
    default: throw new Error('Aksi tidak dikenal: ' + action);
  }
}

function setup_() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  // Zona waktu Sheet harus WIB, kalau tidak jam pesan tersimpan +7 jam (string WIB
  // di-parse sebagai UTC) dan tampil di situs sebagai besok pagi.
  if (ss.getSpreadsheetTimeZone() !== 'Asia/Jakarta') {
    ss.setSpreadsheetTimeZone('Asia/Jakarta');
  }
  var pesan = ss.getSheetByName('Pesan');
  if (!pesan) {
    pesan = ss.getSheets()[0];
    pesan.setName('Pesan');
  }
  if (pesan.getLastRow() === 0) {
    pesan.appendRow(['Waktu', 'Room', 'Nama', 'Teks', 'File_Nama', 'File_Link', 'File_Jenis']);
  }
  var ruang = ss.getSheetByName('Ruang');
  if (!ruang) {
    ruang = ss.insertSheet('Ruang');
    ruang.appendRow(['ID', 'Nama', 'Dibuat']);
  }
  var ids = ruang.getRange(1, 1, Math.max(ruang.getLastRow(), 1), 1).getValues();
  var adaUmum = false;
  for (var i = 0; i < ids.length; i++) {
    if (ids[i][0] === 'umum') { adaUmum = true; break; }
  }
  if (!adaUmum) {
    ruang.appendRow(['umum', 'Umum', new Date()]);
  }
  // Tab Online: kehadiran pengunjung (VID unik per browser, Nama, Terakhir).
  var online = ss.getSheetByName('Online');
  if (!online) {
    online = ss.insertSheet('Online');
    online.appendRow(['VID', 'Nama', 'Terakhir']);
  }
  // Tab Warna: warna tiap user (Nama, Warna). Koda hitam, Andi ungu (tetap).
  var warna = ss.getSheetByName('Warna');
  if (!warna) {
    warna = ss.insertSheet('Warna');
    warna.appendRow(['Nama', 'Warna']);
  }
  // Hapus Sheet1 bawaan kalau masih ada dan kosong
  var sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && sheet1.getLastRow() === 0 && ss.getSheets().length > 3) {
    ss.deleteSheet(sheet1);
  }
}

// Satu kali saja (jalankan dari editor): geser mundur 7 jam semua Waktu yang
// tercatat di masa depan — itu baris lama yang tersimpan saat zona waktu Sheet
// masih UTC, sehingga jamnya tampil +7 jam. Aman diulang: hanya baris yang
// waktunya masih di masa depan yang digeser.
function migrateTimes_() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName('Pesan');
  if (!sh || sh.getLastRow() < 2) return 'tidak ada baris';
  var now = new Date().getTime();
  var range = sh.getRange(2, 1, sh.getLastRow() - 1, 1);
  var vals = range.getValues();
  var fixed = 0;
  for (var i = 0; i < vals.length; i++) {
    var d = vals[i][0];
    if (d instanceof Date && d.getTime() > now) {
      vals[i][0] = new Date(d.getTime() - 7 * 3600 * 1000);
      fixed++;
    }
  }
  if (fixed) range.setValues(vals);
  return 'diperbaiki: ' + fixed + ' baris';
}

function sheetPesan_() {
  setup_();
  return SpreadsheetApp.openById(SHEET_ID).getSheetByName('Pesan');
}

function sheetRuang_() {
  setup_();
  return SpreadsheetApp.openById(SHEET_ID).getSheetByName('Ruang');
}

function stamp_() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
}

function clean_(s, max) {
  s = String(s || '').replace(/[\r\n]+/g, ' ').trim();
  return s.slice(0, max);
}

function fileKind_(name) {
  var ext = String(name || '').split('.').pop().toLowerCase();
  if (['jpg', 'jpeg', 'png', 'gif', 'webp'].indexOf(ext) >= 0) return 'image';
  if (['mp4', 'webm', 'mov'].indexOf(ext) >= 0) return 'video';
  return 'doc';
}

// ---------- API (dipanggil dari halaman via google.script.run, atau via route_) ----------

function apiPing() {
  setup_();
  return { ok: true, waktu: stamp_() };
}

function apiGetRooms() {
  var sh = sheetRuang_();
  var rows = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0]) out.push({ id: String(rows[i][0]), name: String(rows[i][1]) });
  }
  if (!out.length) out.push({ id: 'umum', name: 'Umum' });
  return out;
}

function sheetOnline_() {
  setup_();
  return SpreadsheetApp.openById(SHEET_ID).getSheetByName('Online');
}

function sheetWarna_() {
  setup_();
  return SpreadsheetApp.openById(SHEET_ID).getSheetByName('Warna');
}

// Muat peta warna: {map: {namaLower: {nama, warna}}, used: [warna], sheet, baru: []}
function warnaMap_() {
  var sh = sheetWarna_();
  var last = sh.getLastRow();
  var map = {};
  var used = [];
  if (last >= 2) {
    var rows = sh.getRange(2, 1, last - 1, 2).getValues();
    for (var i = 0; i < rows.length; i++) {
      var nm = String(rows[i][0] || '').trim();
      var wr = String(rows[i][1] || '').trim();
      if (nm && wr) { map[nm.toLowerCase()] = { nama: nm, warna: wr }; used.push(wr); }
    }
  }
  return { map: map, used: used, sheet: sh, baru: [] };
}

// Warna untuk satu nama. Baru? Ambil acak dari warna yang masih bebas.
function warnaUntuk_(nama, ctx) {
  nama = clean_(nama, 30);
  var key = nama.toLowerCase();
  if (key === 'koda') return '#111827'; // hitam
  if (key === 'andi') return '#7c3aed'; // ungu
  if (!nama) return '#6b7280'; // penonton tanpa nama: abu-abu
  var hit = ctx.map[key];
  if (hit) return hit.warna;
  var bebas = PALETTE_.filter(function (w) { return ctx.used.indexOf(w) < 0; });
  var warna = bebas.length
    ? bebas[Math.floor(Math.random() * bebas.length)]
    : PALETTE_[Math.floor(Math.random() * PALETTE_.length)]; // semua terpakai: terpaksa ulang
  ctx.map[key] = { nama: nama, warna: warna };
  ctx.used.push(warna);
  ctx.baru.push([nama, warna]);
  return warna;
}

function simpanWarnaBaru_(ctx) {
  if (ctx.baru.length) {
    ctx.sheet.getRange(ctx.sheet.getLastRow() + 1, 1, ctx.baru.length, 2).setValues(ctx.baru);
    ctx.baru = [];
  }
}

function apiGetColors() {
  var ctx = warnaMap_();
  var out = { Koda: '#111827', Andi: '#7c3aed' };
  for (var k in ctx.map) out[ctx.map[k].nama] = ctx.map[k].warna;
  return out;
}

function apiHeartbeat(d) {
  var vid = clean_(d.vid, 40);
  if (!vid) throw new Error('ID pengunjung tidak diisi.');
  var nama = clean_(d.nama || d.name, 30); // kosong = penonton tanpa nama
  var ctx = warnaMap_();
  warnaUntuk_(nama, ctx);
  simpanWarnaBaru_(ctx);
  var sh = sheetOnline_();
  var last = sh.getLastRow();
  var now = new Date();
  if (last >= 2) {
    var vids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < vids.length; i++) {
      if (String(vids[i][0]) === vid) {
        sh.getRange(i + 2, 2, 1, 2).setValues([[nama, now]]);
        return { ok: true };
      }
    }
  }
  sh.appendRow([vid, nama, now]);
  return { ok: true };
}

// Siapa yang online: heartbeat < 60 detik lalu. Baris > 10 menit dibersihkan.
function apiGetOnline() {
  var sh = sheetOnline_();
  var last = sh.getLastRow();
  var out = [];
  if (last < 2) return out;
  var now = new Date().getTime();
  var rows = sh.getRange(2, 1, last - 1, 3).getValues();
  var ctx = warnaMap_();
  for (var i = rows.length - 1; i >= 0; i--) {
    var t = rows[i][2];
    var ms = (t instanceof Date) ? t.getTime() : Date.parse(String(t));
    if (!ms) { sh.deleteRow(i + 2); continue; }
    if (now - ms > 10 * 60 * 1000) { sh.deleteRow(i + 2); continue; }
    if (now - ms <= 60 * 1000) {
      var nm = String(rows[i][1] || '');
      out.push({ nama: nm, viewer: !nm.trim(), warna: warnaUntuk_(nm, ctx) });
    }
  }
  simpanWarnaBaru_(ctx);
  return out;
}

function apiCreateRoom(nama) {
  nama = clean_(nama, 40);
  if (!nama) throw new Error('Nama ruang wajib diisi.');
  var id = 'r' + new Date().getTime().toString(36);
  sheetRuang_().appendRow([id, nama, new Date()]);
  return { id: id, name: nama };
}

function apiGetMessages(roomId) {
  var sh = sheetPesan_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var rows = sh.getRange(2, 1, last - 1, 7).getValues();
  var out = [];
  var ctx = warnaMap_();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][1]) !== String(roomId)) continue;
    out.push({
      waktu: rows[i][0] ? String(rows[i][0]) : '',
      room: String(rows[i][1]),
      nama: String(rows[i][2]),
      warna: warnaUntuk_(String(rows[i][2]), ctx),
      teks: String(rows[i][3]),
      fileNama: String(rows[i][4] || ''),
      fileLink: String(rows[i][5] || ''),
      fileJenis: String(rows[i][6] || '')
    });
  }
  simpanWarnaBaru_(ctx);
  return out.slice(-200);
}

function apiSendMessage(roomId, nama, teks) {
  roomId = clean_(roomId, 40);
  nama = clean_(nama, 30) || 'Tamu';
  teks = clean_(teks, 1000);
  if (!teks) throw new Error('Pesan kosong.');
  var ctx = warnaMap_();
  warnaUntuk_(nama, ctx);
  simpanWarnaBaru_(ctx);
  sheetPesan_().appendRow([stamp_(), roomId, nama, teks, '', '', '']);
  return { ok: true };
}

function apiUploadFile(data) {
  var roomId = clean_(data.room, 40);
  var nama = clean_(data.nama, 30) || 'Tamu';
  var teks = clean_(data.teks, 1000);
  var fileName = String(data.fileName || '').replace(/[^a-zA-Z0-9._-]+/g, '_').slice(-80);
  if (!fileName) throw new Error('Nama file tidak valid.');
  var ext = fileName.split('.').pop().toLowerCase();
  if (ALLOWED_EXT.indexOf(ext) < 0) throw new Error('Jenis file tidak didukung.');
  var bytes = Utilities.base64Decode(data.base64);
  if (bytes.length > MAX_FILE_BYTES) throw new Error('File maksimal 10 MB.');
  var blob = Utilities.newBlob(bytes, data.mimeType || 'application/octet-stream', fileName);
  var folder = DriveApp.getFolderById(FOLDER_ID);
  var file = folder.createFile(blob);
  // Supaya pengunjung bisa melihat file-nya, bagikan sebagai "siapa saja yang punya link"
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  var link = 'https://drive.google.com/file/d/' + file.getId() + '/view';
  var jenis = fileKind_(fileName);
  sheetPesan_().appendRow([stamp_(), roomId, nama, teks, fileName, link, jenis]);
  return { ok: true, fileId: file.getId(), link: link, jenis: jenis };
}
