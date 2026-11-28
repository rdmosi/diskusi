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

// Cache biar API responsif: tiap panggilan tidak perlu baca Sheet berulang-ulang.
// getMessages di-cache 5 detik (polling situs tiap 3 detik), getRooms 30 detik,
// getOnline 10 detik, peta warna 5 menit, dan setup Sheet 6 jam.
var CACHE_TTL_MSG = 5;
var CACHE_TTL_ROOMS = 30;
var CACHE_TTL_ONLINE = 10;
var CACHE_TTL_WARNA = 300;
var CACHE_TTL_SETUP = 6 * 3600;

function cache_() { return CacheService.getScriptCache(); }

function cachePut_(key, value, ttl) {
  try { cache_().put(key, value, ttl); } catch (e) { /* nilai terlalu besar: lanjut tanpa cache */ }
}

function cacheGet_(key) {
  try { return cache_().get(key); } catch (e) { return null; }
}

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
    case 'getRooms': return apiGetRooms(d.nama || d.name);
    case 'createRoom': return apiCreateRoom(d.nama || d.name, d.oleh || d.creator, d.privat, d.vid);
    case 'getMessages': return apiGetMessages(d.room || d.roomId || 'umum', d.nama || d.name);
    case 'sendMessage': return apiSendMessage(d.room || d.roomId, d.nama || d.name, d.teks || d.text, d.balas);
    case 'uploadFile': return apiUploadFile(d);
    case 'heartbeat': return apiHeartbeat(d);
    case 'getOnline': return apiGetOnline();
    case 'getColors': return apiGetColors();
    case 'getUsers': return apiGetUsers(d.room || d.roomId || '');
    case 'addMember': return apiAddMember(d.room || d.roomId, d.nama || d.name, d.oleh || d.creator, d.vid);
    case 'removeMember': return apiRemoveMember(d.room || d.roomId, d.nama || d.name, d.oleh || d.creator, d.vid);
    case 'deleteRoom': return apiDeleteRoom(d.room || d.roomId, d.nama || d.name, d.vid);
    case 'renameRoom': return apiRenameRoom(d.room || d.roomId, d.nama || d.name, d.oleh || d.creator, d.vid);
    case 'daftarkanPerangkat': return apiDaftarkanPerangkat(d.vid, d.nama || d.name, d.label);
    case 'hapusPerangkat': return apiHapusPerangkat(d.index, d.vid);
    case 'perangkatSaya': return apiPerangkatSaya(d.vid);
    case 'hapusUser': return apiHapusUser(d.nama || d.name, d.oleh || d.creator, d.vid);
    default: throw new Error('Aksi tidak dikenal: ' + action);
  }
}

function setup_() {
  // Jalur cepat: kalau setup sudah pernah jalan <6 jam lalu, lewati semua cek
  // Sheet — ini yang bikin tiap panggilan API lambat sebelumnya.
  // Kunci cache dinaikkan tiap ada tab baru (v13: Blokir) supaya setup penuh
  // jalan sekali dan tab barunya dibuat — kalau tidak, cache lama bikin tab baru
  // tidak pernah dibuat sampai cache 6 jam kedaluwarsa.
  if (cacheGet_('setup_ok_v13')) return;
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
    pesan.appendRow(['Waktu', 'Room', 'Nama', 'Teks', 'File_Nama', 'File_Link', 'File_Jenis', 'Balas_Ke']);
  }
  var ruang = ss.getSheetByName('Ruang');
  if (!ruang) {
    ruang = ss.insertSheet('Ruang');
    ruang.appendRow(['ID', 'Nama', 'Dibuat', 'Privat']);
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
  // Tab Anggota: anggota room privat (Room, Nama). Room Umum terbuka untuk semua.
  var anggota = ss.getSheetByName('Anggota');
  if (!anggota) {
    anggota = ss.insertSheet('Anggota');
    anggota.appendRow(['Room', 'Nama']);
  }
  // Tab Perangkat: perangkat terpercaya untuk username Andi (VID, Nama, Label, Terakhir).
  // Hanya perangkat yang terdaftar di sini yang boleh memakai nama Andi untuk mengatur room.
  var perangkat = ss.getSheetByName('Perangkat');
  if (!perangkat) {
    perangkat = ss.insertSheet('Perangkat');
    perangkat.appendRow(['VID', 'Nama', 'Label', 'Terakhir']);
  }
  // Tab Blokir: user yang dihapus Andi dari room (Nama, Dihapus_Oleh, Waktu).
  // Nama di sini tidak muncul lagi di daftar user, pesannya tersembunyi,
  // dan tidak bisa mengirim pesan lagi.
  var blokir = ss.getSheetByName('Blokir');
  if (!blokir) {
    blokir = ss.insertSheet('Blokir');
    blokir.appendRow(['Nama', 'Dihapus_Oleh', 'Waktu']);
  }
  // Hapus Sheet1 bawaan kalau masih ada dan kosong
  var sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && sheet1.getLastRow() === 0 && ss.getSheets().length > 3) {
    ss.deleteSheet(sheet1);
  }
  cachePut_('setup_ok_v13', '1', CACHE_TTL_SETUP);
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

function apiGetRooms(nama) {
  nama = clean_(nama, 30);
  var key = 'rooms_' + nama.toLowerCase();
  var hit = cacheGet_(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var sh = sheetRuang_();
  var rows = sh.getDataRange().getValues();
  // Peta anggota tiap room (dari tab Anggota) supaya situs bisa menampilkan
  // siapa saja anggota tiap room tanpa panggilan tambahan.
  var petaAnggota = {};
  var shA = sheetAnggota_();
  var lastA = shA.getLastRow();
  if (lastA >= 2) {
    var rowsA = shA.getRange(2, 1, lastA - 1, 2).getValues();
    for (var j = 0; j < rowsA.length; j++) {
      var rid = String(rowsA[j][0]);
      var nmA = String(rowsA[j][1] || '').trim();
      if (!rid || !nmA) continue;
      if (!petaAnggota[rid]) petaAnggota[rid] = [];
      if (petaAnggota[rid].indexOf(nmA) < 0) petaAnggota[rid].push(nmA);
    }
  }
  var out = [];
  var keyNama = nama.toLowerCase();
  var admin = (keyNama === 'andi' || keyNama === 'koda');
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    var privat = String(rows[i][3] || '').toLowerCase() === 'ya';
    if (privat && !admin && !bolehMasuk_(String(rows[i][0]), nama)) continue;
    out.push({ id: String(rows[i][0]), name: String(rows[i][1]), privat: privat, anggota: petaAnggota[String(rows[i][0])] || [] });
  }
  if (!out.length) out.push({ id: 'umum', name: 'Umum', privat: false, anggota: [] });
  cachePut_(key, JSON.stringify(out), CACHE_TTL_ROOMS);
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

function sheetAnggota_() {
  setup_();
  return SpreadsheetApp.openById(SHEET_ID).getSheetByName('Anggota');
}

// Info satu room (di-cache 60 detik): {ada, privat, nama}. Privat = kolom ke-4 'ya'.
function ruangInfo_(roomId) {
  var key = 'ruang_' + String(roomId);
  var hit = cacheGet_(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var info = { ada: false, privat: false, nama: '' };
  var sh = sheetRuang_();
  var last = sh.getLastRow();
  if (last >= 2) {
    var rows = sh.getRange(2, 1, last - 1, 4).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) === String(roomId)) {
        info = { ada: true, privat: String(rows[i][3] || '').toLowerCase() === 'ya', nama: String(rows[i][1]) };
        break;
      }
    }
  }
  cachePut_(key, JSON.stringify(info), 60);
  return info;
}

// Himpunan nama anggota satu room privat (di-cache 60 detik).
function anggotaRoom_(roomId) {
  var key = 'anggota_' + String(roomId);
  var hit = cacheGet_(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var set = {};
  var sh = sheetAnggota_();
  var last = sh.getLastRow();
  if (last >= 2) {
    var rows = sh.getRange(2, 1, last - 1, 2).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) === String(roomId)) set[String(rows[i][1]).toLowerCase()] = true;
    }
  }
  cachePut_(key, JSON.stringify(set), 60);
  return set;
}

// Boleh masuk room? Umum: semua boleh. Privat: hanya Andi, Koda, dan anggota.
function bolehMasuk_(roomId, nama) {
  var info = ruangInfo_(roomId);
  if (!info.ada) return false;
  if (!info.privat) return true;
  var key = String(nama || '').trim().toLowerCase();
  if (key === 'andi' || key === 'koda') return true;
  return !!anggotaRoom_(roomId)[key];
}

// Muat peta warna: {map: {namaLower: {nama, warna}}, used: [warna], sheet, baru: []}
function warnaMap_() {
  var sh = sheetWarna_();
  var hit = cacheGet_('warna_map');
  if (hit) {
    try {
      var parsed = JSON.parse(hit);
      return { map: parsed.map, used: parsed.used, sheet: sh, baru: [] };
    } catch (e) {}
  }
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
  var ctx = { map: map, used: used, sheet: sh, baru: [] };
  cachePut_('warna_map', JSON.stringify({ map: map, used: used }), CACHE_TTL_WARNA);
  return ctx;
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
    cache_().remove('warna_map');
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
  var hit = cacheGet_('online');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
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
      if (diblokir_(nm)) continue;
      out.push({ nama: nm, viewer: !nm.trim(), warna: warnaUntuk_(nm, ctx) });
    }
  }
  simpanWarnaBaru_(ctx);
  cachePut_('online', JSON.stringify(out), CACHE_TTL_ONLINE);
  return out;
}

function sheetPerangkat_() {
  setup_();
  return SpreadsheetApp.openById(SHEET_ID).getSheetByName('Perangkat');
}

function sheetBlokir_() {
  setup_();
  return SpreadsheetApp.openById(SHEET_ID).getSheetByName('Blokir');
}

// Himpunan nama yang diblokir (lowercase -> true), di-cache 60 detik.
function blokirSet_() {
  var hit = cacheGet_('blokir_set');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var set = {};
  var sh = sheetBlokir_();
  var last = sh.getLastRow();
  if (last >= 2) {
    var rows = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < rows.length; i++) {
      var nm = String(rows[i][0] || '').trim().toLowerCase();
      if (nm) set[nm] = true;
    }
  }
  cachePut_('blokir_set', JSON.stringify(set), 60);
  return set;
}

function diblokir_(nama) {
  return !!blokirSet_()[String(nama || '').trim().toLowerCase()];
}

// Hapus user dari room (hanya Andi, dari perangkat terdaftar): namanya masuk
// tab Blokir — hilang dari daftar user, pesannya tersembunyi, tidak bisa kirim
// pesan lagi — dan dikeluarkan dari semua room privat. Andi/Koda tidak bisa dihapus.
// Pesan lamanya tetap ada di Sheet (hanya disembunyikan), jadi bisa dikembalikan
// dengan menghapus barisnya dari tab Blokir.
function apiHapusUser(nama, oleh, vid) {
  nama = clean_(nama, 30);
  oleh = clean_(oleh, 30);
  if (oleh.toLowerCase() !== 'andi') throw new Error('Hanya Andi yang boleh menghapus anggota.');
  wajibPerangkat_(vid, oleh);
  if (!nama) throw new Error('Nama wajib diisi.');
  var key = nama.toLowerCase();
  if (key === 'andi' || key === 'koda') throw new Error('Andi dan Koda tidak bisa dihapus.');
  if (diblokir_(nama)) return { ok: true, sudah: true };
  sheetBlokir_().appendRow([nama, oleh, new Date()]);
  cache_().remove('blokir_set');
  // Keluarkan dari semua room privat (tab Anggota).
  var shA = sheetAnggota_();
  var lastA = shA.getLastRow();
  if (lastA >= 2) {
    var rowsA = shA.getRange(2, 1, lastA - 1, 2).getValues();
    for (var i = rowsA.length - 1; i >= 0; i--) {
      if (String(rowsA[i][1]).toLowerCase() === key) shA.deleteRow(i + 2);
    }
  }
  cache_().remove('rooms_' + key);
  cache_().remove('rooms_andi');
  cache_().remove('rooms_koda');
  return { ok: true };
}

// Daftar perangkat terdaftar untuk satu nama: [{vid, label, terakhir}].
function perangkatList_(nama) {
  var key = String(nama || '').toLowerCase();
  var sh = sheetPerangkat_();
  var last = sh.getLastRow();
  var out = [];
  if (last >= 2) {
    var rows = sh.getRange(2, 1, last - 1, 4).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][1] || '').toLowerCase() === key) {
        out.push({ baris: i + 2, vid: String(rows[i][0] || ''), label: String(rows[i][2] || ''), terakhir: rows[i][3] ? String(rows[i][3]) : '' });
      }
    }
  }
  return out;
}

// Apakah VID ini terdaftar untuk nama tersebut?
function perangkatTerdaftar_(vid, nama) {
  vid = String(vid || '');
  if (!vid) return false;
  var list = perangkatList_(nama);
  for (var i = 0; i < list.length; i++) {
    if (list[i].vid === vid) return true;
  }
  return false;
}

// Wajib perangkat terdaftar — hanya berlaku untuk Andi: semua aksi mengatur room
// (buat/hapus/ubah nama room, tambah/keluarkan anggota) harus dari HP/laptop Andi
// yang sudah didaftarkan. Nama lain tidak dikunci perangkat.
function wajibPerangkat_(vid, oleh) {
  if (String(oleh || '').toLowerCase() !== 'andi') return;
  if (!perangkatTerdaftar_(vid, 'andi')) throw new Error('Perangkat ini belum terdaftar untuk Andi. Buka situs dari HP atau laptop Andi, lalu daftarkan perangkatnya.');
}

// Daftarkan perangkat ini untuk Andi (maks 2 perangkat: HP + laptop).
function apiDaftarkanPerangkat(vid, nama, label) {
  vid = clean_(vid, 40);
  nama = clean_(nama, 30);
  label = clean_(label, 20);
  if (!vid) throw new Error('ID perangkat tidak ditemukan.');
  if (nama.toLowerCase() !== 'andi') throw new Error('Hanya username Andi yang dikunci perangkat.');
  var sh = sheetPerangkat_();
  var list = perangkatList_('andi');
  for (var i = 0; i < list.length; i++) {
    if (list[i].vid === vid) {
      sh.getRange(list[i].baris, 3, 1, 2).setValues([[label || list[i].label, new Date()]]);
      return { ok: true, sudah: true };
    }
  }
  if (list.length >= 2) throw new Error('Sudah 2 perangkat terdaftar untuk Andi. Hapus salah satu dulu kalau mau ganti perangkat.');
  sh.appendRow([vid, 'Andi', label || '', new Date()]);
  return { ok: true };
}

// Hapus satu perangkat Andi berdasarkan urutannya di daftar (0 = pertama).
// Pemanggil harus dari perangkat Andi yang masih terdaftar.
function apiHapusPerangkat(index, vidPemanggil) {
  var list = perangkatList_('andi');
  if (!perangkatTerdaftar_(vidPemanggil, 'andi')) throw new Error('Perangkat ini belum terdaftar untuk Andi.');
  var idx = parseInt(index, 10);
  if (isNaN(idx) || idx < 0 || idx >= list.length) throw new Error('Perangkat tidak ditemukan.');
  sheetPerangkat_().deleteRow(list[idx].baris);
  return { ok: true };
}

// Status perangkat pemanggil: sudah terdaftar atau belum, labelnya, jumlah terdaftar,
// dan daftar (VID disamarkan — hanya 4 karakter awal — supaya tidak bisa ditiru).
function apiPerangkatSaya(vid) {
  vid = String(vid || '');
  var list = perangkatList_('andi');
  var daftar = [];
  var terdaftar = false;
  var labelSaya = '';
  for (var i = 0; i < list.length; i++) {
    var saya = (list[i].vid === vid);
    if (saya) { terdaftar = true; labelSaya = list[i].label; }
    daftar.push({ index: i, label: list[i].label || '(tanpa label)', terakhir: list[i].terakhir, saya: saya, vidSingkat: list[i].vid.slice(0, 4) + '…' });
  }
  return { terdaftar: terdaftar, label: labelSaya, jumlah: list.length, maks: 2, daftar: daftar };
}

function apiCreateRoom(nama, oleh, privat, vid) {
  nama = clean_(nama, 40);
  if (!nama) throw new Error('Nama ruang wajib diisi.');
  oleh = clean_(oleh, 30) || 'Tamu';
  // Hanya Andi yang boleh membuat room (terkunci maupun publik).
  if (oleh.toLowerCase() !== 'andi') throw new Error('Hanya Andi yang boleh membuat room.');
  wajibPerangkat_(vid, oleh);
  // Pilihan jenis room: 'ya' = terkunci (🔒, hanya anggota), selain itu publik (🌐, semua bisa lihat).
  var p = String(privat === undefined || privat === null ? 'ya' : privat).toLowerCase();
  var terkunci = (p !== 'tidak' && p !== 'false' && p !== 'publik' && p !== 'public' && p !== '0');
  var id = 'r' + new Date().getTime().toString(36);
  sheetRuang_().appendRow([id, nama, new Date(), terkunci ? 'ya' : 'tidak']);
  // Pembuat + Koda langsung jadi anggota.
  var shA = sheetAnggota_();
  shA.appendRow([id, oleh]);
  if (oleh.toLowerCase() !== 'koda') shA.appendRow([id, 'Koda']);
  cache_().remove('ruang_' + id);
  cache_().remove('rooms_' + oleh.toLowerCase());
  return { id: id, name: nama, privat: terkunci };
}

// Keluarkan user dari room privat. Hanya Andi. Andi/Koda tidak bisa dikeluarkan.
function apiRemoveMember(roomId, nama, oleh, vid) {
  roomId = clean_(roomId, 40);
  nama = clean_(nama, 30);
  oleh = clean_(oleh, 30);
  if (oleh.toLowerCase() !== 'andi') throw new Error('Hanya Andi yang boleh mengatur anggota room.');
  wajibPerangkat_(vid, oleh);
  if (!roomId || !nama) throw new Error('Room dan nama wajib diisi.');
  var key = nama.toLowerCase();
  if (key === 'andi' || key === 'koda') throw new Error('Andi dan Koda tidak bisa dikeluarkan dari room.');
  var info = ruangInfo_(roomId);
  if (!info.ada) throw new Error('Ruang tidak ditemukan.');
  if (!info.privat) throw new Error('Room Umum terbuka untuk semua — tidak ada anggota untuk dikeluarkan.');
  var sh = sheetAnggota_();
  var last = sh.getLastRow();
  if (last >= 2) {
    var rows = sh.getRange(2, 1, last - 1, 2).getValues();
    for (var i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][0]) === roomId && String(rows[i][1]).toLowerCase() === key) {
        sh.deleteRow(i + 2);
      }
    }
  }
  cache_().remove('anggota_' + String(roomId));
  cache_().remove('rooms_' + key);
  cache_().remove('rooms_andi');
  cache_().remove('rooms_koda');
  return { ok: true };
}

// Ubah nama room. Hanya Andi. Room Umum tidak bisa diubah namanya.
function apiRenameRoom(roomId, namaBaru, oleh, vid) {
  roomId = clean_(roomId, 40);
  namaBaru = clean_(namaBaru, 40);
  oleh = clean_(oleh, 30);
  var key = oleh.toLowerCase();
  if (key !== 'andi') throw new Error('Hanya Andi yang boleh mengubah nama room.');
  wajibPerangkat_(vid, oleh);
  if (roomId === 'umum') throw new Error('Room Umum tidak bisa diubah namanya.');
  if (!namaBaru) throw new Error('Nama room baru wajib diisi.');
  var sh = sheetRuang_();
  var last = sh.getLastRow();
  var ketemu = false;
  if (last >= 2) {
    var rows = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) === roomId) {
        sh.getRange(i + 2, 2, 1, 1).setValues([[namaBaru]]);
        ketemu = true;
        break;
      }
    }
  }
  if (!ketemu) throw new Error('Ruang tidak ditemukan.');
  cache_().remove('ruang_' + roomId);
  cache_().remove('rooms_andi');
  cache_().remove('rooms_koda');
  return { ok: true };
}

// Hapus room beserta anggotanya dan semua pesannya. Hanya Andi.
// Room Umum tidak bisa dihapus.
function apiDeleteRoom(roomId, nama, vid) {
  roomId = clean_(roomId, 40);
  nama = clean_(nama, 30);
  var key = nama.toLowerCase();
  if (key !== 'andi') throw new Error('Hanya Andi yang boleh menghapus room.');
  wajibPerangkat_(vid, nama);
  if (roomId === 'umum') throw new Error('Room Umum tidak bisa dihapus.');
  var info = ruangInfo_(roomId);
  if (!info.ada) throw new Error('Ruang tidak ditemukan.');
  // Hapus baris room dari tab Ruang.
  var shR = sheetRuang_();
  var lastR = shR.getLastRow();
  if (lastR >= 2) {
    var rowsR = shR.getRange(2, 1, lastR - 1, 1).getValues();
    for (var i = rowsR.length - 1; i >= 0; i--) {
      if (String(rowsR[i][0]) === roomId) { shR.deleteRow(i + 2); break; }
    }
  }
  // Hapus anggota room ini dari tab Anggota.
  var shA = sheetAnggota_();
  var lastA = shA.getLastRow();
  if (lastA >= 2) {
    var rowsA = shA.getRange(2, 1, lastA - 1, 1).getValues();
    for (var j = rowsA.length - 1; j >= 0; j--) {
      if (String(rowsA[j][0]) === roomId) shA.deleteRow(j + 2);
    }
  }
  // Hapus semua pesan room ini dari tab Pesan.
  var shP = sheetPesan_();
  var lastP = shP.getLastRow();
  if (lastP >= 2) {
    var rowsP = shP.getRange(2, 1, lastP - 1, 2).getValues();
    for (var k = rowsP.length - 1; k >= 0; k--) {
      if (String(rowsP[k][1]) === roomId) shP.deleteRow(k + 2);
    }
  }
  cache_().remove('ruang_' + roomId);
  cache_().remove('anggota_' + roomId);
  cache_().remove('msg_' + roomId);
  cache_().remove('rooms_' + key);
  cache_().remove('rooms_andi');
  cache_().remove('rooms_koda');
  return { ok: true };
}

// Semua user yang pernah masuk: gabungan nama pengirim pesan + nama online.
// anggota = sudah jadi anggota room ini (atau room-nya umum: semua anggota).
function apiGetUsers(roomId) {
  roomId = clean_(roomId, 40);
  var names = {};
  var blokir = blokirSet_();
  var sh = sheetPesan_();
  var last = sh.getLastRow();
  if (last >= 2) {
    var rows = sh.getRange(2, 1, last - 1, 3).getValues();
    for (var i = 0; i < rows.length; i++) {
      var nm = String(rows[i][2] || '').trim();
      if (!nm) continue;
      var key = nm.toLowerCase();
      if (key === 'koda' || key === 'tes koda' || blokir[key]) continue;
      if (!names[key]) names[key] = { nama: nm, terakhir: '' };
      if (rows[i][0]) names[key].terakhir = String(rows[i][0]);
    }
  }
  var shO = sheetOnline_();
  var lastO = shO.getLastRow();
  if (lastO >= 2) {
    var rowsO = shO.getRange(2, 1, lastO - 1, 3).getValues();
    for (var j = 0; j < rowsO.length; j++) {
      var nmO = String(rowsO[j][1] || '').trim();
      if (!nmO) continue;
      var keyO = nmO.toLowerCase();
      if (keyO === 'koda' || keyO === 'tes koda' || blokir[keyO]) continue;
      if (!names[keyO]) names[keyO] = { nama: nmO, terakhir: '' };
    }
  }
  var anggota = {};
  if (roomId) {
    var info = ruangInfo_(roomId);
    if (!info.privat) {
      for (var k in names) anggota[k] = true;
    } else {
      anggota = anggotaRoom_(roomId);
    }
  }
  var out = [];
  for (var k2 in names) out.push({ nama: names[k2].nama, terakhir: names[k2].terakhir, anggota: !!anggota[k2] });
  out.sort(function (a, b) { return a.nama.toLowerCase() < b.nama.toLowerCase() ? -1 : 1; });
  return out;
}

// Tambahkan user ke room privat. Hanya Andi. Kalau sudah anggota, tidak dobel.
function apiAddMember(roomId, nama, oleh, vid) {
  roomId = clean_(roomId, 40);
  nama = clean_(nama, 30);
  oleh = clean_(oleh, 30);
  if (oleh.toLowerCase() !== 'andi') throw new Error('Hanya Andi yang boleh mengatur anggota room.');
  wajibPerangkat_(vid, oleh);
  if (!roomId || !nama) throw new Error('Room dan nama wajib diisi.');
  var info = ruangInfo_(roomId);
  if (!info.ada) throw new Error('Ruang tidak ditemukan.');
  if (!info.privat) return { ok: true, sudah: true }; // umum: semua sudah anggota
  var set = anggotaRoom_(roomId);
  if (set[nama.toLowerCase()]) return { ok: true, sudah: true };
  sheetAnggota_().appendRow([roomId, nama]);
  cache_().remove('anggota_' + String(roomId));
  cache_().remove('rooms_' + nama.toLowerCase());
  return { ok: true };
}

function apiGetMessages(roomId, nama) {
  // Room privat: hanya anggota (+ Andi & Koda) yang boleh membaca pesannya.
  if (!bolehMasuk_(roomId, nama)) return [];
  var key = 'msg_' + String(roomId);
  var hit = cacheGet_(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var sh = sheetPesan_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var rows = sh.getRange(2, 1, last - 1, 8).getValues();
  var out = [];
  var ctx = warnaMap_();
  var blokir = blokirSet_();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][1]) !== String(roomId)) continue;
    if (blokir[String(rows[i][2] || '').trim().toLowerCase()]) continue; // pesan user yang dihapus disembunyikan
    var balas = null;
    var balasRaw = String(rows[i][7] || '');
    if (balasRaw) { try { balas = JSON.parse(balasRaw); } catch (e) { balas = null; } }
    out.push({
      waktu: rows[i][0] ? String(rows[i][0]) : '',
      room: String(rows[i][1]),
      nama: String(rows[i][2]),
      warna: warnaUntuk_(String(rows[i][2]), ctx),
      teks: String(rows[i][3]),
      fileNama: String(rows[i][4] || ''),
      fileLink: String(rows[i][5] || ''),
      fileJenis: String(rows[i][6] || ''),
      balas: balas
    });
  }
  simpanWarnaBaru_(ctx);
  out = out.slice(-200);
  cachePut_(key, JSON.stringify(out), CACHE_TTL_MSG);
  return out;
}

function apiSendMessage(roomId, nama, teks, balas) {
  roomId = clean_(roomId, 40);
  nama = clean_(nama, 30) || 'Tamu';
  if (diblokir_(nama)) throw new Error('Nama ini sudah dihapus dari room.');
  teks = teksBaris_(teks);
  if (!teks) throw new Error('Pesan kosong.');
  var ctx = warnaMap_();
  warnaUntuk_(nama, ctx);
  simpanWarnaBaru_(ctx);
  sheetPesan_().appendRow([stamp_(), roomId, nama, teks, '', '', '', balasKe_(balas)]);
  cache_().remove('msg_' + String(roomId));
  return { ok: true };
}

// Normalisasi teks pesan: JAGA baris baru (\n) supaya pesan tampil seperti yang
// diketik user — clean_() lama mengubah \n jadi spasi sehingga pesan yang diketik
// dua baris tampil memanjang satu baris, dan pencocokan pesan pending jadi gagal
// (pesan sudah terkirim tapi tetap tampil "Mengirim...").
function teksBaris_(teks) {
  return String(teks || '').replace(/\r\n?/g, '\n').replace(/\n{3,}/g, '\n\n').trim().slice(0, 1000);
}

// Normalisasi balasan: terima objek atau string JSON {nama, waktu, teks, fileNama},
// simpan sebagai string JSON (maks 500 karakter) di kolom Balas_Ke.
function balasKe_(balas) {
  if (!balas) return '';
  var o = balas;
  if (typeof o === 'string') { try { o = JSON.parse(o); } catch (e) { return ''; } }
  if (!o || typeof o !== 'object') return '';
  var r = {
    nama: clean_(o.nama, 30),
    waktu: clean_(o.waktu, 30),
    teks: clean_(o.teks, 200),
    fileNama: clean_(o.fileNama, 80)
  };
  if (!r.nama && !r.teks && !r.fileNama) return '';
  return JSON.stringify(r).slice(0, 500);
}

function apiUploadFile(data) {
  var roomId = clean_(data.room, 40);
  var nama = clean_(data.nama, 30) || 'Tamu';
  if (diblokir_(nama)) throw new Error('Nama ini sudah dihapus dari room.');
  var teks = teksBaris_(data.teks);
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
  sheetPesan_().appendRow([stamp_(), roomId, nama, teks, fileName, link, jenis, balasKe_(data.balas)]);
  cache_().remove('msg_' + String(roomId));
  return { ok: true, fileId: file.getId(), link: link, jenis: jenis };
}
