// ===== IMPORT JADWAL DARI WEBAPP (DRAF + AKTIFKAN + REQUEST) =====
// File ini BERDIRI SENDIRI: tidak butuh CONFIG, INFO, atau parseRows_ dari appscript.gs.
// Tempel sebagai file baru (atau di paling bawah) dan hapus versi import lama lebih dulu.
// Script HARUS dibuka dari Google Sheet jadwal: Extensions > Apps Script.
// Wajib: Project Settings > Script Properties > tambah IMPORT_PIN = PIN pilihanmu.
// Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone > salin URL /exec.
// Setiap kode diubah: Deploy > Manage deployments > edit > Version: New version > Deploy.

var IMP_SHEET_NAME_ = 'Sheet1';
var IMP_TZ_ = 'Asia/Jakarta';
var IMP_HARI_ = ['SENIN', 'SELASA', 'RABU', 'KAMIS', 'JUMAT', 'SABTU', 'MINGGU'];

// Pembaca format Sheet1: baris "TIM ...", baris NAMA + tanggal, baris NAMA + hari, lalu orang.
function parseJadwalImp_(rows) {
  var dates = null, days = null, teams = {}, team = null;
  for (var i = 0; i < rows.length; i++) {
    var a = rows[i].map(function (x) { return String(x == null ? '' : x).trim(); });
    var first = a[0] || '';
    if (!a.some(function (x) { return x; })) continue;
    if (/^TIM\s/i.test(first)) { team = first; teams[team] = {}; continue; }
    if (team && /^NAMA$/i.test(first)) {
      if (!dates) dates = a.slice(1);
      else if (!days && a.some(function (x) { return IMP_HARI_.indexOf(x.toUpperCase()) >= 0; })) days = a.slice(1);
      continue;
    }
    if (team && first && !/^KODE SHIFT$/i.test(first) && !/^WAKTU$/i.test(first)) teams[team][first] = a.slice(1);
  }
  if (!dates) return null;
  var n = dates.indexOf('');
  if (n < 0) n = dates.length;
  while (n && dates[n - 1] === '') n--;
  dates = dates.slice(0, n);
  Object.keys(teams).forEach(function (tk) { Object.keys(teams[tk]).forEach(function (nm) { teams[tk][nm] = teams[tk][nm].slice(0, n); while (teams[tk][nm].length < n) teams[tk][nm].push(''); }); });
  days = (days || []).slice(0, n).map(function (x) { var v = String(x || '').toUpperCase(); return IMP_HARI_.indexOf(v) >= 0 ? v : ''; });
  while (days.length < n) days.push('');
  return { dates: dates, days: days, teams: teams };
}

// Buka URL /exec di browser: kalau tampil teks "Import jadwal aktif, versi 3", berarti deploy sudah memakai kode ini.
function doGet() {
  return ContentService.createTextOutput('Import jadwal aktif, versi 6 (berdiri sendiri + rekap PPM + jadwal otomatis + tukar shift + kuota off).');
}

function doPost(e) {
  var out = function (o) {
    return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  };
  try {
    var req = JSON.parse(e.postData.contents);
    if (!SpreadsheetApp.getActiveSpreadsheet()) return out({ ok: false, msg: 'Script ini tidak terhubung ke Google Sheet. Buka lewat Extensions > Apps Script di dalam Sheet jadwal.' });
    PIN_DEV_ = req.dev || '';
    var aksi = req.action || 'simpan';
    var AKSI_PUBLIK_ = ['request', 'daftarRequest', 'statusRequest', 'rekapPPM', 'batalRequestSaya', 'tukarAjukan', 'tukarDaftar', 'tukarJawab', 'tukarBatal'];
    var publik = AKSI_PUBLIK_.indexOf(aksi) >= 0; // tanpa PIN (staff)
    if (!publik) {
      var pin = PropertiesService.getScriptProperties().getProperty('IMPORT_PIN');
      if (!pin) return out({ ok: false, msg: 'PIN belum diatur di Script Properties (IMPORT_PIN).' });
      if (pinTerkunci_()) return out({ ok: false, msg: 'Terlalu banyak PIN salah. Coba lagi sekitar 10 menit lagi.' });
      if (!pinValid_(req.pin)) {
        Utilities.sleep(2000);
        return out({ ok: false, msg: 'PIN salah.' });
      }
    }
    if (aksi === 'simpan') {
      var salah = validasiImport_(req);
      if (salah) return out({ ok: false, msg: salah });
    }

    var lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) return out({ ok: false, msg: 'Server sedang sibuk, coba lagi sebentar.' });
    try {
      if (aksi === 'simpan') return out(simpanDraf_(req));
      if (aksi === 'daftar') return out(daftarDraf_());
      if (aksi === 'aktifkan') return out(aktifkanDraf_(req.nama, req.wa !== false));
      if (aksi === 'request') return out(terimaRequest_(req));
      if (aksi === 'daftarRequest') return out(daftarRequest_(req));
      if (aksi === 'statusRequest') return out(statusRequest_());
      if (aksi === 'aturRequest') return out(aturRequest_(req));
      if (aksi === 'batalRequest') return out(batalRequest_(req.no));
      if (aksi === 'rekapPPM') return out(rekapPPM_(req.tahun, req.bulan));
      if (aksi === 'tulisRekapPPM') return out(tulisRekapPPM_(req.tahun, req.bulan));
      if (aksi === 'siapkanStaf') return out(siapkanStafAksi_());
      if (aksi === 'buatJadwal') return out(buatJadwalOtomatis_(req));
      if (aksi === 'cekPin') return out({ ok: true });
      if (aksi === 'daftarJadwal') return out(daftarJadwal_());
      if (aksi === 'totalOff') return out(totalOffPjk_(req));
      if (aksi === 'pasangTotal') return out(pasangTotal_(req));
      if (aksi === 'siapkanKontak') return out(siapkanKontak_());
      if (aksi === 'ubahSel') return out(ubahSel_(req));
      if (aksi === 'liburGet') return out(liburGet_());
      if (aksi === 'liburSimpan') return out(liburSimpan_(req.teks));
      if (aksi === 'ambilJadwal') return out(ambilJadwal_(req.nama));
      if (aksi === 'batalRequestSaya') return out(batalRequestSaya_(req));
      if (aksi === 'kuotaGet') return out(kuotaGet_());
      if (aksi === 'kuotaSimpan') return out(kuotaSimpan_(req.kuota));
      if (aksi === 'cekJadwal') return out(cekJadwal_(req));
      if (aksi === 'riwayatUbah') return out(riwayatUbah_());
      if (aksi === 'jadwalAdminDraf') return out(jadwalAdminDraf_(req));
      if (aksi === 'jadwalAdminKirim') return out(jadwalAdminKirim_(req));
      if (aksi === 'notifDraf') return out(notifDraf_());
      if (aksi === 'notifKirim') return out(notifKirim_());
      if (aksi === 'urungkanUbah') return out(urungkanUbah_(req));
      if (aksi === 'tukarSel') return out(tukarSel_(req));
      if (aksi === 'tukarAjukan') return out(tukarAjukan_(req));
      if (aksi === 'tukarDaftar') return out(tukarDaftar_(req));
      if (aksi === 'tukarJawab') return out(tukarJawab_(req));
      if (aksi === 'tukarBatal') return out(tukarBatal_(req));
      if (aksi === 'tukarTerapkan') return out(tukarTerapkan_(req));
      if (aksi === 'tukarTolak') return out(tukarTolak_(req));
      return out({ ok: false, msg: 'Aksi tidak dikenal.' });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return out({ ok: false, msg: 'Error: ' + err.message });
  }
}

function validasiImport_(req) {
  if (!Array.isArray(req.dates) || !req.dates.length || req.dates.length > 62) return 'Data tanggal tidak valid.';
  if (!Array.isArray(req.days) || req.days.length !== req.dates.length) return 'Data hari tidak cocok dengan tanggal.';
  if (!Array.isArray(req.teams) || !req.teams.length || req.teams.length > 12) return 'Data tim tidak valid.';
  for (var i = 0; i < req.teams.length; i++) {
    var t = req.teams[i];
    if (!t || typeof t.name !== 'string' || !t.name.trim()) return 'Nama tim kosong.';
    if (!Array.isArray(t.people) || !t.people.length || t.people.length > 200) return 'Daftar orang tim "' + t.name + '" tidak valid.';
    for (var j = 0; j < t.people.length; j++) {
      var p = t.people[j];
      if (!p || typeof p.name !== 'string' || !p.name.trim()) return 'Ada nama orang yang kosong di tim "' + t.name + '".';
      if (!Array.isArray(p.codes) || p.codes.length !== req.dates.length) return 'Jumlah kode shift ' + p.name + ' tidak sama dengan jumlah tanggal.';
    }
  }
  return null;
}

var AWALAN_DRAF_ = 'Draf ';

function cariSheet1_(ss) {
  var target = IMP_SHEET_NAME_.toLowerCase();
  return ss.getSheets().filter(function (s) { return s.getName().toLowerCase() === target; })[0] || null;
}

function bacaPeriode_(sheet) {
  if (!sheet || !sheet.getLastRow()) return null;
  var d = parseJadwalImp_(sheet.getDataRange().getDisplayValues());
  if (!d || !d.dates.length) return null;
  var orang = 0;
  Object.keys(d.teams).forEach(function (t) { orang += Object.keys(d.teams[t]).length; });
  return { awal: d.dates[0], akhir: d.dates[d.dates.length - 1], orang: orang };
}

// ---------- SIMPAN SEBAGAI DRAF ----------
function simpanDraf_(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var awal = String(req.dates[0]), akhir = String(req.dates[req.dates.length - 1]);
  var nama = (AWALAN_DRAF_ + awal + ' s.d. ' + akhir).replace(/[:\\\/?*\[\]]/g, '-').slice(0, 100);

  var sheet = ss.getSheetByName(nama);
  var menimpa = !!sheet;
  if (sheet) sheet.clear();
  else sheet = ss.insertSheet(nama, ss.getNumSheets());

  var jumlahOrang = tulisBaris_(sheet, req);
  var nReq = terapkanSemuaRequest_(ss, sheet); // request off/cuti yang sudah masuk dipasang lagi di draf baru
  try { pasangTotalDraf_(sheet, req.jatah); } catch (e) { /* total hanya bantuan, jangan gagalkan simpan draf */ }

  var aktif = bacaPeriode_(cariSheet1_(ss));
  var catatan = '';
  if (aktif && aktif.awal === awal) catatan = ' Catatan: tanggal awalnya sama dengan periode berjalan, jadi saat diaktifkan ini menggantikannya tanpa arsip.';

  return {
    ok: true,
    nama: nama,
    msg: 'Draf tersimpan di tab "' + nama + '": ' + req.teams.length + ' tim, ' + jumlahOrang + ' orang, ' +
      req.dates.length + ' hari.' + (menimpa ? ' Draf periode yang sama sebelumnya ditimpa.' : '') +
      (nReq ? ' ' + nReq + ' request off/cuti dipasang di draf.' : '') +
      ' Sheet1 tidak diubah.' + catatan
  };
}

function tulisBaris_(sheet, req) {
  var lebar = req.dates.length + 1;
  var rows = [], judul = [], header = [];
  var pad = function (a) { while (a.length < lebar) a.push(''); return a; };
  var jumlahOrang = 0;

  req.teams.forEach(function (t) {
    var nama = String(t.name).trim().toUpperCase();
    if (!/^TIM\s/.test(nama)) nama = 'TIM ' + nama;
    judul.push(rows.length + 1);
    rows.push(pad([nama]));
    header.push(rows.length + 1);
    rows.push(pad(['NAMA'].concat(req.dates.map(String))));
    header.push(rows.length + 1);
    rows.push(pad(['NAMA'].concat(req.days.map(String))));
    t.people.forEach(function (p) {
      rows.push(pad([String(p.name).trim()].concat(p.codes.map(String))));
      jumlahOrang++;
    });
    rows.push(pad([]));
  });

  var rng = sheet.getRange(1, 1, rows.length, lebar);
  rng.setNumberFormat('@'); // teks, supaya "21-Nov" tidak berubah jadi tanggal
  rng.setValues(rows);
  judul.forEach(function (r) {
    sheet.getRange(r, 1, 1, lebar).setFontWeight('bold').setBackground('#ff7a00');
  });
  header.forEach(function (r) {
    sheet.getRange(r, 1, 1, lebar).setFontWeight('bold').setBackground('#fff0b8');
  });
  sheet.setColumnWidth(1, 150);
  return jumlahOrang;
}

// ---------- DAFTAR DRAF ----------
function daftarDraf_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var aktif = bacaPeriode_(cariSheet1_(ss));
  var drafs = ss.getSheets()
    .filter(function (s) { return s.getName().indexOf(AWALAN_DRAF_) === 0; })
    .map(function (s) {
      var p = bacaPeriode_(s);
      return { nama: s.getName(), awal: p ? p.awal : '?', akhir: p ? p.akhir : '?', orang: p ? p.orang : 0, terbaca: !!p };
    });
  return { ok: true, aktif: aktif, drafs: drafs };
}

// ---------- AKTIFKAN DRAF ----------
function aktifkanDraf_(nama, kirimWAJuga) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  nama = String(nama || '');
  if (nama.indexOf(AWALAN_DRAF_) !== 0) return { ok: false, msg: 'Nama draf tidak valid.' };
  var draf = ss.getSheetByName(nama);
  if (!draf) return { ok: false, msg: 'Draf "' + nama + '" tidak ditemukan.' };

  var baru = bacaPeriode_(draf);
  if (!baru) return { ok: false, msg: 'Isi draf tidak terbaca (tanggal tidak ditemukan). Tidak ada yang diubah.' };

  var sheet1 = cariSheet1_(ss);
  var arsip = null;
  if (!sheet1) {
    sheet1 = ss.insertSheet(IMP_SHEET_NAME_, 0);
  } else if (sheet1.getLastRow()) {
    var lama = bacaPeriode_(sheet1);
    if (!lama) {
      arsip = arsipkanImport_(ss, sheet1, null); // isi ada tapi tidak terbaca: tetap diselamatkan
    } else if (lama.awal !== baru.awal) {
      arsip = arsipkanImport_(ss, sheet1, lama);
    }
  }

  sheet1.clear();
  draf.getDataRange().copyTo(sheet1.getRange(1, 1));
  ss.deleteSheet(draf);
  ss.setActiveSheet(sheet1);

  var infoWA = '';
  if (kirimWAJuga !== false) {
    var rwa = kirimWA_('📅 *JADWAL BARU SUDAH AKTIF*\n\nPeriode ' + baru.awal + ' s.d. ' + baru.akhir + '.\nSilakan cek jadwal terbaru di webapp.');
    infoWA = rwa && rwa.success ? ' Pemberitahuan WhatsApp terkirim ke grup.' : ' (Pemberitahuan WhatsApp gagal: ' + ((rwa && rwa.error) || 'tidak diketahui') + '.)';
  }
  return {
    ok: true,
    arsip: arsip,
    msg: 'Periode ' + baru.awal + ' s.d. ' + baru.akhir + ' sekarang aktif di Sheet1.' +
      (arsip ? ' Periode lama diarsipkan ke tab "' + arsip + '".' : '') +
      ' Tab draf dihapus karena isinya sudah ada di Sheet1.' + infoWA
  };
}

function arsipkanImport_(ss, sumber, data) {
  var tahun = Utilities.formatDate(new Date(), IMP_TZ_, 'yyyy');
  var dasar = data
    ? 'Arsip ' + data.awal + ' s.d. ' + data.akhir + ' ' + tahun
    : 'Arsip ' + Utilities.formatDate(new Date(), IMP_TZ_, 'yyyy-MM-dd HH.mm');
  dasar = dasar.replace(/[:\\\/?*\[\]]/g, '-').slice(0, 100);
  var nama = dasar, n = 2;
  while (ss.getSheetByName(nama)) { nama = dasar + ' (' + n++ + ')'; }
  var salinan = sumber.copyTo(ss).setName(nama);
  var rng = salinan.getDataRange();
  rng.setValues(rng.getValues());
  salinan.protect().setWarningOnly(true).setDescription('Arsip periode, jangan diubah');
  return nama;
}

// ===== REQUEST JADWAL (OFF / CUTI) =====
// Orang mengisi sendiri di webapp (tanpa PIN). Request langsung mengubah draf periode berikutnya:
// Off -> X, Cuti -> AL (catatan seperti #FIRE DRILL tetap dipertahankan).
// Semua request dicatat di tab "Request". Membatalkan request butuh PIN admin.

var NAMA_REQUEST_ = 'Request';
var KOLOM_REQUEST_ = ['Waktu', 'Nama', 'Jenis', 'Kode', 'Dari', 'Sampai', 'Status', 'Nilai asli'];
var BULAN_EN_ = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
// Jenis request -> kode di jadwal. Off = X, Cuti = AL, sisanya kode shift yang boleh diminta (tanpa Malam).
var KODE_JENIS_ = { OFF: 'X', CUTI: 'AL', CF: 'CF', CG: 'CG', EF: 'EF', EG: 'EG', CK: 'CK', CL: 'CL' };
// Warna sel di draf yang berasal dari request (ungu muda). Ikut tersalin ke Sheet1 dan arsip saat draf diaktifkan.
var WARNA_REQUEST_ = '#c7a6ff';
// Jendela buka request: diatur admin (PIN) lewat webapp. Tersimpan di Script Properties REQ_BUKA dan REQ_TUTUP.
// Kalau belum diatur, request TERTUTUP.
var KUNCI_BUKA_ = 'REQ_BUKA';
var KUNCI_TUTUP_ = 'REQ_TUTUP';
var MAKS_HARI_REQUEST_ = 14;
var MAKS_REQUEST_PER_ORANG_ = 20;   // request pola mingguan menghasilkan beberapa baris (satu per tanggal)
var MAKS_HARI_POLA_ = 3;            // maks hari-dalam-minggu yang boleh diulang dalam satu request
var MAKS_BARIS_REQUEST_ = 600;

function dua_(n) { return (n < 10 ? '0' : '') + n; }

function bacaIso_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || '').trim());
  if (!m) return null;
  var y = +m[1], mo = +m[2], d = +m[3];
  var dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
  return dt;
}
function isoDari_(dt) { return dt.getUTCFullYear() + '-' + dua_(dt.getUTCMonth() + 1) + '-' + dua_(dt.getUTCDate()); }
function labelHari_(dt) { return dua_(dt.getUTCDate()) + '-' + BULAN_EN_[dt.getUTCMonth()]; }
function hariIni_() { return bacaIso_(Utilities.formatDate(new Date(), IMP_TZ_, 'yyyy-MM-dd')); }

// Periode jadwal berjalan dari tanggal 21 sampai 20 bulan berikutnya.
function awalSiklus_(dt) {
  var m = dt.getUTCMonth();
  if (dt.getUTCDate() < 21) m--;
  return new Date(Date.UTC(dt.getUTCFullYear(), m, 21));
}
function siklusBerikut_() {
  var a = awalSiklus_(hariIni_());
  var awal = new Date(Date.UTC(a.getUTCFullYear(), a.getUTCMonth() + 1, 21));
  var akhir = new Date(Date.UTC(awal.getUTCFullYear(), awal.getUTCMonth() + 1, 20));
  return { awal: awal, akhir: akhir };
}
function labelRentang_(dari, sampai) {
  var out = [];
  for (var t = dari.getTime(); t <= sampai.getTime(); t += 86400000) out.push(labelHari_(new Date(t)));
  return out;
}

function validasiRequest_(req) {
  var nama = String(req.nama || '').trim().toUpperCase();
  if (!nama || nama.length > 40) return { err: 'Pilih nama dulu.' };
  var jenis = String(req.jenis || '').toUpperCase();
  if (!KODE_JENIS_[jenis]) return { err: 'Jenis request tidak dikenal.' };
  var dari = bacaIso_(req.dari), sampai = bacaIso_(req.sampai);
  if (!dari || !sampai) return { err: 'Tanggal tidak valid.' };
  if (sampai < dari) return { err: 'Tanggal selesai tidak boleh sebelum tanggal mulai.' };
  var hari = Math.round((sampai - dari) / 86400000) + 1;
  if (hari > MAKS_HARI_REQUEST_) return { err: 'Satu request maksimal ' + MAKS_HARI_REQUEST_ + ' hari. Pecah jadi beberapa request.' };
  var s = siklusBerikut_();
  if (dari < s.awal || sampai > s.akhir) {
    return { err: 'Request hanya untuk periode berikutnya: ' + labelHari_(s.awal) + ' s.d. ' + labelHari_(s.akhir) + '.' };
  }
  return { nama: nama, jenis: jenis, kode: KODE_JENIS_[jenis], dari: dari, sampai: sampai, hari: hari };
}

function namaDikenal_(ss) {
  var set = {};
  ss.getSheets().forEach(function (s) {
    var n = s.getName();
    if (n.toLowerCase() !== IMP_SHEET_NAME_.toLowerCase() && n.indexOf(AWALAN_DRAF_) !== 0) return;
    if (!s.getLastRow()) return;
    var d = parseJadwalImp_(s.getDataRange().getDisplayValues());
    if (!d) return;
    Object.keys(d.teams).forEach(function (t) {
      Object.keys(d.teams[t]).forEach(function (nm) { set[String(nm).trim().toUpperCase()] = true; });
    });
  });
  return set;
}

function sheetRequest_(ss) {
  var sh = ss.getSheetByName(NAMA_REQUEST_);
  if (sh) return sh;
  sh = ss.insertSheet(NAMA_REQUEST_, ss.getNumSheets());
  var h = sh.getRange(1, 1, 1, KOLOM_REQUEST_.length);
  h.setNumberFormat('@');
  h.setValues([KOLOM_REQUEST_]);
  h.setFontWeight('bold');
  h.setBackground('#fff0b8');
  return sh;
}

function bacaRequest_(sh) {
  var g = sh.getDataRange().getDisplayValues(), out = [];
  for (var i = 1; i < g.length; i++) {
    if (!String(g[i][1] || '').trim()) continue;
    out.push({
      no: i + 1,
      waktu: String(g[i][0] || ''),
      nama: String(g[i][1]).trim().toUpperCase(),
      jenis: String(g[i][2] || '').trim().toUpperCase(),
      kode: String(g[i][3] || '').trim().toUpperCase(),
      dari: String(g[i][4] || '').trim(),
      sampai: String(g[i][5] || '').trim(),
      status: String(g[i][6] || '').trim(),
      asli: String(g[i][7] || '')
    });
  }
  return out;
}

function tulisStatus_(sh, no, st) {
  var rg = sh.getRange(no, 7, 1, 2);
  rg.setNumberFormat('@');
  rg.setValues([[st.status, st.asli]]);
}

// Peta isi draf: kolom per label tanggal, baris per nama.
function petaDraf_(sheet) {
  if (!sheet.getLastRow()) return null;
  var g = sheet.getDataRange().getDisplayValues();
  var hr = -1;
  for (var i = 0; i < g.length; i++) {
    if (String(g[i][0]).trim().toUpperCase() === 'NAMA') { hr = i; break; }
  }
  if (hr < 0) return null;
  var kolom = {}, baris = {};
  for (var j = 1; j < g[hr].length; j++) {
    var l = String(g[hr][j]).trim();
    if (l && kolom[l] === undefined) kolom[l] = j;
  }
  for (var r = 0; r < g.length; r++) {
    var nm = String(g[r][0]).trim().toUpperCase();
    if (!nm || nm === 'NAMA' || /^TIM\s/.test(nm)) continue;
    if (baris[nm] === undefined) baris[nm] = r;
  }
  return { kolom: kolom, baris: baris, grid: g };
}

function gantiKode_(lama, kode) {
  var i = String(lama).indexOf('#');
  return kode + (i >= 0 ? String(lama).slice(i) : '');
}

// Pasang satu request ke satu draf. null = tanggalnya tidak cocok dengan draf ini.
function terapkanKe_(target, rec) {
  var labels = labelRentang_(bacaIso_(rec.dari), bacaIso_(rec.sampai));
  var info = target.info;
  for (var i = 0; i < labels.length; i++) {
    if (info.kolom[labels[i]] === undefined) return null;
  }
  var r = info.baris[rec.nama];
  if (r === undefined) return { status: 'Nama tidak ada di draf', asli: '' };
  var asli = [];
  labels.forEach(function (l) {
    var c = info.kolom[l];
    var lama = String(info.grid[r][c] == null ? '' : info.grid[r][c]);
    asli.push([l, lama]);
    var baru = gantiKode_(lama, rec.kode);
    target.sheet.getRange(r + 1, c + 1).setValue(baru).setBackground(WARNA_REQUEST_);
    info.grid[r][c] = baru;
  });
  return { status: 'Masuk draf (' + target.sheet.getName() + ')', asli: JSON.stringify(asli) };
}

function terapkanKeDraf_(ss, rec) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().indexOf(AWALAN_DRAF_) !== 0) continue;
    var info = petaDraf_(sheets[i]);
    if (!info) continue;
    var res = terapkanKe_({ sheet: sheets[i], info: info }, rec);
    if (res) return res;
  }
  return null;
}

// Dipanggil setelah draf dibuat/ditimpa dari Excel: pasang ulang semua request yang belum dibatalkan.
function terapkanSemuaRequest_(ss, sheet) {
  var sh = ss.getSheetByName(NAMA_REQUEST_);
  if (!sh) return 0;
  var info = petaDraf_(sheet);
  if (!info) return 0;
  var batas = new Date(hariIni_().getTime() - 45 * 86400000); // lewati request lama dari tahun lalu
  var n = 0;
  bacaRequest_(sh).forEach(function (r) {
    if (r.status === 'Batal') return;
    var sm = bacaIso_(r.sampai);
    if (!sm || sm < batas || !bacaIso_(r.dari)) return;
    var res = terapkanKe_({ sheet: sheet, info: info }, r);
    if (res) {
      tulisStatus_(sh, r.no, res);
      if (res.status.indexOf('Masuk draf') === 0) n++;
    }
  });
  return n;
}

var PIN_MAKS_GAGAL_ = 5;        // salah berturut-turut per perangkat sebelum perangkat itu dikunci
var PIN_MAKS_GLOBAL_ = 40;      // jaring pengaman semua perangkat (anti tebak dengan ganti-ganti id perangkat)
var PIN_DEV_ = '';              // id perangkat dari request yang sedang diproses
function pinDevKey_() {
  var d = String(PIN_DEV_ || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 40);
  return 'PIN_GAGAL_' + (d || 'anon');
}
function pinTerkunci_() {
  try {
    var c = CacheService.getScriptCache();
    if (Number(c.get(pinDevKey_()) || 0) >= PIN_MAKS_GAGAL_) return true;
    return Number(c.get('PIN_GAGAL_ALL') || 0) >= PIN_MAKS_GLOBAL_;
  } catch (e) { return false; }
}
// Benar bila PIN cocok. PIN salah dihitung per perangkat; 5 kali salah = perangkat itu ditolak 10 menit.
function pinValid_(pin) {
  var asli = PropertiesService.getScriptProperties().getProperty('IMPORT_PIN');
  if (!asli || !pin) return false;
  var c = null;
  try { c = CacheService.getScriptCache(); } catch (e) { c = null; }
  if (pinTerkunci_()) return false;
  var k = pinDevKey_();
  if (String(pin) === String(asli)) { if (c) c.remove(k); return true; }
  if (c) {
    c.put(k, String(Number(c.get(k) || 0) + 1), 600);
    c.put('PIN_GAGAL_ALL', String(Number(c.get('PIN_GAGAL_ALL') || 0) + 1), 600);
  }
  return false;
}

function jendelaRequest_() {
  var p = PropertiesService.getScriptProperties();
  var dari = p.getProperty(KUNCI_BUKA_) || '', sampai = p.getProperty(KUNCI_TUTUP_) || '';
  var d = bacaIso_(dari), s = bacaIso_(sampai), h = hariIni_();
  return { buka: !!(d && s && d <= h && h <= s), dari: d ? dari : '', sampai: s ? sampai : '' };
}

// ----- Tanggal yang ditutup untuk request (dipilih admin saat membuka request) -----
var KUNCI_TGL_TUTUP_ = 'REQ_TGL_TUTUP';

function liburDate_(dt) {
  var b = dt.getUTCMonth() + 1, d = dt.getUTCDate();
  var mmdd = (b < 10 ? '0' : '') + b + '-' + (d < 10 ? '0' : '') + d;
  var set = {};
  LIBUR_TETAP_.concat(liburTambahan_()).forEach(function (k) { set[k] = true; });
  return !!(set[mmdd] || set[dt.getUTCFullYear() + '-' + mmdd]);
}

// Daftar tanggal ISO yang ditutup. Bila admin belum pernah memilih, bawaannya hari libur di periode berikutnya.
function tglTutupRequest_() {
  var s = siklusBerikut_();
  var raw = PropertiesService.getScriptProperties().getProperty(KUNCI_TGL_TUTUP_);
  if (raw !== null && raw !== undefined) {
    try { var v = JSON.parse(raw); if (Array.isArray(v)) return v.filter(function (x) { var d = bacaIso_(x); return d && d >= s.awal && d <= s.akhir; }); } catch (e) {}
  }
  var out = [];
  for (var t = s.awal.getTime(); t <= s.akhir.getTime(); t += 86400000) {
    var dt = new Date(t);
    if (liburDate_(dt)) out.push(isoDari_(dt));
  }
  return out;
}

function statusRequest_() {
  var j = jendelaRequest_(), s = siklusBerikut_();
  return { ok: true, buka: j.buka, dari: j.dari, sampai: j.sampai, siklus: { awal: isoDari_(s.awal), akhir: isoDari_(s.akhir) }, tutupTgl: tglTutupRequest_() };
}

// ----- Notifikasi WhatsApp: request dibuka + pengingat 1 hari sebelum ditutup -----
// Memakai kirimViaFonnte_ dari file Notifikasi.gs (grup dan token yang sama dengan jadwal harian).
var KUNCI_NOTIF_BUKA_ = 'REQ_NOTIF_BUKA', KUNCI_NOTIF_INGAT_ = 'REQ_NOTIF_INGAT';

function tglIndo_(dt) { return dt.getUTCDate() + ' ' + NAMA_BULAN_ID_[dt.getUTCMonth()]; }

function kirimWA_(pesan) {
  if (typeof kirimViaFonnte_ !== 'function') return { success: false, error: 'file Notifikasi.gs belum ada di project ini' };
  return kirimViaFonnte_(pesan);
}

// Dipanggil trigger harian (jam 08.00) dan langsung setelah admin mengaktifkan request.
// Kirim sekali per jadwal buka: pesan "dibuka" saat sudah terbuka, pengingat sehari sebelum batas tutup.
function cekNotifRequest_() {
  var p = PropertiesService.getScriptProperties();
  var j = jendelaRequest_();
  if (!j.buka) return '';
  var kunci = j.dari + '|' + j.sampai, hasil = [];
  var d = bacaIso_(j.dari), s = bacaIso_(j.sampai), h = hariIni_();
  if (p.getProperty(KUNCI_NOTIF_BUKA_) !== kunci) {
    var siklus = siklusBerikut_();
    var pesan = '📢 *REQUEST JADWAL SUDAH DIBUKA*\n\n' +
      'Dibuka: ' + tglIndo_(d) + '\n' +
      'Batas tutup: ' + tglIndo_(s) + ' (setelah itu form terkunci)\n\n' +
      'Silakan kirim request Off / Cuti / shift di webapp jadwal untuk periode ' + tglIndo_(siklus.awal) + ' – ' + tglIndo_(siklus.akhir) + '.';
    var r = kirimWA_(pesan);
    if (r.success) { p.setProperty(KUNCI_NOTIF_BUKA_, kunci); hasil.push('Notifikasi WhatsApp "request dibuka" terkirim ke grup.'); }
    else hasil.push('Notifikasi WhatsApp gagal dikirim: ' + r.error + '.');
  }
  var besokTutup = s.getTime() - 86400000 === h.getTime();
  if (besokTutup && d < s && p.getProperty(KUNCI_NOTIF_INGAT_) !== kunci) {
    var r2 = kirimWA_('⏰ *PENGINGAT REQUEST JADWAL*\n\nRequest ditutup BESOK (' + tglIndo_(s) + '). Yang belum kirim request, segera kirim hari ini.');
    if (r2.success) { p.setProperty(KUNCI_NOTIF_INGAT_, kunci); hasil.push('Pengingat tutup terkirim ke grup.'); }
    else hasil.push('Pengingat WhatsApp gagal dikirim: ' + r2.error + '.');
  }
  return hasil.join(' ');
}

// Fungsi untuk trigger waktu (pakai kunci supaya tidak bentrok dengan doPost).
function cekNotifRequest() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try { var m = cekNotifRequest_(); if (m) Logger.log(m); } finally { lock.releaseLock(); }
}

// Pasang trigger harian jam 08.00 WIB bila belum ada (aman dipanggil berulang).
function pasangTriggerRequest_() {
  try {
    var ada = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'cekNotifRequest'; });
    if (!ada) ScriptApp.newTrigger('cekNotifRequest').timeBased().everyDays(1).atHour(8).inTimezone(IMP_TZ_).create();
    return true;
  } catch (e) { return false; }
}

// Admin: atur tanggal buka dan tutup. Kosongkan keduanya untuk menutup sekarang.
function aturRequest_(req) {
  var p = PropertiesService.getScriptProperties();
  var dari = String(req.dari || '').trim(), sampai = String(req.sampai || '').trim();
  if (!dari && !sampai) {
    p.deleteProperty(KUNCI_BUKA_);
    p.deleteProperty(KUNCI_TUTUP_);
    p.deleteProperty(KUNCI_NOTIF_BUKA_);
    p.deleteProperty(KUNCI_NOTIF_INGAT_);
    return { ok: true, buka: false, dari: '', sampai: '', msg: 'Request ditutup. Tab Request tetap terlihat tapi form terkunci untuk staff.' };
  }
  var d = bacaIso_(dari), s = bacaIso_(sampai);
  if (!d || !s) return { ok: false, msg: 'Isi tanggal buka dan tanggal tutup.' };
  if (s < d) return { ok: false, msg: 'Tanggal tutup tidak boleh sebelum tanggal buka.' };
  if (s < hariIni_()) return { ok: false, msg: 'Tanggal tutup sudah lewat.' };
  var catatTutup = '';
  if (Array.isArray(req.tutup)) {
    var sk = siklusBerikut_(), ok = [];
    for (var i = 0; i < req.tutup.length; i++) {
      var dd = bacaIso_(String(req.tutup[i]));
      if (!dd || dd < sk.awal || dd > sk.akhir) return { ok: false, msg: 'Tanggal tertutup harus di periode berikutnya (' + labelHari_(sk.awal) + ' s.d. ' + labelHari_(sk.akhir) + ').' };
      var iso = isoDari_(dd);
      if (ok.indexOf(iso) < 0) ok.push(iso);
    }
    p.setProperty(KUNCI_TGL_TUTUP_, JSON.stringify(ok));
    catatTutup = ok.length ? ' ' + ok.length + ' tanggal ditutup untuk request.' : ' Semua tanggal terbuka untuk request.';
  }
  p.setProperty(KUNCI_BUKA_, dari);
  p.setProperty(KUNCI_TUTUP_, sampai);
  var j = jendelaRequest_();
  var trg = pasangTriggerRequest_();
  var notif = cekNotifRequest_();
  if (!notif) notif = j.buka ? 'Notifikasi untuk jadwal ini sudah pernah dikirim.' : 'Notifikasi WhatsApp otomatis terkirim ke grup pada tanggal buka (sekitar jam 08.00)' + (trg ? '.' : ', tapi trigger belum bisa dipasang otomatis: jalankan cekNotifRequest sekali dari editor.');
  return {
    ok: true, buka: j.buka, dari: dari, sampai: sampai, tutupTgl: tglTutupRequest_(),
    msg: 'Jadwal request disimpan: ' + dari + ' s.d. ' + sampai + '. ' + (j.buka ? 'Sekarang DIBUKA untuk staff.' : 'Belum dibuka, otomatis terbuka mulai ' + dari + '.') + catatTutup + ' ' + notif
  };
}

function terimaRequest_(req) {
  if (!jendelaRequest_().buka) return { ok: false, msg: 'Request sedang ditutup.' };
  if (req && req.hari && req.hari.length) return terimaRequestPola_(req);
  var v = validasiRequest_(req);
  if (v.err) return { ok: false, msg: v.err };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!namaDikenal_(ss)[v.nama]) return { ok: false, msg: 'Nama "' + v.nama + '" tidak ditemukan di jadwal.' };

  // tanggal yang ditutup admin dilewati otomatis; sisanya disimpan per rentang yang bersambung
  var tutup = {};
  tglTutupRequest_().forEach(function (x) { tutup[x] = true; });
  var penuh = {}, ketPenuh = '';
  if (v.jenis === 'OFF' || v.jenis === 'CUTI') {
    var kp = tanggalPenuh_(ss, v);
    penuh = kp.penuh; ketPenuh = kp.ket;
  }
  var runs = [], cur = null, dilewati = [], dilewatiPenuh = [];
  for (var t = v.dari.getTime(); t <= v.sampai.getTime(); t += 86400000) {
    var dt = new Date(t);
    if (tutup[isoDari_(dt)]) { dilewati.push(labelHari_(dt)); cur = null; continue; }
    if (penuh[isoDari_(dt)]) { dilewatiPenuh.push(labelHari_(dt)); cur = null; continue; }
    if (!cur) { cur = { dari: dt, sampai: dt }; runs.push(cur); } else cur.sampai = dt;
  }
  if (!runs.length) {
    var alasan = [];
    if (dilewati.length) alasan.push('Tanggal ' + dilewati.join(', ') + ' ditutup untuk request.');
    if (dilewatiPenuh.length) alasan.push('Tanggal ' + dilewatiPenuh.join(', ') + ' sudah penuh (' + ketPenuh + ').');
    return { ok: false, msg: alasan.join(' ') + ' Pilih tanggal lain.' };
  }
  var pesan = [], berhasil = false;
  runs.forEach(function (r) {
    var v2 = { nama: v.nama, jenis: v.jenis, kode: v.kode, dari: r.dari, sampai: r.sampai, hari: Math.round((r.sampai - r.dari) / 86400000) + 1 };
    var h = simpanRequestSatu_(ss, v2);
    if (h.ok) berhasil = true;
    pesan.push(h.msg);
  });
  if (dilewati.length) pesan.push('Tanggal ' + dilewati.join(', ') + ' dilewati karena ditutup untuk request.');
  if (dilewatiPenuh.length) pesan.push('Tanggal ' + dilewatiPenuh.join(', ') + ' dilewati karena sudah penuh (' + ketPenuh + ').');
  return { ok: berhasil, msg: pesan.join(' ') };
}

// ===== Request Off berulang tiap hari-dalam-minggu (mis. setiap Selasa) =====
var NAMA_HARI_PANJANG_ = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
function terimaRequestPola_(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var nama = String(req.nama || '').trim().toUpperCase();
  if (!nama || nama.length > 40) return { ok: false, msg: 'Pilih nama dulu.' };
  if (String(req.jenis || '').toUpperCase() !== 'OFF') return { ok: false, msg: 'Pola mingguan hanya untuk Off.' };
  var set = {}, hariDipilih = [];
  (req.hari || []).forEach(function (h) {
    h = Number(h);
    if (h >= 1 && h <= 7 && !set[h % 7]) { set[h % 7] = true; hariDipilih.push(h % 7); }
  });
  if (!hariDipilih.length) return { ok: false, msg: 'Pilih hari yang valid.' };
  if (hariDipilih.length > MAKS_HARI_POLA_) return { ok: false, msg: 'Maksimal ' + MAKS_HARI_POLA_ + ' hari dalam satu request.' };
  hariDipilih.sort(function (a, b) { return ((a + 6) % 7) - ((b + 6) % 7); });
  var s = siklusBerikut_();
  var dari = req.dari ? bacaIso_(req.dari) : s.awal, sampai = req.sampai ? bacaIso_(req.sampai) : s.akhir;
  if (!dari || !sampai) return { ok: false, msg: 'Tanggal tidak valid.' };
  if (sampai < dari) return { ok: false, msg: 'Tanggal selesai tidak boleh sebelum tanggal mulai.' };
  if (dari < s.awal || sampai > s.akhir) {
    return { ok: false, msg: 'Request hanya untuk periode berikutnya: ' + labelHari_(s.awal) + ' s.d. ' + labelHari_(s.akhir) + '.' };
  }
  if (!namaDikenal_(ss)[nama]) return { ok: false, msg: 'Nama "' + nama + '" tidak ditemukan di jadwal.' };

  var tutup = {};
  tglTutupRequest_().forEach(function (x) { tutup[x] = true; });
  var kp = tanggalPenuh_(ss, { nama: nama, jenis: 'OFF', kode: 'X', dari: dari, sampai: sampai });
  var runs = [], cur = null, dilewati = [], dilewatiPenuh = [], cocok = 0;
  for (var t = dari.getTime(); t <= sampai.getTime(); t += 86400000) {
    var dt = new Date(t), iso = isoDari_(dt);
    if (!set[new Date(iso + 'T00:00:00Z').getUTCDay()]) { cur = null; continue; }
    cocok++;
    if (tutup[iso]) { dilewati.push(labelHari_(dt)); cur = null; continue; }
    if (kp.penuh[iso]) { dilewatiPenuh.push(labelHari_(dt)); cur = null; continue; }
    if (!cur) { cur = { dari: dt, sampai: dt }; runs.push(cur); } else cur.sampai = dt;
  }
  var label = hariDipilih.map(function (h) { return NAMA_HARI_PANJANG_[h]; }).join(' & ');
  if (!cocok) return { ok: false, msg: 'Tidak ada hari ' + label + ' di rentang itu.' };
  var pesan = [], ok = 0, tersimpan = [], gagal = [];
  runs.forEach(function (r) {
    var v2 = { nama: nama, jenis: 'OFF', kode: 'X', dari: r.dari, sampai: r.sampai, hari: Math.round((r.sampai - r.dari) / 86400000) + 1 };
    var h = simpanRequestSatu_(ss, v2);
    if (h.ok) { ok++; tersimpan.push(labelHari_(r.dari) + (r.dari.getTime() === r.sampai.getTime() ? '' : ' s.d. ' + labelHari_(r.sampai))); }
    else gagal.push(h.msg);
  });
  if (!ok) {
    var alasan = gagal.slice(0, 2);
    if (dilewati.length) alasan.push('Tanggal ' + dilewati.join(', ') + ' ditutup untuk request.');
    if (dilewatiPenuh.length) alasan.push('Tanggal ' + dilewatiPenuh.join(', ') + ' sudah penuh (' + kp.ket + ').');
    return { ok: false, msg: 'Tidak ada tanggal yang bisa disimpan. ' + alasan.join(' ') };
  }
  pesan.push('Off tiap ' + label + ' untuk ' + nama + ' tersimpan: ' + tersimpan.join(', ') + '.');
  if (dilewati.length) pesan.push('Dilewati karena ditutup: ' + dilewati.join(', ') + '.');
  if (dilewatiPenuh.length) pesan.push('Dilewati karena sudah penuh (' + kp.ket + '): ' + dilewatiPenuh.join(', ') + '.');
  if (gagal.length) pesan.push(gagal.length + ' tanggal tidak tersimpan: ' + gagal[0]);
  return { ok: true, msg: pesan.join(' ') };
}

function simpanRequestSatu_(ss, v) {
  var sh = sheetRequest_(ss);
  var baris = bacaRequest_(sh);
  if (baris.length >= MAKS_BARIS_REQUEST_) return { ok: false, msg: 'Daftar request penuh. Hubungi admin.' };

  var dariS = isoDari_(v.dari), sampaiS = isoDari_(v.sampai);
  var s = siklusBerikut_(), perOrang = 0;
  for (var i = 0; i < baris.length; i++) {
    var r = baris[i];
    if (r.status === 'Batal' || r.nama !== v.nama) continue;
    if (r.dari === dariS && r.sampai === sampaiS && r.kode === v.kode) return { ok: false, msg: 'Request yang sama sudah ada.' };
    var d = bacaIso_(r.dari), d2 = bacaIso_(r.sampai);
    if (d && d2 && d <= v.sampai && d2 >= v.dari) {
      return { ok: false, msg: v.nama + ' sudah punya request ' + r.kode + ' di ' + labelHari_(d) + (r.dari === r.sampai ? '' : ' s.d. ' + labelHari_(d2)) + ', tanggalnya bertabrakan. Hubungi admin untuk membatalkannya dulu.' };
    }
    if (d && d >= s.awal && d <= s.akhir) perOrang++;
  }
  if (perOrang >= MAKS_REQUEST_PER_ORANG_) {
    return { ok: false, msg: v.nama + ' sudah punya ' + MAKS_REQUEST_PER_ORANG_ + ' request di periode ini. Hubungi admin untuk menambah.' };
  }

  var no = sh.getLastRow() + 1;
  var rg = sh.getRange(no, 1, 1, KOLOM_REQUEST_.length);
  rg.setNumberFormat('@');
  rg.setValues([[Utilities.formatDate(new Date(), IMP_TZ_, 'yyyy-MM-dd HH:mm'), v.nama, v.jenis, v.kode, dariS, sampaiS, 'Menunggu draf', '']]);

  var hasil = terapkanKeDraf_(ss, { nama: v.nama, kode: v.kode, dari: dariS, sampai: sampaiS });
  if (hasil) tulisStatus_(sh, no, hasil);

  var apa = (v.jenis === 'CUTI' ? 'Cuti' : v.jenis === 'OFF' ? 'Off' : 'Shift ' + v.jenis) + ' ' + (dariS === sampaiS ? labelHari_(v.dari) : labelHari_(v.dari) + ' s.d. ' + labelHari_(v.sampai));
  var msg;
  if (hasil && hasil.status.indexOf('Masuk draf') === 0) msg = 'Request ' + v.nama + ' (' + apa + ') tersimpan dan sudah masuk draf.';
  else if (hasil) msg = 'Request tersimpan, tapi nama ' + v.nama + ' belum ada di draf periode itu.';
  else msg = 'Request ' + v.nama + ' (' + apa + ') tersimpan. Draf periodenya belum dibuat; otomatis masuk begitu draf dibuat.';
  return { ok: true, msg: msg };
}

function daftarRequest_(req) {
  var j = jendelaRequest_();
  var admin = pinValid_(req && req.pin);
  var s = siklusBerikut_();
  var hasil = { ok: true, buka: j.buka, dari: j.dari, sampai: j.sampai, admin: admin, siklus: { awal: isoDari_(s.awal), akhir: isoDari_(s.akhir) }, tutupTgl: tglTutupRequest_(), list: [] };
  if (!j.buka && !admin) return hasil; // ditutup: staff hanya melihat tab terkunci, tanpa daftar
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(NAMA_REQUEST_);
  var list = [];
  if (sh) {
    var hari = hariIni_();
    bacaRequest_(sh).forEach(function (r) {
      if (r.status === 'Batal') return;
      var sm = bacaIso_(r.sampai);
      if (!sm || sm < hari) return;
      var st = r.status, m = /^Masuk draf \((.*)\)$/.exec(r.status);
      if (m) st = ss.getSheetByName(m[1]) ? 'Masuk draf' : 'Sudah aktif';
      list.push({ no: r.no, nama: r.nama, jenis: r.jenis, dari: r.dari, sampai: r.sampai, status: st });
    });
  }
  list.sort(function (a, b) { return a.dari < b.dari ? -1 : a.dari > b.dari ? 1 : a.nama < b.nama ? -1 : 1; });
  hasil.list = list.slice(0, 200);
  return hasil;
}

function batalRequest_(no) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  no = Math.floor(Number(no));
  var sh = ss.getSheetByName(NAMA_REQUEST_);
  if (!sh || !(no >= 2) || no > sh.getLastRow()) return { ok: false, msg: 'Request tidak ditemukan.' };
  var rec = bacaRequest_(sh).filter(function (r) { return r.no === no; })[0];
  if (!rec) return { ok: false, msg: 'Request tidak ditemukan.' };
  if (rec.status === 'Batal') return { ok: false, msg: 'Request ini sudah dibatalkan.' };

  var pesan = '';
  var m = /^Masuk draf \((.*)\)$/.exec(rec.status);
  if (m) {
    var draf = ss.getSheetByName(m[1]);
    if (draf) {
      var info = petaDraf_(draf), r = info ? info.baris[rec.nama] : undefined;
      var asli = [];
      try { asli = JSON.parse(rec.asli || '[]'); } catch (e) {}
      if (info && r !== undefined) {
        asli.forEach(function (p) {
          var c = info.kolom[p[0]];
          if (c !== undefined) draf.getRange(r + 1, c + 1).setValue(p[1]).setBackground(null); // warna dihapus
        });
        pesan = ' Jadwal di draf dikembalikan seperti semula.';
      }
    } else {
      pesan = ' Draf sudah diaktifkan, jadi jadwal di Sheet1 tidak diubah. Ubah manual kalau perlu.';
    }
  }
  tulisStatus_(sh, no, { status: 'Batal', asli: rec.asli });
  return { ok: true, msg: 'Request ' + rec.nama + ' dibatalkan.' + pesan };
}


// ============================================================
// REKAP HARI MASUK STAFF PPM (batas 15 hari per BULAN KALENDER)
// Periode jadwal 21-20 memotong dua bulan, jadi tanggal 1-20 dibaca dari
// jadwal berjalan (Sheet1) dan tanggal 21-akhir bulan dari tab draf periode
// berikutnya. Tanggal yang belum ada jadwalnya dihitung "belum dijadwal".
// ============================================================
var PPM_NAMA_DEFAULT_ = ['ARKA', 'BAHRI', 'ZAHRA', 'NAZRIL', 'ATIN', 'BOY', 'WYNDI', 'MULAN', 'VIGO', 'DILA', 'JINGGA'];
var PPM_MAKS_ = 15;       // batas hari masuk per bulan
var PPM_KUNING_ = 13;     // mulai peringatan kuning
var PPM_KODE_KERJA_ = { CF: 1, CG: 1, EF: 1, EG: 1, CK: 1, CL: 1, DN: 1, FP: 1, CP: 1, CI: 1 };
var NAMA_REKAP_PPM_ = 'Rekap PPM';
var NAMA_BULAN_ID_ = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];

// Daftar nama bisa diganti lewat Script Properties: PPM_NAMA = ARKA, BAHRI, ...
function namaPPM_() {
  var v = PropertiesService.getScriptProperties().getProperty('PPM_NAMA');
  if (!v) { // kalau tab "Staf Jadwal" ada, ikuti kolom Status = PPM
    var shStaf = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NAMA_STAF_);
    if (shStaf && shStaf.getLastRow() > 1) {
      var dariStaf = bacaStaf_(shStaf).filter(function (x) { return x.status === 'PPM'; }).map(function (x) { return x.nama; });
      if (dariStaf.length) return dariStaf;
    }
  }
  var arr = v ? String(v).split(/[,;\n]/) : PPM_NAMA_DEFAULT_;
  var out = [], seen = {};
  arr.forEach(function (n) {
    n = String(n).trim().toUpperCase();
    if (n && !seen[n]) { seen[n] = 1; out.push(n); }
  });
  return out;
}

// Kode dasar sebuah sel: buang catatan (#...) dan tujuan backup (>...).
function kodeDasar_(v) {
  var t = String(v == null ? '' : v).toUpperCase();
  var i = t.indexOf('#'); if (i >= 0) t = t.slice(0, i);
  i = t.indexOf('>'); if (i >= 0) t = t.slice(0, i);
  return t.trim();
}

function tahunBulanValid_(tahun, bulan) {
  var t = Number(tahun), b = Number(bulan);
  if (!(t >= 2000 && t <= 2100) || !(b >= 1 && b <= 12) || t % 1 || b % 1) return null;
  return { tahun: t, bulan: b };
}

// Urutan sumber: jadwal berjalan, lalu draf, lalu arsip (arsip hanya bila tahun di namanya cocok).
function sumberJadwalPPM_(ss, tahun) {
  var list = [];
  var s1 = cariSheet1_(ss);
  if (s1) list.push({ sheet: s1, jenis: 'J', nama: s1.getName() });
  ss.getSheets().forEach(function (sh) {
    var n = sh.getName();
    if (n.indexOf(AWALAN_DRAF_) === 0) list.push({ sheet: sh, jenis: 'D', nama: n });
  });
  ss.getSheets().forEach(function (sh) {
    var n = sh.getName();
    if (n.indexOf('Arsip ') === 0 && new RegExp('\\b' + tahun + '\\s*$').test(n)) list.push({ sheet: sh, jenis: 'A', nama: n });
  });
  return list;
}

// Label tanggal di header bisa "1-Dec", "01-Dec", "1 Des", dst. Dinormalkan jadi "tanggal|bulan" (bulan 1-12).
var BULAN_ALIAS_ = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, mei: 5, jun: 6, jul: 7, aug: 8, agu: 8, agt: 8, sep: 9, oct: 10, okt: 10, nov: 11, dec: 12, des: 12 };
function petaTanggalPPM_(kolom) {
  var out = {};
  Object.keys(kolom).forEach(function (label) {
    var m = /^\s*(\d{1,2})\s*[-\/. ]\s*([A-Za-z]{3,})/.exec(String(label));
    if (!m) return;
    var bln = BULAN_ALIAS_[m[2].slice(0, 3).toLowerCase()];
    if (!bln) return;
    var key = (+m[1]) + '|' + bln;
    if (out[key] === undefined) out[key] = kolom[label];
  });
  return out;
}

function timPerNama_(grid) {
  var peta = {}, tim = '';
  for (var r = 0; r < grid.length; r++) {
    var a = String(grid[r][0]).trim();
    var up = a.toUpperCase();
    if (/^TIM\s/.test(up)) { tim = a.replace(/^TIM\s+/i, '').trim(); continue; }
    if (!up || up === 'NAMA') continue;
    if (peta[up] === undefined) peta[up] = tim;
  }
  return peta;
}

function rekapPPM_(tahun, bulan) {
  var tb = tahunBulanValid_(tahun, bulan);
  if (!tb) return { ok: false, msg: 'Tahun/bulan tidak valid.' };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var nama = namaPPM_();
  var jumlahHari = new Date(Date.UTC(tb.tahun, tb.bulan, 0)).getUTCDate();
  var sumber = sumberJadwalPPM_(ss, tb.tahun);

  var orang = nama.map(function (n) {
    var kode = [], dari = [];
    for (var d = 0; d < jumlahHari; d++) { kode.push(null); dari.push(''); }
    return { nama: n, tim: '', kode: kode, dari: dari };
  });
  var dipakai = {};

  sumber.forEach(function (src) {
    var peta = petaDraf_(src.sheet);
    if (!peta) return;
    var tim = timPerNama_(peta.grid);
    var kolTgl = petaTanggalPPM_(peta.kolom);
    for (var d = 1; d <= jumlahHari; d++) {
      var kol = kolTgl[d + '|' + tb.bulan];
      if (kol === undefined) continue;
      orang.forEach(function (o) {
        if (o.kode[d - 1] !== null) return; // sumber berprioritas lebih tinggi sudah mengisi
        var br = peta.baris[o.nama];
        if (br === undefined) return;
        var v = String(peta.grid[br][kol] == null ? '' : peta.grid[br][kol]).trim();
        if (!v) return;
        o.kode[d - 1] = v.toUpperCase();
        o.dari[d - 1] = src.jenis;
        if (!o.tim && tim[o.nama]) o.tim = tim[o.nama];
        dipakai[src.nama] = 1;
      });
    }
  });

  var maks = PPM_MAKS_, kuning = PPM_KUNING_;
  var hasil = orang.map(function (o) {
    var masuk = 0, belum = 0;
    o.kode.forEach(function (k) {
      if (k === null) belum++;
      else if (PPM_KODE_KERJA_[kodeDasar_(k)]) masuk++;
    });
    var level = masuk >= maks ? 'merah' : (masuk >= kuning ? 'kuning' : 'ok');
    var ditemukan = o.kode.some(function (k) { return k !== null; });
    return {
      nama: o.nama, tim: o.tim, kode: o.kode.map(function (k) { return k === null ? '' : k; }), dari: o.dari,
      masuk: masuk, belum: belum, sisa: maks - masuk,
      // masuk + hari yang belum dijadwal = batas atas jika semua hari kosong dijadikan masuk
      level: level, ada: ditemukan
    };
  });

  return {
    ok: true, tahun: tb.tahun, bulan: tb.bulan, namaBulan: NAMA_BULAN_ID_[tb.bulan - 1],
    jumlahHari: jumlahHari, maks: maks, kuning: kuning, orang: hasil,
    sumber: Object.keys(dipakai)
  };
}

// ---------- TULIS TAB "Rekap PPM" DI SPREADSHEET ----------
function tulisRekapPPM_(tahun, bulan) {
  var r = rekapPPM_(tahun, bulan);
  if (!r.ok) return r;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // satu tab per bulan supaya rekap bulan lain tidak tertimpa; menjalankan ulang bulan yang sama memperbarui tabnya
  var namaTab = NAMA_REKAP_PPM_ + ' ' + r.namaBulan + ' ' + r.tahun;
  var sh = ss.getSheetByName(namaTab) || ss.insertSheet(namaTab);
  sh.clear();
  sh.clearFormats();

  var n = r.jumlahHari;
  var judul = 'REKAP HARI MASUK STAFF PPM — ' + r.namaBulan.toUpperCase() + ' ' + r.tahun + ' (batas ' + r.maks + ' hari per bulan)';
  var kepala = ['Nama', 'Tim'];
  for (var d = 1; d <= n; d++) kepala.push(d);
  kepala.push('Masuk', 'Belum dijadwal', 'Sisa jatah', 'Status');

  var baris = r.orang.map(function (o) {
    var row = [o.nama, o.tim];
    o.kode.forEach(function (k) { row.push(k); });
    var st = !o.ada ? 'Belum ada jadwal' : (o.level === 'merah' ? (o.masuk > r.maks ? 'MELEBIHI BATAS' : 'BATAS TERCAPAI') : (o.level === 'kuning' ? 'Hampir batas' : 'Aman'));
    row.push(o.masuk, o.belum, o.sisa, st);
    return row;
  });

  var lebar = kepala.length;
  sh.getRange(1, 1).setValue(judul).setFontWeight('bold').setFontSize(12);
  sh.getRange(2, 1).setValue('Kuning mulai ' + r.kuning + ' hari, merah saat ' + r.maks + ' hari atau lebih. Tanggal 1-20 dari jadwal berjalan, tanggal 21 dst dari draf periode berikutnya. Dibuat otomatis, jangan diisi manual.').setFontColor('#666666');
  sh.getRange(4, 1, 1, lebar).setValues([kepala]).setFontWeight('bold').setBackground('#2d3e50').setFontColor('#ffffff').setHorizontalAlignment('center');
  if (baris.length) {
    var area = sh.getRange(5, 1, baris.length, lebar);
    area.setValues(baris).setHorizontalAlignment('center');
    sh.getRange(5, 1, baris.length, 2).setHorizontalAlignment('left');
    for (var i = 0; i < r.orang.length; i++) {
      var o = r.orang[i];
      for (var j = 0; j < n; j++) {
        var k = o.kode[j];
        var c = sh.getRange(5 + i, 3 + j);
        if (k === '') c.setBackground('#f3f3f3');
        else if (PPM_KODE_KERJA_[kodeDasar_(k)]) c.setBackground('#cfe2ff');
        else if (kodeDasar_(k) === 'AL') c.setBackground('#d9ead3');
      }
      var warna = o.level === 'merah' ? '#f4b6b6' : (o.level === 'kuning' ? '#ffe599' : '#d9ead3');
      sh.getRange(5 + i, 3 + n, 1, 4).setBackground(o.ada ? warna : '#eeeeee').setFontWeight('bold');
    }
  }
  sh.setFrozenRows(4); sh.setFrozenColumns(2);
  sh.setColumnWidth(1, 110);
  for (var c2 = 3; c2 <= 2 + n; c2++) sh.setColumnWidth(c2, 38);
  sh.setColumnWidths(3 + n, 4, 100);
  return { ok: true, msg: 'Tab "' + namaTab + '" diperbarui. Rekap bulan lain tidak tertimpa.', sheet: namaTab };
}

// Bisa dijalankan dari menu Sheet / editor: rekap bulan ini (zona Asia/Jakarta).
function rekapPPMSekarang() {
  var h = hariIni_();
  var r = tulisRekapPPM_(h.getUTCFullYear(), h.getUTCMonth() + 1);
  try { SpreadsheetApp.getActiveSpreadsheet().toast(r.msg || 'Selesai', 'Rekap PPM', 5); } catch (e) {}
  return r;
}


// ============================================================
// JADWAL OTOMATIS (draf periode berikutnya)
// Aturan: PKL Jumat-Minggu shift tetap maks 12 hari/bulan; PPM maks 15 hari/bulan;
// kontrak & magang punya jumlah Off tetap (4/5) per periode; magang harus ada pendamping;
// tiap shift tiap tim mengikuti kebutuhan periode sebelumnya; malam tidak langsung pagi;
// libur dan kerja beruntun dijaga merata; request staff selalu dipakai.
// Hasilnya selalu berupa DRAF, Sheet1 tidak berubah sampai kamu klik Aktifkan.
// ============================================================
var NAMA_STAF_ = 'Staf Jadwal';
var STATUS_SEED_ = {
  WYNDA: 'KONTRAK', YOHAN: 'KONTRAK', SUCI: 'KONTRAK', ACA: 'MAGANG', ARKA: 'PPM', ALISHA: 'PKL',
  BAHRI: 'PPM', ZAHRA: 'PPM', NAZRIL: 'PPM', ALSA: 'MAGANG', ATIN: 'PPM', ANISA: 'PKL',
  BOY: 'PPM', WYNDI: 'PPM', MULAN: 'PPM', ALINTA: 'PKL',
  ASHILA: 'KONTRAK', VIGO: 'PPM', DILA: 'PPM', GEISYA: 'PKL', ALFARIDA: 'MAGANG'
};
var GRUP_KODE_ = { CF: 'P', CG: 'P', EF: 'P', EG: 'P', CK: 'S', CL: 'S', DN: 'M', FP: 'M', CP: 'M', CI: 'P' };
var KODE_GRUP_DEFAULT_ = { P: 'CF', S: 'CK', M: 'DN' };
var PKL_MAKS_BULAN_ = 12;
var PKL_KODE_BOLEH_ = { CF: 1, CG: 1, CK: 1 };   // PKL hanya CF, CG, CK (tanpa jam pendek)
var KM_KODE_BIASA_ = { P: ['CF', 'CG'], M: ['DN'] };            // kontrak & magang: pagi atau DN/FP, tidak boleh CK/CL
// Dua orang yang tidak boleh satu shift di hari yang sama (nama diawali tulisan ini; ejaan alternatif disertakan).
var PASANGAN_BEDA_SHIFT_ = [['ASHILA', 'ASHILLA'], ['ALFARIDA', 'ALFRIDA']];
var KODE_PENDEK_ = { P: ['EG'], M: ['FP'] };                    // jam pendek kontrak/magang: EG (pagi) dan FP (siang)
var MAKS_BERUNTUN_ = 7;

function statusNorm_(v) {
  var t = String(v || '').toUpperCase();
  if (/PKL|KELAS|INDUSTRI/.test(t)) return 'PKL';
  if (/MAGANG/.test(t)) return 'MAGANG';
  if (/PPM/.test(t)) return 'PPM';
  return 'KONTRAK';
}
function timNorm_(t) { return String(t || '').replace(/^TIM\s+/i, '').trim().toUpperCase(); }
function grupDari_(kode) { return GRUP_KODE_[kodeDasar_(kode)] || null; }
function sedangKerja_(kode) { return !!grupDari_(kode); }
function hariKe_(dt) { return (dt.getUTCDay() + 6) % 7; } // 0=Senin ... 6=Minggu

function bacaStaf_(sh) {
  var g = sh.getDataRange().getDisplayValues(), out = [];
  for (var i = 1; i < g.length; i++) {
    var nama = String(g[i][0] || '').trim().toUpperCase();
    if (!nama) continue;
    out.push({ nama: nama, tim: String(g[i][1] || '').trim(), status: statusNorm_(g[i][2]), shift: String(g[i][3] || '').trim().toUpperCase() });
  }
  return out;
}

// Pastikan tab "Staf Jadwal" ada dan memuat semua nama di jadwal berjalan. Mengembalikan daftar staf.
function siapkanStaf_(ss, ref) {
  var sh = ss.getSheetByName(NAMA_STAF_);
  var baris = [], baru = [], tabBaru = !sh;
  var urutTim = Object.keys(ref.teams);
  var dikenal = {};
  if (!sh) {
    sh = ss.insertSheet(NAMA_STAF_, ss.getNumSheets());
    sh.getRange(1, 1, 1, 4).setValues([['Nama', 'Tim', 'Status', 'Shift tetap (khusus PKL, kosongkan = ikuti periode lalu)']]).setFontWeight('bold').setBackground('#fff0b8');
    sh.getRange(1, 6).setValue('Status: KONTRAK, MAGANG, PPM, atau PKL. Tab ini dipakai jadwal otomatis. Orang baru di jadwal ditambahkan otomatis sebagai KONTRAK, silakan ubah.').setFontColor('#666666');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 140); sh.setColumnWidth(4, 260);
  } else {
    bacaStaf_(sh).forEach(function (x) { dikenal[x.nama] = true; });
  }
  urutTim.forEach(function (tk) {
    Object.keys(ref.teams[tk]).forEach(function (nm) {
      var N = String(nm).trim().toUpperCase();
      if (dikenal[N]) return;
      dikenal[N] = true;
      baris.push([N, timNorm_(tk), STATUS_SEED_[N] || 'KONTRAK', '']);
      baru.push(N);
    });
  });
  if (baris.length) {
    var mulai = Math.max(sh.getLastRow(), 1) + 1;
    var r = sh.getRange(mulai, 1, baris.length, 4);
    r.setNumberFormat('@'); r.setValues(baris);
  }
  var daftar = bacaStaf_(sh);
  // Tim kosong: isi dari jadwal berjalan
  var timDari = {};
  urutTim.forEach(function (tk) { Object.keys(ref.teams[tk]).forEach(function (nm) { timDari[String(nm).trim().toUpperCase()] = timNorm_(tk); }); });
  daftar.forEach(function (x) { if (!x.tim) x.tim = timDari[x.nama] || ''; });
  return { daftar: daftar, baru: tabBaru ? [] : baru, tabBaru: tabBaru, urutTim: urutTim.map(timNorm_) };
}

function siapkanStafAksi_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s1 = cariSheet1_(ss);
  if (!s1 || !s1.getLastRow()) return { ok: false, msg: 'Sheet1 kosong, belum ada jadwal berjalan.' };
  var ref = parseJadwalImp_(s1.getDataRange().getDisplayValues());
  if (!ref) return { ok: false, msg: 'Jadwal di Sheet1 tidak terbaca.' };
  var r = siapkanStaf_(ss, ref);
  var kb = siapkanKebutuhan_(ss, r.urutTim);
  var hit = { KONTRAK: 0, MAGANG: 0, PPM: 0, PKL: 0 };
  r.daftar.forEach(function (x) { hit[x.status]++; });
  return {
    ok: true,
    msg: 'Tab "' + NAMA_STAF_ + '" siap: ' + r.daftar.length + ' orang (Kontrak ' + hit.KONTRAK + ', Magang ' + hit.MAGANG + ', PPM ' + hit.PPM + ', PKL ' + hit.PKL + ').' +
      (r.baru.length ? ' Baru ditambahkan: ' + r.baru.join(', ') + '.' : '') + ' Periksa kolom Status di tab itu sebelum membuat jadwal.' +
      ' Tab "' + NAMA_KEBUTUHAN_ + '" ' + (kb.dibuat ? 'baru dibuat' : 'sudah ada') + ' (jumlah orang per shift tiap tim).' +
      (kb.tanpa.length ? ' Tim yang belum ada di tab itu: ' + kb.tanpa.join(', ') + '.' : '')
  };
}

function labelKeBulanTgl_(label) {
  var m = /^\s*(\d{1,2})\s*[-\/. ]\s*([A-Za-z]{3,})/.exec(String(label));
  if (!m) return null;
  var b = BULAN_ALIAS_[m[2].slice(0, 3).toLowerCase()];
  return b ? { d: +m[1], m: b } : null;
}

// ----- Tab "Kebutuhan Shift": jumlah orang per shift tiap tim (bisa diubah di Sheet) -----
// Pagi = CF/CG/EF/EG/CI, Middle = CK/CL, Siang = DN/FP/CP. Akhir pekan = Sabtu dan Minggu.
var NAMA_KEBUTUHAN_ = 'Kebutuhan Shift';
var KEBUTUHAN_SEED_ = [
  ['FC', 'BIASA', 2, 0, 2, '', '', '', ''],
  ['FC', 'AKHIR PEKAN', 2, 1, 2, '', '', '', ''],
  ['RAMBI', 'BIASA', 1, 0, 1, '', 'CL', '', 'YA'],
  ['RAMBI', 'AKHIR PEKAN', 1, 1, 1, '', 'CL', '', ''],
  ['ES CREAM', 'BIASA', 1, 0, 1, 'CG', '', '', ''],
  ['ES CREAM', 'AKHIR PEKAN', 1, 0, 1, 'CG', '', '', ''],
  ['ANEKA ODEN', 'BIASA', 1, 1, 1, '', '', '', ''],
  ['ANEKA ODEN', 'AKHIR PEKAN', 2, 0, 2, '', '', '', '']
];

function bacaKebutuhan_(sh) {
  var g = sh.getDataRange().getDisplayValues(), peta = {};
  var kodeList = function (v) {
    return String(v || '').toUpperCase().split(/[,;\s]+/).filter(function (k) { return GRUP_KODE_[k]; });
  };
  for (var i = 1; i < g.length; i++) {
    var tn = timNorm_(g[i][0]);
    if (!tn) continue;
    var jenis = /AKHIR|WEEKEND/i.test(String(g[i][1])) ? 'AKHIR' : 'BIASA';
    var n = function (v) { var x = parseInt(String(v || '').trim(), 10); return x > 0 ? x : 0; };
    var kd = { P: kodeList(g[i][5]), S: kodeList(g[i][6]), M: kodeList(g[i][7]) };
    peta[tn] = peta[tn] || {};
    peta[tn][jenis] = {
      P: n(g[i][2]), S: n(g[i][3]), M: n(g[i][4]),
      kode: { P: kd.P.length ? kd.P : null, S: kd.S.length ? kd.S : null, M: kd.M.length ? kd.M : null },
      tambahMiddle: /^(YA|Y|TRUE|1)$/i.test(String(g[i][8] || '').trim())
    };
  }
  return peta;
}

function siapkanKebutuhan_(ss, urutTim) {
  var sh = ss.getSheetByName(NAMA_KEBUTUHAN_), dibuat = false;
  if (!sh) {
    dibuat = true;
    sh = ss.insertSheet(NAMA_KEBUTUHAN_, ss.getNumSheets());
    var kepala = [['Tim', 'Hari', 'Pagi', 'Middle', 'Siang', 'Kode Pagi (kosong = bebas)', 'Kode Middle', 'Kode Siang', 'Tambah 1 Middle bila magang jam pendek (YA)']];
    sh.getRange(1, 1, 1, 9).setValues(kepala).setFontWeight('bold').setBackground('#fff0b8');
    var r = sh.getRange(2, 1, KEBUTUHAN_SEED_.length, 9);
    r.setNumberFormat('@'); r.setValues(KEBUTUHAN_SEED_);
    sh.getRange(1, 11).setValue('Pagi = CF/CG/EF/EG, Middle = CK/CL, Siang = DN/FP. Hari: BIASA (Sen-Jum) atau AKHIR PEKAN (Sab-Min). Nama Tim harus sama dengan nama tim di jadwal. Tim yang tidak ada di sini memakai pola periode lalu.').setFontColor('#666666');
    sh.setFrozenRows(1);
  }
  var peta = bacaKebutuhan_(sh);
  var tanpa = (urutTim || []).filter(function (t) { return !peta[t]; });
  var tidakAda = Object.keys(peta).filter(function (t) { return (urutTim || []).indexOf(t) < 0; });
  return { peta: peta, dibuat: dibuat, tanpa: tanpa, tidakAda: tidakAda };
}

// ----- Hari libur / perayaan: dijadwalkan seperti hari Minggu -----
// Libur tetap (tiap tahun, MM-DD). Tanggal lain (mis. Idulfitri) ditambah admin lewat jendela Import.
var LIBUR_TETAP_ = ['01-01', '05-01', '06-01', '08-17', '12-25'];

function liburTambahan_() {
  try { var v = JSON.parse(PropertiesService.getScriptProperties().getProperty('LIBUR_TAMBAHAN') || '[]'); return Array.isArray(v) ? v : []; }
  catch (e) { return []; }
}

// teks: satu tanggal per baris (atau dipisah koma). Format 25-12 (tiap tahun) atau 31-03-2026 (satu kali).
function parseLibur_(teks) {
  var hasil = [], salah = [];
  String(teks || '').split(/[\n,;]+/).forEach(function (t) {
    t = t.trim();
    if (!t) return;
    var m = /^(\d{1,2})[-\/.](\d{1,2})(?:[-\/.](\d{4}))?$/.exec(t);
    if (!m) { salah.push(t); return; }
    var d = +m[1], b = +m[2], y = m[3] ? +m[3] : 0;
    var uji = new Date(Date.UTC(y || 2024, b - 1, d));
    if (b < 1 || b > 12 || uji.getUTCDate() !== d) { salah.push(t); return; }
    var pad = function (n) { return (n < 10 ? '0' : '') + n; };
    var k = (y ? y + '-' : '') + pad(b) + '-' + pad(d);
    if (hasil.indexOf(k) < 0) hasil.push(k);
  });
  return { daftar: hasil, salah: salah };
}

function liburKeTeks_(daftar) {
  return daftar.map(function (k) {
    var p = k.split('-');
    return p.length === 3 ? p[2] + '-' + p[1] + '-' + p[0] : p[1] + '-' + p[0];
  }).join('\n');
}

function liburGet_() {
  var t = liburTambahan_();
  return { ok: true, tetap: liburKeTeks_(LIBUR_TETAP_).split('\n'), tambahan: liburKeTeks_(t), jumlah: t.length };
}

function liburSimpan_(teks) {
  var p = parseLibur_(teks);
  if (p.salah.length) return { ok: false, msg: 'Format tanggal tidak dikenal: ' + p.salah.slice(0, 5).join(', ') + '. Pakai 25-12 (tiap tahun) atau 31-03-2026 (sekali).' };
  if (p.daftar.length > 60) return { ok: false, msg: 'Terlalu banyak tanggal (maks 60).' };
  PropertiesService.getScriptProperties().setProperty('LIBUR_TAMBAHAN', JSON.stringify(p.daftar));
  return { ok: true, msg: 'Tanggal libur tambahan disimpan (' + p.daftar.length + ' tanggal). Dipakai saat membuat jadwal otomatis berikutnya.', jumlah: p.daftar.length };
}

// Ambil isi jadwal (Sheet1 bila nama kosong, atau tab Draf) untuk diunduh sebagai Excel.
function ambilJadwal_(nama) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  nama = String(nama || '');
  var sh = nama ? ((nama.indexOf(AWALAN_DRAF_) === 0 || nama.indexOf('Arsip ') === 0) ? ss.getSheetByName(nama) : null) : cariSheet1_(ss);
  if (!sh) return { ok: false, msg: 'Jadwal tidak ditemukan.' };
  var d = parseJadwalImp_(sh.getDataRange().getDisplayValues());
  if (!d) return { ok: false, msg: 'Jadwal tidak terbaca.' };
  return { ok: true, nama: nama || sh.getName(), dates: d.dates, days: d.days, teams: d.teams };
}

// ----- Download jadwal (periode berjalan + arsip) dan edit sel langsung dari webapp -----
var NAMA_RIWAYAT_ = 'Riwayat Ubah';

function daftarJadwal_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var aktif = bacaPeriode_(cariSheet1_(ss));
  var arsip = ss.getSheets()
    .filter(function (sh) { return sh.getName().indexOf('Arsip ') === 0; })
    .map(function (sh) {
      var p = bacaPeriode_(sh);
      return { nama: sh.getName(), awal: p ? p.awal : '?', akhir: p ? p.akhir : '?', orang: p ? p.orang : 0, terbaca: !!p };
    })
    .reverse();
  var draf = ss.getSheets()
    .filter(function (sh) { return sh.getName().indexOf(AWALAN_DRAF_) === 0; })
    .map(function (sh) {
      var p = bacaPeriode_(sh);
      return { nama: sh.getName(), awal: p ? p.awal : '?', akhir: p ? p.akhir : '?', orang: p ? p.orang : 0, terbaca: !!p };
    })
    .reverse();
  return { ok: true, aktif: aktif, arsip: arsip, draf: draf };
}

// Total Off (X) dan jam pendek (EG/FP) tiap kontrak & magang pada satu jadwal, dibanding jatah Off periode.
function totalOffPjk_(req) {
  var jatah = Number(req.off);
  if (jatah !== 4 && jatah !== 5) return { ok: false, msg: 'Jatah Off harus 4 atau 5.' };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var nama = String(req.nama || '');
  var sh = nama ? ((nama.indexOf(AWALAN_DRAF_) === 0 || nama.indexOf('Arsip ') === 0) ? ss.getSheetByName(nama) : null) : cariSheet1_(ss);
  if (!sh) return { ok: false, msg: 'Jadwal tidak ditemukan.' };
  var d = parseJadwalImp_(sh.getDataRange().getDisplayValues());
  if (!d) return { ok: false, msg: 'Jadwal tidak terbaca.' };
  var shStaf = ss.getSheetByName(NAMA_STAF_);
  if (!shStaf) return { ok: false, msg: 'Tab "' + NAMA_STAF_ + '" belum ada, jadi status Kontrak/Magang belum diketahui. Buat jadwal otomatis atau klik Periksa daftar staf dulu.' };
  var status = {};
  bacaStaf_(shStaf).forEach(function (x) { status[x.nama] = x.status; });
  var list = [], lewat = 0, tanpa = 0;
  Object.keys(d.teams).forEach(function (t) {
    Object.keys(d.teams[t]).forEach(function (n) {
      var N = String(n).trim().toUpperCase(), stt = status[N];
      if (stt === undefined) { tanpa++; return; }
      if (stt !== 'KONTRAK' && stt !== 'MAGANG') { lewat++; return; }
      var off = 0, pjk = 0, kosong = 0;
      d.dates.forEach(function (l, i) {
        var v = String(d.teams[t][n][i] == null ? '' : d.teams[t][n][i]).trim();
        if (!v) { kosong++; return; }
        var k = kodeDasar_(v);
        if (k === 'X') off++;
        else if (k === 'EG' || k === 'FP') pjk++;
      });
      var ket = [];
      if (off < jatah) ket.push('Off kurang ' + (jatah - off));
      if (off > jatah) ket.push('Off lebih ' + (off - jatah));
      if (pjk < jatah) ket.push('PJK kurang ' + (jatah - pjk));
      if (pjk > jatah) ket.push('PJK lebih ' + (pjk - jatah));
      if (kosong) ket.push(kosong + ' hari masih kosong');
      list.push({ nama: n, tim: timNorm_(t), status: stt, off: off, pjk: pjk, ok: ket.length === 0, ket: ket.join(', ') });
    });
  });
  list.sort(function (a, b) { return (a.ok === b.ok ? 0 : (a.ok ? 1 : -1)) || (a.tim < b.tim ? -1 : a.tim > b.tim ? 1 : 0); });
  var bermasalah = list.filter(function (x) { return !x.ok; }).length;
  return { ok: true, nama: nama || sh.getName(), awal: d.dates[0], akhir: d.dates[d.dates.length - 1], jatah: jatah, list: list, bermasalah: bermasalah, dilewati: lewat, tanpaStatus: tanpa };
}


// ----- Kolom TOTAL OFF & PJK langsung di sheet draf (rumus, ikut berubah saat jadwal diedit manual) -----
var KOL_TOTAL_OFF_ = 'OFF', KOL_TOTAL_PJK_ = 'PJK';

function pasangTotalDraf_(sheet, jatah) {
  jatah = Number(jatah) === 4 ? 4 : 5;
  var ss = sheet.getParent();
  var g = sheet.getDataRange().getDisplayValues();
  var hr = -1, i;
  for (i = 0; i < g.length; i++) if (String(g[i][0]).trim().toUpperCase() === 'NAMA') { hr = i; break; }
  if (hr < 0) return { ok: false, msg: 'Header NAMA tidak ditemukan.' };
  var n = 0;
  for (var j = 1; j < g[hr].length; j++) { if (String(g[hr][j]).trim() === '') break; n++; }
  if (!n) return { ok: false, msg: 'Kolom tanggal tidak ditemukan.' };
  var kOff = n + 3, kPjk = n + 4; // 1-based: n+1 = kolom tanggal terakhir, n+2 = kolom kosong pemisah
  var status = {}, adaStaf = false;
  var shStaf = ss.getSheetByName(NAMA_STAF_);
  if (shStaf) { adaStaf = true; bacaStaf_(shStaf).forEach(function (x) { status[x.nama] = x.status; }); }
  // bersihkan kolom total lama (kalau dipasang ulang)
  var lebar = Math.max(sheet.getMaxColumns(), kPjk);
  if (lebar > n + 1) sheet.getRange(1, n + 2, sheet.getMaxRows(), lebar - (n + 1)).clear();
  sheet.setConditionalFormatRules([]);
  if (sheet.getMaxColumns() < kPjk) sheet.insertColumnsAfter(sheet.getMaxColumns(), kPjk - sheet.getMaxColumns());
  var kolAwal = sheet.getRange(1, 2).getA1Notation().replace(/\d+/, '');
  var kolAkhir = sheet.getRange(1, n + 1).getA1Notation().replace(/\d+/, '');
  var kolJatah = sheet.getRange(1, kPjk).getA1Notation(); // sel jatah: baris 1, kolom PJK
  var jatahAbs = '$' + kolJatah.replace(/\d+/, '') + '$1';
  var blok = [], baris = 0, firstTitle = -1, headerRows = [];
  var isi = [];
  for (i = 0; i < g.length; i++) {
    var a = String(g[i][0]).trim(), up = a.toUpperCase(), row = ['', ''];
    if (/^TIM\s/.test(up)) { if (firstTitle < 0) firstTitle = i; }
    else if (up === 'NAMA') {
      var tgl = String(g[i][1] || '').trim();
      var cekHari = IMP_HARI_.indexOf(tgl.toUpperCase()) >= 0;
      if (!cekHari) { row = [KOL_TOTAL_OFF_, KOL_TOTAL_PJK_]; headerRows.push(i + 1); }
    } else if (a && !/^KODE SHIFT$/.test(up) && !/^WAKTU$/.test(up)) {
      var stt = status[up];
      var tampil = adaStaf ? (stt === 'KONTRAK' || stt === 'MAGANG') : true;
      if (tampil) {
        var rg = kolAwal + (i + 1) + ':' + kolAkhir + (i + 1);
        row = ['=COUNTIF(' + rg + ',"X")', '=COUNTIF(' + rg + ',"EG*")+COUNTIF(' + rg + ',"FP*")'];
      }
    }
    isi.push(row);
  }
  sheet.getRange(1, kOff, g.length, 2).setValues(isi);
  sheet.getRange(1, kOff, g.length, 2).setHorizontalAlignment('center').setFontWeight('bold');
  headerRows.forEach(function (r) { sheet.getRange(r, kOff, 1, 2).setBackground('#ffe9a8'); });
  sheet.setColumnWidths(kOff, 2, 60);
  // sel jatah (baris 1): label di kolom OFF, angka di kolom PJK
  var cJ = sheet.getRange(1, kOff, 1, 2);
  cJ.setValues([['JATAH', jatah]]).setBackground('#fff2cc').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange(1, kPjk).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['4', '5'], true).setAllowInvalid(false).build());
  sheet.getRange(1, kPjk).setValue(jatah);
  var rng = sheet.getRange(2, kOff, Math.max(1, g.length - 1), 2);
  var tl = rng.getA1Notation().split(':')[0].replace(/\$/g, '');
  var hijau = SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(ISNUMBER(' + tl + '),' + tl + '=' + jatahAbs + ')').setBackground('#b7e1cd').setRanges([rng]).build();
  var merah = SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(ISNUMBER(' + tl + '),' + tl + '<>' + jatahAbs + ')').setBackground('#f4a7a0').setRanges([rng]).build();
  sheet.setConditionalFormatRules([hijau, merah]);
  return { ok: true, msg: 'Kolom OFF dan PJK dipasang di "' + sheet.getName() + '" (jatah ' + jatah + '). Ubah angka JATAH di baris 1 kalau berbeda.' };
}

function pasangTotal_(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), nama = String(req.nama || '');
  if (nama.indexOf(AWALAN_DRAF_) !== 0) return { ok: false, msg: 'Pilih sebuah draf.' };
  var sh = ss.getSheetByName(nama);
  if (!sh) return { ok: false, msg: 'Draf tidak ditemukan.' };
  return pasangTotalDraf_(sh, req.off);
}


function samaTanggal_(a, b) {
  a = String(a).trim(); b = String(b).trim();
  if (a.toLowerCase() === b.toLowerCase()) return true;
  var x = labelKeBulanTgl_(a), y = labelKeBulanTgl_(b);
  return !!(x && y && x.d === y.d && x.m === y.m);
}

// Cari sel (nama, tanggal) di Sheet1. Hasil: { baris2, kol, lama } atau { err }.
function cariSelSheet1_(sh, tim, nama, tgl) {
  var g = sh.getDataRange().getDisplayValues();
  var timN = timNorm_(tim), baris = -1, kol = -1, i;
  for (i = 0; i < g.length; i++) {
    var a0 = String(g[i][0] || '').trim();
    if (/^TIM\s/i.test(a0) && timNorm_(a0) === timN) { baris = i; break; }
  }
  if (baris < 0) return { err: 'Tim "' + tim + '" tidak ditemukan di Sheet1.' };
  var kepala = -1;
  for (i = baris + 1; i < g.length; i++) {
    var f = String(g[i][0] || '').trim();
    if (/^TIM\s/i.test(f)) break;
    if (/^NAMA$/i.test(f)) { kepala = i; break; }
  }
  if (kepala < 0) return { err: 'Baris tanggal tim ini tidak ditemukan.' };
  for (var c = 1; c < g[kepala].length; c++) if (samaTanggal_(g[kepala][c], tgl)) { kol = c; break; }
  if (kol < 0) return { err: 'Tanggal ' + tgl + ' tidak ada di jadwal berjalan. Muat ulang webapp.' };
  var baris2 = -1;
  for (i = kepala + 1; i < g.length; i++) {
    var n0 = String(g[i][0] || '').trim();
    if (/^TIM\s/i.test(n0)) break;
    if (/^NAMA$/i.test(n0) || !n0) continue;
    if (n0.toUpperCase() === String(nama).trim().toUpperCase()) { baris2 = i; break; }
  }
  if (baris2 < 0) return { err: 'Nama ' + nama + ' tidak ditemukan di ' + tim + '.' };
  return { baris2: baris2, kol: kol, lama: String(g[baris2][kol] || '').trim() };
}

function catatRiwayat_(ss, nama, tim, tgl, lama, baru, status, grup) {
  var rw = ss.getSheetByName(NAMA_RIWAYAT_);
  if (!rw) {
    rw = ss.insertSheet(NAMA_RIWAYAT_, ss.getNumSheets());
    rw.getRange(1, 1, 1, 8).setValues([['Waktu', 'Nama', 'Tim', 'Tanggal', 'Kode lama', 'Kode baru', 'Status', 'Grup']]).setFontWeight('bold').setBackground('#fff0b8');
    rw.setFrozenRows(1);
  } else {
    var kepala = rw.getRange(1, 1, 1, 8).getValues()[0] || [];
    if (String(kepala[7] || '') !== 'Grup') rw.getRange(1, 7, 1, 2).setValues([['Status', 'Grup']]).setFontWeight('bold').setBackground('#fff0b8');
  }
  var baris = rw.getLastRow() + 1;
  siapkanKolomNotif_(rw);
  var rg = rw.getRange(baris, 1, 1, 9);
  rg.setNumberFormat('@');
  rg.setValues([[Utilities.formatDate(new Date(), IMP_TZ_, 'yyyy-MM-dd HH:mm'), nama, tim, tgl, lama, baru, status || '', grup || '', '']]);
  return baris;
}

// ----- Notifikasi gabungan perubahan jadwal (kolom "Notif" di tab Riwayat Ubah) -----
// Baris lama sebelum fitur ini dianggap sudah dikirim ('lama').
function siapkanKolomNotif_(rw) {
  var k = rw.getRange(1, 9).getValues()[0][0];
  if (String(k) === 'Notif') return;
  rw.getRange(1, 9).setValue('Notif').setFontWeight('bold').setBackground('#fff0b8');
  var n = rw.getLastRow() - 1;
  if (n > 0) {
    var rg = rw.getRange(2, 9, n, 1);
    rg.setNumberFormat('@');
    var v = []; for (var i = 0; i < n; i++) v.push(['lama']);
    rg.setValues(v);
  }
}

// Kumpulkan perubahan yang belum diberitahukan; gabung per orang + tanggal (kode lama awal → kode baru akhir).
function notifTertunda_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), rw = ss.getSheetByName(NAMA_RIWAYAT_);
  if (!rw || rw.getLastRow() < 2) return { baris: [], item: [] };
  siapkanKolomNotif_(rw);
  var g = rw.getDataRange().getDisplayValues(), peta = {}, urut = [], baris = [];
  for (var i = 1; i < g.length; i++) {
    var st = String(g[i][6] || ''), nf = String(g[i][8] || '');
    if (nf || st === 'Tukar') continue;
    baris.push(i + 1);
    var key = String(g[i][1]).toUpperCase() + '|' + g[i][2] + '|' + g[i][3];
    if (!peta[key]) { peta[key] = { nama: g[i][1], tim: g[i][2], tanggal: g[i][3], lama: g[i][4], baru: g[i][5] }; urut.push(key); }
    else peta[key].baru = g[i][5];
  }
  var item = [];
  urut.forEach(function (k) { if (peta[k].lama !== peta[k].baru) item.push(peta[k]); });
  return { baris: baris, item: item };
}

function susunNotif_(item) {
  var kontak = bacaKontak_(SpreadsheetApp.getActiveSpreadsheet()), orang = {}, urut = [];
  item.forEach(function (x) {
    var u = String(x.nama).toUpperCase();
    if (!orang[u]) { orang[u] = { nama: x.nama, tim: x.tim, baris: [] }; urut.push(u); }
    orang[u].baris.push(x.tanggal + ': ' + (x.lama || '(kosong)') + ' → ' + (x.baru || '(kosong)'));
  });
  var blok = urut.map(function (u) {
    var o = orang[u], no = kontak[u];
    return (no ? '@' + no + ' ' : '') + '*' + o.nama + '* (' + String(o.tim).replace(/^TIM\s+/i, '') + ')\n' + o.baris.map(function (b) { return '• ' + b; }).join('\n');
  });
  var pesan = [], cur = '';
  blok.forEach(function (b) {
    if (cur && (cur.length + b.length) > 2800) { pesan.push(cur); cur = ''; }
    cur += (cur ? '\n\n' : '') + b;
  });
  if (cur) pesan.push(cur);
  return pesan.map(function (m, i) { return '✏️ *PERUBAHAN JADWAL*' + (pesan.length > 1 ? ' (' + (i + 1) + '/' + pesan.length + ')' : '') + '\n\n' + m + (i === pesan.length - 1 ? '\n\nCek jadwal terbaru di webapp.' : ''); });
}

function notifDraf_() {
  var t = notifTertunda_(), pesan = susunNotif_(t.item);
  var orang = {}; t.item.forEach(function (x) { orang[String(x.nama).toUpperCase()] = 1; });
  return { ok: true, perubahan: t.item.length, orang: Object.keys(orang).length, pesan: pesan };
}

function notifKirim_() {
  var t = notifTertunda_(), rw = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NAMA_RIWAYAT_);
  if (!t.baris.length) return { ok: true, msg: 'Tidak ada perubahan baru untuk diberitahukan.', terkirim: 0 };
  var tandai = function (ket) { t.baris.forEach(function (b) { rw.getRange(b, 9).setNumberFormat('@').setValue(ket); }); };
  if (!t.item.length) { tandai('batal-net'); return { ok: true, msg: 'Perubahan saling membatalkan (kembali ke kode semula), tidak ada yang perlu dikirim.', terkirim: 0 }; }
  var pesan = susunNotif_(t.item), ok = 0, err = '';
  for (var i = 0; i < pesan.length; i++) {
    var r = kirimWA_(pesan[i]);
    if (r && r.success) ok++; else { err = (r && r.error) || 'tidak diketahui'; break; }
  }
  if (ok < pesan.length) return { ok: false, msg: 'WhatsApp gagal (' + err + '). ' + (ok ? ok + ' dari ' + pesan.length + ' pesan sempat terkirim; ' : '') + 'perubahan belum ditandai terkirim, coba lagi.' };
  tandai(Utilities.formatDate(new Date(), IMP_TZ_, 'yyyy-MM-dd HH:mm'));
  var orang = {}; t.item.forEach(function (x) { orang[String(x.nama).toUpperCase()] = 1; });
  return { ok: true, msg: 'Notifikasi terkirim ke grup: ' + t.item.length + ' perubahan untuk ' + Object.keys(orang).length + ' orang dalam ' + pesan.length + ' pesan.', terkirim: t.item.length };
}

// Ubah satu sel di Sheet1 (jadwal berjalan) dan catat di tab "Riwayat Ubah".
// opsi: { tanpaWA, status, grup, kosongOk, dariSheet }
function ubahSel_(req, opsi) {
  opsi = opsi || {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = cariSheet1_(ss);
  if (!sh) return { ok: false, msg: 'Sheet1 tidak ditemukan.' };
  var nama = String(req.nama || '').trim(), tim = String(req.tim || '').trim(), tgl = String(req.tanggal || '').trim();
  var kode = String(req.kode == null ? '' : req.kode).trim().toUpperCase();
  if (!nama || !tim || !tgl) return { ok: false, msg: 'Nama, tim, dan tanggal wajib diisi.' };
  var kosong = kode === '' && opsi.kosongOk;
  if (!kosong && !opsi.dariSheet && !/^[A-Z]{1,4}(#[A-Z0-9_ ]{1,30})?(>[A-Z]{1,4})?$/.test(kode)) {
    return { ok: false, msg: 'Kode tidak valid. Contoh: CF, X, AL, DN>FC, CF#FIREDRILL.' };
  }
  if (!kosong && !kode) return { ok: false, msg: 'Kode tidak valid. Contoh: CF, X, AL, DN>FC, CF#FIREDRILL.' };
  if (kode.charAt(0) === '=' || kode.charAt(0) === '+' || kode.charAt(0) === '@') return { ok: false, msg: 'Kode tidak valid.' };
  var f = cariSelSheet1_(sh, tim, nama, tgl);
  if (f.err) return { ok: false, msg: f.err };
  var lama = f.lama;
  if (lama === kode) return { ok: true, msg: 'Tidak ada perubahan (kode sudah ' + (kode || 'kosong') + ').', lama: lama, baru: kode };
  var sel = sh.getRange(f.baris2 + 1, f.kol + 1);
  sel.setNumberFormat('@');
  sel.setValue(kode);
  catatRiwayat_(ss, nama, tim, tgl, lama, kode, opsi.status, opsi.grup);
  var wa = '';
  if (opsi.kirimWAdulu === true) {
    var r = kirimWA_('✏️ *PERUBAHAN JADWAL*\n\n' + nama + ' (' + tim.replace(/^TIM\s+/i, '') + ') • ' + tgl + '\n' + (lama || '(kosong)') + ' → ' + (kode || '(kosong)') + '\n\nCek jadwal terbaru di webapp.');
    wa = r && r.success ? ' Pemberitahuan WhatsApp terkirim ke grup.' : ' (WhatsApp gagal: ' + ((r && r.error) || 'tidak diketahui') + '.)';
  }
  return { ok: true, msg: nama + ' tanggal ' + tgl + ': ' + (lama || '(kosong)') + ' → ' + (kode || '(kosong)') + '. Tersimpan di Sheet1.' + (opsi.dariSheet ? '' : ' Notifikasi ke grup dikirim nanti lewat tombol "Kirim notifikasi".') + wa, lama: lama, baru: kode };
}

// Admin: tukar isi dua sel (dua orang satu tim, tanggal sama) dalam satu langkah.
function tukarKode_(ss, tim, nama1, nama2, tgl, opsi) {
  var sh = cariSheet1_(ss);
  if (!sh) return { ok: false, msg: 'Sheet1 tidak ditemukan.' };
  if (String(nama1).toUpperCase() === String(nama2).toUpperCase()) return { ok: false, msg: 'Pilih dua orang yang berbeda.' };
  var timB = (opsi && opsi.timB) || tim;
  var f1 = cariSelSheet1_(sh, tim, nama1, tgl), f2 = cariSelSheet1_(sh, timB, nama2, tgl);
  if (f1.err) return { ok: false, msg: f1.err };
  if (f2.err) return { ok: false, msg: f2.err };
  if (opsi && opsi.harapA !== undefined && (opsi.harapA !== f1.lama || opsi.harapB !== f2.lama)) {
    return { ok: false, msg: 'Jadwal sudah berubah sejak tukar diajukan (' + nama1 + ' sekarang ' + (f1.lama || 'kosong') + ', ' + nama2 + ' ' + (f2.lama || 'kosong') + '). Tolak lalu minta ajukan ulang.' };
  }
  if (f1.lama === f2.lama) return { ok: false, msg: 'Kode keduanya sama (' + (f1.lama || 'kosong') + '), tidak ada yang ditukar.' };
  var grup = 'G' + new Date().getTime();
  var o = { tanpaWA: true, status: 'Tukar', grup: grup, kosongOk: true, dariSheet: true };
  var r1 = ubahSel_({ nama: nama1, tim: tim, tanggal: tgl, kode: f2.lama }, o);
  if (!r1.ok) return r1;
  var r2 = ubahSel_({ nama: nama2, tim: timB, tanggal: tgl, kode: f1.lama }, o);
  if (!r2.ok) return r2;
  var wa = '';
  if (!opsi || opsi.wa !== false) {
    var rw = kirimWA_('🔁 *TUKAR SHIFT*\n\n' + tgl + ' (' + (timNorm_(tim) === timNorm_(timB) ? timNorm_(tim) : timNorm_(tim) + ' & ' + timNorm_(timB)) + ')\n' + nama1 + ': ' + (f1.lama || '(kosong)') + ' → ' + (f2.lama || '(kosong)') + '\n' + nama2 + ': ' + (f2.lama || '(kosong)') + ' → ' + (f1.lama || '(kosong)') + '\n\nCek jadwal terbaru di webapp.');
    wa = rw && rw.success ? ' Pemberitahuan WhatsApp terkirim ke grup.' : ' (WhatsApp gagal: ' + ((rw && rw.error) || 'tidak diketahui') + '.)';
  }
  return { ok: true, msg: nama1 + ' (' + (f1.lama || 'kosong') + ') ⇄ ' + nama2 + ' (' + (f2.lama || 'kosong') + ') tanggal ' + tgl + ' berhasil ditukar.' + wa, a: f2.lama, b: f1.lama };
}

function tukarSel_(req) {
  return tukarKode_(SpreadsheetApp.getActiveSpreadsheet(), String(req.tim || '').trim(), String(req.nama1 || '').trim(), String(req.nama2 || '').trim(), String(req.tanggal || '').trim(), { wa: req.wa !== false, timB: String(req.tim2 || '').trim() || undefined });
}

function riwayatUbah_() {
  var rw = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NAMA_RIWAYAT_);
  if (!rw || rw.getLastRow() < 2) return { ok: true, list: [], bisaUrung: false };
  var g = rw.getDataRange().getDisplayValues(), list = [], bisa = false;
  for (var i = g.length - 1; i >= 1 && list.length < 15; i--) {
    var st = String(g[i][6] || '');
    list.push({ waktu: g[i][0], nama: g[i][1], tim: g[i][2], tanggal: g[i][3], lama: g[i][4], baru: g[i][5], status: st });
    if (!bisa && (st === '' || st === 'Tukar')) bisa = true;
  }
  return { ok: true, list: list, bisaUrung: bisa };
}

// Urungkan perubahan terakhir yang belum diurungkan (satu sel, atau dua sel bila hasil tukar).
function urungkanUbah_(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rw = ss.getSheetByName(NAMA_RIWAYAT_), sh = cariSheet1_(ss);
  if (!rw || !sh || rw.getLastRow() < 2) return { ok: false, msg: 'Belum ada perubahan yang bisa diurungkan.' };
  var g = rw.getDataRange().getDisplayValues(), idx = -1, i;
  for (i = g.length - 1; i >= 1; i--) {
    var st = String(g[i][6] || '');
    if (st === '' || st === 'Tukar') { idx = i; break; }
  }
  if (idx < 0) return { ok: false, msg: 'Belum ada perubahan yang bisa diurungkan.' };
  var grup = String(g[idx][7] || ''), baris = [];
  for (i = idx; i >= 1; i--) {
    if (grup ? String(g[i][7] || '') === grup && String(g[i][6] || '') === 'Tukar' : i === idx) baris.push(i);
    else if (grup && i < idx - 2) break;
  }
  // cek dulu semua sel masih berisi nilai hasil perubahan itu
  for (i = 0; i < baris.length; i++) {
    var rr = g[baris[i]];
    var f = cariSelSheet1_(sh, rr[2], rr[1], rr[3]);
    if (f.err) return { ok: false, msg: f.err };
    if (f.lama !== String(rr[5] || '').trim()) return { ok: false, msg: 'Sel ' + rr[1] + ' tanggal ' + rr[3] + ' sudah berubah lagi (sekarang ' + (f.lama || 'kosong') + '). Ubah manual.' };
  }
  var o = { tanpaWA: true, status: 'Urung', kosongOk: true, dariSheet: true };
  var ringkas = [];
  for (i = 0; i < baris.length; i++) {
    var r0 = g[baris[i]];
    var hasil = ubahSel_({ nama: r0[1], tim: r0[2], tanggal: r0[3], kode: r0[4] }, o);
    if (!hasil.ok) return hasil;
    rw.getRange(baris[i] + 1, 7).setValue('Diurungkan');
    ringkas.push(r0[1] + ' ' + r0[3] + ': ' + (r0[5] || '(kosong)') + ' → ' + (r0[4] || '(kosong)'));
  }
  var wa = '';
  if (false) {
    var rwa = kirimWA_('↩️ *PERUBAHAN JADWAL DIURUNGKAN*\n\n' + ringkas.join('\n') + '\n\nCek jadwal terbaru di webapp.');
    wa = rwa && rwa.success ? ' Pemberitahuan WhatsApp terkirim ke grup.' : ' (WhatsApp gagal: ' + ((rwa && rwa.error) || 'tidak diketahui') + '.)';
  }
  return { ok: true, msg: 'Diurungkan: ' + ringkas.join('; ') + '. Notifikasi ke grup dikirim nanti lewat tombol "Kirim notifikasi".' + wa };
}

var PPM_KODE_BIASA_ = { P: ['CF', 'CG'], S: ['CK', 'CL'], M: ['DN'] };   // PPM tanpa jam pendek
var NAMA_GRUP_ = { P: 'Pagi', S: 'Middle', M: 'Siang' };

// Pembangun jadwal murni (tanpa akses Sheet) supaya mudah diuji.
// opsi: { awal, akhir, staf, urutTim, ref, fixed, off, prior, kebutuhan (hasil bacaKebutuhan_, boleh kosong) }
function bangunJadwal_(o) {
  var warn = [];
  var dts = [], lab = [], wd = [], mon = [];
  for (var t = o.awal.getTime(); t <= o.akhir.getTime(); t += 86400000) {
    var dt = new Date(t);
    dts.push(dt); lab.push(labelHari_(dt)); wd.push(hariKe_(dt)); mon.push(dt.getUTCMonth() + 1);
  }
  var L = dts.length;
  var bulanAwal = mon[0];
  // hari libur/perayaan dijadwalkan seperti hari Minggu
  var liburSet = {};
  LIBUR_TETAP_.concat(o.liburTambahan || []).forEach(function (k) { liburSet[k] = true; });
  var isLib = dts.map(function (dt) {
    var b = dt.getUTCMonth() + 1, d = dt.getUTCDate();
    var mmdd = (b < 10 ? '0' : '') + b + '-' + (d < 10 ? '0' : '') + d;
    return !!(liburSet[mmdd] || liburSet[dt.getUTCFullYear() + '-' + mmdd]);
  });
  var liburLabel = lab.filter(function (l, i) { return isLib[i]; });

  // ---- riwayat periode lalu: pola cadangan, kode favorit, kondisi akhir ----
  var ref = o.ref;
  var kebutuhanRef = {}, fav = {}, akhir = {}, jumlahHari = {};
  Object.keys(ref.teams).forEach(function (tk) {
    var tn = timNorm_(tk);
    kebutuhanRef[tn] = kebutuhanRef[tn] || {}; jumlahHari[tn] = jumlahHari[tn] || {};
    var orang = ref.teams[tk];
    for (var i = 0; i < ref.dates.length; i++) {
      var w = IMP_HARI_.indexOf(String(ref.days[i] || '').toUpperCase());
      if (w < 0) continue;
      kebutuhanRef[tn][w] = kebutuhanRef[tn][w] || { P: 0, S: 0, M: 0 };
      jumlahHari[tn][w] = (jumlahHari[tn][w] || 0) + 1;
      Object.keys(orang).forEach(function (nm) {
        var g = grupDari_(orang[nm][i]);
        if (g) kebutuhanRef[tn][w][g]++;
      });
    }
    Object.keys(orang).forEach(function (nm) {
      var N = String(nm).trim().toUpperCase();
      var f = fav[N] = { P: {}, S: {}, M: {}, ALL: {} };
      var beruntun = 0, gAkhir = null;
      orang[nm].forEach(function (c) {
        var b = kodeDasar_(c), g = grupDari_(c);
        if (g) { f[g][b] = (f[g][b] || 0) + 1; f.ALL[b] = (f.ALL[b] || 0) + 1; beruntun++; gAkhir = g; }
        else { beruntun = 0; gAkhir = null; }
      });
      akhir[N] = { grup: gAkhir, beruntun: beruntun };
    });
  });
  Object.keys(kebutuhanRef).forEach(function (tn) {
    Object.keys(kebutuhanRef[tn]).forEach(function (w) {
      ['P', 'S', 'M'].forEach(function (g) {
        var rata = kebutuhanRef[tn][w][g] / jumlahHari[tn][w];
        kebutuhanRef[tn][w][g] = rata >= 0.4 ? Math.max(1, Math.round(rata)) : 0;
      });
    });
  });
  var tabKeb = o.kebutuhan || {};
  var demFor = function (tn, i) {
    var t = tabKeb[tn];
    if (t) {
      var akh = isLib[i] || wd[i] >= 5;
      var r = t[akh ? 'AKHIR' : 'BIASA'] || t[akh ? 'BIASA' : 'AKHIR'];
      if (r) return r;
    }
    var kr = (kebutuhanRef[tn] || {})[isLib[i] ? 6 : wd[i]] || { P: 0, S: 0, M: 0 };
    return { P: kr.P, S: kr.S, M: kr.M, kode: {}, tambahMiddle: false };
  };
  var terbanyak = function (peta, bawaan) {
    var best = null, n = 0;
    Object.keys(peta || {}).forEach(function (k) { if (peta[k] > n) { n = peta[k]; best = k; } });
    return best || bawaan;
  };

  // ---- inisialisasi ----
  var cell = {}, byTim = {}, order = [], info = {};
  o.staf.forEach(function (x) {
    var tn = timNorm_(x.tim) || 'TANPA TIM';
    info[x.nama] = x; x.tn = tn;
    cell[x.nama] = [];
    for (var i = 0; i < L; i++) cell[x.nama].push(null);
    if (!byTim[tn]) { byTim[tn] = []; order.push(tn); }
    byTim[tn].push(x.nama);
  });
  var urut = (o.urutTim || []).filter(function (t) { return byTim[t]; });
  order.forEach(function (t) { if (urut.indexOf(t) < 0) urut.push(t); });
  var statusKM = function (nama) { return info[nama].status === 'KONTRAK' || info[nama].status === 'MAGANG'; };
  var mitraBeda = {};
  urut.forEach(function (tn) {
    var A = [], B = [];
    byTim[tn].forEach(function (nm) {
      var u = String(nm).toUpperCase();
      if (PASANGAN_BEDA_SHIFT_[0].indexOf(u) >= 0) A.push(nm);
      if (PASANGAN_BEDA_SHIFT_[1].indexOf(u) >= 0) B.push(nm);
    });
    A.forEach(function (a) { B.forEach(function (b) { (mitraBeda[a] = mitraBeda[a] || []).push(b); (mitraBeda[b] = mitraBeda[b] || []).push(a); }); });
  });
  var samaDenganMitra = function (nm, g, i) {
    return (mitraBeda[nm] || []).some(function (m) { return cell[m][i] !== null && grupDari_(cell[m][i]) === g; });
  };
  var akhirPekan = function (i) { return !!isLib[i] || wd[i] >= 5; };
  var kodePendek = function (k) { var b = kodeDasar_(k); return KODE_PENDEK_.P.indexOf(b) >= 0 || KODE_PENDEK_.M.indexOf(b) >= 0; };

  // pilih kode sesuai aturan status dan pembatasan tim
  var pilihKode = function (nm, g, tn, pendek, i) {
    var batas = (demFor(tn, i).kode || {})[g] || null;
    var dasar = statusKM(nm) ? (pendek ? KODE_PENDEK_[g] : KM_KODE_BIASA_[g]) : PPM_KODE_BIASA_[g];
    dasar = dasar || ['CF'];
    var h = dasar.filter(function (k) { return !batas || batas.indexOf(k) >= 0; });
    if (!h.length && batas) h = batas.slice();
    if (!h.length) h = dasar.slice();
    var f = (fav[nm] || { P: {}, S: {}, M: {} })[g] || {};
    var best = h[0];
    h.forEach(function (k) { if ((f[k] || 0) > (f[best] || 0)) best = k; });
    return best;
  };

  // request staff: selalu dipakai
  var tetap = {};
  Object.keys(o.fixed || {}).forEach(function (nm) {
    if (!cell[nm]) return;
    tetap[nm] = {};
    lab.forEach(function (l, i) {
      var k = o.fixed[nm][l];
      if (k) { cell[nm][i] = String(k).toUpperCase(); tetap[nm][i] = true; }
    });
  });

  // ---- PKL: Jumat-Minggu, satu shift tetap (CF/CG/CK), maks 12 hari per bulan, tanpa jam pendek ----
  o.staf.filter(function (x) { return x.status === 'PKL'; }).forEach(function (x) {
    var nm = x.nama;
    var kode = x.shift || terbanyak((fav[nm] || {}).ALL, 'CF');
    if (!PKL_KODE_BOLEH_[kode]) {
      var pengganti = (kode === 'CL' || kode === 'DN' || kode === 'FP') ? 'CK' : (kode === 'EF' || kode === 'EG') ? 'CF' : 'CF';
      warn.push(nm + ' (PKL): shift ' + kode + ' tidak diizinkan untuk PKL (hanya CF, CG, CK), diganti ' + pengganti + '.');
      kode = pengganti;
    }
    var batasP = (demFor(x.tn, 4).kode || {})[grupDari_(kode)];
    if (batasP && batasP.indexOf(kode) < 0) {
      var alt = batasP.filter(function (k) { return PKL_KODE_BOLEH_[k]; });
      if (alt.length) { warn.push(nm + ' (PKL): shift ' + kode + ' diganti ' + alt[0] + ' sesuai aturan tim ' + x.tn + '.'); kode = alt[0]; }
      else warn.push(nm + ' (PKL): shift ' + kode + ' tidak sesuai aturan kode tim ' + x.tn + ' dan tidak ada pengganti yang diizinkan untuk PKL.');
    }
    var c = cell[nm];
    var bisaDilepas = [];
    for (var i = 0; i < L; i++) {
      if (c[i] !== null) continue;
      if (wd[i] >= 4) { c[i] = kode; bisaDilepas.push(i); } else c[i] = 'X';
    }
    var bulanList = {};
    mon.forEach(function (m) { bulanList[m] = true; });
    Object.keys(bulanList).forEach(function (mk) {
      var m = +mk;
      var kerja = (m === bulanAwal ? ((o.prior || {})[nm] || 0) : 0);
      for (var i = 0; i < L; i++) if (mon[i] === m && sedangKerja_(c[i])) kerja++;
      var surplus = kerja - PKL_MAKS_BULAN_;
      if (surplus <= 0) return;
      [4, 6, 5].forEach(function (hari) {
        for (var j = L - 1; j >= 0 && surplus > 0; j--) {
          if (mon[j] === m && wd[j] === hari && bisaDilepas.indexOf(j) >= 0 && !(tetap[nm] && tetap[nm][j]) && c[j] === kode) { c[j] = 'X'; surplus--; }
        }
      });
      if (surplus > 0) warn.push(nm + ' (PKL) melebihi ' + PKL_MAKS_BULAN_ + ' hari di bulan ' + m + ' karena request, lebih ' + surplus + ' hari.');
    });
  });

  // ---- Off kontrak & magang: jumlah tetap per periode, tersebar, lebih disukai di hari tim kelebihan orang ----
  var offTim = {}, kelebihan = {};
  urut.forEach(function (tn) {
    offTim[tn] = []; kelebihan[tn] = [];
    var km = byTim[tn].filter(statusKM).length;
    for (var i = 0; i < L; i++) {
      offTim[tn].push(0);
      var d = demFor(tn, i), butuhTotal = d.P + d.S + d.M;
      var pkl = byTim[tn].filter(function (nm) { return info[nm].status === 'PKL' && sedangKerja_(cell[nm][i]); }).length;
      kelebihan[tn].push(km + pkl - butuhTotal);
    }
  });
  o.staf.forEach(function (x) {
    for (var i = 0; i < L; i++) if (cell[x.nama][i] === 'X' && x.status !== 'PKL') offTim[x.tn][i]++;
  });
  urut.forEach(function (tn) {
    var idx = 0;
    byTim[tn].forEach(function (nm) {
      var x = info[nm];
      if (!statusKM(nm)) return;
      var c = cell[nm], sudah = 0;
      for (var i = 0; i < L; i++) if (c[i] === 'X') sudah++;
      var butuh = o.off - sudah;
      if (sudah > o.off) warn.push(nm + ': request Off (' + sudah + ' hari) melebihi jatah ' + o.off + ' hari Off per periode.');
      if (butuh > 0) {
        var jarak = L / butuh, fase = (idx * 1.7) % jarak;
        for (var k = 0; k < butuh; k++) {
          var ideal = Math.floor(fase + k * jarak + jarak / 2) % L, best = -1, skor = 1e9;
          for (var d = -3; d <= 3; d++) {
            var j = ideal + d;
            if (j < 0 || j >= L || c[j] !== null) continue;
            var tetangga = (j > 0 && c[j - 1] === 'X' ? 6 : 0) + (j < L - 1 && c[j + 1] === 'X' ? 6 : 0);
            var sk = offTim[tn][j] * 4 + Math.abs(d) + tetangga - kelebihan[tn][j] * 3;
            if (sk < skor) { skor = sk; best = j; }
          }
          if (best < 0) {
            for (var j2 = 0; j2 < L; j2++) if (c[j2] === null && offTim[tn][j2] * 4 < skor) { skor = offTim[tn][j2] * 4; best = j2; }
          }
          if (best >= 0) { c[best] = 'X'; offTim[tn][best]++; kelebihan[tn][best]--; }
        }
      }
      idx++;
    });
  });

  // ---- rencana jam pendek (EG/FP): sebanyak jumlah Off, tersebar, maksimal 1 orang per tim per hari ----
  var pendekPlan = {}, pendekTim = {};
  urut.forEach(function (tn) { pendekTim[tn] = []; for (var i = 0; i < L; i++) pendekTim[tn].push(0); });
  o.staf.forEach(function (x) {
    if (!statusKM(x.nama)) return;
    for (var i = 0; i < L; i++) if (cell[x.nama][i] !== null && kodePendek(cell[x.nama][i])) pendekTim[x.tn][i]++;
  });
  urut.forEach(function (tn) {
    var idx = 0;
    byTim[tn].forEach(function (nm) {
      if (!statusKM(nm)) return;
      var c = cell[nm], ada = 0, kand = [];
      for (var i = 0; i < L; i++) {
        if (c[i] === null && !akhirPekan(i)) kand.push(i);   // jam pendek hanya Senin-Jumat (bukan libur)
        else if (c[i] !== null && kodePendek(c[i])) ada++;
      }
      var perlu = o.off - ada;
      if (perlu > kand.length) { warn.push(nm + ': hari kerja Senin-Jumat terlalu sedikit untuk ' + o.off + ' hari jam pendek.'); perlu = kand.length; }
      pendekPlan[nm] = {};
      if (perlu > 0) {
        var step = kand.length / perlu, fase = (idx * 0.9) % step;
        for (var k = 0; k < perlu; k++) {
          var target = Math.floor(fase + k * step + step / 2) % kand.length, pilih = -1;
          for (var d = 0; d < kand.length && pilih < 0; d++) {
            var kandidat = [(target + d) % kand.length, (target - d + kand.length) % kand.length];
            for (var q = 0; q < 2; q++) {
              var day = kand[kandidat[q]];
              if (!pendekPlan[nm][day] && pendekTim[tn][day] === 0) { pilih = day; break; }
            }
          }
          if (pilih < 0) { // semua hari kerja sudah dipakai rekan: izinkan 2 orang di hari yang paling sepi
            var minN = 1e9;
            kand.forEach(function (day) { if (!pendekPlan[nm][day] && pendekTim[tn][day] < minN) { minN = pendekTim[tn][day]; pilih = day; } });
          }
          if (pilih < 0) { warn.push(nm + ': tidak menemukan hari kerja (Senin-Jumat) untuk jam pendek.'); continue; }
          pendekPlan[nm][pilih] = true; pendekTim[tn][pilih]++;
        }
      }
      idx++;
    });
  });

  // ---- pembagian shift harian ----
  var prior = o.prior || {};
  var kerjaBulan = {}, beruntun = {}, cacahGrup = {}, prevGrup = {};
  o.staf.forEach(function (x) {
    var nm = x.nama;
    kerjaBulan[nm] = {};
    kerjaBulan[nm][bulanAwal] = prior[nm] || 0;
    beruntun[nm] = (akhir[nm] || {}).beruntun || 0;
    prevGrup[nm] = (akhir[nm] || {}).grup || null;
    cacahGrup[nm] = { P: 0, S: 0, M: 0 };
  });
  var kurang = [], lebih = [], tanpaPendamping = [];
  var tidakBoleh = function (prev, g) { return prev === 'M' && g === 'P'; };
  // Pagi 2 orang atau lebih: minimal 1 orang CG
  var aturCG = function (tn, i, lapor) {
    var pagi = byTim[tn].filter(function (nm) { return grupDari_(cell[nm][i]) === 'P'; });
    if (pagi.length >= 2 && !pagi.some(function (nm) { return kodeDasar_(cell[nm][i]) === 'CG'; })) {
      var calonCG = pagi.filter(function (nm) {
        return !(tetap[nm] && tetap[nm][i]) && info[nm].status !== 'PKL' && kodeDasar_(cell[nm][i]) === 'CF';
      })[0];
      if (calonCG) cell[calonCG][i] = 'CG';
      else if (lapor) warn.push(lab[i] + ' ' + tn + ': Pagi ' + pagi.length + ' orang tapi tidak ada yang bisa dijadikan CG.');
    }
  };
  for (var i = 0; i < L; i++) {
    urut.forEach(function (tn) {
      var anggota = byTim[tn];
      var d0 = demFor(tn, i);
      var dem = { P: d0.P, S: d0.S, M: d0.M };
      if (d0.tambahMiddle) { // magang kena jam pendek hari ini: tambah 1 Middle
        var adaPendekMagang = anggota.some(function (nm) {
          return info[nm].status === 'MAGANG' && cell[nm][i] === null && pendekPlan[nm] && pendekPlan[nm][i];
        });
        if (adaPendekMagang) dem.S += 1;
      }
      var punya = { P: 0, S: 0, M: 0 }, pendamping = { P: 0, S: 0, M: 0 };
      var sudahTerisi = {};
      anggota.forEach(function (nm) {
        var k = cell[nm][i];
        if (k !== null) {
          sudahTerisi[nm] = true;
          var g = grupDari_(k);
          if (g) { punya[g]++; if (info[nm].status !== 'MAGANG') pendamping[g]++; }
        }
      });
      var butuh = { P: dem.P - punya.P, S: dem.S - punya.S, M: dem.M - punya.M };
      var pasang = function (nm, g) {
        var pend = statusKM(nm) && !!(pendekPlan[nm] && pendekPlan[nm][i]);
        cell[nm][i] = pilihKode(nm, g, tn, pend, i);
        punya[g]++; butuh[g]--;
        if (info[nm].status !== 'MAGANG') pendamping[g]++;
      };
      var skorGrup = function (nm, g) {
        if (tidakBoleh(prevGrup[nm], g)) return -1000;
        if (g === 'S' && statusKM(nm)) return -1000; // kontrak & magang tidak boleh CK/CL
        var sk = 0;
        if (samaDenganMitra(nm, g, i)) sk -= 500;   // pasangan yang tidak boleh satu shift
        // mitra kontrak/magang yang kemarin Siang tidak bisa Pagi hari ini (hanya bisa Siang): beri dia Siang, aku ambil Pagi
        if (g === 'M') (mitraBeda[nm] || []).forEach(function (m) { if (cell[m][i] === null && statusKM(m) && prevGrup[m] === 'M') sk -= 300; });
        if (butuh[g] > 0) sk += 100 + butuh[g] * 10;
        if (prevGrup[nm] === g) sk += (beruntun[nm] >= 6 ? 0 : 30);
        sk -= cacahGrup[nm][g] * 0.6;
        return sk;
      };
      var pilihGrup = function (nm, hanyaPendamping) {
        var best = null, bs = -1e9;
        ['P', 'S', 'M'].forEach(function (g) {
          // magang: ada pendamping, atau shift itu memang hanya butuh 1 orang
          if (hanyaPendamping && !(pendamping[g] >= 1 || dem[g] <= 1)) return;
          if (hanyaPendamping && samaDenganMitra(nm, g, i)) return;   // tunda dulu: tunggu PPM mengisi shift lain, coba lagi di langkah 4
          var sk = skorGrup(nm, g);
          if (sk > bs) { bs = sk; best = g; }
        });
        return bs <= -1000 ? null : best;
      };
      var bebas = function (status) {
        return anggota.filter(function (nm) { return !sudahTerisi[nm] && cell[nm][i] === null && info[nm].status === status; });
      };

      // 1) kontrak yang masuk hari ini
      bebas('KONTRAK').forEach(function (nm) {
        var g = pilihGrup(nm, false);
        if (!g) g = prevGrup[nm] === 'M' ? 'M' : 'P';
        pasang(nm, g);
      });
      // 2) magang: lebih disukai di shift yang ada pendampingnya
      var tertunda = [];
      bebas('MAGANG').forEach(function (nm) {
        var g = pilihGrup(nm, true);
        if (g) pasang(nm, g); else tertunda.push(nm);
      });
      // 3) PPM mengisi kekurangan, batas 15 hari per bulan
      var ppm = bebas('PPM');
      var terpakai = {};
      var langkah = 0;
      while (langkah++ < 40) {
        var gKurang = null, nKurang = 0;
        ['P', 'S', 'M'].forEach(function (g) { if (butuh[g] > nKurang) { nKurang = butuh[g]; gKurang = g; } });
        if (!gKurang) break;
        var calon = null, cs = -1e9;
        ppm.forEach(function (nm) {
          if (terpakai[nm]) return;
          var akanDatang = 0;
          if (tetap[nm]) for (var jj = i + 1; jj < L; jj++) if (mon[jj] === mon[i] && tetap[nm][jj] && sedangKerja_(cell[nm][jj])) akanDatang++;
          var sisa = PPM_MAKS_ - (kerjaBulan[nm][mon[i]] || 0) - akanDatang;
          if (sisa <= 0 || beruntun[nm] >= MAKS_BERUNTUN_) return;
          if (tidakBoleh(prevGrup[nm], gKurang)) return;
          var sk = sisa * 2;
          if (prevGrup[nm] === gKurang && beruntun[nm] > 0 && beruntun[nm] <= 2) sk += 40;
          else if (beruntun[nm] >= 3) sk -= 40;
          sk -= cacahGrup[nm][gKurang] * 0.3;
          if (samaDenganMitra(nm, gKurang, i)) sk -= 500;
          if (sk > cs) { cs = sk; calon = nm; }
        });
        if (!calon) break;
        terpakai[calon] = true;
        pasang(calon, gKurang);
      }
      // 4) magang yang tertunda: coba lagi (PPM mungkin sudah jadi pendamping)
      tertunda.forEach(function (nm) {
        var g = pilihGrup(nm, true);
        if (!g) {
          g = pilihGrup(nm, false);
          if (g) tanpaPendamping.push(lab[i] + ' ' + nm + ' (' + NAMA_GRUP_[g] + ')');
        }
        if (g) pasang(nm, g);
        else { cell[nm][i] = 'X'; warn.push(lab[i] + ' ' + nm + ' (magang) dijadikan X karena tidak ada shift yang cocok.'); }
      });
      // 5) sisa PPM libur
      ppm.forEach(function (nm) { if (cell[nm][i] === null) cell[nm][i] = 'X'; });
      anggota.forEach(function (nm) { if (cell[nm][i] === null) cell[nm][i] = 'X'; });

      // 6) Pagi 2 orang atau lebih: minimal 1 orang CG
      aturCG(tn, i, false);
    });
    o.staf.forEach(function (x) {
      var nm = x.nama, g = grupDari_(cell[nm][i]);
      if (g) {
        beruntun[nm]++; prevGrup[nm] = g; cacahGrup[nm][g]++;
        kerjaBulan[nm][mon[i]] = (kerjaBulan[nm][mon[i]] || 0) + 1;
      } else { beruntun[nm] = 0; prevGrup[nm] = null; }
    });
  }

  // ---- perbaikan: pindahkan orang dari shift yang kelebihan ke shift yang kekurangan (hari & tim sama) ----
  var demAkhir = function (tn, i) {
    var d0 = demFor(tn, i), dm = { P: d0.P, S: d0.S, M: d0.M };
    if (d0.tambahMiddle && byTim[tn].some(function (nm) { return info[nm].status === 'MAGANG' && kodePendek(cell[nm][i]); })) dm.S += 1;
    return dm;
  };
  var hitungGrup = function (tn, i) {
    var cnt = { P: 0, S: 0, M: 0 };
    byTim[tn].forEach(function (nm) { var g = grupDari_(cell[nm][i]); if (g) cnt[g]++; });
    return cnt;
  };
  var bisaPindah = function (nm, tn, i, dari, ke, dm) {
    if (tetap[nm] && tetap[nm][i]) return false;
    if (info[nm].status === 'PKL') return false;
    if (statusKM(nm) && ke === 'S') return false;
    var sebelum = i > 0 ? grupDari_(cell[nm][i - 1]) : ((akhir[nm] || {}).grup || null);
    var sesudah = i < L - 1 ? grupDari_(cell[nm][i + 1]) : null;
    if (ke === 'P' && sebelum === 'M') return false;
    if (ke === 'M' && sesudah === 'P') return false;
    if (samaDenganMitra(nm, ke, i)) return false;
    var tidakMagang = 0, magang = 0, tidakMagangDi = 0, magangDi = 0;
    byTim[tn].forEach(function (n2) {
      if (n2 === nm) return;
      var g2 = grupDari_(cell[n2][i]);
      if (g2 === ke) { if (info[n2].status === 'MAGANG') magangDi++; else tidakMagangDi++; }
      if (g2 === dari) { if (info[n2].status === 'MAGANG') magang++; else tidakMagang++; }
    });
    if (info[nm].status === 'MAGANG' && !(tidakMagangDi >= 1 || dm[ke] <= 1)) return false;
    if (info[nm].status !== 'MAGANG' && magang > 0 && tidakMagang === 0 && dm[dari] > 1) return false; // jangan tinggalkan magang tanpa pendamping
    return true;
  };
  for (var pass = 0; pass < 3; pass++) {
    for (var i4 = 0; i4 < L; i4++) {
      urut.forEach(function (tn) {
        var dm = demAkhir(tn, i4), cnt = hitungGrup(tn, i4);
        ['P', 'S', 'M'].forEach(function (gs) {
          while (cnt[gs] < dm[gs]) {
            var pindah = null, dariG = null;
            ['P', 'S', 'M'].forEach(function (go) {
              if (pindah || go === gs || cnt[go] <= dm[go]) return;
              byTim[tn].forEach(function (nm) {
                if (pindah || grupDari_(cell[nm][i4]) !== go) return;
                if (bisaPindah(nm, tn, i4, go, gs, dm)) { pindah = nm; dariG = go; }
              });
            });
            if (!pindah) break;
            var pend = statusKM(pindah) && kodePendek(cell[pindah][i4]);
            cell[pindah][i4] = pilihKode(pindah, gs, tn, pend, i4);
            cnt[gs]++; cnt[dariG]--;
            dm = demAkhir(tn, i4);
          }
        });
      });
    }
  }
  for (var i5 = 0; i5 < L; i5++) urut.forEach(function (tn) { aturCG(tn, i5, true); });
  for (var i6 = 0; i6 < L; i6++) {
    urut.forEach(function (tn) {
      var dm = demAkhir(tn, i6), cnt = hitungGrup(tn, i6);
      ['P', 'S', 'M'].forEach(function (g) {
        if (cnt[g] < dm[g]) kurang.push({ tgl: lab[i6], tim: tn, g: g, n: dm[g] - cnt[g] });
        else if (cnt[g] > dm[g]) lebih.push({ tgl: lab[i6], tim: tn, g: g, n: cnt[g] - dm[g] });
      });
    });
  }

  // ---- pemeriksaan akhir ----
  var ringkasTim = function (daftar, kata) {
    var per = {};
    daftar.forEach(function (k) { per[k.tim] = per[k.tim] || { n: 0, contoh: [] }; per[k.tim].n++; if (per[k.tim].contoh.length < 3) per[k.tim].contoh.push(k.tgl + ' ' + NAMA_GRUP_[k.g]); });
    Object.keys(per).forEach(function (tn) {
      warn.push(tn + ': ' + per[tn].n + ' slot ' + kata + '. Contoh: ' + per[tn].contoh.join(', ') + '.');
    });
  };
  ringkasTim(kurang, 'kekurangan orang (jumlah di tab Kebutuhan Shift tidak terpenuhi)');
  ringkasTim(lebih, 'kelebihan orang (kontrak/magang tidak bisa dikurangi karena jumlah Off tetap)');
  if (tanpaPendamping.length) warn.push('Magang tanpa pendamping ' + tanpaPendamping.length + ' kali. Contoh: ' + tanpaPendamping.slice(0, 3).join(', ') + '.');

  var sudahWarnPasang = {};
  for (var i7 = 0; i7 < L; i7++) {
    Object.keys(mitraBeda).forEach(function (nm) {
      var g = grupDari_(cell[nm][i7]);
      if (!g) return;
      mitraBeda[nm].forEach(function (m) {
        var key = [nm, m].sort().join('|');
        if (grupDari_(cell[m][i7]) === g && !sudahWarnPasang[key + i7]) {
          sudahWarnPasang[key + i7] = true;
          if (nm < m) warn.push(lab[i7] + ': ' + nm + ' dan ' + m + ' satu shift (' + NAMA_GRUP_[g] + ') padahal tidak boleh; tidak ada pilihan lain yang cocok dengan kebutuhan tim.');
        }
      });
    });
  }
  var jumlahPendek = {};
  o.staf.forEach(function (x) {
    var c = cell[x.nama], run = 0, maxRun = 0, pend = 0;
    for (var i2 = 0; i2 < L; i2++) {
      if (sedangKerja_(c[i2])) { run++; if (run > maxRun) maxRun = run; } else run = 0;
      if (i2 > 0 && grupDari_(c[i2 - 1]) === 'M' && grupDari_(c[i2]) === 'P') warn.push(x.nama + ': Siang lalu Pagi di ' + lab[i2] + ' (dari request/kode tetap).');
      if (kodePendek(c[i2])) { pend++; if (akhirPekan(i2) && statusKM(x.nama)) warn.push(x.nama + ': jam pendek di akhir pekan/libur (' + lab[i2] + ') dari request/kode tetap.'); }
    }
    if (statusKM(x.nama)) {
      jumlahPendek[x.nama] = pend;
      if (pend !== o.off) warn.push(x.nama + ': jam pendek ' + pend + ' hari, seharusnya ' + o.off + ' hari.');
      if (c.some(function (k) { var b = kodeDasar_(k); return b === 'CK' || b === 'CL'; })) warn.push(x.nama + ' memakai CK/CL dari request (aturan biasa: kontrak & magang tidak boleh CK/CL).');
    }
    if (x.status !== 'PKL' && maxRun > MAKS_BERUNTUN_) warn.push(x.nama + ' kerja ' + maxRun + ' hari berturut-turut.');
  });

  var ringkas = { ppm: {}, pkl: {}, off: {}, pendek: jumlahPendek };
  o.staf.forEach(function (x) {
    var c = cell[x.nama];
    if (x.status === 'PPM') {
      var per = {}; c.forEach(function (k, i) { if (sedangKerja_(k)) per[mon[i]] = (per[mon[i]] || 0) + 1; });
      per[bulanAwal] = (per[bulanAwal] || 0) + (prior[x.nama] || 0);
      ringkas.ppm[x.nama] = per;
    } else if (x.status === 'PKL') {
      var pk = {}; c.forEach(function (k, i) { if (sedangKerja_(k)) pk[mon[i]] = (pk[mon[i]] || 0) + 1; });
      pk[bulanAwal] = (pk[bulanAwal] || 0) + (prior[x.nama] || 0);
      ringkas.pkl[x.nama] = pk;
    } else {
      ringkas.off[x.nama] = c.filter(function (k) { return k === 'X'; }).length;
    }
  });

  var teams = urut.map(function (tn) {
    return { name: 'TIM ' + tn, people: byTim[tn].map(function (nm) { return { name: nm, codes: cell[nm] }; }) };
  });
  return {
    dates: lab,
    days: wd.map(function (w) { return IMP_HARI_[w]; }),
    teams: teams, peringatan: warn, ringkas: ringkas, libur: liburLabel
  };
}

function buatJadwalOtomatis_(req) {
  var off = Number(req.off);
  if (off !== 4 && off !== 5) return { ok: false, msg: 'Jumlah Off harus 4 atau 5.' };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s1 = cariSheet1_(ss);
  if (!s1 || !s1.getLastRow()) return { ok: false, msg: 'Sheet1 kosong. Jadwal otomatis memakai periode berjalan sebagai acuan.' };
  var ref = parseJadwalImp_(s1.getDataRange().getDisplayValues());
  if (!ref || !ref.dates.length) return { ok: false, msg: 'Jadwal di Sheet1 tidak terbaca.' };

  var sk = siklusBerikut_();
  var namaDraf = (AWALAN_DRAF_ + labelHari_(sk.awal) + ' s.d. ' + labelHari_(sk.akhir)).replace(/[:\\\/?*\[\]]/g, '-').slice(0, 100);
  if (ss.getSheetByName(namaDraf) && !req.timpa) {
    return { ok: false, perluTimpa: true, nama: namaDraf, msg: 'Draf "' + namaDraf + '" sudah ada. Membuat jadwal otomatis akan menimpanya.' };
  }

  var st = siapkanStaf_(ss, ref);
  // request staff untuk periode berikutnya
  var fixed = {};
  var shReq = ss.getSheetByName(NAMA_REQUEST_);
  var nReq = 0;
  if (shReq) {
    bacaRequest_(shReq).forEach(function (r) {
      if (r.status === 'Batal') return;
      var d1 = bacaIso_(r.dari), d2 = bacaIso_(r.sampai);
      if (!d1 || !d2 || d1 < sk.awal || d2 > sk.akhir || !r.kode) return;
      fixed[r.nama] = fixed[r.nama] || {};
      labelRentang_(d1, d2).forEach(function (l) { fixed[r.nama][l] = r.kode; });
      nReq++;
    });
  }
  // Off tetap per orang (hari dalam seminggu): dipasang sampai jatah Off periode habis, sisanya tetap kerja
  var catOff = [];
  var offTetap = (req.offTetap && typeof req.offTetap === 'object') ? req.offTetap : {};
  var statusDari = {};
  st.daftar.forEach(function (x) { statusDari[String(x.nama).trim().toUpperCase()] = x.status; });
  var NAMA_HARI_ = ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu', 'Minggu'];
  Object.keys(offTetap).forEach(function (kn) {
    var nm = String(kn).trim().toUpperCase(), hk = Math.floor(Number(offTetap[kn])) - 1;
    if (!(hk >= 0 && hk <= 6)) return;
    if (statusDari[nm] === undefined) { catOff.push(nm + ': nama tidak ditemukan di daftar staf, Off tetap dilewati.'); return; }
    var km = (statusDari[nm] === 'KONTRAK' || statusDari[nm] === 'MAGANG');
    fixed[nm] = fixed[nm] || {};
    var ada = 0;
    Object.keys(fixed[nm]).forEach(function (l) { if (fixed[nm][l] === 'X') ada++; });
    var dipasang = 0, tinggal = [];
    for (var t = sk.awal.getTime(); t <= sk.akhir.getTime(); t += 86400000) {
      var dt = new Date(t);
      if (hariKe_(dt) !== hk) continue;
      var lb = labelHari_(dt);
      if (fixed[nm][lb]) continue;
      if (km && ada >= off) { tinggal.push(lb); continue; }
      fixed[nm][lb] = 'X'; ada++; dipasang++;
    }
    catOff.push(nm + ': Off tetap tiap ' + NAMA_HARI_[hk] + ' dipasang ' + dipasang + ' hari' + (tinggal.length ? '; ' + NAMA_HARI_[hk] + ' ' + tinggal.join(', ') + ' tetap masuk karena jatah Off ' + off + ' hari sudah habis.' : '.'));
  });
  // hari kerja bulan awal yang sudah ada di jadwal berjalan (untuk batas bulanan)
  var prior = {};
  Object.keys(ref.teams).forEach(function (tk) {
    Object.keys(ref.teams[tk]).forEach(function (nm) {
      var N = String(nm).trim().toUpperCase(), n = 0;
      ref.dates.forEach(function (l, i) {
        var lb = labelKeBulanTgl_(l);
        if (lb && lb.m === sk.awal.getUTCMonth() + 1 && lb.d <= 20 && sedangKerja_(ref.teams[tk][nm][i])) n++;
      });
      prior[N] = n;
    });
  });

  var keb = siapkanKebutuhan_(ss, st.urutTim);
  var hasil = bangunJadwal_({ awal: sk.awal, akhir: sk.akhir, staf: st.daftar, urutTim: st.urutTim, ref: ref, fixed: fixed, off: off, prior: prior, kebutuhan: keb.peta, liburTambahan: liburTambahan_() });
  if (keb.tanpa.length) hasil.peringatan.unshift('Tim ' + keb.tanpa.join(', ') + ' tidak ada di tab "' + NAMA_KEBUTUHAN_ + '", memakai pola periode lalu. Samakan nama tim bila perlu.');
  if (keb.tidakAda.length) hasil.peringatan.unshift('Di tab "' + NAMA_KEBUTUHAN_ + '" ada tim yang tidak cocok dengan jadwal: ' + keb.tidakAda.join(', ') + '.');
  if (catOff.length) {
    var gridCek = { dates: hasil.dates, days: hasil.days, teams: {} };
    if (Array.isArray(hasil.teams)) hasil.teams.forEach(function (t) { gridCek.teams[t.name] = {}; t.people.forEach(function (pp) { gridCek.teams[t.name][pp.name] = pp.codes; }); });
    else gridCek.teams = hasil.teams;
    var kurang = cekGrid_(gridCek, ss).filter(function (x) { return x.jenis === 'kurang'; });
    if (kurang.length) catOff.push('Dengan Off tetap ini ada ' + kurang.length + ' kekurangan shift tim, contoh: ' + kurang.slice(0, 3).map(function (x) { return x.pesan; }).join('; ') + '. Lihat tombol Cek pada draf.');
    hasil.peringatan = catOff.concat(hasil.peringatan);
  }
  var simpan = simpanDraf_({ dates: hasil.dates, days: hasil.days, teams: hasil.teams, jatah: off });

  var cat = hasil.peringatan.slice(0, 12);
  if (hasil.peringatan.length > 12) cat.push('… dan ' + (hasil.peringatan.length - 12) + ' catatan lain.');
  var ppmMaks = 0;
  Object.keys(hasil.ringkas.ppm).forEach(function (nm) { Object.keys(hasil.ringkas.ppm[nm]).forEach(function (m) { ppmMaks = Math.max(ppmMaks, hasil.ringkas.ppm[nm][m]); }); });
  var info = 'Jadwal otomatis dibuat sebagai draf "' + simpan.nama + '". Jumlah Off kontrak/magang: ' + off + ' hari. ' +
    nReq + ' request staff dipakai. PPM tertinggi ' + ppmMaks + ' hari per bulan (batas ' + PPM_MAKS_ + '). Sheet1 tidak diubah.';
  if (hasil.libur && hasil.libur.length) info += ' Hari libur/perayaan dijadwalkan seperti Minggu: ' + hasil.libur.join(', ') + '.';
  if (keb.dibuat) info += ' Tab "' + NAMA_KEBUTUHAN_ + '" baru dibuat berisi jumlah orang per shift tiap tim, silakan dicek.';
  if (st.tabBaru) info += ' Tab "' + NAMA_STAF_ + '" baru dibuat dari jadwal berjalan: PERIKSA kolom Status (Kontrak/Magang/PPM/PKL) tiap orang, lalu buat ulang jadwal kalau ada yang salah.';
  else if (st.baru.length) info += ' Orang baru masuk tab "' + NAMA_STAF_ + '" sebagai KONTRAK: ' + st.baru.join(', ') + '.';
  return { ok: true, nama: simpan.nama, msg: info, catatan: cat };
}


// ============================================================
// PUTARAN 4: kuota off per hari, cek jadwal, tukar shift, request milik sendiri
// ============================================================

// ----- Kuota Off per tim per hari (request Off/Cuti) -----
var KUNCI_KUOTA_ = 'REQ_KUOTA_OFF';

function petaTim_(ss) {
  var tim = {}, ukuran = {};
  ss.getSheets().forEach(function (sh) {
    var n = sh.getName();
    if (n.toLowerCase() !== IMP_SHEET_NAME_.toLowerCase() && n.indexOf(AWALAN_DRAF_) !== 0) return;
    if (!sh.getLastRow()) return;
    var d = parseJadwalImp_(sh.getDataRange().getDisplayValues());
    if (!d) return;
    Object.keys(d.teams).forEach(function (t) {
      var tn = timNorm_(t);
      Object.keys(d.teams[t]).forEach(function (nm) {
        var N = String(nm).trim().toUpperCase();
        if (!tim[N]) tim[N] = tn;
      });
    });
  });
  Object.keys(tim).forEach(function (n) { ukuran[tim[n]] = (ukuran[tim[n]] || 0) + 1; });
  return { tim: tim, ukuran: ukuran };
}

function bacaOverrideKuota_() {
  try {
    var o = JSON.parse(PropertiesService.getScriptProperties().getProperty(KUNCI_KUOTA_) || '{}');
    return o && typeof o === 'object' ? o : {};
  } catch (e) { return {}; }
}

function kebutuhanSekarang_(ss) {
  var sh = ss.getSheetByName(NAMA_KEBUTUHAN_);
  return sh && sh.getLastRow() > 1 ? bacaKebutuhan_(sh) : null;
}

// Bawaan: jumlah anggota tim dikurangi kebutuhan shift hari itu (minimal 1). Admin bisa mengisi angka tetap per tim.
function kuotaTanggal_(tn, dt, ukuran, kebutuhan, override) {
  var o = Number(override[tn]);
  if (o >= 1) return Math.floor(o);
  var size = ukuran[tn] || 0;
  var jenis = (hariKe_(dt) >= 5 || liburDate_(dt)) ? 'AKHIR' : 'BIASA';
  var k = kebutuhan && kebutuhan[tn] && kebutuhan[tn][jenis];
  if (k) return Math.max(1, size - (k.P + k.S + k.M));
  return Math.max(1, Math.floor(size / 2));
}

function tanggalPenuh_(ss, v) {
  var hasil = { penuh: {}, ket: '' };
  var pt = petaTim_(ss), tn = pt.tim[v.nama];
  if (!tn) return hasil;
  var kb = kebutuhanSekarang_(ss), ov = bacaOverrideKuota_(), cnt = {};
  bacaRequest_(sheetRequest_(ss)).forEach(function (r) {
    if (r.status === 'Batal' || r.nama === v.nama || (r.kode !== 'X' && r.kode !== 'AL')) return;
    if (pt.tim[r.nama] !== tn) return;
    var a = bacaIso_(r.dari), b = bacaIso_(r.sampai);
    if (!a || !b) return;
    for (var t = a.getTime(); t <= b.getTime(); t += 86400000) {
      var k = isoDari_(new Date(t));
      cnt[k] = (cnt[k] || 0) + 1;
    }
  });
  for (var t2 = v.dari.getTime(); t2 <= v.sampai.getTime(); t2 += 86400000) {
    var dt = new Date(t2), iso = isoDari_(dt);
    var batas = kuotaTanggal_(tn, dt, pt.ukuran, kb, ov);
    if ((cnt[iso] || 0) >= batas) {
      hasil.penuh[iso] = true;
      if (!hasil.ket) hasil.ket = 'kuota Off tim ' + tn + ' maksimal ' + batas + ' orang per hari';
    }
  }
  return hasil;
}

function kuotaGet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pt = petaTim_(ss), kb = kebutuhanSekarang_(ss), ov = bacaOverrideKuota_();
  var senin = new Date(Date.UTC(2027, 0, 4)), sabtu = new Date(Date.UTC(2027, 0, 9));
  var list = Object.keys(pt.ukuran).sort().map(function (t) {
    return {
      tim: t, jumlah: pt.ukuran[t],
      diatur: Number(ov[t]) >= 1 ? Math.floor(Number(ov[t])) : '',
      bawaanBiasa: kuotaTanggal_(t, senin, pt.ukuran, kb, {}),
      bawaanAkhir: kuotaTanggal_(t, sabtu, pt.ukuran, kb, {})
    };
  });
  return { ok: true, tim: list };
}

function kuotaSimpan_(kuota) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!kuota || typeof kuota !== 'object') return { ok: false, msg: 'Data kuota tidak valid.' };
  var pt = petaTim_(ss), simpan = {};
  var keys = Object.keys(kuota);
  for (var i = 0; i < keys.length; i++) {
    var t = timNorm_(keys[i]), v = kuota[keys[i]];
    if (pt.ukuran[t] === undefined) return { ok: false, msg: 'Tim "' + keys[i] + '" tidak dikenal.' };
    if (v === '' || v === null) continue;
    var n = Number(v);
    if (!(n >= 1 && n <= 50) || Math.floor(n) !== n) return { ok: false, msg: 'Kuota ' + t + ' harus angka bulat 1 sampai 50 (kosongkan untuk memakai hitungan otomatis).' };
    simpan[t] = n;
  }
  PropertiesService.getScriptProperties().setProperty(KUNCI_KUOTA_, JSON.stringify(simpan));
  var j = Object.keys(simpan).length;
  return { ok: true, msg: j ? 'Kuota Off disimpan untuk ' + j + ' tim. Tim lain memakai hitungan otomatis.' : 'Semua tim memakai hitungan otomatis (jumlah anggota dikurangi kebutuhan shift).' };
}

// ----- Cek jadwal: temuan yang perlu dilihat admin sebelum jadwal diaktifkan -----
function liburLabel_(label) {
  var lb = labelKeBulanTgl_(label);
  if (!lb) return false;
  var y = hariIni_().getUTCFullYear();
  return liburDate_(new Date(Date.UTC(y, lb.m - 1, lb.d))) || liburDate_(new Date(Date.UTC(y + 1, lb.m - 1, lb.d)));
}

function cekGrid_(d, ss) {
  var kb = kebutuhanSekarang_(ss), ppm = {}, temuan = [], n = d.dates.length;
  namaPPM_().forEach(function (x) { ppm[x] = 1; });
  var tambah = function (jenis, pesan) { temuan.push({ jenis: jenis, pesan: pesan }); };
  Object.keys(d.teams).forEach(function (tname) {
    var tn = timNorm_(tname), orang = d.teams[tname], names = Object.keys(orang), i;
    for (i = 0; i < n; i++) {
      var hit = { P: 0, S: 0, M: 0 };
      names.forEach(function (nm) { var gp = grupDari_(orang[nm][i]); if (gp) hit[gp]++; });
      var akhir = d.days[i] === 'SABTU' || d.days[i] === 'MINGGU' || liburLabel_(d.dates[i]);
      var k = kb && kb[tn] && kb[tn][akhir ? 'AKHIR' : 'BIASA'];
      ['P', 'S', 'M'].forEach(function (g) {
        var butuh = k ? k[g] : (g === 'S' ? 0 : 1);
        if (hit[g] < butuh) tambah('kurang', tn + ' ' + d.dates[i] + ': shift ' + NAMA_GRUP_[g] + ' ' + hit[g] + ' orang (butuh ' + butuh + ')');
      });
    }
    names.forEach(function (nm) {
      var kd = orang[nm], run = 0;
      for (i = 0; i < n; i++) {
        var g1 = grupDari_(kd[i]);
        if (i + 1 < n && g1 === 'M' && grupDari_(kd[i + 1]) === 'P') tambah('malam-pagi', nm + ' (' + tn + '): siang tanggal ' + d.dates[i] + ' langsung pagi tanggal ' + d.dates[i + 1]);
        if (g1) { run++; if (run === MAKS_BERUNTUN_ + 1) tambah('beruntun', nm + ' (' + tn + '): masuk lebih dari ' + MAKS_BERUNTUN_ + ' hari berturut-turut mulai ' + d.dates[i - MAKS_BERUNTUN_]); }
        else run = 0;
      }
      if (ppm[String(nm).trim().toUpperCase()]) {
        var bulan = {};
        for (i = 0; i < n; i++) {
          var lb = labelKeBulanTgl_(d.dates[i]);
          if (lb && grupDari_(kd[i])) bulan[lb.m] = (bulan[lb.m] || 0) + 1;
        }
        Object.keys(bulan).forEach(function (m) {
          if (bulan[m] > PPM_MAKS_) tambah('ppm', nm + ' (PPM): ' + bulan[m] + ' hari masuk di bulan ' + NAMA_BULAN_ID_[m - 1] + ' (maks ' + PPM_MAKS_ + ')');
        });
      }
    });
  });
  return temuan;
}

function cekJadwal_(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), d, nama = '';
  if (req.teams) {
    var salah = validasiImport_(req);
    if (salah) return { ok: false, msg: salah };
    d = { dates: req.dates, days: req.days, teams: {} };
    req.teams.forEach(function (t) {
      d.teams[t.name] = {};
      t.people.forEach(function (p) { d.teams[t.name][p.name] = p.codes; });
    });
  } else {
    nama = String(req.nama || '');
    var sh = nama ? ((nama.indexOf(AWALAN_DRAF_) === 0 || nama.indexOf('Arsip ') === 0) ? ss.getSheetByName(nama) : null) : cariSheet1_(ss);
    if (!sh) return { ok: false, msg: 'Jadwal tidak ditemukan.' };
    d = parseJadwalImp_(sh.getDataRange().getDisplayValues());
    if (!d) return { ok: false, msg: 'Jadwal tidak terbaca.' };
  }
  var temuan = cekGrid_(d, ss), ring = {};
  temuan.forEach(function (x) { ring[x.jenis] = (ring[x.jenis] || 0) + 1; });
  return { ok: true, jumlah: temuan.length, ringkas: ring, temuan: temuan.slice(0, 60), terpotong: temuan.length > 60 };
}

// ----- Request milik sendiri: staff membatalkan requestnya selama jendela request terbuka -----
function batalRequestSaya_(req) {
  if (!jendelaRequest_().buka) return { ok: false, msg: 'Request sedang ditutup, pembatalan hanya bisa lewat admin.' };
  var nama = String(req.nama || '').trim().toUpperCase();
  var no = Math.floor(Number(req.no));
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NAMA_REQUEST_);
  if (!nama || !sh || !(no >= 2) || no > sh.getLastRow()) return { ok: false, msg: 'Request tidak ditemukan.' };
  var rec = bacaRequest_(sh).filter(function (r) { return r.no === no; })[0];
  if (!rec || rec.nama !== nama) return { ok: false, msg: 'Request ini bukan milik ' + (nama || 'kamu') + '.' };
  return batalRequest_(no);
}

// ----- Tukar shift antar staff (satu tim, tanggal sama): teman setuju lalu admin menerapkan -----
var NAMA_TUKAR_ = 'Tukar Shift';
var KOLOM_TUKAR_ = ['Waktu', 'Pemohon', 'Teman', 'Tanggal', 'Kode pemohon', 'Kode teman', 'Status', 'Catatan'];
var TUKAR_AKTIF_ = ['Menunggu teman', 'Disetujui teman'];
var MAKS_TUKAR_AKTIF_ = 3;

function sheetTukar_(ss) {
  var sh = ss.getSheetByName(NAMA_TUKAR_);
  if (sh) return sh;
  sh = ss.insertSheet(NAMA_TUKAR_, ss.getNumSheets());
  var h = sh.getRange(1, 1, 1, KOLOM_TUKAR_.length);
  h.setNumberFormat('@');
  h.setValues([KOLOM_TUKAR_]);
  h.setFontWeight('bold');
  h.setBackground('#fff0b8');
  return sh;
}

function bacaTukar_(sh) {
  var g = sh.getDataRange().getDisplayValues(), out = [];
  for (var i = 1; i < g.length; i++) {
    if (!String(g[i][1] || '').trim()) continue;
    out.push({
      no: i + 1, waktu: String(g[i][0] || ''),
      pemohon: String(g[i][1]).trim().toUpperCase(), teman: String(g[i][2] || '').trim().toUpperCase(),
      tanggal: String(g[i][3] || '').trim(), kodeP: String(g[i][4] || '').trim(), kodeT: String(g[i][5] || '').trim(),
      status: String(g[i][6] || '').trim(), catatan: String(g[i][7] || '')
    });
  }
  return out;
}

function setStatusTukar_(sh, no, status, catatan) {
  var rg = sh.getRange(no, 7, 1, 2);
  rg.setNumberFormat('@');
  rg.setValues([[status, catatan || '']]);
}

// Kode dan tim seseorang di Sheet1 pada tanggal ISO tertentu.
function selSheet1_(ss, nama, iso) {
  var sh = cariSheet1_(ss);
  if (!sh) return { err: 'Sheet1 tidak ditemukan.' };
  var d = parseJadwalImp_(sh.getDataRange().getDisplayValues());
  if (!d) return { err: 'Jadwal berjalan tidak terbaca.' };
  var dt = bacaIso_(iso);
  if (!dt) return { err: 'Tanggal tidak valid.' };
  var label = labelHari_(dt), idx = -1, i;
  for (i = 0; i < d.dates.length; i++) if (samaTanggal_(d.dates[i], label)) { idx = i; break; }
  if (idx < 0) return { err: 'Tanggal ' + label + ' tidak ada di jadwal berjalan.' };
  var hasil = null;
  Object.keys(d.teams).forEach(function (t) {
    Object.keys(d.teams[t]).forEach(function (n) {
      if (!hasil && String(n).trim().toUpperCase() === nama) hasil = { tim: t, kode: String(d.teams[t][n][idx] || '').trim() };
    });
  });
  return hasil || { err: 'Nama ' + nama + ' tidak ada di jadwal berjalan.' };
}

// ----- WhatsApp pribadi untuk tukar shift (nomor di tab "Kontak WA", baris ADMIN untuk admin) -----
var NAMA_KONTAK_ = 'Kontak WA';
var WEBAPP_URL_DEFAULT_ = 'http://andrecool.my.id/jadwal/';

function normNomor_(v) {
  var d = String(v || '').replace(/\D/g, '');
  if (!d) return '';
  if (d.indexOf('0') === 0) d = '62' + d.slice(1);
  else if (d.indexOf('8') === 0) d = '62' + d;
  return (d.length >= 10 && d.length <= 15) ? d : '';
}

function bacaKontak_(ss) {
  var sh = ss.getSheetByName(NAMA_KONTAK_), peta = {};
  if (!sh) return peta;
  var g = sh.getDataRange().getDisplayValues();
  for (var i = 1; i < g.length; i++) {
    var nm = String(g[i][0] || '').trim().toUpperCase(), no = normNomor_(g[i][1]);
    if (nm && no) peta[nm] = no;
  }
  return peta;
}

// Buat tab "Kontak WA" bila belum ada, berisi baris ADMIN + semua nama di jadwal berjalan; nomor diisi manual.
function siapkanKontak_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(NAMA_KONTAK_), baru = false;
  if (!sh) {
    sh = ss.insertSheet(NAMA_KONTAK_, ss.getNumSheets());
    sh.getRange(1, 1, 1, 3).setValues([['Nama', 'No. WhatsApp', 'Catatan']]).setFontWeight('bold').setBackground('#fff0b8');
    sh.getRange(1, 5).setValue('Isi nomor WA tiap staf (contoh 081234567890 atau 6281234567890). Baris ADMIN = nomor admin yang menerima permintaan ACC tukar shift. Dipakai untuk pemberitahuan tukar shift.').setFontColor('#666666');
    sh.getRange(2, 2, 400, 1).setNumberFormat('@');
    sh.setFrozenRows(1); sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 170);
    baru = true;
  }
  var ada = {};
  sh.getDataRange().getDisplayValues().forEach(function (r, i) { if (i) ada[String(r[0]).trim().toUpperCase()] = 1; });
  var tambah = [];
  if (!ada['ADMIN']) tambah.push(['ADMIN', '', 'nomor admin (penerima permintaan ACC)']);
  try {
    var sh1 = cariSheet1_(ss), d = sh1 ? parseJadwalImp_(sh1.getDataRange().getDisplayValues()) : null;
    if (d) Object.keys(d.teams).forEach(function (t) { Object.keys(d.teams[t]).forEach(function (n) { var u = String(n).trim().toUpperCase(); if (!ada[u]) { ada[u] = 1; tambah.push([u, '', '']); } }); });
  } catch (e) { /* abaikan */ }
  if (tambah.length) {
    var r0 = sh.getLastRow() + 1;
    sh.getRange(r0, 1, tambah.length, 3).setValues(tambah);
    sh.getRange(r0, 2, tambah.length, 1).setNumberFormat('@');
  }
  return { ok: true, msg: (baru ? 'Tab "' + NAMA_KONTAK_ + '" dibuat. ' : 'Tab "' + NAMA_KONTAK_ + '" diperbarui. ') + tambah.length + ' nama ditambahkan. Isi kolom No. WhatsApp (baris ADMIN untuk nomor admin).' };
}

function linkTukar_(no) {
  var base = PropertiesService.getScriptProperties().getProperty('WEBAPP_URL') || WEBAPP_URL_DEFAULT_;
  return base + (base.indexOf('?') >= 0 ? '&' : '?') + 'tukar=' + no;
}

// Kirim WA pribadi ke satu nama (atau 'ADMIN'). Mengembalikan { ok, ket } tanpa pernah melempar error.
function kirimWAPribadi_(nama, pesan) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), u = String(nama).trim().toUpperCase();
    var no = bacaKontak_(ss)[u];
    if (!no) return { ok: false, ket: (u === 'ADMIN' ? 'nomor admin' : 'nomor ' + u) + ' belum diisi di tab "' + NAMA_KONTAK_ + '"' };
    if (typeof CONFIG === 'undefined' || !CONFIG.FONNTE_TOKEN) return { ok: false, ket: 'token Fonnte tidak ditemukan (Notifikasi.gs)' };
    var res = UrlFetchApp.fetch('https://api.fonnte.com/send', { method: 'post', headers: { Authorization: CONFIG.FONNTE_TOKEN }, payload: { target: no, message: pesan, countryCode: '62' }, muteHttpExceptions: true });
    var b = JSON.parse(res.getContentText());
    return b.status === true ? { ok: true, ket: 'terkirim ke ' + u } : { ok: false, ket: 'Fonnte menolak: ' + (b.reason || res.getContentText()).slice(0, 80) };
  } catch (e) { return { ok: false, ket: 'gagal kirim: ' + e.message }; }
}


// ----- Kirim jadwal tanggal/rentang pilihan ke WhatsApp ADMIN (format sama dengan pesan harian jam 21) -----
var MAKS_HARI_KIRIM_ADMIN_ = 14;

function bangunPesanAdmin_(req) {
  if (typeof parseRows_ !== 'function' || typeof buatPesan_ !== 'function' || typeof cariIndexTanggal_ !== 'function')
    return { ok: false, msg: 'Fungsi pesan harian (Notifikasi.gs) tidak ditemukan di project ini.' };
  var re = /^(\d{4})-(\d{2})-(\d{2})$/, a = re.exec(String(req.awal || '')), b = re.exec(String(req.akhir || req.awal || ''));
  if (!a || !b) return { ok: false, msg: 'Pilih tanggal awal (dan akhir bila lebih dari satu hari).' };
  var d1 = new Date(Date.UTC(+a[1], +a[2] - 1, +a[3])), d2 = new Date(Date.UTC(+b[1], +b[2] - 1, +b[3]));
  if (d2 < d1) return { ok: false, msg: 'Tanggal akhir tidak boleh sebelum tanggal awal.' };
  var n = Math.round((d2 - d1) / 86400000) + 1;
  if (n > MAKS_HARI_KIRIM_ADMIN_) return { ok: false, msg: 'Maksimal ' + MAKS_HARI_KIRIM_ADMIN_ + ' hari sekali kirim (kamu memilih ' + n + ').' };
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh1 = cariSheet1_(ss);
  if (!sh1) return { ok: false, msg: 'Jadwal berjalan (Sheet1) tidak ditemukan.' };
  var data = parseRows_(sh1.getDataRange().getDisplayValues());
  if (!data) return { ok: false, msg: 'Format Sheet1 tidak dikenali.' };
  var pesan = [], tidakAda = [];
  for (var k = 0; k < n; k++) {
    var dt = new Date(d1.getTime() + k * 86400000), hari = dt.getUTCDate(), bulan = dt.getUTCMonth();
    var idx = cariIndexTanggal_(data.dates, hari, bulan);
    var label = ('0' + hari).slice(-2) + '-' + ('0' + (bulan + 1)).slice(-2) + '-' + dt.getUTCFullYear();
    var selisih = Math.abs(dt.getTime() - Date.now()) / 86400000;
    if (selisih > 70) { tidakAda.push(label); continue; }   // kolom jadwal tidak memuat tahun: tolak tanggal yang jauh dari hari ini
    if (idx < 0) { tidakAda.push(label); continue; }
    pesan.push({ tanggal: label, teks: String(buatPesan_(data, idx)).replace('JADWAL BESOK - FANTASTIC 4', 'JADWAL - FANTASTIC 4') });
  }
  return { ok: true, pesan: pesan, tidakAda: tidakAda };
}

function jadwalAdminDraf_(req) {
  var r = bangunPesanAdmin_(req);
  if (!r.ok) return r;
  if (!r.pesan.length) return { ok: false, msg: 'Tanggal yang dipilih tidak ada di jadwal berjalan (' + r.tidakAda.join(', ') + ').' };
  return { ok: true, jumlah: r.pesan.length, tidakAda: r.tidakAda, pesan: r.pesan };
}

function jadwalAdminKirim_(req) {
  var r = bangunPesanAdmin_(req);
  if (!r.ok) return r;
  if (!r.pesan.length) return { ok: false, msg: 'Tanggal yang dipilih tidak ada di jadwal berjalan (' + r.tidakAda.join(', ') + ').' };
  var terkirim = 0;
  for (var i = 0; i < r.pesan.length; i++) {
    var w = kirimWAPribadi_('ADMIN', r.pesan[i].teks);
    if (!w.ok) return { ok: false, msg: 'Gagal mengirim ke WA admin: ' + w.ket + '.' + (terkirim ? ' ' + terkirim + ' pesan sempat terkirim.' : '') };
    terkirim++;
    if (i < r.pesan.length - 1) Utilities.sleep(1500);
  }
  return { ok: true, msg: terkirim + ' pesan jadwal terkirim ke WhatsApp admin.' + (r.tidakAda.length ? ' Dilewati (tidak ada di jadwal): ' + r.tidakAda.join(', ') + '.' : ''), terkirim: terkirim };
}

function tukarAjukan_(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var p = String(req.pemohon || '').trim().toUpperCase(), t = String(req.teman || '').trim().toUpperCase();
  var iso = String(req.tanggal || '').trim(), dt = bacaIso_(iso);
  if (!p || !t || p.length > 40 || t.length > 40) return { ok: false, msg: 'Pilih namamu dan nama teman yang diajak tukar.' };
  if (p === t) return { ok: false, msg: 'Pilih teman yang berbeda dari dirimu.' };
  if (!dt) return { ok: false, msg: 'Tanggal tidak valid.' };
  var h = hariIni_();
  if (dt < h) return { ok: false, msg: 'Tanggal sudah lewat.' };
  if (dt.getTime() > h.getTime() + 70 * 86400000) return { ok: false, msg: 'Tanggal terlalu jauh.' };
  var a = selSheet1_(ss, p, iso), b = selSheet1_(ss, t, iso);
  if (a.err) return { ok: false, msg: a.err };
  if (b.err) return { ok: false, msg: b.err };
  if (!a.kode || !b.kode) return { ok: false, msg: 'Salah satu belum punya kode jadwal di tanggal itu.' };
  if (a.kode === 'AL' || b.kode === 'AL') return { ok: false, msg: 'Cuti (AL) tidak bisa ditukar.' };
  if (a.kode === b.kode) return { ok: false, msg: 'Kode kalian sama (' + a.kode + '), tidak perlu tukar.' };
  var sh = sheetTukar_(ss), baris = bacaTukar_(sh), aktifP = 0;
  for (var i = 0; i < baris.length; i++) {
    var r = baris[i];
    if (TUKAR_AKTIF_.indexOf(r.status) < 0) continue;
    if (r.pemohon === p) aktifP++;
    if (r.tanggal === iso && (r.pemohon === p || r.teman === p || r.pemohon === t || r.teman === t)) return { ok: false, msg: 'Sudah ada permintaan tukar aktif di tanggal itu yang melibatkan ' + p + ' atau ' + t + '.' };
  }
  if (aktifP >= MAKS_TUKAR_AKTIF_) return { ok: false, msg: p + ' sudah punya ' + MAKS_TUKAR_AKTIF_ + ' permintaan tukar yang belum selesai.' };
  var no = sh.getLastRow() + 1;
  var rg = sh.getRange(no, 1, 1, KOLOM_TUKAR_.length);
  rg.setNumberFormat('@');
  rg.setValues([[Utilities.formatDate(new Date(), IMP_TZ_, 'yyyy-MM-dd HH:mm'), p, t, iso, a.kode, b.kode, 'Menunggu teman', '']]);
  var ringkasT = p + ' ingin tukar dengan ' + t + ' tanggal ' + tglIndo_(dt) + (timNorm_(a.tim) === timNorm_(b.tim) ? '' : ' (lintas tim: ' + timNorm_(a.tim) + ' & ' + timNorm_(b.tim) + ')') + ':\n' + p + ' ' + a.kode + ' ⇄ ' + t + ' ' + b.kode;
  var wp = kirimWAPribadi_(t, '🔁 *PERMINTAAN TUKAR SHIFT*\n\n' + ringkasT + '\n\n' + t + ', buka link ini lalu pilih MAU atau TIDAK:\n' + linkTukar_(no));
  var ketWA = wp.ok ? ' WhatsApp pribadi ke ' + t + ' terkirim.' : '';
  if (!wp.ok) {
    kirimWA_('🔁 *PERMINTAAN TUKAR SHIFT*\n\n' + ringkasT + '\n\n' + t + ', silakan pilih Mau atau Tidak di webapp (tab Request > Tukar shift): ' + linkTukar_(no));
    ketWA = ' WA pribadi belum terkirim (' + wp.ket + '), jadi pemberitahuan dikirim ke grup.';
  }
  return { ok: true, msg: 'Permintaan tukar dikirim. Menunggu persetujuan ' + t + ' di webapp, lalu admin yang menerapkan.' + ketWA, no: no };
}

function tukarDaftar_(req) {
  var admin = pinValid_(req && req.pin);
  var nama = String((req && req.nama) || '').trim().toUpperCase();
  var hasil = { ok: true, admin: admin, list: [] };
  if (!admin && !nama) return hasil;
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NAMA_TUKAR_);
  if (!sh) return hasil;
  var batas = hariIni_().getTime() - 30 * 86400000, list = [], dPeringatan = null;
  if (admin) { try { var sh1 = cariSheet1_(SpreadsheetApp.getActiveSpreadsheet()); dPeringatan = sh1 ? parseJadwalImp_(sh1.getDataRange().getDisplayValues()) : null; } catch (e) { dPeringatan = null; } }
  bacaTukar_(sh).forEach(function (r) {
    var dt = bacaIso_(r.tanggal);
    if (!dt) return;
    var aktif = TUKAR_AKTIF_.indexOf(r.status) >= 0;
    if (dt.getTime() < batas && !aktif) return;
    if (!admin && r.pemohon !== nama && r.teman !== nama) return;
    var item = { no: r.no, pemohon: r.pemohon, teman: r.teman, tanggal: r.tanggal, kodeP: r.kodeP, kodeT: r.kodeT, status: r.status, catatan: r.catatan };
    if (admin && aktif && dPeringatan) {
      var pw = peringatanTukar_(dPeringatan, SpreadsheetApp.getActiveSpreadsheet(), r);
      item.tim = pw.tim; item.peringatan = pw.daftar;
    }
    list.push(item);
  });
  list.reverse();
  hasil.list = list.slice(0, 100);
  return hasil;
}

// Peringatan untuk admin: dampak tukar (kebutuhan shift per tim, siang->pagi, masuk beruntun) bila diterapkan.
function peringatanTukar_(d, ss, r) {
  var out = { tim: [], daftar: [] };
  var dt = bacaIso_(r.tanggal);
  if (!dt) return out;
  var label = labelHari_(dt), idx = -1, i;
  for (i = 0; i < d.dates.length; i++) if (samaTanggal_(d.dates[i], label)) { idx = i; break; }
  if (idx < 0) return out;
  var tp = null, tt = null;
  Object.keys(d.teams).forEach(function (t) {
    Object.keys(d.teams[t]).forEach(function (n) {
      var u = String(n).trim().toUpperCase();
      if (u === r.pemohon) tp = t;
      if (u === r.teman) tt = t;
    });
  });
  if (!tp || !tt) return out;
  var kodeDi = function (t, nm, k) {
    var arr = d.teams[t][nm]; return String(arr[k] || '').trim();
  };
  var namaAsli = function (t, u) {
    var h = null; Object.keys(d.teams[t]).forEach(function (n) { if (!h && String(n).trim().toUpperCase() === u) h = n; }); return h;
  };
  var np = namaAsli(tp, r.pemohon), nt = namaAsli(tt, r.teman);
  var kp = kodeDi(tp, np, idx), kt = kodeDi(tt, nt, idx);
  var kb = kebutuhanSekarang_(ss);
  var akhir = d.days[idx] === 'SABTU' || d.days[idx] === 'MINGGU' || liburLabel_(d.dates[idx]);
  var hitung = function (t, gantiNama, gantiKode) {
    var hit = { P: 0, S: 0, M: 0 };
    Object.keys(d.teams[t]).forEach(function (n) {
      var kode = n === gantiNama ? gantiKode : String(d.teams[t][n][idx] || '').trim();
      var gp = grupDari_(kode);
      if (gp) hit[gp]++;
    });
    return hit;
  };
  var timUnik = timNorm_(tp) === timNorm_(tt) ? [tp] : [tp, tt];
  timUnik.forEach(function (t) {
    var tn = timNorm_(t), k = kb && kb[tn] && kb[tn][akhir ? 'AKHIR' : 'BIASA'];
    var sebelum = hitung(t, null, null), sesudah;
    if (t === tp && t === tt) sesudah = hitung(t, null, null);
    var untuk = function (nm, kodeBaru) { return hitung(t, nm, kodeBaru); };
    if (t === tp && t === tt) {
      // satu tim: jumlah per grup tidak berubah oleh tukar dua orang, kecuali Off<->kerja (tidak bisa, jumlah tim sama)
      sesudah = sebelum;
    } else if (t === tp) sesudah = untuk(np, kt);
    else sesudah = untuk(nt, kp);
    ['P', 'S', 'M'].forEach(function (g) {
      var butuh = k ? k[g] : (g === 'S' ? 0 : 1);
      if (sesudah[g] < butuh && sesudah[g] < sebelum[g]) out.daftar.push('Tim ' + tn + ' tanggal ' + d.dates[idx] + ': shift ' + NAMA_GRUP_[g] + ' jadi ' + sesudah[g] + ' orang (butuh ' + butuh + ').');
      else if (sesudah[g] < butuh) out.daftar.push('Tim ' + tn + ' tanggal ' + d.dates[idx] + ': shift ' + NAMA_GRUP_[g] + ' sudah kurang (' + sesudah[g] + ' dari ' + butuh + '), tukar ini tidak memperbaikinya.');
    });
  });
  out.tim = timUnik.map(timNorm_);
  var cekOrang = function (t, nm, kodeBaru) {
    var arr = d.teams[t][nm], n = arr.length;
    var g = function (k) { return k === idx ? grupDari_(kodeBaru) : grupDari_(arr[k]); };
    if (idx > 0 && g(idx - 1) === 'M' && g(idx) === 'P') out.daftar.push(nm + ': siang ' + d.dates[idx - 1] + ' langsung pagi ' + d.dates[idx] + '.');
    if (idx + 1 < n && g(idx) === 'M' && g(idx + 1) === 'P') out.daftar.push(nm + ': siang ' + d.dates[idx] + ' langsung pagi ' + d.dates[idx + 1] + '.');
    var run = 0, lo = idx;
    while (lo > 0 && g(lo - 1)) lo--;
    for (var k = lo; k < n && g(k); k++) run++;
    if (g(idx) && run > MAKS_BERUNTUN_) out.daftar.push(nm + ': masuk ' + run + ' hari berturut-turut (maks ' + MAKS_BERUNTUN_ + ').');
  };
  cekOrang(tp, np, kt);
  cekOrang(tt, nt, kp);
  return out;
}

function cariTukar_(no) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NAMA_TUKAR_);
  no = Math.floor(Number(no));
  if (!sh || !(no >= 2) || no > sh.getLastRow()) return null;
  var rec = bacaTukar_(sh).filter(function (r) { return r.no === no; })[0];
  return rec ? { sh: sh, rec: rec } : null;
}

function tukarJawab_(req) {
  var f = cariTukar_(req.no), nama = String(req.nama || '').trim().toUpperCase();
  if (!f) return { ok: false, msg: 'Permintaan tukar tidak ditemukan.' };
  if (f.rec.teman !== nama) return { ok: false, msg: 'Hanya ' + f.rec.teman + ' yang bisa menjawab permintaan ini.' };
  if (f.rec.status !== 'Menunggu teman') return { ok: false, msg: 'Permintaan ini sudah ' + f.rec.status.toLowerCase() + '.' };
  var setuju = req.setuju === true;
  setStatusTukar_(f.sh, f.rec.no, setuju ? 'Disetujui teman' : 'Ditolak teman', '');
  var tglT = tglIndo_(bacaIso_(f.rec.tanggal)), ketWA = '';
  if (setuju) {
    var pesanA = '✅ *TUKAR SHIFT BUTUH ACC*\n\n' + f.rec.teman + ' setuju tukar dengan ' + f.rec.pemohon + ' tanggal ' + tglT + ':\n' + f.rec.pemohon + ' ' + f.rec.kodeP + ' ⇄ ' + f.rec.teman + ' ' + f.rec.kodeT + '\n\nBuka link ini, masuk admin, lalu pilih ACC atau Tolak:\n' + linkTukar_(f.rec.no);
    var wa = kirimWAPribadi_('ADMIN', pesanA);
    if (!wa.ok) { kirimWA_('✅ *TUKAR SHIFT DISETUJUI TEMAN*\n\n' + f.rec.teman + ' setuju tukar dengan ' + f.rec.pemohon + ' tanggal ' + tglT + '. Menunggu admin menerapkan di jadwal.'); ketWA = ' (WA ke admin belum terkirim: ' + wa.ket + ', jadi pemberitahuan dikirim ke grup)'; }
  } else {
    var wb = kirimWAPribadi_(f.rec.pemohon, '❌ *TUKAR SHIFT DITOLAK TEMAN*\n\n' + f.rec.teman + ' menolak tukar shift tanggal ' + tglT + ' dengan kamu (' + f.rec.pemohon + ' ' + f.rec.kodeP + ' ⇄ ' + f.rec.teman + ' ' + f.rec.kodeT + ').');
    ketWA = wb.ok ? ' ' + f.rec.pemohon + ' sudah diberi tahu lewat WhatsApp.' : ' (WA ke ' + f.rec.pemohon + ' belum terkirim: ' + wb.ket + ')';
  }
  return { ok: true, msg: (setuju ? 'Kamu menyetujui tukar. Sekarang menunggu admin menerapkannya.' : 'Permintaan tukar ditolak.') + ketWA };
}

function tukarBatal_(req) {
  var f = cariTukar_(req.no), nama = String(req.nama || '').trim().toUpperCase();
  if (!f) return { ok: false, msg: 'Permintaan tukar tidak ditemukan.' };
  if (f.rec.pemohon !== nama) return { ok: false, msg: 'Hanya ' + f.rec.pemohon + ' yang bisa membatalkan permintaan ini.' };
  if (TUKAR_AKTIF_.indexOf(f.rec.status) < 0) return { ok: false, msg: 'Permintaan ini sudah ' + f.rec.status.toLowerCase() + ', tidak bisa dibatalkan.' };
  setStatusTukar_(f.sh, f.rec.no, 'Batal', '');
  return { ok: true, msg: 'Permintaan tukar dibatalkan.' };
}

function tukarTerapkan_(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), f = cariTukar_(req.no);
  if (!f) return { ok: false, msg: 'Permintaan tukar tidak ditemukan.' };
  var r = f.rec;
  if (r.status !== 'Disetujui teman') return { ok: false, msg: r.status === 'Menunggu teman' ? 'Teman belum menyetujui.' : 'Permintaan ini sudah ' + r.status.toLowerCase() + '.' };
  var dt = bacaIso_(r.tanggal);
  if (!dt) return { ok: false, msg: 'Tanggal permintaan tidak valid.' };
  var a = selSheet1_(ss, r.pemohon, r.tanggal);
  if (a.err) return { ok: false, msg: a.err };
  var b = selSheet1_(ss, r.teman, r.tanggal);
  if (b.err) return { ok: false, msg: b.err };
  var hasil = tukarKode_(ss, a.tim, r.pemohon, r.teman, labelHari_(dt), { harapA: r.kodeP, harapB: r.kodeT, wa: req.wa !== false, timB: b.tim });
  if (!hasil.ok) return hasil;
  setStatusTukar_(f.sh, r.no, 'Diterapkan', '');
  return { ok: true, msg: hasil.msg };
}

function tukarTolak_(req) {
  var f = cariTukar_(req.no);
  if (!f) return { ok: false, msg: 'Permintaan tukar tidak ditemukan.' };
  if (TUKAR_AKTIF_.indexOf(f.rec.status) < 0) return { ok: false, msg: 'Permintaan ini sudah ' + f.rec.status.toLowerCase() + '.' };
  var alasan = String(req.catatan || '').slice(0, 100);
  setStatusTukar_(f.sh, f.rec.no, 'Ditolak admin', alasan);
  var psn = '⛔ *TUKAR SHIFT DITOLAK ADMIN*\n\nTukar shift ' + f.rec.pemohon + ' ' + f.rec.kodeP + ' ⇄ ' + f.rec.teman + ' ' + f.rec.kodeT + ' tanggal ' + tglIndo_(bacaIso_(f.rec.tanggal)) + ' tidak disetujui admin.' + (alasan ? '\nAlasan: ' + alasan : '');
  var w1 = kirimWAPribadi_(f.rec.pemohon, psn), w2 = kirimWAPribadi_(f.rec.teman, psn), gagal = [];
  if (!w1.ok) gagal.push(f.rec.pemohon + ': ' + w1.ket);
  if (!w2.ok) gagal.push(f.rec.teman + ': ' + w2.ket);
  return { ok: true, msg: 'Permintaan tukar ditolak.' + (gagal.length ? ' WA belum terkirim (' + gagal.join('; ') + ').' : ' ' + f.rec.pemohon + ' dan ' + f.rec.teman + ' sudah diberi tahu lewat WhatsApp.') };
}
