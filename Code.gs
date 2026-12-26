// Backend Rekap Absen SMPN 4 Majenang — baca 18 spreadsheet SEMESTER 2.
// Kata sandi diperiksa di server; ganti di baris berikut bila perlu.
var SANDI = 'guruspenfourma';

var KELAS = {
  '7A': '1dbnz5sd-XkZW9zH4MZbQPT9YKMiS4uXLWIqC4wmUmxM',
  '7B': '1XXczb8o6_K2s-Vw_Oy-d_f_Y8dI2o3uY-1uD89-VJ6c',
  '7C': '1WJuqauMp3mC8BvJEbRQgTYkeZFDWqxT5jRxdrO8S0cE',
  '7D': '12rg_DYxZF03W0GeyouAOGTo68xpT_mhFCKxnUjTcll4',
  '7E': '1e9vjaokEOhfN9Sl7WbPFnj4Ckt5jU-6ZSGIOowYWleQ',
  '7F': '1io6WtvYkci901QbBrGn83x9YwDoCPI-YeWQmTqEVeKc',
  '8A': '16Oomuawa7yuHOc_GoGzhSuF8-GyhHeWp0-zF2iCsN8E',
  '8B': '116zf73SvA-jzANYhjx1shLEOm39nbj3RCadGZ2tWvW8',
  '8C': '1XnqUpF3olzD4jkqQd0iVz5PPZqCTgx3Gf5PycLjMJqs',
  '8D': '1953Ig6h9SDiPhanKIyuQgzz_xLXtFkjM1skkGRcFbEc',
  '8E': '1e83Lyp3aGPeNFAzf3SERWBxrdGX8Y6hlOqvgM80e4Kw',
  '8F': '1HzhpDIPY2PHkmcjIEJ0IcsDlY4k3RhlTpgtpBzigoOg',
  '9A': '1NSsARGFceRof4bBuKdrEgVu3WKFcIqdQfWs_Ln84A1g',
  '9B': '1PJjPEWntzqJ4RyLEcdpwURk4njaEik8b6PwhWu-MkME',
  '9C': '1rXCnDdyXGzDPnv1vQIDInOc-ZS4vASiCLV6S-2Q8YwU',
  '9D': '1MwARcPggCern8F8-bREMjrCjw_GiTKwVr-tWMT_-yuc',
  '9E': '1Xr-_E2wjrcT0FiL3Vx-ZLZYabpxOVslvrHxbAJpuDec',
  '9F': '1Z3vIfulqki2P8i6vKnwrqbJd3ybU_RLydhWoj-ApdSc'
};
var BULAN = ['JANUARI', 'PEBRUARI', 'MARET', 'APRIL', 'MEI', 'JUNI'];

function doGet(e) {
  var p = (e && e.parameter) || {};
  var out;
  try {
    if (String(p.sandi || '') !== SANDI) {
      out = { ok: false, pesan: 'Kata sandi salah' };
    } else if (p.aksi === 'hari') {
      out = { ok: true, data: hariIni(p.kelas || '') };
    } else if (p.aksi === 'bulanan') {
      out = { ok: true, data: bulanan(p.kelas, p.bulan) };
    } else if (p.aksi === 'rumus') {
      out = { ok: true, data: rumus(p.kelas, p.bulan) };
    } else if (p.aksi === 'salin') {
      out = { ok: true, data: salinRumus() };
    } else if (p.aksi === 'semester') {
      out = { ok: true, data: semester(p.kelas) };
    } else {
      out = { ok: false, pesan: 'Aksi tidak dikenal' };
    }
  } catch (err) {
    out = { ok: false, pesan: String(err) };
  }
  var teks = JSON.stringify(out);
  if (p.callback) {
    return ContentService.createTextOutput(p.callback + '(' + teks + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(teks).setMimeType(ContentService.MimeType.JSON);
}

function siswa(ss) {
  var v = ss.getSheetByName('Data_Siswa').getDataRange().getValues();
  var hasil = [];
  for (var i = 1; i < v.length; i++) {
    if (v[i][2]) hasil.push({ nis: String(v[i][1]), nama: String(v[i][2]) });
  }
  return hasil;
}

function hariKelas(kelas) {
  var ss = SpreadsheetApp.openById(KELAS[kelas]);
  var daftar = siswa(ss);
  var tz = 'Asia/Jakarta';
  var hariIniStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var sh = ss.getSheetByName('RESPON');
  var akhir = sh.getLastRow();
  var v = akhir > 1 ? sh.getRange(2, 1, akhir - 1, 2).getValues() : [];
  var jam = {};
  for (var i = 0; i < v.length; i++) {
    var t = v[i][0], nis = String(v[i][1] || '');
    if (!t || !nis) continue;
    var d = (t instanceof Date) ? t : new Date(t);
    if (isNaN(d)) continue;
    if (Utilities.formatDate(d, tz, 'yyyy-MM-dd') !== hariIniStr) continue;
    if (!jam[nis]) jam[nis] = Utilities.formatDate(d, tz, 'HH.mm');
  }
  var sudah = [], belum = [];
  daftar.forEach(function (s) {
    if (jam[s.nis]) sudah.push({ nama: s.nama, jam: jam[s.nis] });
    else belum.push({ nama: s.nama });
  });
  sudah.sort(function (a, b) { return a.jam < b.jam ? -1 : 1; });
  return { kelas: kelas, total: daftar.length, sudah: sudah, belum: belum };
}

function hariIni(kelas) {
  if (kelas && KELAS[kelas]) return hariKelas(kelas);
  var cache = CacheService.getScriptCache();
  var tersimpan = cache.get('hariSemua');
  if (tersimpan) return JSON.parse(tersimpan);
  var hasil = [];
  Object.keys(KELAS).forEach(function (k) {
    var h = hariKelas(k);
    hasil.push({ kelas: k, total: h.total, hadir: h.sudah.length });
  });
  cache.put('hariSemua', JSON.stringify(hasil), 60);
  return hasil;
}

function bulanan(kelas, bulan) {
  if (!KELAS[kelas]) throw new Error('Kelas tidak dikenal');
  if (BULAN.indexOf(bulan) < 0) throw new Error('Bulan tidak dikenal');
  var ss = SpreadsheetApp.openById(KELAS[kelas]);
  var v = ss.getSheetByName(bulan).getDataRange().getValues();
  // Baris 2 (indeks 1): NO NAMA KELAS NIS ... HADIR IJIN SAKIT ALPA di ujung.
  var kepala = v[1] || [];
  var iH = kepala.indexOf('HADIR'), iI = kepala.indexOf('IJIN'),
      iS = kepala.indexOf('SAKIT'), iA = kepala.indexOf('ALPA');
  var hasil = [];
  for (var i = 2; i < v.length; i++) {
    if (!v[i][1]) continue;
    hasil.push({
      nama: String(v[i][1]),
      h: Number(v[i][iH]) || 0, i: Number(v[i][iI]) || 0,
      s: Number(v[i][iS]) || 0, a: Number(v[i][iA]) || 0
    });
  }
  return hasil;
}

function semester(kelas) {
  if (!KELAS[kelas]) throw new Error('Kelas tidak dikenal');
  var ss = SpreadsheetApp.openById(KELAS[kelas]);
  var v = ss.getSheetByName('Rekap').getDataRange().getValues();
  // Baris 1: (kosong) NAMA NIS KELAS H I S A
  var hasil = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][1]) continue;
    hasil.push({
      nama: String(v[i][1]),
      h: Number(v[i][4]) || 0, i: Number(v[i][5]) || 0,
      s: Number(v[i][6]) || 0, a: Number(v[i][7]) || 0
    });
  }
  return hasil;
}


function rumus(kelas, bulan) {
  var ss = SpreadsheetApp.openById(KELAS[kelas]);
  var sh = ss.getSheetByName(bulan);
  var r = sh.getRange(1, 1, 4, 39);
  return { rumus: r.getFormulas(), nilai: r.getValues().map(function (b) {
    return b.map(function (c) { return c instanceof Date ? c.toISOString() : c; });
  }) };
}

function salinRumus() {
  var sumber = SpreadsheetApp.openById(KELAS['7A']);
  var hasil = [];
  Object.keys(KELAS).forEach(function (kelas) {
    if (kelas === '7A') return;
    var tujuan = SpreadsheetApp.openById(KELAS[kelas]);
    var jml = siswa(tujuan).length;
    BULAN.forEach(function (bulan) {
      var ss = sumber.getSheetByName(bulan);
      var ts = tujuan.getSheetByName(bulan);
      // Hanya kolom E:AM (tanggal, rumus harian, hitungan H/I/S/A).
      // Kolom A:D identitas murid tidak disentuh.
      var kepala = campur(ss.getRange(1, 5, 2, 35));
      ts.getRange(1, 5, 2, 35).setValues(kepala);
      var contoh = campur(ss.getRange(3, 5, 1, 35))[0];
      var isi = [];
      for (var i = 0; i < jml; i++) {
        var baris = i + 3;
        isi.push(contoh.map(function (c) {
          if (typeof c !== 'string' || c.charAt(0) !== '=') return c;
          return c.replace(/\$D3(?![0-9])/g, '$D' + baris)
                  .replace(/\$E3:\$AI3/g, '$E' + baris + ':$AI' + baris);
        }));
      }
      ts.getRange(3, 5, jml, 35).setValues(isi);
      var maks = ts.getMaxRows();
      if (maks > jml + 2) ts.getRange(jml + 3, 5, maks - jml - 2, 35).clearContent();
    });
    hasil.push(kelas + ':' + jml);
  });
  return hasil;
}

function campur(range) {
  var rumus = range.getFormulas(), nilai = range.getValues();
  return nilai.map(function (b, i) {
    return b.map(function (c, j) { return rumus[i][j] || c; });
  });
}
