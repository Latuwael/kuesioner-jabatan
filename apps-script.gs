/**
 * Penerima jawaban Kuesioner Jabatan -> Google Sheets
 * Cara pasang:
 * 1. Buat Google Sheet baru, menu Ekstensi > Apps Script, hapus isi Code.gs, tempel seluruh file ini, Simpan.
 * 2. Deploy > New deployment > jenis "Web app".
 *    Execute as: Me  |  Who has access: Anyone
 * 3. Salin URL Web App (berakhiran /exec) dan tempel ke SHEET_URL di index.html.
 */

var SHEETS = {
  aj: {
    name: 'Analisa Jabatan',
    cols: [
      ['Waktu kirim', function (d) { return new Date(d.ts); }],
      ['Nama', 'nama'], ['NIK', 'nik'], ['Jabatan', 'jabatan'], ['Divisi', 'divisi'],
      ['Lokasi', 'lokasi'], ['Atasan langsung', 'atasan'], ['Jumlah bawahan', 'bawahan'], ['Lama di jabatan', 'masa'],
      ['Tujuan jabatan', 'tujuan'],
      ['Tanggung jawab & aktivitas', function (d) { return list(d.tj, function (r, i) { return (i + 1) + '. ' + r.tj + (r.akt ? ' — ' + r.akt : '') + (r.out ? ' [' + r.out + ']' : ''); }); }],
      ['Wewenang', 'wewenang'], ['Perlu persetujuan', 'persetujuan'], ['Batas anggaran', 'limit'],
      ['Hubungan kerja', function (d) { return list(d.hk, function (r) { return r.pihak + ' (' + r.jenis + ')' + (r.tujuan ? ': ' + r.tujuan : ''); }); }],
      ['Pendidikan min.', 'pendidikan'], ['Jurusan', 'jurusan'], ['Pengalaman (th)', 'pengalaman'], ['Sertifikasi', 'sertifikasi'],
      ['Pengetahuan', 'pengetahuan'], ['Keterampilan', 'keterampilan'],
      ['Kompetensi', function (d) { return (d.komp || []).join(', '); }],
      ['Lingkungan kerja', 'lingkungan'], ['Dinas luar', 'dinas'], ['Risiko & APD', 'risiko'], ['Alat & sistem', 'alat'],
      ['Tantangan', 'tantangan'], ['Usulan', 'usulan']
    ]
  },
  ej: {
    name: 'Evaluasi Jabatan',
    cols: [
      ['Waktu kirim', function (d) { return new Date(d.ts); }],
      ['Jabatan', 'jabatan'], ['Divisi', 'divisi'], ['Penilai', 'nama'], ['Jabatan penilai', 'penilai_jab'],
      ['F1 Pengetahuan', 'f1'], ['F2 Kompleksitas', 'f2'], ['F3 Kewenangan', 'f3'], ['F4 Dampak', 'f4'],
      ['F5 Pengelolaan SDM', 'f5'], ['F6 Komunikasi', 'f6'], ['F7 Kondisi kerja', 'f7'],
      ['Total poin', 'total'], ['Grade', function (d) { return d.grade ? 'G' + d.grade : ''; }], ['Justifikasi', 'catatan']
    ]
  },
  abk: {
    name: 'Beban Kerja',
    cols: [
      ['Waktu kirim', function (d) { return new Date(d.ts); }],
      ['Nama', 'nama'], ['Jabatan', 'jabatan'], ['Divisi', 'divisi'], ['Pegawai saat ini', 'existing'],
      ['Jumlah kegiatan', function (d) { return (d.keg || []).length; }],
      ['Total beban (jam/th)', function (d) { return (d.hasil || {}).beban; }],
      ['Waktu efektif (jam/th)', function (d) { return (d.hasil || {}).wke; }],
      ['Kebutuhan FTE', function (d) { return (d.hasil || {}).fte; }],
      ['Kebutuhan (dibulatkan)', function (d) { return (d.hasil || {}).kebutuhan; }],
      ['Indeks beban', function (d) { return (d.hasil || {}).indeks; }],
      ['Rincian kegiatan', function (d) { return list(d.keg, function (r) { return r.kg + ' | ' + r.frek + 'x ' + r.per + ' | ' + r.mnt + ' mnt | ' + (r.sat || ''); }); }]
    ]
  }
};

function list(arr, fn) { return (arr || []).map(fn).join('\n'); }

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var body = JSON.parse(e.postData.contents);
    var cfg = SHEETS[body.bagian];
    if (!cfg) return out({ ok: false, error: 'bagian tidak dikenal' });
    var d = body.data || {};
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(cfg.name) || ss.insertSheet(cfg.name);
    var headers = cfg.cols.map(function (c) { return c[0]; }).concat(['Data lengkap (JSON)']);
    if (sh.getLastRow() === 0) {
      sh.appendRow(headers);
      sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#0d7680').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    var row = cfg.cols.map(function (c) {
      var v = typeof c[1] === 'function' ? c[1](d) : d[c[1]];
      v = v == null ? '' : v;
      return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v; // cegah formula injection
    });
    row.push(JSON.stringify(d));
    sh.appendRow(row);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return out({ ok: true, info: 'Penerima kuesioner aktif' }); }

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
