// Surat Keluar KUA Wuluhan. Tempel di Extensions > Apps Script pada Google Sheets.
const KEPALA = ['Urut','Nomor surat','Tanggal','Jenis','Kode','Tujuan','Perihal','Keterangan','Petugas','Status','ID','Dibuat'];
const NAMA = ['Muhammad Subkhan Zaen, S.H.','Muhammad Hasbi Assiddiqi, S.Ag.','Imam Musfi, S.Ag.',
  'Kammia Rizqa Amalia, S.Ud., M.H.','Ani Nadifatul Fuadiyah, S.Pd.I.','Achmad Baihaki, S.Pd.I.',
  'Muhammad Sadid Gufron, S.Pd., M.Pd.','Maryadi, S.E.','Mohammad Kholid, S.T.','Impron Fawaid Yasir, S.E.'];

// Setelan awal. Selanjutnya diubah lewat tombol Pengaturan di aplikasi.
function setelan() {
  const s = PropertiesService.getScriptProperties().getProperty('SETELAN');
  return s ? JSON.parse(s) : {
    petugas: NAMA,
    jenis: ['Sket = Surat Keterangan = Pw.01', 'Rek = Surat Rekomendasi = Pw.01', 'ST = Surat Tugas = KP'],
    kode: ['Pw.01 = Perkawinan', 'KP = Kepegawaian', 'BA = Pembinaan Agama'],
    kodeKua: 'kua.13.32.25', kepala: 'Muhammad Subkhan Zaen, S.H.', nip: '197107301992031003'
  };
}
function simpanSetelan(s) {
  const pola = /^[A-Za-z0-9.]{1,20}$/;
  const baris = a => (a || []).map(x => String(x).trim()).filter(String);
  const baru = { petugas: baris(s.petugas), jenis: baris(s.jenis), kode: baris(s.kode),
    kodeKua: String(s.kodeKua).trim(), kepala: String(s.kepala).trim(), nip: String(s.nip).trim(),
    sembunyi: baris(s.sembunyi) };
  wajib(baru.petugas.length && baru.jenis.length && baru.kode.length, 'Daftar tidak boleh kosong');
  wajib(baru.jenis.concat(baru.kode).every(x => pola.test(x.split('=')[0].trim())), 'Kode hanya boleh huruf, angka, dan titik');
  wajib(/^[A-Za-z0-9.]{1,30}$/.test(baru.kodeKua), 'Kode KUA tidak valid');
  PropertiesService.getScriptProperties().setProperty('SETELAN', JSON.stringify(baru));
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const q = JSON.parse(e.postData.contents);
    if (q.aksi === 'atur') simpanSetelan(q.setelan);
    const atur = setelan(), ada = (a, v) => a.some(x => x.split('=')[0].trim() === v);
    let tahun = String(q.tahun), nomor = '';
    wajib(/^20\d\d$/.test(tahun), 'Tahun tidak valid');
    if (q.aksi === 'ambil') {
      wajib(/^20\d\d-\d\d-\d\d$/.test(q.tgl), 'Tanggal tidak valid');
      wajib(ada(atur.jenis, q.jenis), 'Jenis surat tidak valid');
      wajib(ada(atur.kode, q.kode), 'Kode klasifikasi tidak valid');
      wajib(atur.petugas.includes(q.petugas), 'Pilih petugas');
      wajib(q.tujuan && q.perihal && q.id, 'Data belum lengkap');
      tahun = q.tgl.slice(0, 4);
      const sh = lembar(tahun), data = sh.getDataRange().getValues().slice(1);
      const lama = data.find(r => r[10] === q.id);
      if (lama) nomor = lama[1];
      else {
        const urut = data.reduce((m, r) => Math.max(m, Number(r[0]) || 0), 0) + 1;
        nomor = `B-${urut}/${atur.kodeKua}/${q.kode}/${q.jenis}/${q.tgl.slice(5, 7)}/${tahun}`;
        sh.appendRow([urut, nomor, q.tgl, q.jenis, q.kode, aman(q.tujuan), aman(q.perihal),
          aman(q.ket), q.petugas, '', q.id, new Date()].map((v, i) => i === 2 ? "'" + v : v));
      }
    } else if (q.aksi === 'ubah' || q.aksi === 'batal' || q.aksi === 'hapus') {
      const sh = lembar(tahun);
      const i = sh.getDataRange().getValues().findIndex((r, n) => n > 0 && r[0] === q.urut);
      wajib(i > 0, 'Surat tidak ditemukan');
      if (q.aksi === 'hapus') {
        const baris = sh.getRange(i + 1, 1, 1, KEPALA.length).getValues()[0];
        wajib(baris[1] === q.nomorSurat, 'Data sudah berubah. Muat ulang.');
        lembar('Terhapus').appendRow(baris.map(v => typeof v === 'string' && v ? "'" + v : v));
        sh.deleteRow(i + 1);
      } else if (q.aksi === 'ubah') sh.getRange(i + 1, 6, 1, 3).setValues([[aman(q.tujuan), aman(q.perihal), aman(q.ket)]]);
      else sh.getRange(i + 1, 10).setValue(q.batal ? 'BATAL' : '');
    }
    SpreadsheetApp.flush();
    const s = SpreadsheetApp.getActive().getSheetByName(tahun);
    const rows = s ? s.getDataRange().getValues().slice(1).map(r => ({
      urut: r[0], nomor: r[1], tgl: r[2], tujuan: r[5], perihal: r[6], ket: r[7], petugas: r[8], batal: r[9] === 'BATAL'
    })).reverse() : [];
    return balas({ ok: true, nomor, tahun, rows, setelan: atur });
  } catch (err) {
    return balas({ ok: false, pesan: err.message });
  } finally {
    lock.releaseLock();
  }
}

function lembar(tahun) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(tahun);
  if (!sh) { sh = ss.insertSheet(tahun); sh.appendRow(KEPALA); sh.setFrozenRows(1); }
  return sh;
}
// Cegah isian dibaca sebagai rumus, angka, atau tanggal.
function aman(v) { const s = String(v || '').slice(0, 200); return s ? "'" + s : ''; }
function wajib(syarat, pesan) { if (!syarat) throw new Error(pesan); }
function balas(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
