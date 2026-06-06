// ============================================================
//  ADMIN LEVELUP — SISTEM ABSENSI WAJAH + LOKASI
//  Google Apps Script Backend  |  Code.gs
// ============================================================

// ── KONFIGURASI UTAMA ─────────────────────────────────────
const CONFIG = {
  SPREADSHEET_ID: '',          // Kosongkan → pakai spreadsheet aktif
  SHEET_NAMES: {
    SISWA       : 'Siswa',
    ABSENSI     : 'Absensi',
    JADWAL      : 'Jadwal',
    HARI_LIBUR  : 'HariLibur',
    SETTING     : 'Setting',
  },
  // Radius toleransi lokasi sekolah (meter)
  RADIUS_METER  : 100,
  // Koordinat sekolah (isi sesuai lokasi)
  SEKOLAH_LAT   : -0.5070,
  SEKOLAH_LNG   : 101.4478,
};

// ── ENTRY POINT WEB APP ───────────────────────────────────
function doGet(e) {
  const page = e.parameter.page || 'index';
  const tmpl = HtmlService.createTemplateFromFile(page === 'admin' ? 'Admin' : 'Index');
  return tmpl.evaluate()
    .setTitle('Sistem Absensi')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ── INISIALISASI SPREADSHEET ──────────────────────────────
function getSpreadsheet() {
  return CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
}

function getSheet(name) {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = createSheet(name);
  return sheet;
}

function initDatabase() {
  setupSheetSiswa();
  setupSheetAbsensi();
  setupSheetJadwal();
  setupSheetHariLibur();
  setupSheetSetting();
  return { success: true, message: 'Database berhasil diinisialisasi' };
}

// ── SETUP SHEET INDIVIDUAL ────────────────────────────────
function createSheet(name) {
  const ss = getSpreadsheet();
  const sheet = ss.insertSheet(name);
  return sheet;
}

function setupSheetSiswa() {
  const sheet = getSheet(CONFIG.SHEET_NAMES.SISWA);
  if (sheet.getLastRow() === 0) {
    const headers = ['ID_Siswa','Nama','Kelas','NISN','Email','No_HP','Foto_URL','Face_Descriptor','Aktif','Tgl_Daftar'];
    sheet.appendRow(headers);
    formatHeaderRow(sheet);
  }
}

function setupSheetAbsensi() {
  const sheet = getSheet(CONFIG.SHEET_NAMES.ABSENSI);
  if (sheet.getLastRow() === 0) {
    const headers = ['ID_Absen','ID_Siswa','Nama','Kelas','Tanggal','Hari','Jam_Masuk','Jam_Pulang',
                     'Status_Masuk','Status_Pulang','Latitude','Longitude','Jarak_Meter',
                     'Valid_Lokasi','Foto_Masuk','Foto_Pulang','Keterangan'];
    sheet.appendRow(headers);
    formatHeaderRow(sheet);
  }
}

function setupSheetJadwal() {
  const sheet = getSheet(CONFIG.SHEET_NAMES.JADWAL);
  if (sheet.getLastRow() === 0) {
    const headers = ['ID_Jadwal','Nama_Jadwal','Berlaku_Untuk','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu','Minggu',
                     'Jam_Masuk','Toleransi_Terlambat','Jam_Pulang','Aktif'];
    sheet.appendRow(headers);
    formatHeaderRow(sheet);
    // Data jadwal default
    sheet.appendRow(['JDW001','Jadwal Reguler','Semua','✓','✓','✓','✓','✓','','','07:00','15','14:00','TRUE']);
    sheet.appendRow(['JDW002','Jadwal Sabtu','Semua','','','','','','✓','','07:30','15','12:00','TRUE']);
  }
}

function setupSheetHariLibur() {
  const sheet = getSheet(CONFIG.SHEET_NAMES.HARI_LIBUR);
  if (sheet.getLastRow() === 0) {
    const headers = ['ID','Tanggal','Keterangan','Tipe','Berulang_Tahunan'];
    sheet.appendRow(headers);
    formatHeaderRow(sheet);
    // Hari libur nasional 2025 (contoh)
    const liburNasional = [
      ['LBR001','2025-01-01','Tahun Baru Masehi','Nasional','TRUE'],
      ['LBR002','2025-03-28','Hari Raya Nyepi','Nasional','FALSE'],
      ['LBR003','2025-04-18','Wafat Isa Al Masih','Nasional','FALSE'],
      ['LBR004','2025-05-01','Hari Buruh Internasional','Nasional','TRUE'],
      ['LBR005','2025-05-29','Kenaikan Isa Al Masih','Nasional','FALSE'],
      ['LBR006','2025-06-01','Hari Lahir Pancasila','Nasional','TRUE'],
      ['LBR007','2025-08-17','Hari Kemerdekaan RI','Nasional','TRUE'],
      ['LBR008','2025-12-25','Hari Raya Natal','Nasional','TRUE'],
    ];
    liburNasional.forEach(r => sheet.appendRow(r));
  }
}

function setupSheetSetting() {
  const sheet = getSheet(CONFIG.SHEET_NAMES.SETTING);
  if (sheet.getLastRow() === 0) {
    const headers = ['Key','Value','Keterangan'];
    sheet.appendRow(headers);
    formatHeaderRow(sheet);
    const settings = [
      ['NAMA_SEKOLAH','SMA Negeri 1 Pekanbaru','Nama sekolah'],
      ['ALAMAT','Jl. Sultan Syarif Kasim, Pekanbaru','Alamat sekolah'],
      ['LAT_SEKOLAH','-0.5070','Latitude koordinat sekolah'],
      ['LNG_SEKOLAH','101.4478','Longitude koordinat sekolah'],
      ['RADIUS_METER','100','Radius toleransi lokasi (meter)'],
      ['ADMIN_EMAIL','admin@sekolah.sch.id','Email admin'],
      ['NOTIF_EMAIL','TRUE','Kirim notifikasi email'],
      ['FACE_THRESHOLD','0.45','Threshold pencocokan wajah (0-1)'],
      ['VERSI','1.0.0','Versi sistem'],
    ];
    settings.forEach(r => sheet.appendRow(r));
  }
}

function formatHeaderRow(sheet) {
  const range = sheet.getRange(1, 1, 1, sheet.getLastColumn() || 1);
  range.setBackground('#1a73e8').setFontColor('#ffffff').setFontWeight('bold');
  sheet.setFrozenRows(1);
}

// ── API: SISWA ────────────────────────────────────────────
function getAllSiswa() {
  const sheet = getSheet(CONFIG.SHEET_NAMES.SISWA);
  const data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1)
    .filter(r => r[8] !== 'FALSE' && r[0] !== '')
    .map(r => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = r[i]);
      return obj;
    });
}

function getSiswaById(id) {
  const semua = getAllSiswa();
  return semua.find(s => s.ID_Siswa === id) || null;
}

function tambahSiswa(data) {
  const sheet   = getSheet(CONFIG.SHEET_NAMES.SISWA);
  const id      = generateId('SIS');
  const tgl     = formatDate(new Date());
  sheet.appendRow([
    id, data.nama, data.kelas, data.nisn || '',
    data.email || '', data.no_hp || '',
    data.foto_url || '', data.face_descriptor || '',
    'TRUE', tgl
  ]);
  return { success: true, id, message: 'Siswa berhasil ditambahkan' };
}

function updateFaceDescriptor(id_siswa, descriptor, foto_url) {
  const sheet = getSheet(CONFIG.SHEET_NAMES.SISWA);
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id_siswa) {
      sheet.getRange(i + 1, 8).setValue(descriptor);   // Face_Descriptor col 8
      sheet.getRange(i + 1, 7).setValue(foto_url || ''); // Foto_URL col 7
      return { success: true, message: 'Face descriptor diperbarui' };
    }
  }
  return { success: false, message: 'Siswa tidak ditemukan' };
}

function hapusSiswa(id_siswa) {
  const sheet = getSheet(CONFIG.SHEET_NAMES.SISWA);
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id_siswa) {
      sheet.getRange(i + 1, 9).setValue('FALSE'); // soft delete
      return { success: true, message: 'Siswa dinonaktifkan' };
    }
  }
  return { success: false, message: 'Siswa tidak ditemukan' };
}

// ── API: ABSENSI ──────────────────────────────────────────
function catatAbsensi(payload) {
  // payload: { id_siswa, tipe ('masuk'/'pulang'), lat, lng, foto_base64, face_match_score }
  const today     = new Date();
  const tglStr    = formatDate(today);
  const hariStr   = getNamaHari(today.getDay());
  const jamStr    = formatTime(today);

  // Cek hari libur
  if (isHariLibur(tglStr)) {
    return { success: false, message: 'Hari ini adalah hari libur, absensi ditutup.' };
  }

  // Cek jadwal hari ini
  const jadwal = getJadwalHariIni(today.getDay());
  if (!jadwal) {
    return { success: false, message: 'Tidak ada jadwal sekolah hari ini.' };
  }

  // Validasi lokasi
  const jarak     = hitungJarak(payload.lat, payload.lng,
                                parseFloat(getSetting('LAT_SEKOLAH')),
                                parseFloat(getSetting('LNG_SEKOLAH')));
  const validLok  = jarak <= parseInt(getSetting('RADIUS_METER'));

  // Ambil data siswa
  const siswa     = getSiswaById(payload.id_siswa);
  if (!siswa) return { success: false, message: 'Siswa tidak ditemukan.' };

  const sheet     = getSheet(CONFIG.SHEET_NAMES.ABSENSI);
  const allData   = sheet.getDataRange().getValues();

  if (payload.tipe === 'masuk') {
    // Cek sudah absen masuk hari ini?
    for (let i = 1; i < allData.length; i++) {
      if (allData[i][1] === payload.id_siswa && allData[i][4] === tglStr && allData[i][6] !== '') {
        return { success: false, message: 'Sudah melakukan absen masuk hari ini.' };
      }
    }
    // Tentukan status masuk
    const statusMasuk = tentukanStatusMasuk(jamStr, jadwal.Jam_Masuk, jadwal.Toleransi_Terlambat);
    const id_absen    = generateId('ABS');
    sheet.appendRow([
      id_absen, payload.id_siswa, siswa.Nama, siswa.Kelas,
      tglStr, hariStr, jamStr, '',
      statusMasuk, '', payload.lat, payload.lng,
      Math.round(jarak), validLok ? 'Ya' : 'Tidak',
      payload.foto_base64 || '', '', ''
    ]);
    return {
      success   : true,
      tipe      : 'masuk',
      nama      : siswa.Nama,
      kelas     : siswa.Kelas,
      jam       : jamStr,
      status    : statusMasuk,
      jarak     : Math.round(jarak),
      valid_lok : validLok,
      message   : `Absen masuk berhasil — ${statusMasuk}`
    };

  } else if (payload.tipe === 'pulang') {
    // Cari baris absen masuk hari ini
    for (let i = allData.length - 1; i >= 1; i--) {
      if (allData[i][1] === payload.id_siswa && allData[i][4] === tglStr) {
        if (allData[i][7] !== '') {
          return { success: false, message: 'Sudah melakukan absen pulang hari ini.' };
        }
        const statusPulang = tentukanStatusPulang(jamStr, jadwal.Jam_Pulang);
        sheet.getRange(i + 1, 8).setValue(jamStr);           // Jam_Pulang
        sheet.getRange(i + 1, 10).setValue(statusPulang);     // Status_Pulang
        sheet.getRange(i + 1, 16).setValue(payload.foto_base64 || ''); // Foto_Pulang
        return {
          success   : true,
          tipe      : 'pulang',
          nama      : siswa.Nama,
          kelas     : siswa.Kelas,
          jam       : jamStr,
          status    : statusPulang,
          message   : `Absen pulang berhasil — ${statusPulang}`
        };
      }
    }
    return { success: false, message: 'Belum ada absen masuk hari ini.' };
  }

  return { success: false, message: 'Tipe absensi tidak valid.' };
}

function getAbsensiHariIni() {
  const tgl   = formatDate(new Date());
  const sheet = getSheet(CONFIG.SHEET_NAMES.ABSENSI);
  const data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1)
    .filter(r => r[4] === tgl)
    .map(r => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = r[i]);
      return obj;
    });
}

function getAbsensiByRange(tglMulai, tglAkhir, kelas) {
  const sheet   = getSheet(CONFIG.SHEET_NAMES.ABSENSI);
  const data    = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1)
    .filter(r => {
      const tgl = r[4];
      const ok  = tgl >= tglMulai && tgl <= tglAkhir;
      return kelas ? ok && r[3] === kelas : ok;
    })
    .map(r => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = r[i]);
      return obj;
    });
}

function getRekapBulanan(bulan, tahun, kelas) {
  // Format: 2025-06
  const tglMulai = `${tahun}-${String(bulan).padStart(2,'0')}-01`;
  const tglAkhir = `${tahun}-${String(bulan).padStart(2,'0')}-31`;
  return getAbsensiByRange(tglMulai, tglAkhir, kelas);
}

function getStatusAbsensiSiswaHariIni(id_siswa) {
  const today = getAbsensiHariIni();
  const rec   = today.filter(r => r.ID_Siswa === id_siswa);
  return {
    sudah_masuk  : rec.some(r => r.Jam_Masuk !== ''),
    sudah_pulang : rec.some(r => r.Jam_Pulang !== ''),
    data         : rec[0] || null
  };
}

// ── API: JADWAL ───────────────────────────────────────────
function getAllJadwal() {
  const sheet = getSheet(CONFIG.SHEET_NAMES.JADWAL);
  const data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1)
    .filter(r => r[0] !== '')
    .map(r => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = r[i]);
      return obj;
    });
}

function getJadwalHariIni(dayIndex) {
  // dayIndex: 0=Minggu, 1=Senin, ..., 6=Sabtu
  const hariCols = { 1:'Senin', 2:'Selasa', 3:'Rabu', 4:'Kamis', 5:'Jumat', 6:'Sabtu', 0:'Minggu' };
  const hariKey  = hariCols[dayIndex];
  const semua    = getAllJadwal().filter(j => j.Aktif === 'TRUE' || j.Aktif === true);
  return semua.find(j => j[hariKey] === '✓' || j[hariKey] === true) || null;
}

function simpanJadwal(data) {
  const sheet = getSheet(CONFIG.SHEET_NAMES.JADWAL);
  if (data.ID_Jadwal) {
    // Update
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] === data.ID_Jadwal) {
        sheet.getRange(i + 1, 1, 1, 14).setValues([[
          data.ID_Jadwal, data.Nama_Jadwal, data.Berlaku_Untuk,
          data.Senin, data.Selasa, data.Rabu, data.Kamis, data.Jumat, data.Sabtu, data.Minggu,
          data.Jam_Masuk, data.Toleransi_Terlambat, data.Jam_Pulang, data.Aktif
        ]]);
        return { success: true, message: 'Jadwal diperbarui' };
      }
    }
  }
  const id = generateId('JDW');
  sheet.appendRow([
    id, data.Nama_Jadwal, data.Berlaku_Untuk || 'Semua',
    data.Senin || '', data.Selasa || '', data.Rabu || '',
    data.Kamis || '', data.Jumat || '', data.Sabtu || '', data.Minggu || '',
    data.Jam_Masuk, data.Toleransi_Terlambat || '15',
    data.Jam_Pulang, 'TRUE'
  ]);
  return { success: true, id, message: 'Jadwal ditambahkan' };
}

function hapusJadwal(id) {
  const sheet = getSheet(CONFIG.SHEET_NAMES.JADWAL);
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      sheet.deleteRow(i + 1);
      return { success: true, message: 'Jadwal dihapus' };
    }
  }
  return { success: false, message: 'Jadwal tidak ditemukan' };
}

// ── API: HARI LIBUR ───────────────────────────────────────
function getAllHariLibur() {
  const sheet = getSheet(CONFIG.SHEET_NAMES.HARI_LIBUR);
  const data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1)
    .filter(r => r[0] !== '')
    .map(r => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = r[i]);
      return obj;
    });
}

function isHariLibur(tglStr) {
  const libur = getAllHariLibur();
  const year  = tglStr.substring(0, 4);
  return libur.some(l => {
    if (l.Berulang_Tahunan === 'TRUE') {
      // Bandingkan hanya bulan-tanggal
      return l.Tanggal.substring(5) === tglStr.substring(5);
    }
    return l.Tanggal === tglStr;
  });
}

function tambahHariLibur(data) {
  const sheet = getSheet(CONFIG.SHEET_NAMES.HARI_LIBUR);
  const id    = generateId('LBR');
  sheet.appendRow([id, data.tanggal, data.keterangan, data.tipe || 'Khusus', data.berulang || 'FALSE']);
  return { success: true, id, message: 'Hari libur ditambahkan' };
}

function hapusHariLibur(id) {
  const sheet = getSheet(CONFIG.SHEET_NAMES.HARI_LIBUR);
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      sheet.deleteRow(i + 1);
      return { success: true, message: 'Hari libur dihapus' };
    }
  }
  return { success: false, message: 'Data tidak ditemukan' };
}

// ── API: SETTING ──────────────────────────────────────────
function getSetting(key) {
  const sheet = getSheet(CONFIG.SHEET_NAMES.SETTING);
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === key) return data[i][1];
  }
  return null;
}

function updateSetting(key, value) {
  const sheet = getSheet(CONFIG.SHEET_NAMES.SETTING);
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return { success: true };
    }
  }
  return { success: false, message: 'Key tidak ditemukan' };
}

function getAllSettings() {
  const sheet = getSheet(CONFIG.SHEET_NAMES.SETTING);
  const data  = sheet.getDataRange().getValues();
  const result = {};
  data.slice(1).forEach(r => { if (r[0]) result[r[0]] = r[1]; });
  return result;
}

// ── STATISTIK DASHBOARD ───────────────────────────────────
function getDashboardStats() {
  const today     = formatDate(new Date());
  const siswa     = getAllSiswa();
  const absenHari = getAbsensiHariIni();
  const jadwal    = getJadwalHariIni(new Date().getDay());

  const hadir     = absenHari.filter(a => a.Status_Masuk === 'Hadir').length;
  const terlambat = absenHari.filter(a => a.Status_Masuk === 'Terlambat').length;
  const absen     = siswa.length - (hadir + terlambat);

  return {
    total_siswa    : siswa.length,
    hadir_hari_ini : hadir,
    terlambat      : terlambat,
    tidak_hadir    : Math.max(0, absen),
    persen_kehadiran: siswa.length > 0 ? Math.round((hadir + terlambat) / siswa.length * 100) : 0,
    hari_libur     : isHariLibur(today),
    jadwal_aktif   : jadwal ? `${jadwal.Jam_Masuk} - ${jadwal.Jam_Pulang}` : 'Tidak ada jadwal',
    tanggal        : today,
  };
}

// ── FACE RECOGNITION ─────────────────────────────────────
function getFaceDescriptors() {
  // Mengembalikan semua descriptor wajah terdaftar untuk pencocokan di client
  const siswa = getAllSiswa().filter(s => s.Face_Descriptor && s.Face_Descriptor !== '');
  return siswa.map(s => ({
    id       : s.ID_Siswa,
    nama     : s.Nama,
    kelas    : s.Kelas,
    descriptor: JSON.parse(s.Face_Descriptor)
  }));
}

// ── UTILITY FUNCTIONS ─────────────────────────────────────
function generateId(prefix) {
  const now    = new Date();
  const stamp  = `${now.getFullYear()}${pad(now.getMonth()+1)}${pad(now.getDate())}${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
  const rand   = Math.floor(Math.random() * 1000);
  return `${prefix}${stamp}${pad(rand,3)}`;
}

function pad(n, len=2) { return String(n).padStart(len, '0'); }

function formatDate(d) {
  return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`;
}

function formatTime(d) {
  return `${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

function getNamaHari(idx) {
  return ['Minggu','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu'][idx];
}

function hitungJarak(lat1, lng1, lat2, lng2) {
  const R   = 6371000; // radius bumi meter
  const dL  = (lat2 - lat1) * Math.PI / 180;
  const dLn = (lng2 - lng1) * Math.PI / 180;
  const a   = Math.sin(dL/2)**2 + Math.cos(lat1*Math.PI/180) * Math.cos(lat2*Math.PI/180) * Math.sin(dLn/2)**2;
  return R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1-a));
}

function tentukanStatusMasuk(jamAbsen, jamMasuk, toleransiMenit) {
  const [jA, mA]  = jamAbsen.split(':').map(Number);
  const [jM, mM]  = jamMasuk.split(':').map(Number);
  const menitAbsen = jA * 60 + mA;
  const menitMasuk = jM * 60 + mM;
  const toleransi  = parseInt(toleransiMenit) || 15;
  if (menitAbsen <= menitMasuk + toleransi) return 'Hadir';
  return 'Terlambat';
}

function tentukanStatusPulang(jamAbsen, jamPulang) {
  const [jA, mA]   = jamAbsen.split(':').map(Number);
  const [jP, mP]   = jamPulang.split(':').map(Number);
  const menitAbsen  = jA * 60 + mA;
  const menitPulang = jP * 60 + mP;
  if (menitAbsen >= menitPulang) return 'Pulang Tepat';
  return 'Pulang Awal';
}

// ── EXPORT EXCEL / CSV ────────────────────────────────────
function exportAbsensiCSV(tglMulai, tglAkhir, kelas) {
  const data    = getAbsensiByRange(tglMulai, tglAkhir, kelas);
  const headers = ['ID_Absen','Nama','Kelas','Tanggal','Hari','Jam_Masuk','Jam_Pulang',
                   'Status_Masuk','Status_Pulang','Jarak_Meter','Valid_Lokasi','Keterangan'];
  const rows    = data.map(r => headers.map(h => r[h] || '').join(','));
  return headers.join(',') + '\n' + rows.join('\n');
}

// ── CLIENT-SIDE BRIDGE ────────────────────────────────────
// Fungsi2 ini dipanggil dari HTML via google.script.run

function clientGetSiswa()          { return getAllSiswa(); }
function clientGetFaceDesc()       { return getFaceDescriptors(); }
function clientGetJadwal()         { return getAllJadwal(); }
function clientGetHariLibur()      { return getAllHariLibur(); }
function clientGetSettings()       { return getAllSettings(); }
function clientGetDashboard()      { return getDashboardStats(); }
function clientGetAbsensiHariIni() { return getAbsensiHariIni(); }
function clientInitDB()            { return initDatabase(); }

function clientAbsen(payload)      { return catatAbsensi(payload); }
function clientTambahSiswa(d)      { return tambahSiswa(d); }
function clientUpdateFace(id, desc, url) { return updateFaceDescriptor(id, desc, url); }
function clientHapusSiswa(id)      { return hapusSiswa(id); }
function clientSimpanJadwal(d)     { return simpanJadwal(d); }
function clientHapusJadwal(id)     { return hapusJadwal(id); }
function clientTambahLibur(d)      { return tambahHariLibur(d); }
function clientHapusLibur(id)      { return hapusHariLibur(id); }
function clientUpdateSetting(k,v)  { return updateSetting(k, v); }
function clientGetRekap(b,t,k)     { return getRekapBulanan(b,t,k); }
function clientCheckStatus(id)     { return getStatusAbsensiSiswaHariIni(id); }
