/**
 * ============================================================================
 * MHM PAKIJANGAN - Sistem Informasi & Administrasi Madrasah
 * File: Setup.gs
 * Deskripsi: Inisialisasi database Google Sheets, folder Google Drive,
 *            data awal (Admin & Guru demo), serta pemasangan trigger otomatis.
 *            Bersifat idempoten (aman dijalankan ulang tanpa menghapus data lama).
 * ============================================================================
 */

const CONFIG = {
  APP_NAME: 'MHM PAKIJANGAN',
  DRIVE_ROOT_FOLDER: 'MHM_PAKIJANGAN_STORAGE',
  DRIVE_SUBFOLDERS: {
    FOTO: 'Foto_Siswa',
    KK: 'Dokumen_KK',
    ARSIP: 'Arsip_Madrasah'
  },
  PROP_KEYS: {
    FOLDER_ROOT: 'MHM_FOLDER_ROOT_ID',
    FOLDER_FOTO: 'MHM_FOLDER_FOTO_ID',
    FOLDER_KK: 'MHM_FOLDER_KK_ID',
    FOLDER_ARSIP: 'MHM_FOLDER_ARSIP_ID',
    APP_LOGO_URL: 'MHM_APP_LOGO_URL'
  },
  SHEETS: {
    USERS: 'Users',
    SISWA: 'Siswa',
    ABSENSI: 'Absensi',
    SYAHRIYAH: 'Syahriyah',
    RAPOT: 'Rapot',
    INVENTARIS: 'Inventaris',
    ARSIP: 'Arsip',
    KEUANGAN: 'Keuangan',
    PEMBAYARAN_ASATIDZ: 'Pembayaran_Asatidz',
    ABSENSI_ASATIDZ: 'Absensi_Asatidz',
    MAPEL: 'Mata_Pelajaran'
  }
};

/**
 * Definisi skema seluruh sheet (nama sheet, header kolom, dan warna header).
 */
function getSheetSchemas_() {
  return [
    {
      name: CONFIG.SHEETS.USERS,
      headers: ['ID_User', 'Nama', 'Tempat_Lahir', 'Tanggal_Lahir', 'Username', 'Password', 'Role', 'Kelas_Tugas', 'No_KK', 'No_KTP', 'Tahun_Masuk', 'URL_KK', 'URL_KTP', 'URL_Ijazah', 'Status'],
      color: '#0f766e'
    },
    {
      name: CONFIG.SHEETS.SISWA,
      headers: ['ID_Siswa', 'No_Stambuk', 'Nama', 'Tempat_Lahir', 'Tanggal_Lahir', 'Kelas', 'NIK', 'Nama_Ortu', 'No_HP', 'Alamat', 'URL_Foto', 'URL_KK', 'Created_At'],
      color: '#0369a1'
    },
    {
      name: CONFIG.SHEETS.ABSENSI,
      headers: ['ID_Absen', 'Tanggal', 'Kelas', 'ID_Siswa', 'Nama_Siswa', 'Status', 'Dicatat_Oleh', 'Timestamp'],
      color: '#1d4ed8'
    },
    {
      name: CONFIG.SHEETS.SYAHRIYAH,
      headers: ['ID_Bayar', 'ID_Siswa', 'Nama_Siswa', 'Kelas', 'Bulan', 'Tahun', 'Nominal', 'Status', 'Tanggal_Bayar', 'Keterangan'],
      color: '#047857'
    },
    {
      name: CONFIG.SHEETS.RAPOT,
      headers: ['ID_Rapot', 'ID_Siswa', 'Nama_Siswa', 'Kelas', 'Semester', 'Tahun_Ajaran', 'Data_Nilai_JSON', 'Catatan_Guru', 'Updated_At'],
      color: '#7c3aed'
    },
    {
      name: CONFIG.SHEETS.INVENTARIS,
      headers: ['ID_Barang', 'Nama_Barang', 'Jumlah', 'Kondisi', 'Lokasi', 'Tanggal_Input', 'Keterangan'],
      color: '#b45309'
    },
    {
      name: CONFIG.SHEETS.ARSIP,
      headers: ['ID_Arsip', 'Nama_Santri', 'Tahun_Angkatan', 'URL_Depan', 'URL_Belakang', 'Tanggal_Upload'],
      color: '#334155'
    },
    {
      name: CONFIG.SHEETS.KEUANGAN,
      headers: ['ID_Transaksi', 'Tanggal', 'Bulan', 'Tahun', 'Jenis', 'Kategori', 'Kelas', 'Nominal', 'Keterangan', 'Dicatat_Oleh'],
      color: '#0f766e'
    },
    {
      name: CONFIG.SHEETS.PEMBAYARAN_ASATIDZ,
      headers: ['ID_Bayar', 'Tanggal', 'Bulan', 'Tahun', 'ID_Siswa', 'Nama_Santri', 'Kelas', 'Kategori', 'Nominal', 'Keterangan', 'Dicatat_Oleh'],
      color: '#0369a1'
    },
    {
      name: CONFIG.SHEETS.ABSENSI_ASATIDZ,
      headers: ['ID_Absen', 'Tanggal', 'Bulan', 'Tahun', 'ID_User', 'Nama_Asatidz', 'Kelas_Tugas', 'Status', 'Dicatat_Oleh', 'Timestamp'],
      color: '#0f766e'
    },
    {
      name: CONFIG.SHEETS.MAPEL,
      headers: ['ID_Mapel', 'Nama_Mapel', 'Kitab', 'Kelas', 'Created_At'],
      color: '#6d28d9'
    }
  ];
}

/**
 * Fungsi utama untuk menyiapkan seluruh infrastruktur aplikasi.
 * Jalankan fungsi ini satu kali dari editor Apps Script.
 */
function setupAplikasi() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet aktif tidak ditemukan. Pastikan script terikat ke Google Spreadsheet.');
  }

  // 1. Buat seluruh sheet & header jika belum ada
  const schemas = getSheetSchemas_();
  schemas.forEach(function (schema) {
    ensureSheetWithHeaders_(ss, schema.name, schema.headers, schema.color);
  });

  // 2. Isi data awal jika sheet masih kosong (hanya header)
  seedInitialData_(ss);

  // 3. Buat struktur folder Google Drive & simpan ID ke ScriptProperties
  setupDriveFolders_();

  // 4. Pasang trigger otomatis (onEdit & Time-driven harian)
  setupTriggers_(ss);

  Logger.log('Setup MHM PAKIJANGAN selesai dengan sukses.');
  return {
    status: 'success',
    message: 'Setup database, folder Google Drive, data awal, dan trigger otomatis berhasil dijalankan.'
  };
}

/**
 * Memastikan sheet tersedia, header sesuai, dan diberi styling dasar.
 * Aman dijalankan ulang tanpa menghapus data yang sudah ada.
 */
function ensureSheetWithHeaders_(ss, sheetName, headers, headerColor) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  const lastRow = sheet.getLastRow();
  if (lastRow === 0) {
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange
      .setBackground(headerColor)
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setVerticalAlignment('middle');
    sheet.setFrozenRows(1);
    sheet.setRowHeight(1, 30);

    // Atur lebar kolom awal agar rapi
    for (let i = 1; i <= headers.length; i++) {
      sheet.setColumnWidth(i, 150);
    }
  }
  return sheet;
}

/**
 * Mengisi 1 akun Admin awal hanya jika sheet Users masih kosong (lastRow <= 1).
 * Seluruh sheet lain dibiarkan bersih siap pakai untuk data produksi madrasah.
 */
function seedInitialData_(ss) {
  const userSheet = ss.getSheetByName(CONFIG.SHEETS.USERS);
  if (userSheet && userSheet.getLastRow() <= 1) {
    const usersData = [
      ['USR-001', 'Administrator Madrasah', '', '', 'admin', 'admin123', 'Admin', 'Semua', '', '', '', '', '', '', 'Aktif']
    ];
    userSheet.getRange(2, 1, usersData.length, usersData[0].length).setValues(usersData);
  }
}

/**
 * Membuat folder utama & subfolder di Google Drive secara idempoten.
 */
function setupDriveFolders_() {
  const props = PropertiesService.getScriptProperties();
  const rootFolder = getOrCreateFolder_(null, CONFIG.DRIVE_ROOT_FOLDER);
  const fotoFolder = getOrCreateFolder_(rootFolder, CONFIG.DRIVE_SUBFOLDERS.FOTO);
  const kkFolder = getOrCreateFolder_(rootFolder, CONFIG.DRIVE_SUBFOLDERS.KK);
  const arsipFolder = getOrCreateFolder_(rootFolder, CONFIG.DRIVE_SUBFOLDERS.ARSIP);

  props.setProperties({
    [CONFIG.PROP_KEYS.FOLDER_ROOT]: rootFolder.getId(),
    [CONFIG.PROP_KEYS.FOLDER_FOTO]: fotoFolder.getId(),
    [CONFIG.PROP_KEYS.FOLDER_KK]: kkFolder.getId(),
    [CONFIG.PROP_KEYS.FOLDER_ARSIP]: arsipFolder.getId()
  });
}

/**
 * Helper untuk mencari folder berdasarkan nama di parent tertentu, atau membuatnya jika belum ada.
 */
function getOrCreateFolder_(parentFolder, folderName) {
  const iterator = parentFolder
    ? parentFolder.getFoldersByName(folderName)
    : DriveApp.getFoldersByName(folderName);

  if (iterator.hasNext()) {
    return iterator.next();
  }
  return parentFolder
    ? parentFolder.createFolder(folderName)
    : DriveApp.createFolder(folderName);
}

/**
 * Memasang trigger otomatis secara programatis tanpa duplikasi.
 */
function setupTriggers_(ss) {
  const existingTriggers = ScriptApp.getProjectTriggers();
  const existingHandlers = existingTriggers.map(function (t) {
    return t.getHandlerFunction();
  });

  // Trigger onEdit untuk pencatatan timestamp/audit otomatis saat sheet diedit manual
  if (existingHandlers.indexOf('handleSheetOnEdit') === -1) {
    ScriptApp.newTrigger('handleSheetOnEdit')
      .forSpreadsheet(ss)
      .onEdit()
      .create();
  }

  // Trigger Time-driven harian pukul 06:00 WIB untuk pemeliharaan/ringkasan harian
  if (existingHandlers.indexOf('runDailyMaintenance') === -1) {
    ScriptApp.newTrigger('runDailyMaintenance')
      .timeBased()
      .everyDays(1)
      .atHour(6)
      .create();
  }
}
