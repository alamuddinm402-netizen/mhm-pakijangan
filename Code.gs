/**
 * ============================================================================
 * MHM PAKIJANGAN - Sistem Informasi & Administrasi Madrasah
 * File: Code.gs
 * Deskripsi: Backend utama Web App (doGet, include, autentikasi RBAC,
 *            API CRUD batch Google Sheets, upload Google Drive, dan trigger).
 * ============================================================================
 */

/**
 * Entry point Web App Google Apps Script.
 */
/**
 * Entry point GET: Mengembalikan JSON jika ada parameter ?action=...,
 * atau merender Web App HTML jika dibuka langsung di browser.
 */
function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.action) {
      const action = String(e.parameter.action).trim();
      if (action === 'health') {
        return jsonResponse_({ status: 'success', success: true, message: 'API MHM PAKIJANGAN aktif.', data: { timestamp: nowStr_() } });
      }
      if (action === 'getAppLogo') {
        return jsonResponse_(formatApiResult_(getAppLogo()));
      }
      return jsonResponse_({ status: 'error', success: false, message: 'Aksi GET tidak dikenali: ' + action, data: null });
    }

    const template = HtmlService.createTemplateFromFile('Index');
    return template
      .evaluate()
      .setTitle('MHM PAKIJANGAN — Sistem Informasi Madrasah')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return jsonResponse_({ status: 'error', success: false, message: err.message, data: null });
  }
}

/**
 * Entry point POST anti-CORS untuk Frontend Hybrid (Vercel / GitHub Pages).
 * Menerima Content-Type: text/plain;charset=utf-8 dengan payload JSON { action, args }.
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ status: 'error', success: false, message: 'Body request kosong.', data: null });
    }
    const body = JSON.parse(e.postData.contents);
    const action = String(body.action || '').trim();
    const args = Array.isArray(body.args) ? body.args : [];

    const ALLOWED_ACTIONS = {
      loginUser: loginUser,
      changeOwnPassword: changeOwnPassword,
      getDashboardSummary: getDashboardSummary,
      getUsersList: getUsersList,
      saveUser: saveUser,
      deleteUser: deleteUser,
      getSiswaList: getSiswaList,
      saveSiswa: saveSiswa,
      deleteSiswa: deleteSiswa,
      getSyahriyahBySiswa: getSyahriyahBySiswa,
      saveSyahriyah: saveSyahriyah,
      deleteSyahriyah: deleteSyahriyah,
      getRapotBySiswa: getRapotBySiswa,
      saveRapot: saveRapot,
      getAbsensiByDateAndKelas: getAbsensiByDateAndKelas,
      saveAbsensiBatch: saveAbsensiBatch,
      getAbsensiAsatidzByDate: getAbsensiAsatidzByDate,
      saveAbsensiAsatidzBatch: saveAbsensiAsatidzBatch,
      getRekapAbsenSiswa: getRekapAbsenSiswa,
      getRekapAbsenAsatidz: getRekapAbsenAsatidz,
      getInventarisList: getInventarisList,
      saveInventaris: saveInventaris,
      deleteInventaris: deleteInventaris,
      getArsipList: getArsipList,
      saveArsip: saveArsip,
      deleteArsip: deleteArsip,
      getKeuanganList: getKeuanganList,
      saveKeuangan: saveKeuangan,
      deleteKeuangan: deleteKeuangan,
      getPembayaranAsatidzList: getPembayaranAsatidzList,
      savePembayaranAsatidz: savePembayaranAsatidz,
      deletePembayaranAsatidz: deletePembayaranAsatidz,
      getRekapSetoranKelas: getRekapSetoranKelas,
      getMapelList: getMapelList,
      saveMapel: saveMapel,
      deleteMapel: deleteMapel,
      getAppLogo: getAppLogo,
      saveAppLogo: saveAppLogo
    };

    if (!ALLOWED_ACTIONS[action]) {
      return jsonResponse_({ status: 'error', success: false, message: 'Endpoint "' + action + '" tidak ditemukan.', data: null });
    }

    const result = ALLOWED_ACTIONS[action].apply(null, args);
    return jsonResponse_(formatApiResult_(result));
  } catch (err) {
    return jsonResponse_({ status: 'error', success: false, message: err.message || 'Gagal memproses request.', data: null });
  }
}

function formatApiResult_(res) {
  const ok = Boolean(res && res.status === 'success');
  return {
    success: ok,
    status: ok ? 'success' : 'error',
    message: (res && res.message) ? res.message : (ok ? 'Berhasil' : 'Terjadi kesalahan'),
    data: (res && res.data !== undefined) ? res.data : null
  };
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Helper untuk menyisipkan file HTML modular (Stylesheet.html / JavaScript.html).
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ============================================================================
// HELPER RESPON & UTILITAS DATABASE
// ============================================================================

function resSuccess_(message, data) {
  return {
    status: 'success',
    message: message || 'Berhasil',
    data: data !== undefined ? data : null
  };
}

function resError_(message) {
  return {
    status: 'error',
    message: message || 'Terjadi kesalahan pada server.',
    data: null
  };
}

function nowStr_() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
}

function todayStr_() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
}

/**
 * Mengambil nama bulan Indonesia dan tahun secara otomatis dari tanggal YYYY-MM-DD.
 */
function getIndonesianMonthYear_(dateStr) {
  const bulanList = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  const parts = String(dateStr || todayStr_()).split('-');
  const year = parts[0] || String(new Date().getFullYear());
  const monthIdx = (parseInt(parts[1], 10) || (new Date().getMonth() + 1)) - 1;
  return {
    bulan: bulanList[monthIdx] || bulanList[0],
    tahun: year
  };
}

function getSpreadsheet_() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    const props = PropertiesService.getScriptProperties();
    const ssId = props.getProperty('MHM_SPREADSHEET_ID');
    if (ssId) {
      ss = SpreadsheetApp.openById(ssId);
    }
  }
  if (!ss) throw new Error('Spreadsheet aktif tidak ditemukan. Pastikan script terikat ke Google Spreadsheet.');
  return ss;
}

/**
 * Membaca seluruh data sheet secara batch (aman jika sheet kosong).
 * Mengembalikan { sheet, headers, rows } di mana rows adalah array of objects.
 */
function readSheetObjects_(sheetName) {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('Sheet "' + sheetName + '" belum dibuat. Jalankan setupAplikasi() terlebih dahulu.');
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return { sheet: sheet, headers: [], rows: [] };

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  if (lastRow <= 1) {
    return { sheet: sheet, headers: headers, rows: [] };
  }

  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const rows = values.map(function (row, idx) {
    const obj = { _rowIndex: idx + 2 };
    headers.forEach(function (h, cIdx) {
      let val = row[cIdx];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, 'Asia/Jakarta', 'yyyy-MM-dd');
      }
      obj[h] = val !== undefined && val !== null ? String(val) : '';
    });
    return obj;
  });

  return { sheet: sheet, headers: headers, rows: rows };
}

/**
 * Menghasilkan ID unik berurutan berdasarkan prefix (contoh: SIS-004).
 */
function generateNextId_(prefix, rows, idField) {
  let maxNum = 0;
  rows.forEach(function (r) {
    const val = String(r[idField] || '');
    if (val.indexOf(prefix + '-') === 0) {
      const numPart = parseInt(val.replace(prefix + '-', ''), 10);
      if (!isNaN(numPart) && numPart > maxNum) {
        maxNum = numPart;
      }
    }
  });
  const next = String(maxNum + 1).padStart(3, '0');
  return prefix + '-' + next;
}

/**
 * Memverifikasi sesi pengguna & hak akses (RBAC) di sisi server.
 */
function authorizeUser_(auth, allowedRoles, targetKelas) {
  if (!auth || !auth.id || !auth.username) {
    throw new Error('Sesi tidak valid. Silakan login kembali.');
  }

  const { rows } = readSheetObjects_(CONFIG.SHEETS.USERS);
  const user = rows.find(function (u) {
    return u.ID_User === auth.id && u.Username === auth.username && u.Status === 'Aktif';
  });

  if (!user) {
    throw new Error('Akun tidak ditemukan atau sudah dinonaktifkan.');
  }

  if (allowedRoles && allowedRoles.length > 0 && allowedRoles.indexOf(user.Role) === -1) {
    throw new Error('Akses ditolak. Fitur ini hanya untuk: ' + allowedRoles.join(', ') + '.');
  }

  if (user.Role === 'Guru' && targetKelas) {
    const assigned = String(user.Kelas_Tugas || '')
      .split(',')
      .map(function (k) { return k.trim(); })
      .filter(Boolean);
    if (assigned.indexOf(String(targetKelas).trim()) === -1) {
      throw new Error('Akses ditolak. Anda hanya ditugaskan untuk kelas: ' + user.Kelas_Tugas + '.');
    }
  }

  return {
    id: user.ID_User,
    nama: user.Nama,
    username: user.Username,
    role: user.Role,
    kelasTugas: user.Kelas_Tugas
  };
}

/**
 * Mengunggah file Base64 dari frontend ke folder Google Drive tertentu.
 */
function uploadBase64ToDrive_(base64Data, fileName, mimeType, propFolderKey) {
  if (!base64Data) return '';

  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty(propFolderKey);
  let folder;

  if (folderId) {
    try {
      folder = DriveApp.getFolderById(folderId);
    } catch (err) {
      folder = null;
    }
  }

  if (!folder) {
    setupDriveFolders_();
    folderId = props.getProperty(propFolderKey);
    folder = DriveApp.getFolderById(folderId);
  }

  // Pisahkan header data URL jika ada (data:image/png;base64,...)
  const parts = String(base64Data).split(',');
  const rawBase64 = parts.length > 1 ? parts[1] : parts[0];
  const decoded = Utilities.base64Decode(rawBase64);
  const blob = Utilities.newBlob(decoded, mimeType || 'application/octet-stream', fileName || ('file_' + Date.now()));
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  if (String(mimeType || '').indexOf('image/') === 0) {
    return 'https://lh3.googleusercontent.com/d/' + file.getId();
  }
  return 'https://drive.google.com/uc?export=view&id=' + file.getId();
}

// ============================================================================
// 1. AUTENTIKASI & DATA AWAL DASHBOARD
// ============================================================================

function loginUser(username, password) {
  try {
    const uname = String(username || '').trim();
    const pwd = String(password || '').trim();
    if (!uname || !pwd) {
      return resError_('Username dan password wajib diisi.');
    }

    const { rows } = readSheetObjects_(CONFIG.SHEETS.USERS);
    const found = rows.find(function (u) {
      return u.Username === uname && u.Password === pwd;
    });

    if (!found) {
      return resError_('Username atau password salah.');
    }
    if (found.Status !== 'Aktif') {
      return resError_('Akun Anda sedang nonaktif. Hubungi Admin Madrasah.');
    }

    return resSuccess_('Login berhasil. Selamat datang, ' + found.Nama + '!', {
      user: {
        id: found.ID_User,
        nama: found.Nama,
        username: found.Username,
        role: found.Role,
        kelasTugas: found.Kelas_Tugas
      }
    });
  } catch (err) {
    return resError_(err.message);
  }
}

function getDashboardSummary(auth) {
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    const siswaRows = readSheetObjects_(CONFIG.SHEETS.SISWA).rows;
    const absensiRows = readSheetObjects_(CONFIG.SHEETS.ABSENSI).rows;
    const syahriyahRows = readSheetObjects_(CONFIG.SHEETS.SYAHRIYAH).rows;
    const invRows = readSheetObjects_(CONFIG.SHEETS.INVENTARIS).rows;
    const arsipRows = readSheetObjects_(CONFIG.SHEETS.ARSIP).rows;
    const userRows = readSheetObjects_(CONFIG.SHEETS.USERS).rows;

    const assignedClasses = user.role === 'Guru'
      ? String(user.kelasTugas || '').split(',').map(function (c) { return c.trim(); }).filter(Boolean)
      : [];

    const filteredSiswa = user.role === 'Guru'
      ? siswaRows.filter(function (s) { return assignedClasses.indexOf(s.Kelas) !== -1; })
      : siswaRows;

    const today = todayStr_();
    const todayAbsensi = absensiRows.filter(function (a) {
      const matchDate = a.Tanggal === today;
      const matchClass = user.role === 'Guru' ? assignedClasses.indexOf(a.Kelas) !== -1 : true;
      return matchDate && matchClass;
    });

    const hadirCount = todayAbsensi.filter(function (a) { return a.Status === 'Hadir'; }).length;

    const lunasSyahriyah = syahriyahRows.filter(function (sy) {
      const matchClass = user.role === 'Guru' ? assignedClasses.indexOf(sy.Kelas) !== -1 : true;
      return sy.Status === 'Lunas' && matchClass;
    });
    const totalPemasukan = lunasSyahriyah.reduce(function (sum, sy) {
      return sum + (parseInt(sy.Nominal, 10) || 0);
    }, 0);

    const allClasses = ['Kelas 1', 'Kelas 2', 'Kelas 3', 'Kelas 4', 'Wustho'];

    return resSuccess_('Ringkasan dashboard berhasil dimuat.', {
      stats: {
        totalSiswa: filteredSiswa.length,
        totalGuru: userRows.filter(function (u) { return u.Role === 'Guru'; }).length,
        hadirHariIni: hadirCount,
        absenTercatatHariIni: todayAbsensi.length,
        totalPemasukanSyahriyah: totalPemasukan,
        totalInventaris: invRows.length,
        totalArsip: arsipRows.length
      },
      availableClasses: user.role === 'Guru' ? assignedClasses : allClasses
    });
  } catch (err) {
    return resError_(err.message);
  }
}

// ============================================================================
// 2. MANAJEMEN GURU & PENGGUNA (ADMIN ONLY)
// ============================================================================

function getUsersList(auth) {
  try {
    authorizeUser_(auth, ['Admin']);
    const { rows } = readSheetObjects_(CONFIG.SHEETS.USERS);
    // Jangan kirim password mentah ke frontend
    const safeUsers = rows.map(function (u) {
      return {
        ID_User: u.ID_User,
        Nama: u.Nama,
        Tempat_Lahir: u.Tempat_Lahir || '',
        Tanggal_Lahir: u.Tanggal_Lahir || '',
        Username: u.Username,
        Role: u.Role,
        Kelas_Tugas: u.Kelas_Tugas,
        No_KK: u.No_KK || '',
        No_KTP: u.No_KTP || '',
        Tahun_Masuk: u.Tahun_Masuk || '',
        URL_KK: u.URL_KK || '',
        URL_KTP: u.URL_KTP || '',
        URL_Ijazah: u.URL_Ijazah || '',
        Status: u.Status
      };
    });
    return resSuccess_('Data pengguna dimuat.', safeUsers);
  } catch (err) {
    return resError_(err.message);
  }
}

function saveUser(auth, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    authorizeUser_(auth, ['Admin']);
    if (!payload || !payload.Nama || !payload.Username || !payload.Role) {
      return resError_('Nama, Username, dan Role wajib diisi.');
    }

    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.USERS);
    const uname = String(payload.Username).trim();
    const isEdit = Boolean(payload.ID_User);

    // Cek duplikasi username
    const dup = rows.find(function (u) {
      return u.Username === uname && u.ID_User !== payload.ID_User;
    });
    if (dup) {
      return resError_('Username "' + uname + '" sudah digunakan.');
    }

    if (isEdit) {
      const existing = rows.find(function (u) { return u.ID_User === payload.ID_User; });
      if (!existing) return resError_('Data pengguna tidak ditemukan.');

      let urlKk = existing.URL_KK || '';
      if (payload.kkBase64) {
        urlKk = uploadBase64ToDrive_(payload.kkBase64, 'KK_GURU_' + uname + '_' + Date.now(), payload.kkMime || 'application/pdf', CONFIG.PROP_KEYS.FOLDER_KK);
      }
      let urlKtp = existing.URL_KTP || '';
      if (payload.ktpBase64) {
        urlKtp = uploadBase64ToDrive_(payload.ktpBase64, 'KTP_GURU_' + uname + '_' + Date.now(), payload.ktpMime || 'image/jpeg', CONFIG.PROP_KEYS.FOLDER_KK);
      }
      let urlIjazah = existing.URL_Ijazah || '';
      if (payload.ijazahBase64) {
        urlIjazah = uploadBase64ToDrive_(payload.ijazahBase64, 'IJAZAH_GURU_' + uname + '_' + Date.now(), payload.ijazahMime || 'application/pdf', CONFIG.PROP_KEYS.FOLDER_ARSIP);
      }

      const finalPassword = payload.Password ? String(payload.Password).trim() : existing.Password;
      const rowData = [
        existing.ID_User,
        String(payload.Nama).trim(),
        String(payload.Tempat_Lahir || '').trim(),
        String(payload.Tanggal_Lahir || '').trim(),
        uname,
        finalPassword,
        payload.Role,
        payload.Role === 'Admin' ? 'Semua' : String(payload.Kelas_Tugas || '').trim(),
        String(payload.No_KK || '').trim(),
        String(payload.No_KTP || '').trim(),
        String(payload.Tahun_Masuk || '').trim(),
        urlKk,
        urlKtp,
        urlIjazah,
        payload.Status || 'Aktif'
      ];
      sheet.getRange(existing._rowIndex, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Data pengguna berhasil diperbarui.');
    } else {
      if (!payload.Password) {
        return resError_('Password wajib diisi untuk pengguna baru.');
      }
      let urlKk = '';
      if (payload.kkBase64) {
        urlKk = uploadBase64ToDrive_(payload.kkBase64, 'KK_GURU_' + uname + '_' + Date.now(), payload.kkMime || 'application/pdf', CONFIG.PROP_KEYS.FOLDER_KK);
      }
      let urlKtp = '';
      if (payload.ktpBase64) {
        urlKtp = uploadBase64ToDrive_(payload.ktpBase64, 'KTP_GURU_' + uname + '_' + Date.now(), payload.ktpMime || 'image/jpeg', CONFIG.PROP_KEYS.FOLDER_KK);
      }
      let urlIjazah = '';
      if (payload.ijazahBase64) {
        urlIjazah = uploadBase64ToDrive_(payload.ijazahBase64, 'IJAZAH_GURU_' + uname + '_' + Date.now(), payload.ijazahMime || 'application/pdf', CONFIG.PROP_KEYS.FOLDER_ARSIP);
      }
      const newId = generateNextId_('USR', rows, 'ID_User');
      const rowData = [
        newId,
        String(payload.Nama).trim(),
        String(payload.Tempat_Lahir || '').trim(),
        String(payload.Tanggal_Lahir || '').trim(),
        uname,
        String(payload.Password).trim(),
        payload.Role,
        payload.Role === 'Admin' ? 'Semua' : String(payload.Kelas_Tugas || '').trim(),
        String(payload.No_KK || '').trim(),
        String(payload.No_KTP || '').trim(),
        String(payload.Tahun_Masuk || '').trim(),
        urlKk,
        urlKtp,
        urlIjazah,
        payload.Status || 'Aktif'
      ];
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Pengguna baru berhasil ditambahkan.');
    }
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

function deleteUser(auth, idUser) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const admin = authorizeUser_(auth, ['Admin']);
    if (admin.id === idUser) {
      return resError_('Anda tidak dapat menghapus akun Anda sendiri yang sedang login.');
    }
    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.USERS);
    const target = rows.find(function (u) { return u.ID_User === idUser; });
    if (!target) return resError_('Pengguna tidak ditemukan.');

    sheet.deleteRow(target._rowIndex);
    return resSuccess_('Pengguna berhasil dihapus.');
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 3. MANAJEMEN DATA SISWA & UPLOAD DRIVE
// ============================================================================

function getSiswaList(auth, filterKelas) {
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    const { rows } = readSheetObjects_(CONFIG.SHEETS.SISWA);
    const syahriyahRows = readSheetObjects_(CONFIG.SHEETS.SYAHRIYAH).rows;

    const bulanList = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
    const now = new Date();
    const currentMonth = bulanList[now.getMonth()];
    const currentYear = String(now.getFullYear());

    const lunasMap = {};
    syahriyahRows.forEach(function (sy) {
      if (sy.Bulan === currentMonth && String(sy.Tahun) === currentYear && sy.Status === 'Lunas') {
        lunasMap[sy.ID_Siswa] = true;
      }
    });

    let result = rows.map(function (s) {
      return Object.assign({}, s, {
        Syahriyah_Bulan_Ini: lunasMap[s.ID_Siswa] ? 'Lunas' : 'Belum Lunas'
      });
    });

    if (user.role === 'Guru') {
      const assigned = String(user.kelasTugas || '').split(',').map(function (c) { return c.trim(); });
      result = result.filter(function (s) { return assigned.indexOf(s.Kelas) !== -1; });
    } else if (filterKelas && filterKelas !== 'Semua') {
      result = result.filter(function (s) { return s.Kelas === filterKelas; });
    }

    return resSuccess_('Data siswa berhasil dimuat.', result);
  } catch (err) {
    return resError_(err.message);
  }
}

function saveSiswa(auth, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    if (!payload || !payload.Nama || !payload.Kelas || !payload.NIK) {
      return resError_('Nama Siswa, Kelas, dan NIK wajib diisi.');
    }

    const targetKelas = String(payload.Kelas).trim();
    if (user.role === 'Guru') {
      authorizeUser_(auth, ['Guru'], targetKelas);
    }

    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.SISWA);
    const isEdit = Boolean(payload.ID_Siswa);
    const existing = isEdit ? rows.find(function (s) { return s.ID_Siswa === payload.ID_Siswa; }) : null;
    if (isEdit && !existing) {
      return resError_('Data siswa tidak ditemukan.');
    }
    if (isEdit && user.role === 'Guru') {
      authorizeUser_(auth, ['Guru'], existing.Kelas);
    }

    // Upload Foto Siswa jika ada file baru
    let urlFoto = existing ? existing.URL_Foto : '';
    if (payload.fotoBase64) {
      urlFoto = uploadBase64ToDrive_(
        payload.fotoBase64,
        'FOTO_' + String(payload.Nama).replace(/\s+/g, '_') + '_' + Date.now(),
        payload.fotoMime || 'image/jpeg',
        CONFIG.PROP_KEYS.FOLDER_FOTO
      );
    }

    // Upload Dokumen KK jika ada file baru
    let urlKK = existing ? existing.URL_KK : '';
    if (payload.kkBase64) {
      urlKK = uploadBase64ToDrive_(
        payload.kkBase64,
        'KK_' + String(payload.Nama).replace(/\s+/g, '_') + '_' + Date.now(),
        payload.kkMime || 'application/pdf',
        CONFIG.PROP_KEYS.FOLDER_KK
      );
    }

    if (isEdit) {
      const rowData = [
        existing.ID_Siswa,
        String(payload.No_Stambuk || '').trim(),
        String(payload.Nama).trim(),
        String(payload.Tempat_Lahir || '').trim(),
        String(payload.Tanggal_Lahir || '').trim(),
        String(payload.Kelas).trim(),
        String(payload.NIK).trim(),
        String(payload.Nama_Ortu || '').trim(),
        String(payload.No_HP || '').trim(),
        String(payload.Alamat || '').trim(),
        urlFoto,
        urlKK,
        existing.Created_At || nowStr_()
      ];
      sheet.getRange(existing._rowIndex, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Data siswa berhasil diperbarui.');
    } else {
      const newId = generateNextId_('SIS', rows, 'ID_Siswa');
      const rowData = [
        newId,
        String(payload.No_Stambuk || '').trim(),
        String(payload.Nama).trim(),
        String(payload.Tempat_Lahir || '').trim(),
        String(payload.Tanggal_Lahir || '').trim(),
        String(payload.Kelas).trim(),
        String(payload.NIK).trim(),
        String(payload.Nama_Ortu || '').trim(),
        String(payload.No_HP || '').trim(),
        String(payload.Alamat || '').trim(),
        urlFoto,
        urlKK,
        nowStr_()
      ];
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Siswa baru berhasil ditambahkan.');
    }
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

function deleteSiswa(auth, idSiswa) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    authorizeUser_(auth, ['Admin']);
    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.SISWA);
    const target = rows.find(function (s) { return s.ID_Siswa === idSiswa; });
    if (!target) return resError_('Siswa tidak ditemukan.');

    sheet.deleteRow(target._rowIndex);
    return resSuccess_('Data siswa berhasil dihapus.');
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 4. PEMBAYARAN SYAHRIYAH (SPP BULANAN)
// ============================================================================

function getSyahriyahBySiswa(auth, idSiswa) {
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    const siswaRows = readSheetObjects_(CONFIG.SHEETS.SISWA).rows;
    const siswa = siswaRows.find(function (s) { return s.ID_Siswa === idSiswa; });
    if (!siswa) return resError_('Siswa tidak ditemukan.');

    if (user.role === 'Guru') {
      authorizeUser_(auth, ['Guru'], siswa.Kelas);
    }

    const { rows } = readSheetObjects_(CONFIG.SHEETS.SYAHRIYAH);
    const history = rows.filter(function (r) { return r.ID_Siswa === idSiswa; });
    return resSuccess_('Riwayat syahriyah dimuat.', history);
  } catch (err) {
    return resError_(err.message);
  }
}

function saveSyahriyah(auth, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    if (!payload || !payload.ID_Siswa || !payload.Bulan || !payload.Tahun) {
      return resError_('Data siswa, bulan, dan tahun wajib diisi.');
    }

    const siswaRows = readSheetObjects_(CONFIG.SHEETS.SISWA).rows;
    const siswa = siswaRows.find(function (s) { return s.ID_Siswa === payload.ID_Siswa; });
    if (!siswa) return resError_('Siswa tidak ditemukan.');

    if (user.role === 'Guru') {
      authorizeUser_(auth, ['Guru'], siswa.Kelas);
    }

    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.SYAHRIYAH);
    const existing = rows.find(function (r) {
      return r.ID_Siswa === payload.ID_Siswa && r.Bulan === payload.Bulan && r.Tahun === String(payload.Tahun);
    });

    const nominal = parseInt(payload.Nominal, 10) || 0;
    const status = payload.Status || 'Lunas';
    const tglBayar = payload.Tanggal_Bayar || todayStr_();

    if (existing) {
      const rowData = [
        existing.ID_Bayar,
        siswa.ID_Siswa,
        siswa.Nama,
        siswa.Kelas,
        payload.Bulan,
        String(payload.Tahun),
        nominal,
        status,
        tglBayar,
        String(payload.Keterangan || '').trim()
      ];
      sheet.getRange(existing._rowIndex, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Pembayaran syahriyah bulan ' + payload.Bulan + ' diperbarui.');
    } else {
      const newId = generateNextId_('SYH', rows, 'ID_Bayar');
      const rowData = [
        newId,
        siswa.ID_Siswa,
        siswa.Nama,
        siswa.Kelas,
        payload.Bulan,
        String(payload.Tahun),
        nominal,
        status,
        tglBayar,
        String(payload.Keterangan || '').trim()
      ];
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, rowData.length).setValues([rowData]);
      // Otomatis catat ke rekapan Keuangan jika status Lunas
      if (status === 'Lunas' && nominal > 0) {
        const keu = readSheetObjects_(CONFIG.SHEETS.KEUANGAN);
        const my = getIndonesianMonthYear_(tglBayar);
        const keuId = generateNextId_('KEU', keu.rows, 'ID_Transaksi');
        keu.sheet.getRange(keu.sheet.getLastRow() + 1, 1, 1, 10).setValues([[
          keuId, tglBayar, my.bulan, my.tahun, 'Masuk', 'Syahriyah',
          siswa.Kelas, nominal,
          'Syahriyah ' + siswa.Nama + ' (' + payload.Bulan + ' ' + payload.Tahun + ')' + (payload.Keterangan ? ' - ' + payload.Keterangan : ''),
          user.nama
        ]]);
      }
      return resSuccess_('Pembayaran syahriyah berhasil dicatat.');
    }
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

function deleteSyahriyah(auth, idBayar) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    authorizeUser_(auth, ['Admin']);
    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.SYAHRIYAH);
    const target = rows.find(function (r) { return r.ID_Bayar === idBayar; });
    if (!target) return resError_('Data pembayaran tidak ditemukan.');

    sheet.deleteRow(target._rowIndex);
    return resSuccess_('Catatan pembayaran syahriyah dihapus.');
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 5. RAPOT DIGITAL SISWA
// ============================================================================

function getRapotBySiswa(auth, idSiswa) {
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    const siswaRows = readSheetObjects_(CONFIG.SHEETS.SISWA).rows;
    const siswa = siswaRows.find(function (s) { return s.ID_Siswa === idSiswa; });
    if (!siswa) return resError_('Siswa tidak ditemukan.');

    if (user.role === 'Guru') {
      authorizeUser_(auth, ['Guru'], siswa.Kelas);
    }

    const { rows } = readSheetObjects_(CONFIG.SHEETS.RAPOT);
    const rapotList = rows.filter(function (r) { return r.ID_Siswa === idSiswa; });
    return resSuccess_('Data rapot siswa dimuat.', rapotList);
  } catch (err) {
    return resError_(err.message);
  }
}

function saveRapot(auth, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    if (!payload || !payload.ID_Siswa || !payload.Semester || !payload.Tahun_Ajaran) {
      return resError_('Siswa, Semester, dan Tahun Ajaran wajib diisi.');
    }

    const siswaRows = readSheetObjects_(CONFIG.SHEETS.SISWA).rows;
    const siswa = siswaRows.find(function (s) { return s.ID_Siswa === payload.ID_Siswa; });
    if (!siswa) return resError_('Siswa tidak ditemukan.');

    if (user.role === 'Guru') {
      authorizeUser_(auth, ['Guru'], siswa.Kelas);
    }

    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.RAPOT);
    const existing = rows.find(function (r) {
      return r.ID_Siswa === payload.ID_Siswa &&
             r.Semester === payload.Semester &&
             r.Tahun_Ajaran === payload.Tahun_Ajaran;
    });

    const jsonNilai = typeof payload.Data_Nilai_JSON === 'string'
      ? payload.Data_Nilai_JSON
      : JSON.stringify(payload.Data_Nilai_JSON || []);

    if (existing) {
      const rowData = [
        existing.ID_Rapot,
        siswa.ID_Siswa,
        siswa.Nama,
        siswa.Kelas,
        payload.Semester,
        payload.Tahun_Ajaran,
        jsonNilai,
        String(payload.Catatan_Guru || '').trim(),
        nowStr_()
      ];
      sheet.getRange(existing._rowIndex, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Rapot digital berhasil diperbarui.');
    } else {
      const newId = generateNextId_('RPT', rows, 'ID_Rapot');
      const rowData = [
        newId,
        siswa.ID_Siswa,
        siswa.Nama,
        siswa.Kelas,
        payload.Semester,
        payload.Tahun_Ajaran,
        jsonNilai,
        String(payload.Catatan_Guru || '').trim(),
        nowStr_()
      ];
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Rapot digital berhasil disimpan.');
    }
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 6. ABSENSI SISWA TINGGAL CENTANG (BATCH OPERATION)
// ============================================================================

function getAbsensiByDateAndKelas(auth, tanggal, kelas) {
  try {
    authorizeUser_(auth, ['Admin', 'Guru'], kelas);
    if (!tanggal || !kelas) {
      return resError_('Tanggal dan Kelas wajib dipilih.');
    }

    const siswaRows = readSheetObjects_(CONFIG.SHEETS.SISWA).rows
      .filter(function (s) { return s.Kelas === kelas; });
    const absensiRows = readSheetObjects_(CONFIG.SHEETS.ABSENSI).rows
      .filter(function (a) { return a.Tanggal === tanggal && a.Kelas === kelas; });

    const statusMap = {};
    absensiRows.forEach(function (a) {
      statusMap[a.ID_Siswa] = a.Status;
    });

    const merged = siswaRows.map(function (s) {
      return {
        ID_Siswa: s.ID_Siswa,
        Nama_Siswa: s.Nama,
        Kelas: s.Kelas,
        Status: statusMap[s.ID_Siswa] || 'Hadir'
      };
    });

    return resSuccess_('Daftar absensi siap diisi.', {
      alreadySaved: absensiRows.length > 0,
      items: merged
    });
  } catch (err) {
    return resError_(err.message);
  }
}

function saveAbsensiBatch(auth, tanggal, kelas, records) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru'], kelas);
    if (!tanggal || !kelas || !Array.isArray(records) || records.length === 0) {
      return resError_('Data absensi tidak valid atau kosong.');
    }

    const { sheet, headers, rows } = readSheetObjects_(CONFIG.SHEETS.ABSENSI);
    const timestamp = nowStr_();

    // Pertahankan data absensi selain tanggal & kelas ini, lalu tulis ulang secara batch
    const keptRows = rows
      .filter(function (r) { return !(r.Tanggal === tanggal && r.Kelas === kelas); })
      .map(function (r) {
        return headers.map(function (h) { return r[h]; });
      });

    let nextNum = 0;
    rows.forEach(function (r) {
      const m = String(r.ID_Absen || '').match(/^ABS-(\d+)$/);
      if (m) {
        const n = parseInt(m[1], 10);
        if (n > nextNum) nextNum = n;
      }
    });

    const newRows = records.map(function (rec) {
      nextNum++;
      return [
        'ABS-' + String(nextNum).padStart(4, '0'),
        tanggal,
        kelas,
        rec.ID_Siswa,
        rec.Nama_Siswa,
        rec.Status || 'Hadir',
        user.nama,
        timestamp
      ];
    });

    const finalRows = keptRows.concat(newRows);
    if (sheet.getLastRow() > 1) {
      sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).clearContent();
    }
    if (finalRows.length > 0) {
      sheet.getRange(2, 1, finalRows.length, headers.length).setValues(finalRows);
    }

    return resSuccess_('Absensi kelas ' + kelas + ' tanggal ' + tanggal + ' berhasil disimpan (' + records.length + ' siswa).');
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 7. INVENTARIS MADRASAH (ADMIN ONLY)
// ============================================================================

function getInventarisList(auth) {
  try {
    authorizeUser_(auth, ['Admin']);
    const { rows } = readSheetObjects_(CONFIG.SHEETS.INVENTARIS);
    return resSuccess_('Data inventaris dimuat.', rows);
  } catch (err) {
    return resError_(err.message);
  }
}

function saveInventaris(auth, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    authorizeUser_(auth, ['Admin']);
    if (!payload || !payload.Nama_Barang) {
      return resError_('Nama Barang wajib diisi.');
    }

    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.INVENTARIS);
    const isEdit = Boolean(payload.ID_Barang);
    const existing = isEdit ? rows.find(function (b) { return b.ID_Barang === payload.ID_Barang; }) : null;
    if (isEdit && !existing) return resError_('Barang tidak ditemukan.');

    const rowData = [
      isEdit ? existing.ID_Barang : generateNextId_('INV', rows, 'ID_Barang'),
      String(payload.Nama_Barang).trim(),
      parseInt(payload.Jumlah, 10) || 1,
      payload.Kondisi || 'Baik',
      String(payload.Lokasi || '').trim(),
      payload.Tanggal_Input || todayStr_(),
      String(payload.Keterangan || '').trim()
    ];

    if (isEdit) {
      sheet.getRange(existing._rowIndex, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Data inventaris berhasil diperbarui.');
    } else {
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Barang inventaris baru berhasil ditambahkan.');
    }
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

function deleteInventaris(auth, idBarang) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    authorizeUser_(auth, ['Admin']);
    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.INVENTARIS);
    const target = rows.find(function (b) { return b.ID_Barang === idBarang; });
    if (!target) return resError_('Barang tidak ditemukan.');

    sheet.deleteRow(target._rowIndex);
    return resSuccess_('Barang inventaris berhasil dihapus.');
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 8. ARSIP MADRASAH & UPLOAD FILE DRIVE (ADMIN ONLY)
// ============================================================================

function getArsipList(auth) {
  try {
    authorizeUser_(auth, ['Admin']);
    const { rows } = readSheetObjects_(CONFIG.SHEETS.ARSIP);
    return resSuccess_('Data arsip dimuat.', rows);
  } catch (err) {
    return resError_(err.message);
  }
}

function saveArsip(auth, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    authorizeUser_(auth, ['Admin']);
    if (!payload || !payload.Nama_Santri || !payload.Tahun_Angkatan) {
      return resError_('Nama Santri dan Tahun Angkatan wajib diisi.');
    }

    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.ARSIP);
    const isEdit = Boolean(payload.ID_Arsip);
    const existing = isEdit ? rows.find(function (a) { return a.ID_Arsip === payload.ID_Arsip; }) : null;
    if (isEdit && !existing) return resError_('Arsip ijazah tidak ditemukan.');

    let urlDepan = existing ? (existing.URL_Depan || '') : '';
    if (payload.fileDepanBase64) {
      urlDepan = uploadBase64ToDrive_(
        payload.fileDepanBase64,
        'IJAZAH_DEPAN_' + String(payload.Nama_Santri).replace(/[^a-zA-Z0-9_-]/g, '_') + '_' + Date.now(),
        payload.fileDepanMime || 'application/pdf',
        CONFIG.PROP_KEYS.FOLDER_ARSIP
      );
    }

    let urlBelakang = existing ? (existing.URL_Belakang || '') : '';
    if (payload.fileBelakangBase64) {
      urlBelakang = uploadBase64ToDrive_(
        payload.fileBelakangBase64,
        'IJAZAH_BELAKANG_' + String(payload.Nama_Santri).replace(/[^a-zA-Z0-9_-]/g, '_') + '_' + Date.now(),
        payload.fileBelakangMime || 'application/pdf',
        CONFIG.PROP_KEYS.FOLDER_ARSIP
      );
    }

    const rowData = [
      isEdit ? existing.ID_Arsip : generateNextId_('ARS', rows, 'ID_Arsip'),
      String(payload.Nama_Santri).trim(),
      String(payload.Tahun_Angkatan).trim(),
      urlDepan,
      urlBelakang,
      todayStr_()
    ];

    if (isEdit) {
      sheet.getRange(existing._rowIndex, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Arsip ijazah berhasil diperbarui.');
    } else {
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Arsip ijazah berhasil disimpan.');
    }
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

function deleteArsip(auth, idArsip) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    authorizeUser_(auth, ['Admin']);
    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.ARSIP);
    const target = rows.find(function (a) { return a.ID_Arsip === idArsip; });
    if (!target) return resError_('Dokumen arsip tidak ditemukan.');

    sheet.deleteRow(target._rowIndex);
    return resSuccess_('Dokumen arsip berhasil dihapus.');
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 9. KEUANGAN MADRASAH & REKAPAN UANG MASUK/KELUAR
// ============================================================================

function getKeuanganList(auth, filterBulan, filterJenis, filterKategori) {
  try {
    authorizeUser_(auth, ['Admin', 'Guru']);
    const { rows } = readSheetObjects_(CONFIG.SHEETS.KEUANGAN);

    let items = rows;

    if (filterBulan && filterBulan !== 'Semua') {
      items = items.filter(function (k) { return k.Bulan === filterBulan; });
    }
    if (filterJenis && filterJenis !== 'Semua') {
      items = items.filter(function (k) { return k.Jenis === filterJenis; });
    }
    if (filterKategori && filterKategori !== 'Semua') {
      items = items.filter(function (k) { return k.Kategori === filterKategori; });
    }

    let totalMasuk = 0;
    let totalKeluar = 0;
    items.forEach(function (k) {
      const nom = parseInt(k.Nominal, 10) || 0;
      if (k.Jenis === 'Masuk') totalMasuk += nom;
      else if (k.Jenis === 'Keluar') totalKeluar += nom;
    });

    // Urutkan terbaru di atas
    items.sort(function (a, b) {
      return String(b.Tanggal).localeCompare(String(a.Tanggal)) || String(b.ID_Transaksi).localeCompare(String(a.ID_Transaksi));
    });

    return resSuccess_('Data keuangan madrasah dimuat.', {
      summary: {
        totalMasuk: totalMasuk,
        totalKeluar: totalKeluar,
        saldo: totalMasuk - totalKeluar
      },
      items: items
    });
  } catch (err) {
    return resError_(err.message);
  }
}

function saveKeuangan(auth, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const user = authorizeUser_(auth, ['Admin']);
    if (!payload || !payload.Tanggal || !payload.Jenis || !payload.Kategori || !payload.Nominal) {
      return resError_('Tanggal, Jenis, Kategori, dan Nominal wajib diisi.');
    }

    const tanggal = String(payload.Tanggal).trim();
    const my = getIndonesianMonthYear_(tanggal);
    const nominal = parseInt(payload.Nominal, 10) || 0;
    if (nominal <= 0) {
      return resError_('Nominal harus lebih dari 0.');
    }

    const kelasVal = String(payload.Kelas || 'Umum').trim() || 'Umum';

    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.KEUANGAN);
    const isEdit = Boolean(payload.ID_Transaksi);
    const existing = isEdit ? rows.find(function (r) { return r.ID_Transaksi === payload.ID_Transaksi; }) : null;
    if (isEdit && !existing) return resError_('Transaksi tidak ditemukan.');

    const rowData = [
      isEdit ? existing.ID_Transaksi : generateNextId_('KEU', rows, 'ID_Transaksi'),
      tanggal,
      my.bulan,
      my.tahun,
      payload.Jenis,
      String(payload.Kategori).trim(),
      kelasVal,
      nominal,
      String(payload.Keterangan || '').trim(),
      user.nama
    ];

    if (isEdit) {
      sheet.getRange(existing._rowIndex, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Transaksi keuangan berhasil diperbarui.');
    } else {
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Transaksi keuangan berhasil dicatat.');
    }
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

function deleteKeuangan(auth, idTransaksi) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    authorizeUser_(auth, ['Admin']);
    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.KEUANGAN);
    const target = rows.find(function (r) { return r.ID_Transaksi === idTransaksi; });
    if (!target) return resError_('Transaksi tidak ditemukan.');

    sheet.deleteRow(target._rowIndex);
    return resSuccess_('Transaksi keuangan dihapus.');
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 10. PEMBAYARAN ASATIDZ (HANYA UANG MASUK BERDASARKAN NAMA SANTRI)
// ============================================================================

function getPembayaranAsatidzList(auth, filterBulan, filterKategori, filterKelas) {
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    const { rows } = readSheetObjects_(CONFIG.SHEETS.PEMBAYARAN_ASATIDZ);

    let items = rows;
    if (user.role === 'Guru') {
      const assigned = String(user.kelasTugas || '').split(',').map(function (c) { return c.trim(); });
      items = items.filter(function (r) {
        return assigned.indexOf(r.Kelas) !== -1;
      });
    } else if (filterKelas && filterKelas !== 'Semua') {
      items = items.filter(function (r) { return r.Kelas === filterKelas; });
    }

    if (filterBulan && filterBulan !== 'Semua') {
      items = items.filter(function (r) { return r.Bulan === filterBulan; });
    }
    if (filterKategori && filterKategori !== 'Semua') {
      items = items.filter(function (r) { return r.Kategori === filterKategori; });
    }

    let totalMasuk = 0;
    items.forEach(function (r) {
      totalMasuk += (parseInt(r.Nominal, 10) || 0);
    });

    items.sort(function (a, b) {
      return String(b.Tanggal).localeCompare(String(a.Tanggal)) || String(b.ID_Bayar).localeCompare(String(a.ID_Bayar));
    });

    return resSuccess_('Data setoran asatidz dimuat.', {
      totalMasuk: totalMasuk,
      items: items
    });
  } catch (err) {
    return resError_(err.message);
  }
}

function savePembayaranAsatidz(auth, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    if (!payload || !payload.Tanggal || !payload.ID_Siswa || !payload.Kategori || !payload.Nominal) {
      return resError_('Tanggal, Nama Santri, Kategori, dan Nominal wajib diisi.');
    }

    const siswaRows = readSheetObjects_(CONFIG.SHEETS.SISWA).rows;
    const siswa = siswaRows.find(function (s) { return s.ID_Siswa === payload.ID_Siswa; });
    if (!siswa) {
      return resError_('Data santri tidak ditemukan.');
    }

    if (user.role === 'Guru') {
      authorizeUser_(auth, ['Guru'], siswa.Kelas);
    }

    const nominal = parseInt(payload.Nominal, 10) || 0;
    if (nominal <= 0) {
      return resError_('Nominal harus lebih dari 0.');
    }

    const tanggal = String(payload.Tanggal).trim();
    const my = getIndonesianMonthYear_(tanggal);
    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.PEMBAYARAN_ASATIDZ);
    const isEdit = Boolean(payload.ID_Bayar);
    const existing = isEdit ? rows.find(function (r) { return r.ID_Bayar === payload.ID_Bayar; }) : null;
    if (isEdit && !existing) return resError_('Data pembayaran tidak ditemukan.');

    const rowData = [
      isEdit ? existing.ID_Bayar : generateNextId_('PBA', rows, 'ID_Bayar'),
      tanggal,
      my.bulan,
      my.tahun,
      siswa.ID_Siswa,
      siswa.Nama,
      siswa.Kelas,
      String(payload.Kategori).trim(),
      nominal,
      String(payload.Keterangan || '').trim(),
      user.nama
    ];

    if (isEdit) {
      sheet.getRange(existing._rowIndex, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Setoran santri berhasil diperbarui.');
    } else {
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Setoran uang masuk santri berhasil dicatat.');
    }
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

function deletePembayaranAsatidz(auth, idBayar) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.PEMBAYARAN_ASATIDZ);
    const target = rows.find(function (r) { return r.ID_Bayar === idBayar; });
    if (!target) return resError_('Data pembayaran tidak ditemukan.');
    if (user.role === 'Guru') {
      authorizeUser_(auth, ['Guru'], target.Kelas);
    }

    sheet.deleteRow(target._rowIndex);
    return resSuccess_('Setoran santri dihapus.');
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 11. ABSENSI ASATIDZ & REKAP ABSENSI HARIAN / BULANAN
// ============================================================================

function getAbsensiAsatidzByDate(auth, tanggal) {
  try {
    authorizeUser_(auth, ['Admin']);
    if (!tanggal) return resError_('Tanggal wajib dipilih.');

    const guruRows = readSheetObjects_(CONFIG.SHEETS.USERS).rows
      .filter(function (u) { return u.Role === 'Guru' && u.Status === 'Aktif'; });
    const absRows = readSheetObjects_(CONFIG.SHEETS.ABSENSI_ASATIDZ).rows
      .filter(function (a) { return a.Tanggal === tanggal; });

    const statusMap = {};
    absRows.forEach(function (a) { statusMap[a.ID_User] = a.Status; });

    const merged = guruRows.map(function (u) {
      return {
        ID_User: u.ID_User,
        Nama_Asatidz: u.Nama,
        Kelas_Tugas: u.Kelas_Tugas || '-',
        Status: statusMap[u.ID_User] || 'Hadir'
      };
    });

    return resSuccess_('Daftar absen asatidz siap diisi.', {
      alreadySaved: absRows.length > 0,
      items: merged
    });
  } catch (err) {
    return resError_(err.message);
  }
}

function saveAbsensiAsatidzBatch(auth, tanggal, records) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const admin = authorizeUser_(auth, ['Admin']);
    if (!tanggal || !Array.isArray(records) || records.length === 0) {
      return resError_('Data absensi asatidz tidak valid.');
    }

    const { sheet, headers, rows } = readSheetObjects_(CONFIG.SHEETS.ABSENSI_ASATIDZ);
    const my = getIndonesianMonthYear_(tanggal);
    const timestamp = nowStr_();

    const keptRows = rows
      .filter(function (r) { return r.Tanggal !== tanggal; })
      .map(function (r) { return headers.map(function (h) { return r[h]; }); });

    let nextNum = 0;
    rows.forEach(function (r) {
      const m = String(r.ID_Absen || '').match(/^ABA-(\d+)$/);
      if (m) {
        const n = parseInt(m[1], 10);
        if (n > nextNum) nextNum = n;
      }
    });

    const newRows = records.map(function (rec) {
      nextNum++;
      return [
        'ABA-' + String(nextNum).padStart(4, '0'),
        tanggal,
        my.bulan,
        my.tahun,
        rec.ID_User,
        rec.Nama_Asatidz,
        rec.Kelas_Tugas || '-',
        rec.Status || 'Hadir',
        admin.nama,
        timestamp
      ];
    });

    const finalRows = keptRows.concat(newRows);
    if (sheet.getLastRow() > 1) {
      sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).clearContent();
    }
    if (finalRows.length > 0) {
      sheet.getRange(2, 1, finalRows.length, headers.length).setValues(finalRows);
    }

    return resSuccess_('Absensi Asatidz tanggal ' + tanggal + ' berhasil disimpan.');
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

function getRekapAbsenSiswa(auth, mode, tanggal, bulan, tahun, kelas) {
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    const targetKelas = user.role === 'Guru' ? user.kelasTugas : (kelas || 'Semua');
    if (user.role === 'Guru' && kelas && kelas !== 'Semua') {
      authorizeUser_(auth, ['Guru'], kelas);
    }

    const siswaRows = readSheetObjects_(CONFIG.SHEETS.SISWA).rows.filter(function (s) {
      return targetKelas === 'Semua' || s.Kelas === targetKelas;
    });
    const absRows = readSheetObjects_(CONFIG.SHEETS.ABSENSI).rows.filter(function (a) {
      if (targetKelas !== 'Semua' && a.Kelas !== targetKelas) return false;
      if (mode === 'Harian') return a.Tanggal === tanggal;
      const my = getIndonesianMonthYear_(a.Tanggal);
      return (!bulan || bulan === 'Semua' || my.bulan === bulan) && (!tahun || my.tahun === String(tahun));
    });

    const summary = siswaRows.map(function (s) {
      const mine = absRows.filter(function (a) { return a.ID_Siswa === s.ID_Siswa; });
      const counts = { Hadir: 0, Sakit: 0, Izin: 0, Alpa: 0 };
      mine.forEach(function (a) { if (counts[a.Status] !== undefined) counts[a.Status]++; });
      const total = mine.length;
      const persen = total > 0 ? Math.round((counts.Hadir / total) * 100) : 0;
      return {
        ID_Siswa: s.ID_Siswa,
        Nama: s.Nama,
        Kelas: s.Kelas,
        Hadir: counts.Hadir,
        Sakit: counts.Sakit,
        Izin: counts.Izin,
        Alpa: counts.Alpa,
        Total: total,
        Persen: persen
      };
    });

    return resSuccess_('Rekap absen siswa dimuat.', summary);
  } catch (err) {
    return resError_(err.message);
  }
}

function getRekapAbsenAsatidz(auth, mode, tanggal, bulan, tahun, kelas) {
  try {
    authorizeUser_(auth, ['Admin']);
    const targetKelas = kelas || 'Semua';
    const guruRows = readSheetObjects_(CONFIG.SHEETS.USERS).rows.filter(function (u) {
      return u.Role === 'Guru' && (targetKelas === 'Semua' || u.Kelas_Tugas === targetKelas);
    });
    const absRows = readSheetObjects_(CONFIG.SHEETS.ABSENSI_ASATIDZ).rows.filter(function (a) {
      if (targetKelas !== 'Semua' && a.Kelas_Tugas !== targetKelas) return false;
      if (mode === 'Harian') return a.Tanggal === tanggal;
      return (!bulan || bulan === 'Semua' || a.Bulan === bulan) && (!tahun || String(a.Tahun) === String(tahun));
    });

    const summary = guruRows.map(function (u) {
      const mine = absRows.filter(function (a) { return a.ID_User === u.ID_User; });
      const counts = { Hadir: 0, Sakit: 0, Izin: 0, Alpa: 0 };
      mine.forEach(function (a) { if (counts[a.Status] !== undefined) counts[a.Status]++; });
      const total = mine.length;
      const persen = total > 0 ? Math.round((counts.Hadir / total) * 100) : 0;
      return {
        ID_User: u.ID_User,
        Nama: u.Nama,
        Kelas_Tugas: u.Kelas_Tugas || '-',
        Hadir: counts.Hadir,
        Sakit: counts.Sakit,
        Izin: counts.Izin,
        Alpa: counts.Alpa,
        Total: total,
        Persen: persen
      };
    });

    return resSuccess_('Rekap absen asatidz dimuat.', summary);
  } catch (err) {
    return resError_(err.message);
  }
}

function getRekapSetoranKelas(auth, bulan, tahun, kelas) {
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    const targetKelas = user.role === 'Guru' ? user.kelasTugas : (kelas || 'Semua');
    if (user.role === 'Guru' && kelas && kelas !== 'Semua') {
      authorizeUser_(auth, ['Guru'], kelas);
    }

    const { rows } = readSheetObjects_(CONFIG.SHEETS.PEMBAYARAN_ASATIDZ);
    const filtered = rows.filter(function (r) {
      if (targetKelas !== 'Semua' && r.Kelas !== targetKelas) return false;
      if (bulan && bulan !== 'Semua' && r.Bulan !== bulan) return false;
      if (tahun && String(r.Tahun) !== String(tahun)) return false;
      return true;
    });

    const perKelasMap = {};
    const perKategoriMap = {};
    let grandTotal = 0;

    filtered.forEach(function (r) {
      const nom = parseInt(r.Nominal, 10) || 0;
      grandTotal += nom;

      const k = r.Kelas || 'Lainnya';
      if (!perKelasMap[k]) perKelasMap[k] = { kelas: k, total: 0, count: 0 };
      perKelasMap[k].total += nom;
      perKelasMap[k].count += 1;

      const kat = r.Kategori || 'Lainnya';
      if (!perKategoriMap[kat]) perKategoriMap[kat] = { kategori: kat, total: 0, count: 0 };
      perKategoriMap[kat].total += nom;
      perKategoriMap[kat].count += 1;
    });

    return resSuccess_('Rekap setoran kelas dimuat.', {
      grandTotal: grandTotal,
      totalTransaksi: filtered.length,
      perKelas: Object.keys(perKelasMap).sort().map(function (k) { return perKelasMap[k]; }),
      perKategori: Object.keys(perKategoriMap).sort().map(function (k) { return perKategoriMap[k]; })
    });
  } catch (err) {
    return resError_(err.message);
  }
}

// ============================================================================
// 12. MATA PELAJARAN & KITAB (ADMIN INPUT / ASATIDZ SESUAI KELASNYA)
// ============================================================================

function getMapelList(auth, filterKelas) {
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    const { rows } = readSheetObjects_(CONFIG.SHEETS.MAPEL);
    let result = rows;

    if (user.role === 'Guru') {
      const assigned = String(user.kelasTugas || '').split(',').map(function (c) { return c.trim(); });
      result = result.filter(function (m) { return assigned.indexOf(m.Kelas) !== -1; });
    } else if (filterKelas && filterKelas !== 'Semua') {
      result = result.filter(function (m) { return m.Kelas === filterKelas; });
    }

    return resSuccess_('Daftar mata pelajaran dimuat.', result);
  } catch (err) {
    return resError_(err.message);
  }
}

function saveMapel(auth, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    authorizeUser_(auth, ['Admin']);
    if (!payload || !payload.Nama_Mapel || !payload.Kitab || !payload.Kelas) {
      return resError_('Nama Mata Pelajaran, Kitab, dan Kelas wajib diisi.');
    }

    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.MAPEL);
    const isEdit = Boolean(payload.ID_Mapel);
    const existing = isEdit ? rows.find(function (m) { return m.ID_Mapel === payload.ID_Mapel; }) : null;
    if (isEdit && !existing) return resError_('Data mata pelajaran tidak ditemukan.');

    const rowData = [
      isEdit ? existing.ID_Mapel : generateNextId_('MPL', rows, 'ID_Mapel'),
      String(payload.Nama_Mapel).trim(),
      String(payload.Kitab).trim(),
      String(payload.Kelas).trim(),
      isEdit ? (existing.Created_At || nowStr_()) : nowStr_()
    ];

    if (isEdit) {
      sheet.getRange(existing._rowIndex, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Mata pelajaran berhasil diperbarui.');
    } else {
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, rowData.length).setValues([rowData]);
      return resSuccess_('Mata pelajaran baru berhasil ditambahkan.');
    }
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

function deleteMapel(auth, idMapel) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    authorizeUser_(auth, ['Admin']);
    const { sheet, rows } = readSheetObjects_(CONFIG.SHEETS.MAPEL);
    const target = rows.find(function (m) { return m.ID_Mapel === idMapel; });
    if (!target) return resError_('Data mata pelajaran tidak ditemukan.');

    sheet.deleteRow(target._rowIndex);
    return resSuccess_('Mata pelajaran berhasil dihapus.');
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 13. PENGATURAN LOGO MADRASAH (ADMIN ONLY)
// ============================================================================

function getAppLogo() {
  try {
    const props = PropertiesService.getScriptProperties();
    let logoUrl = props.getProperty(CONFIG.PROP_KEYS.APP_LOGO_URL) || '';
    const match = logoUrl.match(/[?&]id=([a-zA-Z0-9_-]+)/);
    if (logoUrl.indexOf('drive.google.com') !== -1 && match) {
      logoUrl = 'https://lh3.googleusercontent.com/d/' + match[1];
    }
    return resSuccess_('Logo dimuat.', {
      logoUrl: logoUrl
    });
  } catch (err) {
    return resError_(err.message);
  }
}

function saveAppLogo(auth, logoBase64, logoMime) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    authorizeUser_(auth, ['Admin']);
    const props = PropertiesService.getScriptProperties();
    if (!logoBase64) {
      props.deleteProperty(CONFIG.PROP_KEYS.APP_LOGO_URL);
      return resSuccess_('Logo dikembalikan ke default.', { logoUrl: '' });
    }
    const url = uploadBase64ToDrive_(
      logoBase64,
      'LOGO_MHM_PAKIJANGAN_' + Date.now(),
      logoMime || 'image/png',
      CONFIG.PROP_KEYS.FOLDER_ROOT
    );
    props.setProperty(CONFIG.PROP_KEYS.APP_LOGO_URL, url);
    return resSuccess_('Logo madrasah berhasil disimpan.', { logoUrl: url });
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 14. UBAH PASSWORD AKUN SENDIRI (ADMIN & ASATIDZ)
// ============================================================================

function changeOwnPassword(auth, oldPassword, newPassword) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const user = authorizeUser_(auth, ['Admin', 'Guru']);
    const oldPwd = String(oldPassword || '').trim();
    const newPwd = String(newPassword || '').trim();
    if (!oldPwd || !newPwd) {
      return resError_('Password lama dan password baru wajib diisi.');
    }
    if (newPwd.length < 4) {
      return resError_('Password baru minimal 4 karakter.');
    }

    const { sheet, headers, rows } = readSheetObjects_(CONFIG.SHEETS.USERS);
    const target = rows.find(function (u) { return u.ID_User === user.id; });
    if (!target) return resError_('Akun tidak ditemukan.');
    if (target.Password !== oldPwd) {
      return resError_('Password lama tidak sesuai.');
    }

    const pwdColIdx = headers.indexOf('Password') + 1;
    if (pwdColIdx <= 0) return resError_('Kolom Password tidak ditemukan di sheet Users.');
    sheet.getRange(target._rowIndex, pwdColIdx).setValue(newPwd);

    return resSuccess_('Password berhasil diubah.');
  } catch (err) {
    return resError_(err.message);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 9. TRIGGER OTOMATIS (TERPASANG VIA Setup.gs)
// ============================================================================

/**
 * Trigger onEdit: Mencatat waktu pembaruan terakhir saat data diedit manual di Sheet.
 */
function handleSheetOnEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    const row = e.range.getRow();
    if (row <= 1) return;

    // Jika sheet Rapot diedit manual di kolom selain Updated_At, perbarui timestamp
    if (sheet.getName() === CONFIG.SHEETS.RAPOT && e.range.getColumn() < 9) {
      sheet.getRange(row, 9).setValue(nowStr_());
    }
  } catch (err) {
    Logger.log('Error handleSheetOnEdit: ' + err.message);
  }
}

/**
 * Trigger Time-driven harian: Memastikan struktur folder Drive & kebersihan data tetap terjaga.
 */
function runDailyMaintenance() {
  try {
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty(CONFIG.PROP_KEYS.FOLDER_ROOT)) {
      setupDriveFolders_();
    }
    Logger.log('Pemeliharaan harian MHM PAKIJANGAN selesai pada ' + nowStr_());
  } catch (err) {
    Logger.log('Error runDailyMaintenance: ' + err.message);
  }
}
