// ============================================================================
// GOOGLE APPS SCRIPT - SISTEM REFLEKSI PEMBAGIAN RAPOR (SISWA & ORANG TUA)
// Versi: 2.9.0
// ============================================================================
// Spreadsheet ID : 1Jc6-MxqIb-lQ78cBa_rr352rATPZD-Mg48hoxMONxVY
// Script ID      : 1S2kESXKuhtrIjTWbgLF_dfRyxT2AIc-0-1G6ZXJF1N7brjkr20QVxCpA

var SPREADSHEET_ID = '1Jc6-MxqIb-lQ78cBa_rr352rATPZD-Mg48hoxMONxVY';
var SHEET_SISWA = 'Refleksi_Siswa';
var SHEET_ORTU = 'Refleksi_Orang_Tua';
var SHEET_MASTER_SISWA = 'Data_Siswa';
var SHEET_DATA_MAPEL = 'Data_Mapel';
var SHEET_NILAI_LEGER = 'Nilai_Leger';
var SHEET_PENGATURAN = 'Pengaturan';
var MAX_TTD_DATAURL_CHARS = 48000;

var HEADERS_SISWA = [
  'Timestamp',
  'NIS',
  'NISN',
  'Nama Siswa',
  'Kelas',
  '1. Perasaan Menjalani Semester Ini',
  '2. Hal Paling Dibanggakan Semester Ini',
  '3. Pelajaran Paling Disukai',
  '4. Hal yang Masih Ingin Ditingkatkan',
  '5. Target Semester Depan'
];

var HEADERS_ORTU = [
  'Timestamp',
  'NIS',
  'NISN',
  'Nama Anak',
  'Kelas',
  'Nama Orang Tua/Wali',
  '1. Perkembangan Belajar Anak',
  '2. Hal Paling Membanggakan dari Anak',
  '3. Hal yang Perlu Didampingi di Rumah',
  '4. Dukungan yang Akan Diberikan',
  '5. Harapan untuk Semester Depan',
  'TTD Digital Orang Tua'
];

var HEADERS_MASTER_SISWA = [
  'NIS',
  'NISN',
  'Nama Siswa',
  'Kelas',
  'Semester',
  'Tahun Pelajaran'
];

var HEADERS_DATA_MAPEL = [
  'No',
  'Kode Mapel',
  'Mata Pelajaran',
  'Kelas',
  'Semester',
  'Tahun Pelajaran'
];

var HEADERS_NILAI_LEGER_BASE = [
  'NIS',
  'NISN',
  'Nama Siswa',
  'Kelas',
  'Semester',
  'Tahun Pelajaran',
  'Rata-Rata',
  '3 Mapel Tertinggi',
  'Perlu Ditingkatkan'
];

/**
 * Menjalankan operasi tulis dengan ScriptLock untuk mencegah race condition
 * saat banyak siswa/orang tua mengirim refleksi atau admin menyinkronkan data bersamaan.
 */
function withScriptLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return {
      status: 'error',
      message: 'Server sedang sibuk memproses permintaan lain. Silakan coba beberapa detik lagi.'
    };
  }
  try {
    var result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Memberikan gaya standar header (biru tua, teks putih tebal, dan freeze baris pertama).
 */
function styleHeaderRow(sheet, headers) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#164B70')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
}

/**
 * Mengosongkan isi sheet dan menulis ulang header standar.
 */
function resetSheetWithHeaders(ss, sheetName, headers) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clear();
  }
  styleHeaderRow(sheet, headers);
  return sheet;
}

/**
 * Menyiapkan dan memastikan seluruh sheet beserta struktur kolom header tersedia.
 */
function setupSheets() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  // 0. Sheet Pengaturan (Kolom A: URL Web App, Kolom B: Password Wali Kelas)
  var sheetSetting = ss.getSheetByName(SHEET_PENGATURAN);
  if (!sheetSetting) {
    sheetSetting = ss.insertSheet(SHEET_PENGATURAN);
    styleHeaderRow(sheetSetting, ['URL Web App', 'Password Wali Kelas']);
    sheetSetting.getRange(2, 1, 1, 2).setValues([['', 'admin123']]);
  } else if (sheetSetting.getLastRow() === 0) {
    styleHeaderRow(sheetSetting, ['URL Web App', 'Password Wali Kelas']);
    sheetSetting.getRange(2, 1, 1, 2).setValues([['', 'admin123']]);
  }

  // 1. Sheet Refleksi Siswa
  var sheetSiswa = ss.getSheetByName(SHEET_SISWA);
  if (!sheetSiswa) {
    sheetSiswa = ss.insertSheet(SHEET_SISWA);
    styleHeaderRow(sheetSiswa, HEADERS_SISWA);
  } else if (sheetSiswa.getLastRow() === 0 || sheetSiswa.getLastColumn() < HEADERS_SISWA.length) {
    styleHeaderRow(sheetSiswa, HEADERS_SISWA);
  }

  // 2. Sheet Refleksi Orang Tua
  var sheetOrtu = ss.getSheetByName(SHEET_ORTU);
  if (!sheetOrtu) {
    sheetOrtu = ss.insertSheet(SHEET_ORTU);
    styleHeaderRow(sheetOrtu, HEADERS_ORTU);
  } else if (sheetOrtu.getLastRow() === 0 || sheetOrtu.getLastColumn() < HEADERS_ORTU.length) {
    styleHeaderRow(sheetOrtu, HEADERS_ORTU);
  }

  // 3. Sheet Master Daftar Siswa (NIS, NISN, Nama Siswa, Kelas, Semester, Tahun Pelajaran)
  var sheetMaster = ss.getSheetByName(SHEET_MASTER_SISWA);
  if (!sheetMaster) {
    sheetMaster = ss.insertSheet(SHEET_MASTER_SISWA);
    styleHeaderRow(sheetMaster, HEADERS_MASTER_SISWA);
  } else if (sheetMaster.getLastRow() === 0 || sheetMaster.getLastColumn() < HEADERS_MASTER_SISWA.length) {
    styleHeaderRow(sheetMaster, HEADERS_MASTER_SISWA);
  }

  // 4. Sheet Data Mata Pelajaran (No, Kode Mapel, Mata Pelajaran, Kelas, Semester, Tahun Pelajaran)
  var sheetMapel = ss.getSheetByName(SHEET_DATA_MAPEL);
  if (!sheetMapel) {
    sheetMapel = ss.insertSheet(SHEET_DATA_MAPEL);
    styleHeaderRow(sheetMapel, HEADERS_DATA_MAPEL);
  } else if (sheetMapel.getLastRow() === 0 || sheetMapel.getLastColumn() < HEADERS_DATA_MAPEL.length) {
    styleHeaderRow(sheetMapel, HEADERS_DATA_MAPEL);
  }

  // 5. Sheet Rekap Nilai Leger Lengkap
  var sheetNilai = ss.getSheetByName(SHEET_NILAI_LEGER);
  if (!sheetNilai) {
    sheetNilai = ss.insertSheet(SHEET_NILAI_LEGER);
    styleHeaderRow(sheetNilai, HEADERS_NILAI_LEGER_BASE);
  } else if (sheetNilai.getLastRow() === 0 || sheetNilai.getLastColumn() < HEADERS_NILAI_LEGER_BASE.length) {
    styleHeaderRow(sheetNilai, HEADERS_NILAI_LEGER_BASE);
  }

  return ss;
}

function getSettingsFromSheet(ss) {
  var sheetSetting = ss.getSheetByName(SHEET_PENGATURAN);
  var webAppUrl = '';
  var passwords = [];
  if (sheetSetting && sheetSetting.getLastRow() > 0) {
    var vals = sheetSetting.getDataRange().getValues();
    for (var r = 1; r < vals.length; r++) {
      var rawUrl = vals[r][0];
      var rawPass = vals[r][1];
      if (!webAppUrl && rawUrl !== null && rawUrl !== undefined && String(rawUrl).trim() !== '') {
        webAppUrl = String(rawUrl).trim();
      }
      if (rawPass !== null && rawPass !== undefined && String(rawPass).trim() !== '') {
        passwords.push(String(rawPass).trim());
      }
    }
  }
  return {
    webAppUrl: webAppUrl,
    password: passwords.length > 0 ? passwords[0] : '',
    passwords: passwords
  };
}

function isPasswordValid(settings, inputPass) {
  var cleanPass = (inputPass !== null && inputPass !== undefined) ? String(inputPass).trim() : '';
  if (!cleanPass || !settings || !settings.passwords || settings.passwords.length === 0) {
    return false;
  }
  return settings.passwords.indexOf(cleanPass) !== -1;
}

function parseNumericScore_(rawVal) {
  if (rawVal === '' || rawVal === null || rawVal === undefined) return NaN;
  if (typeof rawVal === 'number') return rawVal;
  return parseFloat(String(rawVal).replace(',', '.').trim());
}

// ============================================================================
// ENTRY POINT WEB APP (GET & POST)
// ============================================================================
function createHtmlTemplateSafe_() {
  try {
    return HtmlService.createTemplateFromFile('Index');
  } catch (e) {
    return HtmlService.createTemplateFromFile('index');
  }
}

function doGet(e) {
  try {
    if (e && e.parameter && (e.parameter.action === 'getStudents' || e.parameter.action === 'getPublicData')) {
      return createJsonResponse(getPublicDataForClient());
    }
    return createHtmlTemplateSafe_()
      .evaluate()
      .setTitle('Portal Refleksi Pembagian Rapor & Generator DOCX / PDF')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return HtmlService.createHtmlOutput('<h3>Terjadi kesalahan memuat aplikasi:</h3><p>' + err.message + '</p>');
  }
}

function doPost(e) {
  try {
    var rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var payload = JSON.parse(rawBody);
    var action = payload.action || '';

    if (action === 'verifyPassword') {
      return createJsonResponse(verifyPasswordFromClient(payload.password));
    }
    if (action === 'getAdminData') {
      return createJsonResponse(getAdminDataFromClient(payload.password));
    }
    if (action === 'submitReflection') {
      return createJsonResponse(processSubmitReflection(payload));
    }
    if (action === 'syncStudents') {
      return createJsonResponse(processSyncStudents(payload));
    }
    if (action === 'clearAllDatabase') {
      return createJsonResponse(processClearAllDatabase(payload.password));
    }

    return createJsonResponse({
      status: 'error',
      message: 'Aksi tidak dikenali.'
    });
  } catch (err) {
    return createJsonResponse({
      status: 'error',
      message: 'Gagal memproses permintaan: ' + err.message
    });
  }
}

// ============================================================================
// FUNGSI PANGGILAN KLIEN (google.script.run & API)
// ============================================================================

/**
 * Mengembalikan data aman untuk halaman publik:
 * hanya daftar siswa & status apakah sudah mengisi (tanpa nilai, esai, atau TTD).
 */
function getPublicDataForClient() {
  try {
    var ss = setupSheets();
    var settings = getSettingsFromSheet(ss);
    var students = extractStudentListFromSpreadsheet(ss);
    var filledStatus = extractFilledStatusMap_(ss);

    return {
      status: 'success',
      webAppUrl: settings.webAppUrl || '',
      students: students,
      filledStatus: filledStatus
    };
  } catch (err) {
    return {
      status: 'error',
      message: 'Gagal memuat data awal dari database: ' + err.message,
      students: [],
      filledStatus: { siswa: {}, ortu: {} }
    };
  }
}

/**
 * Alias kompatibilitas ke getPublicDataForClient agar data nilai/refleksi
 * tidak pernah bocor ke pengunjung publik tanpa autentikasi Wali Kelas.
 */
function getInitialDataForClient() {
  return getPublicDataForClient();
}

function buildAdminPayload_(ss, settings) {
  var students = extractStudentListFromSpreadsheet(ss);
  var adminData = extractFullDatabaseForAdmin(ss);
  var reflections = extractReflectionsMap(ss);

  return {
    webAppUrl: settings.webAppUrl || '',
    students: students,
    subjects: adminData.subjects,
    fullStudents: adminData.fullStudents,
    reflections: reflections
  };
}

function verifyPasswordFromClient(inputPass) {
  try {
    var ss = setupSheets();
    var settings = getSettingsFromSheet(ss);
    if (isPasswordValid(settings, inputPass)) {
      return {
        status: 'success',
        valid: true,
        message: 'Autentikasi berhasil!',
        adminData: buildAdminPayload_(ss, settings)
      };
    }
    return {
      status: 'error',
      valid: false,
      message: 'Password salah! Gunakan password yang terdaftar.'
    };
  } catch (err) {
    return {
      status: 'error',
      valid: false,
      message: 'Gagal memverifikasi password: ' + err.message
    };
  }
}

function getAdminDataFromClient(password) {
  try {
    var ss = setupSheets();
    var settings = getSettingsFromSheet(ss);
    if (!isPasswordValid(settings, password)) {
      return {
        status: 'error',
        message: 'Autentikasi ditolak. Password Wali Kelas tidak valid.'
      };
    }
    var data = buildAdminPayload_(ss, settings);
    data.status = 'success';
    return data;
  } catch (err) {
    return {
      status: 'error',
      message: 'Gagal memuat data admin dari database: ' + err.message
    };
  }
}

function submitReflectionFromClient(payload) {
  try {
    return processSubmitReflection(payload);
  } catch (err) {
    return {
      status: 'error',
      message: 'Gagal menyimpan refleksi: ' + err.message
    };
  }
}

function syncStudentsFromClient(payload) {
  try {
    return processSyncStudents(payload);
  } catch (err) {
    return {
      status: 'error',
      message: 'Gagal menyimpan data leger ke database: ' + err.message
    };
  }
}

function clearAllDatabaseFromClient(password) {
  try {
    return processClearAllDatabase(password);
  } catch (err) {
    return {
      status: 'error',
      message: 'Gagal menghapus data database: ' + err.message
    };
  }
}

// ============================================================================
// PROSES HAPUS SELURUH DATA OPERASIONAL (PENGATURAN TETAP AMAN)
// ============================================================================
function processClearAllDatabase(password) {
  return withScriptLock_(function() {
    var ss = setupSheets();
    var settings = getSettingsFromSheet(ss);
    if (!isPasswordValid(settings, password)) {
      return {
        status: 'error',
        message: 'Autentikasi ditolak. Password Wali Kelas tidak valid.'
      };
    }

    resetSheetWithHeaders(ss, SHEET_MASTER_SISWA, HEADERS_MASTER_SISWA);
    resetSheetWithHeaders(ss, SHEET_DATA_MAPEL, HEADERS_DATA_MAPEL);
    resetSheetWithHeaders(ss, SHEET_NILAI_LEGER, HEADERS_NILAI_LEGER_BASE);
    resetSheetWithHeaders(ss, SHEET_SISWA, HEADERS_SISWA);
    resetSheetWithHeaders(ss, SHEET_ORTU, HEADERS_ORTU);

    return {
      status: 'success',
      message: 'Seluruh data operasional berhasil dihapus. Pengaturan akses tetap aman dan database siap digunakan ulang.'
    };
  });
}

// ============================================================================
// PROSES SIMPAN / UPSERT MULTI-KELAS DATA SISWA, MAPEL & NILAI LEGER
// ============================================================================
function processSyncStudents(payload) {
  return withScriptLock_(function() {
    var ss = setupSheets();
    var settings = getSettingsFromSheet(ss);
    if (!isPasswordValid(settings, payload && payload.password)) {
      return {
        status: 'error',
        message: 'Autentikasi ditolak. Hanya Wali Kelas terautentikasi yang dapat menyimpan data leger.'
      };
    }

    var students = (payload && Array.isArray(payload.students)) ? payload.students : [];
    var subjects = (payload && Array.isArray(payload.subjects)) ? payload.subjects : [];

    if (students.length === 0) {
      return {
        status: 'error',
        message: 'Tidak ada data siswa yang dikirim untuk disimpan.'
      };
    }

    var batchKeys = {};
    var uploadedClasses = {};
    for (var i = 0; i < students.length; i++) {
      var stIn = students[i];
      var kIn = String(stIn.kelas || '').trim();
      var sIn = String(stIn.semester || '').trim();
      var tIn = String(stIn.tahunPelajaran || '').trim();
      var bKey = (kIn + '|' + sIn + '|' + tIn).toLowerCase();
      batchKeys[bKey] = true;
      if (kIn) uploadedClasses[kIn.toLowerCase()] = true;
    }

    var isInUploadedBatch = function(kelas, sem, tahun) {
      var k = String(kelas || '').trim().toLowerCase();
      var s = String(sem || '').trim().toLowerCase();
      var t = String(tahun || '').trim().toLowerCase();
      if (batchKeys[k + '|' + s + '|' + t]) return true;
      if (!s && !t && uploadedClasses[k]) return true;
      return false;
    };

    // 1. Upsert Sheet Master Siswa (Data_Siswa)
    var sheetMaster = ss.getSheetByName(SHEET_MASTER_SISWA);
    var retainedMasterRows = [];
    if (sheetMaster && sheetMaster.getLastRow() > 1) {
      var existingMaster = sheetMaster.getDataRange().getValues();
      var mHead = existingMaster[0];
      var mSemIdx = mHead.indexOf('Semester');
      var mThnIdx = mHead.indexOf('Tahun Pelajaran');
      for (var r = 1; r < existingMaster.length; r++) {
        var row = existingMaster[r];
        var nm = String(row[2] || '').trim();
        if (!nm) continue;
        var oldK = String(row[3] || '').trim();
        var oldS = mSemIdx !== -1 ? String(row[mSemIdx] || '').trim() : '';
        var oldT = mThnIdx !== -1 ? String(row[mThnIdx] || '').trim() : '';
        if (!isInUploadedBatch(oldK, oldS, oldT)) {
          retainedMasterRows.push([
            String(row[0] || '').trim(),
            String(row[1] || '').trim(),
            nm,
            oldK,
            oldS,
            oldT
          ]);
        }
      }
    }

    var newMasterRows = [];
    for (var ns = 0; ns < students.length; ns++) {
      var stObj = students[ns];
      newMasterRows.push([
        String(stObj.nis || '').trim(),
        String(stObj.nisn || '').trim(),
        String(stObj.name || '').trim(),
        String(stObj.kelas || '').trim(),
        String(stObj.semester || '').trim(),
        String(stObj.tahunPelajaran || '').trim()
      ]);
    }
    var finalMasterRows = retainedMasterRows.concat(newMasterRows);
    sheetMaster = resetSheetWithHeaders(ss, SHEET_MASTER_SISWA, HEADERS_MASTER_SISWA);
    if (finalMasterRows.length > 0) {
      sheetMaster.getRange(2, 1, finalMasterRows.length, 2).setNumberFormat('@');
      sheetMaster.getRange(2, 1, finalMasterRows.length, HEADERS_MASTER_SISWA.length).setValues(finalMasterRows);
    }

    // 2. Upsert Sheet Mata Pelajaran (Data_Mapel)
    var sheetMapel = ss.getSheetByName(SHEET_DATA_MAPEL);
    var retainedMapelRows = [];
    if (sheetMapel && sheetMapel.getLastRow() > 1) {
      var existingMapel = sheetMapel.getDataRange().getValues();
      var mpHead = existingMapel[0];
      var mpSemIdx = mpHead.indexOf('Semester');
      var mpThnIdx = mpHead.indexOf('Tahun Pelajaran');
      for (var mr = 1; mr < existingMapel.length; mr++) {
        var mRow = existingMapel[mr];
        var mName = String(mRow[2] || '').trim();
        if (!mName) continue;
        var oldMK = String(mRow[3] || '').trim();
        var oldMS = mpSemIdx !== -1 ? String(mRow[mpSemIdx] || '').trim() : '';
        var oldMT = mpThnIdx !== -1 ? String(mRow[mpThnIdx] || '').trim() : '';
        if (!isInUploadedBatch(oldMK, oldMS, oldMT)) {
          retainedMapelRows.push([
            0,
            String(mRow[1] || '').trim(),
            mName,
            oldMK,
            oldMS,
            oldMT
          ]);
        }
      }
    }

    var newMapelRows = [];
    for (var nmIdx = 0; nmIdx < subjects.length; nmIdx++) {
      var subj = subjects[nmIdx];
      newMapelRows.push([
        0,
        String(subj.code || '').trim(),
        String(subj.name || '').trim(),
        String(subj.kelas || '').trim(),
        String(subj.semester || '').trim(),
        String(subj.tahunPelajaran || '').trim()
      ]);
    }
    var finalMapelRows = retainedMapelRows.concat(newMapelRows);
    for (var seq = 0; seq < finalMapelRows.length; seq++) {
      finalMapelRows[seq][0] = seq + 1;
    }
    sheetMapel = resetSheetWithHeaders(ss, SHEET_DATA_MAPEL, HEADERS_DATA_MAPEL);
    if (finalMapelRows.length > 0) {
      sheetMapel.getRange(2, 1, finalMapelRows.length, HEADERS_DATA_MAPEL.length).setValues(finalMapelRows);
    }

    // 3. Upsert Sheet Rekap Nilai Leger (Nilai_Leger)
    var sheetNilai = ss.getSheetByName(SHEET_NILAI_LEGER);
    var allSubjectCols = [];
    var subjectColMap = {}; // lowercase -> canonical display name
    var addSubjectCol = function(name) {
      var clean = String(name || '').trim();
      if (!clean) return '';
      var lower = clean.toLowerCase();
      if (!subjectColMap[lower]) {
        subjectColMap[lower] = clean;
        allSubjectCols.push(clean);
      }
      return subjectColMap[lower];
    };

    var retainedNilaiObjs = [];
    if (sheetNilai && sheetNilai.getLastRow() > 1) {
      var existingNilai = sheetNilai.getDataRange().getValues();
      var nHead = existingNilai[0];
      var nSemIdx = nHead.indexOf('Semester');
      var nThnIdx = nHead.indexOf('Tahun Pelajaran');
      var nAvgIdx = nHead.indexOf('Rata-Rata');
      var nTopIdx = nHead.indexOf('3 Mapel Tertinggi');
      var nPerluIdx = nHead.indexOf('Perlu Ditingkatkan');
      var nSubjStart = nPerluIdx !== -1 ? (nPerluIdx + 1) : HEADERS_NILAI_LEGER_BASE.length;

      var oldSubjCols = [];
      for (var sc = nSubjStart; sc < nHead.length; sc++) {
        var hName = String(nHead[sc] || '').trim();
        if (hName) oldSubjCols.push({ colIdx: sc, name: hName });
      }

      for (var nr = 1; nr < existingNilai.length; nr++) {
        var nRow = existingNilai[nr];
        var nNama = String(nRow[2] || '').trim();
        if (!nNama) continue;
        var oldNK = String(nRow[3] || '').trim();
        var oldNS = nSemIdx !== -1 ? String(nRow[nSemIdx] || '').trim() : '';
        var oldNT = nThnIdx !== -1 ? String(nRow[nThnIdx] || '').trim() : '';
        if (isInUploadedBatch(oldNK, oldNS, oldNT)) continue;

        var oldGradeMap = {};
        for (var oc = 0; oc < oldSubjCols.length; oc++) {
          var val = nRow[oldSubjCols[oc].colIdx];
          if (val !== '' && val !== null && val !== undefined) {
            var canonCol = addSubjectCol(oldSubjCols[oc].name);
            oldGradeMap[canonCol] = val;
          }
        }
        retainedNilaiObjs.push({
          nis: String(nRow[0] || '').trim(),
          nisn: String(nRow[1] || '').trim(),
          name: nNama,
          kelas: oldNK,
          semester: oldNS,
          tahunPelajaran: oldNT,
          average: nAvgIdx !== -1 ? nRow[nAvgIdx] : '',
          top3Text: nTopIdx !== -1 ? String(nRow[nTopIdx] || '') : '',
          needImpText: nPerluIdx !== -1 ? String(nRow[nPerluIdx] || '') : '',
          gradeMap: oldGradeMap
        });
      }
    }

    for (var sb = 0; sb < subjects.length; sb++) {
      addSubjectCol(subjects[sb].name);
    }
    for (var si = 0; si < students.length; si++) {
      var gm = students[si].gradeMap || {};
      var normalizedGm = {};
      for (var gKey in gm) {
        if (Object.prototype.hasOwnProperty.call(gm, gKey)) {
          var canon = addSubjectCol(gKey);
          if (canon) normalizedGm[canon] = gm[gKey];
        }
      }
      students[si].gradeMap = normalizedGm;
    }

    var combinedNilaiObjs = retainedNilaiObjs.concat(students);
    var finalNilaiHeaders = HEADERS_NILAI_LEGER_BASE.concat(allSubjectCols);
    var finalNilaiRows = [];
    for (var cn = 0; cn < combinedNilaiObjs.length; cn++) {
      var stItem = combinedNilaiObjs[cn];
      var avgNum = parseNumericScore_(stItem.average);
      var avgFormatted = !isNaN(avgNum) ? avgNum.toFixed(2) : '';
      var rowOut = [
        String(stItem.nis || '').trim(),
        String(stItem.nisn || '').trim(),
        String(stItem.name || '').trim(),
        String(stItem.kelas || '').trim(),
        String(stItem.semester || '').trim(),
        String(stItem.tahunPelajaran || '').trim(),
        avgFormatted,
        String(stItem.top3Text || ''),
        String(stItem.needImpText || '')
      ];
      var gMap = stItem.gradeMap || {};
      for (var colI = 0; colI < allSubjectCols.length; colI++) {
        var sKey = allSubjectCols[colI];
        rowOut.push(gMap[sKey] !== undefined && gMap[sKey] !== null ? gMap[sKey] : '');
      }
      finalNilaiRows.push(rowOut);
    }

    sheetNilai = resetSheetWithHeaders(ss, SHEET_NILAI_LEGER, finalNilaiHeaders);
    if (finalNilaiRows.length > 0) {
      sheetNilai.getRange(2, 1, finalNilaiRows.length, 2).setNumberFormat('@');
      sheetNilai.getRange(2, 1, finalNilaiRows.length, finalNilaiHeaders.length).setValues(finalNilaiRows);
    }

    return {
      status: 'success',
      message: 'Berhasil menyimpan ' + students.length + ' siswa, ' + subjects.length + ' mata pelajaran, dan rekap nilai ke Database!'
    };
  });
}

function buildStudentRecordFromRow_(row, subjHeaders, semVal, tahunVal) {
  var nisVal = String(row[0] || '').trim();
  var nisnVal = String(row[1] || '').trim();
  var nm = String(row[2] || '').trim();
  var klsVal = String(row[3] || '').trim();

  var grades = [];
  var gradeMap = {};
  for (var s = 0; s < subjHeaders.length; s++) {
    var rawScore = row[subjHeaders[s].colIdx];
    var numScore = parseNumericScore_(rawScore);
    if (!isNaN(numScore)) {
      grades.push({ subject: subjHeaders[s].name, score: numScore });
      gradeMap[subjHeaders[s].name] = numScore;
    }
  }

  if (grades.length === 0) return null;

  var sum = 0;
  for (var g = 0; g < grades.length; g++) sum += grades[g].score;
  var avg = sum / grades.length;

  var sortedDesc = grades.slice().sort(function(a, b) { return b.score - a.score; });
  var top3 = sortedDesc.slice(0, 3);
  var sortedAsc = grades.slice().sort(function(a, b) { return a.score - b.score; });
  var needImp = sortedAsc.slice(0, 3);

  var top3TextArr = [];
  for (var tIdx = 0; tIdx < top3.length; tIdx++) {
    top3TextArr.push(top3[tIdx].subject + ' (' + top3[tIdx].score + ')');
  }
  var needImpTextArr = [];
  for (var nIdx = 0; nIdx < needImp.length; nIdx++) {
    needImpTextArr.push(needImp[nIdx].subject + ' (' + needImp[nIdx].score + ')');
  }

  return {
    nis: nisVal,
    nisn: nisnVal,
    name: nm,
    kelas: klsVal,
    semester: semVal,
    tahunPelajaran: tahunVal,
    grades: grades,
    gradeMap: gradeMap,
    average: avg,
    subjectCount: grades.length,
    top3: top3,
    needImprovement: needImp,
    top3Text: top3TextArr.join(', '),
    needImpText: needImpTextArr.join(', ')
  };
}

function getMasterMetaMaps_(ss) {
  var masterMetaByNisKelas = {};
  var masterMetaByNis = {};
  var masterMetaByName = {};
  var sheetMaster = ss.getSheetByName(SHEET_MASTER_SISWA);
  if (sheetMaster && sheetMaster.getLastRow() > 1) {
    var mVals = sheetMaster.getDataRange().getValues();
    var mHeaders = mVals[0];
    var mSemIdx = mHeaders.indexOf('Semester');
    var mThnIdx = mHeaders.indexOf('Tahun Pelajaran');
    for (var mi = 1; mi < mVals.length; mi++) {
      var mNis = String(mVals[mi][0] || '').trim();
      var mName = String(mVals[mi][2] || '').trim();
      var mKls = String(mVals[mi][3] || '').trim();
      var mMeta = {
        semester: mSemIdx !== -1 ? String(mVals[mi][mSemIdx] || '').trim() : '',
        tahunPelajaran: mThnIdx !== -1 ? String(mVals[mi][mThnIdx] || '').trim() : ''
      };
      if (mNis && mKls) masterMetaByNisKelas[mNis + '|' + mKls.toLowerCase()] = mMeta;
      if (mNis) masterMetaByNis[mNis] = mMeta;
      if (mName) masterMetaByName[mName.toLowerCase()] = mMeta;
    }
  }
  return {
    byNisKelas: masterMetaByNisKelas,
    byNis: masterMetaByNis,
    byName: masterMetaByName
  };
}

/**
 * Mengambil profil nilai satu siswa saja (digunakan saat Orang Tua selesai mengirim
 * refleksi agar PDF Profil Capaian Belajar Anak langsung terunduh tanpa mengekspos nilai siswa lain).
 */
function extractSingleStudentProfile_(ss, nisVal, namaVal, kelasVal) {
  var sheetNilai = ss.getSheetByName(SHEET_NILAI_LEGER);
  if (!sheetNilai || sheetNilai.getLastRow() <= 1) return null;

  var nilaiVals = sheetNilai.getDataRange().getValues();
  var headers = nilaiVals[0];
  var semColIdx = headers.indexOf('Semester');
  var tahunColIdx = headers.indexOf('Tahun Pelajaran');
  var perluIdx = headers.indexOf('Perlu Ditingkatkan');
  var subjStartCol = perluIdx !== -1 ? (perluIdx + 1) : HEADERS_NILAI_LEGER_BASE.length;

  var subjHeaders = [];
  for (var c = subjStartCol; c < headers.length; c++) {
    var hTitle = String(headers[c] || '').trim();
    if (hTitle !== '') subjHeaders.push({ colIdx: c, name: hTitle });
  }

  var metaMaps = getMasterMetaMaps_(ss);
  var cleanNis = String(nisVal || '').trim();
  var cleanName = String(namaVal || '').trim().toLowerCase();
  var cleanKelas = String(kelasVal || '').trim().toLowerCase();

  for (var r = 1; r < nilaiVals.length; r++) {
    var row = nilaiVals[r];
    var rNis = String(row[0] || '').trim();
    var rName = String(row[2] || '').trim();
    var rKls = String(row[3] || '').trim();
    if (!rName) continue;

    var kelasMatches = !cleanKelas || !rKls || rKls.toLowerCase() === cleanKelas;
    var isMatch = false;
    if (cleanNis && rNis) {
      isMatch = (cleanNis === rNis) && kelasMatches;
    } else if (cleanName) {
      isMatch = (rName.toLowerCase() === cleanName) && kelasMatches;
    }
    if (!isMatch) continue;

    var fallbackMeta =
      (rNis && rKls && metaMaps.byNisKelas[rNis + '|' + rKls.toLowerCase()]) ||
      (rNis && metaMaps.byNis[rNis]) ||
      metaMaps.byName[rName.toLowerCase()] ||
      {};
    var semVal = (semColIdx !== -1 ? String(row[semColIdx] || '').trim() : '') || fallbackMeta.semester || '';
    var tahunVal = (tahunColIdx !== -1 ? String(row[tahunColIdx] || '').trim() : '') || fallbackMeta.tahunPelajaran || '';

    var rec = buildStudentRecordFromRow_(row, subjHeaders, semVal, tahunVal);
    if (rec) return rec;
  }
  return null;
}

function extractFullDatabaseForAdmin(ss) {
  var metaMaps = getMasterMetaMaps_(ss);

  // Ambil daftar mata pelajaran
  var sheetMapel = ss.getSheetByName(SHEET_DATA_MAPEL);
  var mapelVals = (sheetMapel && sheetMapel.getLastRow() > 1) ? sheetMapel.getDataRange().getValues() : [];
  var subjectsList = [];
  if (mapelVals.length > 1) {
    var mpHeaders = mapelVals[0];
    var mpSemIdx = mpHeaders.indexOf('Semester');
    var mpThnIdx = mpHeaders.indexOf('Tahun Pelajaran');
    for (var m = 1; m < mapelVals.length; m++) {
      var kode = String(mapelVals[m][1] || '').trim();
      var namaMapel = String(mapelVals[m][2] || '').trim();
      if (namaMapel !== '') {
        subjectsList.push({
          code: kode,
          name: namaMapel,
          kelas: String(mapelVals[m][3] || '').trim(),
          semester: mpSemIdx !== -1 ? String(mapelVals[m][mpSemIdx] || '').trim() : '',
          tahunPelajaran: mpThnIdx !== -1 ? String(mapelVals[m][mpThnIdx] || '').trim() : ''
        });
      }
    }
  }

  // Ambil rekap nilai leger lengkap
  var sheetNilai = ss.getSheetByName(SHEET_NILAI_LEGER);
  var nilaiVals = (sheetNilai && sheetNilai.getLastRow() > 1) ? sheetNilai.getDataRange().getValues() : [];
  var fullStudents = [];

  if (nilaiVals.length > 1) {
    var headers = nilaiVals[0];
    var semColIdx = headers.indexOf('Semester');
    var tahunColIdx = headers.indexOf('Tahun Pelajaran');
    var perluIdx = headers.indexOf('Perlu Ditingkatkan');
    var subjStartCol = perluIdx !== -1 ? (perluIdx + 1) : HEADERS_NILAI_LEGER_BASE.length;

    var subjHeaders = [];
    for (var c = subjStartCol; c < headers.length; c++) {
      var hTitle = String(headers[c] || '').trim();
      if (hTitle !== '') {
        subjHeaders.push({ colIdx: c, name: hTitle });
      }
    }

    if (subjectsList.length === 0 && subjHeaders.length > 0) {
      for (var sh = 0; sh < subjHeaders.length; sh++) {
        subjectsList.push({
          code: 'MP-' + (sh + 1),
          name: subjHeaders[sh].name,
          kelas: '',
          semester: '',
          tahunPelajaran: ''
        });
      }
    }

    for (var r = 1; r < nilaiVals.length; r++) {
      var row = nilaiVals[r];
      var nm = String(row[2] || '').trim();
      if (nm === '') continue;

      var nisVal = String(row[0] || '').trim();
      var klsVal = String(row[3] || '').trim();
      var fallbackMeta =
        (nisVal && klsVal && metaMaps.byNisKelas[nisVal + '|' + klsVal.toLowerCase()]) ||
        (nisVal && metaMaps.byNis[nisVal]) ||
        metaMaps.byName[nm.toLowerCase()] ||
        {};
      var semVal = (semColIdx !== -1 ? String(row[semColIdx] || '').trim() : '') || fallbackMeta.semester || '';
      var tahunVal = (tahunColIdx !== -1 ? String(row[tahunColIdx] || '').trim() : '') || fallbackMeta.tahunPelajaran || '';

      var rec = buildStudentRecordFromRow_(row, subjHeaders, semVal, tahunVal);
      if (rec) fullStudents.push(rec);
    }
  }

  return {
    subjects: subjectsList,
    fullStudents: fullStudents
  };
}

function registerReflectionKeys_(targetMap, nis, nama, kelas, val) {
  var cleanNis = String(nis || '').trim();
  var cleanNama = String(nama || '').trim().toLowerCase();
  var cleanKelas = String(kelas || '').trim().toLowerCase();

  if (cleanNis && cleanKelas) targetMap['nk:' + cleanNis + '|' + cleanKelas] = val;
  if (cleanNama && cleanKelas) targetMap['mk:' + cleanNama + '|' + cleanKelas] = val;
  if (cleanNis) targetMap['nis:' + cleanNis] = val;
  if (cleanNama) targetMap['name:' + cleanNama] = val;
}

/**
 * Mengembalikan status boolean pengisian (tanpa isi esai/TTD) untuk halaman publik.
 */
function extractFilledStatusMap_(ss) {
  var siswaMap = {};
  var ortuMap = {};

  var sSiswa = ss.getSheetByName(SHEET_SISWA);
  if (sSiswa && sSiswa.getLastRow() > 1) {
    var dSiswa = sSiswa.getDataRange().getValues();
    for (var i = 1; i < dSiswa.length; i++) {
      var r = dSiswa[i];
      var nis = String(r[1] || '').trim();
      var nama = String(r[3] || '').trim();
      var kelas = String(r[4] || '').trim();
      if (!nama && !nis) continue;
      registerReflectionKeys_(siswaMap, nis, nama, kelas, true);
    }
  }

  var sOrtu = ss.getSheetByName(SHEET_ORTU);
  if (sOrtu && sOrtu.getLastRow() > 1) {
    var dOrtu = sOrtu.getDataRange().getValues();
    for (var j = 1; j < dOrtu.length; j++) {
      var ro = dOrtu[j];
      var nisO = String(ro[1] || '').trim();
      var namaO = String(ro[3] || '').trim();
      var kelasO = String(ro[4] || '').trim();
      if (!namaO && !nisO) continue;
      registerReflectionKeys_(ortuMap, nisO, namaO, kelasO, true);
    }
  }

  return {
    siswa: siswaMap,
    ortu: ortuMap
  };
}

/**
 * Mengambil peta isian refleksi lengkap (termasuk TTD digital) khusus Panel Wali Kelas.
 */
function extractReflectionsMap(ss) {
  var siswaMap = {};
  var ortuMap = {};

  var formatTs = function(val) {
    if (!val) return '';
    if (val instanceof Date) {
      return Utilities.formatDate(val, 'Asia/Jakarta', 'dd/MM/yyyy HH:mm');
    }
    return String(val);
  };

  var sSiswa = ss.getSheetByName(SHEET_SISWA);
  if (sSiswa && sSiswa.getLastRow() > 1) {
    var dSiswa = sSiswa.getDataRange().getValues();
    for (var i = 1; i < dSiswa.length; i++) {
      var r = dSiswa[i];
      var nis = String(r[1] || '').trim();
      var nama = String(r[3] || '').trim();
      var kelas = String(r[4] || '').trim();
      if (!nama && !nis) continue;
      var obj = {
        timestamp: formatTs(r[0]),
        nis: nis,
        nisn: String(r[2] || '').trim(),
        namaSiswa: nama,
        kelas: kelas,
        q1: String(r[5] || '').trim(),
        q2: String(r[6] || '').trim(),
        q3: String(r[7] || '').trim(),
        q4: String(r[8] || '').trim(),
        q5: String(r[9] || '').trim()
      };
      registerReflectionKeys_(siswaMap, nis, nama, kelas, obj);
    }
  }

  var sOrtu = ss.getSheetByName(SHEET_ORTU);
  if (sOrtu && sOrtu.getLastRow() > 1) {
    var dOrtu = sOrtu.getDataRange().getValues();
    for (var j = 1; j < dOrtu.length; j++) {
      var ro = dOrtu[j];
      var nisO = String(ro[1] || '').trim();
      var namaO = String(ro[3] || '').trim();
      var kelasO = String(ro[4] || '').trim();
      if (!namaO && !nisO) continue;
      var objO = {
        timestamp: formatTs(ro[0]),
        nis: nisO,
        nisn: String(ro[2] || '').trim(),
        namaAnak: namaO,
        kelas: kelasO,
        namaOrtu: String(ro[5] || '').trim(),
        q1: String(ro[6] || '').trim(),
        q2: String(ro[7] || '').trim(),
        q3: String(ro[8] || '').trim(),
        q4: String(ro[9] || '').trim(),
        q5: String(ro[10] || '').trim(),
        ttdDataUrl: String(ro[11] || '').trim()
      };
      registerReflectionKeys_(ortuMap, nisO, namaO, kelasO, objO);
    }
  }

  return {
    siswa: siswaMap,
    ortu: ortuMap
  };
}

// ============================================================================
// PROSES SIMPAN REFLEKSI SISWA & ORANG TUA (+ TTD DIGITAL & ANTI-DUPLIKAT)
// ============================================================================
function hasReflectionSubmitted(sheet, nis, nama, kelas) {
  if (!sheet || sheet.getLastRow() <= 1) return false;
  var vals = sheet.getDataRange().getValues();
  var cleanNis = String(nis || '').trim();
  var cleanNama = String(nama || '').trim().toLowerCase();
  var cleanKelas = String(kelas || '').trim().toLowerCase();

  for (var i = 1; i < vals.length; i++) {
    var rowNis = String(vals[i][1] || '').trim();
    var rowNama = String(vals[i][3] || '').trim().toLowerCase();
    var rowKelas = String(vals[i][4] || '').trim().toLowerCase();
    var sameClass = (!cleanKelas || !rowKelas || rowKelas === cleanKelas);
    if (!sameClass) continue;

    // Jika keduanya memiliki NIS, cek strictly berdasarkan NIS agar siswa bernama sama tidak saling memblokir
    if (cleanNis && rowNis) {
      if (rowNis === cleanNis) return true;
      continue;
    }

    if (cleanNama && rowNama && rowNama === cleanNama) {
      return true;
    }
  }
  return false;
}

function processSubmitReflection(payload) {
  if (!payload || !payload.role) {
    return { status: 'error', message: 'Data kiriman tidak lengkap.' };
  }

  var role = String(payload.role || '').trim();
  var nisVal = String(payload.nis || '').trim();
  var nisnVal = String(payload.nisn || '').trim();
  var namaVal = String(payload.namaSiswa || '').trim();
  var kelasVal = String(payload.kelas || '').trim();

  if (!namaVal || !kelasVal) {
    return { status: 'error', message: 'Nama siswa dan kelas wajib dipilih.' };
  }

  if (role === 'siswa') {
    var sq1 = String(payload.q1_perasaan || '').trim();
    var sq2 = String(payload.q2_banggakan || '').trim();
    var sq3 = String(payload.q3_sukai || '').trim();
    var sq4 = String(payload.q4_tingkatkan || '').trim();
    var sq5 = String(payload.q5_target || '').trim();
    if (!sq1 || !sq2 || !sq3 || !sq4 || !sq5) {
      return { status: 'error', message: 'Semua pertanyaan refleksi siswa wajib diisi dengan lengkap.' };
    }
  } else if (role === 'ortu') {
    var namaOrtu = String(payload.namaOrtu || '').trim();
    var oq1 = String(payload.q1_perkembangan || '').trim();
    var oq2 = String(payload.q2_banggakan || '').trim();
    var oq3 = String(payload.q3_dampingi || '').trim();
    var oq4 = String(payload.q4_dukungan || '').trim();
    var oq5 = String(payload.q5_harapan || '').trim();
    var ttd = String(payload.ttdDataUrl || '').trim();

    if (!namaOrtu || !oq1 || !oq2 || !oq3 || !oq4 || !oq5) {
      return { status: 'error', message: 'Semua pertanyaan refleksi orang tua dan nama orang tua wajib diisi.' };
    }
    if (!ttd || ttd.indexOf('data:image/') !== 0) {
      return { status: 'error', message: 'Tanda Tangan (TTD) Digital Orang Tua wajib diisi sebelum mengirim.' };
    }
    if (ttd.length > MAX_TTD_DATAURL_CHARS) {
      return {
        status: 'error',
        message: 'Ukuran gambar tanda tangan melebihi batas penyimpanan sel Spreadsheet (' + MAX_TTD_DATAURL_CHARS + ' karakter). Silakan ulangi TTD.'
      };
    }
  } else {
    return { status: 'error', message: 'Status pengisi (siswa/ortu) tidak valid.' };
  }

  return withScriptLock_(function() {
    var ss = setupSheets();
    var timestamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');

    if (role === 'siswa') {
      var sheet = ss.getSheetByName(SHEET_SISWA);
      if (hasReflectionSubmitted(sheet, nisVal, namaVal, kelasVal)) {
        return {
          status: 'error',
          alreadySubmitted: true,
          message: 'Refleksi Diri Siswa untuk ' + namaVal + ' sudah pernah diisi sebelumnya.'
        };
      }

      var nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 2, 1, 2).setNumberFormat('@');
      sheet.getRange(nextRow, 1, 1, HEADERS_SISWA.length).setValues([[
        timestamp,
        nisVal,
        nisnVal,
        namaVal,
        kelasVal,
        String(payload.q1_perasaan || '').trim(),
        String(payload.q2_banggakan || '').trim(),
        String(payload.q3_sukai || '').trim(),
        String(payload.q4_tingkatkan || '').trim(),
        String(payload.q5_target || '').trim()
      ]]);
      return {
        status: 'success',
        message: 'Refleksi Diri Siswa berhasil disimpan ke Database!'
      };
    }

    var sheetO = ss.getSheetByName(SHEET_ORTU);
    if (hasReflectionSubmitted(sheetO, nisVal, namaVal, kelasVal)) {
      return {
        status: 'error',
        alreadySubmitted: true,
        message: 'Refleksi Orang Tua untuk ' + namaVal + ' sudah pernah diisi sebelumnya.'
      };
    }

    var nextRowO = sheetO.getLastRow() + 1;
    sheetO.getRange(nextRowO, 2, 1, 2).setNumberFormat('@');
    sheetO.getRange(nextRowO, 1, 1, HEADERS_ORTU.length).setValues([[
      timestamp,
      nisVal,
      nisnVal,
      namaVal,
      kelasVal,
      String(payload.namaOrtu || '').trim(),
      String(payload.q1_perkembangan || '').trim(),
      String(payload.q2_banggakan || '').trim(),
      String(payload.q3_dampingi || '').trim(),
      String(payload.q4_dukungan || '').trim(),
      String(payload.q5_harapan || '').trim(),
      String(payload.ttdDataUrl || '').trim()
    ]]);

    var childProfile = extractSingleStudentProfile_(ss, nisVal, namaVal, kelasVal);
    return {
      status: 'success',
      message: 'Refleksi & TTD Digital Orang Tua berhasil disimpan ke Database!',
      studentProfile: childProfile
    };
  });
}

/**
 * Mengambil daftar master siswa (NIS, NISN, Nama, Kelas, Semester, Tahun Pelajaran).
 */
function extractStudentListFromSpreadsheet(ss) {
  var sheetMaster = ss.getSheetByName(SHEET_MASTER_SISWA);
  if (sheetMaster && sheetMaster.getLastRow() > 1) {
    var masterData = sheetMaster.getDataRange().getValues();
    var mHead = masterData[0];
    var semIdx = mHead.indexOf('Semester');
    var thnIdx = mHead.indexOf('Tahun Pelajaran');
    var list = [];
    for (var m = 1; m < masterData.length; m++) {
      var nisVal = String(masterData[m][0] || '').trim();
      var nisnVal = String(masterData[m][1] || '').trim();
      var nm = String(masterData[m][2] || '').trim();
      if (nm !== '') {
        list.push({
          nis: nisVal,
          nisn: nisnVal,
          name: nm,
          kelas: masterData[m][3] ? String(masterData[m][3]).trim() : '',
          semester: semIdx !== -1 ? String(masterData[m][semIdx] || '').trim() : '',
          tahunPelajaran: thnIdx !== -1 ? String(masterData[m][thnIdx] || '').trim() : ''
        });
      }
    }
    if (list.length > 0) return list;
  }

  var ignorePrefixes = ['jumlah', 'rata', 'rerata', 'nilai', 'total', 'keterangan', 'wali kelas'];
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var sName = sheets[i].getName();
    if (
      sName === SHEET_SISWA ||
      sName === SHEET_ORTU ||
      sName === SHEET_MASTER_SISWA ||
      sName === SHEET_DATA_MAPEL ||
      sName === SHEET_NILAI_LEGER ||
      sName === SHEET_PENGATURAN
    ) continue;

    var vals = sheets[i].getDataRange().getValues();
    var nameCol = -1;
    var nisCol = -1;
    var nisnCol = -1;
    var headerRow = -1;
    for (var r = 0; r < Math.min(15, vals.length); r++) {
      for (var c = 0; c < vals[r].length; c++) {
        var cell = String(vals[r][c] || '').trim().toLowerCase();
        if (cell === 'nama' || cell === 'nama siswa' || cell === 'nama peserta didik') {
          nameCol = c;
          headerRow = r;
        } else if (cell === 'nis') {
          nisCol = c;
        } else if (cell === 'nisn') {
          nisnCol = c;
        }
      }
      if (nameCol !== -1) break;
    }

    if (nameCol !== -1) {
      var results = [];
      for (var rowIdx = headerRow + 1; rowIdx < vals.length; rowIdx++) {
        var raw = String(vals[rowIdx][nameCol] || '').trim();
        var lowerRaw = raw.toLowerCase();
        var isIgnored = false;
        for (var k = 0; k < ignorePrefixes.length; k++) {
          if (lowerRaw.indexOf(ignorePrefixes[k]) === 0) {
            isIgnored = true;
            break;
          }
        }
        if (raw.length >= 3 && !isIgnored) {
          results.push({
            nis: nisCol !== -1 ? String(vals[rowIdx][nisCol] || '').trim() : '',
            nisn: nisnCol !== -1 ? String(vals[rowIdx][nisnCol] || '').trim() : '',
            name: toTitleCase(raw),
            kelas: sName,
            semester: '',
            tahunPelajaran: ''
          });
        }
      }
      if (results.length > 0) return results;
    }
  }
  return [];
}

function toTitleCase(str) {
  var words = String(str || '').toLowerCase().split(' ');
  for (var i = 0; i < words.length; i++) {
    if (words[i].length > 0) {
      words[i] = words[i].charAt(0).toUpperCase() + words[i].slice(1);
    }
  }
  return words.join(' ');
}

function createJsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
