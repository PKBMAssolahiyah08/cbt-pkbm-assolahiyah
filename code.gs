// Daftar baku kelas siswa yang memiliki tab sheet masing-masing di Spreadsheet
// Paket A (Kelas 4, 5, 6), Paket B (Kelas 7, 8, 9), Paket C (Kelas 10, 11, 12)
var DAFTAR_KELAS_SISWA = ['Kelas 4', 'Kelas 5', 'Kelas 6', 'Kelas 7', 'Kelas 8', 'Kelas 9', 'Kelas 10', 'Kelas 11', 'Kelas 12'];

// Standar KKM baku sekolah (KKM 70)
var DEFAULT_KKM_STANDAR = 70;

// Entry point UI Apps Script & cek status API eksternal
function doGet(e) {
  if (e && e.parameter && String(e.parameter.mode || '').toLowerCase() === 'api') {
    return ContentService.createTextOutput(JSON.stringify({
      status: 'success',
      service: 'CBT PKBM Assolahiyah API',
      serverTimeWib: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss')
    })).setMimeType(ContentService.MimeType.JSON);
  }

  var template = HtmlService.createTemplateFromFile('index');
  var sysSettings = {
    Nama_Sekolah: 'PKBM Assolahiyah',
    Tahun_Ajaran: '2026/2027 - Semester Ganjil',
    Izinkan_Registrasi: 'Aktif',
    PIN_Registrasi: '',
    Batas_Pelanggaran: '3',
    Status_Maintenance: 'Nonaktif',
    Jenis_Suara_Pelanggaran: 'sirine',
    Teks_Suara_Pelanggaran: 'Peringatan! Dilarang keluar dari halaman ujian atau mencontek!',
    Audio_Kustom_Pelanggaran: ''
  };

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    sysSettings = readSystemSettingsMap(ss);
  } catch (err) {}

  template.initialSystemSettingsJson = JSON.stringify(sysSettings).replace(/</g, '\\u003c');
  var pageTitle = 'Asesmen Sumatif ' + (sysSettings.Nama_Sekolah || 'PKBM Assolahiyah');

  return template
    .evaluate()
    .setTitle(pageTitle)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, viewport-fit=cover, interactive-widget=resizes-content');
}

// Entry point JSON API untuk frontend eksternal (Vercel / WebView / Non-GAS)
function doPost(e) {
  try {
    var rawBody = (e && e.postData && e.postData.contents) ? String(e.postData.contents) : '';
    if (!rawBody) {
      return ContentService.createTextOutput(JSON.stringify({
        status: 'error',
        message: 'Body permintaan API kosong.'
      })).setMimeType(ContentService.MimeType.JSON);
    }

    var req = JSON.parse(rawBody);
    var action = (req && req.action) ? String(req.action).trim() : '';
    var args = (req && Array.isArray(req.args)) ? req.args : [];

    var EXTERNAL_API_HANDLERS = {
      registerUser: registerUser,
      loginUser: loginUser,
      getSiswaByKelas: getSiswaByKelas,
      getAdminDashboardSummary: getAdminDashboardSummary,
      getAllUsersForAdmin: getAllUsersForAdmin,
      getPaginatedUsersForAdmin: getPaginatedUsersForAdmin,
      simpanUserAdmin: simpanUserAdmin,
      hapusUserAdmin: hapusUserAdmin,
      getDaftarMapel: getDaftarMapel,
      simpanMapelAdmin: simpanMapelAdmin,
      updateAcakSoalMapel: updateAcakSoalMapel,
      klaimMapelDenganToken: klaimMapelDenganToken,
      resetPengampuMapelAdmin: resetPengampuMapelAdmin,
      hapusMapelAdmin: hapusMapelAdmin,
      hapusDataUjian: hapusDataUjian,
      hapusDataSoal: hapusDataSoal,
      hapusSemuaSoalBatch: hapusSemuaSoalBatch,
      getSemuaHasilUjian: getSemuaHasilUjian,
      updateNilaiHasilUjian: updateNilaiHasilUjian,
      hapusHasilUjian: hapusHasilUjian,
      hapusDuplikatHasilUjian: hapusDuplikatHasilUjian,
      getPengaturanSistem: getPengaturanSistem,
      simpanPengaturanSistem: simpanPengaturanSistem,
      jalankanSetupDatabaseDariWeb: jalankanSetupDatabaseDariWeb,
      getGuruKelasDanMapel: getGuruKelasDanMapel,
      getSemuaUjian: getSemuaUjian,
      simpanDataUjian: simpanDataUjian,
      simpanBatchDataUjian: simpanBatchDataUjian,
      updateWaktuUjianRealtime: updateWaktuUjianRealtime,
      otorisasiGoogleDrive: otorisasiGoogleDrive,
      uploadGambarSoalDrive: uploadGambarSoalDrive,
      uploadAudioPelanggaranDrive: uploadAudioPelanggaranDrive,
      getCustomViolationAudioData: getCustomViolationAudioData,
      simpanDataSoal: simpanDataSoal,
      simpanBatchSoalGuru: simpanBatchSoalGuru,
      getSemuaSoal: getSemuaSoal,
      getUjianAktif: getUjianAktif,
      mulaiUjian: mulaiUjian,
      submitHasilUjian: submitHasilUjian,
      getRealtimeSyncState: getRealtimeSyncState
    };

    var handlerFn = Object.prototype.hasOwnProperty.call(EXTERNAL_API_HANDLERS, action)
      ? EXTERNAL_API_HANDLERS[action]
      : null;

    if (typeof handlerFn !== 'function') {
      return ContentService.createTextOutput(JSON.stringify({
        status: 'error',
        message: 'Aksi API tidak dikenali atau tidak diizinkan: ' + action
      })).setMimeType(ContentService.MimeType.JSON);
    }

    var result = handlerFn.apply(null, args);
    var jsonOutput = (typeof result === 'string')
      ? result
      : JSON.stringify({ status: 'success', data: result });

    return ContentService.createTextOutput(jsonOutput).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: 'error',
      message: 'Kesalahan API Server: ' + err.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// Helper untuk merender file HTML modular
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// Fungsi pemanas server & Multi-Layer Cache (dapat dijadwalkan via Time-Driven Trigger tiap 5 menit)
function keepWarmServer() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    readSystemSettingsMap(ss);
    getCachedAllMapel(ss);
    getCachedAllUjian(ss);
    getCachedAllSoal(ss);
    getCachedAllUsers(ss);
    buildAdminDashboardSummaryData(ss);
    return JSON.stringify({
      status: 'success',
      warmedAt: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss')
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

// Helper: Mengonversi nama kelas (misal: 'Kelas 10') menjadi nama sheet ('Siswa_Kelas_10')
function getSheetNameByKelas(kelas) {
  var cleanKelas = (kelas || '').trim();
  if (!cleanKelas) return '';
  return 'Siswa_' + cleanKelas.replace(/\s+/g, '_');
}

// Helper: Menormalisasi penulisan tingkat kelas pada Bank Soal & Jadwal Ujian (misal: '12' -> 'Kelas 12')
function normalizeTingkatKelasSoal(rawKelas) {
  var val = (rawKelas || '').trim();
  if (!val) return '';
  if (/^\d+$/.test(val)) {
    return 'Kelas ' + val;
  }
  if (/^kelas\s+\d+$/i.test(val)) {
    var num = val.replace(/[^0-9]/g, '');
    return 'Kelas ' + num;
  }
  return val;
}

// Helper: Menyelaraskan nilai KKM lama ('75' atau kosong) menjadi standar baku '70'
function normalizeMapelKKMValue(rawKkm) {
  var str = (rawKkm !== undefined && rawKkm !== null) ? String(rawKkm).trim() : '';
  if (str === '' || str === '75') {
    return String(DEFAULT_KKM_STANDAR);
  }
  var parsed = parseInt(str, 10);
  if (isNaN(parsed) || parsed < 0 || parsed > 100) {
    return String(DEFAULT_KKM_STANDAR);
  }
  return String(parsed);
}

// Helper: Menormalisasi status Acak_Soal per Mapel ('Aktif' / 'Nonaktif')
function normalizeAcakSoalValue(rawVal) {
  var str = (rawVal !== undefined && rawVal !== null) ? String(rawVal).trim().toLowerCase() : '';
  return (str === 'aktif' || str === 'ya' || str === 'true' || str === '1') ? 'Aktif' : 'Nonaktif';
}

// Helper: Mengacak urutan array menggunakan algoritma Fisher-Yates (non-mutating)
function shuffleArrayFisherYates(list) {
  var arr = (list || []).slice();
  for (var i = arr.length - 1; i > 0; i--) {
    var j = Math.floor(Math.random() * (i + 1));
    var tmp = arr[i];
    arr[i] = arr[j];
    arr[j] = tmp;
  }
  return arr;
}

// Helper: Menentukan kode, label, dan urutan Paket berdasarkan Tingkat Kelas
function getPaketInfoByKelas(rawKelas) {
  var norm = normalizeTingkatKelasSoal(rawKelas).toLowerCase();
  if (norm === 'kelas 4' || norm === 'kelas 5' || norm === 'kelas 6') {
    return { code: 'PAKET_A', label: 'Paket A', order: 1 };
  }
  if (norm === 'kelas 7' || norm === 'kelas 8' || norm === 'kelas 9') {
    return { code: 'PAKET_B', label: 'Paket B', order: 2 };
  }
  if (norm === 'kelas 10' || norm === 'kelas 11' || norm === 'kelas 12') {
    return { code: 'PAKET_C', label: 'Paket C', order: 3 };
  }
  return { code: 'UMUM', label: 'Umum', order: 9 };
}

// Helper: Urutan numerik kelas untuk pengelompokan yang rapi (Kelas 4 s.d. Kelas 12)
function getKelasSortOrder(rawKelas) {
  var norm = normalizeTingkatKelasSoal(rawKelas).toLowerCase();
  var match = norm.match(/^kelas\s+(\d+)$/);
  if (match) return parseInt(match[1], 10);
  return 999;
}

// Helper: Mendapatkan nama hari Bahasa Indonesia dari string tanggal YYYY-MM-DD
function getIndonesianDayNameFromDateStr(dateStr) {
  var clean = (dateStr || '').trim();
  var match = clean.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return '';
  var year = parseInt(match[1], 10);
  var month = parseInt(match[2], 10) - 1;
  var day = parseInt(match[3], 10);
  var dt = new Date(year, month, day);
  if (isNaN(dt.getTime())) return '';
  var days = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  return days[dt.getDay()] || '';
}

// Helper: Mengevaluasi Status Jadwal Ujian secara Real-Time berbasis Zona Waktu Server Asia/Jakarta (WIB)
function evaluateJadwalUjianStatusServer(ujianObj, nowDate) {
  var current = nowDate || new Date();
  var wibDateStr = Utilities.formatDate(current, 'Asia/Jakarta', 'yyyy-MM-dd');
  var wibTimeStr = Utilities.formatDate(current, 'Asia/Jakarta', 'HH:mm:ss');
  var wibDayIdx = parseInt(Utilities.formatDate(current, 'Asia/Jakarta', 'u'), 10);
  var indoDaysByIso = ['', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu', 'Minggu'];
  var todayIndoDay = indoDaysByIso[wibDayIdx] || '';

  var nowDateParts = wibDateStr.split('-');
  var nowTimeParts = wibTimeStr.split(':');
  var nowYear = parseInt(nowDateParts[0], 10);
  var nowMonth = parseInt(nowDateParts[1], 10);
  var nowDay = parseInt(nowDateParts[2], 10);
  var nowHour = parseInt(nowTimeParts[0], 10);
  var nowMin = parseInt(nowTimeParts[1], 10);
  var nowSec = parseInt(nowTimeParts[2], 10);
  var nowWibMs = Date.UTC(nowYear, nowMonth - 1, nowDay, nowHour, nowMin, nowSec);

  var rawTanggal = (ujianObj && ujianObj.Tanggal_Ujian && ujianObj.Tanggal_Ujian !== '-') ? String(ujianObj.Tanggal_Ujian).trim() : '';
  var rawHari = (ujianObj && ujianObj.Hari_Ujian && ujianObj.Hari_Ujian !== '-') ? String(ujianObj.Hari_Ujian).trim() : '';
  var rawWaktu = (ujianObj && ujianObj.Waktu_Ujian && ujianObj.Waktu_Ujian !== '-') ? String(ujianObj.Waktu_Ujian).trim() : '';
  var durasiMenit = (ujianObj && !isNaN(parseInt(ujianObj.Durasi_Menit, 10))) ? parseInt(ujianObj.Durasi_Menit, 10) : 60;

  var hasDate = false;
  var tYear = nowYear;
  var tMonth = nowMonth;
  var tDay = nowDay;

  if (rawTanggal) {
    var isoMatch = rawTanggal.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    var dmyMatch = rawTanggal.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
    if (isoMatch) {
      hasDate = true;
      tYear = parseInt(isoMatch[1], 10);
      tMonth = parseInt(isoMatch[2], 10);
      tDay = parseInt(isoMatch[3], 10);
    } else if (dmyMatch) {
      hasDate = true;
      tDay = parseInt(dmyMatch[1], 10);
      tMonth = parseInt(dmyMatch[2], 10);
      tYear = parseInt(dmyMatch[3], 10);
    }
  }

  var hasTime = false;
  var startHour = 0;
  var startMin = 0;
  var endHour = 23;
  var endMin = 59;

  if (rawWaktu) {
    var timeMatches = rawWaktu.match(/(\d{1,2})[:.](\d{2})/g);
    if (timeMatches && timeMatches.length >= 1) {
      hasTime = true;
      var sParts = timeMatches[0].split(/[:.]/);
      startHour = parseInt(sParts[0], 10);
      startMin = parseInt(sParts[1], 10);

      if (timeMatches.length >= 2) {
        var eParts = timeMatches[1].split(/[:.]/);
        endHour = parseInt(eParts[0], 10);
        endMin = parseInt(eParts[1], 10);
      } else {
        var totalEndMins = (startHour * 60) + startMin + durasiMenit;
        endHour = Math.min(23, Math.floor(totalEndMins / 60));
        endMin = (totalEndMins >= 24 * 60) ? 59 : (totalEndMins % 60);
      }
    }
  }

  var jadwalLabelParts = [];
  if (rawHari && rawTanggal) jadwalLabelParts.push(rawHari + ', ' + rawTanggal);
  else if (rawHari) jadwalLabelParts.push(rawHari);
  else if (rawTanggal) jadwalLabelParts.push(rawTanggal);
  if (rawWaktu) jadwalLabelParts.push(rawWaktu + ' WIB');
  var jadwalLabel = jadwalLabelParts.join(' • ');

  if (!hasDate && !hasTime) {
    return {
      code: 'TANPA_BATAS_WAKTU',
      label: 'Tersedia',
      canStart: true,
      remainingSeconds: null,
      jadwalLabel: jadwalLabel,
      message: 'Ujian tersedia untuk dikerjakan.'
    };
  }

  if (hasDate && !hasTime) {
    var nowDateCode = (nowYear * 10000) + (nowMonth * 100) + nowDay;
    var targetDateCode = (tYear * 10000) + (tMonth * 100) + tDay;
    if (nowDateCode < targetDateCode) {
      return {
        code: 'BELUM_DIMULAI',
        label: 'Belum Dimulai',
        canStart: false,
        remainingSeconds: null,
        jadwalLabel: jadwalLabel,
        message: 'Ujian belum dimulai! Ujian ini dijadwalkan pada ' + (jadwalLabel || rawTanggal) + '.'
      };
    }
    if (nowDateCode > targetDateCode) {
      return {
        code: 'JADWAL_BERAKHIR',
        label: 'Jadwal Berakhir',
        canStart: false,
        remainingSeconds: 0,
        jadwalLabel: jadwalLabel,
        message: 'Jadwal ujian telah berakhir! Ujian ini dilaksanakan pada ' + (jadwalLabel || rawTanggal) + '.'
      };
    }
    return {
      code: 'SEDANG_BERLANGSUNG',
      label: 'Sedang Berlangsung',
      canStart: true,
      remainingSeconds: null,
      jadwalLabel: jadwalLabel,
      message: 'Ujian sedang berlangsung hari ini.'
    };
  }

  if (!hasDate && hasTime && rawHari) {
    if (rawHari.toLowerCase() !== todayIndoDay.toLowerCase()) {
      return {
        code: 'BELUM_DIMULAI',
        label: 'Belum Dimulai',
        canStart: false,
        remainingSeconds: null,
        jadwalLabel: jadwalLabel,
        message: 'Ujian belum dimulai! Jadwal ujian ini adalah setiap hari ' + (jadwalLabel || rawHari) + '.'
      };
    }
  }

  var startWibMs = Date.UTC(tYear, tMonth - 1, tDay, startHour, startMin, 0);
  var endWibMs = Date.UTC(tYear, tMonth - 1, tDay, endHour, endMin, 0);
  if (endWibMs <= startWibMs) {
    endWibMs = startWibMs + (durasiMenit * 60 * 1000);
  }

  if (nowWibMs < startWibMs) {
    return {
      code: 'BELUM_DIMULAI',
      label: 'Belum Dimulai',
      canStart: false,
      remainingSeconds: null,
      jadwalLabel: jadwalLabel,
      message: 'Ujian belum dimulai! Silakan masuk kembali sesuai jadwal pelaksanaan: ' + (jadwalLabel || rawWaktu + ' WIB') + '.'
    };
  }

  if (nowWibMs >= endWibMs) {
    return {
      code: 'JADWAL_BERAKHIR',
      label: 'Jadwal Berakhir',
      canStart: false,
      remainingSeconds: 0,
      jadwalLabel: jadwalLabel,
      message: 'Jadwal ujian telah berakhir! Waktu pelaksanaan ujian ini adalah ' + (jadwalLabel || rawWaktu + ' WIB') + '.'
    };
  }

  var sisaDetik = Math.max(60, Math.floor((endWibMs - nowWibMs) / 1000));
  return {
    code: 'SEDANG_BERLANGSUNG',
    label: 'Sedang Berlangsung',
    canStart: true,
    remainingSeconds: sisaDetik,
    jadwalLabel: jadwalLabel,
    message: 'Sesi ujian sedang berlangsung.'
  };
}

// Helper: Mengambil daftar seluruh nama sheet kelas siswa yang tersedia di Spreadsheet
function getAllSiswaSheetNames(ss) {
  var sheetNames = [];
  var seen = {};

  for (var i = 0; i < DAFTAR_KELAS_SISWA.length; i++) {
    var sName = getSheetNameByKelas(DAFTAR_KELAS_SISWA[i]);
    if (!seen[sName]) {
      sheetNames.push(sName);
      seen[sName] = true;
    }
  }

  var allSheets = ss.getSheets();
  for (var j = 0; j < allSheets.length; j++) {
    var name = allSheets[j].getName();
    if (name.indexOf('Siswa_Kelas_') === 0 && !seen[name]) {
      sheetNames.push(name);
      seen[name] = true;
    }
  }

  return sheetNames;
}

// Helper Optimasi I/O: Membaca hanya baris & kolom aktif secara presisi
function readSheetDataFast(sheet, maxCols) {
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow <= 0 || lastCol <= 0) return [];
  var colsToRead = (maxCols && maxCols > 0) ? Math.min(lastCol, maxCols) : lastCol;
  return sheet.getRange(1, 1, lastRow, colsToRead).getDisplayValues();
}

// Helper internal untuk memastikan baris header baru terformat rapi (Teal #3B9A9C, teks putih tebal)
function formatNewHeaderRow(sheet, totalCols) {
  try {
    if (!sheet || totalCols <= 0) return;
    sheet.getRange(1, 1, 1, totalCols)
      .setBackground('#3B9A9C')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('left')
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);
    sheet.setRowHeight(1, 30);
    sheet.setFrozenRows(1);
  } catch (e) {}
}

// Helper internal untuk memastikan setiap baris baru terformat rapi (Teks Murni @, rata kiri, dan border)
function formatNewAppendedRow(sheet, rowIndex, totalCols) {
  try {
    if (!sheet || rowIndex <= 1 || totalCols <= 0) return;
    sheet.getRange(rowIndex, 1, 1, totalCols)
      .setNumberFormat('@')
      .setBackground('#FFFFFF')
      .setFontColor('#1E293B')
      .setFontWeight('normal')
      .setHorizontalAlignment('left')
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);
  } catch (e) {}
}

// Helper penulisan baris teks murni (@) SEBELUM setValues() agar teks awalan '=' tidak dianggap formula
function writePlainTextRowsFormatted(sheet, startRow, rowsMatrix, totalCols) {
  if (!sheet || startRow <= 1 || !rowsMatrix || rowsMatrix.length === 0 || totalCols <= 0) return;
  var targetRange = sheet.getRange(startRow, 1, rowsMatrix.length, totalCols);
  targetRange.setNumberFormat('@');
  targetRange.setValues(rowsMatrix);
  targetRange
    .setBackground('#FFFFFF')
    .setFontColor('#1E293B')
    .setFontWeight('normal')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);
}

// Memulihkan sel Pertanyaan / Opsi_A..E yang terlanjur dievaluasi sebagai formula error (#VALUE!, dll.) kembali ke teks '@'
function recoverSoalFormulaCellsIfNeeded(sheet, dataMatrix) {
  try {
    if (!sheet || !dataMatrix || dataMatrix.length <= 1) return false;
    var textFormulaCols = [4, 6, 7, 8, 9, 10];
    var errorPattern = /^#(VALUE!|NAME\?|ERROR!|REF!|DIV\/0!|N\/A|NUM!|NULL!)$/i;
    var needsRecoveryCheck = false;

    for (var r = 1; r < dataMatrix.length && !needsRecoveryCheck; r++) {
      var row = dataMatrix[r];
      if (!row) continue;
      for (var k = 0; k < textFormulaCols.length; k++) {
        var colIdx = textFormulaCols[k];
        var valStr = String(row[colIdx] || '').trim();
        if (valStr && errorPattern.test(valStr)) {
          needsRecoveryCheck = true;
          break;
        }
      }
    }
    if (!needsRecoveryCheck) return false;

    var colCount = Math.min(dataMatrix[0] ? dataMatrix[0].length : 12, 12);
    var formulas = sheet.getRange(1, 1, dataMatrix.length, colCount).getFormulas();
    var recoveredAny = false;

    for (var rr = 1; rr < dataMatrix.length; rr++) {
      var fRow = formulas[rr];
      if (!fRow) continue;
      for (var kk = 0; kk < textFormulaCols.length; kk++) {
        var cIdx = textFormulaCols[kk];
        if (cIdx >= colCount) continue;
        var rawFormula = String(fRow[cIdx] || '').trim();
        if (rawFormula && rawFormula.charAt(0) === '=') {
          var targetCell = sheet.getRange(rr + 1, cIdx + 1);
          targetCell.setNumberFormat('@');
          targetCell.setValue(rawFormula);
          dataMatrix[rr][cIdx] = rawFormula;
          recoveredAny = true;
        }
      }
    }

    if (recoveredAny) {
      SpreadsheetApp.flush();
    }
    return recoveredAny;
  } catch (e) {
    return false;
  }
}

// ==========================================
// HELPER OPTIMASI KECEPATAN (MULTI-LAYER CACHE & ATOMIC VERSIONING)
// ==========================================

function bumpCacheVersionKey(keyName) {
  try {
    var cache = CacheService.getScriptCache();
    var currentVer = parseInt(cache.get(keyName) || '1', 10);
    if (isNaN(currentVer)) currentVer = 1;
    cache.put(keyName, String(currentVer + 1), 21600);
  } catch (e) {}
}

function getCacheVersionKey(cache, keyName) {
  var ver = cache.get(keyName);
  return ver ? ver : '1';
}

function getAuthCacheVersion(cache) {
  return getCacheVersionKey(cache, 'ZETTBOT_AUTH_VER');
}
function clearAuthCache() {
  bumpCacheVersionKey('ZETTBOT_AUTH_VER');
}

function getMasterCacheVersion(cache) {
  return getCacheVersionKey(cache, 'ZETTBOT_MASTER_VER');
}
function clearMasterCache() {
  bumpCacheVersionKey('ZETTBOT_MASTER_VER');
}

function getExamCacheVersion(cache) {
  return getCacheVersionKey(cache, 'ZETTBOT_EXAM_VER');
}
function clearExamAndSoalCache() {
  bumpCacheVersionKey('ZETTBOT_EXAM_VER');
}

function getResultCacheVersion(cache) {
  return getCacheVersionKey(cache, 'ZETTBOT_RESULT_VER');
}
function clearResultCache() {
  bumpCacheVersionKey('ZETTBOT_RESULT_VER');
}

function getSettingsCacheVersion(cache) {
  return getCacheVersionKey(cache, 'ZETTBOT_SETTINGS_VER');
}
function clearSystemSettingsCache() {
  try {
    CacheService.getScriptCache().remove('ZETTBOT_SYS_SETTINGS_V1');
    bumpCacheVersionKey('ZETTBOT_SETTINGS_VER');
  } catch (e) {}
}

function buildAuthCacheKey(ver, role, identifierLower) {
  var encoded = Utilities.base64EncodeWebSafe(identifierLower);
  return 'AUTH_V' + ver + '_' + role + '_' + encoded;
}

function putSafeLargeCache(cache, baseKey, jsonStr, ttlSeconds) {
  try {
    var maxChunkSize = 85000;
    if (jsonStr.length <= maxChunkSize) {
      cache.put(baseKey, jsonStr, ttlSeconds);
      return;
    }

    var totalChunks = Math.ceil(jsonStr.length / maxChunkSize);
    if (totalChunks > 10) return;

    var batchMap = {};
    for (var i = 0; i < totalChunks; i++) {
      var start = i * maxChunkSize;
      batchMap[baseKey + '_C' + i] = jsonStr.substring(start, start + maxChunkSize);
    }
    batchMap[baseKey] = JSON.stringify({ __chunked: true, count: totalChunks });
    cache.putAll(batchMap, ttlSeconds);
  } catch (e) {}
}

function getSafeLargeCache(cache, baseKey) {
  try {
    var raw = cache.get(baseKey);
    if (!raw) return null;

    if (raw.indexOf('{"__chunked":true') === 0) {
      var meta = JSON.parse(raw);
      var chunkKeys = [];
      for (var i = 0; i < meta.count; i++) {
        chunkKeys.push(baseKey + '_C' + i);
      }
      var chunksMap = cache.getAll(chunkKeys);
      var combined = '';
      for (var j = 0; j < chunkKeys.length; j++) {
        var part = chunksMap[chunkKeys[j]];
        if (!part) return null;
        combined += part;
      }
      return combined;
    }

    return raw;
  } catch (e) {
    return null;
  }
}

// Helper Pagination Backend Universal (Limit & Offset)
function paginateArrayResult(items, pageParam, limitParam) {
  var totalItems = items.length;
  var limit = parseInt(limitParam, 10);
  if (isNaN(limit) || limit <= 0) limit = 15;
  if (limit > 200) limit = 200;

  var totalPages = Math.max(1, Math.ceil(totalItems / limit));
  var page = parseInt(pageParam, 10);
  if (isNaN(page) || page < 1) page = 1;
  if (page > totalPages) page = totalPages;

  var offset = (page - 1) * limit;
  var sliced = items.slice(offset, offset + limit);

  return {
    items: sliced,
    pagination: {
      page: page,
      limit: limit,
      offset: offset,
      totalItems: totalItems,
      totalPages: totalPages,
      hasPrev: page > 1,
      hasNext: page < totalPages
    }
  };
}

// Helper: Menghasilkan ID Sekuensial Umum (Contoh: PREFIX-0001)
function generateSequentialID(sheetName, prefix) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    return prefix + "-0001";
  }

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return prefix + "-0001";
  }
  
  var lastIdString = sheet.getRange(lastRow, 1).getDisplayValue();
  var idParts = lastIdString.split('-');
  var lastNumber = 0;
  
  if (idParts.length > 1) {
    lastNumber = parseInt(idParts[1], 10);
  }
  
  if (isNaN(lastNumber)) lastNumber = 0;
  
  var newNumber = lastNumber + 1;
  var formattedNumber = ("0000" + newNumber).slice(-4);
  return prefix + "-" + formattedNumber;
}

// Helper: Menghasilkan ID Soal Sekuensial per Mata Pelajaran & Tingkat Kelas (Selalu mulai SOAL-0001 tiap mapel & kelas)
function generateSequentialSoalID(sheet, mapel, kelas) {
  if (!sheet || sheet.getLastRow() <= 1) {
    return "SOAL-0001";
  }

  var targetMapel = (mapel || '').trim().toLowerCase();
  var targetKelas = normalizeTingkatKelasSoal(kelas).toLowerCase();
  var data = readSheetDataFast(sheet, 12);
  var headers = data[0];
  var mapelIdx = headers.indexOf('Mata_Pelajaran');
  if (mapelIdx === -1) mapelIdx = 1;
  var kelasIdx = headers.indexOf('Tingkat_Kelas');
  if (kelasIdx === -1) kelasIdx = 2;

  var maxNumber = 0;
  var matchingCount = 0;

  for (var i = 1; i < data.length; i++) {
    var rowMapel = (data[i][mapelIdx] || '').trim().toLowerCase();
    var rowKelas = normalizeTingkatKelasSoal(data[i][kelasIdx]).toLowerCase();

    if (rowMapel === targetMapel && rowKelas === targetKelas) {
      matchingCount++;
      var idStr = (data[i][0] || '').trim();
      var idParts = idStr.split('-');
      if (idParts.length > 1) {
        var parsedNum = parseInt(idParts[1], 10);
        if (!isNaN(parsedNum) && parsedNum > maxNumber) {
          maxNumber = parsedNum;
        }
      }
    }
  }

  var nextNumber = Math.max(maxNumber, matchingCount) + 1;
  var formattedNumber = ("0000" + nextNumber).slice(-4);
  return "SOAL-" + formattedNumber;
}

// Helper Internal: Membaca objek konfigurasi dari sheet 'Pengaturan_Sistem' (Dengan Cache Memori)
function readSystemSettingsMap(ss) {
  var defaults = {
    Nama_Sekolah: 'PKBM Assolahiyah',
    Tahun_Ajaran: '2026/2027 - Semester Ganjil',
    Izinkan_Registrasi: 'Aktif',
    PIN_Registrasi: '',
    Batas_Pelanggaran: '3',
    Status_Maintenance: 'Nonaktif',
    Jenis_Suara_Pelanggaran: 'sirine',
    Teks_Suara_Pelanggaran: 'Peringatan! Dilarang keluar dari halaman ujian atau mencontek!',
    Audio_Kustom_Pelanggaran: ''
  };

  try {
    var cache = CacheService.getScriptCache();
    var cachedStr = cache.get('ZETTBOT_SYS_SETTINGS_V1');
    if (cachedStr) {
      var parsedCache = JSON.parse(cachedStr);
      for (var ck in parsedCache) {
        defaults[ck] = parsedCache[ck];
      }
      return defaults;
    }
  } catch (e) {}

  var sheet = ss.getSheetByName('Pengaturan_Sistem');
  if (!sheet || sheet.getLastRow() <= 1) {
    return defaults;
  }

  var data = readSheetDataFast(sheet, 3);
  for (var i = 1; i < data.length; i++) {
    var key = (data[i][0] || '').trim();
    var val = (data[i][1] || '').trim();
    if (key) {
      defaults[key] = val;
    }
  }

  try {
    CacheService.getScriptCache().put('ZETTBOT_SYS_SETTINGS_V1', JSON.stringify(defaults), 21600);
  } catch (e) {}

  return defaults;
}

function isMapelBelumDiampu(idGuru, namaGuru) {
  var cleanId = (idGuru || '').trim();
  var cleanNama = (namaGuru || '').trim().toLowerCase();
  if ((!cleanId || cleanId === '-') && (!cleanNama || cleanNama === '-' || cleanNama === 'belum diampu')) {
    return true;
  }
  return false;
}

function buildMapelLookupIndexServer(allMapel) {
  var byScoped = {};
  var byNameFallback = {};
  var list = Array.isArray(allMapel) ? allMapel : [];
  for (var i = 0; i < list.length; i++) {
    var m = list[i];
    if (!m) continue;
    var mName = (m.Nama_Mapel || '').trim().toLowerCase();
    if (!mName) continue;
    var mKelas = normalizeTingkatKelasSoal(m.Tingkat_Kelas).toLowerCase();
    var scopedKey = mName + '||' + mKelas;
    if (!byScoped[scopedKey]) {
      byScoped[scopedKey] = m;
    }
    if (!byNameFallback[mName]) {
      byNameFallback[mName] = m;
    }
  }
  return { byScoped: byScoped, byNameFallback: byNameFallback };
}

function findMapelInLookupIndexServer(mapelIndex, mapelName, tingkatKelas) {
  var cleanMapel = (mapelName || '').trim().toLowerCase();
  if (!cleanMapel || !mapelIndex) return null;
  var cleanKelas = normalizeTingkatKelasSoal(tingkatKelas).toLowerCase();
  if (cleanKelas && cleanKelas !== 'semua kelas') {
    var exact = mapelIndex.byScoped[cleanMapel + '||' + cleanKelas];
    if (exact) return exact;
  }
  return mapelIndex.byNameFallback[cleanMapel] || null;
}

function resolveMapelInfoByNameAndKelas(ss, mapelName, tingkatKelas) {
  var mapelIndex = buildMapelLookupIndexServer(getCachedAllMapel(ss));
  return findMapelInLookupIndexServer(mapelIndex, mapelName, tingkatKelas);
}

function resolveMapelKKM(ss, mapelName, tingkatKelas) {
  var cleanMapel = (mapelName || '').trim().toLowerCase();
  var cleanKelas = normalizeTingkatKelasSoal(tingkatKelas).toLowerCase();
  if (!cleanMapel) return DEFAULT_KKM_STANDAR;

  var allMapel = getCachedAllMapel(ss);
  var fallbackMapelKkm = null;

  for (var i = 0; i < allMapel.length; i++) {
    var m = allMapel[i];
    var mName = (m.Nama_Mapel || '').trim().toLowerCase();
    var mKelas = normalizeTingkatKelasSoal(m.Tingkat_Kelas).toLowerCase();
    if (mName === cleanMapel) {
      var normalizedKkmStr = normalizeMapelKKMValue(m.KKM);
      var parsed = parseInt(normalizedKkmStr, 10);
      if (!isNaN(parsed) && parsed >= 0 && parsed <= 100) {
        if (cleanKelas && cleanKelas !== 'semua kelas' && mKelas === cleanKelas) {
          return parsed;
        }
        if (fallbackMapelKkm === null) {
          fallbackMapelKkm = parsed;
        }
      }
    }
  }

  return (fallbackMapelKkm !== null) ? fallbackMapelKkm : DEFAULT_KKM_STANDAR;
}

function hitungNilaiProporsionalTerbatas(jumlahBenar, totalSoalGuru, fallbackNilai) {
  var total = parseInt(totalSoalGuru, 10);
  var benar = parseInt(jumlahBenar, 10);
  var nilai = 0;

  if (!isNaN(total) && total > 0 && !isNaN(benar) && benar >= 0) {
    var benarTerkunci = Math.min(benar, total);
    nilai = Math.round((benarTerkunci / total) * 100);
  } else {
    var parsedFallback = parseFloat(fallbackNilai);
    nilai = isNaN(parsedFallback) ? 0 : Math.round(parsedFallback);
  }

  if (nilai > 100) nilai = 100;
  if (nilai < 0) nilai = 0;
  return nilai;
}

// ==========================================
// DATA CACHE STORE (PEMBACAAN BATCH SEKALI & DISIMPAN DI RAM CACHE)
// ==========================================

function getCachedAllSoal(ss) {
  var cache = CacheService.getScriptCache();
  var examVer = getExamCacheVersion(cache);
  var cacheKey = 'SOAL_ALL_F1_V' + examVer;

  var cachedJson = getSafeLargeCache(cache, cacheKey);
  if (cachedJson) {
    try { return JSON.parse(cachedJson); } catch (e) {}
  }

  var sheet = ss.getSheetByName('Soal');
  if (!sheet || sheet.getLastRow() <= 1) return [];

  var data = readSheetDataFast(sheet, 12);
  recoverSoalFormulaCellsIfNeeded(sheet, data);
  var headers = data[0];
  var soalList = [];

  for (var i = 1; i < data.length; i++) {
    if (!data[i][0] && !data[i][4]) continue;
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = data[i][j];
    }
    var normKelas = normalizeTingkatKelasSoal(obj.Tingkat_Kelas);
    var paketInfo = getPaketInfoByKelas(normKelas);
    obj.Tingkat_Kelas = normKelas;
    obj.Paket_Code = paketInfo.code;
    obj.Paket_Label = paketInfo.label;
    soalList.push(obj);
  }

  putSafeLargeCache(cache, cacheKey, JSON.stringify(soalList), 21600);
  return soalList;
}

function buildSoalCountMap(ss) {
  var countMap = {};
  var allSoal = getCachedAllSoal(ss);

  for (var i = 0; i < allSoal.length; i++) {
    var mName = (allSoal[i].Mata_Pelajaran || '').trim().toLowerCase();
    var kName = normalizeTingkatKelasSoal(allSoal[i].Tingkat_Kelas).toLowerCase();
    if (!mName) continue;

    var specificKey = mName + '||' + kName;
    countMap[specificKey] = (countMap[specificKey] || 0) + 1;
  }

  return countMap;
}

function getCachedAllUjian(ss) {
  var cache = CacheService.getScriptCache();
  var examVer = getExamCacheVersion(cache);
  var cacheKey = 'UJIAN_ALL_SCHED_V' + examVer;

  var cachedJson = getSafeLargeCache(cache, cacheKey);
  if (cachedJson) {
    try { return JSON.parse(cachedJson); } catch (e) {}
  }

  var sheet = ss.getSheetByName('Ujian');
  if (!sheet || sheet.getLastRow() <= 1) return [];

  var data = readSheetDataFast(sheet, 10);
  var headers = data[0];
  var ujianList = [];

  for (var i = 1; i < data.length; i++) {
    if (!data[i][0] && !data[i][1]) continue;
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = data[i][j];
    }
    if (!obj.Tingkat_Kelas) {
      obj.Tingkat_Kelas = 'Semua Kelas';
    } else if (obj.Tingkat_Kelas.toLowerCase() !== 'semua kelas') {
      obj.Tingkat_Kelas = normalizeTingkatKelasSoal(obj.Tingkat_Kelas);
    }
    if (!obj.Hari_Ujian) obj.Hari_Ujian = '-';
    if (!obj.Tanggal_Ujian) obj.Tanggal_Ujian = '-';
    if (!obj.Waktu_Ujian) obj.Waktu_Ujian = '-';
    ujianList.push(obj);
  }

  putSafeLargeCache(cache, cacheKey, JSON.stringify(ujianList), 21600);
  return ujianList;
}

function getCachedAllMapel(ss) {
  var cache = CacheService.getScriptCache();
  var masterVer = getMasterCacheVersion(cache);
  var examVer = getExamCacheVersion(cache);
  var cacheKey = 'MAPEL_ALL_ACAK_V' + masterVer + '_E' + examVer;

  var cachedJson = getSafeLargeCache(cache, cacheKey);
  if (cachedJson) {
    try { return JSON.parse(cachedJson); } catch (e) {}
  }

  var sheetMapel = ss.getSheetByName('Mata_Pelajaran');
  if (!sheetMapel || sheetMapel.getLastRow() <= 1) return [];

  var soalCountMap = buildSoalCountMap(ss);
  var dataMapel = readSheetDataFast(sheetMapel, 9);
  var headers = dataMapel[0];
  var mapelList = [];

  for (var i = 1; i < dataMapel.length; i++) {
    if (!dataMapel[i][0] && !dataMapel[i][1]) continue;
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = dataMapel[i][j];
    }
    if (isMapelBelumDiampu(obj.ID_Guru, obj.Nama_Guru)) {
      obj.ID_Guru = '-';
      obj.Nama_Guru = 'Belum Diampu';
    }
    obj.KKM = normalizeMapelKKMValue(obj.KKM);
    obj.Acak_Soal = normalizeAcakSoalValue(obj.Acak_Soal !== undefined ? obj.Acak_Soal : dataMapel[i][8]);
    var normKelas = normalizeTingkatKelasSoal(obj.Tingkat_Kelas);
    obj.Tingkat_Kelas = normKelas;
    var countKey = (obj.Nama_Mapel || '').trim().toLowerCase() + '||' + normKelas.toLowerCase();
    obj.Jumlah_Soal = soalCountMap[countKey] || 0;
    mapelList.push(obj);
  }

  putSafeLargeCache(cache, cacheKey, JSON.stringify(mapelList), 21600);
  return mapelList;
}

function getCachedAllUsers(ss) {
  var cache = CacheService.getScriptCache();
  var authVer = getAuthCacheVersion(cache);
  var cacheKey = 'USERS_ALL_V' + authVer;

  var cachedJson = getSafeLargeCache(cache, cacheKey);
  if (cachedJson) {
    try { return JSON.parse(cachedJson); } catch (e) {}
  }

  var adminList = [];
  var guruList = [];
  var siswaList = [];

  var sheetAdmin = ss.getSheetByName('Akun_Admin');
  if (sheetAdmin && sheetAdmin.getLastRow() > 1) {
    var dataAdmin = readSheetDataFast(sheetAdmin, 5);
    for (var a = 1; a < dataAdmin.length; a++) {
      if (!dataAdmin[a][0] && !dataAdmin[a][2]) continue;
      adminList.push({
        ID_User: dataAdmin[a][0],
        Nama_Lengkap: dataAdmin[a][1],
        Identitas_Login: dataAdmin[a][2],
        Username: dataAdmin[a][2],
        Kata_Sandi: dataAdmin[a][3],
        Peran: 'admin',
        Jabatan_Kelas: dataAdmin[a][4] || 'Super Admin'
      });
    }
  }

  var sheetGuru = ss.getSheetByName('Akun_Guru');
  if (sheetGuru && sheetGuru.getLastRow() > 1) {
    var dataGuru = readSheetDataFast(sheetGuru, 5);
    for (var g = 1; g < dataGuru.length; g++) {
      if (!dataGuru[g][0] && !dataGuru[g][2] && !dataGuru[g][3]) continue;
      guruList.push({
        ID_User: dataGuru[g][0],
        Nama_Lengkap: dataGuru[g][1],
        NIP: dataGuru[g][2],
        Identitas_Login: dataGuru[g][2],
        Username: dataGuru[g][3],
        Kata_Sandi: dataGuru[g][4],
        Peran: 'guru',
        Jabatan_Kelas: 'Guru Pengajar'
      });
    }
  }

  var allSiswaSheets = getAllSiswaSheetNames(ss);
  for (var s = 0; s < allSiswaSheets.length; s++) {
    var sheetName = allSiswaSheets[s];
    var sSheet = ss.getSheetByName(sheetName);
    if (!sSheet || sSheet.getLastRow() <= 1) continue;

    var defaultKelas = sheetName.replace('Siswa_', '').replace(/_/g, ' ');
    var dataSiswa = readSheetDataFast(sSheet, 6);
    var sHeaders = dataSiswa[0];
    var idxKelas = sHeaders.indexOf('Kelompok_Kelas');
    if (idxKelas === -1) idxKelas = sHeaders.indexOf('Kelas');
    if (idxKelas === -1) idxKelas = 3;
    var idxUser = sHeaders.indexOf('Username');
    if (idxUser === -1) idxUser = 4;
    var idxPass = sHeaders.indexOf('Kata_Sandi');
    if (idxPass === -1) idxPass = 5;

    for (var i = 1; i < dataSiswa.length; i++) {
      if (!dataSiswa[i][0] && !dataSiswa[i][2] && !dataSiswa[i][idxUser]) continue;
      siswaList.push({
        ID_User: dataSiswa[i][0],
        Nama_Lengkap: dataSiswa[i][1],
        NISN: dataSiswa[i][2],
        Identitas_Login: dataSiswa[i][2],
        Username: dataSiswa[i][idxUser],
        Kata_Sandi: dataSiswa[i][idxPass],
        Peran: 'siswa',
        Jabatan_Kelas: (dataSiswa[i][idxKelas] || defaultKelas).trim()
      });
    }
  }

  var result = { admin: adminList, guru: guruList, siswa: siswaList };
  putSafeLargeCache(cache, cacheKey, JSON.stringify(result), 21600);
  return result;
}

function buildGuruNipMapsFromList(guruList) {
  var byId = {};
  var byName = {};
  var list = Array.isArray(guruList) ? guruList : [];
  for (var g = 0; g < list.length; g++) {
    var item = list[g];
    if (!item) continue;
    var gIdKey = (item.ID_User || '').trim().toLowerCase();
    var gNameKey = (item.Nama_Lengkap || '').trim().toLowerCase();
    var gNipVal = (item.NIP || '').trim();
    if (gIdKey && gNipVal) byId[gIdKey] = gNipVal;
    if (gNameKey && gNipVal) byName[gNameKey] = gNipVal;
  }
  return { byId: byId, byName: byName };
}

function getCachedGuruNipMaps(ss) {
  var cache = CacheService.getScriptCache();
  var authVer = getAuthCacheVersion(cache);
  var nipCacheKey = 'GURU_NIP_MAP_V1_' + authVer;

  var cachedJson = cache.get(nipCacheKey);
  if (cachedJson) {
    try { return JSON.parse(cachedJson); } catch (e) {}
  }

  // Gunakan USERS_ALL cache bila sudah hangat, jika belum baca sheet Akun_Guru saja (hindari scan seluruh sheet siswa)
  var fullUsersJson = getSafeLargeCache(cache, 'USERS_ALL_V' + authVer);
  if (fullUsersJson) {
    try {
      var parsedUsers = JSON.parse(fullUsersJson);
      var mapsFromUsers = buildGuruNipMapsFromList(parsedUsers && parsedUsers.guru);
      try { cache.put(nipCacheKey, JSON.stringify(mapsFromUsers), 21600); } catch (e) {}
      return mapsFromUsers;
    } catch (e) {}
  }

  var guruOnlyList = [];
  var sheetGuru = ss.getSheetByName('Akun_Guru');
  if (sheetGuru && sheetGuru.getLastRow() > 1) {
    var dataGuru = readSheetDataFast(sheetGuru, 5);
    for (var g = 1; g < dataGuru.length; g++) {
      if (!dataGuru[g][0] && !dataGuru[g][3]) continue;
      guruOnlyList.push({
        ID_User: dataGuru[g][0],
        Nama_Lengkap: dataGuru[g][1],
        NIP: dataGuru[g][2]
      });
    }
  }

  var maps = buildGuruNipMapsFromList(guruOnlyList);
  try { cache.put(nipCacheKey, JSON.stringify(maps), 21600); } catch (e) {}
  return maps;
}

function buildScopedSoalLookupKeyServer(mapelName, kelasName, idSoal) {
  var m = String(mapelName || '').trim().replace(/\s+/g, ' ').toUpperCase();
  var rawK = String(kelasName || '').trim();
  var k = (!rawK || rawK.toLowerCase() === 'semua kelas' || rawK.toLowerCase() === 'all' || rawK === '-')
    ? ''
    : normalizeTingkatKelasSoal(rawK).replace(/\s+/g, ' ').toUpperCase();
  var id = String(idSoal || '').trim().toUpperCase();
  return m + '|' + k + '|' + id;
}

function resolveScopedSoalMetaServer(soalIndex, targetMapel, targetKelas, idSoal) {
  if (!soalIndex || !idSoal) return null;
  var cleanId = String(idSoal || '').trim().toUpperCase();
  var cleanMapel = String(targetMapel || '').trim();
  if (cleanMapel) {
    var exactKey = buildScopedSoalLookupKeyServer(cleanMapel, targetKelas, cleanId);
    if (soalIndex.byScoped && soalIndex.byScoped[exactKey]) {
      return soalIndex.byScoped[exactKey];
    }
    var mapelOnlyKey = buildScopedSoalLookupKeyServer(cleanMapel, '', cleanId);
    if (soalIndex.byMapel && soalIndex.byMapel[mapelOnlyKey]) {
      return soalIndex.byMapel[mapelOnlyKey];
    }
    return null;
  }
  return (soalIndex.byIdFallback && soalIndex.byIdFallback[cleanId]) ? soalIndex.byIdFallback[cleanId] : null;
}

function buildDetailEsaiHasilList(rawJawabanEsai, soalMetaIndex, targetMapel, targetKelas) {
  var list = [];
  try {
    var rawStr = String(rawJawabanEsai || '').trim();
    if (!rawStr || rawStr.charAt(0) !== '{') return list;
    var parsed = JSON.parse(rawStr);
    if (!parsed || typeof parsed !== 'object') return list;
    var keys = Object.keys(parsed);
    for (var i = 0; i < keys.length; i++) {
      var rawKey = String(keys[i] || '').trim();
      if (!rawKey) continue;
      var meta = resolveScopedSoalMetaServer(soalMetaIndex, targetMapel, targetKelas, rawKey);
      var ansRaw = parsed[keys[i]];
      var ansStr = (ansRaw !== undefined && ansRaw !== null) ? String(ansRaw).trim() : '';
      list.push({
        idSoal: rawKey,
        pertanyaan: meta ? meta.pertanyaan : '',
        jawaban: ansStr,
        hasGambar: !!(meta && meta.hasGambar),
        mapel: meta ? meta.mapel : '',
        kelas: meta ? meta.kelas : ''
      });
    }
  } catch (e) {}
  return list;
}

function buildSoalMetaIndexServer(allSoal) {
  var soalMetaIndex = { byScoped: {}, byMapel: {}, byIdFallback: {} };
  var list = Array.isArray(allSoal) ? allSoal : [];
  for (var sIdx = 0; sIdx < list.length; sIdx++) {
    var sObj = list[sIdx];
    if (!sObj) continue;
    var sIdKey = String(sObj.ID_Soal || '').trim().toUpperCase();
    if (!sIdKey) continue;
    var sMapelClean = String(sObj.Mata_Pelajaran || '').trim();
    var sKelasClean = normalizeTingkatKelasSoal(sObj.Tingkat_Kelas || '');
    var rawImg = String(sObj.Gambar_URL || '').trim();
    var metaItem = {
      pertanyaan: String(sObj.Pertanyaan || '').trim(),
      hasGambar: !!rawImg,
      gambarUrl: rawImg,
      mapel: sMapelClean,
      kelas: sKelasClean
    };
    var scopedKey = buildScopedSoalLookupKeyServer(sMapelClean, sKelasClean, sIdKey);
    var mapelKey = buildScopedSoalLookupKeyServer(sMapelClean, '', sIdKey);
    soalMetaIndex.byScoped[scopedKey] = metaItem;
    if (!soalMetaIndex.byMapel[mapelKey]) {
      soalMetaIndex.byMapel[mapelKey] = metaItem;
    }
    if (!soalMetaIndex.byIdFallback[sIdKey]) {
      soalMetaIndex.byIdFallback[sIdKey] = metaItem;
    }
  }
  return soalMetaIndex;
}

function getCachedAllHasil(ss) {
  var cache = CacheService.getScriptCache();
  var resultVer = getResultCacheVersion(cache);
  var masterVer = getMasterCacheVersion(cache);
  var examVer = getExamCacheVersion(cache);
  var authVer = getAuthCacheVersion(cache);
  var cacheKey = 'HASIL_ALL_V4_' + resultVer + '_M' + masterVer + '_E' + examVer + '_A' + authVer;

  var cachedJson = getSafeLargeCache(cache, cacheKey);
  if (cachedJson) {
    try { return JSON.parse(cachedJson); } catch (e) {}
  }

  var sheet = ss.getSheetByName('Hasil_Ujian');
  if (!sheet || sheet.getLastRow() <= 1) return [];

  var allUjian = getCachedAllUjian(ss);
  var ujianMetaMap = {};
  for (var u = 0; u < allUjian.length; u++) {
    var uId = (allUjian[u].ID_Ujian || '').trim();
    if (uId) {
      ujianMetaMap[uId] = {
        mapel: allUjian[u].Mata_Pelajaran || '',
        namaUjian: allUjian[u].Nama_Ujian || '',
        kelas: allUjian[u].Tingkat_Kelas || ''
      };
    }
  }

  var mapelIndex = buildMapelLookupIndexServer(getCachedAllMapel(ss));
  var guruNipMaps = getCachedGuruNipMaps(ss);
  var guruNipById = guruNipMaps.byId || {};
  var guruNipByName = guruNipMaps.byName || {};

  var data = readSheetDataFast(sheet, 8);
  var headers = data[0];
  var hasilList = [];

  for (var i = data.length - 1; i >= 1; i--) {
    if (!data[i][0] && !data[i][2]) continue;
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = data[i][j];
    }

    var nilaiTerkunci = hitungNilaiProporsionalTerbatas(null, 0, obj.Nilai_PG);
    obj.Nilai_PG = String(nilaiTerkunci);

    var uMeta = ujianMetaMap[(obj.ID_Ujian || '').trim()];
    obj.Mata_Pelajaran = uMeta ? uMeta.mapel : '';
    obj.Nama_Ujian = uMeta ? uMeta.namaUjian : '';
    obj.Tingkat_Kelas_Ujian = uMeta ? uMeta.kelas : '';

    var mapelInfo = uMeta ? findMapelInLookupIndexServer(mapelIndex, uMeta.mapel, obj.Kelas || uMeta.kelas) : null;
    var kkmVal = mapelInfo ? parseInt(normalizeMapelKKMValue(mapelInfo.KKM), 10) : DEFAULT_KKM_STANDAR;
    if (isNaN(kkmVal)) kkmVal = DEFAULT_KKM_STANDAR;
    obj.KKM = kkmVal;
    obj.Status_Kelulusan = (nilaiTerkunci >= kkmVal) ? 'Tuntas' : 'Belum Tuntas';

    var guruPengampu = '';
    var nipGuru = '';
    if (mapelInfo && !isMapelBelumDiampu(mapelInfo.ID_Guru, mapelInfo.Nama_Guru)) {
      guruPengampu = (mapelInfo.Nama_Guru || '').trim();
      var mGuruIdLow = (mapelInfo.ID_Guru || '').trim().toLowerCase();
      var mGuruNameLow = guruPengampu.toLowerCase();
      nipGuru = guruNipById[mGuruIdLow] || guruNipByName[mGuruNameLow] || '';
    }
    obj.Guru_Pengampu = guruPengampu;
    obj.NIP_Guru = nipGuru;

    hasilList.push(obj);
  }

  putSafeLargeCache(cache, cacheKey, JSON.stringify(hasilList), 21600);
  return hasilList;
}

// ==========================================
// HELPER PEMBENTUK DATA AWAL PORTAL (BUNDLED LOGIN DATA & CACHED)
// ==========================================

function buildAdminDashboardSummaryData(ss) {
  var cache = CacheService.getScriptCache();
  var summaryVerKey = 'ADMIN_SUMMARY_V' +
    getAuthCacheVersion(cache) + '_' +
    getMasterCacheVersion(cache) + '_' +
    getExamCacheVersion(cache) + '_' +
    getResultCacheVersion(cache);

  var cachedSummaryStr = cache.get(summaryVerKey);
  if (cachedSummaryStr) {
    try {
      var parsed = JSON.parse(cachedSummaryStr);
      parsed.pengaturan = readSystemSettingsMap(ss);
      return parsed;
    } catch (e) {}
  }

  var sheetAdmin = ss.getSheetByName('Akun_Admin');
  var totalAdmin = (sheetAdmin && sheetAdmin.getLastRow() > 1) ? (sheetAdmin.getLastRow() - 1) : 0;

  var sheetGuru = ss.getSheetByName('Akun_Guru');
  var totalGuru = (sheetGuru && sheetGuru.getLastRow() > 1) ? (sheetGuru.getLastRow() - 1) : 0;

  var allSiswaSheets = getAllSiswaSheetNames(ss);
  var totalSiswa = 0;
  for (var s = 0; s < allSiswaSheets.length; s++) {
    var sSheet = ss.getSheetByName(allSiswaSheets[s]);
    if (sSheet && sSheet.getLastRow() > 1) {
      totalSiswa += (sSheet.getLastRow() - 1);
    }
  }

  var allMapel = getCachedAllMapel(ss);
  var allSoal = getCachedAllSoal(ss);
  var allUjian = getCachedAllUjian(ss);
  var ujianAktif = 0;
  for (var u = 0; u < allUjian.length; u++) {
    if ((allUjian[u].Status_Aktif || '').trim() === 'Aktif') {
      ujianAktif++;
    }
  }

  var sheetHasil = ss.getSheetByName('Hasil_Ujian');
  var totalHasil = (sheetHasil && sheetHasil.getLastRow() > 1) ? (sheetHasil.getLastRow() - 1) : 0;

  var summaryPayload = {
    totalAdmin: totalAdmin,
    totalGuru: totalGuru,
    totalSiswa: totalSiswa,
    totalMapel: allMapel.length,
    totalSoal: allSoal.length,
    totalUjian: allUjian.length,
    ujianAktif: ujianAktif,
    totalHasil: totalHasil,
    pengaturan: readSystemSettingsMap(ss)
  };

  try {
    cache.put(summaryVerKey, JSON.stringify(summaryPayload), 21600);
  } catch (e) {}

  return summaryPayload;
}

function buildGuruKelasDanMapelData(ss, idGuru, namaGuru) {
  var cleanId = (idGuru || '').trim().toLowerCase();
  var cleanNama = (namaGuru || '').trim().toLowerCase();
  var cache = CacheService.getScriptCache();

  var siswaSumKey = 'SISWA_SUMMARY_V' + getAuthCacheVersion(cache);
  var siswaSummary = null;
  var cachedSiswaSumStr = cache.get(siswaSumKey);
  if (cachedSiswaSumStr) {
    try { siswaSummary = JSON.parse(cachedSiswaSumStr); } catch (e) {}
  }
  if (!siswaSummary) {
    siswaSummary = {};
    for (var c = 0; c < DAFTAR_KELAS_SISWA.length; c++) {
      var kName = DAFTAR_KELAS_SISWA[c];
      var sSheet = ss.getSheetByName(getSheetNameByKelas(kName));
      siswaSummary[kName] = (sSheet && sSheet.getLastRow() > 1) ? (sSheet.getLastRow() - 1) : 0;
    }
    try { cache.put(siswaSumKey, JSON.stringify(siswaSummary), 21600); } catch (e) {}
  }

  var cachedMapelBase = getCachedAllMapel(ss);
  var semuaMapel = [];
  var mapelDiampu = [];
  var kelasMapelCount = {};
  for (var d = 0; d < DAFTAR_KELAS_SISWA.length; d++) {
    kelasMapelCount[DAFTAR_KELAS_SISWA[d]] = 0;
  }

  for (var i = 0; i < cachedMapelBase.length; i++) {
    var src = cachedMapelBase[i];
    var obj = {
      ID_Mapel: src.ID_Mapel,
      Nama_Mapel: src.Nama_Mapel,
      Tingkat_Kelas: src.Tingkat_Kelas,
      ID_Guru: src.ID_Guru,
      Nama_Guru: src.Nama_Guru,
      Token_Mapel: src.Token_Mapel,
      KKM: normalizeMapelKKMValue(src.KKM),
      Status_Mapel: src.Status_Mapel,
      Acak_Soal: normalizeAcakSoalValue(src.Acak_Soal),
      Jumlah_Soal: src.Jumlah_Soal || 0
    };

    var rowIdGuru = (obj.ID_Guru || '').trim().toLowerCase();
    var rowNamaGuru = (obj.Nama_Guru || '').trim().toLowerCase();
    var belumDiampu = isMapelBelumDiampu(obj.ID_Guru, obj.Nama_Guru);

    if (belumDiampu) {
      obj.ID_Guru = '-';
      obj.Nama_Guru = 'Belum Diampu';
      obj.statusKlaim = 'unclaimed';
    } else if ((cleanId && cleanId !== '-' && rowIdGuru === cleanId) || (cleanNama && rowNamaGuru === cleanNama)) {
      obj.statusKlaim = 'mine';
    } else {
      obj.statusKlaim = 'other';
    }

    semuaMapel.push(obj);

    var tKelas = (obj.Tingkat_Kelas || '').trim();
    if (tKelas) {
      if (kelasMapelCount[tKelas] === undefined) kelasMapelCount[tKelas] = 0;
      kelasMapelCount[tKelas]++;
    }

    if (obj.statusKlaim === 'mine') {
      mapelDiampu.push(obj);
    }
  }

  var kelompokPaket = [
    { id: 'paket-a', nama: 'Paket A', jenjang: 'Setara SD / MI', kelas: ['Kelas 4', 'Kelas 5', 'Kelas 6'] },
    { id: 'paket-b', nama: 'Paket B', jenjang: 'Setara SMP / MTs', kelas: ['Kelas 7', 'Kelas 8', 'Kelas 9'] },
    { id: 'paket-c', nama: 'Paket C', jenjang: 'Setara SMA / MA', kelas: ['Kelas 10', 'Kelas 11', 'Kelas 12'] }
  ];

  return {
    daftarKelas: DAFTAR_KELAS_SISWA,
    kelompokPaket: kelompokPaket,
    semuaMapel: semuaMapel,
    mapelDiampu: mapelDiampu,
    kelasMapelCount: kelasMapelCount,
    siswaSummary: siswaSummary
  };
}

function buildMapelKelasList(ss, kelasSiswa) {
  var normKelas = normalizeTingkatKelasSoal(kelasSiswa);
  var normKelasLower = normKelas.toLowerCase();
  var cache = CacheService.getScriptCache();
  var masterVer = getMasterCacheVersion(cache);
  var examVer = getExamCacheVersion(cache);
  var mapelKelasKey = 'SISWA_MAPEL_KELAS_V' + masterVer + '_E' + examVer + '_' + Utilities.base64EncodeWebSafe(normKelasLower || 'all');

  var cachedStr = cache.get(mapelKelasKey);
  if (cachedStr) {
    try { return JSON.parse(cachedStr); } catch (e) {}
  }

  var allMapel = getCachedAllMapel(ss);
  var result = [];

  for (var i = 0; i < allMapel.length; i++) {
    var m = allMapel[i];
    var mKelasLower = normalizeTingkatKelasSoal(m.Tingkat_Kelas).toLowerCase();
    if (!normKelasLower || normKelasLower === 'all' || mKelasLower === normKelasLower) {
      result.push({
        ID_Mapel: m.ID_Mapel,
        Nama_Mapel: (m.Nama_Mapel || '').trim(),
        Tingkat_Kelas: normalizeTingkatKelasSoal(m.Tingkat_Kelas),
        Nama_Guru: m.Nama_Guru || 'Belum Diampu',
        KKM: normalizeMapelKKMValue(m.KKM),
        Status_Mapel: m.Status_Mapel || 'Ready',
        Acak_Soal: normalizeAcakSoalValue(m.Acak_Soal),
        Jumlah_Soal: m.Jumlah_Soal || 0
      });
    }
  }

  result.sort(function(a, b) {
    return String(a.Nama_Mapel || '').localeCompare(String(b.Nama_Mapel || ''));
  });

  try {
    cache.put(mapelKelasKey, JSON.stringify(result), 21600);
  } catch (e) {}

  return result;
}

function buildUjianAktifList(ss, kelasSiswa) {
  var normKelas = (kelasSiswa || 'ALL').trim();
  var cache = CacheService.getScriptCache();
  var examVer = getExamCacheVersion(cache);
  var activeListKey = 'UJIAN_AKTIF_SCHED_V' + examVer + '_' + Utilities.base64EncodeWebSafe(normKelas.toLowerCase());

  var cachedListStr = cache.get(activeListKey);
  if (cachedListStr) {
    try { return JSON.parse(cachedListStr); } catch (e) {}
  }

  var allUjian = getCachedAllUjian(ss);
  var ujianList = [];

  for (var i = 0; i < allUjian.length; i++) {
    var obj = allUjian[i];
    if (obj.Status_Aktif === 'Aktif') {
      var examKelas = (obj.Tingkat_Kelas || 'Semua Kelas').trim();
      if (!kelasSiswa || kelasSiswa === 'ALL' || examKelas === 'Semua Kelas' || examKelas.toLowerCase() === kelasSiswa.trim().toLowerCase()) {
        ujianList.push(obj);
      }
    }
  }

  try {
    cache.put(activeListKey, JSON.stringify(ujianList), 21600);
  } catch (e) {}

  return ujianList;
}

// ==========================================
// API AUTENTIKASI, REGISTRASI & KELOMPOK KELAS
// ==========================================

function registerUser(payloadStr) {
  try {
    var payload = JSON.parse(payloadStr);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    var sysConfig = readSystemSettingsMap(ss);
    if ((sysConfig.Izinkan_Registrasi || 'Aktif').toLowerCase() === 'nonaktif') {
      return JSON.stringify({
        status: 'error',
        message: 'Pendaftaran akun baru mandiri sedang ditutup oleh Administrator sekolah.'
      });
    }

    var requiredPin = (sysConfig.PIN_Registrasi || '').trim();
    var inputPin = (payload.pinRegistrasi || '').trim();
    if (requiredPin !== '' && inputPin !== requiredPin) {
      return JSON.stringify({
        status: 'error',
        message: 'Kode PIN Registrasi Sekolah tidak valid! Hubungi Admin PKBM.'
      });
    }

    var namaLengkap = (payload.namaLengkap || '').trim();
    var nomorInduk = (payload.nisn || payload.nip || payload.identifier || '').trim();
    var rawUsername = (payload.username || '').trim();
    var username = rawUsername.toLowerCase();
    var passcode = (payload.passcode || '').trim();
    var role = (payload.role || 'siswa').trim().toLowerCase();
    var kelas = (role === 'siswa') ? (payload.kelas || '').trim() : '-';

    if (role === 'guru') {
      if (!namaLengkap || !username || !passcode) {
        return JSON.stringify({
          status: 'error',
          message: 'Nama Lengkap, Username, dan Kata Sandi wajib diisi!'
        });
      }
      if (!nomorInduk) {
        nomorInduk = '-';
      }
    } else {
      if (!namaLengkap || !nomorInduk || !username || !passcode) {
        return JSON.stringify({
          status: 'error',
          message: 'Nama Lengkap, NISN, Username, dan Kata Sandi wajib diisi!'
        });
      }
    }

    if (/\s/.test(rawUsername)) {
      return JSON.stringify({
        status: 'error',
        message: 'Username tidak boleh mengandung spasi! Gunakan huruf dan angka tanpa spasi.'
      });
    }

    if (role === 'admin') {
      return JSON.stringify({ status: 'error', message: 'Akun Admin hanya dapat ditambahkan melalui Dashboard Admin!' });
    }

    if (role === 'guru') {
      var sheetGuru = ss.getSheetByName('Akun_Guru');
      var headerGuru = ['ID_Guru', 'Nama_Lengkap', 'NIP', 'Username', 'Kata_Sandi'];
      if (!sheetGuru) {
        sheetGuru = ss.insertSheet('Akun_Guru');
        sheetGuru.getRange(1, 1, 1, headerGuru.length).setValues([headerGuru]);
        formatNewHeaderRow(sheetGuru, headerGuru.length);
      }

      var guruData = readSheetDataFast(sheetGuru, 5);
      for (var g = 1; g < guruData.length; g++) {
        var dbGuruNip = (guruData[g][2] || '').trim().toLowerCase();
        var dbGuruUsername = (guruData[g][3] || '').trim().toLowerCase();
        if (dbGuruUsername === username) {
          return JSON.stringify({ status: 'error', message: 'Username "' + username + '" sudah digunakan oleh Guru lain! Silakan pilih Username lain.' });
        }
        if (nomorInduk !== '-' && dbGuruNip !== '' && dbGuruNip !== '-' && dbGuruNip === nomorInduk.toLowerCase()) {
          return JSON.stringify({ status: 'error', message: 'NIP (' + nomorInduk + ') sudah terdaftar sebagai Guru! Silakan masuk menggunakan Username Anda.' });
        }
      }

      var newGuruId = generateSequentialID('Akun_Guru', 'GURU');
      var rowGuru = [newGuruId, namaLengkap, nomorInduk, username, passcode];
      sheetGuru.appendRow(rowGuru);
      formatNewAppendedRow(sheetGuru, sheetGuru.getLastRow(), headerGuru.length);
      SpreadsheetApp.flush();
      clearAuthCache();
      clearMasterCache();

      return JSON.stringify({
        status: 'success',
        message: 'Pendaftaran akun guru berhasil! Gunakan Username "' + username + '" saat masuk.',
        data: {
          ID_Akun: newGuruId,
          ID_Guru: newGuruId,
          Nama_Lengkap: namaLengkap,
          NIP: nomorInduk,
          Username: username,
          Identitas_Login: username,
          Peran: 'guru',
          Kelas: '-'
        },
        initialGuruData: buildGuruKelasDanMapelData(ss, newGuruId, namaLengkap)
      });
    }

    if (!kelas) {
      return JSON.stringify({ status: 'error', message: 'Silakan pilih Kelompok Kelas Anda terlebih dahulu!' });
    }

    var dupUserMatches = ss.createTextFinder(username).matchEntireCell(true).matchCase(false).findAll();
    for (var uIdx = 0; uIdx < dupUserMatches.length; uIdx++) {
      var uRange = dupUserMatches[uIdx];
      var uSheet = uRange.getSheet();
      var uSheetName = uSheet.getName();
      if (uSheetName.indexOf('Siswa_Kelas_') === 0 && uRange.getRow() > 1) {
        var uHeaders = uSheet.getRange(1, 1, 1, 6).getDisplayValues()[0];
        var uColPos = uHeaders.indexOf('Username');
        if (uColPos === -1) uColPos = 4;
        if (uRange.getColumn() === (uColPos + 1)) {
          return JSON.stringify({ status: 'error', message: 'Username "' + username + '" sudah digunakan oleh siswa lain! Silakan pilih Username lain.' });
        }
      }
    }

    var dupNisnMatches = ss.createTextFinder(nomorInduk).matchEntireCell(true).matchCase(false).findAll();
    for (var m = 0; m < dupNisnMatches.length; m++) {
      var mRange = dupNisnMatches[m];
      var mSheetName = mRange.getSheet().getName();
      if (mSheetName.indexOf('Siswa_Kelas_') === 0 && mRange.getColumn() === 3 && mRange.getRow() > 1) {
        var kelasTerdaftar = mSheetName.replace('Siswa_', '').replace(/_/g, ' ');
        return JSON.stringify({ status: 'error', message: 'NISN (' + nomorInduk + ') sudah terdaftar pada ' + kelasTerdaftar + '! Silakan masuk menggunakan Username Anda.' });
      }
    }

    var targetSheetName = getSheetNameByKelas(kelas);
    var sheetSiswaKelas = ss.getSheetByName(targetSheetName);
    var headerSiswaKelas = ['ID_Siswa', 'Nama_Lengkap', 'NISN', 'Kelompok_Kelas', 'Username', 'Kata_Sandi'];
    if (!sheetSiswaKelas) {
      sheetSiswaKelas = ss.insertSheet(targetSheetName);
      sheetSiswaKelas.getRange(1, 1, 1, headerSiswaKelas.length).setValues([headerSiswaKelas]);
      formatNewHeaderRow(sheetSiswaKelas, headerSiswaKelas.length);
    }

    var newSiswaId = generateSequentialID(targetSheetName, 'SISWA');
    var rowSiswa = [newSiswaId, namaLengkap, nomorInduk, kelas, username, passcode];

    sheetSiswaKelas.appendRow(rowSiswa);
    formatNewAppendedRow(sheetSiswaKelas, sheetSiswaKelas.getLastRow(), headerSiswaKelas.length);
    SpreadsheetApp.flush();
    clearAuthCache();
    clearMasterCache();

    return JSON.stringify({
      status: 'success',
      message: 'Pendaftaran akun siswa berhasil! Gunakan Username "' + username + '" saat masuk.',
      data: {
        ID_Akun: newSiswaId,
        ID_Siswa: newSiswaId,
        Nama_Lengkap: namaLengkap,
        NISN: nomorInduk,
        Username: username,
        Identitas_Login: username,
        Peran: 'siswa',
        Kelas: kelas
      },
      initialUjianAktif: buildUjianAktifList(ss, kelas),
      initialMapelKelas: buildMapelKelasList(ss, kelas)
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

// Autentikasi Login Cepat & Bundled Master Data (Single Round-Trip)
function loginUser(payloadStr) {
  try {
    var payload = JSON.parse(payloadStr);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var identifierRaw = (payload.username || payload.identifier || '').trim();
    var identifierInput = identifierRaw.toLowerCase();
    var passcodeInput = (payload.passcode || '').trim();
    var role = (payload.role || 'siswa').trim().toLowerCase();

    if (!identifierInput || !passcodeInput) {
      var msgKosong = (role === 'admin')
        ? 'Email/Username dan kata sandi wajib diisi!'
        : 'Username dan kata sandi wajib diisi!';
      return JSON.stringify({ status: 'error', message: msgKosong });
    }

    var cache = CacheService.getScriptCache();
    var cacheVer = getAuthCacheVersion(cache);
    var userCacheKey = buildAuthCacheKey(cacheVer, role, identifierInput);
    var nowServerWib = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');

    var cachedAccountStr = cache.get(userCacheKey);
    if (cachedAccountStr) {
      var cachedAcc = JSON.parse(cachedAccountStr);
      if (cachedAcc.passcode !== passcodeInput) {
        return JSON.stringify({
          status: 'error',
          message: role === 'admin'
            ? 'Kata sandi Administrator yang Anda masukkan salah!'
            : 'Kata sandi yang Anda masukkan salah!'
        });
      }

      var fastResp = {
        status: 'success',
        serverTimeWib: nowServerWib,
        data: cachedAcc.profile
      };
      if (role === 'admin') {
        fastResp.initialAdminSummary = buildAdminDashboardSummaryData(ss);
        fastResp.initialMasterMapel = getCachedAllMapel(ss);
        fastResp.initialAdminHasil = buildAdminInitialHasilPayload(ss);
      } else if (role === 'guru') {
        fastResp.initialGuruData = buildGuruKelasDanMapelData(ss, cachedAcc.profile.ID_Guru, cachedAcc.profile.Nama_Lengkap);
      } else {
        fastResp.initialUjianAktif = buildUjianAktifList(ss, cachedAcc.profile.Kelas);
        fastResp.initialMapelKelas = buildMapelKelasList(ss, cachedAcc.profile.Kelas);
      }
      return JSON.stringify(fastResp);
    }

    if (role === 'admin') {
      var sheetAdmin = ss.getSheetByName('Akun_Admin');
      if (sheetAdmin && sheetAdmin.getLastRow() > 1) {
        var dataAdmin = readSheetDataFast(sheetAdmin, 5);
        for (var a = 1; a < dataAdmin.length; a++) {
          var dbAdminLogin = (dataAdmin[a][2] || '').trim().toLowerCase();
          var dbAdminPass = (dataAdmin[a][3] || '').trim();

          if (dbAdminLogin === identifierInput) {
            var adminProfile = {
              ID_Akun: dataAdmin[a][0],
              ID_Admin: dataAdmin[a][0],
              Nama_Lengkap: dataAdmin[a][1],
              Identitas_Login: dataAdmin[a][2],
              Peran: 'admin',
              Jabatan: dataAdmin[a][4] || 'Super Admin',
              Kelas: '-'
            };
            cache.put(userCacheKey, JSON.stringify({ passcode: dbAdminPass, profile: adminProfile }), 21600);

            if (dbAdminPass !== passcodeInput) {
              return JSON.stringify({ status: 'error', message: 'Kata sandi Administrator yang Anda masukkan salah!' });
            }
            return JSON.stringify({
              status: 'success',
              serverTimeWib: nowServerWib,
              data: adminProfile,
              initialAdminSummary: buildAdminDashboardSummaryData(ss),
              initialMasterMapel: getCachedAllMapel(ss),
              initialAdminHasil: buildAdminInitialHasilPayload(ss)
            });
          }
        }
        return JSON.stringify({ status: 'error', message: 'Akun Administrator tidak ditemukan di sheet Akun_Admin!' });
      }

      if (identifierInput === 'admin@assolahiyah.sch.id' && passcodeInput === 'admin123') {
        var defaultAdmin = {
          ID_Akun: 'ADMIN-0001',
          ID_Admin: 'ADMIN-0001',
          Nama_Lengkap: 'Administrator PKBM',
          Identitas_Login: 'admin@assolahiyah.sch.id',
          Peran: 'admin',
          Jabatan: 'Super Admin',
          Kelas: '-'
        };
        return JSON.stringify({
          status: 'success',
          serverTimeWib: nowServerWib,
          data: defaultAdmin,
          initialAdminSummary: buildAdminDashboardSummaryData(ss),
          initialMasterMapel: getCachedAllMapel(ss),
          initialAdminHasil: buildAdminInitialHasilPayload(ss)
        });
      }
      return JSON.stringify({ status: 'error', message: 'Email/Username atau Kata Sandi Admin tidak valid!' });
    }

    if (role === 'guru') {
      var sheetGuru = ss.getSheetByName('Akun_Guru');
      if (sheetGuru && sheetGuru.getLastRow() > 1) {
        var dataGuru = readSheetDataFast(sheetGuru, 5);
        for (var g = 1; g < dataGuru.length; g++) {
          var dbGuruNip = (dataGuru[g][2] || '').trim();
          var dbGuruUsername = (dataGuru[g][3] || '').trim().toLowerCase();
          var dbGuruPass = (dataGuru[g][4] || '').trim();

          if (dbGuruUsername === identifierInput) {
            var guruProfile = {
              ID_Akun: dataGuru[g][0],
              ID_Guru: dataGuru[g][0],
              Nama_Lengkap: dataGuru[g][1],
              NIP: dbGuruNip,
              Username: dataGuru[g][3],
              Identitas_Login: dataGuru[g][3],
              Peran: 'guru',
              Kelas: '-'
            };
            cache.put(userCacheKey, JSON.stringify({ passcode: dbGuruPass, profile: guruProfile }), 21600);

            if (dbGuruPass !== passcodeInput) {
              return JSON.stringify({ status: 'error', message: 'Kata sandi yang Anda masukkan salah!' });
            }
            return JSON.stringify({
              status: 'success',
              serverTimeWib: nowServerWib,
              data: guruProfile,
              initialGuruData: buildGuruKelasDanMapelData(ss, guruProfile.ID_Guru, guruProfile.Nama_Lengkap)
            });
          }
        }
      }

      return JSON.stringify({
        status: 'error',
        message: 'Username Guru "' + identifierRaw + '" tidak ditemukan! Guru wajib masuk menggunakan Username terdaftar.'
      });
    }

    var matches = ss.createTextFinder(identifierRaw)
      .matchEntireCell(true)
      .matchCase(false)
      .findAll();

    for (var m = 0; m < matches.length; m++) {
      var matchRange = matches[m];
      var matchSheet = matchRange.getSheet();
      var sheetName = matchSheet.getName();

      if (sheetName.indexOf('Siswa_Kelas_') === 0 && matchRange.getRow() > 1) {
        var sheetHeaders = matchSheet.getRange(1, 1, 1, 6).getDisplayValues()[0];
        var userColIdx = sheetHeaders.indexOf('Username');
        if (userColIdx === -1) userColIdx = 4;
        var kelasColIdx = sheetHeaders.indexOf('Kelompok_Kelas');
        if (kelasColIdx === -1) kelasColIdx = sheetHeaders.indexOf('Kelas');
        if (kelasColIdx === -1) kelasColIdx = 3;
        var passColIdx = sheetHeaders.indexOf('Kata_Sandi');
        if (passColIdx === -1) passColIdx = 5;

        if (matchRange.getColumn() === (userColIdx + 1)) {
          var rowValues = matchSheet.getRange(matchRange.getRow(), 1, 1, 6).getDisplayValues()[0];
          var dbSiswaNisn = (rowValues[2] || '').trim();
          var dbSiswaUsername = (rowValues[userColIdx] || '').trim().toLowerCase();
          var dbSiswaPass = (rowValues[passColIdx] || '').trim();

          if (dbSiswaUsername === identifierInput) {
            var kelasSiswa = (rowValues[kelasColIdx] || sheetName.replace('Siswa_', '').replace(/_/g, ' ')).trim();
            var siswaProfile = {
              ID_Akun: rowValues[0],
              ID_Siswa: rowValues[0],
              Nama_Lengkap: rowValues[1],
              NISN: dbSiswaNisn,
              Username: rowValues[userColIdx],
              Identitas_Login: rowValues[userColIdx],
              Peran: 'siswa',
              Kelas: kelasSiswa
            };
            cache.put(userCacheKey, JSON.stringify({ passcode: dbSiswaPass, profile: siswaProfile }), 21600);

            if (dbSiswaPass !== passcodeInput) {
              return JSON.stringify({ status: 'error', message: 'Kata sandi yang Anda masukkan salah!' });
            }

            return JSON.stringify({
              status: 'success',
              serverTimeWib: nowServerWib,
              data: siswaProfile,
              initialUjianAktif: buildUjianAktifList(ss, kelasSiswa),
              initialMapelKelas: buildMapelKelasList(ss, kelasSiswa)
            });
          }
        }
      }
    }

    return JSON.stringify({
      status: 'error',
      message: 'Username Siswa "' + identifierRaw + '" tidak ditemukan! Siswa wajib masuk menggunakan Username terdaftar.'
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

// Mengambil Daftar Siswa (Mendukung Paginasi & Search Backend serta Kompatibilitas Mundur)
function getSiswaByKelas(param) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var allUsers = getCachedAllUsers(ss);
    var rawSiswa = allUsers.siswa || [];

    var isPaginated = false;
    var kelasFilter = 'ALL';
    var searchQuery = '';
    var page = 1;
    var limit = 20;

    if (param && typeof param === 'string' && param.trim().indexOf('{') === 0) {
      var req = JSON.parse(param);
      isPaginated = true;
      kelasFilter = (req.kelas || 'ALL').trim();
      searchQuery = (req.search || '').trim().toLowerCase();
      page = req.page || 1;
      limit = req.limit || 20;
    } else if (param) {
      kelasFilter = String(param).trim();
    }

    var siswaList = [];
    var grouped = {};
    var summary = {};

    for (var i = 0; i < rawSiswa.length; i++) {
      var u = rawSiswa[i];
      var kelasSiswa = (u.Jabatan_Kelas || '').trim();
      if (!summary[kelasSiswa]) summary[kelasSiswa] = 0;
      summary[kelasSiswa]++;

      if (kelasFilter && kelasFilter !== 'ALL' && kelasSiswa.toLowerCase() !== kelasFilter.toLowerCase()) {
        continue;
      }

      if (searchQuery) {
        var matchNama = (u.Nama_Lengkap || '').toLowerCase().indexOf(searchQuery) !== -1;
        var matchNisn = (u.NISN || '').toLowerCase().indexOf(searchQuery) !== -1;
        var matchUser = (u.Username || '').toLowerCase().indexOf(searchQuery) !== -1;
        if (!matchNama && !matchNisn && !matchUser) continue;
      }

      var obj = {
        ID_Siswa: u.ID_User,
        ID_Akun: u.ID_User,
        Nama_Lengkap: u.Nama_Lengkap,
        NISN: u.NISN || u.Identitas_Login,
        Username: u.Username,
        Kata_Sandi: u.Kata_Sandi || '',
        Identitas_Login: u.NISN || u.Identitas_Login,
        Peran: 'siswa',
        Kelas: kelasSiswa
      };
      siswaList.push(obj);

      if (!isPaginated) {
        if (!grouped[kelasSiswa]) grouped[kelasSiswa] = [];
        grouped[kelasSiswa].push(obj);
      }
    }

    if (isPaginated) {
      var paged = paginateArrayResult(siswaList, page, limit);
      return JSON.stringify({
        status: 'success',
        data: paged.items,
        pagination: paged.pagination,
        summary: summary
      });
    }

    return JSON.stringify({
      status: 'success',
      data: siswaList,
      grouped: grouped,
      summary: summary
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

// ==========================================
// API SUPER ADMIN: KENDALI PENUH SISTEM WEB APP (CACHED + PAGINATED)
// ==========================================

function getAdminDashboardSummary() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var summaryData = buildAdminDashboardSummaryData(ss);
    return JSON.stringify({
      status: 'success',
      data: summaryData
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function getAllUsersForAdmin() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var allUsers = getCachedAllUsers(ss);
    return JSON.stringify({
      status: 'success',
      data: allUsers
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function getPaginatedUsersForAdmin(payloadStr) {
  try {
    var req = payloadStr ? JSON.parse(payloadStr) : {};
    var roleTab = (req.role || 'siswa').trim().toLowerCase();
    var kelasFilter = (req.kelas || 'ALL').trim();
    var searchQ = (req.search || '').trim().toLowerCase();
    var page = req.page || 1;
    var limit = req.limit || 15;

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var allUsers = getCachedAllUsers(ss);
    var rawList = allUsers[roleTab] || [];

    var filtered = [];
    for (var i = 0; i < rawList.length; i++) {
      var u = rawList[i];
      if (roleTab === 'siswa' && kelasFilter !== 'ALL' && (u.Jabatan_Kelas || '').toLowerCase() !== kelasFilter.toLowerCase()) {
        continue;
      }
      if (searchQ) {
        var matchNama = (u.Nama_Lengkap || '').toLowerCase().indexOf(searchQ) !== -1;
        var matchInduk = (u.NISN || u.NIP || u.Identitas_Login || '').toLowerCase().indexOf(searchQ) !== -1;
        var matchUser = (u.Username || '').toLowerCase().indexOf(searchQ) !== -1;
        var matchId = (u.ID_User || '').toLowerCase().indexOf(searchQ) !== -1;
        if (!matchNama && !matchInduk && !matchUser && !matchId) continue;
      }
      filtered.push(u);
    }

    var paged = paginateArrayResult(filtered, page, limit);
    return JSON.stringify({
      status: 'success',
      data: paged.items,
      pagination: paged.pagination,
      counts: {
        admin: (allUsers.admin || []).length,
        guru: (allUsers.guru || []).length,
        siswa: (allUsers.siswa || []).length
      }
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function simpanUserAdmin(payloadStr) {
  try {
    var payload = JSON.parse(payloadStr);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    var isEdit = !!payload.isEdit;
    var oldId = (payload.oldId || '').trim();
    var oldKelas = (payload.oldKelas || '').trim();
    var role = (payload.role || 'siswa').trim().toLowerCase();
    var namaLengkap = (payload.namaLengkap || '').trim();
    var identifier = (payload.nisn || payload.nip || payload.identifier || '').trim();
    var rawUsername = (payload.username || '').trim();
    var username = rawUsername.toLowerCase();
    var passcode = (payload.passcode || '').trim();
    var kelasJabatan = (payload.kelasJabatan || '').trim();

    if (role === 'guru' && !identifier) {
      identifier = '-';
    }

    if (!namaLengkap || !identifier || !passcode) {
      return JSON.stringify({ status: 'error', message: 'Nama Lengkap, Nomor Induk/Identitas, dan Kata Sandi wajib diisi!' });
    }

    if (role !== 'admin') {
      if (!username) {
        return JSON.stringify({ status: 'error', message: 'Username wajib diisi untuk akun Guru dan Siswa!' });
      }
      if (/\s/.test(rawUsername)) {
        return JSON.stringify({ status: 'error', message: 'Username tidak boleh mengandung spasi!' });
      }
    }

    if (role === 'admin') {
      var sheetAdmin = ss.getSheetByName('Akun_Admin');
      var headerAdmin = ['ID_Admin', 'Nama_Lengkap', 'Identitas_Login', 'Kata_Sandi', 'Jabatan'];
      if (!sheetAdmin) {
        sheetAdmin = ss.insertSheet('Akun_Admin');
        sheetAdmin.getRange(1, 1, 1, headerAdmin.length).setValues([headerAdmin]);
        formatNewHeaderRow(sheetAdmin, headerAdmin.length);
      }
      var jabatan = kelasJabatan || 'Administrator';
      var dataAdmin = readSheetDataFast(sheetAdmin, 5);

      if (isEdit && oldId) {
        for (var a = 1; a < dataAdmin.length; a++) {
          if (dataAdmin[a][0] === oldId) {
            sheetAdmin.getRange(a + 1, 1, 1, 5).setValues([[oldId, namaLengkap, identifier, passcode, jabatan]]);
            formatNewAppendedRow(sheetAdmin, a + 1, 5);
            SpreadsheetApp.flush();
            clearAuthCache();
            clearMasterCache();
            return JSON.stringify({
              status: 'success',
              message: 'Data Administrator berhasil diperbarui!',
              data: { ID_User: oldId, Nama_Lengkap: namaLengkap, Identitas_Login: identifier, Username: identifier, Kata_Sandi: passcode, Peran: 'admin', Jabatan_Kelas: jabatan }
            });
          }
        }
      }

      var newAdminId = generateSequentialID('Akun_Admin', 'ADMIN');
      sheetAdmin.appendRow([newAdminId, namaLengkap, identifier, passcode, jabatan]);
      formatNewAppendedRow(sheetAdmin, sheetAdmin.getLastRow(), 5);
      SpreadsheetApp.flush();
      clearAuthCache();
      clearMasterCache();
      return JSON.stringify({
        status: 'success',
        message: 'Akun Administrator baru berhasil ditambahkan!',
        data: { ID_User: newAdminId, Nama_Lengkap: namaLengkap, Identitas_Login: identifier, Username: identifier, Kata_Sandi: passcode, Peran: 'admin', Jabatan_Kelas: jabatan }
      });
    }

    if (role === 'guru') {
      var sheetGuru = ss.getSheetByName('Akun_Guru');
      var headerGuru = ['ID_Guru', 'Nama_Lengkap', 'NIP', 'Username', 'Kata_Sandi'];
      if (!sheetGuru) {
        sheetGuru = ss.insertSheet('Akun_Guru');
        sheetGuru.getRange(1, 1, 1, headerGuru.length).setValues([headerGuru]);
        formatNewHeaderRow(sheetGuru, headerGuru.length);
      }
      var dataGuru = readSheetDataFast(sheetGuru, 5);

      for (var ug = 1; ug < dataGuru.length; ug++) {
        if (isEdit && dataGuru[ug][0] === oldId) continue;
        if ((dataGuru[ug][3] || '').trim().toLowerCase() === username) {
          return JSON.stringify({ status: 'error', message: 'Username "' + username + '" sudah digunakan oleh Guru lain!' });
        }
      }

      if (isEdit && oldId) {
        for (var g = 1; g < dataGuru.length; g++) {
          if (dataGuru[g][0] === oldId) {
            sheetGuru.getRange(g + 1, 1, 1, 5).setValues([[oldId, namaLengkap, identifier, username, passcode]]);
            formatNewAppendedRow(sheetGuru, g + 1, 5);
            SpreadsheetApp.flush();
            clearAuthCache();
            clearMasterCache();
            return JSON.stringify({
              status: 'success',
              message: 'Data Guru berhasil diperbarui!',
              data: { ID_User: oldId, Nama_Lengkap: namaLengkap, NIP: identifier, Identitas_Login: identifier, Username: username, Kata_Sandi: passcode, Peran: 'guru', Jabatan_Kelas: 'Guru Pengajar' }
            });
          }
        }
      }

      var newGuruId = generateSequentialID('Akun_Guru', 'GURU');
      sheetGuru.appendRow([newGuruId, namaLengkap, identifier, username, passcode]);
      formatNewAppendedRow(sheetGuru, sheetGuru.getLastRow(), 5);
      SpreadsheetApp.flush();
      clearAuthCache();
      clearMasterCache();
      return JSON.stringify({
        status: 'success',
        message: 'Akun Guru baru berhasil ditambahkan!',
        data: { ID_User: newGuruId, Nama_Lengkap: namaLengkap, NIP: identifier, Identitas_Login: identifier, Username: username, Kata_Sandi: passcode, Peran: 'guru', Jabatan_Kelas: 'Guru Pengajar' }
      });
    }

    var targetKelas = kelasJabatan || 'Kelas 12';
    var targetSheetName = getSheetNameByKelas(targetKelas);
    var headerSiswa = ['ID_Siswa', 'Nama_Lengkap', 'NISN', 'Kelompok_Kelas', 'Username', 'Kata_Sandi'];

    var dupMatches = ss.createTextFinder(username).matchEntireCell(true).matchCase(false).findAll();
    for (var dm = 0; dm < dupMatches.length; dm++) {
      var mRange = dupMatches[dm];
      var mSheet = mRange.getSheet();
      var mSheetName = mSheet.getName();
      if (mSheetName.indexOf('Siswa_Kelas_') === 0 && mRange.getRow() > 1) {
        var mHeaders = mSheet.getRange(1, 1, 1, 6).getDisplayValues()[0];
        var mUserCol = mHeaders.indexOf('Username');
        if (mUserCol === -1) mUserCol = 4;
        if (mRange.getColumn() === (mUserCol + 1)) {
          var existingRowId = mSheet.getRange(mRange.getRow(), 1).getDisplayValue();
          var existingRowKelas = mSheetName.replace('Siswa_', '').replace(/_/g, ' ');
          if (!(isEdit && existingRowId === oldId && existingRowKelas === oldKelas)) {
            return JSON.stringify({ status: 'error', message: 'Username "' + username + '" sudah digunakan oleh siswa lain!' });
          }
        }
      }
    }

    if (isEdit && oldId && oldKelas) {
      var oldSheetName = getSheetNameByKelas(oldKelas);
      var oldSheet = ss.getSheetByName(oldSheetName);

      if (oldSheetName === targetSheetName && oldSheet && oldSheet.getLastRow() > 1) {
        var oldData = readSheetDataFast(oldSheet, 6);
        for (var r = 1; r < oldData.length; r++) {
          if (oldData[r][0] === oldId) {
            oldSheet.getRange(r + 1, 1, 1, 6).setValues([[oldId, namaLengkap, identifier, targetKelas, username, passcode]]);
            formatNewAppendedRow(oldSheet, r + 1, 6);
            SpreadsheetApp.flush();
            clearAuthCache();
            clearMasterCache();
            return JSON.stringify({
              status: 'success',
              message: 'Data Siswa berhasil diperbarui!',
              data: { ID_User: oldId, Nama_Lengkap: namaLengkap, NISN: identifier, Identitas_Login: identifier, Username: username, Kata_Sandi: passcode, Peran: 'siswa', Jabatan_Kelas: targetKelas }
            });
          }
        }
      } else if (oldSheet && oldSheet.getLastRow() > 1) {
        var oldRows = readSheetDataFast(oldSheet, 6);
        for (var delIdx = 1; delIdx < oldRows.length; delIdx++) {
          if (oldRows[delIdx][0] === oldId) {
            oldSheet.deleteRow(delIdx + 1);
            break;
          }
        }
      }
    }

    var destSheet = ss.getSheetByName(targetSheetName);
    if (!destSheet) {
      destSheet = ss.insertSheet(targetSheetName);
      destSheet.getRange(1, 1, 1, headerSiswa.length).setValues([headerSiswa]);
      formatNewHeaderRow(destSheet, headerSiswa.length);
    }

    var newSiswaId = generateSequentialID(targetSheetName, 'SISWA');
    destSheet.appendRow([newSiswaId, namaLengkap, identifier, targetKelas, username, passcode]);
    formatNewAppendedRow(destSheet, destSheet.getLastRow(), 6);
    SpreadsheetApp.flush();
    clearAuthCache();
    clearMasterCache();

    return JSON.stringify({
      status: 'success',
      message: isEdit ? 'Data & pemindahan kelas siswa berhasil disimpan!' : 'Akun Siswa baru berhasil ditambahkan ke ' + targetSheetName + '!',
      data: { ID_User: newSiswaId, Nama_Lengkap: namaLengkap, NISN: identifier, Identitas_Login: identifier, Username: username, Kata_Sandi: passcode, Peran: 'siswa', Jabatan_Kelas: targetKelas }
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function hapusUserAdmin(payloadStr) {
  try {
    var payload = JSON.parse(payloadStr);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var idUser = (payload.idUser || '').trim();
    var role = (payload.role || '').trim().toLowerCase();
    var kelas = (payload.kelas || '').trim();

    if (!idUser) {
      return JSON.stringify({ status: 'error', message: 'ID Pengguna tidak valid!' });
    }

    var sheetName = '';
    if (role === 'admin') {
      sheetName = 'Akun_Admin';
    } else if (role === 'guru') {
      sheetName = 'Akun_Guru';
    } else {
      sheetName = getSheetNameByKelas(kelas);
    }

    var sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() <= 1) {
      return JSON.stringify({ status: 'error', message: 'Sheet database (' + sheetName + ') tidak ditemukan!' });
    }

    var data = readSheetDataFast(sheet, 2);
    if (role === 'admin' && data.length <= 2) {
      return JSON.stringify({ status: 'error', message: 'Tidak dapat menghapus akun Super Admin terakhir!' });
    }

    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === idUser) {
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        clearAuthCache();
        clearMasterCache();
        return JSON.stringify({ status: 'success', message: 'Akun (' + idUser + ') berhasil dihapus dari ' + sheetName + '.' });
      }
    }

    return JSON.stringify({ status: 'error', message: 'Data pengguna tidak ditemukan di database.' });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

// ==========================================
// API MATA PELAJARAN ADMIN & KLAIM OTOMATIS GURU VIA TOKEN (CACHED + PAGINATED)
// ==========================================

function getDaftarMapel(param) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var allMapel = getCachedAllMapel(ss);

    var isPaginated = false;
    var kelasFilter = 'ALL';
    var pengampuStatus = 'ALL';
    var searchQ = '';
    var page = 1;
    var limit = 15;

    if (param && typeof param === 'string' && param.trim().indexOf('{') === 0) {
      var req = JSON.parse(param);
      isPaginated = true;
      kelasFilter = req.specificClass ? (req.kelas || 'ALL') : (req.paket || 'ALL');
      pengampuStatus = (req.pengampuStatus || 'ALL').trim().toUpperCase();
      searchQ = (req.search || '').trim().toLowerCase();
      page = req.page || 1;
      limit = req.limit || 15;
    } else if (param) {
      kelasFilter = String(param).trim();
    }

    var filterNorm = kelasFilter.trim().toUpperCase();
    var allowedKelasMap = null;
    if (filterNorm === 'PAKET_A' || filterNorm === 'PAKET A') {
      allowedKelasMap = { 'kelas 4': true, 'kelas 5': true, 'kelas 6': true };
    } else if (filterNorm === 'PAKET_B' || filterNorm === 'PAKET B') {
      allowedKelasMap = { 'kelas 7': true, 'kelas 8': true, 'kelas 9': true };
    } else if (filterNorm === 'PAKET_C' || filterNorm === 'PAKET C') {
      allowedKelasMap = { 'kelas 10': true, 'kelas 11': true, 'kelas 12': true };
    }

    var scopeFiltered = [];
    var countAll = 0;
    var countUnclaimed = 0;
    var countClaimed = 0;

    for (var i = 0; i < allMapel.length; i++) {
      var obj = allMapel[i];
      var rowKelasLower = normalizeTingkatKelasSoal(obj.Tingkat_Kelas).toLowerCase();

      var matchScope = false;
      if (!kelasFilter || filterNorm === 'ALL') {
        matchScope = true;
      } else if (allowedKelasMap) {
        matchScope = !!allowedKelasMap[rowKelasLower];
      } else {
        matchScope = (rowKelasLower === normalizeTingkatKelasSoal(kelasFilter).toLowerCase());
      }

      if (!matchScope) continue;

      var unclaimed = isMapelBelumDiampu(obj.ID_Guru, obj.Nama_Guru);
      countAll++;
      if (unclaimed) countUnclaimed++;
      else countClaimed++;

      if (pengampuStatus === 'UNCLAIMED' && !unclaimed) continue;
      if (pengampuStatus === 'CLAIMED' && unclaimed) continue;

      if (searchQ) {
        var paketLabel = '';
        if (rowKelasLower === 'kelas 4' || rowKelasLower === 'kelas 5' || rowKelasLower === 'kelas 6') paketLabel = 'paket a';
        else if (rowKelasLower === 'kelas 7' || rowKelasLower === 'kelas 8' || rowKelasLower === 'kelas 9') paketLabel = 'paket b';
        else if (rowKelasLower === 'kelas 10' || rowKelasLower === 'kelas 11' || rowKelasLower === 'kelas 12') paketLabel = 'paket c';

        var hit = (obj.Nama_Mapel || '').toLowerCase().indexOf(searchQ) !== -1 ||
                  (obj.Nama_Guru || '').toLowerCase().indexOf(searchQ) !== -1 ||
                  (obj.Token_Mapel || '').toLowerCase().indexOf(searchQ) !== -1 ||
                  rowKelasLower.indexOf(searchQ) !== -1 ||
                  paketLabel.indexOf(searchQ) !== -1;
        if (!hit) continue;
      }

      scopeFiltered.push(obj);
    }

    if (isPaginated) {
      var paged = paginateArrayResult(scopeFiltered, page, limit);
      return JSON.stringify({
        status: 'success',
        data: paged.items,
        pagination: paged.pagination,
        counts: {
          all: countAll,
          unclaimed: countUnclaimed,
          claimed: countClaimed
        }
      });
    }

    return JSON.stringify({
      status: 'success',
      data: scopeFiltered
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function simpanMapelAdmin(payloadStr) {
  try {
    var payload = JSON.parse(payloadStr);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    var namaMapel = (payload.Nama_Mapel || '').trim();
    var tingkatKelas = normalizeTingkatKelasSoal(payload.Tingkat_Kelas);
    var tokenMapel = (payload.Token_Mapel || '').trim().toUpperCase();
    var kkm = (payload.KKM !== undefined && payload.KKM !== null && String(payload.KKM).trim() !== '') ? String(payload.KKM).trim() : String(DEFAULT_KKM_STANDAR);
    var statusMapel = (payload.Status_Mapel || 'Ready').trim();
    var acakSoal = normalizeAcakSoalValue(payload.Acak_Soal);

    if (!namaMapel || !tingkatKelas || !tokenMapel) {
      return JSON.stringify({
        status: 'error',
        message: 'Nama Mapel, Kelas, dan Token wajib diisi!'
      });
    }

    var sheetMapel = ss.getSheetByName('Mata_Pelajaran');
    var headerMapel = ['ID_Mapel', 'Nama_Mapel', 'Tingkat_Kelas', 'ID_Guru', 'Nama_Guru', 'Token_Mapel', 'KKM', 'Status_Mapel', 'Acak_Soal'];
    if (!sheetMapel) {
      sheetMapel = ss.insertSheet('Mata_Pelajaran');
      sheetMapel.getRange(1, 1, 1, headerMapel.length).setValues([headerMapel]);
      formatNewHeaderRow(sheetMapel, headerMapel.length);
    } else if (sheetMapel.getLastColumn() < headerMapel.length) {
      sheetMapel.getRange(1, headerMapel.length).setValue('Acak_Soal');
      formatNewHeaderRow(sheetMapel, headerMapel.length);
    }

    if (sheetMapel.getLastRow() > 1) {
      var existingRows = readSheetDataFast(sheetMapel, 9);
      for (var r = 1; r < existingRows.length; r++) {
        var exNama = (existingRows[r][1] || '').trim().toLowerCase();
        var exKelas = normalizeTingkatKelasSoal(existingRows[r][2]).toLowerCase();
        var exToken = (existingRows[r][5] || '').trim().toUpperCase();
        if (exNama === namaMapel.toLowerCase() && exKelas === tingkatKelas.toLowerCase()) {
          return JSON.stringify({
            status: 'error',
            message: 'Mata Pelajaran "' + namaMapel + '" sudah terdaftar untuk ' + tingkatKelas + '!'
          });
        }
        if (exToken === tokenMapel) {
          return JSON.stringify({
            status: 'error',
            message: 'Token "' + tokenMapel + '" sudah digunakan oleh mapel lain! Silakan klik tombol Acak.'
          });
        }
      }
    }

    var newMapelId = generateSequentialID('Mata_Pelajaran', 'SUB');
    var newRow = [newMapelId, namaMapel, tingkatKelas, '-', 'Belum Diampu', tokenMapel, kkm, statusMapel, acakSoal];

    sheetMapel.appendRow(newRow);
    formatNewAppendedRow(sheetMapel, sheetMapel.getLastRow(), headerMapel.length);
    SpreadsheetApp.flush();
    clearMasterCache();

    return JSON.stringify({
      status: 'success',
      message: 'Mata Pelajaran "' + namaMapel + '" (' + tingkatKelas + ') berhasil ditambahkan! Guru Pengampu akan terisi otomatis saat Guru memasukkan token.',
      data: {
        ID_Mapel: newMapelId,
        Nama_Mapel: namaMapel,
        Tingkat_Kelas: tingkatKelas,
        ID_Guru: '-',
        Nama_Guru: 'Belum Diampu',
        Token_Mapel: tokenMapel,
        KKM: kkm,
        Status_Mapel: statusMapel,
        Acak_Soal: acakSoal,
        Jumlah_Soal: 0
      }
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function updateAcakSoalMapel(payloadStr) {
  var lock = LockService.getScriptLock();
  try {
    var payload = JSON.parse(payloadStr);
    var idMapel = (payload.idMapel || '').trim();
    var nextStatus = normalizeAcakSoalValue(payload.acakSoal);
    var role = (payload.role || '').trim().toLowerCase();
    var idGuru = (payload.idGuru || '').trim().toLowerCase();
    var namaGuru = (payload.namaGuru || '').trim().toLowerCase();

    if (!idMapel) {
      return JSON.stringify({ status: 'error', message: 'ID Mata Pelajaran wajib diisi!' });
    }

    lock.tryLock(10000);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetMapel = ss.getSheetByName('Mata_Pelajaran');
    if (!sheetMapel || sheetMapel.getLastRow() <= 1) {
      return JSON.stringify({ status: 'error', message: 'Database Mata Pelajaran belum tersedia.' });
    }

    if (sheetMapel.getLastColumn() < 9) {
      sheetMapel.getRange(1, 9).setValue('Acak_Soal');
      formatNewHeaderRow(sheetMapel, 9);
    }

    var data = readSheetDataFast(sheetMapel, 9);
    for (var i = 1; i < data.length; i++) {
      if ((data[i][0] || '').trim() === idMapel) {
        if (role === 'guru') {
          var rowIdGuru = (data[i][3] || '').trim().toLowerCase();
          var rowNamaGuru = (data[i][4] || '').trim().toLowerCase();
          var belumDiampu = isMapelBelumDiampu(data[i][3], data[i][4]);
          var isOwner = !belumDiampu && (
            (idGuru && idGuru !== '-' && rowIdGuru === idGuru) ||
            (namaGuru && rowNamaGuru === namaGuru)
          );
          if (!isOwner) {
            return JSON.stringify({
              status: 'error',
              message: 'Anda hanya dapat mengubah pengaturan Acak Soal untuk mata pelajaran yang Anda ampu.'
            });
          }
        }

        sheetMapel.getRange(i + 1, 9).setValue(nextStatus);
        sheetMapel.getRange(i + 1, 9).setNumberFormat('@');
        SpreadsheetApp.flush();
        clearMasterCache();
        clearExamAndSoalCache();

        var namaMapel = (data[i][1] || '').trim();
        var tingkatKelas = normalizeTingkatKelasSoal(data[i][2]);
        return JSON.stringify({
          status: 'success',
          message: 'Pengaturan Acak Soal untuk "' + namaMapel + '" (' + tingkatKelas + ') berhasil diubah menjadi ' + nextStatus + '.',
          data: {
            ID_Mapel: idMapel,
            Nama_Mapel: namaMapel,
            Tingkat_Kelas: tingkatKelas,
            Acak_Soal: nextStatus
          }
        });
      }
    }

    return JSON.stringify({ status: 'error', message: 'ID Mata Pelajaran tidak ditemukan.' });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  } finally {
    try { lock.releaseLock(); } catch (err) {}
  }
}

function klaimMapelDenganToken(payloadStr) {
  try {
    var payload = JSON.parse(payloadStr);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    var idMapel = (payload.idMapel || '').trim();
    var tokenInput = (payload.tokenInput || '').trim().toUpperCase();
    var idGuru = (payload.idGuru || '-').trim();
    var namaGuru = (payload.namaGuru || '').trim();

    if (!idMapel || !tokenInput || !namaGuru) {
      return JSON.stringify({ status: 'error', message: 'Token Mapel dan identitas Guru wajib diisi!' });
    }

    var sheetMapel = ss.getSheetByName('Mata_Pelajaran');
    if (!sheetMapel || sheetMapel.getLastRow() <= 1) {
      return JSON.stringify({ status: 'error', message: 'Database Mata Pelajaran belum tersedia.' });
    }

    var soalCountMap = buildSoalCountMap(ss);
    var data = readSheetDataFast(sheetMapel, 9);
    var headers = data[0];

    for (var i = 1; i < data.length; i++) {
      if ((data[i][0] || '').trim() === idMapel) {
        var dbToken = (data[i][5] || '').trim().toUpperCase();
        if (dbToken !== tokenInput) {
          return JSON.stringify({ status: 'error', message: 'Token Mata Pelajaran tidak valid! Periksa kembali token dari Admin.' });
        }

        var existingIdGuru = (data[i][3] || '').trim();
        var existingNamaGuru = (data[i][4] || '').trim();

        if (!isMapelBelumDiampu(existingIdGuru, existingNamaGuru)) {
          var sameById = (idGuru && idGuru !== '-' && existingIdGuru.toLowerCase() === idGuru.toLowerCase());
          var sameByName = (existingNamaGuru.toLowerCase() === namaGuru.toLowerCase());
          if (!sameById && !sameByName) {
            return JSON.stringify({
              status: 'error',
              message: 'Mata pelajaran ini sudah diampu oleh ' + existingNamaGuru + '. Hubungi Admin jika perlu mereset pengampu.'
            });
          }
        }

        var normalizedKkm = normalizeMapelKKMValue(data[i][6]);
        sheetMapel.getRange(i + 1, 4, 1, 4).setValues([[idGuru || '-', namaGuru, data[i][5], normalizedKkm]]);
        SpreadsheetApp.flush();
        clearMasterCache();

        var updatedObj = {};
        for (var j = 0; j < headers.length; j++) {
          updatedObj[headers[j]] = data[i][j];
        }
        updatedObj.ID_Guru = idGuru || '-';
        updatedObj.Nama_Guru = namaGuru;
        updatedObj.KKM = normalizedKkm;
        updatedObj.Acak_Soal = normalizeAcakSoalValue(updatedObj.Acak_Soal !== undefined ? updatedObj.Acak_Soal : data[i][8]);
        updatedObj.Tingkat_Kelas = normalizeTingkatKelasSoal(updatedObj.Tingkat_Kelas);
        updatedObj.statusKlaim = 'mine';
        var countKey = (updatedObj.Nama_Mapel || '').trim().toLowerCase() + '||' + updatedObj.Tingkat_Kelas.toLowerCase();
        updatedObj.Jumlah_Soal = soalCountMap[countKey] || 0;

        return JSON.stringify({
          status: 'success',
          message: 'Token terverifikasi! Anda kini terdaftar otomatis sebagai Guru Pengampu ' + updatedObj.Nama_Mapel + '.',
          data: updatedObj
        });
      }
    }

    return JSON.stringify({ status: 'error', message: 'Mata Pelajaran tidak ditemukan di sistem.' });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function resetPengampuMapelAdmin(idMapel) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Mata_Pelajaran');
    if (!sheet || sheet.getLastRow() <= 1) {
      return JSON.stringify({ status: 'error', message: 'Sheet Mata_Pelajaran tidak ditemukan.' });
    }

    var data = readSheetDataFast(sheet, 5);
    for (var i = 1; i < data.length; i++) {
      if ((data[i][0] || '').trim() === idMapel) {
        sheet.getRange(i + 1, 4, 1, 2).setValues([['-', 'Belum Diampu']]);
        SpreadsheetApp.flush();
        clearMasterCache();
        return JSON.stringify({
          status: 'success',
          message: 'Guru Pengampu untuk ' + data[i][1] + ' (' + data[i][2] + ') berhasil direset menjadi Belum Diampu.'
        });
      }
    }
    return JSON.stringify({ status: 'error', message: 'ID Mata Pelajaran tidak ditemukan.' });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function hapusMapelAdmin(idMapel) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Mata_Pelajaran');
    if (!sheet || sheet.getLastRow() <= 1) {
      return JSON.stringify({ status: 'error', message: 'Sheet Mata_Pelajaran tidak ditemukan.' });
    }

    var data = readSheetDataFast(sheet, 2);
    for (var i = 1; i < data.length; i++) {
      if ((data[i][0] || '').trim() === idMapel) {
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        clearMasterCache();
        return JSON.stringify({ status: 'success', message: 'Mata Pelajaran (' + idMapel + ') berhasil dihapus!' });
      }
    }
    return JSON.stringify({ status: 'error', message: 'ID Mata Pelajaran tidak ditemukan.' });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function hapusDataUjian(idUjian) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Ujian');
    if (!sheet || sheet.getLastRow() <= 1) {
      return JSON.stringify({ status: 'error', message: 'Sheet Ujian tidak ditemukan.' });
    }

    var data = readSheetDataFast(sheet, 2);
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === idUjian) {
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        clearExamAndSoalCache();
        return JSON.stringify({ status: 'success', message: 'Jadwal Ujian (' + idUjian + ') berhasil dihapus!' });
      }
    }
    return JSON.stringify({ status: 'error', message: 'ID Ujian tidak ditemukan.' });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function hapusDataSoal(idSoal, mapel, kelas) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Soal');
    if (!sheet || sheet.getLastRow() <= 1) {
      return JSON.stringify({ status: 'error', message: 'Sheet Soal tidak ditemukan.' });
    }

    var cleanId = (idSoal || '').trim();
    var cleanMapel = (mapel || '').trim().toLowerCase();
    var cleanKelas = normalizeTingkatKelasSoal(kelas).toLowerCase();
    var data = readSheetDataFast(sheet, 3);
    var targetRow = -1;

    if (cleanMapel && cleanKelas) {
      for (var i = 1; i < data.length; i++) {
        if ((data[i][0] || '').trim() === cleanId &&
            (data[i][1] || '').trim().toLowerCase() === cleanMapel &&
            normalizeTingkatKelasSoal(data[i][2]).toLowerCase() === cleanKelas) {
          targetRow = i + 1;
          break;
        }
      }
    }

    if (targetRow === -1) {
      for (var j = 1; j < data.length; j++) {
        if ((data[j][0] || '').trim() === cleanId) {
          targetRow = j + 1;
          break;
        }
      }
    }

    if (targetRow !== -1) {
      sheet.deleteRow(targetRow);
      SpreadsheetApp.flush();
      clearExamAndSoalCache();
      clearMasterCache();
      return JSON.stringify({ status: 'success', message: 'Butir Soal (' + cleanId + ') berhasil dihapus!' });
    }
    return JSON.stringify({ status: 'error', message: 'ID Soal tidak ditemukan.' });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function hapusSemuaSoalBatch(payloadStr) {
  try {
    var req = payloadStr ? JSON.parse(payloadStr) : {};
    var scope = (req.scope || 'admin').trim().toLowerCase();
    var paketFilter = (req.paket || 'ALL').trim().toUpperCase();
    var kelasRaw = (req.kelas || 'ALL').trim();
    var kelasFilterNorm = (kelasRaw.toLowerCase() === 'all' || kelasRaw === '')
      ? 'all'
      : normalizeTingkatKelasSoal(kelasRaw).toLowerCase();
    var mapelRaw = (req.mapel || '').trim();
    var mapelFilter = (mapelRaw.toLowerCase() === 'all') ? '' : mapelRaw.toLowerCase();
    var tipeFilter = (req.tipe || 'ALL').trim().toLowerCase();
    var searchQ = (req.search || '').trim().toLowerCase();

    if (scope === 'guru' && (!mapelFilter || kelasFilterNorm === 'all')) {
      return JSON.stringify({
        status: 'error',
        message: 'Cakupan Mata Pelajaran dan Tingkat Kelas wajib ditentukan untuk menghapus semua soal!'
      });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Soal');
    if (!sheet || sheet.getLastRow() <= 1) {
      return JSON.stringify({ status: 'error', message: 'Bank Soal saat ini sudah kosong.' });
    }

    var data = readSheetDataFast(sheet, 12);
    recoverSoalFormulaCellsIfNeeded(sheet, data);
    var headerLen = data[0].length;
    var keptRows = [];
    var deletedCount = 0;

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0] && !row[4]) continue;

      var sMapelClean = (row[1] || '').trim();
      var sKelasNorm = normalizeTingkatKelasSoal(row[2]);
      var sPaket = getPaketInfoByKelas(sKelasNorm);
      var sTipeClean = (row[3] || '').trim();

      var matchPaket = (paketFilter === 'ALL' || sPaket.code === paketFilter);
      var matchKelas = (kelasFilterNorm === 'all' || sKelasNorm.toLowerCase() === kelasFilterNorm);
      var matchMapel = (!mapelFilter || sMapelClean.toLowerCase() === mapelFilter);
      var matchTipe = (!tipeFilter || tipeFilter === 'all' || sTipeClean.toLowerCase() === tipeFilter);
      var matchSearch = true;

      if (searchQ) {
        matchSearch = (row[0] || '').toLowerCase().indexOf(searchQ) !== -1 ||
                      (row[4] || '').toLowerCase().indexOf(searchQ) !== -1 ||
                      sMapelClean.toLowerCase().indexOf(searchQ) !== -1 ||
                      sKelasNorm.toLowerCase().indexOf(searchQ) !== -1 ||
                      sPaket.label.toLowerCase().indexOf(searchQ) !== -1;
      }

      if (matchPaket && matchKelas && matchMapel && matchTipe && matchSearch) {
        deletedCount++;
      } else {
        keptRows.push(row);
      }
    }

    if (deletedCount === 0) {
      return JSON.stringify({
        status: 'error',
        message: 'Tidak ada butir soal yang sesuai untuk dihapus.'
      });
    }

    var oldDataRowCount = data.length - 1;
    if (keptRows.length > 0) {
      writePlainTextRowsFormatted(sheet, 2, keptRows, headerLen);

      var trailingRows = oldDataRowCount - keptRows.length;
      if (trailingRows > 0) {
        sheet.deleteRows(keptRows.length + 2, trailingRows);
      }
    } else {
      sheet.getRange(2, 1, oldDataRowCount, headerLen).clearContent();
    }

    SpreadsheetApp.flush();
    clearExamAndSoalCache();
    clearMasterCache();

    return JSON.stringify({
      status: 'success',
      deletedCount: deletedCount,
      message: 'Berhasil menghapus semua (' + deletedCount + ') butir soal!'
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function hydratePagedHasilEsaiAndMedia(ss, items) {
  var list = Array.isArray(items) ? items : [];
  var essayMediaMap = {};
  var hasAnyJsonEsai = false;

  for (var i = 0; i < list.length; i++) {
    var rawE = String((list[i] && list[i].Jawaban_Esai) || '').trim();
    if (rawE && rawE.charAt(0) === '{') {
      hasAnyJsonEsai = true;
      break;
    }
  }

  var soalMetaIndex = hasAnyJsonEsai ? buildSoalMetaIndexServer(getCachedAllSoal(ss)) : null;
  var hydratedItems = [];

  for (var p = 0; p < list.length; p++) {
    var src = list[p];
    var copy = {};
    for (var k in src) {
      if (src.hasOwnProperty(k)) {
        copy[k] = src[k];
      }
    }

    if (!soalMetaIndex) {
      copy.Detail_Esai = [];
      hydratedItems.push(copy);
      continue;
    }

    var hMapel = String(copy.Mata_Pelajaran || '').trim();
    var hKelas = String(copy.Kelas || copy.Tingkat_Kelas_Ujian || '').trim();
    var detList = buildDetailEsaiHasilList(copy.Jawaban_Esai, soalMetaIndex, hMapel, hKelas);
    copy.Detail_Esai = detList;

    for (var d = 0; d < detList.length; d++) {
      var det = detList[d];
      if (!det || !det.hasGambar || !det.idSoal) continue;
      var detId = String(det.idSoal).trim().toUpperCase();
      var effMapel = String(det.mapel || hMapel).trim();
      var effKelas = String(det.kelas || hKelas).trim();
      var resolvedMeta = resolveScopedSoalMetaServer(soalMetaIndex, hMapel || effMapel, hKelas || effKelas, detId);
      if (!resolvedMeta || !resolvedMeta.gambarUrl) continue;

      if (effMapel) {
        var metaScopedKey = buildScopedSoalLookupKeyServer(effMapel, effKelas, detId);
        essayMediaMap[metaScopedKey] = resolvedMeta.gambarUrl;
        if (hMapel || hKelas) {
          var hasilScopedKey = buildScopedSoalLookupKeyServer(hMapel || effMapel, hKelas, detId);
          essayMediaMap[hasilScopedKey] = resolvedMeta.gambarUrl;
        }
        var mapelOnlyKey = buildScopedSoalLookupKeyServer(effMapel, '', detId);
        if (!essayMediaMap[mapelOnlyKey]) {
          essayMediaMap[mapelOnlyKey] = resolvedMeta.gambarUrl;
        }
      } else if (!essayMediaMap[detId]) {
        essayMediaMap[detId] = resolvedMeta.gambarUrl;
      }
    }

    hydratedItems.push(copy);
  }

  return { items: hydratedItems, essayMediaMap: essayMediaMap };
}

function querySemuaHasilUjianData(ss, reqObj) {
  var allHasil = getCachedAllHasil(ss);

  var req = reqObj || {};
  var exportAll = !!req.exportAll;
  var isPaginated = !exportAll;
  var kelasFilter = String(req.kelas || 'ALL').trim();
  var mapelFilterRaw = String(req.mapel || '').trim();
  var idUjianFilter = String(req.idUjian || '').trim();
  var searchQ = String(req.search || '').trim().toLowerCase();
  var page = req.page || 1;
  var limit = req.limit || 15;

  var mapelFilter = (mapelFilterRaw.toLowerCase() === 'all') ? '' : mapelFilterRaw.toLowerCase();
  var kelasFilterNorm = (kelasFilter && kelasFilter.toUpperCase() !== 'ALL')
    ? normalizeTingkatKelasSoal(kelasFilter).toLowerCase()
    : 'all';

  var availableMapelMap = {};
  var allMasterMapel = getCachedAllMapel(ss);
  var guruNipMaps = getCachedGuruNipMaps(ss);
  var guruNipById = guruNipMaps.byId || {};
  var guruNipByName = guruNipMaps.byName || {};

  for (var mIdx = 0; mIdx < allMasterMapel.length; mIdx++) {
    var mm = allMasterMapel[mIdx];
    var mmNama = (mm.Nama_Mapel || '').trim();
    var mmKelasNorm = normalizeTingkatKelasSoal(mm.Tingkat_Kelas).toLowerCase();
    if (!mmNama) continue;
    if (kelasFilterNorm !== 'all' && mmKelasNorm !== kelasFilterNorm) continue;

    var mKey = mmNama.toLowerCase();
    var gName = !isMapelBelumDiampu(mm.ID_Guru, mm.Nama_Guru) ? (mm.Nama_Guru || '').trim() : '';
    var gNipVal = gName ? (guruNipById[(mm.ID_Guru || '').trim().toLowerCase()] || guruNipByName[gName.toLowerCase()] || '') : '';
    if (!availableMapelMap[mKey]) {
      availableMapelMap[mKey] = {
        namaMapel: mmNama,
        jumlahHasil: 0,
        guruPengampu: gName,
        nipGuru: gNipVal
      };
    }
  }

  var filtered = [];
  for (var i = 0; i < allHasil.length; i++) {
    var obj = allHasil[i];
    var rowKelasNorm = normalizeTingkatKelasSoal(obj.Kelas || '').toLowerCase();
    var rowMapelClean = (obj.Mata_Pelajaran || '').trim();
    var rowMapelLower = rowMapelClean.toLowerCase();
    var rowUjianId = (obj.ID_Ujian || '').trim();

    if (kelasFilterNorm !== 'all' && rowKelasNorm !== kelasFilterNorm) {
      continue;
    }

    if (rowMapelClean) {
      if (!availableMapelMap[rowMapelLower]) {
        availableMapelMap[rowMapelLower] = {
          namaMapel: rowMapelClean,
          jumlahHasil: 0,
          guruPengampu: (obj.Guru_Pengampu || '').trim(),
          nipGuru: (obj.NIP_Guru || '').trim()
        };
      }
      availableMapelMap[rowMapelLower].jumlahHasil++;
    }

    if (mapelFilter && rowMapelLower !== mapelFilter) {
      continue;
    }
    if (idUjianFilter && idUjianFilter.toUpperCase() !== 'ALL' && rowUjianId !== idUjianFilter) {
      continue;
    }
    if (searchQ) {
      var hit = (obj.Nama_Siswa || '').toLowerCase().indexOf(searchQ) !== -1 ||
                rowUjianId.toLowerCase().indexOf(searchQ) !== -1 ||
                (obj.ID_Hasil || '').toLowerCase().indexOf(searchQ) !== -1 ||
                rowMapelLower.indexOf(searchQ) !== -1 ||
                (obj.Nama_Ujian || '').toLowerCase().indexOf(searchQ) !== -1;
      if (!hit) continue;
    }
    filtered.push(obj);
  }

  var availableMapel = [];
  for (var key in availableMapelMap) {
    if (availableMapelMap.hasOwnProperty(key)) {
      availableMapel.push(availableMapelMap[key]);
    }
  }
  availableMapel.sort(function (a, b) {
    return String(a.namaMapel || '').localeCompare(String(b.namaMapel || ''));
  });

  if (isPaginated) {
    var paged = paginateArrayResult(filtered, page, limit);
    var hydrated = hydratePagedHasilEsaiAndMedia(ss, paged.items);
    return {
      status: 'success',
      data: hydrated.items,
      pagination: paged.pagination,
      availableMapel: availableMapel,
      essayMediaMap: hydrated.essayMediaMap
    };
  }

  return {
    status: 'success',
    data: filtered,
    availableMapel: availableMapel
  };
}

function buildAdminInitialHasilPayload(ss) {
  try {
    return querySemuaHasilUjianData(ss, {
      kelas: 'ALL',
      mapel: '',
      search: '',
      page: 1,
      limit: 15
    });
  } catch (e) {
    return null;
  }
}

function getSemuaHasilUjian(param) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var reqObj = {
      exportAll: false,
      kelas: 'ALL',
      mapel: '',
      idUjian: '',
      search: '',
      page: 1,
      limit: 15
    };

    if (param && typeof param === 'string' && param.trim().indexOf('{') === 0) {
      reqObj = JSON.parse(param);
    } else if (param) {
      reqObj.kelas = String(param).trim();
    }

    return JSON.stringify(querySemuaHasilUjianData(ss, reqObj));
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function updateNilaiHasilUjian(payloadStr) {
  var lock = LockService.getScriptLock();
  try {
    var payload = JSON.parse(payloadStr);
    var idHasil = (payload.idHasil || '').trim();
    var rawNilai = payload.nilaiBaru;
    var role = (payload.role || '').trim().toLowerCase();
    var idGuru = (payload.idGuru || '').trim().toLowerCase();
    var namaGuru = (payload.namaGuru || '').trim().toLowerCase();

    if (!idHasil) {
      return JSON.stringify({ status: 'error', message: 'ID Hasil Ujian wajib diisi!' });
    }
    if (rawNilai === undefined || rawNilai === null || String(rawNilai).trim() === '') {
      return JSON.stringify({ status: 'error', message: 'Nilai baru wajib diisi!' });
    }

    var parsedNilai = Number(String(rawNilai).trim());
    if (isNaN(parsedNilai) || parsedNilai < 0 || parsedNilai > 100) {
      return JSON.stringify({ status: 'error', message: 'Nilai harus berupa angka antara 0 sampai 100!' });
    }
    var nilaiFinal = Math.round(parsedNilai);

    lock.tryLock(10000);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Hasil_Ujian');
    if (!sheet || sheet.getLastRow() <= 1) {
      return JSON.stringify({ status: 'error', message: 'Sheet Hasil_Ujian tidak ditemukan.' });
    }

    var allUjian = getCachedAllUjian(ss);
    var ujianMetaMap = {};
    for (var u = 0; u < allUjian.length; u++) {
      var uId = (allUjian[u].ID_Ujian || '').trim();
      if (uId) {
        ujianMetaMap[uId] = {
          mapel: allUjian[u].Mata_Pelajaran || '',
          kelas: allUjian[u].Tingkat_Kelas || ''
        };
      }
    }

    var data = readSheetDataFast(sheet, 8);
    for (var i = 1; i < data.length; i++) {
      if ((data[i][0] || '').trim() === idHasil) {
        var rowUjianId = (data[i][1] || '').trim();
        var rowNamaSiswa = (data[i][2] || '').trim();
        var rowKelasSiswa = (data[i][3] || '').trim();
        var uMeta = ujianMetaMap[rowUjianId] || null;
        var mapelName = uMeta ? uMeta.mapel : '';
        var targetKelas = rowKelasSiswa || (uMeta ? uMeta.kelas : '');

        if (role === 'guru') {
          var mapelObj = mapelName ? resolveMapelInfoByNameAndKelas(ss, mapelName, targetKelas) : null;
          if (!mapelObj || isMapelBelumDiampu(mapelObj.ID_Guru, mapelObj.Nama_Guru)) {
            return JSON.stringify({
              status: 'error',
              message: 'Anda hanya dapat mengubah nilai untuk mata pelajaran yang Anda ampu.'
            });
          }
          var mIdGuru = (mapelObj.ID_Guru || '').trim().toLowerCase();
          var mNamaGuru = (mapelObj.Nama_Guru || '').trim().toLowerCase();
          var isOwner = (idGuru && idGuru !== '-' && mIdGuru === idGuru) || (namaGuru && mNamaGuru === namaGuru);
          if (!isOwner) {
            return JSON.stringify({
              status: 'error',
              message: 'Anda tidak memiliki izin mengubah nilai mata pelajaran yang diampu guru lain.'
            });
          }
        }

        sheet.getRange(i + 1, 5).setValue(String(nilaiFinal));
        sheet.getRange(i + 1, 5).setNumberFormat('@');
        SpreadsheetApp.flush();
        clearResultCache();

        var kkmVal = mapelName ? resolveMapelKKM(ss, mapelName, targetKelas) : DEFAULT_KKM_STANDAR;
        var statusKelulusan = (nilaiFinal >= kkmVal) ? 'Tuntas' : 'Belum Tuntas';

        return JSON.stringify({
          status: 'success',
          message: 'Nilai "' + rowNamaSiswa + '" berhasil diperbarui menjadi ' + nilaiFinal + ' (' + statusKelulusan + ').',
          data: {
            ID_Hasil: idHasil,
            Nilai_PG: String(nilaiFinal),
            KKM: kkmVal,
            Status_Kelulusan: statusKelulusan
          }
        });
      }
    }

    return JSON.stringify({ status: 'error', message: 'ID Hasil Ujian tidak ditemukan.' });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  } finally {
    try { lock.releaseLock(); } catch (err) {}
  }
}

function hapusHasilUjian(idHasil) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Hasil_Ujian');
    if (!sheet || sheet.getLastRow() <= 1) {
      return JSON.stringify({ status: 'error', message: 'Sheet Hasil_Ujian tidak ditemukan.' });
    }

    var data = readSheetDataFast(sheet, 2);
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === idHasil) {
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        clearResultCache();
        return JSON.stringify({ status: 'success', message: 'Riwayat hasil ujian (' + idHasil + ') berhasil dihapus/direset!' });
      }
    }
    return JSON.stringify({ status: 'error', message: 'ID Hasil Ujian tidak ditemukan.' });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function buildHasilDuplicatePriorityMeta(row, sheetRowIndex) {
  var score = hitungNilaiProporsionalTerbatas(null, 0, row[4]);
  var rawEsai = String(row[5] || '').trim();
  var hasEssayContent = (rawEsai && rawEsai !== '{}' && rawEsai !== '-') ? 1 : 0;
  return {
    score: score,
    hasEssayContent: hasEssayContent,
    rowIndex: sheetRowIndex
  };
}

function shouldPreferHasilDuplicateCandidate(candMeta, currentMeta) {
  if (!currentMeta) return true;
  if (candMeta.score !== currentMeta.score) {
    return candMeta.score > currentMeta.score;
  }
  if (candMeta.hasEssayContent !== currentMeta.hasEssayContent) {
    return candMeta.hasEssayContent > currentMeta.hasEssayContent;
  }
  return candMeta.rowIndex > currentMeta.rowIndex;
}

function hapusDuplikatHasilUjian(payloadStr) {
  var req = {};
  try {
    req = payloadStr ? JSON.parse(payloadStr) : {};
  } catch (parseErr) {
    req = {};
  }

  var dryRun = !!req.dryRun;
  var lock = dryRun ? null : LockService.getScriptLock();

  try {
    if (lock && !lock.tryLock(15000)) {
      return JSON.stringify({
        status: 'error',
        message: 'Sistem sedang sibuk memproses pengumpulan ujian siswa. Silakan coba beberapa saat lagi.'
      });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Hasil_Ujian');
    if (!sheet || sheet.getLastRow() <= 1) {
      return JSON.stringify({
        status: 'success',
        dryRun: dryRun,
        duplicateRowCount: 0,
        affectedGroupCount: 0,
        deletedCount: 0,
        sampleNames: [],
        message: 'Belum ada data di sheet Hasil_Ujian.'
      });
    }

    var kelasRaw = String(req.kelas || 'ALL').trim();
    var kelasFilterNorm = (kelasRaw && kelasRaw.toUpperCase() !== 'ALL')
      ? normalizeTingkatKelasSoal(kelasRaw).toLowerCase()
      : 'all';
    var mapelRaw = String(req.mapel || '').trim();
    var mapelFilter = (mapelRaw.toLowerCase() === 'all') ? '' : mapelRaw.toLowerCase();
    var searchQ = String(req.search || '').trim().toLowerCase();

    var allUjian = getCachedAllUjian(ss);
    var ujianMetaMap = {};
    for (var u = 0; u < allUjian.length; u++) {
      var uIdMeta = String(allUjian[u].ID_Ujian || '').trim();
      if (uIdMeta) {
        ujianMetaMap[uIdMeta] = {
          mapel: String(allUjian[u].Mata_Pelajaran || '').trim(),
          namaUjian: String(allUjian[u].Nama_Ujian || '').trim()
        };
      }
    }

    var data = readSheetDataFast(sheet, 8);
    var headerLen = data[0] ? data[0].length : 8;
    var groupMap = {};
    var groupKeysOrder = [];

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0] && !row[1] && !row[2]) continue;

      var rowIdHasil = String(row[0] || '').trim();
      var rowUjianId = String(row[1] || '').trim();
      var rowNamaRaw = String(row[2] || '').trim();
      var rowKelasRaw = String(row[3] || '').trim();

      // Jangan pernah mengelompokkan baris cacat yang tidak punya ID Ujian atau Nama Siswa
      if (!rowUjianId || !rowNamaRaw) continue;

      var rowKelasNorm = normalizeTingkatKelasSoal(rowKelasRaw).toLowerCase();
      var uMeta = ujianMetaMap[rowUjianId] || null;
      var rowMapelLower = uMeta ? uMeta.mapel.toLowerCase() : '';
      var rowNamaUjianLower = uMeta ? uMeta.namaUjian.toLowerCase() : '';

      if (kelasFilterNorm !== 'all' && rowKelasNorm !== kelasFilterNorm) continue;
      if (mapelFilter && rowMapelLower !== mapelFilter) continue;
      if (searchQ) {
        var isHit = rowNamaRaw.toLowerCase().indexOf(searchQ) !== -1 ||
                    rowUjianId.toLowerCase().indexOf(searchQ) !== -1 ||
                    rowIdHasil.toLowerCase().indexOf(searchQ) !== -1 ||
                    rowMapelLower.indexOf(searchQ) !== -1 ||
                    rowNamaUjianLower.indexOf(searchQ) !== -1;
        if (!isHit) continue;
      }

      var namaKeyNorm = rowNamaRaw.replace(/\s+/g, ' ').toLowerCase();
      var dupKey = rowUjianId.toUpperCase() + '||' + namaKeyNorm + '||' + rowKelasNorm;
      var candMeta = buildHasilDuplicatePriorityMeta(row, i);

      if (!groupMap[dupKey]) {
        groupMap[dupKey] = {
          nama: rowNamaRaw,
          ujianId: rowUjianId,
          kelas: rowKelasRaw,
          winnerIdx: i,
          winnerMeta: candMeta,
          indices: [i]
        };
        groupKeysOrder.push(dupKey);
      } else {
        groupMap[dupKey].indices.push(i);
        if (shouldPreferHasilDuplicateCandidate(candMeta, groupMap[dupKey].winnerMeta)) {
          groupMap[dupKey].winnerIdx = i;
          groupMap[dupKey].winnerMeta = candMeta;
        }
      }
    }

    var deleteIndexMap = {};
    var affectedGroupCount = 0;
    var duplicateRowCount = 0;
    var sampleNames = [];

    for (var g = 0; g < groupKeysOrder.length; g++) {
      var grp = groupMap[groupKeysOrder[g]];
      if (!grp || grp.indices.length <= 1) continue;

      affectedGroupCount++;
      for (var k = 0; k < grp.indices.length; k++) {
        var idxItem = grp.indices[k];
        if (idxItem !== grp.winnerIdx) {
          deleteIndexMap[idxItem] = true;
          duplicateRowCount++;
        }
      }
      if (sampleNames.length < 5) {
        sampleNames.push(grp.nama + ' (' + grp.ujianId + ': ' + grp.indices.length + ' data -> sisakan 1)');
      }
    }

    if (dryRun || duplicateRowCount === 0) {
      return JSON.stringify({
        status: 'success',
        dryRun: dryRun,
        duplicateRowCount: duplicateRowCount,
        affectedGroupCount: affectedGroupCount,
        deletedCount: 0,
        sampleNames: sampleNames,
        message: duplicateRowCount === 0
          ? 'Tidak ditemukan data hasil ujian yang ganda.'
          : 'Ditemukan ' + duplicateRowCount + ' baris data ganda pada ' + affectedGroupCount + ' pasangan siswa & ujian.'
      });
    }

    var keptRows = [];
    for (var r = 1; r < data.length; r++) {
      var srcRow = data[r];
      if (!srcRow[0] && !srcRow[1] && !srcRow[2]) continue;
      if (deleteIndexMap[r]) continue;

      var normalizedRow = [];
      for (var c = 0; c < headerLen; c++) {
        normalizedRow.push(srcRow[c] !== undefined && srcRow[c] !== null ? String(srcRow[c]) : '');
      }
      keptRows.push(normalizedRow);
    }

    // Penjagaan keras: pastikan tidak pernah mengosongkan data yang seharusnya disisakan
    if (keptRows.length === 0) {
      return JSON.stringify({
        status: 'error',
        message: 'Pembatalan pengaman: hasil pemfilteran menyisakan 0 baris.'
      });
    }

    var oldDataRowCount = data.length - 1;
    writePlainTextRowsFormatted(sheet, 2, keptRows, headerLen);
    var trailingRows = oldDataRowCount - keptRows.length;
    if (trailingRows > 0) {
      sheet.deleteRows(keptRows.length + 2, trailingRows);
    }

    SpreadsheetApp.flush();
    clearResultCache();

    return JSON.stringify({
      status: 'success',
      dryRun: false,
      deletedCount: duplicateRowCount,
      affectedGroupCount: affectedGroupCount,
      remainingCount: keptRows.length,
      message: 'Berhasil menghapus ' + duplicateRowCount + ' data hasil ujian yang ganda (' + affectedGroupCount + ' siswa/ujian dirapikan, masing-masing tetap disisakan 1 data).'
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (err) {}
    }
  }
}

function getPengaturanSistem() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var settings = readSystemSettingsMap(ss);
    return JSON.stringify({ status: 'success', data: settings });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function simpanPengaturanSistem(payloadStr) {
  try {
    var payload = JSON.parse(payloadStr);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Pengaturan_Sistem');
    var headerPengaturan = ['Kunci_Pengaturan', 'Nilai_Pengaturan', 'Keterangan'];

    var keteranganMap = {
      Nama_Sekolah: 'Nama institusi / sekolah yang tampil di seluruh aplikasi',
      Tahun_Ajaran: 'Periode tahun ajaran dan semester ujian aktif',
      Izinkan_Registrasi: 'Status pendaftaran akun baru mandiri dari halaman login (Aktif / Nonaktif)',
      PIN_Registrasi: 'Kode PIN opsional untuk pendaftaran akun baru (kosongkan jika bebas)',
      Batas_Pelanggaran: 'Batas maksimal pelanggaran anti-curang sebelum ujian otomatis selesai (0 = nonaktif)',
      Status_Maintenance: 'Mode pemeliharaan sistem ujian (Aktif / Nonaktif)',
      Jenis_Suara_Pelanggaran: 'Jenis suara peringatan saat siswa terdeteksi keluar/mencontek (sirine / bel / tts / custom / off)',
      Teks_Suara_Pelanggaran: 'Kalimat ucapan peringatan (Text-to-Speech) yang dibacakan saat pelanggaran',
      Audio_Kustom_Pelanggaran: 'URL Google Drive atau data audio kustom (.mp3/.wav) pilihan Admin untuk peringatan ujian'
    };

    if (!sheet) {
      sheet = ss.insertSheet('Pengaturan_Sistem');
      sheet.getRange(1, 1, 1, headerPengaturan.length).setValues([headerPengaturan]);
      formatNewHeaderRow(sheet, headerPengaturan.length);
    }

    var data = readSheetDataFast(sheet, 3);
    var rowMap = {};
    for (var i = 1; i < data.length; i++) {
      var k = (data[i][0] || '').trim();
      if (k) rowMap[k] = i + 1;
    }

    for (var key in payload) {
      var valStr = (payload[key] !== undefined && payload[key] !== null) ? String(payload[key]).trim() : '';
      if (rowMap[key]) {
        sheet.getRange(rowMap[key], 2).setNumberFormat('@').setValue(valStr);
      } else {
        var ket = keteranganMap[key] || 'Parameter konfigurasi sistem';
        sheet.appendRow([key, valStr, ket]);
        formatNewAppendedRow(sheet, sheet.getLastRow(), headerPengaturan.length);
      }
    }

    SpreadsheetApp.flush();
    clearSystemSettingsCache();
    clearExamAndSoalCache();
    var updated = readSystemSettingsMap(ss);
    return JSON.stringify({
      status: 'success',
      message: 'Pengaturan sistem web app berhasil diperbarui!',
      data: updated
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function jalankanSetupDatabaseDariWeb() {
  try {
    var hasilSetup = setupDatabase();
    clearAuthCache();
    clearMasterCache();
    clearSystemSettingsCache();
    clearExamAndSoalCache();
    clearResultCache();
    return JSON.stringify({ status: 'success', message: hasilSetup });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

// ==========================================
// API GURU & ADMIN: KELOMPOK PAKET, UJIAN & BANK SOAL (CACHED + PAGINATED)
// ==========================================

function getGuruKelasDanMapel(idGuru, namaGuru) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var guruData = buildGuruKelasDanMapelData(ss, idGuru, namaGuru);
    return JSON.stringify({
      status: 'success',
      data: guruData
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function normalizeUjianDateIsoServer(rawTanggal) {
  var s = String(rawTanggal || '').trim();
  if (!s || s === '-') return '';
  var isoM = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (isoM) {
    var m2 = ('0' + isoM[2]).slice(-2);
    var d2 = ('0' + isoM[3]).slice(-2);
    return isoM[1] + '-' + m2 + '-' + d2;
  }
  var dmyM = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (dmyM) {
    var dStr = ('0' + dmyM[1]).slice(-2);
    var mStr = ('0' + dmyM[2]).slice(-2);
    return dmyM[3] + '-' + mStr + '-' + dStr;
  }
  return '';
}

function extractExamStartMinutesServer(rawWaktu) {
  var s = String(rawWaktu || '').trim().replace(/\./g, ':');
  if (!s || s === '-') return 9999;
  var m = s.match(/(\d{1,2}):(\d{2})/);
  if (!m) return 9999;
  return (parseInt(m[1], 10) * 60) + parseInt(m[2], 10);
}

function formatIndoDatePartsServer(isoDateStr, fallbackHari) {
  var parts = String(isoDateStr || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!parts) {
    return {
      tanggalIso: 'FLEXIBLE',
      hariLabel: fallbackHari || 'Fleksibel',
      shortLabel: 'Jadwal Fleksibel',
      longLabel: 'Jadwal Fleksibel (Tanpa Tanggal Tetap)'
    };
  }
  var y = parseInt(parts[1], 10);
  var m = parseInt(parts[2], 10);
  var d = parseInt(parts[3], 10);
  var monthsShort = ['', 'Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  var monthsLong = ['', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  var hari = getIndonesianDayNameFromDateStr(isoDateStr) || fallbackHari || '';
  var hariShort = hari ? hari.slice(0, 3) : '';
  var dPadStr = ('0' + d).slice(-2);
  return {
    tanggalIso: isoDateStr,
    hariLabel: hari,
    shortLabel: (hariShort ? hariShort + ', ' : '') + dPadStr + ' ' + (monthsShort[m] || parts[2]) + ' ' + y,
    longLabel: (hari ? hari + ', ' : '') + String(d) + ' ' + (monthsLong[m] || parts[2]) + ' ' + y
  };
}

function getSemuaUjian(param) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var allUjian = getCachedAllUjian(ss);
    var nowServerWib = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');

    if (param && typeof param === 'string' && param.trim().indexOf('{') === 0) {
      var req = JSON.parse(param);
      var scope = (req.scope || '').trim().toLowerCase();
      var isAdminScope = (scope === 'admin');
      var mapelFilter = (req.mapel || '').trim().toLowerCase();
      var paketFilter = (req.paket || 'ALL').trim().toUpperCase();
      var kelasRaw = (req.kelas || '').trim();
      var kelasFilterLower = kelasRaw.toLowerCase();
      var kelasFilterNormLow = (kelasFilterLower && kelasFilterLower !== 'all' && kelasFilterLower !== 'semua_kelas')
        ? normalizeTingkatKelasSoal(kelasRaw).toLowerCase()
        : kelasFilterLower;
      var tanggalRaw = (req.tanggal || 'ALL').trim();
      var tanggalFilter = (!tanggalRaw || tanggalRaw.toUpperCase() === 'ALL')
        ? 'ALL'
        : (tanggalRaw.toUpperCase() === 'FLEXIBLE' ? 'FLEXIBLE' : (normalizeUjianDateIsoServer(tanggalRaw) || tanggalRaw));
      var searchQ = (req.search || '').trim().toLowerCase();
      var page = req.page || 1;
      var limit = req.limit || 15;

      var paketCounts = { ALL: 0, PAKET_A: 0, PAKET_B: 0, PAKET_C: 0 };
      var kelasCounts = {};
      var dateMap = {};
      var filtered = [];

      for (var i = 0; i < allUjian.length; i++) {
        var u = allUjian[i];
        if (mapelFilter && (u.Mata_Pelajaran || '').trim().toLowerCase() !== mapelFilter) continue;

        if (searchQ) {
          var hit = (u.Nama_Ujian || '').toLowerCase().indexOf(searchQ) !== -1 ||
                    (u.Mata_Pelajaran || '').toLowerCase().indexOf(searchQ) !== -1 ||
                    (u.Tingkat_Kelas || '').toLowerCase().indexOf(searchQ) !== -1 ||
                    (u.Kode_Token || '').toLowerCase().indexOf(searchQ) !== -1 ||
                    (u.Hari_Ujian || '').toLowerCase().indexOf(searchQ) !== -1 ||
                    (u.Tanggal_Ujian || '').toLowerCase().indexOf(searchQ) !== -1 ||
                    (u.Waktu_Ujian || '').toLowerCase().indexOf(searchQ) !== -1 ||
                    (u.ID_Ujian || '').toLowerCase().indexOf(searchQ) !== -1;
          if (!hit) continue;
        }

        if (!isAdminScope) {
          if (kelasFilterNormLow && kelasFilterNormLow !== 'all') {
            var ukLegacy = (u.Tingkat_Kelas || 'Semua Kelas').trim().toLowerCase();
            if (ukLegacy !== 'semua kelas' && ukLegacy !== kelasFilterNormLow) continue;
          }
          filtered.push(u);
          continue;
        }

        var rawUk = (u.Tingkat_Kelas || 'Semua Kelas').trim();
        var isSemuaKelasExam = (!rawUk || rawUk.toLowerCase() === 'semua kelas');
        var uKelasNorm = isSemuaKelasExam ? 'Semua Kelas' : normalizeTingkatKelasSoal(rawUk);
        var uKelasKey = isSemuaKelasExam ? 'SEMUA_KELAS' : uKelasNorm;
        var uPaketCode = isSemuaKelasExam ? 'ALL_KELAS' : getPaketInfoByKelas(uKelasNorm).code;

        paketCounts.ALL++;
        if (paketCounts.hasOwnProperty(uPaketCode)) {
          paketCounts[uPaketCode]++;
        }

        var matchPaket = (paketFilter === 'ALL' || uPaketCode === paketFilter);
        if (!matchPaket) continue;

        kelasCounts[uKelasKey] = (kelasCounts[uKelasKey] || 0) + 1;

        var matchKelas = true;
        if (kelasFilterNormLow && kelasFilterNormLow !== 'all') {
          if (kelasFilterNormLow === 'semua_kelas') {
            matchKelas = isSemuaKelasExam;
          } else {
            matchKelas = (!isSemuaKelasExam && uKelasNorm.toLowerCase() === kelasFilterNormLow);
          }
        }
        if (!matchKelas) continue;

        var dateIso = normalizeUjianDateIsoServer(u.Tanggal_Ujian) || 'FLEXIBLE';
        if (!dateMap[dateIso]) {
          var dInfo = formatIndoDatePartsServer(dateIso === 'FLEXIBLE' ? '' : dateIso, u.Hari_Ujian);
          dateMap[dateIso] = {
            tanggalIso: dateIso,
            hariLabel: dInfo.hariLabel,
            shortLabel: dInfo.shortLabel,
            longLabel: dInfo.longLabel,
            count: 0
          };
        }
        dateMap[dateIso].count++;

        if (tanggalFilter !== 'ALL' && dateIso !== tanggalFilter) continue;
        filtered.push(u);
      }

      var availableDates = [];
      if (isAdminScope) {
        var dateKeys = Object.keys(dateMap).sort(function (a, b) {
          if (a === 'FLEXIBLE') return 1;
          if (b === 'FLEXIBLE') return -1;
          return a.localeCompare(b);
        });
        for (var dk = 0; dk < dateKeys.length; dk++) {
          availableDates.push(dateMap[dateKeys[dk]]);
        }

        filtered.sort(function (a, b) {
          var da = normalizeUjianDateIsoServer(a.Tanggal_Ujian) || '9999-99-99';
          var db = normalizeUjianDateIsoServer(b.Tanggal_Ujian) || '9999-99-99';
          if (da !== db) return da.localeCompare(db);

          var ka = getKelasSortOrder(a.Tingkat_Kelas);
          var kb = getKelasSortOrder(b.Tingkat_Kelas);
          if (ka !== kb) return ka - kb;

          var ta = extractExamStartMinutesServer(a.Waktu_Ujian);
          var tb = extractExamStartMinutesServer(b.Waktu_Ujian);
          if (ta !== tb) return ta - tb;

          var ma = String(a.Mata_Pelajaran || '').trim().toLowerCase();
          var mb = String(b.Mata_Pelajaran || '').trim().toLowerCase();
          if (ma !== mb) return ma.localeCompare(mb);

          return String(a.ID_Ujian || '').localeCompare(String(b.ID_Ujian || ''));
        });
      }

      var paged = paginateArrayResult(filtered, page, limit);
      var respObj = {
        status: 'success',
        data: paged.items,
        pagination: paged.pagination,
        serverTimeWib: nowServerWib
      };
      if (isAdminScope) {
        respObj.paketCounts = paketCounts;
        respObj.kelasCounts = kelasCounts;
        respObj.availableDates = availableDates;
      }
      return JSON.stringify(respObj);
    }

    return JSON.stringify({ status: 'success', data: allUjian, serverTimeWib: nowServerWib });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function findDuplicateExamConflict(existingRows, canonicalMapelName, targetKelas, excludeExamId) {
  var targetMapelLow = String(canonicalMapelName || '').trim().toLowerCase();
  if (!targetMapelLow || !existingRows || existingRows.length <= 1) return null;

  var rawTargetKelas = String(targetKelas || 'Semua Kelas').trim();
  var targetKelasLow = (rawTargetKelas.toLowerCase() === 'semua kelas')
    ? 'semua kelas'
    : normalizeTingkatKelasSoal(rawTargetKelas).toLowerCase();
  var excludeClean = String(excludeExamId || '').trim();

  for (var i = 1; i < existingRows.length; i++) {
    var row = existingRows[i];
    if (!row) continue;
    var rowId = String(row[0] || '').trim();
    if (excludeClean && rowId === excludeClean) continue;

    var rowMapel = String(row[2] || '').trim();
    if (!rowMapel || rowMapel.toLowerCase() !== targetMapelLow) continue;

    var rawRowKelas = String(row[3] || 'Semua Kelas').trim();
    var rowKelasNorm = (rawRowKelas.toLowerCase() === 'semua kelas')
      ? 'Semua Kelas'
      : normalizeTingkatKelasSoal(rawRowKelas);
    var rowKelasLow = rowKelasNorm.toLowerCase();

    if (rowKelasLow === targetKelasLow || rowKelasLow === 'semua kelas' || targetKelasLow === 'semua kelas') {
      return {
        ID_Ujian: rowId,
        Nama_Ujian: String(row[1] || '').trim(),
        Mata_Pelajaran: rowMapel,
        Tingkat_Kelas: rowKelasNorm
      };
    }
  }
  return null;
}

function simpanDataUjian(payloadStr) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var payload = JSON.parse(payloadStr);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Ujian');
    var headerUjianBaru = ['ID_Ujian', 'Nama_Ujian', 'Mata_Pelajaran', 'Tingkat_Kelas', 'Kode_Token', 'Durasi_Menit', 'Status_Aktif', 'Hari_Ujian', 'Tanggal_Ujian', 'Waktu_Ujian'];

    if (!sheet) {
      sheet = ss.insertSheet('Ujian');
      sheet.getRange(1, 1, 1, headerUjianBaru.length).setValues([headerUjianBaru]);
      formatNewHeaderRow(sheet, headerUjianBaru.length);
    } else if (sheet.getLastColumn() < headerUjianBaru.length) {
      sheet.getRange(1, 1, 1, headerUjianBaru.length).setValues([headerUjianBaru]);
      formatNewHeaderRow(sheet, headerUjianBaru.length);
    }

    var namaUjian = (payload.Nama_Ujian || '').trim();
    var mapelInput = (payload.Mata_Pelajaran || '').trim();
    var targetKelasRaw = (payload.Tingkat_Kelas || 'Semua Kelas').trim();
    var targetKelas = (targetKelasRaw.toLowerCase() === 'semua kelas')
      ? 'Semua Kelas'
      : normalizeTingkatKelasSoal(targetKelasRaw);

    if (!namaUjian || !mapelInput) {
      return JSON.stringify({
        status: 'error',
        message: 'Nama Ujian dan Mata Pelajaran wajib diisi!'
      });
    }

    var allMasterMapel = getCachedAllMapel(ss);
    var matchedMapelObj = resolveMapelInfoByNameAndKelas(ss, mapelInput, targetKelas);

    if (allMasterMapel.length > 0 && !matchedMapelObj) {
      return JSON.stringify({
        status: 'error',
        message: 'Mata Pelajaran "' + mapelInput + '" belum terdaftar di menu Mata Pelajaran! Silakan pilih mata pelajaran yang sudah ada.'
      });
    }

    var canonicalMapelName = matchedMapelObj ? (matchedMapelObj.Nama_Mapel || mapelInput).trim() : mapelInput;
    if (targetKelas === 'Semua Kelas' && matchedMapelObj && matchedMapelObj.Tingkat_Kelas) {
      targetKelas = normalizeTingkatKelasSoal(matchedMapelObj.Tingkat_Kelas);
    }

    var finalToken = (matchedMapelObj && matchedMapelObj.Token_Mapel)
      ? String(matchedMapelObj.Token_Mapel).trim().toUpperCase()
      : (payload.Kode_Token || '').trim().toUpperCase();

    if (!finalToken) {
      return JSON.stringify({
        status: 'error',
        message: 'Token Mata Pelajaran tidak ditemukan! Pastikan mata pelajaran sudah memiliki Token.'
      });
    }

    var tanggalUjian = (payload.Tanggal_Ujian || '-').trim();
    if (!tanggalUjian) tanggalUjian = '-';

    var hariUjian = (payload.Hari_Ujian || '').trim();
    if ((!hariUjian || hariUjian === '-') && tanggalUjian !== '-') {
      hariUjian = getIndonesianDayNameFromDateStr(tanggalUjian) || '-';
    }
    if (!hariUjian) hariUjian = '-';

    var waktuUjian = (payload.Waktu_Ujian || '').trim();
    if (!waktuUjian) {
      var jamMulai = (payload.Jam_Mulai || '').trim();
      var jamSelesai = (payload.Jam_Selesai || '').trim();
      if (jamMulai && jamSelesai) {
        waktuUjian = jamMulai + ' - ' + jamSelesai;
      } else if (jamMulai) {
        waktuUjian = jamMulai;
      } else {
        waktuUjian = '-';
      }
    }

    var durasiMenit = (payload.Durasi_Menit !== undefined && payload.Durasi_Menit !== null && String(payload.Durasi_Menit).trim() !== '')
      ? String(payload.Durasi_Menit).trim()
      : '60';
    var statusAktif = (payload.Status_Aktif || 'Aktif').trim();

    var data = readSheetDataFast(sheet, headerUjianBaru.length);
    var isUpdate = false;
    var rowIndex = -1;
    var finalId = (payload.ID_Ujian || '').trim();

    if (finalId !== '') {
      for (var i = 1; i < data.length; i++) {
        if ((data[i][0] || '').trim() === finalId) {
          rowIndex = i + 1;
          isUpdate = true;
          break;
        }
      }
    }

    var dupConflict = findDuplicateExamConflict(data, canonicalMapelName, targetKelas, isUpdate ? finalId : '');
    if (dupConflict) {
      return JSON.stringify({
        status: 'error',
        message: 'Jadwal ujian untuk mata pelajaran "' + canonicalMapelName + '" (' + dupConflict.Tingkat_Kelas + ') sudah ada (' + dupConflict.ID_Ujian + ' - ' + (dupConflict.Nama_Ujian || canonicalMapelName) + '). Edit atau hapus jadwal tersebut terlebih dahulu.'
      });
    }

    if (!isUpdate) {
      finalId = generateSequentialID('Ujian', 'EXAM');
    }

    var rowData = [
      finalId,
      namaUjian,
      canonicalMapelName,
      targetKelas,
      finalToken,
      durasiMenit,
      statusAktif,
      hariUjian,
      tanggalUjian,
      waktuUjian
    ];

    if (isUpdate) {
      sheet.getRange(rowIndex, 1, 1, rowData.length).setValues([rowData]);
      formatNewAppendedRow(sheet, rowIndex, rowData.length);
    } else {
      sheet.appendRow(rowData);
      formatNewAppendedRow(sheet, sheet.getLastRow(), rowData.length);
    }
    
    SpreadsheetApp.flush();
    clearExamAndSoalCache();
    return JSON.stringify({
      status: 'success',
      message: 'Jadwal Ujian "' + namaUjian + '" (' + canonicalMapelName + ' • ' + targetKelas + ') berhasil disimpan dengan Token ' + finalToken + '!',
      serverTimeWib: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'),
      data: {
        ID_Ujian: finalId,
        Nama_Ujian: namaUjian,
        Mata_Pelajaran: canonicalMapelName,
        Tingkat_Kelas: targetKelas,
        Kode_Token: finalToken,
        Durasi_Menit: durasiMenit,
        Status_Aktif: statusAktif,
        Hari_Ujian: hariUjian,
        Tanggal_Ujian: tanggalUjian,
        Waktu_Ujian: waktuUjian
      }
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  } finally {
    try { lock.releaseLock(); } catch (err) {}
  }
}

// Simpan banyak jadwal ujian sekaligus (Multi-Mapel & Multi-Kelas untuk Super Admin)
function simpanBatchDataUjian(payloadStr) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var payload = JSON.parse(payloadStr);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Ujian');
    var headerUjianBaru = ['ID_Ujian', 'Nama_Ujian', 'Mata_Pelajaran', 'Tingkat_Kelas', 'Kode_Token', 'Durasi_Menit', 'Status_Aktif', 'Hari_Ujian', 'Tanggal_Ujian', 'Waktu_Ujian'];

    if (!sheet) {
      sheet = ss.insertSheet('Ujian');
      sheet.getRange(1, 1, 1, headerUjianBaru.length).setValues([headerUjianBaru]);
      formatNewHeaderRow(sheet, headerUjianBaru.length);
    } else if (sheet.getLastColumn() < headerUjianBaru.length) {
      sheet.getRange(1, 1, 1, headerUjianBaru.length).setValues([headerUjianBaru]);
      formatNewHeaderRow(sheet, headerUjianBaru.length);
    }

    var namaUjian = (payload.Nama_Ujian || '').trim();
    var items = Array.isArray(payload.Items) ? payload.Items : [];
    if (!namaUjian) {
      return JSON.stringify({ status: 'error', message: 'Nama Ujian wajib diisi!' });
    }
    if (items.length === 0) {
      return JSON.stringify({ status: 'error', message: 'Pilih minimal 1 mata pelajaran terlebih dahulu!' });
    }

    var tanggalUjian = (payload.Tanggal_Ujian || '-').trim();
    if (!tanggalUjian) tanggalUjian = '-';
    var hariUjian = (payload.Hari_Ujian || '').trim();
    if ((!hariUjian || hariUjian === '-') && tanggalUjian !== '-') {
      hariUjian = getIndonesianDayNameFromDateStr(tanggalUjian) || '-';
    }
    if (!hariUjian) hariUjian = '-';

    var jamMulai = (payload.Jam_Mulai || '').trim().replace('.', ':');
    var jamSelesai = (payload.Jam_Selesai || '').trim().replace('.', ':');
    var waktuUjian = (payload.Waktu_Ujian || '').trim();
    if (!waktuUjian) {
      if (jamMulai && jamSelesai) waktuUjian = jamMulai + ' - ' + jamSelesai;
      else if (jamMulai) waktuUjian = jamMulai;
      else waktuUjian = '-';
    }

    var durasiMenit = (payload.Durasi_Menit !== undefined && payload.Durasi_Menit !== null && String(payload.Durasi_Menit).trim() !== '')
      ? String(payload.Durasi_Menit).trim()
      : '60';
    var statusAktif = (payload.Status_Aktif || 'Aktif').trim();

    var data = readSheetDataFast(sheet, headerUjianBaru.length);
    var maxNum = 0;
    for (var r = 1; r < data.length; r++) {
      var rawId = String(data[r][0] || '').trim();
      var parts = rawId.split('-');
      if (parts.length > 1) {
        var parsedN = parseInt(parts[1], 10);
        if (!isNaN(parsedN) && parsedN > maxNum) maxNum = parsedN;
      }
    }

    var existingAndPendingRows = data.slice();
    var seenKey = {};
    var rowsToInsert = [];
    var createdObjects = [];
    var skippedList = [];

    for (var idx = 0; idx < items.length; idx++) {
      var item = items[idx] || {};
      var mapelInput = (item.Mata_Pelajaran || '').trim();
      var rawKelas = (item.Tingkat_Kelas || 'Semua Kelas').trim();
      var targetKelas = (rawKelas.toLowerCase() === 'semua kelas')
        ? 'Semua Kelas'
        : normalizeTingkatKelasSoal(rawKelas);
      if (!mapelInput) continue;

      var matchedMapelObj = resolveMapelInfoByNameAndKelas(ss, mapelInput, targetKelas);
      if (!matchedMapelObj) {
        skippedList.push(mapelInput + ' (' + targetKelas + '): belum terdaftar di menu Mata Pelajaran');
        continue;
      }

      var canonicalMapelName = (matchedMapelObj.Nama_Mapel || mapelInput).trim();
      if (matchedMapelObj.Tingkat_Kelas) {
        targetKelas = normalizeTingkatKelasSoal(matchedMapelObj.Tingkat_Kelas);
      }
      var finalToken = matchedMapelObj.Token_Mapel
        ? String(matchedMapelObj.Token_Mapel).trim().toUpperCase()
        : '';
      if (!finalToken) {
        skippedList.push(canonicalMapelName + ' (' + targetKelas + '): token mapel kosong');
        continue;
      }

      var dedupKey = targetKelas.toLowerCase() + '||' + canonicalMapelName.toLowerCase();
      if (seenKey[dedupKey]) continue;

      var dupConflict = findDuplicateExamConflict(existingAndPendingRows, canonicalMapelName, targetKelas, '');
      if (dupConflict) {
        skippedList.push(canonicalMapelName + ' (' + targetKelas + '): sudah memiliki jadwal ujian (' + dupConflict.ID_Ujian + ')');
        continue;
      }
      seenKey[dedupKey] = true;

      maxNum += 1;
      var formattedNum = maxNum >= 10000 ? String(maxNum) : ('0000' + maxNum).slice(-4);
      var newId = 'EXAM-' + formattedNum;

      var newRowArr = [
        newId,
        namaUjian,
        canonicalMapelName,
        targetKelas,
        finalToken,
        durasiMenit,
        statusAktif,
        hariUjian,
        tanggalUjian,
        waktuUjian
      ];
      rowsToInsert.push(newRowArr);
      existingAndPendingRows.push(newRowArr);
      createdObjects.push({
        ID_Ujian: newId,
        Nama_Ujian: namaUjian,
        Mata_Pelajaran: canonicalMapelName,
        Tingkat_Kelas: targetKelas,
        Kode_Token: finalToken,
        Durasi_Menit: durasiMenit,
        Status_Aktif: statusAktif,
        Hari_Ujian: hariUjian,
        Tanggal_Ujian: tanggalUjian,
        Waktu_Ujian: waktuUjian
      });
    }

    if (rowsToInsert.length === 0) {
      return JSON.stringify({
        status: 'error',
        message: skippedList.length > 0
          ? ('Gagal membuat jadwal: ' + skippedList.join('; '))
          : 'Tidak ada mata pelajaran valid yang dipilih.'
      });
    }

    var startRow = Math.max(2, sheet.getLastRow() + 1);
    var writeRange = sheet.getRange(startRow, 1, rowsToInsert.length, headerUjianBaru.length);
    writeRange.setNumberFormat('@');
    writeRange.setValues(rowsToInsert);
    writeRange
      .setBackground('#FFFFFF')
      .setFontColor('#1E293B')
      .setFontWeight('normal')
      .setHorizontalAlignment('left')
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);

    SpreadsheetApp.flush();
    clearExamAndSoalCache();

    var msg = rowsToInsert.length + ' jadwal ujian "' + namaUjian + '" berhasil dibuat!';
    if (skippedList.length > 0) {
      msg += ' (' + skippedList.length + ' dilewati karena sudah ada jadwal / data belum lengkap)';
    }

    return JSON.stringify({
      status: 'success',
      message: msg,
      serverTimeWib: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'),
      data: createdObjects,
      skipped: skippedList
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  } finally {
    try { lock.releaseLock(); } catch (err) {}
  }
}

// Edit cepat Tanggal & Waktu pelaksanaan ujian secara real-time
function updateWaktuUjianRealtime(payloadStr) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var payload = JSON.parse(payloadStr);
    var idUjian = (payload.ID_Ujian || '').trim();
    var tanggalUjian = (payload.Tanggal_Ujian || '').trim();
    var jamMulai = (payload.Jam_Mulai || '').trim().replace('.', ':');
    var jamSelesai = (payload.Jam_Selesai || '').trim().replace('.', ':');

    if (!idUjian) {
      return JSON.stringify({ status: 'error', message: 'ID Ujian tidak ditemukan.' });
    }
    if (!tanggalUjian || !jamMulai || !jamSelesai) {
      return JSON.stringify({ status: 'error', message: 'Tanggal, Jam Mulai, dan Jam Selesai wajib diisi.' });
    }

    var pStart = jamMulai.split(':');
    var pEnd = jamSelesai.split(':');
    if (pStart.length !== 2 || pEnd.length !== 2) {
      return JSON.stringify({ status: 'error', message: 'Format jam tidak valid (gunakan JJ:MM).' });
    }
    var sH = parseInt(pStart[0], 10);
    var sM = parseInt(pStart[1], 10);
    var eH = parseInt(pEnd[0], 10);
    var eM = parseInt(pEnd[1], 10);
    if (isNaN(sH) || isNaN(sM) || isNaN(eH) || isNaN(eM)) {
      return JSON.stringify({ status: 'error', message: 'Format jam tidak valid.' });
    }
    var startTotal = (sH * 60) + sM;
    var endTotal = (eH * 60) + eM;
    if (endTotal <= startTotal) {
      return JSON.stringify({ status: 'error', message: 'Jam Selesai harus lebih besar dari Jam Mulai.' });
    }

    var jamMulaiNorm = ('0' + sH).slice(-2) + ':' + ('0' + sM).slice(-2);
    var jamSelesaiNorm = ('0' + eH).slice(-2) + ':' + ('0' + eM).slice(-2);
    var waktuUjian = jamMulaiNorm + ' - ' + jamSelesaiNorm;
    var hariUjian = getIndonesianDayNameFromDateStr(tanggalUjian) || '-';

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Ujian');
    if (!sheet) {
      return JSON.stringify({ status: 'error', message: 'Sheet Ujian belum ditemukan.' });
    }

    var data = readSheetDataFast(sheet, 10);
    var rowIndex = -1;
    var existingRow = null;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0] || '').trim() === idUjian) {
        rowIndex = i + 1;
        existingRow = data[i];
        break;
      }
    }
    if (rowIndex === -1 || !existingRow) {
      return JSON.stringify({ status: 'error', message: 'Jadwal ujian "' + idUjian + '" tidak ditemukan di Spreadsheet.' });
    }

    var durasiInput = payload.Durasi_Menit !== undefined && payload.Durasi_Menit !== null
      ? parseInt(String(payload.Durasi_Menit).trim(), 10)
      : NaN;
    var calcDiff = endTotal - startTotal;
    var durasiMenit = (!isNaN(durasiInput) && durasiInput >= 5)
      ? String(durasiInput)
      : (calcDiff >= 5 ? String(calcDiff) : String(existingRow[5] || '60').trim());

    sheet.getRange(rowIndex, 6).setNumberFormat('@').setValue(durasiMenit);
    sheet.getRange(rowIndex, 8, 1, 3).setNumberFormat('@').setValues([[hariUjian, tanggalUjian, waktuUjian]]);

    SpreadsheetApp.flush();
    clearExamAndSoalCache();

    return JSON.stringify({
      status: 'success',
      message: 'Jadwal "' + String(existingRow[2] || '') + '" (' + String(existingRow[3] || '') + ') diperbarui ke ' + hariUjian + ', ' + tanggalUjian + ' (' + waktuUjian + ' WIB).',
      serverTimeWib: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'),
      data: {
        ID_Ujian: idUjian,
        Nama_Ujian: String(existingRow[1] || '').trim(),
        Mata_Pelajaran: String(existingRow[2] || '').trim(),
        Tingkat_Kelas: String(existingRow[3] || '').trim(),
        Kode_Token: String(existingRow[4] || '').trim(),
        Durasi_Menit: durasiMenit,
        Status_Aktif: String(existingRow[6] || 'Aktif').trim(),
        Hari_Ujian: hariUjian,
        Tanggal_Ujian: tanggalUjian,
        Waktu_Ujian: waktuUjian
      }
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  } finally {
    try { lock.releaseLock(); } catch (err) {}
  }
}

function ensureDriveFolderByName(folderName) {
  var folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(folderName);
}

// Fungsi khusus untuk memicu & memverifikasi izin baca-tulis penuh Google Drive (DriveApp) dari editor Apps Script
function otorisasiGoogleDrive(returnJsonOnly) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sysConfig = readSystemSettingsMap(ss);
    var schoolClean = (sysConfig.Nama_Sekolah || 'PKBM_Assolahiyah').replace(/[^a-zA-Z0-9_-]/g, '_');
    var imgFolderName = 'Gambar_Soal_' + schoolClean;
    var audioFolderName = 'Audio_Pengawas_' + schoolClean;

    var imgFolder = ensureDriveFolderByName(imgFolderName);
    var audioFolder = ensureDriveFolderByName(audioFolderName);

    // Uji tulis & hapus file sementara agar yakin scope penuh https://www.googleapis.com/auth/drive benar-benar aktif
    var probeFile = audioFolder.createFile('__tes_izin_drive_cbt.txt', 'OK', MimeType.PLAIN_TEXT);
    probeFile.setTrashed(true);

    var okMsg = 'Otorisasi Google Drive BERHASIL! Folder "' + imgFolder.getName() + '" & "' + audioFolder.getName() + '" siap digunakan untuk upload audio & gambar.';
    Logger.log(okMsg);
    return JSON.stringify({
      status: 'success',
      message: okMsg
    });
  } catch (e) {
    var errMsg = 'GAGAL OTORISASI GOOGLE DRIVE: ' + e.toString() + ' — Pastikan file manifest appsscript.json mencantumkan scope drive, cabut akses lama di myaccount.google.com/permissions bila perlu, lalu saat popup Review Permissions centang SEMUA kotak izin Google Drive.';
    Logger.log(errMsg);
    if (returnJsonOnly === true) {
      return JSON.stringify({
        status: 'error',
        message: errMsg
      });
    }
    throw new Error(errMsg);
  }
}

// Unggah File Gambar Soal Langsung ke Google Drive (Dengan Auto-Fallback Anti-Gagal untuk URL /exec & Workspace)
function uploadGambarSoalDrive(payloadStr) {
  try {
    if (!payloadStr) {
      return JSON.stringify({ status: 'error', message: 'Data file gambar kosong.' });
    }
    var payload = JSON.parse(payloadStr);
    var rawInput = (payload.base64Data || '').trim();
    var mimeType = (payload.mimeType || 'image/jpeg').trim().toLowerCase();
    var originalName = (payload.fileName || 'gambar_soal.jpg').trim();
    var mapelLabel = (payload.mapel || 'Soal').trim();
    var kelasLabel = (payload.kelas || '').trim();

    if (!rawInput) {
      return JSON.stringify({ status: 'error', message: 'Data file gambar kosong atau gagal dibaca.' });
    }

    var rawBase64 = rawInput;
    if (rawBase64.indexOf('data:') === 0) {
      var commaPos = rawBase64.indexOf(',');
      if (commaPos !== -1) {
        var metaHeader = rawBase64.substring(5, commaPos);
        var semiPos = metaHeader.indexOf(';');
        if (semiPos !== -1) {
          mimeType = metaHeader.substring(0, semiPos).trim().toLowerCase();
        }
        rawBase64 = rawBase64.substring(commaPos + 1).trim();
      }
    }

    if (mimeType.indexOf('image/') !== 0) {
      return JSON.stringify({ status: 'error', message: 'Format file tidak didukung! Harap unggah file gambar (JPG, PNG, atau WEBP).' });
    }

    var fullDataUrl = (rawInput.indexOf('data:') === 0)
      ? rawInput
      : ('data:' + mimeType + ';base64,' + rawBase64);

    var bytes = Utilities.base64Decode(rawBase64);
    if (!bytes || bytes.length === 0) {
      return JSON.stringify({ status: 'error', message: 'Gagal memproses isi file gambar.' });
    }
    if (bytes.length > 8 * 1024 * 1024) {
      return JSON.stringify({ status: 'error', message: 'Ukuran file gambar terlalu besar (maksimal 8 MB).' });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sysConfig = readSystemSettingsMap(ss);
    var schoolClean = (sysConfig.Nama_Sekolah || 'PKBM_Assolahiyah').replace(/[^a-zA-Z0-9_-]/g, '_');
    var folderName = 'Gambar_Soal_' + schoolClean;

    var ext = 'jpg';
    if (mimeType === 'image/png') ext = 'png';
    else if (mimeType === 'image/webp') ext = 'webp';
    else if (mimeType === 'image/gif') ext = 'gif';

    var timestampStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd_HHmmss');
    var prefixClean = (mapelLabel + (kelasLabel ? '_' + kelasLabel : '')).replace(/[^a-zA-Z0-9_-]/g, '_').substring(0, 35);
    var randSuffix = Math.random().toString(36).substring(2, 6).toUpperCase();
    var finalFileName = (prefixClean ? prefixClean + '_' : 'SOAL_') + timestampStr + '_' + randSuffix + '.' + ext;

    try {
      var folder = ensureDriveFolderByName(folderName);

      var blob = Utilities.newBlob(bytes, mimeType, finalFileName);
      var file = folder.createFile(blob);

      try {
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (shareErr) {}

      var fileId = file.getId();
      var directImageUrl = 'https://lh3.googleusercontent.com/d/' + fileId;

      return JSON.stringify({
        status: 'success',
        storageMode: 'drive',
        message: 'Gambar soal berhasil diunggah ke Google Drive!',
        data: {
          fileId: fileId,
          fileName: finalFileName,
          originalName: originalName,
          imageUrl: directImageUrl
        }
      });
    } catch (driveErr) {
      var driveErrStr = driveErr.toString();

      if (fullDataUrl.length <= 48000) {
        return JSON.stringify({
          status: 'success',
          storageMode: 'sheet_fallback',
          message: 'Gambar soal berhasil dilampirkan (Mode Penyimpanan Langsung)!',
          data: {
            fileId: 'INLINE_SHEET',
            fileName: finalFileName,
            originalName: originalName,
            imageUrl: fullDataUrl
          }
        });
      }

      return JSON.stringify({
        status: 'fallback_compress',
        driveError: driveErrStr,
        message: 'Mengoptimalkan ukuran foto untuk penyimpanan langsung...'
      });
    }
  } catch (e) {
    return JSON.stringify({
      status: 'error',
      message: 'Gagal memproses unggahan gambar: ' + e.toString()
    });
  }
}

function buildAudioDriveUploadErrorMessage(driveErr) {
  var detail = driveErr ? driveErr.toString() : 'Unknown Drive error';
  var isPermErr = /permission|authoriz|driveapp|access|scope|izin/i.test(detail);
  if (isPermErr) {
    return 'Izin Google Drive pada Apps Script belum aktif. Pastikan manifest appsscript.json mencantumkan scope drive, jalankan fungsi otorisasiGoogleDrive di editor Apps Script (centang semua kotak izin Drive), lalu Deploy > Kelola deployment > Edit > Versi baru > Deploy. (Detail: ' + detail + ')';
  }
  return 'Gagal mengunggah audio ke Google Drive (file > 35 KB wajib tersimpan di Drive): ' + detail;
}

// Unggah File Audio Peringatan Kustom Admin ke Google Drive (dengan fallback inline jika kecil)
function uploadAudioPelanggaranDrive(payloadStr) {
  try {
    if (!payloadStr) {
      return JSON.stringify({ status: 'error', message: 'Data file audio kosong.' });
    }
    var payload = JSON.parse(payloadStr);
    var rawInput = (payload.base64Data || '').trim();
    var mimeType = (payload.mimeType || 'audio/mpeg').trim().toLowerCase();
    var originalName = (payload.fileName || 'suara_peringatan.mp3').trim();

    if (!rawInput) {
      return JSON.stringify({ status: 'error', message: 'File audio kosong atau gagal dibaca.' });
    }

    var rawBase64 = rawInput;
    if (rawBase64.indexOf('data:') === 0) {
      var commaPos = rawBase64.indexOf(',');
      if (commaPos !== -1) {
        var metaHeader = rawBase64.substring(5, commaPos);
        var semiPos = metaHeader.indexOf(';');
        if (semiPos !== -1) {
          mimeType = metaHeader.substring(0, semiPos).trim().toLowerCase();
        }
        rawBase64 = rawBase64.substring(commaPos + 1).trim();
      }
    }

    if (mimeType.indexOf('audio/') !== 0 && mimeType !== 'application/ogg') {
      return JSON.stringify({ status: 'error', message: 'Format file tidak didukung! Harap unggah file audio (MP3, WAV, OGG, atau M4A).' });
    }

    var fullDataUrl = (rawInput.indexOf('data:') === 0)
      ? rawInput
      : ('data:' + mimeType + ';base64,' + rawBase64);

    var bytes = Utilities.base64Decode(rawBase64);
    if (!bytes || bytes.length === 0) {
      return JSON.stringify({ status: 'error', message: 'Gagal memproses isi file audio.' });
    }
    if (bytes.length > 4 * 1024 * 1024) {
      return JSON.stringify({ status: 'error', message: 'Ukuran file audio maksimal 4 MB.' });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sysConfig = readSystemSettingsMap(ss);
    var schoolClean = (sysConfig.Nama_Sekolah || 'PKBM_Assolahiyah').replace(/[^a-zA-Z0-9_-]/g, '_');
    var folderName = 'Audio_Pengawas_' + schoolClean;

    var ext = 'mp3';
    if (mimeType.indexOf('wav') !== -1) ext = 'wav';
    else if (mimeType.indexOf('ogg') !== -1) ext = 'ogg';
    else if (mimeType.indexOf('mp4') !== -1 || mimeType.indexOf('m4a') !== -1) ext = 'm4a';

    var timestampStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd_HHmmss');
    var finalFileName = 'Suara_Pengawas_' + timestampStr + '.' + ext;

    try {
      var folder = ensureDriveFolderByName(folderName);

      var blob = Utilities.newBlob(bytes, mimeType, finalFileName);
      var file = folder.createFile(blob);

      try {
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (shareErr) {}

      var fileId = file.getId();
      var directAudioUrl = 'https://docs.google.com/uc?export=download&id=' + fileId;

      return JSON.stringify({
        status: 'success',
        storageMode: 'drive',
        message: 'File audio peringatan berhasil diunggah ke Google Drive!',
        data: {
          fileId: fileId,
          fileName: finalFileName,
          originalName: originalName,
          audioUrl: directAudioUrl
        }
      });
    } catch (driveErr) {
      if (fullDataUrl.length <= 48000) {
        return JSON.stringify({
          status: 'success',
          storageMode: 'sheet_fallback',
          message: 'File audio peringatan berhasil dilampirkan!',
          data: {
            fileId: 'INLINE_SHEET',
            fileName: finalFileName,
            originalName: originalName,
            audioUrl: fullDataUrl
          }
        });
      }
      return JSON.stringify({
        status: 'error',
        driveError: driveErr ? driveErr.toString() : '',
        message: buildAudioDriveUploadErrorMessage(driveErr)
      });
    }
  } catch (e) {
    return JSON.stringify({
      status: 'error',
      message: 'Gagal memproses unggahan audio: ' + e.toString()
    });
  }
}

// Membaca file audio peringatan dari Google Drive sebagai data URL Base64 (fallback bebas blokir CORB/redirect browser)
function getCustomViolationAudioData(fileUrlOrId) {
  try {
    var raw = String(fileUrlOrId || '').trim();
    if (!raw) {
      return JSON.stringify({ status: 'error', message: 'ID file audio kosong.' });
    }
    var fileId = '';
    var m1 = raw.match(/\/file\/d\/([a-zA-Z0-9_-]+)/);
    var m2 = raw.match(/[?&]id=([a-zA-Z0-9_-]+)/);
    if (m1 && m1[1]) fileId = m1[1];
    else if (m2 && m2[1]) fileId = m2[1];
    else if (/^[a-zA-Z0-9_-]{10,120}$/.test(raw)) fileId = raw;

    if (!fileId) {
      return JSON.stringify({ status: 'error', message: 'ID Google Drive audio tidak dikenali.' });
    }

    var file = DriveApp.getFileById(fileId);
    var blob = file.getBlob();
    var bytes = blob.getBytes();
    if (!bytes || bytes.length === 0) {
      return JSON.stringify({ status: 'error', message: 'Isi file audio Drive kosong.' });
    }
    if (bytes.length > 4 * 1024 * 1024) {
      return JSON.stringify({ status: 'error', message: 'Ukuran file audio melebihi 4 MB.' });
    }

    var mimeType = String(blob.getContentType() || '').trim().toLowerCase();
    if (!mimeType || (mimeType.indexOf('audio/') !== 0 && mimeType !== 'application/ogg')) {
      var nameLow = String(file.getName() || '').toLowerCase();
      if (/\.wav$/i.test(nameLow)) mimeType = 'audio/wav';
      else if (/\.ogg$/i.test(nameLow)) mimeType = 'audio/ogg';
      else if (/\.m4a$/i.test(nameLow)) mimeType = 'audio/mp4';
      else mimeType = 'audio/mpeg';
    }

    var dataUrl = 'data:' + mimeType + ';base64,' + Utilities.base64Encode(bytes);
    return JSON.stringify({
      status: 'success',
      mimeType: mimeType,
      dataUrl: dataUrl
    });
  } catch (e) {
    return JSON.stringify({
      status: 'error',
      message: 'Gagal memuat audio Drive: ' + e.toString()
    });
  }
}

function simpanDataSoal(payloadStr) {
  var lock = LockService.getScriptLock();
  var lockAcquired = false;
  try {
    lock.waitLock(15000);
    lockAcquired = true;
    var payload = JSON.parse(payloadStr);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Soal');
    var data = readSheetDataFast(sheet, 12);
    
    var isUpdate = false;
    var rowIndex = -1;
    var finalId = (payload.ID_Soal || '').trim();
    var normalizedKelas = normalizeTingkatKelasSoal(payload.Tingkat_Kelas);
    var targetMapelLower = (payload.Mata_Pelajaran || '').trim().toLowerCase();
    var targetKelasLower = normalizedKelas.toLowerCase();
    var gambarUrlClean = (payload.Gambar_URL || '').trim();

    if (gambarUrlClean.length > 49500) {
      return JSON.stringify({
        status: 'error',
        message: 'Ukuran data gambar melebihi batas sel database. Silakan pilih ulang foto agar dikompresi otomatis.'
      });
    }

    if (finalId !== "") {
      for (var i = 1; i < data.length; i++) {
        if ((data[i][0] || '').trim() === finalId &&
            (data[i][1] || '').trim().toLowerCase() === targetMapelLower &&
            normalizeTingkatKelasSoal(data[i][2]).toLowerCase() === targetKelasLower) {
          rowIndex = i + 1;
          isUpdate = true;
          break;
        }
      }

      if (!isUpdate) {
        for (var j = 1; j < data.length; j++) {
          if ((data[j][0] || '').trim() === finalId) {
            rowIndex = j + 1;
            isUpdate = true;
            break;
          }
        }
      }
    }

    if (!isUpdate) {
      finalId = generateSequentialSoalID(sheet, payload.Mata_Pelajaran, normalizedKelas);
    }

    var rowData = [
      finalId,
      payload.Mata_Pelajaran,
      normalizedKelas,
      payload.Tipe_Soal,
      payload.Pertanyaan,
      gambarUrlClean,
      payload.Opsi_A,
      payload.Opsi_B,
      payload.Opsi_C,
      payload.Opsi_D,
      payload.Opsi_E,
      payload.Kunci_Jawaban
    ];

    var targetWriteRow = isUpdate ? rowIndex : (Math.max(sheet.getLastRow(), 1) + 1);
    writePlainTextRowsFormatted(sheet, targetWriteRow, [rowData], rowData.length);

    if (payload.Nama_Guru && payload.Nama_Guru.trim() !== '') {
      var sheetMapel = ss.getSheetByName('Mata_Pelajaran');
      if (sheetMapel && sheetMapel.getLastRow() > 1) {
        var dataMapel = readSheetDataFast(sheetMapel, 5);
        for (var m = 1; m < dataMapel.length; m++) {
          var mNama = (dataMapel[m][1] || '').trim().toLowerCase();
          var mKelas = normalizeTingkatKelasSoal(dataMapel[m][2]).toLowerCase();
          if (mNama === targetMapelLower && mKelas === targetKelasLower) {
            if (isMapelBelumDiampu(dataMapel[m][3], dataMapel[m][4])) {
              sheetMapel.getRange(m + 1, 4, 1, 2).setValues([[payload.ID_Guru || '-', payload.Nama_Guru.trim()]]);
            }
            break;
          }
        }
      }
    }
    
    SpreadsheetApp.flush();
    clearExamAndSoalCache();
    clearMasterCache();
    var pInfo = getPaketInfoByKelas(normalizedKelas);
    return JSON.stringify({
      status: 'success',
      message: 'Data Soal berhasil disimpan!',
      data: {
        ID_Soal: finalId,
        Mata_Pelajaran: payload.Mata_Pelajaran,
        Tingkat_Kelas: normalizedKelas,
        Paket_Code: pInfo.code,
        Paket_Label: pInfo.label,
        Tipe_Soal: payload.Tipe_Soal,
        Pertanyaan: payload.Pertanyaan,
        Gambar_URL: gambarUrlClean,
        Opsi_A: payload.Opsi_A || '',
        Opsi_B: payload.Opsi_B || '',
        Opsi_C: payload.Opsi_C || '',
        Opsi_D: payload.Opsi_D || '',
        Opsi_E: payload.Opsi_E || '',
        Kunci_Jawaban: payload.Kunci_Jawaban || ''
      }
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  } finally {
    if (lockAcquired) {
      try { lock.releaseLock(); } catch (lockErr) {}
    }
  }
}

// Menyimpan Puluhan/Ratusan Soal Sekaligus (Batch Insert dari Import Word / Excel Guru)
function simpanBatchSoalGuru(payloadStr) {
  var lock = LockService.getScriptLock();
  var lockAcquired = false;
  try {
    lock.waitLock(15000);
    lockAcquired = true;
    if (!payloadStr) {
      return JSON.stringify({ status: 'error', message: 'Payload import soal kosong.' });
    }
    var payload = JSON.parse(payloadStr);
    var mapelName = (payload.Mata_Pelajaran || '').trim();
    var normalizedKelas = normalizeTingkatKelasSoal(payload.Tingkat_Kelas);
    var soalList = Array.isArray(payload.soalList) ? payload.soalList : [];

    if (!mapelName || !normalizedKelas) {
      return JSON.stringify({ status: 'error', message: 'Mata Pelajaran dan Tingkat Kelas wajib ditentukan.' });
    }
    if (soalList.length === 0) {
      return JSON.stringify({ status: 'error', message: 'Tidak ada butir soal valid yang siap diimpor.' });
    }
    if (soalList.length > 500) {
      return JSON.stringify({ status: 'error', message: 'Maksimal 500 butir soal dalam satu kali import.' });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Soal');
    var headerSoal = ['ID_Soal', 'Mata_Pelajaran', 'Tingkat_Kelas', 'Tipe_Soal', 'Pertanyaan', 'Gambar_URL', 'Opsi_A', 'Opsi_B', 'Opsi_C', 'Opsi_D', 'Opsi_E', 'Kunci_Jawaban'];
    if (!sheet) {
      sheet = ss.insertSheet('Soal');
      sheet.getRange(1, 1, 1, headerSoal.length).setValues([headerSoal]);
      formatNewHeaderRow(sheet, headerSoal.length);
    }

    var targetMapelLower = mapelName.toLowerCase();
    var targetKelasLower = normalizedKelas.toLowerCase();
    var maxNumber = 0;
    var matchingCount = 0;

    if (sheet.getLastRow() > 1) {
      var existingData = readSheetDataFast(sheet, 4);
      for (var i = 1; i < existingData.length; i++) {
        var rMapel = (existingData[i][1] || '').trim().toLowerCase();
        var rKelas = normalizeTingkatKelasSoal(existingData[i][2]).toLowerCase();
        if (rMapel === targetMapelLower && rKelas === targetKelasLower) {
          matchingCount++;
          var idStr = (existingData[i][0] || '').trim();
          var idParts = idStr.split('-');
          if (idParts.length > 1) {
            var parsedNum = parseInt(idParts[1], 10);
            if (!isNaN(parsedNum) && parsedNum > maxNumber) {
              maxNumber = parsedNum;
            }
          }
        }
      }
    }

    var nextNumber = Math.max(maxNumber, matchingCount) + 1;
    var rowsToAppend = [];
    var insertedObjects = [];
    var pInfo = getPaketInfoByKelas(normalizedKelas);

    for (var s = 0; s < soalList.length; s++) {
      var item = soalList[s] || {};
      var pertanyaan = (item.Pertanyaan || '').trim();
      if (!pertanyaan) continue;

      var rawTipe = (item.Tipe_Soal || 'PG').trim();
      var tipeSoal = (rawTipe.toLowerCase() === 'esai' || rawTipe.toLowerCase() === 'uraian') ? 'Esai' : 'PG';
      var opsiA = tipeSoal === 'PG' ? (item.Opsi_A || '').trim() : '';
      var opsiB = tipeSoal === 'PG' ? (item.Opsi_B || '').trim() : '';
      var opsiC = tipeSoal === 'PG' ? (item.Opsi_C || '').trim() : '';
      var opsiD = tipeSoal === 'PG' ? (item.Opsi_D || '').trim() : '';
      var opsiE = tipeSoal === 'PG' ? (item.Opsi_E || '').trim() : '';
      var kunci = tipeSoal === 'PG' ? (item.Kunci_Jawaban || '').trim().toUpperCase() : '';
      var gambarUrl = (item.Gambar_URL || '').trim();
      if (gambarUrl.length > 49500) gambarUrl = '';

      var newSoalId = 'SOAL-' + ('0000' + nextNumber).slice(-4);
      nextNumber++;

      rowsToAppend.push([
        newSoalId,
        mapelName,
        normalizedKelas,
        tipeSoal,
        pertanyaan,
        gambarUrl,
        opsiA,
        opsiB,
        opsiC,
        opsiD,
        opsiE,
        kunci
      ]);

      insertedObjects.push({
        ID_Soal: newSoalId,
        Mata_Pelajaran: mapelName,
        Tingkat_Kelas: normalizedKelas,
        Paket_Code: pInfo.code,
        Paket_Label: pInfo.label,
        Tipe_Soal: tipeSoal,
        Pertanyaan: pertanyaan,
        Gambar_URL: gambarUrl,
        Opsi_A: opsiA,
        Opsi_B: opsiB,
        Opsi_C: opsiC,
        Opsi_D: opsiD,
        Opsi_E: opsiE,
        Kunci_Jawaban: kunci
      });
    }

    if (rowsToAppend.length === 0) {
      return JSON.stringify({ status: 'error', message: 'Tidak ada baris soal dengan pertanyaan valid untuk disimpan.' });
    }

    var startRow = Math.max(sheet.getLastRow(), 1) + 1;
    writePlainTextRowsFormatted(sheet, startRow, rowsToAppend, headerSoal.length);

    if (payload.Nama_Guru && payload.Nama_Guru.trim() !== '') {
      var sheetMapel = ss.getSheetByName('Mata_Pelajaran');
      if (sheetMapel && sheetMapel.getLastRow() > 1) {
        var dataMapel = readSheetDataFast(sheetMapel, 5);
        for (var m = 1; m < dataMapel.length; m++) {
          var mNama = (dataMapel[m][1] || '').trim().toLowerCase();
          var mKelas = normalizeTingkatKelasSoal(dataMapel[m][2]).toLowerCase();
          if (mNama === targetMapelLower && mKelas === targetKelasLower) {
            if (isMapelBelumDiampu(dataMapel[m][3], dataMapel[m][4])) {
              sheetMapel.getRange(m + 1, 4, 1, 2).setValues([[payload.ID_Guru || '-', payload.Nama_Guru.trim()]]);
            }
            break;
          }
        }
      }
    }

    SpreadsheetApp.flush();
    clearExamAndSoalCache();
    clearMasterCache();

    return JSON.stringify({
      status: 'success',
      insertedCount: rowsToAppend.length,
      message: 'Berhasil mengimpor ' + rowsToAppend.length + ' butir soal ke ' + mapelName + ' (' + normalizedKelas + ')!',
      data: insertedObjects
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: 'Gagal menyimpan batch soal: ' + e.toString() });
  } finally {
    if (lockAcquired) {
      try { lock.releaseLock(); } catch (lockErr) {}
    }
  }
}

function getSemuaSoal(param) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var allSoal = getCachedAllSoal(ss);

    if (param && typeof param === 'string' && param.trim().indexOf('{') === 0) {
      var req = JSON.parse(param);
      var paketFilter = (req.paket || 'ALL').trim().toUpperCase();
      var kelasFilterRaw = (req.kelas || 'ALL').trim();
      var kelasFilterNorm = (kelasFilterRaw.toLowerCase() === 'all' || kelasFilterRaw === '')
        ? 'all'
        : normalizeTingkatKelasSoal(kelasFilterRaw).toLowerCase();
      var mapelFilterRaw = (req.mapel || '').trim();
      var mapelFilter = (mapelFilterRaw.toLowerCase() === 'all') ? '' : mapelFilterRaw.toLowerCase();
      var tipeFilter = (req.tipe || 'ALL').trim().toLowerCase();
      var searchQ = (req.search || '').trim().toLowerCase();
      var page = req.page || 1;
      var limit = req.limit || 15;

      var paketCounts = { ALL: 0, PAKET_A: 0, PAKET_B: 0, PAKET_C: 0 };
      var mapelMetaMap = {};

      var allMasterMapel = getCachedAllMapel(ss);
      for (var mIdx = 0; mIdx < allMasterMapel.length; mIdx++) {
        var mm = allMasterMapel[mIdx];
        var mmKelasNorm = normalizeTingkatKelasSoal(mm.Tingkat_Kelas);
        var mmPaket = getPaketInfoByKelas(mmKelasNorm);

        if (paketFilter !== 'ALL' && mmPaket.code !== paketFilter) continue;
        if (kelasFilterNorm !== 'all' && mmKelasNorm.toLowerCase() !== kelasFilterNorm) continue;

        var mKey = (mm.Nama_Mapel || '').trim().toLowerCase() + '||' + mmKelasNorm.toLowerCase();
        if (!mapelMetaMap[mKey]) {
          mapelMetaMap[mKey] = {
            namaMapel: (mm.Nama_Mapel || '').trim(),
            tingkatKelas: mmKelasNorm,
            paketCode: mmPaket.code,
            paketLabel: mmPaket.label,
            jumlahSoal: 0
          };
        }
      }

      var filtered = [];
      for (var i = 0; i < allSoal.length; i++) {
        var s = allSoal[i];
        var sKelasNorm = normalizeTingkatKelasSoal(s.Tingkat_Kelas);
        var sPaket = getPaketInfoByKelas(sKelasNorm);

        paketCounts.ALL++;
        if (paketCounts[sPaket.code] !== undefined) {
          paketCounts[sPaket.code]++;
        }

        if (paketFilter !== 'ALL' && sPaket.code !== paketFilter) continue;
        if (kelasFilterNorm !== 'all' && sKelasNorm.toLowerCase() !== kelasFilterNorm) continue;

        var sMapelClean = (s.Mata_Pelajaran || '').trim();
        var sGroupKey = sMapelClean.toLowerCase() + '||' + sKelasNorm.toLowerCase();
        if (!mapelMetaMap[sGroupKey]) {
          mapelMetaMap[sGroupKey] = {
            namaMapel: sMapelClean,
            tingkatKelas: sKelasNorm,
            paketCode: sPaket.code,
            paketLabel: sPaket.label,
            jumlahSoal: 0
          };
        }
        mapelMetaMap[sGroupKey].jumlahSoal++;

        if (mapelFilter && sMapelClean.toLowerCase() !== mapelFilter) continue;
        if (tipeFilter && tipeFilter !== 'all' && (s.Tipe_Soal || '').trim().toLowerCase() !== tipeFilter) continue;

        if (searchQ) {
          var hit = (s.ID_Soal || '').toLowerCase().indexOf(searchQ) !== -1 ||
                    (s.Pertanyaan || '').toLowerCase().indexOf(searchQ) !== -1 ||
                    sMapelClean.toLowerCase().indexOf(searchQ) !== -1 ||
                    sKelasNorm.toLowerCase().indexOf(searchQ) !== -1 ||
                    sPaket.label.toLowerCase().indexOf(searchQ) !== -1;
          if (!hit) continue;
        }

        filtered.push(s);
      }

      filtered.sort(function(a, b) {
        var pA = getPaketInfoByKelas(a.Tingkat_Kelas).order;
        var pB = getPaketInfoByKelas(b.Tingkat_Kelas).order;
        if (pA !== pB) return pA - pB;

        var kA = getKelasSortOrder(a.Tingkat_Kelas);
        var kB = getKelasSortOrder(b.Tingkat_Kelas);
        if (kA !== kB) return kA - kB;

        var mA = (a.Mata_Pelajaran || '').trim().toLowerCase();
        var mB = (b.Mata_Pelajaran || '').trim().toLowerCase();
        if (mA < mB) return -1;
        if (mA > mB) return 1;

        var idA = (a.ID_Soal || '').trim();
        var idB = (b.ID_Soal || '').trim();
        if (idA < idB) return -1;
        if (idA > idB) return 1;
        return 0;
      });

      var availableMapel = [];
      for (var mk in mapelMetaMap) {
        availableMapel.push(mapelMetaMap[mk]);
      }
      availableMapel.sort(function(x, y) {
        var kx = getKelasSortOrder(x.tingkatKelas);
        var ky = getKelasSortOrder(y.tingkatKelas);
        if (kx !== ky) return kx - ky;
        return x.namaMapel.localeCompare(y.namaMapel);
      });

      var paged = paginateArrayResult(filtered, page, limit);
      return JSON.stringify({
        status: 'success',
        data: paged.items,
        pagination: paged.pagination,
        paketCounts: paketCounts,
        availableMapel: availableMapel
      });
    }

    return JSON.stringify({ status: 'success', data: allSoal });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

// ==========================================
// API SISWA: UJIAN, DAFTAR MAPEL KELAS & SUBMIT (CACHED + VALIDASI WAKTU SERVER WIB + SKALA NILAI 100 & KKM 70)
// ==========================================

function getUjianAktif(kelasSiswa) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var ujianList = buildUjianAktifList(ss, kelasSiswa);
    var mapelKelas = buildMapelKelasList(ss, kelasSiswa);
    var nowServerWib = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
    return JSON.stringify({
      status: 'success',
      data: ujianList,
      mapelKelas: mapelKelas,
      serverTimeWib: nowServerWib
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function mulaiUjian(idUjian, token) {
  try {
    var cleanIdUjian = (idUjian || '').trim();
    var cleanToken = (token || '').trim().toUpperCase();

    if (!cleanIdUjian || !cleanToken) {
      return JSON.stringify({ status: 'error', message: 'ID Ujian dan Token Ujian wajib diisi!' });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sysConfig = readSystemSettingsMap(ss);
    if ((sysConfig.Status_Maintenance || 'Nonaktif').toLowerCase() === 'aktif') {
      return JSON.stringify({
        status: 'error',
        message: 'Sistem ujian sedang dalam mode pemeliharaan (Maintenance) oleh Admin. Silakan coba beberapa saat lagi.'
      });
    }

    var allUjian = getCachedAllUjian(ss);
    if (allUjian.length === 0) {
      return JSON.stringify({ status: 'error', message: 'Jadwal Ujian belum tersedia!' });
    }

    var matchedUjianObj = null;
    var matchedMapelObj = null;
    var mapel = "";
    var targetKelasUjian = "Semua Kelas";
    var durasi = 0;
    var tokenValid = false;
    
    for (var i = 0; i < allUjian.length; i++) {
      var rowObj = allUjian[i];
      var dbIdUjian = (rowObj.ID_Ujian || '').trim();
      var dbToken = (rowObj.Kode_Token || '').trim().toUpperCase();
      if (dbIdUjian === cleanIdUjian) {
        if ((rowObj.Status_Aktif || 'Aktif').trim() !== 'Aktif') {
          return JSON.stringify({ status: 'error', message: 'Sesi ujian ini sedang dinonaktifkan oleh Administrator.' });
        }
        var matchedMapel = resolveMapelInfoByNameAndKelas(ss, rowObj.Mata_Pelajaran, rowObj.Tingkat_Kelas);
        var officialMapelToken = (matchedMapel && matchedMapel.Token_Mapel)
          ? String(matchedMapel.Token_Mapel).trim().toUpperCase()
          : '';
        if (dbToken === cleanToken || (officialMapelToken !== '' && officialMapelToken === cleanToken)) {
          tokenValid = true;
          matchedUjianObj = rowObj;
          matchedMapelObj = matchedMapel;
          mapel = rowObj.Mata_Pelajaran;
          targetKelasUjian = (rowObj.Tingkat_Kelas || 'Semua Kelas').trim();
          durasi = parseInt(rowObj.Durasi_Menit, 10) || 60;
        }
        break;
      }
    }
    
    if (!tokenValid || !matchedUjianObj) {
      return JSON.stringify({ status: 'error', message: 'Token Ujian Tidak Valid!' });
    }

    var scheduleStatus = evaluateJadwalUjianStatusServer(matchedUjianObj, new Date());
    if (!scheduleStatus.canStart) {
      return JSON.stringify({
        status: 'error',
        scheduleCode: scheduleStatus.code,
        message: scheduleStatus.message
      });
    }
    
    var allSoal = getCachedAllSoal(ss);
    var soalList = [];
    var cleanMapelLower = (mapel || '').trim().toLowerCase();
    var cleanKelasUjianLower = normalizeTingkatKelasSoal(targetKelasUjian).toLowerCase();
    
    for (var j = 0; j < allSoal.length; j++) {
      var sItem = allSoal[j];
      var rowMapelLower = (sItem.Mata_Pelajaran || '').trim().toLowerCase();
      var rowKelasLower = normalizeTingkatKelasSoal(sItem.Tingkat_Kelas).toLowerCase();
      var isMapelMatch = (rowMapelLower === cleanMapelLower);
      var isKelasMatch = (!cleanKelasUjianLower || cleanKelasUjianLower === 'semua kelas' || rowKelasLower === cleanKelasUjianLower);

      if (isMapelMatch && isKelasMatch) {
        soalList.push(sItem);
      }
    }

    var isAcakSoal = matchedMapelObj ? (normalizeAcakSoalValue(matchedMapelObj.Acak_Soal) === 'Aktif') : false;
    if (isAcakSoal && soalList.length > 1) {
      var soalPGList = [];
      var soalEsaiList = [];
      for (var sq = 0; sq < soalList.length; sq++) {
        var tipeUpper = (soalList[sq].Tipe_Soal || 'PG').trim().toUpperCase();
        if (tipeUpper === 'PG') {
          soalPGList.push(soalList[sq]);
        } else {
          soalEsaiList.push(soalList[sq]);
        }
      }
      soalList = shuffleArrayFisherYates(soalPGList).concat(shuffleArrayFisherYates(soalEsaiList));
    }

    var kkmMapel = resolveMapelKKM(ss, mapel, targetKelasUjian);
    var maxDurasiDetik = (durasi > 0 ? durasi : 60) * 60;
    var effectiveSeconds = (scheduleStatus.remainingSeconds !== null && scheduleStatus.remainingSeconds > 0)
      ? Math.min(maxDurasiDetik, scheduleStatus.remainingSeconds)
      : maxDurasiDetik;

    return JSON.stringify({ 
      status: 'success', 
      data: {
        ujian_id: cleanIdUjian,
        mapel: mapel,
        kkm: kkmMapel,
        acak_soal: isAcakSoal,
        durasi: durasi,
        sisa_detik: effectiveSeconds,
        jadwal_label: scheduleStatus.jadwalLabel || '',
        batas_pelanggaran: parseInt(sysConfig.Batas_Pelanggaran || '0', 10),
        soal: soalList
      }
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}

function submitHasilUjian(payloadStr) {
  var lock = LockService.getScriptLock();
  var lockAcquired = false;
  try {
    lock.waitLock(15000);
    lockAcquired = true;

    var payload = JSON.parse(payloadStr);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetHasil = ss.getSheetByName('Hasil_Ujian');
    if (!sheetHasil) {
      return JSON.stringify({ status: 'error', message: 'Sheet Hasil_Ujian tidak ditemukan.' });
    }

    var idUjian = (payload.idUjian || '').trim();
    var namaSiswaRaw = (payload.namaSiswa || '').trim();
    var namaSiswaLow = namaSiswaRaw.toLowerCase();
    var rawKelasSiswa = (payload.kelas || '').trim();
    var kelasSiswa = rawKelasSiswa ? (normalizeTingkatKelasSoal(rawKelasSiswa) || rawKelasSiswa) : '';
    var kelasSiswaLow = kelasSiswa.toLowerCase();

    var allUjian = getCachedAllUjian(ss);
    var targetUjian = null;

    for (var i = 0; i < allUjian.length; i++) {
      if ((allUjian[i].ID_Ujian || '').trim() === idUjian) {
        targetUjian = allUjian[i];
        break;
      }
    }

    var totalSoalPGServer = 0;
    var mapelUjian = targetUjian ? (targetUjian.Mata_Pelajaran || '').trim() : '';
    var kelasUjian = targetUjian ? (targetUjian.Tingkat_Kelas || kelasSiswa || 'Semua Kelas').trim() : kelasSiswa;

    if (mapelUjian) {
      var allSoal = getCachedAllSoal(ss);
      var mapelLow = mapelUjian.toLowerCase();
      var kelasLow = normalizeTingkatKelasSoal(kelasUjian).toLowerCase();

      for (var s = 0; s < allSoal.length; s++) {
        var sItem = allSoal[s];
        var sMapelLow = (sItem.Mata_Pelajaran || '').trim().toLowerCase();
        var sKelasLow = normalizeTingkatKelasSoal(sItem.Tingkat_Kelas).toLowerCase();
        var sTipe = (sItem.Tipe_Soal || 'PG').trim().toUpperCase();

        var matchM = (sMapelLow === mapelLow);
        var matchK = (!kelasLow || kelasLow === 'semua kelas' || sKelasLow === kelasLow);
        if (matchM && matchK && sTipe === 'PG') {
          totalSoalPGServer++;
        }
      }
    }

    var totalSoalAcuan = (totalSoalPGServer > 0) ? totalSoalPGServer : (parseInt(payload.totalSoalPG, 10) || 0);
    var nilaiFinalPG = hitungNilaiProporsionalTerbatas(payload.jumlahBenar, totalSoalAcuan, payload.nilaiPG);
    var kkmStandar = mapelUjian ? resolveMapelKKM(ss, mapelUjian, kelasUjian) : DEFAULT_KKM_STANDAR;
    var statusKelulusan = (nilaiFinalPG >= kkmStandar) ? 'Tuntas' : 'Belum Tuntas';

    // Benteng Anti-Duplikat: Cek baris riil di Hasil_Ujian dalam LockService agar 1 ujian per siswa hanya tersimpan 1 kali
    if (idUjian && namaSiswaLow && sheetHasil.getLastRow() > 1) {
      var existingHasil = readSheetDataFast(sheetHasil, 8);
      for (var hIdx = existingHasil.length - 1; hIdx >= 1; hIdx--) {
        var hRow = existingHasil[hIdx];
        var hId = String(hRow[0] || '').trim();
        var hUjianId = String(hRow[1] || '').trim();
        var hNamaLow = String(hRow[2] || '').trim().toLowerCase();
        var hKelasLow = normalizeTingkatKelasSoal(String(hRow[3] || '')).toLowerCase();
        if (hUjianId === idUjian && hNamaLow === namaSiswaLow && (!kelasSiswaLow || !hKelasLow || hKelasLow === kelasSiswaLow)) {
          var savedNilai = hitungNilaiProporsionalTerbatas(null, 0, hRow[4]);
          var savedStatus = (savedNilai >= kkmStandar) ? 'Tuntas' : 'Belum Tuntas';
          clearResultCache();
          return JSON.stringify({
            status: 'success',
            duplicatePrevented: true,
            message: 'Ujian berhasil diselesaikan!',
            data: {
              idHasil: hId,
              nilaiPG: savedNilai,
              kkm: kkmStandar,
              totalSoal: totalSoalAcuan,
              statusKelulusan: savedStatus
            }
          });
        }
      }
    }

    var newId = generateSequentialID('Hasil_Ujian', 'RESULT');
    var now = new Date();
    var waktuSelesai = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');

    var rowData = [
      newId,
      idUjian,
      namaSiswaRaw,
      kelasSiswa,
      String(nilaiFinalPG),
      payload.jawabanEsai,
      payload.jumlahPelanggaran,
      waktuSelesai
    ];

    sheetHasil.appendRow(rowData);
    formatNewAppendedRow(sheetHasil, sheetHasil.getLastRow(), rowData.length);
    SpreadsheetApp.flush();
    clearResultCache();

    return JSON.stringify({
      status: 'success',
      message: 'Ujian berhasil diselesaikan!',
      data: {
        idHasil: newId,
        nilaiPG: nilaiFinalPG,
        kkm: kkmStandar,
        totalSoal: totalSoalAcuan,
        statusKelulusan: statusKelulusan
      }
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  } finally {
    if (lockAcquired) {
      try { lock.releaseLock(); } catch (err) {}
    }
  }
}

// ==========================================
// API SINKRONISASI REAL-TIME RINGAN (< 50 MS DARI CACHE SERVICE)
// ==========================================

function getRealtimeSyncState(payloadStr) {
  try {
    var req = payloadStr ? JSON.parse(payloadStr) : {};
    var role = (req.role || '').trim().toLowerCase();
    var namaSiswa = (req.namaSiswa || '').trim().toLowerCase();
    var kelasSiswa = normalizeTingkatKelasSoal(req.kelas || '').toLowerCase();

    var cache = CacheService.getScriptCache();
    var authVer = getAuthCacheVersion(cache);
    var masterVer = getMasterCacheVersion(cache);
    var examVer = getExamCacheVersion(cache);
    var resultVer = getResultCacheVersion(cache);
    var settingsVer = getSettingsCacheVersion(cache);
    var nowServerWib = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');

    var resp = {
      status: 'success',
      serverTimeWib: nowServerWib,
      versions: {
        auth: authVer,
        master: masterVer,
        exam: examVer,
        result: resultVer,
        settings: settingsVer
      },
      versionSig: authVer + '|' + masterVer + '|' + examVer + '|' + resultVer + '|' + settingsVer
    };

    if (role === 'siswa' && namaSiswa) {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var allHasil = getCachedAllHasil(ss);
      var completedMap = {};
      for (var i = 0; i < allHasil.length; i++) {
        var h = allHasil[i];
        var hNama = (h.Nama_Siswa || '').trim().toLowerCase();
        var hKelas = normalizeTingkatKelasSoal(h.Kelas || '').toLowerCase();
        var hUjianId = (h.ID_Ujian || '').trim();
        if (hUjianId && hNama === namaSiswa && (!kelasSiswa || !hKelas || hKelas === kelasSiswa)) {
          completedMap[hUjianId] = true;
        }
      }
      resp.completedUjianIds = completedMap;
    }

    return JSON.stringify(resp);
  } catch (e) {
    return JSON.stringify({ status: 'error', message: e.toString() });
  }
}