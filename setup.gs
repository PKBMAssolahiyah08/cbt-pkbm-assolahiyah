// Helper internal untuk menghasilkan Username unik yang bersih (huruf kecil tanpa spasi) saat Safe Migrate
function generateMigratedUsername(baseText, fallbackText, usedMap) {
  var raw = (baseText || '').trim().toLowerCase();
  if (raw.indexOf('@') !== -1) {
    raw = raw.split('@')[0];
  }
  var clean = raw.replace(/[^a-z0-9._]/g, '');
  if (!clean) {
    clean = (fallbackText || 'user').trim().toLowerCase().replace(/[^a-z0-9._]/g, '') || 'user';
  }
  var candidate = clean;
  var counter = 1;
  while (usedMap[candidate]) {
    candidate = clean + counter;
    counter++;
  }
  usedMap[candidate] = true;
  return candidate;
}

// Helper internal untuk merapikan tampilan visual sheet (Header Teal, Teks Murni @, Rata Kiri, Auto-Resize)
function formatDatabaseSheet(sheet, totalCols, textColIndices) {
  if (!sheet || totalCols <= 0) return;

  // Format Header Baris 1 (Warna Teal #3B9A9C, teks putih tebal, tinggi baris lega)
  var headerRange = sheet.getRange(1, 1, 1, totalCols);
  headerRange
    .setBackground('#3B9A9C')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 30);
  sheet.setFrozenRows(1);

  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var bodyRange = sheet.getRange(2, 1, lastRow - 1, totalCols);
    bodyRange
      .setBackground('#FFFFFF')
      .setFontColor('#1E293B')
      .setFontWeight('normal')
      .setHorizontalAlignment('left')
      .setVerticalAlignment('middle');

    // Paksa format teks murni (@) pada kolom identitas/angka agar angka 0 di depan tidak hilang & rata kiri rapi
    if (textColIndices && textColIndices.length > 0) {
      for (var c = 0; c < textColIndices.length; c++) {
        var colIdx = textColIndices[c];
        if (colIdx >= 1 && colIdx <= totalCols) {
          sheet.getRange(2, colIdx, lastRow - 1, 1).setNumberFormat('@');
        }
      }
    }
  }

  // Terapkan border tipis rapi ke seluruh area data
  var fullRange = sheet.getRange(1, 1, Math.max(lastRow, 1), totalCols);
  fullRange.setBorder(true, true, true, true, true, true, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);

  // Sesuaikan lebar setiap kolom secara otomatis ditambah ruang napas agar tidak ada teks terpotong
  sheet.autoResizeColumns(1, totalCols);
  for (var col = 1; col <= totalCols; col++) {
    var currentWidth = sheet.getColumnWidth(col);
    sheet.setColumnWidth(col, Math.max(currentWidth + 24, 120));
  }
}

// Fungsi untuk membuat dan merapikan struktur Spreadsheet secara aman (Safe Migrate)
// Urutan kolom diselaraskan 100% dengan urutan kolom inputan di Web App:
// - Akun_Guru: ID_Guru | Nama_Lengkap | NIP | Username | Kata_Sandi
// - Siswa_Kelas_4 s.d. 12: ID_Siswa | Nama_Lengkap | NISN | Kelompok_Kelas | Username | Kata_Sandi
function setupDatabase() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // 1. Setup Sheet Soal (Penomoran urut SOAL-0001 secara mandiri per Mata_Pelajaran & Tingkat_Kelas)
    var sheetSoal = ss.getSheetByName('Soal');
    var headerSoal = ['ID_Soal', 'Mata_Pelajaran', 'Tingkat_Kelas', 'Tipe_Soal', 'Pertanyaan', 'Gambar_URL', 'Opsi_A', 'Opsi_B', 'Opsi_C', 'Opsi_D', 'Opsi_E', 'Kunci_Jawaban'];
    if (!sheetSoal) {
      sheetSoal = ss.insertSheet('Soal');
      sheetSoal.getRange(1, 1, 1, headerSoal.length).setValues([headerSoal]);
      
      // Dummy Data Soal (Dimulai SOAL-0001 untuk tiap pasangan Mata_Pelajaran & Tingkat_Kelas)
      var dataSoal = [
        ['SOAL-0001', 'Matematika', 'Kelas 12', 'PG', 'Berapakah hasil dari 5 x 5?', '', '10', '15', '20', '25', '30', 'D'],
        ['SOAL-0002', 'Matematika', 'Kelas 12', 'PG', 'Akar kuadrat dari 144 adalah...', '', '10', '11', '12', '13', '14', 'C'],
        ['SOAL-0003', 'Matematika', 'Kelas 12', 'Esai', 'Jelaskan konsep dasar logaritma!', '', '', '', '', '', '', ''],
        ['SOAL-0001', 'Bahasa Inggris', 'Kelas 11', 'PG', 'What is the synonym of "Happy"?', '', 'Sad', 'Angry', 'Joyful', 'Tired', 'Boring', 'C'],
        ['SOAL-0001', 'Pemrograman Web', 'Kelas 12', 'PG', 'Bahasa markup standar untuk membuat struktur halaman web adalah...', '', 'COBOL', 'HTML', 'Fortran', 'Pascal', 'Assembly', 'B']
      ];
      sheetSoal.getRange(2, 1, dataSoal.length, headerSoal.length).setNumberFormat('@').setValues(dataSoal);
    } else if (sheetSoal.getLastRow() > 1) {
      // Safe Migrate: Pulihkan formula teks (awalan '=') & urutkan ulang nomor ID_Soal secara aman
      var soalDataRange = sheetSoal.getDataRange();
      var existingSoalRows = soalDataRange.getDisplayValues();
      var existingSoalFormulas = soalDataRange.getFormulas();
      var soalCounterMap = {};
      var soalRenumbered = false;
      var soalFormulaRecovered = false;

      for (var srIdx = 1; srIdx < existingSoalRows.length; srIdx++) {
        if (existingSoalFormulas[srIdx]) {
          for (var scIdx = 0; scIdx < existingSoalFormulas[srIdx].length; scIdx++) {
            var rawCellFormula = String(existingSoalFormulas[srIdx][scIdx] || '').trim();
            if (rawCellFormula && rawCellFormula.charAt(0) === '=') {
              existingSoalRows[srIdx][scIdx] = rawCellFormula;
              soalFormulaRecovered = true;
            }
          }
        }

        var rowMapel = (existingSoalRows[srIdx][1] || '').trim().toLowerCase();
        var rowKelas = (existingSoalRows[srIdx][2] || '').trim().toLowerCase();
        var rowPertanyaan = (existingSoalRows[srIdx][4] || '').trim();
        if (!rowMapel && !rowKelas && !rowPertanyaan) continue;

        var groupKey = rowMapel + '||' + rowKelas;
        soalCounterMap[groupKey] = (soalCounterMap[groupKey] || 0) + 1;
        var expectedSoalId = 'SOAL-' + ('0000' + soalCounterMap[groupKey]).slice(-4);

        if ((existingSoalRows[srIdx][0] || '').trim() !== expectedSoalId) {
          existingSoalRows[srIdx][0] = expectedSoalId;
          soalRenumbered = true;
        }
      }

      if (soalRenumbered || soalFormulaRecovered) {
        var soalWriteRange = sheetSoal.getRange(1, 1, existingSoalRows.length, headerSoal.length);
        soalWriteRange.setNumberFormat('@');
        soalWriteRange.setValues(existingSoalRows);
      }
    }
    formatDatabaseSheet(sheetSoal, headerSoal.length, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]);
    
    // 2. Setup Sheet Ujian (Dengan dukungan Tingkat_Kelas, Hari_Ujian, Tanggal_Ujian, Waktu_Ujian & Safe Migrate)
    var sheetUjian = ss.getSheetByName('Ujian');
    var headerUjianBaru = ['ID_Ujian', 'Nama_Ujian', 'Mata_Pelajaran', 'Tingkat_Kelas', 'Kode_Token', 'Durasi_Menit', 'Status_Aktif', 'Hari_Ujian', 'Tanggal_Ujian', 'Waktu_Ujian'];
    if (!sheetUjian) {
      sheetUjian = ss.insertSheet('Ujian');
      sheetUjian.getRange(1, 1, 1, headerUjianBaru.length).setValues([headerUjianBaru]);
      
      // Dummy Data Ujian per Kelas (Token selaras dengan Token_Mapel pada Mata_Pelajaran)
      var dataUjian = [
        ['EXAM-0001', 'Ujian Tengah Semester - Matematika', 'Matematika', 'Kelas 12', 'MATH12', '60', 'Aktif', 'Senin', '2026-11-23', '08:00 - 09:00'],
        ['EXAM-0002', 'Asesmen Pemrograman Web', 'Pemrograman Web', 'Kelas 12', 'WEB123', '90', 'Aktif', 'Selasa', '2026-11-24', '08:00 - 09:30'],
        ['EXAM-0003', 'Simulasi Asesmen - Bahasa Inggris', 'Bahasa Inggris', 'Kelas 11', 'ENG999', '75', 'Aktif', 'Rabu', '2026-11-25', '09:30 - 10:45'],
        ['EXAM-0004', 'Asesmen Dasar - TIK', 'TIK', 'Kelas 10', 'T0SFC4', '60', 'Aktif', 'Kamis', '2026-11-26', '08:00 - 09:00']
      ];
      sheetUjian.getRange(2, 1, dataUjian.length, headerUjianBaru.length).setValues(dataUjian);
    } else {
      // Safe Migrate: Tambahkan kolom Tingkat_Kelas, Hari_Ujian, Tanggal_Ujian, dan Waktu_Ujian tanpa menghapus data lama
      var existingLastCol = sheetUjian.getLastColumn();
      if (existingLastCol > 0) {
        var currentHeaders = sheetUjian.getRange(1, 1, 1, existingLastCol).getDisplayValues()[0];
        var existingRows = sheetUjian.getDataRange().getDisplayValues();
        var migratedRows = [headerUjianBaru];

        if (currentHeaders.indexOf('Tingkat_Kelas') === -1) {
          for (var r = 1; r < existingRows.length; r++) {
            migratedRows.push([
              existingRows[r][0] || '',
              existingRows[r][1] || '',
              existingRows[r][2] || '',
              'Semua Kelas',
              existingRows[r][3] || '',
              existingRows[r][4] || '60',
              existingRows[r][5] || 'Aktif',
              '-',
              '-',
              '-'
            ]);
          }
          sheetUjian.getRange(1, 1, migratedRows.length, headerUjianBaru.length).setValues(migratedRows);
        } else if (
          currentHeaders.indexOf('Hari_Ujian') === -1 ||
          currentHeaders.indexOf('Tanggal_Ujian') === -1 ||
          currentHeaders.indexOf('Waktu_Ujian') === -1
        ) {
          var idxHari = currentHeaders.indexOf('Hari_Ujian');
          var idxTanggal = currentHeaders.indexOf('Tanggal_Ujian');
          var idxWaktu = currentHeaders.indexOf('Waktu_Ujian');

          for (var r2 = 1; r2 < existingRows.length; r2++) {
            migratedRows.push([
              existingRows[r2][0] || '',
              existingRows[r2][1] || '',
              existingRows[r2][2] || '',
              existingRows[r2][3] || 'Semua Kelas',
              existingRows[r2][4] || '',
              existingRows[r2][5] || '60',
              existingRows[r2][6] || 'Aktif',
              (idxHari !== -1 && existingRows[r2][idxHari]) ? existingRows[r2][idxHari] : '-',
              (idxTanggal !== -1 && existingRows[r2][idxTanggal]) ? existingRows[r2][idxTanggal] : '-',
              (idxWaktu !== -1 && existingRows[r2][idxWaktu]) ? existingRows[r2][idxWaktu] : '-'
            ]);
          }
          sheetUjian.getRange(1, 1, migratedRows.length, headerUjianBaru.length).setValues(migratedRows);
        }
      }
    }
    formatDatabaseSheet(sheetUjian, headerUjianBaru.length, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    
    // 3. Setup Sheet Hasil_Ujian
    var sheetHasil = ss.getSheetByName('Hasil_Ujian');
    var headerHasil = ['ID_Hasil', 'ID_Ujian', 'Nama_Siswa', 'Kelas', 'Nilai_PG', 'Jawaban_Esai', 'Jumlah_Pelanggaran', 'Waktu_Selesai'];
    if (!sheetHasil) {
      sheetHasil = ss.insertSheet('Hasil_Ujian');
      sheetHasil.getRange(1, 1, 1, headerHasil.length).setValues([headerHasil]);
    }
    formatDatabaseSheet(sheetHasil, headerHasil.length, [1, 2, 3, 4, 5, 7, 8]);

    // 4. Setup Sheet Khusus Akun_Admin
    var sheetAdmin = ss.getSheetByName('Akun_Admin');
    var headerAdmin = ['ID_Admin', 'Nama_Lengkap', 'Identitas_Login', 'Kata_Sandi', 'Jabatan'];
    if (!sheetAdmin) {
      sheetAdmin = ss.insertSheet('Akun_Admin');
      sheetAdmin.getRange(1, 1, 1, headerAdmin.length).setValues([headerAdmin]);

      var dataAdminAwal = [
        ['ADMIN-0001', 'Administrator PKBM', 'admin@assolahiyah.sch.id', 'admin123', 'Super Admin']
      ];
      sheetAdmin.getRange(2, 1, dataAdminAwal.length, headerAdmin.length).setValues(dataAdminAwal);
    }
    formatDatabaseSheet(sheetAdmin, headerAdmin.length, [1, 2, 3, 4, 5]);

    // 5. Setup Sheet Khusus Akun_Guru (Urutan sejajar form Web App: ID_Guru | Nama_Lengkap | NIP | Username | Kata_Sandi)
    var sheetGuru = ss.getSheetByName('Akun_Guru');
    var headerGuru = ['ID_Guru', 'Nama_Lengkap', 'NIP', 'Username', 'Kata_Sandi'];
    var usedGuruUsernames = {};
    if (!sheetGuru) {
      sheetGuru = ss.insertSheet('Akun_Guru');
      sheetGuru.getRange(1, 1, 1, headerGuru.length).setValues([headerGuru]);

      var dataGuruAwal = [
        ['GURU-0001', 'Ahmad Fauzi, S.Pd', '198504122010011005', 'ahmadfauzi', '123456']
      ];
      sheetGuru.getRange(2, 1, dataGuruAwal.length, headerGuru.length).setValues(dataGuruAwal);
      usedGuruUsernames['ahmadfauzi'] = true;
    } else {
      // Safe Migrate & Perapihan Data Guru (Menangani format lama 4 kolom maupun username kembar dengan NIP)
      var guruLastCol = sheetGuru.getLastColumn();
      if (guruLastCol > 0) {
        var currentGuruHeaders = sheetGuru.getRange(1, 1, 1, guruLastCol).getDisplayValues()[0];
        var existingGuruRows = sheetGuru.getDataRange().getDisplayValues();
        var migratedGuruRows = [headerGuru];

        if (currentGuruHeaders.indexOf('Username') === -1) {
          for (var gr = 1; gr < existingGuruRows.length; gr++) {
            var gId = (existingGuruRows[gr][0] || ('GURU-' + ('0000' + gr).slice(-4))).trim();
            var gNama = (existingGuruRows[gr][1] || '').trim();
            var gNip = (existingGuruRows[gr][2] || '').trim();
            var gPass = (existingGuruRows[gr][3] || '123456').trim();
            if (!gNama && !gNip) continue;
            var gUsername = generateMigratedUsername(gNama, gNip, usedGuruUsernames);
            migratedGuruRows.push([gId, gNama, gNip, gUsername, gPass]);
          }
        } else {
          for (var gr2 = 1; gr2 < existingGuruRows.length; gr2++) {
            var gId2 = (existingGuruRows[gr2][0] || ('GURU-' + ('0000' + gr2).slice(-4))).trim();
            var gNama2 = (existingGuruRows[gr2][1] || '').trim();
            var gNip2 = (existingGuruRows[gr2][2] || '').trim();
            var gRawUser2 = (existingGuruRows[gr2][3] || '').trim().toLowerCase();
            var gPass2 = (existingGuruRows[gr2][4] || '123456').trim();
            if (!gNama2 && !gNip2 && !gRawUser2) continue;

            // Jika Username kosong atau kembar dengan NIP akibat migrasi sebelumnya, rapikan dari Nama_Lengkap
            var gFinalUser2 = '';
            if (!gRawUser2 || gRawUser2 === gNip2.toLowerCase() || usedGuruUsernames[gRawUser2]) {
              gFinalUser2 = generateMigratedUsername(gNama2, gNip2, usedGuruUsernames);
            } else {
              gFinalUser2 = gRawUser2;
              usedGuruUsernames[gFinalUser2] = true;
            }
            migratedGuruRows.push([gId2, gNama2, gNip2, gFinalUser2, gPass2]);
          }
        }

        if (migratedGuruRows.length > 0) {
          sheetGuru.getRange(1, 1, migratedGuruRows.length, headerGuru.length).setValues(migratedGuruRows);
        }
      }
    }
    formatDatabaseSheet(sheetGuru, headerGuru.length, [1, 2, 3, 4, 5]);

    // 6. Setup Sheet Akun Siswa per Kelas (Urutan sejajar form Web App: ID_Siswa | Nama_Lengkap | NISN | Kelompok_Kelas | Username | Kata_Sandi)
    var daftarKonfigurasiKelas = [
      {
        namaSheet: 'Siswa_Kelas_4',
        namaKelas: 'Kelas 4',
        dummy: [
          ['SISWA-0001', 'Bima Sakti', '046464001', 'Kelas 4', 'bimasakti', '123456']
        ]
      },
      {
        namaSheet: 'Siswa_Kelas_5',
        namaKelas: 'Kelas 5',
        dummy: [
          ['SISWA-0001', 'Zahra Aulia', '056464001', 'Kelas 5', 'zahraaulia', '123456']
        ]
      },
      {
        namaSheet: 'Siswa_Kelas_6',
        namaKelas: 'Kelas 6',
        dummy: [
          ['SISWA-0001', 'Farhan Maulana', '066464001', 'Kelas 6', 'farhanmaulana', '123456']
        ]
      },
      {
        namaSheet: 'Siswa_Kelas_7',
        namaKelas: 'Kelas 7',
        dummy: [
          ['SISWA-0001', 'Raka Pratama', '076464001', 'Kelas 7', 'rakapratama', '123456']
        ]
      },
      {
        namaSheet: 'Siswa_Kelas_8',
        namaKelas: 'Kelas 8',
        dummy: [
          ['SISWA-0001', 'Putri Maharani', '086464001', 'Kelas 8', 'putrimaharani', '123456']
        ]
      },
      {
        namaSheet: 'Siswa_Kelas_9',
        namaKelas: 'Kelas 9',
        dummy: [
          ['SISWA-0001', 'Fajar Nugroho', '096464051', 'Kelas 9', 'fajarnugroho', '123456']
        ]
      },
      {
        namaSheet: 'Siswa_Kelas_10',
        namaKelas: 'Kelas 10',
        dummy: [
          ['SISWA-0001', 'Aisyah Rahma', '106464101', 'Kelas 10', 'aisyahrahma', '123456']
        ]
      },
      {
        namaSheet: 'Siswa_Kelas_11',
        namaKelas: 'Kelas 11',
        dummy: [
          ['SISWA-0001', 'Nadia Putri', '116464201', 'Kelas 11', 'nadiaputri', '123456'],
          ['SISWA-0002', 'Dimas Pratama', '116464202', 'Kelas 11', 'dimaspratama', '123456']
        ]
      },
      {
        namaSheet: 'Siswa_Kelas_12',
        namaKelas: 'Kelas 12',
        dummy: [
          ['SISWA-0001', 'Burhanul Islam', '126464356', 'Kelas 12', 'burhanulislam', '123456'],
          ['SISWA-0002', 'Siti Aminah', '126464357', 'Kelas 12', 'sitiaminah', '123456'],
          ['SISWA-0003', 'Muhammad Rizki', '126464358', 'Kelas 12', 'muhammadrizki', '123456']
        ]
      }
    ];

    var headerSiswaKelas = ['ID_Siswa', 'Nama_Lengkap', 'NISN', 'Kelompok_Kelas', 'Username', 'Kata_Sandi'];
    var usedSiswaUsernames = {};

    for (var k = 0; k < daftarKonfigurasiKelas.length; k++) {
      var cfg = daftarKonfigurasiKelas[k];
      var sKelas = ss.getSheetByName(cfg.namaSheet);
      if (!sKelas) {
        sKelas = ss.insertSheet(cfg.namaSheet);
        sKelas.getRange(1, 1, 1, headerSiswaKelas.length).setValues([headerSiswaKelas]);
        if (cfg.dummy && cfg.dummy.length > 0) {
          sKelas.getRange(2, 1, cfg.dummy.length, headerSiswaKelas.length).setValues(cfg.dummy);
          for (var dm = 0; dm < cfg.dummy.length; dm++) {
            usedSiswaUsernames[cfg.dummy[dm][4]] = true;
          }
        }
      } else {
        // Safe Migrate: Selaraskan urutan kolom menjadi [ID_Siswa, Nama_Lengkap, NISN, Kelompok_Kelas, Username, Kata_Sandi]
        var siswaLastCol = sKelas.getLastColumn();
        if (siswaLastCol > 0) {
          var currentSiswaHeaders = sKelas.getRange(1, 1, 1, siswaLastCol).getDisplayValues()[0];
          var existingSiswaRows = sKelas.getDataRange().getDisplayValues();
          var migratedSiswaRows = [headerSiswaKelas];
          var idxUsernameOld = currentSiswaHeaders.indexOf('Username');
          var idxKelompokKelasNew = currentSiswaHeaders.indexOf('Kelompok_Kelas');

          if (idxUsernameOld === -1) {
            // Migrasi dari struktur 5 kolom awal: [ID_Siswa, Nama_Lengkap, NISN/Identitas, Kata_Sandi, Kelas]
            for (var sr = 1; sr < existingSiswaRows.length; sr++) {
              var sId = (existingSiswaRows[sr][0] || ('SISWA-' + ('0000' + sr).slice(-4))).trim();
              var sNama = (existingSiswaRows[sr][1] || '').trim();
              var sNisn = (existingSiswaRows[sr][2] || '').trim();
              var sPass = (existingSiswaRows[sr][3] || '123456').trim();
              var sKelasVal = (existingSiswaRows[sr][4] || cfg.namaKelas).trim();
              if (!sNama && !sNisn) continue;
              var sUsername = generateMigratedUsername(sNama, sNisn, usedSiswaUsernames);
              migratedSiswaRows.push([sId, sNama, sNisn, sKelasVal, sUsername, sPass]);
            }
          } else if (idxKelompokKelasNew === -1) {
            // Migrasi dari struktur 6 kolom sebelumnya: [ID_Siswa, Nama_Lengkap, NISN, Username, Kata_Sandi, Kelas]
            for (var sr2 = 1; sr2 < existingSiswaRows.length; sr2++) {
              var sId2 = (existingSiswaRows[sr2][0] || ('SISWA-' + ('0000' + sr2).slice(-4))).trim();
              var sNama2 = (existingSiswaRows[sr2][1] || '').trim();
              var sNisn2 = (existingSiswaRows[sr2][2] || '').trim();
              var sRawUser2 = (existingSiswaRows[sr2][3] || '').trim().toLowerCase();
              var sPass2 = (existingSiswaRows[sr2][4] || '123456').trim();
              var sKelasVal2 = (existingSiswaRows[sr2][5] || cfg.namaKelas).trim();
              if (!sNama2 && !sNisn2 && !sRawUser2) continue;

              var sFinalUser2 = '';
              if (!sRawUser2 || sRawUser2 === sNisn2.toLowerCase() || usedSiswaUsernames[sRawUser2]) {
                sFinalUser2 = generateMigratedUsername(sNama2, sNisn2, usedSiswaUsernames);
              } else {
                sFinalUser2 = sRawUser2;
                usedSiswaUsernames[sFinalUser2] = true;
              }
              migratedSiswaRows.push([sId2, sNama2, sNisn2, sKelasVal2, sFinalUser2, sPass2]);
            }
          } else {
            // Sudah memakai struktur 6 kolom terbaru: [ID_Siswa, Nama_Lengkap, NISN, Kelompok_Kelas, Username, Kata_Sandi]
            for (var sr3 = 1; sr3 < existingSiswaRows.length; sr3++) {
              var sId3 = (existingSiswaRows[sr3][0] || ('SISWA-' + ('0000' + sr3).slice(-4))).trim();
              var sNama3 = (existingSiswaRows[sr3][1] || '').trim();
              var sNisn3 = (existingSiswaRows[sr3][2] || '').trim();
              var sKelasVal3 = (existingSiswaRows[sr3][3] || cfg.namaKelas).trim();
              var sRawUser3 = (existingSiswaRows[sr3][4] || '').trim().toLowerCase();
              var sPass3 = (existingSiswaRows[sr3][5] || '123456').trim();
              if (!sNama3 && !sNisn3 && !sRawUser3) continue;

              var sFinalUser3 = '';
              if (!sRawUser3 || sRawUser3 === sNisn3.toLowerCase() || usedSiswaUsernames[sRawUser3]) {
                sFinalUser3 = generateMigratedUsername(sNama3, sNisn3, usedSiswaUsernames);
              } else {
                sFinalUser3 = sRawUser3;
                usedSiswaUsernames[sFinalUser3] = true;
              }
              migratedSiswaRows.push([sId3, sNama3, sNisn3, sKelasVal3, sFinalUser3, sPass3]);
            }
          }

          if (migratedSiswaRows.length > 0) {
            sKelas.getRange(1, 1, migratedSiswaRows.length, headerSiswaKelas.length).setValues(migratedSiswaRows);
          }
        }
      }
      formatDatabaseSheet(sKelas, headerSiswaKelas.length, [1, 2, 3, 4, 5, 6]);
    }

    // 7. Setup Sheet Pengaturan_Sistem (Konfigurasi Global Web App & Safe Migrate Parameter Baru)
    var sheetPengaturan = ss.getSheetByName('Pengaturan_Sistem');
    var headerPengaturan = ['Kunci_Pengaturan', 'Nilai_Pengaturan', 'Keterangan'];
    var defaultPengaturan = [
      ['Nama_Sekolah', 'PKBM Assolahiyah', 'Nama institusi / sekolah yang tampil di seluruh aplikasi'],
      ['Tahun_Ajaran', '2026/2027 - Semester Ganjil', 'Periode tahun ajaran dan semester ujian aktif'],
      ['Izinkan_Registrasi', 'Aktif', 'Status pendaftaran akun baru mandiri dari halaman login (Aktif / Nonaktif)'],
      ['PIN_Registrasi', '', 'Kode PIN opsional untuk pendaftaran akun baru (kosongkan jika bebas)'],
      ['Batas_Pelanggaran', '3', 'Batas maksimal pelanggaran anti-curang sebelum ujian otomatis selesai (0 = nonaktif)'],
      ['Status_Maintenance', 'Nonaktif', 'Mode pemeliharaan sistem ujian (Aktif / Nonaktif)'],
      ['Jenis_Suara_Pelanggaran', 'sirine', 'Jenis suara peringatan saat siswa terdeteksi keluar/mencontek (sirine / bel / tts / custom / off)'],
      ['Teks_Suara_Pelanggaran', 'Peringatan! Dilarang keluar dari halaman ujian atau mencontek!', 'Kalimat ucapan peringatan (Text-to-Speech) yang dibacakan saat pelanggaran'],
      ['Audio_Kustom_Pelanggaran', '', 'URL Google Drive atau data audio kustom (.mp3/.wav) pilihan Admin untuk peringatan ujian']
    ];

    if (!sheetPengaturan) {
      sheetPengaturan = ss.insertSheet('Pengaturan_Sistem');
      sheetPengaturan.getRange(1, 1, 1, headerPengaturan.length).setValues([headerPengaturan]);
      sheetPengaturan.getRange(2, 1, defaultPengaturan.length, headerPengaturan.length).setValues(defaultPengaturan);
    } else {
      var existingSettingRows = sheetPengaturan.getDataRange().getDisplayValues();
      var existingKeys = {};
      for (var p = 1; p < existingSettingRows.length; p++) {
        existingKeys[(existingSettingRows[p][0] || '').trim()] = true;
      }
      var newSettingRows = [];
      for (var d = 0; d < defaultPengaturan.length; d++) {
        if (!existingKeys[defaultPengaturan[d][0]]) {
          newSettingRows.push(defaultPengaturan[d]);
        }
      }
      if (newSettingRows.length > 0) {
        sheetPengaturan.getRange(sheetPengaturan.getLastRow() + 1, 1, newSettingRows.length, headerPengaturan.length).setValues(newSettingRows);
      }
    }
    formatDatabaseSheet(sheetPengaturan, headerPengaturan.length, [1, 2, 3]);

    // 8. Setup Sheet Mata_Pelajaran (Standar KKM 70, Acak_Soal & Safe Migrate Non-Destruktif)
    var sheetMapel = ss.getSheetByName('Mata_Pelajaran');
    var headerMapel = ['ID_Mapel', 'Nama_Mapel', 'Tingkat_Kelas', 'ID_Guru', 'Nama_Guru', 'Token_Mapel', 'KKM', 'Status_Mapel', 'Acak_Soal'];
    if (!sheetMapel) {
      sheetMapel = ss.insertSheet('Mata_Pelajaran');
      sheetMapel.getRange(1, 1, 1, headerMapel.length).setValues([headerMapel]);

      var dataMapelAwal = [
        ['SUB-0001', 'TIK', 'Kelas 10', '-', 'Belum Diampu', 'T0SFC4', '70', 'Ready', 'Nonaktif'],
        ['SUB-0002', 'Matematika', 'Kelas 12', '-', 'Belum Diampu', 'MATH12', '70', 'Ready', 'Nonaktif'],
        ['SUB-0003', 'Pemrograman Web', 'Kelas 12', '-', 'Belum Diampu', 'WEB123', '70', 'Ready', 'Nonaktif']
      ];
      sheetMapel.getRange(2, 1, dataMapelAwal.length, headerMapel.length).setValues(dataMapelAwal);
    } else {
      // Safe Migrate: Tambahkan kolom Acak_Soal di paling kanan jika belum ada, serta selaraskan KKM lama (75) menjadi 70 secara non-destruktif
      var mapelLastCol = sheetMapel.getLastColumn();
      var currentMapelHeaders = mapelLastCol > 0 ? sheetMapel.getRange(1, 1, 1, mapelLastCol).getDisplayValues()[0] : [];
      var needAddAcakCol = (mapelLastCol < headerMapel.length || currentMapelHeaders.indexOf('Acak_Soal') === -1);

      if (needAddAcakCol) {
        sheetMapel.getRange(1, headerMapel.length).setValue('Acak_Soal');
      }

      if (sheetMapel.getLastRow() > 1) {
        var existingMapelRows = sheetMapel.getRange(1, 1, sheetMapel.getLastRow(), headerMapel.length).getDisplayValues();
        var legacySeedTokens = { 'T0SFC4': true, 'MATH12': true, 'WEB123': true };
        var legacySeedIds = { 'SUB-0001': true, 'SUB-0002': true, 'SUB-0003': true };
        var mapelUpdated = false;

        for (var mr = 1; mr < existingMapelRows.length; mr++) {
          var mId = (existingMapelRows[mr][0] || '').trim().toUpperCase();
          var mGuruId = (existingMapelRows[mr][3] || '').trim();
          var mGuruNama = (existingMapelRows[mr][4] || '').trim();
          var mToken = (existingMapelRows[mr][5] || '').trim().toUpperCase();
          var mKkm = (existingMapelRows[mr][6] || '').trim();
          var mAcak = (existingMapelRows[mr][8] || '').trim();

          var isLegacyDefaultSeed = (legacySeedIds[mId] && legacySeedTokens[mToken]) &&
            (mGuruId === 'GURU-0001' || mGuruNama.toLowerCase() === 'ahmad fauzi, s.pd');

          if (isLegacyDefaultSeed || (!mGuruId && !mGuruNama)) {
            existingMapelRows[mr][3] = '-';
            existingMapelRows[mr][4] = 'Belum Diampu';
            mapelUpdated = true;
          }

          if (mKkm === '' || mKkm === '75') {
            existingMapelRows[mr][6] = '70';
            mapelUpdated = true;
          }

          if (mAcak !== 'Aktif' && mAcak !== 'Nonaktif') {
            existingMapelRows[mr][8] = (mAcak.toLowerCase() === 'aktif') ? 'Aktif' : 'Nonaktif';
            mapelUpdated = true;
          }
        }

        if (mapelUpdated) {
          sheetMapel.getRange(1, 1, existingMapelRows.length, headerMapel.length).setValues(existingMapelRows);
        }
      }
    }
    formatDatabaseSheet(sheetMapel, headerMapel.length, [1, 2, 3, 4, 5, 6, 7, 8, 9]);

    // 9. Safe Migrate Otomatis dari Sheet 'Akun' Lama (Jika Pernah Dibuat Sebelumnya)
    var sheetAkunLama = ss.getSheetByName('Akun');
    if (sheetAkunLama && sheetAkunLama.getLastRow() > 1) {
      var dataLama = sheetAkunLama.getDataRange().getDisplayValues();
      
      var guruExisting = sheetGuru.getDataRange().getDisplayValues();
      var guruNips = {};
      for (var g = 1; g < guruExisting.length; g++) {
        guruNips[(guruExisting[g][2] || '').trim().toLowerCase()] = true;
        var exGUser = (guruExisting[g][3] || '').trim().toLowerCase();
        if (exGUser) usedGuruUsernames[exGUser] = true;
      }
      var barisGuruBaru = [];
      var nextGuruNum = guruExisting.length;

      var mapMigrasiSiswa = {};
      for (var idx = 1; idx < dataLama.length; idx++) {
        var namaLama = (dataLama[idx][1] || '').trim();
        var loginLama = (dataLama[idx][2] || '').trim();
        var passLama = (dataLama[idx][3] || '').trim();
        var peranLama = (dataLama[idx][4] || '').trim().toLowerCase();
        var kelasLama = (dataLama[idx][5] || '').trim();

        if (!loginLama) continue;

        if (peranLama === 'guru') {
          if (!guruNips[loginLama.toLowerCase()]) {
            var idGuruBaru = 'GURU-' + ('0000' + nextGuruNum).slice(-4);
            var usernameGuruBaru = generateMigratedUsername(namaLama, loginLama, usedGuruUsernames);
            barisGuruBaru.push([idGuruBaru, namaLama, loginLama, usernameGuruBaru, passLama]);
            guruNips[loginLama.toLowerCase()] = true;
            nextGuruNum++;
          }
        } else if (peranLama === 'siswa' && kelasLama) {
          var namaTargetSheet = 'Siswa_' + kelasLama.replace(/\s+/g, '_');
          if (!mapMigrasiSiswa[namaTargetSheet]) {
            mapMigrasiSiswa[namaTargetSheet] = [];
          }
          mapMigrasiSiswa[namaTargetSheet].push([namaLama, loginLama, passLama, kelasLama]);
        }
      }

      if (barisGuruBaru.length > 0) {
        sheetGuru.getRange(sheetGuru.getLastRow() + 1, 1, barisGuruBaru.length, headerGuru.length).setValues(barisGuruBaru);
        formatDatabaseSheet(sheetGuru, headerGuru.length, [1, 2, 3, 4, 5]);
      }

      for (var targetSheetName in mapMigrasiSiswa) {
        var targetSheet = ss.getSheetByName(targetSheetName);
        if (!targetSheet) {
          targetSheet = ss.insertSheet(targetSheetName);
          targetSheet.getRange(1, 1, 1, headerSiswaKelas.length).setValues([headerSiswaKelas]);
        }
        var existingSiswaRows2 = targetSheet.getDataRange().getDisplayValues();
        var siswaNisns = {};
        for (var sr4 = 1; sr4 < existingSiswaRows2.length; sr4++) {
          siswaNisns[(existingSiswaRows2[sr4][2] || '').trim().toLowerCase()] = true;
          var exSUser = (existingSiswaRows2[sr4][4] || '').trim().toLowerCase();
          if (exSUser) usedSiswaUsernames[exSUser] = true;
        }
        var nextSiswaNum = existingSiswaRows2.length;
        var kandidat = mapMigrasiSiswa[targetSheetName];
        var barisSiswaBaru = [];

        for (var c = 0; c < kandidat.length; c++) {
          var sNisnLama = kandidat[c][1];
          if (!siswaNisns[sNisnLama.toLowerCase()]) {
            var idSiswaBaru = 'SISWA-' + ('0000' + nextSiswaNum).slice(-4);
            var usernameSiswaBaru = generateMigratedUsername(kandidat[c][0], sNisnLama, usedSiswaUsernames);
            barisSiswaBaru.push([idSiswaBaru, kandidat[c][0], sNisnLama, kandidat[c][3], usernameSiswaBaru, kandidat[c][2]]);
            siswaNisns[sNisnLama.toLowerCase()] = true;
            nextSiswaNum++;
          }
        }

        if (barisSiswaBaru.length > 0) {
          targetSheet.getRange(targetSheet.getLastRow() + 1, 1, barisSiswaBaru.length, headerSiswaKelas.length).setValues(barisSiswaBaru);
          formatDatabaseSheet(targetSheet, headerSiswaKelas.length, [1, 2, 3, 4, 5, 6]);
        }
      }
    }

    // 10. Verifikasi & Siapkan Folder Penyimpanan Gambar Soal di Google Drive (Memicu izin DriveApp saat setupDatabase dijalankan)
    var driveFolderInfo = '';
    try {
      var schoolNameSetting = 'PKBM_Assolahiyah';
      var settingRowsNow = sheetPengaturan.getDataRange().getDisplayValues();
      for (var st = 1; st < settingRowsNow.length; st++) {
        if ((settingRowsNow[st][0] || '').trim() === 'Nama_Sekolah' && (settingRowsNow[st][1] || '').trim() !== '') {
          schoolNameSetting = settingRowsNow[st][1].trim().replace(/[^a-zA-Z0-9_-]/g, '_');
          break;
        }
      }
      var targetFolderName = 'Gambar_Soal_' + schoolNameSetting;
      var folderIter = DriveApp.getFoldersByName(targetFolderName);
      var targetDriveFolder = folderIter.hasNext() ? folderIter.next() : DriveApp.createFolder(targetFolderName);
      driveFolderInfo = ', & Folder Drive (' + targetDriveFolder.getName() + ')';
    } catch (driveErr) {
      driveFolderInfo = ' (Catatan: Jalankan otorisasiGoogleDrive untuk aktivasi Drive)';
    }
    
    SpreadsheetApp.flush();
    return "Setup & Perapihan Database Lengkap (Jadwal Hari/Tanggal/Waktu, KKM 70, Format Teks Rapi" + driveFolderInfo + ") Berhasil!";
  } catch (e) {
    return "Error Setup: " + e.toString();
  }
}