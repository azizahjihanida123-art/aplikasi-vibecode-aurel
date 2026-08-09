/**
 * ==============================================================================
 * NetFix TJKT - Script Inisialisasi Database Spreadsheet & Trigger
 * File: setup.gs
 * Deskripsi: Membuat sheet, header kolom, dan data dummy pengujian awal.
 * ==============================================================================
 */

const SPREADSHEET_NAME = "Database NetFix TJKT";

/**
 * Fungsi Utama Inisialisasi Database
 * Jalankan fungsi ini 1 kali dari editor Google Apps Script.
 */
function setupDatabase() {
  let ss;
  const files = DriveApp.getFilesByName(SPREADSHEET_NAME);
  
  if (files.hasNext()) {
    ss = SpreadsheetApp.open(files.next());
  } else {
    ss = SpreadsheetApp.create(SPREADSHEET_NAME);
  }
  
  // Simpan ID Spreadsheet ke Script Properties
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());

  // 1. Sheet Tiket Gangguan
  let sheetTiket = getOrCreateSheet(ss, "Tiket");
  setupHeader(sheetTiket, [
    "ID Tiket", "Nama Pelapor", "Peran", "Email", "Lokasi / Lab", 
    "Kategori", "Prioritas", "Judul Masalah", "Deskripsi", "Status", 
    "Teknisi Penanggungjawab", "Catatan Penanganan", "Tanggal Lapor", "Tanggal Selesai"
  ]);

  // 2. Sheet Log Aktivitas (Audit Trail)
  let sheetLog = getOrCreateSheet(ss, "LogAktivitas");
  setupHeader(sheetLog, [
    "Timestamp", "Aktor", "Jenis Aksi", "Detail Aktivitas"
  ]);

  // Isi data dummy jika sheet Tiket masih kosong
  if (sheetTiket.getLastRow() <= 1) {
    populateDummyTiket(sheetTiket);
  }

  Logger.log("✅ Setup Database NetFix TJKT Berhasil!");
  Logger.log("Link Spreadsheet: " + ss.getUrl());
  return "Setup Berhasil! Link Spreadsheet: " + ss.getUrl();
}

/**
 * Helper untuk mengambil atau membuat sheet baru jika belum ada
 */
function getOrCreateSheet(ss, sheetName) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  return sheet;
}

/**
 * Helper styling header sheet
 */
function setupHeader(sheet, headers) {
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    const range = sheet.getRange(1, 1, 1, headers.length);
    range.setBackground("#0f172a")
         .setFontColor("#ffffff")
         .setFontWeight("bold")
         .setHorizontalAlignment("center");
    sheet.setFrozenRows(1);
  }
}

/**
 * Memasukkan data dummy awal tiket gangguan
 */
function populateDummyTiket(sheet) {
  const now = new Date();
  const yesterday = new Date(now.getTime() - 86400000);
  const twoDaysAgo = new Date(now.getTime() - 86400000 * 2);

  const dummyData = [
    [
      "TKT-2026-1001", "Rizky Ramadhan", "Siswa", "rizky.siswa@smkn1bms.sch.id", "Lab TJKT 1 - PC 12",
      "Koneksi Internet", "Tinggi", "PC tidak bisa akses internet / RFO Putus",
      "Kabel UTP tidak terdeteksi link di PC 12, indikator port switch mati.",
      "Diproses", "Budi Santoso, S.ST", "Sedang pengecekan kabel crimping RJ45", yesterday, ""
    ],
    [
      "TKT-2026-1002", "Ahmad Fauzi, S.Kom", "Guru", "ahmad.fauzi@smkn1bms.sch.id", "Lab TJKT 2 (Server Room)",
      "Switch / Router", "Darurat", "Router Utama MikroTik RB1100 Overheat & Reboot",
      "Router core di Lab 2 sering reboot sendiri setiap 15 menit.",
      "Baru", "Belum Ditugaskan", "-", now, ""
    ],
    [
      "TKT-2026-1003", "Siti Aminah", "Siswa", "siti.aminah@smkn1bms.sch.id", "Lab Fiber Optic",
      "Fiber Optic", "Sedang", "Fusion Splicer AI-9 Error Alignment",
      "Kamera optik kotor sehingga proses splicing selalu Gagal Alignment.",
      "Selesai", "Budi Santoso, S.ST", "Pembersihan lensa kamera optik & kalibrasi ulang", twoDaysAgo, yesterday
    ]
  ];

  dummyData.forEach(row => sheet.appendRow(row));
}