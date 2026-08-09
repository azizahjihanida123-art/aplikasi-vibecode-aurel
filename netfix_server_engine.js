/**
 * ==============================================================================
 * NetFix TJKT - Backend Logic Engine
 * File: code.gs
 * Deskripsi: Menangani routing Web App, operasi CRUD Spreadsheet,
 *            pencarian, pagination server-side, dan notifikasi email.
 * ==============================================================================
 */

/**
 * Fungsi utama untuk melayani tampilan Web App HTML
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('NetFix TJKT - Sistem Pelaporan Gangguan Lab')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Helper untuk mendapatkan objek Spreadsheet utama
 */
function getSpreadsheet() {
  const scriptProperties = PropertiesService.getScriptProperties();
  let spreadsheetId = scriptProperties.getProperty('SPREADSHEET_ID');

  if (spreadsheetId) {
    try {
      return SpreadsheetApp.openById(spreadsheetId);
    } catch (e) {
      Logger.log("Gagal membuka spreadsheet via ID: " + e.message);
    }
  }

  // Fallback: Cari file berdasarkan nama jika ID belum tersimpan
  const files = DriveApp.getFilesByName("Database NetFix TJKT");
  if (files.hasNext()) {
    const ss = SpreadsheetApp.open(files.next());
    scriptProperties.setProperty('SPREADSHEET_ID', ss.getId());
    return ss;
  }

  throw new Error("Database Spreadsheet tidak ditemukan. Harap jalankan fungsi setupDatabase() di setup.gs terlebih dahulu!");
}

/**
 * Mengambil ringkasan statistik dan 5 tiket gangguan terbaru untuk Dashboard
 */
function getDashboardStats() {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName("Tiket");
    if (!sheet) return { success: false, message: "Sheet 'Tiket' tidak ditemukan." };

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return {
        success: true,
        stats: { totalTiket: 0, totalBaru: 0, totalDiproses: 0, totalSelesai: 0, totalDarurat: 0 },
        recentTickets: []
      };
    }

    const rows = data.slice(1); // Abaikan header
    let totalTiket = rows.length;
    let totalBaru = 0;
    let totalDiproses = 0;
    let totalSelesai = 0;
    let totalDarurat = 0;

    const allTickets = [];

    rows.forEach((row, index) => {
      const status = (row[9] || "").toString().trim();
      const prioritas = (row[6] || "").toString().trim();

      if (status === "Baru") totalBaru++;
      else if (status === "Diproses") totalDiproses++;
      else if (status === "Selesai") totalSelesai++;

      if (prioritas === "Darurat") totalDarurat++;

      allTickets.push({
        rowIndex: index + 2, // Baris asli di spreadsheet
        id: row[0],
        pelapor: row[1],
        peran: row[2],
        email: row[3],
        lokasi: row[4],
        kategori: row[5],
        prioritas: row[6],
        judul: row[7],
        deskripsi: row[8],
        status: row[9],
        teknisi: row[10],
        catatan: row[11],
        tglLapor: formatDate(row[12]),
        tglSelesai: row[13] ? formatDate(row[13]) : "-"
      });
    });

    // Urutkan tiket terbaru ke tertua (paling atas)
    const recentTickets = allTickets.reverse().slice(0, 5);

    return {
      success: true,
      stats: { totalTiket, totalBaru, totalDiproses, totalSelesai, totalDarurat },
      recentTickets
    };
  } catch (err) {
    return { success: false, message: "Gagal memuat statistik: " + err.message };
  }
}

/**
 * Mengambil daftar tiket dengan pencarian, filter status, filter prioritas, dan pagination
 */
function getTicketsData(page, pageSize, searchQuery, statusFilter, priorityFilter) {
  try {
    page = page || 1;
    pageSize = pageSize || 10;
    searchQuery = (searchQuery || "").toLowerCase().trim();
    statusFilter = (statusFilter || "").trim();
    priorityFilter = (priorityFilter || "").trim();

    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName("Tiket");
    if (!sheet) return { success: false, message: "Sheet 'Tiket' tidak ditemukan." };

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: true, items: [], totalPages: 1, totalItems: 0, currentPage: 1 };
    }

    const rows = data.slice(1);
    let filtered = [];

    rows.forEach((row, index) => {
      const item = {
        rowIndex: index + 2,
        id: (row[0] || "").toString(),
        pelapor: (row[1] || "").toString(),
        peran: (row[2] || "").toString(),
        email: (row[3] || "").toString(),
        lokasi: (row[4] || "").toString(),
        kategori: (row[5] || "").toString(),
        prioritas: (row[6] || "").toString(),
        judul: (row[7] || "").toString(),
        deskripsi: (row[8] || "").toString(),
        status: (row[9] || "").toString(),
        teknisi: (row[10] || "").toString(),
        catatan: (row[11] || "").toString(),
        tglLapor: formatDate(row[12]),
        tglSelesai: row[13] ? formatDate(row[13]) : "-"
      };

      // Filter Pencarian
      const matchSearch = !searchQuery || 
        item.id.toLowerCase().includes(searchQuery) ||
        item.pelapor.toLowerCase().includes(searchQuery) ||
        item.lokasi.toLowerCase().includes(searchQuery) ||
        item.judul.toLowerCase().includes(searchQuery) ||
        item.kategori.toLowerCase().includes(searchQuery);

      // Filter Status
      const matchStatus = !statusFilter || item.status === statusFilter;

      // Filter Prioritas
      const matchPriority = !priorityFilter || item.prioritas === priorityFilter;

      if (matchSearch && matchStatus && matchPriority) {
        filtered.push(item);
      }
    });

    // Urutkan tiket terbaru di paling atas
    filtered.reverse();

    // Server-side Pagination
    const totalItems = filtered.length;
    const totalPages = Math.ceil(totalItems / pageSize) || 1;
    const validPage = Math.max(1, Math.min(page, totalPages));
    const startIndex = (validPage - 1) * pageSize;
    const paginatedItems = filtered.slice(startIndex, startIndex + pageSize);

    return {
      success: true,
      items: paginatedItems,
      totalPages: totalPages,
      totalItems: totalItems,
      currentPage: validPage
    };
  } catch (err) {
    return { success: false, message: "Gagal mengambil data tiket: " + err.message };
  }
}

/**
 * Membuat laporan tiket gangguan baru (Create Ticket)
 */
function createTicket(form) {
  try {
    // Validasi Input
    if (!form.namaPelapor || !form.email || !form.lokasi || !form.judulMasalah || !form.deskripsi) {
      return { success: false, message: "Harap isi semua field formulir yang wajib!" };
    }

    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName("Tiket");
    
    // Generate ID Tiket unik (Contoh: TKT-2026-1004)
    const year = new Date().getFullYear();
    const nextNumber = 1000 + sheet.getLastRow();
    const ticketId = "TKT-" + year + "-" + nextNumber;

    const now = new Date();
    const newRow = [
      ticketId,
      form.namaPelapor.trim(),
      form.peran || "Siswa",
      form.email.trim(),
      form.lokasi.trim(),
      form.kategori || "Koneksi Internet",
      form.prioritas || "Sedang",
      form.judulMasalah.trim(),
      form.deskripsi.trim(),
      "Baru", // Status awal
      "Belum Ditugaskan", // Teknisi awal
      "-", // Catatan awal
      now,
      "" // Tanggal selesai
    ];

    sheet.appendRow(newRow);

    // Audit Log & Email
    logActivity(form.namaPelapor, "CREATE_TICKET", "Membuat tiket baru: " + ticketId + " (" + form.judulMasalah + ")");
    sendNotificationEmail(
      form.email, 
      "Laporan Gangguan Diterima [" + ticketId + "]",
      `Halo ${form.namaPelapor},\n\nTerima kasih telah melaporkan gangguan teknis.\n\nDetail Tiket:\n- ID Tiket: ${ticketId}\n- Lokasi: ${form.lokasi}\n- Masalah: ${form.judulMasalah}\n- Status: Baru\n\nTim teknisi Lab TJKT akan segera menindaklanjuti laporan ini.`
    );

    return {
      success: true,
      message: "Laporan tiket berhasil dikirim dengan ID: " + ticketId,
      ticketId: ticketId
    };
  } catch (err) {
    return { success: false, message: "Gagal menyimpan tiket: " + err.message };
  }
}

/**
 * Mengubah status penanganan tiket oleh teknisi (Update Ticket)
 */
function updateTicketStatus(ticketId, newStatus, technician, notes) {
  try {
    if (!ticketId || !newStatus) {
      return { success: false, message: "ID Tiket dan Status Wajib Diisi!" };
    }

    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName("Tiket");
    const data = sheet.getDataRange().getValues();

    let targetRowIndex = -1;
    let pelaporEmail = "";
    let pelaporNama = "";

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === ticketId) {
        targetRowIndex = i + 1;
        pelaporNama = data[i][1];
        pelaporEmail = data[i][3];
        break;
      }
    }

    if (targetRowIndex === -1) {
      return { success: false, message: "Tiket dengan ID " + ticketId + " tidak ditemukan." };
    }

    // Update Kolom: Status (J), Teknisi (K), Catatan (L)
    sheet.getRange(targetRowIndex, 10).setValue(newStatus);
    sheet.getRange(targetRowIndex, 11).setValue(technician || "Teknisi TJKT");
    sheet.getRange(targetRowIndex, 12).setValue(notes || "Pembaruan penanganan.");

    // Jika Status "Selesai", set Tanggal Selesai (N)
    if (newStatus === "Selesai") {
      sheet.getRange(targetRowIndex, 14).setValue(new Date());
    }

    logActivity(technician || "Teknisi", "UPDATE_STATUS", "Memperbarui tiket " + ticketId + " menjadi " + newStatus);

    // Kirim notifikasi email perubahan status ke pelapor
    if (pelaporEmail) {
      sendNotificationEmail(
        pelaporEmail,
        "Pembaruan Status Tiket [" + ticketId + "] - " + newStatus,
        `Halo ${pelaporNama},\n\nTiket gangguan Anda (${ticketId}) telah diperbarui.\n\n- Status Baru: ${newStatus}\n- Teknisi: ${technician || 'Teknisi TJKT'}\n- Catatan: ${notes || '-'}\n\nTerima kasih.`
      );
    }

    return {
      success: true,
      message: "Status tiket " + ticketId + " berhasil diperbarui menjadi '" + newStatus + "'."
    };
  } catch (err) {
    return { success: false, message: "Gagal memperbarui status: " + err.message };
  }
}

/**
 * Menghapus data tiket berdasarkan baris indeks spreadsheet
 */
function deleteTicket(rowIndex) {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName("Tiket");

    if (rowIndex < 2 || rowIndex > sheet.getLastRow()) {
      return { success: false, message: "Baris data tiket tidak valid!" };
    }

    const ticketId = sheet.getRange(rowIndex, 1).getValue();
    sheet.deleteRow(rowIndex);

    logActivity("Admin", "DELETE_TICKET", "Menghapus tiket baris " + rowIndex + " (ID: " + ticketId + ")");

    return { success: true, message: "Tiket " + ticketId + " berhasil dihapus secara permanen." };
  } catch (err) {
    return { success: false, message: "Gagal menghapus tiket: " + err.message };
  }
}

/**
 * Helper pengiriman email otomatis via Google MailApp
 */
function sendNotificationEmail(toEmail, subject, bodyText) {
  try {
    if (!toEmail || !toEmail.includes("@")) return;
    MailApp.sendEmail({
      to: toEmail,
      subject: "[NetFix TJKT] " + subject,
      body: bodyText
    });
  } catch (e) {
    Logger.log("Gagal mengirim email ke " + toEmail + ": " + e.message);
  }
}

/**
 * Pencatatan riwayat aksi (Audit Log)
 */
function logActivity(actor, actionType, detail) {
  try {
    const ss = getSpreadsheet();
    let logSheet = ss.getSheetByName("LogAktivitas");
    if (!logSheet) {
      logSheet = ss.insertSheet("LogAktivitas");
      logSheet.appendRow(["Timestamp", "Aktor", "Jenis Aksi", "Detail Aktivitas"]);
    }
    logSheet.appendRow([new Date(), actor, actionType, detail]);
  } catch (e) {
    Logger.log("Gagal mencatat log aktivitas: " + e.message);
  }
}

/**
 * Format tanggal Indonesia ramah pengguna
 */
function formatDate(dateVal) {
  if (!dateVal) return "-";
  try {
    const d = new Date(dateVal);
    if (isNaN(d.getTime())) return dateVal.toString();
    return Utilities.formatDate(d, Session.getScriptTimeZone(), "dd MMM yyyy, HH:mm");
  } catch (e) {
    return dateVal.toString();
  }
}