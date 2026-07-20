// Fungsi utama untuk memuat halaman web Voluntra
function doGet(e) {
  setupDatabase(); // Memastikan semua sheet dan kolom siap digunakan
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('Voluntra - Volunteer Nusantara Portal')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Setup Database Otomatis di Google Spreadsheet terpilih
function setupDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Setup Sheet Users
  var userSheet = ss.getSheetByName("Users");
  if (!userSheet) {
    userSheet = ss.insertSheet("Users");
    userSheet.appendRow(["Email", "Password", "Location", "Phone", "Role"]);
  }
  
  // 2. Setup Sheet Events (Katalog Program Sukarelawan)
  var eventSheet = ss.getSheetByName("Events");
  if (!eventSheet) {
    eventSheet = ss.insertSheet("Events");
    eventSheet.appendRow(["Title", "Description", "Position Bidang", "Compensation", "Category", "Location"]);
    // Data contoh event
    eventSheet.appendRow([
      "Mengajar Nusantara", 
      "Program mengajar anak-anak di daerah pelosok untuk meningkatkan literasi digital dan pengenalan sains.", 
      "Edukasi / Pengajar", 
      "Sertifikat Digital & Uang Saku Bulanan", 
      "Pendidikan", 
      "Yogyakarta"
    ]);
    eventSheet.appendRow([
      "Bersih Pantai Kita", 
      "Aksi nyata pembersihan sampah plastik di pesisir pantai bersama komunitas lokal dan edukasi daur ulang.", 
      "Logistik & Lapangan", 
      "Konsumsi & Transportasi Lokal", 
      "Lingkungan", 
      "Bali"
    ]);
  }

  // 3. Setup Sheet Registrations (Pendaftaran Calon Relawan)
  var regSheet = ss.getSheetByName("Registrations");
  if (!regSheet) {
    regSheet = ss.insertSheet("Registrations");
    regSheet.appendRow(["ID", "Event Title", "User Email", "User Phone", "Motivation", "Status", "Timestamp"]);
  }
}

// Proses Registrasi User Baru (Role Default: 'User')
function registerUser(email, password, location, phone) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Users");
  var data = sheet.getDataRange().getValues();
  
  // Validasi apakah email sudah terdaftar
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === email) {
      return { success: false, message: "Email ini sudah terdaftar di sistem!" };
    }
  }
  
  sheet.appendRow([email, password, location, phone, "User"]);
  return { success: true, message: "Registrasi akun berhasil! Silakan masuk." };
}

// Proses Login User & Admin
function loginUser(email, password) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Users");
  var data = sheet.getDataRange().getValues();
  
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === email && data[i][1] === password) {
      return { 
        success: true, 
        user: { 
          email: data[i][0], 
          location: data[i][2], 
          phone: data[i][3],
          role: data[i][4] || "User" 
        } 
      };
    }
  }
  return { success: false, message: "Email atau password salah." };
}

// Mengambil Data Event dari Spreadsheet
function getEventsData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Events");
  var data = sheet.getDataRange().getValues();
  
  var events = [];
  for (var i = 1; i < data.length; i++) {
    events.push({
      title: data[i][0],
      description: data[i][1],
      position: data[i][2],
      compensation: data[i][3],
      category: data[i][4],
      location: data[i][5]
    });
  }
  return events;
}

// Mengirim Lamaran Pendaftaran Event baru dari User
function applyToEvent(eventTitle, userEmail, userPhone, motivation) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Registrations");
    var regId = "REG-" + Math.floor(1000 + Math.random() * 9000);
    var timestamp = new Date().toLocaleString();
    
    sheet.appendRow([regId, eventTitle, userEmail, userPhone, motivation, "Pending", timestamp]);
    return { success: true, message: "Aplikasi Anda berhasil dikirim! Silakan pantau status pendaftaran secara berkala." };
  } catch (err) {
    return { success: false, message: "Terjadi kesalahan: " + err.toString() };
  }
}

// Mendapatkan status pendaftaran spesifik milik user yang sedang aktif
function getUserRegistrations(userEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Registrations");
  var data = sheet.getDataRange().getValues();
  
  var myRegs = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][2] === userEmail) {
      myRegs.push({
        id: data[i][0],
        eventTitle: data[i][1],
        motivation: data[i][4],
        status: data[i][5],
        timestamp: data[i][6]
      });
    }
  }
  return myRegs;
}

// Menambahkan Event baru oleh Admin
function createNewEventByAdmin(title, description, position, compensation, category, location) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Events");
    sheet.appendRow([title, description, position, compensation, category, location]);
    return { success: true, message: "Event baru '" + title + "' berhasil dipublikasikan!" };
  } catch(err) {
    return { success: false, message: err.toString() };
  }
}

// Menghapus Event tertentu berdasarkan judul
function deleteEventByAdmin(eventTitle) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Events");
    var data = sheet.getDataRange().getValues();
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === eventTitle) {
        sheet.deleteRow(i + 1);
        return { success: true, message: "Event berhasil dihapus." };
      }
    }
    return { success: false, message: "Event tidak ditemukan." };
  } catch(err) {
    return { success: false, message: err.toString() };
  }
}

// Mendapatkan seluruh daftar Registrasi Pendaftaran untuk disetujui Admin
function getAllRegistrationsForAdmin() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Registrations");
  var data = sheet.getDataRange().getValues();
  
  var list = [];
  for (var i = 1; i < data.length; i++) {
    list.push({
      rowIndex: i + 1,
      id: data[i][0],
      eventTitle: data[i][1],
      userEmail: data[i][2],
      userPhone: data[i][3],
      motivation: data[i][4],
      status: data[i][5],
      timestamp: data[i][6]
    });
  }
  return list.reverse();
}

// Memperbarui status lamaran (Disetujui/Ditolak) oleh Admin
function updateRegistrationStatusByAdmin(rowIndex, newStatus) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Registrations");
    sheet.getRange(rowIndex, 6).setValue(newStatus);
    return { success: true, message: "Status pendaftaran diperbarui menjadi: " + newStatus };
  } catch(err) {
    return { success: false, message: err.toString() };
  }
}

// Mendapatkan ringkasan statistik cepat untuk dashboard Admin
function getAdminStats() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var userCount = ss.getSheetByName("Users").getLastRow() - 1;
  var eventCount = ss.getSheetByName("Events").getLastRow() - 1;
  var regCount = ss.getSheetByName("Registrations").getLastRow() - 1;
  
  return {
    totalUsers: userCount < 0 ? 0 : userCount,
    totalEvents: eventCount < 0 ? 0 : eventCount,
    totalApplications: regCount < 0 ? 0 : regCount
  };
}
