// SIM ASY-SYIFA SPREADSHEET ENGINE V2.3 - EDISI JADWAL SHALAT & IQAMAH INDIVIDUAL UJUNGBERUNG
// Author: Gemini Google AI untuk DKM Masjid Asy-Syifa

/**
 * Mengirimkan file HTML index ke pengguna saat web app diakses
 */
function doGet() {
  initDatabase();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('SIM Asy-Syifa - Sistem Informasi Masjid')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Inisialisasi Database: Otomatis mendeteksi dan membuat Sheet 
 * beserta baris header kolom jika belum ada di Spreadsheet.
 */
function initDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetsConfig = {
    "masjid_profile": ["nama", "alamat", "visi", "misi"],
    "struktur_organisasi": ["id", "nama", "jabatan", "no_hp", "alamat", "foto_url"],
    "quran_hadits": ["id", "tipe", "referensi_surat", "teks_arab", "terjemahan"],
    "running_text": ["id", "pesan", "aktif"],
    "jadwal_shalat": [
      "id", "tanggal", "imsak", "subuh", "dzuhur", "ashar", "maghrib", "isya", 
      "jeda_subuh", "jeda_dzuhur", "jeda_ashar", "jeda_maghrib", "jeda_isya"
    ],
    "kegiatan": ["id", "nama_event", "tanggal", "waktu", "pembicara", "lokasi"],
    "pengumuman": ["id", "tanggal", "judul", "isi", "pin"],
    "galeri": ["id", "judul", "tipe", "url"],
    "kas_masjid": ["id", "tanggal", "uraian", "jenis", "nominal"],
    "jadwal_khotib": ["id", "tanggal", "khotib", "imam", "muadzin", "tema_khotbah"]
  };
  
  for (let name in sheetsConfig) {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.appendRow(sheetsConfig[name]);
      
      // Tambahkan data default khusus untuk profil masjid pertama kali
      if (name === "masjid_profile") {
        sheet.appendRow([
          "Masjid Jami Asy-Syifa", 
          "Jl. Cibiru Indah Raya No. 45, Cibiru, Bandung, Jawa Barat", 
          "Mewujudkan Masjid Sehat, Nyaman, Serta Menjadi Pusat Kemaslahatan Umat", 
          "Melayani jamaah dengan ikhlas melalui pengelolaan dakwah, ibadah, sosial, & ekonomi syariah"
        ]);
      }
    } else {
      // Validasi & migrasi kolom jadwal_shalat lama ke format baru jika diperlukan
      if (name === "jadwal_shalat") {
        const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (headers.includes("jeda_iqamah") && !headers.includes("jeda_subuh")) {
          // Reset header ke format baru yang mendukung jeda iqamah individual
          sheet.getRange(1, 1, 1, sheetsConfig[name].length).setValues([sheetsConfig[name]]);
        }
      }
    }
  }
}

/**
 * Mengambil database lengkap untuk disinkronkan ke Web App.
 * Otomatis memastikan jadwal shalat hari ini tersedia sebelum dikirim ke frontend.
 */
function getAllData() {
  try {
    // Pastikan jadwal shalat hari ini sudah di-generate/tersedia di spreadsheet
    const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    getOrFetchJadwalShalat(todayStr);

    return {
      masjid_profile: readProfileData(),
      struktur_organisasi: readTableData("struktur_organisasi"),
      quran_hadits: readTableData("quran_hadits"),
      running_text: readTableData("running_text"),
      jadwal_shalat: readTableData("jadwal_shalat"),
      kegiatan: readTableData("kegiatan"),
      pengumuman: readTableData("pengumuman"),
      galeri: readTableData("galeri"),
      kas_masjid: readTableData("kas_masjid"),
      jadwal_khotib: readTableData("jadwal_khotib")
    };
  } catch(e) {
    Logger.log("Gagal memuat semua data: " + e.toString());
    return null;
  }
}

/**
 * Membaca profile masjid secara baris tunggal
 */
function readProfileData() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("masjid_profile");
  if (!sheet) return {};
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return {};
  const headers = data[0];
  const values = data[1];
  let obj = {};
  headers.forEach((header, i) => {
    obj[header] = values[i];
  });
  return obj;
}

/**
 * Membaca sheet dinamis dan mengembalikan array objek
 */
function readTableData(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  const rows = data.slice(1);
  
  return rows.map(row => {
    let obj = {};
    headers.forEach((header, i) => {
      let val = row[i];
      if (val instanceof Date) {
        obj[header] = Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
      } else {
        obj[header] = val;
      }
    });
    return obj;
  });
}

/**
 * Menyimpan profil masjid (Overwrites baris kedua)
 */
function saveProfileData(payload) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("masjid_profile");
  if (!sheet) return { success: false };
  const headers = ["nama", "alamat", "visi", "misi"];
  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  const rowValue = headers.map(h => payload[h] || "");
  sheet.appendRow(rowValue);
  return { success: true };
}

/**
 * Create: Tambah baris data baru ke sheet tertentu
 */
function createData(sheetName, payload) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const rowValue = headers.map(h => payload[h] !== undefined ? payload[h] : "");
    sheet.appendRow(rowValue);
    return { success: true };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Update: Edit baris data berdasarkan kecocokan ID unik kolom pertama
 */
function updateData(sheetName, payload) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    const rowNum = findRowById(sheet, payload.id);
    if (rowNum === -1) {
      return { success: false, message: "ID data tidak ditemukan" };
    }
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    headers.forEach((header, i) => {
      if (payload[header] !== undefined) {
        sheet.getRange(rowNum, i + 1).setValue(payload[header]);
      }
    });
    return { success: true };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Delete: Hapus baris data berdasarkan kecocokan ID unik kolom pertama
 */
function deleteData(sheetName, id) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    const rowNum = findRowById(sheet, id);
    if (rowNum !== -1) {
      sheet.deleteRow(rowNum);
      return { success: true };
    }
    return { success: false, message: "ID tidak ditemukan" };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * Helper: Mencari nomor baris (row index) berdasarkan ID di kolom pertama (Kolom A)
 */
function findRowById(sheet, id) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === id.toString()) {
      return i + 1; // Baris 1-based index
    }
  }
  return -1;
}

/**
 * Mengambil jadwal shalat untuk tanggal tertentu (format yyyy-MM-dd).
 * Jika belum tercatat di spreadsheet, sistem otomatis memanggil API Aladhan (Ujungberung)
 * dan mengalkulasi Imsak (Subuh - 10 Menit) lalu menyimpannya dengan opsi jeda iqamah individual.
 */
function getOrFetchJadwalShalat(tanggalStr) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("jadwal_shalat");
  if (!sheet) return null;
  
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  
  // Cari apakah tanggal sudah tersimpan di database spreadsheet
  let rowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    let rowDate = data[i][1]; // Kolom tanggal
    if (rowDate instanceof Date) {
      rowDate = Utilities.formatDate(rowDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
    }
    if (rowDate === tanggalStr) {
      rowIndex = i;
      break;
    }
  }
  
  // Jika ada, kembalikan data langsung dari spreadsheet (mengakomodasi hasil edit manual DKM)
  if (rowIndex !== -1) {
    let obj = {};
    headers.forEach((header, i) => {
      let val = data[rowIndex][i];
      if (val instanceof Date) {
        obj[header] = Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
      } else {
        obj[header] = val;
      }
    });
    return obj;
  }
  
  // Jika belum ada, ambil data online dari API Aladhan (Metode Kemenag RI, Koordinat Ujungberung Bandung)
  try {
    const parts = tanggalStr.split("-");
    const formattedDateForAPI = parts[2] + "-" + parts[1] + "-" + parts[0]; // Konversi ke format dd-mm-yyyy
    
    // Koordinat Geografis Spesifik Ujungberung, Kota Bandung: Latitude -6.9152, Longitude 107.7214
    const url = `https://api.aladhan.com/v1/timings/${formattedDateForAPI}?latitude=-6.9152&longitude=107.7214&method=11`;
    const response = UrlFetchApp.fetch(url);
    const json = JSON.parse(response.getContentText());
    
    if (json.code === 200) {
      const timings = json.data.timings;
      
      // Bersihkan teks ekstra (misalnya zona waktu "(WIB)")
      const cleanTime = (t) => t.split(" ")[0];
      
      const subuh = cleanTime(timings.Fajr);
      const dzuhur = cleanTime(timings.Dhuhr);
      const ashar = cleanTime(timings.Asr);
      const maghrib = cleanTime(timings.Maghrib);
      const isya = cleanTime(timings.Isha);
      
      // Kalkulasi Otomatis Imsak: Tepat 10 Menit Sebelum Subuh
      const imsak = hitungImsakOtomatis(subuh);
      
      const newPayload = {
        id: "JS-" + Date.now(),
        tanggal: tanggalStr,
        imsak: imsak,
        subuh: subuh,
        dzuhur: dzuhur,
        ashar: ashar,
        maghrib: maghrib,
        isya: isya,
        jeda_subuh: "10",
        jeda_dzuhur: "10",
        jeda_ashar: "10",
        jeda_maghrib: "10",
        jeda_isya: "10"
      };
      
      // Simpan ke database spreadsheet sebagai data default
      createData("jadwal_shalat", newPayload);
      return newPayload;
    }
  } catch(e) {
    Logger.log("Gagal sinkronisasi API Aladhan Ujungberung: " + e.toString());
  }
  
  // Fallback cadangan jika API atau koneksi internet bermasalah
  const fallbackPayload = {
    id: "JS-FB-" + Date.now(),
    tanggal: tanggalStr,
    imsak: "04:25",
    subuh: "04:35",
    dzuhur: "11:55",
    ashar: "15:15",
    maghrib: "17:48",
    isya: "19:00",
    jeda_subuh: "10",
    jeda_dzuhur: "10",
    jeda_ashar: "10",
    jeda_maghrib: "10",
    jeda_isya: "10"
  };
  createData("jadwal_shalat", fallbackPayload);
  return fallbackPayload;
}

/**
 * Helper untuk mengalkulasi Imsak (10 menit sebelum waktu Subuh)
 */
function hitungImsakOtomatis(subuhStr) {
  try {
    const parts = subuhStr.split(":");
    let jam = parseInt(parts[0], 10);
    let menit = parseInt(parts[1], 10);
    
    menit -= 10;
    if (menit < 0) {
      menit += 60;
      jam -= 1;
      if (jam < 0) jam = 23;
    }
    
    const formatDuaDigit = (num) => (num < 10 ? "0" + num : num);
    return formatDuaDigit(jam) + ":" + formatDuaDigit(menit);
  } catch(e) {
    return "04:25"; // Waktu imsak default wilayah Bandung
  }
}
