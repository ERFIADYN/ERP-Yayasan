/**************************************************************************************
 * ERP YAYASAN "BURI CENDEKIA"
 * Backend - Google Apps Script (Code.gs)
 * ----------------------------------------------------------------------------------
 * Arsitektur : Single Page Application (SPA) berbasis HtmlService
 * Database   : Google Spreadsheet (1 spreadsheet, banyak sheet = banyak tabel)
 * Komunikasi : google.script.run (client) <-> fungsi server (Code.gs)
 *
 * CARA PAKAI SINGKAT:
 *  1. Buat Google Spreadsheet baru, salin ID-nya (ada di URL), tempel ke SPREADSHEET_ID.
 *  2. Jalankan fungsi setupDatabase() satu kali (membuat semua sheet + data contoh).
 *  3. Deploy > New deployment > Web app.
 **************************************************************************************/

/* ============================ KONFIGURASI GLOBAL ============================ */

// Ganti dengan ID Spreadsheet Anda. Biarkan kosong ("") jika script terikat (bound)
// langsung ke spreadsheet (Extensions > Apps Script dari dalam spreadsheet).
var SPREADSHEET_ID = "";

// Definisi seluruh "tabel" (sheet) beserta kolom headernya.
// Kolom pertama selalu "ID" sebagai primary key unik.
var SCHEMA = {
  Users: ["ID", "Username", "Password", "Nama", "Role", "Status", "DibuatPada"],
  Pengurus: ["ID", "Nama", "Jabatan", "Divisi", "Email", "Telepon", "Status", "TanggalGabung"],
  Keuangan: ["ID", "Tanggal", "Jenis", "Kategori", "Nominal", "Sumber", "Keterangan", "Bukti"],
  Donatur: ["ID", "Nama", "Jenis", "Email", "Telepon", "Alamat"],
  Donasi: ["ID", "Tanggal", "DonaturID", "NamaDonatur", "JenisDonasi", "Nominal", "Keterangan"],
  Program: ["ID", "Nama", "PIC", "Anggaran", "Realisasi", "TanggalMulai", "TanggalSelesai", "Status", "Progress"],
  PenerimaManfaat: ["ID", "Nama", "JenisBantuan", "Program", "Tanggal", "Nominal", "Status", "Keterangan"],
  Inventaris: ["ID", "Nama", "Kategori", "Jumlah", "Kondisi", "Lokasi", "TanggalPerolehan"],
  Kategori: ["ID", "Tipe", "Nama"],
  Pengaturan: ["ID", "Key", "Value"]
};

/* ============================ ENTRY POINT WEB APP ============================ */

/**
 * Entry point aplikasi web. Merender index.html sebagai SPA.
 */
function doGet() {
  return HtmlService.createTemplateFromFile("index")
    .evaluate()
    .setTitle("ERP Yayasan Buri Cendekia")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Helper untuk meng-include file HTML lain (mis. CSS/JS terpisah) bila diperlukan.
 * Pakai di index.html: <?!= include('namafile'); ?>
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/* ============================ AKSES SPREADSHEET ============================ */

/**
 * Mengambil objek Spreadsheet aktif (by ID atau bound).
 */
function _getSS() {
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== "") {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error("SPREADSHEET_ID belum diisi dan script tidak terikat ke spreadsheet.");
  }
  return active;
}

/**
 * Mengambil sheet berdasarkan nama. Membuat otomatis bila belum ada.
 */
function _getSheet(name) {
  var ss = _getSS();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (SCHEMA[name]) {
      sheet.getRange(1, 1, 1, SCHEMA[name].length).setValues([SCHEMA[name]]);
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

/* ============================ SETUP DATABASE ============================ */

/**
 * Membuat seluruh sheet + header sesuai SCHEMA bila belum ada,
 * lalu mengisi data contoh (dummy) agar aplikasi langsung bisa didemokan.
 * Jalankan SATU KALI dari editor Apps Script.
 */
function setupDatabase() {
  var ss = _getSS();

  // 1. Buat sheet + header untuk setiap tabel di SCHEMA.
  Object.keys(SCHEMA).forEach(function (name) {
    var sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    var headers = SCHEMA[name];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
  });

  // 2. Hapus sheet default "Sheet1" bila kosong dan bukan bagian skema.
  var def = ss.getSheetByName("Sheet1");
  if (def && ss.getSheets().length > 1) {
    try { ss.deleteSheet(def); } catch (e) {}
  }

  // 3. Isi data contoh hanya bila tabel masih kosong (agar tidak dobel).
  _seedIfEmpty("Users", [
    ["Administrator", "admin", _hashPassword("admin123"), "Administrator", "Admin", "Aktif", _now()],
    ["Bendahara", "bendahara", _hashPassword("bend123"), "Bendahara Yayasan", "Bendahara", "Aktif", _now()],
    ["Staff", "staff", _hashPassword("staff123"), "Staff Operasional", "Staff", "Aktif", _now()]
  ]);

  _seedIfEmpty("Pengurus", [
    ["H. Ahmad Burhanuddin", "Ketua Yayasan", "Pembina", "ahmad@buricendekia.org", "08123456789", "Aktif", "2020-01-15"],
    ["Siti Aminah", "Sekretaris", "Sekretariat", "siti@buricendekia.org", "08198765432", "Aktif", "2020-02-01"],
    ["Bambang Wijaya", "Bendahara", "Keuangan", "bambang@buricendekia.org", "08134567890", "Aktif", "2020-02-01"],
    ["Dewi Lestari", "Koordinator Program", "Program", "dewi@buricendekia.org", "08176543210", "Aktif", "2021-03-10"]
  ]);

  _seedIfEmpty("Keuangan", [
    ["2026-01-05", "Pemasukan", "Donasi", 25000000, "Donatur Tetap", "Donasi bulanan Januari", ""],
    ["2026-01-12", "Pengeluaran", "Operasional", 5000000, "Kas Yayasan", "Biaya operasional kantor", ""],
    ["2026-02-03", "Pemasukan", "Donasi", 30000000, "Donatur Korporat", "Donasi PT Sejahtera", ""],
    ["2026-02-20", "Pengeluaran", "Program", 18000000, "Kas Yayasan", "Program beasiswa angkatan 1", ""],
    ["2026-03-08", "Pemasukan", "Hibah", 50000000, "Pemerintah", "Hibah pendidikan", ""],
    ["2026-03-25", "Pengeluaran", "Bantuan", 22000000, "Kas Yayasan", "Bantuan sembako", ""]
  ]);

  _seedIfEmpty("Donatur", [
    ["PT Sejahtera Abadi", "Lembaga", "csr@sejahtera.co.id", "0215551234", "Jakarta Selatan"],
    ["Hj. Maimunah", "Individu", "maimunah@email.com", "08111222333", "Bandung"],
    ["Yayasan Peduli Negeri", "Lembaga", "info@pedulinegeri.org", "0224445678", "Surabaya"]
  ]);

  _seedIfEmpty("Donasi", [
    ["2026-01-05", "", "PT Sejahtera Abadi", "Transfer", 25000000, "Donasi rutin"],
    ["2026-02-03", "", "Hj. Maimunah", "Tunai", 5000000, "Infaq pribadi"],
    ["2026-03-15", "", "Yayasan Peduli Negeri", "Barang", 0, "Bantuan 500 paket sembako"]
  ]);

  _seedIfEmpty("Program", [
    ["Beasiswa Cendekia 2026", "Dewi Lestari", 120000000, 38000000, "2026-01-01", "2026-12-31", "Berjalan", 32],
    ["Bantuan Sembako Dhuafa", "Siti Aminah", 60000000, 22000000, "2026-02-01", "2026-06-30", "Berjalan", 45],
    ["Unit Bisnis Koperasi", "Bambang Wijaya", 80000000, 15000000, "2026-03-01", "2026-12-31", "Berjalan", 18],
    ["Renovasi Panti Asuhan", "Ahmad Burhanuddin", 200000000, 200000000, "2025-06-01", "2025-12-20", "Selesai", 100]
  ]);

  _seedIfEmpty("PenerimaManfaat", [
    ["Andi Saputra", "Beasiswa", "Beasiswa Cendekia 2026", "2026-01-20", 6000000, "Aktif", "Mahasiswa semester 3"],
    ["Keluarga Pak Joko", "Sembako", "Bantuan Sembako Dhuafa", "2026-02-15", 500000, "Aktif", "5 anggota keluarga"],
    ["Rina Marlina", "Beasiswa", "Beasiswa Cendekia 2026", "2026-01-22", 6000000, "Aktif", "Siswa SMA berprestasi"]
  ]);

  _seedIfEmpty("Inventaris", [
    ["Laptop Kantor", "Elektronik", 5, "Baik", "Kantor Pusat", "2024-08-10"],
    ["Meja Kerja", "Furnitur", 12, "Baik", "Kantor Pusat", "2023-05-01"],
    ["Mobil Operasional", "Kendaraan", 1, "Baik", "Garasi", "2022-11-15"],
    ["Proyektor", "Elektronik", 2, "Perlu Perbaikan", "Ruang Rapat", "2023-02-20"]
  ]);

  _seedIfEmpty("Kategori", [
    ["Keuangan-Pemasukan", "Donasi"],
    ["Keuangan-Pemasukan", "Hibah"],
    ["Keuangan-Pemasukan", "Unit Bisnis"],
    ["Keuangan-Pengeluaran", "Operasional"],
    ["Keuangan-Pengeluaran", "Program"],
    ["Keuangan-Pengeluaran", "Bantuan"],
    ["Inventaris", "Elektronik"],
    ["Inventaris", "Furnitur"],
    ["Inventaris", "Kendaraan"]
  ]);

  _seedIfEmpty("Pengaturan", [
    ["nama_yayasan", "Yayasan Buri Cendekia"],
    ["alamat", "Jl. Pendidikan No. 1, Jakarta"],
    ["email", "info@buricendekia.org"],
    ["telepon", "021-5550000"],
    ["tahun_berdiri", "2020"]
  ]);

  return "Database berhasil disiapkan. Login: admin / admin123";
}

/**
 * Mengisi sheet dengan baris data contoh hanya jika sheet masih kosong (selain header).
 * Otomatis menambahkan ID unik + timestamp di kolom pertama.
 */
function _seedIfEmpty(sheetName, rows) {
  var sheet = _getSheet(sheetName);
  if (sheet.getLastRow() > 1) return; // sudah ada data, lewati
  var headers = SCHEMA[sheetName];
  var output = rows.map(function (r) {
    return [_uuid()].concat(r); // ID di kolom pertama
  });
  if (output.length > 0) {
    sheet.getRange(2, 1, output.length, headers.length).setValues(output);
  }
}

/* ============================ HELPER CRUD GENERIK ============================ */

/**
 * Mengambil seluruh baris dari sebuah sheet sebagai array of objects.
 * @param {string} sheetName - Nama tabel/sheet.
 * @return {Array<Object>}
 */
function getAll(sheetName) {
  try {
    var sheet = _getSheet(sheetName);
    var values = sheet.getDataRange().getValues();
    if (values.length < 2) return [];
    var headers = values[0];
    var rows = [];
    for (var i = 1; i < values.length; i++) {
      var obj = {};
      for (var j = 0; j < headers.length; j++) {
        obj[headers[j]] = _normalize(values[i][j]);
      }
      rows.push(obj);
    }
    return rows;
  } catch (e) {
    throw new Error("Gagal membaca data " + sheetName + ": " + e.message);
  }
}

/**
 * Mengambil satu baris berdasarkan ID.
 */
function getById(sheetName, id) {
  var all = getAll(sheetName);
  for (var i = 0; i < all.length; i++) {
    if (String(all[i].ID) === String(id)) return all[i];
  }
  return null;
}

/**
 * Menyisipkan baris baru. Menghasilkan ID unik otomatis.
 * @param {string} sheetName
 * @param {Object} data - Pasangan kolom:nilai (tanpa ID, akan dibuat otomatis).
 * @return {Object} baris yang baru dibuat.
 */
function insert(sheetName, data) {
  try {
    var sheet = _getSheet(sheetName);
    var headers = SCHEMA[sheetName] || sheet.getDataRange().getValues()[0];
    var id = _uuid();
    var row = headers.map(function (h) {
      if (h === "ID") return id;
      return (data[h] !== undefined && data[h] !== null) ? data[h] : "";
    });
    sheet.appendRow(row);
    return getById(sheetName, id);
  } catch (e) {
    throw new Error("Gagal menyimpan data " + sheetName + ": " + e.message);
  }
}

/**
 * Memperbarui baris berdasarkan ID.
 */
function update(sheetName, id, data) {
  try {
    var sheet = _getSheet(sheetName);
    var values = sheet.getDataRange().getValues();
    var headers = values[0];
    var idCol = headers.indexOf("ID");
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][idCol]) === String(id)) {
        var newRow = headers.map(function (h, idx) {
          if (h === "ID") return id;
          return (data[h] !== undefined) ? data[h] : values[i][idx];
        });
        sheet.getRange(i + 1, 1, 1, headers.length).setValues([newRow]);
        return getById(sheetName, id);
      }
    }
    throw new Error("Data dengan ID " + id + " tidak ditemukan.");
  } catch (e) {
    throw new Error("Gagal memperbarui data " + sheetName + ": " + e.message);
  }
}

/**
 * Menghapus baris berdasarkan ID.
 */
function remove(sheetName, id) {
  try {
    var sheet = _getSheet(sheetName);
    var values = sheet.getDataRange().getValues();
    var headers = values[0];
    var idCol = headers.indexOf("ID");
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][idCol]) === String(id)) {
        sheet.deleteRow(i + 1);
        return true;
      }
    }
    throw new Error("Data dengan ID " + id + " tidak ditemukan.");
  } catch (e) {
    throw new Error("Gagal menghapus data " + sheetName + ": " + e.message);
  }
}

/* ============================ AUTENTIKASI ============================ */

/**
 * Memvalidasi login. Mengembalikan data user (tanpa password) bila berhasil.
 */
function login(username, password) {
  try {
    if (!username || !password) throw new Error("Username dan password wajib diisi.");
    var users = getAll("Users");
    var hashed = _hashPassword(password);
    for (var i = 0; i < users.length; i++) {
      var u = users[i];
      if (String(u.Username).toLowerCase() === String(username).toLowerCase()) {
        if (String(u.Status) !== "Aktif") throw new Error("Akun tidak aktif.");
        if (String(u.Password) === hashed) {
          return { ID: u.ID, Username: u.Username, Nama: u.Nama, Role: u.Role };
        }
        throw new Error("Password salah.");
      }
    }
    throw new Error("Username tidak ditemukan.");
  } catch (e) {
    throw new Error(e.message);
  }
}

/**
 * Memvalidasi ulang sesi di sisi server (dipanggil saat halaman dimuat ulang).
 */
function validateSession(userId) {
  if (!userId) return null;
  var u = getById("Users", userId);
  if (u && String(u.Status) === "Aktif") {
    return { ID: u.ID, Username: u.Username, Nama: u.Nama, Role: u.Role };
  }
  return null;
}

/* ============================ DASHBOARD & LAPORAN ============================ */

/**
 * Mengumpulkan ringkasan KPI + data grafik untuk Dashboard.
 */
function getDashboardData() {
  try {
    var keuangan = getAll("Keuangan");
    var program = getAll("Program");
    var penerima = getAll("PenerimaManfaat");
    var pengurus = getAll("Pengurus");
    var donasi = getAll("Donasi");

    var totalMasuk = 0, totalKeluar = 0;
    keuangan.forEach(function (k) {
      var n = Number(k.Nominal) || 0;
      if (k.Jenis === "Pemasukan") totalMasuk += n; else totalKeluar += n;
    });

    // Donasi bulan ini
    var now = new Date();
    var bulan = now.getMonth(), tahun = now.getFullYear();
    var donasiBulanIni = 0;
    donasi.forEach(function (d) {
      var t = new Date(d.Tanggal);
      if (t.getMonth() === bulan && t.getFullYear() === tahun) {
        donasiBulanIni += Number(d.Nominal) || 0;
      }
    });

    var programAktif = program.filter(function (p) { return p.Status === "Berjalan"; }).length;

    // Tren 6 bulan terakhir (pemasukan vs pengeluaran)
    var labels = [], masukSeries = [], keluarSeries = [];
    var namaBulan = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"];
    for (var b = 5; b >= 0; b--) {
      var d2 = new Date(tahun, bulan - b, 1);
      labels.push(namaBulan[d2.getMonth()] + " " + String(d2.getFullYear()).slice(2));
      var m = 0, k2 = 0;
      keuangan.forEach(function (t) {
        var td = new Date(t.Tanggal);
        if (td.getMonth() === d2.getMonth() && td.getFullYear() === d2.getFullYear()) {
          if (t.Jenis === "Pemasukan") m += Number(t.Nominal) || 0;
          else k2 += Number(t.Nominal) || 0;
        }
      });
      masukSeries.push(m);
      keluarSeries.push(k2);
    }

    return {
      saldo: totalMasuk - totalKeluar,
      totalMasuk: totalMasuk,
      totalKeluar: totalKeluar,
      donasiBulanIni: donasiBulanIni,
      programAktif: programAktif,
      totalPenerima: penerima.length,
      totalPengurus: pengurus.length,
      chart: { labels: labels, masuk: masukSeries, keluar: keluarSeries }
    };
  } catch (e) {
    throw new Error("Gagal memuat dashboard: " + e.message);
  }
}

/**
 * Laporan keuangan terfilter berdasarkan rentang tanggal (YYYY-MM-DD).
 */
function getLaporanKeuangan(dari, sampai) {
  var data = getAll("Keuangan");
  var d1 = dari ? new Date(dari) : null;
  var d2 = sampai ? new Date(sampai) : null;
  var filtered = data.filter(function (k) {
    var t = new Date(k.Tanggal);
    if (d1 && t < d1) return false;
    if (d2 && t > d2) return false;
    return true;
  });
  var masuk = 0, keluar = 0;
  filtered.forEach(function (k) {
    var n = Number(k.Nominal) || 0;
    if (k.Jenis === "Pemasukan") masuk += n; else keluar += n;
  });
  return { rows: filtered, totalMasuk: masuk, totalKeluar: keluar, saldo: masuk - keluar };
}

/* ============================ PENGATURAN ============================ */

/**
 * Mengambil profil yayasan sebagai objek key->value.
 */
function getProfil() {
  var rows = getAll("Pengaturan");
  var obj = {};
  rows.forEach(function (r) { obj[r.Key] = r.Value; });
  return obj;
}

/**
 * Menyimpan profil yayasan (upsert per key).
 */
function saveProfil(profil) {
  Object.keys(profil).forEach(function (key) {
    var rows = getAll("Pengaturan");
    var found = null;
    rows.forEach(function (r) { if (r.Key === key) found = r; });
    if (found) update("Pengaturan", found.ID, { Key: key, Value: profil[key] });
    else insert("Pengaturan", { Key: key, Value: profil[key] });
  });
  return getProfil();
}

/* ============================ UTILITAS ============================ */

/** Membuat ID unik. */
function _uuid() {
  return Utilities.getUuid().slice(0, 8);
}

/** Timestamp ISO sekarang. */
function _now() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "GMT+7", "yyyy-MM-dd HH:mm:ss");
}

/**
 * Hash password sederhana (SHA-256). Untuk produksi gunakan mekanisme lebih kuat.
 */
function _hashPassword(pw) {
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(pw));
  return raw.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? "0" + v : v;
  }).join("");
}

/**
 * Normalisasi nilai sel: ubah Date menjadi string YYYY-MM-DD agar aman dikirim ke client.
 */
function _normalize(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone() || "GMT+7", "yyyy-MM-dd");
  }
  return v;
}
