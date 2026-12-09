/**
 * Kasir Cilok v2.0 — Backend Google Apps Script
 * Spreadsheet Database & REST API untuk POS, Pengeluaran, Audit Shift, dan CRM WhatsApp.
 *
 * Cara Pasang:
 * 1. Buka Google Sheets baru -> Extensions -> Apps Script.
 * 2. Hapus kode bawaan, tempel seluruh isi file Code.gs ini, lalu Save.
 * 3. Jalankan fungsi `setupDatabase` sekali dari editor Apps Script (Run -> setupDatabase) untuk membuat semua sheet & akun admin awal.
 * 4. Klik Deploy -> New deployment -> Web app -> Execute as: "Me", Who has access: "Anyone".
 * 5. Salin Web App URL lalu tempel ke konstanta `APP_URL` di index.html dan ubah `PREVIEW_MODE = false`.
 */

const TOKEN_TTL_MS = 7 * 24 * 60 * 60 * 1000; // 7 hari

const SCHEMA = {
  Users: ["id", "username", "password", "nama", "role", "cabang", "aktif", "createdAt"],
  Produk: ["id", "namaProduk", "kategori", "harga", "hpp", "aktif", "createdAt"],
  Pelanggan: ["id", "nama", "noHp", "catatanPreferensi", "alamat", "poin", "createdAt"],
  Penjualan: ["id", "trxId", "tanggal", "namaProduk", "kategori", "jumlah", "hargaSatuan", "hpp", "diskon", "metodeBayar", "pelangganId", "cabang", "userId", "createdAt"],
  Pengeluaran: ["id", "tanggal", "kategori", "keterangan", "jumlah", "metodeBayar", "cabang", "userId", "createdAt"],
  CatatanShift: ["id", "tanggal", "shift", "kasAwal", "kasAkhirAktual", "catatan", "cabang", "userId", "createdAt"],
  LogFollowUp: ["id", "pelangganId", "tanggal", "jenis", "catatan", "userId", "createdAt"],
  Pengaturan: ["id", "namaToko", "alamat", "noWa", "footerStruk", "poinPerNominal", "updatedAt"]
};

const ACTION_ROLES = {
  login: ["publik"],
  logout: ["admin", "kasir"],
  changePassword: ["admin", "kasir"],
  getInitialData: ["admin", "kasir"],
  createUsers: ["admin"],
  updateUsers: ["admin"],
  createProduk: ["admin"],
  updateProduk: ["admin"],
  deleteProduk: ["admin"],
  createPelanggan: ["admin", "kasir"],
  updatePelanggan: ["admin", "kasir"],
  deletePelanggan: ["admin", "kasir"],
  createPenjualan: ["admin", "kasir"],
  updatePenjualan: ["admin", "kasir"],
  deletePenjualan: ["admin", "kasir"],
  deleteTrx: ["admin", "kasir"],
  createPengeluaran: ["admin", "kasir"],
  updatePengeluaran: ["admin", "kasir"],
  deletePengeluaran: ["admin", "kasir"],
  createCatatanShift: ["admin", "kasir"],
  updateCatatanShift: ["admin", "kasir"],
  deleteCatatanShift: ["admin", "kasir"],
  createLogFollowUp: ["admin", "kasir"],
  deleteLogFollowUp: ["admin", "kasir"],
  updatePengaturan: ["admin"]
};

function doGet() {
  return jsonOut({ status: "ok", app: "kasir-cilok", version: "2.0" });
}

function doPost(e) {
  try {
    ensureSchema_();
    const body = JSON.parse(e.postData.contents || "{}");
    const action = body.action || "";
    const token = body.token || "";
    const data = body.data || {};

    if (!ACTION_ROLES[action]) {
      return jsonErr("Action tidak dikenal: " + action, "BAD_REQUEST");
    }

    if (action === "login") {
      return jsonOut({ status: "ok", data: handleLogin_(data) });
    }

    const user = verifyToken_(token);
    if (!user) {
      return jsonErr("Sesi berakhir, silakan login kembali.", "SESSION_EXPIRED");
    }

    const allowedRoles = ACTION_ROLES[action];
    if (allowedRoles.indexOf(user.role) === -1) {
      return jsonErr("Akses ditolak untuk peran Anda.", "FORBIDDEN");
    }

    let result;
    if (action === "logout") {
      revokeToken_(token);
      result = { ok: true };
    } else if (action === "changePassword") {
      result = handleChangePassword_(user.id, data);
    } else if (action === "getInitialData") {
      result = handleGetInitialData_(user);
    } else if (action === "deleteTrx") {
      result = handleDeleteTrx_(data.trxId);
    } else if (action === "updatePengaturan") {
      result = handleUpdatePengaturan_(data);
    } else if (action.indexOf("create") === 0) {
      const sheetName = action.replace("create", "");
      result = handleCreate_(sheetName, data, user);
    } else if (action.indexOf("update") === 0) {
      const sheetName = action.replace("update", "");
      result = handleUpdate_(sheetName, data);
    } else if (action.indexOf("delete") === 0) {
      const sheetName = action.replace("delete", "");
      result = handleDelete_(sheetName, data.id);
    } else {
      return jsonErr("Action belum diimplementasikan: " + action, "BAD_REQUEST");
    }

    return jsonOut({ status: "ok", data: result });
  } catch (err) {
    return jsonErr(err.message || "Terjadi kesalahan server.", "SERVER_ERROR");
  }
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function jsonErr(message, code) {
  return jsonOut({ status: "error", code: code || "ERROR", message: message });
}

// ==================== SETUP DATABASE ====================
function setupDatabase() {
  ensureSchema_(true);
  Logger.log("Setup database Kasir Cilok v2.0 selesai.");
}

function ensureSchema_(forceSeed) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SCHEMA).forEach(function (name) {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }
    const headers = SCHEMA[name];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
      sheet.setFrozenRows(1);
    }
  });

  // Seed Users jika masih kosong (hanya header)
  const usersSheet = ss.getSheetByName("Users");
  if (usersSheet.getLastRow() <= 1 || forceSeed) {
    if (usersSheet.getLastRow() <= 1) {
      const now = new Date().toISOString();
      usersSheet.appendRow(["u1", "admin", "123", "Owner Cilok", "admin", "Pusat", true, now]);
      usersSheet.appendRow(["u2", "kasir1", "123", "Sari (Kasir)", "kasir", "Pusat", true, now]);
    }
  }

  // Seed Produk contoh jika masih kosong
  const produkSheet = ss.getSheetByName("Produk");
  if (produkSheet.getLastRow() <= 1) {
    const now = new Date().toISOString();
    produkSheet.appendRow(["p1", "Cilok Kuah Pedas", "Cilok Kuah", 10000, 5000, true, now]);
    produkSheet.appendRow(["p2", "Ca Cilok Original", "Ca Cilok", 8000, 4000, true, now]);
    produkSheet.appendRow(["p3", "Cilok Bakar Kacang", "Cilok Bakar", 12000, 6000, true, now]);
    produkSheet.appendRow(["p4", "Cilok Isi Telur Puyuh", "Cilok Kuah", 13000, 6500, true, now]);
    produkSheet.appendRow(["p5", "Es Teh Manis", "Minuman", 4000, 1500, true, now]);
  }

  // Seed Pengaturan jika masih kosong
  const cfgSheet = ss.getSheetByName("Pengaturan");
  if (cfgSheet.getLastRow() <= 1) {
    cfgSheet.appendRow([
      "cfg1",
      "Kasir Cilok",
      "Jl. Merdeka No. 10",
      "081234567890",
      "Terima kasih sudah jajan cilok!",
      10000,
      new Date().toISOString()
    ]);
  }
}

// ==================== AUTH & TOKEN ====================
function handleLogin_(data) {
  const username = String(data.username || "").trim();
  const password = String(data.password || "");
  const users = readSheet_("Users");
  const found = users.find(function (u) {
    return u.username === username && String(u.password) === password && toBool_(u.aktif);
  });
  if (!found) {
    throw new Error("Username atau password salah, atau akun nonaktif.");
  }
  const token = Utilities.getUuid();
  const props = PropertiesService.getScriptProperties();
  props.setProperty("TOKEN_" + token, JSON.stringify({
    userId: found.id,
    exp: Date.now() + TOKEN_TTL_MS
  }));
  return {
    token: token,
    user: {
      id: found.id,
      username: found.username,
      nama: found.nama,
      role: found.role,
      cabang: found.cabang || "Pusat"
    }
  };
}

function verifyToken_(token) {
  if (!token) return null;
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty("TOKEN_" + token);
  if (!raw) return null;
  try {
    const parsed = JSON.parse(raw);
    if (!parsed.exp || Date.now() > parsed.exp) {
      props.deleteProperty("TOKEN_" + token);
      return null;
    }
    const users = readSheet_("Users");
    const user = users.find(function (u) { return u.id === parsed.userId && toBool_(u.aktif); });
    if (!user) return null;
    return {
      id: user.id,
      username: user.username,
      nama: user.nama,
      role: user.role,
      cabang: user.cabang || "Pusat"
    };
  } catch (e) {
    return null;
  }
}

function revokeToken_(token) {
  if (!token) return;
  PropertiesService.getScriptProperties().deleteProperty("TOKEN_" + token);
}

function handleChangePassword_(userId, data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Users");
  const headers = SCHEMA.Users;
  const rows = sheet.getDataRange().getValues();
  const idIdx = headers.indexOf("id");
  const passIdx = headers.indexOf("password");

  for (let r = 1; r < rows.length; r++) {
    if (String(rows[r][idIdx]) === String(userId)) {
      if (String(rows[r][passIdx]) !== String(data.passwordLama || "")) {
        throw new Error("Password lama tidak sesuai.");
      }
      sheet.getRange(r + 1, passIdx + 1).setValue(String(data.passwordBaru || ""));
      return { ok: true };
    }
  }
  throw new Error("User tidak ditemukan.");
}

// ==================== CRUD HANDLERS ====================
function handleGetInitialData_(user) {
  const isAdmin = user.role === "admin";
  const allUsers = isAdmin ? readSheet_("Users").map(function (u) {
    return Object.assign({}, u, { password: "" });
  }) : [];
  const penjualan = readSheet_("Penjualan");
  const pengeluaran = readSheet_("Pengeluaran");
  const shift = readSheet_("CatatanShift");
  const cfgList = readSheet_("Pengaturan");

  return {
    Users: allUsers,
    Produk: readSheet_("Produk"),
    Pelanggan: readSheet_("Pelanggan"),
    Penjualan: isAdmin ? penjualan : penjualan.filter(function (p) { return p.userId === user.id; }),
    Pengeluaran: isAdmin ? pengeluaran : pengeluaran.filter(function (p) { return p.userId === user.id; }),
    CatatanShift: isAdmin ? shift : shift.filter(function (s) { return s.userId === user.id; }),
    LogFollowUp: readSheet_("LogFollowUp"),
    Pengaturan: cfgList[0] || {
      id: "cfg1",
      namaToko: "Kasir Cilok",
      alamat: "",
      noWa: "",
      footerStruk: "Terima kasih sudah jajan cilok!",
      poinPerNominal: 10000
    }
  };
}

function handleCreate_(sheetName, data, user) {
  const headers = SCHEMA[sheetName];
  if (!headers) throw new Error("Sheet tidak ditemukan: " + sheetName);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const now = new Date().toISOString();
  const id = sheetName.toLowerCase().slice(0, 2) + Date.now() + Math.floor(Math.random() * 100);

  const item = Object.assign({}, data, { id: id, createdAt: now });
  if (sheetName === "Penjualan" || sheetName === "Pengeluaran" || sheetName === "CatatanShift" || sheetName === "LogFollowUp") {
    item.userId = user.id;
    if (headers.indexOf("cabang") !== -1 && !item.cabang) {
      item.cabang = user.cabang || "Pusat";
    }
  }
  if (sheetName === "Pelanggan" && item.poin === undefined) {
    item.poin = 0;
  }

  const row = headers.map(function (h) { return item[h] !== undefined ? item[h] : ""; });
  sheet.appendRow(row);

  if (sheetName === "Users") item.password = "";
  return item;
}

function handleUpdate_(sheetName, data) {
  const headers = SCHEMA[sheetName];
  if (!headers) throw new Error("Sheet tidak ditemukan: " + sheetName);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const rows = sheet.getDataRange().getValues();
  const idIdx = headers.indexOf("id");

  for (let r = 1; r < rows.length; r++) {
    if (String(rows[r][idIdx]) === String(data.id)) {
      const updated = {};
      headers.forEach(function (h, c) {
        if (h === "id" || h === "createdAt") {
          updated[h] = rows[r][c];
        } else if (sheetName === "Users" && h === "password" && !data.password) {
          updated[h] = rows[r][c];
        } else if (data[h] !== undefined) {
          updated[h] = data[h];
        } else {
          updated[h] = rows[r][c];
        }
      });
      const rowValues = headers.map(function (h) { return updated[h]; });
      sheet.getRange(r + 1, 1, 1, headers.length).setValues([rowValues]);
      if (sheetName === "Users") updated.password = "";
      return updated;
    }
  }
  throw new Error("Data tidak ditemukan.");
}

function handleDelete_(sheetName, id) {
  const headers = SCHEMA[sheetName];
  if (!headers) throw new Error("Sheet tidak ditemukan: " + sheetName);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const rows = sheet.getDataRange().getValues();
  const idIdx = headers.indexOf("id");

  for (let r = rows.length - 1; r >= 1; r--) {
    if (String(rows[r][idIdx]) === String(id)) {
      sheet.deleteRow(r + 1);
      return { id: id };
    }
  }
  throw new Error("Data tidak ditemukan.");
}

function handleDeleteTrx_(trxId) {
  if (!trxId) throw new Error("trxId wajib diisi.");
  const headers = SCHEMA.Penjualan;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Penjualan");
  const rows = sheet.getDataRange().getValues();
  const trxIdx = headers.indexOf("trxId");
  let deleted = 0;

  for (let r = rows.length - 1; r >= 1; r--) {
    if (String(rows[r][trxIdx]) === String(trxId)) {
      sheet.deleteRow(r + 1);
      deleted++;
    }
  }
  return { trxId: trxId, deleted: deleted };
}

function handleUpdatePengaturan_(data) {
  const headers = SCHEMA.Pengaturan;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Pengaturan");
  const rows = sheet.getDataRange().getValues();
  const now = new Date().toISOString();

  const next = {
    id: "cfg1",
    namaToko: data.namaToko || "Kasir Cilok",
    alamat: data.alamat || "",
    noWa: data.noWa || "",
    footerStruk: data.footerStruk || "Terima kasih sudah jajan cilok!",
    poinPerNominal: Number(data.poinPerNominal || 10000),
    updatedAt: now
  };
  const rowValues = headers.map(function (h) { return next[h]; });

  if (rows.length > 1) {
    sheet.getRange(2, 1, 1, headers.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }
  return next;
}

// ==================== HELPERS ====================
function readSheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(name);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const headers = SCHEMA[name];
  const values = sheet.getDataRange().getValues();
  const list = [];

  for (let r = 1; r < values.length; r++) {
    const obj = {};
    headers.forEach(function (h, c) {
      let val = values[r][c];
      if (val instanceof Date) {
        val = (h === "tanggal")
          ? Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd")
          : val.toISOString();
      } else if (h === "aktif") {
        val = toBool_(val);
      } else if (["noHp", "username", "password", "nama", "trxId", "pelangganId", "cabang", "noWa"].indexOf(h) !== -1 && val !== "" && val !== null && val !== undefined) {
        val = String(val);
      }
      obj[h] = val;
    });
    list.push(obj);
  }
  return list.reverse(); // Terbaru di atas
}

function toBool_(v) {
  return v === true || String(v).toLowerCase() === "true";
}
