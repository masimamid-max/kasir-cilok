const TOKEN_TTL_MS = 7 * 24 * 60 * 60 * 1000;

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
    if (!ACTION_ROLES[action]) return jsonErr("Action tidak dikenal: " + action, "BAD_REQUEST");
    if (action === "login") return jsonOut({ status: "ok", data: handleLogin_(data) });
    const user = verifyToken_(token);
    if (!user) return jsonErr("Sesi berakhir, silakan login kembali.", "SESSION_EXPIRED");
    if (ACTION_ROLES[action].indexOf(user.role) === -1) return jsonErr("Akses ditolak untuk peran Anda.", "FORBIDDEN");
    let result;
    if (action === "logout") { revokeToken_(token); result = { ok: true }; }
    else if (action === "changePassword") { result = handleChangePassword_(user.id, data); }
    else if (action === "getInitialData") { result = handleGetInitialData_(user); }
    else if (action === "deleteTrx") { result = handleDeleteTrx_(data.trxId); }
    else if (action === "updatePengaturan") { result = handleUpdatePengaturan_(data); }
    else if (action.indexOf("create") === 0) { result = handleCreate_(action.replace("create", ""), data, user); }
    else if (action.indexOf("update") === 0) { result = handleUpdate_(action.replace("update", ""), data); }
    else if (action.indexOf("delete") === 0) { result = handleDelete_(action.replace("delete", ""), data.id); }
    else return jsonErr("Action belum diimplementasikan: " + action, "BAD_REQUEST");
    return jsonOut({ status: "ok", data: result });
  } catch (err) {
    return jsonErr(err.message || "Terjadi kesalahan server.", "SERVER_ERROR");
  }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function jsonErr(message, code) {
  return jsonOut({ status: "error", code: code || "ERROR", message: message });
}
function setupDatabase() { ensureSchema_(true); }
function ensureSchema_(forceSeed) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SCHEMA).forEach(function (name) {
    let sheet = ss.getSheetByName(name) || ss.insertSheet(name);
    const headers = SCHEMA[name];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
      sheet.setFrozenRows(1);
    }
  });
  const usersSheet = ss.getSheetByName("Users");
  if (usersSheet.getLastRow() <= 1 || forceSeed) {
    if (usersSheet.getLastRow() <= 1) {
      const now = new Date().toISOString();
      usersSheet.appendRow(["u1", "admin", "123", "Owner Cilok", "admin", "Pusat", true, now]);
      usersSheet.appendRow(["u2", "kasir1", "123", "Sari (Kasir)", "kasir", "Pusat", true, now]);
    }
  }
  const produkSheet = ss.getSheetByName("Produk");
  if (produkSheet.getLastRow() <= 1) {
    const now = new Date().toISOString();
    produkSheet.appendRow(["p1", "Cilok Kuah Pedas", "Cilok Kuah", 10000, 5000, true, now]);
    produkSheet.appendRow(["p2", "Ca Cilok Original", "Ca Cilok", 8000, 4000, true, now]);
    produkSheet.appendRow(["p3", "Cilok Bakar Kacang", "Cilok Bakar", 12000, 6000, true, now]);
    produkSheet.appendRow(["p4", "Cilok Isi Telur Puyuh", "Cilok Kuah", 13000, 6500, true, now]);
    produkSheet.appendRow(["p5", "Es Teh Manis", "Minuman", 4000, 1500, true, now]);
  }
  const cfgSheet = ss.getSheetByName("Pengaturan");
  if (cfgSheet.getLastRow() <= 1) {
    cfgSheet.appendRow(["cfg1", "Kasir Cilok", "Jl. Merdeka No. 10", "081234567890", "Terima kasih sudah jajan cilok!", 10000, new Date().toISOString()]);
  }
}
function handleLogin_(data) {
  const username = String(data.username || "").trim();
  const password = String(data.password || "");
  const found = readSheet_("Users").find(function (u) { return u.username === username && String(u.password) === password && toBool_(u.aktif); });
  if (!found) throw new Error("Username atau password salah, atau akun nonaktif.");
  const token = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty("TOKEN_" + token, JSON.stringify({ userId: found.id, exp: Date.now() + TOKEN_TTL_MS }));
  return { token: token, user: { id: found.id, username: found.username, nama: found.nama, role: found.role, cabang: found.cabang || "Pusat" } };
}
function verifyToken_(token) {
  if (!token) return null;
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty("TOKEN_" + token);
  if (!raw) return null;
  try {
    const parsed = JSON.parse(raw);
    if (!parsed.exp || Date.now() > parsed.exp) { props.deleteProperty("TOKEN_" + token); return null; }
    const user = readSheet_("Users").find(function (u) { return u.id === parsed.userId && toBool_(u.aktif); });
    return user ? { id: user.id, username: user.username, nama: user.nama, role: user.role, cabang: user.cabang || "Pusat" } : null;
  } catch (e) { return null; }
}
function revokeToken_(token) { if (token) PropertiesService.getScriptProperties().deleteProperty("TOKEN_" + token); }
function handleChangePassword_(userId, data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Users");
  const headers = SCHEMA.Users, rows = sheet.getDataRange().getValues();
  const idIdx = headers.indexOf("id"), passIdx = headers.indexOf("password");
  for (let r = 1; r < rows.length; r++) {
    if (String(rows[r][idIdx]) === String(userId)) {
      if (String(rows[r][passIdx]) !== String(data.passwordLama || "")) throw new Error("Password lama tidak sesuai.");
      sheet.getRange(r + 1, passIdx + 1).setValue(String(data.passwordBaru || ""));
      return { ok: true };
    }
  }
  throw new Error("User tidak ditemukan.");
}
function handleGetInitialData_(user) {
  const isAdmin = user.role === "admin";
  const allUsers = isAdmin ? readSheet_("Users").map(function (u) { return Object.assign({}, u, { password: "" }); }) : [];
  const penjualan = readSheet_("Penjualan"), pengeluaran = readSheet_("Pengeluaran"), shift = readSheet_("CatatanShift"), cfgList = readSheet_("Pengaturan");
  return {
    Users: allUsers,
    Produk: readSheet_("Produk"),
    Pelanggan: readSheet_("Pelanggan"),
    Penjualan: isAdmin ? penjualan : penjualan.filter(function (p) { return p.userId === user.id; }),
    Pengeluaran: isAdmin ? pengeluaran : pengeluaran.filter(function (p) { return p.userId === user.id; }),
    CatatanShift: isAdmin ? shift : shift.filter(function (s) { return s.userId === user.id; }),
    LogFollowUp: readSheet_("LogFollowUp"),
    Pengaturan: cfgList[0] || { id: "cfg1", namaToko: "Kasir Cilok", alamat: "", noWa: "", footerStruk: "Terima kasih sudah jajan cilok!", poinPerNominal: 10000 }
  };
}
function handleCreate_(sheetName, data, user) {
  const headers = SCHEMA[sheetName]; if (!headers) throw new Error("Sheet tidak ditemukan: " + sheetName);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const id = sheetName.toLowerCase().slice(0, 2) + Date.now() + Math.floor(Math.random() * 100);
  const item = Object.assign({}, data, { id: id, createdAt: new Date().toISOString() });
  if (["Penjualan", "Pengeluaran", "CatatanShift", "LogFollowUp"].indexOf(sheetName) !== -1) {
    item.userId = user.id;
    if (headers.indexOf("cabang") !== -1 && !item.cabang) item.cabang = user.cabang || "Pusat";
  }
  if (sheetName === "Pelanggan" && item.poin === undefined) item.poin = 0;
  sheet.appendRow(headers.map(function (h) { return item[h] !== undefined ? item[h] : ""; }));
  if (sheetName === "Users") item.password = "";
  return item;
}
function handleUpdate_(sheetName, data) {
  const headers = SCHEMA[sheetName]; if (!headers) throw new Error("Sheet tidak ditemukan: " + sheetName);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName), rows = sheet.getDataRange().getValues(), idIdx = headers.indexOf("id");
  for (let r = 1; r < rows.length; r++) {
    if (String(rows[r][idIdx]) === String(data.id)) {
      const updated = {};
      headers.forEach(function (h, c) {
        if (h === "id" || h === "createdAt") updated[h] = rows[r][c];
        else if (sheetName === "Users" && h === "password" && !data.password) updated[h] = rows[r][c];
        else updated[h] = data[h] !== undefined ? data[h] : rows[r][c];
      });
      sheet.getRange(r + 1, 1, 1, headers.length).setValues([headers.map(function (h) { return updated[h]; })]);
      if (sheetName === "Users") updated.password = "";
      return updated;
    }
  }
  throw new Error("Data tidak ditemukan.");
}
function handleDelete_(sheetName, id) {
  const headers = SCHEMA[sheetName]; if (!headers) throw new Error("Sheet tidak ditemukan: " + sheetName);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName), rows = sheet.getDataRange().getValues(), idIdx = headers.indexOf("id");
  for (let r = rows.length - 1; r >= 1; r--) {
    if (String(rows[r][idIdx]) === String(id)) { sheet.deleteRow(r + 1); return { id: id }; }
  }
  throw new Error("Data tidak ditemukan.");
}
function handleDeleteTrx_(trxId) {
  if (!trxId) throw new Error("trxId wajib diisi.");
  const headers = SCHEMA.Penjualan, sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Penjualan"), rows = sheet.getDataRange().getValues(), trxIdx = headers.indexOf("trxId");
  let deleted = 0;
  for (let r = rows.length - 1; r >= 1; r--) {
    if (String(rows[r][trxIdx]) === String(trxId)) { sheet.deleteRow(r + 1); deleted++; }
  }
  return { trxId: trxId, deleted: deleted };
}
function handleUpdatePengaturan_(data) {
  const headers = SCHEMA.Pengaturan, sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Pengaturan"), rows = sheet.getDataRange().getValues();
  const next = { id: "cfg1", namaToko: data.namaToko || "Kasir Cilok", alamat: data.alamat || "", noWa: data.noWa || "", footerStruk: data.footerStruk || "Terima kasih sudah jajan cilok!", poinPerNominal: Number(data.poinPerNominal || 10000), updatedAt: new Date().toISOString() };
  const rowValues = headers.map(function (h) { return next[h]; });
  if (rows.length > 1) sheet.getRange(2, 1, 1, headers.length).setValues([rowValues]);
  else sheet.appendRow(rowValues);
  return next;
}
function readSheet_(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const headers = SCHEMA[name], values = sheet.getDataRange().getValues(), list = [];
  for (let r = 1; r < values.length; r++) {
    const obj = {};
    headers.forEach(function (h, c) {
      let val = values[r][c];
      if (val instanceof Date) val = (h === "tanggal") ? Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd") : val.toISOString();
      else if (h === "aktif") val = toBool_(val);
      obj[h] = val;
    });
    list.push(obj);
  }
  return list.reverse();
}
function toBool_(v) { return v === true || String(v).toLowerCase() === "true"; }
