/**
 * Backend absensi Halaqoh Tahsin Online Al Walidayni 4.
 *
 * WAJIB sebelum dipakai: Project Settings > Script Properties, tambahkan
 *   ADMIN_PASSWORD = <password admin>
 * Jangan menulis password di file ini maupun di index.html.
 */
const VERTICAL_SHEET_NAME = "Absen_Harian";
const LEGACY_SHEET_NAME = "Sheet1";
const HOLIDAY_SHEET_NAME = "Libur";

const FIRST_NAME_COL = 3; // Kolom A = Tanggal, B = Bulan, C dst. = nama peserta
const REMEMBERED_SESSION_HOURS = 24 * 90;
const SHORT_SESSION_HOURS = 12;
const MAX_LOGIN_FAILURES = 20;
const LOGIN_BLOCK_SECONDS = 600;

// ===== Endpoint =====

function doGet(e) {
  const mode = String((e && e.parameter && e.parameter.mode) || "").toLowerCase();
  if (mode === "json") return handleGetJson_();

  return HtmlService.createHtmlOutputFromFile("index")
    .setTitle("Laporan Halaqoh Tahsin Online Al Walidayni 4")
    .addMetaTag("viewport", "width=device-width, initial-scale=1, viewport-fit=cover")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (err) {
    return jsonResponse({ ok: false, error: "Server sedang sibuk. Coba lagi sebentar." });
  }

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, error: "Payload POST kosong." });
    }

    const payload = JSON.parse(e.postData.contents) || {};
    const action = String(payload.action || "save");

    if (action === "login") return jsonResponse(login_(payload));

    // Semua aksi selain login mengubah data, jadi wajib membawa sesi admin yang sah
    if (!isValidToken_(payload.token)) {
      return jsonResponse({
        ok: false,
        code: "AUTH",
        error: "Sesi admin tidak berlaku. Muat ulang halaman lalu login kembali."
      });
    }

    if (action === "save") return jsonResponse(saveAttendance_(payload));
    if (action === "addHolidays") return jsonResponse(addHolidays_(payload));
    if (action === "deleteHoliday") return jsonResponse(deleteHoliday_(payload));
    return jsonResponse({ ok: false, error: "Aksi tidak dikenal." });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

// ===== Login admin =====

function login_(payload) {
  const password = getAdminPassword_();
  const cache = CacheService.getScriptCache();
  const failures = Number(cache.get("login_failures") || 0);
  if (failures >= MAX_LOGIN_FAILURES) {
    return { ok: false, error: "Terlalu banyak percobaan login. Coba lagi 10 menit lagi." };
  }

  if (String(payload.password || "") !== password) {
    cache.put("login_failures", String(failures + 1), LOGIN_BLOCK_SECONDS);
    return { ok: false, error: "Password admin salah. Silakan coba kembali." };
  }

  const hours = payload.remember ? REMEMBERED_SESSION_HOURS : SHORT_SESSION_HOURS;
  const expiresAt = String(Date.now() + hours * 3600 * 1000);
  return { ok: true, token: expiresAt + "." + signToken_(expiresAt) };
}

function getAdminPassword_() {
  const password = PropertiesService.getScriptProperties().getProperty("ADMIN_PASSWORD");
  if (!password) throw new Error("ADMIN_PASSWORD belum diatur di Script Properties.");
  return password;
}

// Password ikut menjadi kunci, sehingga mengganti password otomatis mengakhiri semua sesi lama
function signToken_(expiresAt) {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty("TOKEN_SECRET");
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty("TOKEN_SECRET", secret);
  }
  const signature = Utilities.computeHmacSha256Signature(expiresAt, secret + getAdminPassword_());
  return Utilities.base64EncodeWebSafe(signature);
}

function isValidToken_(token) {
  const match = String(token || "").match(/^(\d{1,16})\.(.+)$/);
  if (!match || Number(match[1]) < Date.now()) return false;
  return match[2] === signToken_(match[1]);
}

// ===== Baca data =====

function handleGetJson_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getOrInitVerticalSheet_();
    const columns = readNameColumns_(sheet);
    const names = columns.map((c) => c.nama);
    const sessions = readSessions_(sheet, columns);

    const participants = names.map((nama, i) => {
      let hadir = 0;
      let absen = 0;
      sessions.forEach((s) => {
        if (s.marks[nama] === "√") hadir++;
        else if (s.marks[nama] === "x") absen++;
      });
      const terisi = hadir + absen;
      const pct = terisi > 0 ? Math.round((hadir / terisi) * 100) : 0;
      return { no: i + 1, nama, hadir, absen, terisi, pct };
    });

    return jsonResponse({
      ok: true,
      layout: "date-rows-name-cols",
      sheetTitle: ss.getName(),
      sheetName: sheet.getName(),
      updatedAt: new Date().toISOString(),
      names,
      sessions,
      participants,
      holidays: readHolidays_()
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

// Nama yang sama (tanpa membedakan huruf besar/kecil) memakai kolom pertama,
// sama dengan kolom yang ditulis saat menyimpan
function readNameColumns_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < FIRST_NAME_COL) return [];

  const header = sheet.getRange(1, FIRST_NAME_COL, 1, lastCol - FIRST_NAME_COL + 1).getValues()[0];
  const seen = new Set();
  const columns = [];
  header.forEach((value, i) => {
    const nama = String(value || "").trim();
    const key = nama.toLowerCase();
    if (!nama || seen.has(key)) return;
    seen.add(key);
    columns.push({ nama, key, col: FIRST_NAME_COL + i });
  });
  return columns;
}

function readSessions_(sheet, columns) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const rows = sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), 2)).getValues();
  const sessions = [];
  rows.forEach((row) => {
    const tanggal = normalizeDateKey_(row[0]);
    if (!tanggal) return;

    const marks = {};
    let hadir = 0;
    let absen = 0;
    columns.forEach(({ nama, col }) => {
      const val = String(row[col - 1] ?? "").trim();
      const mark = (val === "√" || val === "x") ? val : "-";
      marks[nama] = mark;
      if (mark === "√") hadir++;
      else if (mark === "x") absen++;
    });
    sessions.push({ tanggal, bulan: tanggal.slice(0, 7), marks, hadir, absen });
  });
  return sessions.sort(compareChronologicalDates_);
}

function readHolidays_() {
  const holidays = {};
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOLIDAY_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return holidays;

  sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues().forEach((row) => {
    const tanggal = normalizeDateKey_(row[0]);
    if (isValidDateKey_(tanggal)) holidays[tanggal] = String(row[1] || "").trim() || "Libur Manual";
  });
  return holidays;
}

// ===== Simpan absensi =====

function saveAttendance_(payload) {
  const tanggal = normalizeDateKey_(payload.tanggal || payload.date || "");
  const records = Array.isArray(payload.records) ? payload.records : [];

  if (!isValidDateKey_(tanggal)) {
    return { ok: false, error: "Tanggal tidak valid (format YYYY-MM-DD)." };
  }
  if (records.length === 0) {
    return { ok: false, error: "Daftar peserta kosong, tidak ada yang disimpan." };
  }

  const sheet = getOrInitVerticalSheet_();
  const colByName = new Map(readNameColumns_(sheet).map((c) => [c.key, c.col]));

  // Nama baru ditempatkan di kolom paling kanan
  const firstNewCol = Math.max(sheet.getLastColumn() + 1, FIRST_NAME_COL);
  const newNames = [];
  const marksByCol = new Map();
  records.forEach((rec) => {
    let nama = String((rec && rec.nama) || "").trim();
    if (!colByName.has(nama.toLowerCase())) {
      nama = cleanText_(nama, 100);
      if (!nama) return;
      if (!colByName.has(nama.toLowerCase())) {
        colByName.set(nama.toLowerCase(), firstNewCol + newNames.length);
        newNames.push(nama);
      }
    }
    marksByCol.set(colByName.get(nama.toLowerCase()), toMark_(rec.status));
  });
  if (marksByCol.size === 0) {
    return { ok: false, error: "Tidak ada nama peserta yang valid." };
  }

  if (newNames.length > 0) {
    ensureSize_(sheet, 1, firstNewCol + newNames.length - 1);
    sheet.getRange(1, firstNewCol, 1, newNames.length).setValues([newNames]);
  }

  let targetRow = findDateRow_(sheet, tanggal);
  if (targetRow === -1) {
    targetRow = Math.max(sheet.getLastRow() + 1, 2);
    ensureSize_(sheet, targetRow, 2);
    sheet.getRange(targetRow, 1, 1, 2).setValues([[tanggal, tanggal.slice(0, 7)]]);
  }

  // Tulis satu baris sekaligus; jauh lebih cepat daripada satu sel per peserta
  const range = sheet.getRange(targetRow, FIRST_NAME_COL, 1, sheet.getLastColumn() - FIRST_NAME_COL + 1);
  const values = range.getValues();
  marksByCol.forEach((mark, col) => { values[0][col - FIRST_NAME_COL] = mark; });
  range.setValues(values);
  SpreadsheetApp.flush();

  return {
    ok: true,
    tanggal,
    row: targetRow,
    updatedCount: marksByCol.size,
    updatedAt: new Date().toISOString()
  };
}

function toMark_(status) {
  const val = String(status ?? "").trim().toLowerCase();
  if (val === "√" || val === "hadir") return "√";
  if (val === "x" || val === "absen" || val === "tidak hadir") return "x";
  return "";
}

function findDateRow_(sheet, tanggal) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const index = sheet.getRange(2, 1, lastRow - 1, 1).getValues()
    .findIndex((row) => normalizeDateKey_(row[0]) === tanggal);
  return index === -1 ? -1 : index + 2;
}

// ===== Libur manual =====

function addHolidays_(payload) {
  const items = (Array.isArray(payload.items) ? payload.items : [])
    .map((item) => ({
      tanggal: normalizeDateKey_(item && item.tanggal),
      keterangan: cleanText_(item && item.keterangan, 100) || "Libur Manual"
    }))
    .filter((item) => isValidDateKey_(item.tanggal));
  if (items.length === 0) return { ok: false, error: "Tanggal libur tidak valid." };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(HOLIDAY_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(HOLIDAY_SHEET_NAME);
    sheet.getRange(1, 1, 1, 2).setValues([["Tanggal", "Keterangan"]]);
    sheet.setFrozenRows(1);
  }

  items.forEach(({ tanggal, keterangan }) => {
    let row = findDateRow_(sheet, tanggal);
    if (row === -1) row = Math.max(sheet.getLastRow() + 1, 2);
    ensureSize_(sheet, row, 2);
    sheet.getRange(row, 1, 1, 2).setNumberFormat("@").setValues([[tanggal, keterangan]]);
  });
  SpreadsheetApp.flush();
  return { ok: true, holidays: readHolidays_() };
}

function deleteHoliday_(payload) {
  const tanggal = normalizeDateKey_(payload.tanggal);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOLIDAY_SHEET_NAME);
  if (sheet && isValidDateKey_(tanggal)) {
    let row;
    while ((row = findDateRow_(sheet, tanggal)) !== -1) sheet.deleteRow(row);
    SpreadsheetApp.flush();
  }
  return { ok: true, holidays: readHolidays_() };
}

// ===== Pembantu =====

function getOrInitVerticalSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(VERTICAL_SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(VERTICAL_SHEET_NAME);
    sheet.getRange(1, 1, 1, 2).setValues([["Tanggal", "Bulan"]]);
    sheet.setFrozenRows(1);
    sheet.setFrozenColumns(1);
  }

  // Jika belum ada nama sama sekali, ambil nama awal dari kolom B Sheet1
  if (readNameColumns_(sheet).length === 0) {
    const legacy = ss.getSheetByName(LEGACY_SHEET_NAME);
    if (legacy && legacy.getLastRow() >= 2) {
      const namesByKey = new Map();
      legacy.getRange(2, 2, legacy.getLastRow() - 1, 1).getValues().forEach((row) => {
        const nama = String(row[0] || "").trim();
        if (nama && !namesByKey.has(nama.toLowerCase())) namesByKey.set(nama.toLowerCase(), nama);
      });
      const names = Array.from(namesByKey.values());
      if (names.length > 0) {
        ensureSize_(sheet, 1, FIRST_NAME_COL + names.length - 1);
        sheet.getRange(1, FIRST_NAME_COL, 1, names.length).setValues([names]);
      }
    }
  }

  return sheet;
}

function ensureSize_(sheet, rows, cols) {
  const maxRows = sheet.getMaxRows();
  const maxCols = sheet.getMaxColumns();
  if (rows > maxRows) sheet.insertRowsAfter(maxRows, rows - maxRows);
  if (cols > maxCols) sheet.insertColumnsAfter(maxCols, cols - maxCols);
}

// Buang karakter awal yang membuat Google Sheets membaca teks sebagai rumus
function cleanText_(value, maxLength) {
  return String(value || "").replace(/[\u0000-\u001f]+/g, " ").replace(/^[\s=+\-@']+/, "").trim().slice(0, maxLength);
}

function normalizeDateKey_(val) {
  if (!val) return "";
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
    // Zona waktu spreadsheet, agar tanggal sama persis dengan yang tampil di sheet
    const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || "Asia/Jakarta";
    return Utilities.formatDate(val, tz, "yyyy-MM-dd");
  }
  const str = String(val).trim();
  const match = str.match(/^(\d{4}-\d{2}-\d{2})/);
  return match ? match[1] : str;
}

function isValidDateKey_(key) {
  const m = String(key || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return false;
  const dt = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return dt.getFullYear() === Number(m[1]) && dt.getMonth() === Number(m[2]) - 1 && dt.getDate() === Number(m[3]);
}

// YYYY-MM-DD terurut langsung sebagai teks; sisa angka hari 1..31 ditaruh lebih dulu
function compareChronologicalDates_(a, b) {
  const numA = Number(a.tanggal);
  const numB = Number(b.tanggal);
  if (!isNaN(numA) && !isNaN(numB)) return numA - numB;
  if (!isNaN(numA)) return -1;
  if (!isNaN(numB)) return 1;
  return a.tanggal < b.tanggal ? -1 : a.tanggal > b.tanggal ? 1 : 0;
}

// ===== Alat sekali pakai =====

/**
 * Mengubah nilai angka 1-31 di Kolom A sheet Absen_Harian
 * menjadi format tanggal lengkap YYYY-MM-DD (misal: 2026-12-01).
 * Jalankan manual sekali dari editor Apps Script setelah memastikan tahun & bulannya benar.
 */
function convertDayNumbersToIsoDates(year, month) {
  const targetYear = Number(year) || 2026;
  const targetMonth = Number(month) || 12;

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(VERTICAL_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return;

  const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1);
  const values = range.getValues();
  let converted = 0;

  values.forEach((row) => {
    const text = String(row[0] ?? "").trim();
    if (!/^\d{1,2}$/.test(text)) return;
    const key = `${targetYear}-${String(targetMonth).padStart(2, "0")}-${text.padStart(2, "0")}`;
    if (!isValidDateKey_(key)) return;
    row[0] = key;
    converted++;
  });

  range.setValues(values);
  SpreadsheetApp.flush();
  Logger.log("Berhasil dikonversi ke YYYY-MM-DD: " + converted + " baris.");
}

function runConvertDecember2026() {
  convertDayNumbersToIsoDates(2026, 12);
}
