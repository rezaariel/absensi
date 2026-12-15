/**
 * Google Apps Script - Backend Absensi SMKN 5 Kota Bekasi
 *
 * PENTING (deployment):
 * - Deploy sebagai Web App: Execute as = "Me", Who has access = "Anyone"
 * - Setiap selesai mengubah Code.gs, WAJIB buat versi baru:
 *   Deploy > Manage deployments > (pensil) Edit > Version: New version > Deploy
 * - URL yang dipakai di index.html harus berakhiran /exec (bukan /dev).
 */

const CONFIG = {
  FOLDER_ID: "17UCQo0w3FZ4413PdXj5a2nYFpqJ5w_JQ",
  SPREADSHEET_ID: "1v7QxkqxzQIZeTqxsxOWs7WgrGNehLsHyGJV483MZf_k",
  SHEET_NAME: "Rekap Absensi",
  TIMEZONE: "Asia/Jakarta",
  MAX_FILE_BYTES: 3 * 1024 * 1024, // 3 MB
  ALLOWED_MIME_TYPES: [
    "image/jpeg",
    "image/jpg",
    "image/png",
    "image/webp",
    "image/gif",
    "image/bmp",
    "image/heic",
    "image/heif",
    "application/pdf",
  ],
  API_VERSION: "2.0.0",
};

const HEADERS = [
  "Waktu",
  "NIS",
  "Nama",
  "Kelas",
  "Tipe Absen",
  "Status",
  "Terlambat",
  "Keterangan",
  "Jarak",
  "Nama File",
  "Link Foto / Bukti",
];

/**
 * Helper: selalu kembalikan JSON (ContentService tidak bisa set HTTP status/header).
 */
function jsonOutput_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(
    ContentService.MimeType.JSON,
  );
}

function errorMessage_(err) {
  if (!err) return "Kesalahan tidak diketahui";
  return err.message ? String(err.message) : String(err);
}

function formatNow_() {
  return Utilities.formatDate(
    new Date(),
    CONFIG.TIMEZONE,
    "yyyy-MM-dd HH:mm:ss",
  );
}

function cleanText_(value) {
  if (value === null || value === undefined) return "";
  return String(value).trim();
}

/**
 * GET dipakai untuk mengecek apakah deployment terbaru sudah aktif.
 * Buka URL /exec di browser -> harus tampil JSON dengan version terbaru.
 */
function doGet() {
  return jsonOutput_({
    status: "ok",
    message: "Web App Absensi aktif",
    version: CONFIG.API_VERSION,
    time: formatNow_(),
  });
}

/**
 * POST menerima JSON dari index.html (Content-Type: text/plain;charset=utf-8,
 * sehingga tidak ada preflight OPTIONS yang tidak didukung Apps Script).
 */
function doPost(e) {
  let lock = null;
  let uploadedFile = null;

  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error(
        "Request tidak memiliki body. Pastikan frontend mengirim JSON di body POST.",
      );
    }

    let data;
    try {
      data = JSON.parse(e.postData.contents);
    } catch (parseErr) {
      throw new Error("Format JSON tidak valid: " + errorMessage_(parseErr));
    }

    if (!data || typeof data !== "object") {
      throw new Error("Payload JSON harus berupa objek.");
    }

    const payload = {
      date: cleanText_(data.date) || formatNow_(),
      nis: cleanText_(data.nis),
      name: cleanText_(data.name),
      class: cleanText_(data.class),
      tipe_absen: cleanText_(data.tipe_absen),
      status: cleanText_(data.status),
      terlambat: cleanText_(data.terlambat) || "-",
      keterangan: cleanText_(data.keterangan) || "-",
      jarak: cleanText_(data.jarak) || "-",
      fileName: cleanText_(data.fileName),
      mimeType: cleanText_(data.mimeType),
      fileData: cleanText_(data.fileData),
    };

    normalizeAndValidatePayload_(payload);

    // Cegah dua request bersamaan menulis ke baris yang sama.
    const scriptLock = LockService.getScriptLock();
    if (!scriptLock.tryLock(30000)) {
      throw new Error(
        "Server sedang sibuk memproses absensi lain. Silakan coba lagi beberapa detik.",
      );
    }
    lock = scriptLock;

    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
    if (!sheet) {
      const available = ss
        .getSheets()
        .map(function (s) {
          return "'" + s.getName() + "'";
        })
        .join(", ");
      throw new Error(
        "Tab '" +
          CONFIG.SHEET_NAME +
          "' tidak ditemukan. Tab yang tersedia: " +
          (available || "(kosong)"),
      );
    }

    ensureHeaderRow_(sheet);

    // Simpan file ke Drive. Kegagalan setSharing TIDAK lagi membatalkan absensi.
    const upload = saveFileToDrive_(payload);
    uploadedFile = upload.file;

    // Cari baris kosong berikutnya berdasarkan isi nyata kolom A:K
    // (aman terhadap baris kosong yang hanya punya border/format).
    let targetRow = getNextTargetRow_(sheet);
    const maxRows = sheet.getMaxRows();
    if (targetRow > maxRows) {
      sheet.insertRowsAfter(maxRows, targetRow - maxRows);
    }

    const row = [
      payload.date,
      payload.nis,
      payload.name,
      payload.class,
      payload.tipe_absen,
      payload.status,
      payload.terlambat,
      payload.keterangan,
      payload.jarak,
      payload.fileName,
      upload.url,
    ];

    // Kolom B (NIS) diformat teks agar digit/apostrof tidak berubah oleh Sheets.
    sheet.getRange(targetRow, 2).setNumberFormat("@");
    sheet.getRange(targetRow, 1, 1, HEADERS.length).setValues([row]);
    SpreadsheetApp.flush();

    // Sukses: file tidak perlu di-rollback.
    uploadedFile = null;

    return jsonOutput_({
      status: "success",
      message: "Absensi berhasil disimpan.",
      version: CONFIG.API_VERSION,
      row: targetRow,
      fileUrl: upload.url,
      fileName: payload.fileName,
      warning: upload.shareWarning || undefined,
    });
  } catch (err) {
    // Jika baris gagal ditulis setelah file terlanjur dibuat, pindahkan file ke trash
    // supaya tidak ada file yatim (orphan) di Drive.
    if (uploadedFile) {
      try {
        uploadedFile.setTrashed(true);
      } catch (cleanupErr) {
        console.error(
          "Gagal rollback file Drive:",
          errorMessage_(cleanupErr),
        );
      }
    }

    console.error(
      "ERROR doPost:",
      errorMessage_(err),
      err && err.stack ? err.stack : "",
    );

    // Jangan throw error: kembalikan JSON agar pesan error bisa dibaca frontend.
    return jsonOutput_({
      status: "error",
      message: errorMessage_(err),
      version: CONFIG.API_VERSION,
    });
  } finally {
    if (lock) {
      try {
        lock.releaseLock();
      } catch (unlockErr) {
        console.error("Gagal release lock:", errorMessage_(unlockErr));
      }
    }
  }
}

function normalizeAndValidatePayload_(p) {
  const missing = [];
  if (!p.nis) missing.push("nis");
  if (!p.name) missing.push("name");
  if (!p.class) missing.push("class");
  if (!p.tipe_absen) missing.push("tipe_absen");
  if (!p.status) missing.push("status");
  if (!p.fileName) missing.push("fileName");
  if (!p.fileData) missing.push("fileData");

  if (missing.length > 0) {
    throw new Error("Data wajib belum lengkap: " + missing.join(", "));
  }

  // Dukung data URI (data:image/jpeg;base64,....) maupun base64 murni.
  let base64 = p.fileData;
  const marker = base64.indexOf("base64,");
  if (marker !== -1) {
    base64 = base64.slice(marker + 7);
  }
  base64 = base64.replace(/\s+/g, "");

  if (!base64) {
    throw new Error("Data file bukti kosong.");
  }

  while (base64.length % 4 !== 0) {
    base64 += "=";
  }

  const padding = base64.endsWith("==")
    ? 2
    : base64.endsWith("=")
      ? 1
      : 0;
  const estimatedBytes = Math.floor((base64.length * 3) / 4) - padding;
  if (estimatedBytes > CONFIG.MAX_FILE_BYTES) {
    throw new Error(
      "Ukuran file bukti melebihi batas maksimal " +
        Math.round(CONFIG.MAX_FILE_BYTES / (1024 * 1024)) +
        " MB.",
    );
  }
  p.fileData = base64;

  p.mimeType = resolveMimeType_(p.mimeType, p.fileName);
}

function resolveMimeType_(mimeType, fileName) {
  let mime = String(mimeType || "")
    .split(";")[0]
    .trim()
    .toLowerCase();

  if (!mime || mime === "application/octet-stream") {
    const ext = String(fileName || "")
      .toLowerCase()
      .split(".")
      .pop();
    const map = {
      jpg: "image/jpeg",
      jpeg: "image/jpeg",
      png: "image/png",
      webp: "image/webp",
      gif: "image/gif",
      bmp: "image/bmp",
      heic: "image/heic",
      heif: "image/heif",
      pdf: "application/pdf",
    };
    mime = map[ext] || "";
  }

  if (mime === "image/jpg") mime = "image/jpeg";

  if (CONFIG.ALLOWED_MIME_TYPES.indexOf(mime) === -1) {
    throw new Error(
      "Tipe file tidak didukung (" +
        (mime || "tidak diketahui") +
        "). Gunakan foto JPG/PNG/WebP atau PDF.",
    );
  }

  return mime;
}

function sanitizeFileName_(name) {
  const cleaned = String(name || "bukti")
    .replace(/[\\/:*?"<>|\u0000-\u001F]/g, "_")
    .replace(/\s+/g, "_")
    .replace(/_+/g, "_")
    .replace(/^_+|_+$/g, "");

  return cleaned.slice(0, 120) || "bukti";
}

function buildStoredFileName_(p) {
  const stamp = Utilities.formatDate(
    new Date(),
    CONFIG.TIMEZONE,
    "yyyyMMdd_HHmmss",
  );
  const original = sanitizeFileName_(p.fileName);
  return (
    [p.nis, p.tipe_absen, p.status, stamp, original]
      .join("_")
      .replace(/_+/g, "_")
      .slice(0, 180) || "bukti"
  );
}

/**
 * Pastikan header A1:K1 ada. Hanya menulis header jika baris 1 benar-benar kosong.
 */
function ensureHeaderRow_(sheet) {
  const maxColumns = sheet.getMaxColumns();
  if (maxColumns < HEADERS.length) {
    sheet.insertColumnsAfter(maxColumns, HEADERS.length - maxColumns);
  }

  const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
  const current = headerRange.getValues()[0];
  const isBlank = current.every(function (value) {
    return String(value).trim() === "";
  });

  if (isBlank) {
    headerRange.setValues([HEADERS]);
    headerRange.setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
}

/**
 * Cari baris target berikutnya dengan memeriksa isi nyata A:K, bukan hanya
 * getLastRow() atau kolom A. Baris kosong ber-border/format diabaikan.
 */
function getNextTargetRow_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 2;

  const values = sheet
    .getRange(2, 1, lastRow - 1, HEADERS.length)
    .getValues();

  for (let i = values.length - 1; i >= 0; i--) {
    const row = values[i];
    for (let j = 0; j < row.length; j++) {
      if (String(row[j]).trim() !== "") {
        // values[0] = baris 2, jadi baris terakhir berisi = (i + 2),
        // baris kosong berikutnya = i + 3.
        return i + 3;
      }
    }
  }

  return 2;
}

function saveFileToDrive_(p) {
  let folder;
  try {
    folder = DriveApp.getFolderById(CONFIG.FOLDER_ID);
  } catch (folderErr) {
    throw new Error(
      "Folder Google Drive tujuan tidak dapat diakses (cek FOLDER_ID/izin): " +
        errorMessage_(folderErr),
    );
  }

  let decoded;
  try {
    decoded = Utilities.base64Decode(p.fileData);
  } catch (decodeErr) {
    throw new Error(
      "Data Base64 file rusak/tidak valid: " + errorMessage_(decodeErr),
    );
  }

  if (!decoded || decoded.length === 0) {
    throw new Error("File bukti kosong setelah decode.");
  }
  if (decoded.length > CONFIG.MAX_FILE_BYTES) {
    throw new Error(
      "Ukuran file bukti melebihi batas maksimal " +
        Math.round(CONFIG.MAX_FILE_BYTES / (1024 * 1024)) +
        " MB.",
    );
  }

  const storedName = buildStoredFileName_(p);
  const blob = Utilities.newBlob(decoded, p.mimeType, storedName);

  let file;
  try {
    file = folder.createFile(blob);
  } catch (createErr) {
    throw new Error(
      "Gagal membuat file di Google Drive: " + errorMessage_(createErr),
    );
  }

  // Best-effort: atur izin "Anyone with link (Viewer)".
  // Kebijakan Google Workspace bisa melarang ini; JANGAN gagalkan absensi karenanya.
  let shareWarning = null;
  try {
    file.setSharing(
      DriveApp.Access.ANYONE_WITH_LINK,
      DriveApp.Permission.VIEW,
    );
  } catch (shareErr) {
    shareWarning =
      "File tersimpan di Drive, tetapi izin 'Anyone with link' gagal diatur: " +
      errorMessage_(shareErr);
    console.warn(shareWarning);
  }

  let url;
  try {
    url = file.getUrl();
  } catch (urlErr) {
    url = "https://drive.google.com/file/d/" + file.getId() + "/view";
  }

  return {
    file: file,
    url: url,
    storedName: storedName,
    shareWarning: shareWarning,
  };
}

/**
 * Tes manual dari editor Apps Script.
 * Menulis ke baris kosong berikutnya (tidak menimpa baris 2).
 */
function tesTulisSheet() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    throw new Error("Tab '" + CONFIG.SHEET_NAME + "' tidak ditemukan.");
  }

  ensureHeaderRow_(sheet);
  const row = getNextTargetRow_(sheet);

  sheet.getRange(row, 1, 1, HEADERS.length).setValues([
    [
      formatNow_(),
      "000000",
      "TES NAMA",
      "XII RPL",
      "Masuk",
      "Hadir",
      "Tepat Waktu",
      "-",
      "10 Meter",
      "tes.jpg",
      "-",
    ],
  ]);
  SpreadsheetApp.flush();

  return "Tes tulis berhasil di baris " + row;
}
