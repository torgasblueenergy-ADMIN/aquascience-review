/**
 * ============================================================================
 * BACKEND API | CLINIC MANUSCRIPT FPIK UNPAD x TORGAS BLUE ENERGY
 * Google Drive + Google Sheets + Gmail Automation
 *
 * ALUR NASKAH
 *  1. Penulis submit          -> "Menunggu Persetujuan"
 *     Tanda terima ke penulis, email Setujui/Tolak ke Pak Tora dan Torgas
 *     (keputusan pertama yang berlaku).
 *  2. Koordinator Setujui     -> "Dalam Antrean", PDF dikirim ke reviewer bidang,
 *                                tenggat review 14 hari.
 *     Koordinator Tolak       -> "Ditolak", alasan (wajib) dikirim ke penulis.
 *  3. Reviewer kirim hasil    -> "Menunggu Verifikasi", email Setujui/Tolak ke koordinator.
 *  4. Koordinator Setujui     -> "Selesai" (layak) atau "Revisi Penulis" (perlu revisi),
 *                                hasil dikirim ke penulis.
 *     Koordinator Tolak       -> "Revisi Reviewer", alasan (wajib) dikirim ke reviewer.
 *  5. Penulis unggah revisi   -> "Sedang Direview" lagi dengan kode pelacakan yang sama.
 *
 *  Pengingat otomatis: jika koordinator atau reviewer belum merespons 3 hari,
 *  email pengingat dikirim (koordinator cadangan ikut menerima).
 *  Dijalankan oleh GitHub Actions setiap hari (?task=pengingat).
 * ============================================================================
 */

// 1. ID FOLDER DRIVE & SPREADSHEET
const PARENT_FOLDER_ID = "1TssDethDJ43FFY3ftI1y-PuYXnQQig9g";
const SPREADSHEET_ID   = "1CNlEzqUcRUNjzsEKmAlXCw-HKLpoEVvoMF2dWVHXHFg";

// 2. EMAIL SISTEM (TIDAK MENGIRIM KE fpik@unpad.ac.id)
const EMAIL_TORGAS = "torgasblueenergy@gmail.com";

// Koordinator utama (Pak Tora). Jika kosong: akun role "admin" pertama di tab Accounts.
const EMAIL_APPROVER = "buntora.pasaribu@unpad.ac.id";
// Koordinator cadangan. Jika diisi, hanya alamat ini yang menjadi cadangan.
// Jika kosong: akun role "cadangan" dan admin lain di tab Accounts.
const EMAIL_BACKUP_APPROVER = EMAIL_TORGAS;

// 3. IDENTITAS PENGIRIM & ALAMAT WEB
const SENDER_NAME = "Clinic Manuscript FPIK Unpad";
const WEB_APP_URL = "https://script.google.com/macros/s/AKfycbzHNzbiKrz7EcXrRau_7ifQZXApXLS2QcreGctpNSCW6h3ZrBIYwPAERQzr4J2mpXOU/exec";
const SITE_URL    = "https://torgasblueenergy-admin.github.io/aquascience-review/";

// 4. ATURAN WAKTU
const REVIEW_DAYS          = 14; // tenggat review sejak naskah dikirim ke reviewer
const REVIEWER_REVISE_DAYS = 7;  // tenggat perbaikan hasil review setelah ditolak koordinator
const REMINDER_DAYS        = 3;  // pengingat jika belum ada respons
const DAY_MS = 24 * 60 * 60 * 1000;

// Kirim ulang email hasil review ke penulis (sekali per kode, dijalankan lewat ?task=pengingat).
// Tambahkan kode di sini bila perlu mengirim ulang; yang sudah terkirim tidak dikirim dua kali.
const RESEND_RESULT_IDS = ["AQM-2026-1104"];

const SHEET_MANUSCRIPTS = "Manuscripts";
const SHEET_ACCOUNTS    = "Accounts";

const STATUS = {
  PENDING:  "Menunggu Persetujuan",
  QUEUE:    "Dalam Antrean",
  REVIEW:   "Sedang Direview",
  VERIFY:   "Menunggu Verifikasi",
  REVISE:   "Revisi Reviewer",
  AUTHOR:   "Revisi Penulis",
  DONE:     "Selesai",
  REJECTED: "Ditolak"
};

// Tahap tracker publik (1 sampai 5)
const STEP_BY_STATUS = {
  "Menunggu Persetujuan": 1,
  "Ditolak": 1,
  "Dalam Antrean": 2,
  "Sedang Direview": 3,
  "Revisi Reviewer": 3,
  "Revisi Penulis": 3,
  "Menunggu Verifikasi": 4,
  "Selesai": 5
};

const VERDICT_LABEL = {
  layak: "Layak dipublikasikan",
  revisi: "Perlu revisi oleh penulis"
};

// Kolom tab Manuscripts (1-based). A sampai S kolom lama, T sampai AA kolom baru.
const COL = {
  ID: 1, DATE: 2, MONTH: 3, AUTHOR: 4, EMAIL: 5, AFF: 6, DOMAIN: 7, FIELD: 8, TITLE: 9,
  FILENAME: 10, FILEID: 11, FILEURL: 12, STATUS: 13, STEP: 14, REVIEWER: 15,
  REVNAME: 16, REVURL: 17, NOTES: 18, JOURNALS: 19,
  STATUS_AT: 20, DEADLINE: 21, REVIEWER_EMAIL: 22, COORD_NOTE: 23,
  ROUND: 24, LAST_REMIND: 25, VERDICT: 26, HISTORY: 27
};
const EXTRA_HEADERS = [
  "Waktu_Status", "Tenggat_Review", "Email_Reviewer", "Catatan_Koordinator",
  "Putaran_Review", "Pengingat_Terakhir", "Keputusan_Reviewer", "Riwayat"
];

// Palet warna website CLINIC MANUSCRIPT
const C = {
  navy:   "#004b8e",
  blue:   "#0693e3",
  sky:    "#38bdf8",
  orange: "#f2552c",
  ink:    "#0f172a",
  text:   "#334155",
  muted:  "#64748b",
  line:   "#e2e8f0",
  bg:     "#f1f5f9",
  soft:   "#f0f6fc",
  green:  "#059669",
  red:    "#dc2626"
};

/**
 * ============================================================================
 * HELPER UMUM
 * ============================================================================
 */
function createJsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateMonthFolder_(monthName) {
  const parentFolder = DriveApp.getFolderById(PARENT_FOLDER_ID);
  const folders = parentFolder.getFoldersByName(monthName);
  if (folders.hasNext()) {
    return folders.next();
  }
  return parentFolder.createFolder(monthName);
}

function getAccountsList_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_ACCOUNTS);
  const data = sheet.getDataRange().getValues();
  const accounts = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[3]) continue;
    accounts.push({
      slot: Number(row[0]) || i,
      role: String(row[1]).trim().toLowerCase(),
      name: String(row[2]).trim(),
      email: String(row[3]).trim(),
      pin: String(row[4]).trim(),
      specialty: String(row[5]).trim(),
      expertise: String(row[6]).trim()
    });
  }
  return accounts;
}

/**
 * Koordinator penyetuju.
 * primary = Pak Tora (menerima email persetujuan pertama).
 * backup  = koordinator cadangan (ikut menerima email pengingat jika 3 hari belum ada respons).
 */
function getApproverSets_(accounts) {
  accounts = accounts || [];
  const findName = (email) => {
    const acc = accounts.find((a) => a.email.toLowerCase() === String(email).toLowerCase());
    return acc ? acc.name : "";
  };
  const admins = accounts.filter((a) => a.role === "admin").sort((a, b) => a.slot - b.slot);

  let primary;
  if (EMAIL_APPROVER) primary = { name: findName(EMAIL_APPROVER) || "Pak Tora", email: EMAIL_APPROVER };
  else if (admins.length) primary = { name: admins[0].name, email: admins[0].email };
  else primary = { name: "", email: EMAIL_TORGAS };

  const seen = {};
  seen[primary.email.toLowerCase()] = true;
  const backup = [];
  const add = (name, email) => {
    if (!email || seen[email.toLowerCase()]) return;
    seen[email.toLowerCase()] = true;
    backup.push({ name: name, email: email });
  };
  if (EMAIL_BACKUP_APPROVER) {
    add(findName(EMAIL_BACKUP_APPROVER) || "Torgas Blue Energy", EMAIL_BACKUP_APPROVER);
  } else {
    accounts.filter((a) => a.role === "cadangan").forEach((a) => add(a.name, a.email));
    admins.forEach((a) => add(a.name, a.email));
  }

  return { primary: [primary], backup: backup };
}

/**
 * Verifikasi ulang email + PIN untuk aksi reviewer (mulai review, kirim hasil).
 * Reviewer hanya boleh menangani naskah di bidangnya; admin/cadangan semua bidang.
 */
function authReviewerAction_(payload, rec) {
  const email = String(payload.reviewerEmail || "").trim().toLowerCase();
  const pin = String(payload.pin || "").trim();
  const sessionMsg = "Sesi login tidak valid atau sudah berakhir. Silakan keluar lalu login ulang dengan email dan PIN Anda.";
  if (!email || !pin) return { ok: false, message: sessionMsg };
  const acc = getAccountsList_().find((a) => a.email.toLowerCase() === email && a.pin === pin);
  if (!acc) return { ok: false, message: sessionMsg };
  const isAdmin = acc.role === "admin" || acc.role === "cadangan";
  if (!isAdmin && rec && (
    acc.specialty.toLowerCase() !== String(rec.domain).toLowerCase() ||
    acc.expertise.toLowerCase() !== String(rec.studyField).toLowerCase())) {
    return { ok: false, message: "Naskah ini bukan bidang kajian akun Anda." };
  }
  return { ok: true, account: acc };
}

function isInList_(email, list) {
  return list.some((a) => a.email.toLowerCase() === String(email).toLowerCase());
}

function getFieldReviewers_(accounts, domain, studyField) {
  return accounts.filter((acc) =>
    acc.role === "reviewer" &&
    acc.specialty.toLowerCase() === String(domain).toLowerCase() &&
    acc.expertise.toLowerCase() === String(studyField).toLowerCase()
  );
}

/** Reviewer yang menangani naskah: email tersimpan, nama, atau semua reviewer bidang */
function getAssignedReviewers_(accounts, rec) {
  if (rec.reviewerEmail) {
    const acc = accounts.find((a) => a.email.toLowerCase() === rec.reviewerEmail.toLowerCase());
    return [{ name: acc ? acc.name : rec.reviewerName, email: rec.reviewerEmail }];
  }
  const byName = accounts.filter((a) => a.name && a.name.toLowerCase() === String(rec.reviewerName).toLowerCase());
  const pool = byName.length ? byName : getFieldReviewers_(accounts, rec.domain, rec.studyField);
  return pool.map((a) => ({ name: a.name, email: a.email }));
}

function driveIdFromUrl_(url) {
  const m = String(url || "").match(/[?&]id=([\w-]+)/) || String(url || "").match(/\/d\/([\w-]+)/);
  return m ? m[1] : "";
}

function driveViewUrl_(fileId) {
  return fileId ? `https://drive.google.com/file/d/${fileId}/view` : "";
}

function esc_(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function parseJournals_(raw) {
  if (Array.isArray(raw)) return raw;
  try {
    const j = JSON.parse(raw || "[]");
    return Array.isArray(j) ? j : [];
  } catch (e) {
    return [];
  }
}

function toDate_(v) {
  if (!v) return null;
  const d = v instanceof Date ? v : new Date(v);
  return isNaN(d.getTime()) ? null : d;
}

function fmtDate_(d) {
  d = toDate_(d);
  return d ? Utilities.formatDate(d, "Asia/Jakarta", "dd MMM yyyy") : "";
}

/** Tanggal format Indonesia (mis. "11 Des 2026"), dipakai untuk kolom Tanggal_Submit */
const BULAN_ID_ = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"];
function fmtDateId_(d) {
  d = toDate_(d);
  if (!d) return "";
  const day = Utilities.formatDate(d, "Asia/Jakarta", "dd");
  const month = Number(Utilities.formatDate(d, "Asia/Jakarta", "M")) - 1;
  const year = Utilities.formatDate(d, "Asia/Jakarta", "yyyy");
  return `${day} ${BULAN_ID_[month]} ${year}`;
}

function fmtDateTime_(d) {
  d = toDate_(d);
  return d ? Utilities.formatDate(d, "Asia/Jakarta", "dd MMM yyyy HH:mm") : "";
}

function addDays_(days) {
  return new Date(Date.now() + days * DAY_MS);
}

function deadlineText_(d) {
  d = toDate_(d);
  if (!d) return "";
  const left = Math.ceil((d.getTime() - Date.now()) / DAY_MS);
  if (left > 0) return `${fmtDate_(d)} (${left} hari lagi)`;
  if (left === 0) return `${fmtDate_(d)} (hari ini)`;
  return `${fmtDate_(d)} (terlambat ${-left} hari)`;
}

/**
 * ============================================================================
 * TOKEN TOMBOL EMAIL
 * ============================================================================
 */
function getSecret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty("APPROVAL_SECRET");
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty("APPROVAL_SECRET", secret);
  }
  return secret;
}

function makeToken_(id, stage, round) {
  const sig = Utilities.computeHmacSha256Signature(`${id}|${stage}|${round}`, getSecret_());
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, "").slice(0, 40);
}

function decisionUrl_(id, stage, round, decision) {
  const t = makeToken_(id, stage, round);
  return `${WEB_APP_URL}?page=keputusan&id=${encodeURIComponent(id)}&stage=${stage}&r=${round}&d=${decision}&t=${t}`;
}

function trackerUrl_(id) {
  return `${SITE_URL}?lacak=${encodeURIComponent(id)}`;
}

/**
 * ============================================================================
 * AKSES SHEET
 * ============================================================================
 */
function getManuscriptSheet_() {
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_MANUSCRIPTS);
  ensureExtraHeaders_(sheet);
  return sheet;
}

/** Menambah judul kolom baru (T sampai AA) jika belum ada. Data lama tidak diubah. */
function ensureExtraHeaders_(sheet) {
  const range = sheet.getRange(1, COL.STATUS_AT, 1, EXTRA_HEADERS.length);
  const current = range.getValues()[0];
  if (current.some((v, i) => String(v) !== EXTRA_HEADERS[i])) {
    if (sheet.getMaxColumns() < COL.HISTORY) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), COL.HISTORY - sheet.getMaxColumns());
    }
    range.setValues([EXTRA_HEADERS]);
  }
}

function findRow_(sheet, id) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      return { rowNum: i + 1, row: data[i] };
    }
  }
  return null;
}

function cell_(row, col) {
  const v = row[col - 1];
  return v == null ? "" : v;
}

/** Catatan versi sebelumnya (sebelum kolom baru ada) tersimpan di Script Properties */
let LEGACY_PROPS_ = null;
function legacyMeta_(id) {
  if (!LEGACY_PROPS_) LEGACY_PROPS_ = PropertiesService.getScriptProperties().getProperties() || {};
  const raw = LEGACY_PROPS_["META_" + id];
  if (!raw) return {};
  try {
    return JSON.parse(raw) || {};
  } catch (e) {
    return {};
  }
}

function rowToRecord_(row) {
  const id = String(cell_(row, COL.ID));
  const needLegacy = !cell_(row, COL.REVIEWER_EMAIL) || cell_(row, COL.ROUND) === "" || !cell_(row, COL.COORD_NOTE);
  const legacy = needLegacy ? legacyMeta_(id) : {};
  return {
    id: id,
    // Sheets bisa mengubah teks tanggal menjadi objek Date; tampilkan tetap rapi
    date: cell_(row, COL.DATE) instanceof Date ? fmtDateId_(cell_(row, COL.DATE)) : String(cell_(row, COL.DATE)),
    monthFolder: String(cell_(row, COL.MONTH)),
    authorName: String(cell_(row, COL.AUTHOR)),
    authorEmail: String(cell_(row, COL.EMAIL)),
    affiliation: String(cell_(row, COL.AFF)),
    domain: String(cell_(row, COL.DOMAIN)),
    studyField: String(cell_(row, COL.FIELD)),
    title: String(cell_(row, COL.TITLE)),
    originalFileName: String(cell_(row, COL.FILENAME)),
    originalFileId: String(cell_(row, COL.FILEID)),
    originalFileUrl: String(cell_(row, COL.FILEURL)),
    status: String(cell_(row, COL.STATUS)),
    reviewerName: String(cell_(row, COL.REVIEWER)),
    revisedFileName: String(cell_(row, COL.REVNAME)),
    revisedFileUrl: String(cell_(row, COL.REVURL)),
    reviewNotes: String(cell_(row, COL.NOTES)),
    journals: parseJournals_(cell_(row, COL.JOURNALS)),
    statusAt: toDate_(cell_(row, COL.STATUS_AT)),
    deadline: toDate_(cell_(row, COL.DEADLINE)),
    reviewerEmail: String(cell_(row, COL.REVIEWER_EMAIL) || legacy.reviewerEmail || ""),
    coordNote: String(cell_(row, COL.COORD_NOTE) || legacy.note || ""),
    round: Number(cell_(row, COL.ROUND) !== "" ? cell_(row, COL.ROUND) : legacy.round) || 0,
    lastRemind: toDate_(cell_(row, COL.LAST_REMIND)),
    verdict: String(cell_(row, COL.VERDICT) || ""),
    history: String(cell_(row, COL.HISTORY) || "")
  };
}

/** Menulis beberapa kolom sekaligus: values = {COL_NUMBER: value} */
function setCells_(sheet, rowNum, values) {
  Object.keys(values).forEach((col) => {
    sheet.getRange(rowNum, Number(col)).setValue(values[col]);
  });
}

/** Ubah status + catat waktu + riwayat */
function updateStatus_(sheet, rowNum, rec, status, extra, historyText) {
  const values = {};
  values[COL.STATUS] = status;
  values[COL.STEP] = STEP_BY_STATUS[status] || 1;
  values[COL.STATUS_AT] = new Date();
  values[COL.LAST_REMIND] = "";
  if (historyText) {
    const line = `[${fmtDateTime_(new Date())}] ${historyText}`;
    values[COL.HISTORY] = (rec.history ? rec.history + "\n" : "") + line;
    if (values[COL.HISTORY].length > 45000) values[COL.HISTORY] = values[COL.HISTORY].slice(-45000);
  }
  Object.assign(values, extra || {});
  setCells_(sheet, rowNum, values);
}

function mapRowToManuscript_(row, includeSensitive) {
  const rec = rowToRecord_(row);
  const status = rec.status || STATUS.QUEUE;
  const baseData = {
    id: rec.id,
    date: rec.date,
    monthFolder: rec.monthFolder,
    authorName: rec.authorName,
    domain: rec.domain,
    studyField: rec.studyField,
    status: status,
    progressStep: STEP_BY_STATUS[status] || Number(cell_(row, COL.STEP)) || 1,
    reviewerName: rec.reviewerName || "Menunggu Penugasan Reviewer",
    // Catatan & rekomendasi baru tampil publik setelah diverifikasi koordinator
    reviewNotes: (includeSensitive || status === STATUS.DONE || status === STATUS.AUTHOR) ? rec.reviewNotes : "",
    recommendedJournals: (includeSensitive || status === STATUS.DONE || status === STATUS.AUTHOR) ? rec.journals : [],
    reviewDeadline: rec.deadline ? rec.deadline.toISOString() : "",
    reviewerVerdict: rec.verdict
  };

  if (includeSensitive) {
    baseData.authorEmail = rec.authorEmail;
    baseData.affiliation = rec.affiliation;
    baseData.title = rec.title;
    baseData.originalFileName = rec.originalFileName;
    baseData.originalFileId = rec.originalFileId;
    baseData.originalFileUrl = rec.originalFileUrl;
    baseData.revisedFileName = rec.revisedFileName;
    baseData.revisedFileUrl = rec.revisedFileUrl;
    baseData.approvalNote = rec.coordNote;
  }

  return baseData;
}

/**
 * ============================================================================
 * ENDPOINT GET
 *  - tanpa parameter : data antrean publik (JSON) untuk website
 *  - ?page=keputusan : halaman Setujui/Tolak untuk koordinator
 *  - ?task=pengingat : jalankan pengingat otomatis (dipanggil GitHub Actions harian)
 * ============================================================================
 */
function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.page === "keputusan") {
    return renderDecisionPage_(params);
  }
  if (params.task === "pengingat") {
    try {
      const resent = runResendQueue_();
      return createJsonResponse_(Object.assign({ success: true, resent: resent }, runReminders_(true)));
    } catch (err) {
      return createJsonResponse_({ success: false, message: err.toString() });
    }
  }

  try {
    const sheet = getManuscriptSheet_();
    const data = sheet.getDataRange().getValues();
    const publicList = [];

    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      publicList.push(mapRowToManuscript_(data[i], false));
    }

    // Cadangan jika jadwal harian GitHub Actions tidak berjalan
    try {
      runReminders_(false);
    } catch (e2) {
      // abaikan, data publik tetap dikirim
    }

    return createJsonResponse_({ success: true, manuscripts: publicList });
  } catch (err) {
    return createJsonResponse_({
      success: false,
      message: "Gagal memuat data antrean: " + err.toString()
    });
  }
}

/**
 * ============================================================================
 * HALAMAN KEPUTUSAN KOORDINATOR (dibuka dari tombol di email)
 * Membuka link saja tidak mengubah apa pun. Keputusan tersimpan setelah
 * koordinator menekan tombol konfirmasi di halaman ini.
 * ============================================================================
 */
function validateDecisionRequest_(id, stage, round, token) {
  if (!id || (stage !== "submission" && stage !== "review")) {
    return { ok: false, message: "Tautan tidak lengkap atau rusak." };
  }
  const expected = makeToken_(id, stage, Number(round) || 0);
  if (String(token) !== expected) {
    return { ok: false, message: "Tautan tidak valid atau sudah kedaluwarsa." };
  }
  const sheet = getManuscriptSheet_();
  const found = findRow_(sheet, id);
  if (!found) {
    return { ok: false, message: "Manuskrip tidak ditemukan di database." };
  }
  const rec = rowToRecord_(found.row);
  const neededStatus = stage === "submission" ? STATUS.PENDING : STATUS.VERIFY;
  if (rec.status !== neededStatus) {
    return {
      ok: false,
      done: true,
      message: `Keputusan untuk tahap ini sudah diproses. Status manuskrip saat ini: ${rec.status}.`,
      rec: rec
    };
  }
  if (stage === "review" && (Number(round) || 0) !== rec.round) {
    return {
      ok: false,
      done: true,
      message: "Tautan ini untuk hasil review versi lama. Silakan gunakan email verifikasi terbaru.",
      rec: rec
    };
  }
  return { ok: true, sheet: sheet, rowNum: found.rowNum, rec: rec };
}

function renderDecisionPage_(p) {
  const stage = String(p.stage || "");
  const round = Number(p.r) || 0;
  const preset = p.d === "reject" ? "reject" : "approve";
  let check;
  try {
    check = validateDecisionRequest_(String(p.id || ""), stage, round, String(p.t || ""));
  } catch (err) {
    check = { ok: false, message: "Terjadi kesalahan: " + err.toString() };
  }

  const stageLabel = stage === "review" ? "Verifikasi Hasil Review" : "Persetujuan Manuskrip Baru";
  const head = `<div class="head"><div class="brand">CLINIC MANUSCRIPT</div><div class="sub">FPIK UNPAD x TORGAS BLUE ENERGY</div></div>`;
  let body = "";

  if (!check.ok) {
    body = `<div class="card">${head}<div class="pad"><h2>${esc_(stageLabel)}</h2><div class="info">${esc_(check.message)}</div>` +
      `<p class="muted">Halaman ini boleh ditutup.</p></div></div>`;
  } else {
    const r = check.rec;
    const rows = [
      ["Kode", r.id],
      ["Judul", r.title],
      ["Penulis", `${r.authorName} (${r.affiliation})`],
      ["Bidang", `${r.domain}, ${r.studyField}`]
    ];
    if (stage === "review") {
      rows.push(["Reviewer", r.reviewerName]);
      rows.push(["Keputusan reviewer", VERDICT_LABEL[r.verdict] || "Layak dipublikasikan"]);
      if (r.deadline) rows.push(["Tenggat review", deadlineText_(r.deadline)]);
    }

    let detail = "";
    const origUrl = driveViewUrl_(r.originalFileId);
    if (stage === "submission") {
      detail = origUrl ? `<p><a class="link" href="${esc_(origUrl)}" target="_blank">Buka PDF manuskrip</a></p>` : "";
    } else {
      const revUrl = driveViewUrl_(driveIdFromUrl_(r.revisedFileUrl));
      detail =
        `<div class="block"><div class="bt">Catatan reviewer</div>${multiline_(r.reviewNotes || "-")}</div>` +
        `<div class="block"><div class="bt">Rekomendasi publikasi</div>${journalsHtml_(r.journals)}</div>` +
        `<p>` +
        (revUrl ? `<a class="link" href="${esc_(revUrl)}" target="_blank">Buka PDF hasil koreksi reviewer</a> &nbsp; ` : "") +
        (origUrl ? `<a class="link" href="${esc_(origUrl)}" target="_blank">Buka PDF naskah penulis</a>` : "") +
        `</p>`;
    }

    const rejectHint = stage === "review"
      ? "Alasan wajib diisi dan akan dikirim ke reviewer agar hasil review diperbaiki."
      : "Alasan wajib diisi dan akan dikirim ke penulis.";
    const approveHint = stage === "review"
      ? (r.verdict === "revisi"
        ? "Jika disetujui, hasil review dikirim ke penulis dan penulis diminta mengunggah naskah revisi dengan kode pelacakan yang sama."
        : "Jika disetujui, file koreksi dan rekomendasi jurnal langsung dikirim ke email penulis.")
      : `Jika disetujui, manuskrip langsung dikirim ke reviewer sesuai bidang kajiannya dengan tenggat ${REVIEW_DAYS} hari.`;

    body =
      `<div class="card">${head}<div class="pad" id="main"><h2>${esc_(stageLabel)}</h2>` +
      `<table>${rows.map(([k, v]) => `<tr><td class="k">${esc_(k)}</td><td class="v">${esc_(v)}</td></tr>`).join("")}</table>` +
      detail +
      `<div class="tabs"><button type="button" id="tabA" onclick="pick('approve')">Setujui</button><button type="button" id="tabR" onclick="pick('reject')">Tolak</button></div>` +
      `<div id="paneA"><p class="muted">${esc_(approveHint)}</p><button class="go green" id="btnA" onclick="send('approve')">Ya, setujui</button></div>` +
      `<div id="paneR"><label for="reason">Alasan penolakan (wajib)</label>` +
      `<textarea id="reason" rows="5" placeholder="Tuliskan alasan penolakan..."></textarea>` +
      `<p class="muted">${esc_(rejectHint)}</p><button class="go red" id="btnR" onclick="send('reject')">Kirim penolakan</button></div>` +
      `<div id="msg"></div></div></div>` +
      `<script>
        var REQ = ${JSON.stringify({ id: r.id, stage: stage, round: round, token: String(p.t || "") })};
        function pick(d){
          document.getElementById('paneA').style.display = d==='approve'?'block':'none';
          document.getElementById('paneR').style.display = d==='reject'?'block':'none';
          document.getElementById('tabA').className = d==='approve'?'on':'';
          document.getElementById('tabR').className = d==='reject'?'on':'';
        }
        function show(html, cls){ var m=document.getElementById('msg'); m.className=cls; m.innerHTML=html; }
        function send(d){
          var reason = document.getElementById('reason').value.trim();
          if (d==='reject' && !reason){ show('Mohon isi alasan penolakan terlebih dahulu.','err'); return; }
          var bA=document.getElementById('btnA'), bR=document.getElementById('btnR');
          bA.disabled=true; bR.disabled=true; show('Memproses...','info');
          google.script.run
            .withSuccessHandler(function(res){
              if(res && res.ok){
                document.getElementById('main').innerHTML='<h2>Keputusan tersimpan</h2><div class="ok">'+res.message+'</div><p class="muted">Halaman ini boleh ditutup.</p>';
              } else { bA.disabled=false; bR.disabled=false; show((res&&res.message)||'Gagal memproses.','err'); }
            })
            .withFailureHandler(function(err){ bA.disabled=false; bR.disabled=false; show('Gagal memproses: '+(err&&err.message?err.message:err),'err'); })
            .processDecision({id:REQ.id, stage:REQ.stage, round:REQ.round, token:REQ.token, decision:d, reason:reason});
        }
        pick(${JSON.stringify(preset)});
      </script>`;
  }

  const css =
    `body{margin:0;background:${C.bg};font-family:Arial,Helvetica,sans-serif;color:${C.text}}` +
    `.card{max-width:640px;margin:24px auto;background:#fff;border:1px solid ${C.line};border-radius:14px;overflow:hidden}` +
    `.head{background:${C.navy};padding:20px 24px;border-bottom:4px solid ${C.blue}}` +
    `.brand{color:#fff;font-weight:800;font-size:18px;letter-spacing:.5px}.sub{color:${C.sky};font-size:11px;font-weight:700;letter-spacing:2px}` +
    `.pad{padding:22px 24px}h2{color:${C.navy};margin:0 0 14px;font-size:20px}` +
    `table{width:100%;border-collapse:collapse;border-top:1px solid ${C.line};border-bottom:1px solid ${C.line};margin-bottom:12px}` +
    `td{padding:8px 0;font-size:13px;vertical-align:top}.k{color:${C.muted};width:130px;padding-right:12px}.v{color:${C.ink};font-weight:600}` +
    `.block{background:${C.soft};border-left:4px solid ${C.blue};padding:12px 14px;margin:12px 0;font-size:13px;line-height:1.6}` +
    `.bt{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:1px;color:${C.navy};margin-bottom:6px}` +
    `a{color:${C.blue}}.link{font-size:13px;font-weight:700}` +
    `.tabs{display:flex;gap:8px;margin:20px 0 12px}.tabs button{flex:1;padding:11px;border:2px solid ${C.line};background:#fff;border-radius:8px;font-weight:700;font-size:14px;cursor:pointer;color:${C.muted}}` +
    `#tabA.on{border-color:${C.green};color:${C.green};background:#ecfdf5}#tabR.on{border-color:${C.red};color:${C.red};background:#fef2f2}` +
    `label{display:block;font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:#353535;margin-bottom:6px}` +
    `textarea{width:100%;box-sizing:border-box;border:1px solid #cbd5e1;border-radius:8px;padding:10px;font:inherit;font-size:14px}` +
    `.muted{color:${C.muted};font-size:12px;line-height:1.5}` +
    `.go{width:100%;padding:13px;border:0;border-radius:8px;color:#fff;font-weight:700;font-size:15px;cursor:pointer}.go:disabled{opacity:.6}` +
    `.green{background:${C.green}}.red{background:${C.red}}` +
    `.ok,.err,.info{margin-top:14px;padding:12px 14px;border-radius:8px;font-size:13px;line-height:1.5}` +
    `.ok{background:#ecfdf5;color:#065f46}.err{background:#fef2f2;color:#991b1b}.info{background:${C.soft};color:${C.navy}}`;

  return HtmlService
    .createHtmlOutput(`<!DOCTYPE html><html><head><base target="_top"><style>${css}</style></head><body>${body}</body></html>`)
    .setTitle("Clinic Manuscript | " + stageLabel)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

/**
 * Dipanggil dari halaman keputusan (google.script.run).
 * Keamanan: token HMAC per manuskrip, tahap, dan putaran review.
 */
function processDecision(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    req = req || {};
    const decision = req.decision === "reject" ? "reject" : "approve";
    const reason = String(req.reason || "").trim().slice(0, 4000);
    const check = validateDecisionRequest_(String(req.id || ""), String(req.stage || ""), Number(req.round) || 0, String(req.token || ""));
    if (!check.ok) return { ok: false, message: check.message };

    if (decision === "reject" && !reason) {
      return { ok: false, message: "Alasan penolakan wajib diisi." };
    }

    const { sheet, rowNum, rec } = check;
    const accounts = getAccountsList_();

    // ---------------- TAHAP 1: PERSETUJUAN MANUSKRIP BARU ----------------
    if (req.stage === "submission") {
      if (decision === "approve") {
        const deadline = addDays_(REVIEW_DAYS);
        const extra = {};
        extra[COL.REVIEWER] = "Menunggu Penugasan Reviewer";
        extra[COL.DEADLINE] = deadline;
        extra[COL.COORD_NOTE] = "";
        updateStatus_(sheet, rowNum, rec, STATUS.QUEUE, extra, "Disetujui koordinator, dikirim ke reviewer bidang");
        rec.deadline = deadline;

        const reviewers = getFieldReviewers_(accounts, rec.domain, rec.studyField);
        if (!reviewers.length) {
          return {
            ok: true,
            message: `Manuskrip ${esc_(rec.id)} disetujui, tetapi belum ada reviewer terdaftar untuk bidang ${esc_(rec.domain)}, ${esc_(rec.studyField)}. Tambahkan reviewer di tab Accounts, naskah tetap tersedia di Portal Reviewer.`
          };
        }
        sendReviewerAssignment_(rec, reviewers, false);
        return {
          ok: true,
          message: `Manuskrip ${esc_(rec.id)} disetujui dan sudah dikirim ke ${reviewers.length} reviewer bidang ${esc_(rec.studyField)}. Tenggat review: ${esc_(fmtDate_(deadline))}.`
        };
      }

      const extra = {};
      extra[COL.REVIEWER] = "-";
      extra[COL.COORD_NOTE] = reason;
      updateStatus_(sheet, rowNum, rec, STATUS.REJECTED, extra, `Ditolak koordinator: ${reason}`);

      sendEmail_(rec.authorEmail, `Informasi pengajuan manuskrip ${rec.id}`, {
        preheader: `Informasi pengajuan manuskrip ${rec.id}`,
        badge: { text: "TIDAK DAPAT DIPROSES", color: C.orange },
        title: "Pengajuan manuskrip belum dapat diproses",
        greeting: `Yth. <b>${esc_(rec.authorName)}</b>,`,
        paragraphs: [
          "Terima kasih telah mengajukan manuskrip ke Clinic Manuscript FPIK Unpad. Setelah pemeriksaan awal oleh koordinator, pengajuan berikut belum dapat kami lanjutkan ke tahap review."
        ],
        rows: [["Kode pelacakan", rec.id], ["Judul", rec.title], ["Bidang", `${rec.domain}, ${rec.studyField}`]],
        blocks: [{ title: "Alasan dari koordinator", html: multiline_(reason), text: reason, accent: C.orange }],
        footnote: "Anda dapat memperbaiki naskah sesuai catatan di atas lalu mengajukannya kembali melalui website. Silakan balas email ini jika ada pertanyaan."
      });
      return { ok: true, message: `Manuskrip ${esc_(rec.id)} ditolak. Alasan sudah dikirim ke email penulis.` };
    }

    // ---------------- TAHAP 2: VERIFIKASI HASIL REVIEW ----------------
    if (decision === "approve") {
      const needsAuthorRevision = rec.verdict === "revisi";
      const extra = {};
      extra[COL.COORD_NOTE] = "";
      if (needsAuthorRevision) extra[COL.DEADLINE] = "";
      updateStatus_(sheet, rowNum, rec,
        needsAuthorRevision ? STATUS.AUTHOR : STATUS.DONE, extra,
        needsAuthorRevision ? "Hasil review disetujui, penulis diminta merevisi naskah" : "Hasil review disetujui dan dikirim ke penulis");
      sendFinalResultToAuthor_(rec, needsAuthorRevision);

      const sets = getApproverSets_(accounts);
      if (!isInList_(EMAIL_TORGAS, sets.primary)) {
        sendEmail_(EMAIL_TORGAS, `Hasil review terkirim ke penulis: ${rec.id}`, {
          preheader: `Hasil review ${rec.id} sudah dikirim ke penulis`,
          badge: needsAuthorRevision ? { text: "REVISI PENULIS", color: C.orange } : { text: "SELESAI", color: C.green },
          title: "Hasil review sudah dikirim ke penulis",
          paragraphs: [needsAuthorRevision
            ? "Koordinator menyetujui hasil review berikut. Penulis diminta merevisi naskah dan mengunggahnya kembali dengan kode pelacakan yang sama."
            : "Koordinator menyetujui hasil review berikut, dan file koreksi beserta rekomendasi jurnal sudah dikirim ke email penulis."],
          rows: [
            ["Kode pelacakan", rec.id],
            ["Penulis", `${rec.authorName} (${rec.authorEmail})`],
            ["Bidang", `${rec.domain}, ${rec.studyField}`],
            ["Judul", rec.title],
            ["Reviewer", rec.reviewerName],
            ["Keputusan reviewer", VERDICT_LABEL[rec.verdict] || VERDICT_LABEL.layak]
          ],
          blocks: [{ title: "Rekomendasi jurnal", html: journalsHtml_(rec.journals), text: journalsText_(rec.journals) }]
        });
      }
      return {
        ok: true,
        message: needsAuthorRevision
          ? `Hasil review ${esc_(rec.id)} disetujui. Penulis sudah diberi tahu untuk merevisi naskah dan mengunggahnya kembali.`
          : `Hasil review ${esc_(rec.id)} disetujui dan sudah dikirim ke email penulis (${esc_(rec.authorEmail)}).`
      };
    }

    const newDeadline = addDays_(REVIEWER_REVISE_DAYS);
    const extra = {};
    extra[COL.COORD_NOTE] = reason;
    extra[COL.DEADLINE] = newDeadline;
    updateStatus_(sheet, rowNum, rec, STATUS.REVISE, extra, `Hasil review ditolak koordinator: ${reason}`);

    const reviewers = getAssignedReviewers_(accounts, rec);
    sendEmail_(reviewers.map((r) => r.email), `Hasil review ${rec.id} perlu diperbaiki`, {
      preheader: `Koordinator meminta perbaikan hasil review ${rec.id}`,
      badge: { text: "PERLU REVISI", color: C.orange },
      title: "Hasil review perlu diperbaiki",
      greeting: `Yth. <b>${esc_(rec.reviewerName || "Reviewer")}</b>,`,
      paragraphs: ["Koordinator telah memeriksa hasil review Anda dan meminta beberapa perbaikan sebelum hasil dikirim ke penulis."],
      rows: [
        ["Kode pelacakan", rec.id],
        ["Judul", rec.title],
        ["Bidang", `${rec.domain}, ${rec.studyField}`],
        ["Tenggat perbaikan", deadlineText_(newDeadline)]
      ],
      blocks: [{ title: "Alasan penolakan dari koordinator", html: multiline_(reason), text: reason, accent: C.orange }],
      buttons: [{ label: "Buka Portal Reviewer", url: SITE_URL, color: C.navy }],
      footnote: "Silakan login ke Portal Reviewer, perbaiki file koreksi atau catatan, lalu kirim ulang hasil review."
    });
    return { ok: true, message: `Hasil review ${esc_(rec.id)} ditolak. Alasan penolakan sudah dikirim ke reviewer.` };
  } catch (err) {
    return { ok: false, message: "Terjadi kesalahan pada server: " + err.toString() };
  } finally {
    lock.releaseLock();
  }
}

/** Kirim naskah ke reviewer (penugasan baru atau naskah revisi dari penulis) */
function sendReviewerAssignment_(rec, reviewers, isAuthorRevision) {
  let attachments = [];
  try {
    if (rec.originalFileId) attachments = [DriveApp.getFileById(rec.originalFileId).getBlob()];
  } catch (e) {
    attachments = [];
  }
  const viewUrl = driveViewUrl_(rec.originalFileId);

  reviewers.forEach((rv) => {
    sendEmail_(rv.email,
      isAuthorRevision ? `Naskah revisi dari penulis: ${rec.id}` : `Manuskrip untuk direview: ${rec.id} (${rec.studyField})`, {
        preheader: isAuthorRevision ? `Penulis telah mengunggah naskah revisi ${rec.id}` : `Manuskrip baru bidang ${rec.studyField} siap direview`,
        badge: isAuthorRevision ? { text: "NASKAH REVISI", color: C.blue } : { text: "TUGAS REVIEW", color: C.blue },
        title: isAuthorRevision ? "Penulis telah mengunggah naskah revisi" : "Manuskrip baru siap direview",
        greeting: `Yth. <b>${esc_(rv.name || "Reviewer")}</b>,`,
        paragraphs: [isAuthorRevision
          ? "Penulis telah memperbaiki naskah sesuai hasil review sebelumnya dan mengunggahnya kembali dengan kode pelacakan yang sama. File PDF naskah revisi terlampir pada email ini."
          : "Koordinator telah menyetujui manuskrip berikut untuk ditelaah sesuai bidang kajian Anda. File PDF manuskrip terlampir pada email ini."],
        rows: [
          ["Kode pelacakan", rec.id],
          ["Judul", rec.title],
          ["Penulis", `${rec.authorName} (${rec.affiliation})`],
          ["Bidang", `${rec.domain}, ${rec.studyField}`],
          ["Tenggat review", deadlineText_(rec.deadline)]
        ],
        buttons: [
          { label: "Buka Portal Reviewer", url: SITE_URL, color: C.navy }
        ].concat(viewUrl ? [{ label: "Lihat PDF di Drive", url: viewUrl, color: C.blue }] : []),
        footnote: `Mohon selesaikan review sebelum tenggat. Unggah file koreksi dan rekomendasi publikasi melalui Portal Reviewer. Hasil Anda akan diverifikasi koordinator sebelum dikirim ke penulis.`
      }, attachments);
  });
}

/** Kirim ulang hasil review untuk kode di RESEND_RESULT_IDS (masing-masing sekali saja) */
function runResendQueue_() {
  const done = [];
  if (!RESEND_RESULT_IDS.length) return done;
  const props = PropertiesService.getScriptProperties();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return done;
  try {
    const sheet = getManuscriptSheet_();
    RESEND_RESULT_IDS.forEach((id) => {
      const key = "RESENT_" + id;
      if (props.getProperty(key)) return;
      const found = findRow_(sheet, id);
      if (!found) { done.push(`${id}: tidak ditemukan`); return; }
      const rec = rowToRecord_(found.row);
      if (rec.status !== STATUS.DONE && rec.status !== STATUS.AUTHOR) {
        done.push(`${id}: dilewati (status ${rec.status})`);
        return;
      }
      const attached = sendFinalResultToAuthor_(rec, rec.status === STATUS.AUTHOR);
      props.setProperty(key, new Date().toISOString());
      const values = {};
      values[COL.HISTORY] = (rec.history ? rec.history + "\n" : "") + `[${fmtDateTime_(new Date())}] Hasil review dikirim ulang ke penulis`;
      setCells_(sheet, found.rowNum, values);
      done.push(`${id}: terkirim ulang ke ${rec.authorEmail} (lampiran PDF: ${attached ? "ya" : "tidak"})`);
    });
  } finally {
    lock.releaseLock();
  }
  return done;
}

/** Kirim hasil review (PDF koreksi + rekomendasi jurnal) ke penulis. Mengembalikan true jika PDF terlampir. */
function sendFinalResultToAuthor_(rec, needsAuthorRevision) {
  let attachments = [];
  const revisedId = driveIdFromUrl_(rec.revisedFileUrl);
  try {
    if (revisedId) {
      const blob = DriveApp.getFileById(revisedId).getBlob();
      blob.setContentType("application/pdf");
      attachments = [blob];
    }
  } catch (e) {
    console.error(`Gagal mengambil PDF koreksi ${rec.id} (${revisedId}): ${e}`);
    attachments = [];
  }
  const attached = attachments.length > 0;
  const revViewUrl = driveViewUrl_(revisedId);
  const fileSentence = attached
    ? "File PDF hasil koreksi reviewer terlampir pada email ini dan juga bisa diunduh lewat tombol di bawah."
    : "File PDF hasil koreksi reviewer bisa diunduh lewat tombol di bawah.";
  const downloadBtn = revViewUrl ? [{ label: "Unduh PDF Hasil Koreksi", url: revViewUrl, color: C.blue }] : [];

  const blocks = [
    { title: "Catatan reviewer", html: multiline_(rec.reviewNotes || "-"), text: rec.reviewNotes || "-" },
    { title: "Rekomendasi jurnal tujuan", html: journalsHtml_(rec.journals), text: journalsText_(rec.journals), accent: C.sky }
  ];

  if (needsAuthorRevision) {
    sendEmail_(rec.authorEmail, `Hasil review ${rec.id}: naskah perlu direvisi`, {
      preheader: `Reviewer meminta revisi untuk manuskrip ${rec.id}`,
      badge: { text: "PERLU REVISI", color: C.orange },
      title: "Naskah Anda perlu direvisi",
      greeting: `Yth. <b>${esc_(rec.authorName)}</b>,`,
      paragraphs: [
        "Proses penelaahan manuskrip Anda telah selesai dan diverifikasi koordinator. Reviewer meminta beberapa perbaikan sebelum naskah layak diajukan ke jurnal. " + fileSentence,
        "Setelah naskah diperbaiki, unggah kembali melalui menu Tracker di website dengan <b>kode pelacakan yang sama</b>. Naskah revisi akan langsung diteruskan ke reviewer."
      ],
      rows: [
        ["Kode pelacakan", rec.id],
        ["Judul", rec.title],
        ["Bidang", `${rec.domain}, ${rec.studyField}`],
        ["Reviewer", rec.reviewerName]
      ],
      blocks: blocks,
      buttons: downloadBtn.concat([{ label: "Unggah Naskah Revisi", url: trackerUrl_(rec.id), color: C.navy }]),
      footnote: "Saat mengunggah, gunakan alamat email yang sama dengan saat pengajuan pertama."
    }, attachments);
    return attached;
  }

  sendEmail_(rec.authorEmail, `Hasil review manuskrip ${rec.id} dan rekomendasi jurnal`, {
    preheader: `Hasil review manuskrip ${rec.id} sudah tersedia`,
    badge: { text: "REVIEW SELESAI", color: C.green },
    title: "Hasil review manuskrip Anda",
    greeting: `Yth. <b>${esc_(rec.authorName)}</b>,`,
    paragraphs: ["Proses penelaahan manuskrip Anda di Clinic Manuscript FPIK Unpad telah selesai dan sudah diverifikasi koordinator. " + fileSentence],
    rows: [
      ["Kode pelacakan", rec.id],
      ["Judul", rec.title],
      ["Bidang", `${rec.domain}, ${rec.studyField}`],
      ["Reviewer", rec.reviewerName]
    ],
    blocks: blocks,
    buttons: downloadBtn,
    footnote: "Silakan sesuaikan naskah dengan masukan reviewer, lalu ajukan ke salah satu jurnal rekomendasi di atas. Semoga sukses dengan publikasi Anda."
  }, attachments);
  return attached;
}

/**
 * ============================================================================
 * PENGINGAT OTOMATIS (3 HARI TANPA RESPONS)
 * force = true dari GitHub Actions harian; false dari kunjungan website
 * (maksimal sekali per 12 jam sebagai cadangan).
 * ============================================================================
 */
function runReminders_(force) {
  const props = PropertiesService.getScriptProperties();
  const lastRun = Number(props.getProperty("LAST_REMINDER_RUN")) || 0;
  const minGap = force ? 60 * 60 * 1000 : 12 * 60 * 60 * 1000;
  if (Date.now() - lastRun < minGap) return { skipped: true, sent: 0 };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { skipped: true, sent: 0 };
  try {
    props.setProperty("LAST_REMINDER_RUN", String(Date.now()));
    const sheet = getManuscriptSheet_();
    const data = sheet.getDataRange().getValues();
    const accounts = getAccountsList_();
    const sets = getApproverSets_(accounts);
    const now = Date.now();
    const gap = REMINDER_DAYS * DAY_MS;
    let sent = 0;

    for (let i = 1; i < data.length && sent < 40; i++) {
      if (!data[i][0]) continue;
      const rowNum = i + 1;
      const rec = rowToRecord_(data[i]);
      const watched = [STATUS.PENDING, STATUS.VERIFY, STATUS.QUEUE, STATUS.REVIEW, STATUS.REVISE];
      if (watched.indexOf(rec.status) === -1) continue;

      // Baris lama tanpa catatan waktu: mulai hitung dari sekarang
      if (!rec.statusAt) {
        const init = {};
        init[COL.STATUS_AT] = new Date();
        setCells_(sheet, rowNum, init);
        continue;
      }

      const sinceStatus = now - rec.statusAt.getTime();
      const sinceRemind = rec.lastRemind ? now - rec.lastRemind.getTime() : Infinity;
      let due = false;
      if (rec.status === STATUS.REVIEW) {
        const nearDeadline = rec.deadline && rec.deadline.getTime() - now <= gap;
        due = (nearDeadline || sinceStatus >= gap * 2) && sinceRemind >= gap;
      } else {
        due = sinceStatus >= gap && sinceRemind >= gap;
      }
      if (!due) continue;

      const days = Math.floor(sinceStatus / DAY_MS);
      if (rec.status === STATUS.PENDING || rec.status === STATUS.VERIFY) {
        sendApproverReminder_(rec, sets, days);
      } else {
        sendReviewerReminder_(rec, getAssignedReviewers_(accounts, rec), days);
      }

      const values = {};
      values[COL.LAST_REMIND] = new Date();
      values[COL.HISTORY] = (rec.history ? rec.history + "\n" : "") + `[${fmtDateTime_(new Date())}] Email pengingat dikirim (${rec.status})`;
      setCells_(sheet, rowNum, values);
      sent++;
    }
    return { skipped: false, sent: sent };
  } finally {
    lock.releaseLock();
  }
}

function sendApproverReminder_(rec, sets, days) {
  const isSubmission = rec.status === STATUS.PENDING;
  const stage = isSubmission ? "submission" : "review";
  const round = isSubmission ? 0 : rec.round;
  const recipients = sets.primary.concat(sets.backup);

  recipients.forEach((ap) => {
    const isBackup = isInList_(ap.email, sets.backup);
    sendEmail_(ap.email,
      `Pengingat: ${isSubmission ? "persetujuan manuskrip" : "verifikasi hasil review"} ${rec.id}`, {
        preheader: `Sudah ${days} hari menunggu keputusan koordinator`,
        badge: { text: "PENGINGAT", color: C.orange },
        title: isSubmission ? "Manuskrip masih menunggu persetujuan" : "Hasil review masih menunggu verifikasi",
        greeting: `Yth. <b>${esc_(ap.name || "Koordinator")}</b>,`,
        paragraphs: [
          `Manuskrip berikut sudah <b>${days} hari</b> menunggu keputusan koordinator.` +
          (isBackup ? " Anda menerima email ini sebagai koordinator cadangan, silakan ambil keputusan jika koordinator utama berhalangan." : "")
        ],
        rows: [
          ["Kode pelacakan", rec.id],
          ["Judul", rec.title],
          ["Penulis", `${rec.authorName} (${rec.affiliation})`],
          ["Bidang", `${rec.domain}, ${rec.studyField}`]
        ].concat(isSubmission ? [] : [["Reviewer", rec.reviewerName], ["Keputusan reviewer", VERDICT_LABEL[rec.verdict] || VERDICT_LABEL.layak]]),
        buttons: [
          { label: "Setujui", url: decisionUrl_(rec.id, stage, round, "approve"), color: C.green },
          { label: "Tolak", url: decisionUrl_(rec.id, stage, round, "reject"), color: C.red }
        ],
        buttonNote: "Tombol akan membuka halaman konfirmasi. Penolakan wajib disertai alasan."
      });
  });
}

function sendReviewerReminder_(rec, reviewers, days) {
  if (!reviewers.length) return;
  const overdue = rec.deadline && rec.deadline.getTime() < Date.now();
  const what = rec.status === STATUS.REVISE
    ? "perbaikan hasil review yang diminta koordinator"
    : rec.status === STATUS.QUEUE ? "review manuskrip yang belum dimulai" : "review manuskrip";
  reviewers.forEach((rv) => {
    sendEmail_(rv.email, `Pengingat: ${what} ${rec.id}`, {
      preheader: overdue ? "Tenggat review sudah lewat" : `Tenggat review ${fmtDate_(rec.deadline)}`,
      badge: { text: overdue ? "LEWAT TENGGAT" : "PENGINGAT", color: overdue ? C.red : C.orange },
      title: "Pengingat review manuskrip",
      greeting: `Yth. <b>${esc_(rv.name || "Reviewer")}</b>,`,
      paragraphs: [`Ini pengingat untuk ${what}. Status naskah sudah ${days} hari tidak berubah.`],
      rows: [
        ["Kode pelacakan", rec.id],
        ["Judul", rec.title],
        ["Bidang", `${rec.domain}, ${rec.studyField}`],
        ["Status", rec.status],
        ["Tenggat", deadlineText_(rec.deadline) || "-"]
      ],
      blocks: rec.status === STATUS.REVISE && rec.coordNote
        ? [{ title: "Catatan koordinator", html: multiline_(rec.coordNote), text: rec.coordNote, accent: C.orange }]
        : [],
      buttons: [{ label: "Buka Portal Reviewer", url: SITE_URL, color: C.navy }]
    });
  });
}

/**
 * ============================================================================
 * ENDPOINT POST: Submit, Login, Mulai Review, Kirim Hasil, Unggah Revisi Penulis
 * ============================================================================
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;

    // ------------------------------------------------------------------------
    // AKSI 1: PENULIS MENGUNGGAH MANUSKRIP BARU (PUBLIK)
    // ------------------------------------------------------------------------
    if (action === "submit") {
      const sheet = getManuscriptSheet_();
      const existingData = sheet.getDataRange().getValues();

      // Nomor berikutnya = nomor terbesar yang sudah ada + 1, agar kode tidak
      // pernah dobel walaupun ada baris yang dihapus dari Sheet.
      let maxNum = 1100;
      for (let i = 1; i < existingData.length; i++) {
        const m = String(existingData[i][0] || "").match(/-(\d+)$/);
        if (m) maxNum = Math.max(maxNum, Number(m[1]));
      }
      const nextNum = maxNum + 1;
      const yearStr = new Date().getFullYear();
      const trackingId = `AQM-${yearStr}-${nextNum}`;

      let activeQueueCount = 0;
      for (let i = 1; i < existingData.length; i++) {
        const st = String(existingData[i][COL.STATUS - 1]);
        if (existingData[i][0] && st !== STATUS.DONE && st !== STATUS.REJECTED) {
          activeQueueCount++;
        }
      }
      const queueNumber = activeQueueCount + 1;

      const monthFolderName = payload.monthFolder || "November 2026";
      const targetFolder = getOrCreateMonthFolder_(monthFolderName);
      const decodedBytes = Utilities.base64Decode(payload.fileBase64);
      const cleanFileName = `[${trackingId}]_ASLI_${payload.originalFileName}`;
      const pdfBlob = Utilities.newBlob(decodedBytes, "application/pdf", cleanFileName);
      const savedFile = targetFolder.createFile(pdfBlob);

      savedFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      const fileId = savedFile.getId();
      const downloadUrl = `https://drive.google.com/uc?export=download&id=${fileId}`;

      // Tanggal dibuat server agar formatnya seragam (tidak ikut bahasa browser penulis)
      const dateStr = fmtDateId_(new Date());
      const affiliation = payload.affiliation || "Peneliti Independen";

      sheet.appendRow([
        trackingId,                         // A: ID_Tracking
        dateStr,                            // B: Tanggal_Submit
        monthFolderName,                    // C: Bulan_Folder
        payload.authorName,                 // D: Nama_Penulis
        payload.authorEmail,                // E: Email_Penulis
        affiliation,                        // F: Afiliasi
        payload.domain,                     // G: Jurusan
        payload.studyField,                 // H: Bidang_Kajian
        payload.title,                      // I: Judul_Naskah
        payload.originalFileName,           // J: Nama_File_Asli
        fileId,                             // K: File_ID_Asli
        downloadUrl,                        // L: Link_PDF_Asli
        STATUS.PENDING,                     // M: Status
        1,                                  // N: Progress_Step
        "Menunggu Persetujuan Koordinator", // O: Nama_Reviewer
        "",                                 // P: Nama_File_Revisi
        "",                                 // Q: Link_PDF_Revisi
        "",                                 // R: Catatan_Reviewer
        "[]",                               // S: Rekomendasi_Jurnal_JSON
        new Date(),                         // T: Waktu_Status
        "",                                 // U: Tenggat_Review
        "",                                 // V: Email_Reviewer
        "",                                 // W: Catatan_Koordinator
        0,                                  // X: Putaran_Review
        "",                                 // Y: Pengingat_Terakhir
        "",                                 // Z: Keputusan_Reviewer
        `[${fmtDateTime_(new Date())}] Naskah diterima`  // AA: Riwayat
      ]);

      const rec = {
        id: trackingId,
        date: dateStr,
        authorName: payload.authorName,
        authorEmail: payload.authorEmail,
        affiliation: affiliation,
        domain: payload.domain,
        studyField: payload.studyField,
        title: payload.title,
        originalFileName: payload.originalFileName,
        originalFileId: fileId
      };
      const baseRows = [
        ["Kode pelacakan", trackingId],
        ["Judul", rec.title],
        ["Penulis", `${rec.authorName} (${affiliation})`],
        ["Email penulis", rec.authorEmail],
        ["Bidang", `${rec.domain}, ${rec.studyField}`],
        ["Nama file", rec.originalFileName]
      ];

      // 1) TANDA TERIMA KE PENULIS
      sendEmail_(rec.authorEmail, `Tanda terima manuskrip ${trackingId}`, {
        preheader: `Manuskrip Anda sudah kami terima dengan kode ${trackingId}`,
        badge: { text: "DITERIMA", color: C.blue },
        title: "Manuskrip Anda sudah kami terima",
        greeting: `Yth. <b>${esc_(rec.authorName)}</b>,`,
        paragraphs: ["Terima kasih telah mengajukan manuskrip ilmiah ke Clinic Manuscript FPIK Unpad. Naskah Anda akan diperiksa koordinator terlebih dahulu sebelum diteruskan ke reviewer sesuai bidang kajian."],
        rows: [
          ["Kode pelacakan", trackingId],
          ["Urutan antrean", `#${queueNumber}`],
          ["Bidang", `${rec.domain}, ${rec.studyField}`],
          ["Judul", rec.title],
          ["Nama file", rec.originalFileName]
        ],
        buttons: [{ label: "Pantau Progres di Website", url: trackerUrl_(trackingId), color: C.navy }],
        footnote: "Simpan kode pelacakan di atas untuk memantau progres melalui menu Tracker di website."
      });

      // 2) PERMINTAAN PERSETUJUAN KE KOORDINATOR UTAMA (PAK TORA) DAN TORGAS
      //    Keduanya mendapat tombol Setujui/Tolak. Keputusan yang masuk lebih
      //    dulu yang berlaku; tombol milik yang lain otomatis tidak berlaku lagi.
      const accounts = getAccountsList_();
      const sets = getApproverSets_(accounts);
      const viewUrl = driveViewUrl_(fileId);
      const submitApprovers = sets.primary.slice();
      if (!isInList_(EMAIL_TORGAS, submitApprovers)) {
        submitApprovers.push({ name: "Torgas Blue Energy", email: EMAIL_TORGAS });
      }
      submitApprovers.forEach((ap) => {
        sendEmail_(ap.email, `Persetujuan diperlukan: manuskrip baru ${trackingId}`, {
          preheader: `${rec.authorName} mengajukan manuskrip bidang ${rec.studyField}`,
          badge: { text: "MENUNGGU PERSETUJUAN", color: C.orange },
          title: "Manuskrip baru menunggu persetujuan Anda",
          greeting: `Yth. <b>${esc_(ap.name || "Koordinator")}</b>,`,
          paragraphs: ["Ada pengajuan manuskrip baru. Mohon periksa lalu pilih Setujui untuk meneruskan naskah ke reviewer bidang terkait, atau Tolak dengan alasan jika naskah belum layak diproses.",
            "Email ini dikirim ke Pak Tora dan Torgas. Keputusan yang masuk lebih dulu yang berlaku."],
          rows: baseRows.concat([["Antrean", `#${queueNumber}`]]),
          blocks: viewUrl ? [{ title: "File manuskrip", html: `<a href="${viewUrl}" style="color:${C.blue};font-weight:700">Buka PDF manuskrip di Google Drive</a>`, text: viewUrl }] : [],
          buttons: [
            { label: "Setujui", url: decisionUrl_(trackingId, "submission", 0, "approve"), color: C.green },
            { label: "Tolak", url: decisionUrl_(trackingId, "submission", 0, "reject"), color: C.red }
          ],
          buttonNote: `Tombol akan membuka halaman konfirmasi. Penolakan wajib disertai alasan. Jika belum ada keputusan dalam ${REMINDER_DAYS} hari, pengingat dikirim ke Anda dan koordinator cadangan.`
        });
      });

      return createJsonResponse_({
        success: true,
        queueNumber: queueNumber,
        manuscript: {
          id: trackingId,
          date: dateStr,
          monthFolder: monthFolderName,
          authorName: payload.authorName,
          authorEmail: payload.authorEmail,
          affiliation: affiliation,
          domain: payload.domain,
          studyField: payload.studyField,
          title: payload.title,
          originalFileName: payload.originalFileName,
          status: STATUS.PENDING,
          progressStep: 1,
          reviewerName: "Menunggu Persetujuan Koordinator",
          revisedFileName: "",
          reviewNotes: "",
          recommendedJournals: []
        }
      });
    }

    // ------------------------------------------------------------------------
    // AKSI 2: LOGIN ADMIN BESAR / REVIEWER BIDANG (VALIDASI SERVER-SIDE)
    // ------------------------------------------------------------------------
    if (action === "login") {
      const inputEmail = String(payload.email || "").trim().toLowerCase();
      const inputPin = String(payload.pin || "").trim();

      const accounts = getAccountsList_();
      const matched = accounts.find(
        (acc) => acc.email.toLowerCase() === inputEmail && acc.pin === inputPin
      );

      if (!matched) {
        return createJsonResponse_({
          success: false,
          message: "Akses ditolak. Email atau PIN tidak terdaftar dalam daftar akun resmi."
        });
      }

      const data = getManuscriptSheet_().getDataRange().getValues();
      const allowedManuscripts = [];
      const isAdmin = matched.role === "admin" || matched.role === "cadangan";

      for (let i = 1; i < data.length; i++) {
        if (!data[i][0]) continue;
        const m = mapRowToManuscript_(data[i], true);

        if (isAdmin) {
          allowedManuscripts.push(m);
        } else if (
          m.status !== STATUS.PENDING &&
          m.status !== STATUS.REJECTED &&
          m.domain.toLowerCase() === matched.specialty.toLowerCase() &&
          m.studyField.toLowerCase() === matched.expertise.toLowerCase()
        ) {
          allowedManuscripts.push(m);
        }
      }

      const safeProfile = {
        slot: matched.slot,
        role: isAdmin ? "admin" : matched.role,
        roleLabel: isAdmin ? "Admin Besar" : "Reviewer Bidang",
        name: matched.name,
        email: matched.email,
        specialty: matched.specialty,
        expertise: matched.expertise
      };

      return createJsonResponse_({
        success: true,
        reviewer: safeProfile,
        manuscripts: allowedManuscripts
      });
    }

    // ------------------------------------------------------------------------
    // AKSI 3: TANDAI NASKAH SEDANG DIREVIEW
    // ------------------------------------------------------------------------
    if (action === "startReview") {
      const sheet = getManuscriptSheet_();
      const found = findRow_(sheet, payload.id);
      if (found) {
        const rec = rowToRecord_(found.row);
        const auth = authReviewerAction_(payload, rec);
        if (!auth.ok) return createJsonResponse_({ success: false, message: auth.message });
        payload.reviewerName = auth.account.name;
        payload.reviewerEmail = auth.account.email;
        if (rec.status === STATUS.QUEUE) {
          const extra = {};
          extra[COL.REVIEWER] = payload.reviewerName;
          if (payload.reviewerEmail) extra[COL.REVIEWER_EMAIL] = payload.reviewerEmail;
          updateStatus_(sheet, found.rowNum, rec, STATUS.REVIEW, extra, `Review dimulai oleh ${payload.reviewerName}`);
        }
      }
      return createJsonResponse_({ success: true });
    }

    // ------------------------------------------------------------------------
    // AKSI 4: REVIEWER MENGIRIM HASIL KOREKSI & REKOMENDASI JURNAL
    // Hasil diverifikasi koordinator dulu sebelum dikirim ke penulis.
    // ------------------------------------------------------------------------
    if (action === "completeReview") {
      const sheet = getManuscriptSheet_();
      const found = findRow_(sheet, payload.id);

      if (!found) {
        return createJsonResponse_({ success: false, message: "Kode manuskrip tidak ditemukan di database." });
      }

      const rec = rowToRecord_(found.row);
      const auth = authReviewerAction_(payload, rec);
      if (!auth.ok) return createJsonResponse_({ success: false, message: auth.message });
      payload.reviewerName = auth.account.name;
      payload.reviewerEmail = auth.account.email;
      const currentStatus = rec.status;
      const allowed = [STATUS.QUEUE, STATUS.REVIEW, STATUS.REVISE];
      if (allowed.indexOf(currentStatus) === -1) {
        const msg = currentStatus === STATUS.VERIFY
          ? "Hasil review naskah ini sedang menunggu verifikasi koordinator."
          : currentStatus === STATUS.DONE
            ? "Naskah ini sudah selesai dan hasilnya sudah dikirim ke penulis."
            : currentStatus === STATUS.AUTHOR
              ? "Naskah ini sedang menunggu revisi dari penulis."
              : `Naskah ini belum bisa direview (status: ${currentStatus}).`;
        return createJsonResponse_({ success: false, message: msg });
      }

      const targetRowNum = found.rowNum;
      const monthFolderName = rec.monthFolder || "November 2026";
      const reviewerName = String(payload.reviewerName || "Tim Reviewer FPIK Unpad");
      const reviewNotes = String(payload.reviewNotes || "Naskah telah dikoreksi sesuai kaidah penulisan ilmiah. Silakan periksa catatan langsung pada file PDF terlampir.");
      const journals = Array.isArray(payload.recommendedJournals) ? payload.recommendedJournals : [];
      const verdict = payload.verdict === "revisi" ? "revisi" : "layak";

      let revisedFileName = payload.revisedFileName || `REVISED_${rec.id}.pdf`;
      let revisedDownloadUrl = rec.revisedFileUrl;
      let revisedFileId = driveIdFromUrl_(rec.revisedFileUrl);

      if (payload.revisedFileBase64) {
        const targetFolder = getOrCreateMonthFolder_(monthFolderName);
        const decodedBytes = Utilities.base64Decode(payload.revisedFileBase64);
        const driveRevisedName = `[${rec.id}]_REVISI_${revisedFileName}`;
        const revisedBlob = Utilities.newBlob(decodedBytes, "application/pdf", driveRevisedName);
        const savedRevised = targetFolder.createFile(revisedBlob);
        savedRevised.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        revisedFileId = savedRevised.getId();
        revisedDownloadUrl = `https://drive.google.com/uc?export=download&id=${revisedFileId}`;
        revisedFileName = driveRevisedName;
      }

      const accounts = getAccountsList_();
      const reviewerAcc = accounts.find((a) => payload.reviewerEmail && a.email.toLowerCase() === String(payload.reviewerEmail).toLowerCase())
        || accounts.find((a) => a.name.toLowerCase() === reviewerName.toLowerCase());

      const round = rec.round + 1;
      const wasRevision = currentStatus === STATUS.REVISE;
      const prevNote = rec.coordNote;

      const extra = {};
      extra[COL.REVIEWER] = reviewerName;
      extra[COL.REVNAME] = revisedFileName;
      extra[COL.REVURL] = revisedDownloadUrl;
      extra[COL.NOTES] = reviewNotes;
      extra[COL.JOURNALS] = JSON.stringify(journals);
      extra[COL.REVIEWER_EMAIL] = reviewerAcc ? reviewerAcc.email : rec.reviewerEmail;
      extra[COL.COORD_NOTE] = "";
      extra[COL.ROUND] = round;
      extra[COL.VERDICT] = verdict;
      updateStatus_(sheet, targetRowNum, rec, STATUS.VERIFY, extra,
        `Hasil review putaran ${round} dikirim oleh ${reviewerName} (${VERDICT_LABEL[verdict]})`);

      // Email verifikasi ke koordinator utama
      const sets = getApproverSets_(accounts);
      const revViewUrl = driveViewUrl_(revisedFileId);
      const origViewUrl = driveViewUrl_(rec.originalFileId);
      const fileLinks = [
        revViewUrl ? `<a href="${revViewUrl}" style="color:${C.blue};font-weight:700">PDF hasil koreksi reviewer</a>` : "",
        origViewUrl ? `<a href="${origViewUrl}" style="color:${C.blue};font-weight:700">PDF naskah penulis</a>` : ""
      ].filter(Boolean).join(" &nbsp;|&nbsp; ");

      const blocks = [];
      if (wasRevision && prevNote) {
        blocks.push({ title: "Alasan penolakan sebelumnya", html: multiline_(prevNote), text: prevNote, accent: C.orange });
      }
      blocks.push({ title: "Catatan reviewer", html: multiline_(reviewNotes), text: reviewNotes });
      blocks.push({ title: "Rekomendasi publikasi", html: journalsHtml_(journals), text: journalsText_(journals), accent: C.sky });
      if (fileLinks) blocks.push({ title: "File", html: fileLinks, text: [revViewUrl, origViewUrl].filter(Boolean).join("\n") });

      sets.primary.forEach((ap) => {
        sendEmail_(ap.email, `Verifikasi hasil review: ${rec.id}${wasRevision ? " (perbaikan)" : ""}`, {
          preheader: `${reviewerName} telah mengirim hasil review ${rec.id}`,
          badge: { text: "MENUNGGU VERIFIKASI", color: C.orange },
          title: wasRevision ? "Hasil review yang sudah diperbaiki menunggu verifikasi" : "Hasil review menunggu verifikasi Anda",
          greeting: `Yth. <b>${esc_(ap.name || "Koordinator")}</b>,`,
          paragraphs: [verdict === "revisi"
            ? "Reviewer telah mengirim hasil telaah dengan keputusan <b>naskah perlu direvisi oleh penulis</b>. Pilih Setujui untuk meneruskan hasil ke penulis (penulis akan diminta mengunggah revisi), atau Tolak dengan alasan agar reviewer memperbaikinya."
            : "Reviewer telah mengirim hasil telaah dan rekomendasi publikasi. Pilih Setujui untuk meneruskan hasil ke penulis, atau Tolak dengan alasan agar reviewer memperbaikinya."],
          rows: [
            ["Kode pelacakan", rec.id],
            ["Judul", rec.title],
            ["Penulis", `${rec.authorName} (${rec.authorEmail})`],
            ["Bidang", `${rec.domain}, ${rec.studyField}`],
            ["Reviewer", reviewerName],
            ["Keputusan reviewer", VERDICT_LABEL[verdict]],
            ["Putaran", `Ke-${round}`]
          ],
          blocks: blocks,
          buttons: [
            { label: "Setujui", url: decisionUrl_(rec.id, "review", round, "approve"), color: C.green },
            { label: "Tolak", url: decisionUrl_(rec.id, "review", round, "reject"), color: C.red }
          ],
          buttonNote: "Tombol akan membuka halaman konfirmasi. Untuk menolak, Anda wajib menuliskan alasan yang akan dikirim ke reviewer."
        });
      });

      return createJsonResponse_({
        success: true,
        status: STATUS.VERIFY,
        progressStep: STEP_BY_STATUS[STATUS.VERIFY],
        revisedFileName: revisedFileName,
        revisedFileUrl: revisedDownloadUrl
      });
    }

    // ------------------------------------------------------------------------
    // AKSI 5: PENULIS MENGUNGGAH NASKAH REVISI DENGAN KODE PELACAKAN YANG SAMA
    // ------------------------------------------------------------------------
    if (action === "resubmit") {
      const sheet = getManuscriptSheet_();
      const found = findRow_(sheet, String(payload.id || "").trim());
      if (!found) {
        return createJsonResponse_({ success: false, message: "Kode pelacakan tidak ditemukan." });
      }
      const rec = rowToRecord_(found.row);
      if (rec.status !== STATUS.AUTHOR) {
        return createJsonResponse_({ success: false, message: "Naskah ini tidak sedang menunggu revisi dari penulis." });
      }
      if (String(payload.email || "").trim().toLowerCase() !== rec.authorEmail.trim().toLowerCase()) {
        return createJsonResponse_({ success: false, message: "Email tidak cocok dengan email saat pengajuan pertama." });
      }
      if (!payload.fileBase64) {
        return createJsonResponse_({ success: false, message: "File PDF naskah revisi belum diunggah." });
      }

      const version = (rec.history.match(/Naskah revisi penulis diunggah/g) || []).length + 2;
      const targetFolder = getOrCreateMonthFolder_(rec.monthFolder || "November 2026");
      const fileName = `[${rec.id}]_REVISI_PENULIS_V${version}_${payload.originalFileName || "naskah.pdf"}`;
      const blob = Utilities.newBlob(Utilities.base64Decode(payload.fileBase64), "application/pdf", fileName);
      const saved = targetFolder.createFile(blob);
      saved.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      const newId = saved.getId();

      const deadline = addDays_(REVIEW_DAYS);
      const extra = {};
      extra[COL.FILENAME] = payload.originalFileName || fileName;
      extra[COL.FILEID] = newId;
      extra[COL.FILEURL] = `https://drive.google.com/uc?export=download&id=${newId}`;
      extra[COL.DEADLINE] = deadline;
      extra[COL.VERDICT] = "";
      extra[COL.COORD_NOTE] = "";
      updateStatus_(sheet, found.rowNum, rec, STATUS.REVIEW, extra,
        `Naskah revisi penulis diunggah (versi ${version}). Versi sebelumnya: ${rec.originalFileUrl}`);

      rec.originalFileId = newId;
      rec.deadline = deadline;
      const accounts = getAccountsList_();
      const reviewers = getAssignedReviewers_(accounts, rec);
      if (reviewers.length) sendReviewerAssignment_(rec, reviewers, true);

      sendEmail_(rec.authorEmail, `Naskah revisi ${rec.id} sudah kami terima`, {
        preheader: `Naskah revisi ${rec.id} sudah diteruskan ke reviewer`,
        badge: { text: "REVISI DITERIMA", color: C.blue },
        title: "Naskah revisi Anda sudah kami terima",
        greeting: `Yth. <b>${esc_(rec.authorName)}</b>,`,
        paragraphs: ["Terima kasih, naskah revisi Anda sudah tersimpan dan diteruskan kembali ke reviewer untuk ditelaah."],
        rows: [
          ["Kode pelacakan", rec.id],
          ["Judul", rec.title],
          ["Versi naskah", `Ke-${version}`],
          ["Target selesai review", fmtDate_(deadline)]
        ],
        buttons: [{ label: "Pantau Progres di Website", url: trackerUrl_(rec.id), color: C.navy }]
      });

      return createJsonResponse_({
        success: true,
        status: STATUS.REVIEW,
        progressStep: STEP_BY_STATUS[STATUS.REVIEW],
        reviewDeadline: deadline.toISOString()
      });
    }

    return createJsonResponse_({ success: false, message: "Aksi tidak dikenali oleh server." });

  } catch (err) {
    return createJsonResponse_({
      success: false,
      message: "Terjadi kesalahan pada server: " + err.toString()
    });
  } finally {
    lock.releaseLock();
  }
}
