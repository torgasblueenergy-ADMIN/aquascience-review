/**
 * ============================================================================
 * BACKEND API | CLINIC MANUSCRIPT FPIK UNPAD x TORGAS BLUE ENERGY
 * Google Drive + Google Sheets + Gmail Automation
 *
 * ALUR NASKAH
 *  1. Penulis submit         -> status "Menunggu Persetujuan"
 *     Email: tanda terima ke penulis, email Setujui/Tolak ke koordinator
 *     (Pak Tora), notifikasi info ke Torgas.
 *  2. Koordinator Setujui    -> status "Dalam Antrean", PDF dikirim ke reviewer bidang.
 *     Koordinator Tolak      -> status "Ditolak", penulis diberi tahu.
 *  3. Reviewer kirim hasil   -> status "Menunggu Verifikasi"
 *     Email Setujui/Tolak ke koordinator.
 *  4. Koordinator Setujui    -> status "Selesai", hasil dikirim ke penulis.
 *     Koordinator Tolak      -> status "Revisi Reviewer" + alasan dikirim ke reviewer.
 *
 * Token tombol email dan catatan alur disimpan di Script Properties,
 * jadi struktur kolom Sheet tidak berubah.
 * ============================================================================
 */

// 1. ID FOLDER DRIVE & SPREADSHEET
const PARENT_FOLDER_ID = "1TssDethDJ43FFY3ftI1y-PuYXnQQig9g";
const SPREADSHEET_ID   = "1CNlEzqUcRUNjzsEKmAlXCw-HKLpoEVvoMF2dWVHXHFg";

// 2. EMAIL SISTEM (TIDAK MENGIRIM KE fpik@unpad.ac.id)
const EMAIL_TORGAS = "torgasblueenergy@gmail.com";

// Email koordinator penyetuju (Pak Tora). Jika dikosongkan, sistem memakai
// semua akun ber-role "admin" di tab Accounts. Jika tidak ada, dipakai EMAIL_TORGAS.
const EMAIL_APPROVER = "";

// 3. IDENTITAS PENGIRIM & ALAMAT WEB
const SENDER_NAME = "Clinic Manuscript FPIK Unpad";
const WEB_APP_URL = "https://script.google.com/macros/s/AKfycbzHNzbiKrz7EcXrRau_7ifQZXApXLS2QcreGctpNSCW6h3ZrBIYwPAERQzr4J2mpXOU/exec";
const SITE_URL    = "https://torgasblueenergy-admin.github.io/aquascience-review/";

const SHEET_MANUSCRIPTS = "Manuscripts";
const SHEET_ACCOUNTS    = "Accounts";

const STATUS = {
  PENDING:  "Menunggu Persetujuan",
  QUEUE:    "Dalam Antrean",
  REVIEW:   "Sedang Direview",
  VERIFY:   "Menunggu Verifikasi",
  REVISE:   "Revisi Reviewer",
  DONE:     "Selesai",
  REJECTED: "Ditolak"
};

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

/** Daftar penyetuju (Pak Tora). Mengembalikan [{name, email}] */
function getApprovers_(accounts) {
  if (EMAIL_APPROVER) {
    const acc = (accounts || []).find((a) => a.email.toLowerCase() === EMAIL_APPROVER.toLowerCase());
    return [{ name: acc ? acc.name : "", email: EMAIL_APPROVER }];
  }
  const admins = (accounts || []).filter((a) => a.role === "admin");
  if (admins.length) return admins.map((a) => ({ name: a.name, email: a.email }));
  return [{ name: "", email: EMAIL_TORGAS }];
}

function isApproverEmail_(email, approvers) {
  return approvers.some((a) => a.email.toLowerCase() === String(email).toLowerCase());
}

/** Reviewer yang cocok dengan jurusan dan bidang kajian naskah */
function getFieldReviewers_(accounts, domain, studyField) {
  return accounts.filter((acc) =>
    acc.role === "reviewer" &&
    acc.specialty.toLowerCase() === String(domain).toLowerCase() &&
    acc.expertise.toLowerCase() === String(studyField).toLowerCase()
  );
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

/**
 * ============================================================================
 * CATATAN ALUR (SCRIPT PROPERTIES) & TOKEN TOMBOL EMAIL
 * ============================================================================
 */
function getMeta_(id) {
  const raw = PropertiesService.getScriptProperties().getProperty("META_" + id);
  if (!raw) return {};
  try {
    return JSON.parse(raw) || {};
  } catch (e) {
    return {};
  }
}

function setMeta_(id, meta) {
  PropertiesService.getScriptProperties().setProperty("META_" + id, JSON.stringify(meta));
}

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

/**
 * ============================================================================
 * TEMPLATE EMAIL HTML (gaya kartu notifikasi, palet website)
 * ============================================================================
 * opt = {
 *   preheader, badge: {text, color}, title, greeting, paragraphs: [],
 *   rows: [[label, value]], blocks: [{title, html, text, accent}],
 *   buttons: [{label, url, color}], buttonNote, footnote
 * }
 */
function renderEmailHtml_(opt) {
  const rowsHtml = (opt.rows || []).map(([k, v]) =>
    `<tr><td style="padding:8px 16px 8px 0;color:${C.muted};font-size:13px;white-space:nowrap;vertical-align:top;width:130px">${esc_(k)}</td>` +
    `<td style="padding:8px 0;color:${C.ink};font-size:13px;font-weight:600;line-height:1.5">${esc_(v)}</td></tr>`
  ).join("");

  const blocksHtml = (opt.blocks || []).map((b) =>
    `<div style="margin:18px 0 0;padding:14px 16px;background:${C.soft};border-left:4px solid ${b.accent || C.blue}">` +
    `<div style="font-size:11px;font-weight:700;letter-spacing:1px;text-transform:uppercase;color:${C.navy};margin:0 0 6px">${esc_(b.title)}</div>` +
    `<div style="font-size:13px;color:${C.text};line-height:1.6">${b.html}</div></div>`
  ).join("");

  const buttonsHtml = (opt.buttons || []).length
    ? `<table role="presentation" cellpadding="0" cellspacing="0" style="margin:24px 0 0"><tr>` +
      opt.buttons.map((btn) =>
        `<td style="padding:0 10px 10px 0"><a href="${esc_(btn.url)}" target="_blank" ` +
        `style="display:inline-block;background:${btn.color || C.navy};color:#ffffff;text-decoration:none;font-size:14px;font-weight:700;padding:12px 26px;border-radius:8px">${esc_(btn.label)}</a></td>`
      ).join("") + `</tr></table>` +
      (opt.buttonNote ? `<p style="margin:4px 0 0;font-size:12px;color:${C.muted};line-height:1.5">${esc_(opt.buttonNote)}</p>` : "")
    : "";

  const badgeHtml = opt.badge
    ? `<span style="display:inline-block;margin:0 0 12px;padding:4px 10px;border-radius:999px;font-size:11px;font-weight:700;letter-spacing:.5px;background:${opt.badge.color || C.blue};color:#ffffff">${esc_(opt.badge.text)}</span>`
    : "";

  const parasHtml = (opt.paragraphs || []).map((p) =>
    `<p style="margin:0 0 14px;font-size:14px;color:${C.text};line-height:1.65">${p}</p>`
  ).join("");

  return `<!DOCTYPE html><html lang="id"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${esc_(opt.title)}</title></head>` +
    `<body style="margin:0;padding:0;background:${C.bg}">` +
    `<div style="display:none;max-height:0;overflow:hidden;opacity:0">${esc_(opt.preheader || "")}</div>` +
    `<div style="font-family:Arial,Helvetica,sans-serif;background:${C.bg};padding:24px 12px">` +
    `<div style="max-width:620px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;border:1px solid ${C.line}">` +
      `<div style="background:${C.navy};padding:20px 28px;border-bottom:4px solid ${C.blue}">` +
        `<div style="color:#ffffff;font-size:18px;font-weight:800;letter-spacing:.5px">CLINIC MANUSCRIPT</div>` +
        `<div style="color:${C.sky};font-size:11px;font-weight:700;letter-spacing:2px">FPIK UNPAD x TORGAS BLUE ENERGY</div>` +
      `</div>` +
      `<div style="padding:26px 28px">` +
        badgeHtml +
        `<h2 style="margin:0 0 12px;font-size:19px;color:${C.navy}">${esc_(opt.title)}</h2>` +
        (opt.greeting ? `<p style="margin:0 0 14px;font-size:14px;color:${C.text};line-height:1.6">${opt.greeting}</p>` : "") +
        parasHtml +
        (rowsHtml ? `<table role="presentation" style="width:100%;border-collapse:collapse;border-top:1px solid ${C.line};border-bottom:1px solid ${C.line};margin:6px 0 0">${rowsHtml}</table>` : "") +
        blocksHtml +
        buttonsHtml +
        (opt.footnote ? `<p style="margin:20px 0 0;font-size:12px;color:${C.muted};line-height:1.6">${opt.footnote}</p>` : "") +
      `</div>` +
      `<div style="padding:16px 28px;background:#f8fafc;border-top:1px solid ${C.line};font-size:11px;color:#94a3b8;line-height:1.6">` +
        `Clinic Manuscript FPIK Universitas Padjadjaran bersama Torgas Blue Energy Laboratory<br>` +
        `Pertanyaan: balas email ini atau hubungi ${EMAIL_TORGAS} &nbsp;|&nbsp; <a href="${SITE_URL}" style="color:${C.blue};text-decoration:none">Website Clinic Manuscript</a>` +
      `</div>` +
    `</div></div></body></html>`;
}

function stripTags_(html) {
  return String(html || "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|li|tr)>/gi, "\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function renderEmailText_(opt) {
  const lines = ["CLINIC MANUSCRIPT | FPIK UNPAD x TORGAS BLUE ENERGY", "", opt.title, ""];
  if (opt.greeting) lines.push(stripTags_(opt.greeting), "");
  (opt.paragraphs || []).forEach((p) => lines.push(stripTags_(p), ""));
  (opt.rows || []).forEach(([k, v]) => lines.push(`${k}: ${v}`));
  if ((opt.rows || []).length) lines.push("");
  (opt.blocks || []).forEach((b) => lines.push(String(b.title).toUpperCase(), b.text != null ? b.text : stripTags_(b.html), ""));
  (opt.buttons || []).forEach((btn) => lines.push(`${btn.label}: ${btn.url}`));
  if ((opt.buttons || []).length) lines.push("");
  if (opt.buttonNote) lines.push(opt.buttonNote, "");
  if (opt.footnote) lines.push(stripTags_(opt.footnote), "");
  lines.push("Clinic Manuscript FPIK Universitas Padjadjaran bersama Torgas Blue Energy Laboratory");
  lines.push(`Website: ${SITE_URL}`);
  return lines.join("\n");
}

function sendEmail_(to, subject, opt, attachments) {
  const recipients = Array.isArray(to) ? to.filter(Boolean).join(",") : to;
  if (!recipients) return;
  const mail = {
    to: recipients,
    subject: subject,
    name: SENDER_NAME,
    replyTo: EMAIL_TORGAS,
    body: renderEmailText_(opt),
    htmlBody: renderEmailHtml_(opt)
  };
  if (attachments && attachments.length) mail.attachments = attachments;
  MailApp.sendEmail(mail);
}

function journalsHtml_(journals) {
  if (!journals.length) return "Tidak ada rekomendasi jurnal yang dicantumkan.";
  return journals.map((j, i) =>
    `<div style="margin:0 0 10px"><b>${i + 1}. ${esc_(j.name)}</b> <span style="color:${C.blue};font-weight:700">(${esc_(j.index)})</span><br>` +
    (j.url ? `<a href="${esc_(j.url)}" style="color:${C.blue}">${esc_(j.url)}</a><br>` : "") +
    (j.reason ? `<span style="color:${C.muted}">${esc_(j.reason)}</span>` : "") +
    `</div>`
  ).join("");
}

function journalsText_(journals) {
  if (!journals.length) return "Tidak ada rekomendasi jurnal yang dicantumkan.";
  return journals.map((j, i) => `${i + 1}. ${j.name} (${j.index})\n   ${j.url || "-"}\n   ${j.reason || ""}`).join("\n");
}

function multiline_(s) {
  return esc_(s).replace(/\n/g, "<br>");
}

/**
 * ============================================================================
 * AKSES SHEET
 * ============================================================================
 */
function getManuscriptSheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_MANUSCRIPTS);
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

function rowToRecord_(row) {
  return {
    id: String(row[0]),
    date: String(row[1] || ""),
    monthFolder: String(row[2] || ""),
    authorName: String(row[3] || ""),
    authorEmail: String(row[4] || ""),
    affiliation: String(row[5] || ""),
    domain: String(row[6] || ""),
    studyField: String(row[7] || ""),
    title: String(row[8] || ""),
    originalFileName: String(row[9] || ""),
    originalFileId: String(row[10] || ""),
    status: String(row[12] || ""),
    reviewerName: String(row[14] || ""),
    revisedFileName: String(row[15] || ""),
    revisedFileUrl: String(row[16] || ""),
    reviewNotes: String(row[17] || ""),
    journals: parseJournals_(row[18])
  };
}

function setStatus_(sheet, rowNum, status, step) {
  sheet.getRange(rowNum, 13).setValue(status);
  sheet.getRange(rowNum, 14).setValue(step);
}

function mapRowToManuscript_(row, includeSensitive) {
  const baseData = {
    id: String(row[0] || ""),
    date: String(row[1] || ""),
    monthFolder: String(row[2] || ""),
    authorName: String(row[3] || ""),
    domain: String(row[6] || ""),
    studyField: String(row[7] || ""),
    status: String(row[12] || STATUS.QUEUE),
    progressStep: Number(row[13]) || 2,
    reviewerName: String(row[14] || "Menunggu Penugasan Reviewer"),
    reviewNotes: String(row[17] || ""),
    recommendedJournals: parseJournals_(row[18])
  };

  if (includeSensitive) {
    baseData.authorEmail = String(row[4] || "");
    baseData.affiliation = String(row[5] || "");
    baseData.title = String(row[8] || "");
    baseData.originalFileName = String(row[9] || "");
    baseData.originalFileId = String(row[10] || "");
    baseData.originalFileUrl = String(row[11] || "");
    baseData.revisedFileName = String(row[15] || "");
    baseData.revisedFileUrl = String(row[16] || "");
    if (baseData.status === STATUS.REVISE || baseData.status === STATUS.REJECTED) {
      baseData.approvalNote = String(getMeta_(baseData.id).note || "");
    }
  }

  return baseData;
}

/**
 * ============================================================================
 * ENDPOINT GET
 *  - tanpa parameter: data antrean publik (JSON) untuk website
 *  - ?page=keputusan: halaman Setujui/Tolak untuk koordinator
 * ============================================================================
 */
function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.page === "keputusan") {
    return renderDecisionPage_(params);
  }

  try {
    const sheet = getManuscriptSheet_();
    const data = sheet.getDataRange().getValues();
    const publicList = [];

    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      publicList.push(mapRowToManuscript_(data[i], false));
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
 * Membuka link saja tidak mengubah apa pun. Keputusan baru tersimpan setelah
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
  if (stage === "review" && (Number(round) || 0) !== (Number(getMeta_(id).round) || 0)) {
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
  let body = "";

  if (!check.ok) {
    body = `<div class="card"><div class="head"><div class="brand">CLINIC MANUSCRIPT</div><div class="sub">FPIK UNPAD x TORGAS BLUE ENERGY</div></div>` +
      `<div class="pad"><h2>${esc_(stageLabel)}</h2><div class="info">${esc_(check.message)}</div>` +
      `<p class="muted">Halaman ini boleh ditutup.</p></div></div>`;
  } else {
    const r = check.rec;
    const rows = [
      ["Kode", r.id],
      ["Judul", r.title],
      ["Penulis", `${r.authorName} (${r.affiliation})`],
      ["Bidang", `${r.domain}, ${r.studyField}`]
    ];
    if (stage === "review") rows.push(["Reviewer", r.reviewerName]);

    let detail = "";
    const origUrl = driveViewUrl_(r.originalFileId);
    if (stage === "submission") {
      detail = origUrl ? `<p><a class="link" href="${esc_(origUrl)}" target="_blank">Buka PDF manuskrip asli</a></p>` : "";
    } else {
      const revUrl = driveViewUrl_(driveIdFromUrl_(r.revisedFileUrl));
      detail =
        `<div class="block"><div class="bt">Catatan reviewer</div>${multiline_(r.reviewNotes || "-")}</div>` +
        `<div class="block"><div class="bt">Rekomendasi publikasi</div>${journalsHtml_(r.journals)}</div>` +
        `<p>` +
        (revUrl ? `<a class="link" href="${esc_(revUrl)}" target="_blank">Buka PDF hasil koreksi reviewer</a> &nbsp; ` : "") +
        (origUrl ? `<a class="link" href="${esc_(origUrl)}" target="_blank">Buka PDF asli</a>` : "") +
        `</p>`;
    }

    const reasonRequired = stage === "review";
    const rejectHint = stage === "review"
      ? "Alasan penolakan wajib diisi. Alasan ini dikirim ke reviewer agar hasil review diperbaiki."
      : "Alasan akan disampaikan kepada penulis (opsional, tetapi disarankan).";
    const approveHint = stage === "review"
      ? "Jika disetujui, file koreksi dan rekomendasi jurnal langsung dikirim ke email penulis."
      : "Jika disetujui, manuskrip langsung dikirim ke reviewer sesuai bidang kajiannya.";

    body =
      `<div class="card"><div class="head"><div class="brand">CLINIC MANUSCRIPT</div><div class="sub">FPIK UNPAD x TORGAS BLUE ENERGY</div></div>` +
      `<div class="pad" id="main"><h2>${esc_(stageLabel)}</h2>` +
      `<table>${rows.map(([k, v]) => `<tr><td class="k">${esc_(k)}</td><td class="v">${esc_(v)}</td></tr>`).join("")}</table>` +
      detail +
      `<div class="tabs"><button type="button" id="tabA" onclick="pick('approve')">Setujui</button><button type="button" id="tabR" onclick="pick('reject')">Tolak</button></div>` +
      `<div id="paneA"><p class="muted">${esc_(approveHint)}</p><button class="go green" id="btnA" onclick="send('approve')">Ya, setujui</button></div>` +
      `<div id="paneR"><label for="reason">Alasan penolakan${reasonRequired ? " (wajib)" : ""}</label>` +
      `<textarea id="reason" rows="5" placeholder="Tuliskan alasan penolakan..."></textarea>` +
      `<p class="muted">${esc_(rejectHint)}</p><button class="go red" id="btnR" onclick="send('reject')">Kirim penolakan</button></div>` +
      `<div id="msg"></div></div></div>` +
      `<script>
        var REQ = ${JSON.stringify({ id: r.id, stage: stage, round: round, token: String(p.t || ""), reasonRequired: reasonRequired })};
        function pick(d){
          document.getElementById('paneA').style.display = d==='approve'?'block':'none';
          document.getElementById('paneR').style.display = d==='reject'?'block':'none';
          document.getElementById('tabA').className = d==='approve'?'on':'';
          document.getElementById('tabR').className = d==='reject'?'on':'';
        }
        function show(html, cls){ var m=document.getElementById('msg'); m.className=cls; m.innerHTML=html; }
        function send(d){
          var reason = document.getElementById('reason').value.trim();
          if (d==='reject' && REQ.reasonRequired && !reason){ show('Mohon isi alasan penolakan terlebih dahulu.','err'); return; }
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
    `td{padding:8px 0;font-size:13px;vertical-align:top}.k{color:${C.muted};width:90px;padding-right:12px}.v{color:${C.ink};font-weight:600}` +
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

    if (req.stage === "review" && decision === "reject" && !reason) {
      return { ok: false, message: "Alasan penolakan wajib diisi." };
    }

    const { sheet, rowNum, rec } = check;
    const accounts = getAccountsList_();
    const meta = getMeta_(rec.id);
    const now = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd MMM yyyy HH:mm");
    meta.history = (meta.history || []).slice(-20);
    meta.history.push({ at: now, stage: req.stage, decision: decision, reason: reason });

    // ---------------- TAHAP 1: PERSETUJUAN MANUSKRIP BARU ----------------
    if (req.stage === "submission") {
      if (decision === "approve") {
        setStatus_(sheet, rowNum, STATUS.QUEUE, 2);
        sheet.getRange(rowNum, 15).setValue("Menunggu Penugasan Reviewer");
        meta.note = "";
        setMeta_(rec.id, meta);

        const reviewers = getFieldReviewers_(accounts, rec.domain, rec.studyField);
        if (!reviewers.length) {
          return {
            ok: true,
            message: `Manuskrip ${esc_(rec.id)} disetujui, tetapi belum ada reviewer terdaftar untuk bidang ${esc_(rec.domain)}, ${esc_(rec.studyField)}. Tambahkan reviewer di tab Accounts, naskah tetap tersedia di Portal Reviewer.`
          };
        }
        sendReviewerAssignment_(rec, reviewers);
        return {
          ok: true,
          message: `Manuskrip ${esc_(rec.id)} disetujui dan sudah dikirim ke ${reviewers.length} reviewer bidang ${esc_(rec.studyField)}.`
        };
      }

      setStatus_(sheet, rowNum, STATUS.REJECTED, 1);
      sheet.getRange(rowNum, 15).setValue("-");
      meta.note = reason;
      setMeta_(rec.id, meta);

      const opt = {
        preheader: `Informasi pengajuan manuskrip ${rec.id}`,
        badge: { text: "TIDAK DAPAT DIPROSES", color: C.orange },
        title: "Pengajuan manuskrip belum dapat diproses",
        greeting: `Yth. <b>${esc_(rec.authorName)}</b>,`,
        paragraphs: [
          "Terima kasih telah mengajukan manuskrip ke Clinic Manuscript FPIK Unpad. Setelah pemeriksaan awal oleh koordinator, pengajuan berikut belum dapat kami lanjutkan ke tahap review."
        ],
        rows: [["Kode pelacakan", rec.id], ["Judul", rec.title], ["Bidang", `${rec.domain}, ${rec.studyField}`]],
        blocks: reason ? [{ title: "Catatan koordinator", html: multiline_(reason), text: reason, accent: C.orange }] : [],
        footnote: "Anda dapat memperbaiki naskah lalu mengajukannya kembali melalui website. Silakan balas email ini jika ada pertanyaan."
      };
      sendEmail_(rec.authorEmail, `Informasi pengajuan manuskrip ${rec.id}`, opt);
      return { ok: true, message: `Manuskrip ${esc_(rec.id)} ditolak. Penulis sudah diberi tahu melalui email.` };
    }

    // ---------------- TAHAP 2: VERIFIKASI HASIL REVIEW ----------------
    if (decision === "approve") {
      setStatus_(sheet, rowNum, STATUS.DONE, 4);
      meta.note = "";
      setMeta_(rec.id, meta);
      sendFinalResultToAuthor_(rec);

      const approvers = getApprovers_(accounts);
      if (!isApproverEmail_(EMAIL_TORGAS, approvers)) {
        sendEmail_(EMAIL_TORGAS, `Review selesai dan terkirim ke penulis: ${rec.id}`, {
          preheader: `Hasil review ${rec.id} sudah dikirim ke penulis`,
          badge: { text: "SELESAI", color: C.green },
          title: "Hasil review sudah dikirim ke penulis",
          paragraphs: ["Koordinator telah menyetujui hasil review berikut, dan file koreksi beserta rekomendasi jurnal sudah dikirim ke email penulis."],
          rows: [
            ["Kode pelacakan", rec.id],
            ["Penulis", `${rec.authorName} (${rec.authorEmail})`],
            ["Bidang", `${rec.domain}, ${rec.studyField}`],
            ["Judul", rec.title],
            ["Reviewer", rec.reviewerName]
          ],
          blocks: [{ title: "Rekomendasi jurnal", html: journalsHtml_(rec.journals), text: journalsText_(rec.journals) }]
        });
      }
      return { ok: true, message: `Hasil review ${esc_(rec.id)} disetujui dan sudah dikirim ke email penulis (${esc_(rec.authorEmail)}).` };
    }

    setStatus_(sheet, rowNum, STATUS.REVISE, 3);
    meta.note = reason;
    setMeta_(rec.id, meta);

    let reviewerEmails = meta.reviewerEmail ? [meta.reviewerEmail] : [];
    if (!reviewerEmails.length) {
      const byName = accounts.filter((a) => a.name.toLowerCase() === rec.reviewerName.toLowerCase());
      const pool = byName.length ? byName : getFieldReviewers_(accounts, rec.domain, rec.studyField);
      reviewerEmails = pool.map((a) => a.email);
    }

    sendEmail_(reviewerEmails, `Hasil review ${rec.id} perlu diperbaiki`, {
      preheader: `Koordinator meminta perbaikan hasil review ${rec.id}`,
      badge: { text: "PERLU REVISI", color: C.orange },
      title: "Hasil review perlu diperbaiki",
      greeting: `Yth. <b>${esc_(rec.reviewerName || "Reviewer")}</b>,`,
      paragraphs: ["Koordinator telah memeriksa hasil review Anda dan meminta beberapa perbaikan sebelum hasil dikirim ke penulis."],
      rows: [["Kode pelacakan", rec.id], ["Judul", rec.title], ["Bidang", `${rec.domain}, ${rec.studyField}`]],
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

/** Kirim naskah yang sudah disetujui ke reviewer sesuai bidang */
function sendReviewerAssignment_(rec, reviewers) {
  let attachments = [];
  try {
    if (rec.originalFileId) attachments = [DriveApp.getFileById(rec.originalFileId).getBlob()];
  } catch (e) {
    attachments = [];
  }
  const viewUrl = driveViewUrl_(rec.originalFileId);

  reviewers.forEach((rv) => {
    sendEmail_(rv.email, `Manuskrip untuk direview: ${rec.id} (${rec.studyField})`, {
      preheader: `Manuskrip baru bidang ${rec.studyField} siap direview`,
      badge: { text: "TUGAS REVIEW", color: C.blue },
      title: "Manuskrip baru siap direview",
      greeting: `Yth. <b>${esc_(rv.name || "Reviewer")}</b>,`,
      paragraphs: ["Koordinator telah menyetujui manuskrip berikut untuk ditelaah sesuai bidang kajian Anda. File PDF manuskrip terlampir pada email ini."],
      rows: [
        ["Kode pelacakan", rec.id],
        ["Judul", rec.title],
        ["Penulis", `${rec.authorName} (${rec.affiliation})`],
        ["Bidang", `${rec.domain}, ${rec.studyField}`],
        ["Tanggal masuk", rec.date]
      ],
      buttons: [
        { label: "Buka Portal Reviewer", url: SITE_URL, color: C.navy }
      ].concat(viewUrl ? [{ label: "Lihat PDF di Drive", url: viewUrl, color: C.blue }] : []),
      footnote: "Setelah selesai, unggah file koreksi dan rekomendasi publikasi melalui Portal Reviewer. Hasil Anda akan diverifikasi koordinator sebelum dikirim ke penulis."
    }, attachments);
  });
}

/** Kirim hasil akhir (PDF koreksi + rekomendasi jurnal) ke penulis */
function sendFinalResultToAuthor_(rec) {
  let attachments = [];
  const revisedId = driveIdFromUrl_(rec.revisedFileUrl);
  try {
    if (revisedId) attachments = [DriveApp.getFileById(revisedId).getBlob()];
  } catch (e) {
    attachments = [];
  }

  sendEmail_(rec.authorEmail, `Hasil review manuskrip ${rec.id} dan rekomendasi jurnal`, {
    preheader: `Hasil review manuskrip ${rec.id} sudah tersedia`,
    badge: { text: "REVIEW SELESAI", color: C.green },
    title: "Hasil review manuskrip Anda",
    greeting: `Yth. <b>${esc_(rec.authorName)}</b>,`,
    paragraphs: ["Proses penelaahan manuskrip Anda di Clinic Manuscript FPIK Unpad telah selesai dan sudah diverifikasi koordinator. File PDF hasil koreksi terlampir pada email ini."],
    rows: [
      ["Kode pelacakan", rec.id],
      ["Judul", rec.title],
      ["Bidang", `${rec.domain}, ${rec.studyField}`],
      ["Reviewer", rec.reviewerName]
    ],
    blocks: [
      { title: "Catatan reviewer", html: multiline_(rec.reviewNotes || "-"), text: rec.reviewNotes || "-" },
      { title: "Rekomendasi jurnal tujuan", html: journalsHtml_(rec.journals), text: journalsText_(rec.journals), accent: C.sky }
    ],
    footnote: "Silakan perbaiki naskah sesuai masukan reviewer, lalu ajukan ke salah satu jurnal rekomendasi di atas. Semoga sukses dengan publikasi Anda."
  }, attachments);
}

/**
 * ============================================================================
 * ENDPOINT POST: Submit Manuskrip, Login, Mulai Review, & Kirim Hasil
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

      const totalExisting = Math.max(0, existingData.length - 1);
      const nextNum = 1101 + totalExisting;
      const yearStr = new Date().getFullYear();
      const trackingId = `AQM-${yearStr}-${nextNum}`;

      let activeQueueCount = 0;
      for (let i = 1; i < existingData.length; i++) {
        const st = String(existingData[i][12]);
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

      const dateStr = payload.date || Utilities.formatDate(new Date(), "Asia/Jakarta", "dd MMM yyyy");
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
        "[]"                                // S: Rekomendasi_Jurnal_JSON
      ]);
      setMeta_(trackingId, { round: 0, history: [] });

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
        buttons: [{ label: "Pantau Progres di Website", url: SITE_URL, color: C.navy }],
        footnote: "Simpan kode pelacakan di atas untuk memantau progres melalui menu Tracker di website."
      });

      // 2) PERMINTAAN PERSETUJUAN KE KOORDINATOR (PAK TORA)
      const accounts = getAccountsList_();
      const approvers = getApprovers_(accounts);
      const viewUrl = driveViewUrl_(fileId);
      approvers.forEach((ap) => {
        sendEmail_(ap.email, `Persetujuan diperlukan: manuskrip baru ${trackingId}`, {
          preheader: `${rec.authorName} mengajukan manuskrip bidang ${rec.studyField}`,
          badge: { text: "MENUNGGU PERSETUJUAN", color: C.orange },
          title: "Manuskrip baru menunggu persetujuan Anda",
          greeting: `Yth. <b>${esc_(ap.name || "Koordinator")}</b>,`,
          paragraphs: ["Ada pengajuan manuskrip baru. Mohon periksa dan pilih Setujui untuk meneruskan naskah ke reviewer bidang terkait, atau Tolak jika naskah belum layak diproses."],
          rows: baseRows.concat([["Antrean", `#${queueNumber}`]]),
          blocks: viewUrl ? [{ title: "File manuskrip", html: `<a href="${viewUrl}" style="color:${C.blue};font-weight:700">Buka PDF manuskrip di Google Drive</a>`, text: viewUrl }] : [],
          buttons: [
            { label: "Setujui", url: decisionUrl_(trackingId, "submission", 0, "approve"), color: C.green },
            { label: "Tolak", url: decisionUrl_(trackingId, "submission", 0, "reject"), color: C.red }
          ],
          buttonNote: "Tombol akan membuka halaman konfirmasi. Keputusan baru tersimpan setelah Anda menekan tombol konfirmasi di halaman tersebut."
        });
      });

      // 3) NOTIFIKASI INFO KE TORGAS (jika Torgas bukan penyetuju)
      if (!isApproverEmail_(EMAIL_TORGAS, approvers)) {
        sendEmail_(EMAIL_TORGAS, `Manuskrip baru masuk: ${trackingId}`, {
          preheader: `${rec.authorName} mengajukan manuskrip bidang ${rec.studyField}`,
          badge: { text: "NASKAH BARU", color: C.blue },
          title: "Ada manuskrip baru yang masuk",
          paragraphs: ["Pengajuan berikut sudah tersimpan dan sedang menunggu persetujuan koordinator."],
          rows: baseRows.concat([["Antrean", `#${queueNumber}`], ["Folder arsip", monthFolderName]])
        });
      }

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

      for (let i = 1; i < data.length; i++) {
        if (!data[i][0]) continue;
        const m = mapRowToManuscript_(data[i], true);

        if (matched.role === "admin") {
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
        role: matched.role,
        roleLabel: matched.role === "admin" ? "Admin Besar" : "Reviewer Bidang",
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
    // AKSI 3: TANDAI NASKAH SEDANG DIREVIEW (PROGRESS STEP 3)
    // ------------------------------------------------------------------------
    if (action === "startReview") {
      const sheet = getManuscriptSheet_();
      const found = findRow_(sheet, payload.id);
      if (found && String(found.row[12]) === STATUS.QUEUE) {
        setStatus_(sheet, found.rowNum, STATUS.REVIEW, 3);
        sheet.getRange(found.rowNum, 15).setValue(payload.reviewerName);
      }
      return createJsonResponse_({ success: true });
    }

    // ------------------------------------------------------------------------
    // AKSI 4: REVIEWER MENGIRIM HASIL KOREKSI & REKOMENDASI JURNAL
    // Hasil TIDAK langsung ke penulis. Koordinator memverifikasi dulu
    // lewat tombol Setujui/Tolak di email.
    // ------------------------------------------------------------------------
    if (action === "completeReview") {
      const sheet = getManuscriptSheet_();
      const found = findRow_(sheet, payload.id);

      if (!found) {
        return createJsonResponse_({ success: false, message: "Kode manuskrip tidak ditemukan di database." });
      }

      const currentStatus = String(found.row[12]);
      const allowed = [STATUS.QUEUE, STATUS.REVIEW, STATUS.REVISE];
      if (allowed.indexOf(currentStatus) === -1) {
        const msg = currentStatus === STATUS.VERIFY
          ? "Hasil review naskah ini sedang menunggu verifikasi koordinator."
          : currentStatus === STATUS.DONE
            ? "Naskah ini sudah selesai dan hasilnya sudah dikirim ke penulis."
            : `Naskah ini belum bisa direview (status: ${currentStatus}).`;
        return createJsonResponse_({ success: false, message: msg });
      }

      const targetRowNum = found.rowNum;
      const rec = rowToRecord_(found.row);
      const monthFolderName = rec.monthFolder || "November 2026";
      const reviewerName = String(payload.reviewerName || "Tim Reviewer FPIK Unpad");
      const reviewNotes = String(payload.reviewNotes || "Naskah telah dikoreksi sesuai kaidah penulisan ilmiah. Silakan periksa catatan langsung pada file PDF terlampir.");
      const journals = Array.isArray(payload.recommendedJournals) ? payload.recommendedJournals : [];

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

      setStatus_(sheet, targetRowNum, STATUS.VERIFY, 3);
      sheet.getRange(targetRowNum, 15).setValue(reviewerName);
      sheet.getRange(targetRowNum, 16).setValue(revisedFileName);
      sheet.getRange(targetRowNum, 17).setValue(revisedDownloadUrl);
      sheet.getRange(targetRowNum, 18).setValue(reviewNotes);
      sheet.getRange(targetRowNum, 19).setValue(JSON.stringify(journals));

      const accounts = getAccountsList_();
      const reviewerAcc = accounts.find((a) => payload.reviewerEmail && a.email.toLowerCase() === String(payload.reviewerEmail).toLowerCase())
        || accounts.find((a) => a.name.toLowerCase() === reviewerName.toLowerCase());

      const meta = getMeta_(rec.id);
      const round = (Number(meta.round) || 0) + 1;
      const wasRevision = currentStatus === STATUS.REVISE;
      const prevNote = meta.note || "";
      meta.round = round;
      meta.reviewerEmail = reviewerAcc ? reviewerAcc.email : (meta.reviewerEmail || "");
      meta.reviewerName = reviewerName;
      meta.note = "";
      setMeta_(rec.id, meta);

      // Email verifikasi ke koordinator (Pak Tora)
      const approvers = getApprovers_(accounts);
      const revViewUrl = driveViewUrl_(revisedFileId);
      const origViewUrl = driveViewUrl_(rec.originalFileId);
      const fileLinks = [
        revViewUrl ? `<a href="${revViewUrl}" style="color:${C.blue};font-weight:700">PDF hasil koreksi reviewer</a>` : "",
        origViewUrl ? `<a href="${origViewUrl}" style="color:${C.blue};font-weight:700">PDF asli penulis</a>` : ""
      ].filter(Boolean).join(" &nbsp;|&nbsp; ");

      const blocks = [];
      if (wasRevision && prevNote) {
        blocks.push({ title: "Alasan penolakan sebelumnya", html: multiline_(prevNote), text: prevNote, accent: C.orange });
      }
      blocks.push({ title: "Catatan reviewer", html: multiline_(reviewNotes), text: reviewNotes });
      blocks.push({ title: "Rekomendasi publikasi", html: journalsHtml_(journals), text: journalsText_(journals), accent: C.sky });
      if (fileLinks) blocks.push({ title: "File", html: fileLinks, text: [revViewUrl, origViewUrl].filter(Boolean).join("\n") });

      approvers.forEach((ap) => {
        sendEmail_(ap.email, `Verifikasi hasil review: ${rec.id}${wasRevision ? " (revisi)" : ""}`, {
          preheader: `${reviewerName} telah mengirim hasil review ${rec.id}`,
          badge: { text: "MENUNGGU VERIFIKASI", color: C.orange },
          title: wasRevision ? "Hasil review yang sudah diperbaiki menunggu verifikasi" : "Hasil review menunggu verifikasi Anda",
          greeting: `Yth. <b>${esc_(ap.name || "Koordinator")}</b>,`,
          paragraphs: ["Reviewer telah mengirim hasil telaah dan rekomendasi publikasi. Pilih Setujui untuk meneruskan hasil ke penulis, atau Tolak dengan alasan agar reviewer memperbaikinya."],
          rows: [
            ["Kode pelacakan", rec.id],
            ["Judul", rec.title],
            ["Penulis", `${rec.authorName} (${rec.authorEmail})`],
            ["Bidang", `${rec.domain}, ${rec.studyField}`],
            ["Reviewer", reviewerName],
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
        progressStep: 3,
        revisedFileName: revisedFileName,
        revisedFileUrl: revisedDownloadUrl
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
