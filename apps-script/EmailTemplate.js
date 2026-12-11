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
  // Gagal kirim email (mis. kuota harian habis) tidak boleh membatalkan proses
  // yang datanya sudah tersimpan di Sheet. Kesalahan dicatat di log Apps Script.
  try {
    MailApp.sendEmail(mail);
    return true;
  } catch (err) {
    console.error(`Gagal kirim email ke ${recipients} (${subject}): ${err}`);
    return false;
  }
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

