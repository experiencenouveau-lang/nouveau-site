/** Nouveau sign-ups: website form -> Google Sheet "Nouveau Signups", plus automated emails.
 *
 *  PIONEERS ("I'm a pioneer"): one "Welcome back" email straight away with their pioneer badge.
 *     They are already in the WhatsApp group, so no waitlist, day-2 or confirmation email.
 *  NEW MEMBERS:
 *  1. "Welcome aboard" straight away (waitlist; confirmation date = sign-up + 3 days).
 *  2. Day 2: "How Nouveau sessions work".
 *  3. Day 3, 7-8 AM Lagos: "Congratulations, welcome to Nouveau" with the WhatsApp group link and member badge.
 *
 *  Monthly content (book, sessions, links) lives in the sheet's "Settings" tab: edit it there, no code needed.
 *  Sign-ups tab columns: A Timestamp | B First name | C Email | D City | E Pioneer | F Source |
 *                        G Welcome sent | H Confirmation sent | I Day 2 sent
 */
const SHEET_ID = "14sl3RM8_wh5zhgX-a59aBCrfM9jKRlCBiFYwqqymN9w";
const SITE = "https://nouveaubookclub.netlify.app";
const HEADER = "https://cdn.jsdelivr.net/gh/experiencenouveau-lang/nouveau-site@c475e1b6e0a16e7fee27a533758ad62d83e94ca0/brand/v5/email-header.png";       // white logo on a navy band, baked into the image so dark modes cannot recolour it
const BADGE_BAND = "https://cdn.jsdelivr.net/gh/experiencenouveau-lang/nouveau-site@c475e1b6e0a16e7fee27a533758ad62d83e94ca0/brand/v5/email-badge-band.png";
const ICON = "https://cdn.jsdelivr.net/gh/experiencenouveau-lang/nouveau-site@c475e1b6e0a16e7fee27a533758ad62d83e94ca0/brand/v5/email-icon.png";        // V5 icon tile: navy, white books, orange newest book // same treatment for the top of the membership badge
const TZ = "Africa/Lagos";
const DAYS_TO_CONFIRM = 3;
const MAX_EMAILS_PER_HOUR = 30;       // sign-ups beyond this still get saved; their emails go out in the daily run
const NAVY = "#28326F", ACCENT = "#E07A2E", MUTED = "#5A6190", BODY = "#4A4F68";
const HEADERS = ["Timestamp", "First name", "Email", "City", "Pioneer", "Source", "Welcome sent", "Confirmation sent", "Day 2 sent"];

/* Fallbacks, used only if the Settings tab is missing a value. */
const DEFAULTS = {
  "Book title": "The Secret Lives of Baba Segi's Wives",
  "Book author": "Lola Shoneyin",
  "WhatsApp group link": "https://chat.whatsapp.com/EkSzyygTilN44peoa7NR4L",
  "Clubhouse link": "https://www.clubhouse.com/i/the-secret-lives-of-baba-segis-wives/DQPda9GP"
};
const DEFAULT_SESSIONS = [
  ["Sun 13 Dec", "Silent reading", "8:45 PM WAT"],
  ["Sun 20 Dec", "Read-aloud day", "Time to be announced"],
  ["Sat 26 Dec", "First meet", "Time to be announced"]
];

/* ---------- sheet helpers ---------- */

function book_() { return SpreadsheetApp.openById(SHEET_ID); }

function sheet_() {
  const sh = book_().getSheets()[0];
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  const head = sh.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  if (head.join("|") !== HEADERS.join("|")) sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  return sh;
}

/** Reads the Settings tab: key/value rows, then a "Session date | Session | Time" table. */
function settings_() {
  const out = Object.assign({}, DEFAULTS), sessions = [];
  const st = book_().getSheetByName("Settings");
  if (st && st.getLastRow() > 0) {
    let inSessions = false;
    st.getRange(1, 1, st.getLastRow(), 3).getDisplayValues().forEach(([a, b, c]) => {
      a = String(a).trim(); b = String(b).trim(); c = String(c).trim();
      if (!a) return;
      if (a === "Session date") { inSessions = true; return; }
      if (inSessions) sessions.push([a, b, c || "Time to be announced"]);
      else if (a !== "Setting" && b) out[a] = b;
    });
  }
  out.sessions = sessions.length ? sessions : DEFAULT_SESSIONS;
  return out;
}

/** Run once: creates the Settings tab with this month's content. Safe to run again (it won't overwrite). */
function setupSettings() {
  const b = book_();
  if (b.getSheetByName("Settings")) { console.log("Settings tab already exists."); return; }
  const st = b.insertSheet("Settings");
  const rows = [["Setting", "Value", ""]]
    .concat(Object.keys(DEFAULTS).map(k => [k, DEFAULTS[k], ""]))
    .concat([["", "", ""], ["Session date", "Session", "Time"]])
    .concat(DEFAULT_SESSIONS);
  st.getRange(1, 1, rows.length, 3).setValues(rows);
  st.getRange(1, 1, 1, 2).setFontWeight("bold");
  st.getRange(Object.keys(DEFAULTS).length + 3, 1, 1, 3).setFontWeight("bold");
  st.setColumnWidth(1, 180); st.setColumnWidth(2, 420); st.setColumnWidth(3, 180);
  sheet_();
  console.log("Settings tab created.");
}

/* ---------- web form ---------- */

function doPost(e) {
  const p = (e && e.parameter) || {};
  const ok = ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  if (p.website) return ok;                                   // spam trap filled: a bot
  const rec = {
    date: new Date(),
    name: String(p.name || "").trim().slice(0, 100),
    email: String(p.email || "").trim().toLowerCase().slice(0, 200),
    city: String(p.city || "").trim().slice(0, 100),
    pioneer: p.pioneer === "Yes" ? "Yes" : "No",
    source: String(p.source || "").slice(0, 200)
  };
  if (!rec.name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(rec.email)) return ok;

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let row;
  try {
    const sh = sheet_();
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      const emails = sh.getRange(2, 3, n, 1).getValues().map(r => String(r[0]).trim().toLowerCase());
      if (emails.indexOf(rec.email) !== -1) return ok;        // already signed up: no duplicate row or email
    }
    sh.appendRow([rec.date, rec.name, rec.email, rec.city, rec.pioneer, rec.source, "", "", ""]);
    row = sh.getLastRow();
  } finally {
    lock.releaseLock();
  }

  if (!underHourlyCap_()) return ok;                          // daily run will send it
  try { sendFirstEmail_(row, rec.name, rec.email, rec.pioneer, rec.date); }
  catch (err) { console.error("First email failed for row " + row + ": " + err); }
  return ok;
}

function underHourlyCap_() {
  const cache = CacheService.getScriptCache();
  const key = "sent-" + Utilities.formatDate(new Date(), TZ, "yyyyMMddHH");
  const n = Number(cache.get(key) || 0);
  if (n >= MAX_EMAILS_PER_HOUR) return false;
  cache.put(key, String(n + 1), 3700);
  return true;
}

function sendFirstEmail_(row, name, email, pioneer, signedUp) {
  const sh = sheet_(), s = settings_();
  if (pioneer === "Yes") {
    sendPioneer_(name, email, s);
    sh.getRange(row, 7, 1, 3).setValues([[new Date(), "Pioneer: not needed", "Pioneer: not needed"]]);
  } else {
    sendWelcome_(name, email, signedUp, s);
    sh.getRange(row, 7).setValue(new Date());
  }
}

/* ---------- daily run (7-8 AM Lagos) ---------- */

/** Sends any missed first emails, day-2 emails and due confirmations. */
function sendConfirmations() {
  const sh = sheet_(), s = settings_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const rows = sh.getRange(2, 1, n, 9).getValues();
  const today = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd");
  const dayOf = (d, plus) => Utilities.formatDate(new Date(d.getTime() + plus * 864e5), TZ, "yyyy-MM-dd");
  rows.forEach((r, i) => {
    const [ts, name, email, , pioneer, , welcomed, confirmed, day2] = r;
    const row = i + 2;
    if (!email || !ts || typeof ts.getTime !== "function") return;
    if (MailApp.getRemainingDailyQuota() < 3) return;
    try {
      if (!welcomed) { sendFirstEmail_(row, String(name), String(email), pioneer, ts); return; }
      if (pioneer === "Yes") return;
      if (!confirmed && s["WhatsApp group link"] && dayOf(ts, DAYS_TO_CONFIRM) <= today) {
        sendConfirmation_(String(name), String(email), s);
        sh.getRange(row, 8).setValue(new Date());
        if (!day2) sh.getRange(row, 9).setValue("Skipped: confirmed");
        return;
      }
      if (!confirmed && !day2 && dayOf(ts, 1) <= today) {
        sendDay2_(String(name), String(email), ts, s);
        sh.getRange(row, 9).setValue(new Date());
      }
    } catch (err) {
      console.error("Daily run failed for row " + row + ": " + err);
    }
  });
}

/** Run once from the editor: schedules the daily 7-8 AM run. */
function installTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "sendConfirmations").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("sendConfirmations").timeBased().everyDays(1).atHour(7).inTimezone(TZ).create();
  sheet_();
  console.log("Daily run scheduled for 7-8 AM " + TZ);
}

/* ---------- tests (send to this account only) ---------- */

function sendTestEmails() {
  const me = Session.getEffectiveUser().getEmail(), s = settings_();
  sendWelcome_("Abdulalim", me, new Date(), s, true);
  sendDay2_("Abdulalim", me, new Date(), s, true);
  sendConfirmation_("Abdulalim", me, s, true);
  sendPioneer_("Abdulalim", me, s, true);
}

/* ---------- email building blocks ---------- */

function dueDate_(d) { return new Date(d.getTime() + DAYS_TO_CONFIRM * 864e5); }
function esc_(s) { return String(s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])); }
function first_(name) { const n = String(name || "").trim().split(/\s+/)[0] || "there"; return n.charAt(0).toUpperCase() + n.slice(1); }

function sessions_(s) {
  return `<table role="presentation" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;margin:8px 0 0">
${s.sessions.map(([d, what, when]) => `<tr><td class="nv-h nv-line" style="padding:12px 0;border-bottom:1px solid #E4E6EF;font:500 15px Arial,sans-serif;color:${NAVY};width:110px">${esc_(d)}</td><td class="nv-h nv-line" style="padding:12px 0;border-bottom:1px solid #E4E6EF;font:300 15px Arial,sans-serif;color:${NAVY}">${esc_(what)}<br><span class="nv-m" style="color:${MUTED};font-size:13px">${esc_(when)}</span></td></tr>`).join("")}
</table>`;
}
function sessionsText_(s) { return s.sessions.map(([d, what, when]) => `${d}: ${what}, ${when}`).join("\n"); }

function shell_(inner) {
  return `<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="color-scheme" content="light dark"><meta name="supported-color-schemes" content="light dark">
<style>
:root{color-scheme:light dark;supported-color-schemes:light dark}
@media (prefers-color-scheme: dark){
  .nv-bg{background:#0E1230 !important}
  .nv-card{background:#171C44 !important}
  .nv-t,.nv-t p,.nv-t td{color:#DADDF0 !important}
  .nv-h,.nv-t .nv-h{color:#FFFFFF !important}
  .nv-m,.nv-t .nv-m{color:#A9B0D6 !important}
  .nv-panel{background:#232A5C !important;color:#FFFFFF !important}
  .nv-line{border-color:#2E3566 !important}
  .nv-badge{background:#11163A !important;border-color:#2E3566 !important}
  .nv-btn{background:#FFFFFF !important;color:#28326F !important}
  .nv-lnk{color:#F2A66B !important}
}
</style></head><body style="margin:0;padding:0">
<div class="nv-bg" style="background:#F4F5FA;padding:24px 12px">
<table class="nv-card" role="presentation" cellpadding="0" cellspacing="0" align="center" style="width:100%;max-width:560px;background:#FFFFFF;border-radius:12px;border-collapse:separate">
<tr><td style="padding:0;line-height:0"><img src="${HEADER}" width="560" alt="Nouveau" style="display:block;border:0;width:100%;max-width:560px;height:auto;border-radius:12px 12px 0 0"></td></tr>
<tr><td style="height:24px;line-height:24px">&nbsp;</td></tr>
<tr><td class="nv-t" style="padding:8px 36px 36px;font:300 16px/1.6 Arial,sans-serif;color:${BODY}">${inner}</td></tr>
<tr><td class="nv-m nv-line" style="padding:20px 36px 32px;border-top:1px solid #E4E6EF;font:300 13px/1.6 Arial,sans-serif;color:${MUTED}"><img src="${ICON}" width="32" height="32" alt="" style="display:block;border:0;width:32px;height:32px;border-radius:7px;margin:0 0 14px">Read together, wherever you are.<br><a href="${SITE}" class="nv-m" style="color:${MUTED}">nouveaubookclub.netlify.app</a> &middot; <a href="https://instagram.com/experiencenouveau" class="nv-m" style="color:${MUTED}">@experiencenouveau</a><br><span style="font-size:12px">You're receiving this because you signed up at nouveaubookclub.netlify.app. Reply STOP to stop these emails. <a href="${SITE}/privacy.html" class="nv-m" style="color:${MUTED}">Privacy notice</a></span></td></tr>
</table></div></body></html>`;
}
const FOOT_TEXT = `\n\nNouveau\n${SITE}\n\nYou're receiving this because you signed up at nouveaubookclub.netlify.app. Reply STOP to stop these emails. Privacy notice: ${SITE}/privacy.html`;

function button_(href, label) {
  return `<a class="nv-btn" href="${href}" style="display:inline-block;background:${NAVY};color:#FFFFFF;text-decoration:none;font:500 16px Arial,sans-serif;padding:14px 28px;border-radius:999px">${label}</a>`;
}

function badge_(role, n) {
  return `<table role="presentation" cellpadding="0" cellspacing="0" class="nv-badge" style="width:100%;border-collapse:separate;background:#FFFFFF;border:1px solid #E4E6EF;border-radius:16px"><tr><td style="padding:0;line-height:0"><img src="${BADGE_BAND}" width="488" alt="Nouveau" style="display:block;border:0;width:100%;height:auto;border-radius:15px 15px 0 0"></td></tr>
<tr><td align="center" style="padding:28px 24px 32px;text-align:center">
<p class="nv-m" style="margin:0 0 10px;font:500 11px Arial,sans-serif;letter-spacing:5px;color:${MUTED}">${role.toUpperCase()}</p>
<p class="nv-h" style="margin:0;font:italic 300 46px/1.1 Georgia,serif;color:${NAVY}">${n}</p>
<div style="width:140px;height:3px;margin:10px auto 14px;background:${ACCENT};border-radius:3px"></div>
<p class="nv-h" style="margin:0;font:300 20px Arial,sans-serif;color:${NAVY}">is a Nouveau ${role}.</p>
<p class="nv-m" style="margin:22px 0 0;font:italic 300 14px Georgia,serif;color:${MUTED}">Read together, wherever you are.</p>
</td></tr></table>`;
}

function read_(s) { return `<i>${esc_(s["Book title"])}</i> by ${esc_(s["Book author"])}`; }

/* ---------- the four emails ---------- */

function sendWelcome_(name, email, signedUp, s, isTest) {
  const n = esc_(first_(name));
  const due = Utilities.formatDate(dueDate_(signedUp), TZ, "EEEE, d MMMM");
  const html = shell_(`
<h1 class="nv-h" style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">Welcome aboard, <i>${n}</i>.</h1>
<p style="margin:0 0 16px">Thank you for requesting to join Nouveau. You've been added to our waitlist.</p>
<p class="nv-panel" style="margin:0 0 24px;padding:16px 20px;background:#F4F5FA;border-radius:10px;color:${NAVY}">You'll receive your membership confirmation in 3 days, by <b>8:00 AM (WAT) on ${due}</b>.</p>
<p class="nv-h" style="margin:0 0 4px;font-weight:500;color:${NAVY}">While you wait</p>
<p style="margin:0 0 8px">This month we're reading ${read_(s)}. Start reading, and catch the film if you can.</p>
${sessions_(s)}
<p style="margin:24px 0 0">${button_(s["Clubhouse link"], "Our sessions on Clubhouse")}</p>`);
  MailApp.sendEmail({
    to: email, name: "Nouveau", subject: `${isTest ? "[TEST] " : ""}Welcome aboard, ${first_(name)}`, htmlBody: html,
    body: `Welcome aboard, ${first_(name)}.\n\nThank you for requesting to join Nouveau. You've been added to our waitlist. You'll receive your membership confirmation in 3 days, by 8:00 AM (WAT) on ${due}.\n\nThis month we're reading ${s["Book title"]} by ${s["Book author"]}.\n${sessionsText_(s)}\n\nSessions on Clubhouse: ${s["Clubhouse link"]}${FOOT_TEXT}`
  });
}

function sendDay2_(name, email, signedUp, s, isTest) {
  const n = esc_(first_(name));
  const due = Utilities.formatDate(dueDate_(signedUp), TZ, "EEEE");
  const html = shell_(`
<h1 class="nv-h" style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">How Nouveau works, <i>${n}</i>.</h1>
<p style="margin:0 0 20px">Your confirmation arrives on ${due} morning. Here's what to expect once you're in.</p>
<p class="nv-h" style="margin:0 0 4px;font-weight:500;color:${NAVY}">Silent reading</p>
<p style="margin:0 0 16px">We open a room, say hello, then read quietly together. Phones down, pages open, a short chat at the end.</p>
<p class="nv-h" style="margin:0 0 4px;font-weight:500;color:${NAVY}">Read-aloud days</p>
<p style="margin:0 0 16px">Members take turns reading a passage they loved. You can listen the whole time if you prefer.</p>
<p class="nv-h" style="margin:0 0 4px;font-weight:500;color:${NAVY}">The meet</p>
<p style="margin:0 0 24px">Once a month we talk about the book. Any book is welcome, even if you're reading something else.</p>
<p style="margin:0 0 8px">This month: ${read_(s)}.</p>
${sessions_(s)}
<p style="margin:24px 0 0;font-size:14px">Sessions run on <a href="${s["Clubhouse link"]}" style="color:${NAVY}">Clubhouse</a>. It's free; download the app before your first session.</p>`);
  MailApp.sendEmail({
    to: email, name: "Nouveau", subject: `${isTest ? "[TEST] " : ""}How Nouveau works, ${first_(name)}`, htmlBody: html,
    body: `How Nouveau works, ${first_(name)}.\n\nYour confirmation arrives on ${due} morning.\n\nSilent reading: we read quietly together, with a short chat at the end.\nRead-aloud days: members take turns reading a passage they loved.\nThe meet: once a month we talk about the book. Any book is welcome.\n\nThis month: ${s["Book title"]} by ${s["Book author"]}.\n${sessionsText_(s)}\n\nClubhouse: ${s["Clubhouse link"]}${FOOT_TEXT}`
  });
}

function sendConfirmation_(name, email, s, isTest) {
  const first = first_(name), n = esc_(first);
  const badgeUrl = `${SITE}/badge.html?name=${encodeURIComponent(first)}`;
  const chat = s["WhatsApp group link"];
  const html = shell_(`
<h1 class="nv-h" style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">Congratulations, <i>${n}</i>. Welcome to Nouveau.</h1>
<p style="margin:0 0 24px">Your membership is confirmed. Here's your member badge.</p>
${badge_("member", n)}
<p style="margin:12px 0 28px;font-size:14px"><a class="nv-lnk" href="${badgeUrl}" style="color:${NAVY}">Download your badge to share</a> and tag @experiencenouveau.</p>
<p style="margin:0 0 20px"><span class="nv-h" style="display:block;margin:0 0 8px;font-weight:500;color:${NAVY}">Our WhatsApp group chat</span>${button_(chat, "Join here")}</p>
<p style="margin:0 0 8px">This month we're reading ${read_(s)}.</p>
${sessions_(s)}
<p style="margin:20px 0 0;font-size:14px">Sessions run on <a href="${s["Clubhouse link"]}" style="color:${NAVY}">Clubhouse</a>. See you there.</p>`);
  MailApp.sendEmail({
    to: email, name: "Nouveau", subject: `${isTest ? "[TEST] " : ""}Congratulations, ${first}. Welcome to Nouveau.`, htmlBody: html,
    body: `Congratulations, ${first}. Welcome to Nouveau.\n\nYour membership is confirmed.\n\nJoin our WhatsApp group chat here: ${chat}\nYour member badge: ${badgeUrl}\n\nThis month: ${s["Book title"]} by ${s["Book author"]}.\n${sessionsText_(s)}\nClubhouse: ${s["Clubhouse link"]}${FOOT_TEXT}`
  });
}

function sendPioneer_(name, email, s, isTest) {
  const first = first_(name), n = esc_(first);
  const badgeUrl = `${SITE}/badge.html?name=${encodeURIComponent(first)}&type=pioneer`;
  const html = shell_(`
<h1 class="nv-h" style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">Welcome back, <i>${n}</i>.</h1>
<p style="margin:0 0 16px">Thank you for being with us these past 5 years, even amidst our silence. We appreciate your patience.</p>
<p style="margin:0 0 24px">Let's unravel this next phase together.</p>
${badge_("pioneer", n)}
<p style="margin:12px 0 28px;font-size:14px"><a class="nv-lnk" href="${badgeUrl}" style="color:${NAVY}">Download your pioneer badge to share</a> and tag @experiencenouveau.</p>
<p style="margin:0 0 8px">As a pioneer, your membership is free for life. This month we're reading ${read_(s)}.</p>
${sessions_(s)}
<p style="margin:24px 0 0">${button_(s["Clubhouse link"], "Our sessions on Clubhouse")}</p>`);
  MailApp.sendEmail({
    to: email, name: "Nouveau", subject: `${isTest ? "[TEST] " : ""}Welcome back, ${first}. Thank you for waiting with us.`, htmlBody: html,
    body: `Welcome back, ${first}.\n\nThank you for being with us these past 5 years, even amidst our silence. We appreciate your patience. Let's unravel this next phase together.\n\nYour pioneer badge: ${badgeUrl}\n\nAs a pioneer, your membership is free for life.\nThis month: ${s["Book title"]} by ${s["Book author"]}.\n${sessionsText_(s)}\nClubhouse: ${s["Clubhouse link"]}${FOOT_TEXT}`
  });
}
