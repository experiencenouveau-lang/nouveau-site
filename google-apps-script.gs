/** Nouveau sign-up form -> Google Sheet "Nouveau Signups", plus automated emails.
 *
 *  Flow
 *  PIONEERS (ticked "I'm a pioneer"): one thank-you email straight away with their pioneer badge.
 *     They are already in the group chat, so no waitlist and no confirmation email.
 *  NEW MEMBERS:
 *  1. "Welcome aboard" email straight away (waitlist message, confirmation date = sign-up + 3 days).
 *  2. Every morning between 7 and 8 AM (Lagos time) sendConfirmations() emails
 *     "Congratulations, welcome to Nouveau" once their 3 days are up, with the group chat
 *     link and a link to their personal member badge.
 *
 *  Columns: A Timestamp | B First name | C Email | D City | E Pioneer | F Source | G Welcome sent | H Confirmation sent
 */
const SHEET_ID = "14sl3RM8_wh5zhgX-a59aBCrfM9jKRlCBiFYwqqymN9w";
const SITE = "https://nouveaubookclub.netlify.app";
const CLUBHOUSE = "https://www.clubhouse.com/i/the-secret-lives-of-baba-segis-wives/DQPda9GP";
const GROUP_CHAT_URL = "https://chat.whatsapp.com/EkSzyygTilN44peoa7NR4L"; // WhatsApp group invite. Confirmations wait if this is empty.
const TZ = "Africa/Lagos";
const DAYS_TO_CONFIRM = 3;
const NAVY = "#28326F", SKY = "#44A8DE", MUTED = "#5A6190", BODY = "#4A4F68";

function sheet_() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  if (sh.getLastRow() === 0) sh.appendRow(["Timestamp", "First name", "Email", "City", "Pioneer", "Source", "Welcome sent", "Confirmation sent"]);
  if (sh.getRange(1, 7).getValue() === "") sh.getRange(1, 7, 1, 2).setValues([["Welcome sent", "Confirmation sent"]]);
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let row, rec;
  try {
    const sh = sheet_();
    const p = (e && e.parameter) || {};
    rec = {
      date: new Date(),
      name: String(p.name || "").trim().slice(0, 100),
      email: String(p.email || "").trim().slice(0, 200),
      city: String(p.city || "").trim().slice(0, 100),
      pioneer: p.pioneer === "Yes" ? "Yes" : "No",
      source: String(p.source || "").slice(0, 200)
    };
    sh.appendRow([rec.date, rec.name, rec.email, rec.city, rec.pioneer, rec.source, "", ""]);
    row = sh.getLastRow();
  } finally {
    lock.releaseLock();
  }
  try {
    if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(rec.email)) {
      if (rec.pioneer === "Yes") {
        sendPioneer_(rec.name, rec.email);
        sheet_().getRange(row, 7, 1, 2).setValues([[new Date(), "Pioneer: not needed"]]);
      } else {
        sendWelcome_(rec.name, rec.email, rec.date);
        sheet_().getRange(row, 7).setValue(new Date());
      }
    }
  } catch (err) {
    console.error("Welcome email failed for row " + row + ": " + err);
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}

/** Runs daily (see installTrigger). Sends the membership confirmation once 3 days have passed. */
function sendConfirmations() {
  if (!GROUP_CHAT_URL) { console.warn("GROUP_CHAT_URL is empty: no confirmations sent."); return; }
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const rows = sh.getRange(2, 1, n, 8).getValues();
  const today = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd");
  rows.forEach((r, i) => {
    const [ts, name, email, , pioneer, , welcomed, confirmed] = r;
    if (pioneer === "Yes" || !welcomed || confirmed || !email || !ts || typeof ts.getTime !== "function") return;
    if (Utilities.formatDate(dueDate_(ts), TZ, "yyyy-MM-dd") > today) return;
    try {
      sendConfirmation_(String(name), String(email));
      sh.getRange(i + 2, 8).setValue(new Date());
    } catch (err) {
      console.error("Confirmation failed for row " + (i + 2) + ": " + err);
    }
  });
}

/** Run once from the editor: approves permissions and schedules the daily 7-8 AM check. */
function installTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "sendConfirmations").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("sendConfirmations").timeBased().everyDays(1).atHour(7).inTimezone(TZ).create();
  sheet_();
  console.log("Daily confirmation check scheduled for 7-8 AM " + TZ);
}

/** Sends both emails to this account (experiencenouveau@gmail.com) so you can see them. */
function sendTestEmails() {
  const me = Session.getEffectiveUser().getEmail();
  sendWelcome_("Abdulalim", me, new Date(), true);
  sendConfirmation_("Abdulalim", me, true);
  sendPioneer_("Abdulalim", me, true);
}

/** Sends the pioneer email to pioneers who signed up before the automation existed (column G empty). */
function sendPioneerBackfill() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  sh.getRange(2, 1, n, 8).getValues().forEach((r, i) => {
    const [, name, email, , pioneer, , welcomed] = r;
    if (pioneer !== "Yes" || welcomed || !email) return;
    try {
      sendPioneer_(String(name), String(email));
      sh.getRange(i + 2, 7, 1, 2).setValues([[new Date(), "Pioneer: not needed"]]);
      console.log("Pioneer email sent: " + name);
    } catch (err) { console.error("Pioneer email failed for row " + (i + 2) + ": " + err); }
  });
}

/* ---------- emails ---------- */

function dueDate_(d) { return new Date(d.getTime() + DAYS_TO_CONFIRM * 24 * 3600 * 1000); }
function esc_(s) { return String(s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])); }
function first_(name) { const n = String(name || "").trim().split(/\s+/)[0] || "there"; return n.charAt(0).toUpperCase() + n.slice(1); }

function sessions_() {
  return `<table role="presentation" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;margin:8px 0 0">
${[["Sun 13 Dec", "Silent reading", "8:45 PM WAT"], ["Sun 20 Dec", "Read-aloud day", "Time to be announced"], ["Sat 26 Dec", "First meet", "Time to be announced"]]
  .map(([d, what, when]) => `<tr><td style="padding:12px 0;border-bottom:1px solid #E4E6EF;font:500 15px Arial,sans-serif;color:${NAVY};width:110px">${d}</td><td style="padding:12px 0;border-bottom:1px solid #E4E6EF;font:300 15px Arial,sans-serif;color:${NAVY}">${what}<br><span style="color:${MUTED};font-size:13px">${when}</span></td></tr>`).join("")}
</table>`;
}

function shell_(inner) {
  return `<div style="background:#F4F5FA;padding:24px 12px">
<table role="presentation" cellpadding="0" cellspacing="0" align="center" style="width:100%;max-width:560px;background:#FFFFFF;border-radius:12px;border-collapse:separate">
<tr><td style="padding:36px 36px 8px;font:500 14px Arial,sans-serif;letter-spacing:5px;color:${NAVY}">NOUVEAU</td></tr>
<tr><td style="padding:8px 36px 36px;font:300 16px/1.6 Arial,sans-serif;color:${BODY}">${inner}</td></tr>
<tr><td style="padding:20px 36px 32px;border-top:1px solid #E4E6EF;font:300 13px/1.6 Arial,sans-serif;color:${MUTED}">Read together, wherever you are.<br><a href="${SITE}" style="color:${MUTED}">nouveaubookclub.netlify.app</a> &middot; <a href="https://instagram.com/experiencenouveau" style="color:${MUTED}">@experiencenouveau</a></td></tr>
</table></div>`;
}

function badge_(role, n) {
  return `<table role="presentation" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:separate;background:#FFFFFF;border:1px solid #E4E6EF;border-radius:16px"><tr><td align="center" style="padding:36px 24px 32px;text-align:center">
<p style="margin:0 0 22px;font:500 15px Arial,sans-serif;letter-spacing:6px;color:${NAVY}">NOUVEAU</p>
<p style="margin:0 0 10px;font:500 11px Arial,sans-serif;letter-spacing:5px;color:${MUTED}">${role.toUpperCase()}</p>
<p style="margin:0;font:italic 300 46px/1.1 Georgia,serif;color:${NAVY}">${n}</p>
<div style="width:140px;height:3px;margin:10px auto 14px;background:${SKY};border-radius:3px"></div>
<p style="margin:0;font:300 20px Arial,sans-serif;color:${NAVY}">is a Nouveau ${role}.</p>
<p style="margin:22px 0 0;font:italic 300 14px Georgia,serif;color:${MUTED}">Read together, wherever you are.</p>
</td></tr></table>`;
}

function button_(href, label) {
  return `<a href="${href}" style="display:inline-block;background:${NAVY};color:#FFFFFF;text-decoration:none;font:500 16px Arial,sans-serif;padding:14px 28px;border-radius:999px">${label}</a>`;
}

function sendWelcome_(name, email, signedUp, isTest) {
  const n = esc_(first_(name));
  const due = Utilities.formatDate(dueDate_(signedUp), TZ, "EEEE, d MMMM");
  const html = shell_(`
<h1 style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">Welcome aboard, <i>${n}</i>.</h1>
<p style="margin:0 0 16px">Thank you for requesting to join Nouveau. You've been added to our waitlist.</p>
<p style="margin:0 0 24px;padding:16px 20px;background:#F4F5FA;border-radius:10px;color:${NAVY}">You'll receive your membership confirmation in 3 days, by <b>8:00 AM (WAT) on ${due}</b>.</p>
<p style="margin:0 0 4px;font-weight:500;color:${NAVY}">While you wait</p>
<p style="margin:0 0 8px">This month we're reading <i>The Secret Lives of Baba Segi's Wives</i> by Lola Shoneyin. Start reading, and catch the film if you can.</p>
${sessions_()}
<p style="margin:24px 0 0">${button_(CLUBHOUSE, "Our sessions on Clubhouse")}</p>`);
  MailApp.sendEmail({
    to: email, name: "Nouveau",
    subject: `${isTest ? "[TEST] " : ""}Welcome aboard, ${first_(name)}`,
    htmlBody: html,
    body: `Welcome aboard, ${first_(name)}.\n\nThank you for requesting to join Nouveau. You've been added to our waitlist. You'll receive your membership confirmation in 3 days, by 8:00 AM (WAT) on ${due}.\n\nThis month we're reading The Secret Lives of Baba Segi's Wives by Lola Shoneyin.\nSun 13 Dec: Silent reading, 8:45 PM WAT\nSun 20 Dec: Read-aloud day\nSat 26 Dec: First meet\n\nSessions on Clubhouse: ${CLUBHOUSE}\n\nNouveau\n${SITE}`
  });
}

function sendConfirmation_(name, email, isTest) {
  const first = first_(name), n = esc_(first);
  const badgeUrl = `${SITE}/badge.html?name=${encodeURIComponent(first)}`;
  const chat = GROUP_CHAT_URL || "#";
  const html = shell_(`
<h1 style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">Congratulations, <i>${n}</i>. Welcome to Nouveau.</h1>
<p style="margin:0 0 24px">Your membership is confirmed. Here's your member badge.</p>
${badge_("member", n)}
<p style="margin:12px 0 28px;font-size:14px"><a href="${badgeUrl}" style="color:${NAVY}">Download your badge to share</a> and tag @experiencenouveau.</p>
<p style="margin:0 0 20px"><span style="display:block;margin:0 0 8px;font-weight:500;color:${NAVY}">Our WhatsApp group chat</span>${button_(chat, "Join here")}</p>
<p style="margin:0 0 8px">Our December read is <i>The Secret Lives of Baba Segi's Wives</i> by Lola Shoneyin.</p>
${sessions_()}
<p style="margin:20px 0 0;font-size:14px">Sessions run on <a href="${CLUBHOUSE}" style="color:${NAVY}">Clubhouse</a>. See you there.</p>`);
  MailApp.sendEmail({
    to: email, name: "Nouveau",
    subject: `${isTest ? "[TEST] " : ""}Congratulations, ${first}. Welcome to Nouveau.`,
    htmlBody: html,
    body: `Congratulations, ${first}. Welcome to Nouveau.\n\nYour membership is confirmed.\n\nJoin our WhatsApp group chat here: ${GROUP_CHAT_URL || "(link coming)"}\nYour member badge: ${badgeUrl}\n\nDecember read: The Secret Lives of Baba Segi's Wives by Lola Shoneyin.\nSun 13 Dec: Silent reading, 8:45 PM WAT\nSun 20 Dec: Read-aloud day\nSat 26 Dec: First meet\nClubhouse: ${CLUBHOUSE}\n\nNouveau\n${SITE}`
  });
}

function sendPioneer_(name, email, isTest) {
  const first = first_(name), n = esc_(first);
  const badgeUrl = `${SITE}/badge.html?name=${encodeURIComponent(first)}&type=pioneer`;
  const html = shell_(`
<h1 style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">Welcome back, <i>${n}</i>.</h1>
<p style="margin:0 0 16px">Thank you for being with us these past 5 years, even amidst our silence. We appreciate your patience.</p>
<p style="margin:0 0 24px">Let's unravel this next phase together.</p>
${badge_("pioneer", n)}
<p style="margin:12px 0 28px;font-size:14px"><a href="${badgeUrl}" style="color:${NAVY}">Download your pioneer badge to share</a> and tag @experiencenouveau.</p>
<p style="margin:0 0 8px">As a pioneer, your membership is free for life. Our December read is <i>The Secret Lives of Baba Segi's Wives</i> by Lola Shoneyin.</p>
${sessions_()}
<p style="margin:24px 0 0">${button_(CLUBHOUSE, "Our sessions on Clubhouse")}</p>`);
  MailApp.sendEmail({
    to: email, name: "Nouveau",
    subject: `${isTest ? "[TEST] " : ""}Welcome back, ${first}. Thank you for waiting with us.`,
    htmlBody: html,
    body: `Welcome back, ${first}.\n\nThank you for being with us these past 5 years, even amidst our silence. We appreciate your patience. Let's unravel this next phase together.\n\nYour pioneer badge: ${badgeUrl}\n\nAs a pioneer, your membership is free for life.\nDecember read: The Secret Lives of Baba Segi's Wives by Lola Shoneyin.\nSun 13 Dec: Silent reading, 8:45 PM WAT\nSun 20 Dec: Read-aloud day\nSat 26 Dec: First meet\nClubhouse: ${CLUBHOUSE}\n\nNouveau\n${SITE}`
  });
}

/** One-off (4 Dec 2026): remove the test entry, then email everyone who signed up before the automation. */
function runBackfill() {
  const sh = sheet_();
  for (let r = sh.getLastRow(); r >= 2; r--) {
    if (String(sh.getRange(r, 3).getValue()).trim().toLowerCase() === "you@example.com") sh.deleteRow(r);
  }
  sendPioneerBackfill();
  const n = sh.getLastRow() - 1;
  sh.getRange(2, 1, n, 8).getValues().forEach((r, i) => {
    const [ts, name, email, , pioneer, , welcomed] = r;
    if (pioneer === "Yes" || welcomed || !email || typeof ts.getTime !== "function") return;
    try {
      sendWelcome_(String(name), String(email), ts);
      sh.getRange(i + 2, 7).setValue(new Date());
      console.log("Welcome sent: " + name);
    } catch (err) { console.error("Welcome failed for row " + (i + 2) + ": " + err); }
  });
  console.log("Remaining email quota today: " + MailApp.getRemainingDailyQuota());
}

/** Sends the two new-member emails (welcome + confirmation) to this account as tests. */
function sendNewMemberTests() {
  const me = Session.getEffectiveUser().getEmail();
  sendWelcome_("Precious", me, new Date(), true);
  sendConfirmation_("Precious", me, true);
  console.log("Sent new-member tests to " + me);
}
