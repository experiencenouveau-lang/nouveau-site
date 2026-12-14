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
 *                        G Welcome sent | H Confirmation sent | I Day 2 sent | J App key
 *
 *  NOUVEAU APP: each sign-up gets a private App key (column J). The app link is "<App link>#member=<key>".
 *  The app calls doGet to read the member's first name, city and pioneer status, and this month's content.
 *  The app link is added to the confirmation and pioneer emails only once "App link" is filled in the Settings tab.
 */
const SHEET_ID = "14sl3RM8_wh5zhgX-a59aBCrfM9jKRlCBiFYwqqymN9w";
const SITE = "https://experiencenouveau.com";
/** The site this copy of the script serves. A test copy sets Script property SITE (e.g. its preview address) so
 *  links that act on data (League review, badges) open pages that talk to this same script. */
function site_() { try { return PropertiesService.getScriptProperties().getProperty("SITE") || SITE; } catch (e) { return SITE; } }
const HEADER = "https://experiencenouveau.com/brand/v5/email-header.png";       // white logo on a navy band, baked into the image so dark modes cannot recolour it
const BADGE_BAND = "https://experiencenouveau.com/brand/v5/email-badge-band.png";
const ICON = "https://experiencenouveau.com/brand/v5/email-icon.png";        // V5 icon tile: navy, white books, orange newest book // same treatment for the top of the membership badge
const TZ = "Africa/Lagos";
const DAYS_TO_CONFIRM = 3;
const MAX_EMAILS_PER_HOUR = 30;       // sign-ups beyond this still get saved; their emails go out in the daily run
const NAVY = "#28326F", ACCENT = "#E07A2E", MUTED = "#5A6190", BODY = "#4A4F68";
const HEADERS = ["Timestamp", "First name", "Email", "City", "Pioneer", "Source", "Welcome sent", "Confirmation sent", "Day 2 sent", "App key"];
const KEY_COL = 10;
const MAX_LINK_EMAILS_PER_HOUR = 20;  // app-link emails requested from the app

/* Fallbacks, used only if the Settings tab is missing a value. */
const DEFAULTS = {
  "Book title": "The Secret Lives of Baba Segi's Wives",
  "Book author": "Lola Shoneyin",
  "WhatsApp group link": "",                                     // lives only in the Settings tab (the repository is public)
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

/** Reads the Settings tab: key/value rows, then a "Session date | Session | Time | Link" table (Link optional: the session's own Clubhouse room). */
function settings_() {
  const out = Object.assign({}, DEFAULTS), sessions = [];
  const st = book_().getSheetByName("Settings");
  if (st && st.getLastRow() > 0) {
    let inSessions = false;
    st.getRange(1, 1, st.getLastRow(), 4).getDisplayValues().forEach(([a, b, c, d]) => {
      a = String(a).trim(); b = String(b).trim(); c = String(c).trim(); d = String(d).trim();
      if (!a) return;
      if (a === "Session date") { inSessions = true; return; }
      if (inSessions) sessions.push([a, b, c || "Time to be announced", /^https:\/\//.test(d) ? d : ""]);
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

/** Cloudflare Turnstile check for the website forms. Off until the secret is saved in Project Settings > Script properties
 *  as TURNSTILE_SECRET (never in this file or the sheet). If Cloudflare can't be reached, the form still works. */
function humanOk_(p) {
  const secret = PropertiesService.getScriptProperties().getProperty("TURNSTILE_SECRET");
  if (!secret) return true;
  const token = String(p["cf-turnstile-response"] || "");
  if (!token) return false;
  try {
    const r = UrlFetchApp.fetch("https://challenges.cloudflare.com/turnstile/v0/siteverify", { method: "post", payload: { secret, response: token }, muteHttpExceptions: true });
    return JSON.parse(r.getContentText()).success === true;
  } catch (err) { console.error("Turnstile check failed: " + err); return true; }
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  const ok = ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  if (p.website) return ok;                                   // spam trap filled: a bot
  const isForm = !(e && e.postData && /^text\/plain/.test(e.postData.type || ""));
  if (isForm && !humanOk_(p)) return ok;                       // website forms only; the app's posts carry their own checks
  // The app posts JSON as text/plain (no CORS preflight): quiz scores and the King/Queen's book pick.
  if (e && e.postData && /^text\/plain/.test(e.postData.type || "")) {
    try { return json_(appPost_(JSON.parse(e.postData.contents || "{}"))); }
    catch (err) { console.error("App post failed: " + err); return json_({ ok: false }); }
  }
  if (p.action === "league") { try { leagueSignup_(p); } catch (err) { console.error("League sign-up failed: " + err); } return ok; }
  if (p.action === "rsvp") { try { rsvp_(p); } catch (err) { console.error("RSVP failed: " + err); } return ok; }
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
  let row, existing = false;
  try {
    const sh = sheet_();
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      const emails = sh.getRange(2, 3, n, 1).getValues().map(r => String(r[0]).trim().toLowerCase());
      existing = emails.indexOf(rec.email) !== -1;             // already signed up: no duplicate row
    }
    if (!existing) {
      sh.appendRow([rec.date, rec.name, rec.email, rec.city, rec.pioneer, rec.source, "", "", "", newKey_()]);
      row = sh.getLastRow();
    }
  } finally {
    lock.releaseLock();
  }
  if (existing) {                                              // resend their app access (code + link) instead
    try { sendLink_(rec.email); } catch (err) { console.error("Resend failed: " + err); }
    return ok;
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
    sendPioneer_(name, email, s, false, keyForRow_(sh, row));
    sh.getRange(row, 7, 1, 3).setValues([[new Date(), "Pioneer: not needed", "Pioneer: not needed"]]);
  } else {
    sendWelcome_(name, email, signedUp, s, false, keyForRow_(sh, row));
    sh.getRange(row, 7).setValue(new Date());
  }
}

/* ---------- Nouveau app ---------- */

function newKey_() { return Utilities.getUuid().replace(/-/g, ""); }

/** Returns the row's App key, creating one if the row has none. */
function keyForRow_(sh, row) {
  const cell = sh.getRange(row, KEY_COL);
  let key = String(cell.getValue() || "").trim();
  if (!key) { key = newKey_(); cell.setValue(key); }
  return key;
}

/** Run once from the editor: gives every existing sign-up an App key. Safe to run again. */
function backfillAppKeys() {
  const sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return;
  const range = sh.getRange(2, KEY_COL, n, 1), keys = range.getValues();
  let added = 0;
  keys.forEach(r => { if (!String(r[0]).trim()) { r[0] = newKey_(); added++; } });
  range.setValues(keys);
  console.log("App keys added: " + added);
}

function appLink_(s, key) { return s["App link"] ? `${s["App link"]}#member=${key}` : ""; }

function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }

/** App API (GET). action=profile&key=… | content | sendlink&email=… | leaderboard&book=… | club&code=… | review&t=… | reviews&book=… */
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === "content") return json_(content_());
    if (p.action === "profile") return json_(profile_(String(p.key || "")));
    if (p.action === "sendlink") { sendLink_(String(p.email || "")); return json_({ ok: true }); }
    if (p.action === "verify") return json_(verifyCode_(String(p.email || ""), String(p.code || "")));
    if (p.action === "leaderboard") return json_(leaderboard_(String(p.book || settings_()["Book title"])));
    if (p.action === "club") return json_(clubInfo_(String(p.code || "")));
    if (p.action === "review") return json_(review_(String(p.t || "")));
    if (p.action === "reviews") return json_(reviews_(String(p.book || ""), p.test === "1", String(p.device || "")));
    if (p.action === "insight") return json_(insight_(String(p.book || "")));
    if (p.action === "swaps") return json_(swaps_(String(p.key || "")));
    if (p.action === "event") return json_(eventPublic_());
    if (p.action === "clubspace") return json_(clubSpace_(String(p.code || ""), String(p.device || "")));
    if (p.action === "opentable") return json_(openTable_());
    if (p.action === "quizbank") return json_(quizBank_(String(p.book || "")));
  } catch (err) {
    console.error("doGet failed: " + err);
  }
  return json_({ ok: false });
}

/** Public monthly content from the Settings tab. Sessions keep the sheet's display text. */
function content_() {
  const s = settings_();
  return {
    ok: true,
    book: { title: s["Book title"], author: s["Book author"], blurb: s["Book blurb"] || "", cover: s["Book cover URL"] || "" },
    clubhouse: s["Clubhouse link"],
    sessions: s.sessions.map(([date, label, time, link]) => ({ date, label, time, link: link || "" })),
    quizzes: quizzes_(),
    events: events_(),
    league: leagueClubs_(),
    nextBook: s["Next book title"] ? { title: s["Next book title"], author: s["Next book author"] || "", chosenBy: s["Next book chosen by"] || "" } : null,
    leaderboardCloses: closeDate_(s),
    linkOpen: !!s["App link"],                                 // members can get their personal link by email (on from the announcement)
    clubsLive: clubsLive_()
  };
}

/** Approved rows from the "Quizzes" tab. Columns: Book | Set | Unlocks at % | Question | A | B | C | D | Answer | Explanation | Status */
const QUIZ_HEAD = ["Book", "Set", "Unlocks at %", "Question", "A", "B", "C", "D", "Answer", "Explanation", "Status"];
function quizzes_() {
  const qt = book_().getSheetByName("Quizzes");
  if (!qt || qt.getLastRow() < 2) return [];
  return qt.getRange(2, 1, qt.getLastRow() - 1, QUIZ_HEAD.length).getDisplayValues()
    .filter(r => /^approved$/i.test(String(r[10]).trim()) && r[3])
    .map(r => ({ book: r[0], set: r[1], unlock: String(r[2]).replace("%", ""), q: r[3], a: r[4], b: r[5], c: r[6], d: r[7], answer: r[8], explanation: r[9], status: r[10] }));
}

/** Run once: creates the Quizzes tab (Status: Draft or Approved; only Approved rows reach the app). */
function setupQuizzes() {
  const b = book_();
  if (b.getSheetByName("Quizzes")) { console.log("Quizzes tab already exists."); return; }
  const qt = b.insertSheet("Quizzes");
  qt.getRange(1, 1, 1, QUIZ_HEAD.length).setValues([QUIZ_HEAD]).setFontWeight("bold");
  qt.setFrozenRows(1);
  qt.getRange("K2:K1000").setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Draft", "Approved"]).build());
  console.log("Quizzes tab created.");
}

/** Only what the app needs: first name, city, pioneer status, member status. Never the email. */
function profile_(key) {
  if (!/^[a-f0-9]{32}$/.test(key)) return { ok: false };
  const sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return { ok: false };
  const rows = sh.getRange(2, 1, n, KEY_COL).getValues();
  const r = rows.find(x => String(x[KEY_COL - 1]).trim() === key);
  if (!r) return { ok: false };
  const [ts, name, , city, pioneer, , , confirmed] = r;
  const isPioneer = pioneer === "Yes";
  return {
    ok: true,
    firstName: first_(name),
    city: String(city || ""),
    pioneer: isPioneer,
    status: isPioneer || (confirmed && typeof confirmed.getTime === "function") ? "member" : "waitlist",
    since: ts && typeof ts.getTime === "function" ? Utilities.formatDate(ts, TZ, "yyyy-MM-dd") : ""
  };
}

function otp_() {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid());
  return String(((b[0] & 255) * 65536 + (b[1] & 255) * 256 + (b[2] & 255)) % 1000000).padStart(6, "0");
}

/** Sign-in code from the link email, typed in the app (e.g. the home-screen app, which can't receive the link).
 *  Returns the member's key and profile. 5 wrong tries cancel the code. */
function verifyCode_(email, code) {
  email = email.trim().toLowerCase(); code = code.replace(/\D/g, "");
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email) || code.length !== 6) return { ok: false };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache(), raw = cache.get("otp-" + email);
    if (cache.get("otplock-" + email)) return { ok: false, reason: "locked" };
    if (!raw) return { ok: false, reason: "expired" };
    const o = JSON.parse(raw);
    if (o.c !== code) {
      o.n++;
      const fk = "otpfail-" + email, fails = Number(cache.get(fk) || 0) + 1;   // wrong codes across all codes today
      cache.put(fk, String(fails), 86400);
      if (fails >= 10) { cache.put("otplock-" + email, "1", 86400); cache.remove("otp-" + email); return { ok: false, reason: "locked" }; }
      if (o.n >= 5) { cache.remove("otp-" + email); return { ok: false, reason: "expired" }; }
      cache.put("otp-" + email, JSON.stringify(o), 1800);
      return { ok: false, reason: "wrong" };
    }
    cache.removeAll(["otp-" + email, "link-" + email]);          // used once; a new device can ask for its own code straight away (daily cap still applies)
    return Object.assign(profile_(o.k), { key: o.k });
  } finally { lock.releaseLock(); }
}

/** Emails the member their personal app link. Silent when the email is unknown (no account checking). */
function sendLink_(email) {
  email = email.trim().toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return;
  const s = settings_();
  if (!s["App link"]) return;
  const cache = CacheService.getScriptCache();
  if (cache.get("link-" + email)) return;                      // one link email per address per 5 minutes
  const dayKey = "linkday-" + Utilities.formatDate(new Date(), TZ, "yyyyMMdd") + "-" + email, today = Number(cache.get(dayKey) || 0);
  if (today >= 6 || cache.get("otplock-" + email)) return;      // at most 6 a day per address; none while the address is locked
  const hourKey = "links-" + Utilities.formatDate(new Date(), TZ, "yyyyMMddHH");
  const sent = Number(cache.get(hourKey) || 0);
  if (sent >= MAX_LINK_EMAILS_PER_HOUR || MailApp.getRemainingDailyQuota() < 10) return;
  const sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return;
  const emails = sh.getRange(2, 3, n, 1).getValues().map(r => String(r[0]).trim().toLowerCase());
  const i = emails.indexOf(email);
  if (i === -1) return;
  const row = i + 2, name = sh.getRange(row, 2).getValue();
  const key = keyForRow_(sh, row), code = otp_();
  cache.put("otp-" + email, JSON.stringify({ c: code, k: key, n: 0 }), 1800);   // sign-in code, 30 minutes, 5 tries
  sendAppLink_(name, email, appLink_(s, key), false, code);
  cache.put("link-" + email, "1", 300);
  cache.put(dayKey, String(today + 1), 90000);
  cache.put(hourKey, String(sent + 1), 3700);
}

function sendAppLink_(name, email, link, isTest, code) {
  const first = first_(name), n = esc_(first);
  code = code || "000000";
  const html = shell_(`
<h1 class="nv-h" style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">Your Nouveau app, <i>${n}</i>.</h1>
<p style="margin:0 0 8px">Your sign-in code:</p>
<p class="nv-h" style="margin:0 0 12px;font:500 34px/1.2 Arial,sans-serif;letter-spacing:8px;color:${NAVY}">${code}</p>
<p style="margin:0 0 24px">Type it in the Nouveau app where you asked for it. It works for 30 minutes. If you use Nouveau from your home screen, enter the code there: the home-screen app and the browser keep separate data.</p>
<p style="margin:0 0 12px">Or open the app in this browser:</p>
<p style="margin:0 0 24px">${button_(link, "Open the Nouveau app")}</p>
<p class="nv-m" style="margin:0;font-size:14px;color:${MUTED}">This link is personal. Please don't share it. If you didn't ask for it, you can ignore this email.</p>`);
  MailApp.sendEmail({
    to: email, name: "Nouveau", subject: `${isTest ? "[TEST] " : ""}Your Nouveau sign-in code: ${code}`, htmlBody: html,
    body: `Your Nouveau app, ${first}.\n\nYour sign-in code: ${code}\nType it in the Nouveau app where you asked for it. It works for 30 minutes. If you use Nouveau from your home screen, enter the code there.\n\nOr open the app in this browser:\n${link}\n\nThis link is personal. Please don't share it.${FOOT_TEXT}`
  });
}

/** App button for the member emails, only when "App link" is set in Settings. */
function appBlock_(s, key) {
  const link = appLink_(s, key);
  return link ? `<p style="margin:24px 0 0"><span class="nv-h" style="display:block;margin:0 0 8px;font-weight:500;color:${NAVY}">Track your reading in the Nouveau app</span>${button_(link, "Open the app")}</p>` : "";
}
function appText_(s, key) { const link = appLink_(s, key); return link ? `\nNouveau app (your personal link): ${link}` : ""; }

/* ---------- Club features: scores, leaderboard, King/Queen pick, events, League ---------- */

const SCORE_HEAD = ["Time", "App key", "Name", "City", "Book", "Set", "Score", "Total"];
const PICK_HEAD = ["Time", "App key", "Name", "Title", "Won with", "Next book", "Next author"];
const EVENT_HEAD = ["Date", "Time", "Title", "Chapter", "Venue", "Details", "Link", "Status"];
const LEAGUE_HEAD = ["Time", "Club", "Country", "City", "Members", "Current title", "Points", "Contact name", "Contact email", "Social", "Format", "Status",
  "Club code", "Review token", "Invite sent", "Decided",
  "Host code", "Tagline", "Accent", "Logo", "Book title", "Book author", "Book cover", "Book starts", "Book ends", "League visible", "Updated", "Book id", "Club format"];
const LG = { club: 2, country: 3, city: 4, members: 5, title: 6, points: 7, contact: 8, email: 9, social: 10, format: 11, status: 12, code: 13, token: 14, invited: 15, decided: 16,
  host: 17, tagline: 18, accent: 19, logo: 20, bookTitle: 21, bookAuthor: 22, bookCover: 23, bookStarts: 24, bookEnds: 25, visible: 26, updated: 27, bookId: 28, clubFormat: 29 };
const CLUB_MEMBER_HEAD = ["Joined", "Club code", "Club", "Device", "Name"];
const JOINS_PER_DAY = 20;            // new members per club per day

function tab_(name, head) {
  const b = book_();
  let t = b.getSheetByName(name);
  if (!t) {
    t = b.insertSheet(name);
    widen_(t, head.length);
    t.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold");
    t.setFrozenRows(1);
  }
  widen_(t, head.length);
  return t;
}
/** New tabs have 26 columns; a wider header (League clubs has 28) needs room before any read or write. */
function widen_(t, n) { const m = t.getMaxColumns(); if (m < n) t.insertColumnsAfter(m, n - m); }
/** Nouveau for clubs is switched on in the Settings tab ("Clubs live" = Yes). Until then no host codes, host emails or club endpoints. */
function clubsLive_() { return /^yes$/i.test(String(settings_()["Clubs live"] || "").trim()); }
function rows_(t, n) { return t.getLastRow() < 2 ? [] : t.getRange(2, 1, t.getLastRow() - 1, n).getValues(); }
function cell_(v, max) { const s = String(v == null ? "" : v).trim().slice(0, max || 200); return /^[=+\-@]/.test(s) ? "'" + s : s; }

/** Run once: creates the Scores, Picks, Events and League clubs tabs. Safe to run again. */
function setupClubTabs() {
  tab_("Scores", SCORE_HEAD);
  tab_("Picks", PICK_HEAD);
  const ev = tab_("Events", EVENT_HEAD);
  ev.getRange("H2:H500").setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Draft", "Published"]).build());
  const lg = leagueTab_();
  tab_("Club members", CLUB_MEMBER_HEAD);
  tab_("Swap rounds", SWAP_ROUND_HEAD).getRange("F2:F500").setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Draft", "Open", "Drawn", "Too few", "Done"]).build());
  tab_("Swap entries", SWAP_ENTRY_HEAD);
  tab_("Insights", INSIGHT_HEAD).getRange("J2:J2000").setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Auto", "Edited", "Hidden"]).build());
  const rv = tab_("Reviews", REVIEW_HEAD);
  rv.getRange("K2:K2000").setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Shown", "Hidden", "Test"]).build());
  lg.getRange("L2:L500").setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Pending", "Approved", "Declined"]).build());
  console.log("Club tabs ready.");
}

/** Row for a member key, or null. */
function memberByKey_(key) {
  if (!/^[a-f0-9]{32}$/.test(key)) return null;
  const sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const r = sh.getRange(2, 1, n, KEY_COL).getValues().find(x => String(x[KEY_COL - 1]).trim() === key);
  return r ? { name: first_(r[1]), city: String(r[3] || "") } : null;
}

function appPost_(d) {
  if (d.type === "syncget") return syncGet_(d);
  if (d.type === "summary") return summary_(d);
  if (d.type === "checkin" || d.type === "stats") {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try { return d.type === "checkin" ? checkin_(d) : saveStats_(d); } finally { lock.releaseLock(); }
  }
  if (d.type === "swapjoin" || d.type === "swapleave" || d.type === "swapmark") {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try { return d.type === "swapjoin" ? swapJoin_(d) : d.type === "swapleave" ? swapLeave_(d) : swapMark_(d); }
    finally { lock.releaseLock(); }
  }
  if (d.type === "insight") {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try { return saveInsight_(d); } finally { lock.releaseLock(); }
  }
  if (d.type === "syncput" || d.type === "pairstart" || d.type === "pairclaim") {
    const lock = LockService.getScriptLock(); lock.waitLock(15000);
    try { return d.type === "syncput" ? syncPut_(d) : d.type === "pairstart" ? pairStart_(d) : pairClaim_(d); }
    finally { lock.releaseLock(); }
  }
  if (d.type === "review") {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try { return saveReview_(d); } finally { lock.releaseLock(); }
  }
  if (d.type === "clubscore") return clubPost_(d);              // no lock: appends only (trivia nights)
  if (/^(hostget|clubsave|clubevent|clubquiz|clubmember|clubprogress|clubshelf)$/.test(d.type || "")) {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try { return clubPost_(d); } finally { lock.releaseLock(); }
  }
  if (d.type === "decide" || d.type === "clubjoin" || d.type === "clubleave") {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      if (d.type === "decide") return decide_(String(d.t || ""), String(d.d || ""));
      if (d.type === "clubjoin") return clubJoin_(d);
      return clubLeave_(d);
    } finally { lock.releaseLock(); }
  }
  const m = memberByKey_(String(d.key || ""));
  if (!m) return { ok: false, reason: "unknown member" };
  if (d.type === "score") return saveScore_(d, m);              // no script lock: many members finish a quiz at once (trivia nights)
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (d.type === "pick") return savePick_(d, m);
  } finally { lock.releaseLock(); }
  return { ok: false };
}

/** Saves a quiz score without the script lock, so a room full of members can submit at once.
 *  appendRow is atomic in Sheets; first attempts are enforced when scores are read (leaderboard_ keeps the
 *  earliest row per member, book and set), and a short cache check skips most repeat sends. */
function saveScore_(d, m) {
  const book = cell_(d.book, 120), set = cell_(d.set, 60);
  const total = Math.max(1, Math.min(50, Math.floor(Number(d.total) || 0)));
  const score = Math.max(0, Math.min(total, Math.floor(Number(d.score) || 0)));
  if (!book || !set) return { ok: false };
  const cache = CacheService.getScriptCache(), ck = "sc-" + hash_(d.key + "|" + book + "|" + set);
  if (cache.get(ck)) return { ok: true, counted: false };
  tab_("Scores", SCORE_HEAD).appendRow([new Date(), d.key, cell_(d.name || m.name, 40), cell_(m.city, 60), book, set, score, total]);
  cache.put(ck, "1", 21600);
  return { ok: true, counted: true };
}

/** "Sat 26 Dec" style date from the Settings tab to a Date (nearest year). */
/** When a session starts ("Sun 20 Dec" + "8:45 PM WAT", read in the script's Lagos time zone); null if unknown. */
function sessionStart_(row) {
  const d = sheetDate_(row[0]);
  if (!d) return null;
  const m = String(row[2] || "").match(/(\d{1,2})(?::(\d{2}))?\s*(AM|PM)/i);
  if (!m) return null;
  d.setHours(Number(m[1]) % 12 + (m[3].toUpperCase() === "PM" ? 12 : 0), Number(m[2] || 0), 0, 0);
  return d;
}
/** A session is done one hour after it starts (end of its day when it has no time). */
function sessionDone_(row, now) {
  now = now || new Date();
  const start = sessionStart_(row);
  if (start) return now.getTime() >= start.getTime() + 3600000;
  const d = sheetDate_(row[0]);
  return !!d && now.getTime() >= d.getTime() + 86400000;
}

function sheetDate_(text) {
  const m = String(text).match(/(\d{1,2})\s+([A-Za-z]{3})/);
  if (!m) return null;
  const mi = ["jan","feb","mar","apr","may","jun","jul","aug","sep","oct","nov","dec"].indexOf(m[2].toLowerCase());
  if (mi < 0) return null;
  const now = new Date();
  let best = null;
  [now.getFullYear() - 1, now.getFullYear(), now.getFullYear() + 1].forEach(y => {
    const d = new Date(y, mi, Number(m[1]));
    if (!best || Math.abs(d - now) < Math.abs(best - now)) best = d;
  });
  return best;
}

/** The leaderboard closes at the end of the day of the month's last session, unless "Leaderboard closes" is set in Settings. */
function closeDate_(s) {
  let d = s["Leaderboard closes"] ? sheetDate_(s["Leaderboard closes"]) || new Date(s["Leaderboard closes"]) : null;
  if (!d || isNaN(d)) { const last = s.sessions[s.sessions.length - 1]; d = last ? sheetDate_(last[0]) : null; }
  if (!d) return "";
  d.setHours(23, 59, 59, 0);
  return d.toISOString();
}

/** Top 3 for a book: total of first-attempt scores across its quiz sets, ties to whoever reached it first. */
function leaderboard_(book) {
  const s = settings_();
  const t = book_().getSheetByName("Scores");
  const by = {};
  const firsts = {};                                            // earliest row per member and set: only first attempts count
  if (t) rows_(t, SCORE_HEAD.length).filter(r => r[4] === book).forEach(r => {
    const f = r[1] + "|" + r[5], at = r[0] instanceof Date ? r[0].getTime() : Date.parse(r[0]);
    if (!firsts[f] || at < firsts[f].at) firsts[f] = { at, r };
  });
  Object.keys(firsts).map(f => firsts[f].r).forEach(r => {
    const k = r[1], at = r[0] instanceof Date ? r[0].getTime() : Date.parse(r[0]);
    const x = by[k] || (by[k] = { name: r[2], city: r[3], score: 0, total: 0, sets: 0, at: 0 });
    x.name = r[2] || x.name; x.score += Number(r[6]) || 0; x.total += Number(r[7]) || 0; x.sets++; x.at = Math.max(x.at, at);
  });
  const top = Object.keys(by).map(k => Object.assign({ key: k }, by[k]))
    .sort((a, b) => b.score - a.score || a.at - b.at).slice(0, 3);
  const closes = closeDate_(s);
  const final = !!closes && new Date() > new Date(closes) && book === s["Book title"];
  const picks = book_().getSheetByName("Picks");
  const pick = picks ? rows_(picks, PICK_HEAD.length).filter(r => r[4] === book).pop() : null;
  return {
    ok: true, book, final, closes,
    top: top.map((x, i) => ({ rank: i + 1, name: x.name, city: x.city, score: x.score, total: x.total, sets: x.sets, you: false, keyHash: hash_(x.key) })),
    crown: pick ? { name: pick[2], title: pick[3], nextTitle: pick[5], nextAuthor: pick[6] } : null
  };
}
function hash_(k) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, "nv:" + k)).slice(0, 12); }

/** The number 1 for the current book, once its leaderboard has closed, chooses next month's book. */
function savePick_(d, m) {
  const s = settings_(), book = s["Book title"];
  const lb = leaderboard_(book);
  if (!lb.final) return { ok: false, reason: "leaderboard still open" };
  if (lb.crown) return { ok: false, reason: "already chosen" };
  if (!lb.top.length || lb.top[0].keyHash !== hash_(d.key)) return { ok: false, reason: "not the winner" };
  const title = cell_(d.nextTitle, 120), author = cell_(d.nextAuthor, 80), crown = d.title === "King" ? "King" : "Queen";
  if (!title) return { ok: false, reason: "missing title" };
  const name = cell_(d.name || m.name, 40);
  tab_("Picks", PICK_HEAD).appendRow([new Date(), d.key, name, crown, book, title, author]);
  setSetting_("Next book title", title);
  setSetting_("Next book author", author);
  setSetting_("Next book chosen by", `${crown} ${name}`);
  try {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), `Next book chosen: ${title}`,
      `${crown} ${name} won the ${book} quiz and chose the next book:\n\n${title}${author ? " by " + author : ""}\n\nIt is now in the Settings tab as "Next book title". Move it to "Book title" when the new month starts.`);
  } catch (err) { console.error("Pick email failed: " + err); }
  return { ok: true };
}

/** Writes a key/value row in the Settings tab (above the sessions table). */
function setSetting_(key, value) {
  const st = book_().getSheetByName("Settings");
  if (!st) return;
  const vals = st.getRange(1, 1, Math.max(1, st.getLastRow()), 2).getValues();
  const i = vals.findIndex(r => String(r[0]).trim() === key);
  if (i >= 0) { st.getRange(i + 1, 2).setValue(value); return; }
  const sessionsAt = vals.findIndex(r => String(r[0]).trim() === "Session date");
  const at = sessionsAt > 0 ? sessionsAt : vals.length;     // insert before the blank row above the sessions table
  st.insertRowBefore(Math.max(2, at));
  st.getRange(Math.max(2, at), 1, 1, 2).setValues([[key, value]]);
}

function events_() {
  const t = book_().getSheetByName("Events");
  if (!t) return [];
  return t.getLastRow() < 2 ? [] : t.getRange(2, 1, t.getLastRow() - 1, EVENT_HEAD.length).getDisplayValues()
    .filter(r => /^published$/i.test(r[7]) && r[0] && r[2])
    .map(r => ({ date: r[0], time: r[1], title: r[2], chapter: r[3] || "All", venue: r[4], details: r[5], link: r[6] }));
}

/* ---------- Account sync and device linking (app) ----------
 * Sync: each linked member's reading data (library list, positions, settings, reading log, quiz results,
 * passport photo) is kept as one JSON document in the "Sync" tab, so a second device sees the same library.
 * Book and audio files are never sent here; they stay on members' devices.
 * The app merges; the script only stores, with a revision number so two devices can't overwrite each other.
 * Device linking: a signed-in device asks for a pairing code (10 minutes, one use); the new device scans
 * the QR or types the code and receives the member's key.
 */
const SYNC_HEAD = ["Key", "Updated", "Rev", "Size", "Data 1", "Data 2", "Data 3", "Data 4", "Data 5", "Data 6"];
const SYNC_CHUNK = 45000, SYNC_PARTS = 6;

function syncRow_(t, key) {
  const n = t.getLastRow() - 1;
  if (n < 1) return 0;
  const keys = t.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < n; i++) if (String(keys[i][0]) === key) return i + 2;
  return 0;
}

function syncGet_(d) {
  const key = String(d.key || "");
  if (!memberByKey_(key)) return { ok: false };
  const t = tab_("Sync", SYNC_HEAD), row = syncRow_(t, key);
  if (!row) return { ok: true, rev: 0, data: null };
  const v = t.getRange(row, 1, 1, SYNC_HEAD.length).getValues()[0];
  return { ok: true, rev: Number(v[2]) || 0, data: v.slice(4).map(String).join("") || null };
}

function syncPut_(d) {
  const key = String(d.key || ""), data = String(d.data || ""), rev = Number(d.rev) || 0;
  if (!memberByKey_(key) || !data || data.length > SYNC_CHUNK * SYNC_PARTS) return { ok: false, reason: data.length > SYNC_CHUNK * SYNC_PARTS ? "too-big" : "" };
  try { JSON.parse(data); } catch (e) { return { ok: false }; }
  const t = tab_("Sync", SYNC_HEAD);
  let row = syncRow_(t, key);
  const current = row ? Number(t.getRange(row, 3).getValue()) || 0 : 0;
  if (current !== rev) return Object.assign(syncGet_(d), { ok: false, conflict: true });
  const parts = [];
  for (let i = 0; i < SYNC_PARTS; i++) parts.push(data.slice(i * SYNC_CHUNK, (i + 1) * SYNC_CHUNK));
  const rec = [key, new Date(), current + 1, data.length].concat(parts);
  if (!row) { t.appendRow(rec); row = t.getLastRow(); }
  t.getRange(row, 1, 1, rec.length).setNumberFormat("@").setValues([rec.map(String)]);
  t.getRange(row, 2).setValue(new Date());
  return { ok: true, rev: current + 1 };
}

function pairStart_(d) {
  const key = String(d.key || "");
  if (!memberByKey_(key)) return { ok: false };
  const cache = CacheService.getScriptCache(), ck = "pairn-" + key, n = Number(cache.get(ck) || 0);
  if (n >= 10) return { ok: false, reason: "busy" };                       // 10 codes per member per hour
  cache.put(ck, String(n + 1), 3600);
  const A = "ABCDEFGHJKMNPQRSTUVWXYZ23456789";
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + key);
  let code = ""; for (let i = 0; i < 8; i++) code += A[(b[i] + 256) % A.length];
  cache.put("pair-" + code, key, 600);
  return { ok: true, code, expiresIn: 600 };
}

function pairClaim_(d) {
  const code = String(d.code || "").toUpperCase().replace(/[^A-Z0-9]/g, "");
  if (!/^[A-Z2-9]{8}$/.test(code)) return { ok: false };
  const cache = CacheService.getScriptCache(), hk = "pairtry-" + Utilities.formatDate(new Date(), TZ, "yyyyMMddHH");
  const tries = Number(cache.get(hk) || 0);
  if (tries >= 200) return { ok: false, reason: "busy" };                   // guards against guessing
  cache.put(hk, String(tries + 1), 3700);
  const key = cache.get("pair-" + code);
  if (!key) return { ok: false, reason: "expired" };
  cache.remove("pair-" + code);
  return Object.assign(profile_(key), { key });
}

/* ---------- BookSwap (app) ----------
 * Quarterly, city-only book exchange in a ring: everyone in a round gives one book and receives one,
 * and books change hands at that city's meet.
 * Owner: add a row to "Swap rounds" (or run openSwapRound("Abuja", "2027-03-20", "2027-03-28")).
 *   Status Open = members can join until "Closes"; the daily run draws it after that (needs 3+ people).
 * Members join from the app's Club tab with the book they'll bring. After the draw each sees who they're
 * bringing a book for (first name) and which book is coming to them, then marks Handed over / Received.
 */
const SWAP_ROUND_HEAD = ["Round", "City", "Opens", "Closes", "Meet date", "Status", "Drawn", "Notes"];
const SWAP_ENTRY_HEAD = ["Joined", "Round", "Key", "Name", "City", "Title", "Author", "Condition", "Note", "Gives to", "Receives from", "Handed over", "Received", "Status"];
const SW = { round: 2, key: 3, name: 4, city: 5, title: 6, author: 7, condition: 8, note: 9, givesTo: 10, from: 11, handed: 12, received: 13, status: 14 };
const SWAP_CHAPTERS = [
  ["Lagos", /lagos|ikeja|lekki|yaba|ikoyi|victoria island|surulere/i], ["Abuja", /abuja|fct|garki|wuse|maitama|gwarinpa|asokoro/i],
  ["Kaduna", /kaduna|zaria/i], ["Ilorin", /ilorin|kwara/i], ["London", /london/i], ["Birmingham", /birmingham/i], ["Ottawa", /ottawa/i],
  ["Toronto", /toronto|mississauga|brampton|scarborough/i], ["Philadelphia", /philadelphia|philly/i], ["Miami", /miami/i], ["Berlin", /berlin/i]
];
const chapterOf_ = city => { const c = SWAP_CHAPTERS.find(x => x[1].test(String(city || ""))); return c ? c[0] : ""; };
const dateOnly_ = v => (v && typeof v.getTime === "function") ? Utilities.formatDate(v, TZ, "yyyy-MM-dd") : String(v || "").slice(0, 10);
const endOfDay_ = v => { const s = dateOnly_(v); return s ? new Date(s + "T23:59:59+01:00").getTime() : 0; };

function swapRounds_() {
  const t = tab_("Swap rounds", SWAP_ROUND_HEAD);
  return t.getLastRow() < 2 ? [] : t.getRange(2, 1, t.getLastRow() - 1, SWAP_ROUND_HEAD.length).getValues()
    .map((r, i) => ({ row: i + 2, id: String(r[0]), city: String(r[1]), opens: dateOnly_(r[2]), closes: dateOnly_(r[3]), meet: dateOnly_(r[4]), status: String(r[5] || "Draft") }))
    .filter(r => r.id && r.city);
}
function swapEntries_() {
  const t = tab_("Swap entries", SWAP_ENTRY_HEAD);
  return { t, rows: t.getLastRow() < 2 ? [] : t.getRange(2, 1, t.getLastRow() - 1, SWAP_ENTRY_HEAD.length).getValues() };
}

/** What a member sees: their city's current round, their entry and (after the draw) their match. */
function swaps_(key) {
  const m = memberByKey_(key);
  if (!m) return { ok: false };
  const city = chapterOf_(m.city);
  if (!city) return { ok: true, city: "", round: null };
  const now = Date.now();
  const rounds = swapRounds_().filter(r => r.city.toLowerCase() === city.toLowerCase() && /^(open|drawn|too few)$/i.test(r.status)
    && (!r.opens || endOfDay_(r.opens) - 864e5 < now) && (!/^drawn$/i.test(r.status) || !r.meet || endOfDay_(r.meet) + 14 * 864e5 > now));
  const round = rounds.sort((a, b) => (b.closes > a.closes ? 1 : -1))[0];
  if (!round) return { ok: true, city, round: null };
  const { rows } = swapEntries_();
  const inRound = rows.filter(r => String(r[SW.round - 1]) === round.id);
  const me = inRound.find(r => r[SW.key - 1] === key);
  const out = { ok: true, city, round: { id: round.id, closes: round.closes, meet: round.meet, status: round.status, open: /^open$/i.test(round.status) && endOfDay_(round.closes) >= now, count: inRound.length }, entry: null, match: null };
  if (me) out.entry = { title: String(me[SW.title - 1]), author: String(me[SW.author - 1]), condition: String(me[SW.condition - 1]), note: String(me[SW.note - 1]),
    handed: !!me[SW.handed - 1], received: !!me[SW.received - 1] };
  if (me && /^drawn$/i.test(round.status)) {
    const to = inRound.find(r => r[SW.key - 1] === me[SW.givesTo - 1]);
    const from = inRound.find(r => r[SW.key - 1] === me[SW.from - 1]);
    if (to && from) out.match = { givesTo: first_(to[SW.name - 1]),
      receives: { title: String(from[SW.title - 1]), author: String(from[SW.author - 1]), condition: String(from[SW.condition - 1]), note: String(from[SW.note - 1]), from: first_(from[SW.name - 1]), handed: !!from[SW.handed - 1] } };
  }
  return out;
}

function swapJoin_(d) {
  const key = String(d.key || ""), m = memberByKey_(key);
  if (!m) return { ok: false };
  const st = swaps_(key);
  if (!st.round || !st.round.open) return { ok: false, reason: "closed" };
  const title = cell_(String(d.title || "").trim(), 120), author = cell_(String(d.author || "").trim(), 80);
  if (!title) return { ok: false, reason: "title" };
  const condition = ["Like new", "Good", "Well loved"].indexOf(String(d.condition)) >= 0 ? String(d.condition) : "Good";
  const { t, rows } = swapEntries_();
  const i = rows.findIndex(r => String(r[SW.round - 1]) === st.round.id && r[SW.key - 1] === key);
  const rec = [new Date(), st.round.id, key, m.name, st.city, title, author, condition, cell_(String(d.note || "").replace(/\s+/g, " ").trim(), 200), "", "", "", "", "Joined"];
  if (i >= 0) t.getRange(i + 2, 1, 1, rec.length).setValues([rec]); else t.appendRow(rec);
  return swaps_(key);
}
function swapLeave_(d) {
  const key = String(d.key || ""), st = swaps_(key);
  if (!st.ok || !st.round || !st.round.open) return { ok: false, reason: "closed" };
  const { t, rows } = swapEntries_();
  for (let i = rows.length - 1; i >= 0; i--) if (String(rows[i][SW.round - 1]) === st.round.id && rows[i][SW.key - 1] === key) t.deleteRow(i + 2);
  return swaps_(key);
}
function swapMark_(d) {
  const key = String(d.key || ""), st = swaps_(key);
  if (!st.ok || !st.round || !/^drawn$/i.test(st.round.status) || (d.what !== "handed" && d.what !== "received")) return { ok: false };
  const { t, rows } = swapEntries_();
  const i = rows.findIndex(r => String(r[SW.round - 1]) === st.round.id && r[SW.key - 1] === key);
  if (i < 0) return { ok: false };
  t.getRange(i + 2, d.what === "handed" ? SW.handed : SW.received).setValue(new Date());
  return swaps_(key);
}

/** Titles already in a member's synced library (so the draw doesn't hand them a book they have). */
function ownedTitles_(key) {
  try {
    const r = syncGet_({ key });
    if (!r.ok || !r.data) return [];
    return Object.values(JSON.parse(r.data).books || {}).map(b => bookKey_(b.title, b.author));
  } catch (e) { return []; }
}

/** The draw: a random ring per round, avoiding books people already own and last round's pairings. */
function drawSwaps_() {
  const now = Date.now(), rounds = swapRounds_(), rt = book_().getSheetByName("Swap rounds");
  const { t, rows } = swapEntries_();
  rounds.filter(r => /^open$/i.test(r.status) && r.closes && endOfDay_(r.closes) < now).forEach(round => {
    const idx = rows.map((r, i) => i).filter(i => String(rows[i][SW.round - 1]) === round.id);
    if (idx.length < 3) { rt.getRange(round.row, 6).setValue("Too few"); return; }
    const people = idx.map(i => ({ i, key: rows[i][SW.key - 1], book: bookKey_(rows[i][SW.title - 1], rows[i][SW.author - 1]), owns: ownedTitles_(rows[i][SW.key - 1]) }));
    const past = {};
    rows.forEach(r => { if (String(r[SW.round - 1]) !== round.id && r[SW.givesTo - 1]) past[r[SW.key - 1] + ">" + r[SW.givesTo - 1]] = true; });
    let best = null, bestBad = Infinity;
    for (let attempt = 0; attempt < 400 && bestBad > 0; attempt++) {
      const order = people.slice();
      for (let k = order.length - 1; k > 0; k--) { const j = Math.floor(Math.random() * (k + 1)); const x = order[k]; order[k] = order[j]; order[j] = x; }
      let bad = 0;
      for (let k = 0; k < order.length; k++) {
        const giver = order[k], taker = order[(k + 1) % order.length];
        if (taker.owns.indexOf(giver.book) >= 0 || taker.book === giver.book) bad += 10;
        if (past[giver.key + ">" + taker.key]) bad += 1;
      }
      if (bad < bestBad) { bestBad = bad; best = order; }
    }
    for (let k = 0; k < best.length; k++) {
      const giver = best[k], taker = best[(k + 1) % best.length];
      t.getRange(giver.i + 2, SW.givesTo).setValue(taker.key);
      t.getRange(taker.i + 2, SW.from).setValue(giver.key);
      t.getRange(giver.i + 2, SW.status).setValue("Drawn");
    }
    rt.getRange(round.row, 6).setValue("Drawn");
    rt.getRange(round.row, 7).setValue(new Date());
    best.forEach((p, k) => {
      const r = rows[p.i], from = rows[best[(k - 1 + best.length) % best.length].i], to = rows[best[(k + 1) % best.length].i];
      try { sendSwapMatch_(r, to, from, round); } catch (err) { console.error("Swap email failed: " + err); }
    });
  });
}

function sendSwapMatch_(me, to, from, round) {
  const email = emailForKey_(me[SW.key - 1]);
  if (!email || MailApp.getRemainingDailyQuota() < 5) return;
  const s = settings_(), meet = round.meet ? Utilities.formatDate(new Date(round.meet + "T12:00:00+01:00"), TZ, "EEE d MMM") : "the next meet";
  const link = s["App link"] ? `${s["App link"]}#/club` : SITE;
  const name = first_(me[SW.name - 1]), toName = first_(to[SW.name - 1]);
  const rTitle = String(from[SW.title - 1]), rAuthor = String(from[SW.author - 1]);
  MailApp.sendEmail({ to: email, name: "Nouveau", subject: `Your BookSwap match, ${round.city}`,
    body: `Hi ${name},\n\nThe ${round.city} BookSwap has been drawn.\n\nYou're bringing "${me[SW.title - 1]}" for ${toName}.\nComing to you: "${rTitle}"${rAuthor ? " by " + rAuthor : ""}.\n\nBring your book to the meet on ${meet}. Mark it as handed over in the app's Club tab: ${link}${FOOT_TEXT}`,
    htmlBody: shell_(`<p class="nv-h" style="margin:0 0 16px;font:300 26px/1.3 Arial,sans-serif;color:${NAVY}">Your BookSwap match</p>
<p style="margin:0 0 14px">Hi ${esc_(name)}, the ${esc_(round.city)} BookSwap has been drawn.</p>
<p style="margin:0 0 8px">You're bringing <b>${esc_(me[SW.title - 1])}</b> for <b>${esc_(toName)}</b>.</p>
<p style="margin:0 0 20px">Coming to you: <b>${esc_(rTitle)}</b>${rAuthor ? " by " + esc_(rAuthor) : ""}.</p>
<p style="margin:0 0 24px">Bring your book to the meet on <b>${esc_(meet)}</b>.</p>
<p style="margin:0">${button_(link, "See it in the app")}</p>`) });
}
function emailForKey_(key) {
  const sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return "";
  const r = sh.getRange(2, 1, n, KEY_COL).getValues().find(x => String(x[KEY_COL - 1]).trim() === key);
  return r ? String(r[2]).trim() : "";
}

/** Run from the editor: opens a round, e.g. openSwapRound("Abuja", "2027-03-20", "2027-03-28"). */
function openSwapRound(city, closes, meetDate) {
  const t = tab_("Swap rounds", SWAP_ROUND_HEAD);
  const id = `${city}-${String(closes).slice(0, 7)}`;
  t.appendRow([id, city, Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd"), closes, meetDate || "", "Open", "", ""]);
  console.log("Opened " + id);
}
/** Run from the editor: draws any round whose closing date has passed (the daily run does this too). */
function drawSwapsNow() { drawSwaps_(); console.log("Draw done."); }

/* ---------- Book insight (app) ----------
 * "About this book" on book pages: synopsis, first published, pages and subjects.
 * The first reader to open a book fetches the details from Open Library in their browser and the app saves
 * them here, so everyone else reads them from this "Insights" tab. Edit a row's Synopsis and set Status to
 * "Edited" to write your own (it is then never replaced); "Hidden" shows nothing.
 */
const INSIGHT_HEAD = ["Book", "Title", "Author", "Synopsis", "First published", "Pages", "Subjects", "Source", "Fetched", "Status"];
const INSIGHT_MAX_AGE_DAYS = 60;

function insightRow_(t, key) {
  const n = t.getLastRow() - 1;
  if (n < 1) return 0;
  const keys = t.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < n; i++) if (String(keys[i][0]) === key) return i + 2;
  return 0;
}

function insight_(key) {
  if (!/^[a-z0-9 |]{1,160}$/.test(key)) return { ok: false };
  const t = book_().getSheetByName("Insights");
  const row = t ? insightRow_(t, key) : 0;
  if (!row) return { ok: true, insight: null, stale: true };
  const r = t.getRange(row, 1, 1, INSIGHT_HEAD.length).getValues()[0];
  const status = String(r[9] || "Auto");
  if (/^hidden$/i.test(status)) return { ok: true, insight: null, stale: false, hidden: true };
  const fetched = typeof r[8].getTime === "function" ? r[8].getTime() : 0;
  return {
    ok: true,
    stale: !/^edited$/i.test(status) && Date.now() - fetched > INSIGHT_MAX_AGE_DAYS * 864e5,
    insight: { synopsis: String(r[3] || ""), year: String(r[4] || ""), pages: Number(r[5]) || 0, subjects: String(r[6] || "").split(/\s*;\s*/).filter(String),
      source: /^edited$/i.test(status) ? "Nouveau" : String(r[7] || ""), edited: /^edited$/i.test(status) }
  };
}

/** Saves details a reader's app fetched, unless Nouveau has edited or hidden that book. */
function saveInsight_(d) {
  const key = bookKey_(d.title, d.author);
  if (!key) return { ok: false };
  if (!memberByKey_(String(d.key || ""))) return insight_(key);            // only linked members' apps fill the shared cache; guests keep their own copy
  const cache = CacheService.getScriptCache(), ik = "ins-" + Utilities.formatDate(new Date(), TZ, "yyyyMMddHH") + "-" + hash_(d.key);
  const ni = Number(cache.get(ik) || 0);
  if (ni >= 20) return insight_(key);
  cache.put(ik, String(ni + 1), 3700);
  const clean = (s, n) => noLinks_(String(s || "").replace(/<[^>]*>/g, " ").replace(/\s+/g, " ")).slice(0, n);
  const synopsis = clean(d.synopsis, 1500), subjects = (Array.isArray(d.subjects) ? d.subjects : []).map(s => clean(s, 40)).filter(String).slice(0, 6).join("; ");
  const year = clean(d.year, 4).replace(/\D/g, ""), pages = Math.min(5000, Math.max(0, Math.round(Number(d.pages) || 0)));
  if (!synopsis && !pages && !subjects) return { ok: false };
  const t = tab_("Insights", INSIGHT_HEAD);
  const row = insightRow_(t, key);
  if (row) {
    const status = String(t.getRange(row, 10).getValue() || "Auto");
    if (/^(edited|hidden)$/i.test(status)) return insight_(key);
    const fetched = t.getRange(row, 9).getValue();
    if (fetched && typeof fetched.getTime === "function" && Date.now() - fetched.getTime() < INSIGHT_MAX_AGE_DAYS * 864e5) return insight_(key);
  }
  const rec = [key, cell_(d.title, 120), cell_(d.author, 80), cell_(synopsis, 1500), year, pages || "", cell_(subjects, 300), "Open Library", new Date(), "Auto"];
  if (row) t.getRange(row, 1, 1, rec.length).setValues([rec]); else t.appendRow(rec);
  return insight_(key);
}

/* ---------- Book ratings and short reviews (app) ----------
 * One review per reader (device) per book; posting again updates it, rating 0 removes it.
 * Shown to everyone straight away. To hide one, set its Status to "Hidden" in the "Reviews" tab.
 * Reviews from the testing copy are saved with Status "Test" and only the testing copy shows them.
 */
const REVIEW_HEAD = ["Time", "Book", "Title", "Author", "Rating", "Review", "Name", "From", "Device", "Member", "Status"];
const MAX_REVIEWS_PER_HOUR = 300;                              // across everyone (a backstop); each member also has their own limit
const MAX_REVIEWS_PER_MEMBER_HOUR = 10;
/** Removes links, email addresses and phone numbers from text members post (scam and spam protection). */
function noLinks_(s) { return String(s || "").replace(/\b(?:https?:\/\/|www\.)\S+/gi, "").replace(/\b[\w.%+-]+@[\w.-]+\.[a-z]{2,}\b/gi, "").replace(/\b[\w-]+\.(?:com|net|org|ng|io|co|xyz|link|ly|me|app|info|biz)(?:\/\S*)?\b/gi, "").replace(/\+?\d[\d\s().-]{7,}\d/g, "").replace(/\s{2,}/g, " ").trim(); }

function bookKey_(title, author) {
  const norm = s => String(s || "").toLowerCase().normalize("NFKD").replace(/[̀-ͯ]/g, "").replace(/^(the|a|an) /, "").replace(/[^a-z0-9]+/g, " ").trim();
  const t = norm(title), a = norm(author);
  return t ? (t + "|" + a).slice(0, 160) : "";
}

function reviews_(key, test, device) {
  if (!/^[a-z0-9 |]{1,160}$/.test(key)) return { ok: false };
  const t = book_().getSheetByName("Reviews");
  const rows = t ? rows_(t, REVIEW_HEAD.length) : [];
  const mine = /^[a-f0-9]{32}$/.test(device) ? device : "";
  const list = rows.filter(r => r[1] === key && (/^shown$/i.test(r[10]) || (test && /^test$/i.test(r[10]))));
  const avg = list.length ? list.reduce((s, r) => s + Number(r[4] || 0), 0) / list.length : 0;
  const recent = list.filter(r => String(r[5]).trim()).sort((a, b) => new Date(b[0]) - new Date(a[0])).slice(0, 20)
    .map(r => ({ name: r[6], from: r[7], rating: Number(r[4]), text: String(r[5]), date: typeof r[0].getTime === "function" ? Utilities.formatDate(r[0], TZ, "yyyy-MM-dd") : "", mine: !!mine && r[8] === mine }));
  const own = mine ? rows.find(r => r[1] === key && r[8] === mine) : null;
  return { ok: true, count: list.length, avg: Math.round(avg * 10) / 10, reviews: recent,
    own: own ? { rating: Number(own[4]), text: String(own[5]), hidden: /^hidden$/i.test(own[10]) } : null };
}

function saveReview_(d) {
  const key = bookKey_(d.title, d.author), device = String(d.device || ""), rating = Math.round(Number(d.rating));
  if (!key || !/^[a-f0-9]{32}$/.test(device) || !(rating >= 0 && rating <= 5)) return { ok: false };
  const memberKey = String(d.key || ""), isMember = !!memberByKey_(memberKey);
  if (!isMember && !d.test) return { ok: false, reason: "members only" };     // live reviews come from linked members; the testing copy posts Test rows
  const cache = CacheService.getScriptCache(), hour = Utilities.formatDate(new Date(), TZ, "yyyyMMddHH");
  const ck = "rv-" + hour, mk = "rvm-" + hour + "-" + hash_(memberKey || device);
  const n = Number(cache.get(ck) || 0), nm = Number(cache.get(mk) || 0);
  if (n >= MAX_REVIEWS_PER_HOUR || nm >= MAX_REVIEWS_PER_MEMBER_HOUR) return { ok: false, reason: "busy" };
  cache.put(ck, String(n + 1), 3700); cache.put(mk, String(nm + 1), 3700);
  const t = tab_("Reviews", REVIEW_HEAD);
  const rows = rows_(t, REVIEW_HEAD.length);
  const i = rows.findIndex(r => r[1] === key && r[8] === device);
  if (rating === 0) { if (i >= 0) t.deleteRow(i + 2); return reviews_(key, !!d.test, device); }
  const member = isMember ? "Yes" : "";
  const status = i >= 0 && /^hidden$/i.test(rows[i][10]) ? "Hidden" : d.test ? "Test" : "Shown";
  const rec = [new Date(), key, cell_(d.title, 120), cell_(d.author, 80), rating, cell_(noLinks_(String(d.text || "").replace(/\s+/g, " ")), 280),
    cell_(d.name, 40), cell_(d.from, 60), device, member, status];
  if (i >= 0) t.getRange(i + 2, 1, 1, rec.length).setValues([rec]); else t.appendRow(rec);
  return reviews_(key, !!d.test, device);
}

/* ---------- League: sign-up, one-tap approval, club invite links ----------
 * 1. A rep signs up on league.html. The row is saved as Pending with a private review token; the rep gets
 *    "we've received it", the owner gets an email with a "Review" button (league-review.html#t=<token>).
 * 2. The review page shows the club and posts the owner's decision ({type:"decide"}). Approving marks the row
 *    Approved, creates the club's code and emails the rep the members' link "<App link>#club=<code>".
 *    Declining emails the rep a short, polite note. Nothing else to do by hand.
 * 3. Setting Status to Approved by hand in the sheet also works: the daily run creates the code and sends the invite.
 * 4. Until "App link" is set (app launch), approvals still work but invites wait; the daily run sends them once it is set.
 * 5. Members open the link; the app asks for the club (action=club) and registers the device (type "clubjoin")
 *    in the "Club members" tab, one club per device. "Joined" counts appear in the League table.
 */
function leagueTab_() {
  const t = tab_("League clubs", LEAGUE_HEAD);
  if (String(t.getRange(1, LG.bookId).getValue()) !== "Book id")       // older sheets: add the newer columns to the header
    t.getRange(1, 1, 1, LEAGUE_HEAD.length).setValues([LEAGUE_HEAD]).setFontWeight("bold");
  return t;
}
function leagueRows_() { const t = leagueTab_(); return { t, rows: t.getLastRow() < 2 ? [] : t.getRange(2, 1, t.getLastRow() - 1, LEAGUE_HEAD.length).getDisplayValues() }; }
function token_() { return Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "").slice(0, 8); }
function clubCode_(taken) {
  const A = "ABCDEFGHJKMNPQRSTUVWXYZ23456789";
  for (;;) {
    const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now());
    let c = ""; for (let i = 0; i < 8; i++) c += A[(b[i] + 256) % A.length];
    if (taken.indexOf(c) === -1) return c;
  }
}
function clubLink_(s, code) { return s["App link"] ? `${s["App link"]}#club=${code}` : ""; }
function joinedCounts_() {
  const t = book_().getSheetByName("Club members"), n = {};
  if (t && t.getLastRow() > 1) t.getRange(2, 2, t.getLastRow() - 1, 1).getValues().forEach(r => { const c = String(r[0]); n[c] = (n[c] || 0) + 1; });
  return n;
}

function leagueClubs_() {
  if (!book_().getSheetByName("League clubs")) return [];
  const t = leagueTab_();
  if (t.getLastRow() < 2) return [];
  const joined = joinedCounts_();
  return t.getRange(2, 1, t.getLastRow() - 1, LEAGUE_HEAD.length).getDisplayValues()
    .filter(r => /^approved$/i.test(r[LG.status - 1]) && r[LG.club - 1])
    .map(r => ({ club: r[1], country: r[2], city: r[3], members: r[4], title: r[5], points: Number(r[6]) || 0, social: r[9], format: r[10],
      joined: joined[r[LG.code - 1]] || 0 }));
}

/** League club sign-up from the website (form post). Saved as Pending; the owner reviews it with one tap. */
function leagueSignup_(p) {
  const email = String(p.contact_email || "").trim().toLowerCase();
  if (!p.club || !p.country || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return;
  const { t, rows } = leagueRows_();
  const dup = rows.find(r => String(r[1]).toLowerCase() === String(p.club).trim().toLowerCase());
  if (dup) {                                                   // already signed up: tell the sender instead of going quiet
    if (!underHourlyCap_()) return;
    try {
      MailApp.sendEmail({ to: email, name: "Nouveau", subject: `${dup[1]} is already signed up`,
        body: `Hi ${first_(String(p.contact_name || ""))},\n\nWe already have a League sign-up for ${dup[1]}${/^approved$/i.test(dup[LG.status - 1]) ? ", and it is approved. Your club's contact has the members' link" : ". We'll email the contact who signed up once it is reviewed"}. If that isn't you, reply to this email and we'll sort it out.${FOOT_TEXT}`,
        htmlBody: shell_(`<p style="margin:0 0 14px">We already have a League sign-up for <b>${esc_(dup[1])}</b>${/^approved$/i.test(dup[LG.status - 1]) ? ", and it is approved. Your club's contact has the members' link." : ". We'll email the contact who signed up once it is reviewed."}</p>
<p style="margin:0">If that isn't you, reply to this email and we'll sort it out.</p>`) });
    } catch (err) { console.error("Duplicate League note failed: " + err); }
    return;
  }
  const token = token_();
  t.appendRow([new Date(), cell_(p.club, 80), cell_(p.country, 60), cell_(p.city, 60), cell_(p.members, 20), cell_(p.title, 80), 0,
    cell_(p.contact_name, 60), cell_(email, 120), cell_(p.social, 120), cell_(clubFormatText_(p), 120), "Pending", "", token, "", ""]);
  const club = String(p.club).trim(), where = (p.city ? p.city + ", " : "") + p.country;
  if (autoApproveOn_(rows)) {                                    // past the review threshold: approve straight away
    const row = t.getLastRow();
    t.getRange(row, LG.status).setValue("Approved"); t.getRange(row, LG.decided).setValue(new Date());
    try { approveRow_(t, row, rows.map(x => x[LG.code - 1]), settings_()); } catch (err) { console.error("Auto-approve failed: " + err); }
    try { MailApp.sendEmail(Session.getEffectiveUser().getEmail(), `League club auto-approved: ${club}`, `${club} (${where}) joined the League and was approved automatically (review threshold reached). Contact: ${p.contact_name || ""} <${email}>.`); } catch (err) { /* best effort */ }
    return;
  }
  if (!underHourlyCap_()) return;
  try { sendLeagueReceived_(String(p.contact_name || ""), email, club); } catch (err) { console.error("League received email failed: " + err); }
  try {
    const url = `${site_()}/league-review.html#t=${token}`;
    MailApp.sendEmail({
      to: Session.getEffectiveUser().getEmail(), subject: `League sign-up: ${club}`, name: "Nouveau",
      body: `${club} (${where}) signed up for the League. Members: ${p.members || "not given"}. Contact: ${p.contact_name || ""} <${email}>.\n\nReview and approve: ${url}`,
      htmlBody: shell_(`<p class="nv-h" style="margin:0 0 16px;font:300 24px/1.3 Arial,sans-serif;color:${NAVY}">New League sign-up</p>
<p style="margin:0 0 6px"><b>${esc_(club)}</b>, ${esc_(where)}</p>
<p style="margin:0 0 6px">Members: ${esc_(p.members || "not given")} &middot; ${esc_(clubFormatText_(p))}</p>
${p.title ? `<p style="margin:0 0 6px">Current title: ${esc_(p.title)}</p>` : ""}
<p style="margin:0 0 24px">Contact: ${esc_(p.contact_name || "")} &lt;${esc_(email)}&gt;${p.social ? " &middot; " + esc_(p.social) : ""}</p>
<p style="margin:0 0 28px">${button_(url, "Review and approve")}</p>
<p class="nv-m" style="margin:0;font-size:14px;color:${MUTED}">Approving sends the club its members' link automatically.</p>`)
    });
  } catch (err) { console.error("League owner email failed: " + err); }
}

/** For the review page: the club behind a review token. */
function review_(token) {
  if (!/^[a-f0-9]{40}$/.test(token)) return { ok: false };
  const { rows } = leagueRows_();
  const r = rows.find(x => x[LG.token - 1] === token);
  if (!r) return { ok: false };
  return { ok: true, club: r[1], country: r[2], city: r[3], members: r[4], title: r[5], contact: r[7], email: r[8], social: r[9], format: r[10],
    signedUp: r[0], status: r[LG.status - 1] || "Pending", invited: !!r[LG.invited - 1], appLinkSet: !!settings_()["App link"] };
}

/** The owner's decision from the review page. Safe to repeat: a decided club is not decided again. */
function decide_(token, choice) {
  if (!/^[a-f0-9]{40}$/.test(token) || (choice !== "approve" && choice !== "decline")) return { ok: false };
  const { t, rows } = leagueRows_();
  const i = rows.findIndex(x => x[LG.token - 1] === token);
  if (i < 0) return { ok: false };
  const row = i + 2, r = rows[i], status = r[LG.status - 1];
  if (/^(approved|declined)$/i.test(status)) return Object.assign(review_(token), { already: true });
  if (choice === "decline") {
    t.getRange(row, LG.status).setValue("Declined");
    t.getRange(row, LG.decided).setValue(new Date());
    try { sendLeagueDeclined_(r[LG.contact - 1], r[LG.email - 1], r[LG.club - 1]); t.getRange(row, LG.invited).setValue("Declined note sent"); }
    catch (err) { console.error("Decline email failed: " + err); }
    return review_(token);
  }
  t.getRange(row, LG.status).setValue("Approved");
  t.getRange(row, LG.decided).setValue(new Date());
  approveRow_(t, row, rows.map(x => x[LG.code - 1]), settings_());
  return review_(token);
}

/** Gives an approved row its code and sends the invite (once "App link" is set). */
function approveRow_(t, row, taken, s) {
  let code = String(t.getRange(row, LG.code).getValue());
  if (!code) { code = clubCode_(taken); t.getRange(row, LG.code).setValue(code); taken.push(code); }
  const host = clubsLive_() ? hostCodeFor_(t, row) : "";           // host tools only once clubs are live
  // A club that said it reads its own books on the sign-up form starts in that format (the host can change it).
  if (!t.getRange(row, LG.clubFormat).getValue() && /Reads: own books/.test(String(t.getRange(row, LG.format).getValue())))
    t.getRange(row, LG.clubFormat).setValue("Own books");
  if (t.getRange(row, LG.invited).getValue() || !s["App link"]) return;
  const v = t.getRange(row, 1, 1, LEAGUE_HEAD.length).getDisplayValues()[0];
  sendLeagueInvite_(v[LG.contact - 1], v[LG.email - 1], v[LG.club - 1], clubLink_(s, code), host, s);
  t.getRange(row, LG.invited).setValue(new Date());
}

/** Daily: clubs approved by hand in the sheet, and invites held until the app launched. */
function sendLeagueInvites_() {
  const { t, rows } = leagueRows_(), s = settings_(), taken = rows.map(x => x[LG.code - 1]);
  rows.forEach((r, i) => {
    if (!/^approved$/i.test(r[LG.status - 1])) return;
    if (r[LG.code - 1] && (r[LG.invited - 1] || !s["App link"])) return;
    if (MailApp.getRemainingDailyQuota() < 3) return;
    try { approveRow_(t, i + 2, taken, s); } catch (err) { console.error("League invite failed for row " + (i + 2) + ": " + err); }
  });
}

/** Public club card for the app's invite link. Never returns contact details. */
function clubInfo_(code) {
  code = code.toUpperCase();
  if (!/^[A-Z2-9]{8}$/.test(code)) return { ok: false };
  const { rows } = leagueRows_();
  const r = rows.find(x => x[LG.code - 1] === code && /^approved$/i.test(x[LG.status - 1]));
  if (!r) return { ok: false };
  const brand = clubsLive_() ? { tagline: r[LG.tagline - 1] || "", accent: /^#[0-9A-Fa-f]{6}$/.test(r[LG.accent - 1]) ? r[LG.accent - 1] : "", logo: r[LG.logo - 1] || "",
    format: /^own/i.test(r[LG.clubFormat - 1] || "") ? "own" : "shared" } : {};
  return { ok: true, club: Object.assign({ code, name: r[1], country: r[2], city: r[3], members: r[4], title: r[5], points: Number(r[6]) || 0, joined: joinedCounts_()[code] || 0 }, brand) };
}

/** A device joins a club (one club per device; joining another moves it). */
function clubJoin_(d) {
  const info = clubInfo_(String(d.code || ""));
  const device = String(d.device || "");
  if (!info.ok || !/^[a-f0-9]{32}$/.test(device)) return { ok: false };
  const t = tab_("Club members", CLUB_MEMBER_HEAD);
  const rows = rows_(t, CLUB_MEMBER_HEAD.length);
  const i = rows.findIndex(r => r[3] === device);
  const same = i >= 0 && rows[i][1] === info.club.code;
  if (!same && clubsLive_() && rows.filter(r => r[1] === info.club.code && within_(r[0], 1)).length >= JOINS_PER_DAY)
    return { ok: false, reason: "busy" };                                      // many new devices at once: likely padding the League
  const rec = [same ? rows[i][0] : new Date(), info.club.code, cell_(info.club.name, 80), device, cell_(d.name, 40)];
  if (i < 0) t.appendRow(rec);
  else if (rows[i][1] !== info.club.code || rows[i][4] !== rec[4]) t.getRange(i + 2, 1, 1, rec.length).setValues([rec]);
  return clubInfo_(info.club.code);
}
function clubLeave_(d) {
  const device = String(d.device || "");
  if (!/^[a-f0-9]{32}$/.test(device)) return { ok: false };
  const t = book_().getSheetByName("Club members");
  if (!t) return { ok: true };
  const rows = rows_(t, CLUB_MEMBER_HEAD.length);
  for (let i = rows.length - 1; i >= 0; i--) if (rows[i][3] === device) t.deleteRow(i + 2);
  return { ok: true };
}

/* ---------- Nouveau for clubs: club spaces, host tools, Open League ----------
 * Every approved League club gets a club space in the app: its own name, tagline, colour and logo (with
 * Nouveau's elements kept), a book of the month (title, author, cover, dates: never a book file), events,
 * quizzes and a club leaderboard. The host runs it from the app with a private 12-character host code
 * (emailed with the approval; link "<App link>#host=<code>"). Nothing here runs until Settings "Clubs live" = Yes.
 * Tabs: "Club events", "Club quizzes", "Club progress", "Club scores". Settings: "Auto-approve clubs after"
 * (default 25): until that many clubs are approved, every new club waits for the owner's review.
 * Each book of the month has a Book id, so fixing a typo in the title keeps the month's progress, quizzes and scores.
 * Open League: clubs active in the last 28 days, unless the host hides the club ("League visible" = No).
 */
const CLUB_EVENT_HEAD = ["Id", "Club code", "Date", "Time", "Title", "Venue", "Details", "Link", "Added"];
const CLUB_QUIZ_HEAD = ["Club code", "Book", "Set", "Unlocks at %", "Question", "A", "B", "C", "D", "Answer", "Explanation", "Shared", "From", "Added", "Book id"];
const CLUB_PROGRESS_HEAD = ["Club code", "Device", "Name", "Book id", "Progress", "Updated"];
/** A club's reading list besides the current book: one "Up next" book (starts on its own) and the books already "Read". */
const CLUB_BOOKS_HEAD = ["Club code", "Book id", "Title", "Author", "Cover", "Starts", "Ends", "State", "Saved"];
/** "Read your own" clubs: what each member is reading and their reading this month (one row per member device). */
const CLUB_SHELF_HEAD = ["Club code", "Device", "Name", "Title", "Author", "Progress", "Minutes", "Finished", "Month", "Updated"];
const CLUB_SCORE_HEAD = ["Time", "Club code", "Device", "Name", "Book id", "Set", "Score", "Total"];
const HOST_RE = /^[A-HJ-NP-Z2-9]{12}$/;
const OPEN_DAYS = 28;
const OFF = { ok: false, reason: "clubs off" };

/** Run once (safe to repeat): creates the club tabs and the League clubs columns; gives approved clubs host codes. */
function setupClubSpaces() {
  leagueTab_();
  tab_("Club events", CLUB_EVENT_HEAD); tab_("Club quizzes", CLUB_QUIZ_HEAD);
  tab_("Club progress", CLUB_PROGRESS_HEAD); tab_("Club scores", CLUB_SCORE_HEAD); tab_("Club books", CLUB_BOOKS_HEAD); tab_("Club shelf", CLUB_SHELF_HEAD);
  const { t, rows } = leagueRows_();
  rows.forEach((r, i) => { if (/^approved$/i.test(r[LG.status - 1])) hostCodeFor_(t, i + 2); });
  console.log("Club tabs ready; approved clubs have host codes.");
}

/** Run once at launch: emails the host link to clubs approved before clubs went live. */
function sendHostLinks() {
  if (!clubsLive_()) { console.log('Set "Clubs live" to Yes in Settings first.'); return; }
  const { t, rows } = leagueRows_(), s = settings_();
  let n = 0;
  rows.forEach((r, i) => {
    if (!/^approved$/i.test(r[LG.status - 1]) || !r[LG.email - 1] || MailApp.getRemainingDailyQuota() < 5) return;
    const host = hostCodeFor_(t, i + 2);
    sendHostLink_(r[LG.contact - 1], r[LG.email - 1], r[LG.club - 1], host, s); n++;
  });
  console.log("Host links sent: " + n);
}

/** Run from the editor if a host code leaks: issues a new code and emails it to the club's contact. Pass the club name. */
function resetHostCode(clubName) {
  const { t, rows } = leagueRows_();
  const i = rows.findIndex(r => String(r[LG.club - 1]).toLowerCase() === String(clubName || "").toLowerCase());
  if (i < 0) { console.log("No club named " + clubName); return; }
  t.getRange(i + 2, LG.host).setValue("");
  const host = hostCodeFor_(t, i + 2);
  clearClubCache_(rows[i][LG.code - 1]);
  if (clubsLive_()) sendHostLink_(rows[i][LG.contact - 1], rows[i][LG.email - 1], rows[i][LG.club - 1], host, settings_());
  console.log(`${rows[i][LG.club - 1]}: new host code ${host}; the old one stops working now.`);
}
function sendHostLink_(name, email, club, host, s) {
  const url = s["App link"] ? `${s["App link"]}#host=${host}` : "";
  MailApp.sendEmail({ to: email, name: "Nouveau", subject: `Run ${club} in the Nouveau app`,
    body: `Hi ${first_(name)},\n\nYour host tools for ${club} are ready. Set your book of the month, events and quizzes, add your logo and colour, and see your members' progress.\n\n${url}\nHost code: ${host} (in the app: Settings > Run a club). Keep it private.${FOOT_TEXT}`,
    htmlBody: shell_(`<p class="nv-h" style="margin:0 0 16px;font:300 26px/1.3 Arial,sans-serif;color:${NAVY}">Run ${esc_(club)} in the app</p>
<p style="margin:0 0 14px">Hi ${esc_(first_(name))},</p>
<p style="margin:0 0 20px">Your host tools are ready: set your book of the month, events and quizzes, add your logo and colour, and see your members' progress.</p>
${url ? `<p style="margin:0 0 12px">${button_(url, "Open your host tools")}</p>` : ""}
<p style="margin:0 0 14px">Host code: <b style="letter-spacing:2px">${esc_(host)}</b> (in the app: Settings &gt; Run a club).</p>
<p class="nv-m" style="margin:0;font-size:14px;color:${MUTED}">This code is for you as host only. If it is shared by mistake, reply to this email and we'll issue a new one.</p>`) });
}

function hostCodeFor_(t, row) {
  let host = String(t.getRange(row, LG.host).getValue() || "");
  if (HOST_RE.test(host)) return host;
  const A = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now() + row);
  host = ""; for (let i = 0; i < 12; i++) host += A[(b[i] + 256) % A.length];
  t.getRange(row, LG.host).setValue(host);
  return host;
}

function autoApproveOn_(rows) {
  const limit = Number(settings_()["Auto-approve clubs after"]) || 25;
  return rows.filter(r => /^approved$/i.test(r[LG.status - 1])).length >= limit;
}

function approvedClub_(pred) {
  const { t, rows } = leagueRows_();
  const i = rows.findIndex(r => /^approved$/i.test(r[LG.status - 1]) && pred(r));
  return i < 0 ? null : { t, row: i + 2, r: rows[i] };
}
function byCode_(code) { code = String(code || "").toUpperCase(); return /^[A-Z2-9]{8}$/.test(code) ? approvedClub_(r => r[LG.code - 1] === code) : null; }
function byHost_(host) { host = String(host || "").toUpperCase(); return HOST_RE.test(host) ? approvedClub_(r => r[LG.host - 1] === host) : null; }
function visible_(r) { return !/^no$/i.test(String(r[LG.visible - 1]).trim()); }
function isoDay_(d) { return Utilities.formatDate(d, TZ, "yyyy-MM-dd"); }
function dayShift_(n) { return isoDay_(new Date(Date.now() + n * 864e5)); }
function within_(v, days) {
  const t = v instanceof Date ? v.getTime() : Date.parse(v);
  return !isNaN(t) && Date.now() - t <= days * 864e5 && t <= Date.now() + 864e5;
}
function clearClubCache_(code) { const c = CacheService.getScriptCache(); c.removeAll(["cs-" + code + "-1", "cs-" + code + "-0", "opentable"]); }

function clubBrand_(r) {
  return { code: r[LG.code - 1], name: r[LG.club - 1], city: r[LG.city - 1], country: r[LG.country - 1], tagline: r[LG.tagline - 1] || "",
    accent: /^#[0-9A-Fa-f]{6}$/.test(r[LG.accent - 1]) ? r[LG.accent - 1] : "", logo: r[LG.logo - 1] || "", visible: visible_(r),
    format: /^own/i.test(r[LG.clubFormat - 1] || "") ? "own" : "shared", formatSet: !!r[LG.clubFormat - 1] };
}
function clubBook_(r) {
  const title = r[LG.bookTitle - 1] || "";
  return title ? { id: r[LG.bookId - 1] || "", title, author: r[LG.bookAuthor - 1] || "", cover: r[LG.bookCover - 1] || "", starts: r[LG.bookStarts - 1] || "", ends: r[LG.bookEnds - 1] || "" } : null;
}
/** Events; members see venue, details and link, others only the date and title. */
function clubEvents_(code, all, full) {
  const t = book_().getSheetByName("Club events"), today = isoDay_(new Date());
  if (!t || t.getLastRow() < 2) return [];
  return t.getRange(2, 1, t.getLastRow() - 1, CLUB_EVENT_HEAD.length).getDisplayValues()
    .filter(r => r[1] === code && (all || r[2] >= today))
    .map(r => full ? { id: r[0], date: r[2], time: r[3], title: r[4], venue: r[5], details: r[6], link: r[7] } : { id: r[0], date: r[2], time: r[3], title: r[4], venue: "", details: "", link: "", membersOnly: true })
    .sort((a, b) => a.date < b.date ? -1 : 1);
}
function clubQuizzes_(code, bookId) {
  const t = book_().getSheetByName("Club quizzes");
  if (!t || t.getLastRow() < 2 || !bookId) return [];
  return t.getRange(2, 1, t.getLastRow() - 1, CLUB_QUIZ_HEAD.length).getDisplayValues()
    .filter(r => r[0] === code && r[4] && r[14] === bookId)
    .map(r => ({ book: r[1], set: r[2], unlock: String(r[3]).replace("%", ""), q: r[4], a: r[5], b: r[6], c: r[7], d: r[8], answer: r[9], explanation: r[10], status: "Approved", shared: r[11], from: r[12] }));
}
function clubBoard_(code, bookId) {
  const t = book_().getSheetByName("Club scores"), firsts = {};
  if (t && bookId) rows_(t, CLUB_SCORE_HEAD.length).filter(r => r[1] === code && r[4] === bookId).forEach(r => {
    const f = r[2] + "|" + r[5], at = r[0] instanceof Date ? r[0].getTime() : Date.parse(r[0]) || 0;
    if (!firsts[f] || at < firsts[f].at) firsts[f] = { at, r };                 // first attempt per member and set
  });
  const by = {};
  Object.keys(firsts).forEach(f => { const { at, r } = firsts[f];
    const x = by[r[2]] || (by[r[2]] = { name: r[3], score: 0, total: 0, sets: 0, at: 0 });
    x.name = r[3] || x.name; x.score += Number(r[6]) || 0; x.total += Number(r[7]) || 0; x.sets++; x.at = Math.max(x.at, at); });
  return Object.keys(by).map(k => Object.assign({ device: k }, by[k])).sort((a, b) => b.score - a.score || a.at - b.at).slice(0, 10)
    .map((x, i) => ({ rank: i + 1, name: x.name, score: x.score, total: x.total, sets: x.sets, keyHash: hash_(x.device) }));
}

/* ---------- Read your own: the club shelf ---------- */
const monthKey_ = d => Utilities.formatDate(d || new Date(), TZ, "yyyy-MM");
/** Members' shelf and this month's totals. Names and titles only for members; outsiders see totals. */
function clubShelf_(code, member) {
  const t = book_().getSheetByName("Club shelf"), month = monthKey_();
  const rows = t ? rows_(t, CLUB_SHELF_HEAD.length).filter(r => r[0] === code && within_(r[9], 45)) : [];
  const cur = rows.filter(r => r[8] === month);
  const totals = { reading: rows.filter(r => r[3] || Number(r[6]) > 0).length, minutes: Math.round(cur.reduce((a, r) => a + (Number(r[6]) || 0), 0)),
    finished: cur.reduce((a, r) => a + (Number(r[7]) || 0), 0), month };
  const shelf = !member ? [] : rows.sort((a, b) => (b[9] instanceof Date ? b[9].getTime() : 0) - (a[9] instanceof Date ? a[9].getTime() : 0))
    .map(r => ({ id: hash_(r[1]), name: r[2] || "Member", title: r[3] || "", author: r[4] || "", progress: Number(r[5]) || 0,
      active: r[8] === month && (Number(r[6]) > 0 || Number(r[7]) > 0) }));      // minutes stay private: totals only
  return { shelf, totals };
}

/* ---------- Monthly reads: up next, rollover, past reads ---------- */
const bookRec_ = r => ({ id: String(r[1]), title: String(r[2]), author: String(r[3] || ""), cover: String(r[4] || ""), starts: String(r[5] || ""), ends: String(r[6] || "") });
function clubBookRows_(code) { const t = book_().getSheetByName("Club books"); return t ? rows_(t, CLUB_BOOKS_HEAD.length).filter(r => r[0] === code) : []; }
function clubNext_(code) { const r = clubBookRows_(code).find(x => x[7] === "Up next"); return r ? bookRec_(r) : null; }
function clubPast_(code) {
  return clubBookRows_(code).filter(x => x[7] === "Read").map(bookRec_).sort((a, b) => (b.ends || "") < (a.ends || "") ? -1 : 1).slice(0, 24);
}
/** The current book moves to the club's past reads. */
function archiveBook_(code, book) {
  if (!book || !book.title) return;
  tab_("Club books", CLUB_BOOKS_HEAD).appendRow([code, book.id, cell_(book.title, 120), cell_(book.author, 80), String(book.cover || "").slice(0, 500),
    book.starts ? "'" + book.starts : "", "'" + (book.ends && book.ends <= isoDay_(new Date()) ? book.ends : isoDay_(new Date())), "Read", new Date()]);
}
/** The up-next book becomes the book of the month (fresh progress, quizzes and leaderboard: its own Book id). */
function promoteNext_(c, next) {
  const code = c.r[LG.code - 1], today = isoDay_(new Date()), set = (col, v) => c.t.getRange(c.row, col).setValue(v);
  archiveBook_(code, clubBook_(c.r));
  set(LG.bookTitle, next.title); set(LG.bookAuthor, next.author); set(LG.bookCover, next.cover);
  set(LG.bookStarts, "'" + (next.starts && next.starts > today ? next.starts : (next.starts || today)));
  set(LG.bookEnds, next.ends ? "'" + next.ends : ""); set(LG.bookId, next.id); set(LG.updated, new Date());
  const t = book_().getSheetByName("Club books"), rows = rows_(t, CLUB_BOOKS_HEAD.length);
  for (let i = rows.length - 1; i >= 0; i--) if (rows[i][0] === code && rows[i][7] === "Up next") t.deleteRow(i + 2);
  clearClubCache_(code);
}
/** Due when its start date has come, or (no start date) once the current book's end date has passed, or when there is no current book. */
function nextDue_(book, next, today) { return !!next && (!book || (next.starts ? next.starts <= today : !!book.ends && book.ends < today)); }
/** Rolls a club on to its up-next book when due. Takes the script lock unless the caller holds it. */
function rolloverClub_(code, locked) {
  const c = byCode_(code); if (!c) return false;
  const cc = c.r[LG.code - 1], next = clubNext_(cc);
  if (!nextDue_(clubBook_(c.r), next, isoDay_(new Date()))) return false;
  const lock = locked ? null : LockService.getScriptLock();
  if (lock && !lock.tryLock(5000)) return false;
  try {
    const fresh = byCode_(cc), nx = clubNext_(cc);                    // re-read under the lock
    if (!fresh || !nextDue_(clubBook_(fresh.r), nx, isoDay_(new Date()))) return false;
    promoteNext_(fresh, nx);
    return true;
  } finally { if (lock) lock.releaseLock(); }
}
/** Daily run: every club whose up-next book is due moves on. */
function rolloverClubs_() {
  if (!clubsLive_()) return;
  const codes = clubBookRowsAll_().filter(r => r[7] === "Up next").map(r => r[0]);
  codes.forEach(code => { try { rolloverClub_(code); } catch (err) { console.error("Rollover failed for " + code + ": " + err); } });
}
function clubBookRowsAll_() { const t = book_().getSheetByName("Club books"); return t ? rows_(t, CLUB_BOOKS_HEAD.length) : []; }

/** Members' view of a club. Venue, details and links only for joined members (device id); never contact details. Cached 3 minutes. */
function clubSpace_(code, device) {
  if (!clubsLive_()) return OFF;
  let c = byCode_(code);
  if (!c) return { ok: false };
  const cc = c.r[LG.code - 1], member = /^[a-f0-9]{32}$/.test(device) && isMember_(cc, device);
  const cache = CacheService.getScriptCache(), ck = "cs-" + cc + "-" + (member ? 1 : 0), hit = cache.get(ck);
  if (hit) return JSON.parse(hit);
  if (rolloverClub_(cc)) c = byCode_(cc);                               // the up-next book is due: move on first
  const book = clubBook_(c.r), next = clubNext_(cc);
  const out = { ok: true, member, club: Object.assign(clubBrand_(c.r), { joined: joinedCounts_()[cc] || 0, points: Number(c.r[LG.points - 1]) || 0 }),
    book, next: next ? { id: next.id, title: next.title, author: next.author, cover: next.cover, starts: next.starts, ends: next.ends } : null, past: clubPast_(cc),
    events: clubEvents_(cc, false, member), quizzes: book ? clubQuizzes_(cc, book.id) : [], leaderboard: book ? clubBoard_(cc, book.id) : [] };
  if (out.club.format === "own") Object.assign(out, clubShelf_(cc, member));
  try { cache.put(ck, JSON.stringify(out), 180); } catch (err) { /* over the cache size limit: serve uncached */ }
  return out;
}

/** Quiz sets anyone can use for a book: Nouveau's approved sets and clubs' shared sets. Titles and counts only. Cached 10 minutes. */
function quizBank_(book) {
  if (!clubsLive_()) return OFF;
  book = String(book || "").trim().toLowerCase();
  if (!book) return { ok: false };
  const cache = CacheService.getScriptCache(), ck = "qb-" + hash_(book), hit = cache.get(ck);
  if (hit) return JSON.parse(hit);
  const sets = {};
  quizzes_().filter(q => q.book.toLowerCase() === book).forEach(q => {
    const k = "nouveau|" + q.set; (sets[k] = sets[k] || { id: k, set: q.set, by: "Nouveau", questions: 0, unlock: q.unlock }).questions++;
  });
  const t = book_().getSheetByName("Club quizzes"), names = {};
  leagueRows_().rows.forEach(r => names[r[LG.code - 1]] = r[LG.club - 1]);
  if (t && t.getLastRow() > 1) t.getRange(2, 1, t.getLastRow() - 1, CLUB_QUIZ_HEAD.length).getDisplayValues()
    .filter(r => r[1].toLowerCase() === book && /^yes$/i.test(r[11]) && !r[12])            // shared originals, not copies
    .forEach(r => { const k = r[0] + "|" + r[14] + "|" + r[2]; (sets[k] = sets[k] || { id: k, set: r[2], by: names[r[0]] || "A League club", questions: 0, unlock: String(r[3]).replace("%", "") }).questions++; });
  const out = { ok: true, sets: Object.keys(sets).map(k => sets[k]) };
  cache.put(ck, JSON.stringify(out), 600);
  return out;
}

/** The Open League: activity in the last 28 days. Members reading 1, quizzes played 1, club events held 2.
 *  An event only counts if it was added before its day (no backdating) and has happened. Cached 10 minutes; no logos (light on data). */
function openTable_() {
  if (!clubsLive_()) return OFF;
  const cache = CacheService.getScriptCache(), hit = cache.get("opentable");
  if (hit) return JSON.parse(hit);
  const { rows } = leagueRows_(), stat = {};
  const settled = {};                                                // devices that joined more than 24 hours ago
  const cm = book_().getSheetByName("Club members");
  if (cm) rows_(cm, CLUB_MEMBER_HEAD.length).forEach(r => { const t = r[0] instanceof Date ? r[0].getTime() : Date.parse(r[0]); if (t && Date.now() - t > 864e5) settled[r[3]] = 1; });
  const add = (code, k, n) => { if (k === "r" && !settled[n]) return; const s = stat[code] || (stat[code] = { readers: {}, quizzes: 0, events: 0 }); if (k === "r") s.readers[n] = 1; else s[k] += n; };
  const p = book_().getSheetByName("Club progress");
  if (p) rows_(p, CLUB_PROGRESS_HEAD.length).forEach(r => { if (within_(r[5], OPEN_DAYS)) add(r[0], "r", r[1]); });
  const sh = book_().getSheetByName("Club shelf");
  if (sh) rows_(sh, CLUB_SHELF_HEAD.length).forEach(r => { if (within_(r[9], OPEN_DAYS) && (Number(r[6]) > 0 || Number(r[5]) > 0)) add(r[0], "r", r[1]); });
  const s = book_().getSheetByName("Club scores");
  if (s) rows_(s, CLUB_SCORE_HEAD.length).forEach(r => { if (within_(r[0], OPEN_DAYS)) add(r[1], "quizzes", 1); });
  const e = book_().getSheetByName("Club events"), today = isoDay_(new Date());
  if (e && e.getLastRow() > 1) {
    const vals = e.getRange(2, 1, e.getLastRow() - 1, CLUB_EVENT_HEAD.length).getValues(), disp = e.getRange(2, 1, e.getLastRow() - 1, CLUB_EVENT_HEAD.length).getDisplayValues();
    disp.forEach((r, i) => { const added = vals[i][8] instanceof Date ? isoDay_(vals[i][8]) : "";
      if (within_(r[2], OPEN_DAYS) && r[2] <= today && added && added < r[2]) add(r[1], "events", 1); });
  }
  const joined = joinedCounts_();
  const table = rows.filter(r => /^approved$/i.test(r[LG.status - 1]) && visible_(r) && stat[r[LG.code - 1]]).map(r => {
    const x = stat[r[LG.code - 1]], readers = Object.keys(x.readers).length;
    return { name: r[LG.club - 1], city: r[LG.city - 1], country: r[LG.country - 1], accent: clubBrand_(r).accent, logo: "",
      readers, quizzes: x.quizzes, events: x.events, points: readers + x.quizzes + 2 * x.events, joined: joined[r[LG.code - 1]] || 0 };
  });
  const sc = book_().getSheetByName("Scores"), nq = sc ? rows_(sc, SCORE_HEAD.length).filter(r => within_(r[0], OPEN_DAYS)) : [];
  const nr = {}; nq.forEach(r => nr[r[1]] = 1);
  const ne = events_().filter(ev => within_(ev.date, OPEN_DAYS)).length;
  if (nq.length || ne) table.push({ name: "Nouveau", city: "Abuja", country: "Nigeria", accent: ACCENT, logo: "", nouveau: true,
    readers: Object.keys(nr).length, quizzes: nq.length, events: ne, points: Object.keys(nr).length + nq.length + 2 * ne, joined: 0 });
  table.sort((a, b) => b.points - a.points || b.readers - a.readers);
  const out = { ok: true, days: OPEN_DAYS, table: table.map((x, i) => Object.assign({ rank: i + 1 }, x)) };
  cache.put("opentable", JSON.stringify(out), 600);
  return out;
}

function isMember_(code, device) {
  const t = book_().getSheetByName("Club members");
  return !!t && rows_(t, CLUB_MEMBER_HEAD.length).some(r => r[1] === code && r[3] === device);
}

/** Club posts from the app (under the script lock, except scores). Members: clubprogress, clubscore. Host: hostget, clubsave, clubevent, clubquiz, clubmember. */
function clubPost_(d) {
  if (!clubsLive_()) return OFF;
  if (d.type === "clubshelf") {                                         // Read your own clubs: what I'm reading, my month
    const c = byCode_(d.code), device = String(d.device || "");
    if (!c || !/^[a-f0-9]{32}$/.test(device) || !isMember_(c.r[LG.code - 1], device)) return { ok: false, reason: "not a member" };
    const code = c.r[LG.code - 1], t = tab_("Club shelf", CLUB_SHELF_HEAD), rows = rows_(t, CLUB_SHELF_HEAD.length);
    const num = (v, max) => Math.max(0, Math.min(max, Number(v) || 0));
    const rec = [code, device, cell_(d.name, 40), cell_(d.title, 120), cell_(d.author, 80), Math.round(num(d.progress, 1) * 100) / 100,
      Math.round(num(d.minutes, 20000)), Math.floor(num(d.finished, 100)), monthKey_(), new Date()];
    const i = rows.findIndex(r => r[0] === code && r[1] === device);
    if (i < 0) t.appendRow(rec); else t.getRange(i + 2, 1, 1, rec.length).setValues([rec]);
    clearClubCache_(code);
    return { ok: true };
  }
  if (d.type === "clubprogress" || d.type === "clubscore") {
    const c = byCode_(d.code), device = String(d.device || "");
    if (!c || !/^[a-f0-9]{32}$/.test(device) || !isMember_(c.r[LG.code - 1], device)) return { ok: false, reason: "not a member" };
    const code = c.r[LG.code - 1], book = clubBook_(c.r);
    if (!book || String(d.bookId || "") !== book.id) return { ok: false, reason: "book changed" };
    if (d.type === "clubprogress") {
      const t = tab_("Club progress", CLUB_PROGRESS_HEAD), rows = rows_(t, CLUB_PROGRESS_HEAD.length);
      const pr = Math.max(0, Math.min(1, Number(d.progress) || 0));
      const rec = [code, device, cell_(d.name, 40), book.id, Math.round(pr * 1000) / 1000, new Date()];
      const i = rows.findIndex(r => r[0] === code && r[1] === device && r[3] === book.id);
      if (i < 0) t.appendRow(rec); else t.getRange(i + 2, 1, 1, rec.length).setValues([rec]);
      return { ok: true };
    }
    const set = cell_(d.set, 80);
    const total = Math.max(1, Math.min(50, Math.floor(Number(d.total) || 0))), score = Math.max(0, Math.min(total, Math.floor(Number(d.score) || 0)));
    tab_("Club scores", CLUB_SCORE_HEAD).appendRow([new Date(), code, device, cell_(d.name, 40), book.id, set, score, total]);   // first attempts enforced when read
    clearClubCache_(code);
    return { ok: true };
  }

  const c = byHost_(d.host);
  if (!c) return { ok: false, reason: "unknown host code" };
  const code = c.r[LG.code - 1], today = isoDay_(new Date());
  if (d.type === "clubsave") {
    const f = d.fields || {}, set = (col, v) => c.t.getRange(c.row, col).setValue(v);
    if ("logo" in f) {
      const logo = String(f.logo || "");
      if (logo && !/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/.test(logo)) return { ok: false, reason: "upload the logo from your phone (links to images aren't allowed)" };
      if (logo.length > 40000) return { ok: false, reason: "that logo is too large" };
    }
    if ("bookCover" in f && f.bookCover && !/^https:\/\/\S+$/.test(f.bookCover)) return { ok: false, reason: "the cover link must start with https://" };
    const iso = (v) => /^\d{4}-\d{2}-\d{2}$/.test(v || "") ? v : "";
    const starts = "bookStarts" in f ? iso(f.bookStarts) : String(c.r[LG.bookStarts - 1] || ""), ends = "bookEnds" in f ? iso(f.bookEnds) : String(c.r[LG.bookEnds - 1] || "");
    if (starts && ends && ends < starts) return { ok: false, reason: "the end date is before the start date" };
    if ("clubFormat" in f) {
      if (!/^(shared|own)$/.test(f.clubFormat)) return { ok: false, reason: "choose how your club reads" };
      set(LG.clubFormat, f.clubFormat === "own" ? "Own books" : "One book");
    }
    if ("tagline" in f) set(LG.tagline, cell_(f.tagline, 90));
    if ("accent" in f) set(LG.accent, /^#[0-9A-Fa-f]{6}$/.test(f.accent) ? f.accent : "");
    if ("logo" in f) set(LG.logo, String(f.logo || ""));
    if ("next" in f) {                                                // the up-next book (one at a time)
      const t = tab_("Club books", CLUB_BOOKS_HEAD), rows = rows_(t, CLUB_BOOKS_HEAD.length);
      const i = rows.findIndex(r => r[0] === code && r[7] === "Up next"), n = f.next;
      if (!n) { if (i >= 0) t.deleteRow(i + 2); }
      else {
        const title = cell_(n.title, 120), ns = iso(n.starts), ne = iso(n.ends);
        if (!title) return { ok: false, reason: "the next book needs a title" };
        if (n.cover && !/^https:\/\/\S+$/.test(n.cover)) return { ok: false, reason: "the cover link must start with https://" };
        if (ns && ne && ne < ns) return { ok: false, reason: "the next book's end date is before its start date" };
        if (ns && ns < today) return { ok: false, reason: "the next book can't start in the past; use Start it now" };
        const rec = [code, i >= 0 ? rows[i][1] : Utilities.getUuid().replace(/-/g, "").slice(0, 10), title, cell_(n.author, 80), n.cover ? String(n.cover).slice(0, 500) : "",
          ns ? "'" + ns : "", ne ? "'" + ne : "", "Up next", new Date()];
        if (i >= 0) t.getRange(i + 2, 1, 1, rec.length).setValues([rec]); else t.appendRow(rec);
      }
    }
    if (f.startNext) {                                                 // start the up-next book today
      const nx = clubNext_(code);
      if (!nx) return { ok: false, reason: "no book is up next" };
      promoteNext_(c, Object.assign({}, nx, { starts: today }));
      return hostView_(byHost_(d.host));
    }
    if ("bookTitle" in f) {
      const title = cell_(f.bookTitle, 120);
      if (!title) return { ok: false, reason: "the book needs a title" };
      if (f.newBook) archiveBook_(code, clubBook_(c.r));                 // the finished month goes to past reads
      set(LG.bookTitle, title);
      if (f.newBook || !c.r[LG.bookId - 1]) set(LG.bookId, Utilities.getUuid().replace(/-/g, "").slice(0, 10));   // a new month; a typo fix keeps the id
    }
    if ("bookAuthor" in f) set(LG.bookAuthor, cell_(f.bookAuthor, 80));
    if ("bookCover" in f) set(LG.bookCover, f.bookCover ? String(f.bookCover).slice(0, 500) : "");
    if ("bookStarts" in f) set(LG.bookStarts, starts ? "'" + starts : "");
    if ("bookEnds" in f) set(LG.bookEnds, ends ? "'" + ends : "");
    if ("visible" in f) set(LG.visible, f.visible === false ? "No" : "Yes");
    set(LG.updated, new Date());
  } else if (d.type === "clubevent") {
    const t = tab_("Club events", CLUB_EVENT_HEAD), rows = rows_(t, CLUB_EVENT_HEAD.length);
    const i = d.id ? rows.findIndex(r => r[0] === d.id && r[1] === code) : -1;
    if (d.op === "delete") { if (i >= 0) t.deleteRow(i + 2); }
    else {
      const e = d.event || {};
      if (!/^\d{4}-\d{2}-\d{2}$/.test(e.date || "") || !cell_(e.title, 80)) return { ok: false, reason: "a date and a title are needed" };
      if (e.date < dayShift_(-1)) return { ok: false, reason: "events can't be added for past dates" };
      const recent = rows.filter(r => r[1] === code && isoDay_(r[2] instanceof Date ? r[2] : new Date(String(r[2]))) >= dayShift_(-60)).length;
      if (d.op !== "update" && recent >= 20) return { ok: false, reason: "you have 20 events already; remove some first" };
      const rec = [i >= 0 ? rows[i][0] : Utilities.getUuid().slice(0, 8), code, "'" + e.date, cell_(e.time, 30), cell_(e.title, 80), cell_(e.venue, 120), cell_(e.details, 500),
        /^https:\/\/\S+$/.test(e.link || "") ? String(e.link).slice(0, 300) : "", i >= 0 ? rows[i][8] : new Date()];
      if (d.op === "update") { if (i < 0) return { ok: false, reason: "event not found" }; t.getRange(i + 2, 1, 1, rec.length).setValues([rec]); }
      else t.appendRow(rec);
    }
  } else if (d.type === "clubquiz") {
    const t = tab_("Club quizzes", CLUB_QUIZ_HEAD), book = clubBook_(c.r);
    if (!book) return { ok: false, reason: "set your book first" };
    if (d.op === "delete") {
      const rows = rows_(t, CLUB_QUIZ_HEAD.length);
      for (let i = rows.length - 1; i >= 0; i--) if (rows[i][0] === code && rows[i][2] === d.set && rows[i][14] === book.id) t.deleteRow(i + 2);
    } else if (d.op === "use") {
      const parts = String(d.id || "").split("|"), src = parts[0], set = parts[parts.length - 1], srcBook = parts.length === 3 ? parts[1] : "";
      let qs = [];
      if (src === "nouveau") qs = quizzes_().filter(q => q.set === set && q.book.toLowerCase() === book.title.toLowerCase())
        .map(q => [q.unlock, q.q, q.a, q.b, q.c, q.d, q.answer, q.explanation]);
      else qs = rows_(t, CLUB_QUIZ_HEAD.length).filter(r => r[0] === src && r[2] === set && r[14] === srcBook && /^yes$/i.test(r[11]) && String(r[1]).toLowerCase() === book.title.toLowerCase())
        .map(r => [r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10]]);
      if (!qs.length) return { ok: false, reason: "set not found" };
      if (clubQuizzes_(code, book.id).some(q => q.set === set)) return { ok: false, reason: "you already have a set with that name" };
      qs.forEach(q => t.appendRow([code, book.title, set].concat(q.map(v => cell_(v, 300))).concat(["No", src, new Date(), book.id])));
    } else {
      const set = cell_(d.set, 60), qs = Array.isArray(d.questions) ? d.questions.slice(0, 15) : [];
      const unlock = Math.max(0, Math.min(100, Math.round(Number(d.unlock) || 0)));
      if (!set || !qs.length) return { ok: false, reason: "a name and questions are needed" };
      if (d.op !== "update" && clubQuizzes_(code, book.id).some(q => q.set === set)) return { ok: false, reason: "you already have a set with that name" };
      for (const q of qs) {
        const ans = String(q.answer || "").toUpperCase();
        if (!cell_(q.q, 300) || !q.a || !q.b || !/^[ABCD]$/.test(ans) || !String(q[ans.toLowerCase()] || "").trim()) return { ok: false, reason: "each question needs text, options A and B, and an answer that isn't blank" };
      }
      if (d.op === "update") { const rows = rows_(t, CLUB_QUIZ_HEAD.length); for (let i = rows.length - 1; i >= 0; i--) if (rows[i][0] === code && rows[i][2] === set && rows[i][14] === book.id) t.deleteRow(i + 2); }
      qs.forEach(q => t.appendRow([code, book.title, set, unlock, cell_(q.q, 300), cell_(q.a, 150), cell_(q.b, 150), cell_(q.c, 150), cell_(q.d, 150),
        String(q.answer).toUpperCase(), cell_(q.explanation, 300), d.shared === false ? "No" : "Yes", "", new Date(), book.id]));
    }
    CacheService.getScriptCache().remove("qb-" + hash_(book.title.toLowerCase()));
  } else if (d.type === "clubmember") {
    if (d.op !== "remove" || !d.id) return { ok: false };
    const m = book_().getSheetByName("Club members");
    if (m) { const rows = rows_(m, CLUB_MEMBER_HEAD.length); for (let i = rows.length - 1; i >= 0; i--) if (rows[i][1] === code && hash_(rows[i][3]) === d.id) m.deleteRow(i + 2); }
  } else if (d.type !== "hostget") return { ok: false };
  if (d.type !== "hostget") clearClubCache_(code);
  return hostView_(byHost_(d.host));
}

/** The host's view: everything in the club space plus members' progress, every event and the quiz questions (for preview). */
function hostView_(c) {
  if (rolloverClub_(c.r[LG.code - 1], true)) c = byHost_(c.r[LG.host - 1]);   // callers hold the script lock
  const r = c.r, code = r[LG.code - 1], book = clubBook_(r), s = settings_();
  const m = book_().getSheetByName("Club members"), p = book_().getSheetByName("Club progress");
  const prog = {};
  if (p && book) rows_(p, CLUB_PROGRESS_HEAD.length).filter(x => x[0] === code && x[3] === book.id)
    .forEach(x => prog[x[1]] = { progress: Number(x[4]) || 0, updated: x[5] instanceof Date ? x[5].getTime() : Date.parse(x[5]) || 0 });
  const members = m ? rows_(m, CLUB_MEMBER_HEAD.length).filter(x => x[1] === code)
    .map(x => ({ id: hash_(x[3]), name: x[4] || "Member", joined: x[0] instanceof Date ? x[0].getTime() : Date.parse(x[0]) || 0, progress: prog[x[3]] ? prog[x[3]].progress : null, updated: prog[x[3]] ? prog[x[3]].updated : null })) : [];
  const quizzes = book ? clubQuizzes_(code, book.id) : [];
  const sets = {}; quizzes.forEach(q => (sets[q.set] = sets[q.set] || { set: q.set, unlock: q.unlock, questions: 0, shared: /^yes$/i.test(q.shared), from: q.from, items: [] }).items.push({ q: q.q, a: q.a, b: q.b, c: q.c, d: q.d, answer: q.answer, explanation: q.explanation }));
  Object.keys(sets).forEach(k => sets[k].questions = sets[k].items.length);
  return { ok: true, host: true, club: clubBrand_(r), book, next: clubNext_(code), past: clubPast_(code), events: clubEvents_(code, true, true), quizSets: Object.keys(sets).map(k => sets[k]),
    members, leaderboard: book ? clubBoard_(code, book.id) : [], memberLink: clubLink_(s, code) || `${SITE}/app/#club=${code}`,
    shelf: clubShelf_(code, true).shelf, totals: clubShelf_(code, true).totals };
}

/* League emails to the club's contact */
function sendLeagueReceived_(name, email, club) {
  MailApp.sendEmail({ to: email, name: "Nouveau", subject: `We've received the League sign-up for ${club}`,
    body: `Hi ${first_(name)},\n\nThank you for signing up ${club} for the Nouveau League. We review every club and will email you shortly. Once approved, you'll get a link for your members to use the Nouveau app.${FOOT_TEXT}`,
    htmlBody: shell_(`<p class="nv-h" style="margin:0 0 16px;font:300 26px/1.3 Arial,sans-serif;color:${NAVY}">Sign-up received</p>
<p style="margin:0 0 14px">Hi ${esc_(first_(name))},</p>
<p style="margin:0 0 14px">Thank you for signing up <b>${esc_(club)}</b> for the Nouveau League. We review every club and will email you shortly.</p>
<p style="margin:0">Once approved, you'll get a link your members can use to join the Nouveau app as ${esc_(club)}.</p>`) });
}
function sendLeagueInvite_(name, email, club, link, host, s) {
  const code = (String(link).match(/#club=([A-Z2-9]{8})/) || [])[1] || "";
  const hostUrl = host && s && s["App link"] ? `${s["App link"]}#host=${host}` : "";
  const share = `${club} is in the Nouveau League. Read with us in the Nouveau app: ${link} . Using the app from your Home Screen? Go to Library > League and enter club code ${code}.`;
  MailApp.sendEmail({ to: email, name: "Nouveau", subject: `${club} is in the Nouveau League`,
    body: `Hi ${first_(name)},\n\n${club} is approved and now appears in the League table in the Nouveau app.\n\nYour members' link:\n${link}\nClub code: ${code} (members using the Home Screen app enter it in Library > League)\n\nShare it in your club's group chat. Each member opens it, adds their name, and they're in as ${club}. Best on iPhone: add Nouveau to the Home Screen first (Share, then "Add to Home Screen"), open it from there and enter the club code in Library > League. Step-by-step guide: ${SITE}/guide.html\n\nMessage you can paste:\n${share}${hostUrl ? `\n\nRun your club in the app (for you as host only, keep it private):\n${hostUrl}\nHost code: ${host} (in the app: Settings > Run a club). Set your book of the month, events and quizzes, add your logo and colour, and see your members' progress.` : ""}\n\nIn the app: your club page, the League table, reading tools and reminders.${FOOT_TEXT}`,
    htmlBody: shell_(`<p class="nv-h" style="margin:0 0 16px;font:300 26px/1.3 Arial,sans-serif;color:${NAVY}">${esc_(club)} is in the League</p>
<p style="margin:0 0 14px">Hi ${esc_(first_(name))},</p>
<p style="margin:0 0 14px"><b>${esc_(club)}</b> is approved and now appears in the League table in the Nouveau app.</p>
<p style="margin:0 0 24px">Here is your members' link. Share it in your club's group chat: each member opens it on their phone, adds their name, and they're in as ${esc_(club)}.</p>
<p style="margin:0 0 12px">${button_(link, "Open the Nouveau app")}</p>
<p class="nv-m" style="margin:0 0 12px;font-size:14px;color:${MUTED};word-break:break-all">${esc_(link)}</p>
<p style="margin:0 0 24px">Club code: <b style="letter-spacing:2px">${esc_(code)}</b>. Members who use Nouveau from their Home Screen enter it in Library &gt; League, because a link always opens in the browser.</p>
<p style="margin:0 0 8px"><b>Message you can paste</b></p>
<p class="nv-panel" style="margin:0 0 24px;padding:16px 18px;border-radius:10px;background:#EEF0F8;color:${NAVY}">${esc_(share)}</p>
${hostUrl ? `<p style="margin:0 0 8px"><b>Run your club in the app</b></p>
<p style="margin:0 0 16px">This link is for you as host only, so keep it private. Set your book of the month, events and quizzes, add your logo and colour, and see your members' progress.</p>
<p style="margin:0 0 12px">${button_(hostUrl, "Open your host tools")}</p>
<p style="margin:0 0 24px">Host code: <b style="letter-spacing:2px">${esc_(host)}</b> (in the app: Settings &gt; Run a club).</p>` : ""}
<p style="margin:0 0 8px"><b>In the app</b></p>
<p style="margin:0 0 14px">Your club page, the League table, reading tools and reminders.</p>
<p style="margin:0 0 14px">Best on iPhone: add Nouveau to the Home Screen first (Share, then "Add to Home Screen"), open it from there and enter the club code in Library &gt; League. <a class="nv-lnk" href="${SITE}/guide.html" style="color:${NAVY}">Step-by-step guide</a>.</p>
<p class="nv-m" style="margin:0;font-size:14px;color:${MUTED}">Keep this link within your club. If it is shared too widely, reply to this email and we'll issue a new one.</p>`) });
}
function sendLeagueDeclined_(name, email, club) {
  MailApp.sendEmail({ to: email, name: "Nouveau", subject: `Your Nouveau League sign-up`,
    body: `Hi ${first_(name)},\n\nThank you for signing up ${club} for the Nouveau League. We can't add the club this round, but you're welcome to apply again later, and your members can still join Nouveau at ${SITE}.${FOOT_TEXT}`,
    htmlBody: shell_(`<p style="margin:0 0 14px">Hi ${esc_(first_(name))},</p>
<p style="margin:0 0 14px">Thank you for signing up <b>${esc_(club)}</b> for the Nouveau League. We can't add the club this round, but you're welcome to apply again later.</p>
<p style="margin:0">Your members can still read with Nouveau: <a class="nv-lnk" href="${SITE}" style="color:${NAVY}">experiencenouveau.com</a>.</p>`) });
}

/** Run from the editor: new code for a club whose link leaked (old link stops working; members who already joined stay). Pass the club name. */
function resetClubLink(clubName) {
  const { t, rows } = leagueRows_();
  const i = rows.findIndex(r => String(r[1]).toLowerCase() === String(clubName || "").toLowerCase());
  if (i < 0) { console.log("No club named " + clubName); return; }
  const old = rows[i][LG.code - 1], code = clubCode_(rows.map(x => x[LG.code - 1]));
  t.getRange(i + 2, LG.code).setValue(code);
  t.getRange(i + 2, LG.invited).setValue("");
  const m = book_().getSheetByName("Club members");
  if (m && m.getLastRow() > 1 && old) {
    const r = m.getRange(2, 2, m.getLastRow() - 1, 1); r.setValues(r.getValues().map(x => [x[0] === old ? code : x[0]]));
  }
  sendLeagueInvites_();
  console.log(`${rows[i][1]}: new code ${code}; invite re-sent if App link is set.`);
}

/** Run from the editor: lifts the "one email per address" limit for every sign-up, so anyone can request
 *  their sign-in code again straight away. Sends nothing. */
function clearLinkLimits() {
  const sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return;
  const emails = sh.getRange(2, 3, n, 1).getValues().map(r => String(r[0]).trim().toLowerCase()).filter(String);
  CacheService.getScriptCache().removeAll(emails.map(e => "link-" + e));
  console.log("Cleared the resend limit for " + emails.length + " sign-ups.");
}

/** Run once from the editor at launch: sets "App link" (turns on link emails, the app button in new
 *  sign-up emails and League invites) and sends any held League invites now. Emails no existing member. */
function launchApp() {
  setSetting_("App link", SITE + "/app/");
  sendLeagueInvites_();
  console.log("App link set to " + settings_()["App link"] + ". Held League invites sent (if any).");
}


/* ---------- one-off: introduce the app to members who signed up before launch (5 Dec 2026) ---------- */

const APP_LAUNCH = new Date("2026-12-05T08:55:00+01:00");
const INTRO_COL = 11;   // column K "App intro sent"

/** Sends the app introduction to every member who signed up before the launch and has not had it. Run once from the editor. */
function announceApp() {
  const sh = sheet_(), s = settings_();
  if (!s["App link"]) throw new Error("App link is not set in Settings.");
  sh.getRange(1, INTRO_COL).setValue("App intro sent");
  const n = sh.getLastRow() - 1, rows = sh.getRange(2, 1, n, INTRO_COL).getValues();
  const me = Session.getEffectiveUser().getEmail().toLowerCase();
  let sent = 0;
  rows.forEach((r, i) => {
    const [ts, name, email, , pioneer] = r, done = r[INTRO_COL - 1], row = i + 2;
    if (!email || done || !ts || typeof ts.getTime !== "function" || ts >= APP_LAUNCH) return;
    if (String(email).trim().toLowerCase() === me || MailApp.getRemainingDailyQuota() < 5) return;
    try {
      sendAppIntro_(String(name), String(email).trim(), pioneer === "Yes", s, keyForRow_(sh, row), false);
      sh.getRange(row, INTRO_COL).setValue(new Date()); sent++;
    } catch (err) { console.error("App intro failed for row " + row + ": " + err); }
  });
  console.log("App introduction sent to " + sent + " members.");
}

/** Sends the pioneer and waitlist versions to this account only. */
function testAppIntro() {
  const me = Session.getEffectiveUser().getEmail(), s = settings_();
  sendAppIntro_("Abdulalim", me, true, s, "0".repeat(32), true);
  sendAppIntro_("Abdulalim", me, false, s, "0".repeat(32), true);
}

function sendAppIntro_(name, email, pioneer, s, key, isTest) {
  const first = first_(name), n = esc_(first), link = appLink_(s, key), next = s.sessions.find(r => !sessionDone_(r)) || [];
  const status = pioneer
    ? "Your pioneer status and free lifetime membership are already on your Reader's passport inside the app."
    : "Your membership confirmation still arrives as planned. You can start reading in the app today.";
  const step = (num, text) => `<tr><td class="nv-h" style="vertical-align:top;padding:6px 12px 6px 0;font:500 15px Arial,sans-serif;color:${ACCENT};width:20px">${num}</td><td style="padding:6px 0">${text}</td></tr>`;
  const html = shell_(`
<h1 class="nv-h" style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">The Nouveau app is here, <i>${n}</i>.</h1>
<p style="margin:0 0 16px">Everything for the month now lives in one place: ${read_(s)}, your reading plan, every session in your time zone, quizzes as you read, and the monthly leaderboard.</p>
<p class="nv-panel" style="margin:0 0 24px;padding:16px 20px;background:#F4F5FA;border-radius:10px;color:${NAVY}">When December's sessions end, the top reader on the leaderboard becomes our King or Queen of the month and chooses January's book.</p>
<p class="nv-h" style="margin:0 0 4px;font-weight:500;color:${NAVY}">Set up in two minutes</p>
<table role="presentation" cellpadding="0" cellspacing="0" style="border-collapse:collapse;margin:0 0 20px">
${step(1, `On iPhone, open <a class="nv-lnk" href="${s["App link"]}" style="color:${NAVY}">experiencenouveau.com/app</a> in Safari, tap Share, then <b>Add to Home Screen</b>. Open Nouveau from your Home Screen.`)}
${step(2, `Tap <b>I've signed up on the website</b> and enter this email address.`)}
${step(3, `Type the 6-digit code we email you. You're in.`)}
</table>
<p style="margin:0 0 8px">Using a computer or Android? This button signs you in straight away:</p>
<p style="margin:0 0 20px">${button_(link, "Open the Nouveau app")}</p>
<p style="margin:0 0 16px">${status}</p>
<p style="margin:0 0 16px">Our first session: ${esc_(next[1] || "")}, ${esc_(next[0] || "")}, ${esc_(next[2] || "")}, on <a class="nv-lnk" href="${s["Clubhouse link"]}" style="color:${NAVY}">Clubhouse</a>.</p>
<p class="nv-m" style="margin:0;font-size:14px;color:${MUTED}">Stuck? <a class="nv-lnk" href="${SITE}/guide.html" style="color:${MUTED}">The step-by-step guide</a> covers every screen. The button above is personal, so please don't forward this email.</p>`);
  MailApp.sendEmail({
    to: email, name: "Nouveau", subject: `${isTest ? "[TEST] " : ""}The Nouveau app is here, ${first}`, htmlBody: html,
    body: `The Nouveau app is here, ${first}.\n\nEverything for the month now lives in one place: ${s["Book title"]}, your reading plan, every session in your time zone, quizzes as you read, and the monthly leaderboard. When December's sessions end, the top reader becomes our King or Queen of the month and chooses January's book.\n\nSet up in two minutes:\n1. On iPhone, open ${s["App link"]} in Safari, tap Share, then Add to Home Screen. Open Nouveau from your Home Screen.\n2. Tap "I've signed up on the website" and enter this email address.\n3. Type the 6-digit code we email you.\n\nOn a computer or Android, this personal link signs you in straight away: ${link}\n\n${status}\n\nFirst session: ${next[1] || ""}, ${next[0] || ""}, ${next[2] || ""}, on Clubhouse.\nStep-by-step guide: ${SITE}/guide.html${FOOT_TEXT}`
  });
}

/* ---------- daily run (7-8 AM Lagos) ---------- */

/** Sends any missed first emails, day-2 emails and due confirmations. */
function sendConfirmations() {
  try { sendLeagueInvites_(); } catch (err) { console.error("League invites failed: " + err); }
  try { drawSwaps_(); } catch (err) { console.error("BookSwap draw failed: " + err); }
  try { rolloverClubs_(); } catch (err) { console.error("Club rollover failed: " + err); }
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
        sendConfirmation_(String(name), String(email), s, false, keyForRow_(sh, row));
        sh.getRange(row, 8).setValue(new Date());
        if (!day2) sh.getRange(row, 9).setValue("Skipped: confirmed");
        return;
      }
      if (!confirmed && !day2 && dayOf(ts, 1) <= today) {
        sendDay2_(String(name), String(email), ts, s, false, keyForRow_(sh, row));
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

/* ---------- League outreach (owner, 10 Dec 2026) ----------
   "Outreach" tab: one row per club. Only rows with Status "Ready to email" are sent,
   up to OUTREACH_PER_DAY a day by the daily sendOutreach trigger (10-11 AM Lagos).
   A row sent gets Status "Sent" and Sent on. One follow-up goes 5+ days later to rows
   still "Sent" (no reply marked) once Follow-ups is "Yes" in Settings.
   STOP replies: set the row's Status to "Opted out" by hand. */
const OUTREACH_HEAD = ["Added", "Club", "City", "Country", "Email", "Status", "Sent on", "Follow-up on", "Notes"];
const OR = { club: 2, city: 3, country: 4, email: 5, status: 6, sent: 7, follow: 8, notes: 9 };
const OUTREACH_PER_DAY = 12;
const OUTREACH_PDF = "https://experiencenouveau.com/brand/league/nouveau-league-one-pager.pdf";

function setupOutreach() {
  const t = tab_("Outreach", OUTREACH_HEAD);
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(["To verify", "Ready to email", "Sent", "Followed up", "Replied", "Signed up", "Not interested", "Opted out", "Bounced"], true).build();
  t.getRange(2, OR.status, 500, 1).setDataValidation(rule);
  ScriptApp.getProjectTriggers().filter(x => x.getHandlerFunction() === "sendOutreach").forEach(x => ScriptApp.deleteTrigger(x));
  ScriptApp.newTrigger("sendOutreach").timeBased().everyDays(1).atHour(10).inTimezone(TZ).create();
  console.log("Outreach tab ready; daily send scheduled for 10-11 AM " + TZ);
}

// Adds clubs that are not already on the tab (matched by email). Edit the list, then run.
function addOutreachRows() {
  const list = OUTREACH_BATCH_;
  const t = tab_("Outreach", OUTREACH_HEAD);
  const have = new Set(rows_(t, OUTREACH_HEAD.length).map(r => String(r[OR.email - 1]).trim().toLowerCase()));
  const add = list.filter(r => r[3] && !have.has(r[3].trim().toLowerCase()))
    .map(r => [new Date(), cell_(r[0]), cell_(r[1]), cell_(r[2]), r[3].trim(), r[4] || "To verify", "", "", cell_(r[5] || "")]);
  if (add.length) t.getRange(t.getLastRow() + 1, 1, add.length, OUTREACH_HEAD.length).setValues(add);
  console.log("Added " + add.length + " clubs");
}

// Marks every "To verify" row as "Ready to email" (run after the owner approves the batch).
function approveOutreachBatch() {
  const t = tab_("Outreach", OUTREACH_HEAD); let n = 0;
  rows_(t, OUTREACH_HEAD.length).forEach((r, i) => { if (r[OR.status - 1] === "To verify") { t.getRange(i + 2, OR.status).setValue("Ready to email"); n++; } });
  console.log("Approved " + n);
}

/** One readable line for the owner: how the club meets, how it reads and whether it wants the League. */
function clubFormatText_(p) {
  const reads = { own: "Reads: own books", shared: "Reads: one book together", mix: "Reads: a mix" }[p.reads] || "";
  const league = { yes: "League: yes", later: "League: not now" }[p.league] || "";
  return [p.format ? "Meets: " + String(p.format).slice(0, 20) : "", reads, league].filter(Boolean).join(" · ");
}

function outreachText_(club, follow) {
  if (follow) return `Hi ${club} team,\n\nA quick follow-up on my note about Nouveau for clubs, the free app for book clubs. We're opening to clubs in small groups from January: your club page, reading sessions and a reading timer, events and what everyone is reading, whether you read one book together or each your own.\n\nIf ${club} would like a place, sign-up takes two minutes: ${SITE}/league\n\nTobi, Nouveau\n\nReply STOP and we won't write again.`;
  return `Hi ${club} team,\n\nI'm Tobi from Nouveau, a book club in Abuja. We've built Nouveau for clubs, a free app for book clubs in Nigeria, across Africa and abroad.\n\nYour club gets its own page in the app, with your name, logo and colour. Members track their reading, join your sessions and events, and see what everyone is reading. It works whether you read one book together or each read your own: silent-reading clubs get a reading timer and a shelf of what everyone's on.\n\nIt's free, and we're opening to clubs in small groups from January. Sign up to get a place. If your club enjoys a little competition, the Nouveau League is there too (one shared book a round, from February), but it's optional.\n\nSigning up takes two minutes: ${SITE}/league\n\nHappy to answer anything or set up a short call.\n\nTobi, Nouveau\n\nReply STOP and we won't write again.`;
}

const OUTREACH_NOTE = "You're receiving this because your book club's contact details are public. Reply STOP and we won't write again.";

function outreachHtml_(club, follow) {
  const c = esc_(club), p = 'style="margin:0 0 14px"';
  if (follow) return shell_(`<p class="nv-h" style="margin:0 0 16px;font:300 26px/1.3 Arial,sans-serif;color:${NAVY}">A place is still open for <i>${c}</i></p>
<p ${p}>Hi ${c} team,</p>
<p ${p}>A quick follow-up on my note about <b>Nouveau for clubs</b>, the free app for book clubs. We're opening to clubs in small groups from January: your club page, reading sessions and a reading timer, events and what everyone is reading, whether you read one book together or each your own.</p>
<p style="margin:0 0 24px">If ${c} would like a place, sign-up takes two minutes.</p>
<p style="margin:0 0 24px">${button_(SITE + "/league", "Sign up your club")}</p>
<p style="margin:0">Tobi, Nouveau</p>`, OUTREACH_NOTE);
  return shell_(`<p class="nv-h" style="margin:0 0 16px;font:300 26px/1.3 Arial,sans-serif;color:${NAVY}">A free app for <i>${c}</i></p>
<p ${p}>Hi ${c} team,</p>
<p ${p}>I'm Tobi from Nouveau, a book club in Abuja. We've built <b>Nouveau for clubs</b>, a free app for book clubs in Nigeria, across Africa and abroad.</p>
<p ${p}>Your club gets its own page in the app, with your name, logo and colour. Members track their reading, join your sessions and events, and see what everyone is reading. It works whether you read one book together or each read your own: silent-reading clubs get a reading timer and a shelf of what everyone's on.</p>
<p style="margin:0 0 24px">It's free, and we're opening to clubs in small groups from <b>January</b>. Sign up to get a place. If your club enjoys a little competition, the <b>Nouveau League</b> is there too (one shared book a round, from February), but it's optional.</p>
<p style="margin:0 0 24px">${button_(SITE + "/league", "Sign up your club")}</p>
<p ${p}>Happy to answer anything or set up a short call. Just reply to this email.</p>
<p style="margin:0">Tobi, Nouveau</p>`, OUTREACH_NOTE);
}

function sendOutreachEmail_(to, club, follow) {
  const subject = follow ? `Re: A free app for ${club}` : `A free app for ${club}`;
  MailApp.sendEmail({ to: to, name: "Tobi from Nouveau", subject: subject, body: outreachText_(club, follow), htmlBody: outreachHtml_(club, follow) });
}

function sendOutreach() {
  const t = book_().getSheetByName("Outreach"); if (!t) return;
  const s = settings_(), today = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd");
  const quota = Math.min(OUTREACH_PER_DAY, MailApp.getRemainingDailyQuota() - 30);   // keep room for member emails
  if (quota <= 0) return;
  let sent = 0;
  const rows = rows_(t, OUTREACH_HEAD.length);
  for (let i = 0; i < rows.length && sent < quota; i++) {
    const r = rows[i], status = r[OR.status - 1], email = String(r[OR.email - 1]).trim();
    if (status !== "Ready to email" || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) continue;
    try { sendOutreachEmail_(email, r[OR.club - 1], false); t.getRange(i + 2, OR.status, 1, 2).setValues([["Sent", today]]); sent++; }
    catch (err) { t.getRange(i + 2, OR.status).setValue("Bounced"); console.error(email + ": " + err); }
  }
  if (String(s["Follow-ups"] || "").toLowerCase() === "yes") {
    for (let i = 0; i < rows.length && sent < quota; i++) {
      const r = rows[i], on = dateOnly_(r[OR.sent - 1]);
      if (r[OR.status - 1] !== "Sent" || !on || r[OR.follow - 1]) continue;
      if ((new Date(today) - new Date(on)) / 864e5 < 5) continue;
      try { sendOutreachEmail_(String(r[OR.email - 1]).trim(), r[OR.club - 1], true); t.getRange(i + 2, OR.status, 1, 3).setValues([["Followed up", r[OR.sent - 1], today]]); sent++; }
      catch (err) { console.error("Follow-up " + r[OR.email - 1] + ": " + err); }
    }
  }
  if (sent) console.log("Outreach sent: " + sent);
}

// Sends the invitation and the follow-up to this account only.
function testOutreach() {
  const me = Session.getEffectiveUser().getEmail();
  sendOutreachEmail_(me, "[TEST] Sample Book Club", false);
  sendOutreachEmail_(me, "[TEST] Sample Book Club", true);
}

// New clubs go straight into the sheet's "Outreach" tab. Contact details never go in this file: the repository is public.
const OUTREACH_BATCH_ = [];

/* ---------- tests (send to this account only) ---------- */

function sendTestEmails() {
  const me = Session.getEffectiveUser().getEmail(), s = settings_();
  sendWelcome_("Abdulalim", me, new Date(), s, true, "0".repeat(32));
  sendDay2_("Abdulalim", me, new Date(), s, true, "0".repeat(32));
  sendConfirmation_("Abdulalim", me, s, true, "0".repeat(32));
  sendPioneer_("Abdulalim", me, s, true, "0".repeat(32));
  if (s["App link"]) sendAppLink_("Abdulalim", me, appLink_(s, "0".repeat(32)), true);
}

/* ---------- email building blocks ---------- */

function dueDate_(d) { return new Date(d.getTime() + DAYS_TO_CONFIRM * 864e5); }
function esc_(s) { return String(s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])); }
function first_(name) { const n = String(name || "").trim().split(/\s+/)[0] || "there"; return n.charAt(0).toUpperCase() + n.slice(1); }

function sessions_(s) {
  return `<table role="presentation" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;margin:8px 0 0">
${s.sessions.map((row) => { const [d, what, when, link] = row, done = sessionDone_(row); return `<tr><td class="nv-h nv-line" style="padding:12px 0;border-bottom:1px solid #E4E6EF;font:500 15px Arial,sans-serif;color:${done ? MUTED : NAVY};width:110px">${esc_(d)}</td><td class="nv-h nv-line" style="padding:12px 0;border-bottom:1px solid #E4E6EF;font:300 15px Arial,sans-serif;color:${done ? MUTED : NAVY}">${done ? `<s>${esc_(what)}</s>` : esc_(what)}<br><span class="nv-m" style="color:${MUTED};font-size:13px">${done ? "Done" : esc_(when)}${!done && link ? ` · <a class="nv-lnk" href="${esc_(link)}" style="color:${NAVY}">Join on Clubhouse</a>` : ""}</span></td></tr>`; }).join("")}
</table>`;
}
function sessionsText_(s) { return s.sessions.map((row) => { const [d, what, when, link] = row; return sessionDone_(row) ? `${d}: ${what}, done` : `${d}: ${what}, ${when}${link ? ` (${link})` : ""}`; }).join("\n"); }

function shell_(inner, note) {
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
<tr><td class="nv-m nv-line" style="padding:20px 36px 32px;border-top:1px solid #E4E6EF;font:300 13px/1.6 Arial,sans-serif;color:${MUTED}"><img src="${ICON}" width="32" height="32" alt="" style="display:block;border:0;width:32px;height:32px;border-radius:7px;margin:0 0 14px">Read together, wherever you are.<br><a href="${SITE}" class="nv-m" style="color:${MUTED}">experiencenouveau.com</a> &middot; <a href="https://instagram.com/experiencenouveau" class="nv-m" style="color:${MUTED}">@experiencenouveau</a><br><span style="font-size:12px">${note || `You're receiving this because you signed up at experiencenouveau.com. Reply STOP to stop these emails.`} <a href="${SITE}/privacy.html" class="nv-m" style="color:${MUTED}">Privacy notice</a></span></td></tr>
</table></div></body></html>`;
}
const FOOT_TEXT = `\n\nNouveau\n${SITE}\n\nYou're receiving this because you signed up at experiencenouveau.com. Reply STOP to stop these emails. Privacy notice: ${SITE}/privacy.html`;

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

function sendWelcome_(name, email, signedUp, s, isTest, key) {
  const n = esc_(first_(name));
  const due = Utilities.formatDate(dueDate_(signedUp), TZ, "EEEE, d MMMM");
  const html = shell_(`
<h1 class="nv-h" style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">Welcome aboard, <i>${n}</i>.</h1>
<p style="margin:0 0 16px">Thank you for requesting to join Nouveau. You've been added to our waitlist.</p>
<p class="nv-panel" style="margin:0 0 24px;padding:16px 20px;background:#F4F5FA;border-radius:10px;color:${NAVY}">You'll receive your membership confirmation in 3 days, by <b>8:00 AM (WAT) on ${due}</b>.</p>
<p class="nv-h" style="margin:0 0 4px;font-weight:500;color:${NAVY}">While you wait</p>
<p style="margin:0 0 8px">This month we're reading ${read_(s)}. Start reading, and catch the film if you can.</p>
${sessions_(s)}
<p style="margin:24px 0 0">${button_(s["Clubhouse link"], "Our sessions on Clubhouse")}</p>
${appBlock_(s, key)}`);
  MailApp.sendEmail({
    to: email, name: "Nouveau", subject: `${isTest ? "[TEST] " : ""}Welcome aboard, ${first_(name)}`, htmlBody: html,
    body: `Welcome aboard, ${first_(name)}.\n\nThank you for requesting to join Nouveau. You've been added to our waitlist. You'll receive your membership confirmation in 3 days, by 8:00 AM (WAT) on ${due}.\n\nThis month we're reading ${s["Book title"]} by ${s["Book author"]}.\n${sessionsText_(s)}\n\nSessions on Clubhouse: ${s["Clubhouse link"]}${appText_(s, key)}${FOOT_TEXT}`
  });
}

function sendDay2_(name, email, signedUp, s, isTest, key) {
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
<p style="margin:0 0 16px">Once a month we talk about the book. Any book is welcome, even if you're reading something else.</p>
<p class="nv-h" style="margin:0 0 4px;font-weight:500;color:${NAVY}">The Nouveau app</p>
<p style="margin:0 0 24px">Your reading plan, every session in your time zone, quizzes as you read and the monthly leaderboard. The top reader when the month's sessions end becomes King or Queen and chooses next month's book. <a class="nv-lnk" href="${SITE}/guide.html" style="color:${NAVY}">How to set it up</a>.</p>
<p style="margin:0 0 8px">This month: ${read_(s)}.</p>
${sessions_(s)}
<p style="margin:24px 0 0;font-size:14px">Sessions run on <a href="${s["Clubhouse link"]}" style="color:${NAVY}">Clubhouse</a>. It's free; download the app before your first session.</p>
${appBlock_(s, key)}`);
  MailApp.sendEmail({
    to: email, name: "Nouveau", subject: `${isTest ? "[TEST] " : ""}How Nouveau works, ${first_(name)}`, htmlBody: html,
    body: `How Nouveau works, ${first_(name)}.\n\nYour confirmation arrives on ${due} morning.\n\nSilent reading: we read quietly together, with a short chat at the end.\nRead-aloud days: members take turns reading a passage they loved.\nThe meet: once a month we talk about the book. Any book is welcome.\nThe Nouveau app: reading plan, sessions in your time zone, quizzes and the monthly leaderboard. Set-up guide: ${SITE}/guide.html\n\nThis month: ${s["Book title"]} by ${s["Book author"]}.\n${sessionsText_(s)}\n\nClubhouse: ${s["Clubhouse link"]}${appText_(s, key)}${FOOT_TEXT}`
  });
}

function sendConfirmation_(name, email, s, isTest, key) {
  const first = first_(name), n = esc_(first);
  const badgeUrl = `${site_()}/badge.html?name=${encodeURIComponent(first)}`;
  const chat = s["WhatsApp group link"];
  const html = shell_(`
<h1 class="nv-h" style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">Congratulations, <i>${n}</i>. Welcome to Nouveau.</h1>
<p style="margin:0 0 24px">Your membership is confirmed. Here's your member badge.</p>
${badge_("member", n)}
<p style="margin:12px 0 28px;font-size:14px"><a class="nv-lnk" href="${badgeUrl}" style="color:${NAVY}">Download your badge to share</a> and tag @experiencenouveau.</p>
<p style="margin:0 0 20px"><span class="nv-h" style="display:block;margin:0 0 8px;font-weight:500;color:${NAVY}">Our WhatsApp group chat</span>${button_(chat, "Join here")}</p>
<p style="margin:0 0 8px">This month we're reading ${read_(s)}.</p>
${sessions_(s)}
<p style="margin:20px 0 0;font-size:14px">Sessions run on <a href="${s["Clubhouse link"]}" style="color:${NAVY}">Clubhouse</a>. See you there.</p>
${appBlock_(s, key)}`);
  MailApp.sendEmail({
    to: email, name: "Nouveau", subject: `${isTest ? "[TEST] " : ""}Congratulations, ${first}. Welcome to Nouveau.`, htmlBody: html,
    body: `Congratulations, ${first}. Welcome to Nouveau.\n\nYour membership is confirmed.\n\nJoin our WhatsApp group chat here: ${chat}\nYour member badge: ${badgeUrl}\n\nThis month: ${s["Book title"]} by ${s["Book author"]}.\n${sessionsText_(s)}\nClubhouse: ${s["Clubhouse link"]}${appText_(s, key)}${FOOT_TEXT}`
  });
}

function sendPioneer_(name, email, s, isTest, key) {
  const first = first_(name), n = esc_(first);
  const badgeUrl = `${site_()}/badge.html?name=${encodeURIComponent(first)}&type=pioneer`;
  const html = shell_(`
<h1 class="nv-h" style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">Welcome back, <i>${n}</i>.</h1>
<p style="margin:0 0 16px">Thank you for being with us these past 5 years, even amidst our silence. We appreciate your patience.</p>
<p style="margin:0 0 24px">Let's unravel this next phase together.</p>
${badge_("pioneer", n)}
<p style="margin:12px 0 28px;font-size:14px"><a class="nv-lnk" href="${badgeUrl}" style="color:${NAVY}">Download your pioneer badge to share</a> and tag @experiencenouveau.</p>
<p style="margin:0 0 8px">As a pioneer, your membership is free for life. This month we're reading ${read_(s)}.</p>
${sessions_(s)}
<p style="margin:24px 0 0">${button_(s["Clubhouse link"], "Our sessions on Clubhouse")}</p>
${appBlock_(s, key)}`);
  MailApp.sendEmail({
    to: email, name: "Nouveau", subject: `${isTest ? "[TEST] " : ""}Welcome back, ${first}. Thank you for waiting with us.`, htmlBody: html,
    body: `Welcome back, ${first}.\n\nThank you for being with us these past 5 years, even amidst our silence. We appreciate your patience. Let's unravel this next phase together.\n\nYour pioneer badge: ${badgeUrl}\n\nAs a pioneer, your membership is free for life.\nThis month: ${s["Book title"]} by ${s["Book author"]}.\n${sessionsText_(s)}\nClubhouse: ${s["Clubhouse link"]}${appText_(s, key)}${FOOT_TEXT}`
  });
}

/* ---------- Events: RSVPs, door check-in, anonymous reading stats and owner counts ----------
 * Settings keys: "Event name", "Event date" (e.g. Sat 30 Jan), "Event time", "Event rooms" (e.g. Abuja, Lagos),
 * "Event venues" (e.g. Abuja: venue TBA | Lagos: venue TBA), "RSVP open" (Yes/No), "Check-in code" (door volunteers),
 * "Stats code" (owner counts). RSVPs land in the "RSVPs" tab; each guest gets a 6-character ticket code by email.
 * The door page (checkin.html) lists names and rooms only, never emails.
 */
const RSVP_HEAD = ["Time", "Event", "Name", "Email", "Room", "Member", "Ticket", "Status", "Checked in", "Source"];
const STATS_HEAD = ["Week", "Reader", "Active", "Book", "Progress", "Quizzes", "In a club", "Updated"];
/** The raw value of a Settings row (dates stay dates; settings_() gives display text). */
function settingRaw_(key) {
  const st = book_().getSheetByName("Settings");
  if (!st || st.getLastRow() < 1) return "";
  const v = st.getRange(1, 1, st.getLastRow(), 2).getValues().find(r => String(r[0]).trim() === key);
  return v ? v[1] : "";
}
function eventInfo_() {
  const s = settings_(), name = String(s["Event name"] || "").trim();
  if (!name) return null;
  const rawDate = settingRaw_("Event date");                    // Sheets turns "30 Jan 2027" into a date: show it with its true weekday
  if (rawDate instanceof Date) {                                // date-only cells arrive as midnight UTC; anything else in the sheet's time zone
    const dateOnly = rawDate.getUTCHours() === 0 && rawDate.getUTCMinutes() === 0;
    s["Event date"] = Utilities.formatDate(rawDate, dateOnly ? "UTC" : book_().getSpreadsheetTimeZone(), "EEE d MMM yyyy");
  }
  const rooms = String(s["Event rooms"] || "").split(",").map(x => x.trim()).filter(String);
  const venues = {}; String(s["Event venues"] || "").split("|").forEach(v => { const m = v.split(":"); if (m[1]) venues[m[0].trim()] = m.slice(1).join(":").trim(); });
  return { id: name.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, ""), name, date: s["Event date"] || "", time: s["Event time"] || "",
    rooms: rooms.length ? rooms : ["Abuja"], venues, open: /^yes$/i.test(String(s["RSVP open"] || "")) };
}
function rsvpRows_() { const t = tab_("RSVPs", RSVP_HEAD); return { t, rows: rows_(t, RSVP_HEAD.length) }; }
function ticket_(taken) {
  const A = "ABCDEFGHJKMNPQRSTUVWXYZ23456789";
  for (;;) { const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid()); let c = ""; for (let i = 0; i < 6; i++) c += A[(b[i] + 256) % A.length]; if (taken.indexOf(c) < 0) return c; }
}

/** Public event card for the event page: details and how many are going (a count, never names). */
function eventPublic_() {
  const e = eventInfo_();
  if (!e) return { ok: true, event: null };
  const { rows } = rsvpRows_(), going = {};
  rows.filter(r => r[1] === e.id && !/^cancelled$/i.test(r[7])).forEach(r => going[r[4]] = (going[r[4]] || 0) + 1);
  return { ok: true, event: Object.assign(e, { going }) };
}

/** RSVP from the event page (form post). One RSVP per email per event; repeating it resends the ticket. */
function rsvp_(p) {
  const e = eventInfo_();
  const email = String(p.email || "").trim().toLowerCase(), name = cell_(String(p.name || "").trim(), 60);
  if (!e || !e.open || !name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return;
  const room = e.rooms.indexOf(String(p.room || "")) >= 0 ? String(p.room) : e.rooms[0];
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  let tk, existed = false;
  try {
    const { t, rows } = rsvpRows_();
    const i = rows.findIndex(r => r[1] === e.id && String(r[3]).toLowerCase() === email);
    if (i >= 0) { existed = true; tk = rows[i][6]; t.getRange(i + 2, 3, 1, 3).setValues([[name, email, room]]); t.getRange(i + 2, 8).setValue("Going"); }
    else {
      const sh = sheet_(), n = sh.getLastRow() - 1;
      const member = n > 0 && sh.getRange(2, 3, n, 1).getValues().some(r => String(r[0]).trim().toLowerCase() === email) ? "Yes" : "No";
      tk = ticket_(rows.map(r => r[6]));
      t.appendRow([new Date(), e.id, name, email, room, member, tk, "Going", "", cell_(p.source, 200)]);
    }
  } finally { lock.releaseLock(); }
  if (!underHourlyCap_()) return;
  try { sendRsvp_(name, email, e, room, tk, existed); } catch (err) { console.error("RSVP email failed: " + err); }
}
function sendRsvp_(name, email, e, room, tk, again) {
  const when = [e.date, e.time].filter(String).join(", "), venue = e.venues[room] || "Venue to be announced";
  MailApp.sendEmail({ to: email, name: "Nouveau", subject: `${again ? "Your ticket again: " : "You're in: "}${e.name}`,
    body: `Hi ${first_(name)},\n\nYou're on the list for ${e.name}${when ? " (" + when + ")" : ""}, ${room} room.\nVenue: ${venue}\n\nYour ticket code: ${tk}\nShow it (or just your name) at the door.\n\nCan't make it? Reply to this email and we'll free your seat.${FOOT_TEXT}`,
    htmlBody: shell_(`<p class="nv-h" style="margin:0 0 16px;font:300 26px/1.3 Arial,sans-serif;color:${NAVY}">You're on the list</p>
<p style="margin:0 0 14px">Hi ${esc_(first_(name))},</p>
<p style="margin:0 0 14px"><b>${esc_(e.name)}</b>${when ? `<br>${esc_(when)}` : ""}<br>${esc_(room)} room &middot; ${esc_(venue)}</p>
<p style="margin:0 0 8px">Your ticket code</p>
<p class="nv-panel" style="margin:0 0 20px;padding:16px 18px;border-radius:10px;background:#EEF0F8;color:${NAVY};font-size:28px;letter-spacing:6px"><b>${esc_(tk)}</b></p>
<p style="margin:0 0 14px">Show it, or just give your name, at the door.</p>
<p class="nv-m" style="margin:0;font-size:14px;color:${MUTED}">Can't make it? Reply to this email and we'll free your seat for someone else.</p>`) });
}

/** Codes must be 8+ characters (use a random one) and wrong tries are limited to 200 an hour: guessing is hopeless,
 *  and one person can't lock the door volunteers out by typing junk a few times. */
function codeOk_(given, setting) {
  const want = String(settings_()[setting] || "").trim(), cache = CacheService.getScriptCache(), k = "bad-" + setting + "-" + Utilities.formatDate(new Date(), TZ, "yyyyMMddHH");
  const bad = Number(cache.get(k) || 0);
  if (want.length < 8 || bad >= 200) return false;
  if (String(given || "").trim() === want) return true;
  cache.put(k, String(bad + 1), 3700);
  return false;
}

/** Door check-in (checkin.html). op: list | in | undo | walkin. Names and rooms only. */
function checkin_(d) {
  if (!codeOk_(d.code, "Check-in code")) return { ok: false, reason: "code" };
  const e = eventInfo_();
  if (!e) return { ok: false, reason: "no event" };
  const { t, rows } = rsvpRows_();
  const find = () => rows.findIndex(r => r[1] === e.id && (r[6] === String(d.ticket || "").toUpperCase()));
  if (d.op === "in" || d.op === "undo") {
    const i = find();
    if (i < 0) return { ok: false, reason: "ticket" };
    t.getRange(i + 2, 9).setValue(d.op === "in" ? new Date() : "");
  } else if (d.op === "walkin") {
    const name = cell_(String(d.name || "").trim(), 60);
    if (!name) return { ok: false, reason: "name" };
    const room = e.rooms.indexOf(String(d.room || "")) >= 0 ? String(d.room) : e.rooms[0];
    t.appendRow([new Date(), e.id, name, "", room, "No", ticket_(rows.map(r => r[6])), "Going", new Date(), "Walk-in"]);
  }
  const list = rows_(t, RSVP_HEAD.length).filter(r => r[1] === e.id && !/^cancelled$/i.test(r[7]))
    .map(r => ({ name: String(r[2]), room: String(r[4]), ticket: String(r[6]), member: r[5] === "Yes", walkin: r[9] === "Walk-in", in: !!r[8] }))
    .sort((a, b) => a.name.localeCompare(b.name));
  return { ok: true, event: { name: e.name, date: e.date, rooms: e.rooms }, list };
}

/** Anonymous reading stats from members who opted in: one row per reader id per week (no names, no titles beyond Nouveau's book). */
function saveStats_(d) {
  const reader = String(d.reader || ""), week = String(d.week || "");
  if (!/^[a-f0-9]{32}$/.test(reader) || !/^\d{4}-W\d{2}$/.test(week)) return { ok: false };
  const progress = [0, 25, 50, 75, 100].indexOf(Number(d.progress)) >= 0 ? Number(d.progress) : 0;
  const rec = [week, reader, d.active ? 1 : 0, cell_(String(d.book || "").slice(0, 60), 60), progress, Math.max(0, Math.min(50, Math.floor(Number(d.quizzes) || 0))), d.club ? 1 : 0, new Date()];
  const t = tab_("Stats", STATS_HEAD), rows = rows_(t, 2);
  const i = rows.findIndex(r => r[0] === week && r[1] === reader);
  if (i < 0) t.appendRow(rec); else t.getRange(i + 2, 1, 1, rec.length).setValues([rec]);
  return { ok: true };
}

/** Owner counts for the media kit (Stats code required). Counts and averages only. */
function summary_(d) {
  if (!codeOk_(d.code, "Stats code")) return { ok: false, reason: "code" };
  const s = settings_(), sh = sheet_(), n = sh.getLastRow() - 1, now = Date.now();
  const sign = n > 0 ? sh.getRange(2, 1, n, 6).getValues() : [];
  const byCity = {}; sign.forEach(r => { const c = String(r[3] || "Other").trim() || "Other"; byCity[c] = (byCity[c] || 0) + 1; });
  const out = { ok: true, at: new Date().toISOString(),
    members: { total: sign.length, pioneers: sign.filter(r => r[4] === "Yes").length, last30: sign.filter(r => r[0] instanceof Date && now - r[0].getTime() < 30 * 864e5).length, byCity } };
  const book = s["Book title"], sc = book_().getSheetByName("Scores");
  const firsts = {}; if (sc) rows_(sc, SCORE_HEAD.length).filter(r => r[4] === book).forEach(r => { firsts[r[1]] = true; });
  out.quiz = { book, players: Object.keys(firsts).length };
  const rv = book_().getSheetByName("Reviews"), rvs = rv ? rows_(rv, 11).filter(r => /^shown$/i.test(r[10])) : [];
  out.reviews = { count: rvs.length, avg: rvs.length ? Math.round(rvs.reduce((a, r) => a + Number(r[4] || 0), 0) / rvs.length * 10) / 10 : 0 };
  const st = book_().getSheetByName("Stats"), weeks = {};
  if (st) rows_(st, STATS_HEAD.length).forEach(r => { const w = weeks[r[0]] || (weeks[r[0]] = { readers: 0, active: 0, finished: 0, quizzes: 0 }); w.readers++; w.active += Number(r[2]) || 0; w.finished += Number(r[4]) === 100 ? 1 : 0; w.quizzes += Number(r[5]) || 0; });
  out.reading = Object.keys(weeks).sort().slice(-8).map(k => Object.assign({ week: k }, weeks[k]));
  const e = eventInfo_();
  if (e) {
    const rows = rsvpRows_().rows.filter(r => r[1] === e.id && !/^cancelled$/i.test(r[7])), rooms = {};
    rows.forEach(r => { const x = rooms[r[4]] || (rooms[r[4]] = { rsvps: 0, checkedIn: 0, walkIns: 0, members: 0 }); if (r[9] !== "Walk-in") x.rsvps++; else x.walkIns++; if (r[8]) x.checkedIn++; if (r[5] === "Yes") x.members++; });
    out.event = { name: e.name, date: e.date, rooms };
  }
  const lc = book_().getSheetByName("League clubs");
  out.clubs = lc && lc.getLastRow() > 1 ? lc.getRange(2, 12, lc.getLastRow() - 1, 1).getValues().filter(r => /^approved$/i.test(r[0])).length : 0;
  return out;
}
