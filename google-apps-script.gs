/** Nouveau sign-ups: website form -> Google Sheet "Nouveau Signups", plus automated emails.
 *
 *  FOUNDING MEMBERS (form value pioneer=Yes): one welcome email straight away with their pioneer badge.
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
    if (p.action === "clubcheck") return json_(clubCheck_(p));
    if (p.action === "review") return json_(review_(String(p.t || "")));
    if (p.action === "reviews") return json_(reviews_(String(p.book || ""), p.test === "1", String(p.device || "")));
    if (p.action === "insight") return json_(insight_(String(p.book || "")));
    if (p.action === "swaps") return json_(poolOn_() ? poolView_(String(p.key || "")) : swaps_(String(p.key || "")));
    if (p.action === "swapshelf") return json_(poolPublic_(String(p.city || "")));
    if (p.action === "swapkeep") { const ok = poolKeep_(String(p.i || ""), String(p.t || "")); return ContentService.createTextOutput(ok ? "Thanks. Your book stays on the BookSwap shelf." : "That link has expired. You can list the book again in the app."); }
    if (p.action === "event") return json_(eventPublic_());
    if (p.action === "nlstop") return nlStopPage_(nlStop_(String(p.i || ""), String(p.t || "")));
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
const CLUB_MEMBER_HEAD = ["Joined", "Club code", "Club", "Device", "Name", "Email"];   // Email: optional, for the club's own updates (owner, 29 Dec)
const EMAIL_RE = /^[^\s@<>"',;]+@[^\s@<>"',;]+\.[A-Za-z]{2,}$/;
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
  if (d.type === "swaplist" || d.type === "swapwithdraw" || d.type === "swapwish" || d.type === "swapreport") {
    if (!poolOn_()) return { ok: false, reason: "BookSwap isn't open yet." };
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try { return d.type === "swaplist" ? poolList_(d) : d.type === "swapwithdraw" ? poolWithdraw_(d) : d.type === "swapwish" ? poolWish_(d) : poolReport_(d); }
    finally { lock.releaseLock(); }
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
  if (/^(hostget|clubsave|clubevent|clubquiz|clubmember|clubprogress|clubshelf|hostemails|cohostadd|cohostremove)$/.test(d.type || "")) {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try { return clubPost_(d); } finally { lock.releaseLock(); }
  }
  if (d.type === "clubemail") {
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try { return clubEmail_(d); } finally { lock.releaseLock(); }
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
    .filter(r => r.id && r.city && !/^pool-/i.test(r.id));   // pool swaps are handled by the BookSwap pool section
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
    .map(r => ({ club: r[1], country: r[2], city: r[3], members: r[4], title: r[5], points: Number(r[6]) || 0, social: r[9], format: meetLabel_(r[10]),
      joined: joined[r[LG.code - 1]] || 0, lid: leagueId_(r[LG.code - 1]) }));
}
/** A club's public id for "Your club" tags: a salted hash of the club code, so the code itself (the join link) stays private. */
function leagueId_(code) {
  if (!code) return "";
  const p = PropertiesService.getScriptProperties();
  let salt = p.getProperty("LG_SALT");
  if (!salt) { salt = Utilities.getUuid(); try { p.setProperty("LG_SALT", salt); } catch (e) {} }
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + "|" + code)).slice(0, 12);
}

/** One key per club: name, city and country with case, accents, a leading The/A/An and punctuation ignored.
 *  Two clubs may share a name if they are in different cities (owner, 24 Dec 2026). */
function clubKey_(name, city, country) {
  const norm = s => String(s || "").toLowerCase().normalize("NFKD").replace(/[\u0300-\u036f]/g, "").replace(/^(the|a|an) /, "").replace(/[^a-z0-9]+/g, " ").trim();
  return [norm(name), norm(city), norm(country)].join("|");
}

/** Website form: is this club name already signed up in this city? Answers taken true/false only, never names or contacts.
 *  Cached 10 minutes per name; at most 600 fresh checks an hour (then "unknown", and the submit check still applies). */
function clubCheck_(p) {
  const name = String(p.name || "").slice(0, 80), city = String(p.city || "").slice(0, 60), country = String(p.country || "").slice(0, 60);
  if (!name.trim() || !city.trim() || !country.trim()) return { ok: false };
  const key = clubKey_(name, city, country), cache = CacheService.getScriptCache(), ck = "cc-" + hash_(key);
  const hit = cache.get(ck);
  if (hit) return { ok: true, taken: hit === "1" };
  const hk = "cchour-" + Utilities.formatDate(new Date(), TZ, "yyyyMMddHH"), n = Number(cache.get(hk) || 0);
  if (n >= 600) return { ok: false };
  cache.put(hk, String(n + 1), 3600);
  const { rows } = leagueRows_();
  const taken = rows.some(r => !/^declined$/i.test(r[LG.status - 1]) && clubKey_(r[LG.club - 1], r[LG.city - 1], r[LG.country - 1]) === key);
  cache.put(ck, taken ? "1" : "0", 600);
  return { ok: true, taken };
}

/** "How you meet" labels: Virtual / In person / Virtual & in-person (24 Dec 2026). Older rows said Online and Both. */
function meetLabel_(s) {
  return String(s || "").replace(/\b(Meets: )?Online\b/, (m, a) => (a || "") + "Virtual").replace(/\b(Meets: )?Both\b/, (m, a) => (a || "") + "Virtual & in-person");
}

/** League club sign-up from the website (form post). Saved as Pending; the owner reviews it with one tap. */
function leagueSignup_(p) {
  const email = String(p.contact_email || "").trim().toLowerCase();
  if (!p.club || !p.country || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return;
  const { t, rows } = leagueRows_();
  const key = clubKey_(p.club, p.city, p.country), noCity = !String(p.city || "").trim();   // no city given: match the name in that country
  const dup = rows.find(r => !/^declined$/i.test(r[LG.status - 1]) &&
    (noCity ? clubKey_(r[LG.club - 1], "", r[LG.country - 1]) === clubKey_(p.club, "", p.country) : clubKey_(r[LG.club - 1], r[LG.city - 1], r[LG.country - 1]) === key));
  if (dup) {                                                   // already signed up: tell the sender instead of going quiet
    if (!underHourlyCap_()) return;
    try {
      MailApp.sendEmail({ to: email, name: "Nouveau", subject: `${dup[1]} is already signed up`, // same name in the same city and country
        body: `Hi ${first_(String(p.contact_name || ""))},\n\nWe already have a League sign-up for ${dup[1]}${dup[LG.city - 1] ? " in " + dup[LG.city - 1] : ""}${/^approved$/i.test(dup[LG.status - 1]) ? ", and it is approved. Your club's contact has the members' link" : ". We'll email the contact who signed up once it is reviewed"}. If that isn't you, reply to this email and we'll sort it out.${FOOT_TEXT}`,
        htmlBody: shell_(`<p style="margin:0 0 14px">We already have a League sign-up for <b>${esc_(dup[1])}</b>${dup[LG.city - 1] ? " in " + esc_(dup[LG.city - 1]) : ""}${/^approved$/i.test(dup[LG.status - 1]) ? ", and it is approved. Your club's contact has the members' link." : ". We'll email the contact who signed up once it is reviewed."}</p>
<p style="margin:0">If that isn't you, reply to this email and we'll sort it out.</p>`) });
    } catch (err) { console.error("Duplicate League note failed: " + err); }
    return;
  }
  const token = token_();
  try { CacheService.getScriptCache().remove("cc-" + hash_(key)); } catch (err) {}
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
  return { ok: true, club: r[1], country: r[2], city: r[3], members: r[4], title: r[5], contact: r[7], email: r[8], social: r[9], format: meetLabel_(r[10]),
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
  return { ok: true, club: Object.assign({ code, name: r[1], country: r[2], city: r[3], members: r[4], title: r[5], points: Number(r[6]) || 0, joined: joinedCounts_()[code] || 0, lid: leagueId_(code) }, brand) };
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
  const email = String(d.email || "").trim().toLowerCase().slice(0, 120);
  if (email && !EMAIL_RE.test(email)) return { ok: false, reason: "email" };
  const rec = [same ? rows[i][0] : new Date(), info.club.code, cell_(info.club.name, 80), device, cell_(d.name, 40), email ? cell_(email, 120) : (same ? rows[i][5] || "" : "")];
  if (i < 0) t.appendRow(rec);
  else if (rows[i][1] !== info.club.code || rows[i][4] !== rec[4] || rows[i][5] !== rec[5]) t.getRange(i + 2, 1, 1, rec.length).setValues([rec]);
  return clubInfo_(info.club.code);
}
/** A member adds, changes or removes the email their club's hosts can use (blank removes it). */
function clubEmail_(d) {
  const device = String(d.device || ""), code = String(d.code || "").toUpperCase();
  if (!/^[a-f0-9]{32}$/.test(device)) return { ok: false };
  const email = String(d.email || "").trim().toLowerCase().slice(0, 120);
  if (email && !EMAIL_RE.test(email)) return { ok: false, reason: "email" };
  const t = book_().getSheetByName("Club members");
  if (!t) return { ok: false, reason: "not a member" };
  const rows = rows_(t, CLUB_MEMBER_HEAD.length), i = rows.findIndex(r => r[1] === code && r[3] === device);
  if (i < 0) return { ok: false, reason: "not a member" };
  t.getRange(i + 2, 6).setValue(email ? cell_(email, 120) : "");
  return { ok: true, email };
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
  tab_("Club members", CLUB_MEMBER_HEAD).getRange(1, 1, 1, CLUB_MEMBER_HEAD.length).setValues([CLUB_MEMBER_HEAD]).setFontWeight("bold");   // adds "Email" to an older tab
  tab_("Club co-hosts", COHOST_HEAD); tab_("Club host log", HOSTLOG_HEAD);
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
      readers, quizzes: x.quizzes, events: x.events, points: readers + x.quizzes + 2 * x.events, joined: joined[r[LG.code - 1]] || 0, lid: leagueId_(r[LG.code - 1]) };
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

  const who = hostAuth_(d.host);
  if (!who) return { ok: false, reason: "unknown host code" };
  const c = who.c, code = c.r[LG.code - 1], today = isoDay_(new Date());
  const log = (what) => hostLog_(code, who, what);
  if (d.type === "hostemails") {                                        // members who gave an email, for the host's own club updates
    const m = book_().getSheetByName("Club members");
    const list = m ? rows_(m, CLUB_MEMBER_HEAD.length).filter(x => x[1] === code && x[5]).map(x => ({ name: x[4] || "Member", email: x[5], joined: x[0] instanceof Date ? isoDay_(x[0]) : String(x[0]).slice(0, 10) })) : [];
    log(`Exported member emails (${list.length})`);
    return { ok: true, list };
  }
  if (d.type === "cohostadd" || d.type === "cohostremove") {
    if (!who.main) return { ok: false, reason: "only the main host can manage co-hosts" };
    const t = tab_("Club co-hosts", COHOST_HEAD), rows = rows_(t, COHOST_HEAD.length);
    if (d.type === "cohostadd") {
      const name = cell_(d.name, 40);
      if (!name) return { ok: false, reason: "add the co-host's name" };
      if (rows.filter(r => r[0] === code && !r[4]).length >= COHOST_MAX) return { ok: false, reason: `a club can have up to ${COHOST_MAX} co-hosts` };
      if (rows.filter(r => r[0] === code && within_(r[3], 1)).length >= 6) return { ok: false, reason: "too many co-hosts added today; try again tomorrow" };
      const newCode = newHostCode_(code + name);
      t.appendRow([code, name, newCode, new Date(), ""]);
      log(`Added co-host ${name}`);
      return Object.assign(hostView_(c, who), { newCode, newName: name });
    }
    const i = rows.findIndex(r => r[0] === code && !r[4] && hash_(r[2]) === String(d.id || ""));
    if (i < 0) return { ok: false, reason: "co-host not found" };
    t.getRange(i + 2, 5).setValue(new Date());
    log(`Removed co-host ${rows[i][1]}`);
    return hostView_(c, who);
  }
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
      log(`Started the next book: ${nx.title}`);
      return hostView_(byCode_(code), who);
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
    log(hostSaveText_(f));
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
    log(d.op === "delete" ? `Deleted an event${i >= 0 ? ": " + rows[i][4] : ""}` : `${d.op === "update" ? "Edited" : "Added"} event: ${cell_((d.event || {}).title, 80)}`);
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
    log(d.op === "delete" ? `Deleted quiz: ${cell_(d.set, 60)}` : d.op === "use" ? `Added a shared quiz: ${String(d.id || "").split("|").pop()}` : `${d.op === "update" ? "Edited" : "Added"} quiz: ${cell_(d.set, 60)}`);
  } else if (d.type === "clubmember") {
    if (d.op !== "remove" || !d.id) return { ok: false };
    const m = book_().getSheetByName("Club members");
    if (m) { const rows = rows_(m, CLUB_MEMBER_HEAD.length); for (let i = rows.length - 1; i >= 0; i--) if (rows[i][1] === code && hash_(rows[i][3]) === d.id) { log(`Removed member ${rows[i][4] || "Member"}`); m.deleteRow(i + 2); } }
  } else if (d.type !== "hostget") return { ok: false };
  if (d.type !== "hostget") clearClubCache_(code);
  return hostView_(byCode_(code), who);
}

/** The host's view: everything in the club space plus members' progress, every event and the quiz questions (for preview). */
function hostView_(c, who) {
  if (rolloverClub_(c.r[LG.code - 1], true)) c = byCode_(c.r[LG.code - 1]);   // callers hold the script lock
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
    shelf: clubShelf_(code, true).shelf, totals: clubShelf_(code, true).totals,
    me: { name: who ? who.name : "", main: !who || who.main }, emails: m ? rows_(m, CLUB_MEMBER_HEAD.length).filter(x => x[1] === code && x[5]).length : 0,
    cohosts: !who || who.main ? cohosts_(code).map(x => ({ id: hash_(x[2]), name: x[1], added: x[3] instanceof Date ? isoDay_(x[3]) : "" })) : [],
    recent: !who || who.main ? hostLogFor_(code, 15) : [] };
}

/* ---------- Co-hosts (owner, 29 Dec): the club's host code is the main host; up to 4 co-hosts with their own codes.
 * Co-hosts have every host tool except managing co-hosts (and the main code is reset only from the editor).
 * Every host action is written to "Club host log" with the host's name; the main host sees "Recent changes". */
const COHOST_HEAD = ["Club code", "Name", "Code", "Added", "Removed"];
const HOSTLOG_HEAD = ["Time", "Club code", "Host", "Role", "Action"];
const COHOST_MAX = 4;
function cohosts_(code) { const t = book_().getSheetByName("Club co-hosts"); return t ? rows_(t, COHOST_HEAD.length).filter(r => r[0] === code && !r[4]) : []; }
/** Main host or an active co-host: { c, name, main }. */
function hostAuth_(host) {
  host = String(host || "").toUpperCase();
  if (!HOST_RE.test(host)) return null;
  const c = byHost_(host);
  if (c) return { c, name: first_(c.r[LG.contact - 1]) || "Main host", main: true };
  const t = book_().getSheetByName("Club co-hosts");
  const r = t ? rows_(t, COHOST_HEAD.length).find(x => x[2] === host && !x[4]) : null;
  const club = r ? byCode_(r[0]) : null;
  return club ? { c: club, name: r[1], main: false } : null;
}
function newHostCode_(seed) {
  const A = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now() + seed);
  let code = ""; for (let i = 0; i < 12; i++) code += A[(b[i] + 256) % A.length];
  return code;
}
function hostLog_(code, who, what) {
  try { tab_("Club host log", HOSTLOG_HEAD).appendRow([new Date(), code, cell_(who.name, 40), who.main ? "Main host" : "Co-host", cell_(what, 200)]); } catch (e) { console.error("Host log failed: " + e); }
}
function hostLogFor_(code, n) {
  const t = book_().getSheetByName("Club host log");
  if (!t || t.getLastRow() < 2) return [];
  return rows_(t, HOSTLOG_HEAD.length).filter(r => r[1] === code).slice(-n).reverse()
    .map(r => ({ at: r[0] instanceof Date ? r[0].getTime() : Date.parse(r[0]) || 0, by: r[2], role: r[3], what: r[4] }));
}
function hostSaveText_(f) {
  const out = [];
  if ("bookTitle" in f) out.push(`${f.newBook ? "Set a new book" : "Edited the book"}: ${cell_(f.bookTitle, 80)}`);
  else if ("bookAuthor" in f || "bookCover" in f || "bookStarts" in f || "bookEnds" in f) out.push("Edited the book details");
  if ("next" in f) out.push(f.next ? `Set the next book: ${cell_(f.next.title, 80)}` : "Removed the next book");
  if ("clubFormat" in f) out.push(`Changed how the club reads (${f.clubFormat === "own" ? "everyone reads their own" : "one book together"})`);
  if ("tagline" in f || "accent" in f || "logo" in f) out.push("Changed the club's look");
  if ("visible" in f) out.push(f.visible === false ? "Hid the club from the Open League" : "Showed the club in the Open League");
  return out.join("; ") || "Saved club settings";
}

/* League emails to the club's contact */
/** The host guide PDF, attached to the sign-up email (owner, 26 Dec). Read from the site; if that fails, the email goes without it. */
const HOST_GUIDE_PDF = "/guides/nouveau-host-guide.pdf", HOST_GUIDE_VIDEO = "/guides/nouveau-host-guide.mp4";
function hostGuideBlob_() {
  try {
    const r = UrlFetchApp.fetch(SITE + HOST_GUIDE_PDF, { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return null;
    const b = r.getBlob();
    return b.getBytes().length > 0 && b.getBytes().length < 3e6 ? b.setName("Nouveau host guide.pdf").setContentType("application/pdf") : null;
  } catch (e) { console.error("Host guide fetch failed: " + e); return null; }
}
function sendLeagueReceived_(name, email, club) {
  const guide = hostGuideBlob_(), video = SITE + HOST_GUIDE_VIDEO, pdf = SITE + HOST_GUIDE_PDF;
  const guideText = guide ? `\n\nYour host guide is attached: what happens next, from approval to your first read together. Prefer a video? ${video}` : `\n\nWhat happens next, from approval to your first read together: ${pdf} (or watch the 2-minute video: ${video})`;
  const guideHtml = guide ? `<p style="margin:14px 0 0">Your host guide is attached: what happens next, from approval to your first read together. Prefer a video? <a class="nv-lnk" href="${video}" style="color:${NAVY}">Watch the 2-minute guide</a>.</p>`
    : `<p style="margin:14px 0 0">What happens next, from approval to your first read together: <a class="nv-lnk" href="${pdf}" style="color:${NAVY}">read the host guide</a> or <a class="nv-lnk" href="${video}" style="color:${NAVY}">watch the 2-minute video</a>.</p>`;
  MailApp.sendEmail({ to: email, name: "Nouveau", subject: `We've received the League sign-up for ${club}`, attachments: guide ? [guide] : [],
    body: `Hi ${first_(name)},\n\nThank you for signing up ${club} for the Nouveau League. We review every club and will email you shortly. Once approved, you'll get a link for your members to use the Nouveau app.${guideText}${FOOT_TEXT}`,
    htmlBody: shell_(`<p class="nv-h" style="margin:0 0 16px;font:300 26px/1.3 Arial,sans-serif;color:${NAVY}">Sign-up received</p>
<p style="margin:0 0 14px">Hi ${esc_(first_(name))},</p>
<p style="margin:0 0 14px">Thank you for signing up <b>${esc_(club)}</b> for the Nouveau League. We review every club and will email you shortly.</p>
<p style="margin:0">Once approved, you'll get a link your members can use to join the Nouveau app as ${esc_(club)}.</p>${guideHtml}`) });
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

/** Run from the editor: new code for a club whose link leaked (old link stops working; members who already joined stay).
 *  Pass the club name, and its city if two clubs share the name. */
function resetClubLink(clubName, city) {
  const { t, rows } = leagueRows_();
  const same = s => String(s || "").trim().toLowerCase();
  const hits = rows.map((r, i) => i).filter(i => same(rows[i][1]) === same(clubName) && (!city || same(rows[i][LG.city - 1]) === same(city)));
  if (!hits.length) { console.log("No club named " + clubName + (city ? " in " + city : "")); return; }
  if (hits.length > 1) { console.log(`${hits.length} clubs are called ${clubName}: run again with the city, e.g. resetClubLink("${clubName}", "Lagos").`); return; }
  const i = hits[0];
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
<p class="nv-panel" style="margin:0 0 24px;padding:16px 20px;background:#F4F5FA;border-radius:10px;color:${NAVY}">When the leaderboard closes, the top reader on the leaderboard becomes our King or Queen of the month and chooses January's book.</p>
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
    body: `The Nouveau app is here, ${first}.\n\nEverything for the month now lives in one place: ${s["Book title"]}, your reading plan, every session in your time zone, quizzes as you read, and the monthly leaderboard. When the leaderboard closes, the top reader becomes our King or Queen of the month and chooses January's book.\n\nSet up in two minutes:\n1. On iPhone, open ${s["App link"]} in Safari, tap Share, then Add to Home Screen. Open Nouveau from your Home Screen.\n2. Tap "I've signed up on the website" and enter this email address.\n3. Type the 6-digit code we email you.\n\nOn a computer or Android, this personal link signs you in straight away: ${link}\n\n${status}\n\nFirst session: ${next[1] || ""}, ${next[0] || ""}, ${next[2] || ""}, on Clubhouse.\nStep-by-step guide: ${SITE}/guide.html${FOOT_TEXT}`
  });
}

/* ---------- daily run (7-8 AM Lagos) ---------- */

/** Sends any missed first emails, day-2 emails and due confirmations. */
function sendConfirmations() {
  try { sendLeagueInvites_(); } catch (err) { console.error("League invites failed: " + err); }
  try { drawSwaps_(); } catch (err) { console.error("BookSwap draw failed: " + err); }
  try { poolDaily_(); } catch (err) { console.error("BookSwap pool failed: " + err); }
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
  try { newsletterDaily_(); } catch (err) { console.error("Newsletter failed: " + err); }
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
<h1 class="nv-h" style="margin:16px 0 20px;font:300 32px/1.2 Georgia,serif;color:${NAVY}">Welcome, <i>${n}</i>.</h1>
<p style="margin:0 0 16px">You're a founding member of Nouveau.</p>
<p style="margin:0 0 24px">Thank you for being part of Nouveau from the start.</p>
${badge_("pioneer", n)}
<p style="margin:12px 0 28px;font-size:14px"><a class="nv-lnk" href="${badgeUrl}" style="color:${NAVY}">Download your badge to share</a> and tag @experiencenouveau.</p>
<p style="margin:0 0 8px">As a founding member, your membership is free for life. This month we're reading ${read_(s)}.</p>
${sessions_(s)}
<p style="margin:24px 0 0">${button_(s["Clubhouse link"], "Our sessions on Clubhouse")}</p>
${appBlock_(s, key)}`);
  MailApp.sendEmail({
    to: email, name: "Nouveau", subject: `${isTest ? "[TEST] " : ""}Welcome, ${first}. You're a founding member of Nouveau.`, htmlBody: html,
    body: `Welcome, ${first}. You're a founding member of Nouveau.\n\nThank you for being part of Nouveau from the start.\n\nYour badge: ${badgeUrl}\n\nAs a founding member, your membership is free for life.\nThis month: ${s["Book title"]} by ${s["Book author"]}.\n${sessionsText_(s)}\nClubhouse: ${s["Clubhouse link"]}${appText_(s, key)}${FOOT_TEXT}`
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
/** States without a room: an RSVP can name one; "State room at" (default 15, "Off" to hide) emails the owner once per state at that count. */
const RSVP_STATES = ["Abia","Adamawa","Akwa Ibom","Anambra","Bauchi","Bayelsa","Benue","Borno","Cross River","Delta","Ebonyi","Edo","Ekiti","Enugu","Gombe","Imo","Jigawa","Kaduna","Kano","Katsina","Kebbi","Kogi","Kwara","Nasarawa","Niger","Ogun","Ondo","Osun","Oyo","Plateau","Rivers","Sokoto","Taraba","Yobe","Zamfara"];
function stateAt_() { const v = String(settings_()["State room at"] || "15").trim(); return /^off$/i.test(v) ? 0 : (Number(v) || 15); }
function stateAlert_(e, room) {
  const at = stateAt_(); if (!at || room.indexOf("Other: ") !== 0) return;
  const { rows } = rsvpRows_(), n = rows.filter(r => r[1] === e.id && r[4] === room && !/^cancelled$/i.test(r[7])).length;
  const props = PropertiesService.getScriptProperties(), k = "STATE_ALERT|" + e.id + "|" + room;
  if (n < at || props.getProperty(k)) return;
  props.setProperty(k, String(n));
  MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), name: "Nouveau", subject: `${room.slice(7)} reached ${n} RSVPs for ${e.name}`,
    body: `${n} readers in ${room.slice(7)} have RSVP'd for ${e.name}.\n\nTo give them a room: name a host and a venue, then add "${room.slice(7)}" to "Event rooms" and its venue to "Event venues" in the Settings tab, and tell them.\n\nThe RSVPs tab lists them under the room "${room}".` });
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
  const pub = {}; Object.keys(going).forEach(k => { if (k.indexOf("Other: ") !== 0) pub[k] = going[k]; else pub.Other = (pub.Other || 0) + going[k]; });   // states as one total
  return { ok: true, event: Object.assign(e, { going: pub, stateAt: stateAt_() }) };
}

/** RSVP from the event page (form post). One RSVP per email per event; repeating it resends the ticket. */
function rsvp_(p) {
  const e = eventInfo_();
  const email = String(p.email || "").trim().toLowerCase(), name = cell_(String(p.name || "").trim(), 60);
  if (!e || !e.open || !name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return;
  const st = String(p.state || "").trim();
  const room = e.rooms.indexOf(String(p.room || "")) >= 0 ? String(p.room)
    : (String(p.room) === "Other" && stateAt_() && RSVP_STATES.indexOf(st) >= 0 && e.rooms.indexOf(st) < 0) ? "Other: " + st : e.rooms[0];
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
  try { stateAlert_(e, room); } catch (err) { console.error("State alert failed: " + err); }
  if (!underHourlyCap_()) return;
  try { sendRsvp_(name, email, e, room, tk, existed); } catch (err) { console.error("RSVP email failed: " + err); }
}
function sendRsvp_(name, email, e, room, tk, again) {
  if (room.indexOf("Other: ") === 0) return sendStateRsvp_(name, email, e, room.slice(7), tk, again);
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

function sendStateRsvp_(name, email, e, state, tk, again) {
  const when = [e.date, e.time].filter(String).join(", "), at = stateAt_() || 15, rooms = e.rooms.join(" or ");
  MailApp.sendEmail({ to: email, name: "Nouveau", subject: `${again ? "Your RSVP again: " : "You're counted: "}${e.name}, ${state}`,
    body: `Hi ${first_(name)},\n\nThanks for your RSVP to ${e.name}${when ? " (" + when + ")" : ""} from ${state}.\nThere's no ${state} room yet. When ${at} readers in ${state} RSVP, we look for a host and venue and tell you.\nYou're also welcome in the ${rooms} room: your ticket code works there.\n\nYour ticket code: ${tk}${FOOT_TEXT}`,
    htmlBody: shell_(`<p class="nv-h" style="margin:0 0 16px;font:300 26px/1.3 Arial,sans-serif;color:${NAVY}">You're counted in ${esc_(state)}</p>
<p style="margin:0 0 14px">Hi ${esc_(first_(name))},</p>
<p style="margin:0 0 14px">Thanks for your RSVP to <b>${esc_(e.name)}</b>${when ? ` (${esc_(when)})` : ""}.</p>
<p style="margin:0 0 14px">There's no ${esc_(state)} room yet. When ${at} readers in ${esc_(state)} RSVP, we look for a host and venue and tell you.</p>
<p style="margin:0 0 8px">You're also welcome in the ${esc_(rooms)} room. Your ticket code</p>
<p class="nv-panel" style="margin:0 0 20px;padding:16px 18px;border-radius:10px;background:#EEF0F8;color:${NAVY};font-size:28px;letter-spacing:6px"><b>${esc_(tk)}</b></p>
<p class="nv-m" style="margin:0;font-size:14px;color:${MUTED}">Plans change? Reply to this email.</p>`) });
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

/* ---------- La sélection du mois: monthly members' newsletter (council report 24 Dec 2026; owner approved) ----------
 * Content lives in the Settings tab (no code needed each month):
 *   Newsletter send     Off | Test | Members   (Test emails the owner only; Members sends to everyone, in daily batches)
 *   Newsletter issue    e.g. "No. 1 · January 2027"   (a new value starts a new issue)
 *   Newsletter lead     one line under the book of the month
 *   Newsletter last month   one paragraph
 *   Newsletter pick     a member's pick (only with their written consent)    Newsletter pick by   name as they agreed
 *   Newsletter nudge    one short reading tip
 *   Newsletter new      what's new (up to 8), items split by " | ", each "Title: one line"
 *   Newsletter leaderboard book   last month's book title: shows its final top 3 (first names and cities, as the app shows them)
 *   Newsletter crown    e.g. "Queen of the month"     Newsletter leaderboard note   one line under the top 3
 *   Newsletter <City>   that city's line, e.g. "Newsletter Ilorin"      Newsletter <City> photo   https:// image link
 * Each member gets: first name, their city's block (from the city they signed up with) and, if they read in the
 * linked app and haven't turned it off (Settings > Privacy > Reading in my newsletter), a good-news-only reading note.
 * Unsubscribe: one click, no sign-in; recorded in the "Newsletter" tab.
 */
const NL_HEAD = ["Key", "Unsubscribed", "Last issue sent"];
const NL_RESERVE = 20;   // daily emails kept back for sign-ups, codes and RSVPs

function nlSalt_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty("NL_SALT");
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); try { p.setProperty("NL_SALT", s); } catch (e) {} }
  return s;
}
function nlHash_(txt) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(txt))).replace(/=+$/, ""); }
function nlId_(key) { return nlHash_("id|" + key).slice(0, 16); }
function nlTok_(key) { return nlHash_(nlSalt_() + "|" + key).slice(0, 22); }
function nlRows_() {
  const t = tab_("Newsletter", NL_HEAD);
  return { t, rows: t.getLastRow() < 2 ? [] : t.getRange(2, 1, t.getLastRow() - 1, NL_HEAD.length).getValues() };
}
function nlMark_(key, col, val) {
  const { t, rows } = nlRows_(), i = rows.findIndex(r => String(r[0]) === key);
  if (i < 0) { const rec = [key, "", ""]; rec[col - 1] = val; t.appendRow(rec); } else t.getRange(i + 2, col).setValue(val);
}
/** The live /exec address for links in emails. Set Script property WEBAPP_URL once at deploy (an editor run can report the /dev address). */
function webAppUrl_() {
  const p = PropertiesService.getScriptProperties().getProperty("WEBAPP_URL");
  if (p && /^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(p)) return p;
  try { return String(ScriptApp.getService().getUrl() || "").replace(/\/dev$/, "/exec"); } catch (e) { return ""; }
}
function nlUrl_() { return webAppUrl_(); }

/** One-click unsubscribe (GET ?action=nlstop&i=…&t=…). */
function nlStop_(id, tok) {
  const sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1 || !/^[\w-]{16}$/.test(id) || !/^[\w-]{22}$/.test(tok)) return false;
  const keys = sh.getRange(2, KEY_COL, n, 1).getValues().map(r => String(r[0]));
  const key = keys.find(k => k && nlId_(k) === id);
  if (!key || nlTok_(key) !== tok) return false;
  nlMark_(key, 2, new Date());
  return true;
}
function nlStopPage_(ok) {
  const msg = ok ? "You're unsubscribed from La sélection du mois. Your membership and session emails carry on as before."
                 : "That link didn't work. Reply to any Nouveau email with STOP and we'll take you off the list.";
  const html = `<!doctype html><meta name="viewport" content="width=device-width,initial-scale=1"><title>Nouveau</title><body style="margin:0;font:300 18px/1.6 Arial,sans-serif;color:${NAVY};background:#FBFAF7"><div style="max-width:520px;margin:15vh auto;padding:24px"><p style="font:italic 300 32px Georgia,serif;margin:0 0 12px">La sélection du mois</p><p>${esc_(msg)}</p><p><a href="${SITE}" style="color:${NAVY}">experiencenouveau.com</a></p></div></body>`;
  try { return HtmlService.createHtmlOutput(html).setTitle("Nouveau"); } catch (e) { return ContentService.createTextOutput(msg); }
}

/** Good-news-only reading note from the member's synced app data, or "" (nothing to say, not synced, or switched off). */
function nlReading_(key, since) {
  try {
    const r = syncGet_({ key });
    if (!r.ok || !r.data) return "";
    const doc = JSON.parse(r.data);
    if (doc.settings && doc.settings.data && doc.settings.data.newsletterReading === false) return "";
    const done = Object.values(doc.books || {}).filter(b => b && b.finishedAt && b.finishedAt >= since && b.title);
    const quizzes = Object.values(doc.quiz || {}).filter(q => q && q.first && q.first.at >= since).length;
    if (!done.length && !quizzes) return "";
    const titles = done.slice(0, 3).map(b => `<i>${esc_(b.title)}</i>`);
    const books = done.length === 1 ? `You finished ${titles[0]}.` : done.length ? `You finished ${done.length} books, including ${titles.slice(0, 2).join(" and ")}.` : "";
    const q = quizzes ? ` ${books ? "And you" : "You"} completed ${quizzes} ${quizzes === 1 ? "quiz" : "quizzes"}.` : "";
    return `${books}${q} Nicely done.`;
  } catch (e) { return ""; }
}

/** The newsletter's book is always the Next book rows (owner, 29 Dec): Next book title / author / cover URL. */
function nlBook_(s) {
  return { title: String(s["Next book title"] || "").trim(), author: String(s["Next book author"] || "").trim(),
           cover: String(s["Next book cover URL"] || "").trim() };
}
/** Sessions still to come: rows whose date ("Sun 10 Jan", "10 January 2027") is today or later. Undated rows are kept. */
function nlUpcoming_(sessions, now) {
  const MON = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };
  const t = now ? new Date(now) : new Date(), today = new Date(t.getFullYear(), t.getMonth(), t.getDate());
  return (sessions || []).filter(x => {
    if (x[0] instanceof Date) return x[0] >= today;
    const m = String(x[0] || "").match(/(\d{1,2})\s+([A-Za-z]{3})[a-z]*\.?(?:\s+(\d{4}))?/);
    if (!m || !(m[2].toLowerCase() in MON)) return true;
    const mo = MON[m[2].toLowerCase()];
    let y = m[3] ? +m[3] : today.getFullYear();
    if (!m[3] && mo < today.getMonth() - 5) y++;          // "10 Jan" read in December means next January
    return new Date(y, mo, +m[1]) >= today;
  });
}
function nlHtml_(s, m) {
  const bk = nlBook_(s);
  const sec = (k, h, body, bg) => `<tr><td style="padding:28px 36px;border-top:1px solid #D9DCEA;background:${bg || "#FBFAF7"}"><p style="margin:0;font:500 11px Arial,sans-serif;letter-spacing:2.5px;text-transform:uppercase;color:#1E5F85">${k}</p><p class="nv-h" style="margin:6px 0 0;font:300 26px/1.15 Arial,sans-serif;color:${NAVY}">${h}</p>${body}</td></tr>`;
  const p = t => `<p style="margin:10px 0 0;font:300 16px/1.6 Arial,sans-serif;color:${BODY}">${t}</p>`;
  const rows = nlUpcoming_(s.sessions).map(x => `<tr><td style="padding:10px 0;border-bottom:1px solid #EEF0F6;font:500 15px Arial,sans-serif;color:${NAVY}">${esc_(x[1])}</td><td align="right" style="padding:10px 0;border-bottom:1px solid #EEF0F6;font:300 15px Arial,sans-serif;color:${MUTED}">${esc_(x[0])} · ${esc_(x[2])}</td></tr>`).join("");
  const ev = s["Event name"] ? sec("What's coming", esc_(s["Event name"]), p(esc_([s["Event date"], s["Event time"]].filter(Boolean).join(", "))) + `<p style="margin:16px 0 0">${button_(SITE + "/event", "RSVP")}</p>`, "#FFFFFF") : "";
  const cityLine = m.city && s["Newsletter " + m.city];
  const photo = m.city && /^https:\/\/\S+$/.test(s["Newsletter " + m.city + " photo"] || "") ? s["Newsletter " + m.city + " photo"] : "";
  const near = cityLine
    ? sec("Near you · " + esc_(m.city), `${esc_(m.city)} readers`, (photo ? `<img src="${esc_(photo)}" width="488" alt="A Nouveau meetup in ${esc_(m.city)}" style="display:block;width:100%;max-width:488px;height:auto;border-radius:10px;margin-top:14px">` : "") + p(esc_(cityLine)), "#FFFFFF")
    : sec("Near you", "Read along from anywhere", p("Every session is online, so you never miss out. Would you like a meetup in your city? Reply and tell us."), "#FFFFFF");
  const cover = /^https:\/\/\S+$/.test(bk.cover) ? `<img src="${esc_(bk.cover)}" width="140" alt="Cover of ${esc_(bk.title)}" style="display:block;width:140px;height:auto;border-radius:3px;margin:16px 0 0">` : "";
  const stop = m.stopUrl ? ` <a class="nv-lnk" href="${m.stopUrl}" style="color:${MUTED}">Unsubscribe</a> ·` : "";
  return `<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"></head><body style="margin:0;padding:0;background:#EEF0F6">
<div style="padding:24px 12px"><table role="presentation" cellpadding="0" cellspacing="0" align="center" style="width:100%;max-width:560px;background:#FBFAF7;border-collapse:collapse">
<tr><td style="padding:0;background:${NAVY}"><img src="${SITE}/brand/v5/newsletter-masthead.png" width="560" alt="Nouveau" style="display:block;width:100%;max-width:560px;height:auto;border:0"></td></tr>
<tr><td style="padding:16px 36px 0"><table role="presentation" width="100%" style="border-top:1px solid ${NAVY};border-bottom:1px solid #D9DCEA"><tr><td style="padding:8px 0;font:italic 400 15px Georgia,serif;color:${NAVY}">La sélection du mois</td><td align="right" style="padding:8px 0;font:500 11px Arial,sans-serif;letter-spacing:2px;text-transform:uppercase;color:${ACCENT}">${esc_(s["Newsletter issue"] || "")}</td></tr></table></td></tr>
<tr><td style="padding:26px 36px 30px"><p style="margin:0;font:300 15px Arial,sans-serif;color:${MUTED}">Hi ${esc_(m.first)},</p>
<p style="margin:10px 0 0;font:300 24px/1.1 Arial,sans-serif;color:${NAVY}">This month, if you'd like:</p>
<p style="margin:4px 0 0;font:italic 300 40px/1.05 Georgia,serif;color:${NAVY}">${esc_(bk.title)}</p>
<div style="width:120px;height:3px;margin:10px 0 0;background:${ACCENT};border-radius:3px"></div>
${cover}${p(esc_([bk.author ? "by " + bk.author + "." : "", s["Newsletter lead"] || "Read it, or read your own book. Any book counts."].filter(Boolean).join(" ")))}</td></tr>
${sec("Your month at a glance", "Drop in <i style=\"font-family:Georgia,serif\">when you can.</i>", `<table role="presentation" width="100%" style="margin-top:12px">${rows}</table>`, "#FFFFFF")}
${m.reading ? sec("Your reading", "A good month", p(m.reading) + `<p style="margin:10px 0 0;font:300 12px Arial,sans-serif;color:${MUTED}">Only you see this. Turn it off in the app: Settings &gt; Privacy &gt; Reading in my newsletter.</p>`) : ""}
${near}
${s["Newsletter last month"] ? sec("Last month", "In one paragraph", p(esc_(s["Newsletter last month"]))) : ""}
${nlBoardHtml_(s, sec, p)}
${nlNewHtml_(s, sec)}
${ev}
${s["Newsletter pick"] ? sec("A member's pick", esc_(s["Newsletter pick by"] ? "From " + s["Newsletter pick by"] : "From a member"), p(esc_(s["Newsletter pick"]))) : ""}
${s["Newsletter nudge"] ? sec("One small nudge", "", p(esc_(s["Newsletter nudge"])), "#FFFFFF") : ""}
<tr><td style="padding:22px 36px 30px;border-top:1px solid #D9DCEA;font:300 12px/1.6 Arial,sans-serif;color:${MUTED}">You get La sélection du mois once a month because you're a Nouveau member.${stop} <a href="${SITE}/privacy" style="color:${MUTED}">Privacy</a> · Reply to this email to reach us.<br>Nouveau, a volunteer-run book club. experiencenouveau.com</td></tr>
</table></div></body></html>`;
}

/** Last month's final top 3 for the newsletter, from the same leaderboard the app shows. */
function nlBoard_(s) {
  const book = String(s["Newsletter leaderboard book"] || "").trim();
  if (!book) return null;
  try { const lb = leaderboard_(book); return lb.top && lb.top.length ? { book, top: lb.top } : null; } catch (e) { return null; }
}
function nlBoardHtml_(s, sec, p) {
  const b = nlBoard_(s);
  if (!b) return "";
  const w = b.top[0], crown = esc_(s["Newsletter crown"] || "Top reader");
  const rows = b.top.map(x => `<tr><td style="padding:10px 0;border-bottom:1px solid #EEF0F6;font:500 15px Arial,sans-serif;color:${NAVY}">${x.rank}. ${esc_(x.name)}<span style="font-weight:300;color:${MUTED}"> · ${esc_(x.city || "")}</span></td><td align="right" style="padding:10px 0;border-bottom:1px solid #EEF0F6;font:500 15px Arial,sans-serif;color:${x.rank === 1 ? ACCENT : NAVY}">${x.score}/${x.total}</td></tr>`).join("");
  return sec("Leaderboard · " + esc_(b.book), `${crown}: <i style="font-family:Georgia,serif">${esc_(w.name)}</i>`,
    `<table role="presentation" width="100%" style="margin-top:12px">${rows}</table>` + (s["Newsletter leaderboard note"] ? p(esc_(s["Newsletter leaderboard note"])) : ""), "#FFFFFF");
}
function nlNew_(s) {
  return String(s["Newsletter new"] || "").split(/\s*\|\s*|\n+/).map(x => x.trim()).filter(String).slice(0, 8).map(x => {
    const i = x.indexOf(":"); return i > 0 ? { t: x.slice(0, i).trim(), d: x.slice(i + 1).trim() } : { t: x, d: "" };
  });
}
function nlNewHtml_(s, sec) {
  const items = nlNew_(s);
  if (!items.length) return "";
  const li = items.map(x => `<tr><td style="padding:12px 0;border-bottom:1px solid #EEF0F6"><p style="margin:0;font:500 16px Arial,sans-serif;color:${NAVY}">${esc_(x.t)}</p>${x.d ? `<p style="margin:4px 0 0;font:300 15px/1.55 Arial,sans-serif;color:${BODY}">${esc_(x.d)}</p>` : ""}</td></tr>`).join("");
  return sec("New in Nouveau", "Fresh <i style=\"font-family:Georgia,serif\">this month.</i>", `<table role="presentation" width="100%" style="margin-top:8px">${li}</table>`);
}

function nlText_(s, m) {
  const bk = nlBook_(s), ses = nlUpcoming_(s.sessions).map(x => `- ${x[1]}: ${x[0]}, ${x[2]}`).join("\n");
  return [`La sélection du mois · ${s["Newsletter issue"] || ""}`, ``, `Hi ${m.first},`, ``, `This month, if you'd like: ${bk.title}${bk.author ? " by " + bk.author : ""}.`, s["Newsletter lead"] || "",
    ``, `Your month at a glance:`, ses, m.reading ? `\nYour reading: ${m.reading.replace(/<[^>]+>/g, "")}` : "",
    m.city && s["Newsletter " + m.city] ? `\nNear you, ${m.city}: ${s["Newsletter " + m.city]}` : "",
    s["Newsletter last month"] ? `\nLast month: ${s["Newsletter last month"]}` : "", (b => b ? `\n${s["Newsletter crown"] || "Top reader"}: ${b.top[0].name}. Leaderboard, ${b.book}:\n` + b.top.map(x => `${x.rank}. ${x.name} (${x.city}) ${x.score}/${x.total}`).join("\n") + (s["Newsletter leaderboard note"] ? `\n${s["Newsletter leaderboard note"]}` : "") : "")(nlBoard_(s)),
    nlNew_(s).length ? `\nNew in Nouveau:\n` + nlNew_(s).map(x => `- ${x.t}${x.d ? ": " + x.d : ""}`).join("\n") : "", s["Event name"] ? `\n${s["Event name"]}: ${[s["Event date"], s["Event time"]].filter(Boolean).join(", ")}. RSVP: ${SITE}/event` : "",
    s["Newsletter pick"] ? `\nA member's pick: ${s["Newsletter pick"]}` : "", s["Newsletter nudge"] ? `\n${s["Newsletter nudge"]}` : "",
    `\n\nYou get this monthly as a Nouveau member.${m.stopUrl ? " Unsubscribe: " + m.stopUrl : ""}\nPrivacy: ${SITE}/privacy`].filter(x => x !== "").join("\n");
}

function nlMember_(row, key, since, s) {
  const url = nlUrl_();
  return { first: first_(row[1]), city: chapterOf_(row[3]), reading: nlReading_(key, since),
           stopUrl: url ? `${url}?action=nlstop&i=${nlId_(key)}&t=${nlTok_(key)}` : "" };
}
function nlSend_(to, s, m, isTest, flag) {
  MailApp.sendEmail({ to, name: "Nouveau", subject: `${isTest ? "[TEST] " : ""}${flag || ""}La sélection du mois · ${nlBook_(s).title || "this month"}`,
    htmlBody: nlHtml_(s, m), body: nlText_(s, m) });
}

/** Daily: sends the current issue when Settings says so. Called at the end of the daily run. */
function newsletterDaily_() {
  const s = settings_(), mode = String(s["Newsletter send"] || "Off").trim().toLowerCase(), issue = String(s["Newsletter issue"] || "").trim();
  if (!issue || (mode !== "test" && mode !== "members")) return 0;
  const since = Date.now() - 45 * 864e5;
  const sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  const rows = sh.getRange(2, 1, n, KEY_COL).getValues();
  const props = PropertiesService.getScriptProperties();
  if (mode === "test") {
    if (props.getProperty("NL_TEST_SENT") === issue) return 0;
    const t = nlTestTarget_(rows);
    nlSend_(t.to, s, nlMember_(t.row, String(t.row[KEY_COL - 1]), since, s), true, t.flag);
    props.setProperty("NL_TEST_SENT", issue);
    return 1;
  }
  const { rows: nl } = nlRows_(), stopped = {}, sent = {};
  nl.forEach(r => { if (r[1]) stopped[String(r[0])] = 1; if (String(r[2]) === issue) sent[String(r[0])] = 1; });
  let budget = Math.max(0, MailApp.getRemainingDailyQuota() - NL_RESERVE), count = 0;
  const seen = {};
  rows.forEach(r => { const k = String(r[KEY_COL - 1] || ""); if (stopped[k] || sent[k]) seen[String(r[2] || "").trim().toLowerCase()] = 1; });   // one email per address, across days
  for (const r of rows) {
    if (budget <= 0) break;
    const email = String(r[2] || "").trim().toLowerCase(), key = String(r[KEY_COL - 1] || "");
    if (!email || !key || seen[email] || stopped[key] || sent[key]) continue;
    seen[email] = 1;
    try { nlSend_(email, s, nlMember_(r, key, since, s), false); nlMark_(key, 3, issue); budget--; count++; }
    catch (err) { console.error("Newsletter failed for row: " + err); }
  }
  return count;
}

/** Editor helper (owner's yes only): run today's newsletter step now instead of waiting for the 7 AM run.
 *  Same rules as the daily run: needs "Newsletter send" = Members (or Test), one email per address, keeps NL_RESERVE back. */
function sendNewsletterNow() {
  const n = newsletterDaily_();
  console.log("Newsletter emails sent now: " + n);
  return n;
}

/** Editor helper: email this month's issue to the owner now, whatever the Settings say. */
function testNewsletter() {
  const s = settings_(), sh = sheet_();
  const rows = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), KEY_COL).getValues();
  const t = nlTestTarget_(rows);
  nlSend_(t.to, s, nlMember_(t.row, String(t.row[KEY_COL - 1]), Date.now() - 45 * 864e5, s), true, t.flag);
}

/** Review 25 (30 Dec 2026): where test copies go. Script property NEWSLETTER_TEST_TO holds the owner's own address
 *  (set in the editor's Script properties, never in code or the project). The test uses that member's own row, so the
 *  greeting, city block and unsubscribe link are the owner's, and no other member's details reach a test inbox.
 *  If the property is empty or matches no member row: the old behaviour (script account, its row or row 1), flagged. */
function nlTestTarget_(rows) {
  const to = String(PropertiesService.getScriptProperties().getProperty("NEWSLETTER_TEST_TO") || "").trim();
  const row = to ? rows.find(r => String(r[2] || "").trim().toLowerCase() === to.toLowerCase()) : null;
  if (row) return { to, row, flag: "" };
  const owner = Session.getEffectiveUser().getEmail();
  return { to: owner, row: rows.find(r => String(r[2]).toLowerCase() === String(owner).toLowerCase()) || rows[0], flag: "[no test row] " };
}

/* ---------- BookSwap pool (Reviews 5 and 5A, owner approved 15 Dec; built 24 Dec) ----------
 * Settings: "BookSwap mode" = Pool switches this on ("Rounds", the default, keeps the quarterly rounds above).
 *           "Swap alert at" (10) and "Swap full at" (25): the owner gets one email per city at each.
 * Members list printed books any time from the app (title, author, condition, note, Open Library cover, a required
 * photo of their copy). Their WhatsApp or phone number is asked once and is seen only by Nouveau and the city's QAA.
 * Owner announces a swap: openPoolSwap("Abuja", "2027-02-07", "2027-02-14", "QAA name", "qaa@email") locks that city's
 * listings and opens 7 days for wishes (up to 3 books each). After the closing date the daily run draws a ring
 * (wishes first, then random; no book the receiver owns, no repeat pairings, at least 3 people) and emails matches.
 * shareWithQaa("<round id>") makes a private sheet for the QAA with photos and numbers for that round only.
 * Photos and numbers are deleted 30 days after the swap (numbers kept only if the member chose to).
 * Listings older than 6 months ask their giver to confirm; no answer in 14 days and they leave the pool (Expired).
 */
const POOL_HEAD = ["Listed", "Id", "Key", "Name", "City", "Title", "Author", "Condition", "Note", "Cover", "Photo", "Photo 2", "Status", "Round", "Reason", "Confirm asked", "Updated"];
const PL = { listed: 1, id: 2, key: 3, name: 4, city: 5, title: 6, author: 7, condition: 8, note: 9, cover: 10, photo: 11, photo2: 12, status: 13, round: 14, reason: 15, asked: 16, updated: 17 };
const CONTACT_HEAD = ["Key", "Number", "Keep on file", "Added", "Last swap closed"];
const WISH_HEAD = ["Time", "Round", "Key", "Listings"];
const POOL_ROUND_HEAD = ["Round", "City", "Opens", "Closes", "Meet date", "Status", "Drawn", "Notes", "Host", "QAA", "QAA email", "QAA sheet", "Cleaned"];
const PHOTO_FOLDER = "Nouveau BookSwap photos (private)";

function poolOn_() { return /^pool$/i.test(String(settings_()["BookSwap mode"] || "").trim()); }
function poolTab_() { return tab_("Swap shelf", POOL_HEAD); }
function poolRows_() { const t = poolTab_(); return { t, rows: t.getLastRow() < 2 ? [] : t.getRange(2, 1, t.getLastRow() - 1, POOL_HEAD.length).getValues() }; }
function poolRounds_() {
  const t = tab_("Swap rounds", SWAP_ROUND_HEAD);
  if (t.getMaxColumns && t.getMaxColumns() < POOL_ROUND_HEAD.length) t.insertColumnsAfter(t.getMaxColumns(), POOL_ROUND_HEAD.length - t.getMaxColumns());
  if (String(t.getRange(1, 9).getValue()) !== "Host") t.getRange(1, 1, 1, POOL_ROUND_HEAD.length).setValues([POOL_ROUND_HEAD]);
  return { t, rows: t.getLastRow() < 2 ? [] : t.getRange(2, 1, t.getLastRow() - 1, POOL_ROUND_HEAD.length).getValues()
    .map((r, i) => ({ row: i + 2, id: String(r[0]), city: String(r[1]), opens: dateOnly_(r[2]), closes: dateOnly_(r[3]), meet: dateOnly_(r[4]), status: String(r[5] || ""),
      drawn: r[6], host: String(r[8] || "Nouveau"), qaa: String(r[9] || ""), qaaEmail: String(r[10] || ""), sheet: String(r[11] || ""), cleaned: r[12] }))
    .filter(r => r.id && r.city && /^pool/i.test(r.id)) };
}
function poolText_(s, max) { return cell_(noLinks_(String(s || "").replace(/\s+/g, " ").trim()), max); }
function poolId_() { return "L" + Utilities.getUuid().replace(/-/g, "").slice(0, 12); }
function photoFolder_() {
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
}
/** Stores a photo the app already shrank and stripped (re-encoded, so no location data). Returns the Drive file id. */
function savePhoto_(dataUrl, name) {
  const m = /^data:image\/(jpeg|png);base64,([A-Za-z0-9+/=]+)$/.exec(String(dataUrl || ""));
  if (!m || m[2].length > 900000) return "";
  const bytes = Utilities.base64Decode(m[2]);
  const blob = Utilities.newBlob(bytes, "image/" + m[1], name + (m[1] === "png" ? ".png" : ".jpg"));
  return photoFolder_().createFile(blob).getId();
}
function photoData_(id) {
  if (!id) return "";
  try { const b = DriveApp.getFileById(id).getBlob(); return "data:" + b.getContentType() + ";base64," + Utilities.base64Encode(b.getBytes()); } catch (e) { return ""; }
}
function dropPhoto_(id) { if (id) try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} }
function contactRow_(key) {
  const t = tab_("Swap contacts", CONTACT_HEAD), rows = t.getLastRow() < 2 ? [] : t.getRange(2, 1, t.getLastRow() - 1, CONTACT_HEAD.length).getValues();
  return { t, rows, i: rows.findIndex(r => String(r[0]) === key) };
}
function poolRoundFor_(city) {
  const now = Date.now();
  return poolRounds_().rows.filter(r => r.city.toLowerCase() === city.toLowerCase() && /^(open|drawn|too few)$/i.test(r.status)
    && (!/^(drawn|too few)$/i.test(r.status) || !r.meet || endOfDay_(r.meet) + 14 * 864e5 > now)).sort((a, b) => (b.closes > a.closes ? 1 : -1))[0] || null;
}
const listedDays_ = v => Math.max(0, Math.floor((Date.now() - new Date(v).getTime()) / 864e5));

/** Member view (app). */
function poolView_(key) {
  const m = memberByKey_(key);
  if (!m) return { ok: false };
  const city = chapterOf_(m.city);
  const s = settings_(), alertAt = Number(s["Swap alert at"]) || 10;
  const { rows } = poolRows_();
  const c = contactRow_(key);
  const round = city ? poolRoundFor_(city) : null;
  const mine = rows.filter(r => r[PL.key - 1] === key && !/^(withdrawn|expired)$/i.test(r[PL.status - 1]))
    .map(r => ({ id: r[PL.id - 1], title: r[PL.title - 1], author: r[PL.author - 1], condition: r[PL.condition - 1], note: r[PL.note - 1], cover: r[PL.cover - 1],
      status: r[PL.status - 1], hasPhoto: !!r[PL.photo - 1], reason: /^hidden$/i.test(r[PL.status - 1]) ? r[PL.reason - 1] : "", editable: /^listed$/i.test(r[PL.status - 1]) }));
  const shelf = rows.filter(r => r[PL.city - 1] === city && /^(listed|locked)$/i.test(r[PL.status - 1]))
    .map(r => ({ id: r[PL.id - 1], title: r[PL.title - 1], author: r[PL.author - 1], condition: r[PL.condition - 1], cover: r[PL.cover - 1],
      giver: first_(r[PL.name - 1]), note: r[PL.note - 1], days: listedDays_(r[PL.listed - 1]), mine: r[PL.key - 1] === key }));
  const out = { ok: true, mode: "pool", city, count: shelf.length, soon: shelf.length >= alertAt, host: "Nouveau", hasNumber: c.i >= 0 && !!c.rows[c.i][1],
    mine, shelf, round: null, wishes: [], match: null };
  if (round) {
    const open = /^open$/i.test(round.status) && endOfDay_(round.closes) >= Date.now();
    out.round = { id: round.id, closes: round.closes, meet: round.meet, status: round.status, open, host: round.host || "Nouveau" };
    const w = tab_("Swap wishes", WISH_HEAD), wr = w.getLastRow() < 2 ? [] : w.getRange(2, 1, w.getLastRow() - 1, WISH_HEAD.length).getValues();
    const mineW = wr.find(r => r[1] === round.id && r[2] === key);
    out.wishes = mineW ? String(mineW[3]).split(",").filter(Boolean) : [];
    if (/^drawn$/i.test(round.status)) {
      const give = rows.find(r => r[PL.round - 1] === round.id && r[PL.key - 1] === key && /^matched$/i.test(r[PL.status - 1]));
      const get = rows.find(r => r[PL.round - 1] === round.id && /^matched$/i.test(r[PL.status - 1]) && String(r[PL.reason - 1]) === "to:" + key);
      if (give || get) out.match = {
        giving: give ? { title: give[PL.title - 1], author: give[PL.author - 1] } : null,
        receiving: get ? { title: get[PL.title - 1], author: get[PL.author - 1], condition: get[PL.condition - 1], note: get[PL.note - 1], cover: get[PL.cover - 1],
          from: first_(get[PL.name - 1]), photo: photoData_(get[PL.photo - 1]) } : null,
        meet: round.meet };
    }
  }
  return out;
}

function poolList_(d) {
  const key = String(d.key || ""), m = memberByKey_(key);
  if (!m) return { ok: false };
  const city = chapterOf_(m.city);
  if (!city) return { ok: false, reason: "BookSwap runs in cities with a Nouveau chapter for now." };
  const title = poolText_(d.title, 120), author = poolText_(d.author, 80);
  if (!title) return { ok: false, reason: "Add the book's title." };
  const condition = ["Like new", "Good", "Well loved"].indexOf(String(d.condition)) >= 0 ? String(d.condition) : "Good";
  const cover = /^\d{1,12}$/.test(String(d.cover || "")) ? String(d.cover) : "";
  const { t, rows } = poolRows_();
  const c = contactRow_(key);
  const number = String(d.number || "").replace(/[^\d+]/g, "").slice(0, 16);
  if (c.i < 0 || !c.rows[c.i][1]) {
    if (!/^\+?\d{7,15}$/.test(number)) return { ok: false, reason: "Add your WhatsApp or phone number. Used only by Nouveau to arrange your swap." };
  }
  if (/^\+?\d{7,15}$/.test(number)) {
    const rec = [key, "'" + number, d.keep ? "Yes" : "", new Date(), c.i >= 0 ? c.rows[c.i][4] : ""];
    if (c.i >= 0) c.t.getRange(c.i + 2, 1, 1, rec.length).setValues([rec]); else c.t.appendRow(rec);
  }
  const now = new Date();
  if (d.id) {
    const i = rows.findIndex(r => r[PL.id - 1] === d.id && r[PL.key - 1] === key);
    if (i < 0) return { ok: false };
    if (!/^listed$/i.test(rows[i][PL.status - 1])) return { ok: false, reason: "This book is part of a swap now, so it can't be changed." };
    let photo = rows[i][PL.photo - 1], photo2 = rows[i][PL.photo2 - 1];
    if (d.photo) { const id = savePhoto_(d.photo, rows[i][PL.id - 1]); if (!id) return { ok: false, reason: "That photo didn't upload. Try a JPEG or PNG." }; dropPhoto_(photo); photo = id; }
    if (d.photo2) { const id = savePhoto_(d.photo2, rows[i][PL.id - 1] + "-2"); if (id) { dropPhoto_(photo2); photo2 = id; } }
    const r = rows[i].slice();
    Object.assign(r, { [PL.title - 1]: title, [PL.author - 1]: author, [PL.condition - 1]: condition, [PL.note - 1]: poolText_(d.note, 200), [PL.cover - 1]: cover,
      [PL.photo - 1]: photo, [PL.photo2 - 1]: photo2, [PL.updated - 1]: now });
    t.getRange(i + 2, 1, 1, POOL_HEAD.length).setValues([r]);
  } else {
    if (rows.filter(r => r[PL.key - 1] === key && /^listed$/i.test(r[PL.status - 1])).length >= 10) return { ok: false, reason: "You can have up to 10 books on the shelf." };
    const id = poolId_(), photo = savePhoto_(d.photo, id);
    if (!photo) return { ok: false, reason: "Add a photo of the front cover of your copy." };
    const photo2 = d.photo2 ? savePhoto_(d.photo2, id + "-2") : "";
    t.appendRow([now, id, key, m.name, city, title, author, condition, poolText_(d.note, 200), cover, photo, photo2, "Listed", "", "", "", now]);
  }
  return poolView_(key);
}
function poolWithdraw_(d) {
  const key = String(d.key || ""), { t, rows } = poolRows_();
  const i = rows.findIndex(r => r[PL.id - 1] === d.id && r[PL.key - 1] === key);
  if (i < 0) return { ok: false };
  if (!/^listed$/i.test(rows[i][PL.status - 1])) return { ok: false, reason: "This book is part of a swap now." };
  t.getRange(i + 2, PL.status).setValue("Withdrawn");
  dropPhoto_(rows[i][PL.photo - 1]); dropPhoto_(rows[i][PL.photo2 - 1]);
  t.getRange(i + 2, PL.photo, 1, 2).setValues([["", ""]]);
  return poolView_(key);
}
function poolWish_(d) {
  const key = String(d.key || ""), v = poolView_(key);
  if (!v.ok || !v.round || !v.round.open) return { ok: false, reason: "Wishes open when a swap is announced in your city." };
  const allowed = {}; v.shelf.forEach(b => { if (!b.mine) allowed[b.id] = 1; });
  const ids = (Array.isArray(d.ids) ? d.ids : []).map(String).filter(x => allowed[x]).slice(0, 3);
  const w = tab_("Swap wishes", WISH_HEAD), wr = w.getLastRow() < 2 ? [] : w.getRange(2, 1, w.getLastRow() - 1, WISH_HEAD.length).getValues();
  const i = wr.findIndex(r => r[1] === v.round.id && r[2] === key), rec = [new Date(), v.round.id, key, ids.join(",")];
  if (i >= 0) w.getRange(i + 2, 1, 1, rec.length).setValues([rec]); else w.appendRow(rec);
  return poolView_(key);
}
function poolReport_(d) {
  const key = String(d.key || ""), m = memberByKey_(key);
  if (!m) return { ok: false };
  const text = poolText_(d.text, 600);
  if (!text) return { ok: false, reason: "Tell us what happened." };
  MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), name: "Nouveau", subject: `BookSwap problem report (${chapterOf_(m.city) || m.city})`,
    body: `From ${m.name} (${m.city}):\n\n${text}\n\nFind them in the Sign-ups tab by name and city. Reply from experiencenouveau@gmail.com.` });
  return { ok: true };
}

/** Public shelf (website): title, author, condition, city, cover only. */
function poolPublic_(city) {
  if (!poolOn_()) return { ok: true, books: [] };
  const c = chapterOf_(city) || "";
  const { rows } = poolRows_();
  const books = rows.filter(r => /^(listed|locked)$/i.test(r[PL.status - 1]) && (!c || r[PL.city - 1] === c))
    .map(r => ({ title: String(r[PL.title - 1]), author: String(r[PL.author - 1]), condition: String(r[PL.condition - 1]), city: String(r[PL.city - 1]), cover: String(r[PL.cover - 1] || "") }));
  const counts = {}; rows.forEach(r => { if (/^(listed|locked)$/i.test(r[PL.status - 1])) counts[r[PL.city - 1]] = (counts[r[PL.city - 1]] || 0) + 1; });
  return { ok: true, books, counts };
}

/** Owner, from the editor: announce a swap for a city. Locks its listings and opens 7 days of wishes by default. */
function openPoolSwap(city, closes, meetDate, qaaName, qaaEmail) {
  const c = chapterOf_(city) || city, { t } = poolRounds_();
  const close = closes || Utilities.formatDate(new Date(Date.now() + 7 * 864e5), TZ, "yyyy-MM-dd");
  const id = `Pool-${c}-${close}`;
  t.appendRow([id, c, Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd"), close, meetDate || "", "Open", "", "", "Nouveau", qaaName || "", qaaEmail || "", "", ""]);
  const { t: pt, rows } = poolRows_();
  rows.forEach((r, i) => { if (r[PL.city - 1] === c && /^listed$/i.test(r[PL.status - 1])) pt.getRange(i + 2, PL.status, 1, 2).setValues([["Locked", id]]); });
  poolAnnounce_(id, c, close, meetDate);
  console.log("Announced " + id);
  return id;
}
function poolAnnounce_(id, city, closes, meet) {
  const sh = sheet_(), n = sh.getLastRow() - 1, s = settings_();
  if (n < 1) return;
  const link = s["App link"] ? `${s["App link"]}#/club` : SITE;
  const seen = {};
  sh.getRange(2, 1, n, KEY_COL).getValues().forEach(r => {
    const email = String(r[2] || "").trim().toLowerCase();
    if (!email || seen[email] || chapterOf_(r[3]) !== city || MailApp.getRemainingDailyQuota() < 20) return;
    seen[email] = 1;
    try { MailApp.sendEmail({ to: email, name: "Nouveau", subject: `BookSwap is on in ${city}`,
      body: `Hi ${first_(r[1])},\n\nThere's a BookSwap in ${city}, hosted by Nouveau. Open the app before ${closes} to pick up to 3 books you'd like from the shelf. We'll match everyone after that${meet ? " and hand books over on " + meet : ""}.\n\n${link}${FOOT_TEXT}`,
      htmlBody: shell_(`<p class="nv-h" style="margin:0 0 16px;font:300 26px/1.3 Arial,sans-serif;color:${NAVY}">BookSwap is on in ${esc_(city)}</p><p style="margin:0 0 14px">Hi ${esc_(first_(r[1]))}, there's a BookSwap in ${esc_(city)}, hosted by Nouveau.</p><p style="margin:0 0 20px">Pick up to 3 books you'd like from the shelf before <b>${esc_(closes)}</b>. We'll match everyone after that${meet ? " and hand books over on <b>" + esc_(meet) + "</b>" : ""}.</p><p style="margin:0">${button_(link, "See the shelf")}</p>`) }); }
    catch (e) { console.error("Swap announce failed: " + e); }
  });
}

/** Owner, from the editor: a private sheet for the round's QAA (photos and numbers for that round only). */
function shareWithQaa(roundId) {
  const { t, rows } = poolRounds_(), round = rows.find(r => r.id === roundId);
  if (!round || !round.qaaEmail) throw new Error("Add the QAA's email to the round first.");
  const ss = SpreadsheetApp.create(`BookSwap QAA ${round.city} ${round.closes} (private, delete after the swap)`);
  const sh = ss.getSheets()[0]; sh.setName("Listings");
  const contacts = contactRow_("").rows, { rows: pr } = poolRows_();
  const out = [["Id", "Giver", "Title", "Author", "Condition", "Photo", "Photo 2", "Number", "Flag (write a reason to hide it)", "Handed over", "Received"]];
  pr.filter(r => r[PL.round - 1] === roundId).forEach(r => {
    const c = contacts.find(x => x[0] === r[PL.key - 1]);
    [r[PL.photo - 1], r[PL.photo2 - 1]].forEach(id => { if (id) try { DriveApp.getFileById(id).addViewer(round.qaaEmail); } catch (e) {} });
    out.push([r[PL.id - 1], first_(r[PL.name - 1]), r[PL.title - 1], r[PL.author - 1], r[PL.condition - 1],
      r[PL.photo - 1] ? "https://drive.google.com/file/d/" + r[PL.photo - 1] : "", r[PL.photo2 - 1] ? "https://drive.google.com/file/d/" + r[PL.photo2 - 1] : "", c ? String(c[1]).replace(/^'/, "") : "", "", "", ""]);
  });
  sh.getRange(1, 1, out.length, out[0].length).setValues(out);
  ss.addEditor(round.qaaEmail);
  t.getRange(round.row, 12).setValue(ss.getUrl());
  console.log("QAA sheet: " + ss.getUrl());
  return ss.getUrl();
}
/** Flags from the QAA sheet hide listings (daily). */
function poolQaaFlags_() {
  const { rows: rr } = poolRounds_(), { t, rows } = poolRows_();
  rr.filter(r => r.sheet && /^open$/i.test(r.status)).forEach(r => {
    try {
      const v = SpreadsheetApp.openByUrl(r.sheet).getSheets()[0].getDataRange().getValues().slice(1);
      v.forEach(x => { const flag = String(x[8] || "").trim(); if (!flag) return;
        const i = rows.findIndex(p => p[PL.id - 1] === x[0]);
        if (i >= 0 && !/^hidden$/i.test(rows[i][PL.status - 1])) t.getRange(i + 2, PL.status, 1, 3).setValues([["Hidden", "", flag.slice(0, 200)]]); });
    } catch (e) { console.error("QAA sheet read failed: " + e); }
  });
}

/** Daily: alerts, draw, freshness and deletion. */
function poolDaily_() {
  if (!poolOn_()) return;
  const s = settings_(), props = PropertiesService.getScriptProperties(), owner = Session.getEffectiveUser().getEmail();
  const alertAt = Number(s["Swap alert at"]) || 10, fullAt = Number(s["Swap full at"]) || 25;
  const { t, rows } = poolRows_(), counts = {};
  rows.forEach(r => { if (/^listed$/i.test(r[PL.status - 1])) counts[r[PL.city - 1]] = (counts[r[PL.city - 1]] || 0) + 1; });
  Object.keys(counts).forEach(city => [[alertAt, "alert"], [fullAt, "full"]].forEach(([n, tag]) => {
    const k = `swap-${tag}-${city}`;
    if (counts[city] >= n && !props.getProperty(k)) {
      MailApp.sendEmail(owner, `BookSwap: ${counts[city]} books on the ${city} shelf`, tag === "alert"
        ? `${city} has ${counts[city]} books listed. Time to assign a QAA and, when ready, announce a swap:\nopenPoolSwap("${city}", "<closes yyyy-mm-dd>", "<meet yyyy-mm-dd>", "<QAA name>", "<QAA email>")`
        : `${city} has ${counts[city]} books listed, the full mark. Announce the swap soon.`);
      props.setProperty(k, String(Date.now()));
    }
    if (counts[city] < alertAt && tag === "alert") props.deleteProperty && props.deleteProperty(k);
  }));
  try { poolQaaFlags_(); } catch (e) { console.error(e); }
  poolDraw_();
  // Freshness: 6 months, then 14 days to confirm.
  const now = Date.now();
  rows.forEach((r, i) => {
    if (!/^listed$/i.test(r[PL.status - 1])) return;
    const age = now - new Date(r[PL.listed - 1]).getTime(), asked = r[PL.asked - 1] ? new Date(r[PL.asked - 1]).getTime() : 0;
    if (!asked && age > 182 * 864e5) {
      const email = emailForKey_(r[PL.key - 1]);
      if (email && MailApp.getRemainingDailyQuota() > 20) {
        const url = poolUrl_() + `?action=swapkeep&i=${r[PL.id - 1]}&t=${poolHash_(poolSalt_() + "|keep|" + r[PL.id - 1]).slice(0, 22)}`;
        MailApp.sendEmail({ to: email, name: "Nouveau", subject: `Still swapping "${r[PL.title - 1]}"?`,
          body: `Hi ${first_(r[PL.name - 1])},\n\n"${r[PL.title - 1]}" has been on the BookSwap shelf for 6 months. Still happy to swap it? Tap to keep it listed:\n${url}\n\nIf we don't hear back in 14 days, it leaves the shelf. You can list it again any time.${FOOT_TEXT}` });
        t.getRange(i + 2, PL.asked).setValue(new Date());
      }
    } else if (asked && now - asked > 14 * 864e5) {
      t.getRange(i + 2, PL.status).setValue("Expired");
      dropPhoto_(r[PL.photo - 1]); dropPhoto_(r[PL.photo2 - 1]); t.getRange(i + 2, PL.photo, 1, 2).setValues([["", ""]]);
    }
  });
  // Deletion: photos 30 days after a drawn swap; numbers 30 days after a member's last swap unless kept.
  const { t: rt, rows: rr } = poolRounds_(), c = contactRow_("");
  rr.filter(r => /^(drawn|too few)$/i.test(r.status) && !r.cleaned && endOfDay_(r.meet || r.closes) + 30 * 864e5 < now).forEach(r => {
    rows.forEach((p, i) => { if (p[PL.round - 1] === r.id) { dropPhoto_(p[PL.photo - 1]); dropPhoto_(p[PL.photo2 - 1]); t.getRange(i + 2, PL.photo, 1, 2).setValues([["", ""]]); } });
    rt.getRange(r.row, 13).setValue(new Date());
  });
  for (let i = c.rows.length - 1; i >= 0; i--) {
    const last = c.rows[i][4] ? new Date(c.rows[i][4]).getTime() : 0;
    if (last && !/^yes$/i.test(c.rows[i][2]) && now - last > 30 * 864e5) c.t.deleteRow(i + 2);
  }
}

/** The pool draw: one book per giver (their oldest locked listing), a ring that honours wishes first. */
function poolDraw_() {
  const now = Date.now(), { t: rt, rows: rr } = poolRounds_();
  rr.filter(r => /^open$/i.test(r.status) && r.closes && endOfDay_(r.closes) < now).forEach(round => {
    const { t, rows } = poolRows_();
    const locked = rows.map((r, i) => ({ r, i })).filter(x => x.r[PL.round - 1] === round.id && /^locked$/i.test(x.r[PL.status - 1]))
      .sort((a, b) => new Date(a.r[PL.listed - 1]) - new Date(b.r[PL.listed - 1]));
    const byGiver = {}; locked.forEach(x => { const k = x.r[PL.key - 1]; if (!byGiver[k]) byGiver[k] = x; });
    const people = Object.keys(byGiver).map(k => ({ key: k, x: byGiver[k], book: bookKey_(byGiver[k].r[PL.title - 1], byGiver[k].r[PL.author - 1]), owns: ownedTitles_(k) }));
    const release = () => locked.forEach(x => { if (!/^matched$/i.test(t.getRange(x.i + 2, PL.status).getValue())) t.getRange(x.i + 2, PL.status, 1, 2).setValues([["Listed", ""]]); });
    if (people.length < 3) { rt.getRange(round.row, 6).setValue("Too few"); release(); return; }
    const w = tab_("Swap wishes", WISH_HEAD), wr = w.getLastRow() < 2 ? [] : w.getRange(2, 1, w.getLastRow() - 1, WISH_HEAD.length).getValues();
    const wishes = {}; wr.filter(x => x[1] === round.id).forEach(x => { wishes[x[2]] = String(x[3]).split(",").filter(Boolean); });
    const past = {}; rows.forEach(r => { const m = /^to:(.+)$/.exec(String(r[PL.reason - 1] || "")); if (m && r[PL.round - 1] !== round.id) past[r[PL.key - 1] + ">" + m[1]] = true; });
    const { rows: oldEntries } = swapEntries_(); oldEntries.forEach(r => { if (r[SW.givesTo - 1]) past[r[SW.key - 1] + ">" + r[SW.givesTo - 1]] = true; });
    let best = null, bestScore = Infinity;
    for (let attempt = 0; attempt < 600; attempt++) {
      const order = people.slice();
      for (let k = order.length - 1; k > 0; k--) { const j = Math.floor(Math.random() * (k + 1)); const tmp = order[k]; order[k] = order[j]; order[j] = tmp; }
      let score = 0;
      for (let k = 0; k < order.length; k++) {
        const giver = order[k], taker = order[(k + 1) % order.length];
        if (taker.owns.indexOf(giver.book) >= 0 || taker.book === giver.book) score += 100;
        if (past[giver.key + ">" + taker.key]) score += 10;
        if ((wishes[taker.key] || []).indexOf(giver.x.r[PL.id - 1]) >= 0) score -= 3;
      }
      if (score < bestScore) { bestScore = score; best = order; }
    }
    best.forEach((giver, k) => {
      const taker = best[(k + 1) % best.length];
      t.getRange(giver.x.i + 2, PL.status).setValue("Matched");
      t.getRange(giver.x.i + 2, PL.reason).setValue("to:" + taker.key);
    });
    release();
    rt.getRange(round.row, 6, 1, 2).setValues([["Drawn", new Date()]]);
    const c = contactRow_("");
    best.forEach(p => { const i = c.rows.findIndex(x => x[0] === p.key); if (i >= 0) c.t.getRange(i + 2, 5).setValue(round.meet || round.closes); });
    const s = settings_(), link = s["App link"] ? `${s["App link"]}#/club` : SITE;
    best.forEach((giver, k) => {
      const from = best[(k - 1 + best.length) % best.length].x.r, email = emailForKey_(giver.key);
      if (!email || MailApp.getRemainingDailyQuota() < 5) return;
      try { MailApp.sendEmail({ to: email, name: "Nouveau", subject: `Your BookSwap match, ${round.city}`,
        body: `Hi ${first_(giver.x.r[PL.name - 1])},\n\nThe ${round.city} BookSwap has been drawn.\n\nYou're giving: "${giver.x.r[PL.title - 1]}".\nComing to you: "${from[PL.title - 1]}"${from[PL.author - 1] ? " by " + from[PL.author - 1] : ""}. See a photo of the copy in the app.\n\nNouveau will message you to arrange the handover${round.meet ? " around " + round.meet : ""}, at a public place. Never share your home address. Something wrong? Use "Report a problem" in the app.\n\n${link}${FOOT_TEXT}`,
        htmlBody: shell_(`<p class="nv-h" style="margin:0 0 16px;font:300 26px/1.3 Arial,sans-serif;color:${NAVY}">Your BookSwap match</p><p style="margin:0 0 14px">Hi ${esc_(first_(giver.x.r[PL.name - 1]))}, the ${esc_(round.city)} BookSwap has been drawn.</p><p style="margin:0 0 8px">You're giving <b>${esc_(giver.x.r[PL.title - 1])}</b>.</p><p style="margin:0 0 20px">Coming to you: <b>${esc_(from[PL.title - 1])}</b>${from[PL.author - 1] ? " by " + esc_(from[PL.author - 1]) : ""}. See a photo of the copy in the app.</p><p style="margin:0 0 20px">Nouveau will message you to arrange the handover${round.meet ? " around <b>" + esc_(round.meet) + "</b>" : ""}, at a public place. Never share your home address.</p><p style="margin:0">${button_(link, "See it in the app")}</p>`) }); }
      catch (e) { console.error("Pool match email failed: " + e); }
    });
  });
}
function poolUrl_() { return webAppUrl_(); }
function poolSalt_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty("POOL_SALT");
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); try { p.setProperty("POOL_SALT", s); } catch (e) {} }
  return s;
}
function poolHash_(t) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t))).replace(/=+$/, ""); }
function poolKeep_(id, tok) {
  if (!/^L[a-f0-9]{12}$/.test(id) || tok !== poolHash_(poolSalt_() + "|keep|" + id).slice(0, 22)) return false;
  const { t, rows } = poolRows_(), i = rows.findIndex(r => r[PL.id - 1] === id);
  if (i < 0 || !/^listed$/i.test(rows[i][PL.status - 1])) return false;
  t.getRange(i + 2, PL.listed).setValue(new Date()); t.getRange(i + 2, PL.asked).setValue("");
  return true;
}
