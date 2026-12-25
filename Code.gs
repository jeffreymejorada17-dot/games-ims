// Games IMs – saves classroom scores to the "Game Results" tab.
// Deploy: Deploy > Manage deployments > Edit > Version: New version.
// Execute as: Me · Who has access: Anyone
const SHEET_ID = "185xDS2DYu89s08eLsn3bS8Sek6yc4J22AdulDR4nGIM";
const TAB = "Game Results";
const HEADERS = ["Date and time", "Student", "Section", "Game", "Score", "Possible", "Percentage", "Remark", "Attempt ID"];
const GAMES = {math: "Math Challenge", pinball: "Pinball Challenge", science: "Science Challenge", inventors: "Inventors Challenge", "let-challenge": "LET Challenge", "class-quiz": "Class Quiz Arcade", "assessment-grade2": "Grade 2 Math Assessment", "assessment-grade3": "Grade 3 Math Assessment", "grade-assessment": "Grade 1-10 Assessment", "science-games-collection": "Science Games Collection"};

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Open the /exec link in a browser: {"ok":true,...} means the web app is reachable.
function doGet(e) {
  if (e && e.parameter && e.parameter.view === "brand") {
    try { return reply({brand: dashPublicBrand()}); } catch (err) { return reply({error: String(err.message || err)}); }
  }
  if (e && e.parameter && e.parameter.view === "poems") {
    try { return reply({poems: poemList()}); } catch (err) { return reply({error: String(err.message || err)}); }
  }
  if (e && e.parameter && e.parameter.view === "questions") {
    try { return reply({questions: dashRead(DASH_Q_KEY, [])}); } catch (err) { return reply({error: String(err.message || err)}); }
  }
  if (e && e.parameter && e.parameter.view === "gradeTotals") {
    try {
      const book = SpreadsheetApp.openById(SHEET_ID);
      const sheet = book.getSheetByName(COLLECTION_TAB);
      const rows = sheet ? sheet.getRange(2, 2, 10, COLLECTION_IDS.length).getValues() :
        Array.from({length: 10}, () => COLLECTION_IDS.map(() => 0));
      if (rows.some(row => row.some(n => !Number.isSafeInteger(n) || n < 0))) throw Error("Grade totals are unavailable");
      return reply({games: COLLECTION_IDS, rows});
    } catch (err) { return reply({error: String(err.message || err)}); }
  }
  return reply({ok: true, sheet: TAB});
}

const COLLECTION_TAB = "Math Collection – Grade Totals";
const ROUND_TAB = "Math Collection Rounds";
const COLLECTION_GAMES = {
  escape:"Math Escape Room", tower:"Math Tower Defense", detective:"Math Detective",
  factory:"Number Factory", bridge:"Bridge Builder", racing:"Math Racing", cafe:"Fraction Café",
  battle:"Math Battle Arena", world:"Math World Builder", gravity:"Gravity Math Adventure"
};
const COLLECTION_IDS = Object.keys(COLLECTION_GAMES);

// Caller holds the script lock. Each anonymous round is appended once; sheet formulas sum it.
function saveCollectionRound(book, r) {
  const rounds = book.getSheetByName(ROUND_TAB) || book.insertSheet(ROUND_TAB);
  if (!rounds.getLastRow()) rounds.appendRow(["Round ID", "Grade", "Game", "Points"]);
  const totals = book.getSheetByName(COLLECTION_TAB) || book.insertSheet(COLLECTION_TAB);
  if (!totals.getLastRow()) {
    const table = [["Grade", ...Object.values(COLLECTION_GAMES), "Total points"]];
    for (let grade = 1; grade <= 10; grade++) {
      const row = grade + 1;
      const cells = COLLECTION_IDS.map(id =>
        `=SUMIFS('${ROUND_TAB}'!D:D,'${ROUND_TAB}'!B:B,$A${row},'${ROUND_TAB}'!C:C,"${id}")`);
      table.push([grade, ...cells, `=SUM(B${row}:K${row})`]);
    }
    totals.getRange(1, 1, table.length, table[0].length).setValues(table);
    totals.setFrozenRows(1);
    totals.setFrozenColumns(1);
  }
  const last = rounds.getLastRow();
  const key = "round-" + r.id;
  const found = last > 1 && rounds.getRange(2,1,last-1,1).createTextFinder(key).matchEntireCell(true).findNext();
  if (!found) rounds.appendRow([key, r.grade, r.game, r.points]);
  SpreadsheetApp.flush();
  return reply({saved:r.id});
}

function doPost(e) {
  let r;
  try {
    r = JSON.parse(e.postData.contents);
  } catch (err) {
    return reply({error: "Data could not be read"});
  }
  if (!r || typeof r !== "object") return reply({error: "Invalid request"});
  if (r.poem && typeof r.poem === "object") {
    const poemLock = LockService.getScriptLock();
    try {
      poemLock.waitLock(20000);
      return reply(savePoem(r.poem));
    } catch (err) {
      return reply({error: String(err.message || err)});
    } finally {
      if (poemLock.hasLock()) poemLock.releaseLock();
    }
  }
  if (typeof r.admin === "string") {
    const dashLock = LockService.getScriptLock();
    try {
      dashLock.waitLock(20000);
      return reply(dashRoute(r));
    } catch (err) {
      return reply({error: String(err.message || err)});
    } finally {
      if (dashLock.hasLock()) dashLock.releaseLock();
    }
  }
  if (typeof r.action === "string") {
    const quizLock = LockService.getScriptLock();
    try {
      quizLock.waitLock(20000);
      const result = routeTeacherQuiz(r);
      SpreadsheetApp.flush();
      return reply(result);
    } catch (err) {
      return reply({error: String(err.message || err)});
    } finally {
      if (quizLock.hasLock()) quizLock.releaseLock();
    }
  }
  const validText = v => typeof v === "string" && v.trim().length > 0 && v.length <= 80;
  if (!/^[a-f0-9]{32}$/.test(r.id)) return reply({error: "Bad attempt ID"});
  const collection = r.kind === "collection";
  if (collection) {
    if (!Object.prototype.hasOwnProperty.call(COLLECTION_GAMES, r.game) ||
        !Number.isInteger(r.grade) || r.grade < 1 || r.grade > 10 ||
        !Number.isSafeInteger(r.points) || r.points < 0) return reply({error:"Invalid collection round"});
  } else {
    if (!Object.prototype.hasOwnProperty.call(GAMES, r.game)) return reply({error: "Unknown game: " + r.game});
    if (!validText(r.name) || !validText(r.section)) return reply({error: "Name or section is missing"});
    if (!Number.isSafeInteger(r.score) || !Number.isSafeInteger(r.total) || r.total < 1 || r.score < 0 || r.score > r.total) {
      return reply({error: "Score is not valid"});
    }
  }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (collection) return saveCollectionRound(SpreadsheetApp.openById(SHEET_ID), r);
    const sheet = dashScoreSheet();
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.setFrozenRows(1);
    }
    const actual = sheet.getRange(1, 1, 1, HEADERS.length).getDisplayValues()[0].map(v => String(v).trim());
    const bad = HEADERS.findIndex((h, i) => h !== actual[i]);
    if (bad >= 0) {
      return reply({error: 'Row 1 of the "' + TAB + '" tab must be: ' + HEADERS.join(" | ") +
                           '. Column ' + (bad + 1) + ' says "' + actual[bad] + '".'});
    }
    const last = sheet.getLastRow();
    const found = last > 1 && sheet.getRange(2, 9, last - 1, 1).createTextFinder(r.id).matchEntireCell(true).findNext();
    if (!found) {
      const ratio = r.score / r.total;
      const remark = ratio >= .9 ? "Outstanding!" : ratio >= .7 ? "Great job!" : ratio >= .5 ? "Good effort!" : "Keep practicing!";
      const text = v => "'" + v.trim();
      // Scores played offline carry the time they were played (accepted if within the last 60 days).
      const played = typeof r.playedAt === "string" ? new Date(r.playedAt) : null;
      const when = played && !isNaN(played) && played <= new Date() && (new Date() - played) < 60 * 864e5 ? played : new Date();
      const detail = typeof r.detail === "string" ? r.detail.replace(/[\r\n]/g, " ").trim().slice(0, 60) : "";
      sheet.appendRow([when, text(r.name), text(r.section), GAMES[r.game] + (detail ? " · " + detail : ""), r.score, r.total, ratio, remark, r.id]);
      sheet.getRange(sheet.getLastRow(), 7).setNumberFormat("0%");
      SpreadsheetApp.flush();
    }
    return reply({saved: r.id});
  } catch (err) {
    return reply({error: String(err && err.message || err)});
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

// Run this once from the editor (select testSave > Run) to check that the sheet can be written.
function testSave() {
  const out = doPost({postData: {contents: JSON.stringify({
    id: Utilities.getUuid().replace(/-/g, ""), game: "math", name: "TEST", section: "TEST", score: 1, total: 1})}});
  Logger.log(out.getContent());
}

/* ===================== Teacher Dashboard ===================== */
// Uses the same teacher password as the Quizzes Teacher page:
// Project Settings > Script properties > TEACHER_PASSWORD.
const DASH_TAB = "Dashboard Data";
const DASH_SETTINGS_KEY = "settings", DASH_ROSTER_KEY = "roster", DASH_Q_KEY = "questions";
const DASH_CHUNK = 45000;

function dashAuth(r) {
  const pw = PropertiesService.getScriptProperties().getProperty("TEACHER_PASSWORD");
  if (!pw) throw Error("No teacher password yet. In Apps Script open Project Settings > Script properties and add TEACHER_PASSWORD.");
  if (typeof r.password !== "string" || r.password !== pw) { Utilities.sleep(800); throw Error("Wrong teacher password."); }
}

function dashDataSheet() {
  const book = SpreadsheetApp.openById(SHEET_ID);
  let sh = book.getSheetByName(DASH_TAB);
  if (!sh) {
    sh = book.insertSheet(DASH_TAB);
    sh.getRange(1, 1, 1, 2).setValues([["Key", "Value (saved by the Teacher Dashboard, do not edit)"]]);
    sh.setFrozenRows(1);
  }
  return sh;
}

// Each value is JSON, split across cells in one row so it can be longer than one cell allows.
function dashRead(key, fallback) {
  const sh = dashDataSheet();
  const last = sh.getLastRow();
  if (last < 2) return fallback;
  const keys = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < keys.length; i++) {
    if (keys[i][0] === key) {
      const width = Math.max(1, sh.getLastColumn() - 1);
      const parts = sh.getRange(i + 2, 2, 1, width).getValues()[0];
      const text = parts.map(v => String(v)).join("");
      try { return text ? JSON.parse(text) : fallback; } catch (e) { return fallback; }
    }
  }
  return fallback;
}

function dashWrite(key, value) {
  const sh = dashDataSheet();
  const text = JSON.stringify(value);
  const parts = [];
  for (let i = 0; i < text.length; i += DASH_CHUNK) parts.push(text.slice(i, i + DASH_CHUNK));
  if (!parts.length) parts.push("");
  const last = sh.getLastRow();
  let row = 0;
  if (last >= 2) {
    const keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) if (keys[i][0] === key) { row = i + 2; break; }
  }
  if (!row) { row = Math.max(last, 1) + 1; sh.getRange(row, 1).setValue(key); }
  const width = Math.max(sh.getLastColumn() - 1, parts.length);
  sh.getRange(row, 2, 1, width).clearContent();
  sh.getRange(row, 2, 1, parts.length).setNumberFormat("@").setValues([parts]);
}

function dashSettings() {
  return dashRead(DASH_SETTINGS_KEY, {});
}

// What every page may read (no password): branding and which games are hidden.
function dashPublicBrand() {
  const s = dashSettings();
  return {schoolName: s.schoolName || "", tagline: s.tagline || "", logo: s.logo || "", theme: s.theme || "rainbow",
          color1: s.color1 || "", color2: s.color2 || "", hidden: Array.isArray(s.hidden) ? s.hidden : []};
}

// Where student scores go: the teacher's own spreadsheet if one is set, otherwise the IMs Datasheet.
function dashScoreBook() {
  const url = String(dashSettings().scoreSheetUrl || "").trim();
  if (url) return SpreadsheetApp.openByUrl(url);
  return SpreadsheetApp.openById(SHEET_ID);
}

function dashScoreSheet() {
  const book = dashScoreBook();
  return book.getSheetByName(TAB) || book.insertSheet(TAB);
}

function dashResults() {
  const sh = dashScoreBook().getSheetByName(TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  const first = Math.max(2, sh.getLastRow() - 7999);
  const rows = sh.getRange(first, 1, sh.getLastRow() - first + 1, 6).getValues();
  return rows.filter(r => r[1] !== "" && r[4] !== "").map(r => [
    r[0] instanceof Date ? r[0].toISOString() : String(r[0]), String(r[1]), String(r[2]), String(r[3]), Number(r[4]), Number(r[5])]);
}

function dashClean(text, max) {
  return String(text == null ? "" : text).trim().slice(0, max);
}

function dashRoute(r) {
  dashAuth(r);
  if (r.admin === "login") return {ok: true};
  if (r.admin === "load") {
    let results = [], resultsError = "";
    try { results = dashResults(); } catch (err) { resultsError = String(err.message || err); }
    return {ok: true, settings: dashSettings(), roster: dashRead(DASH_ROSTER_KEY, []), questions: dashRead(DASH_Q_KEY, []),
            results, resultsError, games: GAMES};
  }
  if (r.admin === "save") {
    if (r.settings && typeof r.settings === "object") {
      const s = r.settings;
      const clean = {
        schoolName: dashClean(s.schoolName, 80), tagline: dashClean(s.tagline, 160),
        logo: dashClean(s.logo, 200000), theme: dashClean(s.theme, 20),
        color1: dashClean(s.color1, 9), color2: dashClean(s.color2, 9),
        hidden: Array.isArray(s.hidden) ? s.hidden.map(g => dashClean(g, 40)).slice(0, 40) : [],
        scoreSheetUrl: dashClean(s.scoreSheetUrl, 300)
      };
      if (clean.scoreSheetUrl) {
        try { SpreadsheetApp.openByUrl(clean.scoreSheetUrl); }
        catch (err) { throw Error("The Apps Script cannot open that spreadsheet. Check the link, and share the sheet as Editor with the Google account that owns this Apps Script."); }
      }
      dashWrite(DASH_SETTINGS_KEY, clean);
    }
    if (Array.isArray(r.roster)) {
      dashWrite(DASH_ROSTER_KEY, r.roster.slice(0, 2000).map(p => ({name: dashClean(p.name, 80), section: dashClean(p.section, 80)}))
        .filter(p => p.name));
    }
    if (Array.isArray(r.questions)) {
      const qs = r.questions.slice(0, 1500).map(q => ({
        id: dashClean(q.id, 40), set: dashClean(q.set, 80) || "My Questions", game: q.game === "let" ? "let" : "class-quiz",
        topic: dashClean(q.topic, 10), lv: ["e", "a", "d"].indexOf(q.lv) >= 0 ? q.lv : "a",
        q: dashClean(q.q, 600), o: (Array.isArray(q.o) ? q.o : []).slice(0, 4).map(o => dashClean(o, 200)),
        a: Math.max(0, Math.min(3, Number(q.a) || 0)), why: dashClean(q.why, 600)
      })).filter(q => q.q && q.o.length >= 2 && q.o.every(o => o));
      dashWrite(DASH_Q_KEY, qs);
    }
    SpreadsheetApp.flush();
    return {ok: true, saved: true};
  }
  throw Error("Unknown dashboard request.");
}

/* ===================== Tula Corner ===================== */
// Poems sent from tula.html land in the "Tula" tab, unticked.
// Tick the box in the "Ipakita" column to show a poem on the website. Untick it to hide it again.
const POEM_TAB = "Tula";
const POEM_HEADERS = ["Petsa", "Pamagat", "Sumulat", "Baitang / Seksyon", "Tula", "Ipakita (lagyan ng ✔ para lumabas sa website)", "ID", "Wika / Language"];

function poemSheet() {
  const book = SpreadsheetApp.openById(SHEET_ID);
  let sh = book.getSheetByName(POEM_TAB);
  if (!sh) {
    sh = book.insertSheet(POEM_TAB);
    sh.getRange(1, 1, 1, POEM_HEADERS.length).setValues([POEM_HEADERS]).setFontWeight("bold");
    sh.setFrozenRows(1);
    sh.setColumnWidth(2, 200); sh.setColumnWidth(3, 160); sh.setColumnWidth(5, 380); sh.setColumnWidth(6, 120);
  }
  return sh;
}

function savePoem(p) {
  const clean = (v, max) => String(v == null ? "" : v).replace(/\r/g, "").trim().slice(0, max);
  const id = String(p.id || "");
  if (!/^[a-f0-9]{32}$/.test(id)) throw Error("Bad poem ID");
  const title = clean(p.title, 80), author = clean(p.author, 60), section = clean(p.section, 60), text = clean(p.text, 2000);
  if (!title || !author || !text) throw Error("Kulang ang pamagat, pangalan o tula.");
  if (text.split("\n").length > 60) throw Error("Hanggang 60 linya lang ang tula.");
  const lang = p.lang === "en" ? "en" : "fil";
  const sh = poemSheet();
  if (!sh.getRange(1, 8).getValue()) sh.getRange(1, 8).setValue("Wika / Language").setFontWeight("bold");
  const last = sh.getLastRow();
  const found = last > 1 && sh.getRange(2, 7, last - 1, 1).createTextFinder(id).matchEntireCell(true).findNext();
  if (!found) {
    const t = v => "'" + v;
    sh.appendRow([new Date(), t(title), t(author), section ? t(section) : "", t(text), false, id, lang === "en" ? "English" : "Filipino"]);
    const row = sh.getLastRow();
    sh.getRange(row, 6).insertCheckboxes().setValue(false);
    sh.getRange(row, 5).setWrap(true);
    SpreadsheetApp.flush();
  }
  return {saved: id};
}

// Only ticked poems, newest first.
function poemList() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(POEM_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues();
  return rows.filter(r => r[5] === true && r[1] !== "" && r[4] !== "").reverse().slice(0, 500).map(r => ({
    id: String(r[6]), date: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
    title: String(r[1]), author: String(r[2]), section: String(r[3]), text: String(r[4]),
    lang: /^en/i.test(String(r[7])) ? "en" : "fil"
  }));
}
