// Games IMs – saves classroom scores to the "Game Results" tab.
// Deploy: Deploy > Manage deployments > Edit > Version: New version.
// Execute as: Me · Who has access: Anyone
const SHEET_ID = "185xDS2DYu89s08eLsn3bS8Sek6yc4J22AdulDR4nGIM";
const TAB = "Game Results";
const HEADERS = ["Date and time", "Student", "Section", "Game", "Score", "Possible", "Percentage", "Remark", "Attempt ID"];
const GAMES = {math: "Math Challenge", pinball: "Pinball Challenge", science: "Science Challenge", inventors: "Inventors Challenge", "let-challenge": "LET Challenge"};

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Open the /exec link in a browser: {"ok":true,...} means the web app is reachable.
function doGet(e) {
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
    const book = SpreadsheetApp.openById(SHEET_ID);
    if (collection) return saveCollectionRound(book, r);
    const sheet = book.getSheetByName(TAB) || book.insertSheet(TAB);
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
      sheet.appendRow([when, text(r.name), text(r.section), GAMES[r.game], r.score, r.total, ratio, remark, r.id]);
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
