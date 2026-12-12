// Games IMs – saves classroom scores to the "Game Results" tab.
// Deploy: Deploy > Manage deployments > Edit > Version: New version.
// Execute as: Me · Who has access: Anyone
const SHEET_ID = "185xDS2DYu89s08eLsn3bS8Sek6yc4J22AdulDR4nGIM";
const TAB = "Game Results";
const HEADERS = ["Date and time", "Student", "Section", "Game", "Score", "Possible", "Percentage", "Remark", "Attempt ID"];
const GAMES = {math: "Math Challenge", pinball: "Pinball Challenge", science: "Science Challenge", inventors: "Inventors Challenge"};

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Open the /exec link in a browser: {"ok":true,...} means the web app is reachable.
function doGet() {
  return reply({ok: true, sheet: TAB});
}

function doPost(e) {
  let r;
  try {
    r = JSON.parse(e.postData.contents);
  } catch (err) {
    return reply({error: "Data could not be read"});
  }
  const validText = v => typeof v === "string" && v.trim().length > 0 && v.length <= 80;
  if (!/^[a-f0-9]{32}$/.test(r.id)) return reply({error: "Bad attempt ID"});
  if (!Object.prototype.hasOwnProperty.call(GAMES, r.game)) return reply({error: "Unknown game: " + r.game});
  if (!validText(r.name) || !validText(r.section)) return reply({error: "Name or section is missing"});
  if (!Number.isSafeInteger(r.score) || !Number.isSafeInteger(r.total) || r.total < 1 || r.score < 0 || r.score > r.total) {
    return reply({error: "Score is not valid"});
  }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const book = SpreadsheetApp.openById(SHEET_ID);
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
      sheet.appendRow([new Date(), text(r.name), text(r.section), GAMES[r.game], r.score, r.total, ratio, remark, r.id]);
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
    id: Utilities.getUuid().replace(/-/g, ""), game: "inventors", name: "TEST", section: "TEST", score: 1, total: 1})}});
  Logger.log(out.getContent());
}
