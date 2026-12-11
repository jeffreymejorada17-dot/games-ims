// Deploy as a web app running as the spreadsheet owner.
function doPost(e) {
  const r = JSON.parse(e.postData.contents);
  const games = {math: "Math Challenge", pinball: "Pinball Challenge"};
  const validText = value => typeof value === "string" && value.trim().length > 0 && value.length <= 80;
  if (!/^[a-f0-9]{32}$/.test(r.id) || !Object.prototype.hasOwnProperty.call(games, r.game) ||
      !validText(r.name) || !validText(r.section) || !Number.isSafeInteger(r.score) ||
      !Number.isSafeInteger(r.total) || r.total < 1 || r.score < 0 || r.score > r.total) {
    throw new Error("Invalid result");
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const book = SpreadsheetApp.openById("1SYQTlIl0yUtoyEelQRQRvBup_381IyjZ-3LUekJ0JUU");
    const sheet = book.getSheetByName("Game Results") || book.insertSheet("Game Results");
    const headers = ["Date and time","Student","Section","Game","Score","Possible","Percentage","Remark","Attempt ID"];
    if (!sheet.getLastRow()) sheet.appendRow(headers);
    const actual = sheet.getRange(1,1,1,headers.length).getValues()[0];
    if (headers.some((label, i) => label !== actual[i])) throw new Error("Game Results headings differ");
    const last = sheet.getLastRow();
    const found = last > 1 && sheet.getRange(2,9,last-1,1).createTextFinder(r.id).matchEntireCell(true).findNext();
    if (!found) {
      const ratio = r.score / r.total;
      const remark = ratio >= .9 ? "Outstanding!" : ratio >= .7 ? "Great job!" : ratio >= .5 ? "Good effort!" : "Keep practicing!";
      const literal = value => "'" + value.trim();
      sheet.getRange(last+1,7).setNumberFormat("0%");
      sheet.appendRow([new Date(),literal(r.name),literal(r.section),games[r.game],r.score,r.total,ratio,remark,r.id]);
      SpreadsheetApp.flush();
    }
    return ContentService.createTextOutput(JSON.stringify({saved:r.id})).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
