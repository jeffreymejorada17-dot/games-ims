/**
 * Games IMs – Quiz System backend (Google Apps Script)
 * ---------------------------------------------------
 * Gives quiz.html shared quizzes and shared student records for ALL devices.
 *
 * SETUP (one time, about 5 minutes):
 *  1. Create a NEW Google Sheet (e.g. "Games IMs Quiz Records").
 *  2. Extensions → Apps Script. Delete the sample code and paste this whole file. Save.
 *  3. Project Settings (⚙️) → Script properties → Add property:
 *        TEACHER_PASSWORD = (choose a strong password; only teachers should know it)
 *  4. Deploy → New deployment → type "Web app".
 *        Execute as: Me      Who has access: Anyone
 *     Copy the Web app URL (ends with /exec).
 *  5. In quiz.html, paste that URL into:  const QUIZ_API = "…/exec";
 *  6. Upload quiz.html to GitHub. Done! Log in to the Teacher page with your password.
 *
 *  When you change this code later: Deploy → Manage deployments → Edit → Version: New version.
 *  Sheets "Quizzes" and "Attempts" are created automatically.
 */

const CHUNK = 45000;   // a Google Sheets cell holds max 50,000 characters, so big JSON is split
const QUIZ_HEAD = ['id', 'updated', 'title', 'subject', 'grade', 'published', 'json'];
const ATT_HEAD = ['id', 'date', 'name', 'section', 'grade', 'subject', 'quiz', 'mode', 'score', 'total', 'percent', 'status', 'json'];

function doGet() { return out({ ok: true, service: 'Games IMs quiz backend' }); }

function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (err) { return out({ error: 'Bad request.' }); }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    return out(route(p));
  } catch (err) {
    return out({ error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function route(p) {
  switch (p.action) {
    case 'quizzes': return { quizzes: readAll('Quizzes', QUIZ_HEAD).filter(q => q.published) };
    case 'allQuizzes': teacher(p); return { quizzes: readAll('Quizzes', QUIZ_HEAD) };
    case 'login': teacher(p); return { ok: true };
    case 'saveQuiz': {
      teacher(p); const q = p.quiz;
      if (!q || !q.id || !q.title || !Array.isArray(q.questions)) throw Error('Invalid quiz.');
      q.updatedAt = Date.now();
      upsert('Quizzes', QUIZ_HEAD, q.id, [q.id, new Date(), q.title, q.subject, q.grade, !!q.published], q);
      return { saved: q.id };
    }
    case 'deleteQuiz': teacher(p); remove('Quizzes', QUIZ_HEAD, p.id); return { deleted: p.id };
    case 'saveAttempt': {
      const a = p.attempt;
      if (!a || !a.id || !a.quizId || !str(a.name) || !str(a.section) || !Array.isArray(a.details)) throw Error('Invalid attempt.');
      if (String(a.name).length > 80 || String(a.section).length > 80) throw Error('Name or section is too long.');
      if (findRow(sheet('Attempts', ATT_HEAD), a.id) > 0) return { saved: a.id };   // already saved: no duplicates
      a.receivedAt = Date.now();
      upsert('Attempts', ATT_HEAD, a.id, attRow(a), a);
      return { saved: a.id };
    }
    case 'attempts': teacher(p); return { attempts: readAll('Attempts', ATT_HEAD) };
    case 'myAttempts': {
      if (!str(p.name) || !str(p.section)) throw Error('Type your name and section.');
      return { attempts: readAll('Attempts', ATT_HEAD).filter(a => norm(a.name) === norm(p.name) && norm(a.section) === norm(p.section)) };
    }
    case 'leaderboard': {
      const rows = readAll('Attempts', ATT_HEAD).filter(a => a.quizId === p.quizId && a.mode === 'challenge' && !a.preview)
        .sort((x, y) => y.earned - x.earned || x.seconds - y.seconds).slice(0, 10)
        .map(a => ({ name: a.name, section: a.section, earned: a.earned, seconds: a.seconds }));
      return { rows };
    }
    case 'gradeAttempt': {
      teacher(p);
      const a = readAll('Attempts', ATT_HEAD).find(x => x.id === p.id);
      if (!a) throw Error('Attempt not found.');
      const grades = p.grades || {};
      Object.keys(grades).forEach(k => {
        const d = (a.details || []).find(x => x.qid === k), v = Number(grades[k]);
        if (!d || (a.pendingIds || []).indexOf(k) < 0) throw Error('Unknown question.');
        if (!(v >= 0 && v <= d.max)) throw Error('Points must be between 0 and ' + d.max + '.');
      });
      applyGrades(a, grades);
      upsert('Attempts', ATT_HEAD, a.id, attRow(a), a);
      return { attempt: a };
    }
    case 'deleteAttempt': teacher(p); remove('Attempts', ATT_HEAD, p.id); return { deleted: p.id };
  }
  throw Error('Unknown action.');
}

/* ---------- helpers ---------- */
function teacher(p) {
  const pw = PropertiesService.getScriptProperties().getProperty('TEACHER_PASSWORD');
  if (!pw) throw Error('Set TEACHER_PASSWORD in Apps Script: Project Settings → Script properties.');
  if (!p.password || p.password !== pw) { Utilities.sleep(800); throw Error('Wrong teacher password.'); }
}
function applyGrades(a, grades) {   // same logic as quiz.html
  a.manual = Object.assign({}, a.manual || {}, grades);
  let manualTotal = 0; Object.keys(a.manual).forEach(k => manualTotal += Number(a.manual[k] || 0));
  a.earned = r2(a.autoEarned + a.bonus + manualTotal);
  a.pending = (a.pendingIds || []).filter(id => !(id in a.manual)).length;
  a.status = a.pending ? 'Pending review' : 'Completed';
  a.percent = a.totalPoints ? r2(Math.min(100, (a.earned - a.bonus) / a.totalPoints * 100)) : 0;
  return a;
}
function attRow(a) { return [a.id, new Date(a.finishedAt || Date.now()), a.name, a.section, a.grade, a.subject, a.quizTitle, a.mode, a.earned, a.totalPoints, a.percent, a.status]; }
function r2(n) { return Math.round(n * 100) / 100; }
function str(s) { return String(s == null ? '' : s).trim(); }
function norm(s) { return str(s).toLowerCase().replace(/\s+/g, ' '); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sheet(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); }
  return sh;
}
function findRow(sh, id) {
  const n = sh.getLastRow(); if (n < 2) return -1;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}
function upsert(name, head, id, cols, obj) {
  const sh = sheet(name, head), json = JSON.stringify(obj), chunks = [];
  for (let i = 0; i < json.length; i += CHUNK) chunks.push('j' + json.slice(i, i + CHUNK));   // 'j' keeps Sheets from turning text into numbers/dates
  const row = cols.concat(chunks);
  let r = findRow(sh, id);
  if (r < 0) { sh.appendRow(row); return; }
  const old = sh.getLastColumn();
  sh.getRange(r, 1, 1, Math.max(old, row.length)).setValues([row.concat(Array(Math.max(0, old - row.length)).fill(''))]);
}
function remove(name, head, id) { const sh = sheet(name, head), r = findRow(sh, id); if (r > 0) sh.deleteRow(r); }
function readAll(name, head) {
  const sh = sheet(name, head), n = sh.getLastRow(), w = sh.getLastColumn(), jc = head.length; // json starts at column jc
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, w).getValues().map(row => {
    try { return JSON.parse(row.slice(jc - 1).filter(c => c !== '').map(c => String(c).slice(1)).join('')); } catch (e) { return null; }
  }).filter(Boolean);
}
