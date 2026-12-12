// Install alongside Code.gs in the existing game-score Apps Script project.
// Set TEACHER_PASSWORD in Project Settings > Script properties, then publish a new version.
const CHUNK = 45000;   // a cell holds max 50,000 characters, so long data is split across cells
const QUIZ_HEAD = ['Title', 'Subject', 'Grade', 'Published', 'Questions', 'Last updated', 'id', 'data →'];
const RES_HEAD = ['Date & time', 'Name', 'Section', 'Quiz', 'Subject', 'Grade', 'Mode', 'Score', 'Total points', 'Percent', 'Correct', 'Partly correct', 'Wrong', 'Unanswered', 'Time used', 'Status', 'Answers (✅ ❌ 🟠 ⬜ 📝)', 'id', 'data →'];

function routeTeacherQuiz(p) {
  switch (p.action) {
    case 'quizzes': return { quizzes: readAll('Teacher Quizzes', QUIZ_HEAD).filter(q => q.published) };
    case 'quiz': { const q = readAll('Teacher Quizzes', QUIZ_HEAD).find(x => x.id === p.id && x.published); if (!q) throw Error('This quiz is not available. It may be unpublished or deleted.'); return { quiz: q }; }
    case 'allQuizzes': teacher(p); return { quizzes: readAll('Teacher Quizzes', QUIZ_HEAD) };
    case 'login': teacher(p); return { ok: true };
    case 'saveQuiz': {
      teacher(p); const q = p.quiz;
      if (!q || !q.id || !q.title || !Array.isArray(q.questions)) throw Error('Invalid quiz.');
      q.updatedAt = Date.now();
      upsert('Teacher Quizzes', QUIZ_HEAD, q.id, [q.title, q.subject, q.grade, q.published ? 'YES' : 'draft', q.questions.length, new Date()], q);
      return { saved: q.id };
    }
    case 'deleteQuiz': teacher(p); remove('Teacher Quizzes', QUIZ_HEAD, p.id); return { deleted: p.id };
    case 'saveAttempt': {
      const a = p.attempt;
      if (!a || !a.id || !a.quizId || !str(a.name) || !str(a.section) || !Array.isArray(a.details)) throw Error('Invalid result.');
      if (String(a.name).length > 80 || String(a.section).length > 80) throw Error('Name or section is too long.');
      if (findRow(sheet('Quiz Results', RES_HEAD), RES_HEAD, a.id) > 0) return { saved: a.id };   // already saved: no duplicates
      a.receivedAt = Date.now();
      upsert('Quiz Results', RES_HEAD, a.id, resRow(a), a);
      return { saved: a.id };
    }
    case 'attempts': teacher(p); return { attempts: readAll('Quiz Results', RES_HEAD) };
    case 'myAttempts': {
      if (!str(p.name) || !str(p.section)) throw Error('Type your name and section.');
      return { attempts: readAll('Quiz Results', RES_HEAD).filter(a => norm(a.name) === norm(p.name) && norm(a.section) === norm(p.section)) };
    }
    case 'leaderboard': {
      const rows = readAll('Quiz Results', RES_HEAD).filter(a => a.quizId === p.quizId && a.mode === 'challenge' && !a.preview)
        .sort((x, y) => y.earned - x.earned || x.seconds - y.seconds).slice(0, 10)
        .map(a => ({ name: a.name, section: a.section, earned: a.earned, seconds: a.seconds }));
      return { rows };
    }
    case 'gradeAttempt': {
      teacher(p);
      const a = readAll('Quiz Results', RES_HEAD).find(x => x.id === p.id);
      if (!a) throw Error('Result not found.');
      const grades = p.grades || {};
      Object.keys(grades).forEach(k => {
        const d = (a.details || []).find(x => x.qid === k), v = Number(grades[k]);
        if (!d || (a.pendingIds || []).indexOf(k) < 0) throw Error('Unknown question.');
        if (!(v >= 0 && v <= d.max)) throw Error('Points must be between 0 and ' + d.max + '.');
      });
      applyGrades(a, grades);
      upsert('Quiz Results', RES_HEAD, a.id, resRow(a), a);
      return { attempt: a };
    }
    case 'deleteAttempt': teacher(p); remove('Quiz Results', RES_HEAD, p.id); return { deleted: p.id };
  }
  throw Error('Unknown action.');
}

/* ---------- helpers ---------- */
function teacher(p) {
  const pw = PropertiesService.getScriptProperties().getProperty('TEACHER_PASSWORD');
  if (!pw) throw Error('Set TEACHER_PASSWORD in the Apps Script project properties.');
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
function resRow(a) {
  const icon = { correct: '✅', wrong: '❌', partial: '🟠', unanswered: '⬜', pending: '📝' };
  const answers = (a.details || []).map((d, i) => (i + 1) + (d.status === 'pending' && a.manual && d.qid in a.manual ? '✅' : (icon[d.status] || '?'))).join(' ');
  const mins = Math.floor((a.seconds || 0) / 60), secs = (a.seconds || 0) % 60;
  return [new Date(a.finishedAt || Date.now()), a.name, a.section, a.quizTitle, a.subject, a.grade, ({ practice: 'Practice', exam: 'Exam', challenge: 'Challenge' })[a.mode] || a.mode, a.earned, a.totalPoints, a.percent / 100,
    a.correct, a.partial, a.incorrect, a.unanswered, mins + ' min ' + secs + ' s', a.status, answers];
}
function r2(n) { return Math.round(n * 100) / 100; }
function str(s) { return String(s == null ? '' : s).trim(); }
function norm(s) { return str(s).toLowerCase().replace(/\s+/g, ' '); }
function sheet(name, head) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1);
    try { sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#3155c9').setFontColor('#ffffff'); if (name === 'Quiz Results') sh.getRange('J:J').setNumberFormat('0.0%'); } catch (e) {}
  }
  return sh;
}
function idCol(head) { return head.indexOf('id') + 1; }
function findRow(sh, head, id) {
  const n = sh.getLastRow(); if (n < 2) return -1;
  const ids = sh.getRange(2, idCol(head), n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}
function upsert(name, head, id, cols, obj) {
  const sh = sheet(name, head), json = JSON.stringify(obj), chunks = [];
  for (let i = 0; i < json.length; i += CHUNK) chunks.push('j' + json.slice(i, i + CHUNK));   // 'j' keeps Sheets from turning text into numbers/dates
  const row = cols.concat([id]).map(v => typeof v === 'string' && /^[=+@-]/.test(v) ? "'" + v : v).concat(chunks);
  const width = sh.getMaxColumns();
  if (row.length > width) sh.insertColumnsAfter(width, row.length - width);
  const r = findRow(sh, head, id);
  if (r < 0) { sh.appendRow(row); return; }
  const old = sh.getLastColumn();
  sh.getRange(r, 1, 1, Math.max(old, row.length)).setValues([row.concat(Array(Math.max(0, old - row.length)).fill(''))]);
}
function remove(name, head, id) { const sh = sheet(name, head), r = findRow(sh, head, id); if (r > 0) sh.deleteRow(r); }
function readAll(name, head) {
  const sh = sheet(name, head), n = sh.getLastRow(), w = sh.getLastColumn(), jc = head.length;   // data starts at the last header column
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, w).getValues().map(row => {
    try { return JSON.parse(row.slice(jc - 1).filter(c => c !== '').map(c => String(c).slice(1)).join('')); } catch (e) { return null; }
  }).filter(Boolean);
}
