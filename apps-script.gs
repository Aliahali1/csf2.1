// =====================================================================
// Google Apps Script — سوق الأمان
// يستقبل بيانات اللعبة (doPost) ويخدم لوحة المعلمة (doGet).
// الأوراق تُنشأ تلقائيًا عند أول استخدام.
// الرقم السري محفوظ هنا فقط، ولا يظهر في كود GitHub العام.
// =====================================================================
var TEACHER_PIN = '2323';

// تعريف الأوراق وعناوين أعمدتها. لإضافة ورقة جديدة أضيفي مدخلًا هنا.
var SHEETS = {
  Results: ['التوقيت','المجموعة','اسم الطالبة','الفصل','الدرجة','الإجمالي','النسبة','النقاط (XP)','أطول تتابع','التلميحات','تفاصيل الإجابات'],
  Attempts_Log: ['التوقيت','رقم الجلسة','المجموعة','اسم الطالبة','الفصل','رقم السؤال','المرحلة','الناتج','رقم المحاولة','الخيار المختار','موضع الخيار','صحيحة (1/0)','الزمن (ث)','تلميح (1/0)','مراجعة (1/0)'],
  Solo_Attempts: ['التوقيت','رقم الجلسة','المجموعة','اسم الطالبة','الفصل','الدرجة','الإجمالي','النسبة','النقاط (XP)','أطول تتابع','التلميحات','الأوسمة','إتقان O1 %','إتقان O2 %','إتقان O3 %','إتقان O4 %','إتقان O5 %','إتقان O6 %','الخطة العلاجية (أضعف النواتج)','مدة اللعب (ث)','عدد المحاولات'],
  Remediation: ['التوقيت','رقم الجلسة','المجموعة','اسم الطالبة','الفصل','الناتج','الإتقان قبل %','الإتقان بعد %','حالة العلاج'],
  Questions_Analytics: ['رقم السؤال','المرحلة','الناتج','عدد المحاولات الأولى','عدد الصحيحة','معامل الصعوبة (نسبة الصحة)','التصنيف','أكثر خيار خاطئ','تكراره','متوسط الزمن (ث)','آخر تحديث']
};

var OUTCOMES = ['O1','O2','O3','O4','O5','O6'];

// ---------------------------------------------------------------------
// أدوات الأوراق
// ---------------------------------------------------------------------
function getSheet(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh && name === 'Results') {
    // ورقة واحدة قديمة فيها بيانات الإصدار السابق: نعيد تسميتها بدل إنشاء ورقة جديدة
    var all = ss.getSheets();
    if (all.length === 1 && all[0].getLastRow() > 0) { all[0].setName('Results'); sh = all[0]; }
  }
  if (!sh) {
    sh = ss.insertSheet(name);
    try { sh.setRightToLeft(true); } catch (x) {}
    // حذف الورقة الافتراضية الفارغة (Sheet1 / ورقة1) إن وُجدت
    var def = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1');
    if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(SHEETS[name]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, SHEETS[name].length).setFontWeight('bold');
  }
  return sh;
}

// ينشئ كل الأوراق المعرّفة. شغّليها مرة واحدة يدويًا (اختياري) لتظهر كلها فورًا.
function setupSheets() {
  Object.keys(SHEETS).forEach(function (n) { getSheet(n); });
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var def = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function num(v, d) { var n = Number(v); return isNaN(n) ? d : n; }
function flag(v) { return v ? 1 : 0; }

// ---------------------------------------------------------------------
// الاستقبال
// action = attempt  : ضغطة على خيار     → Attempts_Log
// action = solo     : نهاية اللعبة      → Solo_Attempts + Results
// action = remediation : بعد أسئلة التحقق → Remediation
// بدون action        : تطبيق المجموعة الضابطة → Results
// ---------------------------------------------------------------------
function doPost(e) {
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    lock.waitLock(20000); locked = true;
    var d = JSON.parse(e.postData.contents);
    var a = d.action || 'summary';

    if (a === 'attempt') logAttempt(d);
    else if (a === 'solo') { logSolo(d); logResult(d); }
    else if (a === 'remediation') logRemediation(d);
    else logResult(d);

    return out({result: 'success'});
  } catch (err) {
    return out({result: 'error', error: String(err)});
  } finally {
    if (locked) lock.releaseLock();
  }
}

function logResult(d) {
  var total = num(d.totalQuestions, 25) || 25, score = num(d.score, 0);
  getSheet('Results').appendRow([
    new Date(), d.groupType || 'Unspecified', d.studentName || 'Anonymous', d.studentClass || 'N/A',
    score, total, (score / total * 100).toFixed(2) + '%',
    d.xp !== undefined ? d.xp : '', d.bestStreak !== undefined ? d.bestStreak : '',
    d.hintsUsed !== undefined ? d.hintsUsed : '', d.answers ? JSON.stringify(d.answers) : ''
  ]);
}

function logAttempt(d) {
  getSheet('Attempts_Log').appendRow([
    new Date(), d.sessionId || '', d.groupType || '', d.studentName || '', d.studentClass || '',
    num(d.questionId, ''), d.phase || '', d.outcome || '', num(d.attemptNo, 1),
    d.chosenText || '', d.chosenPos || '', flag(d.isCorrect), num(d.timeSec, ''), flag(d.hintUsed), flag(d.review)
  ]);
}

function logSolo(d) {
  var total = num(d.totalQuestions, 25) || 25, score = num(d.score, 0), m = d.mastery || {};
  var row = [
    new Date(), d.sessionId || '', d.groupType || '', d.studentName || '', d.studentClass || '',
    score, total, (score / total * 100).toFixed(2) + '%',
    num(d.xp, 0), num(d.bestStreak, 0), num(d.hintsUsed, 0),
    (d.badges || []).join('، ')
  ];
  OUTCOMES.forEach(function (o) { row.push(m[o] !== undefined ? num(m[o], '') : ''); });
  row.push((d.plan || []).join('، '), num(d.durationSec, ''), num(d.totalAttempts, ''));
  getSheet('Solo_Attempts').appendRow(row);
}

function logRemediation(d) {
  (d.items || []).forEach(function (it) {
    getSheet('Remediation').appendRow([
      new Date(), d.sessionId || '', d.groupType || '', d.studentName || '', d.studentClass || '',
      it.outcome || '', num(it.before, ''), num(it.after, ''), it.status || ''
    ]);
  });
}

// ---------------------------------------------------------------------
// تحليل الأسئلة: يُحدَّث عند فتح لوحة المعلمة
// يعتمد على المحاولة الأولى فقط (رقم المحاولة 1 وبدون مراجعة)
// ---------------------------------------------------------------------
function refreshAnalytics() {
  var vals = getSheet('Attempts_Log').getDataRange().getValues().slice(1);
  var qs = {};
  vals.forEach(function (r) {
    if (num(r[8], 1) !== 1 || Number(r[14]) === 1) return;
    var q = num(r[5], 0); if (!q) return;
    var s = qs[q] || (qs[q] = {id: q, phase: '', outcome: '', n: 0, ok: 0, time: 0, tn: 0, wrong: {}});
    s.phase = r[6] || s.phase; s.outcome = r[7] || s.outcome; s.n++;
    if (Number(r[11]) === 1) s.ok++;
    else { var w = String(r[9]); s.wrong[w] = (s.wrong[w] || 0) + 1; }
    if (r[12] !== '' && !isNaN(Number(r[12]))) { s.time += Number(r[12]); s.tn++; }
  });

  var now = new Date(), result = [];
  Object.keys(qs).map(Number).sort(function (a, b) { return a - b; }).forEach(function (k) {
    var s = qs[k], p = s.n ? s.ok / s.n : 0, top = '', topN = 0;
    Object.keys(s.wrong).forEach(function (w) { if (s.wrong[w] > topN) { top = w; topN = s.wrong[w]; } });
    result.push({
      id: s.id, phase: s.phase, outcome: s.outcome, n: s.n, ok: s.ok,
      p: Math.round(p * 1000) / 1000,
      level: p >= 0.8 ? 'سهل' : p >= 0.5 ? 'متوسط' : 'صعب',
      topWrong: top, topWrongN: topN,
      avgTime: s.tn ? Math.round(s.time / s.tn * 10) / 10 : ''
    });
  });

  var sh = getSheet('Questions_Analytics');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, SHEETS.Questions_Analytics.length).clearContent();
  if (result.length) {
    sh.getRange(2, 1, result.length, SHEETS.Questions_Analytics.length).setValues(result.map(function (r) {
      return [r.id, r.phase, r.outcome, r.n, r.ok, r.p, r.level, r.topWrong, r.topWrongN, r.avgTime, now];
    }));
  }
  return result;
}

// ---------------------------------------------------------------------
// لوحة المعلمة
// ---------------------------------------------------------------------
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action !== 'results') return out({result: 'ok'});

  if (String(p.pin) !== TEACHER_PIN) {
    Utilities.sleep(1500); // إبطاء محاولات التخمين
    return out({result: 'denied'});
  }

  var values = getSheet('Results').getDataRange().getValues();
  if (values.length && !(values[0][0] instanceof Date)) values = values.slice(1); // تخطي العناوين
  var rows = values.map(function (r) {
    var answers = null;
    try { answers = r[10] ? JSON.parse(r[10]) : null; } catch (x) {}
    return {
      time: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      group: String(r[1]), name: String(r[2]), cls: String(r[3]),
      score: Number(r[4]) || 0, total: Number(r[5]) || 25, pct: String(r[6]),
      xp: r[7], streak: r[8], hints: r[9], answers: answers
    };
  });

  var solo = getSheet('Solo_Attempts').getDataRange().getValues().slice(1).map(function (r) {
    var m = {};
    OUTCOMES.forEach(function (o, i) { m[o] = r[12 + i] === '' ? null : Number(r[12 + i]); });
    return {
      time: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      session: r[1], group: String(r[2]), name: String(r[3]), cls: String(r[4]),
      score: Number(r[5]) || 0, badges: String(r[11]), mastery: m, plan: String(r[18]),
      duration: r[19], attempts: r[20]
    };
  });

  return out({result: 'ok', rows: rows, solo: solo, analytics: refreshAnalytics()});
}
