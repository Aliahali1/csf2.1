// =====================================================================
// Google Apps Script — سوق الأمان
// يستقبل بيانات اللعبة (doPost) ويخدم لوحة المعلمة (doGet).
// الأوراق تُنشأ تلقائيًا عند أول استخدام.
// الرقم السري محفوظ هنا فقط، ولا يظهر في كود GitHub العام.
// =====================================================================
var TEACHER_PIN = '2323';
var OUTCOMES = ['O1','O2','O3','O4','O5','O6'];

// تعريف الأوراق: كل عمود [مفتاح، عنوان]. لإضافة ورقة أو عمود عدّلي هذا الجدول فقط.
var SHEETS = {
  Results: [
    ['time','التوقيت'],['group','المجموعة'],['name','اسم الطالبة'],['cls','الفصل'],['score','الدرجة (أولى صحيحة)'],
    ['total','الإجمالي'],['pct','النسبة'],['xp','النقاط (XP)'],['streak','أطول تتابع'],['hints','التلميحات'],['answers','تفاصيل الإجابات']
  ],
  Attempts_Log: [
    ['time','التوقيت'],['session','رقم الجلسة'],['group','المجموعة'],['name','اسم الطالبة'],['cls','الفصل'],
    ['qid','رقم السؤال'],['phase','المرحلة'],['outcome','الناتج'],['page','الصفحة'],['attempt','رقم المحاولة'],
    ['chosen','الخيار المختار'],['pos','موضع الخيار'],['correct','صحيحة (1/0)'],['sec','الزمن (ث)'],['hint','تلميح (1/0)'],['ack','فهمت (1/0)']
  ],
  Solo_Attempts: [
    ['time','التوقيت'],['session','رقم الجلسة'],['group','المجموعة'],['name','اسم الطالبة'],['cls','الفصل'],
    ['stations','المحطات المنجزة'],['first','أولى صحيحة'],['achv','التحصيل %'],['score','الدرجة'],['pct','النسبة %'],
    ['xp','النقاط (XP)'],['streak','أطول تتابع'],['hints','التلميحات'],['badges','الأوسمة'],
    ['O1','إتقان O1 %'],['O2','إتقان O2 %'],['O3','إتقان O3 %'],['O4','إتقان O4 %'],['O5','إتقان O5 %'],['O6','إتقان O6 %'],
    ['plan','الخطة العلاجية (أضعف النواتج)'],['duration','مدة اللعب (ث)'],['attempts','عدد المحاولات']
  ],
  Remediation: [
    ['time','التوقيت'],['session','رقم الجلسة'],['group','المجموعة'],['name','اسم الطالبة'],['cls','الفصل'],
    ['outcome','الناتج'],['before','الإتقان قبل %'],['after','الإتقان بعد %'],['status','حالة العلاج']
  ],
  Questions_Analytics: [
    ['qid','المحطة (رقم السؤال)'],['phase','المرحلة'],['outcome','الناتج'],['page','الصفحة'],['n','الطالبات'],['ok','صحيحة أولى'],
    ['p','نسبة الصحيحة أولى'],['level','التصنيف'],['ackPct','استخدام التغذية %'],['avgSec','متوسط الزمن (ث)'],
    ['topWrong','المشتت الأكثر اختيارًا'],['topWrongN','تكراره'],['updated','آخر تحديث']
  ]
};

// ---------------------------------------------------------------------
// أدوات الأوراق
// ---------------------------------------------------------------------
function headers(name) { return SHEETS[name].map(function (c) { return c[1]; }); }
function keys(name) { return SHEETS[name].map(function (c) { return c[0]; }); }
function colOf(name, key) { return keys(name).indexOf(key) + 1; }

function stamp() { return Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyyMMdd-HHmm'); }

function getSheet(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh && name === 'Results') {
    // ورقة واحدة قديمة فيها بيانات الإصدار الأول: نعيد تسميتها بدل إنشاء ورقة جديدة
    var all = ss.getSheets();
    if (all.length === 1 && all[0].getLastRow() > 0) { all[0].setName('Results'); sh = all[0]; }
  }
  // ورقة بعناوين قديمة (نسخة سابقة من الكود): نحفظها باسم جديد ونبدأ ورقة نظيفة
  if (sh && name !== 'Results' && sh.getLastRow() > 0) {
    var first = sh.getRange(1, 1, 1, SHEETS[name].length).getValues()[0].join('|');
    if (first !== headers(name).join('|')) { sh.setName(name + '_قديمة_' + stamp()); sh = null; }
  }
  if (!sh) {
    sh = ss.insertSheet(name);
    try { sh.setRightToLeft(true); } catch (x) {}
    var def = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1');
    if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers(name));
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, SHEETS[name].length).setFontWeight('bold');
  }
  return sh;
}

// شغّليها مرة واحدة يدويًا لتظهر كل الأوراق فورًا (اختياري)
function setupSheets() { Object.keys(SHEETS).forEach(getSheet); }

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function num(v, d) { var n = Number(v); return (v === '' || v === null || v === undefined || isNaN(n)) ? d : n; }
function flag(v) { return v ? 1 : 0; }
function append(name, obj) {
  getSheet(name).appendRow(keys(name).map(function (k) { return obj[k] === undefined ? '' : obj[k]; }));
}

// ---------------------------------------------------------------------
// الاستقبال
// attempt     : كل ضغطة على خيار           → Attempts_Log
// ack         : فتحت بطاقة «فهمت»           → تحديث عمود «فهمت» في Attempts_Log
// solo        : نهاية اللعبة               → Solo_Attempts + Results
// remediation : بعد أسئلة التحقق           → Remediation
// بدون action : تطبيق المجموعة الضابطة      → Results
// ---------------------------------------------------------------------
function doPost(e) {
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    lock.waitLock(20000); locked = true;
    var d = JSON.parse(e.postData.contents);
    var a = d.action || 'summary';

    if (a === 'attempt') logAttempt(d);
    else if (a === 'ack') logAck(d);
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
  append('Results', {
    time: new Date(), group: d.groupType || 'Unspecified', name: d.studentName || 'Anonymous', cls: d.studentClass || 'N/A',
    score: score, total: total, pct: (score / total * 100).toFixed(2) + '%',
    xp: d.xp, streak: d.bestStreak, hints: d.hintsUsed, answers: d.answers ? JSON.stringify(d.answers) : ''
  });
}

function logAttempt(d) {
  append('Attempts_Log', {
    time: new Date(), session: d.sessionId || '', group: d.groupType || '', name: d.studentName || '', cls: d.studentClass || '',
    qid: num(d.questionId, ''), phase: d.phase || '', outcome: d.outcome || '', page: d.page || '', attempt: num(d.attemptNo, 1),
    chosen: d.chosenText || '', pos: d.chosenPos || '', correct: flag(d.isCorrect), sec: num(d.timeSec, ''), hint: flag(d.hintUsed), ack: 0
  });
}

// يضع 1 في عمود «فهمت» لآخر محاولة مطابقة (الجلسة + السؤال + رقم المحاولة)
function logAck(d) {
  var sh = getSheet('Attempts_Log'), vals = sh.getDataRange().getValues();
  var iS = keys('Attempts_Log').indexOf('session'), iQ = keys('Attempts_Log').indexOf('qid'), iA = keys('Attempts_Log').indexOf('attempt');
  for (var r = vals.length - 1; r >= 1; r--) {
    if (String(vals[r][iS]) === String(d.sessionId) && Number(vals[r][iQ]) === Number(d.questionId) && Number(vals[r][iA]) === Number(d.attemptNo)) {
      sh.getRange(r + 1, colOf('Attempts_Log', 'ack')).setValue(1);
      return;
    }
  }
}

function logSolo(d) {
  var total = num(d.totalQuestions, 25) || 25, m = d.mastery || {};
  var weighted = num(d.weightedScore, num(d.score, 0));
  var row = {
    time: new Date(), session: d.sessionId || '', group: d.groupType || '', name: d.studentName || '', cls: d.studentClass || '',
    stations: num(d.stations, ''), first: num(d.firstCorrect, num(d.score, 0)), achv: num(d.achievementPct, ''),
    score: weighted, pct: Math.round(weighted / total * 1000) / 10,
    xp: num(d.xp, 0), streak: num(d.bestStreak, 0), hints: num(d.hintsUsed, 0), badges: (d.badges || []).join('، '),
    plan: (d.plan || []).join('، '), duration: num(d.durationSec, ''), attempts: num(d.totalAttempts, '')
  };
  OUTCOMES.forEach(function (o) { row[o] = m[o] !== undefined ? num(m[o], '') : ''; });
  append('Solo_Attempts', row);
}

function logRemediation(d) {
  (d.items || []).forEach(function (it) {
    append('Remediation', {
      time: new Date(), session: d.sessionId || '', group: d.groupType || '', name: d.studentName || '', cls: d.studentClass || '',
      outcome: it.outcome || '', before: num(it.before, ''), after: num(it.after, ''), status: it.status || ''
    });
  });
}

// ---------------------------------------------------------------------
// تحليل الأسئلة (مرتب من الأصعب): يُحدَّث عند فتح لوحة المعلمة
// يعتمد على المحاولة الأولى. «استخدام التغذية» = نسبة من فتحن بطاقة «فهمت» في السؤال.
// ---------------------------------------------------------------------
function refreshAnalytics() {
  var K = keys('Attempts_Log'), ix = {}; K.forEach(function (k, i) { ix[k] = i; });
  var vals = getSheet('Attempts_Log').getDataRange().getValues().slice(1);
  var qs = {};
  vals.forEach(function (r) {
    var q = num(r[ix.qid], 0); if (!q) return;
    var s = qs[q] || (qs[q] = {id: q, phase: '', outcome: '', page: '', n: 0, ok: 0, time: 0, tn: 0, wrong: {}, acks: {}});
    if (Number(r[ix.ack]) === 1) s.acks[String(r[ix.session])] = true;
    if (num(r[ix.attempt], 1) !== 1) return;
    s.phase = r[ix.phase] || s.phase; s.outcome = r[ix.outcome] || s.outcome; s.page = r[ix.page] || s.page; s.n++;
    if (Number(r[ix.correct]) === 1) s.ok++;
    else { var w = String(r[ix.chosen]); s.wrong[w] = (s.wrong[w] || 0) + 1; }
    if (r[ix.sec] !== '' && !isNaN(Number(r[ix.sec]))) { s.time += Number(r[ix.sec]); s.tn++; }
  });

  var now = new Date(), list = [];
  Object.keys(qs).forEach(function (k) {
    var s = qs[k]; if (!s.n) return;
    var p = s.ok / s.n, top = '', topN = 0;
    Object.keys(s.wrong).forEach(function (w) { if (s.wrong[w] > topN) { top = w; topN = s.wrong[w]; } });
    list.push({
      qid: s.id, phase: s.phase, outcome: s.outcome, page: s.page, n: s.n, ok: s.ok,
      p: Math.round(p * 1000) / 1000, level: p >= 0.8 ? 'سهل' : p >= 0.5 ? 'متوسط' : 'صعب',
      ackPct: Math.round(Object.keys(s.acks).length / s.n * 1000) / 10,
      avgSec: s.tn ? Math.round(s.time / s.tn * 10) / 10 : '', topWrong: top, topWrongN: topN
    });
  });
  list.sort(function (a, b) { return a.p - b.p || a.qid - b.qid; }); // الأصعب أولًا

  var sh = getSheet('Questions_Analytics'), w = SHEETS.Questions_Analytics.length;
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, w).clearContent();
  if (list.length) {
    sh.getRange(2, 1, list.length, w).setValues(list.map(function (r) {
      r.updated = now;
      return keys('Questions_Analytics').map(function (k) { return r[k]; });
    }));
  }
  return list;
}

// ---------------------------------------------------------------------
// لوحة المعلمة
// ---------------------------------------------------------------------
function iso(v) { return v instanceof Date ? v.toISOString() : String(v); }

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action !== 'results') return out({result: 'ok'});

  if (String(p.pin) !== TEACHER_PIN) {
    Utilities.sleep(1500); // إبطاء محاولات التخمين
    return out({result: 'denied'});
  }

  var rk = keys('Results');
  var values = getSheet('Results').getDataRange().getValues();
  if (values.length && !(values[0][0] instanceof Date)) values = values.slice(1); // تخطي العناوين
  var rows = values.map(function (r) {
    var answers = null;
    try { answers = r[rk.indexOf('answers')] ? JSON.parse(r[rk.indexOf('answers')]) : null; } catch (x) {}
    return {
      time: iso(r[0]), group: String(r[1]), name: String(r[2]), cls: String(r[3]),
      score: Number(r[4]) || 0, total: Number(r[5]) || 25, pct: String(r[6]),
      xp: r[7], streak: r[8], hints: r[9], answers: answers
    };
  });

  var sk = keys('Solo_Attempts');
  var solo = getSheet('Solo_Attempts').getDataRange().getValues().slice(1).map(function (r) {
    var o = {}; sk.forEach(function (k, i) { o[k] = r[i]; });
    var m = {}; OUTCOMES.forEach(function (c) { m[c] = o[c] === '' ? null : Number(o[c]); });
    return {
      time: iso(o.time), session: o.session, group: String(o.group), name: String(o.name), cls: String(o.cls),
      stations: o.stations, first: o.first, achv: o.achv, score: o.score, pct: o.pct, xp: o.xp, streak: o.streak,
      hints: o.hints, badges: String(o.badges), mastery: m, plan: String(o.plan), duration: o.duration, attempts: o.attempts
    };
  });

  return out({result: 'ok', rows: rows, solo: solo, analytics: refreshAnalytics()});
}
