/**
 * سوق الأمان — ربط اللعبة بـ Google Sheets (المجموعة التجريبية + المجموعة الضابطة)
 * الصقي هذا الملف كاملًا في Extensions ← Apps Script، ثم Deploy ← New deployment ← Web app
 * Execute as: Me — Who has access: Anyone
 * شغّلي الدالة setupSheets مرة واحدة لإنشاء الأوراق تلقائيًا.
 * الرقم السري للوحة المعلمة لا يُكتب في هذا الملف: Project Settings ← Script properties ← TEACHER_PIN
 * (8 خانات على الأقل، والأفضل 12 أرقامًا وحروفًا). الإصدار 2 (حوكمة 22 ديسمبر 2026).
 */
var API_VERSION = 2;
var GROUP_NAME = 'Control Group (ضابطة)';
var CLASSES = ['ثالث 3', 'ثالث 5', 'ثالث 6'];
var MASTERY_AT = 80;               // حد إتقان الناتج %

var OUTCOMES = {
  O1: ['التعرف على النماذج الأساسية للتجارة الإلكترونية', '100 - 101'],
  O2: ['استخدام المتجر الإلكتروني للتسوق عبر الإنترنت وتقييم التجربة', '102 - 107'],
  O3: ['إنشاء حساب في متجر إلكتروني وإدارة الشحن', '120 - 123'],
  O4: ['الدفع بأمان عبر الإنترنت واختيار الوسائل المناسبة', '113 - 116'],
  O5: ['الكشف عن عمليات الاحتيال عبر الإنترنت والوقاية منها', '116 ، 119'],
  O6: ['التعرف على إشارات الثقة عند التسوق عبر الإنترنت', '116 - 118']
};
// رقم السؤال: [المحطة، الناتج، الصفحة، نص مختصر]
var QMETA = {"1":["بوابة المحققة","O1","ص99","تقول لمى: «سمعت أن التجارة الإلكترونية تعني بيع المنتجات المادية فقط»."],"2":["بوابة المحققة","O2","ص100","ريم تريد شراء حقيبة من متجر إلكتروني، لكنها قلقة. أيّ مما يلي يُعدّ من"],"3":["بوابة المحققة","O1","ص101","متجر صغير يخزّن منتجاته الأكثر طلبًا في مخازن أمازون، وأمازون تغلّفها "],"4":["ملف المتجر","O1","ص101","سارة باعت دراجتها المستعملة لمستهلكة أخرى عبر موقع للمزادات على الإنتر"],"5":["ملف المتجر","O1","ص101","مصنع ملابس يبيع منتجاته مباشرة للمستهلكين عبر موقعه الإلكتروني. أي نمو"],"6":["ملف المتجر","O1","ص100–101","شركة تتبادل مع شركة أخرى أدلة المنتجات والمنتجات نفسها عبر منصة إلكترو"],"7":["تحقيق السوق","O1","ص102","منصة متخصصة تستخدمها شركة جنرال إلكتريك (GE) لعرض البضائع والخدمات الم"],"8":["تحقيق السوق","O2","ص102","أيّ مما يلي مثال على السلع الافتراضية (Virtual goods) كما ورد في الكتا"],"9":["تحقيق السوق","O2","ص100","متجر إلكتروني يرغب في التوسع خارج مدينته. أيّ ميزة للتجارة الإلكترونية"],"10":["تجربة التسوق","O2","ص106","في متجر My giftshop اخترتِ الدبابيس. ما الترتيب الصحيح للخطوات حتى يظه"],"11":["تجربة التسوق","O2","ص107","في صفحة المتجر ظهر سعر الدبابيس هكذا: 4,99 مشطوبًا ثم 3,99. ماذا يعني "],"12":["تجربة التسوق","O3","ص120","تريد نورة إضافة عنوانها في المتجر لإرسال المنتج إليه. ما الخطوات الصحي"],"13":["تجربة التسوق","O3","ص122–123","وصلتِ إلى صفحة إتمام الطلب وتريدين الدفع عند استلام المنتج. ما الإجراء"],"14":["تجربة التسوق","O3","ص123","أنهت هدى طلبها من المتجر على جهاز مشترك في مركز مصادر التعلم. ما التصر"],"15":["مختبر الدفع","O4","ص112","شركة ترسل أوامر الشراء والفواتير وتأكيدات الدفع إلكترونيًا إلى شركة أخ"],"16":["مختبر الدفع","O4","ص113","منظومة دفع وطنية في المملكة العربية السعودية تدعم عمليات الدفع عبر نقا"],"17":["مختبر الدفع","O4","ص113","لمست ليان هاتفها بجهاز الدفع في المتجر فتمت العملية دون إدخال البطاقة."],"18":["مختبر الدفع","O4","ص115","تريد أم خالد طريقة دفع تُدخل فيها بيانات بطاقتها مرة واحدة فقط وتحافظ "],"19":["مختبر الدفع","O4","ص114–115","أي عبارة صحيحة عن أبل باي (Apple Pay)؟"],"20":["قلعة الأمان","O6","ص116","قبل إدخال بيانات بطاقتها، لاحظت ريما رابطين لنفس المتجر: http://shop.c"],"21":["قلعة الأمان","O6","ص118","ظهر في صفحة الدفع شعار «Verified by Visa». ماذا يعني هذا الشعار؟"],"22":["قلعة الأمان","O6","ص118","عُرض ختم «نورتون سيل» (Norton Seal) على متجر. متى يمكن عرض هذا الختم؟"],"23":["كشف الاحتيال","O5","ص119","وصل لجود إعلان لمتجر عنوانه: www.brand-sale.bargain يبيع ساعات أصلية ب"],"24":["كشف الاحتيال","O5","ص119","متجر إلكتروني لا يعرض للتواصل إلا نموذج اتصال وبريدًا على ياهو أو جي م"],"25":["كشف الاحتيال","O5","ص116، 119","وصلت رسالة بريد تقول: «أرسلي رقم بطاقتك وكلمة المرور لتأكيد طلبك من مت"]};

var SHEETS = {
  Student_File: ['التوقيت', 'رمز الجلسة', 'اسم الطالبة', 'الفصل', 'المجموعة', 'رقم السؤال', 'المحطة', 'الناتج', 'الصفحة',
    'الخيار النهائي', 'الصحة', 'الزمن (ث)', 'عدد المحاولات', 'الإجابات', 'الإتقان', 'أولى صحيحة', 'نهائية صحيحة', 'الخيارات الخاطئة'],
  Students: ['التوقيت', 'رمز الجلسة', 'اسم الطالبة', 'الفصل', 'المجموعة', 'الدرجة من 25', 'صحيحة من الأولى', 'صحيحة من الثانية',
    'خاطئة', 'النسبة %', 'التحصيل %', 'المدة (ث)', 'O1', 'O2', 'O3', 'O4', 'O5', 'O6'],
  Questions_Analytics: ['رقم السؤال', 'المحطة', 'الناتج', 'الصفحة', 'نص السؤال', 'عدد الطالبات', 'صحيحة من الأولى %',
    'صحيحة نهائيًا %', 'مؤشر الصعوبة', 'مستوى الصعوبة', 'متوسط المحاولات', 'متوسط الزمن (ث)', 'أكثر خيار خاطئ', 'مرات اختياره', 'نسبة الإتقان %'],
  Outcomes_Analytics: ['الناتج', 'اسم الناتج', 'صفحات الكتاب', 'الأسئلة التي تقيسه', 'ثالث 3 %', 'ثالث 5 %', 'ثالث 6 %', 'الكل %', 'التحقق'],
  Results: ['التوقيت', 'المجموعة', 'اسم الطالبة', 'الفصل', 'الدرجة', 'من', 'النسبة']   // المجموعة الضابطة
};
var SF = { ts: 0, sid: 1, name: 2, cls: 3, grp: 4, qid: 5, phase: 6, out: 7, page: 8, choice: 9, res: 10, time: 11, att: 12, ans: 13, mas: 14, first: 15, fin: 16, wrong: 17 };

/* ---------- أدوات ---------- */
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function clean_(v, n) {
  var s = String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n || 120);
  return /^[=+\-@]/.test(s) ? "'" + s : s;       // حماية من حقن المعادلات
}
function firstName_(v) { return clean_(String(v == null ? '' : v).replace(/\s+/g, ' ').trim().split(' ')[0], 20); }   // الاسم الأول فقط
function validClass_(v) { return CLASSES.indexOf(String(v)) >= 0; }
function validSid_(v) { return /^[a-z0-9]{6,40}$/i.test(String(v || '')); }
function num_(v, lo, hi) { v = Number(v); return isNaN(v) ? lo : Math.max(lo, Math.min(hi, v)); }
function round1_(x) { return Math.round(x * 10) / 10; }

/* ---------- الأوراق ---------- */
function getSheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(name), head = SHEETS[name];
  if (sh) {
    var first = sh.getLastRow() ? sh.getRange(1, 1, 1, head.length).getValues()[0].join('|') : '';
    if (first === head.join('|')) return sh;
    if (sh.getLastRow() > 0 && name !== 'Results') { sh.setName('_قديمة_' + name + '_' + new Date().getTime()); sh = null; }
    else if (sh.getLastRow() === 0) { sh.appendRow(head); sh.getRange(1, 1, 1, head.length).setFontWeight('bold'); sh.setFrozenRows(1); return sh; }
    else return sh;       // Results قديمة: تبقى كما هي
  }
  sh = ss.insertSheet(name);
  sh.appendRow(head); sh.getRange(1, 1, 1, head.length).setFontWeight('bold'); sh.setFrozenRows(1);
  try { sh.setRightToLeft(true); } catch (e) {}
  return sh;
}
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // الأوراق القديمة من النسخ السابقة: تُعاد تسميتها ولا تُحذف
  ['Attempts_Log', 'Solo_Attempts', 'Remediation'].forEach(function (n) {
    var o = ss.getSheetByName(n); if (o) o.setName('_قديمة_' + n + '_' + new Date().getTime());
  });
  Object.keys(SHEETS).forEach(getSheet_);
  var d = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1');
  if (d && d.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(d);
  refreshAnalytics_();
}
/** تحذف بيانات الطالبات التجريبية وتُبقي العناوين (شغّليها يدويًا قبل بدء التطبيق الفعلي). */
function clearAllData() {
  ['Student_File', 'Students', 'Questions_Analytics', 'Outcomes_Analytics', 'Results'].forEach(function (n) {
    var sh = getSheet_(n); if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, SHEETS[n].length).clearContent();
  });
}

/* ---------- الاستقبال ---------- */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var d = JSON.parse(e.postData.contents);
    if (d.action === 'login') return json_(login_(String(d.pin || '')));
    if (d.action === 'logout') { CacheService.getScriptCache().remove('t_' + d.token); return json_({ result: 'ok' }); }
    if (d.action === 'results') return json_(authed_(d.token) ? results_() : { result: 'denied' });
    // كتابة إجابات الطالبات: تُقبل فقط بفصل من فصول الضابطة ورمز جلسة صالح واسم أول
    if ((d.action === 'answer' || d.action === 'finish') && validClass_(d.studentClass) && validSid_(d.sessionId) && firstName_(d.studentName).length >= 2) {
      d.studentName = firstName_(d.studentName); d.groupType = GROUP_NAME;
      if (d.action === 'answer') saveAnswer_(d); else saveFinish_(d);
      return json_({ result: 'success' });
    }
    return json_({ result: 'rejected' });
  } catch (err) {
    return json_({ result: 'error' });                 // لا تُعاد تفاصيل الخطأ للعميل
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* مسار الكتابة القديم بلا action (ورقة Results) أُلغي في الإصدار 2؛ تبقى الورقة للقراءة فقط. */

/** صف واحد لكل (طالبة، سؤال): يُحدَّث إن وصل مرة ثانية، فلا يتكرر. */
function saveAnswer_(d) {
  var qid = num_(d.id, 1, 25), meta = QMETA[qid];
  if (!meta || !d.sessionId || !d.attempts || !d.attempts.length) return;
  var sh = getSheet_('Student_File'), n = sh.getLastRow();
  var sid = clean_(d.sessionId, 40), at = d.attempts.slice(0, 2);
  var last = at[at.length - 1], first = !!(at[0] && at[0].ok), fin = !!last.ok;
  var wrong = at.filter(function (a) { return !a.ok; }).map(function (a) { return clean_(a.text, 160); }).join(' || ');
  var row = [new Date(), sid, clean_(d.studentName, 60), clean_(d.studentClass, 20), clean_(d.groupType, 40), qid, meta[0], meta[1], meta[2],
    clean_(last.text, 160), first ? 'صحيحة من الأولى' : fin ? 'صحيحة من الثانية' : 'خاطئة', round1_(num_(d.timeSec, 0, 3600)), at.length,
    at.map(function (a) { return clean_(a.pos, 3); }).join(' ← '), first ? 'متقن' : fin ? 'جزئي' : 'لم تتقن', first ? 1 : 0, fin ? 1 : 0, wrong];
  var hit = 0;
  if (n > 1) {
    var keys = sh.getRange(2, 2, n - 1, 5).getValues();      // sid .. qid
    for (var i = 0; i < keys.length; i++) if (keys[i][0] === sid && Number(keys[i][4]) === qid) { hit = i + 2; break; }
  }
  if (hit) sh.getRange(hit, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
}

function saveFinish_(d) {
  if (!d.sessionId) return;
  // تعويض أي سؤال لم يصل (انقطاع الشبكة) من الحمولة الكاملة
  (d.answers || []).slice(0, 25).forEach(function (a) {
    saveAnswer_({ id: a.id, sessionId: d.sessionId, studentName: d.studentName, studentClass: d.studentClass, groupType: d.groupType, attempts: a.attempts, timeSec: a.timeSec });
  });
  var sh = getSheet_('Students'), n = sh.getLastRow(), sid = clean_(d.sessionId, 40);
  var first = num_(d.firstCorrect, 0, 25), second = num_(d.secondCorrect, 0, 25), wrong = num_(d.wrong, 0, 25), score = first + second * 0.5, m = d.mastery || {};
  var row = [new Date(), sid, clean_(d.studentName, 60), clean_(d.studentClass, 20), clean_(d.groupType, 40), score, first, second, wrong,
    round1_(score / 25 * 100), round1_((first + second) / 25 * 100), num_(d.durationSec, 0, 86400)]
    .concat(['O1', 'O2', 'O3', 'O4', 'O5', 'O6'].map(function (o) { return m[o] == null ? '' : num_(m[o], 0, 100); }));
  var hit = 0;
  if (n > 1) { var ids = sh.getRange(2, 2, n - 1, 1).getValues(); for (var i = 0; i < ids.length; i++) if (ids[i][0] === sid) { hit = i + 2; break; } }
  if (hit) sh.getRange(hit, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  refreshAnalytics_();
}

/* ---------- التحليل ---------- */
function readAll_(name) {
  var sh = getSheet_(name), n = sh.getLastRow();
  return n > 1 ? sh.getRange(2, 1, n - 1, SHEETS[name].length).getValues() : [];
}
function iso_(v) { try { return v ? new Date(v).toISOString() : ''; } catch (e) { return String(v); } }

function compute_() {
  var rows = readAll_('Student_File'), byQ = {}, byO = {};
  rows.forEach(function (r) {
    var q = Number(r[SF.qid]); (byQ[q] = byQ[q] || []).push(r);
    var o = r[SF.out]; (byO[o] = byO[o] || []).push(r);
  });
  var analytics = [];
  Object.keys(QMETA).forEach(function (k) {
    var q = Number(k), m = QMETA[k], R = byQ[q] || [], n = R.length, cnt = {}, top = '', topN = 0;
    R.forEach(function (r) { String(r[SF.wrong] || '').split(' || ').forEach(function (t) { if (t) cnt[t] = (cnt[t] || 0) + 1; }); });
    Object.keys(cnt).forEach(function (t) { if (cnt[t] > topN) { top = t; topN = cnt[t]; } });
    var f = n ? R.filter(function (r) { return r[SF.first] == 1; }).length / n * 100 : 0;
    var fn = n ? R.filter(function (r) { return r[SF.fin] == 1; }).length / n * 100 : 0;
    var ms = n ? R.reduce(function (s, r) { return s + (r[SF.mas] === 'متقن' ? 1 : r[SF.mas] === 'جزئي' ? 0.5 : 0); }, 0) / n * 100 : 0;
    var diff = n ? 100 - f : '';
    analytics.push({
      qid: q, phase: m[0], outcome: m[1], page: m[2], text: m[3], n: n, firstPct: round1_(f), finalPct: round1_(fn), diff: diff === '' ? '' : round1_(diff),
      level: !n ? '' : diff >= 50 ? 'صعب' : diff >= 25 ? 'متوسط' : 'سهل',
      avgAtt: n ? round1_(R.reduce(function (s, r) { return s + Number(r[SF.att]); }, 0) / n) : '',
      avgSec: n ? round1_(R.reduce(function (s, r) { return s + Number(r[SF.time]); }, 0) / n) : '',
      topWrong: top, topWrongN: topN, masteryPct: round1_(ms)
    });
  });
  analytics.sort(function (a, b) { return (b.n ? b.diff : -1) - (a.n ? a.diff : -1) || a.qid - b.qid; });   // الأصعب أولًا

  var outcomes = Object.keys(OUTCOMES).map(function (o) {
    var R = byO[o] || [], qs = Object.keys(QMETA).filter(function (k) { return QMETA[k][1] === o; }).map(Number);
    function pct(list) { return list.length ? Math.round(list.filter(function (r) { return r[SF.first] == 1; }).length / list.length * 100) : null; }
    var per = CLASSES.map(function (c) { return pct(R.filter(function (r) { return r[SF.cls] === c; })); }), all = pct(R);
    return { code: o, name: OUTCOMES[o][0], pages: OUTCOMES[o][1], qs: qs, byClass: per, all: all,
      status: all === null ? '' : all >= MASTERY_AT ? 'متحقق' : all >= 60 ? 'يقترب من التحقق' : 'لم يتحقق' };
  });
  return { analytics: analytics, outcomes: outcomes };
}

function writeTable_(name, list) {
  var sh = getSheet_(name), w = SHEETS[name].length;
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, w).clearContent();
  if (list.length) sh.getRange(2, 1, list.length, w).setValues(list);
}
function refreshAnalytics_() {
  var c = compute_();
  writeTable_('Questions_Analytics', c.analytics.map(function (a) {
    return [a.qid, a.phase, a.outcome, a.page, a.text, a.n, a.n ? a.firstPct : '', a.n ? a.finalPct : '', a.diff, a.level, a.avgAtt, a.avgSec, a.topWrong, a.topWrongN || '', a.n ? a.masteryPct : ''];
  }));
  writeTable_('Outcomes_Analytics', c.outcomes.map(function (o) {
    return [o.code, o.name, o.pages, o.qs.join('، ')].concat(o.byClass.map(function (v) { return v === null ? '' : v; })).concat([o.all === null ? '' : o.all, o.status]);
  }));
}
/** إن غيّرتِ بيانات الأوراق يدويًا، شغّليها لتحديث ورقتي التحليل. */
function refreshNow() { refreshAnalytics_(); }

/* ---------- لوحة المعلمة ---------- */
function doGet(e) {
  // لا تُقرأ البيانات عبر GET (حتى لا يمر الرقم في عنوان URL). القراءة عبر POST برمز جلسة.
  return json_({ result: 'ok', service: 'souq-alaman', v: API_VERSION });
}

function login_(pin) {
  var c = CacheService.getScriptCache(), fails = +(c.get('fails') || 0);
  if (fails >= 5) return { result: 'locked' };
  var real = PropertiesService.getScriptProperties().getProperty('TEACHER_PIN');
  if (!real || real.length < 8) return { result: 'nopin' };
  if (pin !== real) { c.put('fails', String(fails + 1), 900); return { result: 'denied' }; }
  c.remove('fails');
  var t = Utilities.getUuid(); c.put('t_' + t, '1', 3600); return { result: 'ok', token: t };
}
function authed_(t) { return !!t && CacheService.getScriptCache().get('t_' + t) === '1'; }

function results_() {
  var c = compute_();
  var students = readAll_('Students').map(function (r) {
    return { time: iso_(r[0]), sid: r[1], name: r[2], cls: r[3], group: r[4], score: r[5], first: r[6], second: r[7], wrong: r[8], pct: r[9], achv: r[10], sec: r[11],
      mastery: { O1: r[12], O2: r[13], O3: r[14], O4: r[15], O5: r[16], O6: r[17] } };
  });
  var answers = readAll_('Student_File').map(function (r) {
    return { sid: r[SF.sid], name: r[SF.name], cls: r[SF.cls], qid: r[SF.qid], outcome: r[SF.out], res: r[SF.res], sec: r[SF.time], att: r[SF.att],
      ans: r[SF.ans], mas: r[SF.mas], first: r[SF.first], fin: r[SF.fin] };
  });
  var control = readAll_('Results').map(function (r) { return { time: iso_(r[0]), group: r[1], name: r[2], cls: r[3], score: r[4], total: r[5], pct: r[6] }; });
  return { result: 'ok', students: students, answers: answers, analytics: c.analytics, outcomes: c.outcomes, control: control };
}
