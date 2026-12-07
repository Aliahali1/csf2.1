// Google Apps Script — استقبال النتائج (doPost) + لوحة المعلمة (doGet)
// الرقم السري محفوظ هنا فقط، ولا يظهر في كود GitHub العام.
var TEACHER_PIN = '2323';

function doPost(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    var data = JSON.parse(e.postData.contents);

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['التوقيت','المجموعة','اسم الطالبة','الفصل','الدرجة','الإجمالي','النسبة','النقاط (XP)','أطول تتابع','التلميحات','تفاصيل الإجابات']);
    }

    var total = Number(data.totalQuestions) || 25;
    var score = Number(data.score) || 0;

    sheet.appendRow([
      new Date(),
      data.groupType || 'Unspecified',
      data.studentName || 'Anonymous',
      data.studentClass || 'N/A',
      score,
      total,
      (score / total * 100).toFixed(2) + '%',
      data.xp !== undefined ? data.xp : '',
      data.bestStreak !== undefined ? data.bestStreak : '',
      data.hintsUsed !== undefined ? data.hintsUsed : '',
      data.answers ? JSON.stringify(data.answers) : ''
    ]);
    return out({result: 'success'});
  } catch (err) {
    return out({result: 'error', error: err.toString()});
  }
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action !== 'results') return out({result: 'ok'});

  if (String(p.pin) !== TEACHER_PIN) {
    Utilities.sleep(1500); // إبطاء محاولات التخمين
    return out({result: 'denied'});
  }

  var values = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getDataRange().getValues();
  if (values.length && !(values[0][0] instanceof Date)) values = values.slice(1); // تخطي صف العناوين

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
  return out({result: 'ok', rows: rows});
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
