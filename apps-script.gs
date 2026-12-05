/**
 * جسر المزامنة بين تطبيق الجم و Google Sheet.
 *
 * التركيب مرة واحدة:
 *   1. افتح الشيت ← Extensions ← Apps Script
 *   2. امسح الموجود والصق هذا الملف كاملاً
 *   3. غيّر TOKEN لكلمة سر من اختيارك (حروف وأرقام بلا مسافات)
 *   4. Deploy ← New deployment ← Type: Web app
 *        Execute as:        Me
 *        Who has access:    Anyone
 *   5. انسخ رابط الـ Web app والصقه في تاب «إعدادات» بالتطبيق مع نفس كلمة السر
 *
 * ملاحظة أمان: الرابط + كلمة السر هما الحماية الوحيدة. لا تنشرهما.
 */

var SHEET_ID = '1knfQUqLYBADq3THAlE3cpjrFo_0pzzrtmxy1sqWUaHg';
var TAB      = 'سجل التمرين';
var FOOD_TAB = 'سجل الغذاء';
var TOKEN    = 'ghayyir-hadha-alan';   // ← غيّرها

// مفاتيح الجلسات في التطبيق ← أسمائها في الشيت
var TITLE = { upperA: 'علوي A', lowerA: 'سفلي A', upperB: 'علوي B', lowerB: 'سفلي B' };
var KEYOF = { 'علوي A': 'upperA', 'سفلي A': 'lowerA', 'علوي B': 'upperB', 'سفلي B': 'lowerB' };

function reply(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** فحص سريع من المتصفح: افتح رابط الـ Web app وستظهر رسالة جاهزية */
function doGet() {
  return reply({ ok: true, service: 'gym-sync', ready: true });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return reply({ ok: false, error: 'busy' });
  }
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.token !== TOKEN) return reply({ ok: false, error: 'bad-token' });

    var sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TAB);
    if (!sh) return reply({ ok: false, error: 'tab-not-found' });

    if (body.action === 'pull') return reply(pull(sh));
    return reply(push(sh, body));
  } catch (err) {
    return reply({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/** التطبيق هو مصدر الحقيقة: يستبدل محتوى A2:F كاملاً بما أرسله */
function push(sh, body) {
  var sets = Array.isArray(body.sets) ? body.sets : [];

  var rows = sets.map(function (x) {
    return [
      toDate(x.d),
      TITLE[x.s] || '',
      String(x.e || ''),
      Number(x.w) || 0,
      Number(x.r) || 0,
      Number(x.rir) || 0
    ];
  }).filter(function (r) { return r[0] && r[2]; });

  var last = sh.getLastRow();
  var had  = Math.max(0, last - 1);

  // حارس ضد مسح النسخة الاحتياطية: لو الجوال فقد بياناته وأرسل سجلاً شبه فارغ،
  // لا نستبدل سجلاً كبيراً في الشيت. التطبيق يسأل عندها قبل أن يفرض الاستبدال.
  if (had >= 10 && rows.length < had * 0.5 && body.force !== true) {
    return { ok: false, error: 'guard', had: had, incoming: rows.length };
  }

  if (last >= 2) sh.getRange(2, 1, last - 1, 6).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, 6).setValues(rows);

  var foodRows = pushFood(body.food);

  return { ok: true, rows: rows.length, food: foodRows, at: new Date().toISOString() };
}

/** صف لكل يوم في تاب الغذاء. يتخطّى بهدوء لو التاب غير موجود. */
function pushFood(food) {
  if (!Array.isArray(food) || !food.length) return 0;
  var fs = SpreadsheetApp.openById(SHEET_ID).getSheetByName(FOOD_TAB);
  if (!fs) return -1;

  var rows = food.map(function (x) {
    return [
      toDate(x.d),
      String(x.sess || ''),
      Number(x.kcal)   || 0,
      Number(x.p)      || 0,
      Number(x.extraK) || 0,
      Number(x.meals)  || 0,
      Number(x.tKcal)  || 0,
      Number(x.tP)     || 0,
      x.wt === '' || x.wt === null || x.wt === undefined ? '' : Number(x.wt)
    ];
  }).filter(function (r) { return r[0]; });

  var last = fs.getLastRow();
  if (last >= 2) fs.getRange(2, 1, last - 1, 9).clearContent();
  if (rows.length) fs.getRange(2, 1, rows.length, 9).setValues(rows);
  return rows.length;
}

/** لاسترجاع السجل على جوال جديد أو بعد مسح بيانات المتصفح */
function pull(sh) {
  var last = sh.getLastRow();
  if (last < 2) return { ok: true, sets: [] };

  var vals = sh.getRange(2, 1, last - 1, 6).getValues();
  var base = Date.now();
  var sets = [];

  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    var d = dayKey(r[0]);
    if (!d || !r[2]) continue;
    sets.push({
      id:  'sheet-' + i + '-' + base,
      d:   d,
      s:   KEYOF[String(r[1]).trim()] || '',
      e:   String(r[2]).trim(),
      w:   Number(r[3]) || 0,
      r:   Number(r[4]) || 0,
      rir: Number(r[5]) || 0,
      ts:  base + i
    });
  }
  return { ok: true, sets: sets };
}

/** 'YYYY-MM-DD' ← كائن Date بتوقيت الشيت، حتى تعمل معادلات الأسبوع في العمود G */
function toDate(s) {
  if (!s) return null;
  var p = String(s).split('-');
  if (p.length !== 3) return null;
  var d = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
  return isNaN(d.getTime()) ? null : d;
}

/** خلية التاريخ (Date أو نص) ← 'YYYY-MM-DD' */
function dayKey(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(v || '').trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
}
