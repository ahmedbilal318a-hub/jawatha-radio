/**
 * مدارس جواثا الأهلية — الجدار الإلكتروني «بالعربية نتفاهم»
 * (اليوم العالمي للغة العربية)
 *
 * طريقة التحديث:
 *   1) افتح مشروع Apps Script السابق (أو script.new) واستبدل كل ما فيه بهذا الملف.
 *   2) حسابات المعلمين في USERS بالأسفل محفوظة كبصمة، فلا يلزم تعديل شيء قبل النشر.
 *   3) Deploy > Manage deployments > ✏️ Edit > Version: New version > Deploy
 *      (بهذه الطريقة يبقى الرابط /exec نفسه ولا تحتاج تعديل الموقع).
 *      سيطلب جوجل إذنًا جديدًا لـ Google Drive لحفظ المرفقات — وافق عليه.
 *   4) لو أنشأت نشرًا جديدًا بدل التعديل، ضع رابطه الجديد في المتغير API داخل index.html.
 *
 * المشاركات تُحفظ في ملف شيت جديد ينشئه السكربت في درايف الحساب الناشر، ولا علاقة له بملف تقييم الإذاعة القديم.
 */

/* حسابات لوحة المعلمين: 'اسم المستخدم': 'sha256:بصمة كلمة المرور'
   البصمة = SHA-256 للنص  jawatha-wall|اسم المستخدم|كلمة المرور  — فكلمة المرور نفسها لا تُكتب هنا.
   لإضافة حساب: شغّل الدالة makeHash بعد تعديل الاسم وكلمة المرور داخلها، وانسخ الناتج من السجل.
   (يُقبل أيضًا كتابة كلمة المرور صريحة بدل البصمة، لكن لا ترفعها حينها إلى GitHub.) */
var USERS = {
  'jawatha': 'sha256:2f187ff80a0c903017466059b9f076825eafffd8adbb615eab2fc3cfdd1ad1ac'
};

/* false = الزوار يرون النِّسب فقط (الفئة والتقييم)، والأسماء والآراء والمرفقات للمعلمين فقط.
   إن جعلتها true فاجعل SHOW_WALL في index.html كذلك true */
var PUBLIC_OPINIONS = false;

/* true = لا تظهر المشاركة على الجدار إلا بعد أن يعتمدها معلم من اللوحة */
var REVIEW_FIRST = false;

/* ملف جوجل شيت الذي تُحفظ فيه المشاركات. اتركه فارغًا: السكربت ينشئ عند أول تشغيل ملفًا جديدًا
   باسم BOOK_NAME في درايف الحساب الذي نشر التطبيق، ويستعمله بعدها دائمًا */
var SPREADSHEET_ID = '';
var BOOK_NAME = 'الجدار الإلكتروني — بالعربية نتفاهم';

var SHEET_NAME = 'الجدار الإلكتروني';
var FOLDER_NAME = 'مرفقات الجدار الإلكتروني';
var PLACEHOLDER = 'ضع-كلمة-المرور-هنا';
var MAX_FILE = 4 * 1024 * 1024;
var FILE_TYPES = ['image/jpeg', 'image/png', 'image/webp', 'image/gif', 'application/pdf'];

var HEADERS = ['وقت الإرسال', 'المعرف', 'الفئة', 'الاسم', 'المرحلة', 'الصف', 'البريد الإلكتروني', 'رقم الجوال',
  'المشاركة', 'التقييم من 5', 'الخط', 'لون الورقة', 'معرف المرفق', 'نوع المرفق', 'اسم المرفق', 'الحالة'];

var ROLE_AR = { student: 'طالب', parent: 'ولي أمر', staff: 'معلم' };
var STATUS_AR = { pub: 'منشورة', hid: 'مخفية', wait: 'بانتظار الاعتماد' };

function keyOf_(map, label) {
  for (var k in map) if (map[k] === label) return k;
  return '';
}

function book_() {
  if (SPREADSHEET_ID) return SpreadsheetApp.openById(SPREADSHEET_ID);
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('book');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (gone) {}
  }
  var ss = SpreadsheetApp.create(BOOK_NAME);
  props.setProperty('book', ss.getId());
  return ss;
}

function sheet_() {
  var ss = book_();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    var blank = ss.getSheets().length === 1 && ss.getSheets()[0].getLastRow() === 0 ? ss.getSheets()[0] : null;
    sh = ss.insertSheet(SHEET_NAME);
    if (blank) ss.deleteSheet(blank);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
  }
  return sh;
}

function folder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('folder');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (gone) {}
  }
  var folder = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('folder', folder.getId());
  return folder;
}

/** شغّلها مرة واحدة من المحرر (Run) لمنح أذونات الشيت والدرايف كلها، ثم اقرأ الناتج في Execution log */
function authorize() {
  Logger.log('ملف الشيت: ' + book_().getUrl());
  Logger.log('مجلد المرفقات: ' + folder_().getUrl());
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function txt_(v, max) {
  return String(v == null ? '' : v).replace(/\s+$/, '').replace(/^\s+/, '').slice(0, max);
}

/* نص يبدأ بـ = أو + أو - أو @ أو رقم يُكتب في الشيت كنص، فلا يُنفَّذ كمعادلة ولا يضيع صفر الجوال */
function cell_(s) {
  s = String(s == null ? '' : s);
  return /^[=+\-@0-9]/.test(s) ? "'" + s : s;
}

function hash_(user, pass) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    'jawatha-wall|' + user + '|' + pass, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}

/** لإنشاء بصمة حساب جديد: عدّل القيمتين ثم Run واقرأ الناتج في Execution log */
function makeHash() {
  Logger.log('sha256:' + hash_('اسم-المستخدم', 'كلمة-المرور'));
}

function auth_(d) {
  var u = String(d.user || '').trim();
  var pass = String(d.pass || '');
  if (!u || !pass || !Object.prototype.hasOwnProperty.call(USERS, u)) return false;
  var stored = String(USERS[u]);
  if (stored.indexOf('sha256:') === 0) return stored.slice(7) === hash_(u, pass);
  return stored !== PLACEHOLDER && stored === pass;
}

function findRow_(sh, id) {
  if (!id || sh.getLastRow() < 2) return -1;
  var ids = sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function saveFile_(f) {
  if (!f || !f.data) return null;
  var type = String(f.type || '');
  if (FILE_TYPES.indexOf(type) < 0) throw new Error('filetype');
  var bytes = Utilities.base64Decode(String(f.data));
  if (bytes.length > MAX_FILE) throw new Error('filesize');
  var name = txt_(f.name, 80) || 'مرفق';
  var file = folder_().createFile(Utilities.newBlob(bytes, type, name));
  /* ليظهر المرفق لزوار الجدار؛ بعض حسابات المدارس تمنع المشاركة العامة فيبقى ظاهرًا للمعلمين فقط */
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (blocked) {}
  return { id: file.getId(), type: type, name: name };
}

function fileOf_(id, type, name) {
  id = String(id || '');
  if (!/^[A-Za-z0-9_-]{10,}$/.test(id)) return null;
  return {
    type: String(type || ''), name: String(name || ''),
    url: 'https://drive.google.com/file/d/' + id + '/view',
    thumb: 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1200'
  };
}

/* صف الشيت -> كائن؛ full=true يضيف البريد والجوال والحالة (للوحة المعلمين فقط) */
function record_(r, full) {
  var at = r[0];
  if (at instanceof Date) at = at.toISOString();
  var o = {
    id: String(r[1]), at: String(at), role: keyOf_(ROLE_AR, String(r[2])) || 'student',
    name: String(r[3]), stage: String(r[4] || ''), grade: String(r[5] || ''),
    text: String(r[8]), rating: Number(r[9]) || 0, font: String(r[10] || ''), color: String(r[11] || ''),
    file: fileOf_(r[12], r[13], r[14])
  };
  if (full) {
    o.email = String(r[6] || '');
    o.phone = String(r[7] || '');
    o.status = keyOf_(STATUS_AR, String(r[15])) || 'pub';
  }
  return o;
}

function rows_(sh) {
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues();
}

/** إضافة مشاركة جديدة من زائر */
function addPost_(sh, d) {
  var id = String(d.id || '');
  if (!/^[A-Za-z0-9-]{8,40}$/.test(id)) throw new Error('invalid');
  var at = findRow_(sh, id);
  if (at > 0) {
    /* إعادة إرسال لنفس المشاركة: لا تتكرر */
    var old = record_(sh.getRange(at, 1, 1, HEADERS.length).getValues()[0], true);
    return { ok: true, status: old.status, post: old.status === 'pub' ? record_(sh.getRange(at, 1, 1, HEADERS.length).getValues()[0], false) : null };
  }

  var role = String(d.role || '');
  var name = txt_(d.name, 60), text = txt_(d.text, 500);
  var stage = txt_(d.stage, 30), grade = txt_(d.grade, 40);
  var email = txt_(d.email, 80), phone = txt_(d.phone, 16);
  var rating = Math.round(Number(d.rating));
  var emailOk = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email);
  var phoneOk = /^\+?\d{9,15}$/.test(phone);

  if (!ROLE_AR[role] || name.length < 2 || text.length < 2) throw new Error('invalid');
  if (!(rating >= 1 && rating <= 5)) throw new Error('invalid');
  if ((email && !emailOk) || (phone && !phoneOk)) throw new Error('invalid');
  if (role === 'student') {
    if (!stage || !grade) throw new Error('invalid');
    email = ''; phone = '';
  } else {
    stage = ''; grade = '';
    if (role === 'parent' && !email && !phone) throw new Error('invalid');
    if (role === 'staff' && (!email || !phone)) throw new Error('invalid');
  }

  var file = saveFile_(d.file);
  var status = REVIEW_FIRST ? 'wait' : 'pub';
  var row = [new Date(), id, ROLE_AR[role], cell_(name), cell_(stage), cell_(grade), cell_(email), cell_(phone),
    cell_(text), rating, txt_(d.font, 20).replace(/[^a-z]/g, ''), txt_(d.color, 2).replace(/[^a-z]/g, ''),
    file ? file.id : '', file ? file.type : '', file ? cell_(file.name) : '', STATUS_AR[status]];
  sh.appendRow(row);
  var saved = sh.getRange(sh.getLastRow(), 1, 1, HEADERS.length).getValues()[0];
  var out = record_(saved, false);
  if (!PUBLIC_OPINIONS) out = { id: out.id, at: out.at, role: out.role, rating: out.rating };
  return { ok: true, status: status, post: status === 'pub' ? out : null };
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    var d = JSON.parse(e.postData.contents);
    var sh = sheet_();
    var action = String(d.action || '');

    if (action === 'post') return json_(addPost_(sh, d));

    /* كل ما يلي للمعلمين فقط */
    if (!auth_(d)) return json_({ ok: false, error: 'unauthorized' });

    if (action === 'list') {
      return json_({ ok: true, rows: rows_(sh).map(function (r) { return record_(r, true); }) });
    }
    var at = findRow_(sh, d.id);
    if (action === 'status') {
      if (!STATUS_AR[d.status]) return json_({ ok: false, error: 'invalid' });
      if (at > 0) sh.getRange(at, HEADERS.length).setValue(STATUS_AR[d.status]);
      return json_({ ok: true, changed: at > 0 });
    }
    if (action === 'delete') {
      if (at > 0) {
        var fileId = String(sh.getRange(at, 13).getValue() || '');
        if (fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (gone) {} }
        sh.deleteRow(at);
      }
      return json_({ ok: true, deleted: at > 0 });
    }
    return json_({ ok: false, error: 'invalid' });
  } catch (err) {
    var code = String(err && err.message || err);
    if (['invalid', 'filetype', 'filesize'].indexOf(code) < 0) code = 'server: ' + code;
    return json_({ ok: false, error: code });
  } finally {
    try { lock.releaseLock(); } catch (ignored) {}
  }
}

/** الجدار العام: المشاركات المنشورة فقط، وبدون البريد والجوال */
function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || '';
  if (action !== 'wall') return json_({ ok: false, error: 'invalid' });
  var posts = [];
  rows_(sheet_()).forEach(function (r) {
    if ((keyOf_(STATUS_AR, String(r[15])) || 'pub') !== 'pub') return;
    var p = record_(r, false);
    posts.push(PUBLIC_OPINIONS ? p : { id: p.id, at: p.at, role: p.role, rating: p.rating });
  });
  return json_({ ok: true, wall: true, posts: posts });
}
