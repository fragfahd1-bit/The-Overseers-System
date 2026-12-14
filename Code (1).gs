/**
 * الرقابة الميدانية — ربط Google Sheets (ملف الشيفرة الوحيد المطلوب)
 * التشغيل لأول مرة: نفّذ الدالة setup مرة واحدة من محرر Apps Script.
 */
/*
 * كلمة مرور مسؤول النظام (اسم المستخدم: 0530342413)
 * اكتبها بين علامتي التنصيص (8 أحرف على الأقل) ثم نفّذ الدالة setup.
 * يمكنك مسحها من هنا بعد أول دخول ناجح. اتركها فارغة للحصول على كلمة مؤقتة.
 */
var ADMIN_PASSWORD = '';

var BACKUP_EMAIL = 'farag.fahd@outlook.com';
var HIDDEN_FROM_BACKUP = ['auth', 'sessions', 'counters'];

function prop_(k, v) {
  var p = PropertiesService.getScriptProperties();
  if (v !== undefined) p.setProperty(k, v);
  return p.getProperty(k);
}
function book_() {
  var id = prop_('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function columns_(name) {
  return FO.SCHEMA[name].split(' ').map(function (c) { var p = c.split(':'); return { key: p[0], type: p[1] || 's' }; });
}
function encode_(v, type) {
  if (v === undefined || v === null) return '';
  var s = type === 'j' ? JSON.stringify(v) : String(v);
  return /^[=+\-@']/.test(s) ? "'" + s : s; // منع تنفيذ النصوص كمعادلات
}
function decode_(s, type) {
  s = String(s);
  if (type === 'n') return s === '' ? '' : Number(s);
  if (type === 'b') return s.toLowerCase() === 'true';
  if (type === 'j') return s ? JSON.parse(s) : [];
  if (/^'[=+\-@']/.test(s)) return s.slice(1); // إذا أبقى Sheets علامة الحماية
  return s;
}

function sheetDb_() {
  var ss = book_(), cache = {};
  function table(name) {
    if (cache[name]) return cache[name];
    var sh = ss.getSheetByName(name), cols = columns_(name), rows = [];
    if (!sh) { var missing = new Error('قاعدة البيانات غير مهيأة (الورقة ' + name + ' غير موجودة). شغّل الدالة setup من محرر Apps Script'); missing.userError = true; throw missing; }
    if (sh.getLastRow() > 1) rows = sh.getRange(2, 1, sh.getLastRow() - 1, cols.length).getDisplayValues();
    return (cache[name] = { sh: sh, cols: cols, rows: rows });
  }
  function toRow(cols, o) { return cols.map(function (c) { return encode_(o[c.key], c.type); }); }
  function toObj(cols, row) { var o = {}; cols.forEach(function (c, i) { o[c.key] = decode_(row[i], c.type); }); return o; }
  function indexOf(t, id) { for (var i = 0; i < t.rows.length; i++) if (t.rows[i][0] === id) return i; return -1; }
  function write(sh, rowNumber, values) {
    if (rowNumber > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200); // الورقة لا تتمدد تلقائياً
    sh.getRange(rowNumber, 1, 1, values.length).setNumberFormat('@').setValues([values]); }
  return {
    all: function (name) { var t = table(name); return t.rows.map(function (r) { return toObj(t.cols, r); }); },
    put: function (name, o) {
      if (name === 'audit' && !cache.audit) { var sh = ss.getSheetByName(name); if (!sh) table(name); write(sh, sh.getLastRow() + 1, toRow(columns_(name), o)); return; }
      var t = table(name), row = toRow(t.cols, o), i = indexOf(t, o.id);
      if (i < 0) { i = t.rows.length; t.rows.push(row); } else t.rows[i] = row;
      write(t.sh, i + 2, row);
      t.rows[i] = row.map(function (v) { return v.charAt(0) === "'" ? v.slice(1) : v; });
    },
    del: function (name, id) { var t = table(name), i = indexOf(t, id); if (i < 0) return;
      if (t.sh.getMaxRows() <= 2) t.sh.insertRowsAfter(2, 200); // لا يسمح Sheets بحذف كل الصفوف
      t.sh.deleteRow(i + 2); t.rows.splice(i, 1);
    }
  };
}

function folder_(key, name) {
  var id = prop_(key);
  if (id) return DriveApp.getFolderById(id);
  var f = DriveApp.createFolder(name); prop_(key, f.getId()); return f;
}

function env_() {
  return {
    db: sheetDb_(),
    now: function () { return Date.now(); },
    uuid: function () { return Utilities.getUuid(); },
    sendEmail: function (to, subject, body) { MailApp.sendEmail(to, subject, body, { name: 'الرقابة الميدانية' }); },
    sendSms: sendSms_,
    savePhoto: function (dataUrl) {
      var m = dataUrl.match(/^data:(image\/\w+);base64,(.+)$/);
      var blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], 'photo-' + Date.now() + '.jpg');
      return folder_('PHOTO_FOLDER', 'FieldOversight_Photos').createFile(blob).getId();
    },
    getPhoto: function (id) {
      var b = DriveApp.getFileById(id).getBlob();
      return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
    }
  };
}

/**
 * الرسائل النصية: أضف في Project Settings > Script Properties
 *   SMS_URL      رابط واجهة مزود الخدمة
 *   SMS_AUTH     قيمة ترويسة Authorization (إن وجدت)
 *   SMS_BODY     قالب JSON، مثال: {"recipients":["{to}"],"body":"{message}","sender":"MyName"}
 * عدّل أسماء الحقول حسب توثيق المزود المتعاقد معه.
 */
function sendSms_(mobile, message) {
  var url = prop_('SMS_URL'), tpl = prop_('SMS_BODY');
  if (!url || !tpl) throw new Error('خدمة الرسائل النصية غير مهيأة');
  var esc = function (s) { return JSON.stringify(s).slice(1, -1); };
  var body = tpl.split('{to}').join('966' + mobile.slice(1)).split('{message}').join(esc(message));
  var headers = prop_('SMS_AUTH') ? { Authorization: prop_('SMS_AUTH') } : {};
  var res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', headers: headers, payload: body, muteHttpExceptions: true });
  if (res.getResponseCode() >= 300) throw new Error('رفض مزود الرسائل الطلب: ' + res.getResponseCode());
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index').setTitle('الرقابة الميدانية | Field Oversight')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
/* تستدعيها الصفحة المستضافة داخل Google */
function api(body) { return JSON.stringify(handle_(body)); }
/* تستدعيها الصفحة عند استضافتها على خادم آخر */
function doPost(e) { return json_(handle_(e.postData.contents)); }
function handle_(body) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    var req = JSON.parse(body);
    var result = FO.create(env_()).handle(req.action, req.token, req.args);
    SpreadsheetApp.flush();
    return { ok: true, result: result };
  } catch (err) {
    if (!err.userError) console.error(err.stack || err);
    return { ok: false, code: err.code || 'error', error: err.userError ? err.message : 'حدث خطأ في الخادم: ' + String(err.message || err).slice(0, 200) };
  } finally {
    lock.releaseLock();
  }
}

/* دوال الإدارة: لا تُنفَّذ إلا بحساب مالك المشروع، حتى لا يستدعيها زائر الصفحة */
function ownerOnly_() {
  var active = Session.getActiveUser().getEmail();
  if (!active || active !== Session.getEffectiveUser().getEmail()) throw new Error('غير مسموح');
}

function setup() {
  ownerOnly_();
  // يعمل سواء كان المشروع مرتبطاً بجدول أو مستقلاً (ينشئ الجدول عند الحاجة)
  var ss = book_() || SpreadsheetApp.create('FieldOversight_Database');
  prop_('SHEET_ID', ss.getId());
  console.log('قاعدة البيانات: ' + ss.getUrl());
  ss.setSpreadsheetTimeZone('Asia/Riyadh');
  Object.keys(FO.SCHEMA).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name), cols = columns_(name);
    sh.getRange(1, 1, sh.getMaxRows(), cols.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, cols.length).setValues([cols.map(function (c) { return c.key; })]).setFontWeight('bold').setBackground('#382014').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  });
  folder_('PHOTO_FOLDER', 'FieldOversight_Photos');
  folder_('BACKUP_FOLDER', 'FieldOversight_Backups');
  var env = env_(), app = FO.create(env);
  var own = FO.cleanPassword(ADMIN_PASSWORD);
  if (own && own.length < 8) throw new Error('كلمة المرور في ADMIN_PASSWORD يجب أن تكون 8 أحرف على الأقل');
  var admin = function () { return env.db.all('users').filter(function (x) { return x.role === 'admin'; })[0]; };
  var created = !admin(), temp = own || Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  if (created) app.setupAdmin(temp, BACKUP_EMAIL);
  if (own) {
    var u = admin();
    app.setPassword(u.id, own);
    u.status = 'active'; u.mustChange = false; env.db.put('users', u);
    console.log('جاهز. اسم المستخدم: ' + u.username + ' وكلمة المرور هي التي كتبتها في ADMIN_PASSWORD (والحساب غير مقفل)');
  } else if (created) {
    console.log('اسم المستخدم: ' + FO.ADMIN_MOBILE + '   كلمة المرور المؤقتة: ' + temp);
  }
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyBackup') ScriptApp.deleteTrigger(t); });
  var trigger = ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(1).nearMinute(0).inTimezone('Asia/Riyadh').create();
  prop_('BACKUP_TRIGGER', trigger.getUniqueId());
  console.log('اكتمل الإعداد. إذا لم تظهر كلمة مرور أعلاه فالحساب موجود مسبقاً: شغّل resetAdmin للحصول على كلمة جديدة');
}

/** للطوارئ: إذا أُقفل حساب مسؤول النظام. تُنفَّذ من محرر الشيفرة فقط. */
function resetAdmin() {
  ownerOnly_();
  var env = env_(), app = FO.create(env);
  var u = env.db.all('users').filter(function (x) { return x.role === 'admin'; })[0];
  var pw = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  app.setPassword(u.id, pw);
  u.status = 'active'; u.mustChange = true; env.db.put('users', u);
  console.log('اسم المستخدم: ' + u.username + '   كلمة المرور المؤقتة: ' + pw);
}

function dailySummary_() {
  var db = sheetDb_(), now = Date.now(), since = now - 864e5;
  var reqs = db.all('requests'), log = db.all('audit').filter(function (a) { return Date.parse(a.at) >= since; });
  var count = function (list, f) { return list.filter(f).length; };
  var lines = ['ملخص نشاط الرقابة الميدانية خلال آخر 24 ساعة', 'التاريخ: ' + Utilities.formatDate(new Date(now), 'Asia/Riyadh', 'yyyy-MM-dd HH:mm'), ''];
  [['visit', 'الزيارات'], ['camera', 'فحوصات الكاميرات'], ['equipment', 'حركات المعدات']].forEach(function (t) {
    var l = reqs.filter(function (r) { return r.type === t[0]; });
    lines.push(t[1] + ': جديدة ' + count(l, function (r) { return Date.parse(r.createdAt) >= since; }) +
      '، اعتُمدت ' + count(l, function (r) { return r.completedAt && Date.parse(r.completedAt) >= since; }) +
      '، قيد الإجراء ' + count(l, function (r) { return r.status !== 'completed'; }) +
      '، متأخرة ' + count(l, function (r) { return FO.isOverdue(r, now); }));
  });
  lines.push('مرفوضة خلال اليوم: ' + count(log, function (a) { return a.action === 'رفض'; }));
  lines.push('مجموعات كاميرات بها أعطال: ' + count(db.all('cameras'), function (c) { return c.status === 'faulty'; }));
  lines.push('معدات غير صالحة أو تحتاج صيانة: ' + count(db.all('equipment'), function (e) { return e.status !== 'صالحة'; }));
  lines.push('', 'سجل العمليات (' + log.length + '):');
  log.slice(-200).forEach(function (a) { lines.push(Utilities.formatDate(new Date(a.at), 'Asia/Riyadh', 'HH:mm') + ' | ' + a.userName + ' | ' + a.action + ' | ' + a.detail); });
  return lines.join('\n');
}

function dailyBackup(e) {
  if (!e || !e.triggerUid || e.triggerUid !== prop_('BACKUP_TRIGGER')) ownerOnly_();
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  var stamp = Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyy-MM-dd'), copy;
  try {
    copy = DriveApp.getFileById(book_().getId()).makeCopy('tmp-backup-' + stamp);
  } finally { lock.releaseLock(); }
  try {
    var ss = SpreadsheetApp.openById(copy.getId());
    HIDDEN_FROM_BACKUP.forEach(function (n) { var sh = ss.getSheetByName(n); if (sh) ss.deleteSheet(sh); });
    SpreadsheetApp.flush();
    var xlsx = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + copy.getId() + '/export?format=xlsx',
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob().setName('FieldOversight-' + stamp + '.xlsx');
    folder_('BACKUP_FOLDER', 'FieldOversight_Backups').createFile(xlsx);
    MailApp.sendEmail(BACKUP_EMAIL, 'النسخة الاحتياطية اليومية — الرقابة الميدانية ' + stamp, dailySummary_(), { attachments: [xlsx], name: 'الرقابة الميدانية' });
  } finally {
    copy.setTrashed(true);
  }
}

/* النواة المشتركة: كل قواعد العمل والصلاحيات. تعمل في Apps Script (الخادم) وفي المتصفح (الوضع التجريبي فقط). */
var FO = (function () {
  var IDLE_MS = 10 * 60 * 1000, MAX_FAILS = 3, TZ_MS = 3 * 3600 * 1000;
  var ADMIN_MOBILE = '0530342413';
  var ROLES = { admin: 'مسؤول النظام', inspector: 'المراقب', supervisor: 'المشرف', manager: 'المدير المباشر', authorizer: 'المدير المعتمد', camera: 'مراقب الكاميرات', equipment: 'مراقب المعدات' };
  var CHAINS = { visit: ['supervisor', 'manager', 'authorizer'], camera: ['supervisor', 'manager', 'authorizer'], equipment: ['supervisor', 'manager'] };
  var CREATOR = { visit: 'inspector', camera: 'camera', equipment: 'equipment' };
  var PREFIX = { visit: 'V', camera: 'C', equipment: 'E' };
  var EQ_STATES = ['صالحة', 'غير صالحة', 'تحتاج صيانة'];

  /* أعمدة قاعدة البيانات. :n رقم، :b منطقي، :j بيانات مركبة */
  var SCHEMA = {
    users: 'id username name mobile email role status supervisorId managerId authorizerId scopeIds:j canArchive:b mustChange:b createdAt',
    requests: 'id number type status createdBy createdByName createdAt updatedAt completedAt assigneeId supervisorId managerId authorizerId categoryId categoryName items:j notes lat:n lng:n accuracy:n scopeId data:j photos:j history:j removedFromMap:b',
    categories: 'id name color visibleRoles:j visibleUsers:j subs:j', scopes: 'id name polygon:j',
    cameras: 'id name site qty:n lat:n lng:n status faultyCount:n lastCheck', equipment: 'id name number status out:b',
    alerts: 'id requestId number toId at message', audit: 'id at userId userName action detail',
    auth: 'id salt hash tempHash tempExp:n fails:n lastRecovery:n', sessions: 'id userId lastSeen:n', counters: 'id n:n'
  };

  function sha256(str) {
    var bytes = [], i, c, s = unescape(encodeURIComponent(str));
    for (i = 0; i < s.length; i++) bytes.push(s.charCodeAt(i));
    var K = [], H = [], n = 2, found = 0;
    function frac(x) { return ((x - Math.floor(x)) * 4294967296) | 0; }
    while (found < 64) {
      for (c = 2; c * c <= n; c++) if (n % c === 0) break;
      if (c * c > n) { if (found < 8) H[found] = frac(Math.pow(n, 1 / 2)); K[found++] = frac(Math.pow(n, 1 / 3)); }
      n++;
    }
    var len = bytes.length * 8; bytes.push(0x80);
    while (bytes.length % 64 !== 56) bytes.push(0);
    for (i = 7; i >= 0; i--) bytes.push(i >= 4 ? 0 : (len >>> (i * 8)) & 255);
    function r(x, k) { return (x >>> k) | (x << (32 - k)); }
    for (var o = 0; o < bytes.length; o += 64) {
      var w = [];
      for (i = 0; i < 16; i++) w[i] = (bytes[o + 4 * i] << 24) | (bytes[o + 4 * i + 1] << 16) | (bytes[o + 4 * i + 2] << 8) | bytes[o + 4 * i + 3];
      for (i = 16; i < 64; i++) w[i] = (w[i - 16] + (r(w[i - 15], 7) ^ r(w[i - 15], 18) ^ (w[i - 15] >>> 3)) + w[i - 7] + (r(w[i - 2], 17) ^ r(w[i - 2], 19) ^ (w[i - 2] >>> 10))) | 0;
      var a = H[0], b = H[1], cc = H[2], d = H[3], e = H[4], f = H[5], g = H[6], h = H[7];
      for (i = 0; i < 64; i++) {
        var t1 = (h + (r(e, 6) ^ r(e, 11) ^ r(e, 25)) + ((e & f) ^ (~e & g)) + K[i] + w[i]) | 0;
        var t2 = ((r(a, 2) ^ r(a, 13) ^ r(a, 22)) + ((a & b) ^ (a & cc) ^ (b & cc))) | 0;
        h = g; g = f; f = e; e = (d + t1) | 0; d = cc; cc = b; b = a; a = (t1 + t2) | 0;
      }
      H = [H[0] + a | 0, H[1] + b | 0, H[2] + cc | 0, H[3] + d | 0, H[4] + e | 0, H[5] + f | 0, H[6] + g | 0, H[7] + h | 0];
    }
    return H.map(function (x) { return ('0000000' + (x >>> 0).toString(16)).slice(-8); }).join('');
  }
  /* يقبل الأرقام العربية ويتجاهل المسافات في أول النص وآخره */
  function cleanPassword(v) { return String(v == null ? '' : v).replace(/[٠-٩۰-۹]/g, function (d) { return String(d.charCodeAt(0) & 15); }).trim(); }
  function stretch(pw, salt) { var h = salt + '|' + pw; for (var i = 0; i < 1500; i++) h = sha256(h + salt); return h; }

  function inPolygon(lat, lng, poly) {
    var inside = false;
    for (var i = 0, j = poly.length - 1; i < poly.length; j = i++) {
      var yi = poly[i][0], xi = poly[i][1], yj = poly[j][0], xj = poly[j][1];
      if ((yi > lat) !== (yj > lat) && lng < (xj - xi) * (lat - yi) / (yj - yi) + xi) inside = !inside;
    }
    return inside;
  }
  /* أيام العمل (الأحد-الخميس) المنقضية بعد يوم آخر إجراء */
  function businessDaysSince(iso, now) {
    var d = Math.floor((Date.parse(iso) + TZ_MS) / 864e5), end = Math.floor((now + TZ_MS) / 864e5), n = 0;
    for (var x = d + 1; x <= end; x++) { var wd = (x + 4) % 7; if (wd !== 5 && wd !== 6) n++; }
    return n;
  }
  function isOverdue(r, now) { return r.status !== 'completed' && businessDaysSince(r.updatedAt, now) > 3; }

  function fail(msg, code) { var e = new Error(msg); e.userError = true; e.code = code || 'error'; throw e; }
  function need(cond, msg, code) { if (!cond) fail(msg, code); }
  function str(v, label, required, max) {
    v = v == null ? '' : String(v).trim();
    need(!required || v, 'الحقل مطلوب: ' + label);
    need(v.length <= (max || 1000), 'النص أطول من المسموح: ' + label);
    return v;
  }
  function coord(a) {
    var lat = Number(a.lat), lng = Number(a.lng);
    need(a.lat !== '' && a.lat != null && a.lng !== '' && a.lng != null && isFinite(lat) && isFinite(lng) && Math.abs(lat) <= 90 && Math.abs(lng) <= 180, 'يجب تسجيل إحداثيات الموقع');
    return { lat: Math.round(lat * 1e6) / 1e6, lng: Math.round(lng * 1e6) / 1e6 };
  }
  function by(list, id) { for (var i = 0; i < list.length; i++) if (list[i].id === id) return list[i]; return null; }

  function create(env) {
    var db = env.db;
    function nowIso() { return new Date(env.now()).toISOString(); }
    function log(user, action, detail) {
      db.put('audit', { id: env.uuid(), at: nowIso(), userId: user ? user.id : '', userName: user ? user.name : '', action: action, detail: String(detail || '').slice(0, 500) });
    }
    function setPassword(userId, pw) {
      var salt = env.uuid();
      db.put('auth', { id: userId, salt: salt, hash: stretch(cleanPassword(pw), salt), tempHash: '', tempExp: 0, fails: 0, lastRecovery: 0 });
    }
    function checkNewPassword(pw) { need(cleanPassword(pw).length >= 8, 'كلمة المرور 8 أحرف على الأقل'); return cleanPassword(pw); }
    function dropSessions(userId) { db.all('sessions').filter(function (s) { return s.userId === userId; }).forEach(function (s) { db.del('sessions', s.id); }); }
    function pub(u) {
      return { id: u.id, username: u.username, name: u.name, mobile: u.mobile, email: u.email, role: u.role, status: u.status, supervisorId: u.supervisorId, managerId: u.managerId, authorizerId: u.authorizerId, scopeIds: u.scopeIds || [], canArchive: !!u.canArchive, mustChange: !!u.mustChange };
    }
    function findUser(key) {
      key = String(key || '').trim().toLowerCase();
      return db.all('users').filter(function (u) { return key && (u.username.toLowerCase() === key || u.mobile === key || (u.email || '').toLowerCase() === key); })[0];
    }

    function setupAdmin(password, email) {
      need(!db.all('users').some(function (u) { return u.role === 'admin'; }), 'مسؤول النظام موجود مسبقاً');
      var u = { id: env.uuid(), username: ADMIN_MOBILE, name: 'مسؤول النظام', mobile: ADMIN_MOBILE, email: email || '', role: 'admin', status: 'active', supervisorId: '', managerId: '', authorizerId: '', scopeIds: [], canArchive: true, mustChange: true, createdAt: nowIso() };
      db.put('users', u); setPassword(u.id, password);
      var seed = [['صيانة الطرق والكهرباء', '#a4642c', ['الإنارة', 'كابلات مكشوفة', 'كابلات مسروقة']],
        ['النظافة والإصحاح البيئي', '#2f7d5b', ['النظافة العامة للحدائق', 'نظافة دورات المياه', 'بلاط يحتاج صيانة', 'خزانات مياه مكشوفة', 'النظافة العامة للأحياء']],
        ['المباني والمرافق العامة', '#2c6e9b', []]];
      seed.forEach(function (c) {
        db.put('categories', { id: env.uuid(), name: c[0], color: c[1], visibleRoles: [], visibleUsers: [], subs: c[2].map(function (n) { return { id: env.uuid(), name: n }; }) });
      });
      ['تثليث', 'القيرة', 'الزرق', 'الحمضة', 'جاش'].forEach(function (n, i) { db.put('scopes', { id: 'scope' + (i + 1), name: n, polygon: [] }); });
      log(u, 'تهيئة النظام', '');
    }

    function categoryVisible(c, u) {
      if (u.role === 'admin' || (!c.visibleRoles.length && !c.visibleUsers.length)) return true;
      return c.visibleRoles.indexOf(u.role) >= 0 || c.visibleUsers.indexOf(u.id) >= 0;
    }
    function canSee(r, u) {
      if (u.role === 'admin' || r.createdBy === u.id || r.assigneeId === u.id) return true;
      var ok = false;
      if (u.role === 'supervisor') ok = r.supervisorId === u.id;
      if (u.role === 'manager') ok = r.managerId === u.id || !r.managerId;
      if (u.role === 'authorizer') ok = r.type !== 'equipment' && (r.authorizerId === u.id || !r.authorizerId);
      if (ok && r.categoryId) { var c = by(db.all('categories'), r.categoryId); if (c) ok = categoryVisible(c, u); }
      return ok;
    }
    function canAct(r, u) {
      if (CHAINS[r.type].indexOf(r.status) < 0 || r.createdBy === u.id) return false;
      if (u.role !== r.status) return false;
      return r.assigneeId ? r.assigneeId === u.id : true;
    }
    function stageAssignee(r, stage) { return r[stage + 'Id'] || ''; }
    function addHistory(r, u, action, note) { r.history.push({ at: nowIso(), by: u.id, byName: u.name, role: u.role, action: action, note: note || '' }); r.updatedAt = nowIso(); }
    function nextNumber(type) {
      var year = new Date(env.now() + TZ_MS).getUTCFullYear(), key = PREFIX[type] + '-' + year;
      var c = by(db.all('counters'), key) || { id: key, n: 0 };
      c = { id: key, n: Number(c.n) + 1 }; db.put('counters', c);
      return key + '-' + ('00000' + c.n).slice(-6);
    }
    function savePhotos(list) {
      need(Array.isArray(list) && list.length <= 4, 'الحد الأقصى 4 صور');
      list.forEach(function (p) { need(typeof p === 'string' && /^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(p) && p.length < 4e6, 'صورة غير صالحة أو كبيرة جداً'); });
      return list.map(function (p) { return env.savePhoto(p); });
    }

    /* يتحقق من محتوى الطلب حسب نوعه ويعيد الحقول المعتمدة */
    function buildContent(type, a, u, existing) {
      var out = { notes: str(a.notes, 'ملاحظات', false) }, photos = (a.photos || []), kept = existing ? existing.photos : [];
      var hasPhoto = photos.length > 0 || kept.length > 0;
      if (type === 'visit') {
        var cat = by(db.all('categories'), a.categoryId);
        need(cat && categoryVisible(cat, u), 'اختر التصنيف الرئيسي');
        need(cat.subs.length, 'لم يُعرّف مسؤول النظام بنوداً لهذا التصنيف بعد');
        out.categoryId = cat.id; out.categoryName = cat.name;
        out.items = cat.subs.map(function (s) {
          var it = (a.items || []).filter(function (x) { return x.subId === s.id; })[0];
          need(it && (it.answer === 'yes' || it.answer === 'no'), 'اختر نعم أو لا للبند: ' + s.name);
          return { subId: s.id, name: s.name, answer: it.answer, note: str(it.note, s.name, false, 500) };
        });
        need(hasPhoto, 'يجب إرفاق صورة من الموقع');
        var p = coord(a); out.lat = p.lat; out.lng = p.lng; out.accuracy = Math.round(Number(a.accuracy) || 0);
        var mine = db.all('scopes').filter(function (s) { return (u.scopeIds || []).indexOf(s.id) >= 0; });
        need(mine.length, 'لم يُحدَّد لك نطاق جغرافي. راجع مسؤول النظام');
        var hit = mine.filter(function (s) { return s.polygon.length > 2 && inPolygon(p.lat, p.lng, s.polygon); })[0];
        need(hit, 'موقعك خارج النطاق الجغرافي المحدد لك (' + mine.map(function (s) { return s.name; }).join('، ') + ')', 'scope');
        out.scopeId = hit.id;
      } else if (type === 'camera') {
        var cam = by(db.all('cameras'), a.cameraId); need(cam, 'اختر الكاميرا');
        need(a.state === 'works' || a.state === 'faulty', 'حدد حالة الكاميرا');
        out.data = { cameraId: cam.id, cameraName: cam.name, site: cam.site, state: a.state, faultyCount: 0 };
        out.lat = cam.lat; out.lng = cam.lng;
        if (a.state === 'faulty') {
          var n = Math.floor(Number(a.faultyCount) || 1);
          need(n >= 1 && n <= cam.qty, 'عدد الكاميرات المتعطلة غير صحيح'); out.data.faultyCount = n;
          need(hasPhoto, 'يجب رفع صورة للعطل');
          var q = coord(a); out.lat = q.lat; out.lng = q.lng;
        }
      } else {
        var eq = by(db.all('equipment'), a.equipmentId); need(eq, 'اختر المعدة');
        var d = { equipmentId: eq.id, equipmentName: eq.name, equipmentNumber: eq.number,
          driver: str(a.driver, 'اسم السائق', true, 100), task: str(a.task, 'المهمة', true), destination: str(a.destination, 'الوجهة', true, 200),
          departedAt: str(a.departedAt, 'وقت الخروج', true, 30), returnedAt: str(a.returnedAt, 'وقت العودة', false, 30), state: str(a.state, 'حالة المعدة', true, 30) };
        need(EQ_STATES.indexOf(d.state) >= 0, 'حالة المعدة غير صحيحة');
        need(isFinite(Date.parse(d.departedAt)), 'وقت الخروج غير صحيح');
        need(!d.returnedAt || Date.parse(d.returnedAt) >= Date.parse(d.departedAt), 'وقت العودة يسبق وقت الخروج');
        out.data = d;
      }
      out.photos = kept.concat(savePhotos(photos)).slice(-4);
      return out;
    }
    function applyEffects(r, u) {
      if (r.type === 'camera') {
        var c = by(db.all('cameras'), r.data.cameraId);
        if (c) { c.status = r.data.state; c.faultyCount = r.data.faultyCount; c.lastCheck = nowIso(); db.put('cameras', c); }
      }
      if (r.type === 'equipment') {
        var e = by(db.all('equipment'), r.data.equipmentId);
        if (e) { e.status = r.data.state; e.out = !r.data.returnedAt; db.put('equipment', e); }
      }
    }
    function route(r, u) {
      /* حركة المعدة بلا وقت عودة تبقى مفتوحة لدى موظف المعدات */
      if (r.type === 'equipment' && !r.data.returnedAt) { r.status = 'out'; r.assigneeId = u.id; return; }
      r.status = 'supervisor'; r.assigneeId = r.supervisorId;
    }

    var actions = {
      submit: function (a, u) {
        var type = a.type; need(CHAINS[type], 'نوع غير معروف');
        need(u.role === CREATOR[type], 'ليست لديك صلاحية إنشاء هذا الطلب', 'forbidden');
        need(u.supervisorId, 'لم يُعيَّن لك مشرف. راجع مسؤول النظام');
        var content = buildContent(type, a, u, null);
        var r = { id: env.uuid(), number: nextNumber(type), type: type, createdBy: u.id, createdByName: u.name, createdAt: nowIso(), updatedAt: nowIso(), supervisorId: u.supervisorId, managerId: u.managerId, authorizerId: u.authorizerId, history: [], completedAt: '', removedFromMap: false };
        for (var k in content) r[k] = content[k];
        route(r, u); addHistory(r, u, r.status === 'out' ? 'تسجيل خروج' : 'إرسال', r.notes);
        db.put('requests', r); applyEffects(r, u); log(u, 'إنشاء طلب', r.number);
        return { number: r.number };
      },
      resubmit: function (a, u) {
        var r = by(db.all('requests'), a.id);
        need(r && r.assigneeId === u.id && (r.status === 'returned' || r.status === 'out') && u.role === CREATOR[r.type], 'لا يمكنك تعديل هذا الطلب', 'forbidden');
        need(u.supervisorId, 'لم يُعيَّن لك مشرف');
        var content = buildContent(r.type, a, u, r);
        for (var k in content) r[k] = content[k];
        r.supervisorId = u.supervisorId; r.managerId = u.managerId; r.authorizerId = u.authorizerId;
        route(r, u); addHistory(r, u, 'إعادة إرسال', r.notes);
        db.put('requests', r); applyEffects(r, u); log(u, 'إعادة إرسال', r.number);
        return { number: r.number };
      },
      decide: function (a, u) {
        var r = by(db.all('requests'), a.id);
        need(r && canAct(r, u), 'ليس لديك إجراء على هذا الطلب', 'forbidden');
        need(a.decision === 'approve' || a.decision === 'reject', 'قرار غير صحيح');
        var note = str(a.note, 'الملاحظات (إلزامية عند القبول أو الرفض)', true);
        var chain = CHAINS[r.type], i = chain.indexOf(r.status);
        if (a.decision === 'reject') {
          r.status = 'returned'; r.assigneeId = r.createdBy; addHistory(r, u, 'رفض', note);
        } else {
          addHistory(r, u, i === chain.length - 1 ? 'اعتماد نهائي' : 'موافقة', note);
          if (i === chain.length - 1) { r.status = 'completed'; r.assigneeId = ''; r.completedAt = nowIso(); }
          else { r.status = chain[i + 1]; r.assigneeId = stageAssignee(r, r.status); }
        }
        db.put('requests', r); log(u, a.decision === 'approve' ? 'موافقة' : 'رفض', r.number);
        return {};
      },
      photo: function (a, u) {
        var r = by(db.all('requests'), a.id);
        need(r && (canSee(r, u) || u.canArchive && u.role !== 'supervisor') && r.photos[a.index], 'الصورة غير متاحة', 'forbidden');
        return { data: env.getPhoto(r.photos[a.index]) };
      },
      search: function (a, u) {
        need(u.role === 'admin' || u.canArchive, 'لا تملك صلاحية الأرشيف', 'forbidden');
        var q = str(a.number, 'رقم الطلب', true, 40).toUpperCase();
        var found = db.all('requests').filter(function (r) { return r.number.toUpperCase() === q; })[0];
        /* قيد المشرف يبقى سارياً حتى مع صلاحية الأرشيف */
        if (found && u.role === 'supervisor' && !canSee(found, u)) found = null;
        log(u, 'بحث في الأرشيف', q);
        return { request: found || null };
      },
      bootstrap: function (a, u) {
        var admin = u.role === 'admin', now = env.now();
        var reqs = db.all('requests').filter(function (r) { return canSee(r, u); });
        reqs.forEach(function (r) { r.canAct = canAct(r, u); });
        var ids = {}; reqs.forEach(function (r) { ids[r.id] = 1; });
        return {
          me: pub(u), now: now,
          users: db.all('users').map(function (x) { return admin ? pub(x) : { id: x.id, name: x.name, role: x.role }; }),
          requests: reqs,
          categories: db.all('categories').filter(function (c) { return categoryVisible(c, u); }),
          scopes: db.all('scopes').filter(function (s) { return admin || u.role !== 'inspector' || u.scopeIds.indexOf(s.id) >= 0; }),
          cameras: db.all('cameras'), equipment: db.all('equipment'),
          alerts: db.all('alerts').filter(function (x) { return admin || x.toId === u.id; })
        };
      },
      changePassword: function (a, u, s) {
        var pw = checkNewPassword(a.password);
        if (!u.mustChange) { var au = by(db.all('auth'), u.id); need(stretch(cleanPassword(a.old), au.salt) === au.hash, 'كلمة المرور الحالية غير صحيحة'); }
        dropSessions(u.id); db.put('sessions', s); setPassword(u.id, pw);
        u.mustChange = false; db.put('users', u); log(u, 'تغيير كلمة المرور', '');
        return {};
      },
      logout: function (a, u, s) { db.del('sessions', s.id); log(u, 'تسجيل خروج', ''); return {}; },
      ping: function () { return {}; }
    };

    var adminActions = {
      saveUser: function (a, u) {
        var x = a.id ? by(db.all('users'), a.id) : null;
        need(!a.id || x, 'الموظف غير موجود');
        var isNew = !x; x = x || { id: env.uuid(), createdAt: nowIso(), mustChange: true };
        var d = { username: str(a.username, 'اسم المستخدم', true, 40), name: str(a.name, 'الاسم', true, 100), mobile: str(a.mobile, 'الجوال', true, 15), email: str(a.email, 'البريد', false, 120), role: a.role, status: a.status || 'active', supervisorId: a.supervisorId || '', managerId: a.managerId || '', authorizerId: a.authorizerId || '', scopeIds: a.scopeIds || [], canArchive: !!a.canArchive };
        need(ROLES[d.role], 'اختر الدور'); need(/^05\d{8}$/.test(d.mobile), 'رقم الجوال بصيغة 05xxxxxxxx');
        need(['active', 'disabled', 'locked'].indexOf(d.status) >= 0, 'حالة غير صحيحة');
        if (x.id === u.id) need(d.role === 'admin' && d.status === 'active', 'لا يمكنك تعطيل حسابك أو تغيير دورك');
        db.all('users').forEach(function (o) {
          if (o.id === x.id) return;
          need(o.username.toLowerCase() !== d.username.toLowerCase(), 'اسم المستخدم مستخدم');
          need(o.mobile !== d.mobile, 'رقم الجوال مسجل لموظف آخر');
          need(!d.email || (o.email || '').toLowerCase() !== d.email.toLowerCase(), 'البريد مسجل لموظف آخر');
        });
        var wasStatus = x.status;
        for (var k in d) x[k] = d[k];
        if (a.password) { setPassword(x.id, checkNewPassword(a.password)); x.mustChange = true; dropSessions(x.id); if (x.id === u.id) x.mustChange = false; }
        else need(!isNew && by(db.all('auth'), x.id), 'أدخل كلمة مرور مؤقتة (8 أحرف على الأقل)');
        if (wasStatus !== 'active' && x.status === 'active') { var au = by(db.all('auth'), x.id); au.fails = 0; db.put('auth', au); }
        if (x.status !== 'active') dropSessions(x.id);
        db.put('users', x); log(u, isNew ? 'إضافة موظف' : 'تعديل موظف', x.name + ' (' + ROLES[x.role] + ' / ' + x.status + ')');
        return {};
      },
      deleteUser: function (a, u) {
        var x = by(db.all('users'), a.id); need(x && x.id !== u.id, 'لا يمكن الحذف');
        need(!db.all('requests').some(function (r) { return r.status !== 'completed' && (r.assigneeId === x.id || r.createdBy === x.id || r.supervisorId === x.id || r.managerId === x.id || r.authorizerId === x.id); }), 'للموظف طلبات مفتوحة. أعد تعيينها أولاً أو عطّل الحساب');
        dropSessions(x.id); db.del('auth', x.id); db.del('users', x.id); log(u, 'حذف موظف', x.name);
        return {};
      },
      saveCategory: function (a, u) {
        var c = a.id ? by(db.all('categories'), a.id) : null; need(!a.id || c, 'التصنيف غير موجود');
        c = c || { id: env.uuid() };
        c.name = str(a.name, 'اسم التصنيف', true, 100);
        need(/^#[0-9a-fA-F]{6}$/.test(a.color), 'لون غير صحيح'); c.color = a.color;
        c.visibleRoles = a.visibleRoles || []; c.visibleUsers = a.visibleUsers || [];
        c.subs = (a.subs || []).map(function (s) { return { id: s.id || env.uuid(), name: str(s.name, 'البند', true, 100) }; });
        db.put('categories', c); log(u, 'حفظ تصنيف', c.name); return {};
      },
      saveScope: function (a, u) {
        var s = a.id ? by(db.all('scopes'), a.id) : null; need(!a.id || s, 'النطاق غير موجود');
        s = s || { id: env.uuid() };
        s.name = str(a.name, 'اسم النطاق', true, 100);
        var poly = a.polygon || [];
        need(poly.length === 0 || poly.length >= 3, 'المضلع يحتاج 3 نقاط على الأقل'); need(poly.length <= 1500, 'المضلع كبير جداً');
        s.polygon = poly.map(function (p) { var c = coord({ lat: p[0], lng: p[1] }); return [c.lat, c.lng]; });
        db.put('scopes', s); log(u, 'حفظ نطاق', s.name); return {};
      },
      saveCamera: function (a, u) {
        var c = a.id ? by(db.all('cameras'), a.id) : null; need(!a.id || c, 'غير موجودة');
        c = c || { id: env.uuid(), status: 'unknown', faultyCount: 0, lastCheck: '' };
        var p = coord(a), qty = Math.floor(Number(a.qty)); need(qty >= 1 && qty <= 1000, 'العدد غير صحيح');
        c.name = str(a.name, 'اسم الكاميرا', true, 100); c.site = str(a.site, 'الموقع', true, 150); c.qty = qty; c.lat = p.lat; c.lng = p.lng;
        db.put('cameras', c); log(u, 'حفظ كاميرا', c.name); return {};
      },
      saveEquipment: function (a, u) {
        var e = a.id ? by(db.all('equipment'), a.id) : null; need(!a.id || e, 'غير موجودة');
        e = e || { id: env.uuid(), status: 'صالحة', out: false };
        e.name = str(a.name, 'اسم المعدة', true, 100); e.number = str(a.number, 'الرقم التعريفي', true, 50);
        need(!db.all('equipment').some(function (o) { return o.id !== e.id && o.number === e.number; }), 'الرقم التعريفي مكرر');
        db.put('equipment', e); log(u, 'حفظ معدة', e.name + ' ' + e.number); return {};
      },
      remove: function (a, u) {
        need(['categories', 'scopes', 'cameras', 'equipment', 'alerts'].indexOf(a.table) >= 0, 'غير مسموح');
        var x = by(db.all(a.table), a.id); need(x, 'غير موجود');
        db.del(a.table, a.id); log(u, 'حذف من ' + a.table, x.name || x.message); return {};
      },
      reassign: function (a, u) {
        var r = by(db.all('requests'), a.id), to = by(db.all('users'), a.toId);
        need(r && r.status !== 'completed', 'الطلب غير متاح'); need(to && to.status === 'active', 'الموظف غير متاح');
        var wanted = r.status === 'returned' || r.status === 'out' ? CREATOR[r.type] : r.status;
        need(to.role === wanted, 'يجب أن يكون الموظف بدور: ' + ROLES[wanted]);
        r.assigneeId = to.id;
        if (CHAINS[r.type].indexOf(r.status) >= 0) r[r.status + 'Id'] = to.id;
        else r.createdBy = to.id, r.createdByName = to.name;
        addHistory(r, u, 'إعادة تعيين إلى ' + to.name, str(a.note, 'ملاحظة', false));
        db.put('requests', r); log(u, 'إعادة تعيين', r.number + ' ← ' + to.name); return {};
      },
      addAlert: function (a, u) {
        var r = by(db.all('requests'), a.requestId); need(r && r.assigneeId, 'لا يوجد موظف مكلف');
        db.put('alerts', { id: env.uuid(), requestId: r.id, number: r.number, toId: r.assigneeId, at: nowIso(), message: str(a.message, 'نص التنبيه', true, 300) });
        log(u, 'إضافة تنبيه', r.number); return {};
      },
      removeFromMap: function (a, u) {
        var r = by(db.all('requests'), a.id); need(r && r.status === 'completed', 'يمكن إزالة الزيارات المكتملة فقط');
        r.removedFromMap = true; db.put('requests', r); log(u, 'إزالة من الخريطة', r.number); return {};
      },
      audit: function () { return { audit: db.all('audit') }; },
      exportData: function (a, u) {
        log(u, 'تنزيل نسخة Excel', '');
        var out = {}; ['users', 'requests', 'categories', 'scopes', 'cameras', 'equipment', 'alerts', 'audit'].forEach(function (t) { out[t] = t === 'users' ? db.all(t).map(pub) : db.all(t); });
        return { tables: out };
      }
    };

    var publicActions = {
      login: function (a) {
        var key = cleanPassword(a.username).toLowerCase();
        var everyone = db.all('users');
        need(everyone.length, 'لم يُنشأ حساب المسؤول بعد. شغّل الدالة setup من محرر Apps Script');
        var u = everyone.filter(function (x) { return x.username.toLowerCase() === key || x.mobile === key; })[0];
        var bad = 'اسم المستخدم أو كلمة المرور غير صحيحة';
        if (!u) { log(null, 'محاولة دخول فاشلة', key.slice(0, 40)); fail(bad); }
        need(u.status !== 'locked', 'الحساب مقفل. راجع مسؤول النظام', 'locked');
        need(u.status === 'active', 'الحساب غير مفعّل. راجع مسؤول النظام');
        var au = by(db.all('auth'), u.id), pw = cleanPassword(a.password);
        var ok = stretch(pw, au.salt) === au.hash;
        if (!ok && au.tempHash && env.now() < Number(au.tempExp) && stretch(pw, au.salt) === au.tempHash) { ok = true; u.mustChange = true; db.put('users', u); }
        if (!ok) {
          au.fails = Number(au.fails) + 1; db.put('auth', au); log(u, 'كلمة مرور خاطئة', 'المحاولة ' + au.fails);
          if (au.fails > MAX_FAILS) { u.status = 'locked'; db.put('users', u); dropSessions(u.id); log(u, 'قفل الحساب', ''); fail('تم قفل الحساب لتجاوز عدد المحاولات', 'locked'); }
          fail(bad);
        }
        au.fails = 0; au.tempHash = ''; au.tempExp = 0; db.put('auth', au);
        var token = env.uuid() + env.uuid();
        db.all('sessions').filter(function (s) { return env.now() - Number(s.lastSeen) > IDLE_MS; }).forEach(function (s) { db.del('sessions', s.id); });
        db.put('sessions', { id: sha256(token), userId: u.id, lastSeen: env.now() });
        log(u, 'تسجيل دخول', '');
        return { token: token, mustChange: !!u.mustChange };
      },
      recover: function (a) {
        var via = a.via === 'sms' ? 'sms' : 'email', key = String(a.value || '').trim().toLowerCase();
        var reply = { message: 'إذا كانت البيانات مسجلة فستصلك رسالة خلال دقائق' };
        var u = db.all('users').filter(function (x) { return key && (via === 'sms' ? x.mobile === key : (x.email || '').toLowerCase() === key); })[0];
        if (!u || u.status === 'disabled' || u.status === 'pending') return reply;
        var au = by(db.all('auth'), u.id);
        if (env.now() - Number(au.lastRecovery) < 5 * 60000) return reply;
        var temp = env.uuid().replace(/-/g, '').slice(0, 10);
        au.tempHash = stretch(temp, au.salt); au.tempExp = env.now() + 30 * 60000; au.lastRecovery = env.now(); db.put('auth', au);
        var msg = 'الرقابة الميدانية\nاسم المستخدم: ' + u.username + '\nكلمة مرور مؤقتة (30 دقيقة): ' + temp + (u.status === 'locked' ? '\nالحساب مقفل، راجع مسؤول النظام لفتحه.' : '');
        try { if (via === 'sms') env.sendSms(u.mobile, msg); else env.sendEmail(u.email, 'استعادة بيانات الدخول', msg); log(u, 'استعادة بيانات الدخول', via); }
        catch (e) { log(u, 'تعذر إرسال رسالة الاستعادة', via + ': ' + e.message); }
        return reply;
      },
      register: function (a) {
        var d = { username: str(a.username, 'اسم المستخدم', true, 40), name: str(a.name, 'الاسم', true, 100), mobile: str(a.mobile, 'الجوال', true, 15), email: str(a.email, 'البريد', false, 120) };
        need(/^05\d{8}$/.test(d.mobile), 'رقم الجوال بصيغة 05xxxxxxxx');
        var pw = checkNewPassword(a.password), all = db.all('users');
        need(all.filter(function (x) { return x.status === 'pending'; }).length < 30, 'طلبات التسجيل كثيرة، حاول لاحقاً');
        need(!findUser(d.username) && !findUser(d.mobile) && !(d.email && findUser(d.email)), 'البيانات مسجلة مسبقاً');
        var u = { id: env.uuid(), role: 'inspector', status: 'pending', supervisorId: '', managerId: '', authorizerId: '', scopeIds: [], canArchive: false, mustChange: false, createdAt: nowIso() };
        for (var k in d) u[k] = d[k];
        db.put('users', u); setPassword(u.id, pw); log(u, 'طلب تسجيل', '');
        return { message: 'أُرسل طلبك وسيُفعَّل بعد موافقة مسؤول النظام' };
      }
    };

    function handle(action, token, args) {
      args = args || {};
      if (publicActions.hasOwnProperty(action)) return publicActions[action](args);
      var s = token && by(db.all('sessions'), sha256(String(token)));
      need(s, 'انتهت الجلسة، سجّل الدخول من جديد', 'session');
      if (env.now() - Number(s.lastSeen) > IDLE_MS) { db.del('sessions', s.id); fail('تم تسجيل الخروج لعدم النشاط 10 دقائق', 'session'); }
      var u = by(db.all('users'), s.userId);
      need(u && u.status === 'active', 'الحساب غير مفعّل', 'session');
      u.scopeIds = u.scopeIds || [];
      s = { id: s.id, userId: s.userId, lastSeen: env.now() }; db.put('sessions', s);
      need(!u.mustChange || action === 'changePassword' || action === 'logout' || action === 'bootstrap' || action === 'ping', 'يجب تغيير كلمة المرور أولاً');
      if (u.mustChange && action === 'bootstrap') return { me: pub(u) };
      if (actions.hasOwnProperty(action)) return actions[action](args, u, s);
      need(adminActions.hasOwnProperty(action), 'إجراء غير معروف');
      need(u.role === 'admin', 'هذه الصلاحية لمسؤول النظام فقط', 'forbidden');
      return adminActions[action](args, u);
    }
    return { handle: handle, setupAdmin: setupAdmin, setPassword: setPassword, log: log };
  }

  return { create: create, cleanPassword: cleanPassword, SCHEMA: SCHEMA, ROLES: ROLES, CHAINS: CHAINS, EQ_STATES: EQ_STATES, ADMIN_MOBILE: ADMIN_MOBILE, inPolygon: inPolygon, businessDaysSince: businessDaysSince, isOverdue: isOverdue, sha256: sha256 };
})();
if (typeof module !== 'undefined') module.exports = FO;
