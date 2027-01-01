/**
 * منصة الأمن والسلامة – شركة دلة لنقل الحجاج
 * الخادم (Google Apps Script) — يُنشر من حساب المهندس فقط.
 *
 *  - يحفظ كل السجلات في جدول «قاعدة بيانات منصة السلامة» داخل الدرايف الخاص بالمهندس
 *  - الصور وملفات PDF في مجلد «منصة الأمن والسلامة – دلة»
 *  - تسجيل الدخول بحساب Google، والتحقق من الهوية والصلاحيات يتم هنا (وليس على جهاز المستخدم)
 *  - المدير يرى كل شيء، والموظف يرى النماذج والمسارات المسموحة له فقط
 *  - ما يحفظه الموظف يصل للمدير «بانتظار الاعتماد»
 *
 * خصائص النص البرمجي (Project Settings → Script properties):
 *   ADMIN_EMAIL = بريد المدير (مثال: eng.baraqaan@gmail.com)
 *   CLIENT_ID   = معرّف تسجيل الدخول من Google Cloud (ينتهي بـ .apps.googleusercontent.com)
 *   GEMINI_KEY  = (اختياري) مفتاح Gemini للذكاء الاصطناعي
 */
const ROOT_NAME = 'منصة الأمن والسلامة – دلة';
const DB_NAME = 'قاعدة بيانات منصة السلامة';
const GEMINI_MODEL = 'gemini-2.5-flash';
const CHUNK = 45000;

/* ---------- الإعداد لأول مرة: شغّل هذه الدالة مرة واحدة من المحرر ---------- */
function setup() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('ADMIN_EMAIL')) p.setProperty('ADMIN_EMAIL', Session.getEffectiveUser().getEmail());
  db_(); root_();
  UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=x', { muteHttpExceptions: true });
  Logger.log('تم الإعداد ✓ المدير: ' + p.getProperty('ADMIN_EMAIL') + ' — الجدول: ' + db_().getUrl());
}

function doGet() { return out_({ ok: true, msg: 'منصة الأمن والسلامة تعمل' }); }

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const me = auth_(req.idToken);
    const a = req.action;
    if (a === 'me') return out_({ ok: true, me: me });
    if (a === 'list') return out_({ ok: true, records: list_(me), users: me.admin ? users_() : undefined });
    if (a === 'save') return out_(save_(me, req.record));
    if (a === 'delete') return out_(del_(me, req.id));
    if (a === 'review') return out_(review_(me, req.id, req.status, req.note));
    if (a === 'photo') return out_(photo_(me, req.data, req.name));
    if (a === 'img') return out_(img_(me, req.fileId));
    if (a === 'file') return out_(file_(me, req));
    if (a === 'users') { need_(me.admin); return out_({ ok: true, users: users_() }); }
    if (a === 'saveUser') { need_(me.admin); return out_(saveUser_(req.user)); }
    if (a === 'delUser') { need_(me.admin); return out_(delUser_(req.email)); }
    if (a === 'ai') return out_(ai_(req.prompt));
    return out_({ ok: false, error: 'إجراء غير معروف' });
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  }
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function need_(c) { if (!c) throw new Error('ليست لديك صلاحية لهذا الإجراء'); }
function now_() { return new Date().toISOString(); }

/* ---------- الهوية والصلاحيات ---------- */
function auth_(token) {
  if (!token) throw new Error('سجّل الدخول بحساب Google أولاً');
  const cache = CacheService.getScriptCache();
  const key = 'tk_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)).slice(0, 40);
  let email = cache.get(key), name = '';
  if (!email) {
    const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('انتهت الجلسة، سجّل الدخول مرة أخرى');
    const t = JSON.parse(r.getContentText());
    const cid = PropertiesService.getScriptProperties().getProperty('CLIENT_ID');
    if (cid && t.aud !== cid) throw new Error('تسجيل دخول غير صالح لهذه المنصة');
    if (String(t.email_verified) !== 'true') throw new Error('البريد غير موثّق');
    email = String(t.email).toLowerCase(); name = t.name || '';
    cache.put(key, email, 1800);
  }
  const admin = email === String(PropertiesService.getScriptProperties().getProperty('ADMIN_EMAIL') || '').toLowerCase();
  if (admin) return { email: email, admin: true, name: name, forms: ['*'], routes: ['*'] };
  const u = users_().find(function (x) { return x.email === email; });
  if (!u || !u.active) throw new Error('بريدك (' + email + ') غير مصرّح له بالدخول. تواصل مع مدير الأمن والسلامة.');
  return { email: email, admin: false, name: u.name || name, forms: u.forms, routes: u.routes };
}
function allowed_(me, kind, route) {
  if (me.admin) return true;
  const okF = me.forms.indexOf('*') > -1 || me.forms.indexOf(kind) > -1;
  const okR = me.routes.indexOf('*') > -1 || me.routes.indexOf(route || 'غير محدد') > -1;
  return okF && okR;
}

/* ---------- قاعدة البيانات ---------- */
function root_() {
  const it = DriveApp.getFoldersByName(ROOT_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(ROOT_NAME);
}
function sub_(name) {
  const r = root_(), it = r.getFoldersByName(name);
  return it.hasNext() ? it.next() : r.createFolder(name);
}
function db_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('DB_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create(DB_NAME);
  DriveApp.getFileById(ss.getId()).moveTo(root_());
  const r = ss.getSheets()[0]; r.setName('السجلات'); r.setRightToLeft(true);
  r.appendRow(['id', 'النوع', 'النموذج', 'المسار', 'أنشأه', 'الحالة', 'آخر تحديث', 'ملاحظة المراجعة', 'البيانات']);
  const u = ss.insertSheet('الصلاحيات'); u.setRightToLeft(true);
  u.appendRow(['البريد', 'الاسم', 'مفعّل', 'النماذج المسموحة', 'المسارات المسموحة', 'أضيف في']);
  [r, u].forEach(function (s) { s.getRange(1, 1, 1, s.getLastColumn()).setFontWeight('bold').setBackground('#0F3D2E').setFontColor('#ffffff'); s.setFrozenRows(1); });
  p.setProperty('DB_ID', ss.getId());
  return ss;
}
function sheet_(n) { return db_().getSheetByName(n); }

function readRows_() {
  const s = sheet_('السجلات'), n = s.getLastRow();
  if (n < 2) return [];
  const w = s.getLastColumn();
  return s.getRange(2, 1, n - 1, w).getValues().map(function (r, i) {
    return { row: i + 2, id: r[0], kind: r[1], fid: r[2], route: r[3], owner: r[4], status: r[5], updated: r[6], note: r[7], json: r.slice(8).join('') };
  });
}
function list_(me) {
  return readRows_().filter(function (r) {
    if (me.admin) return true;
    return allowed_(me, r.fid || r.kind, r.route) && (r.owner === me.email);
  }).map(function (r) {
    let o = {}; try { o = JSON.parse(r.json); } catch (e) {}
    o._kind = r.kind; o._owner = r.owner; o._status = r.status; o._note = r.note; o.updated = r.updated;
    return o;
  });
}
function save_(me, rec) {
  if (!rec || !rec.id || !rec._kind) throw new Error('بيانات غير مكتملة');
  const kind = rec._kind, fid = rec.fid || kind, route = rec.route || rec._route || 'غير محدد';
  need_(allowed_(me, fid, route));
  const rows = readRows_(), ex = rows.find(function (r) { return r.id === rec.id; });
  if (ex && !me.admin && ex.owner !== me.email) throw new Error('هذا السجل لمستخدم آخر');
  if (ex && !me.admin && ex.status === 'معتمد') throw new Error('السجل معتمد ولا يمكن تعديله');
  const status = me.admin ? (rec._status === 'بانتظار الاعتماد' && ex ? ex.status : 'معتمد') : 'بانتظار الاعتماد';
  const clean = JSON.parse(JSON.stringify(rec)); ['_owner', '_status', '_note'].forEach(function (k) { delete clean[k]; });
  const json = JSON.stringify(clean), parts = [];
  for (let i = 0; i < json.length; i += CHUNK) parts.push(json.slice(i, i + CHUNK));
  const owner = ex ? ex.owner : me.email;
  const row = [rec.id, kind, fid, route, owner, me.admin ? 'معتمد' : status, now_(), ex ? ex.note : ''].concat(parts);
  const s = sheet_('السجلات');
  if (ex) { s.getRange(ex.row, 9, 1, Math.max(1, s.getLastColumn() - 8)).clearContent(); s.getRange(ex.row, 1, 1, row.length).setValues([row]); }
  else s.appendRow(row);
  return { ok: true, status: row[5], owner: owner };
}
function del_(me, id) {
  const ex = readRows_().find(function (r) { return r.id === id; });
  if (!ex) return { ok: true };
  need_(me.admin || (ex.owner === me.email && ex.status !== 'معتمد'));
  sheet_('السجلات').deleteRow(ex.row);
  return { ok: true };
}
function review_(me, id, status, note) {
  need_(me.admin);
  const ex = readRows_().find(function (r) { return r.id === id; });
  if (!ex) throw new Error('السجل غير موجود');
  sheet_('السجلات').getRange(ex.row, 6, 1, 3).setValues([[status, now_(), note || '']]);
  return { ok: true };
}

/* ---------- المستخدمون والصلاحيات ---------- */
function users_() {
  const s = sheet_('الصلاحيات'), n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, 6).getValues().filter(function (r) { return r[0]; }).map(function (r) {
    return { email: String(r[0]).toLowerCase().trim(), name: r[1], active: r[2] === true || r[2] === 'نعم',
      forms: String(r[3] || '').split(',').map(function (x) { return x.trim(); }).filter(String),
      routes: String(r[4] || '').split(',').map(function (x) { return x.trim(); }).filter(String) };
  });
}
function saveUser_(u) {
  const email = String(u.email || '').toLowerCase().trim();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('بريد غير صحيح');
  const s = sheet_('الصلاحيات'), n = s.getLastRow();
  const vals = n > 1 ? s.getRange(2, 1, n - 1, 1).getValues().map(function (r) { return String(r[0]).toLowerCase().trim(); }) : [];
  const row = [email, u.name || '', u.active ? 'نعم' : 'لا', (u.forms || []).join(','), (u.routes || []).join(','), now_()];
  const i = vals.indexOf(email);
  if (i > -1) s.getRange(i + 2, 1, 1, 6).setValues([row]); else s.appendRow(row);
  return { ok: true, users: users_() };
}
function delUser_(email) {
  const s = sheet_('الصلاحيات'), n = s.getLastRow();
  const vals = n > 1 ? s.getRange(2, 1, n - 1, 1).getValues().map(function (r) { return String(r[0]).toLowerCase().trim(); }) : [];
  const i = vals.indexOf(String(email).toLowerCase().trim());
  if (i > -1) s.deleteRow(i + 2);
  return { ok: true, users: users_() };
}

/* ---------- الصور والملفات ---------- */
function photo_(me, data, name) {
  const f = sub_('الصور').createFile(Utilities.newBlob(Utilities.base64Decode(data), 'image/jpeg', name || ('صورة-' + Date.now() + '.jpg')));
  f.setDescription('رفعها: ' + me.email);
  return { ok: true, fileId: f.getId() };
}
function img_(me, id) {
  const f = DriveApp.getFileById(id);
  if (f.getParents().next().getName() !== 'الصور') throw new Error('ملف غير مسموح');
  return { ok: true, data: 'data:image/jpeg;base64,' + Utilities.base64Encode(f.getBlob().getBytes()) };
}
function file_(me, req) {
  const f = sub_(req.folder || 'التقارير').createFile(Utilities.newBlob(Utilities.base64Decode(req.data), req.mime, req.name));
  f.setDescription('أنشأه: ' + me.email);
  return { ok: true, url: f.getUrl() };
}

/* ---------- الذكاء الاصطناعي (اختياري) ---------- */
function ai_(prompt) {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!key) return { ok: false, error: 'لم يُضف مفتاح Gemini في خصائص السكربت' };
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + GEMINI_MODEL + ':generateContent?key=' + key, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { temperature: 0.4 } })
  });
  const j = JSON.parse(res.getContentText());
  if (j.error) return { ok: false, error: j.error.message };
  return { ok: true, text: (((j.candidates || [])[0] || {}).content || { parts: [] }).parts.map(function (p) { return p.text || ''; }).join('') };
}
