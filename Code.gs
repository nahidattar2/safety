/**
 * سكربت منصة الأمن والسلامة – شركة دلة لنقل الحجاج
 * يُنشر من حساب Google الخاص بصاحب المنصة:
 *  - يحفظ ملفات PDF و Excel في مجلد «منصة الأمن والسلامة – دلة» في الدرايف الخاص به
 *  - يسجّل كل عملية حفظ في جدول «سجل منصة السلامة»
 *  - يشغّل الذكاء الاصطناعي (Gemini) بمفتاح محفوظ هنا فقط ولا يظهر في الصفحة
 *
 * الإعداد (مرة واحدة):
 *  1) غيّري TOKEN إلى كلمة سرية من اختيارك (وضعيها نفسها في إعدادات المنصة).
 *  2) ضعي مفتاح Gemini في GEMINI_KEY (من aistudio.google.com → Get API key).
 *  3) Deploy → New deployment → Web app → Execute as: Me → Who has access: Anyone.
 */
const TOKEN = 'ضع-كلمة-سرية-هنا';
const GEMINI_KEY = '';                 // مفتاح Gemini
const GEMINI_MODEL = 'gemini-2.5-flash'; // يمكن تغييره لأحدث نموذج متاح
const ROOT_NAME = 'منصة الأمن والسلامة – دلة';

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.token !== TOKEN) return out({ ok: false, error: 'رمز الدخول غير صحيح' });
    if (req.action === 'ping') return out({ ok: true, folder: root_().getName(), ai: !!GEMINI_KEY });
    if (req.action === 'save') return out(save_(req));
    if (req.action === 'ai') return out(ai_(req.prompt));
    return out({ ok: false, error: 'إجراء غير معروف' });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}
function doGet() { return out({ ok: true, msg: 'منصة الأمن والسلامة تعمل' }); }

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function root_() {
  const it = DriveApp.getFoldersByName(ROOT_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(ROOT_NAME);
}
function sub_(name) {
  const r = root_(), it = r.getFoldersByName(name);
  return it.hasNext() ? it.next() : r.createFolder(name);
}
function log_() {
  const r = root_(), it = r.getFilesByName('سجل منصة السلامة');
  if (it.hasNext()) return SpreadsheetApp.open(it.next()).getSheets()[0];
  const ss = SpreadsheetApp.create('سجل منصة السلامة');
  DriveApp.getFileById(ss.getId()).moveTo(r);
  const sh = ss.getSheets()[0];
  sh.setRightToLeft(true);
  sh.appendRow(['التاريخ', 'النوع', 'الموقع', 'اسم الملف', 'الرابط', 'البيانات']);
  sh.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#70ad47').setFontColor('#ffffff');
  return sh;
}
function save_(req) {
  const folder = sub_(req.folder || 'ملفات');
  const blob = Utilities.newBlob(Utilities.base64Decode(req.data), req.mime, req.name);
  const f = folder.createFile(blob);
  const rec = req.record || {};
  log_().appendRow([new Date(), req.folder || '', rec.site || rec.location || '', req.name, f.getUrl(), JSON.stringify(rec).slice(0, 45000)]);
  return { ok: true, url: f.getUrl(), id: f.getId() };
}
function ai_(prompt) {
  if (!GEMINI_KEY) return { ok: false, error: 'لم يُضف مفتاح Gemini في السكربت' };
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + GEMINI_MODEL + ':generateContent?key=' + GEMINI_KEY;
  const res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { temperature: 0.4 } })
  });
  const j = JSON.parse(res.getContentText());
  if (j.error) return { ok: false, error: j.error.message };
  const text = (((j.candidates || [])[0] || {}).content || {}).parts.map(p => p.text || '').join('');
  return { ok: true, text: text };
}

/** شغّليها مرة واحدة من المحرر لمنح الصلاحيات */
function authorize() { root_(); log_(); UrlFetchApp.fetch('https://www.google.com'); }
