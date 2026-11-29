/**
 * نموذج حجز الدورات — الأنس للتدريب والتأهيل
 * صفحة تسجيل (بدون تسجيل دخول) + رفع إشعار الإيداع إجباري
 * كل حجز يُسجَّل في جدول Google Sheets ويُحفظ الإشعار في مجلد على Drive
 * ويصلك إيميل فيه البيانات كاملة والإشعار مرفق.
 *
 * طريقة التشغيل (مرة واحدة):
 * 1) راجع بيانات CONFIG بالأسفل (اسم الدورة، الرسوم، حسابات الإيداع).
 * 2) من القائمة العلوية اختر الدالة setup واضغط Run، ووافق على الصلاحيات.
 * 3) Deploy ← New deployment ← Web app
 *    Execute as: Me   |   Who has access: Anyone
 * 4) انسخ رابط الـ Web app وأرسله لكل من يطلب التسجيل.
 *
 * لدورة جديدة: غيّر COURSE_CODE واسم الدورة والرسوم، وشغّل setup مرة ثانية
 * (يُنشئ جدولاً ومجلداً جديدين للدورة)، ثم Deploy ← Manage deployments ← Edit ← New version.
 */

const CONFIG = {
  COURSE_CODE: 'C1',                       // رمز الدورة (يظهر في رقم الحجز: ONS-C1-001)
  COURSE_NAME: 'احترف المونتاج والموشن جرافيك بالذكاء الاصطناعي',
  TRAINER: 'محمد حسين بلفقيه',
  DETAILS: '4 أيام · 8 ساعات تدريبية · حضوري في الأنس – تريم',
  FEE: '18,000 ريال يمني',

  // حسابات الإيداع (تظهر للمتدرب كاختيارات، وعند الاختيار يظهر الرقم)
  ACCOUNT_NAME: 'معهد الأنس للتدريب والتأهيل',
  ACCOUNTS: [
    { name: 'بنك البسيري', no: '77795' },
    { name: 'بنك أمجاد', no: '1029344' },
    { name: 'بنك القطيبي', no: '490139779' },
    { name: 'بنك حضرموت', no: '74800' },
    { name: 'شركة البسيري للصرافة', no: '23258352' },
    { name: 'شركة المشقاص للصرافة (العمقي)', no: '254336134' }
  ],

  NOTIFY_EMAIL: 'ons.tarim@gmail.com',     // الإيميل اللي توصله إشعارات الحجز
  CONTACT_WA: '967739162651',              // رقم التواصل (بصيغة دولية بدون +)
  MAX_MB: 10                                // أقصى حجم لملف الإشعار
};

const HEADERS = [
  'رقم الحجز', 'تاريخ التسجيل', 'الاسم الكامل', 'رقم الواتساب', 'المنطقة', 'العمر',
  'الصفة', 'خبرته في المونتاج', 'اشتراك Gemini Pro', 'جهاز التدريب',
  'جهة الإيداع', 'إشعار الإيداع', 'ملاحظات المتدرب',
  'حالة الحجز', 'مراسلة واتساب', 'ملاحظات الإدارة'
];
const STATUS = ['قيد المراجعة', 'مؤكد', 'مرفوض', 'ملغي'];

/* ---------------- الإعداد لأول مرة ---------------- */
function setup() {
  const props = PropertiesService.getScriptProperties();
  const code = CONFIG.COURSE_CODE;

  const ss = SpreadsheetApp.create('حجوزات | ' + CONFIG.COURSE_NAME);
  const sh = ss.getSheets()[0];
  sh.setName('الحجوزات');
  sh.setRightToLeft(true);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setFontColor('#F4EFE6').setBackground('#1F1E1B')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, 36);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(3);
  const widths = [110, 140, 190, 130, 110, 60, 130, 130, 170, 110, 190, 120, 200, 120, 110, 200];
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  // قائمة حالة الحجز + ألوانها
  const stCol = HEADERS.indexOf('حالة الحجز') + 1;
  const stRange = sh.getRange(2, stCol, 1000, 1);
  stRange.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).build());
  const rule = (txt, bg, fg) => SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(txt).setBackground(bg).setFontColor(fg).setRanges([stRange]).build();
  sh.setConditionalFormatRules([
    rule('قيد المراجعة', '#FFF4D6', '#7A5B00'),
    rule('مؤكد', '#DFF3E3', '#1E6B34'),
    rule('مرفوض', '#FBE1E1', '#9B1C1C'),
    rule('ملغي', '#EEEEEE', '#555555')
  ]);

  // ورقة ملخص بسيطة
  const sm = ss.insertSheet('الملخص');
  sm.setRightToLeft(true);
  sm.getRange('A1:B1').setValues([['البند', 'العدد']]).setFontWeight('bold')
    .setBackground('#1F1E1B').setFontColor('#F4EFE6');
  const L = columnLetter_(stCol);
  sm.getRange('A2:B6').setValues([
    ['إجمالي التسجيلات', "=COUNTA('الحجوزات'!A2:A)"],
    ['مؤكد', "=COUNTIF('الحجوزات'!" + L + '2:' + L + ',"مؤكد")'],
    ['قيد المراجعة', "=COUNTIF('الحجوزات'!" + L + '2:' + L + ',"قيد المراجعة")'],
    ['مرفوض', "=COUNTIF('الحجوزات'!" + L + '2:' + L + ',"مرفوض")'],
    ['يحتاج اشتراك Gemini منّا', "=COUNTIF('الحجوزات'!I2:I,\"لا*\")"]
  ]);
  sm.setColumnWidth(1, 220);

  // مجلد إشعارات الإيداع
  const folder = DriveApp.createFolder('إشعارات الإيداع | ' + CONFIG.COURSE_NAME);

  props.setProperty('SHEET_ID_' + code, ss.getId());
  props.setProperty('FOLDER_ID_' + code, folder.getId());

  Logger.log('✅ تم الإعداد');
  Logger.log('جدول الحجوزات: ' + ss.getUrl());
  Logger.log('مجلد الإشعارات: ' + folder.getUrl());
}

/* ---------------- صفحة التسجيل ---------------- */
function doGet() {
  const t = HtmlService.createTemplateFromFile('Index');
  t.cfg = {
    name: CONFIG.COURSE_NAME, trainer: CONFIG.TRAINER, details: CONFIG.DETAILS,
    fee: CONFIG.FEE, accName: CONFIG.ACCOUNT_NAME, accounts: CONFIG.ACCOUNTS, wa: CONFIG.CONTACT_WA, maxMb: CONFIG.MAX_MB
  };
  return t.evaluate()
    .setTitle('التسجيل | ' + CONFIG.COURSE_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------------- استقبال الحجز من صفحة التسجيل الخارجية (GitHub Pages) ---------------- */
function doPost(e) {
  let out;
  try {
    const d = JSON.parse(e.postData.contents);
    out = submitBooking(d);
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- استقبال الحجز ---------------- */
function submitBooking(d) {
  const props = PropertiesService.getScriptProperties();
  const sheetId = props.getProperty('SHEET_ID_' + CONFIG.COURSE_CODE);
  const folderId = props.getProperty('FOLDER_ID_' + CONFIG.COURSE_CODE);
  if (!sheetId || !folderId) throw new Error('النموذج غير مُعدّ بعد. شغّل setup أولاً.');

  // تحقق من الحقول الإجبارية
  const req = ['name', 'phone', 'area', 'role', 'level', 'gemini', 'device', 'method'];
  req.forEach(k => { if (!d[k] || !String(d[k]).trim()) throw new Error('يرجى تعبئة جميع الحقول المطلوبة.'); });
  if (!d.file || !d.file.data) throw new Error('يرجى إرفاق إشعار الإيداع.');
  const acc = CONFIG.ACCOUNTS.filter(a => a.name === d.method)[0];
  if (!acc) throw new Error('يرجى اختيار جهة الإيداع.');

  const okTypes = ['image/jpeg', 'image/png', 'image/webp', 'image/heic', 'image/heif', 'application/pdf'];
  if (okTypes.indexOf(d.file.type) === -1) throw new Error('صيغة الملف غير مدعومة. أرفق صورة أو PDF.');
  const bytes = Utilities.base64Decode(d.file.data);
  if (bytes.length > CONFIG.MAX_MB * 1024 * 1024) throw new Error('حجم الملف أكبر من ' + CONFIG.MAX_MB + ' ميجا.');

  const phone = normalizePhone_(d.phone);
  if (phone.length < 9) throw new Error('رقم الواتساب غير صحيح.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(sheetId);
    const sh = ss.getSheetByName('الحجوزات');
    const row = sh.getLastRow() + 1;
    const id = 'ONS-' + CONFIG.COURSE_CODE + '-' + ('00' + (row - 1)).slice(-3);
    const clean = s => String(s || '').trim().slice(0, 300);

    // حفظ الإشعار
    const ext = d.file.type === 'application/pdf' ? '.pdf' : (d.file.type === 'image/png' ? '.png' : '.jpg');
    const blob = Utilities.newBlob(bytes, d.file.type, id + ' - ' + clean(d.name) + ext);
    const file = DriveApp.getFolderById(folderId).createFile(blob);

    const msg = 'السلام عليكم ' + clean(d.name) + '، تم تأكيد حجزك في دورة «' + CONFIG.COURSE_NAME +
      '». رقم الحجز: ' + id + '. سنبلغك بموعد الانطلاق قريباً. الأنس للتدريب والتأهيل';
    const waFormula = '=HYPERLINK("https://wa.me/' + phone + '?text="&ENCODEURL("' + msg.replace(/"/g, '""') + '"),"مراسلة")';

    sh.getRange(row, 1, 1, HEADERS.length).setValues([[
      id, new Date(), clean(d.name), "'" + phone, clean(d.area), clean(d.age),
      clean(d.role), clean(d.level), clean(d.gemini), clean(d.device),
      acc.name + ' — ' + acc.no, '=HYPERLINK("' + file.getUrl() + '","عرض الإشعار")', clean(d.notes),
      'قيد المراجعة', waFormula, ''
    ]]);
    sh.getRange(row, 2).setNumberFormat('yyyy/mm/dd hh:mm');

    // إيميل التنبيه مع الإشعار مرفقاً
    try {
      const rows = [
        ['رقم الحجز', id], ['الاسم', clean(d.name)], ['واتساب', phone], ['المنطقة', clean(d.area)],
        ['العمر', clean(d.age)], ['الصفة', clean(d.role)], ['خبرة المونتاج', clean(d.level)],
        ['اشتراك Gemini Pro', clean(d.gemini)], ['جهاز التدريب', clean(d.device)],
        ['جهة الإيداع', acc.name + ' — ' + acc.no], ['ملاحظات', clean(d.notes)]
      ];
      const html = '<div dir="rtl" style="font-family:Tahoma,Arial;font-size:14px">' +
        '<h3 style="margin:0 0 10px">حجز جديد — ' + CONFIG.COURSE_NAME + '</h3><table cellpadding="6" style="border-collapse:collapse">' +
        rows.map(r => '<tr><td style="background:#f3ecdf;border:1px solid #ddd"><b>' + r[0] + '</b></td><td style="border:1px solid #ddd">' + (r[1] || '—') + '</td></tr>').join('') +
        '</table><p><a href="' + ss.getUrl() + '">فتح جدول الحجوزات</a> · <a href="https://wa.me/' + phone + '">مراسلة المتدرب</a></p></div>';
      MailApp.sendEmail({
        to: CONFIG.NOTIFY_EMAIL,
        subject: 'حجز جديد ' + id + ' — ' + clean(d.name),
        htmlBody: html,
        attachments: [file.getBlob()]
      });
    } catch (e) { /* لا نوقف الحجز لو فشل الإيميل */ }

    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- أدوات ---------------- */
function normalizePhone_(p) {
  let s = String(p || '').replace(/[٠-٩]/g, c => '٠١٢٣٤٥٦٧٨٩'.indexOf(c)).replace(/\D/g, '');
  if (s.indexOf('00') === 0) s = s.slice(2);
  if (s.length === 9 && s.charAt(0) === '7') s = '967' + s;   // رقم يمني محلي
  return s;
}
function columnLetter_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; }
