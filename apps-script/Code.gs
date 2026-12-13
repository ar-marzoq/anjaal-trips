/**
 * أنجال للاستشارات التربوية والتعليمية
 * نموذج تسجيل رحلات المدينة المنورة 2027 — الخادم (Google Apps Script)
 *
 * يحفظ كل مشارك في صف داخل ورقة رحلته، ويعيد البيانات للوحة المسؤول برمز سري.
 * التثبيت: مشروع Apps Script مستقل؛ شغّل setup() مرة واحدة فينشئ جدول البيانات
 * «تسجيل رحلات أنجال - المدينة المنورة 2027» في Drive، ثم Deploy > New deployment > Web app
 * (Execute as: Me — Who has access: Anyone).
 */

var ADMIN_KEY = 'SET-IN-SCRIPT-EDITOR'; // الرمز الفعلي في محرر Apps Script فقط

var TRIPS = {
  t1: { sheet: 'رحلة 1 - بنات 21-23 يناير', label: 'رحلة البنات الأولى: الخميس 21 – السبت 23 يناير 2027', gender: 'أنثى' },
  t2: { sheet: 'رحلة 2 - بنات 28-30 يناير', label: 'رحلة البنات الثانية: الخميس 28 – السبت 30 يناير 2027', gender: 'أنثى' },
  t3: { sheet: 'رحلة 3 - أولاد 4-6 فبراير', label: 'رحلة الأولاد: الخميس 4 – السبت 6 فبراير 2027', gender: 'ذكر' }
};

// ترتيب الأعمدة: أولًا خانات نموذج قطار الحرمين بترتيبها، ثم بقية البيانات
var HEADERS = [
  'رقم التسجيل', 'وقت التسجيل',
  'الاسم الأول', 'الاسم الأوسط (اسم الأب)', 'اسم العائلة', 'تاريخ الميلاد', 'الجنس',
  'نوع الوثيقة', 'رقم الوثيقة', 'الجنسية',
  'العمر عند الرحلة',
  'حالة صحية', 'تفاصيل الحالة الصحية', 'أدوية', 'تفاصيل الأدوية',
  'اسم ولي الأمر', 'صلة ولي الأمر', 'جوال ولي الأمر',
  'اسم الطوارئ', 'صلة الطوارئ', 'جوال الطوارئ',
  'الإقرار', 'اسم المُقِرّ'
];

function book_() {
  var id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  return id ? SpreadsheetApp.openById(id) : null;
}

function setup() {
  var ss = book_();
  if (!ss) {
    ss = SpreadsheetApp.create('تسجيل رحلات أنجال - المدينة المنورة 2027');
    PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());
  }
  ss.setSpreadsheetLocale('ar');
  ss.setSpreadsheetTimeZone('Asia/Riyadh');
  Object.keys(TRIPS).forEach(function (k) {
    var name = TRIPS[k].sheet;
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.setRightToLeft(true);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#13365E').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
    // نص صريح حتى لا تضيع الأصفار أو تتحول الأرقام
    sh.getRange('A:Z').setNumberFormat('@');
  });
  ['Sheet1', 'ورقة1', 'الورقة1'].forEach(function (n) {
    var def = ss.getSheetByName(n);
    if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  });
  Logger.log('SHEET_URL ' + ss.getUrl());
  return ss.getUrl();
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function clean_(v, max) {
  v = (v === undefined || v === null) ? '' : String(v);
  v = v.replace(/[\u0000-\u001F]/g, ' ').trim();
  // منع تنفيذ الصيغ داخل الجدول
  if (/^[=+\-@]/.test(v)) v = "'" + v;
  return v.slice(0, max || 200);
}

function digits_(v) {
  return String(v || '').replace(/[٠-٩]/g, function (d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); })
    .replace(/[۰-۹]/g, function (d) { return '۰۱۲۳۴۵۶۷۸۹'.indexOf(d); })
    .replace(/\s|-/g, '');
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.website) return out_({ ok: true }); // فخ للبرامج الآلية
    var trip = TRIPS[d.trip];
    if (!trip) return out_({ ok: false, error: 'اختر الرحلة.' });
    var kids = d.participants || [];
    if (!kids.length || kids.length > 6) return out_({ ok: false, error: 'عدد المشاركين غير صحيح.' });
    if (d.consent !== true) return out_({ ok: false, error: 'يلزم الإقرار بالموافقة.' });

    var gPhone = digits_(d.guardian && d.guardian.phone);
    var ePhone = digits_(d.emergency && d.emergency.phone);
    if (!/^05\d{8}$/.test(gPhone)) return out_({ ok: false, error: 'رقم جوال ولي الأمر غير صحيح.' });
    if (!/^05\d{8}$/.test(ePhone)) return out_({ ok: false, error: 'رقم جوال الطوارئ غير صحيح.' });
    if (gPhone === ePhone) return out_({ ok: false, error: 'رقم الطوارئ يجب أن يختلف عن رقم ولي الأمر.' });

    lock.waitLock(20000);
    var sh = book_().getSheetByName(trip.sheet);
    var existing = {};
    if (sh.getLastRow() > 1) {
      sh.getRange(2, 9, sh.getLastRow() - 1, 1).getValues()
        .forEach(function (r) { existing[String(r[0])] = true; });
    }

    var now = Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyy-MM-dd HH:mm');
    var ref = 'A' + d.trip.slice(1) + '-' + Utilities.formatDate(new Date(), 'Asia/Riyadh', 'MMddHHmmss');
    var rows = [], seen = {};
    for (var i = 0; i < kids.length; i++) {
      var k = kids[i];
      var docType = clean_(k.docType, 20);
      var docNo = digits_(k.docNo).toUpperCase();
      if (docType === 'هوية وطنية' && !/^1\d{9}$/.test(docNo)) return out_({ ok: false, error: 'رقم الهوية للمشارك ' + (i + 1) + ' يجب أن يكون 10 أرقام يبدأ بـ 1.' });
      if (docType === 'إقامة' && !/^2\d{9}$/.test(docNo)) return out_({ ok: false, error: 'رقم الإقامة للمشارك ' + (i + 1) + ' يجب أن يكون 10 أرقام يبدأ بـ 2.' });
      if (docType === 'جواز سفر' && !/^[A-Z0-9]{5,12}$/.test(docNo)) return out_({ ok: false, error: 'رقم الجواز للمشارك ' + (i + 1) + ' غير صحيح.' });
      if (existing[docNo] || seen[docNo]) return out_({ ok: false, error: 'رقم الوثيقة ' + docNo + ' مسجّل مسبقًا في هذه الرحلة.' });
      seen[docNo] = true;
      if (!/^\d{4}-\d{2}-\d{2}$/.test(String(k.dob || ''))) return out_({ ok: false, error: 'تاريخ ميلاد المشارك ' + (i + 1) + ' غير صحيح.' });
      rows.push([
        ref + '-' + (i + 1), now,
        clean_(k.first, 40), clean_(k.middle, 40), clean_(k.family, 40), clean_(k.dob, 10), trip.gender,
        docType, docNo, clean_(k.nationality, 40),
        clean_(k.age, 5),
        k.hasHealth ? 'نعم' : 'لا', clean_(k.health, 300), k.hasMeds ? 'نعم' : 'لا', clean_(k.meds, 300),
        clean_(d.guardian.name, 80), clean_(d.guardian.relation, 30), gPhone,
        clean_(d.emergency.name, 80), clean_(d.emergency.relation, 30), ePhone,
        'موافق', clean_(d.signature, 80)
      ]);
    }
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
    return out_({ ok: true, ref: ref, count: rows.length, trip: trip.label });
  } catch (err) {
    return out_({ ok: false, error: 'تعذّر الحفظ، حاول مرة أخرى.' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action !== 'list') return out_({ ok: true, service: 'anjaal-trips' });
  if (p.key !== ADMIN_KEY) {
    Utilities.sleep(1200);
    return out_({ ok: false, error: 'رمز الدخول غير صحيح.' });
  }
  var ss = book_();
  var data = {};
  Object.keys(TRIPS).forEach(function (k) {
    var sh = ss.getSheetByName(TRIPS[k].sheet);
    var v = sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getDisplayValues() : [];
    data[k] = { label: TRIPS[k].label, sheet: TRIPS[k].sheet, rows: v };
  });
  return out_({ ok: true, headers: HEADERS, trips: data, sheetUrl: ss.getUrl() });
}
