/**********************************************************************
 * KEMET — نظام تدريب موظفي التشغيل الجدد
 * سكربت مستقل لشيت جديد (مش محتاج أي كود تاني، ومش بيتدخل في التول)
 * -------------------------------------------------------------------
 * إزاي تشغله (3 خطوات):
 *   1) افتح الشيت الجديد ثم Extensions ثم Apps Script ثم امسح اللي موجود
 *      والصق الملف ده كله ثم Save.
 *   2) Deploy ثم New deployment ثم Web app
 *      Execute as: Me   |   Who has access: Anyone
 *      ثم Deploy ثم خد الرابط اللي آخره /exec.
 *   3) حط الرابط في ملف kt-config.js (أو من شاشة «إعدادات الشيت» في النظام)،
 *      وبعدها اكتب «مفتاح المدير» في نفس الشاشة مرة واحدة على موبايلك.
 *
 * للتأكد: افتح الرابط في المتصفح — لازم تطلع صفحة تقول «الشيت شغال».
 *
 * ملاحظة أمنية:
 *   - TR_KEY   = مفتاح الموظفين. موجود في ملفات النظام اللي بتتوزع،
 *                فاي حد يفتح صفحة النظام يقدر يبعت نتيجة بيه.
 *   - TR_MKEY  = مفتاح المدير. مش موجود في أي ملف بيتوزع.
 *                قراءة قايمة الموظفين ودرجاتهم بتحتاجه، ومن غيره مفيش قراءة.
 **********************************************************************/

/* ===== الإعدادات ===== */
var TR_KEY   = 'wa515a2f6264ee0ea8ec6';        // مفتاح الموظفين (موجود في ملفات النظام)
var TR_MKEY  = 'mgr-M5OHMRBLOILEXIAMVTOQ';     // مفتاح المدير — غيّره وقت ما تحب
var TR_SHEET = 'TRAINING';                     // اسم التاب اللي بيتعمل لوحده

/* لو السكربت ده مش جوه الشيت نفسه (standalone من script.google.com)
   حط ID الشيت هنا. لو فاتحه من داخل الشيت (Extensions ثم Apps Script)
   سيبه فاضي زي ما هو. */
var TR_SS_ID = '';

/* ===== الأساسيات ===== */
function TR_ss_() {
  var ss = TR_SS_ID ? SpreadsheetApp.openById(String(TR_SS_ID).trim())
                    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('مفيش شيت: حط TR_SS_ID فوق، أو افتح السكربت من داخل الشيت');
  return ss;
}

function TR_out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}

function TR_num_(v) {
  return (v === null || v === undefined || v === '') ? '' : Number(v);
}

function TR_isMgr_(k) { return String(k || '') === TR_MKEY; }

function TR_sheet_() {
  var ss = TR_ss_();
  var sh = ss.getSheetByName(TR_SHEET);
  if (!sh) {
    sh = ss.insertSheet(TR_SHEET);
    sh.appendRow([
      'id', 'الاسم', 'بداية التدريب', 'آخر تحديث', 'دروس ناجحة',
      'إجمالي الدروس', 'نسبة الإنجاز %', 'متوسط الدرجات %',
      'أسابيع مكتملة', 'الامتحان النهائي %', 'التقييم', 'البيانات'
    ]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 12)
      .setFontWeight('bold').setBackground('#0f2d44').setFontColor('#ffffff');
    sh.setColumnWidth(1, 140);
    sh.setColumnWidth(2, 190);
    sh.setColumnWidth(3, 110);
    sh.setColumnWidth(4, 140);
    sh.setColumnWidth(11, 120);
    sh.setColumnWidth(12, 380);
  }
  return sh;
}

function TR_rowOf_(emp) {
  var s = emp.summary || {};
  return [
    String(emp.id || ''),
    String(emp.name || ''),
    String(emp.started || ''),
    String(emp.updated || ''),
    TR_num_(s.passed),
    TR_num_(s.total),
    TR_num_(s.pct),
    TR_num_(s.avg),
    TR_num_(s.weeks) + (s.weeksTotal ? ('/' + TR_num_(s.weeksTotal)) : ''),
    (s.final === null || s.final === undefined) ? '' : TR_num_(s.final),
    String(s.verdict || ''),
    JSON.stringify(emp)
  ];
}

/* ===== فحص السجل قبل الكتابة =====
   بيرفض أي حاجة مش شكلها سجل تدريب حقيقي، عشان حد معاه مفتاح
   الموظفين ميقدرش يملا الشيت بأي كلام. بيرجع '' لو السجل سليم. */
function TR_bad_(emp) {
  if (!emp || typeof emp !== 'object' || Array.isArray(emp)) return 'not a record';
  var id = String(emp.id || '');
  if (!/^[A-Za-z0-9_-]{4,40}$/.test(id)) return 'bad id';
  var name = String(emp.name || '').replace(/\s+/g, ' ').trim();
  if (name.length < 3 || name.length > 60) return 'bad name';
  if (/[<>{}\\]/.test(name)) return 'bad name';
  var st = String(emp.started || '');
  if (st && !/^\d{4}-\d{2}-\d{2}$/.test(st)) return 'bad start';
  var r = emp.results;
  if (!r || typeof r !== 'object' || Array.isArray(r)) return 'bad results';
  var keys = Object.keys(r);
  if (keys.length > 80) return 'too many lessons';
  for (var i = 0; i < keys.length; i++) {
    if (!/^[A-Za-z0-9]{2,10}$/.test(keys[i])) return 'bad lesson id';
    var x = r[keys[i]];
    if (!x || typeof x !== 'object') return 'bad lesson result';
    var b = Number(x.best);
    if (!(b >= 0 && b <= 100)) return 'bad score';
    var a = Number(x.attempts || 0);
    if (!(a >= 0 && a <= 999)) return 'bad attempts';
  }
  if (emp.final) {
    var fb = Number(emp.final.best);
    if (!(fb >= 0 && fb <= 100)) return 'bad final score';
  }
  try { if (JSON.stringify(emp).length > 20000) return 'too big'; } catch (e) { return 'bad record'; }
  return '';
}

function TR_upsert_(sh, emp) {
  var last = sh.getLastRow();
  if (last > 1) {
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(emp.id)) {
        sh.getRange(i + 2, 1, 1, 12).setValues([TR_rowOf_(emp)]);
        return 'updated';
      }
    }
    if (last > 3000) return 'sheet full';
  }
  sh.appendRow(TR_rowOf_(emp));
  return 'added';
}

function TR_list_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, 12).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var rec = null;
    try { rec = vals[i][11] ? JSON.parse(vals[i][11]) : null; } catch (e) { rec = null; }
    if (!rec || !rec.id) {
      rec = {
        id: String(vals[i][0]), name: String(vals[i][1]),
        started: String(vals[i][2]), updated: String(vals[i][3]),
        results: {}, final: null
      };
    }
    out.push(rec);
  }
  return out;
}

/* ===== الـ API ===== */
function TR_handle(e) {
  var d;
  try { d = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return TR_out_({ ok: false, error: 'bad json' }); }
  if (!d || d.app !== 'kemet-training') {
    return TR_out_({ ok: false, error: 'not a training request' });
  }

  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); }
  catch (err2) { return TR_out_({ ok: false, error: 'busy' }); }

  try {
    /* قراءة القايمة: مفتاح المدير بس */
    if (d.action === 'trainList') {
      if (!TR_isMgr_(d.key)) return TR_out_({ ok: false, error: 'manager key required' });
      var list = TR_list_(TR_sheet_());
      return TR_out_({ ok: true, count: list.length, emps: list });
    }

    /* كتابة نتيجة: مفتاح الموظفين + سجل سليم */
    if (d.action === 'trainSync') {
      if (String(d.key || '') !== TR_KEY) return TR_out_({ ok: false, error: 'bad key' });
      var bad = TR_bad_(d.emp);
      if (bad) return TR_out_({ ok: false, error: bad });
      var saved = TR_upsert_(TR_sheet_(), d.emp);
      if (saved === 'sheet full') return TR_out_({ ok: false, error: 'sheet full' });
      return TR_out_({ ok: true, saved: saved });
    }

    return TR_out_({ ok: false, error: 'unknown action' });
  } catch (err3) {
    return TR_out_({ ok: false, error: String((err3 && err3.message) || err3) });
  } finally {
    try { lock.releaseLock(); } catch (e4) {}
  }
}

function doPost(e) {
  return TR_handle(e);
}

/* فتح الرابط في المتصفح:
   - من غير مفتاح: صفحة حالة بس (مفيش أسماء ولا درجات).
   - ?key=مفتاح-المدير : صفحة فيها الجدول.
   - ?key=مفتاح-المدير&action=trainList : نفس البيانات JSON. */
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === 'trainList') {
    if (!TR_isMgr_(p.key)) return TR_out_({ ok: false, error: 'manager key required' });
    var l = TR_list_(TR_sheet_());
    return TR_out_({ ok: true, count: l.length, emps: l });
  }
  return HtmlService.createHtmlOutput(TR_page_(TR_isMgr_(p.key))).setTitle('KEMET — التدريب');
}

function TR_page_(withTable) {
  var rows = '', count = 0, err = '';
  try {
    var sh = TR_sheet_();
    var last = sh.getLastRow();
    count = Math.max(0, last - 1);
    if (withTable && count > 0) {
      var vals = sh.getRange(2, 1, last - 1, 11).getValues();
      vals.sort(function (a, b) { return String(b[3]).localeCompare(String(a[3])); });
      for (var i = 0; i < Math.min(vals.length, 100); i++) {
        var v = vals[i];
        rows += '<tr><td>' + TR_esc_(v[1]) + '</td><td>' + TR_esc_(v[4]) + '</td>' +
                '<td>' + TR_esc_(v[6]) + '%</td><td>' + TR_esc_(v[7]) + '%</td>' +
                '<td>' + TR_esc_(v[9]) + '</td><td>' + TR_esc_(v[10]) + '</td></tr>';
      }
    }
  } catch (err0) { err = String((err0 && err0.message) || err0); }

  var html = '<!DOCTYPE html><html dir="rtl" lang="ar"><head><meta charset="utf-8">' +
    '<meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<style>body{font-family:Tahoma,Arial,sans-serif;background:#eef1f4;color:#12303f;margin:0;padding:22px}' +
    '.h{background:#0f2d44;color:#fff;border-radius:12px;padding:16px 18px}' +
    '.h b{font-size:19px}.h small{display:block;color:#c3d4e0;margin-top:3px}' +
    '.b{background:#fff;border:1px solid #d8e0e7;border-radius:12px;padding:16px;margin-top:12px}' +
    'table{width:100%;border-collapse:collapse;font-size:13px}' +
    'th,td{border-bottom:1px solid #eef2f5;padding:8px;text-align:right}' +
    'th{background:#eef3f7;color:#0f2d44;font-size:12px}' +
    '.ok{color:#1f7a45;font-weight:bold}.er{color:#b23b3b;font-weight:bold}</style></head><body>' +
    '<div class="h"><b>KEMET — نظام تدريب موظفي التشغيل</b><small>الشيت: ' +
    TR_esc_(TR_SHEET) + '</small></div>' +
    '<div class="b">' + (err
      ? '<div class="er">فيه مشكلة: ' + TR_esc_(err) + '</div>'
      : '<div class="ok">الشيت شغال ✓</div>') + '</div>';

  if (withTable) {
    html += '<div class="b"><div style="font-size:14px">عدد الموظفين: <b>' + count + '</b></div></div>';
    if (rows) {
      html += '<div class="b"><table><tr><th>الاسم</th><th>دروس ناجحة</th><th>الإنجاز</th>' +
              '<th>المتوسط</th><th>النهائي</th><th>التقييم</th></tr>' + rows + '</table></div>';
    }
  } else {
    html += '<div class="b" style="font-size:13px;color:#5d7385">' +
            'الرابط ده بيستقبل نتايج الموظفين. عرض الأسماء والدرجات محتاج مفتاح المدير ' +
            '(من شاشة «إعدادات الشيت» جوه النظام).</div>';
  }
  html += '</body></html>';
  return html;
}

function TR_esc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/* ===== أدوات تشغيل يدوي ===== */
function setup() {
  var sh = TR_sheet_();
  Logger.log('التاب جاهز: ' + sh.getName() + ' — عدد الصفوف: ' + sh.getLastRow());
}

function TR_test() {
  var sh = TR_sheet_();
  var list = TR_list_(sh);
  Logger.log('TRAINING rows: ' + (sh.getLastRow() - 1) + ' | employees: ' + list.length);
}
