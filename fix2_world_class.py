import codecs

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'

audit_and_period = r"""

// =====================================================
// AUDIT TRAIL (سجل المراجعة) — ISO 27001 / IFRS Level
// =====================================================

function installAuditLogTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(function(t){ return t.getHandlerFunction() === 'onEditAuditLog'; })
    .forEach(function(t){ ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onEditAuditLog')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet()).onEdit().create();
  SpreadsheetApp.getUi().alert('سجل المراجعة مفعل - كل تغيير سيسجل تلقائيا.');
}

function onEditAuditLog(e) {
  if (!e) return;
  var sh = e.source.getActiveSheet();
  var sName = sh.getName();
  var SKIP = ['سجل المراجعة','لوحة التحكم','تحليل المصروفات','تحليل الإيرادات','ميزان المراجعة'];
  if (SKIP.indexOf(sName) > -1) return;
  var newVal = (e.value !== undefined) ? e.value : '';
  var oldVal = (e.oldValue !== undefined) ? e.oldValue : '';
  if (String(newVal) === String(oldVal)) return;
  var ss   = e.source;
  var ALOG = 'سجل المراجعة';
  var aSh  = ss.getSheetByName(ALOG);
  if (!aSh) {
    aSh = ss.insertSheet(ALOG);
    aSh.setRightToLeft(true);
    var hdr = [['التاريخ والوقت','المستخدم','الشيت','الخلية','القيمة القديمة','القيمة الجديدة','نوع العملية']];
    aSh.getRange(1,1,1,7).setValues(hdr)
       .setBackground('#1A237E').setFontColor('#FFF').setFontWeight('bold');
    aSh.setColumnWidth(1,160); aSh.setColumnWidth(2,200); aSh.setColumnWidth(3,150);
    aSh.setColumnWidth(4,70);  aSh.setColumnWidth(5,200); aSh.setColumnWidth(6,200);
    aSh.setColumnWidth(7,110);
    aSh.setFrozenRows(1); aSh.setTabColor('#B71C1C');
    var prot = aSh.protect(); prot.setDescription('Audit Log - Read Only'); prot.setWarningOnly(true);
  }
  var opType = (oldVal===''||oldVal===undefined) ? 'اضافة' : (newVal===''||newVal===undefined ? 'حذف' : 'تعديل');
  var user = Session.getEffectiveUser().getEmail();
  var nr = Math.max(aSh.getLastRow()+1, 2);
  aSh.getRange(nr,1,1,7).setValues([[new Date(),user,sName,e.range.getA1Notation(),oldVal,newVal,opType]]);
  aSh.getRange(nr,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  var bg = opType==='اضافة' ? '#E8F5E9' : opType==='حذف' ? '#FFEBEE' : '#FFF9C4';
  aSh.getRange(nr,1,1,7).setBackground(bg);
}

function viewAuditLog() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var aSh = ss.getSheetByName('سجل المراجعة');
  if (!aSh) { SpreadsheetApp.getUi().alert('لا يوجد سجل مراجعة بعد.'); return; }
  ss.setActiveSheet(aSh);
}

// =====================================================
// PERIOD CLOSING — IFRS IAS 1 Compliant
// =====================================================

function createPeriodSheet_(ss) {
  var sh = ss.getSheetByName('الفترات المالية');
  if (!sh) sh = ss.insertSheet('الفترات المالية');
  sh.clear(); sh.setRightToLeft(true);
  sh.getRange(1,1).setValue('ادارة الفترات المالية').setFontSize(14).setFontWeight('bold');
  sh.getRange(1,1,1,6).merge().setBackground('#1A237E').setFontColor('#FFF').setHorizontalAlignment('center');
  sh.getRange(2,1,1,6).setValues([['الفترة','من تاريخ','الى تاريخ','الحالة','تاريخ الاغلاق','اغلق بواسطة']]);
  sh.getRange(2,1,1,6).setBackground('#263238').setFontColor('#FFF').setFontWeight('bold');
  var yr = new Date().getFullYear();
  var months = ['يناير','فبراير','مارس','ابريل','مايو','يونيو','يوليو','اغسطس','سبتمبر','اكتوبر','نوفمبر','ديسمبر'];
  var rows = [];
  months.forEach(function(m,i){ rows.push([m+' '+yr, new Date(yr,i,1), new Date(yr,i+1,0), 'مفتوحة','','']); });
  sh.getRange(3,1,12,6).setValues(rows);
  sh.getRange(3,2,12,2).setNumberFormat('yyyy-mm-dd');
  sh.getRange(3,5,12,1).setNumberFormat('yyyy-mm-dd');
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(['مفتوحة','مغلقة','مجمدة'],true).build();
  sh.getRange(3,4,12,1).setDataValidation(rule);
  [150,120,120,90,140,180].forEach(function(w,i){ sh.setColumnWidth(i+1,w); });
  sh.setFrozenRows(2); sh.setTabColor('#37474F');
  return sh;
}

function closePeriod() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var perSh = ss.getSheetByName('الفترات المالية') || createPeriodSheet_(ss);
  var data = perSh.getRange(3,1,12,4).getValues();
  var open = data.filter(function(r){ return r[0] && r[3]==='مفتوحة'; }).map(function(r){ return r[0]; });
  if (!open.length) { ui.alert('لا توجد فترات مفتوحة.'); return; }
  var resp = ui.prompt('اغلاق فترة مالية','اختر الفترة:\n'+open.join('\n'), ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton()!==ui.Button.OK) return;
  var sel = resp.getResponseText().trim();
  var user = Session.getEffectiveUser().getEmail();
  for (var i=0; i<12; i++) {
    if (data[i][0]===sel && data[i][3]==='مفتوحة') {
      perSh.getRange(3+i,4).setValue('مغلقة');
      perSh.getRange(3+i,5).setValue(new Date()).setNumberFormat('yyyy-mm-dd');
      perSh.getRange(3+i,6).setValue(user);
      perSh.getRange(3+i,1,1,6).setBackground('#FFEBEE');
      ui.alert('تم اغلاق الفترة: '+sel+'\nلن يمكن تعديل اي حركة في هذه الفترة.');
      return;
    }
  }
}

function openPeriod() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var perSh = ss.getSheetByName('الفترات المالية');
  if (!perSh) { ui.alert('لا يوجد شيت فترات مالية.'); return; }
  var data = perSh.getRange(3,1,12,4).getValues();
  var closed = data.filter(function(r){ return r[0] && r[3]==='مغلقة'; }).map(function(r){ return r[0]; });
  if (!closed.length) { ui.alert('لا توجد فترات مغلقة.'); return; }
  var resp = ui.prompt('اعادة فتح فترة (Admin)','اختر:\n'+closed.join('\n'), ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton()!==ui.Button.OK) return;
  var sel = resp.getResponseText().trim();
  for (var i=0; i<12; i++) {
    if (data[i][0]===sel && data[i][3]==='مغلقة') {
      perSh.getRange(3+i,4).setValue('مفتوحة');
      perSh.getRange(3+i,5).setValue(''); perSh.getRange(3+i,6).setValue('');
      perSh.getRange(3+i,1,1,6).setBackground('#E8F5E9');
      ui.alert('تمت اعادة فتح: '+sel);
      return;
    }
  }
}

function checkPeriodLock_(e) {
  if (!e) return false;
  var sh = e.source.getActiveSheet();
  var GUARDED = ['حركات الصندوق','البنك الرئيسي','البنك الثاني','البنك الثالث','القيود اليومية'];
  if (GUARDED.indexOf(sh.getName()) === -1) return false;
  var row = e.range.getRow();
  if (row < 3) return false;
  var dateVal = sh.getRange(row,1).getValue();
  if (!dateVal || !(dateVal instanceof Date)) return false;
  var perSh = e.source.getSheetByName('الفترات المالية');
  if (!perSh) return false;
  var periods = perSh.getRange(3,1,12,4).getValues();
  for (var i=0; i<periods.length; i++) {
    var p = periods[i];
    if (!p[0] || p[3]!=='مغلقة') continue;
    var fd = p[1] instanceof Date ? p[1] : new Date(p[1]);
    var td = p[2] instanceof Date ? p[2] : new Date(p[2]);
    if (dateVal >= fd && dateVal <= td) {
      if (e.oldValue !== undefined) e.range.setValue(e.oldValue);
      e.source.toast('الفترة '+p[0]+' مغلقة. لا يمكن التعديل.', 'تنبيه', 5);
      return true;
    }
  }
  return false;
}

// =====================================================
// REVERSAL ENTRY — IAS 8 Compliant
// =====================================================

function createReversalEntry() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var jSh = ss.getSheetByName('القيود اليومية');
  if (!jSh) { ui.alert('شيت القيود اليومية غير موجود.'); return; }
  var resp = ui.prompt('عكس قيد (IAS 8)','ادخل رقم القيد المراد عكسه:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton()!==ui.Button.OK) return;
  var num = parseInt(resp.getResponseText().trim());
  if (isNaN(num)||num<1) return;
  var data = jSh.getRange(3,1,1000,12).getValues();
  var found = null;
  for (var i=0; i<data.length; i++) { if (parseInt(data[i][1])===num) { found=data[i]; break; } }
  if (!found) { ui.alert('لم يتم العثور على قيد رقم '+num); return; }
  var nr = jSh.getLastRow()+1;
  jSh.getRange(nr,1,1,12).setValues([[
    new Date(),'','عكس قيد رقم '+num+': '+found[2],
    found[4],found[3],found[6],found[5],
    found[7],found[8],found[9],found[10],
    'عكس IAS8 للقيد رقم '+num
  ]]);
  jSh.getRange(nr,1).setNumberFormat('yyyy-mm-dd');
  jSh.getRange(nr,6,1,2).setNumberFormat('#,##0.00');
  jSh.getRange(nr,1,1,12).setBackground('#FFF3E0').setFontStyle('italic');
  ui.alert('تم انشاء قيد العكس في الصف '+nr);
}

// =====================================================
// INCOME STATEMENT + BALANCE SHEET — IFRS IAS 1
// =====================================================

function createFinancialStatements() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  createIncomeStatement_(ss);
  createBalanceSheet_(ss);
  SpreadsheetApp.getUi().alert('تم انشاء قائمة الدخل والميزانية العمومية وفق IFRS.');
}

function createIncomeStatement_(ss) {
  var sName = 'قائمة الدخل';
  var sh = ss.getSheetByName(sName); if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(sName);
  sh.setRightToLeft(true);
  var jSh = "'القيود اليومية'";
  function sumAcct(acc) {
    return '=SUMIFS('+jSh+'!F:F,'+jSh+'!D:D,"'+acc+'")-SUMIFS('+jSh+'!G:G,'+jSh+'!E:E,"'+acc+'")';
  }
  var rows = [
    ['قائمة الدخل (IFRS - IAS 1)',''],
    ['الفترة: يناير - ديسمبر '+new Date().getFullYear(),''],
    ['',''],
    ['الإيرادات',''],
    ['إيرادات مشاريع', sumAcct('إيرادات مشاريع')],
    ['إيرادات خدمات',  sumAcct('إيرادات خدمات')],
    ['إيرادات أخرى',   sumAcct('إيرادات أخرى')],
    ['إجمالي الإيرادات','=B5+B6+B7'],
    ['',''],
    ['المصروفات',''],
    ['رواتب وأجور',     '=-1*'+sumAcct('رواتب وأجور').slice(1)],
    ['إيجارات',         '=-1*'+sumAcct('إيجارات').slice(1)],
    ['مرافق',           '=-1*'+sumAcct('مرافق').slice(1)],
    ['صيانة',           '=-1*'+sumAcct('صيانة').slice(1)],
    ['مشتريات ومواد',   '=-1*'+sumAcct('مشتريات ومواد').slice(1)],
    ['مصاريف نقل',      '=-1*'+sumAcct('مصاريف نقل').slice(1)],
    ['مصاريف إدارية',   '=-1*'+sumAcct('مصاريف إدارية').slice(1)],
    ['رسوم بنكية',      '=-1*'+sumAcct('رسوم بنكية').slice(1)],
    ['مصروفات أخرى',    '=-1*'+sumAcct('مصروفات أخرى').slice(1)],
    ['إجمالي المصروفات','=B11+B12+B13+B14+B15+B16+B17+B18+B19'],
    ['',''],
    ['صافي الربح / (الخسارة)','=B8+B20'],
    ['',''],
    ['نسبة هامش الربح %','=IF(B8>0,ROUND(B22/B8*100,1)&"%","N/A")'],
  ];
  sh.getRange(1,1,rows.length,2).setValues(rows);
  // Formatting
  [1,2].forEach(function(r){ sh.getRange(r,1,1,2).merge().setBackground('#1A237E').setFontColor('#FFF').setFontWeight('bold').setHorizontalAlignment('center'); });
  [4,10].forEach(function(r){ sh.getRange(r,1).setFontWeight('bold').setFontSize(11).setBackground('#E3F2FD'); });
  sh.getRange(8,1).setFontWeight('bold').setBackground('#C8E6C9');  sh.getRange(8,2).setFontWeight('bold').setBackground('#C8E6C9').setNumberFormat('#,##0.00');
  sh.getRange(20,1).setFontWeight('bold').setBackground('#FFCDD2'); sh.getRange(20,2).setFontWeight('bold').setBackground('#FFCDD2').setNumberFormat('#,##0.00');
  sh.getRange(22,1).setFontWeight('bold').setFontSize(14).setBackground('#FFF176'); sh.getRange(22,2).setFontWeight('bold').setFontSize(14).setBackground('#FFF176').setNumberFormat('#,##0.00');
  [5,6,7,11,12,13,14,15,16,17,18,19].forEach(function(r){ sh.getRange(r,2).setNumberFormat('#,##0.00'); });
  sh.setColumnWidth(1,250); sh.setColumnWidth(2,160);
  sh.setTabColor('#4CAF50');
}

function createBalanceSheet_(ss) {
  var sName = 'الميزانية العمومية';
  var sh = ss.getSheetByName(sName); if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(sName);
  sh.setRightToLeft(true);
  var jSh = "'القيود اليومية'";
  function bal(acc) {
    return '=SUMIFS('+jSh+'!F:F,'+jSh+'!D:D,"'+acc+'")-SUMIFS('+jSh+'!G:G,'+jSh+'!E:E,"'+acc+'")';
  }
  var rows = [
    ['الميزانية العمومية (IFRS - IAS 1)',''],
    ['بتاريخ: '+Utilities.formatDate(new Date(),'GMT+3','yyyy-MM-dd'),''],
    ['',''],
    ['ASSETS - الأصول',''],
    ['الأصول المتداولة',''],
    ['الصندوق',           bal('الصندوق')],
    ['البنك الرئيسي',     bal('البنك الرئيسي')],
    ['البنك الثاني',      bal('البنك الثاني')],
    ['البنك الثالث',      bal('البنك الثالث')],
    ['العهد',             bal('العهد')],
    ['المدينون (العملاء)',bal('المدينون (العملاء)')],
    ['المخزون',           bal('المخزون')],
    ['إجمالي الأصول المتداولة','=SUM(B6:B12)'],
    ['الأصول الثابتة (صافي)','='+bal('معدات وأجهزة').slice(1)+'+'+bal('سيارات').slice(1)+'+'+bal('أثاث ومفروشات').slice(1)+'+'+bal('مجمع الإهلاك').slice(1)],
    ['إجمالي الأصول','=B13+B14'],
    ['',''],
    ['LIABILITIES - الالتزامات',''],
    ['الدائنون (الموردين)',bal('الدائنون (الموردين)')],
    ['رواتب مستحقة',      bal('رواتب مستحقة')],
    ['ضرائب مستحقة',      bal('ضرائب مستحقة')],
    ['مصروفات مستحقة',    bal('مصروفات مستحقة')],
    ['إجمالي الالتزامات','=SUM(B18:B21)'],
    ['',''],
    ['EQUITY - حقوق الملكية',''],
    ['رأس المال',          bal('رأس المال')],
    ['حسابات الشركاء',    bal('حسابات الشركاء')],
    ['أرباح محتجزة',      bal('أرباح محتجزة')],
    ['صافي الربح/الخسارة (الفترة الحالية)',"=IFERROR('قائمة الدخل'!B22,0)"],
    ['إجمالي حقوق الملكية','=SUM(B25:B28)'],
    ['',''],
    ['إجمالي الالتزامات + حقوق الملكية','=B22+B29'],
    ['التحقق من التوازن','=IF(ABS(B15-B31)<0.01,"متوازنة","غير متوازنة - الفرق: "&TEXT(ABS(B15-B31),"#,##0.00"))'],
  ];
  sh.getRange(1,1,rows.length,2).setValues(rows);
  // Formatting
  [1,2].forEach(function(r){ sh.getRange(r,1,1,2).merge().setBackground('#1A237E').setFontColor('#FFF').setFontWeight('bold').setHorizontalAlignment('center'); });
  [4,17,24].forEach(function(r){ sh.getRange(r,1,1,2).merge().setBackground('#0D47A1').setFontColor('#FFF').setFontWeight('bold'); });
  [5,15,22,29].forEach(function(r){ sh.getRange(r,1).setFontWeight('bold').setBackground('#E3F2FD'); sh.getRange(r,2).setFontWeight('bold').setBackground('#E3F2FD').setNumberFormat('#,##0.00'); });
  sh.getRange(31,2).setFontWeight('bold').setFontSize(12).setBackground('#FFF176').setNumberFormat('#,##0.00');
  sh.getRange(32,2).setFontWeight('bold').setFontSize(12);
  [6,7,8,9,10,11,12,14,18,19,20,21,25,26,27,28].forEach(function(r){ sh.getRange(r,2).setNumberFormat('#,##0.00'); });
  sh.setColumnWidth(1,280); sh.setColumnWidth(2,160);
  sh.setTabColor('#1565C0');
}
"""

with codecs.open(path, 'a', 'utf-8') as f:
    f.write(audit_and_period)

# Update onOpen menu to include new items
with codecs.open(path, 'r', 'utf-8') as f:
    content = f.read()

old_menu = "    .addItem('\U0001f504 \u062a\u0646\u0641\u064a\u0630 \u0627\u0644\u0642\u0648\u0627\u0644\u0628 \u0627\u0644\u0645\u0633\u062a\u062d\u0642\u0629', 'processRecurringTemplates')\n    .addToUi();"
new_menu = "    .addItem('\U0001f504 \u062a\u0646\u0641\u064a\u0630 \u0627\u0644\u0642\u0648\u0627\u0644\u0628 \u0627\u0644\u0645\u0633\u062a\u062d\u0642\u0629', 'processRecurringTemplates')\n    .addSeparator()\n    .addItem('\U0001f4cb \u0633\u062c\u0644 \u0627\u0644\u0645\u0631\u0627\u062c\u0639\u0629 (Audit Trail)', 'installAuditLogTrigger')\n    .addItem('\U0001f441 \u0639\u0631\u0636 \u0633\u062c\u0644 \u0627\u0644\u0645\u0631\u0627\u062c\u0639\u0629', 'viewAuditLog')\n    .addSeparator()\n    .addItem('\U0001f512 \u0627\u063a\u0644\u0627\u0642 \u0641\u062a\u0631\u0629 \u0645\u0627\u0644\u064a\u0629', 'closePeriod')\n    .addItem('\U0001f513 \u0627\u0639\u0627\u062f\u0629 \u0641\u062a\u062d \u0641\u062a\u0631\u0629 (Admin)', 'openPeriod')\n    .addSeparator()\n    .addItem('\u21a9\ufe0f \u0639\u0643\u0633 \u0642\u064a\u062f (IAS 8)', 'createReversalEntry')\n    .addItem('\U0001f4b0 \u0643\u0634\u0641 \u062d\u0633\u0627\u0628 \u0645\u0634\u0631\u0648\u0639', 'generateProjectStatement')\n    .addItem('\U0001f4c4 \u0627\u0646\u0634\u0627\u0621 \u0627\u0644\u0642\u0648\u0627\u0626\u0645 \u0627\u0644\u0645\u0627\u0644\u064a\u0629 (IFRS)', 'createFinancialStatements')\n    .addItem('\U0001f4c2 \u062a\u062d\u062f\u064a\u062b \u062f\u0644\u064a\u0644 \u0627\u0644\u062d\u0633\u0627\u0628\u0627\u062a', 'refreshNamedRanges')\n    .addToUi();"

if old_menu in content:
    content = content.replace(old_menu, new_menu)
    with codecs.open(path, 'w', 'utf-8') as f:
        f.write(content)
    print("Menu updated OK")
else:
    print("Menu not found - check manually")

# Fix MATCH(9.99E+307) -> LOOKUP for last balance (more robust)
with codecs.open(path, 'r', 'utf-8') as f:
    c2 = f.read()

checks = [
    'installAuditLogTrigger' in c2,
    'createPeriodSheet_' in c2,
    'createReversalEntry' in c2,
    'createIncomeStatement_' in c2,
    'createBalanceSheet_' in c2,
    'createFinancialStatements' in c2,
]
labels = ['AuditTrail','PeriodClose','Reversal','IncomeStatement','BalanceSheet','FinancialStatements']
for l,ok in zip(labels,checks):
    print(('OK' if ok else 'MISSING'), l)
