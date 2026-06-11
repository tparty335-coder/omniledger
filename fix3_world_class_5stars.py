import codecs

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'

new_code = r"""

// =====================================================
// MULTI-CURRENCY — IAS 21 Compliant
// =====================================================

function createCurrencySheet_(ss) {
  var sName = 'اسعار الصرف';
  var sh = ss.getSheetByName(sName); if (sh) return sh;
  sh = ss.insertSheet(sName);
  sh.setRightToLeft(true);
  sh.getRange(1,1).setValue('جدول اسعار الصرف (IAS 21)').setFontSize(14).setFontWeight('bold');
  sh.getRange(1,1,1,5).merge().setBackground('#004D40').setFontColor('#FFF').setHorizontalAlignment('center');
  sh.getRange(2,1,1,5).setValues([['العملة','الرمز','سعر الصرف مقابل العملة الرئيسية','تاريخ آخر تحديث','ملاحظات']]);
  sh.getRange(2,1,1,5).setBackground('#263238').setFontColor('#FFF').setFontWeight('bold');
  var currencies = [
    ['الريال السعودي','SAR',1.00,new Date(),'العملة الرئيسية'],
    ['الدولار الأمريكي','USD',3.75,new Date(),''],
    ['اليورو','EUR',4.10,new Date(),''],
    ['الجنيه الاسترليني','GBP',4.80,new Date(),''],
    ['الدرهم الاماراتي','AED',1.02,new Date(),''],
    ['الجنيه المصري','EGP',0.077,new Date(),''],
  ];
  sh.getRange(3,1,currencies.length,5).setValues(currencies);
  sh.getRange(3,3,currencies.length,1).setNumberFormat('#,##0.0000');
  sh.getRange(3,4,currencies.length,1).setNumberFormat('yyyy-mm-dd');
  [150,70,200,140,200].forEach(function(w,i){ sh.setColumnWidth(i+1,w); });
  ss.setNamedRange('rng_Currencies', sh.getRange(3,1,currencies.length,3));
  sh.setFrozenRows(2); sh.setTabColor('#004D40');
  return sh;
}

function convertCurrency(amount, fromCurrency, toCurrency) {
  // Returns amount converted to toCurrency
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var curSh = ss.getSheetByName('اسعار الصرف');
  if (!curSh) return amount;
  var data = curSh.getRange(3,1,10,3).getValues();
  var fromRate = 1, toRate = 1;
  data.forEach(function(r){
    if (r[1]===fromCurrency) fromRate = r[2];
    if (r[1]===toCurrency)   toRate   = r[2];
  });
  return (toRate > 0) ? amount * fromRate / toRate : amount;
}

// =====================================================
// FIXED ASSETS REGISTER + DEPRECIATION — IAS 16 / IAS 36
// =====================================================

function createFixedAssetsSheet_(ss) {
  var sName = 'الاصول الثابتة';
  var sh = ss.getSheetByName(sName);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(sName);
  sh.setRightToLeft(true);
  sh.getRange(1,1).setValue('سجل الاصول الثابتة (IAS 16)').setFontSize(14).setFontWeight('bold');
  sh.getRange(1,1,1,14).merge().setBackground('#1A237E').setFontColor('#FFF').setHorizontalAlignment('center');

  var headers = [
    'كود الاصل','اسم الاصل','الفئة','تاريخ الشراء',
    'التكلفة الاصلية','القيمة المتبقية','العمر الانتاجي (سنة)',
    'طريقة الاهلاك','الاهلاك السنوي','الاهلاك المتراكم',
    'القيمة الدفترية','حالة الاصل','الموقع','ملاحظات'
  ];
  sh.getRange(2,1,1,14).setValues([headers]);
  sh.getRange(2,1,1,14).setBackground('#263238').setFontColor('#FFF').setFontWeight('bold').setHorizontalAlignment('center');

  var DR = 50;
  // Auto-formulas per row
  for (var i = 0; i < DR; i++) {
    var r = 3 + i;
    // Annual depreciation = (Cost - Residual) / Useful Life
    sh.getRange(r, 9).setFormula(
      '=IF(E'+r+'>0,IF(H'+r+'="القسط الثابت",(E'+r+'-F'+r+')/G'+r+',IF(H'+r+'="رصيد متناقص",(E'+r+'-J'+r+')*2/G'+r+',"")),"")'
    );
    // Accumulated depreciation based on years since purchase
    sh.getRange(r, 10).setFormula(
      '=IF(E'+r+'>0,MIN(ROUND(I'+r+'*IF(D'+r+'="","",YEARFRAC(D'+r+',TODAY())),2),E'+r+'-F'+r+'),"")'
    );
    // Book value = Cost - Accumulated depreciation
    sh.getRange(r, 11).setFormula('=IF(E'+r+'>0,E'+r+'-J'+r+',"")'  );
  }

  sh.getRange(3, 5, DR, 7).setNumberFormat('#,##0.00');
  sh.getRange(3, 4, DR, 1).setNumberFormat('yyyy-mm-dd');

  var dvMethod = SpreadsheetApp.newDataValidation()
    .requireValueInList(['القسط الثابت','رصيد متناقص','وحدات الانتاج'],true).build();
  sh.getRange(3, 8, DR, 1).setDataValidation(dvMethod);

  var dvStatus = SpreadsheetApp.newDataValidation()
    .requireValueInList(['نشط','مباع','خردة','محجوز'],true).build();
  sh.getRange(3, 12, DR, 1).setDataValidation(dvStatus);

  // Conditional: low book value = red
  var rule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThanOrEqualTo(0).setBackground('#FFCDD2')
    .setRanges([sh.getRange('K3:K52')]).build();
  sh.setConditionalFormatRules([rule]);

  // Summary
  var sumRow = DR + 4;
  sh.getRange(sumRow, 1, 1, 14).merge().setBackground('#37474F').setFontColor('#FFF')
    .setValue('ملخص الاصول الثابتة').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(sumRow+1, 1, 1, 4).setValues([['اجمالي التكلفة','اجمالي الاهلاك المتراكم','اجمالي القيمة الدفترية','عدد الاصول النشطة']]);
  sh.getRange(sumRow+1,1,1,4).setBackground('#455A64').setFontColor('#FFF').setFontWeight('bold');
  sh.getRange(sumRow+2, 1).setFormula('=SUM(E3:E'+DR+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  sh.getRange(sumRow+2, 2).setFormula('=SUM(J3:J'+DR+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  sh.getRange(sumRow+2, 3).setFormula('=SUM(K3:K'+DR+')').setNumberFormat('#,##0.00').setFontWeight('bold').setBackground('#FFF9C4');
  sh.getRange(sumRow+2, 4).setFormula('=COUNTIF(L3:L'+DR+',"نشط")').setFontWeight('bold');

  [80,180,130,120,130,130,130,130,130,130,130,90,120,180].forEach(function(w,i){ sh.setColumnWidth(i+1,w); });
  sh.setFrozenRows(2); sh.setTabColor('#1A237E');
  return sh;
}

function postDepreciationEntry() {
  // Auto-post monthly depreciation to journal
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var fixSh = ss.getSheetByName('الاصول الثابتة');
  if (!fixSh) { ui.alert('شيت الاصول الثابتة غير موجود.'); return; }
  var jSh = ss.getSheetByName('القيود اليومية');
  if (!jSh) { ui.alert('شيت القيود اليومية غير موجود.'); return; }

  var data = fixSh.getRange(3,1,50,11).getValues();
  var today = new Date();
  var monthlyDep = 0;
  var assets = [];
  data.forEach(function(r){
    if (!r[0] || !r[4] || r[11]==='مباع' || r[11]==='خردة') return;
    var annual = parseFloat(r[8]) || 0;
    var monthly = annual / 12;
    if (monthly > 0) { monthlyDep += monthly; assets.push(r[1]); }
  });

  if (monthlyDep <= 0) { ui.alert('لا يوجد اهلاك شهري مستحق.'); return; }

  var nr = jSh.getLastRow() + 1;
  jSh.getRange(nr,1,1,12).setValues([[
    today, '',
    'اهلاك شهري - ' + assets.slice(0,3).join(' + ') + (assets.length>3?' +...':''),
    'مصاريف إدارية', 'مجمع الإهلاك',
    monthlyDep, monthlyDep,
    '', '', '', '',
    'اهلاك تلقائي IAS16 - ' + Utilities.formatDate(today,'GMT+3','yyyy-MM-dd')
  ]]);
  jSh.getRange(nr,1).setNumberFormat('yyyy-mm-dd');
  jSh.getRange(nr,6,1,2).setNumberFormat('#,##0.00');
  jSh.getRange(nr,1,1,12).setBackground('#F3E5F5').setFontStyle('italic');

  ui.alert('تم ترحيل قيد الاهلاك الشهري:\n' + monthlyDep.toLocaleString() + '\nللاصول: ' + assets.length + ' اصل');
}

// =====================================================
// 4-EYES APPROVAL (Maker-Checker) — Internal Controls
// =====================================================

function createApprovalSheet_(ss) {
  var sName = 'قيد الاعتماد';
  var sh = ss.getSheetByName(sName);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(sName);
  sh.setRightToLeft(true);
  sh.getRange(1,1).setValue('نظام الاعتماد الثنائي (4-Eyes Principle)').setFontSize(14).setFontWeight('bold');
  sh.getRange(1,1,1,10).merge().setBackground('#B71C1C').setFontColor('#FFF').setHorizontalAlignment('center');

  var headers = ['رقم','التاريخ','المُدخِل','الشيت المصدر','وصف الحركة','المبلغ','حالة الاعتماد','المُعتمِد','تاريخ الاعتماد','ملاحظات'];
  sh.getRange(2,1,1,10).setValues([headers]);
  sh.getRange(2,1,1,10).setBackground('#263238').setFontColor('#FFF').setFontWeight('bold').setHorizontalAlignment('center');

  var dvStatus = SpreadsheetApp.newDataValidation()
    .requireValueInList(['قيد المراجعة','معتمد','مرفوض'],true).build();
  sh.getRange(3,7,500,1).setDataValidation(dvStatus);

  // Conditional formatting
  [
    {formula:'=G3="معتمد"',   bg:'#E8F5E9'},
    {formula:'=G3="مرفوض"',  bg:'#FFEBEE'},
    {formula:'=G3="قيد المراجعة"', bg:'#FFF9C4'},
  ].forEach(function(rule){
    var r = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(rule.formula).setBackground(rule.bg)
      .setRanges([sh.getRange('A3:J502')]).build();
    var rules = sh.getConditionalFormatRules(); rules.push(r);
    sh.setConditionalFormatRules(rules);
  });

  [50,110,200,150,250,130,130,200,130,200].forEach(function(w,i){ sh.setColumnWidth(i+1,w); });
  sh.setFrozenRows(2); sh.setTabColor('#B71C1C');
  return sh;
}

function submitForApproval() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var sh = ss.getActiveSheet();
  var row = sh.getActiveRange().getRow();
  if (row < 3) { ui.alert('اختر صف حركة صالح.'); return; }

  var user = Session.getEffectiveUser().getEmail();
  var date = sh.getRange(row,1).getValue();
  var desc = sh.getRange(row,4).getValue(); // البيان
  var amtIn  = parseFloat(sh.getRange(row,14).getValue())||0;
  var amtOut = parseFloat(sh.getRange(row,15).getValue())||0;
  var amt = amtIn || amtOut;

  var apSh = ss.getSheetByName('قيد الاعتماد') || createApprovalSheet_(ss);
  var nr = Math.max(apSh.getLastRow()+1, 3);
  var num = nr - 2;
  apSh.getRange(nr,1,1,10).setValues([[
    num, new Date(), user, sh.getName(), desc, amt, 'قيد المراجعة', '', '', ''
  ]]);
  apSh.getRange(nr,2).setNumberFormat('yyyy-mm-dd');
  apSh.getRange(nr,6).setNumberFormat('#,##0.00');
  apSh.getRange(nr,9).setNumberFormat('yyyy-mm-dd');

  ui.alert('تم ارسال الحركة للاعتماد.\nرقم الطلب: ' + num + '\nانتظر موافقة المدقق.');
}

function approveEntry() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var apSh = ss.getSheetByName('قيد الاعتماد');
  if (!apSh) { ui.alert('لا يوجد طلبات اعتماد.'); return; }
  var sh = apSh;
  var row = sh.getActiveRange().getRow();
  if (row < 3) { ui.alert('اختر صف طلب.'); return; }

  var status = sh.getRange(row,7).getValue();
  if (status !== 'قيد المراجعة') { ui.alert('هذا الطلب ليس في انتظار الاعتماد.'); return; }

  var submitter = sh.getRange(row,3).getValue();
  var currentUser = Session.getEffectiveUser().getEmail();
  if (submitter === currentUser) {
    ui.alert('لا يمكنك اعتماد طلب قمت بادخاله انت.\nيجب ان يعتمده مستخدم آخر. (4-Eyes Principle)');
    return;
  }

  var resp = ui.alert('تاكيد الاعتماد', 'هل تريد اعتماد هذا الطلب؟', ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;

  sh.getRange(row,7).setValue('معتمد');
  sh.getRange(row,8).setValue(currentUser);
  sh.getRange(row,9).setValue(new Date()).setNumberFormat('yyyy-mm-dd');
  sh.getRange(row,1,1,10).setBackground('#E8F5E9');
  ui.alert('تم الاعتماد بنجاح.');
}

function rejectEntry() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var sh = ss.getSheetByName('قيد الاعتماد');
  if (!sh) return;
  var row = sh.getActiveRange().getRow();
  if (row < 3) return;
  var resp = ui.prompt('سبب الرفض', 'ادخل سبب الرفض:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  sh.getRange(row,7).setValue('مرفوض');
  sh.getRange(row,8).setValue(Session.getEffectiveUser().getEmail());
  sh.getRange(row,9).setValue(new Date()).setNumberFormat('yyyy-mm-dd');
  sh.getRange(row,10).setValue(resp.getResponseText());
  sh.getRange(row,1,1,10).setBackground('#FFEBEE');
  ui.alert('تم رفض الطلب.');
}

// =====================================================
// INSTALL ALL NEW SHEETS (call once)
// =====================================================

function installWorldClassFeatures() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  createCurrencySheet_(ss);
  SpreadsheetApp.flush();
  createFixedAssetsSheet_(ss);
  SpreadsheetApp.flush();
  createApprovalSheet_(ss);
  SpreadsheetApp.flush();
  createPeriodSheet_(ss);
  SpreadsheetApp.flush();
  createFinancialStatements();
  SpreadsheetApp.flush();
  installAuditLogTrigger();
  SpreadsheetApp.getUi().alert('تم تثبيت جميع ميزات المستوى العالمي.\n- اسعار الصرف (IAS 21)\n- الاصول الثابتة والاهلاك (IAS 16)\n- نظام الاعتماد الثنائي (4-Eyes)\n- قائمة الدخل والميزانية العمومية (IAS 1)\n- سجل المراجعة (ISO 27001)\n- ادارة الفترات المالية (IAS 1)');
}
"""

with codecs.open(path, 'a', 'utf-8') as f:
    f.write(new_code)

# Update menu
with codecs.open(path, 'r', 'utf-8') as f:
    content = f.read()

old_last = ".addItem('\U0001f4c2 \u062a\u062d\u062f\u064a\u062b \u062f\u0644\u064a\u0644 \u0627\u0644\u062d\u0633\u0627\u0628\u0627\u062a', 'refreshNamedRanges')\n    .addToUi();"
new_last = ".addItem('\U0001f4c2 \u062a\u062d\u062f\u064a\u062b \u062f\u0644\u064a\u0644 \u0627\u0644\u062d\u0633\u0627\u0628\u0627\u062a', 'refreshNamedRanges')\n    .addSeparator()\n    .addItem('\U0001f3e6 \u0627\u0633\u0639\u0627\u0631 \u0627\u0644\u0635\u0631\u0641 (IAS 21)', 'createCurrencySheet_')\n    .addItem('\U0001f3d7 \u0627\u0644\u0627\u0635\u0648\u0644 \u0627\u0644\u062b\u0627\u0628\u062a\u0629 \u0648\u0627\u0644\u0627\u0647\u0644\u0627\u0643 (IAS 16)', 'createFixedAssetsSheet_')\n    .addItem('\u23ec \u062a\u0631\u062d\u064a\u0644 \u0642\u064a\u062f \u0627\u0644\u0627\u0647\u0644\u0627\u0643 \u0627\u0644\u0634\u0647\u0631\u064a', 'postDepreciationEntry')\n    .addSeparator()\n    .addItem('\u270f \u0627\u0631\u0633\u0627\u0644 \u0644\u0644\u0627\u0639\u062a\u0645\u0627\u062f (Maker)', 'submitForApproval')\n    .addItem('\u2705 \u0627\u0639\u062a\u0645\u0627\u062f (Checker)', 'approveEntry')\n    .addItem('\u274c \u0631\u0641\u0636 \u0627\u0644\u0637\u0644\u0628', 'rejectEntry')\n    .addSeparator()\n    .addItem('\U0001f31f \u062a\u062b\u0628\u064a\u062a \u062c\u0645\u064a\u0639 \u0645\u064a\u0632\u0627\u062a \u0627\u0644\u0645\u0633\u062a\u0648\u0649 \u0627\u0644\u0639\u0627\u0644\u0645\u064a', 'installWorldClassFeatures')\n    .addToUi();"

if old_last in content:
    content = content.replace(old_last, new_last)
    with codecs.open(path, 'w', 'utf-8') as f:
        f.write(content)
    print("Menu updated OK")

# Verify
with codecs.open(path, 'r', 'utf-8') as f:
    c = f.read()

items = ['createCurrencySheet_','createFixedAssetsSheet_','postDepreciationEntry',
         'submitForApproval','approveEntry','rejectEntry','installWorldClassFeatures']
for item in items:
    print(('OK' if item in c else 'MISSING'), item)
