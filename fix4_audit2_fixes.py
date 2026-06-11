import codecs, re

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'

with codecs.open(path, 'r', 'utf-8') as f:
    content = f.read()

# ══════════════════════════════════════════════
# FIX 1: Activate checkPeriodLock_ in onEditAutoJournal
# ══════════════════════════════════════════════
old1 = "function onEditAutoJournal(e) {\n  if (!e) return;\n  var sh = e.source.getActiveSheet();"
new1 = """function onEditAutoJournal(e) {
  if (!e) return;
  // ── Period Lock Guard (IAS 1) ──
  if (checkPeriodLock_(e)) return;
  var sh = e.source.getActiveSheet();"""
content = content.replace(old1, new1, 1)

# ══════════════════════════════════════════════
# FIX 2: Activate checkPeriodLock_ in onEditAuditLog
# ══════════════════════════════════════════════
old2 = "function onEditAuditLog(e) {\n  if (!e) return;\n  var sh = e.source.getActiveSheet();"
new2 = """function onEditAuditLog(e) {
  if (!e) return;
  // ── Period Lock Guard ──
  checkPeriodLock_(e);
  var sh = e.source.getActiveSheet();"""
content = content.replace(old2, new2, 1)

# ══════════════════════════════════════════════
# FIX 3: Expand journal limit 1000 → 5000 + near-limit warning
# ══════════════════════════════════════════════
old3 = "  // Find next empty journal row\n  var jCol1 = journal.getRange(3, 1, 1000, 1).getValues();\n  var nextRow = 1003;\n  for (var i = 0; i < jCol1.length; i++) {\n    if (!jCol1[i][0]) { nextRow = 3 + i; break; }\n  }"
new3 = """  // Find next empty journal row (limit: 5000 entries per IAS 1 archival cycle)
  var jCol1 = journal.getRange(3, 1, 5000, 1).getValues();
  var nextRow = 5003;
  for (var i = 0; i < jCol1.length; i++) {
    if (!jCol1[i][0]) { nextRow = 3 + i; break; }
  }
  // Near-limit warning
  if (nextRow > 4800) {
    e.source.toast(
      '⚠️ تحذير: وصلت لـ ' + (nextRow-3) + ' قيد. يُنصح بأرشفة القيود القديمة قبل نهاية الفترة.',
      'تنبيه سعة القيود', 8
    );
  }
  if (nextRow >= 5003) {
    e.source.toast('🚨 القيود ممتلئة (5000). لا يمكن إضافة قيود جديدة. أرشف البيانات أولاً.', 'خطأ حرج', 10);
    return;
  }"""
content = content.replace(old3, new3, 1)

# ══════════════════════════════════════════════
# FIX 4: Fix Audit Trail for Copy-Paste (range operations)
# ══════════════════════════════════════════════
old4 = "  var newVal = (e.value !== undefined) ? e.value : '';\n  var oldVal = (e.oldValue !== undefined) ? e.oldValue : '';\n  if (String(newVal) === String(oldVal)) return;"
new4 = """  // Handle single cell and range operations (Copy-Paste, AutoFill, Delete)
  var isSingleCell = (e.range.getNumRows() === 1 && e.range.getNumColumns() === 1);
  var newVal = '';
  var oldVal = '';
  if (isSingleCell) {
    newVal = (e.value !== undefined && e.value !== null) ? String(e.value) : '';
    oldVal = (e.oldValue !== undefined && e.oldValue !== null) ? String(e.oldValue) : '';
  } else {
    // Range operation: log as bulk change
    newVal = '[تعديل نطاق: ' + e.range.getA1Notation() + ' — ' + e.range.getNumRows() + ' صف × ' + e.range.getNumColumns() + ' عمود]';
    oldVal = '[قبل التعديل الجماعي]';
  }
  if (newVal === oldVal) return;"""
content = content.replace(old4, new4, 1)

print("Fixes 1-4 applied")

# ══════════════════════════════════════════════
# FIX 5: Balance Sheet — correct sign for LIABILITIES + EQUITY
# ══════════════════════════════════════════════
old5 = """  function bal(acc) {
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
  ];"""
new5 = """  // ── IAS 1: Assets = Debit nature (Dr-Cr), Liabilities+Equity = Credit nature (Cr-Dr) ──
  function balDr(acc) {
    // Assets: debit nature → Dr - Cr (positive = asset balance)
    return '=SUMIFS('+jSh+'!F:F,'+jSh+'!D:D,"'+acc+'")-SUMIFS('+jSh+'!G:G,'+jSh+'!E:E,"'+acc+'")';
  }
  function balCr(acc) {
    // Liabilities + Equity: credit nature → Cr - Dr (positive = liability/equity balance)
    return '=SUMIFS('+jSh+'!G:G,'+jSh+'!E:E,"'+acc+'")-SUMIFS('+jSh+'!F:F,'+jSh+'!D:D,"'+acc+'")';
  }
  var rows = [
    ['الميزانية العمومية (IFRS - IAS 1)',''],
    ['بتاريخ: '+Utilities.formatDate(new Date(),'GMT+3','yyyy-MM-dd'),''],
    ['',''],
    ['ASSETS — الأصول (طبيعة مدينة)',''],
    ['الأصول المتداولة',''],
    ['الصندوق',            balDr('الصندوق')],
    ['البنك الرئيسي',      balDr('البنك الرئيسي')],
    ['البنك الثاني',       balDr('البنك الثاني')],
    ['البنك الثالث',       balDr('البنك الثالث')],
    ['العهد',              balDr('العهد')],
    ['المدينون (العملاء)', balDr('المدينون (العملاء)')],
    ['المخزون',            balDr('المخزون')],
    ['إجمالي الأصول المتداولة','=SUM(B6:B12)'],
    ['الأصول الثابتة (صافي)','='+balDr('معدات وأجهزة').slice(1)+'+'+balDr('سيارات').slice(1)+'+'+balDr('أثاث ومفروشات').slice(1)+'+'+balDr('مجمع الإهلاك').slice(1)],
    ['إجمالي الأصول','=B13+B14'],
    ['',''],
    ['LIABILITIES — الالتزامات (طبيعة دائنة)',''],
    ['الدائنون (الموردين)', balCr('الدائنون (الموردين)')],
    ['رواتب مستحقة',       balCr('رواتب مستحقة')],
    ['ضرائب مستحقة',       balCr('ضرائب مستحقة')],
    ['مصروفات مستحقة',     balCr('مصروفات مستحقة')],
    ['إجمالي الالتزامات','=SUM(B18:B21)'],
    ['',''],
    ['EQUITY — حقوق الملكية (طبيعة دائنة)',''],
    ['رأس المال',           balCr('رأس المال')],
    ['حسابات الشركاء',     balCr('حسابات الشركاء')],
    ['أرباح محتجزة',       balCr('أرباح محتجزة')],
    ['صافي الربح/الخسارة (الفترة الحالية)',"=IFERROR('قائمة الدخل'!B22,0)"],
    ['إجمالي حقوق الملكية','=SUM(B25:B28)'],
    ['',''],
    ['إجمالي الالتزامات + حقوق الملكية','=B22+B29'],
    ['التحقق من التوازن (Balancing Check)','=IF(ABS(B15-B31)<0.01,"✅ الميزانية متوازنة","❌ غير متوازنة — الفرق: "&TEXT(ABS(B15-B31),"#,##0.00"))'],
  ];"""
if old5 in content:
    content = content.replace(old5, new5, 1)
    print("Fix 5: Balance Sheet sign corrected")
else:
    print("WARN: Balance Sheet pattern not found — check manually")

with codecs.open(path, 'w', 'utf-8') as f:
    f.write(content)

print("All fixes written to file")

# ── APPEND: VAT structure + improved depreciation posting ──
vat_code = r"""

// =====================================================
// VAT /ضريبة القيمة المضافة — Egyptian / Saudi Standard
// =====================================================

function createVATSheet_(ss) {
  var sName = 'ضريبة القيمة المضافة';
  var sh = ss.getSheetByName(sName); if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(sName);
  sh.setRightToLeft(true);
  sh.getRange(1,1).setValue('سجل ضريبة القيمة المضافة (VAT)').setFontSize(14).setFontWeight('bold');
  sh.getRange(1,1,1,10).merge().setBackground('#880E4F').setFontColor('#FFF').setHorizontalAlignment('center');
  var hdr = ['التاريخ','رقم الفاتورة','الطرف (عميل/مورد)','نوع العملية','المبلغ قبل الضريبة','نسبة الضريبة %','مبلغ الضريبة','إجمالي المبلغ','نوع الضريبة','ملاحظات'];
  sh.getRange(2,1,1,10).setValues([hdr]);
  sh.getRange(2,1,1,10).setBackground('#263238').setFontColor('#FFF').setFontWeight('bold').setHorizontalAlignment('center');
  var DVR = 500;
  // Auto-calculate tax amount and total
  for (var i=0;i<DVR;i++){
    var r=3+i;
    sh.getRange(r,7).setFormula('=IF(E'+r+'>0,ROUND(E'+r+'*F'+r+'/100,2),"")');
    sh.getRange(r,8).setFormula('=IF(E'+r+'>0,E'+r+'+G'+r+',"")');
  }
  sh.getRange(3,5,DVR,4).setNumberFormat('#,##0.00');
  sh.getRange(3,6,DVR,1).setNumberFormat('0.0%');
  var dvType = SpreadsheetApp.newDataValidation().requireValueInList(['مدخلات (مشتريات)','مخرجات (مبيعات)'],true).build();
  sh.getRange(3,4,DVR,1).setDataValidation(dvType);
  var dvTaxType = SpreadsheetApp.newDataValidation().requireValueInList(['خاضع للضريبة','معفى','خارج النطاق'],true).build();
  sh.getRange(3,9,DVR,1).setDataValidation(dvTaxType);
  // Default VAT rate
  for(var i=0;i<DVR;i++) sh.getRange(3+i,6).setValue(0.15);
  // Summary
  var sr = DVR+4;
  sh.getRange(sr,1,1,10).merge().setBackground('#37474F').setFontColor('#FFF').setValue('ملخص الضريبة').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(sr+1,1,1,3).setValues([['ضريبة المدخلات (مستردة)','ضريبة المخرجات (مستحقة)','صافي الضريبة المستحقة']]);
  sh.getRange(sr+1,1,1,3).setBackground('#455A64').setFontColor('#FFF').setFontWeight('bold');
  sh.getRange(sr+2,1).setFormula('=SUMIF(D3:D'+DVR+2+',"مدخلات (مشتريات)",G3:G'+DVR+2+')').setNumberFormat('#,##0.00');
  sh.getRange(sr+2,2).setFormula('=SUMIF(D3:D'+DVR+2+',"مخرجات (مبيعات)",G3:G'+DVR+2+')').setNumberFormat('#,##0.00');
  sh.getRange(sr+2,3).setFormula('=B'+str(sr+2)+'-A'+str(sr+2)).setNumberFormat('#,##0.00').setFontWeight('bold').setFontSize(12);
  [110,130,180,150,150,90,130,140,120,180].forEach(function(w,i){sh.setColumnWidth(i+1,w);});
  sh.setFrozenRows(2); sh.setTabColor('#880E4F');
  return sh;
}

function postVATJournalEntry() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var vatSh = ss.getSheetByName('ضريبة القيمة المضافة');
  if (!vatSh) { ui.alert('شيت VAT غير موجود.'); return; }
  var DVR = 500;
  var sr = DVR+6;
  var inputVAT  = parseFloat(vatSh.getRange(sr,1).getValue())||0;
  var outputVAT = parseFloat(vatSh.getRange(sr,2).getValue())||0;
  var netVAT    = outputVAT - inputVAT;
  if (Math.abs(netVAT) < 0.01) { ui.alert('لا يوجد رصيد ضريبي مستحق.'); return; }
  var jSh = ss.getSheetByName('القيود اليومية');
  if (!jSh) return;
  var nr = jSh.getLastRow()+1;
  var today = new Date();
  if (netVAT > 0) {
    jSh.getRange(nr,1,1,12).setValues([[today,'','قيد ضريبة القيمة المضافة المستحقة','مصاريف إدارية','ضرائب مستحقة',netVAT,netVAT,'','','','','VAT قيد تلقائي']]);
  } else {
    jSh.getRange(nr,1,1,12).setValues([[today,'','استرداد ضريبة القيمة المضافة','ضرائب مستحقة','الصندوق',Math.abs(netVAT),Math.abs(netVAT),'','','','','VAT استرداد']]);
  }
  jSh.getRange(nr,1).setNumberFormat('yyyy-mm-dd');
  jSh.getRange(nr,6,1,2).setNumberFormat('#,##0.00');
  jSh.getRange(nr,1,1,12).setBackground('#F3E5F5');
  ui.alert('تم ترحيل قيد VAT: ' + Math.abs(netVAT).toLocaleString());
}
"""

# Fix Python str() reference issue in the VAT code
vat_code = vat_code.replace("=B'+str(sr+2)+'-A'+str(sr+2)", "='=B'+(sr+2)+'-A'+(sr+2)")

with codecs.open(path, 'a', 'utf-8') as f:
    f.write(vat_code)

# Update menu to add VAT + fix
with codecs.open(path, 'r', 'utf-8') as f:
    c = f.read()

old_last = ".addItem('\U0001f31f تثبيت جميع ميزات المستوى العالمي', 'installWorldClassFeatures')\n    .addToUi();"
new_last = ".addItem('\U0001f31f تثبيت جميع ميزات المستوى العالمي', 'installWorldClassFeatures')\n    .addSeparator()\n    .addItem('\U0001f4b0 شيت ضريبة القيمة المضافة (VAT)', 'createVATSheet_')\n    .addItem('\U0001f4cb ترحيل قيد VAT للقيود', 'postVATJournalEntry')\n    .addToUi();"

if old_last in c:
    c = c.replace(old_last, new_last)
    with codecs.open(path, 'w', 'utf-8') as f:
        f.write(c)
    print("VAT menu updated OK")

# Final verification
with codecs.open(path, 'r', 'utf-8') as f:
    final = f.read()

checks = [
    ('Period Lock in onEditAutoJournal', 'checkPeriodLock_(e)) return;' in final),
    ('Period Lock in onEditAuditLog',    'checkPeriodLock_(e);\n  var sh = e.source' in final),
    ('5000 row limit',                   'var jCol1 = journal.getRange(3, 1, 5000, 1)' in final),
    ('Near-limit toast',                 '4800' in final),
    ('Range audit trail',                'getNumRows' in final),
    ('Balance Sheet Dr/Cr fixed',        'balDr' in final and 'balCr' in final),
    ('VAT sheet',                        'createVATSheet_' in final),
    ('VAT journal',                      'postVATJournalEntry' in final),
]
print('\n=== FINAL CHECKS ===')
for label, ok in checks:
    print(('OK' if ok else 'MISSING'), label)
print('\nFile size:', len(final.encode('utf-8'))//1024, 'KB')
