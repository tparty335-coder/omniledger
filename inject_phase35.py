# -*- coding: utf-8 -*-
import codecs

with codecs.open(r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js','r','utf-8-sig') as f:
    content = f.read()

# Update menu: add processRecurringTemplates
old_menu = ".addItem('🔒 حماية المعادلات', 'protectAllFormulas')\n    .addToUi();"
new_menu = ".addItem('🔒 حماية المعادلات', 'protectAllFormulas')\n    .addSeparator()\n    .addItem('🔄 تنفيذ القوالب المستحقة', 'processRecurringTemplates')\n    .addToUi();"
if old_menu in content:
    content = content.replace(old_menu, new_menu, 1)
    print('OK: menu updated')
else:
    print('WARN: menu end not found')

# Append Phase 3 + Phase 5 code
phase35 = '''

// ═══════════════════════════════════════════════════════════
// PHASE 3: ENTRY VALIDATION ENGINE
// ═══════════════════════════════════════════════════════════

function validateJournalEntry_(journal, row) {
  var data      = journal.getRange(row, 1, 1, 12).getValues()[0];
  var date      = data[0];
  var debitAcct = data[3];
  var creditAcct= data[4];
  var debitAmt  = parseFloat(data[5]) || 0;
  var creditAmt = parseFloat(data[6]) || 0;
  if (!date && !debitAmt) return true;

  var errors = [];
  if (Math.abs(debitAmt - creditAmt) > 0.01)
    errors.push('⚠️ مدين (' + debitAmt + ') ≠ دائن (' + creditAmt + ')');
  if (debitAcct && creditAcct && debitAcct === creditAcct)
    errors.push('⚠️ لا يمكن تحميل حساب على نفسه');
  if (debitAmt < 0 || creditAmt < 0)
    errors.push('⚠️ المبالغ يجب أن تكون موجبة');

  var noteCell = journal.getRange(row, 12);
  var existing  = noteCell.getValue();
  if (existing && existing.indexOf('🤖') !== -1) return errors.length === 0;

  if (errors.length > 0) {
    journal.getRange(row, 1, 1, 12).setBackground('#FFCDD2');
    noteCell.setValue('❌ ' + errors.join(' | ')).setFontColor('#C62828').setFontWeight('bold');
    return false;
  } else {
    journal.getRange(row, 1, 1, 12).setBackground(null);
    if (!existing || existing.indexOf('❌') !== -1) noteCell.setValue('');
    return true;
  }
}

// ═══════════════════════════════════════════════════════════
// PHASE 5: RECURRING TEMPLATES ENGINE
// ═══════════════════════════════════════════════════════════

function createTemplatesSheet_(ss) {
  var shName = '🔄 القوالب المتكررة';
  var sh = getOrCreate_(ss, shName);
  sh.clear();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();
  sh.setRightToLeft(true);

  sh.getRange(1,1).setValue('🔄 القوالب المتكررة — حركات تلقائية دورية')
    .setFontWeight('bold').setFontSize(13)
    .setBackground(COLORS.primary).setFontColor(COLORS.white);
  sh.getRange(1,1,1,9).merge().setHorizontalAlignment('center');
  sh.setRowHeight(1,40);

  sh.getRange(2,1).setValue('💡 أضف هنا الحركات الدورية — النظام ينفذها تلقائياً عند حلول موعدها.')
    .setFontStyle('italic').setFontSize(9).setFontColor('#546E7A');
  sh.getRange(2,1,1,9).merge();

  var hdrs = ['اسم القالب','البيان','المبلغ','نوع الحركة','تصنيف','مصدر الدفع','تكرار','التاريخ القادم','آخر تنفيذ'];
  sh.getRange(3,1,1,9).setValues([hdrs]);
  fmtHeader_(sh, 3, 9, COLORS.dark);
  setColWidths_(sh, [160,220,120,100,160,120,100,130,130]);

  addDV_(sh, 4, 4, 30, ['منصرف','وارد']);
  addDV_(sh, 4, 7, 30, ['شهري','أسبوعي','ربع سنوي','سنوي','مرة واحدة']);
  addDV_(sh, 4, 6, 30, ['صندوق','بنك رئيسي','بنك ثاني','بنك ثالث']);

  var t = new Date();
  var nm = new Date(t.getFullYear(), t.getMonth()+1, 1);
  sh.getRange(4,1,3,9).setValues([
    ['إيجار المكتب','إيجار شهري',8500,'منصرف','إيجارات','صندوق','شهري',nm,''],
    ['رواتب الموظفين','رواتب شهرية',0,'منصرف','رواتب وأجور','صندوق','شهري',nm,''],
    ['قسط السيارة','قسط شهري',1800,'منصرف','مصاريف إدارية','بنك رئيسي','شهري',nm,''],
  ]);
  sh.getRange(4,3,30,1).setNumberFormat('#,##0.00');
  sh.getRange(4,8,30,2).setNumberFormat('yyyy-mm-dd');

  sh.getRange(35,1).setValue('⚡ الإجمالي الشهري المتوقع')
    .setFontWeight('bold').setBackground('#FFF8E1');
  sh.getRange(35,3).setFormula('=SUMIF(D4:D33,"منصرف",C4:C33)')
    .setFontWeight('bold').setNumberFormat('#,##0.00').setBackground('#FFEBEE');
  sh.setTabColor(COLORS.accent);
  sh.setFrozenRows(3);
}

function processRecurringTemplates() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('🔄 القوالب المتكررة');
  if (!sh) {
    SpreadsheetApp.getUi().alert('لا يوجد شيت القوالب — أعد بناء النظام أولاً.');
    return;
  }

  var today = new Date(); today.setHours(0,0,0,0);
  var data   = sh.getRange(4,1,30,9).getValues();
  var posted = 0;
  var srcMap = {'صندوق':SN.cash,'بنك رئيسي':SN.bank1,'بنك ثاني':SN.bank2,'بنك ثالث':SN.bank3};

  data.forEach(function(row, i) {
    if (!row[0] || !row[7] || !(parseFloat(row[2]) > 0)) return;
    var due = new Date(row[7]); due.setHours(0,0,0,0);
    if (due > today) return;

    var target = ss.getSheetByName(srcMap[row[5]] || SN.cash);
    if (!target) return;

    // Find next empty data row
    var col1 = target.getRange(3,1,500,1).getValues();
    var nr = 503;
    for (var k=0; k<col1.length; k++) { if (!col1[k][0]) { nr=3+k; break; } }

    var isOut = (row[3] === 'منصرف');
    target.getRange(nr,1).setValue(today).setNumberFormat('yyyy-mm-dd');
    target.getRange(nr,4).setValue(row[1] + ' (تلقائي)');
    target.getRange(nr,5).setValue(row[3]);
    target.getRange(nr,14).setValue(isOut ? 0 : row[2]).setNumberFormat('#,##0.00');
    target.getRange(nr,15).setValue(isOut ? row[2] : 0).setNumberFormat('#,##0.00');
    if (isOut) target.getRange(nr,18).setValue(row[4]);
    else       target.getRange(nr,17).setValue(row[4]);

    // Advance next due date
    var nd = new Date(due);
    if      (row[6]==='شهري')       nd.setMonth(nd.getMonth()+1);
    else if (row[6]==='أسبوعي')     nd.setDate(nd.getDate()+7);
    else if (row[6]==='ربع سنوي')   nd.setMonth(nd.getMonth()+3);
    else if (row[6]==='سنوي')       nd.setFullYear(nd.getFullYear()+1);
    else nd = null;

    var sr = 4+i;
    if (nd) sh.getRange(sr,8).setValue(nd).setNumberFormat('yyyy-mm-dd');
    else    sh.getRange(sr,8).setValue('✅ منفذ');
    sh.getRange(sr,9).setValue(today).setNumberFormat('yyyy-mm-dd');
    posted++;
  });

  SpreadsheetApp.getUi().alert(posted > 0
    ? '✅ تم تنفيذ ' + posted + ' قالب متكرر.'
    : '⏳ لا توجد قوالب مستحقة اليوم.');
}
'''

content += phase35

with codecs.open(r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js','w','utf-8-sig') as f:
    f.write(content)

lines = content.count('\n')
print(f'Total lines: {lines}')
print('createTemplatesSheet_:', 'createTemplatesSheet_' in content)
print('processRecurringTemplates:', 'processRecurringTemplates' in content)
print('validateJournalEntry_:', 'validateJournalEntry_' in content)
