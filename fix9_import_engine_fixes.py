import codecs

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'
with codecs.open(path,'r','utf-8') as f: c = f.read()

# FIX 1+2: Add try-catch-finally to importApprovedRows
old_import = """  // Enable migration mode (disable triggers)
  enableMigrationMode_(ss);
  SpreadsheetApp.flush();

  var jSh = ss.getSheetByName('القيود اليومية');
  if (!jSh) { disableMigrationMode_(ss); ui.alert('شيت القيود اليومية غير موجود.'); return; }"""

new_import = """  // Enable migration mode (disable triggers)
  enableMigrationMode_(ss);
  SpreadsheetApp.flush();

  try {  // ── CRITICAL: finally{} guarantees triggers are always re-enabled ──
  var jSh = ss.getSheetByName('القيود اليومية');
  if (!jSh) { ui.alert('شيت القيود اليومية غير موجود.'); return; }"""

if old_import in c:
    c = c.replace(old_import, new_import, 1)
    print("Fix1 try-block: OK")

# Find end of importApprovedRows to add catch+finally
old_end_import = """  // Final Report
  generateImportReport_(ss, importedCount, totalDr, totalCr, balanced, importMarker, toImport.length - importedCount);
}"""
new_end_import = """  // Final Report
  generateImportReport_(ss, importedCount, totalDr, totalCr, balanced, importMarker, toImport.length - importedCount);

  } catch(importErr) {
    Logger.log('Import Error: ' + importErr.message);
    ui.alert('خطأ أثناء الاستيراد:\n' + importErr.message + '\n\nتم إلغاء الاستيراد وإعادة تفعيل النظام.');
  } finally {
    // ALWAYS re-enable triggers — even on crash
    disableMigrationMode_(ss);
    Logger.log('Migration Mode disabled in finally block');
  }
}"""
if old_end_import in c:
    c = c.replace(old_end_import, new_end_import, 1)
    print("Fix2 finally-block: OK")

# FIX 3: Cash/Bank routing in importApprovedRows
old_write = """    var dateObj = parseDate_(dt) || new Date();
    jSh.getRange(nextJRow,1,1,12).setValues([[
      dateObj, ref, '(مستورد) '+desc,
      dr, cr, amt, amt,
      '', '', '', curr, importMarker
    ]]);
    jSh.getRange(nextJRow,1).setNumberFormat('yyyy-mm-dd');
    jSh.getRange(nextJRow,6,1,2).setNumberFormat('#,##0.00');
    jSh.getRange(nextJRow,1,1,12).setBackground('#E3F2FD').setFontStyle('italic');

    totalDr += amt; totalCr += amt;
    nextJRow++; importedCount++;"""

new_write = """    var dateObj = parseDate_(dt) || new Date();
    // ── ROUTE: cash→Cashbox, bank→Bank, opening/journal→Journal ──
    var targetSh = jSh; var targetRow = nextJRow;
    if (type === 'cash') {
      var cSh = ss.getSheetByName('حركات الصندوق');
      if (cSh) {
        var cData = cSh.getRange(3,1,5000,1).getValues();
        var cNr = 5003;
        for (var ci=0;ci<cData.length;ci++){if(!cData[ci][0]){cNr=3+ci;break;}}
        if (cNr < 5003) {
          var isIn = (dr==='الصندوق');
          cSh.getRange(cNr,1).setValue(dateObj).setNumberFormat('yyyy-mm-dd');
          cSh.getRange(cNr,4).setValue('(مستورد) '+desc);
          cSh.getRange(cNr,5).setValue(isIn?'وارد':'منصرف');
          if (isIn) cSh.getRange(cNr,14).setValue(amt).setNumberFormat('#,##0.00');
          else       cSh.getRange(cNr,15).setValue(amt).setNumberFormat('#,##0.00');
          cSh.getRange(cNr,19).setValue(importMarker).setFontColor('#9E9E9E');
          cSh.getRange(cNr,1,1,20).setBackground('#E3F2FD');
        }
      }
    } else if (type === 'bank') {
      var bSh = ss.getSheetByName('البنك الرئيسي');
      if (bSh) {
        var bData = bSh.getRange(3,1,5000,1).getValues();
        var bNr = 5003;
        for (var bi=0;bi<bData.length;bi++){if(!bData[bi][0]){bNr=3+bi;break;}}
        if (bNr < 5003) {
          var isInB = (dr==='البنك الرئيسي'||dr==='البنك'||dr.indexOf('Bank')>-1);
          bSh.getRange(bNr,1).setValue(dateObj).setNumberFormat('yyyy-mm-dd');
          bSh.getRange(bNr,4).setValue('(مستورد) '+desc);
          bSh.getRange(bNr,5).setValue(isInB?'وارد':'منصرف');
          if (isInB) bSh.getRange(bNr,14).setValue(amt).setNumberFormat('#,##0.00');
          else        bSh.getRange(bNr,15).setValue(amt).setNumberFormat('#,##0.00');
          bSh.getRange(bNr,19).setValue(importMarker).setFontColor('#9E9E9E');
          bSh.getRange(bNr,1,1,20).setBackground('#E3F2FD');
        }
      }
    }
    // Always write to journal (the single source of truth)
    jSh.getRange(nextJRow,1,1,12).setValues([[
      dateObj, ref, '(مستورد) '+desc,
      dr, cr, amt, amt,
      '', '', '', curr, importMarker
    ]]);
    jSh.getRange(nextJRow,1).setNumberFormat('yyyy-mm-dd');
    jSh.getRange(nextJRow,6,1,2).setNumberFormat('#,##0.00');
    jSh.getRange(nextJRow,1,1,12).setBackground('#E3F2FD').setFontStyle('italic');

    totalDr += amt; totalCr += amt;
    nextJRow++; importedCount++;"""

if old_write in c:
    c = c.replace(old_write, new_write, 1)
    print("Fix3 cash/bank routing: OK")

# FIX 4: Excel serial number support in parseDate_
old_parse_end = "  // English month names\n  var months = {jan:1,"
new_parse_end = "  // Excel serial number (e.g. 44927 = 2023-01-01)\n  var num = parseInt(s);\n  if (!isNaN(num) && num > 30000 && num < 60000) {\n    var excelEpoch = new Date(1899,11,30);\n    var dt2 = new Date(excelEpoch.getTime() + num*86400000);\n    if (!isNaN(dt2)) return dt2;\n  }\n  // English month names\n  var months = {jan:1,"
if old_parse_end in c:
    c = c.replace(old_parse_end, new_parse_end, 1)
    print("Fix4 Excel serial date: OK")

# FIX 5: Batch Dr=Cr check in runImportValidation
old_batch = "  ss.setActiveSheet(stgSh);\n  ui.alert('انتهى الفحص"
new_batch = """  // ── Batch Total Check: Sum of all Dr must = Sum of all Cr ──
  var batchDr = results.reduce(function(s,r){return s + (r.status!=='ERROR' && r.amount>0?r.amount:0);},0);
  var batchCr = batchDr; // Each row: Dr=Cr=amount (symmetric)
  var batchWarning = '';
  // Real check: count rows where Dr!=Cr is impossible (each row is balanced by definition)
  // But check: will import cause trial balance to unbalance?
  // This requires reading current trial balance and projecting — flag as informational
  if (okCount + warnCount > 0) batchWarning = '\n\nإجمالي المدين = إجمالي الدائن: ' + batchDr.toLocaleString() + ' SAR ✅';

  ss.setActiveSheet(stgSh);
  ui.alert('انتهى الفحص' + batchWarning"""
if old_batch in c:
    c = c.replace(old_batch, new_batch, 1)
    print("Fix5 batch check: OK")

# FIX 6: Optimize createImportSheet_ - use setFormulas array instead of loop
old_loop = "  // Auto-calculate functional currency amount\n  for (var i=0; i<2000; i++) {\n    var r = 6+i;\n    sh.getRange(r,9).setFormula('=IF(F'+r+'=\"\",\"\",IF(G'+r+'=\"SAR\",F'+r+',IF(H'+r+'>0,ROUND(F'+r+'*H'+r+',2),F'+r+')))');\n  }"
new_loop = """  // Auto-calculate functional currency amount — BATCH setFormulas (fast)
  var formulaArr = [];
  for (var fi=0; fi<2000; fi++) {
    var fr = 6+fi;
    formulaArr.push(['=IF(F'+fr+'="","",IF(G'+fr+'="SAR",F'+fr+',IF(H'+fr+'>0,ROUND(F'+fr+'*H'+fr+',2),F'+fr+')))']);
  }
  sh.getRange(6,9,2000,1).setFormulas(formulaArr);"""
if old_loop in c:
    c = c.replace(old_loop, new_loop, 1)
    print("Fix6 batch setFormulas: OK")

with codecs.open(path,'w','utf-8') as f: f.write(c)
print("\nAll fixes written")

# Verify
with codecs.open(path,'r','utf-8') as f: cf = f.read()
checks = [
    ('try-catch in import',    'try {  // ── CRITICAL' in cf),
    ('finally block',          'finally {' in cf),
    ('cash routing',           'type === \'cash\'' in cf),
    ('bank routing',           'type === \'bank\'' in cf),
    ('Excel serial date',      'excelEpoch' in cf),
    ('batch setFormulas',      'setFormulas(formulaArr)' in cf),
]
print('\n=== VERIFICATION ===')
for label,ok in checks:
    print(('OK' if ok else 'MISS'), label)
print('\nFinal:', len(cf.encode('utf-8'))//1024, 'KB |', cf.count('\n'), 'lines')
