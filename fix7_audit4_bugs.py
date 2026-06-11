import codecs, re

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'

with codecs.open(path, 'r', 'utf-8') as f:
    content = f.read()

# ══════════════════════════════════════════════
# FIX 1: Currency formula — wrong sheet name
# ══════════════════════════════════════════════
content = content.replace(
    "INDEX(اسعار!C:C,MATCH(U'+r+',اسعار!B:B,0))",
    "INDEX(INDIRECT(\"'\" & \"اسعار الصرف\" & \"'!C:C\"),MATCH(U'+r+',INDIRECT(\"'\" & \"اسعار الصرف\" & \"'!B:B\"),0))"
)
# Simpler fix: use the correct sheet name directly
content = content.replace(
    "INDEX(INDIRECT(\"'\" & \"اسعار الصرف\" & \"'!C:C\"),MATCH(U'+r+',INDIRECT(\"'\" & \"اسعار الصرف\" & \"'!B:B\"),0))",
    "INDEX('اسعار الصرف'!C:C,MATCH(U'+r+\",'اسعار الصرف'!B:B,0))"
)
print("Fix1 currency sheet name:", "'اسعار الصرف'!C:C" in content)

# ══════════════════════════════════════════════
# FIX 2: Depreciation reads 14 cols not 11
# ══════════════════════════════════════════════
content = content.replace(
    "var assets = fixSh.getRange(3,1,50,11).getValues();",
    "var assets = fixSh.getRange(3,1,50,14).getValues(); // 14 cols: A-N (includes status col L = index 11)"
)
print("Fix2 depreciation cols:", "fixSh.getRange(3,1,50,14)" in content)

# ══════════════════════════════════════════════
# FIX 3: Confirmation before deleting financial statements
# ══════════════════════════════════════════════
old3 = "function createIncomeStatement_(ss) {\n  var sName = 'قائمة الدخل';\n  var sh = ss.getSheetByName(sName); if (sh) ss.deleteSheet(sh);\n  sh = ss.insertSheet(sName);"
new3 = """function createIncomeStatement_(ss) {
  var sName = 'قائمة الدخل';
  var sh = ss.getSheetByName(sName);
  if (sh) {
    try {
      var ui = SpreadsheetApp.getUi();
      var resp = ui.alert('تحذير', 'سيتم حذف قائمة الدخل الحالية وإعادة بنائها من القيود اليومية.\\nهل تريد الاستمرار؟', ui.ButtonSet.YES_NO);
      if (resp !== ui.Button.YES) return;
    } catch(e) { /* running from script — no UI */ }
    ss.deleteSheet(sh);
  }
  sh = ss.insertSheet(sName);"""
if old3 in content:
    content = content.replace(old3, new3, 1)
    print("Fix3 income stmt confirmation: OK")
else:
    print("Fix3: pattern not found")

old3b = "function createBalanceSheet_(ss) {\n  var sName = 'الميزانية العمومية';\n  var sh = ss.getSheetByName(sName); if (sh) ss.deleteSheet(sh);\n  sh = ss.insertSheet(sName);"
new3b = """function createBalanceSheet_(ss) {
  var sName = 'الميزانية العمومية';
  var sh = ss.getSheetByName(sName);
  if (sh) {
    try {
      var ui = SpreadsheetApp.getUi();
      var resp = ui.alert('تحذير', 'سيتم حذف الميزانية العمومية الحالية وإعادة بنائها.\\nهل تريد الاستمرار؟', ui.ButtonSet.YES_NO);
      if (resp !== ui.Button.YES) return;
    } catch(e) {}
    ss.deleteSheet(sh);
  }
  sh = ss.insertSheet(sName);"""
if old3b in content:
    content = content.replace(old3b, new3b, 1)
    print("Fix3b balance sheet confirmation: OK")
else:
    print("Fix3b: pattern not found")

# ══════════════════════════════════════════════
# FIX 4: Hide rejected rows in checkerReject
# ══════════════════════════════════════════════
old4 = "  ui.alert('تم رفض الطلب. سبب الرفض سُجِّل.');\n}"
new4 = """  // Hide the source row so rejected entries don't appear in reports
  var srcShName = pSh.getRange(row,4).getValue();
  var srcSh = ss.getSheetByName(srcShName);
  if (srcSh) {
    var reqNum2 = pSh.getRange(row,1).getValue();
    var srcNotes = srcSh.getRange(3,19,5000,1).getValues();
    for (var hi=0; hi<srcNotes.length; hi++) {
      if (String(srcNotes[hi][0]).indexOf('طلب رقم '+reqNum2) > -1) {
        srcSh.hideRows(3+hi); // Hide the rejected row from reports
        srcSh.getRange(3+hi,19).setValue('❌ مرفوض — مخفي من التقارير').setFontColor('#C62828');
        break;
      }
    }
  }
  ui.alert('تم رفض الطلب. الصف المرفوض أُخفي من التقارير.');
}"""
content = content.replace(old4, new4, 1)
print("Fix4 hide rejected rows:", "hideRows" in content)

# ══════════════════════════════════════════════
# FIX 5: Add new sheets to setupBranchSystem
# ══════════════════════════════════════════════
old5 = "  createExpenseSheet_(ss);\n  SpreadsheetApp.flush();\n  createRevenueSheet_(ss);\n  SpreadsheetApp.flush();\n  createJournalSheet_(ss);\n  SpreadsheetApp.flush();\n  createTrialBalanceSheet_(ss);\n  SpreadsheetApp.flush();\n  createReportsSheet_(ss);\n  SpreadsheetApp.flush();\n  createDashboardSheet_(ss);\n  SpreadsheetApp.flush();"
new5 = """  createExpenseSheet_(ss);
  SpreadsheetApp.flush();
  createRevenueSheet_(ss);
  SpreadsheetApp.flush();
  createJournalSheet_(ss);
  SpreadsheetApp.flush();
  createTrialBalanceSheet_(ss);
  SpreadsheetApp.flush();
  createReportsSheet_(ss);
  SpreadsheetApp.flush();
  createDashboardSheet_(ss);
  SpreadsheetApp.flush();
  // ── World-Class Sheets (IAS 16/21/SOX) ──
  createCurrencySheet_(ss);
  SpreadsheetApp.flush();
  createFixedAssetsSheet_(ss);
  SpreadsheetApp.flush();
  createPendingQueueSheet_(ss);
  SpreadsheetApp.flush();
  createPeriodSheet_(ss);
  SpreadsheetApp.flush();
  createVATSheet_(ss);
  SpreadsheetApp.flush();"""
if old5 in content:
    content = content.replace(old5, new5, 1)
    print("Fix5 setupBranchSystem updated: OK")
else:
    print("Fix5: looking for alternate pattern...")
    # Try to find createDashboardSheet_ call and add after it
    alt_old = "  createDashboardSheet_(ss);\n  SpreadsheetApp.flush();\n  \n  const sheetOrder ="
    alt_new = """  createDashboardSheet_(ss);
  SpreadsheetApp.flush();
  // ── World-Class Sheets (IAS 16/21/SOX) ──
  createCurrencySheet_(ss);     SpreadsheetApp.flush();
  createFixedAssetsSheet_(ss);  SpreadsheetApp.flush();
  createPendingQueueSheet_(ss); SpreadsheetApp.flush();
  createPeriodSheet_(ss);       SpreadsheetApp.flush();
  createVATSheet_(ss);          SpreadsheetApp.flush();

  const sheetOrder ="""
    if alt_old in content:
        content = content.replace(alt_old, alt_new, 1)
        print("Fix5 alt pattern: OK")
    else:
        print("Fix5: manual check needed")

with codecs.open(path, 'w', 'utf-8') as f:
    f.write(content)
print("\nAll fixes written to file")

# ══════════════════════════════════════════════
# Final verification
# ══════════════════════════════════════════════
with codecs.open(path, 'r', 'utf-8') as f:
    final = f.read()

checks = [
    ("Currency sheet name fixed",    "'اسعار الصرف'!C:C" in final),
    ("Depreciation 14 cols",         "fixSh.getRange(3,1,50,14)" in final),
    ("Income stmt confirmation",     "سيتم حذف قائمة الدخل" in final),
    ("Balance sheet confirmation",   "سيتم حذف الميزانية العمومية" in final),
    ("Hide rejected rows",           "hideRows" in final),
    ("setupBranchSystem has IAS16",  "createFixedAssetsSheet_(ss);" in final and "createCurrencySheet_(ss);" in final),
    ("setupBranchSystem has VAT",    "createVATSheet_(ss);" in final),
    ("setupBranchSystem has Period", "createPeriodSheet_(ss);" in final),
]
print("\n=== VERIFICATION ===")
for label, ok in checks:
    print(("OK" if ok else "MISSING"), label)
print("\nFinal size:", len(final.encode('utf-8'))//1024, "KB |", final.count('\n'), "lines")
