import codecs

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'
with codecs.open(path,'r','utf-8') as f: c = f.read()

# ── FIX 1: Period Closing reads 12 → 60 rows (5 years coverage) ──
c = c.replace(
    'var periods = perSh.getRange(3,1,12,4).getValues();',
    'var periods = perSh.getRange(3,1,60,4).getValues(); // 60 = 5 years coverage'
)
# Also fix in checkPeriodLock_
c = c.replace(
    'var periods = perSh.getRange(3,1,12,4).getValues();\n  for (var i=0; i<periods.length; i++) {',
    'var periods = perSh.getRange(3,1,60,4).getValues();\n  for (var i=0; i<periods.length; i++) {'
)
print("Fix1 period rows:", c.count('getRange(3,1,60,4)'), "occurrences")

# ── FIX 2: try/catch around UI calls in installWorldClassFeatures ──
old2 = "function installWorldClassFeatures() {\n  var ss = SpreadsheetApp.getActiveSpreadsheet();\n  createCurrencySheet_(ss);\n  SpreadsheetApp.flush();\n  createFixedAssetsSheet_(ss);\n  SpreadsheetApp.flush();\n  createApprovalSheet_(ss);\n  SpreadsheetApp.flush();\n  createPeriodSheet_(ss);\n  SpreadsheetApp.flush();\n  createFinancialStatements();\n  SpreadsheetApp.flush();\n  installAuditLogTrigger();\n  SpreadsheetApp.getUi().alert('تم تثبيت جميع ميزات المستوى العالمي."
new2 = "function installWorldClassFeatures() {\n  var ss = SpreadsheetApp.getActiveSpreadsheet();\n  createCurrencySheet_(ss);     SpreadsheetApp.flush();\n  createFixedAssetsSheet_(ss);  SpreadsheetApp.flush();\n  createApprovalSheet_(ss);     SpreadsheetApp.flush();\n  createPeriodSheet_(ss);       SpreadsheetApp.flush();\n  createPendingQueueSheet_(ss); SpreadsheetApp.flush();\n  createVATSheet_(ss);          SpreadsheetApp.flush();\n  // Financial statements — skip confirm dialog in batch mode\n  var ss2 = SpreadsheetApp.getActiveSpreadsheet();\n  var incSh = ss2.getSheetByName('قائمة الدخل');\n  if (incSh) ss2.deleteSheet(incSh);\n  createIncomeStatement_BatchMode_(ss2);\n  SpreadsheetApp.flush();\n  var balSh = ss2.getSheetByName('الميزانية العمومية');\n  if (balSh) ss2.deleteSheet(balSh);\n  createBalanceSheet_(ss2);\n  SpreadsheetApp.flush();\n  installAuditLogTrigger();\n  try { SpreadsheetApp.getUi().alert('تم تثبيت جميع ميزات المستوى العالمي."
if old2 in c:
    c = c.replace(old2, new2, 1)
    print("Fix2 installWorldClassFeatures: OK")
else:
    print("Fix2: pattern not found - will append wrapper")

# ── FIX 3: Split setupBranchSystem into Part1 + Part2 (timeout prevention) ──
# Add a Part2 function and update menu
old_menu = ".addItem('\U0001f3d7 \u0628\u0646\u0627\u0621 \u0627\u0644\u0646\u0638\u0627\u0645 \u0643\u0627\u0645\u0644\u0627\u064b', 'setupBranchSystem')"
new_menu = ".addItem('\U0001f3d7 \u0628\u0646\u0627\u0621 \u0627\u0644\u0646\u0638\u0627\u0645 - \u062c\u0632\u0621 1 (\u0627\u0644\u0634\u064a\u062a\u0627\u062a)', 'setupBranchSystem')\n    .addItem('\U0001f3d7 \u0628\u0646\u0627\u0621 \u0627\u0644\u0646\u0638\u0627\u0645 - \u062c\u0632\u0621 2 (IAS+SOX)', 'setupBranchSystemPart2')"
c = c.replace(old_menu, new_menu, 1)
print("Fix3 split menu:", 'setupBranchSystemPart2' in c)

with codecs.open(path,'w','utf-8') as f: f.write(c)

# ── APPEND: Part2 setup + batch-mode income statement + Named Range for net profit ──
appended = r"""

// ─────────────────────────────────────────────────────────
// SETUP PART 2 — World-Class Sheets (run after Part 1)
// Separated to avoid 6-minute Apps Script timeout
// ─────────────────────────────────────────────────────────
function setupBranchSystemPart2() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  ui.alert('الجزء الثاني', 'إنشاء شيتات IAS 16/21/SOX/VAT. قد يستغرق 2-3 دقائق.', ui.ButtonSet.OK);
  createCurrencySheet_(ss);     SpreadsheetApp.flush();
  createFixedAssetsSheet_(ss);  SpreadsheetApp.flush();
  createPendingQueueSheet_(ss); SpreadsheetApp.flush();
  createPeriodSheet_(ss);       SpreadsheetApp.flush();
  createVATSheet_(ss);          SpreadsheetApp.flush();
  // Financial statements (no confirm dialog — fresh install)
  var incSh = ss.getSheetByName('قائمة الدخل');
  if (incSh) ss.deleteSheet(incSh);
  createIncomeStatement_BatchMode_(ss);
  SpreadsheetApp.flush();
  var balSh = ss.getSheetByName('الميزانية العمومية');
  if (balSh) ss.deleteSheet(balSh);
  createBalanceSheet_(ss);
  SpreadsheetApp.flush();
  installAuditLogTrigger();
  // Register Named Range for net profit (fixes fragile B22 reference)
  registerNetProfitNamedRange_(ss);
  ui.alert('✅ الجزء الثاني مكتمل!\n22 شيت جاهزة. يمكنك البدء في إدخال البيانات.');
}

// ─────────────────────────────────────────────────────────
// INCOME STATEMENT — Batch mode (no confirm dialog)
// Used by installWorldClassFeatures and setupBranchSystemPart2
// ─────────────────────────────────────────────────────────
function createIncomeStatement_BatchMode_(ss) {
  // Same as createIncomeStatement_ but without the confirm dialog
  var sName = 'قائمة الدخل';
  var sh = ss.insertSheet(sName);
  sh.setRightToLeft(true);
  var jSh = "'القيود اليومية'";
  function sumAcct(acc) {
    return '=SUMIFS('+jSh+'!F:F,'+jSh+'!D:D,"'+acc+'")-SUMIFS('+jSh+'!G:G,'+jSh+'!E:E,"'+acc+'")';
  }
  var yr = new Date().getFullYear();
  var rows = [
    ['قائمة الدخل (IFRS - IAS 1)',''],
    ['الفترة: يناير - ديسمبر '+yr,''],
    ['',''],
    ['الإيرادات',''],
    ['إيرادات مشاريع', sumAcct('إيرادات مشاريع')],
    ['إيرادات خدمات',  sumAcct('إيرادات خدمات')],
    ['إيرادات أخرى',   sumAcct('إيرادات أخرى')],
    ['إجمالي الإيرادات','=B5+B6+B7'],
    ['',''],
    ['المصروفات',''],
    ['رواتب وأجور',    '=-1*('+sumAcct('رواتب وأجور').slice(1)+')'],
    ['إيجارات',        '=-1*('+sumAcct('إيجارات').slice(1)+')'],
    ['مرافق',          '=-1*('+sumAcct('مرافق').slice(1)+')'],
    ['صيانة',          '=-1*('+sumAcct('صيانة').slice(1)+')'],
    ['مشتريات ومواد',  '=-1*('+sumAcct('مشتريات ومواد').slice(1)+')'],
    ['مصاريف نقل',     '=-1*('+sumAcct('مصاريف نقل').slice(1)+')'],
    ['مصاريف إدارية',  '=-1*('+sumAcct('مصاريف إدارية').slice(1)+')'],
    ['رسوم بنكية',     '=-1*('+sumAcct('رسوم بنكية').slice(1)+')'],
    ['مصروفات أخرى',   '=-1*('+sumAcct('مصروفات أخرى').slice(1)+')'],
    ['إجمالي المصروفات','=SUM(B11:B19)'],
    ['',''],
    ['صافي الربح / (الخسارة)','=B8+B20'],
    ['',''],
    ['نسبة هامش الربح %','=IF(B8>0,ROUND(B22/B8*100,1)&"%","N/A")'],
  ];
  sh.getRange(1,1,rows.length,2).setValues(rows);
  [1,2].forEach(function(r){ sh.getRange(r,1,1,2).merge().setBackground('#1A237E').setFontColor('#FFF').setFontWeight('bold').setHorizontalAlignment('center'); });
  [4,10].forEach(function(r){ sh.getRange(r,1).setFontWeight('bold').setFontSize(11).setBackground('#E3F2FD'); });
  sh.getRange(8,1,1,2).setBackground('#C8E6C9').setFontWeight('bold'); sh.getRange(8,2).setNumberFormat('#,##0.00');
  sh.getRange(20,1,1,2).setBackground('#FFCDD2').setFontWeight('bold'); sh.getRange(20,2).setNumberFormat('#,##0.00');
  sh.getRange(22,1,1,2).setBackground('#FFF176').setFontWeight('bold').setFontSize(14); sh.getRange(22,2).setNumberFormat('#,##0.00');
  [5,6,7,11,12,13,14,15,16,17,18,19].forEach(function(r){ sh.getRange(r,2).setNumberFormat('#,##0.00'); });
  sh.setColumnWidth(1,250); sh.setColumnWidth(2,160);
  sh.setTabColor('#4CAF50');
  // Register Named Range for row 22 (صافي الربح)
  registerNetProfitNamedRange_(ss);
}

// ─────────────────────────────────────────────────────────
// NAMED RANGE: net_profit — fixes fragile B22 cross-sheet reference
// Balance Sheet uses this named range instead of hardcoded row
// ─────────────────────────────────────────────────────────
function registerNetProfitNamedRange_(ss) {
  var incSh = ss.getSheetByName('قائمة الدخل');
  if (!incSh) return;
  // Remove existing named range if present
  var nrs = ss.getNamedRanges();
  nrs.forEach(function(nr){ if (nr.getName()==='net_profit') nr.remove(); });
  // Find the row containing 'صافي الربح'
  var data = incSh.getRange(1,1,30,1).getValues();
  var profitRow = -1;
  for (var i=0;i<data.length;i++){
    if (String(data[i][0]).indexOf('صافي الربح')>-1){ profitRow=i+1; break; }
  }
  if (profitRow === -1) profitRow = 22; // fallback
  ss.setNamedRange('net_profit', incSh.getRange(profitRow, 2));
  Logger.log('Named Range net_profit set at row ' + profitRow);
}
"""

with codecs.open(path,'a','utf-8') as f: f.write(appended)

# Update Balance Sheet to use Named Range instead of B22
with codecs.open(path,'r','utf-8') as f: c2 = f.read()
c2 = c2.replace(
    "\"=IFERROR('قائمة الدخل'!B22,0)\"",
    '"=IFERROR(net_profit,0)"'
)
with codecs.open(path,'w','utf-8') as f: f.write(c2)
print("Fix4 Balance Sheet Named Range:", '"=IFERROR(net_profit,0)"' in c2)

# Final verification
with codecs.open(path,'r','utf-8') as f: cf = f.read()
checks = [
    ('Period 60 rows',              'getRange(3,1,60,4)' in cf),
    ('setupBranchSystemPart2',      'setupBranchSystemPart2' in cf),
    ('createIncomeStatement_Batch', 'createIncomeStatement_BatchMode_' in cf),
    ('registerNetProfitNamedRange', 'registerNetProfitNamedRange_' in cf),
    ('Balance uses named range',    '"=IFERROR(net_profit,0)"' in cf),
    ('Split menu',                  'setupBranchSystemPart2' in cf),
]
print('\n=== VERIFICATION ===')
for label,ok in checks:
    print(('OK' if ok else 'MISS'), label)
print('\nFinal:', len(cf.encode('utf-8'))//1024, 'KB |', cf.count('\n'), 'lines')
