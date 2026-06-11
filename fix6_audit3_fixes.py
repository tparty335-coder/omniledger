import codecs, re

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'

with codecs.open(path, 'r', 'utf-8') as f:
    content = f.read()

# ══════════════════════════════════════════════
# FIX 1: VAT str() Python syntax → JavaScript
# ══════════════════════════════════════════════
content = content.replace(
    "'=B'+str(sr+2)+'-A'+str(sr+2)",
    "'=B'+(sr+2)+'-A'+(sr+2)"
)
print("Fix1 VAT syntax:", "'=B'+(sr+2)" in content)

# ══════════════════════════════════════════════
# FIX 2: Menu wrapper for createPendingQueueSheet_
# ══════════════════════════════════════════════
content = content.replace(
    ".addItem('\U0001f4cb \u0639\u0631\u0636 \u0642\u0627\u0626\u0645\u0629 \u0627\u0644\u0627\u0646\u062a\u0638\u0627\u0631', 'createPendingQueueSheet_')",
    ".addItem('\U0001f4cb \u0639\u0631\u0636 \u0642\u0627\u0626\u0645\u0629 \u0627\u0644\u0627\u0646\u062a\u0638\u0627\u0631', 'showPendingQueue')"
)

# ══════════════════════════════════════════════
# FIX 3: Fix Checker Approve - prevent duplicate entry + trigger journal
# ══════════════════════════════════════════════
old_checker = """  // Copy the pending entry to live sheet
  liveSh.getRange(liveNr,1).setValue(pData[4]).setNumberFormat('yyyy-mm-dd');
  liveSh.getRange(liveNr,4).setValue(pData[5]); // البيان
  liveSh.getRange(liveNr,5).setValue(pData[6]); // نوع الحركة
  if (pData[6]==='وارد')    liveSh.getRange(liveNr,14).setValue(pData[7]).setNumberFormat('#,##0.00');
  else                       liveSh.getRange(liveNr,15).setValue(pData[7]).setNumberFormat('#,##0.00');
  liveSh.getRange(liveNr,19).setValue('✅ معتمد بواسطة: ' + checker).setFontColor('#2E7D32');"""

new_checker = """  // ── Write to live sheet (Checker is authorizing, not duplicating) ──
  // First check: is this entry ALREADY in the live sheet (submitted by Maker)?
  var srcRow = pData[0]; // request number = source row marker
  var existingNotes = liveSh.getRange(3,19,5000,1).getValues();
  var alreadyPresent = false;
  var markerStr = 'معلق — طلب رقم ' + srcRow;
  for (var xi=0; xi<existingNotes.length; xi++) {
    if (String(existingNotes[xi][0]).indexOf(markerStr) > -1) {
      // Entry already in live sheet — just update the marker, don't duplicate
      liveSh.getRange(3+xi,19).setValue('✅ معتمد بواسطة: ' + checker).setFontColor('#2E7D32');
      alreadyPresent = true; liveNr = 3+xi;
      break;
    }
  }
  if (!alreadyPresent) {
    // Entry NOT in live sheet — write it now (pure Pending Queue workflow)
    liveSh.getRange(liveNr,1).setValue(pData[4]).setNumberFormat('yyyy-mm-dd');
    liveSh.getRange(liveNr,4).setValue(pData[5]); // البيان
    liveSh.getRange(liveNr,5).setValue(pData[6]); // نوع الحركة
    if (pData[6]==='وارد') liveSh.getRange(liveNr,14).setValue(pData[7]).setNumberFormat('#,##0.00');
    else                    liveSh.getRange(liveNr,15).setValue(pData[7]).setNumberFormat('#,##0.00');
    liveSh.getRange(liveNr,19).setValue('✅ معتمد بواسطة: ' + checker).setFontColor('#2E7D32');
  }

  // ── Auto-create journal entry (since programmatic write doesn't trigger onEdit) ──
  createJournalFromApproval_(ss, srcSheetName, liveNr, pData[4], pData[5], pData[6], parseFloat(pData[7])||0, pData[8]);"""

content = content.replace(old_checker, new_checker, 1)

# ══════════════════════════════════════════════
# FIX 4: Fix Audit Trail noise — skip auto-journal writes
# ══════════════════════════════════════════════
old_audit_skip = "  var SKIP = ['سجل المراجعة','لوحة التحكم','تحليل المصروفات','تحليل الإيرادات','ميزان المراجعة'];"
new_audit_skip = "  var SKIP = ['سجل المراجعة','لوحة التحكم','تحليل المصروفات','تحليل الإيرادات','ميزان المراجعة','القيود اليومية','قائمة الانتظار'];"
content = content.replace(old_audit_skip, new_audit_skip, 1)

with codecs.open(path, 'w', 'utf-8') as f:
    f.write(content)
print("Fixes 1-4 written to file")

# ══════════════════════════════════════════════
# APPEND: New functions needed by the fixes
# ══════════════════════════════════════════════
appended = r"""

// ─────────────────────────────────────────────────────────
// WRAPPER: showPendingQueue (menu-safe — no parameter needed)
// ─────────────────────────────────────────────────────────
function showPendingQueue() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pSh = ss.getSheetByName('قائمة الانتظار') || createPendingQueueSheet_(ss);
  ss.setActiveSheet(pSh);
}

// ─────────────────────────────────────────────────────────
// JOURNAL FROM APPROVAL — creates double-entry after Checker approves
// (replaces onEdit trigger which doesn't fire on programmatic writes)
// ─────────────────────────────────────────────────────────
function createJournalFromApproval_(ss, srcSheetName, row, date, desc, type, amount, category) {
  if (!date || amount <= 0) return;

  var CASH_MAP = {};
  CASH_MAP['حركات الصندوق'] = 'الصندوق';
  CASH_MAP['البنك الرئيسي']  = 'البنك الرئيسي';
  CASH_MAP['البنك الثاني']   = 'البنك الثاني';
  CASH_MAP['البنك الثالث']   = 'البنك الثالث';

  var cashAcct = CASH_MAP[srcSheetName];
  if (!cashAcct) return;

  var counterAcct;
  if (type === 'وارد') {
    counterAcct = REV_ACCT_MAP_[category] || 'إيرادات أخرى';
  } else {
    counterAcct = EXP_ACCT_MAP_[category] || 'مصروفات أخرى';
  }

  var debitAcct  = (type === 'وارد') ? cashAcct    : counterAcct;
  var creditAcct = (type === 'وارد') ? counterAcct : cashAcct;

  var journal = ss.getSheetByName('القيود اليومية');
  if (!journal) return;

  // Duplicate guard
  var marker = 'Checker-Approved: ' + srcSheetName + ' R' + row;
  var jData = journal.getRange(3,12,5000,1).getValues();
  for (var k=0; k<jData.length; k++) {
    if (jData[k][0] === marker) return; // Already journaled
  }

  var jData2 = journal.getRange(3,1,5000,1).getValues();
  var nr = 5003;
  for (var i=0; i<jData2.length; i++) {
    if (!jData2[i][0]) { nr = 3+i; break; }
  }
  if (nr >= 5003) return; // Full

  journal.getRange(nr,1,1,12).setValues([[
    date, '', '(معتمد) ' + desc,
    debitAcct, creditAcct,
    amount, amount,
    '', '', '', '', marker
  ]]);
  journal.getRange(nr,1).setNumberFormat('yyyy-mm-dd');
  journal.getRange(nr,6,1,2).setNumberFormat('#,##0.00');
  journal.getRange(nr,12).setFontColor('#4CAF50').setFontStyle('italic');
  journal.getRange(nr,1,1,12).setBackground('#E8F5E9');
}

// ─────────────────────────────────────────────────────────
// CURRENCY INTEGRATION — adds Currency column to Cash sheet
// ─────────────────────────────────────────────────────────
function addCurrencyColumnToCashSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var sh = ss.getSheetByName('حركات الصندوق');
  if (!sh) { ui.alert('شيت الصندوق غير موجود.'); return; }

  // Add currency column at col 21, and functional amount at col 22
  sh.getRange(2,21).setValue('العملة').setFontWeight('bold').setBackground('#263238').setFontColor('#FFF');
  sh.getRange(2,22).setValue('المبلغ بالعملة الرئيسية').setFontWeight('bold').setBackground('#263238').setFontColor('#FFF');
  sh.setColumnWidth(21, 90); sh.setColumnWidth(22, 150);

  var curSh = ss.getSheetByName('اسعار الصرف');
  if (!curSh) { ui.alert('شيت أسعار الصرف غير موجود. أنشئه أولاً.'); return; }

  // Add currency dropdown (rows 3-502)
  var curNames = curSh.getRange(3,2,10,1).getValues().filter(function(r){return r[0]!=='';}).map(function(r){return r[0];});
  if (curNames.length === 0) { ui.alert('لا توجد عملات في شيت أسعار الصرف.'); return; }
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(curNames, true).build();
  sh.getRange(3, 21, 500, 1).setDataValidation(rule);
  sh.getRange(3, 21, 500, 1).setValue('SAR'); // Default: Saudi Riyal

  // Functional amount formula (converts to base currency)
  for (var i=0; i<500; i++) {
    var r = 3+i;
    // Amount = (amountIn or amountOut) × exchange rate from currency sheet
    sh.getRange(r, 22).setFormula(
      '=IF(U'+r+'="SAR",IF(N'+r+'>0,N'+r+',O'+r+'),' +
      'IFERROR((IF(N'+r+'>0,N'+r+',O'+r+'))*' +
      'INDEX(اسعار!C:C,MATCH(U'+r+',اسعار!B:B,0)),0))'
    );
    sh.getRange(r,22).setNumberFormat('#,##0.00');
  }

  ui.alert('تم إضافة عمودي العملة والمبلغ بالعملة الرئيسية لشيت الصندوق.');
}

// ─────────────────────────────────────────────────────────
// AUTO BACKUP — Exports monthly snapshot to Google Drive
// ─────────────────────────────────────────────────────────
function installMonthlyBackupTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(function(t){ return t.getHandlerFunction() === 'monthlyBackup'; })
    .forEach(function(t){ ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('monthlyBackup')
    .timeBased().onMonthDay(28).atHour(2).create();
  SpreadsheetApp.getUi().alert('النسخ الاحتياطي الشهري مُفعَّل — يعمل كل 28 من الشهر الساعة 2 صباحاً.');
}

function monthlyBackup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var id = ss.getId();
  var name = ss.getName();
  var date = Utilities.formatDate(new Date(), 'GMT+3', 'yyyy-MM');

  try {
    // Copy the entire spreadsheet as backup
    var backup = DriveApp.getFileById(id).makeCopy(name + ' — نسخة ' + date);
    // Move to a backup folder if it exists
    var folders = DriveApp.getFoldersByName('OmniLedger Backups');
    if (folders.hasNext()) {
      var folder = folders.next();
      folder.addFile(backup);
      DriveApp.getRootFolder().removeFile(backup);
    }
    Logger.log('Backup created: ' + backup.getName());
  } catch(e) {
    Logger.log('Backup failed: ' + e.message);
  }
}

function createBackupFolder() {
  var folders = DriveApp.getFoldersByName('OmniLedger Backups');
  if (!folders.hasNext()) {
    DriveApp.createFolder('OmniLedger Backups');
    SpreadsheetApp.getUi().alert('تم إنشاء مجلد النسخ الاحتياطي: OmniLedger Backups في Google Drive');
  } else {
    SpreadsheetApp.getUi().alert('مجلد النسخ الاحتياطي موجود مسبقاً.');
  }
}

function manualBackupNow() {
  monthlyBackup();
  SpreadsheetApp.getUi().alert('تم إنشاء نسخة احتياطية الآن في Google Drive (مجلد: OmniLedger Backups)');
}
"""

with codecs.open(path, 'a', 'utf-8') as f:
    f.write(appended)

# Update menu: add backup + currency integration items
with codecs.open(path, 'r', 'utf-8') as f:
    c = f.read()

old_end = ".addItem('\U0001f4ca \u0641\u062d\u0635 \u062d\u0635\u0629 IMPORTRANGE', 'checkImportRangeQuota')\n    .addToUi();"
new_end = """.addItem('\U0001f4ca \u0641\u062d\u0635 \u062d\u0635\u0629 IMPORTRANGE', 'checkImportRangeQuota')
    .addSeparator()
    .addItem('\U0001f4b1 \u062a\u0641\u0639\u064a\u0644 \u0639\u0645\u0648\u062f \u0627\u0644\u0639\u0645\u0644\u0629 \u0641\u064a \u0627\u0644\u0635\u0646\u062f\u0648\u0642', 'addCurrencyColumnToCashSheet')
    .addSeparator()
    .addItem('\U0001f4be \u062a\u0641\u0639\u064a\u0644 \u0627\u0644\u0646\u0633\u062e \u0627\u0644\u0634\u0647\u0631\u064a (Google Drive)', 'installMonthlyBackupTrigger')
    .addItem('\U0001f4c2 \u0625\u0646\u0634\u0627\u0621 \u0645\u062c\u0644\u062f \u0627\u0644\u0646\u0633\u062e \u0627\u0644\u0627\u062d\u062a\u064a\u0627\u0637\u064a', 'createBackupFolder')
    .addItem('\U0001f504 \u0646\u0633\u062e \u0627\u062d\u062a\u064a\u0627\u0637\u064a\u0629 \u0627\u0644\u0622\u0646', 'manualBackupNow')
    .addToUi();"""

if old_end in c:
    c = c.replace(old_end, new_end)
    with codecs.open(path, 'w', 'utf-8') as f:
        f.write(c)
    print("Menu updated with backup + currency items")

# Final verification
with codecs.open(path, 'r', 'utf-8') as f:
    final = f.read()

checks = [
    ('VAT str() fixed',                 "'=B'+(sr+2)" in final),
    ('showPendingQueue wrapper',         'function showPendingQueue()' in final),
    ('Checker duplicate guard',          'alreadyPresent' in final),
    ('createJournalFromApproval_',       'createJournalFromApproval_' in final),
    ('Checker-Approved marker',          'Checker-Approved:' in final),
    ('Audit skip journal sheet',         "'القيود اليومية'" in final and 'SKIP' in final),
    ('Currency column integration',      'addCurrencyColumnToCashSheet' in final),
    ('Monthly backup trigger',           'monthlyBackup' in final),
    ('manualBackupNow',                  'manualBackupNow' in final),
    ('Menu showPendingQueue',            "'showPendingQueue'" in final),
]
print('\n=== FINAL VERIFICATION ===')
for label, ok in checks:
    print(('OK' if ok else 'MISS'), label)
print('\nSize:', len(final.encode('utf-8'))//1024, 'KB | Lines:', final.count('\n'))
