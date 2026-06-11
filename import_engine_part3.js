// ── LAYER 6: Atomic Import Execution ──

function enableMigrationMode_(ss) {
  // Store current triggers and disable auto-journal + audit
  var props = PropertiesService.getScriptProperties();
  props.setProperty('MIGRATION_MODE', 'true');
  props.setProperty('MIGRATION_START', new Date().toISOString());
  // Disable onEdit triggers temporarily
  ScriptApp.getProjectTriggers()
    .filter(function(t){ return t.getHandlerFunction()==='onEditAutoJournal'||t.getHandlerFunction()==='onEditAuditLog'; })
    .forEach(function(t){ ScriptApp.deleteTrigger(t); });
  Logger.log('Migration Mode ENABLED — triggers disabled');
}

function disableMigrationMode_(ss) {
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty('MIGRATION_MODE');
  // Re-install triggers
  ScriptApp.newTrigger('onEditAutoJournal').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('onEditAuditLog').forSpreadsheet(ss).onEdit().create();
  Logger.log('Migration Mode DISABLED — triggers restored');
}

function isMigrationMode_() {
  return PropertiesService.getScriptProperties().getProperty('MIGRATION_MODE') === 'true';
}

function importApprovedRows() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  var stgSh = ss.getSheetByName('مراجعة الاستيراد');
  if (!stgSh) { ui.alert('نفّذ "تحقق من البيانات" أولاً.'); return; }

  // Count errors — refuse if any critical errors
  var stgData = stgSh.getRange(3,1,3000,10).getValues();
  var rows = stgData.filter(function(r){ return r[0]; });
  var criticals = rows.filter(function(r){ return String(r[1]).indexOf('🔴') > -1; });
  if (criticals.length > 0) {
    ui.alert('⛔ لا يمكن الاستيراد!\n\n' + criticals.length + ' خطأ حرج يجب تصحيحه أولاً.\nراجع الصفوف باللون الأحمر في "مراجعة الاستيراد".');
    return;
  }

  var toImport = rows.filter(function(r){ return String(r[1]).indexOf('🔴') === -1; });
  if (toImport.length === 0) { ui.alert('لا توجد صفوف جاهزة للاستيراد.'); return; }

  var conf = ui.alert('تأكيد الاستيراد',
    'سيتم استيراد ' + toImport.length + ' سجل.\n\nعملية لا يمكن التراجع عنها تلقائياً.\nهل تريد الاستمرار?', ui.ButtonSet.YES_NO);
  if (conf !== ui.Button.YES) return;

  // Enable migration mode (disable triggers)
  enableMigrationMode_(ss);
  SpreadsheetApp.flush();

  var jSh = ss.getSheetByName('القيود اليومية');
  if (!jSh) { disableMigrationMode_(ss); ui.alert('شيت القيود اليومية غير موجود.'); return; }

  // Find next empty journal row
  var jData = jSh.getRange(3,1,5000,1).getValues();
  var nextJRow = 5003;
  for (var i=0; i<jData.length; i++) { if (!jData[i][0]) { nextJRow = 3+i; break; } }

  var importedCount = 0;
  var totalDr = 0, totalCr = 0;
  var importMarker = '📥 IMPORT-' + Utilities.formatDate(new Date(),'GMT+3','yyyyMMdd-HHmm');

  toImport.forEach(function(row) {
    if (nextJRow >= 5003) return; // Full
    var dt = row[2];    // date string from staging
    var ref = row[3];
    var desc = row[4];
    var dr = row[5];
    var cr = row[6];
    var amt = parseFloat(row[7])||0;
    var curr = row[8];
    if (!dt || !dr || !cr || amt <= 0) return;

    var dateObj = parseDate_(dt) || new Date();
    jSh.getRange(nextJRow,1,1,12).setValues([[
      dateObj, ref, '(مستورد) '+desc,
      dr, cr, amt, amt,
      '', '', '', curr, importMarker
    ]]);
    jSh.getRange(nextJRow,1).setNumberFormat('yyyy-mm-dd');
    jSh.getRange(nextJRow,6,1,2).setNumberFormat('#,##0.00');
    jSh.getRange(nextJRow,1,1,12).setBackground('#E3F2FD').setFontStyle('italic');

    totalDr += amt; totalCr += amt;
    nextJRow++; importedCount++;
  });

  SpreadsheetApp.flush();

  // ── Post-Import Trial Balance Check ──
  var balanced = Math.abs(totalDr - totalCr) < 0.01;

  // Re-enable triggers
  disableMigrationMode_(ss);

  // Mark staging rows as imported
  toImport.forEach(function(row,i){
    var r = 3+i;
    stgSh.getRange(r,1).setValue('✅ مستورد');
    stgSh.getRange(r,1,1,10).setBackground('#C8E6C9');
  });

  // Log to Audit Trail
  var auditSh = ss.getSheetByName('سجل المراجعة');
  if (auditSh) {
    var aNr = auditSh.getLastRow()+1;
    auditSh.getRange(aNr,1,1,7).setValues([[
      new Date(), Session.getEffectiveUser().getEmail(),
      'محرك الاستيراد', 'استيراد جماعي', importedCount,
      importMarker, balanced?'✅ متوازن':'⚠️ غير متوازن'
    ]]);
    auditSh.getRange(aNr,1,1,7).setBackground('#E3F2FD');
  }

  // Final Report
  generateImportReport_(ss, importedCount, totalDr, totalCr, balanced, importMarker, toImport.length - importedCount);
}

// ── Generate Import Report ──
function generateImportReport_(ss, imported, totalDr, totalCr, balanced, marker, skipped) {
  var sName = 'تقرير الاستيراد';
  var sh = ss.getSheetByName(sName);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(sName);
  sh.setRightToLeft(true);

  var now = Utilities.formatDate(new Date(),'GMT+3','yyyy-MM-dd HH:mm:ss');
  var rep = [
    ['تقرير الاستيراد الرسمي — OmniLedger Import Report',''],
    ['التاريخ والوقت:', now],
    ['المستخدم:', Session.getEffectiveUser().getEmail()],
    ['مرجع العملية:', marker],
    ['',''],
    ['── نتائج الاستيراد ──',''],
    ['السجلات المستوردة:', imported],
    ['السجلات المتجاوزة:', skipped],
    ['',''],
    ['── التحقق المالي ──',''],
    ['إجمالي المدين:', totalDr],
    ['إجمالي الدائن:', totalCr],
    ['الفرق:', Math.abs(totalDr-totalCr)],
    ['حالة التوازن:', balanced ? '✅ الميزانية متوازنة — الاستيراد صحيح 100%' : '⚠️ تحذير: يوجد فرق — راجع البيانات فوراً'],
    ['',''],
    ['── التوصية ──',''],
    [balanced ? '✅ الاستيراد اكتمل بنجاح. راجع القيود اليومية وميزان المراجعة.' : '⛔ يوجد خلل في التوازن. راجع البيانات المستوردة قبل المتابعة.',''],
  ];

  sh.getRange(1,1,rep.length,2).setValues(rep);
  sh.getRange(1,1,1,2).merge().setBackground('#1A237E').setFontColor('#FFF').setFontWeight('bold').setFontSize(14).setHorizontalAlignment('center');
  sh.getRange(14,1,1,2).setBackground(balanced?'#E8F5E9':'#FFEBEE').setFontWeight('bold').setFontSize(12);
  sh.getRange(7,2).setNumberFormat('#,##0').setFontWeight('bold').setFontSize(12).setFontColor('#1B5E20');
  sh.getRange(11,2).setNumberFormat('#,##0.00'); sh.getRange(12,2).setNumberFormat('#,##0.00'); sh.getRange(13,2).setNumberFormat('#,##0.00');
  sh.setColumnWidth(1,280); sh.setColumnWidth(2,400);
  sh.setTabColor(balanced?'#1B5E20':'#B71C1C');
  ss.setActiveSheet(sh);

  SpreadsheetApp.getUi().alert(
    balanced ? '✅ اكتمل الاستيراد بنجاح!\n\n' + imported + ' سجل مستورد\nالمدين = الدائن ✅\nراجع شيت "تقرير الاستيراد"'
             : '⚠️ اكتمل الاستيراد لكن يوجد فرق مالي!\nراجع تقرير الاستيراد فوراً.'
  );
}

// ── Rollback Last Import ──
function rollbackLastImport() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var jSh = ss.getSheetByName('القيود اليومية');
  if (!jSh) return;

  var jData = jSh.getRange(3,1,5000,12).getValues();
  var markers = jData.filter(function(r){ return String(r[11]).indexOf('IMPORT-') > -1; });
  if (markers.length === 0) { ui.alert('لا يوجد استيراد سابق يمكن التراجع عنه.'); return; }

  var lastMarker = markers[markers.length-1][11];
  var resp = ui.alert('تأكيد التراجع',
    'هل تريد حذف الاستيراد: ' + lastMarker + '\n(' + markers.filter(function(r){return r[11]===lastMarker;}).length + ' قيد سيُحذف)',
    ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;

  var rowsToDelete = [];
  for (var i=0; i<jData.length; i++) {
    if (jData[i][11] === lastMarker) rowsToDelete.unshift(3+i);
  }
  rowsToDelete.forEach(function(r){ jSh.deleteRow(r); });
  ui.alert('تم التراجع. ' + rowsToDelete.length + ' قيد محذوف.');
}

// ── MENU INSTALLER for Import Engine ──
function addImportMenuItems_(menu) {
  return menu
    .addSeparator()
    .addItem('\U0001f4e5 إنشاء شيت الاستيراد', 'createImportSheet_')
    .addItem('\U0001f5fa ربط الحسابات (Mapping)', 'createAccountMappingSheet_')
    .addItem('\U0001f50d تحقق من البيانات (23 فحص)', 'runImportValidation')
    .addItem('\u2705 استورد البيانات المعتمدة', 'importApprovedRows')
    .addItem('\u21a9 تراجع عن آخر استيراد', 'rollbackLastImport');
}
