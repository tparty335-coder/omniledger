// =====================================================
// النظام المحاسبي الفائق (Ultimate Accounting System)
// مصمم خصيصاً للمحاسب المخضرم (فلسفة عصام)
// =====================================================

const ULTIMATE_COLORS = {
  primary: '#2196F3', // أزرق
  dark: '#1976D2',    // أزرق داكن
  accent: '#4CAF50',   // أخضر (للنجاح/الإيرادات)
  warn: '#FFC107',    // أصفر (للتحذيرات)
  danger: '#F44336',   // أحمر (للمصروفات/الخسائر)
  success: '#8BC34A',  // أخضر فاتح
  light: '#E3F2FD',    // أزرق فاتح جداً
  gray: '#F5F5F5',
  white: '#FFFFFF',
};

const ULTIMATE_SN = {
  settings: 'الإعدادات المتقدمة',
  ultimateLedger: 'اليومية الفائقة',
  journal: 'القيود اليومية التلقائية',
  trial: 'ميزان المراجعة اللحظي',
  dashboard: 'لوحة التحكم الذكية',
  coa: 'دليل الحسابات',
  projects: 'المشاريع',
  employees: 'الموظفين',
  partners: 'الشركاء',
  customers: 'العملاء',
  suppliers: 'الموردين',
  custody: 'العهد',
};

// دليل حسابات مبسط وموسع (يمكن استيراده من ملف الإعدادات لاحقاً)
const ULTIMATE_COA = [
  ['1000','الأصول','رئيسي'],
  ['1100','الأصول المتداولة','فرعي'],
  ['1110','الصندوق','تفصيلي'],
  ['1120','البنك الرئيسي','تفصيلي'],
  ['1130','البنك الثاني','تفصيلي'],
  ['1140','البنك الثالث','تفصيلي'],
  ['1150','العهد','تفصيلي'],
  ['1160','المدينون (العملاء)','تفصيلي'],
  ['1170','المخزون','تفصيلي'],
  ['1200','الأصول الثابتة','فرعي'],
  ['1210','معدات وأجهزة','تفصيلي'],
  ['2000','الالتزامات','رئيسي'],
  ['2100','الالتزامات المتداولة','فرعي'],
  ['2110','الدائنون (الموردين)','تفصيلي'],
  ['2120','رواتب مستحقة','تفصيلي'],
  ['3000','حقوق الملكية','رئيسي'],
  ['3100','رأس المال','فرعي'],
  ['3200','حسابات الشركاء','فرعي'],
  ['4000','الإيرادات','رئيسي'],
  ['4100','إيرادات مشاريع','تفصيلي'],
  ['4200','إيرادات خدمات','تفصيلي'],
  ['5000','المصروفات','رئيسي'],
  ['5100','رواتب وأجور','تفصيلي'],
  ['5200','إيجارات','تفصيلي'],
  ['5300','مرافق','تفصيلي'],
  ['5400','صيانة','تفصيلي'],
  ['5500','مشتريات ومواد','تفصيلي'],
  ['5600','مصاريف نقل','تفصيلي'],
  ['5700','مصاريف إدارية','تفصيلي'],
  ['5800','رسوم بنكية','تفصيلي'],
  ['5900','مصروفات أخرى','تفصيلي'],
];

// ===== UTILITIES (Enhanced for Ultimate System) =====

function getOrCreateSheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function formatHeader_(sh, row, numCols, bg, fg) {
  const r = sh.getRange(row, 1, 1, numCols);
  r.setBackground(bg || ULTIMATE_COLORS.primary)
   .setFontColor(fg || ULTIMATE_COLORS.white)
   .setFontWeight('bold')
   .setFontSize(11)
   .setHorizontalAlignment('center')
   .setVerticalAlignment('middle')
   .setWrap(true);
  sh.setRowHeight(row, 35);
}

function addDataValidation_(sh, startRow, col, numRows, values) {
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(values, true)
    .setAllowInvalid(false)
    .build();
  sh.getRange(startRow, col, numRows, 1).setDataValidation(rule);
}

function addDataValidationRange_(sh, startRow, col, numRows, sourceRange) {
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(sourceRange, true)
    .setAllowInvalid(false)
    .build();
  sh.getRange(startRow, col, numRows, 1).setDataValidation(rule);
}

function setColumnWidths_(sh, widths) {
  widths.forEach((w, i) => { if (w > 0) sh.setColumnWidth(i + 1, w); });
}

function applyFormulasBatch_(sh, startRow, endRow, col, formulaFn) {
  var arr = [];
  for (var r = startRow; r <= endRow; r++) arr.push([formulaFn(r)]);
  if (arr.length > 0) sh.getRange(startRow, col, arr.length, 1).setFormulas(arr);
}

function addConditionalFormatting_(sh, range, formula, bg) {
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(formula)
    .setBackground(bg)
    .setRanges([sh.getRange(range)])
    .build();
  const rules = sh.getConditionalFormatRules();
  rules.push(rule);
  sh.setConditionalFormatRules(rules);
}

// ===== MENU =====

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🌟 النظام المحاسبي الفائق')
    .addItem('🚀 إعداد النظام الفائق', 'setupUltimateSystem')
    .addSeparator()
    .addItem('🔄 تحديث لوحة التحكم', 'refreshUltimateDashboard')
    .addItem('🔒 حماية الخلايا المحسوبة', 'protectCalculatedCells')
    .addToUi();
}

// ===== MAIN ENTRY POINT =====

function setupUltimateSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  ui.alert('بدء إعداد النظام الفائق', 'سيتم إنشاء الأوراق الأساسية. قد يستغرق الأمر بعض الوقت.', ui.ButtonSet.OK);
  
  // Create core sheets
  createSettingsSheet_(ss);
  SpreadsheetApp.flush();
  createUltimateLedgerSheet_(ss);
  SpreadsheetApp.flush();
  createJournalSheet_(ss);
  SpreadsheetApp.flush();
  createTrialBalanceSheet_(ss);
  SpreadsheetApp.flush();
  createDashboardSheet_(ss);
  SpreadsheetApp.flush();
  
  // Delete default Sheet1 if exists
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  
  // Activate the Ultimate Ledger sheet
  ss.getSheetByName(ULTIMATE_SN.ultimateLedger).activate();
  
  ui.alert('✅ تم إعداد النظام الفائق بنجاح!', 'ابدأ بإدخال الحركات في ورقة "اليومية الفائقة".', ui.ButtonSet.OK);
}

// ===== CORE SHEETS CREATION =====

function createSettingsSheet_(ss) {
  const sh = getOrCreateSheet_(ss, ULTIMATE_SN.settings);
  sh.clear();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();
  sh.setRightToLeft(true);
  
  sh.getRange('A1').setValue('الإعدادات الأساسية للنظام الفائق').setFontWeight('bold').setFontSize(14).setBackground(ULTIMATE_COLORS.primary).setFontColor(ULTIMATE_COLORS.white);
  sh.getRange('A1:F1').merge().setHorizontalAlignment('center');
  
  // Branch Info
  sh.getRange('A3').setValue('اسم الفرع:').setFontWeight('bold');
  sh.getRange('B3').setValue('الفرع الرئيسي');
  sh.getRange('A4').setValue('كود الفرع:').setFontWeight('bold');
  sh.getRange('B4').setValue('BR001');
  
  // Chart of Accounts (COA) - dynamic from ULTIMATE_COA
  sh.getRange('A7').setValue('دليل الحسابات (COA)').setFontWeight('bold').setFontSize(12).setBackground(ULTIMATE_COLORS.dark).setFontColor(ULTIMATE_COLORS.white);
  sh.getRange('A7:D7').merge().setHorizontalAlignment('center');
  sh.getRange('A8:D8').setValues([['كود الحساب','اسم الحساب','المستوى','ملاحظات']]);
  formatHeader_(sh, 8, 4, ULTIMATE_COLORS.primary);
  
  const coaData = ULTIMATE_COA.map(r => [r[0], r[1], r[2], '']);
  sh.getRange(9, 1, coaData.length, 4).setValues(coaData);
  
  // Color code COA levels
  for (let i = 0; i < coaData.length; i++) {
    const row = 9 + i;
    const level = ULTIMATE_COA[i][2];
    if (level === 'رئيسي') {
      sh.getRange(row, 1, 1, 4).setBackground(ULTIMATE_COLORS.light).setFontWeight('bold').setFontSize(11);
    } else if (level === 'فرعي') {
      sh.getRange(row, 1, 1, 4).setBackground(ULTIMATE_COLORS.gray);
    }
  }
  
  // Named Ranges for dynamic references
  var existingNames = ss.getNamedRanges().map(function(n){ return n.getName(); });
  var namedRanges = {
    'UL_rng_COA_Names': sh.getRange('B9:B' + (8 + ULTIMATE_COA.length)),
    'UL_rng_COA_Codes': sh.getRange('A9:A' + (8 + ULTIMATE_COA.length)),
    'UL_BranchName': sh.getRange('B3'),
    'UL_BranchCode': sh.getRange('B4'),
  };
  Object.keys(namedRanges).forEach(function(name) {
    if (existingNames.indexOf(name) === -1) {
      ss.setNamedRange(name, namedRanges[name]);
    } else {
      ss.getNamedRange(name).setRange(namedRanges[name]); // Update existing named range
    }
  });
  
  setColumnWidths_(sh, [120, 250, 80, 200]);
  sh.setFrozenRows(8);
  sh.setTabColor(ULTIMATE_COLORS.dark);
}

function createUltimateLedgerSheet_(ss) {
  const sh = getOrCreateSheet_(ss, ULTIMATE_SN.ultimateLedger);
  sh.clear();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();
  sh.setRightToLeft(true);
  
  // --- Header Section (Row 1-2) ---
  sh.getRange('A1').setValue('اليومية الفائقة - إدخال سريع').setFontWeight('bold').setFontSize(16);
  sh.getRange('A1:Z1').merge().setBackground(ULTIMATE_COLORS.primary).setFontColor(ULTIMATE_COLORS.white).setHorizontalAlignment('center');
  sh.setRowHeight(1, 40);
  
  // Live Summary (KPIs) - Row 2
  sh.getRange('A2').setValue('صافي الربح اللحظي:').setFontWeight('bold').setBackground(ULTIMATE_COLORS.light);
  sh.getRange('B2').setFormula('=IFERROR(SUMIFS(\'القيود اليومية التلقائية\'!F:F,\'القيود اليومية التلقائية\'!D:D,"*إيرادات*") - SUMIFS(\'القيود اليومية التلقائية\'!F:F,\'القيود اليومية التلقائية\'!D:D,"*مصروفات*"),0)').setNumberFormat('#,##0.00').setFontWeight('bold').setFontSize(12).setBackground(ULTIMATE_COLORS.white);
  sh.getRange('C2').setValue('رصيد الصندوق:').setFontWeight('bold').setBackground(ULTIMATE_COLORS.light);
  sh.getRange('D2').setFormula('=IFERROR(INDEX(\'القيود اليومية التلقائية\'!H:H,MATCH(9.99E+307,\'القيود اليومية التلقائية\'!H:H)),0)').setNumberFormat('#,##0.00').setFontWeight('bold').setFontSize(12).setBackground(ULTIMATE_COLORS.white);
  sh.getRange('E2').setValue('تنبيهات:').setFontWeight('bold').setBackground(ULTIMATE_COLORS.light);
  sh.getRange('F2').setValue('لا توجد تنبيهات حالياً').setFontColor(ULTIMATE_COLORS.success).setFontWeight('bold').setBackground(ULTIMATE_COLORS.white);
  sh.getRange('A2:F2').setBorder(true, true, true, true, true, true, ULTIMATE_COLORS.dark, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(2, 30);
  
  // --- Data Entry Headers (Row 3-4) ---
  const headersRow3 = ['التاريخ', 'البيان', 'الحساب المدين (المتأثر)', 'الحساب الدائن (المتأثر)', 'المبلغ', 'المشروع', 'مركز التكلفة', 'رقم المستند', 'ملاحظات'];
  sh.getRange(3, 1, 1, headersRow3.length).setValues([headersRow3]);
  formatHeader_(sh, 3, headersRow3.length, ULTIMATE_COLORS.dark);
  
  // Example of Essam's horizontal input style (simplified for now)
  // This will be dynamically generated based on user's preferred expense/revenue categories
  const horizontalHeaders = ['مصروفات إدارية عامة', 'محروقات', 'وجبات ومشروبات', 'إيرادات مشاريع', 'إيرادات خدمات', 'مشتريات عامة', 'رواتب وأجور', 'عهد'];
  sh.getRange(4, 1, 1, horizontalHeaders.length + 2).setValues([['رقم الحركة', 'نوع الحركة', ...horizontalHeaders]]);
  formatHeader_(sh, 4, horizontalHeaders.length + 2, ULTIMATE_COLORS.accent);
  
  setColumnWidths_(sh, [100, 200, 150, 150, 100, 120, 120, 100, 200, 80, 120, 120, 120, 120, 120, 120, 120, 120]);
  
  // --- Data Entry Area (Row 5 onwards) ---
  const DATA_START_ROW = 5;
  const MAX_ROWS = 1000; // Allow up to 1000 entries for now
  
  // Date format
  sh.getRange(DATA_START_ROW, 1, MAX_ROWS - DATA_START_ROW + 1, 1).setNumberFormat('yyyy-mm-dd');
  
  // Dropdowns for accounts (from Settings sheet)
  const settSh = ss.getSheetByName(ULTIMATE_SN.settings);
  if (settSh) {
    addDataValidationRange_(sh, DATA_START_ROW, 3, MAX_ROWS - DATA_START_ROW + 1, ss.getRangeByName('UL_rng_COA_Names'));
    addDataValidationRange_(sh, DATA_START_ROW, 4, MAX_ROWS - DATA_START_ROW + 1, ss.getRangeByName('UL_rng_COA_Names'));
  }
  
  // Auto-numbering for 'رقم الحركة'
  applyFormulasBatch_(sh, DATA_START_ROW, MAX_ROWS, 10, function(r){ return '=IF(A' + r + '<>"",ROW()-' + (DATA_START_ROW - 1) + ',"")'; });
  
  // Conditional formatting for amounts
  sh.getRange(DATA_START_ROW, 5, MAX_ROWS - DATA_START_ROW + 1, 1).setNumberFormat('#,##0.00');
  addConditionalFormatting_(sh, 'E' + DATA_START_ROW + ':E' + MAX_ROWS, '=E' + DATA_START_ROW + '<0', ULTIMATE_COLORS.danger);
  
  sh.setFrozenRows(DATA_START_ROW - 1);
  sh.setTabColor(ULTIMATE_COLORS.accent);
}

function createJournalSheet_(ss) {
  const sh = getOrCreateSheet_(ss, ULTIMATE_SN.journal);
  sh.clear();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();
  sh.setRightToLeft(true);
  
  sh.getRange('A1').setValue('القيود اليومية التلقائية').setFontWeight('bold').setFontSize(14).setBackground(ULTIMATE_COLORS.primary).setFontColor(ULTIMATE_COLORS.white);
  sh.getRange('A1:H1').merge().setHorizontalAlignment('center');
  
  const headers = ['التاريخ', 'رقم القيد', 'البيان', 'الحساب المدين', 'الحساب الدائن', 'مبلغ مدين', 'مبلغ دائن', 'الرصيد الجاري'];
  sh.getRange(2, 1, 1, headers.length).setValues([headers]);
  formatHeader_(sh, 2, headers.length, ULTIMATE_COLORS.dark);
  setColumnWidths_(sh, [100, 80, 250, 150, 150, 100, 100, 120]);
  
  sh.setFrozenRows(2);
  sh.setTabColor(ULTIMATE_COLORS.primary);
}

function createTrialBalanceSheet_(ss) {
  const sh = getOrCreateSheet_(ss, ULTIMATE_SN.trial);
  sh.clear();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();
  sh.setRightToLeft(true);
  
  sh.getRange('A1').setValue('ميزان المراجعة اللحظي').setFontWeight('bold').setFontSize(14).setBackground(ULTIMATE_COLORS.dark).setFontColor(ULTIMATE_COLORS.white);
  sh.getRange('A1:G1').merge().setHorizontalAlignment('center');
  
  const headers = ['كود الحساب', 'اسم الحساب', 'إجمالي المدين', 'إجمالي الدائن', 'رصيد مدين', 'رصيد دائن', 'المستوى'];
  sh.getRange(2, 1, 1, headers.length).setValues([headers]);
  formatHeader_(sh, 2, headers.length, ULTIMATE_COLORS.primary);
  setColumnWidths_(sh, [100, 250, 120, 120, 120, 120, 80]);
  
  // Populate with COA from settings
  const settSh = ss.getSheetByName(ULTIMATE_SN.settings);
  const coaRange = settSh.getRangeByName('UL_rng_COA_Names');
  const coaCodesRange = settSh.getRangeByName('UL_rng_COA_Codes');
  
  if (coaRange && coaCodesRange) {
    const coaNames = coaRange.getValues();
    const coaCodes = coaCodesRange.getValues();
    const coaLevels = ULTIMATE_COA.map(r => r[2]);
    
    for (let i = 0; i < coaNames.length; i++) {
      const row = 3 + i;
      const accName = coaNames[i][0];
      const accCode = coaCodes[i][0];
      const accLevel = coaLevels[i];
      
      sh.getRange(row, 1).setValue(accCode);
      sh.getRange(row, 2).setValue(accName);
      sh.getRange(row, 7).setValue(accLevel);
      
      // Formulas for Debit/Credit totals from Journal
      const journalSheetName = '\'' + ULTIMATE_SN.journal + '\'';
      sh.getRange(row, 3).setFormula('=SUMIFS(' + journalSheetName + '!F:F,' + journalSheetName + '!D:D,"=' + accName + '")');
      sh.getRange(row, 4).setFormula('=SUMIFS(' + journalSheetName + '!G:G,' + journalSheetName + '!E:E,"=' + accName + '")');
      
      // Debit/Credit Balance
      sh.getRange(row, 5).setFormula('=IF(C' + row + '>D' + row + ',C' + row + '-D' + row + ',0)');
      sh.getRange(row, 6).setFormula('=IF(D' + row + '>C' + row + ',D' + row + '-C' + row + ',0)');
      
      // Apply color coding based on level
      if (accLevel === 'رئيسي') {
        sh.getRange(row, 1, 1, 7).setBackground(ULTIMATE_COLORS.light).setFontWeight('bold').setFontSize(11);
      } else if (accLevel === 'فرعي') {
        sh.getRange(row, 1, 1, 7).setBackground(ULTIMATE_COLORS.gray);
      }
    }
  }
  
  sh.getRange(3, 3, ULTIMATE_COA.length, 4).setNumberFormat('#,##0.00');
  
  // Totals row
  const totRow = 3 + ULTIMATE_COA.length + 1;
  sh.getRange(totRow, 2).setValue('الإجمالي').setFontWeight('bold').setFontSize(12).setBackground(ULTIMATE_COLORS.dark).setFontColor(ULTIMATE_COLORS.white);
  sh.getRange(totRow, 1).setBackground(ULTIMATE_COLORS.dark);
  sh.getRange(totRow, 3).setFormula('=SUM(C3:C' + (totRow-1) + ')').setFontWeight('bold').setBackground(ULTIMATE_COLORS.light).setNumberFormat('#,##0.00');
  sh.getRange(totRow, 4).setFormula('=SUM(D3:D' + (totRow-1) + ')').setFontWeight('bold').setBackground(ULTIMATE_COLORS.light).setNumberFormat('#,##0.00');
  sh.getRange(totRow, 5).setFormula('=SUM(E3:E' + (totRow-1) + ')').setFontWeight('bold').setBackground(ULTIMATE_COLORS.light).setNumberFormat('#,##0.00');
  sh.getRange(totRow, 6).setFormula('=SUM(F3:F' + (totRow-1) + ')').setFontWeight('bold').setBackground(ULTIMATE_COLORS.light).setNumberFormat('#,##0.00');
  
  // Balance check
  sh.getRange(totRow+1, 2).setValue('التحقق من التوازن').setFontWeight('bold');
  sh.getRange(totRow+1, 3).setFormula('=IF(ABS(C' + totRow + '-D' + totRow + ')<0.01,"✅ متوازن","⚠️ غير متوازن!")').setFontSize(14).setFontWeight('bold');
  sh.getRange(totRow+1, 5).setFormula('=IF(ABS(E' + totRow + '-F' + totRow + ')<0.01,"✅ متوازن","⚠️ غير متوازن!")').setFontSize(14).setFontWeight('bold');
  
  sh.setFrozenRows(2);
  sh.setTabColor(ULTIMATE_COLORS.dark);
}

function createDashboardSheet_(ss) {
  const sh = getOrCreateSheet_(ss, ULTIMATE_SN.dashboard);
  sh.clear();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();
  sh.setRightToLeft(true);
  
  sh.getRange('A1').setValue('لوحة التحكم الذكية').setFontWeight('bold').setFontSize(18);
  sh.getRange('A1:J1').merge().setBackground(ULTIMATE_COLORS.primary).setFontColor(ULTIMATE_COLORS.white).setHorizontalAlignment('center');
  sh.setRowHeight(1, 60);
  
  // Placeholder for KPIs and charts - will be populated in later phases
  sh.getRange('A3').setValue('مؤشرات الأداء الرئيسية (KPIs)').setFontWeight('bold').setFontSize(14).setBackground(ULTIMATE_COLORS.light).setFontColor(ULTIMATE_COLORS.dark);
  sh.getRange('A3:J3').merge().setHorizontalAlignment('center');
  
  sh.getRange('A5').setValue('الرسوم البيانية والتحليلات').setFontWeight('bold').setFontSize(14).setBackground(ULTIMATE_COLORS.light).setFontColor(ULTIMATE_COLORS.dark);
  sh.getRange('A5:J5').merge().setHorizontalAlignment('center');
  
  sh.setTabColor(ULTIMATE_COLORS.success);
}

// ===== Automation Functions (To be developed in Phase 2) =====

function onEdit(e) {
  // This function will be triggered on every edit to the spreadsheet
  // It will contain the logic for auto-journaling, live summaries, etc.
  // Placeholder for now.
}

function protectCalculatedCells() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  // Protect cells in Journal and Trial Balance sheets
  const journalSh = ss.getSheetByName(ULTIMATE_SN.journal);
  if (journalSh) {
    const prot = journalSh.getRange('A3:Z').protect(); // Protect all data rows
    prot.setDescription('محمي - بيانات القيود اليومية التلقائية');
    prot.setWarningOnly(true);
  }
  
  const trialSh = ss.getSheetByName(ULTIMATE_SN.trial);
  if (trialSh) {
    const prot = trialSh.getRange('C3:F' + (3 + ULTIMATE_COA.length + 1)).protect(); // Protect formula columns
    prot.setDescription('محمي - خلايا ميزان المراجعة المحسوبة');
    prot.setWarningOnly(true);
  }
  
  ui.alert('✅ تم حماية الخلايا المحسوبة بنجاح!');
}

// =====================================================
// Part 2: Advanced Automation & Intelligence
// =====================================================

/**
 * دالة التشغيل التلقائي عند التعديل (onEdit Trigger)
 * هذا هو "المحرك" الذي يجعل النظام يبدو ذكياً ومريحاً للعميل عصام
 */
function onEdit(e) {
  const range = e.range;
  const sheet = range.getSheet();
  const sheetName = sheet.getName();
  const row = range.getRow();
  const col = range.getColumn();
  const value = e.value;
  
  // فقط إذا كان التعديل في "اليومية الفائقة" وفي صفوف البيانات (من الصف 5 فصاعداً)
  if (sheetName === ULTIMATE_SN.ultimateLedger && row >= 5) {
    
    // 1. الذكاء الاستباقي: إذا أدخل "البيان" ولم يحدد الحسابات، نقوم بتخمينها
    if (col === 2 && value) {
      autoSuggestAccounts_(sheet, row, value);
    }
    
    // 2. الترحيل التلقائي: إذا تم إكمال السطر (التاريخ، البيان، المبلغ، والحسابات)
    if (isRowComplete_(sheet, row)) {
      autoJournalize_(sheet, row);
    }
    
    // 3. تحديث ملخصات الأعمدة (فلسفة عصام في رؤية الإجمالي تحت كل عمود)
    updateColumnSummaries_(sheet);
  }
}

/**
 * تخمين الحسابات بناءً على الكلمات المفتاحية في البيان
 */
function autoSuggestAccounts_(sh, row, text) {
  const suggestions = [
    { keywords: ['بنزين', 'ديزل', 'وقود', 'محروقات'], debit: 'محروقات', credit: 'الصندوق' },
    { keywords: ['غداء', 'عشاء', 'وجبة', 'مطعم', 'مشروبات'], debit: 'وجبات ومشروبات', credit: 'الصندوق' },
    { keywords: ['راتب', 'يومية', 'سلفة', 'أجور'], debit: 'رواتب وأجور', credit: 'الصندوق' },
    { keywords: ['صيانة', 'إصلاح'], debit: 'صيانة', credit: 'الصندوق' },
    { keywords: ['مبيعات', 'إيراد', 'دفعة'], debit: 'الصندوق', credit: 'إيرادات مشاريع' },
  ];
  
  for (let sug of suggestions) {
    if (sug.keywords.some(k => text.includes(k))) {
      sh.getRange(row, 3).setValue(sug.debit);
      sh.getRange(row, 4).setValue(sug.credit);
      break;
    }
  }
}

/**
 * التحقق من اكتمال بيانات السطر للترحيل
 */
function isRowComplete_(sh, row) {
  const data = sh.getRange(row, 1, 1, 5).getValues()[0];
  return data[0] && data[1] && data[2] && data[3] && data[4];
}

/**
 * الترحيل التلقائي إلى شيت القيود اليومية
 */
function autoJournalize_(sh, row) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const journalSh = ss.getSheetByName(ULTIMATE_SN.journal);
  const data = sh.getRange(row, 1, 1, 9).getValues()[0];
  
  const date = data[0];
  const desc = data[1];
  const debitAcc = data[2];
  const creditAcc = data[3];
  const amount = data[4];
  const project = data[5];
  const costCenter = data[6];
  const docNum = data[7];
  
  // البحث عن قيد موجود مسبقاً لهذا السطر لتحديثه بدلاً من تكراره
  const movementId = sh.getRange(row, 10).getValue();
  const lastRow = journalSh.getLastRow();
  let targetRow = lastRow + 1;
  
  if (lastRow > 2) {
    const ids = journalSh.getRange(3, 2, lastRow - 2, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (ids[i][0] === movementId) {
        targetRow = i + 3;
        break;
      }
    }
  }
  
  // كتابة القيد (كتابة واحدة تظهر في كل مكان)
  journalSh.getRange(targetRow, 1, 1, 8).setValues([[
    date, movementId, desc, debitAcc, creditAcc, amount, amount, 
    "=IF(ROW()=3, F3-G3, H" + (targetRow-1) + "+F" + targetRow + "-G" + targetRow + ")"
  ]]);
  
  // إضافة لون بسيط للسطر في اليومية الفائقة لتأكيد الترحيل
  sh.getRange(row, 1, 1, 10).setBackground('#E8F5E9'); 
}

/**
 * تحديث ملخصات الأعمدة (فلسفة عصام)
 * يقوم بحساب الإجماليات وعرضها في صف "طائر" أو في الأسفل بشكل ديناميكي
 */
function updateColumnSummaries_(sh) {
  // بدلاً من وضع الإجماليات في الأسفل وتغيير مكانها، سنضعها في صف ثابت في الأعلى (الصف 2)
  // أو نقوم بتحديث "الملخصات الذكية" في لوحة التحكم اللحظية
  const lastRow = sh.getLastRow();
  if (lastRow < 5) return;
  
  // تحديث رصيد الصندوق في الخلية D2
  sh.getRange('D2').setFormula('=IFERROR(INDEX(\'' + ULTIMATE_SN.journal + '\'!H:H,MATCH(9.99E+307,\'' + ULTIMATE_SN.journal + '\'!H:H)),0)');
}

/**
 * دالة لتنظيف وتحديث النظام بالكامل (Refresh)
 */
function refreshUltimateDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ledgerSh = ss.getSheetByName(ULTIMATE_SN.ultimateLedger);
  const journalSh = ss.getSheetByName(ULTIMATE_SN.journal);
  
  // مسح القيود القديمة وإعادة ترحيل كل شيء لضمان الدقة
  journalSh.getRange(3, 1, journalSh.getMaxRows(), journalSh.getMaxColumns()).clearContent();
  
  const lastRow = ledgerSh.getLastRow();
  if (lastRow >= 5) {
    for (let r = 5; r <= lastRow; r++) {
      if (isRowComplete_(ledgerSh, r)) {
        autoJournalize_(ledgerSh, r);
      }
    }
  }
  
  SpreadsheetApp.getUi().alert('✅ تم تحديث كافة الحسابات والتقارير بنجاح!');
}

// =====================================================
// Part 3: "Wow" Features - Live Reports, Smart Filters, Auto-Auditing
// =====================================================

/**
 * تحديث لوحة التحكم الذكية بمؤشرات الأداء الرئيسية والرسوم البيانية
 */
function updateDashboardKPIs_(ss) {
  const sh = ss.getSheetByName(ULTIMATE_SN.dashboard);
  const journalSh = ss.getSheetByName(ULTIMATE_SN.journal);
  
  if (!sh || !journalSh) return;
  
  // Clear previous KPIs
  sh.getRange("A4:J20").clearContent();
  
  // --- KPI Cards (Row 4-6) ---
  const kpis = [
    {label: 'إجمالي الإيرادات', formula: '=SUMIFS(\'القيود اليومية التلقائية\'!F:F,\'القيود اليومية التلقائية\'!D:D,"*إيرادات*")', color: ULTIMATE_COLORS.accent, col: 1},
    {label: 'إجمالي المصروفات', formula: '=SUMIFS(\'القيود اليومية التلقائية\'!F:F,\'القيود اليومية التلقائية\'!D:D,"*مصروفات*")', color: ULTIMATE_COLORS.danger, col: 3},
    {label: 'صافي الربح/الخسارة', formula: '=B4-D4', color: ULTIMATE_COLORS.primary, col: 5},
    {label: 'رصيد الصندوق الحالي', formula: '=IFERROR(INDEX(\'القيود اليومية التلقائية\'!H:H,MATCH(9.99E+307,\'القيود اليومية التلقائية\'!H:H)),0)', color: ULTIMATE_COLORS.warn, col: 7},
  ];
  
  kpis.forEach(kpi => {
    sh.getRange(4, kpi.col).setValue(kpi.label).setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center');
    sh.getRange(4, kpi.col, 1, 2).merge().setBackground(kpi.color).setFontColor(ULTIMATE_COLORS.white);
    sh.getRange(5, kpi.col).setFormula(kpi.formula).setFontWeight('bold').setFontSize(16).setHorizontalAlignment('center').setNumberFormat('#,##0.00');
    sh.getRange(5, kpi.col, 1, 2).merge().setBackground(ULTIMATE_COLORS.white).setBorder(true,true,true,true,false,false,kpi.color,SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    sh.setRowHeight(5, 50);
  });
  
  // --- Top 5 Expenses (Row 8 onwards) ---
  sh.getRange(8, 1).setValue('أكبر 5 مصروفات').setFontWeight('bold').setFontSize(12).setBackground(ULTIMATE_COLORS.danger).setFontColor(ULTIMATE_COLORS.white);
  sh.getRange(8, 1, 1, 3).merge().setHorizontalAlignment('center');
  sh.getRange(9, 1, 1, 3).setValues([['نوع المصروف', 'المبلغ', 'النسبة %']]);
  formatHeader_(sh, 9, 3, ULTIMATE_COLORS.dark);
  
  const expenseTypes = journalSh.getRange('D:D').getValues().flat().filter(String).filter(acc => acc.includes('مصروفات'));
  const uniqueExpenseTypes = [...new Set(expenseTypes)];
  
  let expenseData = [];
  let totalExpenses = 0;
  uniqueExpenseTypes.forEach(type => {
    const amount = journalSh.getRange('F:F').getValues().flat().reduce((sum, val, idx) => {
      if (journalSh.getRange(idx + 1, 4).getValue() === type) return sum + (parseFloat(val) || 0);
      return sum;
    }, 0);
    if (amount > 0) {
      expenseData.push({type: type, amount: amount});
      totalExpenses += amount;
    }
  });
  
  expenseData.sort((a, b) => b.amount - a.amount);
  
  for (let i = 0; i < Math.min(5, expenseData.length); i++) {
    const row = 10 + i;
    const percentage = totalExpenses > 0 ? (expenseData[i].amount / totalExpenses) : 0;
    sh.getRange(row, 1, 1, 3).setValues([[expenseData[i].type, expenseData[i].amount, percentage]]);
    sh.getRange(row, 2).setNumberFormat('#,##0.00');
    sh.getRange(row, 3).setNumberFormat('0.00%');
  }
  
  // --- Top 5 Revenues (Row 8 onwards, shifted right) ---
  sh.getRange(8, 5).setValue('أكبر 5 إيرادات').setFontWeight('bold').setFontSize(12).setBackground(ULTIMATE_COLORS.accent).setFontColor(ULTIMATE_COLORS.white);
  sh.getRange(8, 5, 1, 3).merge().setHorizontalAlignment('center');
  sh.getRange(9, 5, 1, 3).setValues([['نوع الإيراد', 'المبلغ', 'النسبة %']]);
  formatHeader_(sh, 9, 3, ULTIMATE_COLORS.dark);
  
  const revenueTypes = journalSh.getRange('E:E').getValues().flat().filter(String).filter(acc => acc.includes('إيرادات'));
  const uniqueRevenueTypes = [...new Set(revenueTypes)];
  
  let revenueData = [];
  let totalRevenues = 0;
  uniqueRevenueTypes.forEach(type => {
    const amount = journalSh.getRange('G:G').getValues().flat().reduce((sum, val, idx) => {
      if (journalSh.getRange(idx + 1, 5).getValue() === type) return sum + (parseFloat(val) || 0);
      return sum;
    }, 0);
    if (amount > 0) {
      revenueData.push({type: type, amount: amount});
      totalRevenues += amount;
    }
  });
  
  revenueData.sort((a, b) => b.amount - a.amount);
  
  for (let i = 0; i < Math.min(5, revenueData.length); i++) {
    const row = 10 + i;
    const percentage = totalRevenues > 0 ? (revenueData[i].amount / totalRevenues) : 0;
    sh.getRange(row, 5, 1, 3).setValues([[revenueData[i].type, revenueData[i].amount, percentage]]);
    sh.getRange(row, 6).setNumberFormat('#,##0.00');
    sh.getRange(row, 7).setNumberFormat('0.00%');
  }
  
  // --- Simple Cash Flow (Placeholder for now) ---
  sh.getRange(16, 1).setValue('التدفقات النقدية (آخر 7 أيام)').setFontWeight('bold').setFontSize(12).setBackground(ULTIMATE_COLORS.primary).setFontColor(ULTIMATE_COLORS.white);
  sh.getRange(16, 1, 1, 7).merge().setHorizontalAlignment('center');
  sh.getRange(17, 1, 1, 7).setValues([['التاريخ', 'وارد', 'منصرف', 'الصافي', 'رصيد الصندوق', 'رصيد البنك الرئيسي', 'الرصيد الكلي']]);
  formatHeader_(sh, 17, 7, ULTIMATE_COLORS.dark);
  
  // Add a refresh button to the dashboard
  sh.insertImage('https://img.icons8.com/ios-filled/50/000000/refresh.png', 9, 9, 20, 20);
  sh.getRange(9, 9).setValue('تحديث البيانات').setFontWeight('bold').setFontSize(10).setBackground(ULTIMATE_COLORS.light).setHorizontalAlignment('center');
  sh.getRange(9, 9).setBorder(true, true, true, true, false, false, ULTIMATE_COLORS.dark, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(9, 25);
  sh.setColumnWidth(9, 100);
  
  // Assign script to the refresh button (requires manual assignment in Google Sheets UI)
  // var image = sh.getImages()[0];
  // if (image) image.assignScript('refreshUltimateDashboard');
}

/**
 * دالة التدقيق التلقائي (Auto-Auditing)
 * تبحث عن الأخطاء الشائعة مثل عدم توازن القيود أو تكرار رقم المستند
 */
function autoAuditSystem_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const journalSh = ss.getSheetByName(ULTIMATE_SN.journal);
  const ledgerSh = ss.getSheetByName(ULTIMATE_SN.ultimateLedger);
  const ui = SpreadsheetApp.getUi();
  
  let auditMessages = [];
  
  // 1. التحقق من توازن القيود اليومية
  const lastJournalRow = journalSh.getLastRow();
  if (lastJournalRow > 2) {
    const debitTotal = journalSh.getRange(3, 6, lastJournalRow - 2, 1).getValues().flat().reduce((sum, val) => sum + (parseFloat(val) || 0), 0);
    const creditTotal = journalSh.getRange(3, 7, lastJournalRow - 2, 1).getValues().flat().reduce((sum, val) => sum + (parseFloat(val) || 0), 0);
    
    if (Math.abs(debitTotal - creditTotal) > 0.01) {
      auditMessages.push(`⚠️ عدم توازن إجمالي القيود اليومية! الفرق: ${ (debitTotal - creditTotal).toFixed(2) }`);
      // Highlight the total balance check in Trial Balance
      const trialSh = ss.getSheetByName(ULTIMATE_SN.trial);
      if (trialSh) trialSh.getRange(trialSh.getLastRow(), 3).setBackground(ULTIMATE_COLORS.danger);
    }
  }
  
  // 2. التحقق من تكرار رقم المستند في اليومية الفائقة (للفواتير مثلاً)
  const lastLedgerRow = ledgerSh.getLastRow();
  if (lastLedgerRow > 4) {
    const docNumbers = ledgerSh.getRange(5, 8, lastLedgerRow - 4, 1).getValues().flat().filter(String);
    const uniqueDocNumbers = new Set();
    const duplicates = new Set();
    docNumbers.forEach(num => {
      if (uniqueDocNumbers.has(num)) {
        duplicates.add(num);
      } else {
        uniqueDocNumbers.add(num);
      }
    });
    if (duplicates.size > 0) {
      auditMessages.push(`⚠️ توجد أرقام مستندات مكررة في اليومية الفائقة: ${[...duplicates].join(', ')}`);
      // Highlight rows with duplicate document numbers
      for (let r = 5; r <= lastLedgerRow; r++) {
        if (duplicates.has(ledgerSh.getRange(r, 8).getValue())) {
          ledgerSh.getRange(r, 8).setBackground(ULTIMATE_COLORS.warn);
        }
      }
    }
  }
  
  // 3. التحقق من وجود تواريخ مستقبلية بشكل غير منطقي
  const dates = ledgerSh.getRange(5, 1, lastLedgerRow - 4, 1).getValues().flat();
  const today = new Date();
  dates.forEach((date, index) => {
    if (date instanceof Date && date > today) {
      auditMessages.push(`⚠️ تاريخ مستقبلي غير منطقي في اليومية الفائقة بالصف ${index + 5}: ${Utilities.formatDate(date, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd')}`);
      ledgerSh.getRange(index + 5, 1).setBackground(ULTIMATE_COLORS.warn);
    }
  });

  // عرض رسائل التدقيق
  if (auditMessages.length > 0) {
    ui.alert('نتائج التدقيق التلقائي', auditMessages.join('\n'), ui.ButtonSet.OK);
    // Update dashboard alert
    const dashboardSh = ss.getSheetByName(ULTIMATE_SN.dashboard);
    if (dashboardSh) {
      dashboardSh.getRange('F2').setValue('توجد تنبيهات تدقيق!').setFontColor(ULTIMATE_COLORS.danger).setBackground(ULTIMATE_COLORS.warn);
    }
  } else {
    ui.alert('نتائج التدقيق التلقائي', '✅ لا توجد أخطاء تدقيق حالياً.', ui.ButtonSet.OK);
    const dashboardSh = ss.getSheetByName(ULTIMATE_SN.dashboard);
    if (dashboardSh) {
      dashboardSh.getRange('F2').setValue('لا توجد تنبيهات حالياً').setFontColor(ULTIMATE_COLORS.success).setBackground(ULTIMATE_COLORS.white);
    }
  }
}

// Override refreshUltimateDashboard to include KPI update and auditing
function refreshUltimateDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ledgerSh = ss.getSheetByName(ULTIMATE_SN.ultimateLedger);
  const journalSh = ss.getSheetByName(ULTIMATE_SN.journal);
  
  // Clear previous journal entries
  journalSh.getRange(3, 1, journalSh.getMaxRows(), journalSh.getMaxColumns()).clearContent();
  
  const lastRow = ledgerSh.getLastRow();
  if (lastRow >= 5) {
    for (let r = 5; r <= lastRow; r++) {
      if (isRowComplete_(ledgerSh, r)) {
        autoJournalize_(ledgerSh, r);
      }
    }
  }
  
  updateDashboardKPIs_(ss); // Update dashboard after journalizing
  autoAuditSystem_(); // Run audit after all data is processed
  
  SpreadsheetApp.getUi().alert('✅ تم تحديث كافة الحسابات والتقارير بنجاح!');
}

// Update onOpen to include autoAuditSystem_ in the menu
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🌟 النظام المحاسبي الفائق')
    .addItem('🚀 إعداد النظام الفائق', 'setupUltimateSystem')
    .addSeparator()
    .addItem('🔄 تحديث لوحة التحكم والتدقيق', 'refreshUltimateDashboard')
    .addItem('🔍 تشغيل التدقيق التلقائي', 'autoAuditSystem_')
    .addItem('🔒 حماية الخلايا المحسوبة', 'protectCalculatedCells')
    .addToUi();
}
