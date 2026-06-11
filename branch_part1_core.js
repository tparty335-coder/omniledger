// =====================================================
// النظام المحاسبي المتكامل - ملف الفرع (الجزء 1)
// Core Configuration, Utilities & Entry Points
// =====================================================

const COLORS = {
  primary: '#1565C0',
  dark: '#0D47A1',
  accent: '#00897B',
  warn: '#F57F17',
  danger: '#C62828',
  success: '#2E7D32',
  light: '#E3F2FD',
  lightYellow: '#FFF8E1',
  lightGreen: '#E8F5E9',
  lightRed: '#FFEBEE',
  gray: '#F5F5F5',
  white: '#FFFFFF',
};

const SN = {
  settings: 'الإعدادات ودليل الحسابات',
  cash: 'حركات الصندوق',
  bank1: 'البنك الرئيسي',
  bank2: 'البنك الثاني',
  bank3: 'البنك الثالث',
  custody: 'العهد',
  projects: 'المشاريع',
  salaries: 'الرواتب والموظفين',
  partners: 'حسابات الشركاء',
  customers: 'العملاء',
  suppliers: 'الموردين',
  expenses: 'تحليل المصروفات',
  revenue: 'تحليل الإيرادات',
  journal: 'القيود اليومية',
  trial: 'ميزان المراجعة',
  reports: 'التقارير',
  dashboard: 'لوحة التحكم',
};

const COA = [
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
  ['1220','سيارات','تفصيلي'],
  ['1230','أثاث ومفروشات','تفصيلي'],
  ['1240','مجمع الإهلاك','تفصيلي'],
  ['2000','الالتزامات','رئيسي'],
  ['2100','الالتزامات المتداولة','فرعي'],
  ['2110','الدائنون (الموردين)','تفصيلي'],
  ['2120','رواتب مستحقة','تفصيلي'],
  ['2130','ضرائب مستحقة','تفصيلي'],
  ['2140','مصروفات مستحقة','تفصيلي'],
  ['3000','حقوق الملكية','رئيسي'],
  ['3100','رأس المال','فرعي'],
  ['3200','حسابات الشركاء','فرعي'],
  ['3300','أرباح محتجزة','فرعي'],
  ['3400','جاري الشركاء','تفصيلي'],
  ['4000','الإيرادات','رئيسي'],
  ['4100','إيرادات مشاريع','تفصيلي'],
  ['4200','إيرادات خدمات','تفصيلي'],
  ['4300','إيرادات أخرى','تفصيلي'],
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

// ===== UTILITIES =====

function getOrCreate_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function fmtHeader_(sh, row, numCols, bg, fg) {
  const r = sh.getRange(row, 1, 1, numCols);
  r.setBackground(bg || COLORS.primary)
   .setFontColor(fg || COLORS.white)
   .setFontWeight('bold')
   .setFontSize(11)
   .setHorizontalAlignment('center')
   .setVerticalAlignment('middle')
   .setWrap(true);
  sh.setRowHeight(row, 35);
}

function fmtSubHeader_(sh, row, numCols, bg) {
  const r = sh.getRange(row, 1, 1, numCols);
  r.setBackground(bg || COLORS.accent)
   .setFontColor(COLORS.white)
   .setFontWeight('bold')
   .setFontSize(10)
   .setHorizontalAlignment('center');
  sh.setRowHeight(row, 30);
}

function addDV_(sh, startRow, col, numRows, values) {
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(values, true)
    .setAllowInvalid(false)
    .build();
  sh.getRange(startRow, col, numRows, 1).setDataValidation(rule);
}

function addDVRange_(sh, startRow, col, numRows, sourceRange) {
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(sourceRange, true)
    .setAllowInvalid(false)
    .build();
  sh.getRange(startRow, col, numRows, 1).setDataValidation(rule);
}

function setColWidths_(sh, widths) {
  widths.forEach((w, i) => { if (w > 0) sh.setColumnWidth(i + 1, w); });
}

function protectFormulas_(sh, ranges) {
  ranges.forEach(r => {
    const prot = sh.getRange(r).protect();
    prot.setDescription('محمي - يحتوي على معادلات');
    prot.setWarningOnly(true);
  });
}

function addCondFmt_(sh, range, formula, bg) {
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
  SpreadsheetApp.getUi().createMenu('⚙️ النظام المحاسبي')
    .addItem('🏗️ بناء النظام كاملاً', 'setupBranchSystem')
    .addSeparator()
    .addItem('📊 تحديث لوحة التحكم', 'refreshDashboard')
    .addItem('📋 تحديث ميزان المراجعة', 'refreshTrialBalance')
    .addItem('🔒 حماية المعادلات', 'protectAllFormulas')
    .addToUi();
}

// ===== MAIN ENTRY =====

function setupBranchSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  ui.alert('بدء بناء النظام', 'سيتم إنشاء 17 شيت. قد يستغرق الأمر دقيقة.', ui.ButtonSet.OK);
  
  createSettingsSheet_(ss);
  createCashBoxSheet_(ss);
  createBankSheet_(ss, SN.bank1, 'البنك الرئيسي', 'B3');
  createBankSheet_(ss, SN.bank2, 'البنك الثاني', 'B4');
  createBankSheet_(ss, SN.bank3, 'البنك الثالث', 'B5');
  createCustodySheet_(ss);
  createProjectsSheet_(ss);
  createSalariesSheet_(ss);
  createPartnersSheet_(ss);
  createCustomersSheet_(ss);
  createSuppliersSheet_(ss);
  createExpenseSheet_(ss);
  createRevenueSheet_(ss);
  createJournalSheet_(ss);
  createTrialSheet_(ss);
  createReportsSheet_(ss);
  createDashboardSheet_(ss);
  
  // Delete default Sheet1 if exists
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  
  // Activate settings
  ss.getSheetByName(SN.settings).activate();
  
  ui.alert('✅ تم بناء النظام بنجاح!', 'تم إنشاء 17 شيت.\nابدأ بتعبئة بيانات الفرع في شيت الإعدادات.', ui.ButtonSet.OK);
}
