// =====================================================
// Part 2: Settings Sheet + Cash Box + Bank Sheets
// =====================================================

function createSettingsSheet_(ss) {
  const sh = getOrCreate_(ss, SN.settings);
  sh.clear();
  sh.setRightToLeft(true);
  
  // === Section 1: Branch Info (Row 1-6) ===
  sh.getRange('A1').setValue('بيانات الفرع').setFontWeight('bold').setFontSize(14).setBackground(COLORS.primary).setFontColor(COLORS.white);
  sh.getRange('A1:F1').merge().setHorizontalAlignment('center');
  
  const branchLabels = [['اسم الفرع',''],['كود الفرع',''],['البنك الرئيسي',''],['البنك الثاني',''],['البنك الثالث','']];
  sh.getRange('A2:B6').setValues(branchLabels);
  sh.getRange('A2:A6').setBackground(COLORS.light).setFontWeight('bold');
  sh.setColumnWidth(1, 180); sh.setColumnWidth(2, 250);
  
  // === Section 2: Payment Methods (Row 8) ===
  const r8 = 8;
  sh.getRange(r8, 1).setValue('طرق الدفع').setFontWeight('bold').setBackground(COLORS.accent).setFontColor(COLORS.white);
  sh.getRange(r8, 1, 1, 2).merge();
  const payments = [['نقدي'],['تحويل بنكي'],['شيك'],['بطاقة ائتمانية'],['حوالة'],['دفع إلكتروني']];
  sh.getRange(r8+1, 1, payments.length, 1).setValues(payments);
  
  // === Section 3: Project Statuses ===
  const r15 = 15;
  sh.getRange(r15, 1).setValue('حالات المشاريع').setFontWeight('bold').setBackground(COLORS.accent).setFontColor(COLORS.white);
  sh.getRange(r15, 1, 1, 2).merge();
  const statuses = [['جديد'],['جاري التنفيذ'],['متوقف'],['مكتمل'],['ملغي']];
  sh.getRange(r15+1, 1, statuses.length, 1).setValues(statuses);
  
  // === Section 4: Revenue Types (Col D) ===
  sh.getRange(r8, 4).setValue('أنواع الإيرادات').setFontWeight('bold').setBackground(COLORS.success).setFontColor(COLORS.white);
  sh.getRange(r8, 4, 1, 2).merge();
  const revTypes = [['إيرادات مشاريع'],['إيرادات خدمات'],['إيرادات استشارات'],['إيرادات صيانة'],['إيرادات أخرى']];
  sh.getRange(r8+1, 4, revTypes.length, 1).setValues(revTypes);
  sh.setColumnWidth(4, 180); sh.setColumnWidth(5, 180);
  
  // === Section 5: Expense Types (Col D, below revenue) ===
  const r14d = r8 + revTypes.length + 2;
  sh.getRange(r14d, 4).setValue('أنواع المصروفات').setFontWeight('bold').setBackground(COLORS.danger).setFontColor(COLORS.white);
  sh.getRange(r14d, 4, 1, 2).merge();
  const expTypes = [['رواتب وأجور'],['إيجارات'],['مرافق (كهرباء/ماء)'],['صيانة'],['مشتريات ومواد'],['مصاريف نقل'],['مصاريف إدارية'],['رسوم بنكية'],['ضيافة'],['تأمينات'],['مصروفات أخرى']];
  sh.getRange(r14d+1, 4, expTypes.length, 1).setValues(expTypes);
  
  // === Section 6: Cost Centers (Col G) ===
  sh.setColumnWidth(7, 180); sh.setColumnWidth(8, 150);
  sh.getRange(r8, 7).setValue('مراكز التكلفة').setFontWeight('bold').setBackground(COLORS.warn).setFontColor(COLORS.white);
  sh.getRange(r8, 7, 1, 2).merge();
  const ccList = [['إدارة عامة'],['مشاريع'],['صيانة'],['تسويق'],['موارد بشرية']];
  sh.getRange(r8+1, 7, ccList.length, 1).setValues(ccList);
  
  // === Section 7: Employees (Row 22+) ===
  const empRow = 22;
  sh.getRange(empRow, 1).setValue('قائمة الموظفين').setFontWeight('bold').setFontSize(12).setBackground(COLORS.primary).setFontColor(COLORS.white);
  sh.getRange(empRow, 1, 1, 5).merge().setHorizontalAlignment('center');
  sh.getRange(empRow+1, 1, 1, 5).setValues([['كود الموظف','اسم الموظف','المسمى الوظيفي','القسم','ملاحظات']]);
  fmtHeader_(sh, empRow+1, 5, COLORS.dark);
  // Leave 20 empty rows for employees
  sh.getRange(empRow+2, 1, 20, 5).setBackground(COLORS.white);
  
  // === Section 8: Partners (Row 45+) ===
  const partRow = 45;
  sh.getRange(partRow, 1).setValue('قائمة الشركاء').setFontWeight('bold').setFontSize(12).setBackground(COLORS.primary).setFontColor(COLORS.white);
  sh.getRange(partRow, 1, 1, 5).merge().setHorizontalAlignment('center');
  sh.getRange(partRow+1, 1, 1, 5).setValues([['اسم الشريك','نسبة الشراكة %','رأس المال','رقم التواصل','ملاحظات']]);
  fmtHeader_(sh, partRow+1, 5, COLORS.dark);
  sh.getRange(partRow+2, 1, 10, 5).setBackground(COLORS.white);
  
  // === Section 9: Projects (Row 58+) ===
  const projRow = 58;
  sh.getRange(projRow, 1).setValue('قائمة المشاريع').setFontWeight('bold').setFontSize(12).setBackground(COLORS.primary).setFontColor(COLORS.white);
  sh.getRange(projRow, 1, 1, 6).merge().setHorizontalAlignment('center');
  sh.getRange(projRow+1, 1, 1, 6).setValues([['كود المشروع','اسم المشروع','العميل','تاريخ البداية','الحالة','ملاحظات']]);
  fmtHeader_(sh, projRow+1, 6, COLORS.dark);
  sh.getRange(projRow+2, 1, 20, 6).setBackground(COLORS.white);
  // Dropdown for project status
  addDV_(sh, projRow+2, 5, 20, ['جديد','جاري التنفيذ','متوقف','مكتمل','ملغي']);
  
  // === Section 10: Chart of Accounts (Row 80+) ===
  const coaRow = 80;
  sh.getRange(coaRow, 1).setValue('دليل الحسابات').setFontWeight('bold').setFontSize(14).setBackground(COLORS.dark).setFontColor(COLORS.white);
  sh.getRange(coaRow, 1, 1, 4).merge().setHorizontalAlignment('center');
  sh.getRange(coaRow+1, 1, 1, 4).setValues([['كود الحساب','اسم الحساب','المستوى','ملاحظات']]);
  fmtHeader_(sh, coaRow+1, 4, COLORS.primary);
  
  // Fill COA
  const coaData = COA.map(r => [r[0], r[1], r[2], '']);
  sh.getRange(coaRow+2, 1, coaData.length, 4).setValues(coaData);
  
  // Color code COA levels
  for (let i = 0; i < coaData.length; i++) {
    const row = coaRow + 2 + i;
    const level = COA[i][2];
    if (level === 'رئيسي') {
      sh.getRange(row, 1, 1, 4).setBackground(COLORS.lightYellow).setFontWeight('bold').setFontSize(11);
    } else if (level === 'فرعي') {
      sh.getRange(row, 1, 1, 4).setBackground(COLORS.lightGreen).setFontWeight('bold');
    }
  }
  
  sh.setFrozenRows(0);
  sh.setTabColor(COLORS.primary);
}

// ===== CASH BOX SHEET =====

function createCashBoxSheet_(ss) {
  const sh = getOrCreate_(ss, SN.cash);
  sh.clear();
  sh.setRightToLeft(true);
  
  const headers = [
    'التاريخ','رقم القيد','رقم المستند','البيان','نوع الحركة','طريقة السداد',
    'الحساب الرئيسي','الحساب الفرعي','مركز التكلفة','المشروع','الموظف',
    'الشريك','المورد/العميل','مبلغ وارد','مبلغ منصرف','الرصيد',
    'تصنيف الإيراد','تصنيف المصروف','ملاحظات','رابط المرفق'
  ];
  
  // Title row
  sh.getRange(1, 1).setValue('حركات الصندوق').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, 1, headers.length).merge().setBackground(COLORS.primary).setFontColor(COLORS.white).setHorizontalAlignment('center');
  sh.setRowHeight(1, 40);
  
  // Headers
  sh.getRange(2, 1, 1, headers.length).setValues([headers]);
  fmtHeader_(sh, 2, headers.length, COLORS.dark);
  
  // Column widths
  setColWidths_(sh, [110,80,100,250,90,110,140,140,120,120,120,120,130,110,110,120,130,130,180,200]);
  
  const DR = 500; // data rows
  const sett = "'" + SN.settings + "'";
  
  // Auto numbering (col B)
  for (let r = 3; r <= DR; r++) {
    sh.getRange(r, 2).setFormula('=IF(A' + r + '<>"",ROW()-2,"")');
  }
  
  // Running balance (col P=16)
  sh.getRange(3, 16).setFormula('=IF(A3<>"",N3-O3,"")');
  for (let r = 4; r <= DR; r++) {
    sh.getRange(r, 16).setFormula('=IF(A' + r + '<>"",P' + (r-1) + '+N' + r + '-O' + r + ',"")');
  }
  
  // Dropdowns
  addDV_(sh, 3, 5, DR-2, ['وارد','منصرف']);
  
  // Payment methods from settings
  const settSh = ss.getSheetByName(SN.settings);
  if (settSh) {
    addDVRange_(sh, 3, 6, DR-2, settSh.getRange('A9:A14'));  // Payment methods
    addDVRange_(sh, 3, 9, DR-2, settSh.getRange('G9:G13'));  // Cost centers
    addDVRange_(sh, 3, 10, DR-2, settSh.getRange('A60:A79')); // Projects
    addDVRange_(sh, 3, 11, DR-2, settSh.getRange('B24:B43')); // Employees
    addDVRange_(sh, 3, 12, DR-2, settSh.getRange('A47:A56')); // Partners
    addDVRange_(sh, 3, 17, DR-2, settSh.getRange('D9:D13'));  // Revenue types
    addDVRange_(sh, 3, 18, DR-2, settSh.getRange('D' + (8 + 5 + 3) + ':D' + (8 + 5 + 3 + 10))); // Expense types
  }
  
  // Account dropdowns from COA
  if (settSh) {
    addDVRange_(sh, 3, 7, DR-2, settSh.getRange('B82:B' + (81 + COA.length))); // Main accounts
    addDVRange_(sh, 3, 8, DR-2, settSh.getRange('B82:B' + (81 + COA.length))); // Sub accounts
  }
  
  // Date format
  sh.getRange(3, 1, DR-2, 1).setNumberFormat('yyyy-mm-dd');
  // Number format for amounts
  sh.getRange(3, 14, DR-2, 3).setNumberFormat('#,##0.00');
  
  // Conditional: negative balance = red
  addCondFmt_(sh, 'P3:P' + DR, '=P3<0', COLORS.lightRed);
  
  // Freeze
  sh.setFrozenRows(2);
  sh.setTabColor(COLORS.success);
  
  // Summary row at bottom area
  const sumRow = DR + 2;
  sh.getRange(sumRow, 13).setValue('الإجمالي').setFontWeight('bold').setBackground(COLORS.lightYellow);
  sh.getRange(sumRow, 14).setFormula('=SUM(N3:N' + DR + ')').setFontWeight('bold').setBackground(COLORS.lightGreen);
  sh.getRange(sumRow, 15).setFormula('=SUM(O3:O' + DR + ')').setFontWeight('bold').setBackground(COLORS.lightRed);
  sh.getRange(sumRow, 16).setFormula('=N' + sumRow + '-O' + sumRow).setFontWeight('bold').setBackground(COLORS.lightYellow);
}

// ===== BANK SHEET (Template for 3 banks) =====

function createBankSheet_(ss, sheetName, bankLabel, settingsCell) {
  const sh = getOrCreate_(ss, sheetName);
  sh.clear();
  sh.setRightToLeft(true);
  
  const headers = [
    'التاريخ','رقم القيد','رقم المستند','البيان','نوع الحركة','طريقة السداد',
    'الحساب الرئيسي','الحساب الفرعي','مركز التكلفة','المشروع','الموظف',
    'الشريك','المورد/العميل','مبلغ وارد','مبلغ منصرف','الرصيد',
    'تصنيف الإيراد','تصنيف المصروف',
    'اسم البنك','رقم الحساب','نوع العملية','رقم العملية','رقم الحوالة',
    'رسوم بنكية','الرصيد البنكي','حالة المطابقة','ملاحظات المطابقة',
    'ملاحظات','رابط المرفق'
  ];
  
  // Title
  sh.getRange(1, 1).setValue(bankLabel).setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, 1, headers.length).merge().setBackground(COLORS.primary).setFontColor(COLORS.white).setHorizontalAlignment('center');
  sh.setRowHeight(1, 40);
  
  // Headers
  sh.getRange(2, 1, 1, headers.length).setValues([headers]);
  fmtHeader_(sh, 2, headers.length, COLORS.dark);
  
  setColWidths_(sh, [110,80,100,250,90,110,140,140,120,120,120,120,130,110,110,120,130,130,140,120,120,110,110,100,120,100,150,180,200]);
  
  const DR = 500;
  const settSh = ss.getSheetByName(SN.settings);
  
  // Auto numbering
  for (let r = 3; r <= DR; r++) {
    sh.getRange(r, 2).setFormula('=IF(A' + r + '<>"",ROW()-2,"")');
  }
  
  // Running balance (col P=16)
  sh.getRange(3, 16).setFormula('=IF(A3<>"",N3-O3,"")');
  for (let r = 4; r <= DR; r++) {
    sh.getRange(r, 16).setFormula('=IF(A' + r + '<>"",P' + (r-1) + '+N' + r + '-O' + r + ',"")');
  }
  
  // Bank balance including fees (col Y=25)
  sh.getRange(3, 25).setFormula('=IF(A3<>"",N3-O3-X3,"")');
  for (let r = 4; r <= DR; r++) {
    sh.getRange(r, 25).setFormula('=IF(A' + r + '<>"",Y' + (r-1) + '+N' + r + '-O' + r + '-X' + r + ',"")');
  }
  
  // Auto-fill bank name from settings
  if (settSh) {
    for (let r = 3; r <= 50; r++) {
      sh.getRange(r, 19).setFormula("=IF(A" + r + "<>\"\",'" + SN.settings + "'!" + settingsCell + ",\"\")");
    }
  }
  
  // Dropdowns
  addDV_(sh, 3, 5, DR-2, ['وارد','منصرف']);
  addDV_(sh, 3, 21, DR-2, ['إيداع','سحب','تحويل صادر','تحويل وارد','شيك صادر','شيك وارد','رسوم بنكية','أخرى']);
  addDV_(sh, 3, 26, DR-2, ['✅ مطابق','❌ غير مطابق','⏳ قيد المراجعة']);
  
  if (settSh) {
    addDVRange_(sh, 3, 6, DR-2, settSh.getRange('A9:A14'));
    addDVRange_(sh, 3, 9, DR-2, settSh.getRange('G9:G13'));
    addDVRange_(sh, 3, 10, DR-2, settSh.getRange('A60:A79'));
    addDVRange_(sh, 3, 11, DR-2, settSh.getRange('B24:B43'));
    addDVRange_(sh, 3, 12, DR-2, settSh.getRange('A47:A56'));
    addDVRange_(sh, 3, 7, DR-2, settSh.getRange('B82:B' + (81 + COA.length)));
    addDVRange_(sh, 3, 8, DR-2, settSh.getRange('B82:B' + (81 + COA.length)));
    addDVRange_(sh, 3, 17, DR-2, settSh.getRange('D9:D13'));
  }
  
  // Formats
  sh.getRange(3, 1, DR-2, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(3, 14, DR-2, 3).setNumberFormat('#,##0.00');
  sh.getRange(3, 24, DR-2, 2).setNumberFormat('#,##0.00');
  
  addCondFmt_(sh, 'P3:P' + DR, '=P3<0', COLORS.lightRed);
  addCondFmt_(sh, 'Y3:Y' + DR, '=Y3<0', COLORS.lightRed);
  
  sh.setFrozenRows(2);
  sh.setTabColor(COLORS.accent);
  
  // Totals
  const sumRow = DR + 2;
  sh.getRange(sumRow, 13).setValue('الإجمالي').setFontWeight('bold').setBackground(COLORS.lightYellow);
  sh.getRange(sumRow, 14).setFormula('=SUM(N3:N' + DR + ')').setFontWeight('bold');
  sh.getRange(sumRow, 15).setFormula('=SUM(O3:O' + DR + ')').setFontWeight('bold');
  sh.getRange(sumRow, 24).setFormula('=SUM(X3:X' + DR + ')').setFontWeight('bold');
}
