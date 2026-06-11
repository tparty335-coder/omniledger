// =====================================================
// Part 5: Journal Entries, Trial Balance, Reports, Dashboard
// =====================================================

function createJournalSheet_(ss) {
  const sh = getOrCreate_(ss, SN.journal);
  sh.clear();
  sh.setRightToLeft(true);
  const settSh = ss.getSheetByName(SN.settings);
  
  sh.getRange(1, 1).setValue('القيود اليومية').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, 1, 12).merge().setBackground(COLORS.primary).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  // Balance check indicator
  sh.getRange(1, 13).setValue('حالة التوازن:').setFontWeight('bold');
  sh.getRange(1, 14).setFormula('=IF(ABS(SUM(F3:F1000)-SUM(G3:G1000))<0.01,"✅ متوازن","⚠️ غير متوازن! الفرق: "&TEXT(SUM(F3:F1000)-SUM(G3:G1000),"#,##0.00"))');
  sh.getRange(1, 14).setFontWeight('bold').setFontSize(12);
  
  const headers = ['التاريخ','رقم القيد','البيان','الحساب المدين','الحساب الدائن','مبلغ المدين','مبلغ الدائن','الفرع','المشروع','مركز التكلفة','رقم المستند','ملاحظات'];
  sh.getRange(2, 1, 1, 12).setValues([headers]);
  fmtHeader_(sh, 2, 12, COLORS.dark);
  setColWidths_(sh, [110,90,250,180,180,130,130,100,130,120,110,180]);
  
  const DR = 1000;
  // Auto numbering
  for (let r = 3; r <= DR; r++) {
    sh.getRange(r, 2).setFormula('=IF(A' + r + '<>"",ROW()-2,"")');
  }
  
  // Dropdowns for accounts
  if (settSh) {
    const coaRange = settSh.getRange('B82:B' + (81 + COA.length));
    addDVRange_(sh, 3, 4, DR-2, coaRange);
    addDVRange_(sh, 3, 5, DR-2, coaRange);
    addDVRange_(sh, 3, 9, DR-2, settSh.getRange('B60:B79'));
    addDVRange_(sh, 3, 10, DR-2, settSh.getRange('G9:G13'));
  }
  
  // Branch auto-fill from settings
  for (let r = 3; r <= 100; r++) {
    sh.getRange(r, 8).setFormula("=IF(A" + r + "<>\"\",'" + SN.settings + "'!B2,\"\")");
  }
  
  sh.getRange(3, 1, DR-2, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(3, 6, DR-2, 2).setNumberFormat('#,##0.00');
  
  // Per-entry balance check (conditional formatting)
  // Highlight rows where individual entry debit != credit
  addCondFmt_(sh, 'A3:L' + DR, '=AND(A3<>"",ABS(F3-G3)>0.01)', COLORS.lightRed);
  
  // Totals
  const sumRow = DR + 2;
  sh.getRange(sumRow, 5).setValue('الإجمالي').setFontWeight('bold').setBackground(COLORS.lightYellow);
  sh.getRange(sumRow, 6).setFormula('=SUM(F3:F' + DR + ')').setFontWeight('bold').setNumberFormat('#,##0.00').setBackground(COLORS.lightGreen);
  sh.getRange(sumRow, 7).setFormula('=SUM(G3:G' + DR + ')').setFontWeight('bold').setNumberFormat('#,##0.00').setBackground(COLORS.lightGreen);
  sh.getRange(sumRow + 1, 5).setValue('الفرق').setFontWeight('bold');
  sh.getRange(sumRow + 1, 6).setFormula('=F' + sumRow + '-G' + sumRow).setFontWeight('bold').setNumberFormat('#,##0.00');
  
  sh.setFrozenRows(2);
  sh.setTabColor('#4A148C');
}

// ===== TRIAL BALANCE SHEET =====

function createTrialSheet_(ss) {
  const sh = getOrCreate_(ss, SN.trial);
  sh.clear();
  sh.setRightToLeft(true);
  
  sh.getRange(1, 1).setValue('ميزان المراجعة').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, 1, 8).merge().setBackground(COLORS.dark).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  // Filter controls
  sh.getRange(1, 9).setValue('الفترة:').setFontWeight('bold');
  sh.getRange(1, 10).setValue('الكل');
  sh.getRange(1, 11).setValue('الفرع:').setFontWeight('bold');
  sh.getRange(1, 12).setFormula("='" + SN.settings + "'!B2");
  
  const headers = ['كود الحساب','اسم الحساب','المستوى','إجمالي المدين','إجمالي الدائن','رصيد مدين','رصيد دائن','ملاحظات'];
  sh.getRange(2, 1, 1, 8).setValues([headers]);
  fmtHeader_(sh, 2, 8, COLORS.primary);
  setColWidths_(sh, [100,200,80,130,130,130,130,150]);
  
  // Fill from COA with formulas
  const jSheet = "'" + SN.journal + "'";
  for (let i = 0; i < COA.length; i++) {
    const r = 3 + i;
    const accName = COA[i][1];
    sh.getRange(r, 1).setValue(COA[i][0]);
    sh.getRange(r, 2).setValue(accName);
    sh.getRange(r, 3).setValue(COA[i][2]);
    
    // Total debit = sum where journal debit account = this account
    sh.getRange(r, 4).setFormula('=SUMIFS(' + jSheet + '!F:F,' + jSheet + '!D:D,"' + accName + '")');
    // Total credit = sum where journal credit account = this account
    sh.getRange(r, 5).setFormula('=SUMIFS(' + jSheet + '!G:G,' + jSheet + '!E:E,"' + accName + '")');
    // Debit balance
    sh.getRange(r, 6).setFormula('=IF(D' + r + '>E' + r + ',D' + r + '-E' + r + ',0)');
    // Credit balance
    sh.getRange(r, 7).setFormula('=IF(E' + r + '>D' + r + ',E' + r + '-D' + r + ',0)');
    
    // Color code by level
    if (COA[i][2] === 'رئيسي') {
      sh.getRange(r, 1, 1, 8).setBackground(COLORS.lightYellow).setFontWeight('bold');
    } else if (COA[i][2] === 'فرعي') {
      sh.getRange(r, 1, 1, 8).setBackground(COLORS.lightGreen);
    }
  }
  
  sh.getRange(3, 4, COA.length, 4).setNumberFormat('#,##0.00');
  
  // Totals row
  const totRow = 3 + COA.length + 1;
  sh.getRange(totRow, 2).setValue('الإجمالي').setFontWeight('bold').setFontSize(12).setBackground(COLORS.dark).setFontColor(COLORS.white);
  sh.getRange(totRow, 1).setBackground(COLORS.dark);
  sh.getRange(totRow, 4).setFormula('=SUM(D3:D' + (totRow-2) + ')').setFontWeight('bold').setBackground(COLORS.lightGreen).setNumberFormat('#,##0.00');
  sh.getRange(totRow, 5).setFormula('=SUM(E3:E' + (totRow-2) + ')').setFontWeight('bold').setBackground(COLORS.lightGreen).setNumberFormat('#,##0.00');
  sh.getRange(totRow, 6).setFormula('=SUM(F3:F' + (totRow-2) + ')').setFontWeight('bold').setBackground(COLORS.lightGreen).setNumberFormat('#,##0.00');
  sh.getRange(totRow, 7).setFormula('=SUM(G3:G' + (totRow-2) + ')').setFontWeight('bold').setBackground(COLORS.lightGreen).setNumberFormat('#,##0.00');
  
  // Balance check
  sh.getRange(totRow+1, 2).setValue('التحقق من التوازن').setFontWeight('bold');
  sh.getRange(totRow+1, 4).setFormula('=IF(ABS(D' + totRow + '-E' + totRow + ')<0.01,"✅","⚠️")').setFontSize(14);
  sh.getRange(totRow+1, 6).setFormula('=IF(ABS(F' + totRow + '-G' + totRow + ')<0.01,"✅","⚠️")').setFontSize(14);
  
  sh.setFrozenRows(2);
  sh.setTabColor('#311B92');
}

function refreshTrialBalance() {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SN.trial).getRange('D3').activate();
  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert('✅ تم تحديث ميزان المراجعة');
}

// ===== REPORTS SHEET =====

function createReportsSheet_(ss) {
  const sh = getOrCreate_(ss, SN.reports);
  sh.clear();
  sh.setRightToLeft(true);
  
  sh.getRange(1, 1).setValue('التقارير المالية').setFontWeight('bold').setFontSize(16);
  sh.getRange(1, 1, 1, 8).merge().setBackground(COLORS.dark).setFontColor(COLORS.white).setHorizontalAlignment('center');
  sh.setRowHeight(1, 50);
  
  // Filter controls
  sh.getRange(2, 1).setValue('من تاريخ:').setFontWeight('bold').setBackground(COLORS.light);
  sh.getRange(2, 2).setNumberFormat('yyyy-mm-dd');
  sh.getRange(2, 3).setValue('إلى تاريخ:').setFontWeight('bold').setBackground(COLORS.light);
  sh.getRange(2, 4).setNumberFormat('yyyy-mm-dd');
  sh.getRange(2, 5).setValue('المشروع:').setFontWeight('bold').setBackground(COLORS.light);
  sh.getRange(2, 6).setValue('الكل');
  sh.getRange(2, 7).setValue('مركز التكلفة:').setFontWeight('bold').setBackground(COLORS.light);
  sh.getRange(2, 8).setValue('الكل');
  
  setColWidths_(sh, [120,130,120,130,100,150,120,150]);
  
  // Report sections
  const reports = [
    {name: 'تقرير حركة الصندوق', row: 5, source: SN.cash, formula: 'cashSummary'},
    {name: 'تقرير الإيرادات', row: 12, source: SN.revenue, formula: 'revSummary'},
    {name: 'تقرير المصروفات', row: 19, source: SN.expenses, formula: 'expSummary'},
    {name: 'تقرير صافي الربح/الخسارة', row: 26, formula: 'profitLoss'},
    {name: 'تقرير المشاريع', row: 33, source: SN.projects},
    {name: 'تقرير العهد', row: 40, source: SN.custody},
    {name: 'تقرير الرواتب', row: 47, source: SN.salaries},
    {name: 'تقرير العملاء', row: 54, source: SN.customers},
    {name: 'تقرير الموردين', row: 61, source: SN.suppliers},
    {name: 'تقرير الشركاء', row: 68, source: SN.partners},
  ];
  
  reports.forEach(rpt => {
    sh.getRange(rpt.row, 1).setValue(rpt.name).setFontWeight('bold').setFontSize(12);
    sh.getRange(rpt.row, 1, 1, 8).merge().setBackground(COLORS.accent).setFontColor(COLORS.white).setHorizontalAlignment('center');
    
    if (rpt.formula === 'cashSummary') {
      sh.getRange(rpt.row+1, 1, 1, 4).setValues([['إجمالي الوارد','إجمالي المنصرف','صافي الحركة','الرصيد الحالي']]);
      fmtHeader_(sh, rpt.row+1, 4, COLORS.primary);
      sh.getRange(rpt.row+2, 1).setFormula("=SUM('" + SN.cash + "'!N:N)");
      sh.getRange(rpt.row+2, 2).setFormula("=SUM('" + SN.cash + "'!O:O)");
      sh.getRange(rpt.row+2, 3).setFormula('=A' + (rpt.row+2) + '-B' + (rpt.row+2));
      sh.getRange(rpt.row+2, 4).setFormula('=A' + (rpt.row+2) + '-B' + (rpt.row+2));
      sh.getRange(rpt.row+2, 1, 1, 4).setNumberFormat('#,##0.00');
    } else if (rpt.formula === 'revSummary') {
      sh.getRange(rpt.row+1, 1, 1, 2).setValues([['إجمالي الإيرادات','عدد العمليات']]);
      fmtHeader_(sh, rpt.row+1, 2, COLORS.success);
      sh.getRange(rpt.row+2, 1).setFormula("=SUM('" + SN.revenue + "'!F:F)").setNumberFormat('#,##0.00');
      sh.getRange(rpt.row+2, 2).setFormula("=COUNTA('" + SN.revenue + "'!A3:A)");
    } else if (rpt.formula === 'expSummary') {
      sh.getRange(rpt.row+1, 1, 1, 2).setValues([['إجمالي المصروفات','عدد العمليات']]);
      fmtHeader_(sh, rpt.row+1, 2, COLORS.danger);
      sh.getRange(rpt.row+2, 1).setFormula("=SUM('" + SN.expenses + "'!H:H)").setNumberFormat('#,##0.00');
      sh.getRange(rpt.row+2, 2).setFormula("=COUNTA('" + SN.expenses + "'!A3:A)");
    } else if (rpt.formula === 'profitLoss') {
      sh.getRange(rpt.row+1, 1, 1, 3).setValues([['إجمالي الإيرادات','إجمالي المصروفات','صافي الربح/الخسارة']]);
      fmtHeader_(sh, rpt.row+1, 3, COLORS.warn);
      sh.getRange(rpt.row+2, 1).setFormula("=SUM('" + SN.revenue + "'!F:F)").setNumberFormat('#,##0.00');
      sh.getRange(rpt.row+2, 2).setFormula("=SUM('" + SN.expenses + "'!H:H)").setNumberFormat('#,##0.00');
      sh.getRange(rpt.row+2, 3).setFormula('=A' + (rpt.row+2) + '-B' + (rpt.row+2)).setNumberFormat('#,##0.00').setFontWeight('bold').setFontSize(14);
    } else {
      sh.getRange(rpt.row+1, 1).setValue('← انتقل إلى شيت ' + (rpt.source || '')).setFontStyle('italic');
    }
  });
  
  sh.setFrozenRows(2);
  sh.setTabColor('#006064');
}

// ===== DASHBOARD SHEET =====

function createDashboardSheet_(ss) {
  const sh = getOrCreate_(ss, SN.dashboard);
  sh.clear();
  sh.setRightToLeft(true);
  
  sh.getRange(1, 1).setValue('لوحة التحكم').setFontWeight('bold').setFontSize(18);
  sh.getRange(1, 1, 1, 10).merge().setBackground(COLORS.dark).setFontColor(COLORS.white).setHorizontalAlignment('center');
  sh.setRowHeight(1, 60);
  
  setColWidths_(sh, [150,150,150,150,150,150,150,150,150,150]);
  
  // === KPI CARDS (Row 3-5) ===
  const kpis = [
    {label: 'إجمالي الإيرادات', formula: "=SUM('" + SN.revenue + "'!F:F)", color: COLORS.success, col: 1},
    {label: 'إجمالي المصروفات', formula: "=SUM('" + SN.expenses + "'!H:H)", color: COLORS.danger, col: 3},
    {label: 'صافي الربح/الخسارة', formula: "=SUM('" + SN.revenue + "'!F:F)-SUM('" + SN.expenses + "'!H:H)", color: COLORS.primary, col: 5},
    {label: 'رصيد الصندوق', formula: "=IFERROR(INDEX('" + SN.cash + "'!P:P,MATCH(9.99E+307,'" + SN.cash + "'!P:P)),0)", color: COLORS.accent, col: 7},
  ];
  
  kpis.forEach(kpi => {
    sh.getRange(3, kpi.col).setValue(kpi.label).setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center');
    sh.getRange(3, kpi.col, 1, 2).merge().setBackground(kpi.color).setFontColor(COLORS.white);
    sh.getRange(4, kpi.col).setFormula(kpi.formula).setFontWeight('bold').setFontSize(16).setHorizontalAlignment('center').setNumberFormat('#,##0.00');
    sh.getRange(4, kpi.col, 1, 2).merge().setBackground(COLORS.white).setBorder(true,true,true,true,false,false,kpi.color,SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    sh.setRowHeight(4, 50);
  });
  
  // === Row 2 KPIs: Bank balances ===
  const bankKpis = [
    {label: 'رصيد البنك الرئيسي', formula: "=IFERROR(INDEX('" + SN.bank1 + "'!Y:Y,MATCH(9.99E+307,'" + SN.bank1 + "'!Y:Y)),0)", col: 1},
    {label: 'رصيد البنك الثاني', formula: "=IFERROR(INDEX('" + SN.bank2 + "'!Y:Y,MATCH(9.99E+307,'" + SN.bank2 + "'!Y:Y)),0)", col: 3},
    {label: 'رصيد البنك الثالث', formula: "=IFERROR(INDEX('" + SN.bank3 + "'!Y:Y,MATCH(9.99E+307,'" + SN.bank3 + "'!Y:Y)),0)", col: 5},
    {label: 'إجمالي أرصدة العهد', formula: "=SUM('" + SN.custody + "'!F3:F22)", col: 7},
  ];
  
  bankKpis.forEach(kpi => {
    sh.getRange(6, kpi.col).setValue(kpi.label).setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center');
    sh.getRange(6, kpi.col, 1, 2).merge().setBackground(COLORS.light);
    sh.getRange(7, kpi.col).setFormula(kpi.formula).setFontWeight('bold').setFontSize(14).setHorizontalAlignment('center').setNumberFormat('#,##0.00');
    sh.getRange(7, kpi.col, 1, 2).merge().setBorder(true,true,true,true,false,false,COLORS.primary,SpreadsheetApp.BorderStyle.SOLID);
  });
  
  // === More KPIs Row 9 ===
  sh.getRange(9, 1).setValue('مستحقات العملاء').setFontWeight('bold').setBackground(COLORS.light);
  sh.getRange(9, 1, 1, 2).merge().setHorizontalAlignment('center');
  sh.getRange(10, 1).setFormula("=SUM('" + SN.customers + "'!G3:G32)").setFontWeight('bold').setFontSize(14).setNumberFormat('#,##0.00');
  sh.getRange(10, 1, 1, 2).merge().setHorizontalAlignment('center');
  
  sh.getRange(9, 3).setValue('مستحقات الموردين').setFontWeight('bold').setBackground(COLORS.light);
  sh.getRange(9, 3, 1, 2).merge().setHorizontalAlignment('center');
  sh.getRange(10, 3).setFormula("=SUM('" + SN.suppliers + "'!F3:F32)").setFontWeight('bold').setFontSize(14).setNumberFormat('#,##0.00');
  sh.getRange(10, 3, 1, 2).merge().setHorizontalAlignment('center');
  
  sh.getRange(9, 5).setValue('الرواتب المستحقة').setFontWeight('bold').setBackground(COLORS.light);
  sh.getRange(9, 5, 1, 2).merge().setHorizontalAlignment('center');
  sh.getRange(10, 5).setFormula("=SUMIFS('" + SN.salaries + "'!K28:K527,'" + SN.salaries + "'!K28:K527,\">0\")").setFontWeight('bold').setFontSize(14).setNumberFormat('#,##0.00');
  sh.getRange(10, 5, 1, 2).merge().setHorizontalAlignment('center');
  
  // === Chart Data Placeholder (Row 13+) ===
  sh.getRange(13, 1).setValue('📊 الرسوم البيانية').setFontWeight('bold').setFontSize(14);
  sh.getRange(13, 1, 1, 10).merge().setBackground(COLORS.accent).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  // Chart data for monthly comparison
  sh.getRange(14, 1).setValue('الشهر').setFontWeight('bold');
  sh.getRange(14, 2).setValue('الإيرادات').setFontWeight('bold');
  sh.getRange(14, 3).setValue('المصروفات').setFontWeight('bold');
  sh.getRange(14, 4).setValue('صافي الربح').setFontWeight('bold');
  fmtHeader_(sh, 14, 4, COLORS.primary);
  
  const months = ['يناير','فبراير','مارس','أبريل','مايو','يونيو','يوليو','أغسطس','سبتمبر','أكتوبر','نوفمبر','ديسمبر'];
  months.forEach((m, i) => {
    const r = 15 + i;
    sh.getRange(r, 1).setValue(m);
    sh.getRange(r, 2).setFormula("=SUMIFS('" + SN.revenue + "'!F:F,'" + SN.revenue + "'!G:G,A" + r + ")").setNumberFormat('#,##0.00');
    sh.getRange(r, 3).setFormula("=SUMIFS('" + SN.expenses + "'!H:H,'" + SN.expenses + "'!I:I,A" + r + ")").setNumberFormat('#,##0.00');
    sh.getRange(r, 4).setFormula('=B' + r + '-C' + r).setNumberFormat('#,##0.00');
  });
  
  // Create chart
  try {
    const chart = sh.newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(sh.getRange('A14:D26'))
      .setPosition(14, 6, 0, 0)
      .setOption('title', 'مقارنة الإيرادات والمصروفات الشهرية')
      .setOption('width', 600)
      .setOption('height', 350)
      .setOption('colors', [COLORS.success, COLORS.danger, COLORS.primary])
      .setOption('legend', {position: 'top'})
      .build();
    sh.insertChart(chart);
  } catch(e) {
    // Chart creation may fail in some contexts
  }
  
  sh.setFrozenRows(2);
  sh.setTabColor('#B71C1C');
}

function refreshDashboard() {
  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert('✅ تم تحديث لوحة التحكم');
}

// ===== PROTECT ALL FORMULAS =====

function protectAllFormulas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  let count = 0;
  
  sheets.forEach(sh => {
    const range = sh.getDataRange();
    const formulas = range.getFormulas();
    
    for (let r = 0; r < formulas.length; r++) {
      for (let c = 0; c < formulas[r].length; c++) {
        if (formulas[r][c] !== '') {
          const cell = sh.getRange(r + 1, c + 1);
          const prot = cell.protect();
          prot.setWarningOnly(true);
          count++;
        }
      }
    }
  });
  
  SpreadsheetApp.getUi().alert('✅ تم حماية ' + count + ' خلية تحتوي على معادلات');
}
