// =====================================================
// Part 4: Customers, Suppliers, Expense/Revenue Analysis
// =====================================================

function createCustomersSheet_(ss) {
  const sh = getOrCreate_(ss, SN.customers);
  sh.clear();
  sh.setRightToLeft(true);
  const settSh = ss.getSheetByName(SN.settings);
  
  // === SUMMARY ===
  sh.getRange(1, 1).setValue('ملخص العملاء').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, 1, 10).merge().setBackground(COLORS.primary).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const sumH = ['كود العميل','اسم العميل','رقم التواصل','المشروع المرتبط','إجمالي الفواتير','إجمالي التحصيلات','الرصيد المستحق','آخر تحصيل','الحالة','ملاحظات'];
  sh.getRange(2, 1, 1, 10).setValues([sumH]);
  fmtHeader_(sh, 2, 10, COLORS.dark);
  setColWidths_(sh, [100,160,130,140,130,130,130,120,90,180]);
  
  for (let i = 0; i < 30; i++) {
    const r = 3 + i;
    sh.getRange(r, 5).setFormula('=IF(B' + r + '<>"",SUMIFS(E$37:E$536,C$37:C$536,B' + r + '),"")');
    sh.getRange(r, 6).setFormula('=IF(B' + r + '<>"",SUMIFS(F$37:F$536,C$37:C$536,B' + r + '),"")');
    sh.getRange(r, 7).setFormula('=IF(B' + r + '<>"",E' + r + '-F' + r + ',"")');
  }
  sh.getRange(3, 5, 30, 3).setNumberFormat('#,##0.00');
  addDV_(sh, 3, 9, 30, ['نشط','غير نشط','محظور']);
  addCondFmt_(sh, 'G3:G32', '=G3>0', COLORS.lightYellow);
  
  // === DETAIL (Row 35+) ===
  const detRow = 35;
  sh.getRange(detRow, 1).setValue('كشف حساب العملاء التفصيلي').setFontWeight('bold').setFontSize(13);
  sh.getRange(detRow, 1, 1, 9).merge().setBackground(COLORS.accent).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const detH = ['التاريخ','رقم المستند','اسم العميل','البيان','مدين (فاتورة)','دائن (تحصيل)','الرصيد','المشروع','مصدر التحصيل','ملاحظات'];
  sh.getRange(detRow+1, 1, 1, 10).setValues([detH]);
  fmtHeader_(sh, detRow+1, 10, COLORS.dark);
  
  const DR = 500;
  sh.getRange(detRow+2, 7).setFormula('=IF(A' + (detRow+2) + '<>"",E' + (detRow+2) + '-F' + (detRow+2) + ',"")');
  for (let r = detRow+3; r <= DR; r++) {
    sh.getRange(r, 7).setFormula('=IF(A' + r + '<>"",IF(C' + r + '=C' + (r-1) + ',G' + (r-1) + '+E' + r + '-F' + r + ',E' + r + '-F' + r + '),"")');
  }
  
  addDV_(sh, detRow+2, 9, DR-detRow-1, ['صندوق','بنك رئيسي','بنك ثاني','بنك ثالث']);
  sh.getRange(detRow+2, 1, DR-detRow, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(detRow+2, 5, DR-detRow, 3).setNumberFormat('#,##0.00');
  sh.setFrozenRows(detRow+1);
  sh.setTabColor('#1565C0');
}

// ===== SUPPLIERS SHEET =====

function createSuppliersSheet_(ss) {
  const sh = getOrCreate_(ss, SN.suppliers);
  sh.clear();
  sh.setRightToLeft(true);
  
  // === SUMMARY ===
  sh.getRange(1, 1).setValue('ملخص الموردين').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, 1, 9).merge().setBackground(COLORS.primary).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const sumH = ['كود المورد','اسم المورد','نوع الخدمة/المواد','إجمالي الفواتير','إجمالي المدفوعات','الرصيد المستحق','آخر دفعة','الحالة','ملاحظات'];
  sh.getRange(2, 1, 1, 9).setValues([sumH]);
  fmtHeader_(sh, 2, 9, COLORS.dark);
  setColWidths_(sh, [100,160,160,130,130,130,120,90,180]);
  
  for (let i = 0; i < 30; i++) {
    const r = 3 + i;
    sh.getRange(r, 4).setFormula('=IF(B' + r + '<>"",SUMIFS(E$37:E$536,C$37:C$536,B' + r + '),"")');
    sh.getRange(r, 5).setFormula('=IF(B' + r + '<>"",SUMIFS(F$37:F$536,C$37:C$536,B' + r + '),"")');
    sh.getRange(r, 6).setFormula('=IF(B' + r + '<>"",D' + r + '-E' + r + ',"")');
  }
  sh.getRange(3, 4, 30, 3).setNumberFormat('#,##0.00');
  addDV_(sh, 3, 8, 30, ['نشط','غير نشط','محظور']);
  addCondFmt_(sh, 'F3:F32', '=F3>0', COLORS.lightRed);
  
  // === DETAIL (Row 35+) ===
  const detRow = 35;
  sh.getRange(detRow, 1).setValue('كشف حساب الموردين التفصيلي').setFontWeight('bold').setFontSize(13);
  sh.getRange(detRow, 1, 1, 9).merge().setBackground(COLORS.accent).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const detH = ['التاريخ','رقم المستند','اسم المورد','البيان','مدين (فاتورة)','دائن (سداد)','الرصيد','المشروع','مصدر السداد','ملاحظات'];
  sh.getRange(detRow+1, 1, 1, 10).setValues([detH]);
  fmtHeader_(sh, detRow+1, 10, COLORS.dark);
  
  const DR = 500;
  sh.getRange(detRow+2, 7).setFormula('=IF(A' + (detRow+2) + '<>"",E' + (detRow+2) + '-F' + (detRow+2) + ',"")');
  for (let r = detRow+3; r <= DR; r++) {
    sh.getRange(r, 7).setFormula('=IF(A' + r + '<>"",IF(C' + r + '=C' + (r-1) + ',G' + (r-1) + '+E' + r + '-F' + r + ',E' + r + '-F' + r + '),"")');
  }
  
  addDV_(sh, detRow+2, 9, DR-detRow-1, ['صندوق','بنك رئيسي','بنك ثاني','بنك ثالث']);
  sh.getRange(detRow+2, 1, DR-detRow, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(detRow+2, 5, DR-detRow, 3).setNumberFormat('#,##0.00');
  sh.setFrozenRows(detRow+1);
  sh.setTabColor('#D84315');
}

// ===== EXPENSE ANALYSIS SHEET =====

function createExpenseSheet_(ss) {
  const sh = getOrCreate_(ss, SN.expenses);
  sh.clear();
  sh.setRightToLeft(true);
  
  sh.getRange(1, 1).setValue('تحليل المصروفات').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, 1, 12).merge().setBackground(COLORS.danger).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const headers = ['التاريخ','نوع المصروف','الحساب الرئيسي','الحساب الفرعي','المشروع','مركز التكلفة','مصدر السداد','المبلغ','الشهر','الربع السنوي','السنة','ملاحظات'];
  sh.getRange(2, 1, 1, 12).setValues([headers]);
  fmtHeader_(sh, 2, 12, COLORS.dark);
  setColWidths_(sh, [110,150,140,140,130,120,120,120,80,80,80,180]);
  
  // Auto-populate from cash & banks using QUERY
  // This is a manual/semi-auto approach - data is pulled via formulas
  const DR = 500;
  for (let r = 3; r <= DR; r++) {
    // Auto month/quarter/year from date
    sh.getRange(r, 9).setFormula('=IF(A' + r + '<>"",TEXT(A' + r + ',"MMMM"),"")');
    sh.getRange(r, 10).setFormula('=IF(A' + r + '<>"","Q"&ROUNDUP(MONTH(A' + r + ')/3,0),"")');
    sh.getRange(r, 11).setFormula('=IF(A' + r + '<>"",YEAR(A' + r + '),"")');
  }
  
  addDV_(sh, 3, 7, DR-2, ['صندوق','بنك رئيسي','بنك ثاني','بنك ثالث','عهدة']);
  
  const settSh = ss.getSheetByName(SN.settings);
  if (settSh) {
    addDVRange_(sh, 3, 3, DR-2, settSh.getRange('B82:B' + (81 + COA.length)));
    addDVRange_(sh, 3, 5, DR-2, settSh.getRange('B60:B79'));
    addDVRange_(sh, 3, 6, DR-2, settSh.getRange('G9:G13'));
  }
  
  sh.getRange(3, 1, DR-2, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(3, 8, DR-2, 1).setNumberFormat('#,##0.00');
  
  // Summary at top-right
  sh.getRange(2, 14).setValue('إجمالي المصروفات').setFontWeight('bold').setBackground(COLORS.lightYellow);
  sh.getRange(2, 15).setFormula('=SUM(H3:H' + DR + ')').setFontWeight('bold').setNumberFormat('#,##0.00');
  
  sh.setFrozenRows(2);
  sh.setTabColor(COLORS.danger);
}

// ===== REVENUE ANALYSIS SHEET =====

function createRevenueSheet_(ss) {
  const sh = getOrCreate_(ss, SN.revenue);
  sh.clear();
  sh.setRightToLeft(true);
  
  sh.getRange(1, 1).setValue('تحليل الإيرادات').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, 1, 10).merge().setBackground(COLORS.success).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const headers = ['التاريخ','نوع الإيراد','العميل','المشروع','مصدر التحصيل','المبلغ','الشهر','الربع السنوي','السنة','ملاحظات'];
  sh.getRange(2, 1, 1, 10).setValues([headers]);
  fmtHeader_(sh, 2, 10, COLORS.dark);
  setColWidths_(sh, [110,150,160,130,120,120,80,80,80,180]);
  
  const DR = 500;
  for (let r = 3; r <= DR; r++) {
    sh.getRange(r, 7).setFormula('=IF(A' + r + '<>"",TEXT(A' + r + ',"MMMM"),"")');
    sh.getRange(r, 8).setFormula('=IF(A' + r + '<>"","Q"&ROUNDUP(MONTH(A' + r + ')/3,0),"")');
    sh.getRange(r, 9).setFormula('=IF(A' + r + '<>"",YEAR(A' + r + '),"")');
  }
  
  addDV_(sh, 3, 5, DR-2, ['صندوق','بنك رئيسي','بنك ثاني','بنك ثالث']);
  
  const settSh = ss.getSheetByName(SN.settings);
  if (settSh) {
    addDVRange_(sh, 3, 4, DR-2, settSh.getRange('B60:B79'));
    addDVRange_(sh, 3, 2, DR-2, settSh.getRange('D9:D13'));
  }
  
  sh.getRange(3, 1, DR-2, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(3, 6, DR-2, 1).setNumberFormat('#,##0.00');
  
  sh.getRange(2, 12).setValue('إجمالي الإيرادات').setFontWeight('bold').setBackground(COLORS.lightGreen);
  sh.getRange(2, 13).setFormula('=SUM(F3:F' + DR + ')').setFontWeight('bold').setNumberFormat('#,##0.00');
  
  sh.setFrozenRows(2);
  sh.setTabColor(COLORS.success);
}
