// =====================================================
// Part 3: Custody, Projects, Salaries, Partners
// =====================================================

function createCustodySheet_(ss) {
  const sh = getOrCreate_(ss, SN.custody);
  sh.clear();
  sh.setRightToLeft(true);
  const settSh = ss.getSheetByName(SN.settings);
  
  // === SUMMARY TABLE (Rows 1-12) ===
  sh.getRange(1, 1).setValue('ملخص عهد الموظفين').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, 1, 9).merge().setBackground(COLORS.primary).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const sumHeaders = ['اسم الموظف','كود الموظف','إجمالي المستلمة','إجمالي المصروف','إجمالي التسويات','الرصيد الحالي','الحالة','تاريخ آخر حركة','ملاحظات'];
  sh.getRange(2, 1, 1, 9).setValues([sumHeaders]);
  fmtHeader_(sh, 2, 9, COLORS.dark);
  setColWidths_(sh, [150,100,130,130,130,130,100,130,180]);
  
  // Summary formulas for 20 employee slots
  for (let i = 0; i < 20; i++) {
    const r = 3 + i;
    const empName = 'A' + r;
    // Link to settings employee names
    if (settSh && i < 20) {
      sh.getRange(r, 1).setFormula("=IF('" + SN.settings + "'!B" + (24 + i) + "<>\"\",'" + SN.settings + "'!B" + (24 + i) + ",\"\")");
      sh.getRange(r, 2).setFormula("=IF('" + SN.settings + "'!A" + (24 + i) + "<>\"\",'" + SN.settings + "'!A" + (24 + i) + ",\"\")");
    }
    // Totals from detail table
    sh.getRange(r, 3).setFormula('=IF(A' + r + '<>"",SUMIFS(J$26:J$525,C$26:C$525,A' + r + ',D$26:D$525,"صرف عهدة"),"")');;
    sh.getRange(r, 4).setFormula('=IF(A' + r + '<>"",SUMIFS(K$26:K$525,C$26:C$525,A' + r + ',D$26:D$525,"مصروف من العهدة"),"")');
    sh.getRange(r, 5).setFormula('=IF(A' + r + '<>"",SUMIFS(K$26:K$525,C$26:C$525,A' + r + ',D$26:D$525,"تسوية")+SUMIFS(K$26:K$525,C$26:C$525,A' + r + ',D$26:D$525,"رد عهدة"),"")');
    sh.getRange(r, 6).setFormula('=IF(A' + r + '<>"",C' + r + '-D' + r + '-E' + r + ',"")');
    sh.getRange(r, 7).setFormula('=IF(A' + r + '<>"",IF(F' + r + '>0,"مفتوحة",IF(F' + r + '=0,"مغلقة","سالبة ⚠️")),"")');
    sh.getRange(r, 8).setFormula('=IF(A' + r + '<>"",IFERROR(MAXIFS(A$26:A$525,C$26:C$525,A' + r + '),""),"")');
  }
  
  sh.getRange(3, 3, 20, 4).setNumberFormat('#,##0.00');
  addCondFmt_(sh, 'F3:F22', '=F3<0', COLORS.lightRed);
  addCondFmt_(sh, 'G3:G22', '=G3="سالبة ⚠️"', COLORS.lightRed);
  
  // === DETAIL TABLE (Row 24+) ===
  const detRow = 24;
  sh.getRange(detRow, 1).setValue('حركات العهد التفصيلية').setFontWeight('bold').setFontSize(13);
  sh.getRange(detRow, 1, 1, 15).merge().setBackground(COLORS.accent).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const detHeaders = ['التاريخ','رقم الحركة','اسم الموظف','نوع الحركة','مصدر الحركة','رقم المستند','البيان','الحساب المرتبط','المشروع','وارد للعهدة','منصرف من العهدة','الرصيد','حالة الاعتماد','رابط المرفق','ملاحظات'];
  sh.getRange(detRow+1, 1, 1, 15).setValues([detHeaders]);
  fmtHeader_(sh, detRow+1, 15, COLORS.dark);
  
  const DR = 500;
  // Auto number
  for (let r = detRow+2; r <= DR; r++) {
    sh.getRange(r, 2).setFormula('=IF(A' + r + '<>"",ROW()-' + (detRow+1) + ',"")');
  }
  
  // Running balance per employee
  sh.getRange(detRow+2, 12).setFormula('=IF(A' + (detRow+2) + '<>"",J' + (detRow+2) + '-K' + (detRow+2) + ',"")');
  for (let r = detRow+3; r <= DR; r++) {
    sh.getRange(r, 12).setFormula('=IF(A' + r + '<>"",IF(C' + r + '=C' + (r-1) + ',L' + (r-1) + '+J' + r + '-K' + r + ',J' + r + '-K' + r + '),"")');
  }
  
  // Dropdowns
  addDV_(sh, detRow+2, 4, DR-detRow-1, ['صرف عهدة','تسوية','رد عهدة','مصروف من العهدة']);
  addDV_(sh, detRow+2, 5, DR-detRow-1, ['صندوق','بنك رئيسي','بنك ثاني','بنك ثالث']);
  addDV_(sh, detRow+2, 13, DR-detRow-1, ['معتمد','قيد المراجعة','مرفوض']);
  
  if (settSh) {
    addDVRange_(sh, detRow+2, 3, DR-detRow-1, settSh.getRange('B24:B43'));
    addDVRange_(sh, detRow+2, 9, DR-detRow-1, settSh.getRange('A60:A79'));
    addDVRange_(sh, detRow+2, 8, DR-detRow-1, settSh.getRange('B82:B' + (81 + COA.length)));
  }
  
  sh.getRange(detRow+2, 1, DR-detRow, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(detRow+2, 10, DR-detRow, 3).setNumberFormat('#,##0.00');
  
  sh.setFrozenRows(detRow+1);
  sh.setTabColor(COLORS.warn);
}

// ===== PROJECTS SHEET =====

function createProjectsSheet_(ss) {
  const sh = getOrCreate_(ss, SN.projects);
  sh.clear();
  sh.setRightToLeft(true);
  const settSh = ss.getSheetByName(SN.settings);
  
  // === SUMMARY (Rows 1-22) ===
  sh.getRange(1, 1).setValue('ملخص المشاريع').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, 1, 14).merge().setBackground(COLORS.primary).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const sumH = ['كود المشروع','اسم المشروع','العميل','تاريخ البداية','تاريخ النهاية المتوقعة','الحالة','قيمة العقد','إجمالي الإيرادات','إجمالي المصروفات','صافي ربح/خسارة','نسبة الإنجاز %','الرصيد الحالي','آخر حركة','ملاحظات'];
  sh.getRange(2, 1, 1, 14).setValues([sumH]);
  fmtHeader_(sh, 2, 14, COLORS.dark);
  setColWidths_(sh, [110,180,150,120,120,110,130,130,130,130,100,120,120,180]);
  
  for (let i = 0; i < 20; i++) {
    const r = 3 + i;
    if (settSh) {
      sh.getRange(r, 1).setFormula("=IF('" + SN.settings + "'!A" + (60+i) + "<>\"\",'" + SN.settings + "'!A" + (60+i) + ",\"\")");
      sh.getRange(r, 2).setFormula("=IF('" + SN.settings + "'!B" + (60+i) + "<>\"\",'" + SN.settings + "'!B" + (60+i) + ",\"\")");
      sh.getRange(r, 3).setFormula("=IF('" + SN.settings + "'!C" + (60+i) + "<>\"\",'" + SN.settings + "'!C" + (60+i) + ",\"\")");
    }
    // Revenue from detail
    sh.getRange(r, 8).setFormula('=IF(A' + r + '<>"",SUMIFS(I$28:I$527,C$28:C$527,B' + r + ',D$28:D$527,"إيراد"),"")');
    sh.getRange(r, 9).setFormula('=IF(A' + r + '<>"",SUMIFS(J$28:J$527,C$28:C$527,B' + r + ',D$28:D$527,"مصروف"),"")');
    sh.getRange(r, 10).setFormula('=IF(A' + r + '<>"",H' + r + '-I' + r + ',"")');
    sh.getRange(r, 11).setFormula('=IF(AND(A' + r + '<>"",G' + r + '>0),ROUND(H' + r + '/G' + r + '*100,1),"")');
    sh.getRange(r, 12).setFormula('=IF(A' + r + '<>"",H' + r + '-I' + r + ',"")');
  }
  
  sh.getRange(3, 7, 20, 6).setNumberFormat('#,##0.00');
  addCondFmt_(sh, 'J3:J22', '=J3<0', COLORS.lightRed);
  addCondFmt_(sh, 'J3:J22', '=J3>0', COLORS.lightGreen);
  
  // === DETAIL TABLE (Row 25+) ===
  const detRow = 25;
  sh.getRange(detRow, 1).setValue('حركات المشاريع التفصيلية').setFontWeight('bold').setFontSize(13);
  sh.getRange(detRow, 1, 1, 14).merge().setBackground(COLORS.accent).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const detH = ['التاريخ','رقم الحركة','اسم المشروع','نوع الحركة','مصدر الحركة','الحساب المرتبط','البيان','العميل/المورد','مبلغ وارد','مبلغ منصرف','الرصيد','مركز التكلفة','رابط المرفق','ملاحظات'];
  sh.getRange(detRow+1, 1, 1, 14).setValues([detH]);
  fmtHeader_(sh, detRow+1, 14, COLORS.dark);
  
  const DR = 500;
  for (let r = detRow+2; r <= DR; r++) {
    sh.getRange(r, 2).setFormula('=IF(A' + r + '<>"",ROW()-' + (detRow+1) + ',"")');
  }
  
  // Running balance per project
  sh.getRange(detRow+2, 11).setFormula('=IF(A' + (detRow+2) + '<>"",I' + (detRow+2) + '-J' + (detRow+2) + ',"")');
  for (let r = detRow+3; r <= DR; r++) {
    sh.getRange(r, 11).setFormula('=IF(A' + r + '<>"",IF(C' + r + '=C' + (r-1) + ',K' + (r-1) + '+I' + r + '-J' + r + ',I' + r + '-J' + r + '),"")');
  }
  
  addDV_(sh, detRow+2, 4, DR-detRow-1, ['إيراد','مصروف','تحويل','تسوية']);
  addDV_(sh, detRow+2, 5, DR-detRow-1, ['صندوق','بنك رئيسي','بنك ثاني','بنك ثالث','عهدة']);
  if (settSh) {
    addDVRange_(sh, detRow+2, 3, DR-detRow-1, settSh.getRange('B60:B79'));
    addDVRange_(sh, detRow+2, 6, DR-detRow-1, settSh.getRange('B82:B' + (81 + COA.length)));
    addDVRange_(sh, detRow+2, 12, DR-detRow-1, settSh.getRange('G9:G13'));
  }
  
  sh.getRange(detRow+2, 1, DR-detRow, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(detRow+2, 9, DR-detRow, 3).setNumberFormat('#,##0.00');
  sh.setFrozenRows(detRow+1);
  sh.setTabColor('#FF6F00');
}

// ===== SALARIES SHEET =====

function createSalariesSheet_(ss) {
  const sh = getOrCreate_(ss, SN.salaries);
  sh.clear();
  sh.setRightToLeft(true);
  const settSh = ss.getSheetByName(SN.settings);
  
  // === EMPLOYEE DATA (Rows 1-23) ===
  sh.getRange(1, 1).setValue('بيانات الموظفين').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, 1, 14).merge().setBackground(COLORS.primary).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const empH = ['كود الموظف','اسم الموظف','المسمى الوظيفي','القسم','تاريخ التعيين','الراتب الأساسي','البدلات','الخصومات الثابتة','السلف','صافي الراتب','طريقة الصرف','الحساب البنكي','الحالة','ملاحظات'];
  sh.getRange(2, 1, 1, 14).setValues([empH]);
  fmtHeader_(sh, 2, 14, COLORS.dark);
  setColWidths_(sh, [100,160,140,120,120,120,110,120,100,120,110,140,90,180]);
  
  for (let i = 0; i < 20; i++) {
    const r = 3 + i;
    sh.getRange(r, 10).setFormula('=IF(A' + r + '<>"",F' + r + '+G' + r + '-H' + r + '-I' + r + ',"")');
  }
  sh.getRange(3, 6, 20, 5).setNumberFormat('#,##0.00');
  addDV_(sh, 3, 11, 20, ['نقدي','تحويل بنكي']);
  addDV_(sh, 3, 13, 20, ['نشط','متوقف','منتهي']);
  
  // === MONTHLY SALARY TABLE (Row 26+) ===
  const salRow = 26;
  sh.getRange(salRow, 1).setValue('كشف الرواتب الشهري').setFontWeight('bold').setFontSize(13);
  sh.getRange(salRow, 1, 1, 15).merge().setBackground(COLORS.accent).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const salH = ['الشهر','اسم الموظف','الراتب الأساسي','البدلات','الإضافي','الخصومات','السلف','التأمينات','صافي المستحق','المدفوع','المتبقي','تاريخ السداد','مصدر السداد','رقم المستند','ملاحظات'];
  sh.getRange(salRow+1, 1, 1, 15).setValues([salH]);
  fmtHeader_(sh, salRow+1, 15, COLORS.dark);
  
  const DR = 500;
  for (let r = salRow+2; r <= DR; r++) {
    sh.getRange(r, 9).setFormula('=IF(B' + r + '<>"",C' + r + '+D' + r + '+E' + r + '-F' + r + '-G' + r + '-H' + r + ',"")');
    sh.getRange(r, 11).setFormula('=IF(B' + r + '<>"",I' + r + '-J' + r + ',"")');
  }
  
  addDV_(sh, salRow+2, 1, DR-salRow-1, ['يناير','فبراير','مارس','أبريل','مايو','يونيو','يوليو','أغسطس','سبتمبر','أكتوبر','نوفمبر','ديسمبر']);
  addDV_(sh, salRow+2, 13, DR-salRow-1, ['صندوق','بنك رئيسي','بنك ثاني','بنك ثالث']);
  if (settSh) addDVRange_(sh, salRow+2, 2, DR-salRow-1, settSh.getRange('B24:B43'));
  
  sh.getRange(salRow+2, 3, DR-salRow, 9).setNumberFormat('#,##0.00');
  addCondFmt_(sh, 'K' + (salRow+2) + ':K' + DR, '=K' + (salRow+2) + '>0', COLORS.lightRed);
  sh.setFrozenRows(salRow+1);
  sh.setTabColor('#7B1FA2');
}

// ===== PARTNERS SHEET =====

function createPartnersSheet_(ss) {
  const sh = getOrCreate_(ss, SN.partners);
  sh.clear();
  sh.setRightToLeft(true);
  const settSh = ss.getSheetByName(SN.settings);
  
  // === SUMMARY (Rows 1-13) ===
  sh.getRange(1, 1).setValue('ملخص حسابات الشركاء').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, 1, 9).merge().setBackground(COLORS.primary).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const sumH = ['اسم الشريك','نسبة الشراكة %','رأس المال','إجمالي المسحوبات','إجمالي الإيداعات','نصيب الأرباح/الخسائر','الرصيد الحالي','آخر حركة','ملاحظات'];
  sh.getRange(2, 1, 1, 9).setValues([sumH]);
  fmtHeader_(sh, 2, 9, COLORS.dark);
  setColWidths_(sh, [160,110,130,130,130,140,130,120,180]);
  
  for (let i = 0; i < 10; i++) {
    const r = 3 + i;
    if (settSh) {
      sh.getRange(r, 1).setFormula("=IF('" + SN.settings + "'!A" + (47+i) + "<>\"\",'" + SN.settings + "'!A" + (47+i) + ",\"\")");
      sh.getRange(r, 2).setFormula("=IF('" + SN.settings + "'!B" + (47+i) + "<>\"\",'" + SN.settings + "'!B" + (47+i) + ",\"\")");
      sh.getRange(r, 3).setFormula("=IF('" + SN.settings + "'!C" + (47+i) + "<>\"\",'" + SN.settings + "'!C" + (47+i) + ",\"\")");
    }
    sh.getRange(r, 4).setFormula('=IF(A' + r + '<>"",SUMIFS(H$18:H$517,C$18:C$517,A' + r + '),"")');
    sh.getRange(r, 5).setFormula('=IF(A' + r + '<>"",SUMIFS(I$18:I$517,C$18:C$517,A' + r + '),"")');
    sh.getRange(r, 7).setFormula('=IF(A' + r + '<>"",C' + r + '+E' + r + '-D' + r + '+F' + r + ',"")');
  }
  sh.getRange(3, 3, 10, 5).setNumberFormat('#,##0.00');
  
  // === DETAIL (Row 15+) ===
  const detRow = 15;
  sh.getRange(detRow, 1).setValue('كشف حساب الشركاء التفصيلي').setFontWeight('bold').setFontSize(13);
  sh.getRange(detRow, 1, 1, 12).merge().setBackground(COLORS.accent).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  const detH = ['التاريخ','رقم الحركة','اسم الشريك','نوع الحركة','مصدر الحركة','البيان','المشروع','مبلغ مدين','مبلغ دائن','الرصيد','ملاحظات','رابط المرفق'];
  sh.getRange(detRow+1, 1, 1, 12).setValues([detH]);
  fmtHeader_(sh, detRow+1, 12, COLORS.dark);
  
  const DR = 500;
  for (let r = detRow+2; r <= DR; r++) {
    sh.getRange(r, 2).setFormula('=IF(A' + r + '<>"",ROW()-' + (detRow+1) + ',"")');
  }
  sh.getRange(detRow+2, 10).setFormula('=IF(A' + (detRow+2) + '<>"",H' + (detRow+2) + '-I' + (detRow+2) + ',"")');
  for (let r = detRow+3; r <= DR; r++) {
    sh.getRange(r, 10).setFormula('=IF(A' + r + '<>"",IF(C' + r + '=C' + (r-1) + ',J' + (r-1) + '+H' + r + '-I' + r + ',H' + r + '-I' + r + '),"")');
  }
  
  addDV_(sh, detRow+2, 4, DR-detRow-1, ['إيداع','سحب','توزيع أرباح','تحميل خسارة','تسوية']);
  addDV_(sh, detRow+2, 5, DR-detRow-1, ['صندوق','بنك رئيسي','بنك ثاني','بنك ثالث']);
  if (settSh) {
    addDVRange_(sh, detRow+2, 3, DR-detRow-1, settSh.getRange('A47:A56'));
    addDVRange_(sh, detRow+2, 7, DR-detRow-1, settSh.getRange('B60:B79'));
  }
  
  sh.getRange(detRow+2, 1, DR-detRow, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(detRow+2, 8, DR-detRow, 3).setNumberFormat('#,##0.00');
  sh.setFrozenRows(detRow+1);
  sh.setTabColor('#00695C');
}
