// ═══════════════════════════════════════════════════════════════
// OmniLedger — Consolidated Multi-Branch Accounting System
// ═══════════════════════════════════════════════════════════════

var COLORS = {
  primary:'#1A237E', dark:'#263238', accent:'#FF6F00', success:'#2E7D32',
  danger:'#C62828', warn:'#F57F17', white:'#FFFFFF', light:'#F5F5F5',
  lightYellow:'#FFF9C4', lightGreen:'#E8F5E9', lightRed:'#FFEBEE'
};

function setupConsolidatedSystem() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  
  var result = ui.prompt('إعداد النظام المجمع',
    'أدخل روابط ملفات الفروع (كل رابط في سطر منفصل).\nمثال:\nhttps://docs.google.com/spreadsheets/d/ABC123/edit\nhttps://docs.google.com/spreadsheets/d/DEF456/edit',
    ui.ButtonSet.OK_CANCEL);
  
  if (result.getSelectedButton() !== ui.Button.OK) return;
  
  var links = result.getResponseText().trim().split('\n').filter(function(l){return l.trim()!=='';});
  if (links.length === 0) { ui.alert('خطأ', 'لم يتم إدخال أي روابط.', ui.ButtonSet.OK); return; }
  
  var branchIds = links.map(function(link) {
    var match = link.match(/\/d\/([a-zA-Z0-9_-]+)/);
    return match ? match[1] : null;
  }).filter(function(id){return id!==null;});
  
  if (branchIds.length === 0) { ui.alert('خطأ', 'الروابط غير صالحة.', ui.ButtonSet.OK); return; }
  
  // Allow IMPORTRANGE for all branches
  branchIds.forEach(function(id) {
    try { SpreadsheetApp.openById(id); } catch(e) {}
  });
  
  createBranchListSheet_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedCash_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedBanks_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedDashboard_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedRevenue_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedExpenses_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedCashFlow_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedTrialBalance_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedProjects_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedCustody_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedSalaries_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedCustomers_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedSuppliers_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedPartners_(ss, branchIds);
  SpreadsheetApp.flush();
  createConsolidatedJournal_(ss, branchIds);
  SpreadsheetApp.flush();

  var def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  
  ss.getSheetByName('قائمة الفروع').activate();
  ui.alert('✅ تم بناء النظام المجمع!', 'تم ربط ' + branchIds.length + ' فرع بنجاح.\nتأكد من قبول IMPORTRANGE لكل فرع.', ui.ButtonSet.OK);
}

// ═══ Helper Functions ═══
function getOrCreate_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}
function fmtHeader_(sh, row, cols, bg) {
  sh.getRange(row, 1, 1, cols).setBackground(bg).setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
}
function imp_(id, range) {
  return "=IFERROR(IMPORTRANGE(\"" + id + "\",\"" + range + "\"),0)";
}
function impText_(id, range) {
  return "=IFERROR(IMPORTRANGE(\"" + id + "\",\"" + range + "\"),\"\")";
}

// ═══ 1. Branch List ═══
function createBranchListSheet_(ss, branchIds) {
  var sh = getOrCreate_(ss, 'قائمة الفروع');
  sh.clear(); sh.setRightToLeft(true);
  
  sh.getRange(1,1).setValue('إدارة الفروع المركزية — OmniLedger').setFontSize(16).setFontWeight('bold');
  sh.getRange(1,1,1,6).merge().setBackground(COLORS.primary).setFontColor(COLORS.white).setHorizontalAlignment('center');
  sh.setRowHeight(1, 50);
  
  sh.getRange(2,1,1,6).setValues([['#','معرّف الفرع','اسم الفرع','الرابط','حالة الاتصال','آخر تحديث']]);
  fmtHeader_(sh, 2, 6, COLORS.dark);
  sh.setColumnWidth(1,40); sh.setColumnWidth(2,300); sh.setColumnWidth(3,200);
  sh.setColumnWidth(4,350); sh.setColumnWidth(5,120); sh.setColumnWidth(6,150);
  
  for (var i = 0; i < branchIds.length; i++) {
    var r = 3 + i;
    sh.getRange(r, 1).setValue(i + 1);
    sh.getRange(r, 2).setValue(branchIds[i]);
    sh.getRange(r, 3).setFormula(impText_(branchIds[i], "'الإعدادات'!B2"));
    sh.getRange(r, 4).setValue('https://docs.google.com/spreadsheets/d/' + branchIds[i]);
    sh.getRange(r, 5).setFormula("=IF(IFERROR(IMPORTRANGE(\"" + branchIds[i] + "\",\"'الإعدادات'!A1\"),\"ERR\")=\"ERR\",\"❌ غير متصل\",\"✅ متصل\")");
    sh.getRange(r, 6).setFormula('=NOW()').setNumberFormat('yyyy-mm-dd HH:mm');
  }
  sh.setTabColor(COLORS.primary);
}

// ═══ 2. Consolidated Dashboard ═══
function createConsolidatedDashboard_(ss, branchIds) {
  var sh = getOrCreate_(ss, 'لوحة التحكم المجمعة');
  sh.clear(); sh.setRightToLeft(true);
  var n = branchIds.length;
  
  sh.getRange(1,1).setValue('لوحة التحكم المجمعة — ' + n + ' فرع').setFontSize(16).setFontWeight('bold');
  sh.getRange(1,1,1,8).merge().setBackground(COLORS.primary).setFontColor(COLORS.white).setHorizontalAlignment('center');
  sh.setRowHeight(1, 50);
  
  // Headers
  var headers = ['المؤشر'];
  for (var i = 0; i < n; i++) headers.push('فرع ' + (i+1));
  headers.push('الإجمالي المجمع');
  sh.getRange(2,1,1,headers.length).setValues([headers]);
  fmtHeader_(sh, 2, headers.length, COLORS.dark);
  
  var kpis = [
    {label:'إجمالي الإيرادات', range:"'تحليل الإيرادات'!M3"},
    {label:'إجمالي المصروفات', range:"'تحليل المصروفات'!O3"},
    {label:'صافي الربح/الخسارة', formula:'rev-exp'},
    {label:'رصيد الصندوق', range:"'حركات الصندوق'!P502"},
    {label:'رصيد البنك الرئيسي', range:"'البنك الرئيسي'!Y502"},
    {label:'عدد الموظفين', range:"'الإعدادات'!A24:A43", count:true},
    {label:'عدد المشاريع النشطة', range:"'الإعدادات'!A60:A79", count:true},
  ];
  
  for (var k = 0; k < kpis.length; k++) {
    var kr = 3 + k;
    sh.getRange(kr, 1).setValue(kpis[k].label).setFontWeight('bold');
    
    for (var b = 0; b < n; b++) {
      var col = 2 + b;
      if (kpis[k].formula === 'rev-exp') {
        sh.getRange(kr, col).setFormula('=' + String.fromCharCode(65+col-1) + '3-' + String.fromCharCode(65+col-1) + '4');
      } else if (kpis[k].count) {
        sh.getRange(kr, col).setFormula("=IFERROR(COUNTA(IMPORTRANGE(\"" + branchIds[b] + "\",\"" + kpis[k].range + "\")),0)");
      } else {
        sh.getRange(kr, col).setFormula(imp_(branchIds[b], kpis[k].range));
      }
      sh.getRange(kr, col).setNumberFormat('#,##0.00');
    }
    
    // Total column
    var totCol = 2 + n;
    var startLetter = 'B';
    var endLetter = String.fromCharCode(65 + n);
    sh.getRange(kr, totCol).setFormula('=SUM(' + startLetter + kr + ':' + endLetter + kr + ')');
    sh.getRange(kr, totCol).setNumberFormat('#,##0.00').setFontWeight('bold').setBackground(COLORS.lightYellow);
  }
  
  // Conditional formatting
  sh.getRange(5, 2, 1, n+1).setBackground(COLORS.lightGreen);
  sh.getRange(3, 1, kpis.length, n+2).setBorder(true,true,true,true,true,true);
  
  // === Branch comparison chart area ===
  var chartRow = 3 + kpis.length + 2;
  sh.getRange(chartRow, 1).setValue('📊 مقارنة أداء الفروع').setFontSize(14).setFontWeight('bold');
  sh.getRange(chartRow, 1, 1, n+2).merge().setBackground(COLORS.accent).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  sh.getRange(chartRow+1, 1, 1, n+2).setValues([headers]);
  fmtHeader_(sh, chartRow+1, n+2, COLORS.dark);
  
  var metrics = ['الإيرادات','المصروفات','صافي الربح'];
  for (var m = 0; m < metrics.length; m++) {
    sh.getRange(chartRow+2+m, 1).setValue(metrics[m]);
    for (var bb = 0; bb < n; bb++) {
      sh.getRange(chartRow+2+m, 2+bb).setFormula('=' + String.fromCharCode(66+bb) + (3+m));
      sh.getRange(chartRow+2+m, 2+bb).setNumberFormat('#,##0.00');
    }
    sh.getRange(chartRow+2+m, 2+n).setFormula('=SUM(B'+(chartRow+2+m)+':'+String.fromCharCode(65+n)+(chartRow+2+m)+')').setFontWeight('bold');
  }
  
  sh.setTabColor(COLORS.accent);
}

// ═══ 3. Consolidated Revenue ═══
function createConsolidatedRevenue_(ss, branchIds) {
  var sh = getOrCreate_(ss, 'الإيرادات المجمعة');
  sh.clear(); sh.setRightToLeft(true);
  var n = branchIds.length;
  
  sh.getRange(1,1).setValue('تقرير الإيرادات المجمعة').setFontSize(14).setFontWeight('bold');
  sh.getRange(1,1,1,n+2).merge().setBackground(COLORS.success).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  var h = ['نوع الإيراد'];
  for (var i=0;i<n;i++) h.push('فرع '+(i+1));
  h.push('الإجمالي');
  sh.getRange(2,1,1,h.length).setValues([h]);
  fmtHeader_(sh, 2, h.length, COLORS.dark);
  
  var types = ['إيرادات مشاريع','إيرادات خدمات','إيرادات استشارات','إيرادات صيانة','إيرادات أخرى'];
  for (var t=0;t<types.length;t++) {
    var r = 3+t;
    sh.getRange(r,1).setValue(types[t]);
    for (var b=0;b<n;b++) {
      sh.getRange(r,2+b).setFormula("=IFERROR(SUMPRODUCT((IMPORTRANGE(\""+branchIds[b]+"\",\"'تحليل الإيرادات'!B3:B500\")=\""+types[t]+"\")*IMPORTRANGE(\""+branchIds[b]+"\",\"'تحليل الإيرادات'!F3:F500\")),0)").setNumberFormat('#,##0.00');
    }
    sh.getRange(r,2+n).setFormula('=SUM(B'+r+':'+String.fromCharCode(65+n)+r+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  }
  
  var totR = 3+types.length;
  sh.getRange(totR,1).setValue('الإجمالي الكلي').setFontWeight('bold').setBackground(COLORS.lightGreen);
  for (var c=2;c<=n+2;c++) {
    sh.getRange(totR,c).setFormula('=SUM('+String.fromCharCode(64+c)+'3:'+String.fromCharCode(64+c)+(totR-1)+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  }
  sh.setTabColor(COLORS.success);
}

// ═══ 4. Consolidated Expenses ═══
function createConsolidatedExpenses_(ss, branchIds) {
  var sh = getOrCreate_(ss, 'المصروفات المجمعة');
  sh.clear(); sh.setRightToLeft(true);
  var n = branchIds.length;
  
  sh.getRange(1,1).setValue('تقرير المصروفات المجمعة').setFontSize(14).setFontWeight('bold');
  sh.getRange(1,1,1,n+2).merge().setBackground(COLORS.danger).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  var h = ['نوع المصروف'];
  for (var i=0;i<n;i++) h.push('فرع '+(i+1));
  h.push('الإجمالي');
  sh.getRange(2,1,1,h.length).setValues([h]);
  fmtHeader_(sh, 2, h.length, COLORS.dark);
  
  var types = ['رواتب وأجور','إيجارات','مرافق (كهرباء/ماء)','صيانة','مشتريات ومواد','مصاريف نقل','مصاريف إدارية','رسوم بنكية','ضيافة','تأمينات','مصروفات أخرى'];
  for (var t=0;t<types.length;t++) {
    var r = 3+t;
    sh.getRange(r,1).setValue(types[t]);
    for (var b=0;b<n;b++) {
      sh.getRange(r,2+b).setFormula("=IFERROR(SUMPRODUCT((IMPORTRANGE(\""+branchIds[b]+"\",\"'تحليل المصروفات'!B3:B500\")=\""+types[t]+"\")*IMPORTRANGE(\""+branchIds[b]+"\",\"'تحليل المصروفات'!H3:H500\")),0)").setNumberFormat('#,##0.00');
    }
    sh.getRange(r,2+n).setFormula('=SUM(B'+r+':'+String.fromCharCode(65+n)+r+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  }
  
  var totR = 3+types.length;
  sh.getRange(totR,1).setValue('الإجمالي الكلي').setFontWeight('bold').setBackground(COLORS.lightRed);
  for (var c=2;c<=n+2;c++) {
    sh.getRange(totR,c).setFormula('=SUM('+String.fromCharCode(64+c)+'3:'+String.fromCharCode(64+c)+(totR-1)+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  }
  sh.setTabColor(COLORS.danger);
}

// ═══ 5. Consolidated Cash Flow ═══
function createConsolidatedCashFlow_(ss, branchIds) {
  var sh = getOrCreate_(ss, 'التدفقات النقدية المجمعة');
  sh.clear(); sh.setRightToLeft(true);
  var n = branchIds.length;
  
  sh.getRange(1,1).setValue('التدفقات النقدية المجمعة').setFontSize(14).setFontWeight('bold');
  sh.getRange(1,1,1,n+2).merge().setBackground('#00695C').setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  var h = ['البند'];
  for (var i=0;i<n;i++) h.push('فرع '+(i+1));
  h.push('الإجمالي');
  sh.getRange(2,1,1,h.length).setValues([h]);
  fmtHeader_(sh, 2, h.length, COLORS.dark);
  
  var items = [
    {label:'واردات الصندوق', col:'N', sh:'حركات الصندوق'},
    {label:'منصرفات الصندوق', col:'O', sh:'حركات الصندوق'},
    {label:'رصيد الصندوق', col:'P', sh:'حركات الصندوق', last:true},
    {label:'واردات البنك الرئيسي', col:'N', sh:'البنك الرئيسي'},
    {label:'منصرفات البنك الرئيسي', col:'O', sh:'البنك الرئيسي'},
    {label:'رصيد البنك الرئيسي', col:'Y', sh:'البنك الرئيسي', last:true},
  ];
  
  for (var t=0;t<items.length;t++) {
    var r = 3+t;
    sh.getRange(r,1).setValue(items[t].label).setFontWeight(items[t].last?'bold':'normal');
    for (var b=0;b<n;b++) {
      if (items[t].last) {
        sh.getRange(r,2+b).setFormula("=IFERROR(INDEX(IMPORTRANGE(\""+branchIds[b]+"\",\"'"+items[t].sh+"'!"+items[t].col+"3:"+items[t].col+"502\"),MATCH(9.99E+307,IMPORTRANGE(\""+branchIds[b]+"\",\"'"+items[t].sh+"'!"+items[t].col+"3:"+items[t].col+"502\"))),0)");
      } else {
        sh.getRange(r,2+b).setFormula("=IFERROR(SUM(IMPORTRANGE(\""+branchIds[b]+"\",\"'"+items[t].sh+"'!"+items[t].col+"3:"+items[t].col+"502\")),0)");
      }
      sh.getRange(r,2+b).setNumberFormat('#,##0.00');
    }
    sh.getRange(r,2+n).setFormula('=SUM(B'+r+':'+String.fromCharCode(65+n)+r+')').setNumberFormat('#,##0.00').setFontWeight('bold');
    if (items[t].last) sh.getRange(r,1,1,n+2).setBackground(COLORS.lightYellow);
  }
  
  // Net cash flow
  var netR = 3+items.length;
  sh.getRange(netR,1).setValue('صافي التدفق النقدي الإجمالي').setFontWeight('bold').setFontSize(12);
  for (var c=2;c<=n+2;c++) {
    var cl = String.fromCharCode(64+c);
    sh.getRange(netR,c).setFormula('='+cl+'5+'+cl+'8').setNumberFormat('#,##0.00').setFontWeight('bold').setFontSize(12);
  }
  sh.getRange(netR,1,1,n+2).setBackground(COLORS.lightGreen);
  sh.setTabColor('#00695C');
}

// ═══ 6. Consolidated Trial Balance ═══
function createConsolidatedTrialBalance_(ss, branchIds) {
  var sh = getOrCreate_(ss, 'ميزان المراجعة المجمع');
  sh.clear(); sh.setRightToLeft(true);
  var n = branchIds.length;
  
  sh.getRange(1,1).setValue('ميزان المراجعة المجمع').setFontSize(14).setFontWeight('bold');
  sh.getRange(1,1,1,4).merge().setBackground(COLORS.primary).setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  sh.getRange(2,1,1,4).setValues([['اسم الحساب','إجمالي المدين','إجمالي الدائن','الرصيد']]);
  fmtHeader_(sh, 2, 4, COLORS.dark);
  sh.setColumnWidth(1,200); sh.setColumnWidth(2,150); sh.setColumnWidth(3,150); sh.setColumnWidth(4,150);
  
  var accounts = ['الصندوق','البنك الرئيسي','البنك الثاني','البنك الثالث','المدينون','الدائنون','الإيرادات','المصروفات','رأس المال','الأرباح المحتجزة'];
  
  for (var a=0;a<accounts.length;a++) {
    var r = 3+a;
    sh.getRange(r,1).setValue(accounts[a]);
    var debitParts = [], creditParts = [];
    for (var b=0;b<n;b++) {
      debitParts.push("IFERROR(SUMPRODUCT((IMPORTRANGE(\""+branchIds[b]+"\",\"'القيود اليومية'!D3:D1002\")=\""+accounts[a]+"\")*IMPORTRANGE(\""+branchIds[b]+"\",\"'القيود اليومية'!F3:F1002\")),0)");
      creditParts.push("IFERROR(SUMPRODUCT((IMPORTRANGE(\""+branchIds[b]+"\",\"'القيود اليومية'!E3:E1002\")=\""+accounts[a]+"\")*IMPORTRANGE(\""+branchIds[b]+"\",\"'القيود اليومية'!G3:G1002\")),0)");
    }
    sh.getRange(r,2).setFormula('='+debitParts.join('+')).setNumberFormat('#,##0.00');
    sh.getRange(r,3).setFormula('='+creditParts.join('+')).setNumberFormat('#,##0.00');
    sh.getRange(r,4).setFormula('=B'+r+'-C'+r).setNumberFormat('#,##0.00').setFontWeight('bold');
  }
  
  var totR = 3+accounts.length;
  sh.getRange(totR,1).setValue('الإجمالي').setFontWeight('bold').setBackground(COLORS.lightYellow);
  sh.getRange(totR,2).setFormula('=SUM(B3:B'+(totR-1)+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  sh.getRange(totR,3).setFormula('=SUM(C3:C'+(totR-1)+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  sh.getRange(totR,4).setFormula('=B'+totR+'-C'+totR).setNumberFormat('#,##0.00').setFontWeight('bold').setFontSize(12);
  
  // Balance check
  sh.getRange(totR+1,1).setValue('حالة التوازن:').setFontWeight('bold');
  sh.getRange(totR+1,2).setFormula('=IF(ABS(D'+totR+')<0.01,"✅ متوازن","⚠️ فرق: "&TEXT(D'+totR+',"#,##0.00"))').setFontWeight('bold').setFontSize(12);
  sh.setTabColor(COLORS.primary);
}

// ═══ 7. Consolidated Projects ═══
function createConsolidatedProjects_(ss, branchIds) {
  var sh = getOrCreate_(ss, 'المشاريع المجمعة');
  sh.clear(); sh.setRightToLeft(true);
  var n = branchIds.length;
  
  sh.getRange(1,1).setValue('ملخص المشاريع المجمعة').setFontSize(14).setFontWeight('bold');
  sh.getRange(1,1,1,6).merge().setBackground('#FF6F00').setFontColor(COLORS.white).setHorizontalAlignment('center');
  
  sh.getRange(2,1,1,6).setValues([['الفرع','اسم المشروع','قيمة العقد','الإيرادات','المصروفات','صافي الربح']]);
  fmtHeader_(sh, 2, 6, COLORS.dark);
  sh.setColumnWidth(1,120); sh.setColumnWidth(2,200); sh.setColumnWidth(3,130);
  sh.setColumnWidth(4,130); sh.setColumnWidth(5,130); sh.setColumnWidth(6,130);
  
  var row = 3;
  for (var b=0;b<n;b++) {
    for (var p=0;p<10;p++) {
      sh.getRange(row,1).setFormula(impText_(branchIds[b], "'الإعدادات'!B2"));
      sh.getRange(row,2).setFormula(impText_(branchIds[b], "'المشاريع'!B"+(3+p)));
      sh.getRange(row,3).setFormula(imp_(branchIds[b], "'المشاريع'!G"+(3+p))).setNumberFormat('#,##0.00');
      sh.getRange(row,4).setFormula(imp_(branchIds[b], "'المشاريع'!H"+(3+p))).setNumberFormat('#,##0.00');
      sh.getRange(row,5).setFormula(imp_(branchIds[b], "'المشاريع'!I"+(3+p))).setNumberFormat('#,##0.00');
      sh.getRange(row,6).setFormula('=D'+row+'-E'+row).setNumberFormat('#,##0.00').setFontWeight('bold');
      row++;
    }
  }
  
  sh.getRange(row,1).setValue('الإجمالي الكلي').setFontWeight('bold').setBackground(COLORS.lightGreen);
  sh.getRange(row,3).setFormula('=SUM(C3:C'+(row-1)+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  sh.getRange(row,4).setFormula('=SUM(D3:D'+(row-1)+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  sh.getRange(row,5).setFormula('=SUM(E3:E'+(row-1)+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  sh.getRange(row,6).setFormula('=D'+row+'-E'+row).setNumberFormat('#,##0.00').setFontWeight('bold').setFontSize(12);
  
  sh.setTabColor('#FF6F00');
}


// ═══ Helper: IMPORTRANGE single cell ═══
function imp_(id, ref) {
  return '=IFERROR(IMPORTRANGE("' + id + '","' + ref + '"),0)';
}

// ═══ Helper: SUM via IMPORTRANGE ═══
function impSum_(id, sheetName, col, rows) {
  return '=IFERROR(SUM(IMPORTRANGE("' + id + '","' + sheetName + '!' + col + rows + '")),0)';
}

// ═══ Build column letter (1-based) ═══
function col_(n) {
  return n <= 26 ? String.fromCharCode(64 + n) : 'A' + String.fromCharCode(64 + n - 26);
}

// ═══ Shared header builder ═══
function cHdr_(ss, sh, title, n, bg) {
  sh.clear(); sh.setRightToLeft(true);
  sh.getRange(1,1).setValue(title).setFontSize(14).setFontWeight('bold');
  sh.getRange(1,1,1,n+2).merge().setBackground(bg).setFontColor('#FFFFFF').setHorizontalAlignment('center');
  var h = ['البند'];
  for (var i = 0; i < n; i++) {
    var bname = '—';
    try { bname = ss.getSheetByName('قائمة الفروع').getRange(3+i,2).getValue() || ('فرع '+(i+1)); } catch(e){}
    h.push(bname);
  }
  h.push('الإجمالي');
  sh.getRange(2,1,1,h.length).setValues([h]);
  sh.getRange(2,1,1,h.length).setBackground('#263238').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
}

// ═══ Row builder ═══
function cRow_(sh, r, label, n, formula_fn, bold, bg) {
  sh.getRange(r,1).setValue(label).setFontWeight(bold?'bold':'normal');
  for (var b = 0; b < n; b++) {
    sh.getRange(r,2+b).setFormula(formula_fn(b)).setNumberFormat('#,##0.00');
  }
  sh.getRange(r,2+n).setFormula('=SUM(B'+r+':'+col_(1+n)+r+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  if (bg) sh.getRange(r,1,1,n+2).setBackground(bg);
}

// ═══ 8. Consolidated Cash Box ═══
function createConsolidatedCash_(ss, branchIds) {
  var n = branchIds.length;
  var sh = getOrCreate_(ss, 'تجميع الصندوق');
  cHdr_(ss, sh, 'تجميع حركات الصندوق', n, '#2E7D32');
  var defs = [
    {label:'إجمالي الوارد',    fn: function(b){ return impSum_(branchIds[b],'حركات الصندوق','N','3:500'); }},
    {label:'إجمالي المنصرف',  fn: function(b){ return impSum_(branchIds[b],'حركات الصندوق','O','3:500'); }},
    {label:'الرصيد الحالي',   fn: function(b){ return '=IFERROR(IMPORTRANGE("'+branchIds[b]+'","حركات الصندوق!P500"),0)'; }, bold:true}
  ];
  defs.forEach(function(d,t){ cRow_(sh,3+t,d.label,n,d.fn,!!d.bold, d.bold?'#E8F5E9':null); });
  sh.setTabColor('#2E7D32');
}

// ═══ 9. Consolidated Banks ═══
function createConsolidatedBanks_(ss, branchIds) {
  var n = branchIds.length;
  var sh = getOrCreate_(ss, 'تجميع البنوك');
  cHdr_(ss, sh, 'تجميع أرصدة البنوك', n, '#1565C0');
  var banks = [
    {label:'رصيد البنك الرئيسي', sheet:'البنك الرئيسي'},
    {label:'رصيد البنك الثاني',  sheet:'البنك الثاني'},
    {label:'رصيد البنك الثالث', sheet:'البنك الثالث'}
  ];
  banks.forEach(function(bk,t){
    var row = 3+t;
    sh.getRange(row,1).setValue(bk.label).setFontWeight('bold');
    for (var b=0; b<n; b++) {
      sh.getRange(row,2+b).setFormula('=IFERROR(IMPORTRANGE("'+branchIds[b]+'","'+bk.sheet+'!Y500"),0)').setNumberFormat('#,##0.00');
    }
    sh.getRange(row,2+n).setFormula('=SUM(B'+row+':'+col_(1+n)+row+')').setNumberFormat('#,##0.00').setFontWeight('bold');
  });
  var gr=6;
  sh.getRange(gr,1).setValue('إجمالي أرصدة البنوك').setFontWeight('bold').setBackground('#FFF9C4');
  for (var c=2; c<=n+2; c++) {
    sh.getRange(gr,c).setFormula('=SUM('+col_(c)+'3:'+col_(c)+'5)').setNumberFormat('#,##0.00').setFontWeight('bold').setBackground('#FFF9C4');
  }
  sh.setTabColor('#1565C0');
}

// ═══ 10. Consolidated Custody ═══
function createConsolidatedCustody_(ss, branchIds) {
  var n = branchIds.length;
  var sh = getOrCreate_(ss, 'تجميع العهد');
  cHdr_(ss, sh, 'تجميع العهد', n, '#E65100');
  var defs = [
    {label:'إجمالي العهد المصروفة', fn: function(b){ return impSum_(branchIds[b],'العهد','C','3:22'); }},
    {label:'إجمالي المصروف',        fn: function(b){ return impSum_(branchIds[b],'العهد','D','3:22'); }},
    {label:'إجمالي التسويات',       fn: function(b){ return impSum_(branchIds[b],'العهد','E','3:22'); }},
    {label:'الرصيد المفتوح',        fn: function(b){ return impSum_(branchIds[b],'العهد','F','3:22'); }, bold:true}
  ];
  defs.forEach(function(d,t){ cRow_(sh,3+t,d.label,n,d.fn,!!d.bold, d.bold?'#FFF3E0':null); });
  sh.setTabColor('#E65100');
}

// ═══ 11. Consolidated Salaries ═══
function createConsolidatedSalaries_(ss, branchIds) {
  var n = branchIds.length;
  var sh = getOrCreate_(ss, 'تجميع الرواتب');
  cHdr_(ss, sh, 'تجميع الرواتب', n, '#7B1FA2');
  var defs = [
    {label:'إجمالي صافي المستحق', fn: function(b){ return impSum_(branchIds[b],'الرواتب والموظفين','I','28:527'); }},
    {label:'إجمالي المدفوع',      fn: function(b){ return impSum_(branchIds[b],'الرواتب والموظفين','J','28:527'); }},
    {label:'إجمالي المتبقي',      fn: function(b){ return impSum_(branchIds[b],'الرواتب والموظفين','K','28:527'); }, bold:true}
  ];
  defs.forEach(function(d,t){ cRow_(sh,3+t,d.label,n,d.fn,!!d.bold, d.bold?'#FCE4EC':null); });
  sh.setTabColor('#7B1FA2');
}

// ═══ 12. Consolidated Customers ═══
function createConsolidatedCustomers_(ss, branchIds) {
  var n = branchIds.length;
  var sh = getOrCreate_(ss, 'تجميع العملاء');
  cHdr_(ss, sh, 'تجميع العملاء', n, '#1565C0');
  var defs = [
    {label:'إجمالي الفواتير',    fn: function(b){ return impSum_(branchIds[b],'العملاء','E','3:32'); }},
    {label:'إجمالي التحصيلات',  fn: function(b){ return impSum_(branchIds[b],'العملاء','F','3:32'); }},
    {label:'إجمالي المستحق',    fn: function(b){ return impSum_(branchIds[b],'العملاء','G','3:32'); }, bold:true}
  ];
  defs.forEach(function(d,t){ cRow_(sh,3+t,d.label,n,d.fn,!!d.bold, d.bold?'#FFF9C4':null); });
  sh.setTabColor('#1565C0');
}

// ═══ 13. Consolidated Suppliers ═══
function createConsolidatedSuppliers_(ss, branchIds) {
  var n = branchIds.length;
  var sh = getOrCreate_(ss, 'تجميع الموردين');
  cHdr_(ss, sh, 'تجميع الموردين', n, '#BF360C');
  var defs = [
    {label:'إجمالي الفواتير',    fn: function(b){ return impSum_(branchIds[b],'الموردين','D','3:32'); }},
    {label:'إجمالي المدفوعات',  fn: function(b){ return impSum_(branchIds[b],'الموردين','E','3:32'); }},
    {label:'إجمالي المستحق',    fn: function(b){ return impSum_(branchIds[b],'الموردين','F','3:32'); }, bold:true}
  ];
  defs.forEach(function(d,t){ cRow_(sh,3+t,d.label,n,d.fn,!!d.bold, d.bold?'#FCE4EC':null); });
  sh.setTabColor('#BF360C');
}

// ═══ 14. Consolidated Partners ═══
function createConsolidatedPartners_(ss, branchIds) {
  var n = branchIds.length;
  var sh = getOrCreate_(ss, 'تجميع الشركاء');
  cHdr_(ss, sh, 'تجميع الشركاء', n, '#004D40');
  var defs = [
    {label:'إجمالي الإيداعات',  fn: function(b){ return impSum_(branchIds[b],'حسابات الشركاء','E','3:12'); }},
    {label:'إجمالي المسحوبات', fn: function(b){ return impSum_(branchIds[b],'حسابات الشركاء','D','3:12'); }},
    {label:'إجمالي الأرصدة',   fn: function(b){ return impSum_(branchIds[b],'حسابات الشركاء','G','3:12'); }, bold:true}
  ];
  defs.forEach(function(d,t){ cRow_(sh,3+t,d.label,n,d.fn,!!d.bold, d.bold?'#E8F5E9':null); });
  sh.setTabColor('#004D40');
}

// ═══ 15. Consolidated Journal Summary ═══
function createConsolidatedJournal_(ss, branchIds) {
  var n = branchIds.length;
  var sh = getOrCreate_(ss, 'القيود اليومية المجمعة');
  cHdr_(ss, sh, 'ملخص القيود اليومية المجمعة', n, '#4A148C');
  var defs = [
    {label:'إجمالي المدين',  fn: function(b){ return impSum_(branchIds[b],'القيود اليومية','F','3:1002'); }},
    {label:'إجمالي الدائن', fn: function(b){ return impSum_(branchIds[b],'القيود اليومية','G','3:1002'); }},
    {label:'عدد القيود',    fn: function(b){ return '=IFERROR(COUNTA(IMPORTRANGE("'+branchIds[b]+'","القيود اليومية!A3:A1002")),0)'; }}
  ];
  defs.forEach(function(d,t){ cRow_(sh,3+t,d.label,n,d.fn,false,null); });
  // Balance check row
  var br=6;
  sh.getRange(br,1).setValue('حالة التوازن').setFontWeight('bold').setFontSize(11);
  for (var b=0; b<n; b++) {
    sh.getRange(br,2+b).setFormula('=IF(ABS('+col_(2+b)+'3-'+col_(2+b)+'4)<0.01,"✅ متوازن","⚠️ فرق: "&TEXT(ABS('+col_(2+b)+'3-'+col_(2+b)+'4),"#,##0.00"))');
  }
  sh.getRange(br,2+n).setFormula('=IF(ABS('+col_(2+n)+'3-'+col_(2+n)+'4)<0.01,"✅ مجمع متوازن","⚠️ مجمع غير متوازن")').setFontWeight('bold').setFontSize(12);
  sh.getRange(br,1,1,n+2).setBackground('#EDE7F6');
  sh.setFrozenRows(2);
  sh.setTabColor('#4A148C');
}
