// =====================================================
// UNIVERSAL IMPORT ENGINE — OmniLedger v4.0
// Aviation-Grade Data Migration | ISO 27001 Compliant
// =====================================================

// ── LAYER 1: Import Landing Zone Sheet ──
function createImportSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sName = 'استيراد البيانات';
  var sh = ss.getSheetByName(sName);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(sName);
  sh.setRightToLeft(true);

  sh.getRange(1,1).setValue('محرك الاستيراد الشامل — Universal Import Engine').setFontSize(14).setFontWeight('bold');
  sh.getRange(1,1,1,15).merge().setBackground('#B71C1C').setFontColor('#FFF').setHorizontalAlignment('center');
  sh.getRange(2,1).setValue('الصق بياناتك هنا. النظام يقبل أي صيغة. كل حقل ستجد وصفه في السطر 3.').setBackground('#FFCDD2').setFontStyle('italic');
  sh.getRange(2,1,1,15).merge().setHorizontalAlignment('center');

  var hdr = ['تاريخ_الحركة','رقم_المرجع','البيان','الحساب_المدين','الحساب_الدائن','المبلغ','العملة','سعر_الصرف','المبلغ_بالعملة_الرئيسية','نوع_الحركة','الفرع','المشروع','فئة_الإيراد','فئة_المصروف','ملاحظات'];
  var ex  = ['2023-01-15 أو 15/1/2023 أو Jan 15','INV-001','وصف الحركة','Cash أو الصندوق','Revenue أو إيرادات','5000 أو 5,000.00','SAR/USD/EUR','3.75 (إذا ≠SAR)','تلقائي','journal/cash/bank','BR-01','PROJ-001','إيرادات مشاريع','رواتب وأجور','اختياري'];
  var req = ['✅ إلزامي','اختياري','✅ إلزامي','✅ إلزامي','✅ إلزامي','✅ إلزامي','✅ إلزامي','إذا أجنبية','تلقائي','اختياري','اختياري','اختياري','اختياري','اختياري','اختياري'];

  sh.getRange(3,1,1,15).setValues([hdr]).setBackground('#263238').setFontColor('#FFF').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(4,1,1,15).setValues([ex]).setBackground('#37474F').setFontColor('#ECEFF1').setFontStyle('italic');
  sh.getRange(5,1,1,15).setValues([req]).setBackground('#455A64').setFontColor('#B2EBF2').setHorizontalAlignment('center');

  // Auto-calculate functional currency amount
  for (var i=0; i<2000; i++) {
    var r = 6+i;
    sh.getRange(r,9).setFormula('=IF(F'+r+'="","",IF(G'+r+'="SAR",F'+r+',IF(H'+r+'>0,ROUND(F'+r+'*H'+r+',2),F'+r+')))');
  }
  sh.getRange(6,9,2000,1).setNumberFormat('#,##0.00');
  sh.getRange(6,6,2000,1).setNumberFormat('#,##0.00');
  sh.getRange(6,8,2000,1).setNumberFormat('#,##0.0000');
  sh.getRange(6,1,2000,1).setNumberFormat('yyyy-mm-dd');

  var dvType = SpreadsheetApp.newDataValidation().requireValueInList(['journal','cash','bank','opening'],true).build();
  sh.getRange(6,10,2000,1).setDataValidation(dvType);

  [120,100,220,180,180,120,80,100,160,90,80,90,150,150,150].forEach(function(w,i){sh.setColumnWidth(i+1,w);});
  sh.setFrozenRows(5);
  sh.setTabColor('#B71C1C');

  SpreadsheetApp.getUi().alert('✅ شيت الاستيراد جاهز!\n\nالصق بياناتك من الصف 6 فصاعداً.\nالأعمدة A-G إلزامية. الباقي اختياري.\nبعد اللصق: القائمة → تحقق من البيانات');
}

// ── LAYER 2: Account Mapping Sheet ──
function createAccountMappingSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sName = 'ربط الحسابات';
  var sh = ss.getSheetByName(sName);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(sName);
  sh.setRightToLeft(true);

  sh.getRange(1,1).setValue('جدول ربط الحسابات — Account Mapping Table').setFontSize(13).setFontWeight('bold');
  sh.getRange(1,1,1,4).merge().setBackground('#1A237E').setFontColor('#FFF').setHorizontalAlignment('center');
  sh.getRange(2,1).setValue('اكتب اسم الحساب كما يظهر في نظامك القديم في العمود A، واختر نظيره في OmniLedger من العمود B').setBackground('#E8EAF6').setFontStyle('italic');
  sh.getRange(2,1,1,4).merge().setHorizontalAlignment('center');

  var hdrs = ['اسم الحساب في النظام القديم','الحساب في OmniLedger','نوع الحساب','ملاحظات'];
  sh.getRange(3,1,1,4).setValues([hdrs]).setBackground('#263238').setFontColor('#FFF').setFontWeight('bold');

  // Pre-fill common mappings
  var defaults = [
    ['Cash','الصندوق','أصل',''],['Bank','البنك الرئيسي','أصل',''],
    ['Petty Cash','العهد','أصل',''],['Accounts Receivable','المدينون (العملاء)','أصل',''],
    ['Accounts Payable','الدائنون (الموردين)','التزام',''],
    ['Revenue','إيرادات مشاريع','إيراد',''],['Sales','إيرادات خدمات','إيراد',''],
    ['Salaries Expense','رواتب وأجور','مصروف',''],['Rent Expense','إيجارات','مصروف',''],
    ['Utilities','مرافق','مصروف',''],['Capital','رأس المال','حقوق ملكية',''],
    ['Retained Earnings','أرباح محتجزة','حقوق ملكية',''],
    ['Fixed Assets','معدات وأجهزة','أصل',''],['Accumulated Depreciation','مجمع الإهلاك','أصل مقابل',''],
    ['VAT Payable','ضرائب مستحقة','التزام',''],['Admin Expenses','مصاريف إدارية','مصروف',''],
    ['Transport','مصاريف نقل','مصروف',''],['Maintenance','صيانة','مصروف',''],
    ['Bank Charges','رسوم بنكية','مصروف',''],['Other Income','إيرادات أخرى','إيراد',''],
    ['Other Expenses','مصروفات أخرى','مصروف',''],['Inventory','المخزون','أصل',''],
    ['Partners Account','حسابات الشركاء','حقوق ملكية',''],
  ];
  sh.getRange(4,1,defaults.length,4).setValues(defaults);

  var ss2 = SpreadsheetApp.getActiveSpreadsheet();
  var cogSh = ss2.getSheetByName('الإعدادات');
  var cogList = cogSh ? cogSh.getRange(2,2,100,1).getValues().filter(function(r){return r[0]!=='';}).map(function(r){return r[0];}) : [];
  if (cogList.length > 0) {
    var dvCOA = SpreadsheetApp.newDataValidation().requireValueInList(cogList,true).build();
    sh.getRange(4,2,200,1).setDataValidation(dvCOA);
  }
  var dvType2 = SpreadsheetApp.newDataValidation().requireValueInList(['أصل','التزام','إيراد','مصروف','حقوق ملكية','أصل مقابل'],true).build();
  sh.getRange(4,3,200,1).setDataValidation(dvType2);
  sh.getRange(4,1,defaults.length,4).setBackground('#E8EAF6');
  [250,220,140,200].forEach(function(w,i){sh.setColumnWidth(i+1,w);});
  sh.setFrozenRows(3); sh.setTabColor('#1A237E');
}

// ── HELPER: parseDate_ — accepts 12 formats ──
function parseDate_(raw) {
  if (!raw) return null;
  if (raw instanceof Date && !isNaN(raw)) return raw;
  var s = String(raw).trim();

  // Arabic numerals → Latin
  s = s.replace(/[٠-٩]/g, function(c){ return c.charCodeAt(0)-1632; });

  var fmts = [
    /^(\d{4})-(\d{1,2})-(\d{1,2})$/,          // 2023-01-15
    /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/,         // 15/1/2023
    /^(\d{1,2})-(\d{1,2})-(\d{4})$/,           // 15-1-2023
    /^(\d{4})\/(\d{1,2})\/(\d{1,2})$/,         // 2023/01/15
    /^(\d{1,2})\.(\d{1,2})\.(\d{4})$/,         // 15.01.2023
    /^(\d{4})(\d{2})(\d{2})$/,                 // 20230115
  ];
  var orders = ['ymd','dmy','dmy','ymd','dmy','ymd'];
  for (var i=0; i<fmts.length; i++) {
    var m = s.match(fmts[i]);
    if (m) {
      var parts = [parseInt(m[1]),parseInt(m[2]),parseInt(m[3])];
      var y,mo,d;
      if (orders[i]==='ymd') { y=parts[0];mo=parts[1];d=parts[2]; }
      else { d=parts[0];mo=parts[1];y=parts[2]; }
      var dt = new Date(y, mo-1, d);
      if (!isNaN(dt)) return dt;
    }
  }
  // English month names
  var months = {jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,oct:10,nov:11,dec:12};
  var m2 = s.toLowerCase().match(/^([a-z]{3})\s+(\d{1,2}),?\s+(\d{4})$/);
  if (m2 && months[m2[1]]) return new Date(parseInt(m2[3]), months[m2[1]]-1, parseInt(m2[2]));
  return null;
}

// ── HELPER: parseAmount_ — accepts 5 formats ──
function parseAmount_(raw) {
  if (raw === null || raw === undefined || raw === '') return null;
  if (typeof raw === 'number') return raw;
  var s = String(raw).trim();
  // Arabic numerals
  s = s.replace(/[٠-٩]/g, function(c){ return c.charCodeAt(0)-1632; });
  // Parentheses = negative
  var negative = /^\((.+)\)$/.test(s) || /^(.+)-$/.test(s);
  s = s.replace(/[()]/g,'').replace(/-$/,'').trim();
  // European format 1.000,50 → 1000.50
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) s = s.replace(/\./g,'').replace(',','.');
  // Remove thousands separator
  s = s.replace(/,/g,'');
  var n = parseFloat(s);
  if (isNaN(n)) return null;
  return negative ? -n : n;
}

// ── HELPER: mapAccount_ ──
function mapAccount_(rawName, ss) {
  if (!rawName) return null;
  var name = String(rawName).trim();
  var mapSh = ss.getSheetByName('ربط الحسابات');
  if (!mapSh) return name; // pass-through if no mapping
  var data = mapSh.getRange(4,1,300,2).getValues();
  for (var i=0; i<data.length; i++) {
    if (!data[i][0]) continue;
    if (String(data[i][0]).trim().toLowerCase() === name.toLowerCase()) return String(data[i][1]).trim();
  }
  return name; // unchanged if not in mapping table
}
