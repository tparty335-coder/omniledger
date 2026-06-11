import codecs

path = r'D:\Emaar Land\Multi branch accounting system\consolidated_accounting_system.js'

new_code = r"""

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
"""

with open(path, 'a', encoding='utf-8') as f:
    f.write(new_code)

print('All 8 consolidated sheet functions appended successfully.')

# Verify
with open(path, 'r', encoding='utf-8') as f:
    content = f.read()

checks = [
    'createConsolidatedCash_',
    'createConsolidatedBanks_',
    'createConsolidatedCustody_',
    'createConsolidatedSalaries_',
    'createConsolidatedCustomers_',
    'createConsolidatedSuppliers_',
    'createConsolidatedPartners_',
    'createConsolidatedJournal_'
]
for c in checks:
    print(c + ':', 'OK' if c in content else 'MISSING')
