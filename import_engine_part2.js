// ── LAYER 3: 23-Check Validation Engine ──
function validateImportRow_(rowData, rowNum, ss, closedPeriods, existingRefs) {
  var errors = [], warnings = [];
  var date   = parseDate_(rowData[0]);
  var ref    = String(rowData[1]||'').trim();
  var desc   = String(rowData[2]||'').trim();
  var drRaw  = String(rowData[3]||'').trim();
  var crRaw  = String(rowData[4]||'').trim();
  var amtRaw = rowData[5];
  var curr   = String(rowData[6]||'SAR').trim().toUpperCase();
  var rate   = parseAmount_(rowData[7]);
  var type   = String(rowData[9]||'journal').trim().toLowerCase();

  var drAcct = mapAccount_(drRaw, ss);
  var crAcct = mapAccount_(crRaw, ss);
  var amount = parseAmount_(amtRaw);

  // CRITICAL CHECKS (🔴)
  if (!date)          errors.push('C1: تاريخ غير صالح → "' + rowData[0] + '"');
  if (!desc || desc.length < 2) errors.push('C2: البيان فارغ أو قصير جداً');
  if (!drRaw)         errors.push('C3: الحساب المدين فارغ');
  if (!crRaw)         errors.push('C4: الحساب الدائن فارغ');
  if (amount === null) errors.push('C5: المبلغ غير صالح → "' + amtRaw + '"');
  if (amount !== null && amount <= 0) errors.push('C6: المبلغ يجب أن يكون موجباً');
  if (drRaw && crRaw && drAcct === crAcct) errors.push('C7: الحساب المدين = الدائن — لا معنى لهذا القيد');
  if (curr !== 'SAR' && (!rate || rate <= 0)) errors.push('C8: عملة أجنبية (' + curr + ') بدون سعر صرف صالح');

  // Check account exists in COA
  var cogSh = ss.getSheetByName('الإعدادات');
  if (cogSh && drRaw) {
    var cogData = cogSh.getRange(2,2,200,1).getValues().map(function(r){return String(r[0]).trim();});
    if (drAcct && cogData.indexOf(drAcct) === -1) errors.push('C9: الحساب المدين "' + drAcct + '" غير موجود في دليل الحسابات — أضفه في "ربط الحسابات"');
    if (crAcct && cogData.indexOf(crAcct) === -1) errors.push('C10: الحساب الدائن "' + crAcct + '" غير موجود في دليل الحسابات');
  }

  // Check period lock
  if (date) {
    var dateStr = Utilities.formatDate(date,'GMT+3','yyyy-MM');
    for (var i=0; i<closedPeriods.length; i++) {
      if (String(closedPeriods[i]).indexOf(dateStr) > -1) {
        errors.push('C11: الفترة ' + dateStr + ' مغلقة — افتحها مؤقتاً قبل الاستيراد');
        break;
      }
    }
  }

  // Check duplicate ref
  if (ref && existingRefs.indexOf(ref) > -1) errors.push('C12: رقم المرجع "' + ref + '" مكرر');

  // WARNING CHECKS (🟡)
  if (date && date > new Date()) warnings.push('W1: تاريخ مستقبلي');
  if (amount > 1000000) warnings.push('W2: مبلغ كبير جداً (' + amount.toLocaleString() + ') — راجع');
  if (desc && desc.length < 5) warnings.push('W3: البيان قصير جداً (' + desc.length + ' أحرف)');
  if (date) {
    var yearsAgo = (new Date() - date) / (365.25*24*3600*1000);
    if (yearsAgo > 5) warnings.push('W4: تاريخ قديم جداً (أكثر من 5 سنوات)');
  }
  if (curr !== 'SAR' && rate && Math.abs(rate - 3.75) / 3.75 > 0.5) warnings.push('W5: سعر الصرف بعيد جداً عن المعدل المعتاد');
  if (type !== 'journal' && type !== 'cash' && type !== 'bank' && type !== 'opening') warnings.push('W6: نوع الحركة "' + type + '" غير معروف — سيُعامل كـ journal');

  return {
    row: rowNum,
    date: date,
    ref: ref,
    desc: desc,
    drAcct: drAcct,
    crAcct: crAcct,
    amount: amount,
    curr: curr,
    rate: rate || 1,
    type: type,
    project: String(rowData[11]||'').trim(),
    revCat: String(rowData[12]||'').trim(),
    expCat: String(rowData[13]||'').trim(),
    errors: errors,
    warnings: warnings,
    status: errors.length > 0 ? 'ERROR' : (warnings.length > 0 ? 'WARNING' : 'OK')
  };
}

// ── LAYER 4: Staging Sheet ──
function createStagingSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sName = 'مراجعة الاستيراد';
  var sh = ss.getSheetByName(sName);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(sName);
  sh.setRightToLeft(true);

  sh.getRange(1,1).setValue('منطقة التدريج — Import Staging Area').setFontSize(13).setFontWeight('bold');
  sh.getRange(1,1,1,10).merge().setBackground('#37474F').setFontColor('#FFF').setHorizontalAlignment('center');
  var hdrs = ['#','الحالة','التاريخ','المرجع','البيان','حساب مدين','حساب دائن','المبلغ','العملة','التفاصيل / الأخطاء'];
  sh.getRange(2,1,1,10).setValues([hdrs]).setBackground('#263238').setFontColor('#FFF').setFontWeight('bold');
  sh.setFrozenRows(2);
  [50,100,110,100,200,160,160,120,70,400].forEach(function(w,i){sh.setColumnWidth(i+1,w);});
  sh.setTabColor('#37474F');
  return sh;
}

// ── LAYER 5: Run All Validations ──
function runImportValidation() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var impSh = ss.getSheetByName('استيراد البيانات');
  if (!impSh) { ui.alert('شيت الاستيراد غير موجود. أنشئه أولاً من القائمة.'); return; }

  var data = impSh.getRange(6,1,2000,15).getValues();
  var rows = data.filter(function(r){ return r[0] || r[2] || r[5]; });
  if (rows.length === 0) { ui.alert('لا توجد بيانات في شيت الاستيراد (ابدأ من الصف 6).'); return; }

  // Load closed periods
  var perSh = ss.getSheetByName('الفترات المالية');
  var closedPeriods = [];
  if (perSh) {
    var pd = perSh.getRange(3,1,60,4).getValues();
    pd.forEach(function(r){ if (r[2]==='مغلقة') closedPeriods.push(String(r[0])); });
  }

  // Load existing refs from journal
  var jSh = ss.getSheetByName('القيود اليومية');
  var existingRefs = [];
  if (jSh) {
    var jr = jSh.getRange(3,2,5000,1).getValues();
    jr.forEach(function(r){ if (r[0]) existingRefs.push(String(r[0]).trim()); });
  }

  // Validate all rows
  var results = [];
  var okCount = 0, warnCount = 0, errCount = 0;
  rows.forEach(function(row, i){ results.push(validateImportRow_(row, 6+i, ss, closedPeriods, existingRefs)); });
  results.forEach(function(r){ if(r.status==='OK') okCount++; else if(r.status==='WARNING') warnCount++; else errCount++; });

  // Write to staging
  var stgSh = ss.getSheetByName('مراجعة الاستيراد') || createStagingSheet_();
  stgSh.getRange(3,1,Math.max(stgSh.getLastRow(),3),10).clearContent().clearFormat();

  var stgRows = results.map(function(r,i){
    var detail = r.errors.concat(r.warnings).join(' | ') || '✅ جاهز للاستيراد';
    return [i+1, r.status==='OK'?'✅ جاهز':r.status==='WARNING'?'⚠️ تحذير':'🔴 خطأ',
            r.date ? Utilities.formatDate(r.date,'GMT+3','yyyy-MM-dd') : '!!تاريخ خاطئ!!',
            r.ref, r.desc, r.drAcct, r.crAcct, r.amount, r.curr, detail];
  });
  stgSh.getRange(3,1,stgRows.length,10).setValues(stgRows);

  // Color rows
  results.forEach(function(r,i){
    var bg = r.status==='OK'?'#E8F5E9':r.status==='WARNING'?'#FFF9C4':'#FFEBEE';
    stgSh.getRange(3+i,1,1,10).setBackground(bg);
  });
  stgSh.getRange(3,8,stgRows.length,1).setNumberFormat('#,##0.00');

  // Summary banner
  stgSh.getRange(1,1).setValue(
    'النتائج: ✅ ' + okCount + ' جاهز | ⚠️ ' + warnCount + ' تحذير | 🔴 ' + errCount + ' خطأ حرج | المجموع: ' + rows.length + ' سجل'
  );
  stgSh.getRange(1,1,1,10).merge().setBackground(errCount>0?'#B71C1C':warnCount>0?'#F57F17':'#1B5E20').setFontColor('#FFF').setFontWeight('bold').setHorizontalAlignment('center');

  ss.setActiveSheet(stgSh);
  ui.alert('انتهى الفحص\n\n✅ جاهز: ' + okCount + '\n⚠️ تحذير: ' + warnCount + '\n🔴 خطأ: ' + errCount +
    (errCount > 0 ? '\n\n⛔ يجب تصحيح الأخطاء الحرجة قبل الاستيراد.' : '\n\n' + (warnCount > 0 ? '⚠️ راجع التحذيرات ثم اضغط "استيراد".' : '🎉 كل البيانات جاهزة! اضغط "استورد الكل".')));
}
