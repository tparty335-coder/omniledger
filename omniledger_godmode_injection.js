// ===== MENU =====

function onOpen() {
  SpreadsheetApp.getUi().createMenu('⚙️ النظام المحاسبي')
    .addItem('🏗️ بناء النظام كاملاً', 'setupBranchSystem')
    .addSeparator()
    .addItem('📊 تحديث لوحة التحكم', 'refreshDashboard')
    .addItem('📋 تحديث ميزان المراجعة', 'refreshTrialBalance')
    .addSeparator()
    .addItem('🤖 تفعيل القيود التلقائية', 'installAutoJournalTrigger')
    .addItem('⏰ تفعيل التنبيهات اليومية', 'installDailyAlertTrigger')
    .addItem('🚨 فحص التنبيهات الآن', 'dailyAlertScan')
    .addSeparator()
    .addItem('🔒 حماية المعادلات', 'protectAllFormulas')
    .addToUi();
}

// ═══════════════════════════════════════════════════════════
// PHASE 2: AUTO-JOURNAL BRIDGE
// Every cash/bank entry auto-generates its double-entry journal
// ═══════════════════════════════════════════════════════════

var EXP_ACCT_MAP_ = {
  'رواتب وأجور':        '5100',
  'إيجارات':            '5200',
  'مرافق (كهرباء/ماء)': '5300',
  'صيانة':              '5400',
  'مشتريات ومواد':      '5500',
  'مصاريف نقل':         '5600',
  'مصاريف إدارية':      '5700',
  'رسوم بنكية':         '5800',
  'ضيافة':              '5700',
  'تأمينات':            '5700',
  'مصروفات أخرى':       '5900',
};

var REV_ACCT_MAP_ = {
  'إيرادات مشاريع':   '4100',
  'إيرادات خدمات':    '4200',
  'إيرادات استشارات': '4200',
  'إيرادات صيانة':    '4200',
  'إيرادات أخرى':     '4300',
};

function installAutoJournalTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(function(t){ return t.getHandlerFunction() === 'onEditAutoJournal'; })
    .forEach(function(t){ ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onEditAutoJournal')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();
  SpreadsheetApp.getUi().alert('✅ القيود التلقائية مُفعَّلة!\nكل حركة في الصندوق/البنوك ستولد قيداً محاسبياً تلقائياً.');
}

function onEditAutoJournal(e) {
  if (!e) return;
  var sh = e.source.getActiveSheet();
  var name = sh.getName();
  var srcMap = {};
  srcMap[SN.cash]  = '1110';
  srcMap[SN.bank1] = '1120';
  srcMap[SN.bank2] = '1130';
  srcMap[SN.bank3] = '1140';
  if (!srcMap[name]) return;
  var row = e.range.getRow();
  if (row < 3) return;

  var data = sh.getRange(row, 1, 1, 20).getValues()[0];
  var date      = data[0];
  var desc      = data[3];
  var type      = data[4];
  var revType   = data[16];
  var expType   = data[17];
  var amountIn  = parseFloat(data[13]) || 0;
  var amountOut = parseFloat(data[14]) || 0;
  var amount    = amountIn || amountOut;
  if (!date || !type || amount <= 0) return;

  var cashAcct = srcMap[name];
  var counterAcct;
  if (type === 'وارد') {
    counterAcct = REV_ACCT_MAP_[revType] || '4300';
  } else {
    counterAcct = EXP_ACCT_MAP_[expType] || '5900';
  }

  var ss = e.source;
  var journal = ss.getSheetByName(SN.journal);
  if (!journal) return;

  // Find next empty journal row
  var jCol1 = journal.getRange(3, 1, 1000, 1).getValues();
  var nextRow = 1003;
  for (var i = 0; i < jCol1.length; i++) {
    if (!jCol1[i][0]) { nextRow = 3 + i; break; }
  }

  // Duplicate guard: same date + same amount + same source row marker
  var marker = '🤖 تلقائي ' + name + ' ص' + row;
  var existing = journal.getRange(3, 12, 1000, 1).getValues();
  for (var k = 0; k < existing.length; k++) {
    if (existing[k][0] === marker) return;
  }

  var debitAcct, creditAcct;
  if (type === 'وارد') {
    debitAcct = cashAcct; creditAcct = counterAcct;
  } else {
    debitAcct = counterAcct; creditAcct = cashAcct;
  }

  journal.getRange(nextRow, 1, 1, 12).setValues([[
    date, '', desc,
    debitAcct, creditAcct,
    amount, amount,
    '', data[9], data[8], '', marker
  ]]);
  journal.getRange(nextRow, 1).setNumberFormat('yyyy-mm-dd');
  journal.getRange(nextRow, 6, 1, 2).setNumberFormat('#,##0.00');
  journal.getRange(nextRow, 12).setFontColor('#9E9E9E').setFontStyle('italic');
}

// ═══════════════════════════════════════════════════════════
// PHASE 4: PROACTIVE ALERT ENGINE
// ═══════════════════════════════════════════════════════════

function installDailyAlertTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(function(t){ return t.getHandlerFunction() === 'dailyAlertScan'; })
    .forEach(function(t){ ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyAlertScan')
    .timeBased().atHour(8).everyDays(1).create();
  SpreadsheetApp.getUi().alert('✅ التنبيهات مُفعَّلة — تقرير يومي الساعة 8 صباحاً.');
}

function dailyAlertScan() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var alerts = [];
  var today = new Date();
  var months = ['يناير','فبراير','مارس','أبريل','مايو','يونيو',
                'يوليو','أغسطس','سبتمبر','أكتوبر','نوفمبر','ديسمبر'];
  var curMonth = months[today.getMonth()];

  // 1. عملاء متأخرون > 30 يوم
  var custSh = ss.getSheetByName(SN.customers);
  if (custSh) {
    custSh.getRange(3,1,30,9).getValues().forEach(function(r) {
      if (!r[1]) return;
      var bal = r[6], lp = r[7];
      if (bal > 0 && lp instanceof Date) {
        var d = Math.floor((today - lp) / 86400000);
        if (d > 30) alerts.push('🔴 عميل: ' + r[1] + ' — ' + bal.toLocaleString('ar-SA') + ' ريال — منذ ' + d + ' يوم');
      }
    });
  }

  // 2. عهد مفتوحة > 60 يوم
  var cusSh = ss.getSheetByName(SN.custody);
  if (cusSh) {
    cusSh.getRange(3,1,20,9).getValues().forEach(function(r) {
      if (!r[0]) return;
      var bal = r[5], ld = r[7];
      if (bal > 0 && ld instanceof Date) {
        var d = Math.floor((today - ld) / 86400000);
        if (d > 60) alerts.push('📦 عهدة: ' + r[0] + ' — ' + bal.toLocaleString('ar-SA') + ' ريال — منذ ' + d + ' يوم');
      }
    });
  }

  // 3. مشاريع تجاوزت 80% من الميزانية
  var projSh = ss.getSheetByName(SN.projects);
  if (projSh) {
    projSh.getRange(3,1,20,11).getValues().forEach(function(r) {
      if (!r[0]) return;
      if (r[6] > 0) {
        var pct = r[8] / r[6] * 100;
        if (pct >= 80) alerts.push((pct>=100?'🔥':'⚠️') + ' مشروع: ' + r[1] + ' — ' + Math.round(pct) + '%' + (pct>=100?' (تجاوز الميزانية!)':''));
      }
    });
  }

  // 4. ميزان مراجعة غير متوازن
  var trSh = ss.getSheetByName(SN.trial);
  if (trSh) {
    var totR = 3 + COA.length + 1;
    var diff = Math.abs(trSh.getRange(totR,4).getValue() - trSh.getRange(totR,5).getValue());
    if (diff > 0.01) alerts.push('❌ ميزان المراجعة غير متوازن — الفرق: ' + diff.toLocaleString('ar-SA') + ' ريال');
  }

  // 5. رواتب الشهر الحالي لم تُدفع
  var salSh = ss.getSheetByName(SN.salaries);
  if (salSh) {
    var unpaid = 0, unpaidAmt = 0;
    salSh.getRange(28,1,500,11).getValues().forEach(function(r) {
      if (r[0] === curMonth && r[10] > 0) { unpaid++; unpaidAmt += r[10]; }
    });
    if (unpaid > 0) alerts.push('💰 رواتب ' + curMonth + ': ' + unpaid + ' موظف — متبقي ' + unpaidAmt.toLocaleString('ar-SA') + ' ريال');
  }

  // كتابة النتائج في شيت التنبيهات
  var aName = '🚨 التنبيهات';
  var aSh = ss.getSheetByName(aName) || ss.insertSheet(aName);
  aSh.clearContents(); aSh.setRightToLeft(true);
  aSh.getRange(1,1).setValue('🚨 تقرير ' + today.toLocaleDateString('ar-SA'))
    .setFontWeight('bold').setFontSize(13).setBackground('#B71C1C').setFontColor('#FFF');
  aSh.getRange(1,1,1,3).merge().setHorizontalAlignment('center');
  aSh.setColumnWidth(1,40); aSh.setColumnWidth(2,500); aSh.setColumnWidth(3,120);
  aSh.setTabColor('#B71C1C');

  if (alerts.length === 0) {
    aSh.getRange(2,1).setValue('✅ لا توجد تنبيهات اليوم').setFontWeight('bold').setBackground('#E8F5E9');
    aSh.getRange(2,1,1,3).merge().setHorizontalAlignment('center');
  } else {
    aSh.getRange(2,1,1,3).setValues([['#','التنبيه','التاريخ']]).setFontWeight('bold').setBackground('#263238').setFontColor('#FFF');
    alerts.forEach(function(a, i) {
      var r = 3+i;
      aSh.getRange(r,1).setValue(i+1);
      aSh.getRange(r,2).setValue(a);
      aSh.getRange(r,3).setValue(today).setNumberFormat('yyyy-mm-dd');
      aSh.getRange(r,1,1,3).setBackground(i%2===0?'#FFEBEE':'#FFCDD2');
    });
    SpreadsheetApp.getUi().alert('🚨 ' + alerts.length + ' تنبيه', alerts.join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
  }
  aSh.activate();
}

