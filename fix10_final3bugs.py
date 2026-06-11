import codecs

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'
with codecs.open(path,'r','utf-8') as f: c = f.read()

# FIX 1: COA Mapping dropdown 100 → 500 rows
c = c.replace(
    "var cogList = cogSh.getRange(2,2,100,1).getValues()",
    "var cogList = cogSh.getRange(2,2,500,1).getValues()"
)
print("Fix1 COA 500:", "getRange(2,2,500,1)" in c)

# FIX 2: Audit Trail re-include journal entries
c = c.replace(
    "  var SKIP = ['سجل المراجعة','لوحة التحكم','تحليل المصروفات','تحليل الإيرادات','ميزان المراجعة','القيود اليومية','قائمة الانتظار'];",
    "  var SKIP = ['سجل المراجعة','لوحة التحكم','تحليل المصروفات','تحليل الإيرادات','ميزان المراجعة','قائمة الانتظار','استيراد البيانات','مراجعة الاستيراد','تقرير الاستيراد']; // القيود اليومية أُزيلت من SKIP — يُسجَّل الآن في Audit Trail"
)
print("Fix2 Audit journal:", "'القيود اليومية'" not in c.split('var SKIP =')[1].split(';')[0])

# FIX 3: Cash import routing — add classification columns
old_cash = """          cSh.getRange(cNr,19).setValue(importMarker).setFontColor('#9E9E9E');
          cSh.getRange(cNr,1,1,20).setBackground('#E3F2FD');"""
new_cash = """          // Write classification so onEditAutoJournal can fire
          if (String(row[12]||'').trim()) cSh.getRange(cNr,17).setValue(String(row[12]).trim()); // revCat col Q
          if (String(row[13]||'').trim()) cSh.getRange(cNr,18).setValue(String(row[13]).trim()); // expCat col R
          cSh.getRange(cNr,19).setValue(importMarker).setFontColor('#9E9E9E');
          cSh.getRange(cNr,1,1,20).setBackground('#E3F2FD');"""
if old_cash in c:
    c = c.replace(old_cash, new_cash, 1)
    print("Fix3 cash classification: OK")
else:
    print("Fix3: pattern not found")

with codecs.open(path,'w','utf-8') as f: f.write(c)

# Verify
with codecs.open(path,'r','utf-8') as f: cf = f.read()
checks = [
    ("COA Mapping 500 rows",          "getRange(2,2,500,1)" in cf),
    ("Audit Trail includes journal",  "'القيود اليومية'" not in cf.split('var SKIP =')[1].split(';')[0]),
    ("Cash classification cols",      "revCat col Q" in cf),
    ("Import sheets in SKIP",         "'استيراد البيانات'" in cf and "'مراجعة الاستيراد'" in cf),
]
print('\n=== FINAL VERIFICATION ===')
for label,ok in checks:
    print(('OK' if ok else 'MISS'), label)
print('\nFinal:', len(cf.encode('utf-8'))//1024, 'KB |', cf.count('\n'), 'lines')
