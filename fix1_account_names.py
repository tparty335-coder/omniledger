import codecs

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'

with codecs.open(path, 'r', 'utf-8') as f:
    content = f.read()

# ── Fix 1: Account NAMES in auto-journal (codes → names) ──
content = content.replace(
    """var EXP_ACCT_MAP_ = {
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
};""",
    """// ─── Account NAME maps (must match COA column 1 exactly) ───
var EXP_ACCT_MAP_ = {
  'رواتب وأجور':        'رواتب وأجور',
  'إيجارات':            'إيجارات',
  'مرافق (كهرباء/ماء)': 'مرافق',
  'صيانة':              'صيانة',
  'مشتريات ومواد':      'مشتريات ومواد',
  'مصاريف نقل':         'مصاريف نقل',
  'مصاريف إدارية':      'مصاريف إدارية',
  'رسوم بنكية':         'رسوم بنكية',
  'ضيافة':              'مصاريف إدارية',
  'تأمينات':            'مصاريف إدارية',
  'مصروفات أخرى':       'مصروفات أخرى',
};

var REV_ACCT_MAP_ = {
  'إيرادات مشاريع':   'إيرادات مشاريع',
  'إيرادات خدمات':    'إيرادات خدمات',
  'إيرادات استشارات': 'إيرادات خدمات',
  'إيرادات صيانة':    'إيرادات خدمات',
  'إيرادات أخرى':     'إيرادات أخرى',
};"""
)

# ── Fix 2: srcMap → account NAMES not codes ──
content = content.replace(
    """  var srcMap = {};
  srcMap[SN.cash]  = '1110';
  srcMap[SN.bank1] = '1120';
  srcMap[SN.bank2] = '1130';
  srcMap[SN.bank3] = '1140';""",
    """  var srcMap = {};
  srcMap[SN.cash]  = 'الصندوق';
  srcMap[SN.bank1] = 'البنك الرئيسي';
  srcMap[SN.bank2] = 'البنك الثاني';
  srcMap[SN.bank3] = 'البنك الثالث';"""
)

# ── Fix 3: counterAcct fallback → account NAMES ──
content = content.replace(
    """    counterAcct = REV_ACCT_MAP_[revType] || '4300';
  } else {
    counterAcct = EXP_ACCT_MAP_[expType] || '5900';""",
    """    counterAcct = REV_ACCT_MAP_[revType] || 'إيرادات أخرى';
  } else {
    counterAcct = EXP_ACCT_MAP_[expType] || 'مصروفات أخرى';"""
)

# ── Fix 4: flag unclassified entries (empty expType/revType) ──
content = content.replace(
    "  if (!date || !type || amount <= 0) return;",
    """  if (!date || !type || amount <= 0) return;
  // Flag unclassified entries — do NOT silently dump to مصروفات أخرى
  if (type === 'وارد' && !revType) {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      '⚠️ الصف ' + row + ': يجب تحديد تصنيف الإيراد لإنشاء قيد صحيح.', 'تنبيه', 6);
  }
  if (type === 'منصرف' && !expType) {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      '⚠️ الصف ' + row + ': يجب تحديد تصنيف المصروف لإنشاء قيد صحيح.', 'تنبيه', 6);
  }"""
)

with codecs.open(path, 'w', 'utf-8') as f:
    f.write(content)

# Verify
checks = [
    ("EXP names", "'رواتب وأجور':        'رواتب وأجور'" in content),
    ("REV names", "'إيرادات مشاريع':   'إيرادات مشاريع'" in content),
    ("srcMap names", "srcMap[SN.cash]  = 'الصندوق'" in content),
    ("fallback names", "'إيرادات أخرى'" in content),
    ("unclassified flag", "تصنيف المصروف" in content),
]
for label, ok in checks:
    print(("✅" if ok else "❌"), label)

print("\nFix 1 complete.")
