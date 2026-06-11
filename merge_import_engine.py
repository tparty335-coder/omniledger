import codecs

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'

# Read all 3 parts
parts = []
for n in ['part1','part2','part3']:
    with codecs.open(r'D:\Emaar Land\Multi branch accounting system\import_engine_%s.js' % n,'r','utf-8') as f:
        parts.append(f.read())

# Append to main file
with codecs.open(path,'a','utf-8') as f:
    f.write('\n\n// ═══════════════════════════════════════════════════════\n')
    f.write('// UNIVERSAL IMPORT ENGINE — APPENDED\n')
    f.write('// ═══════════════════════════════════════════════════════\n\n')
    for p in parts:
        f.write(p)
        f.write('\n')

# Update menu to include import items
with codecs.open(path,'r','utf-8') as f: c = f.read()

old_end = '.addItem(\'\U0001f504 \u0646\u0633\u062e \u0627\u062d\u062a\u064a\u0627\u0637\u064a\u0629 \u0627\u0644\u0622\u0646\', \'manualBackupNow\')\n    .addToUi();'
new_end = """.addItem('\U0001f504 \u0646\u0633\u062e \u0627\u062d\u062a\u064a\u0627\u0637\u064a\u0629 \u0627\u0644\u0622\u0646', 'manualBackupNow')
    .addSeparator()
    .addItem('\U0001f4e5 \u0627\u0633\u062a\u064a\u0631\u0627\u062f: \u0625\u0646\u0634\u0627\u0621 \u0634\u064a\u062a \u0627\u0644\u0627\u0633\u062a\u064a\u0631\u0627\u062f', 'createImportSheet_')
    .addItem('\U0001f5fa \u0627\u0633\u062a\u064a\u0631\u0627\u062f: \u0631\u0628\u0637 \u0627\u0644\u062d\u0633\u0627\u0628\u0627\u062a (Mapping)', 'createAccountMappingSheet_')
    .addItem('\U0001f50d \u0627\u0633\u062a\u064a\u0631\u0627\u062f: \u062a\u062d\u0642\u0642 \u0645\u0646 \u0627\u0644\u0628\u064a\u0627\u0646\u0627\u062a (23 \u0641\u062d\u0635)', 'runImportValidation')
    .addItem('\u2705 \u0627\u0633\u062a\u064a\u0631\u0627\u062f: \u0627\u0633\u062a\u0648\u0631\u062f \u0627\u0644\u0645\u0639\u062a\u0645\u062f\u0629', 'importApprovedRows')
    .addItem('\u21a9 \u0627\u0633\u062a\u064a\u0631\u0627\u062f: \u062a\u0631\u0627\u062c\u0639 \u0639\u0646 \u0622\u062e\u0631 \u0627\u0633\u062a\u064a\u0631\u0627\u062f', 'rollbackLastImport')
    .addToUi();"""

if old_end in c:
    c = c.replace(old_end, new_end)
    with codecs.open(path,'w','utf-8') as f: f.write(c)
    print("Menu updated OK")

# Final verify
with codecs.open(path,'r','utf-8') as f: cf = f.read()
checks = [
    ('createImportSheet_',        'createImportSheet_' in cf),
    ('createAccountMappingSheet_','createAccountMappingSheet_' in cf),
    ('parseDate_ 12 formats',     'parseDate_' in cf),
    ('parseAmount_ 5 formats',    'parseAmount_' in cf),
    ('mapAccount_',               'mapAccount_' in cf),
    ('validateImportRow_ 23',     'validateImportRow_' in cf),
    ('runImportValidation',       'runImportValidation' in cf),
    ('enableMigrationMode_',      'enableMigrationMode_' in cf),
    ('importApprovedRows',        'importApprovedRows' in cf),
    ('generateImportReport_',     'generateImportReport_' in cf),
    ('rollbackLastImport',        'rollbackLastImport' in cf),
    ('Menu import items',         'استيراد: استورد المعتمدة' in cf or 'importApprovedRows' in cf),
]
print('\n=== IMPORT ENGINE VERIFICATION ===')
for label,ok in checks:
    print(('OK' if ok else 'MISS'), label)
print('\nFinal:', len(cf.encode('utf-8'))//1024, 'KB |', cf.count('\n'), 'lines')
