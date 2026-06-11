import codecs

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'
with codecs.open(path,'r','utf-8') as f: c = f.read()

# Find setupBranchSystem and its end (next function)
setup_start = c.find('function setupBranchSystem()')
setup_end = c.find('\nfunction ', setup_start + 1)
setup_body = c[setup_start:setup_end]

# Find the last SpreadsheetApp.flush() + related line in setupBranchSystem
# Look for createDashboardSheet_ specifically
dashboard_idx = setup_body.rfind('createDashboardSheet_')
if dashboard_idx > -1:
    # Find the end of that block (next flush)
    flush_after = setup_body.find('SpreadsheetApp.flush();', dashboard_idx)
    if flush_after > -1:
        insert_after = setup_start + flush_after + len('SpreadsheetApp.flush();')
        injection = '\n  // ── World-Class Sheets (IAS 16/21/SOX) ──\n  createCurrencySheet_(ss);     SpreadsheetApp.flush();\n  createFixedAssetsSheet_(ss);  SpreadsheetApp.flush();\n  createPendingQueueSheet_(ss); SpreadsheetApp.flush();\n  createPeriodSheet_(ss);       SpreadsheetApp.flush();\n  createVATSheet_(ss);          SpreadsheetApp.flush();'
        c = c[:insert_after] + injection + c[insert_after:]
        with codecs.open(path,'w','utf-8') as f: f.write(c)
        print('Injection successful after dashboard flush at pos', insert_after)
    else:
        print('No flush after dashboard found')
else:
    # Try createReportsSheet_ as fallback
    reports_idx = setup_body.rfind('createReportsSheet_')
    flush_after = setup_body.find('SpreadsheetApp.flush();', reports_idx)
    if flush_after > -1:
        insert_after = setup_start + flush_after + len('SpreadsheetApp.flush();')
        injection = '\n  // ── World-Class Sheets (IAS 16/21/SOX) ──\n  createCurrencySheet_(ss);     SpreadsheetApp.flush();\n  createFixedAssetsSheet_(ss);  SpreadsheetApp.flush();\n  createPendingQueueSheet_(ss); SpreadsheetApp.flush();\n  createPeriodSheet_(ss);       SpreadsheetApp.flush();\n  createVATSheet_(ss);          SpreadsheetApp.flush();'
        c = c[:insert_after] + injection + c[insert_after:]
        with codecs.open(path,'w','utf-8') as f: f.write(c)
        print('Injection via reports fallback at pos', insert_after)
    else:
        print('Failed - check manually')

# Verify
with codecs.open(path,'r','utf-8') as f: cf = f.read()
setup_start2 = cf.find('function setupBranchSystem()')
setup_end2 = cf.find('\nfunction ', setup_start2+1)
setup_body2 = cf[setup_start2:setup_end2]
print('VAT in setup:', 'createVATSheet_' in setup_body2)
print('IAS16 in setup:', 'createFixedAssetsSheet_' in setup_body2)
print('Period in setup:', 'createPeriodSheet_' in setup_body2)
print('Currency in setup:', 'createCurrencySheet_' in setup_body2)
print('Final size:', len(cf.encode('utf-8'))//1024, 'KB |', cf.count('\n'), 'lines')
