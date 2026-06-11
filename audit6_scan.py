import codecs

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'
with codecs.open(path,'r','utf-8') as f: c = f.read()

issues = []

# Check 1: try-catch missing around importApprovedRows body
idx = c.find('function importApprovedRows()')
fn = c[idx:idx+3000] if idx > -1 else ''
if 'try {' not in fn:
    issues.append('CRITICAL: importApprovedRows has no try-catch. If it crashes, triggers stay disabled forever.')

# Check 2: rollbackLastImport - row deletion order
idx2 = c.find('rollbackLastImport')
fn2 = c[idx2:idx2+1000] if idx2 > -1 else ''
if 'unshift' in fn2:
    issues.append('OK: rollback uses unshift (reverse order) for safe row deletion')
else:
    issues.append('BUG: rollback may delete wrong rows due to row shifting')

# Check 3: Excel serial date not handled
if 'serial' not in c and '44000' not in c and 'getTime' not in c.split('parseDate_')[1][:500] if 'parseDate_' in c else True:
    issues.append('MISS: parseDate_ does not handle Excel serial numbers (e.g. 44927 = 2023-01-01)')

# Check 4: opening balance special handling
idx3 = c.find("type==='opening'")
if idx3 == -1:
    issues.append("MISS: type='opening' has no special handling - goes to journal like any entry")

# Check 5: 2000-row formula loop performance
if 'for (var i=0; i<2000; i++)' in c:
    issues.append('WARN: createImportSheet_ sets formula on 2000 rows individually - VERY slow (3-5 min)')

# Check 6: Cash/Bank type routing
idx4 = c.find("type==='cash'")
if idx4 == -1 or c.find('importApprovedRows', idx4-500) == -1:
    issues.append("MISS: type='cash' and type='bank' not routed to cash/bank sheets - everything goes to journal only")

# Check 7: Arabic diacritic matching in mapAccount_
if 'normalize' not in c and 'replace' in c[c.find('mapAccount_'):c.find('mapAccount_')+500]:
    issues.append('WARN: mapAccount_ does case-insensitive but not diacritic-insensitive match (kashida issue)')

# Check 8: Batch total Dr=Cr validation missing
if 'totalDr' not in c.split('runImportValidation')[1][:2000] if 'runImportValidation' in c else True:
    issues.append('MISS: runImportValidation does not check if BATCH total Dr = Cr (only checks per-row)')

# Check 9: disableMigrationMode_ called if crash
if 'finally' not in fn:
    issues.append('CRITICAL: No finally{} block - disableMigrationMode_ not guaranteed on crash')

# Check 10: IAS 21 - historical rate vs closing rate
if 'monetary' not in c and 'non-monetary' not in c:
    issues.append('IAS21 GAP: No distinction between monetary/non-monetary items for exchange rate (IAS 21.23)')

with open(r'D:\audit6_results.txt', 'w', encoding='utf-8') as f:
    for i in issues:
        f.write(i + '\n')

for i in issues:
    try: print(i)
    except: print('[print encoding error]')
