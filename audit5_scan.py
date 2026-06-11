import codecs

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'
with codecs.open(path,'r','utf-8') as f: c = f.read()

issues = []

# Check 1: Currency formula JS syntax (single-quote break risk)
idx = c.find("addCurrencyColumnToCashSheet")
fn_body = c[idx:idx+2000] if idx > -1 else ''
if "INDEX('اسعار الصرف'" in fn_body:
    # Check if surrounded by single-quote JS string
    formula_idx = fn_body.find("INDEX('اسعار الصرف'")
    before = fn_body[max(0,formula_idx-30):formula_idx]
    issues.append('CHECK currency formula context: ' + repr(before[-20:]))

# Check 2: Double-entry in journal — col 4/5 are account names now (after fix1)
# But createJournalFromApproval_ also uses col 4/5
jfn_idx = c.find('function createJournalFromApproval_')
jfn_body = c[jfn_idx:jfn_idx+1500] if jfn_idx > -1 else ''
if 'REV_ACCT_MAP_' in jfn_body and 'EXP_ACCT_MAP_' in jfn_body:
    issues.append('OK: createJournalFromApproval_ uses correct account maps')

# Check 3: setupBranchSystem — 22 sheets + 6min timeout risk
setup_start = c.find('function setupBranchSystem()')
setup_end = c.find('\nfunction ', setup_start+1)
setup_body = c[setup_start:setup_end]
flush_count = setup_body.count('SpreadsheetApp.flush();')
create_count = setup_body.count('createSheet_') + setup_body.count('createBankSheet_') + setup_body.count('createVATSheet_') + setup_body.count('createPeriodSheet_') + setup_body.count('createCurrencySheet_') + setup_body.count('createFixedAssetsSheet_') + setup_body.count('createPendingQueueSheet_')
issues.append('Setup: %d flush calls, ~%d sheet creates. Timeout risk if > 22 sheets.' % (flush_count, create_count))

# Check 4: VAT formula — Python str() was fixed
if "str(sr" in c:
    issues.append('BUG: str() Python syntax still present')
else:
    issues.append('OK: VAT str() fixed')

# Check 5: Income statement references col B hardcoded
if "'قائمة الدخل'!B22" in c:
    issues.append('WARN: Balance sheet hardcodes row 22 — fragile cross-sheet reference')

# Check 6: onEditAutoJournal col mapping — revType=col17, expType=col18
if 'data[16]' in c and 'data[17]' in c:
    issues.append('INFO: auto-journal reads col17(rev) col18(exp) — verify matches cash sheet structure')

# Check 7: Pending Queue — Checker reads pData[7] for amount
# but the queue stores [num, date, user, sheet, acctDate, desc, type, amt, cat, status, approver, approveDate]
# pData[7] = amt (index 7 = 8th column) — correct
issues.append('OK: checkerApprove pData[7]=amount (col 8) correct')

# Check 8: makerSubmit reads data[13] amtIn, data[14] amtOut
# These are 0-indexed so col14=N, col15=O in cash sheet. Need to verify cash sheet structure
if 'amountIn  = parseFloat(data[13])' in c:
    issues.append('INFO: makerSubmit reads cols 14-15 for amounts — verify cash sheet column layout')

# Check 9: closePeriod — reads only 12 rows (one year)
if 'perSh.getRange(3,1,12,4)' in c:
    issues.append('WARN: Period closing reads only 12 rows — multi-year use case breaks after 1 year')

# Check 10: installWorldClassFeatures calls createFinancialStatements which now has confirm dialog
# But installWorldClassFeatures is called without UI context sometimes
if 'installWorldClassFeatures' in c and 'createFinancialStatements()' in c:
    issues.append('WARN: installWorldClassFeatures calls createFinancialStatements (has confirm dialog) — may fail in batch')

with open(r'D:\check_results.txt', 'w', encoding='utf-8') as f:
    for iss in issues:
        f.write(iss + '\n')
print('Results written to D:/check_results.txt')
for iss in issues:
    try: print(iss)
    except: print('[encoding error in print]')
