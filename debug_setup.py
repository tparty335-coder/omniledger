import codecs

path = r'D:\Emaar Land\Multi branch accounting system\branch_accounting_system_FULL.js'
with codecs.open(path,'r','utf-8') as f: c = f.read()

# Find all occurrences of createPendingQueueSheet_
idx = 0
positions = []
while True:
    idx = c.find('createPendingQueueSheet_', idx)
    if idx == -1: break
    positions.append(idx)
    idx += 1

with open('D:/check.txt', 'w', encoding='utf-8') as f:
    for pos in positions:
        f.write('Position: %d\n' % pos)
        f.write(c[max(0,pos-80):pos+120])
        f.write('\n=====\n')

print('Found at positions:', positions)

# Now find the correct place in setupBranchSystem
# We need to add createVATSheet_ after createPeriodSheet_ in setupBranchSystem
# The fix script added these in setupBranchSystem:
#   createCurrencySheet_(ss);     SpreadsheetApp.flush();
#   createFixedAssetsSheet_(ss);  SpreadsheetApp.flush();
#   createPendingQueueSheet_(ss); SpreadsheetApp.flush();
#   createPeriodSheet_(ss);       SpreadsheetApp.flush();
# We need to add createVATSheet_ after createPeriodSheet_

# Find 'createPeriodSheet_(ss);' inside setupBranchSystem body
setup_start = c.find('function setupBranchSystem()')
setup_end = c.find('\nfunction ', setup_start + 1)
setup_body = c[setup_start:setup_end]

print('Setup body has createPeriodSheet_:', 'createPeriodSheet_' in setup_body)
print('Setup body has createVATSheet_:', 'createVATSheet_' in setup_body)
print('Setup body has createCurrencySheet_:', 'createCurrencySheet_' in setup_body)

# Find the pattern in setup_body
idx2 = setup_body.find('createPeriodSheet_(ss);')
if idx2 > -1:
    print('Period call found in setup at local idx:', idx2)
    print(repr(setup_body[idx2:idx2+80]))
