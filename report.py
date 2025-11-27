import pandas as pd
import re

NO_INDEX = -1

ACCOUNT = 1
ACCOUNT_UNIT_1 = 2
ACCOUNT_UNIT_2 = 3
DATE = 7
DEBIT = 9
CREDIT = 10

################################################################################
################################## DATA ########################################
################################################################################

filteredData = {'Account': [],
                'Account Unit 1': [],
                'Account Unit 2': [],
                'Date': [],
                'Balance': [],
                'Branch Filter': [],
                'TyreSense Filter': [],
                }

balanceReading = {
  'Branch Filter': [],
  'Balance': [],
}

tyreBalanceReading = {
  'Branch Filter': [],
  'Balance': [],
}

branches = []
tyreBranches = []

total = 0
tyreTotal = 0

################################################################################
################################# CLASSES ######################################
################################################################################

class Branch:
  def __init__(self, branch, balance):
    self.branch = branch
    self.balance = balance

class TyreBranch:
  def __init__(self, branch, balance):
    self.branch = branch
    self.balance = balance

################################################################################

def getBranchFilter(month, accountUnit, account):
  return f"{month}-{accountUnit}-{account}"

def getTyreFilter(month, accountUnit, account):
  return f"{month}-{accountUnit}-{account}-TYRE"

def getBranch(branchName):
  for index, branch in enumerate(branches):
    if branch.branch == branchName:
      return index
  return NO_INDEX

def getTyreBranch(branchName):
  for index, branch in enumerate(tyreBranches):
    if branch.branch == branchName:
      return index
  return NO_INDEX

def processBranches():
  for branch in branches:
    balanceReading['Branch Filter'].append(branch.branch)
    balanceReading['Balance'].append(branch.balance)

  for branch in tyreBranches:
    tyreBalanceReading['Branch Filter'].append(branch.branch)
    tyreBalanceReading['Balance'].append(branch.balance)

def getDataStart(dataFrame):
  for index in range(dataFrame.index[-1]):
    if isinstance(dataFrame.iat[index, ACCOUNT], int):
      return index
  return NO_INDEX

def getBranchFilter(month, accountUnit, account):
  return f"{month}-{accountUnit}-{account}"

def getTyreFilter(month, accountUnit, account):
  return f"{month}-{accountUnit}-{account}-TYRE"

def getBranch(branchName):
  for index, branch in enumerate(branches):
    if branch.branch == branchName:
      return index
  return NO_INDEX

def getTyreBranch(branchName):
  for index, branch in enumerate(tyreBranches):
    if branch.branch == branchName:
      return index
  return NO_INDEX

def processBranches():
  for branch in branches:
    balanceReading['Branch Filter'].append(branch.branch)
    balanceReading['Balance'].append(branch.balance)

  for branch in tyreBranches:
    tyreBalanceReading['Branch Filter'].append(branch.branch)
    tyreBalanceReading['Balance'].append(branch.balance)

def processPath(path):
    return path[1:-1]


################################################################################

while True:
  print("USAGE: \"FILE_PATH\"")
  userInput = input()

  # Use re.search to find the pattern in the input string
  match = re.search(r'\"(.*?)\"', userInput)

  if match:
    # Extract FILE_PATH and SHEET_NAME from the matched groups
    FILE = match.group(1)

    dataFrame = pd.read_excel(FILE, sheet_name='Data')
    DATA_START = getDataStart(dataFrame)

    if DATA_START == NO_INDEX:
      print("INVALID DATA SHEET")
      break

    for row in range(DATA_START, dataFrame.index[-1]):

      accountId = dataFrame.iat[row, ACCOUNT]
      if not isinstance(accountId, int):
        break

      accountUnit1 = dataFrame.iat[row, ACCOUNT_UNIT_1]
      accountUnit2 = dataFrame.iat[row, ACCOUNT_UNIT_2]
      date = dataFrame.iat[row, DATE]
      debit = dataFrame.iat[row, DEBIT]
      credit = dataFrame.iat[row, CREDIT]
      balance = debit - credit
      branchFilter = getBranchFilter(date.month, accountUnit1, accountId)

      filteredData['Account'].append(accountId)
      filteredData['Account Unit 1'].append(accountUnit1)
      filteredData['Account Unit 2'].append(accountUnit2)
      filteredData['Date'].append(date)
      filteredData['Balance'].append(balance)
      filteredData['Branch Filter'].append(branchFilter)

      if accountUnit2 == 'TYRE':
        tyreFilter = getTyreFilter(date.month, accountUnit1, accountId)
        filteredData['TyreSense Filter'].append(tyreFilter)

        tyreBranchIndex = getTyreBranch(tyreFilter)
        if tyreBranchIndex == NO_INDEX:
          tyreBranch = TyreBranch(tyreFilter, balance)
          tyreBranches.append(tyreBranch)
        else:
          tyreBranches[tyreBranchIndex].balance += balance

        tyreTotal += balance
      else:
        filteredData['TyreSense Filter'].append(None)

      branchIndex = getBranch(branchFilter)
      if branchIndex == NO_INDEX:
        branch = Branch(branchFilter, balance)
        branches.append(branch)
      else:
        branches[branchIndex].balance += balance
      total += balance

    processBranches()
    data_df = pd.DataFrame(filteredData)
    balance_df = pd.DataFrame(balanceReading)
    tyre_balance_df = pd.DataFrame(tyreBalanceReading)

    writer = pd.ExcelWriter('Data Output.xlsx', engine='xlsxwriter')
    dfs = {'Data': data_df, 'Balance': balance_df, 'Tyre Balance': tyre_balance_df}
    for sheet_name in dfs.keys():
      dfs[sheet_name].to_excel(writer, sheet_name=sheet_name, index=False)

    writer.close()
    print("DONE!")

    break
  else:
    print("Invalid input. Please try again.")

input("Press Enter to exit...")