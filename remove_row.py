from openpyxl import Workbook, load_workbook
from datetime import datetime

from chronological_sort import SortChronologically
from recalculate import RecalculateBalances
from currency_format import ApplyCurrencyFormat

def RemoveRow(row_number):
    wb = load_workbook("Finance.xlsx")
    ws = wb.active

    if row_number < 2 or row_number > ws.max_row:
        print("Error: Invalid row number.")
        return

    ws.delete_rows(row_number)

    SortChronologically(ws)
    RecalculateBalances(ws)
    ApplyCurrencyFormat(ws)

    wb.save("Finance.xlsx")
    print(f"Row {row_number} deleted and balances rebuilt.")
