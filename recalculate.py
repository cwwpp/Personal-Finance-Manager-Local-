from openpyxl import Workbook, load_workbook
from datetime import datetime

def RecalculateBalances(ws):
    # Detect initial balances from first data row
    start_row = 2

    savings = ws.cell(row=start_row, column=6).value or 0
    cash    = ws.cell(row=start_row, column=7).value or 0
    bank    = ws.cell(row=start_row, column=8).value or 0

    # Start recalculating from row AFTER init
    for row in range(start_row + 1, ws.max_row + 1):
        change = ws.cell(row=row, column=4).value or 0
        method = (ws.cell(row=row, column=5).value or "").lower()

        if method == "savings":
            savings += change
        elif method == "cash":
            cash += change
        elif method == "bank":
            bank += change

        total = savings + cash + bank

        ws.cell(row=row, column=6).value = savings
        ws.cell(row=row, column=7).value = cash
        ws.cell(row=row, column=8).value = bank
        ws.cell(row=row, column=9).value = total

