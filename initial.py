from openpyxl import Workbook, load_workbook
from datetime import datetime
import os

def InitializeBalances(savings, cash, bank, date_str=None, time_str=None, notes="Initial balance"):
    now = datetime.now()
    date_str = date_str or now.strftime("%Y-%m-%d")
    time_str = time_str or now.strftime("%H:%M:%S")

    # Create file if it doesn't exist
    if not os.path.exists("Finance.xlsx"):
        wb = Workbook()
        ws = wb.active
        ws.title = "Finance"
        headers = ['Date', 'Time', 'Description', 'Change', 'Method',
                   'Savings', 'Cash', 'Bank', 'Balance', 'Notes']
        ws.append(headers)
        wb.save("Finance.xlsx")

    wb = load_workbook("Finance.xlsx")
    ws = wb.active

    # Convert to real datetime objects (IMPORTANT)
    clean_date = datetime.strptime(date_str, "%Y-%m-%d").date()
    clean_time = datetime.strptime(time_str, "%H:%M:%S").time()

    total = savings + cash + bank

    ws.append([
        clean_date,
        clean_time,
        "INITIAL BALANCE",
        0,
        "Init",
        savings,
        cash,
        bank,
        total,
        notes
    ])

    curr_row = ws.max_row

    # Date & time formatting
    ws.cell(row=curr_row, column=1).number_format = 'yyyy-mm-dd'
    ws.cell(row=curr_row, column=2).number_format = 'HH:mm'

    # Vietnamese currency format
    vnd_format = '#,##0" ₫";[Red]-#,##0" ₫"'
    for col in [4, 6, 7, 8, 9]:
        ws.cell(row=curr_row, column=col).number_format = vnd_format

    # Column widths
    for i in range(65, 74):
        ws.column_dimensions[chr(i)].width = 13
    ws.column_dimensions["J"].width = 25

    wb.save("Finance.xlsx")
    print("Initial balances set.")
