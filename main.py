from openpyxl import Workbook, load_workbook
from datetime import datetime, date, time

from chronological_sort import SortChronologically
from recalculate import RecalculateBalances
from currency_format import ApplyCurrencyFormat
from initial import InitializeBalances

now = datetime.now()

current_date = now.strftime("%Y-%m-%d")
current_time = now.strftime("%H:%M:%S")


def FileModification(desc="", change=-1, method="", notes="", date_str=current_date, time_str=current_time):
    try:
        if desc==method=="" and change==-1:
            wb = Workbook()
            ws = wb.active
            ws.title = "Finance"
            headers = ['Date', 'Time', 'Description', 'Change', 'Method', 'Savings', 'Cash', 'Bank', 'Balance', 'Notes']
            ws.append(headers)
            for i in range(65, 74):
                ws.column_dimensions[chr(i)].width = 13
            ws.column_dimensions[chr(74)].width = 25

            wb.save('Finance.xlsx')
            return
        else:
            wb = load_workbook('Finance.xlsx')
            ws = wb.active
    except:
        print("Error: Remove all parameters as file have not existed yet.")

    try:
        clean_date = datetime.strptime(date_str, "%Y-%m-%d").date()
        clean_time = datetime.strptime(time_str, "%H:%M:%S").time()

    except:
        print("Error: Invalid date and time inputted.")
        return

    method_lower = method.lower()

    ws.append([
        clean_date,
        clean_time,
        desc,
        change,
        method_lower,
        0, 0, 0, 0,
        notes
    ])


    curr_row = ws.max_row
    ws.cell(row=curr_row, column=1).number_format = 'yyyy-mm-dd'
    ws.cell(row=curr_row, column=2).number_format = 'HH:mm'

    vnd_format = '#,##0" ₫";[Red]-#,##0" ₫"'
    for col in [4, 6, 7, 8, 9]:
        ws.cell(row=curr_row, column=col).number_format = vnd_format

    SortChronologically(ws)
    RecalculateBalances(ws)
    ApplyCurrencyFormat(ws)

    wb.save("Finance.xlsx")
