from openpyxl import Workbook, load_workbook
from datetime import datetime, date, time

def SortChronologically(ws):
    init_row = list(ws.iter_rows(min_row=2, max_row=2, values_only=True))[0]
    data = []

    for row in ws.iter_rows(min_row=3, values_only=True):
        d, t = row[0], row[1]

        if isinstance(d, str):
            d = datetime.strptime(d, "%Y-%m-%d").date()
        if isinstance(t, str):
            t = datetime.strptime(t, "%H:%M:%S").time()

        data.append((d, t) + row[2:])

    data.sort(key=lambda r: (r[0], r[1]))

    ws.delete_rows(2, ws.max_row)
    ws.append(init_row)

    for row in data:
        ws.append(row)
