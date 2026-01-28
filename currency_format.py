def ApplyCurrencyFormat(ws):
    vnd_format = '#,##0" ₫";[Red]-#,##0" ₫"'
    for row in range(2, ws.max_row + 1):
        for col in [4, 6, 7, 8, 9]:
            ws.cell(row=row, column=col).number_format = vnd_format
