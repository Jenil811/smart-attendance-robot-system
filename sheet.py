import openpyxl
import os
from datetime import datetime


def mark_present(st_name):
    print(f'>>> Marking present for: "{st_name}"')
    names = os.listdir('output/')
    names = sorted(names)

    filename = 'attendance/SAMPLE.xlsx'

    if os.path.exists(filename):
        try:
            wb = openpyxl.load_workbook(filename)
            ws = wb.active
        except:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append([''])
            ws.append([datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
            for name in names:
                ws.append([name, 'A'])
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append([''])
        ws.append([datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
        for name in names:
            ws.append([name, 'A'])

    for row in ws.iter_rows():
        for cell in row:
            cell_val = str(cell.value).lower().strip() if cell.value else ''
            name_val = str(st_name).lower().strip()
            print(f'Comparing: "{cell_val}" vs "{name_val}"')
            if cell_val == name_val:
                ws.cell(row=cell.row, column=2).value = 'P'

    wb.save(filename)
    print(f'{st_name} marked Present!')