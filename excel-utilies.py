import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

def read_excel(filename: str):
    df = pd.read_excel(filename)
    return df

def write_results(filename: str, results: dict):
    wb = load_workbook(filename)
    ws = wb.active

    green = PatternFill(start_color="00FF00", end_color="00FF00", fill_type="solid")
    red = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

    for row in range(2, ws.max_row + 1):
        liter = ws.cell(row=row, column=1).value  # первая колонка
        if liter in results:
            status = results[liter]
            fill = green if status == "ok" else red
            for col in range(1, ws.max_column + 1):
                ws.cell(row=row, column=col).fill = fill

    wb.save("result.xlsx")
    return "result.xlsx"
