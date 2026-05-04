#!/usr/bin/env python3
import openpyxl
from openpyxl.cell.cell import MergedCell

def get_merged_cell_value(ws, row, col):
    cell = ws.cell(row=row, column=col)
    if isinstance(cell, MergedCell):
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
                return ws.cell(row=rng.min_row, column=rng.min_col).value
    return cell.value

excel_file = "/Users/dasun/Desktop/assignment itpm/Assignment_1_-_Test_cases.xlsx"
wb = openpyxl.load_workbook(excel_file)
ws = wb[" Test cases"]

# Find columns
header_row = 1
headers = {}
for col in range(1, ws.max_column + 1):
    header_val = get_merged_cell_value(ws, header_row, col)
    if header_val:
        headers[str(header_val).strip()] = col

input_col = headers.get('Input')
actual_col = headers.get('Actual output')

print("Checking first 10 rows for actual output data:\n")
for row in range(2, min(12, ws.max_row + 1)):
    input_val = get_merged_cell_value(ws, row, input_col)
    actual_val = get_merged_cell_value(ws, row, actual_col)
    print(f"Row {row}:")
    print(f"  Input: {input_val}")
    print(f"  Actual: {actual_val}")
    print()
