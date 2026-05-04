#!/usr/bin/env python3
"""
Verify that all columns are properly filled in the Excel file
"""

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

print("📋 FINAL VERIFICATION REPORT")
print("="*60)
print(f"📊 Total columns: {len(headers)}")
print(f"📊 Total rows: {ws.max_row - 1}")
print("\n🔍 Column Headers:")
for i, (header, col) in enumerate(headers.items(), 1):
    print(f"   {i}. {header} (Column {col})")

print(f"\n📝 Sample Data Verification (First 5 rows):")
print("-" * 60)

input_col = headers['Input']
expected_col = headers['Expected output']
actual_col = headers['Actual output']
status_col = headers['Status']
singlish_col = headers['Singlish input types covered']
rationale_col = headers['Rationale']

for row in range(2, min(7, ws.max_row + 1)):
    print(f"\n🔸 Row {row}:")
    print(f"   Input: {get_merged_cell_value(ws, row, input_col)}")
    print(f"   Expected: {get_merged_cell_value(ws, row, expected_col)}")
    print(f"   Actual: {get_merged_cell_value(ws, row, actual_col)}")
    print(f"   Status: {get_merged_cell_value(ws, row, status_col)}")
    print(f"   Singlish Types: {get_merged_cell_value(ws, row, singlish_col)}")
    rationale = get_merged_cell_value(ws, row, rationale_col)
    if rationale:
        print(f"   Rationale: {rationale}")

# Check completion statistics
total_rows = 0
filled_actual = 0
filled_status = 0
filled_singlish = 0
pass_count = 0
fail_count = 0

for row in range(2, ws.max_row + 1):
    input_val = get_merged_cell_value(ws, row, input_col)
    if input_val and str(input_val).strip():
        total_rows += 1
        
        actual_val = get_merged_cell_value(ws, row, actual_col)
        if actual_val and str(actual_val).strip():
            filled_actual += 1
        
        status_val = get_merged_cell_value(ws, row, status_col)
        if status_val:
            filled_status += 1
            if str(status_val).strip() == "PASS":
                pass_count += 1
            elif str(status_val).strip() == "FAIL":
                fail_count += 1
        
        singlish_val = get_merged_cell_value(ws, row, singlish_col)
        if singlish_val and str(singlish_val).strip():
            filled_singlish += 1

print(f"\n📊 COMPLETION STATISTICS:")
print("-" * 60)
print(f"✅ Total test cases: {total_rows}")
print(f"✅ Actual outputs filled: {filled_actual}/{total_rows} ({filled_actual/total_rows*100:.1f}%)")
print(f"✅ Status filled: {filled_status}/{total_rows} ({filled_status/total_rows*100:.1f}%)")
print(f"✅ Singlish types filled: {filled_singlish}/{total_rows} ({filled_singlish/total_rows*100:.1f}%)")
print(f"✅ PASS results: {pass_count} ({pass_count/total_rows*100:.1f}%)")
print(f"✅ FAIL results: {fail_count} ({fail_count/total_rows*100:.1f}%)")

print(f"\n🎯 ASSIGNMENT STATUS: {'✅ COMPLETE' if filled_actual == total_rows and filled_status == total_rows else '❌ INCOMPLETE'}")
print("="*60)