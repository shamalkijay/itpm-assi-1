#!/usr/bin/env python3
"""
Robust script to fill missing actual outputs from the website
"""

from playwright.sync_api import sync_playwright
import time
import openpyxl
from openpyxl.cell.cell import MergedCell
import re

def get_merged_cell_value(ws, row, col):
    """Get value from a cell, handling merged cells"""
    cell = ws.cell(row=row, column=col)
    if isinstance(cell, MergedCell):
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
                return ws.cell(row=rng.min_row, column=rng.min_col).value
    return cell.value

def set_cell_value(ws, row, col, value):
    """Set value in a cell, handling merged cells"""
    cell = ws.cell(row=row, column=col)
    if isinstance(cell, MergedCell):
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
                ws.cell(row=rng.min_row, column=rng.min_col).value = value
                return
    cell.value = value

def clear_textarea(page, locator):
    """Clear textarea content"""
    try:
        locator.click(timeout=3000)
        page.keyboard.press("Meta+A")  # Mac: Command+A
        page.keyboard.press("Backspace")
        page.wait_for_timeout(200)
    except:
        pass
    try:
        locator.fill("")
    except:
        pass

def get_output_text(output_locator):
    """Get text from output textarea"""
    try:
        val = output_locator.input_value()
        if val and str(val).strip():
            return str(val).strip()
    except:
        pass
    try:
        val = output_locator.inner_text()
        if val and str(val).strip():
            return str(val).strip()
    except:
        pass
    return ""

def fill_missing_outputs(excel_path, url):
    """Fill all missing actual outputs"""
    print(f"Opening Excel file: {excel_path}\n")
    
    wb = openpyxl.load_workbook(excel_path)
    ws = wb[" Test cases"]
    
    # Find columns
    header_row = 1
    headers = {}
    for col in range(1, ws.max_column + 1):
        header_val = get_merged_cell_value(ws, header_row, col)
        if header_val:
            headers[str(header_val).strip()] = col
    
    input_col = headers['Input']
    actual_col = headers['Actual output']
    
    # Collect rows that need processing
    rows_to_process = []
    for row in range(header_row + 1, ws.max_row + 1):
        input_val = get_merged_cell_value(ws, row, input_col)
        actual_val = get_merged_cell_value(ws, row, actual_col)
        
        if input_val and str(input_val).strip():
            input_text = str(input_val).strip()
            actual_text = str(actual_val).strip() if actual_val else ""
            
            # Only process if actual output is missing
            if not actual_text:
                rows_to_process.append((row, input_text))
    
    print(f"Found {len(rows_to_process)} rows with missing actual outputs\n")
    
    if not rows_to_process:
        print("All actual outputs are already filled!")
        return True
    
    # Start browser automation
    with sync_playwright() as p:
        print("Launching browser...")
        browser = p.chromium.launch(headless=False, slow_mo=50)
        page = browser.new_page()
        page.set_default_timeout(120000)
        
        print(f"Loading {url}...")
        page.goto(url, wait_until="domcontentloaded")
        page.wait_for_timeout(3000)
        
        # Find textareas
        print("Finding UI elements...\n")
        input_locator = page.locator('textarea[placeholder*="English"]').first
        output_locator = page.locator('textarea[placeholder*="Sinhala"]').first
        
        # Wait for elements to be visible
        input_locator.wait_for(state="visible", timeout=10000)
        output_locator.wait_for(state="visible", timeout=10000)
        
        print("Starting to process rows...\n")
        print("="*70)
        
        processed = 0
        for row, input_text in rows_to_process:
            try:
                print(f"\nRow {row}: {input_text[:50]}...")
                
                # Clear and type input
                clear_textarea(page, input_locator)
                page.wait_for_timeout(500)
                
                input_locator.click()
                input_locator.type(input_text, delay=50)
                page.wait_for_timeout(1000)
                
                # Wait for output to appear
                max_attempts = 15
                actual_output = ""
                prev_output = ""
                
                for attempt in range(max_attempts):
                    page.wait_for_timeout(800)
                    current_output = get_output_text(output_locator)
                    
                    if current_output and current_output != prev_output:
                        actual_output = current_output
                        prev_output = current_output
                        # Wait a bit more to ensure it's fully loaded
                        page.wait_for_timeout(500)
                        final_output = get_output_text(output_locator)
                        if final_output == actual_output:
                            break
                    
                    prev_output = current_output
                
                if actual_output:
                    set_cell_value(ws, row, actual_col, actual_output)
                    print(f"  ✓ Captured: {actual_output[:50]}...")
                    processed += 1
                    
                    # Save every 5 rows
                    if processed % 5 == 0:
                        wb.save(excel_path)
                        print(f"\n  [Saved progress: {processed}/{len(rows_to_process)}]\n")
                else:
                    print(f"  ✗ No output captured")
                
            except Exception as e:
                print(f"  ✗ Error: {str(e)[:100]}")
                continue
        
        browser.close()
    
    # Final save
    wb.save(excel_path)
    print("\n" + "="*70)
    print(f"\n✓ Completed! Processed {processed}/{len(rows_to_process)} rows")
    print(f"✓ Saved to: {excel_path}\n")
    
    return True

if __name__ == "__main__":
    excel_file = "/Users/dasun/Desktop/assignment itpm/Assignment_1_-_Test_cases.xlsx"
    url = "https://www.pixelssuite.com/chat-translator"
    
    fill_missing_outputs(excel_file, url)
