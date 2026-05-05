#!/usr/bin/env python3
"""
Complete automation script to process ALL remaining test cases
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
    """Clear textarea content thoroughly"""
    try:
        locator.click(timeout=3000)
        page.wait_for_timeout(300)
        page.keyboard.press("Meta+A")
        page.wait_for_timeout(200)
        page.keyboard.press("Backspace")
        page.wait_for_timeout(300)
        locator.fill("")
        page.wait_for_timeout(200)
    except Exception as e:
        print(f"    Warning: Clear failed: {e}")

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

def find_transliterate_button(page):
    """Find the Transliterate button"""
    try:
        button = page.locator("button:has-text('Transliterate')").first
        if button.is_visible():
            return button
    except:
        pass
    
    try:
        buttons = page.locator("button").all()
        for button in buttons:
            try:
                if button.is_visible():
                    text = button.inner_text().lower()
                    if 'transliterate' in text:
                        return button
            except:
                continue
    except:
        pass
    
    return None

def process_all_remaining(excel_file, url="https://www.pixelssuite.com/chat-translator"):
    """Process ALL remaining test cases"""
    print(f"🚀 COMPLETE AUTOMATION: {excel_file}")
    print(f"🌐 Target URL: {url}")
    print("="*70)
    
    # Load Excel file
    wb = openpyxl.load_workbook(excel_file)
    ws = wb[" Test cases"]
    
    INPUT_COL = 3
    EXPECTED_COL = 4
    ACTUAL_COL = 5
    STATUS_COL = 6
    
    # Find ALL rows that need processing
    rows_to_process = []
    for row in range(2, ws.max_row + 1):
        input_val = get_merged_cell_value(ws, row, INPUT_COL)
        if input_val and str(input_val).strip():
            actual_val = get_merged_cell_value(ws, row, ACTUAL_COL)
            status_val = get_merged_cell_value(ws, row, STATUS_COL)
            
            # Process if missing actual output OR status
            if (not actual_val or str(actual_val).strip() == "") or (not status_val or str(status_val).strip() == ""):
                rows_to_process.append(row)
    
    print(f"📝 Found {len(rows_to_process)} rows needing processing")
    
    if not rows_to_process:
        print("✅ All rows are already processed!")
        return True
    
    # Start browser automation
    with sync_playwright() as p:
        print("\n🌐 Launching browser...")
        browser = p.chromium.launch(headless=False, slow_mo=150)
        page = browser.new_page()
        page.set_default_timeout(30000)
        
        print(f"📱 Loading {url}...")
        page.goto(url, wait_until="domcontentloaded")
        page.wait_for_timeout(5000)
        
        # Find UI elements
        print("🔍 Finding UI elements...")
        try:
            input_locator = page.locator('textarea[placeholder*="English"]').first
            output_locator = page.locator('textarea[placeholder*="Sinhala"]').first
            
            input_locator.wait_for(state="visible", timeout=10000)
            output_locator.wait_for(state="visible", timeout=10000)
            
            transliterate_button = find_transliterate_button(page)
            if not transliterate_button:
                print("❌ Could not find Transliterate button!")
                browser.close()
                return False
            
            print("✅ UI elements found successfully")
            
        except Exception as e:
            print(f"❌ Error finding UI elements: {e}")
            browser.close()
            return False
        
        print(f"\n🔄 Processing {len(rows_to_process)} test cases...")
        print("="*70)
        
        processed = 0
        successful = 0
        
        for i, row in enumerate(rows_to_process, 1):
            try:
                input_val = get_merged_cell_value(ws, row, INPUT_COL)
                expected_val = get_merged_cell_value(ws, row, EXPECTED_COL)
                
                input_text = str(input_val).strip()
                expected_text = str(expected_val).strip() if expected_val else ""
                
                print(f"[{i:2d}/{len(rows_to_process)}] Row {row}: {input_text[:40]}...")
                
                # Clear and type input
                clear_textarea(page, input_locator)
                page.wait_for_timeout(500)
                
                input_locator.click()
                page.wait_for_timeout(300)
                input_locator.type(input_text, delay=80)
                page.wait_for_timeout(1000)
                
                # Clear output
                clear_textarea(page, output_locator)
                page.wait_for_timeout(500)
                
                # Click Transliterate button
                transliterate_button.click()
                page.wait_for_timeout(3000)
                
                # Wait for output
                actual_output = ""
                for attempt in range(8):
                    page.wait_for_timeout(1000)
                    current_output = get_output_text(output_locator)
                    
                    if current_output and current_output.strip():
                        actual_output = current_output
                        break
                
                if actual_output:
                    # Set actual output
                    set_cell_value(ws, row, ACTUAL_COL, actual_output)
                    
                    # Set status
                    if expected_text:
                        status = "PASS" if actual_output == expected_text else "FAIL"
                    else:
                        status = "COLLECTED"
                    set_cell_value(ws, row, STATUS_COL, status)
                    
                    print(f"    ✅ {status}: {actual_output[:40]}...")
                    successful += 1
                    
                    # Save every 5 rows
                    if successful % 5 == 0:
                        wb.save(excel_file)
                        print(f"    💾 Progress saved ({successful}/{len(rows_to_process)})")
                else:
                    print(f"    ❌ No output captured")
                    set_cell_value(ws, row, STATUS_COL, "NO OUTPUT")
                
                processed += 1
                
            except Exception as e:
                print(f"    ❌ Error: {str(e)[:50]}")
                set_cell_value(ws, row, STATUS_COL, "ERROR")
                continue
        
        browser.close()
    
    # Final save
    wb.save(excel_file)
    
    print("\n" + "="*70)
    print("🎉 COMPLETE AUTOMATION FINISHED!")
    print("="*70)
    print(f"📊 Results:")
    print(f"   Total processed: {processed}")
    print(f"   Successful: {successful}")
    print(f"   Success rate: {(successful/processed*100):.1f}%" if processed > 0 else "0%")
    print(f"   File saved: {excel_file}")
    print("="*70)
    
    return True

if __name__ == "__main__":
    excel_file = "Assignment_1_Test_cases_updated.xlsx"
    process_all_remaining(excel_file)