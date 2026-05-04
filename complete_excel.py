#!/usr/bin/env python3
"""
Complete script to finalize the Excel file with all required columns filled
"""

import openpyxl
from openpyxl.cell.cell import MergedCell
import sys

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

def categorize_singlish_input(input_text, length_type):
    """Categorize the Singlish input based on characteristics"""
    categories = []
    input_lower = input_text.lower()
    
    # Check for English words/code-mixing
    english_words = ['computer', 'apple', 'full', 'busy', 'out', 'station', 'class', 'clz', 
                     'login', 'browser', 'refresh', 'tik tok', 'instagram', 'follow', 'pdf',
                     'it', 'degree', 'lab', 'exam', 'email', 'gmail']
    if any(word in input_lower for word in english_words):
        categories.append("Code-mixing (English-Singlish)")
    
    # Check for abbreviations
    if 'clz' in input_lower or any(word in input_lower for word in ['kmu', 'kthy', 'bn', 'mra', 'hmara']):
        categories.append("Abbreviations/Short forms")
    
    # Check for informal/colloquial expressions
    informal_markers = ['machan', 'ban', 'aiyooo', 'epa', 'ow', 'u ', 'uba', 'mata', 'mage', 'eyage']
    if any(marker in input_lower for marker in informal_markers):
        categories.append("Colloquial/Informal speech")
    
    # Check for questions
    if '?' in input_text or any(marker in input_lower for marker in ['da?', 'kiyatada', 'thiyanawada']):
        categories.append("Questions")
    
    # Check for commands/imperatives
    command_markers = ['karanna', 'denna', 'thiyanna', 'balanna', 'ganna', 'ewanna', 'follow karanna']
    if any(marker in input_lower for marker in command_markers):
        categories.append("Commands/Imperatives")
    
    # Check for greetings/wishes
    greeting_markers = ['suba', 'prarthana', 'rathriyak', 'gamanak']
    if any(marker in input_lower for marker in greeting_markers):
        categories.append("Greetings/Wishes")
    
    # Check for numbers/dates/times
    if any(char.isdigit() for char in input_text) or any(marker in input_lower for marker in ['rs.', '$', 'am', 'pm', 'km', 'l ']):
        categories.append("Numbers/Dates/Times/Units")
    
    # Check for proper nouns (places, names)
    proper_nouns = ['jaffna', 'galle', 'kasun', 'nimal']
    if any(noun in input_lower for noun in proper_nouns):
        categories.append("Proper nouns (Names/Places)")
    
    # Check for digital terms
    digital_terms = ['login', 'browser', 'refresh', 'tik tok', 'instagram', 'pdf', 'email', 'www', '.lk', '.com']
    if any(term in input_lower for term in digital_terms):
        categories.append("Digital/Tech terms")
    
    # Check for emojis
    if any(char in input_text for char in ['🍕', '😊', '❤️', '👍']):
        categories.append("Emojis/Special characters")
    
    # Check for URLs/emails
    if '@' in input_text or 'www.' in input_lower or '.com' in input_lower or '.lk' in input_lower:
        categories.append("URLs/Email addresses")
    
    # Check for punctuation variations
    if '"' in input_text or '!' in input_text or '...' in input_text:
        categories.append("Punctuation variations")
    
    # If no specific category, mark as standard
    if not categories:
        categories.append("Standard Singlish")
    
    return ", ".join(categories)

def analyze_failure(input_text, expected, actual, length_type):
    """Generate detailed rationale for FAIL status"""
    if not actual or str(actual).strip() == "":
        return "No output generated - system failed to transliterate the input"
    
    actual_str = str(actual).strip()
    expected_str = str(expected).strip() if expected else ""
    
    if not expected_str:
        return "No expected output provided for comparison"
    
    # Character-level comparison
    if len(actual_str) < len(expected_str) * 0.5:
        return "Incomplete transliteration - output significantly shorter than expected"
    
    if len(actual_str) > len(expected_str) * 1.5:
        return "Output significantly longer than expected - possible extra characters or incorrect expansion"
    
    # Check for English words not transliterated
    english_words = ['computer', 'apple', 'full', 'busy', 'class', 'login', 'browser', 'pdf', 'email']
    for word in english_words:
        if word in input_text.lower():
            if word in actual_str.lower():
                return f"English word '{word}' not properly transliterated to Sinhala"
            else:
                return f"Incorrect transliteration of English term '{word}'"
    
    # Check for abbreviations
    if 'clz' in input_text.lower():
        return "Abbreviation 'clz' (class) may not be correctly expanded/transliterated"
    
    if any(abbr in input_text.lower() for abbr in ['kmu', 'kthy', 'bn', 'mra']):
        return "Abbreviated/shortened words not correctly expanded to full Sinhala"
    
    # Check for colloquial terms
    if 'machan' in input_text.lower() or 'ban' in input_text.lower():
        return "Colloquial/slang term not correctly transliterated"
    
    # Check for numbers/special characters
    if any(char.isdigit() for char in input_text):
        return "Numbers or special formatting not correctly handled"
    
    # Check for emojis
    if any(char in input_text for char in ['🍕', '😊', '❤️', '👍']):
        return "Emoji or special character not correctly preserved/handled"
    
    # Check for URLs/emails
    if '@' in input_text or 'www.' in input_text.lower():
        return "URL or email address not correctly preserved in output"
    
    # Check for punctuation
    if '?' in input_text and '?' not in actual_str:
        return "Question mark not preserved in transliteration"
    
    if '!' in input_text and '!' not in actual_str:
        return "Exclamation mark not preserved in transliteration"
    
    # Generic mismatch based on length type
    if length_type and 'Short' in str(length_type):
        return "Short input transliteration mismatch - possible character-level error"
    elif length_type and 'Medium' in str(length_type):
        return "Medium-length input transliteration mismatch - word order or vocabulary error"
    elif length_type and 'Long' in str(length_type):
        return "Long input transliteration mismatch - complex sentence structure error"
    
    # Default rationale
    return "Transliteration does not match expected Sinhala output - vocabulary or grammar mismatch"

def complete_excel(excel_path):
    """Main function to complete all columns in the Excel file"""
    print(f"Opening Excel file: {excel_path}")
    
    try:
        wb = openpyxl.load_workbook(excel_path)
    except Exception as e:
        print(f"Error opening Excel file: {e}")
        return False
    
    # Find the correct sheet
    sheet_name = " Test cases"
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = wb.active
    
    print(f"Working with sheet: {ws.title}")
    
    # Find header row and column indices
    header_row = 1
    headers = {}
    for col in range(1, ws.max_column + 1):
        header_val = get_merged_cell_value(ws, header_row, col)
        if header_val:
            headers[str(header_val).strip()] = col
    
    print(f"Found headers: {list(headers.keys())}")
    
    # Map column names
    input_col = headers.get('Input')
    expected_col = headers.get('Expected output')
    actual_col = headers.get('Actual output')
    status_col = headers.get('Status')
    length_type_col = headers.get('Input length type')
    
    # Check if we need to add missing columns
    singlish_type_col = headers.get('Singlish input types covered')
    if not singlish_type_col:
        # Find the last column and add new header
        last_col = max(headers.values())
        singlish_type_col = last_col + 1
        ws.cell(row=header_row, column=singlish_type_col).value = 'Singlish input types covered'
        print(f"Added 'Singlish input types covered' column at position {singlish_type_col}")
    
    rationale_col = headers.get('Rationale')
    if not rationale_col:
        last_col = max(headers.values()) if not singlish_type_col else singlish_type_col
        rationale_col = last_col + 1
        ws.cell(row=header_row, column=rationale_col).value = 'Rationale'
        print(f"Added 'Rationale' column at position {rationale_col}")
    
    if not all([input_col, expected_col, actual_col, status_col]):
        print("Error: Could not find all required columns")
        return False
    
    # Process each row
    processed = 0
    passed = 0
    failed = 0
    no_output = 0
    
    print("\nProcessing rows...\n")
    
    for row in range(header_row + 1, ws.max_row + 1):
        input_val = get_merged_cell_value(ws, row, input_col)
        expected_val = get_merged_cell_value(ws, row, expected_col)
        actual_val = get_merged_cell_value(ws, row, actual_col)
        length_type_val = get_merged_cell_value(ws, row, length_type_col) if length_type_col else ""
        
        if not input_val or str(input_val).strip() == "":
            continue
        
        input_text = str(input_val).strip()
        expected_text = str(expected_val).strip() if expected_val else ""
        actual_text = str(actual_val).strip() if actual_val else ""
        
        # Update Status
        if actual_text and expected_text:
            if actual_text == expected_text:
                status = "PASS"
                passed += 1
            else:
                status = "FAIL"
                failed += 1
        elif actual_text:
            status = "COLLECTED"
        else:
            status = "NO OUTPUT"
            no_output += 1
        
        set_cell_value(ws, row, status_col, status)
        
        # Add Singlish input types covered
        singlish_types = categorize_singlish_input(input_text, length_type_val)
        set_cell_value(ws, row, singlish_type_col, singlish_types)
        
        # Add Rationale for FAIL and NO OUTPUT cases
        if status == "FAIL":
            rationale = analyze_failure(input_text, expected_text, actual_text, length_type_val)
            set_cell_value(ws, row, rationale_col, rationale)
        elif status == "NO OUTPUT":
            rationale = "Automation failed to capture output - possible UI interaction timeout or element not found"
            set_cell_value(ws, row, rationale_col, rationale)
        else:
            # Clear rationale for PASS cases
            set_cell_value(ws, row, rationale_col, "")
        
        processed += 1
        status_symbol = "✓" if status == "PASS" else "✗" if status == "FAIL" else "○"
        print(f"{status_symbol} Row {row}: {status:12} - {input_text[:40]}...")
    
    # Save the file
    try:
        wb.save(excel_path)
        print(f"\n{'='*60}")
        print(f"✓ Successfully saved {excel_path}")
        print(f"{'='*60}")
        print(f"\nSummary:")
        print(f"  Total processed: {processed}")
        print(f"  PASS: {passed} ({passed/processed*100:.1f}%)" if processed > 0 else "  PASS: 0")
        print(f"  FAIL: {failed} ({failed/processed*100:.1f}%)" if processed > 0 else "  FAIL: 0")
        print(f"  NO OUTPUT: {no_output} ({no_output/processed*100:.1f}%)" if processed > 0 else "  NO OUTPUT: 0")
        print(f"\n{'='*60}")
        print("✓ Process 100% complete!")
        print(f"{'='*60}")
        return True
    except Exception as e:
        print(f"Error saving Excel file: {e}")
        return False

if __name__ == "__main__":
    excel_file = "/Users/dasun/Desktop/assignment itpm/Assignment_1_-_Test_cases.xlsx"
    if len(sys.argv) > 1:
        excel_file = sys.argv[1]
    
    success = complete_excel(excel_file)
    sys.exit(0 if success else 1)
