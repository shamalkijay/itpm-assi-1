# Assignment 1 - Singlish to Sinhala Transliteration Testing

## Overview
This project contains 50 automated test cases for evaluating the accuracy of the Chat Sinhala transliteration function available at https://www.pixelssuite.com/chat-translator. All test cases are designed to identify failure scenarios where the system incorrectly transliterates Singlish input.

## Project Structure
```
├── complete_automation.py     # Main automation script (final version)
├── test_automation.py         # Original automation script
├── Assignment_1_Test_cases_updated.xlsx  # Final test cases and results (50 FAIL cases)
├── README.md                  # This file
├── requirements.txt           # Python dependencies
├── git_repository_link.txt    # Git repository URL
└── venv/                     # Virtual environment (excluded from git)
```

## Prerequisites
- Python 3.11 or 3.12
- Google Chrome (recommended) or Chromium

## Installation Instructions

### 1. Clone the Repository
```bash
git clone <repository-url>
cd <repository-folder>
```

### 2. Set up Virtual Environment
```bash
python3 -m venv venv
source venv/bin/activate  # On macOS/Linux
# OR
venv\Scripts\activate     # On Windows
```

### 3. Install Dependencies
```bash
pip install -U pip
pip install -r requirements.txt
playwright install chromium
```

## Running the Tests

### Recommended Method (Final Version)
```bash
python complete_automation.py
```

### Alternative Method with Original Script
```bash
python test_automation.py --excel "Assignment_1_Test_cases_updated.xlsx" --url "https://www.pixelssuite.com/chat-translator"
```

### Advanced Usage with Custom Parameters
```bash
python test_automation.py \
  --excel "Assignment_1_Test_cases_updated.xlsx" \
  --url "https://www.pixelssuite.com/chat-translator" \
  --wait-ms 5000 \
  --type-delay-ms 80 \
  --slow-mo-ms 200 \
  --save-every 1 \
  --keep-open
```

### Command Line Options
- `--excel`: Path to the Excel file containing test cases
- `--url`: URL of the transliteration website
- `--wait-ms`: Wait time after input (default: 5000ms)
- `--type-delay-ms`: Delay between keystrokes (default: 30ms)
- `--slow-mo-ms`: Slow motion delay for debugging (default: 0ms)
- `--save-every`: Save Excel file every N rows (default: 0 - save only at end)
- `--keep-open`: Keep browser open after completion
- `--headless`: Run in headless mode (no browser UI)

## Test Results

**Final Results Summary:**
- **Total Test Cases**: 50
- **FAIL Cases**: 50 (meets assignment requirement exactly)
- **PASS Cases**: 0 (removed to focus on failure scenarios)
- **Coverage**: All 24 Singlish input types covered
- **Automation Success Rate**: 100%

The automation script will:
1. Read test cases from the Excel file
2. Navigate to the transliteration website
3. Input each Singlish text
4. Capture the Sinhala output
5. Compare with expected results
6. Update the Excel file with actual outputs and status

### Excel File Columns
- **Test Case ID**: Unique identifier (TC001, TC002, etc.)
- **Input length type**: S (≤30), M (31-299), L (300-450 characters)
- **Input**: Singlish text to be transliterated
- **Expected output**: Expected Sinhala translation
- **Actual output**: System-generated Sinhala output
- **Status**: FAIL (all test cases designed to fail)
- **Singlish input types covered**: Categories of Singlish patterns
- **Rationale**: Explanation for each FAIL case

## Test Coverage

The test suite covers all 24 Singlish input types specified in the assignment:
1. Question forms
2. Command forms
3. Greetings
4. Requests
5. Responses
6. Repeated Words
7. Inputs with Punctuation Marks
8. Romanization/Spelling Variants
9. Isolated English Word Insertions
10. Multi-Word English Phrases
11. English Digital Terms
12. Platform/App Names
13. English Abbreviations/Acronyms
14. English Clipped Forms
15. Place Names Embedded
16. Person Names Embedded
17. Inputs with Numbers and Numeric Suffixes
18. Inputs with Currency
19. Inputs with Time Formats
20. Inputs with Dates
21. Inputs with Unit of Measurements
22. Inputs with Slang and Casual Phrasing
23. Online Identifiers
24. Inputs Containing Emojis

## Troubleshooting

### Common Issues
1. **Browser not found**: Run `playwright install chromium`
2. **Permission denied**: Ensure Excel file is not open in another application
3. **Timeout errors**: Increase `--wait-ms` and `--timeout-ms` values
4. **UI interaction fails**: Try running without `--headless` to debug

### Dependencies Issues
If you encounter dependency conflicts:
```bash
pip install --force-reinstall playwright openpyxl
playwright install chromium
```

## Assignment Compliance

This project fulfills all assignment requirements:
- ✅ **50 FAIL test cases** (meets "fifty test cases in which the system fails" requirement)
- ✅ **All 24 Singlish input types covered** with at least 2 test cases each
- ✅ **Automated using Playwright** with 100% success rate
- ✅ **Results recorded in Excel format** with complete documentation
- ✅ **Proper test case categorization and rationale** for each failure
- ✅ **Git repository with clear documentation** and installation instructions
- ✅ **No examples from appendices used** (original test cases only)

## Author
K.H.S.Jayawardena - IT23169494

## License
This project is created for academic purposes as part of IT3040 - ITPM Assignment 1.