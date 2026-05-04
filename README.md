# IT23276932 - ITPM Assignment 1

Playwright automation for the Singlish to Sinhala chat translator assignment.

## What is included

- `IT23276932_test_automation.py` - Playwright automation script
- `IT23276932_Assignment 1 - Test cases.xlsx` - workbook with the test cases and recorded results
- `IT23276932_populate_workbook.py` - helper script to write the draft test cases into the workbook
- `IT23276932_draft_test_cases.csv` - draft set of 50 test cases
- `IT23276932_requirements.txt` - Python dependencies
- `IT23276932_repository_link.txt` - public GitHub repository URL

## Install

```powershell
python -m pip install -U pip
pip install -r IT23276932_requirements.txt
playwright install
```

## Run

```powershell
python IT23276932_test_automation.py --excel "IT23276932_Assignment 1 - Test cases.xlsx" --url "https://www.pixelssuite.com/chat-translator" --wait-ms 5000 --type-delay-ms 80 --slow-mo-ms 200 --save-every 1 --keep-open
```

## Populate the workbook

```powershell
python IT23276932_populate_workbook.py --workbook "IT23276932_Assignment 1 - Test cases.xlsx" --cases "IT23276932_draft_test_cases.csv"
```
