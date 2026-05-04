import argparse
import csv
from pathlib import Path

import openpyxl

FOLLOW_UP_HEADERS = [
    "Singlish input types covered",
    "Evidence or rationale for the input type covered",
]

REQUIRED_COLUMNS = {
    "tc_id": "TC ID",
    "input_length": "Input length",
    "type": "type",
    "input": "Input",
    "expected_output": "Expected output",
    "actual_output": "Actual output",
    "status": "Status",
}


def parse_args():
    parser = argparse.ArgumentParser(description="Populate the assignment workbook with draft test cases")
    parser.add_argument(
        "--workbook",
        default="IT23276932_Assignment 1 - Test cases.xlsx",
        help="Path to the Excel workbook to populate",
    )
    parser.add_argument(
        "--cases",
        default="IT23276932_draft_test_cases.csv",
        help="CSV file containing the draft test cases",
    )
    parser.add_argument(
        "--output",
        default=None,
        help="Optional output workbook path. Defaults to overwriting --workbook.",
    )
    return parser.parse_args()


def load_cases(csv_path):
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        rows = list(reader)

    missing = [name for name in ["tc_id", "input_length", "type", "input", "expected_output", "covered", "rationale"] if name not in reader.fieldnames]
    if missing:
        raise ValueError(f"Cases CSV is missing columns: {', '.join(missing)}")

    return rows


def find_header_row(ws):
    for row_index, row in enumerate(ws.iter_rows(values_only=True), start=1):
        values = {str(cell).strip().lower() for cell in row if cell is not None}
        if "tc id" in values and "input" in values and "expected output" in values:
            return row_index
    return 1


def build_column_map(ws, header_row):
    col_map = {}
    for cell in ws[header_row]:
        if cell.value is None:
            continue
        value = str(cell.value).strip().lower()
        if value == "tc id":
            col_map["tc_id"] = cell.column
        elif value == "input length":
            col_map["input_length"] = cell.column
        elif value == "type":
            col_map["type"] = cell.column
        elif value == "input":
            col_map["input"] = cell.column
        elif value == "expected output":
            col_map["expected_output"] = cell.column
        elif value == "actual output":
            col_map["actual_output"] = cell.column
        elif value == "status":
            col_map["status"] = cell.column
        elif value == FOLLOW_UP_HEADERS[0].lower():
            col_map["follow_up_1"] = cell.column
        elif value == FOLLOW_UP_HEADERS[1].lower():
            col_map["follow_up_2"] = cell.column

    if "actual_output" not in col_map:
        col_map["actual_output"] = 6
        ws.cell(row=header_row, column=6, value="Actual output")
    if "status" not in col_map:
        col_map["status"] = 7
        ws.cell(row=header_row, column=7, value="Status")

    col_map["follow_up_1"] = col_map.get("follow_up_1", col_map["status"] + 1)
    col_map["follow_up_2"] = col_map.get("follow_up_2", col_map["status"] + 2)
    ws.cell(row=header_row, column=col_map["follow_up_1"], value=FOLLOW_UP_HEADERS[0])
    ws.cell(row=header_row, column=col_map["follow_up_2"], value=FOLLOW_UP_HEADERS[1])

    return col_map


def clear_data_rows(ws, header_row, max_col):
    for row_index in range(header_row + 1, ws.max_row + 1):
        for column_index in range(1, max_col + 1):
            ws.cell(row=row_index, column=column_index).value = None


def populate_workbook(workbook_path, cases_path, output_path=None):
    workbook_path = Path(workbook_path)
    cases_path = Path(cases_path)
    output_path = Path(output_path) if output_path else workbook_path

    wb = openpyxl.load_workbook(workbook_path)
    ws = wb.active
    header_row = find_header_row(ws)
    col_map = build_column_map(ws, header_row)

    cases = load_cases(cases_path)
    max_col = max(col_map.values())
    clear_data_rows(ws, header_row, max_col)

    for offset, case in enumerate(cases, start=header_row + 1):
        ws.cell(row=offset, column=col_map["tc_id"], value=case["tc_id"])
        ws.cell(row=offset, column=col_map["input_length"], value=case["input_length"])
        ws.cell(row=offset, column=col_map["type"], value=case["type"])
        ws.cell(row=offset, column=col_map["input"], value=case["input"])
        ws.cell(row=offset, column=col_map["expected_output"], value=case["expected_output"])
        ws.cell(row=offset, column=col_map["follow_up_1"], value=case["covered"])
        ws.cell(row=offset, column=col_map["follow_up_2"], value=case["rationale"])

    wb.save(output_path)
    print(f"Populated {output_path} with {len(cases)} draft cases.")


def main():
    args = parse_args()
    populate_workbook(args.workbook, args.cases, args.output)


if __name__ == "__main__":
    main()
