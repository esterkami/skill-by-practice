from openpyxl import load_workbook, Workbook
from pathlib import Path
import sys

REFERENCE_PATH = Path("templates/reference_structure.xlsx")

def read_headers(ws):
    return [cell.value for cell in ws[1]]

def normalize_excel(input_path, output_path):
    ref_wb = load_workbook(REFERENCE_PATH)
    input_wb = load_workbook(input_path)

    output_wb = Workbook()
    output_wb.remove(output_wb.active)

    report = []

    for sheet_name in ref_wb.sheetnames:
        ref_ws = ref_wb[sheet_name]
        expected_headers = read_headers(ref_ws)

        if sheet_name not in input_wb.sheetnames:
            out_ws = output_wb.create_sheet(sheet_name)
            out_ws.append(expected_headers)
            report.append([sheet_name, "missing_sheet", "Created empty sheet"])
            continue

        in_ws = input_wb[sheet_name]
        actual_headers = read_headers(in_ws)

        out_ws = output_wb.create_sheet(sheet_name)
        out_ws.append(expected_headers)

        header_to_index = {
            header: index + 1
            for index, header in enumerate(actual_headers)
            if header
        }

        for row in range(2, in_ws.max_row + 1):
            new_row = []

            for header in expected_headers:
                if header in header_to_index:
                    value = in_ws.cell(row=row, column=header_to_index[header]).value
                else:
                    value = None
                    report.append([sheet_name, "missing_column", header])

                new_row.append(value)

            out_ws.append(new_row)

        extra_headers = [
            header for header in actual_headers
            if header and header not in expected_headers
        ]

        for header in extra_headers:
            report.append([sheet_name, "extra_column", header])

    report_ws = output_wb.create_sheet("_validation_report")
    report_ws.append(["sheet", "type", "details"])

    for item in report:
        report_ws.append(item)

    output_wb.save(output_path)

if __name__ == "__main__":
    input_file = sys.argv[1]
    output_file = sys.argv[2]
    normalize_excel(input_file, output_file)