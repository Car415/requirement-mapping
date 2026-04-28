import argparse
import json
import sys
from pathlib import Path

from openpyxl import load_workbook


def find_last_data_row(sheet):
    for row_number in range(sheet.max_row, 1, -1):
        values = [cell.value for cell in sheet[row_number]]
        if any(value is not None for value in values):
            return values
    return None


def add_uc_term_rows(file_path: Path, new_rows: list[dict]) -> int:
    workbook = load_workbook(file_path)
    sheet = workbook.active
    headers = [cell.value for cell in sheet[1]]
    header_index = {header: index for index, header in enumerate(headers)}

    last_values = find_last_data_row(sheet)
    if last_values is None:
        raise ValueError("No existing data rows. Add a seed row first.")

    last_serial = int(last_values[header_index["Serial Number"]])
    template = dict(zip(headers, last_values))

    for offset, new_row in enumerate(new_rows, start=1):
        row_data = dict(template)
        row_data["Serial Number"] = last_serial + offset
        row_data["termName"] = new_row["termName"]
        row_data["xPath"] = new_row["xPath"]
        sheet.append([row_data.get(header) for header in headers])

    workbook.save(file_path)
    return len(new_rows)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--file-path", required=True)
    parser.add_argument("--new-rows-json", required=True)
    args = parser.parse_args()

    file_path = Path(args.file_path)
    if not file_path.exists():
        print(json.dumps({"error": True, "message": f"File not found: {file_path}"}), file=sys.stderr)
        return 1

    try:
        new_rows = json.loads(args.new_rows_json)
        added = add_uc_term_rows(file_path, new_rows)
    except Exception as error:
        print(json.dumps({"error": True, "message": str(error)}), file=sys.stderr)
        return 1

    print(json.dumps({"added": added, "filePath": str(file_path)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
