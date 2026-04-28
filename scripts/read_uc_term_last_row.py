import argparse
import json
import sys
from pathlib import Path

from openpyxl import load_workbook


def read_last_row(file_path: Path) -> dict:
    workbook = load_workbook(file_path, data_only=True)
    sheet = workbook.active
    headers = [cell.value for cell in next(sheet.iter_rows(min_row=1, max_row=1))]
    last_row = None
    for values in sheet.iter_rows(min_row=2, values_only=True):
        if any(value is not None for value in values):
            last_row = dict(zip(headers, values))

    if last_row is None:
        raise ValueError(f"No data rows found in {file_path}. Add a seed row first.")
    return last_row


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--file-path", required=True)
    args = parser.parse_args()

    file_path = Path(args.file_path)
    if not file_path.exists():
        print(json.dumps({"error": True, "message": f"File not found: {file_path}"}), file=sys.stderr)
        return 1

    try:
        print(json.dumps(read_last_row(file_path), ensure_ascii=False))
        return 0
    except ValueError as error:
        print(json.dumps({"error": True, "message": str(error)}), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
