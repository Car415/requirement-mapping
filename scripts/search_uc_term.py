import argparse
import json
import sys
from pathlib import Path

from openpyxl import load_workbook


def rows_as_dicts(file_path: Path):
    workbook = load_workbook(file_path, data_only=True)
    sheet = workbook.active
    headers = [cell.value for cell in next(sheet.iter_rows(min_row=1, max_row=1))]
    for values in sheet.iter_rows(min_row=2, values_only=True):
        if not any(value is not None for value in values):
            continue
        yield dict(zip(headers, values))


def search_uc_term(file_path: Path, xpath: str) -> dict:
    for row in rows_as_dicts(file_path):
        if row.get("xPath") == xpath:
            return {"found": True, **row}
    return {"found": False}


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--xpath", required=True)
    parser.add_argument("--file-path", required=True)
    args = parser.parse_args()

    file_path = Path(args.file_path)
    if not file_path.exists():
        print(json.dumps({"error": True, "message": f"File not found: {file_path}"}), file=sys.stderr)
        return 1

    print(json.dumps(search_uc_term(file_path, args.xpath), ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
