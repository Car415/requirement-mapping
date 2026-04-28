import json
import shutil
import subprocess
import sys
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "add_uc_term_rows.py"
SAMPLE = ROOT / "tests" / "sample_uc_term.xlsx"


def read_rows(path):
    workbook = load_workbook(path, data_only=True)
    sheet = workbook.active
    headers = [cell.value for cell in next(sheet.iter_rows(min_row=1, max_row=1))]
    return [dict(zip(headers, values)) for values in sheet.iter_rows(min_row=2, values_only=True)]


def test_add_uc_term_rows_appends_rows_from_last_row_template(tmp_path):
    test_file = tmp_path / "test_add_uc_term.xlsx"
    shutil.copyfile(SAMPLE, test_file)
    payload = json.dumps(
        [
            {"termName": "Trade_effectiveDate", "xPath": "/*/*:effectiveDate"},
            {"termName": "Trade_settlementDate", "xPath": "/*/*:settlementDate"},
        ]
    )

    completed = subprocess.run(
        [
            sys.executable,
            str(SCRIPT),
            "--file-path",
            str(test_file),
            "--new-rows-json",
            payload,
        ],
        check=True,
        capture_output=True,
        text=True,
    )

    assert json.loads(completed.stdout)["added"] == 2
    rows = read_rows(test_file)
    assert len(rows) == 4
    assert rows[2]["Serial Number"] == 3
    assert rows[2]["termName"] == "Trade_effectiveDate"
    assert rows[2]["xPath"] == "/*/*:effectiveDate"
    assert rows[2]["Version"] == "1.0"
    assert rows[3]["Serial Number"] == 4
    assert rows[3]["termName"] == "Trade_settlementDate"
