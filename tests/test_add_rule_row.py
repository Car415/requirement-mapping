import json
import shutil
import subprocess
import sys
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "add_rule_row.py"
SAMPLE = ROOT / "tests" / "sample_rule.xlsx"


def read_rows(path):
    workbook = load_workbook(path, data_only=True)
    sheet = workbook.active
    headers = [cell.value for cell in next(sheet.iter_rows(min_row=1, max_row=1))]
    return [dict(zip(headers, values)) for values in sheet.iter_rows(min_row=2, values_only=True)]


def test_add_rule_row_copies_template_and_overrides_input_terms_and_logic(tmp_path):
    test_file = tmp_path / "test_add_rule.xlsx"
    shutil.copyfile(SAMPLE, test_file)
    payload = json.dumps(
        {
            "Input Terms": "Trade_effectiveDate, Trade_settlementDate",
            "Logic": "IF Trade_effectiveDate > Trade_settlementDate THEN SET error = true",
        }
    )

    completed = subprocess.run(
        [
            sys.executable,
            str(SCRIPT),
            "--file-path",
            str(test_file),
            "--new-row-json",
            payload,
        ],
        check=True,
        capture_output=True,
        text=True,
    )

    assert json.loads(completed.stdout)["added"] == 1
    rows = read_rows(test_file)
    assert len(rows) == 2
    assert rows[1]["Input Terms"] == "Trade_effectiveDate, Trade_settlementDate"
    assert rows[1]["Logic"] == "IF Trade_effectiveDate > Trade_settlementDate THEN SET error = true"
    assert rows[1]["Rule Set"] == "RS_001"
    assert rows[1]["Template"] == "Default"
