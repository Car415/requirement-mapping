import json
import subprocess
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "search_uc_term.py"
SAMPLE = ROOT / "tests" / "sample_uc_term.xlsx"


def run_search(xpath):
    completed = subprocess.run(
        [
            sys.executable,
            str(SCRIPT),
            "--xpath",
            xpath,
            "--file-path",
            str(SAMPLE),
        ],
        check=True,
        capture_output=True,
        text=True,
    )
    return json.loads(completed.stdout)


def test_existing_xpath_returns_matching_row():
    result = run_search("/*/*:notionalAmount")
    assert result["found"] is True
    assert result["termName"] == "Trade_notionalAmount"


def test_missing_xpath_returns_found_false():
    result = run_search("/*/*:nonExistent")
    assert result == {"found": False}


def test_partial_xpath_does_not_match():
    result = run_search("/*/*:notional")
    assert result == {"found": False}
