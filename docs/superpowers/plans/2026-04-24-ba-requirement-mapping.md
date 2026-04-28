# BA Requirement Mapping Skill - Python Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a Cursor agent skill with Python 3.12 scripts that automate the BA requirement mapping workflow: reading Confluence tables, mapping xPaths to UC terms, and creating rule entries.

**Architecture:** `SKILL.md` orchestrates the workflow; Python scripts handle Confluence API access and Excel I/O using `requests`, `beautifulsoup4`, and `openpyxl`; the workflow keeps human approval at every write checkpoint.

**Tech Stack:** Python 3.12, openpyxl, requests, beautifulsoup4, pytest, Confluence REST API, Cursor Agent Skills (`SKILL.md`)

---

## File Structure

| Action | File | Responsibility |
|--------|------|----------------|
| Create | `requirements.txt` | Python dependency list |
| Create | `scripts/read_confluence_page.py` | Fetch Confluence page and parse target table to JSON |
| Create | `scripts/search_uc_term.py` | Search `uc_term.xlsx` for exact xPath match |
| Create | `scripts/read_uc_term_last_row.py` | Get last row from `uc_term.xlsx` as template |
| Create | `scripts/add_uc_term_rows.py` | Append new rows to `uc_term.xlsx` |
| Create | `scripts/add_rule_row.py` | Append new row to `rule.xlsx` |
| Create | `.cursor/skills/ba-requirement-mapping/SKILL.md` | Agent workflow instructions |
| Create | `.cursor/skills/ba-requirement-mapping/reference.md` | Column mappings, naming conventions, examples |
| Create | `tests/create_sample_data.py` | Generate sample Excel workbooks |
| Create | `tests/test_search_uc_term.py` | Test xPath lookup |
| Create | `tests/test_add_uc_term_rows.py` | Test UC term row appending |
| Create | `tests/test_add_rule_row.py` | Test rule row appending |
| Create | `tests/sample_uc_term.xlsx` | Sample UC term data |
| Create | `tests/sample_rule.xlsx` | Sample rule data |

---

### Task 1: Project Scaffolding and Python Dependencies

**Files:**
- Create: `scripts/`
- Create: `uc/`
- Create: `rule/`
- Create: `tests/`
- Create: `.cursor/skills/ba-requirement-mapping/`
- Create: `requirements.txt`

- [ ] **Step 1: Create directory structure**

```powershell
New-Item -ItemType Directory -Force -Path scripts, uc, rule, tests, ".cursor/skills/ba-requirement-mapping"
```

- [ ] **Step 2: Create requirements.txt**

```text
openpyxl
requests
beautifulsoup4
pytest
```

- [ ] **Step 3: Install dependencies**

Run:

```powershell
py -3.12 -m pip install -r requirements.txt
```

Expected: `openpyxl`, `requests`, `beautifulsoup4`, and `pytest` install successfully.

- [ ] **Step 4: Verify Python version**

Run:

```powershell
py -3.12 --version
```

Expected: `Python 3.12.x`.

- [ ] **Step 5: Commit**

```bash
git add requirements.txt scripts/ uc/ rule/ tests/ .cursor/
git commit -m "chore: scaffold python requirement mapping project"
```

---

### Task 2: Sample Excel Test Data

**Files:**
- Create: `tests/create_sample_data.py`
- Create: `tests/sample_uc_term.xlsx`
- Create: `tests/sample_rule.xlsx`

- [ ] **Step 1: Write sample data generator**

```python
# tests/create_sample_data.py
from openpyxl import Workbook


UC_HEADERS = [
    "Serial Number", "termName", "Version", "Term Description", "Data Type",
    "is Mandatory Terms?", "termType", "inputTermContext", "outputTermContext",
    "context", "dataDomain", "dataSource", "termKey", "Component", "DTCC",
    "xPath",
]

UC_ROWS = [
    [
        1, "Trade_notionalAmount", "1.0", "Notional Amount", "Decimal", "Y",
        "Input", "Trade", "Trade", "Trade", "FpML", "DTCC", "TRD_001",
        "Trade", "Y", "/*/*:notionalAmount",
    ],
    [
        2, "Trade_currency", "1.0", "Currency", "String", "Y", "Input",
        "Trade", "Trade", "Trade", "FpML", "DTCC", "TRD_002", "Trade", "Y",
        "/*/*:currency",
    ],
]

RULE_HEADERS = [
    "Rule Set", "Rule Name", "OutputTerm", "Template", "Confirm",
    "Input Terms", "Logic", "Transformation Library", "Formatting",
    "Action Type (Applicable)", "Baseline", "v1.0",
]

RULE_ROWS = [
    [
        "RS_001", "Rule_001", "Trade_output", "Default", "Y",
        "Trade_notionalAmount",
        "IF Trade_notionalAmount > 0 THEN SET flag = true",
        "Standard", "None", "Map", "Y", "Y",
    ],
]


def write_workbook(path, headers, rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
    workbook.save(path)


if __name__ == "__main__":
    write_workbook("tests/sample_uc_term.xlsx", UC_HEADERS, UC_ROWS)
    write_workbook("tests/sample_rule.xlsx", RULE_HEADERS, RULE_ROWS)
```

- [ ] **Step 2: Run sample data generator**

Run:

```powershell
py -3.12 tests/create_sample_data.py
```

Expected: `tests/sample_uc_term.xlsx` and `tests/sample_rule.xlsx` are created.

- [ ] **Step 3: Commit**

```bash
git add tests/create_sample_data.py tests/sample_uc_term.xlsx tests/sample_rule.xlsx
git commit -m "test: add sample excel data for python scripts"
```

---

### Task 3: search_uc_term.py

**Files:**
- Create: `scripts/search_uc_term.py`
- Create: `tests/test_search_uc_term.py`

- [ ] **Step 1: Write the failing test**

```python
# tests/test_search_uc_term.py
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
```

- [ ] **Step 2: Run test to verify it fails**

Run:

```powershell
py -3.12 -m pytest tests/test_search_uc_term.py -v
```

Expected: FAIL because `scripts/search_uc_term.py` does not exist yet.

- [ ] **Step 3: Write the script**

```python
# scripts/search_uc_term.py
import argparse
import json
import sys
from pathlib import Path

from openpyxl import load_workbook


def rows_as_dicts(file_path):
    workbook = load_workbook(file_path, data_only=True)
    sheet = workbook.active
    headers = [cell.value for cell in next(sheet.iter_rows(min_row=1, max_row=1))]
    for values in sheet.iter_rows(min_row=2, values_only=True):
        if not any(value is not None for value in values):
            continue
        yield dict(zip(headers, values))


def search_uc_term(file_path, xpath):
    for row in rows_as_dicts(file_path):
        if row.get("xPath") == xpath:
            return {"found": True, **row}
    return {"found": False}


def main():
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
```

- [ ] **Step 4: Run test to verify it passes**

Run:

```powershell
py -3.12 -m pytest tests/test_search_uc_term.py -v
```

Expected: all 3 tests pass.

- [ ] **Step 5: Commit**

```bash
git add scripts/search_uc_term.py tests/test_search_uc_term.py
git commit -m "feat: add python uc term xpath search"
```

---

### Task 4: read_uc_term_last_row.py

**Files:**
- Create: `scripts/read_uc_term_last_row.py`

- [ ] **Step 1: Write the script**

```python
# scripts/read_uc_term_last_row.py
import argparse
import json
import sys
from pathlib import Path

from openpyxl import load_workbook


def read_last_row(file_path):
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


def main():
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
```

- [ ] **Step 2: Test against sample data**

Run:

```powershell
py -3.12 scripts/read_uc_term_last_row.py --file-path tests/sample_uc_term.xlsx
```

Expected: JSON output containing `Serial Number` = `2`, `termName` =
`Trade_currency`, and `xPath` = `/*/*:currency`.

- [ ] **Step 3: Commit**

```bash
git add scripts/read_uc_term_last_row.py
git commit -m "feat: add python uc term last row reader"
```

---

### Task 5: add_uc_term_rows.py

**Files:**
- Create: `scripts/add_uc_term_rows.py`
- Create: `tests/test_add_uc_term_rows.py`

- [ ] **Step 1: Write the failing test**

```python
# tests/test_add_uc_term_rows.py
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
```

- [ ] **Step 2: Run test to verify it fails**

Run:

```powershell
py -3.12 -m pytest tests/test_add_uc_term_rows.py -v
```

Expected: FAIL because `scripts/add_uc_term_rows.py` does not exist yet.

- [ ] **Step 3: Write the script**

```python
# scripts/add_uc_term_rows.py
import argparse
import json
import sys
from pathlib import Path

from openpyxl import load_workbook


OVERRIDE_COLUMNS = {"Serial Number", "termName", "xPath"}


def find_last_data_row(sheet):
    for row_number in range(sheet.max_row, 1, -1):
        values = [cell.value for cell in sheet[row_number]]
        if any(value is not None for value in values):
            return row_number, values
    return None, None


def add_uc_term_rows(file_path, new_rows):
    workbook = load_workbook(file_path)
    sheet = workbook.active
    headers = [cell.value for cell in sheet[1]]
    header_index = {header: index for index, header in enumerate(headers)}

    last_row_number, last_values = find_last_data_row(sheet)
    if last_row_number is None:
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


def main():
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
```

- [ ] **Step 4: Run test to verify it passes**

Run:

```powershell
py -3.12 -m pytest tests/test_add_uc_term_rows.py -v
```

Expected: test passes.

- [ ] **Step 5: Commit**

```bash
git add scripts/add_uc_term_rows.py tests/test_add_uc_term_rows.py
git commit -m "feat: add python uc term row appender"
```

---

### Task 6: add_rule_row.py

**Files:**
- Create: `scripts/add_rule_row.py`
- Create: `tests/test_add_rule_row.py`

- [ ] **Step 1: Write the failing test**

```python
# tests/test_add_rule_row.py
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
```

- [ ] **Step 2: Run test to verify it fails**

Run:

```powershell
py -3.12 -m pytest tests/test_add_rule_row.py -v
```

Expected: FAIL because `scripts/add_rule_row.py` does not exist yet.

- [ ] **Step 3: Write the script**

```python
# scripts/add_rule_row.py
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


def add_rule_row(file_path, new_row):
    workbook = load_workbook(file_path)
    sheet = workbook.active
    headers = [cell.value for cell in sheet[1]]
    last_values = find_last_data_row(sheet)
    if last_values is None:
        raise ValueError("No existing data rows. Add a seed row first.")

    row_data = dict(zip(headers, last_values))
    row_data["Input Terms"] = new_row["Input Terms"]
    row_data["Logic"] = new_row["Logic"]
    sheet.append([row_data.get(header) for header in headers])
    workbook.save(file_path)
    return 1


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--file-path", required=True)
    parser.add_argument("--new-row-json", required=True)
    args = parser.parse_args()

    file_path = Path(args.file_path)
    if not file_path.exists():
        print(json.dumps({"error": True, "message": f"File not found: {file_path}"}), file=sys.stderr)
        return 1

    try:
        new_row = json.loads(args.new_row_json)
        added = add_rule_row(file_path, new_row)
    except Exception as error:
        print(json.dumps({"error": True, "message": str(error)}), file=sys.stderr)
        return 1

    print(json.dumps({"added": added, "filePath": str(file_path)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
```

- [ ] **Step 4: Run test to verify it passes**

Run:

```powershell
py -3.12 -m pytest tests/test_add_rule_row.py -v
```

Expected: test passes.

- [ ] **Step 5: Commit**

```bash
git add scripts/add_rule_row.py tests/test_add_rule_row.py
git commit -m "feat: add python rule row appender"
```

---

### Task 7: read_confluence_page.py

**Files:**
- Create: `scripts/read_confluence_page.py`

- [ ] **Step 1: Write the script**

```python
# scripts/read_confluence_page.py
import argparse
import json
import os
import sys

import requests
from bs4 import BeautifulSoup


def normalize_header(value):
    return " ".join(value.split()).replace(" ", "_")


def parse_requirement_rows(html):
    soup = BeautifulSoup(html, "html.parser")
    for table in soup.find_all("table"):
        first_row = table.find("tr")
        if first_row is None:
            continue
        header_cells = first_row.find_all(["th", "td"])
        raw_headers = [cell.get_text(" ", strip=True) for cell in header_cells]
        if "Business Logic Step" not in raw_headers:
            continue

        headers = [normalize_header(header) for header in raw_headers]
        rows = []
        for row in table.find_all("tr")[1:]:
            cells = row.find_all("td")
            values = [cell.get_text(" ", strip=True) for cell in cells]
            if not values:
                continue
            rows.append(dict(zip(headers, values)))
        return rows

    raise ValueError('No table with "Business Logic Step" column header found.')


def read_confluence_page(page_id, base_url):
    username = os.environ.get("CONFLUENCE_USERNAME")
    password = os.environ.get("CONFLUENCE_PASSWORD")
    if not username or not password:
        raise ValueError("Environment variables CONFLUENCE_USERNAME and CONFLUENCE_PASSWORD must be set.")

    url = f"{base_url.rstrip('/')}/rest/api/content/{page_id}"
    response = requests.get(
        url,
        params={"expand": "body.storage"},
        auth=(username, password),
        headers={"Accept": "application/json"},
        timeout=30,
    )
    response.raise_for_status()
    payload = response.json()
    html = payload["body"]["storage"]["value"]
    return parse_requirement_rows(html)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--page-id", required=True)
    parser.add_argument("--base-url", required=True)
    args = parser.parse_args()

    try:
        rows = read_confluence_page(args.page_id, args.base_url)
    except requests.HTTPError as error:
        status = error.response.status_code if error.response is not None else None
        print(json.dumps({"error": True, "statusCode": status, "message": str(error)}), file=sys.stderr)
        return 1
    except Exception as error:
        print(json.dumps({"error": True, "message": str(error)}), file=sys.stderr)
        return 1

    print(json.dumps(rows, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
```

- [ ] **Step 2: Verify script reports missing credentials cleanly**

Run:

```powershell
py -3.12 scripts/read_confluence_page.py --page-id test --base-url http://test
```

Expected: non-zero exit with JSON error explaining that
`CONFLUENCE_USERNAME` and `CONFLUENCE_PASSWORD` must be set.

- [ ] **Step 3: Commit**

```bash
git add scripts/read_confluence_page.py
git commit -m "feat: add python confluence requirement table reader"
```

---

### Task 8: reference.md

**Files:**
- Create: `.cursor/skills/ba-requirement-mapping/reference.md`

- [ ] **Step 1: Write the reference document**

```markdown
# BA Requirement Mapping - Reference

## Confluence Table Columns

| Column | Key | Description |
|--------|-----|-------------|
| System | Filter key | The system name, such as SystemA |
| ISDA Product | Filter key | The ISDA product type, such as CDS |
| UC Product Schema Mapping | Informational | UC product schema mapping info |
| Business Logic Step | Process | Plain-text business logic with programming structure |
| Term/rule | Process | xPath(s), pipe-delimited if multiple |

## Term Naming Convention

1. Extract the last path segment after the final `/`.
2. If the segment contains `:`, take the part after the last `:`.
3. If no `:`, use the full segment.
4. Prefix with `Trade_`.

| xPath | termName |
|-------|----------|
| `/*/*:notionalAmount` | `Trade_notionalAmount` |
| `/*/*:abc` | `Trade_abc` |
| `/a/b/amount` | `Trade_amount` |

## uc_term.xlsx Columns

Serial Number, termName, Version, Term Description, Data Type, is Mandatory Terms?,
termType, inputTermContext, outputTermContext, context, dataDomain, dataSource,
termKey, Component, DTCC, xPath

**New row rule:** Copy all from previous row except Serial Number, termName, and
xPath. Serial Number increments by 1.

## rule.xlsx Columns

Rule Set, Rule Name, OutputTerm, Template, Confirm, Input Terms, Logic,
Transformation Library, Formatting, Action Type (Applicable), Baseline, v1.0

**New row rule:** Copy all from previous row except Input Terms and Logic.

## Business Logic to Pseudo Code Conversion

[PLACEHOLDER: Examples to be provided by user]
```

- [ ] **Step 2: Commit**

```bash
git add .cursor/skills/ba-requirement-mapping/reference.md
git commit -m "docs: add ba requirement mapping python reference"
```

---

### Task 9: SKILL.md

**Files:**
- Create: `.cursor/skills/ba-requirement-mapping/SKILL.md`

- [ ] **Step 1: Write the skill file**

```markdown
---
name: ba-requirement-mapping
description: >-
  Automate BA requirement mapping from Confluence to Excel. Use when the user
  asks to map xPaths from a Confluence change page to UC terms and rules, process
  ISDA product requirements, update uc_term.xlsx or rule.xlsx, or mentions
  Confluence requirement tables with Business Logic Steps and Term/Rule xPaths.
---

# BA Requirement Mapping

Automates the BA workflow: read a Confluence requirement table, map xPaths to UC
terms in `uc_term.xlsx`, and create rule entries in `rule.xlsx` with
LLM-interpreted pseudo code. Processes one `(System, ISDA Product)` pair per run.

## Prerequisites Check

Before starting, verify all prerequisites and stop if any fails:

1. Python 3.12 is available.
2. Dependencies are installed:
   ```bash
   py -3.12 -m pip install -r requirements.txt
   ```
3. Environment variables `CONFLUENCE_USERNAME` and `CONFLUENCE_PASSWORD` are set.
4. `uc/uc_term.xlsx` and `rule/rule.xlsx` exist and each has at least one data row.

## Workflow

### Phase 1: Collect Data

1. Ask user for Confluence Page ID, System name, ISDA Product name, and
   Confluence Base URL.
2. Run:
   ```bash
   py -3.12 scripts/read_confluence_page.py --page-id "<id>" --base-url "<url>"
   ```
3. Parse JSON output and filter rows where System and ISDA Product match.
4. CHECKPOINT: Present filtered rows and wait for user confirmation.

### Phase 2: xPath Lookup and uc_term.xlsx Update

5. Split `Term_Rule` by `|`, deduplicate xPaths.
6. For each xPath, run:
   ```bash
   py -3.12 scripts/search_uc_term.py --xpath "<xpath>" --file-path "uc/uc_term.xlsx"
   ```
7. Present new xPaths and derived termNames. Wait for approval.
8. On approval, run:
   ```bash
   py -3.12 scripts/add_uc_term_rows.py --file-path "uc/uc_term.xlsx" --new-rows-json '<json>'
   ```

### Phase 3: rule.xlsx Update

9. Convert each Business Logic Step into pseudo code using `reference.md`.
10. Collect input terms for the row's xPaths.
11. Present each proposed rule row. Wait for approval.
12. On approval, run:
    ```bash
    py -3.12 scripts/add_rule_row.py --file-path "rule/rule.xlsx" --new-row-json '<json>'
    ```

### Phase 4: Summary

13. Present final summary with rows added and warnings.

## Important Rules

- Process exactly one `(System, ISDA Product)` pair per run.
- Never write without user approval.
- Use exact xPath matching.
- Deduplicate xPaths before lookup.
- Skip xPaths that already exist in `uc_term.xlsx`.
```

- [ ] **Step 2: Verify skill is discoverable**

Run:

```powershell
Get-ChildItem .cursor/skills/ba-requirement-mapping
```

Expected: `SKILL.md` and `reference.md` both present.

- [ ] **Step 3: Commit**

```bash
git add .cursor/skills/ba-requirement-mapping/SKILL.md
git commit -m "feat: add python ba requirement mapping skill"
```

---

### Task 10: End-to-End Dry Run Verification

**Files:** None

- [ ] **Step 1: Run sample data generator**

```powershell
py -3.12 tests/create_sample_data.py
```

Expected: sample workbooks are created.

- [ ] **Step 2: Run all tests**

```powershell
py -3.12 -m pytest tests/test_search_uc_term.py tests/test_add_uc_term_rows.py tests/test_add_rule_row.py -v
```

Expected: all tests pass.

- [ ] **Step 3: Verify script CLIs load**

```powershell
py -3.12 scripts/read_uc_term_last_row.py --file-path tests/sample_uc_term.xlsx
py -3.12 scripts/search_uc_term.py --xpath "/*/*:currency" --file-path tests/sample_uc_term.xlsx
```

Expected: valid JSON output from both commands.

- [ ] **Step 4: Verify project structure**

```powershell
Get-ChildItem -Recurse -Name | Sort-Object
```

Expected output includes:

```text
.cursor/skills/ba-requirement-mapping/SKILL.md
.cursor/skills/ba-requirement-mapping/reference.md
requirements.txt
scripts/add_rule_row.py
scripts/add_uc_term_rows.py
scripts/read_confluence_page.py
scripts/read_uc_term_last_row.py
scripts/search_uc_term.py
tests/create_sample_data.py
tests/test_add_rule_row.py
tests/test_add_uc_term_rows.py
tests/test_search_uc_term.py
```

- [ ] **Step 5: Final commit**

```bash
git add -A
git commit -m "chore: complete python ba requirement mapping skill implementation"
```
