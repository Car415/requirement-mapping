# BA Requirement Mapping Skill - Design Spec

## Overview

A Cursor agent skill that automates the Business Analyst workflow for change
projects. The skill reads a Confluence page containing requirement tables, maps
xPaths to UC terms, updates `uc_term.xlsx` with new terms, and creates rule
entries in `rule.xlsx` with LLM-interpreted pseudo code from plain-text business
logic.

**Scope:** One `(System, ISDA Product)` pair per run. Human-in-the-loop at every
write checkpoint.

## Architecture

**Approach:** Cursor Skill (`SKILL.md`) + Python 3.12 scripts for external I/O.

- The **SKILL.md** defines the agent workflow, orchestration logic, naming
  conventions, and approval checkpoints.
- **Python scripts** handle all external I/O: Confluence REST API calls and
  Excel read/write operations.
- The **agent** provides LLM intelligence: filtering rows, deriving term names,
  interpreting business logic into pseudo code, and presenting results for
  human approval.

This replaces the earlier PowerShell + `ImportExcel` approach because the
company environment does not allow installing the PowerShell `ImportExcel`
module. Python third-party packages are allowed, so the design uses Python 3.12
with `openpyxl`, `requests`, and `beautifulsoup4`.

## Project Structure

```text
requirement-skill/
|-- .cursor/
|   `-- skills/
|       `-- ba-requirement-mapping/
|           |-- SKILL.md
|           `-- reference.md
|-- scripts/
|   |-- read_confluence_page.py
|   |-- search_uc_term.py
|   |-- read_uc_term_last_row.py
|   |-- add_uc_term_rows.py
|   `-- add_rule_row.py
|-- uc/
|   `-- uc_term.xlsx
|-- rule/
|   `-- rule.xlsx
|-- tests/
|   |-- create_sample_data.py
|   |-- test_search_uc_term.py
|   |-- test_add_uc_term_rows.py
|   |-- test_add_rule_row.py
|   |-- sample_uc_term.xlsx
|   `-- sample_rule.xlsx
|-- requirements.txt
`-- docs/
    `-- superpowers/
        |-- specs/
        |   `-- 2026-04-24-ba-requirement-mapping-design.md
        `-- plans/
            `-- 2026-04-24-ba-requirement-mapping.md
```

## Python Dependencies

`requirements.txt`:

```text
openpyxl
requests
beautifulsoup4
pytest
```

Responsibilities:

- `openpyxl`: read and write `.xlsx` files while preserving workbook format
  better than CSV-based workflows.
- `requests`: call Confluence REST APIs.
- `beautifulsoup4`: parse Confluence storage HTML and locate the requirement
  table.
- `pytest`: run automated tests for the Python scripts.

## Python Scripts

All scripts write machine-readable JSON to stdout for successful data responses.
Write scripts may also output a short JSON confirmation object. Errors should be
printed as JSON to stderr or stdout consistently, then exit non-zero.

### read_confluence_page.py

- **Input:** `--page-id`, `--base-url`; credentials from environment variables
  `CONFLUENCE_USERNAME` and `CONFLUENCE_PASSWORD`.
- **Output:** JSON array of row objects from the table containing the
  `"Business Logic Step"` column header.
- **Behavior:** Calls `GET /rest/api/content/{id}?expand=body.storage` with
  Basic Auth. Parses the returned storage HTML with BeautifulSoup, identifies
  the correct table by scanning header cells for `"Business Logic Step"`, then
  extracts all data rows.

Example output:

```json
[
  {
    "System": "SystemA",
    "ISDA_Product": "CDS",
    "UC_Product_Schema_Mapping": "...",
    "Business_Logic_Step": "If notional > 0 then set flag",
    "Term_Rule": "/*/*:notionalAmount|/*/*:currency"
  }
]
```

Multiple xPaths in `Term_Rule` are pipe-delimited (`|`).

### search_uc_term.py

- **Input:** `--xpath` (single xPath string), `--file-path` (path to
  `uc_term.xlsx`).
- **Output:** matched row object with `"found": true` and `termName` if found,
  or `{"found": false}` if not.
- **Behavior:** Opens `uc_term.xlsx`, reads the header row, searches the `xPath`
  column for an exact string match, and returns the first matching row.

### read_uc_term_last_row.py

- **Input:** `--file-path` (path to `uc_term.xlsx`).
- **Output:** JSON object containing all column values from the last data row.
- **Behavior:** Reads the last non-empty data row to use as a template for new
  rows. New UC term rows copy all columns except `Serial Number`, `termName`,
  and `xPath`.

### add_uc_term_rows.py

- **Input:** `--file-path`, `--new-rows-json` (JSON array of row objects).
- **Output:** JSON confirmation with the number of rows added.
- **Behavior:** Appends rows to `uc_term.xlsx`. Each new row uses template values
  from the last existing row, with overrides for:
  - `Serial Number`: auto-incremented from the last row.
  - `termName`: provided by the agent after deriving or user editing.
  - `xPath`: copied from the Confluence `Term_Rule` value.

### add_rule_row.py

- **Input:** `--file-path`, `--new-row-json` (single row object).
- **Output:** JSON confirmation that one row was added.
- **Behavior:** Appends one row to `rule.xlsx`. All columns except
  `Input Terms` and `Logic` are copied from the last existing row.

## Agent Workflow

The agent processes one `(System, ISDA Product)` pair per run, following four
phases.

### Phase 1: Collect Data from Confluence

1. Agent asks user for: Confluence Page ID, System name, ISDA Product name, and
   Confluence Base URL.
2. Agent runs:

   ```bash
   python scripts/read_confluence_page.py --page-id "<id>" --base-url "<url>"
   ```

3. Agent filters rows matching the given System + ISDA Product.
4. **CHECKPOINT 1:** Agent presents filtered rows to user:
   `"I found N rows for (System, Product). Here they are: [table]. Proceed?"`

### Phase 2: xPath Lookup and uc_term.xlsx Update

5. For each row, agent splits `Term_Rule` into individual xPaths using `|`.
6. For each unique xPath, agent runs:

   ```bash
   python scripts/search_uc_term.py --xpath "<xpath>" --file-path "uc/uc_term.xlsx"
   ```

   - **Found:** record the existing `termName`.
   - **Not found:** derive `termName` using convention
     `Trade_<last segment of xPath>`.

7. **CHECKPOINT 2:** Agent presents new xPaths and derived termNames:
   `"These N xPaths are new and will be added to uc_term.xlsx: [table]. Approve?"`
8. On approval, agent runs:

   ```bash
   python scripts/add_uc_term_rows.py --file-path "uc/uc_term.xlsx" --new-rows-json '<json>'
   ```

### Phase 3: rule.xlsx Update

9. For each Business Logic Step, agent interprets plain text into pseudo code
   using LLM reasoning and the examples in `reference.md`.
10. Agent maps input terms by collecting all termNames for the row's xPaths.
11. **CHECKPOINT 3:** Agent presents each proposed rule row:
    `"Pseudo code: [code]. Input terms: [terms]. Approve?"`
12. On approval, agent runs:

    ```bash
    python scripts/add_rule_row.py --file-path "rule/rule.xlsx" --new-row-json '<json>'
    ```

### Phase 4: Summary

13. **CHECKPOINT 4:** Agent presents final summary: rows added to
    `uc_term.xlsx`, rows added to `rule.xlsx`, and any warnings.

## Human-in-the-Loop Checkpoints

| # | When | What User Sees | User Action |
|---|------|----------------|-------------|
| 1 | After filtering Confluence rows | Matched rows for the `(System, Product)` pair | Confirm correct rows |
| 2 | After xPath lookup | New xPaths + derived termNames | Approve/edit before `uc_term.xlsx` write |
| 3 | After pseudo code generation | Pseudo code + input terms per rule | Approve/edit before `rule.xlsx` write |
| 4 | After all writes | Final summary of changes | Acknowledge completion |

## Term Naming Convention

Given an xPath, the `termName` is derived as:

1. Extract the last path segment after the final `/`.
2. If the segment contains a colon (`:`), take the part after the last colon.
3. If there is no colon, use the full segment.
4. Prefix with `Trade_`.

| xPath | Last Segment | termName |
|-------|--------------|----------|
| `/*/*:notionalAmount` | `*:notionalAmount` -> `notionalAmount` | `Trade_notionalAmount` |
| `/*/*:abc` | `*:abc` -> `abc` | `Trade_abc` |
| `/a/b/amount` | `amount` | `Trade_amount` |
| `/a/b/ns:complex.field` | `ns:complex.field` -> `complex.field` | `Trade_complex.field` |

## Excel Column Mappings

### uc_term.xlsx Columns

| Column | New Row Behavior |
|--------|------------------|
| Serial Number | Auto-increment: last row + 1 |
| termName | Derived by agent, then user-approved |
| xPath | From Confluence `Term_Rule` value |
| Version | Copy from previous row |
| Term Description | Copy from previous row |
| Data Type | Copy from previous row |
| is Mandatory Terms? | Copy from previous row |
| termType | Copy from previous row |
| inputTermContext | Copy from previous row |
| outputTermContext | Copy from previous row |
| context | Copy from previous row |
| dataDomain | Copy from previous row |
| dataSource | Copy from previous row |
| termKey | Copy from previous row |
| Component | Copy from previous row |
| DTCC | Copy from previous row |

### rule.xlsx Columns

| Column | New Row Behavior |
|--------|------------------|
| Input Terms | Agent-populated comma-separated termNames for the row's xPaths |
| Logic | Agent-populated pseudo code from business logic text |
| Rule Set | Copy from previous row |
| Rule Name | Copy from previous row |
| OutputTerm | Copy from previous row |
| Template | Copy from previous row |
| Confirm | Copy from previous row |
| Transformation Library | Copy from previous row |
| Formatting | Copy from previous row |
| Action Type (Applicable) | Copy from previous row |
| Baseline | Copy from previous row |
| v1.0 | Copy from previous row |

## Error Handling

| Scenario | Handling |
|----------|----------|
| Confluence auth fails, 401/403 | Script exits non-zero with JSON error; agent tells user to check `CONFLUENCE_USERNAME` / `CONFLUENCE_PASSWORD` |
| Page ID not found, 404 | Script returns JSON error; agent asks user to verify page ID |
| No table with `"Business Logic Step"` header | Script returns JSON error; agent informs user and stops |
| No rows match System + ISDA Product | Agent informs user and stops gracefully |
| Excel file not found | Script exits non-zero; agent shows expected path and asks user to verify |
| Excel file locked by another process | Script returns IO error; agent asks user to close the file and retry |
| Python dependency missing | Agent instructs user to run `pip install -r requirements.txt` |
| `uc_term.xlsx` is empty | Agent warns defaults cannot be derived and asks user to add a seed row first |
| `Term_Rule` cell is empty | Agent skips that row and logs a warning |
| Duplicate xPath across rows | Deduplicate, look up once, reuse termName |
| xPath already exists in `uc_term.xlsx` | Skip adding, use existing termName |

## Prerequisites

Checked at skill start before any processing:

- Python 3.12 available.
- Dependencies installed from `requirements.txt`.
- Environment variables `CONFLUENCE_USERNAME` and `CONFLUENCE_PASSWORD` set.
- `uc/uc_term.xlsx` exists and has at least one data row.
- `rule/rule.xlsx` exists and has at least one data row.

## Open Items

- **Pseudo code conversion examples:** User will provide examples of plain-text
  business logic to pseudo code conversion. These will be added to
  `reference.md` and used as few-shot prompt examples in the skill.
