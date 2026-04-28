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

This skill uses Python 3.12 scripts for Confluence and Excel I/O. It does not use
PowerShell `ImportExcel`.

## Prerequisites Check

Before starting, verify all prerequisites and stop if any fails:

1. **Python 3.12:**
   ```bash
   py -3.12 --version
   ```

2. **Python dependencies:**
   ```bash
   py -3.12 -m pip install -r requirements.txt
   ```

3. **Confluence credentials:** Check environment variables
   `CONFLUENCE_USERNAME` and `CONFLUENCE_PASSWORD` are set.

4. **Excel files exist:** Verify `uc/uc_term.xlsx` and `rule/rule.xlsx` exist
   and each has at least one data row.

## Workflow

### Phase 1: Collect Data

1. Ask user for: **Confluence Page ID**, **System name**, **ISDA Product name**,
   and **Confluence Base URL** such as `https://confluence.example.com`.

2. Run:
   ```bash
   py -3.12 scripts/read_confluence_page.py --page-id "<id>" --base-url "<url>"
   ```

3. Parse the JSON output. Filter rows where System matches and ISDA Product
   matches the user's input using case-insensitive comparison.

4. **CHECKPOINT:** Present filtered rows as a table. Ask:
   > "I found N rows for (System, Product). Here they are: [table]. Proceed?"

   Wait for user confirmation before continuing.

### Phase 2: xPath Lookup and uc_term.xlsx Update

5. For each row, split the `Term_Rule` or `Term/rule` field by `|` to get
   individual xPaths. Trim whitespace. Deduplicate across all rows.

6. For each unique xPath, run:
   ```bash
   py -3.12 scripts/search_uc_term.py --xpath "<xpath>" --file-path "uc/uc_term.xlsx"
   ```
   - If `found: true`, record the `termName` from the result.
   - If `found: false`, derive termName using the naming convention:
     - Take the last segment after the final `/`.
     - If it contains `:`, take the part after the last `:`.
     - Prefix with `Trade_`.
     - Example: `/*/*:notionalAmount` -> `Trade_notionalAmount`.
     - See [reference.md](reference.md) for full naming convention details.

7. **CHECKPOINT:** Present a table of new xPaths and their derived termNames. Ask:
   > "These N xPaths are new. They will be added to uc_term.xlsx with these
   > termNames: [table]. Approve?"

   Wait for user approval. The user may edit termNames before approving.

8. On approval, build the JSON payload as an array of `{termName, xPath}`
   objects and run:
   ```bash
   py -3.12 scripts/add_uc_term_rows.py --file-path "uc/uc_term.xlsx" --new-rows-json '<json>'
   ```

### Phase 3: rule.xlsx Update

9. For each Business Logic Step from the Confluence rows:
   - Read the plain-text business logic.
   - Interpret it into pseudo code using LLM reasoning and the examples in
     [reference.md](reference.md) under "Business Logic to Pseudo Code Conversion".
   - Collect input terms: all termNames for that row's xPaths.

10. **CHECKPOINT:** For each proposed rule row, present:
    > **Business Logic:** [original text]
    > **Pseudo Code:** [interpreted code]
    > **Input Terms:** [comma-separated termNames]
    > Approve this rule entry?

    Wait for user approval per row. The user may edit pseudo code before approving.

11. On approval, build the JSON payload and run:
    ```bash
    py -3.12 scripts/add_rule_row.py --file-path "rule/rule.xlsx" --new-row-json '<json>'
    ```

### Phase 4: Summary

12. **CHECKPOINT:** Present final summary:
    > **Completed.** Added N rows to uc_term.xlsx, M rows to rule.xlsx.
    > [list any warnings or skipped items]

## Error Recovery

| Error | Action |
|-------|--------|
| Auth fails, 401/403 | Tell user to check `CONFLUENCE_USERNAME` and `CONFLUENCE_PASSWORD` |
| Page not found, 404 | Ask user to verify page ID |
| No matching table | Inform user no table with `"Business Logic Step"` header was found |
| No matching rows | Inform user no rows match that System + Product pair |
| Excel file missing | Show expected path and ask user to verify |
| Excel file locked | Ask user to close the file, then retry |
| Python dependency missing | Ask user to run `py -3.12 -m pip install -r requirements.txt` |
| Empty Term_Rule cell | Skip that row and warn user |
| Script returns `error: true` | Display the error message to user and stop |

## Important Rules

- **One pair per run.** Process exactly one `(System, ISDA Product)` combination.
- **Never write without approval.** Always present data and wait for user
  confirmation at every CHECKPOINT before modifying any file.
- **Exact xPath matching.** Use exact string comparison when searching
  `uc_term.xlsx`.
- **Deduplicate.** If the same xPath appears in multiple rows, look it up once.
- **Skip existing.** Do not add an xPath to `uc_term.xlsx` if it already exists.
- **All scripts are in `scripts/` folder** relative to the workspace root.
- **All scripts output JSON.** Parse stdout as structured data.
