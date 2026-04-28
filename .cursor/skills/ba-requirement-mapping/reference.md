# BA Requirement Mapping - Reference

## Confluence Table Columns

| Column | Role | Description |
|--------|------|-------------|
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

| xPath | Last Segment | termName |
|-------|--------------|----------|
| `/*/*:notionalAmount` | `*:notionalAmount` -> `notionalAmount` | `Trade_notionalAmount` |
| `/*/*:abc` | `*:abc` -> `abc` | `Trade_abc` |
| `/a/b/amount` | `amount` | `Trade_amount` |
| `/a/b/ns:complex.field` | `ns:complex.field` -> `complex.field` | `Trade_complex.field` |

## uc_term.xlsx Columns

Serial Number, termName, Version, Term Description, Data Type, is Mandatory Terms?,
termType, inputTermContext, outputTermContext, context, dataDomain, dataSource,
termKey, Component, DTCC, xPath

**New row rule:** Copy all from previous row except:

- `Serial Number`: auto-increment, last + 1
- `termName`: derived via naming convention above, then user-approved
- `xPath`: from Confluence Term/rule value

## rule.xlsx Columns

Rule Set, Rule Name, OutputTerm, Template, Confirm, Input Terms, Logic,
Transformation Library, Formatting, Action Type (Applicable), Baseline, v1.0

**New row rule:** Copy all from previous row except:

- `Input Terms`: comma-separated termNames for the row's xPaths
- `Logic`: LLM-generated pseudo code from business logic text

## Business Logic to Pseudo Code Conversion

**[PLACEHOLDER: Examples to be provided by user]**

When examples are provided, they will follow this pattern:

**Input, plain text from Confluence:**
> If notional amount is greater than zero then set the flag to true

**Output, pseudo code for rule.xlsx Logic column:**
> IF Trade_notionalAmount > 0 THEN SET flag = true

The agent should use these examples as few-shot references when interpreting new
business logic steps.

## Script Reference

| Script | Purpose | Key Params |
|--------|---------|------------|
| `read_confluence_page.py` | Fetch and parse Confluence table | `--page-id`, `--base-url` |
| `search_uc_term.py` | Lookup xPath in `uc_term.xlsx` | `--xpath`, `--file-path` |
| `read_uc_term_last_row.py` | Get template row | `--file-path` |
| `add_uc_term_rows.py` | Append rows to `uc_term.xlsx` | `--file-path`, `--new-rows-json` |
| `add_rule_row.py` | Append row to `rule.xlsx` | `--file-path`, `--new-row-json` |

All scripts output JSON to stdout. Error responses have
`{ "error": true, "message": "..." }`.
