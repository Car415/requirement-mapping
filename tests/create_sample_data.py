from openpyxl import Workbook


UC_HEADERS = [
    "Serial Number",
    "termName",
    "Version",
    "Term Description",
    "Data Type",
    "is Mandatory Terms?",
    "termType",
    "inputTermContext",
    "outputTermContext",
    "context",
    "dataDomain",
    "dataSource",
    "termKey",
    "Component",
    "DTCC",
    "xPath",
]

UC_ROWS = [
    [
        1,
        "Trade_notionalAmount",
        "1.0",
        "Notional Amount",
        "Decimal",
        "Y",
        "Input",
        "Trade",
        "Trade",
        "Trade",
        "FpML",
        "DTCC",
        "TRD_001",
        "Trade",
        "Y",
        "/*/*:notionalAmount",
    ],
    [
        2,
        "Trade_currency",
        "1.0",
        "Currency",
        "String",
        "Y",
        "Input",
        "Trade",
        "Trade",
        "Trade",
        "FpML",
        "DTCC",
        "TRD_002",
        "Trade",
        "Y",
        "/*/*:currency",
    ],
]

RULE_HEADERS = [
    "Rule Set",
    "Rule Name",
    "OutputTerm",
    "Template",
    "Confirm",
    "Input Terms",
    "Logic",
    "Transformation Library",
    "Formatting",
    "Action Type (Applicable)",
    "Baseline",
    "v1.0",
]

RULE_ROWS = [
    [
        "RS_001",
        "Rule_001",
        "Trade_output",
        "Default",
        "Y",
        "Trade_notionalAmount",
        "IF Trade_notionalAmount > 0 THEN SET flag = true",
        "Standard",
        "None",
        "Map",
        "Y",
        "Y",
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
