"""Build a sample project budget workbook with mistakes planted on purpose.

The planted mistakes are the answer key the tests check against:

  Budget!D6  hard-coded number:   =B6*C6*1.07 (tax rate typed in, not taken from Inputs!B2)
  Budget!D8  typed-over formula:  2400 typed where =B8*C8*(1+Inputs!$B$2) should be
  Budget!D9  inconsistent formula: =B9*B9*(1+Inputs!$B$2) multiplies the wrong column
  Budget!E5  broken reference:    =D5/#REF!
  Budget!E7  error value:          saved result #DIV/0!
  Budget!D11 external link:        ='[1]Rates'!B4 pulls a value from another file

Run:  python make_sample.py   (writes sample_budget.xlsx)
"""

from openpyxl import Workbook

PLANTED = {
    ("hardcoded_number", "Budget", "D6"),
    ("typed_over_formula", "Budget", "D8"),
    ("inconsistent_formula", "Budget", "D9"),
    ("broken_reference", "Budget", "E5"),
    ("error_value", "Budget", "E7"),
    ("external_link", "Budget", "D11"),
}


def build(path="sample_budget.xlsx"):
    wb = Workbook()
    inputs = wb.active
    inputs.title = "Inputs"
    inputs["A1"], inputs["B1"] = "Setting", "Value"
    inputs["A2"], inputs["B2"] = "Sales tax rate", 0.07

    ws = wb.create_sheet("Budget")
    ws.append(["Item", "Quantity", "Unit cost", "Cost with tax", "Share of total"])
    items = [
        ("Survey crew days", 12, 950),
        ("Drone flights", 4, 600),
        ("Lidar processing", 1, 3200),
        ("GIS analyst hours", 80, 45),
        ("Field tablets", 3, 400),
        ("Mapping software", 2, 1200),
        ("Data storage (TB)", 10, 25),
        ("Report printing", 50, 8),
        ("Travel", 6, 150),
    ]
    for i, (name, qty, cost) in enumerate(items, start=2):
        ws.append([name, qty, cost, f"=B{i}*C{i}*(1+Inputs!$B$2)", f"=D{i}/$D$12"])

    ws["D6"] = "=B6*C6*1.07"  # hard-coded tax rate
    ws["D8"] = 2400  # number typed over a formula
    ws["D9"] = "=B9*B9*(1+Inputs!$B$2)"  # wrong column
    ws["E5"] = "=D5/#REF!"  # broken reference
    ws["E7"] = "#DIV/0!"  # saved error result
    ws["A11"], ws["D11"] = "Contingency", "='[1]Rates'!B4"  # link to another workbook
    ws["A12"], ws["D12"] = "Total", "=SUM(D2:D11)"
    wb.save(path)
    return path


if __name__ == "__main__":
    print("Saved", build())
