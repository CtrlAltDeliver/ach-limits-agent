"""Write the workbook a delivery person reviews, and the draft email that goes with it."""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .compute import CREDIT, DEBIT, NAMES, by_period, month, money

HEAD, HEAD_FONT = PatternFill("solid", fgColor="1F2A44"), Font(bold=True, color="FFFFFF")
RED, AMBER, GREEN = (PatternFill("solid", fgColor=c) for c in ("F4B6B0", "FBE8B0", "D5EBD8"))
RESULT_FILL = {"Too low": RED, "Buffer too small": AMBER, "Far above the data": AMBER, "OK": GREEN}
DOLLARS = '"$"#,##0.00'


def put(ws, row, col, value, **style):
    cell = ws.cell(row, col, value)
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"  # text from a customer file must never run as a formula
    cell.alignment = Alignment(wrap_text=True, vertical="top")
    for key, setting in style.items():
        setattr(cell, key, setting)
    return cell


def table(ws, row, headers, rows, sizes):
    for i, (h, size) in enumerate(zip(headers, sizes), 1):
        put(ws, row, i, h, fill=HEAD, font=HEAD_FONT)
        ws.column_dimensions[get_column_letter(i)].width = size
    for r, values in enumerate(rows, row + 1):
        for i, v in enumerate(values, 1):
            cell = put(ws, r, i, v)
            if not isinstance(v, (str, int, type(None))):
                cell.number_format = DOLLARS
    return row + len(rows) + 1


def write(path, customer, limits, readings, txns, problems, notes):
    wb = Workbook()
    ws = wb.active
    ws.title = "Limits"
    put(ws, 1, 1, f"{customer}: ACH limits", font=Font(bold=True, size=14)).alignment = Alignment()
    status = f"Do not use yet: {len(problems)} thing(s) to resolve, listed below" if problems else "Ready for review"
    put(ws, 2, 1, status, font=Font(bold=True, color="B3261E" if problems else "1B7F3B")).alignment = Alignment()
    end = table(ws, 4, ["Direction", "Limit", "From the data", "Recommended (+10%)", "On the application", "Result",
                        "Where it comes from"],
                [[NAMES[x.direction], x.measure, x.actual, x.recommended, x.requested, x.result, x.basis]
                 for x in limits], [14, 24, 17, 20, 19, 24, 60])
    for r, x in enumerate(limits, 5):
        ws.cell(r, 4).font = Font(bold=True)
        if x.result in RESULT_FILL:
            ws.cell(r, 6).fill = RESULT_FILL[x.result]
    row = end + 1
    for title, items in (("Resolve before using", problems), ("Worth confirming", notes)):
        if items:
            put(ws, row, 1, title, font=Font(bold=True)).alignment = Alignment()
            for item in items:
                row += 1
                put(ws, row, 1, item)
                ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
                ws.row_dimensions[row].height = 15 * (1 + len(item) // 150)
            row += 2
    for label in ("Reviewed by", "Confirmed with customer on"):
        put(ws, row, 1, label, font=Font(bold=True)).alignment = Alignment()
        row += 1
    ws.freeze_panes = "A5"

    ws = wb.create_sheet("Months")
    (debits, dn), (credits, cn) = (by_period(txns, d, month) for d in (DEBIT, CREDIT))
    table(ws, 1, ["Month", "Debit (AR)", "Debit count", "Credit (AP)", "Credit count"],
          [[f"{m:%b %Y}", debits.get(m), dn[m], credits.get(m), cn[m]] for m in sorted({*debits, *credits})],
          [14, 18, 14, 18, 14])

    ws = wb.create_sheet("Files")
    table(ws, 1, ["File", "Transactions used", "How it was read"],
          [[r.file, len(r.txns), r.how] for r in readings], [34, 20, 90])

    ws = wb.create_sheet("Left out")
    table(ws, 1, ["File", "Why", "Rows", "Amount", "Examples"],
          [list(x) for r in readings for x in r.left_out], [34, 44, 10, 18, 80])
    wb.save(path)


def email(customer, limits, problems):
    """A draft for the delivery person. The agent never sends it."""
    wrong = [x for x in limits if x.result in ("Too low", "Buffer too small", "Far above the data")]
    lines = [f"Subject: {customer}: ACH limits ready to review", "", "Hi,", ""]
    if problems:
        lines[0] = f"Subject: {customer}: ACH limits need a closer look"
        lines += ["Please resolve these before using the numbers:", *(f"- {p}" for p in problems), ""]
    if wrong:
        lines += [f"{len(wrong)} of the 8 limits on the application do not match the customer's transactions:"]
        lines += [f"- {NAMES[x.direction]} {x.measure.lower()}: {money(x.requested)} on the application, "
                  f"{money(x.recommended)} recommended ({x.result.lower()})" for x in wrong]
    elif all(x.result == "OK" for x in limits):
        lines += ["The limits on the application match the customer's transactions."]
    else:
        lines += ["Recommended limits:"]
        lines += [f"- {NAMES[x.direction]} {x.measure.lower()}: {money(x.recommended)}" for x in limits]
    lines += ["", "Recommended limits include 10% extra. The attached workbook shows where each number comes from.",
              "Please confirm them with the customer before the application is signed."]
    return "\n".join(lines) + "\n"
