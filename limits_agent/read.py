"""Turn a customer's files into transactions, and check what Claude read."""
import csv
import hashlib
import io
import json
import random
import re
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook

from .claude import APPLICATION_SYSTEM, LAYOUT_SYSTEM, MODEL, PAGES_SYSTEM
from .compute import CREDIT, DEBIT, MEASURES, NAMES, Reading, Txn, money

TABLES = {".csv", ".tsv", ".xlsx", ".xlsm"}
PAGES = {".pdf": "application/pdf", ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
         ".webp": "image/webp"}
PAGES_PER_CALL = 8
APPLICATION = "application"


# --- plain parsing ---------------------------------------------------------------------------------

def parse_amount(value, decimal_separator="."):
    """'$1,234.50', '(40.00)', '40.00-' and 40 all work. Returns a signed Decimal, or None if blank."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float, Decimal)):
        return Decimal(str(value)).quantize(Decimal("0.01"))
    text = str(value).strip()
    if not text:
        return None
    negative = text.startswith("(") and text.endswith(")") or text.startswith("-") or text.endswith("-")
    digits = re.sub(r"[^\d.,]", "", text)
    if decimal_separator == ",":
        digits = digits.replace(".", "").replace(",", ".")
    try:
        amount = Decimal(digits.replace(",", ""))
    except InvalidOperation:
        raise ValueError(f"not an amount: {text!r}") from None
    return -amount if negative else amount


def parse_day(value, fmt=None):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    return datetime.strptime(text, fmt).date() if fmt else date.fromisoformat(text[:10])


def load_sheets(path):
    if path.suffix.lower() in (".csv", ".tsv"):
        raw = path.read_bytes()
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("cp1252")
        if path.suffix.lower() == ".tsv":
            delimiter = "\t"
        else:
            delimiter = max(",;\t|", key="\n".join(text.splitlines()[:50]).count)
        return {"data": list(csv.reader(io.StringIO(text), delimiter=delimiter))}
    book = load_workbook(path, read_only=True, data_only=True)
    return {ws.title: [list(r) for r in ws.iter_rows(values_only=True)] for ws in book.worksheets}


def sample(rows):
    """Enough of a sheet to understand it: the top, the bottom, some of the middle, and the repeated values."""
    middle = sorted(random.Random(0).sample(range(20, len(rows) - 5), 20)) if len(rows) > 60 else range(20, len(rows))
    shown = [*range(min(20, len(rows))), *middle, *range(max(20, len(rows) - 5), len(rows))]
    counts, examples = {}, []
    for c in range(max(map(len, rows), default=0)):
        seen = Counter(str(r[c]).strip() for r in rows if c < len(r) and r[c] not in (None, ""))
        repeated = {v: n for v, n in seen.items() if n > 1}
        if repeated and len(seen) <= 60:
            counts[f"column {c + 1}"] = dict(seen)
            if len(seen) <= 15:  # one example row of each type and status, however rare
                first = {}
                for i, r in enumerate(rows):
                    if c < len(r) and r[c] not in (None, ""):
                        first.setdefault(str(r[c]).strip(), i)
                examples += first.values()
    return {"total_rows": len(rows), "rows": {i + 1: rows[i] for i in sorted({*shown, *examples})}, "value_counts": counts}


# --- Excel and CSV: Claude describes the layout, code reads every row ----------------------------------

def apply_layout(name, sheets, layout):
    reading = Reading(name, "Claude described the layout, code read every row")
    reading.notes += layout["notes"]
    described = {s["sheet"]: s for s in layout["sheets"]}
    out = defaultdict(lambda: [0, Decimal(0), ""])
    bad = []
    for title, rows in sheets.items():
        s = described.get(title)
        if s is None:
            reading.problems.append(f"sheet '{title}' was not described, so it was not read")
            continue
        if not s["use"]:
            reading.notes.append(f"sheet '{title}' was not used")
            continue

        def cell(row, col):
            return row[col - 1] if col and col <= len(row) else None

        def text(row, col):
            value = cell(row, col)
            return "" if value is None else str(value).strip()

        debits, credits = set(s["debit_values"]), set(s["credit_values"])
        for number, row in enumerate(rows[s["first_row"] - 1:], s["first_row"]):
            if all(v in (None, "") for v in row):
                continue
            try:
                if s["direction_from"] == "two_columns":
                    pair = [(DEBIT, parse_amount(cell(row, s["debit_column"]), s["decimal_separator"])),
                            (CREDIT, parse_amount(cell(row, s["credit_column"]), s["decimal_separator"]))]
                    entries = [(d, a) for d, a in pair if a]
                else:
                    entries = [(None, parse_amount(cell(row, s["amount_column"]), s["decimal_separator"]))]
                    entries = [(d, a) for d, a in entries if a]
                if not entries:
                    raise ValueError("no amount")
                day = parse_day(cell(row, s["date_column"]), s["date_format"])
            except (ValueError, TypeError) as e:
                bad.append(f"{title} row {number} ({e})")
                continue
            reason = next((x["reason"] for x in s["exclude"] if text(row, x["column"]) in x["values"]), None)
            for direction, amount in entries:
                if reason is None and direction is None:
                    way = s["direction_from"]
                    if way == "sign":
                        other = {DEBIT: CREDIT, CREDIT: DEBIT}[s["positive_is"]]
                        direction = s["positive_is"] if amount > 0 else other
                    elif way == "values":
                        value = text(row, s["direction_column"])
                        direction = DEBIT if value in debits else CREDIT if value in credits else None
                        if direction is None:
                            bad.append(f"{title} row {number} (unknown type {value!r})")
                            continue
                    else:
                        direction = DEBIT if way == "all_debit" else CREDIT
                if reason is not None:
                    entry = out[reason]
                    entry[0] += 1
                    entry[1] += abs(amount)
                    entry[2] = entry[2] or f"{title} row {number}"
                else:
                    reading.txns.append(Txn(day, abs(amount), direction, f"{name}, {title} row {number}"))
    reading.left_out += [(name, reason, n, total, example) for reason, (n, total, example) in out.items()]
    if bad:
        reading.left_out.append((name, "Could not be read", len(bad), None, "; ".join(bad[:3])))
        # A total line at the bottom is normal. More than that means the layout is wrong or rows are damaged.
        (reading.problems if len(bad) > 2 else reading.notes).append(
            f"{len(bad)} row(s) could not be read as transactions: {'; '.join(bad[:3])}")
    return reading


# --- PDFs and scans: Claude transcribes, code checks the printed totals ----------------------------------

def split_pages(path):
    media_type = PAGES[path.suffix.lower()]
    if media_type != "application/pdf":
        return [(path.read_bytes(), media_type)]
    from pypdf import PdfReader, PdfWriter
    pages, parts = PdfReader(path).pages, []
    for start in range(0, len(pages), PAGES_PER_CALL):
        writer, buffer = PdfWriter(), io.BytesIO()
        for page in pages[start:start + PAGES_PER_CALL]:
            writer.add_page(page)
        writer.write(buffer)
        parts.append((buffer.getvalue(), media_type))
    return parts


def apply_pages(name, answers):
    reading = Reading(name, "Claude transcribed it")
    flows, others = {"in": Decimal(0), "out": Decimal(0)}, []
    for answer in answers:
        for line in answer["transactions"]:
            try:
                amount, day = abs(parse_amount(line["amount"])), date.fromisoformat(line["date"])
            except (ValueError, TypeError):
                reading.problems.append(f"line could not be read: {line['date']} {line['description']} {line['amount']}")
                continue
            flows[line["flow"]] += amount
            if line["kind"] == "other":
                others.append((amount, line["description"]))
            else:
                reading.txns.append(Txn(day, amount, line["kind"], f"{name}, {line['description']}"))
        reading.problems += [f"unclear: {u}" for u in answer["unclear"]]
    if others:
        reading.left_out.append((name, "Not a customer payment or refund", len(others), sum(a for a, _ in others),
                                 "; ".join(dict.fromkeys(d for _, d in others))[:200]))
    printed = [t for a in answers for t in a["printed_totals"]]
    for flow, key in (("in", "money_in"), ("out", "money_out")):
        values = [abs(parse_amount(t[key])) for t in printed if t[key]]
        if not values:
            reading.problems.append(f"no printed total for money {flow}, so the transcription could not be checked")
        elif sum(values) != flows[flow]:
            reading.problems.append(f"money {flow} adds up to {money(flows[flow])} but the statement "
                                    f"prints {money(sum(values))}")
        else:
            reading.how += f"; money {flow} matches the printed {money(sum(values))}"
    return reading


# --- one customer folder ------------------------------------------------------------------------------

def remembered(path, saved, prompt, ask):
    """Claude's answer for one file. It is saved, so a rerun is free and a person can inspect it."""
    key = hashlib.sha256(path.read_bytes() + (MODEL + prompt).encode()).hexdigest()
    store = saved / f"{path.name}.json"
    known = json.loads(store.read_text()) if store.exists() else {}
    if known.get("key") != key:
        known = {"key": key, "answer": ask()}
        saved.mkdir(parents=True, exist_ok=True)
        store.write_text(json.dumps(known, indent=1))
    return known["answer"]


def read_file(path, claude, saved):
    if path.suffix.lower() in TABLES:
        sheets = load_sheets(path)
        samples = {"file": path.name, "sheets": {t: sample(r) for t, r in sheets.items()}}
        return apply_layout(path.name, sheets, remembered(path, saved, LAYOUT_SYSTEM, lambda: claude.layout(samples)))
    return apply_pages(path.name, remembered(path, saved, PAGES_SYSTEM,
                                             lambda: [claude.pages(*part) for part in split_pages(path)]))


def read_customer(folder, claude, saved):
    readings = []
    for path in sorted(Path(folder).iterdir()):
        if path.stem.lower() == APPLICATION or path.name.startswith((".", "~$")) or path.is_dir() or path.suffix == ".json":
            continue
        if path.suffix.lower() in TABLES or path.suffix.lower() in PAGES:
            readings.append(read_file(path, claude, saved))
        else:
            readings.append(Reading(path.name, "Not read", problems=["this file type is not supported"]))
    if not readings:
        raise ValueError(f"no customer files in {folder}")
    return readings


def find_application(folder):
    """The customer's application, if there is one: application.csv, .pdf, .png, .jpg or .webp."""
    found = [p for p in sorted(Path(folder).iterdir()) if p.stem.lower() == APPLICATION]
    if len(found) > 1:
        raise ValueError(f"{folder} has more than one application: {', '.join(p.name for p in found)}. Keep one.")
    if found and found[0].suffix.lower() not in {".csv", *PAGES}:
        raise ValueError(f"{found[0]}: an application must be a CSV, a PDF or an image")
    return found[0] if found else None


def read_application(folder, claude, saved):
    """The limits the customer asked for, and a note if they were read by Claude. Optional."""
    path = find_application(folder)
    if path is None:
        return {}, []
    found = {}
    if path.suffix.lower() != ".csv":
        answer = remembered(path, saved, APPLICATION_SYSTEM,
                            lambda: claude.application(path.read_bytes(), PAGES[path.suffix.lower()]))
        for direction in (DEBIT, CREDIT):
            for measure in MEASURES:
                amount = parse_amount(answer[direction][measure.lower().replace(" ", "_")])
                if amount is not None:
                    found[direction, measure] = amount
        return found, [f"{path.name}: Claude read {len(found)} of the 8 limits from it. Check them against the form."]
    with path.open(newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            if row["limit"] not in MEASURES:
                raise ValueError(f"{path}: unknown limit {row['limit']!r}. Use: {', '.join(MEASURES)}")
            for direction in (DEBIT, CREDIT):
                amount = parse_amount(row[direction])
                if amount is not None:
                    found[direction, row["limit"]] = amount
    return found, []


def type_application(folder, ask=input):
    """Ask for the 8 limits and save them as application.csv. Enter skips one."""
    existing = find_application(folder)
    if existing:
        raise ValueError(f"{existing} already exists. Remove it to type the limits instead.")
    print(f"\nLimits on the application for {Path(folder).resolve().name}. Press Enter to skip one.")
    typed = {}
    for direction in (DEBIT, CREDIT):
        for measure in MEASURES:
            while True:
                try:
                    typed[direction, measure] = parse_amount(ask(f"  {NAMES[direction]} {measure.lower()}: $"))
                    break
                except ValueError as e:
                    print(f"  {e}")
    with (Path(folder) / f"{APPLICATION}.csv").open("w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["limit", DEBIT, CREDIT])
        for m in MEASURES:
            w.writerow([m, *("" if typed[d, m] is None else typed[d, m] for d in (DEBIT, CREDIT))])
