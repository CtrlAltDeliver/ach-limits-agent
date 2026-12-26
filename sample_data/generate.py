"""Invent four customers whose files look nothing alike, and write down the right answers.

    python sample_data/generate.py

expected.json comes from the transactions generated here, not from the agent, and works the limits out on
its own (in whole cents) so that a mistake in compute.py cannot hide.
"""
import csv
import json
import random
from calendar import monthrange
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from PIL import Image, ImageDraw, ImageFilter, ImageFont
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

HERE = Path(__file__).parent
NAMES = ["Alder Cafe", "Birch Dental", "Cedar Motors", "Dune Bakery", "Elm Grocers", "Fern Clinic", "Grove Hotel",
         "Hazel Books", "Iris Florist", "Juniper Gym", "Kelp Sushi", "Larch Vet", "Maple School", "Nettle Spa"]
OTHER = [("PAYROLL RUN", "out", 180000, 420000), ("MONTHLY ACCOUNT FEE", "out", 1500, 4500),
         ("OFFICE RENT", "out", 250000, 250000), ("TRANSFER FROM SAVINGS", "in", 300000, 900000),
         ("RETURNED PAYMENT NSF", "out", 9000, 30000)]


def activity(rng, months, per_month, low, high, refund_share):
    """(day, 'debit' or 'credit', cents), with an autopay peak on one day each month."""
    rows = []
    for year, m in months:
        last = monthrange(year, m)[1]
        for _ in range(round(per_month * rng.uniform(0.8, 1.25))):
            day = 5 if rng.random() < 0.25 else rng.randint(1, last)
            refund = rng.random() < refund_share
            cents = rng.randint(low, high)
            rows.append((date(year, m, day), "credit" if refund else "debit", cents // 3 if refund else cents))
    return sorted(rows, key=lambda r: r[0])


def answers(rows):
    out = {}
    for d in ("debit", "credit"):
        months, days, amounts = defaultdict(int), defaultdict(int), []
        for day, direction, cents in rows:
            if direction == d:
                months[day.year, day.month] += cents
                days[day] += cents
                amounts.append(cents)

        def plus_ten(cents, over=1):  # 10% extra, rounded up to a whole dollar
            return str(-(-cents * 110 // (over * 10000)))
        out |= {f"{d} Monthly volume": plus_ten(max(months.values())),
                f"{d} Average transaction": plus_ten(sum(amounts), len(amounts)),
                f"{d} Maximum transaction": plus_ten(max(amounts)),
                f"{d} Maximum daily volume": plus_ten(max(days.values()))}
    return out


def finish(folder, rows, factors, pdf=False):
    """Save the answers, and an application filled in with the customer's own guesses."""
    limits = answers(rows)
    (folder / "expected.json").write_text(json.dumps({"transactions": len(rows), "limits": limits}, indent=1))
    table = []
    for i, m in enumerate(["Monthly volume", "Average transaction", "Maximum transaction", "Maximum daily volume"]):
        table.append([m, *(max(5, int(round(int(limits[f"{d} {m}"]) * factors[i][j], -1 if j else -2)))
                           for j, d in enumerate(("debit", "credit")))])
    if pdf:
        c = canvas.Canvas(str(folder / "application.pdf"), pagesize=letter, invariant=1)
        c.setFont("Helvetica-Bold", 14)
        c.drawString(50, 740, "ACH processing application: requested limits")
        c.setFont("Helvetica", 11)
        for y, row in zip(range(700, 500, -26), [["", "Debit (AR)", "Credit (AP)"], *table]):
            for x, v in zip((50, 260, 400), row):
                c.drawString(x, y, v if isinstance(v, str) else f"${v:,}")
        c.save()
        return
    with (folder / "application.csv").open("w", newline="") as f:
        csv.writer(f).writerows([["limit", "debit", "credit"], *table])


def folder_for(n):
    folder = HERE / f"customer_{n:02d}"
    folder.mkdir(exist_ok=True)
    return folder


def excel_customer(rng):
    """Two sheets, title rows, day-first text dates on one of them, failed payments and a total line."""
    folder, wb = folder_for(1), Workbook()
    rows = activity(rng, [(2026, m) for m in range(5, 9)], 260, 4000, 95000, 0.06)
    pay, ref, summary = wb.active, wb.create_sheet("Refunds issued"), wb.create_sheet("Summary")
    pay.title = "Payments received"
    pay.append(["Customer 01 receivables export"])
    pay.append([])
    pay.append(["Ref", "Received", "Client", "Status", "Amount"])
    ref.append(["Date", "Client", "Reason", "Refunded"])
    total = 0
    for i, (day, d, cents) in enumerate(rows, 1):
        if d == "debit":
            pay.append([f"R{i:05d}", day.strftime("%d/%m/%Y"), rng.choice(NAMES), "Settled", cents / 100])
            total += cents
            if rng.random() < 0.05:  # a failed attempt, bigger than any real payment
                pay.append([f"R{i:05d}F", day.strftime("%d/%m/%Y"), rng.choice(NAMES), "Declined", 5000])
        else:
            ref.append([datetime(day.year, day.month, day.day), rng.choice(NAMES), "Overcharge", cents / 100])
    pay.append([None, None, None, "TOTAL SETTLED", total / 100])
    summary.append(["Quarter", "Total"])
    summary.append(["All", total / 100])
    wb.save(folder / "receivables.xlsx")
    finish(folder, rows, [(0.6, 1), (1, 1), (1, 0.5), (0.25, 1)])


def csv_customer(rng):
    """A large processor export: month-first dates, one signed amount column, types and statuses in codes."""
    folder = folder_for(2)
    rows = activity(rng, [(2026, m) for m in range(4, 10)], 6500, 1500, 60000, 0.04)
    with (folder / "processor_export.csv").open("w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["txn_id", "posted", "type", "state", "account", "net_amt"])
        for i, (day, d, cents) in enumerate(rows, 1):
            stamp, acct = day.strftime("%m/%d/%Y"), f"****{rng.randint(1000, 9999)}"
            text = f"{cents / 100:,.2f}"
            w.writerow([i, stamp, *(("SALE", "CAPTURED", acct, text) if d == "debit"
                                    else ("RFND", "CAPTURED", acct, f"({text})"))])
            roll = rng.random()
            if roll < 0.02:
                w.writerow([f"{i}-V", stamp, "SALE", "VOIDED", acct, "9,800.00"])
            elif roll < 0.03:
                w.writerow([f"{i}-P", stamp, "PAYOUT", "CAPTURED", "", f"({rng.randint(5000, 20000):,}.00)"])
    finish(folder, rows, [(0.4, 0.4), (1, 1), (0.95, 1), (0.1, 0.3)])


def statement_lines(rng, rows):
    """Bank statement lines, mixed with activity that is nothing to do with customers."""
    lines = [(day, f"ACH {'COLLECTION' if d == 'debit' else 'REFUND TO'} {rng.choice(NAMES).upper()}",
              "in" if d == "debit" else "out", cents) for day, d, cents in rows]
    first = rows[0][0].replace(day=1)
    lines += [(first + timedelta(days=rng.randint(0, 27)), text, flow, rng.randint(low, high))
              for text, flow, low, high in OTHER]
    return sorted(lines, key=lambda x: x[0])


def pdf_customer(rng):
    """Monthly bank statements, where the bank's 'credits' are this customer's collections."""
    folder, everything = folder_for(3), []
    for m in (6, 7, 8):
        rows = activity(rng, [(2026, m)], 30, 8000, 140000, 0.12)
        everything += rows
        lines = statement_lines(rng, rows)
        c = canvas.Canvas(str(folder / f"statement_2026-{m:02d}.pdf"), pagesize=letter, invariant=1)
        y = 0
        for i, (day, text, flow, cents) in enumerate(lines):
            if y < 70:
                if i:
                    c.showPage()
                c.setFont("Helvetica-Bold", 13)
                c.drawString(50, 740, "Northbank Business Chequing")
                c.setFont("Helvetica", 9)
                c.drawString(50, 724, f"Statement period: {date(2026, m, 1):%b %d, %Y} to "
                                      f"{date(2026, m, monthrange(2026, m)[1]):%b %d, %Y}")
                for x, h in ((50, "Date"), (110, "Description"), (430, "Debits"), (530, "Credits")):
                    c.drawString(x, 700, h)
                y = 684
            c.drawString(50, y, day.strftime("%b %d"))
            c.drawString(110, y, text)
            c.drawRightString(560 if flow == "in" else 460, y, f"{cents / 100:,.2f}")
            y -= 14
        for flow, label in (("in", "Total credits"), ("out", "Total debits")):
            c.drawString(110, y - 6, label)
            c.drawRightString(560 if flow == "in" else 460, y - 6,
                              f"{sum(x[3] for x in lines if x[2] == flow) / 100:,.2f}")
            y -= 14
        c.save()
    finish(folder, everything, [(0.5, 1), (1, 1), (1, 1), (0.5, 0.6)], pdf=True)


def scan_customer(rng):
    """Slightly crooked, speckled scans."""
    folder, everything = folder_for(4), []
    font, bold = ImageFont.load_default(22), ImageFont.load_default(30)
    for m in (7, 8, 9):
        rows = activity(rng, [(2026, m)], 16, 5000, 80000, 0.15)
        everything += rows
        lines = statement_lines(rng, rows)
        img = Image.new("L", (1240, 200 + 34 * (len(lines) + 4)), 250)
        d = ImageDraw.Draw(img)
        d.text((80, 50), "Prairie Credit Union", font=bold, fill=30)
        d.text((80, 95), f"Account activity, {date(2026, m, 1):%B %Y}", font=font, fill=40)
        for x, h in ((80, "Date"), (220, "Details"), (820, "Paid out"), (1030, "Paid in")):
            d.text((x, 145), h, font=font, fill=30)
        y = 185
        for day, text, flow, cents in lines:
            d.text((80, y), day.strftime("%d %b"), font=font, fill=50)
            d.text((220, y), text, font=font, fill=50)
            d.text((1130 if flow == "in" else 920, y), f"{cents / 100:,.2f}", font=font, fill=50, anchor="ra")
            y += 34
        y += 12
        d.text((220, y), "Totals for the month", font=font, fill=30)
        for flow, x in (("out", 920), ("in", 1130)):
            d.text((x, y), f"{sum(l[3] for l in lines if l[2] == flow) / 100:,.2f}", font=font, fill=30, anchor="ra")
        for _ in range(2500):
            d.point((rng.randrange(img.width), rng.randrange(img.height)), fill=rng.randint(90, 200))
        img = img.rotate(rng.uniform(-0.8, 0.8), fillcolor=250, resample=Image.BICUBIC).filter(ImageFilter.GaussianBlur(0.6))
        img.save(folder / f"scan_2026-{m:02d}.png")
    finish(folder, everything, [(1.2, 1.2), (1.05, 1.05), (1.3, 1.3), (1.4, 1.4)])


if __name__ == "__main__":
    for i, make in enumerate((excel_customer, csv_customer, pdf_customer, scan_customer), 1):
        make(random.Random(i))
    print("Wrote 4 invented customers.")
