"""The 8 limits: 4 measures, each for debits (AR) and credits (AP). Plain arithmetic, no AI."""
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import ROUND_CEILING, Decimal

DEBIT, CREDIT = "debit", "credit"
NAMES = {DEBIT: "Debit (AR)", CREDIT: "Credit (AP)"}
MEASURES = ["Monthly volume", "Average transaction", "Maximum transaction", "Maximum daily volume"]
BUFFER = Decimal("0.10")


@dataclass
class Txn:
    day: date
    amount: Decimal  # always positive
    direction: str
    source: str


@dataclass
class Reading:
    """What one customer file turned into."""
    file: str
    how: str
    txns: list = field(default_factory=list)
    left_out: list = field(default_factory=list)   # (file, reason, rows, amount, example)
    problems: list = field(default_factory=list)   # must be resolved before the limits are used
    notes: list = field(default_factory=list)


@dataclass
class Limit:
    direction: str
    measure: str
    actual: Decimal
    recommended: Decimal
    basis: str
    requested: Decimal | None = None
    result: str = ""


def round_up(value):
    return value.to_integral_value(ROUND_CEILING)


def money(value):
    return f"${value:,.2f}".removesuffix(".00")


def by_period(txns, direction, key):
    totals, counts = defaultdict(Decimal), Counter()
    for t in txns:
        if t.direction == direction:
            totals[key(t.day)] += t.amount
            counts[key(t.day)] += 1
    return totals, counts


def month(day):
    return day.replace(day=1)


def compute(txns, buffer=BUFFER):
    limits = []
    for direction in (DEBIT, CREDIT):
        chosen = [t for t in txns if t.direction == direction]
        if not chosen:
            limits += [Limit(direction, m, Decimal(0), Decimal(0), "No transactions found") for m in MEASURES]
            continue
        months, _ = by_period(chosen, direction, month)
        days, day_counts = by_period(chosen, direction, lambda d: d)
        top_month, top_day = max(months, key=months.get), max(days, key=days.get)
        largest = max(chosen, key=lambda t: t.amount)
        total = sum(t.amount for t in chosen)
        for measure, actual, basis in [
            (MEASURES[0], months[top_month], f"Highest month: {top_month:%B %Y}, of {len(months)}"),
            (MEASURES[1], total / len(chosen), f"{money(total)} over {len(chosen):,} transactions"),
            (MEASURES[2], largest.amount, f"{largest.day:%d %b %Y}, in {largest.source}"),
            (MEASURES[3], days[top_day], f"Busiest day: {top_day:%d %b %Y}, {day_counts[top_day]:,} transactions"),
        ]:
            limits.append(Limit(direction, measure, actual, round_up(actual * (1 + buffer)), basis))
    return limits


def compare(limits, application):
    """Mark each limit against what the customer wrote on the application."""
    for limit in limits:
        limit.requested = application.get((limit.direction, limit.measure))
        if limit.requested is None:
            limit.result = "Not on the application"
        elif limit.recommended == 0:
            limit.result = "No data to check against"
        elif limit.requested < limit.actual:
            limit.result = "Too low"
        elif limit.requested < limit.recommended:
            limit.result = "Buffer too small"
        elif limit.requested > 2 * limit.recommended:
            limit.result = "Far above the data"
        else:
            limit.result = "OK"
    return limits


def review(readings, txns):
    """Reasons a person has to look before these limits go on an application."""
    problems = [f"{r.file}: {p}" for r in readings for p in r.problems]
    notes = [f"{r.file}: {n}" for r in readings for n in r.notes]
    months = {month(t.day) for t in txns}
    if len(months) < 3:
        problems.append(f"Only {len(months)} month(s) of data. Ask the customer for at least 3.")
    elif months:
        first, last = min(months), max(months)
        span = (last.year - first.year) * 12 + last.month - first.month + 1
        if span != len(months):
            problems.append(f"The data covers {len(months)} of the {span} months from {first:%b %Y} to {last:%b %Y}. "
                            "A file may be missing.")
    for direction in (DEBIT, CREDIT):
        if not any(t.direction == direction for t in txns):
            problems.append(f"No {NAMES[direction]} transactions found. Confirm that with the customer.")
    keys = [Counter((t.day, t.amount, t.direction) for t in r.txns) for r in readings]
    for i, a in enumerate(keys):
        for j in range(i + 1, len(keys)):
            smaller = min(a.total(), keys[j].total())
            if smaller and (a & keys[j]).total() > smaller / 2:
                problems.append(f"{readings[i].file} and {readings[j].file} look like the same transactions twice. "
                                "Remove one and run again.")
    return problems, notes
