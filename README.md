# ACH limits agent

Reads a merchant's past transactions, in whatever format they send, and works out the 8 limits an ACH application asks for.

I ran payments delivery, and customers kept putting the wrong limits on their applications. Set too low, those limits block real payments after go-live. I explained it in sessions, wrote a guide, and had the vendor explain it again. It did not help, because the answer sat in months of transactions that nobody could work through by hand. At work I built an agent that did it for them. This is a new version written from scratch.

**All data here is invented**, including merchants, customers, amounts and dates.

## The 8 limits

Each is worked out once for debits (AR, money collected from customers) and once for credits (AP, refunds):

| Limit | From the data | Then |
|---|---|---|
| Monthly volume | Total of the highest month | + 10% |
| Average transaction | Total divided by number of transactions | + 10% |
| Maximum transaction | Largest single transaction | + 10% |
| Maximum daily volume | Total of the busiest day | + 10% |

Results are rounded up to a whole dollar.

## What you get

For each customer, in `output/<customer>/`:

- **`limits.xlsx`**: the 8 limits, where each came from, and how it compares with the application. Other sheets show monthly totals, how each file was read, and every kind of row that was left out.
- **`email.txt`**: a draft for the delivery person. It is never sent.
- **`readings/`**: what Claude returned for each file, so you can inspect it.

If something does not add up, the workbook says "Do not use yet" and lists what to resolve.

## How it works

1. **Excel and CSV:** Claude sees a small sample and describes the layout: which column is the date, what marks a refund, which rows failed. Code then reads every row.
2. **PDFs and scans:** Claude transcribes the lines. Code adds them up and compares them with the totals printed on the statement.
3. **Code calculates the limits.** Claude never does the arithmetic.
4. **A person confirms them** with the customer before the application is signed.

It also flags missing months, less than three months of data, the same transactions sent twice, and rows it could not read.

## Setup

```bash
pip install -r requirements.txt
ant auth login   # or set ANTHROPIC_API_KEY, ant CLI: https://platform.claude.com/docs/en/cli-sdks-libraries/cli/quickstart
```

Needs Python 3.10 or later.

## Run it

```bash
python -m limits_agent run sample_data/customer_01
python -m limits_agent check     # all samples, compared with their known answers
```

| Sample | Files | Transactions used | Claude cost |
|---|---|---|---|
| customer_01 | Excel, several sheets | 1,067 | $0.04 |
| customer_02 | CSV export | 40,159 | $0.02 |
| customer_03 | 3 PDF bank statements, PDF application | 95 | $0.17 |
| customer_04 | 3 scans | 52 | $0.11 |

All 32 limits were right when I ran this on 25 December 2026. That is one run on invented files, not a benchmark. Claude's answers are saved, so running an unchanged file again costs nothing. **Ask for Excel or CSV when you can:** the cost stays about the same however many rows there are, while PDFs and scans cost more with every line.

## Your own customers

Put each customer's transaction files in one folder. That is all it needs to work out the limits.

To also compare them with what the customer put on their application, do one of these:

- **Use the form itself:** save it in the folder as `application.pdf` (or `.png`, `.jpg`). Claude reads the 8 limits from it.
- **Type them in:** add `--ask` to the run command.
- **Use a file:** add an `application.csv` like the one in `customer_01`.

Samples of Excel and CSV files, and the whole of every PDF and scan (the application too), are sent to the Claude API. Remove names and account numbers first, and check that you are allowed to share the data. `customers/` and `output/` are ignored by git.

## Limitations

- Past activity only. If the customer expects to grow by more than 10%, raise the numbers.
- Matching printed totals does not prove that each line was sorted correctly into payment, refund or other. Check the "Left out" sheet.
- Password-protected files and old `.xls` files are not supported.

## Tests

```bash
python -m pytest
```
