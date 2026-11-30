---
name: tracker-builder
description: Builds a working Excel spreadsheet tracker from a plain-English description. Use when someone asks for a tracker, log, budget sheet, tracking spreadsheet, or "a spreadsheet to keep track of X". Produces an .xlsx with sheets, typed columns, dropdowns, formulas, formatting and a totals row.
---

# Tracker Builder

Turn a plain-English request ("I want to track my freelance invoices and what each client owes me") into a real .xlsx file that works the moment it opens.

## How to use

1. Read the request. If it is too vague to design columns (no idea what is being tracked), ask one short question. Otherwise decide and build.
2. Design the tracker as a JSON spec (format below). Think like the person who will use it every day:
   - 5 to 10 columns per sheet. Put the date or ID first.
   - Use a `choice` column for anything with a fixed set of values (status, category, platform).
   - Use `formula` columns for anything calculated (amount x quantity, balance, days late). Never ask the user to type a computed value.
   - Add `summary` entries for columns people want totals of.
   - Use more than one sheet only when there are really two things to track (for example Clients and Invoices).
3. Save the spec to a file and run:
   `python scripts/build_tracker.py spec.json output.xlsx`
   The script needs `openpyxl` (`pip install openpyxl`).
4. The script prints a check report. If it reports a problem, fix the spec and rebuild.
5. Give the user the .xlsx and a 3 to 5 line explanation: what each sheet is for, which columns they fill in (plain), which are automatic (tinted), and where the totals are.

## Spec format

```json
{
  "title": "Freelance Invoice Tracker",
  "currency": "$",
  "sheets": [
    {
      "name": "Invoices",
      "rows": 200,
      "columns": [
        {"name": "Invoice Date", "type": "date"},
        {"name": "Client", "type": "text", "width": 24},
        {"name": "Amount", "type": "currency"},
        {"name": "Paid", "type": "currency"},
        {"name": "Balance", "type": "formula", "formula": "{Amount}-{Paid}", "format": "currency"},
        {"name": "Status", "type": "choice", "choices": ["Draft", "Sent", "Paid", "Overdue"]}
      ],
      "summary": {"Amount": "sum", "Paid": "sum", "Balance": "sum", "Client": "count"},
      "sample": [["2026-01-05", "Acme", 1200, 1200, null, "Paid"]]
    }
  ]
}
```

Column types: `text`, `number`, `currency`, `percent`, `date`, `choice`, `formula`.
Formula columns reference other columns of the same row by name in braces, for example `{Qty}*{Unit Price}`. Any normal Excel function works (`IF`, `TODAY`, `ROUND`). Cells stay blank until the row has data, so empty rows show nothing.
Cross-sheet formulas are not generated; keep each sheet self-contained.
Summary functions: `sum`, `avg`, `count`, `min`, `max`. They ignore filtered-out rows.
`sample` is optional: rows of example data (leave formula positions as null). Omit it for a clean template.

## What the script builds

Title row, a totals row at the top (so it never gets in the way of new rows), Nilowave-styled header (deep ink and gold), frozen panes, filter buttons, dropdowns for choice columns, date and money formats, formulas pre-filled for every row, tinted fill on automatic columns, a small "Made with Nilowave" line at the bottom of the first sheet, and print setup.

## Rules

- Never invent numbers for the user. Sample rows must be clearly fake, and the user can delete them.
- Do not add macros or external links.
- Keep names short and in the user's language. Arabic requests get Arabic column names and a right-to-left sheet (`"rtl": true` on the sheet).

Examples: `examples/freelance-invoices.json`, `examples/home-workout-log.json`.
