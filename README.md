# Tracker Builder: a free Claude skill

Describe what you want to track in plain English. Get a working Excel tracker back: typed columns, dropdowns, formulas, a totals row and clean formatting.

> "Build me a tracker for my freelance invoices and what each client owes me."

Claude designs the columns, runs a small Python script, and hands you an `.xlsx` that works the moment it opens.

## What you get

| Freelance invoice tracker | Home workout log |
| --- | --- |
| ![Invoice tracker](images/invoice-tracker.png) | ![Workout log](images/workout-log.png) |

- Totals row at the top, so it never gets in the way of new rows
- Dropdowns for fixed choices (status, category, platform)
- Formula columns that fill themselves (balance, total reps, days late)
- Date and currency formats, frozen header, filters, print-ready
- Several sheets when you track more than one thing, and right-to-left sheets for Arabic

Open the real files in [`samples/`](samples/) to see how they behave.

## Install

**Claude.ai:** zip the `tracker-builder` folder, then go to Settings > Capabilities > Skills and upload the zip.

**Claude Code:** copy the `tracker-builder` folder into `~/.claude/skills/`.

You also need Python 3 and `openpyxl`:

```
pip install openpyxl
```

## Use

Ask Claude for a tracker in your own words. Say what you track and which numbers you want totals for.

To run the script by hand:

```
python tracker-builder/scripts/build_tracker.py tracker-builder/examples/freelance-invoices.json my-tracker.xlsx
```

The JSON format is documented in [`tracker-builder/SKILL.md`](tracker-builder/SKILL.md).

## More from Nilowave

Ready-made spreadsheets, templates and guides: **https://nilowave.gumroad.com/**

## License

MIT. See [LICENSE](LICENSE).
