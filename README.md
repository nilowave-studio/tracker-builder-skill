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

**What it does:** you describe a tracker in plain English, Claude builds the Excel file for you.

## Install

**On claude.ai (checked on the live site, Free plan works):**
1. Open the [latest release](https://github.com/nilowave-studio/tracker-builder-skill/releases/latest) and download `tracker-builder-v1.0.0.zip`. Do not unzip it.
2. Go to claude.ai, open **Plugins** in the left sidebar, tap **Add**, then **Upload plugin**.
3. Choose the zip and tap **Upload**. You will see "Tracker builder is added and ready to use". There is no separate switch to turn on.
4. Make sure **Settings > Capabilities > Create and edit files** is on (it is by default).
5. Start a new chat and ask for a tracker, for example: "Build me a tracker for my freelance invoices."

On a phone, use claude.ai in your phone browser (desktop site view if the Plugins menu is hidden). The steps above were tested in a desktop browser, not in the Claude mobile app.

**Claude Code (optional):** copy the `tracker-builder` folder into `~/.claude/skills/`.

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
