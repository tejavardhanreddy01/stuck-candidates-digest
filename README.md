# Stuck candidates digest

Turns the weekly Discovered export into ready-to-send plain-text drafts: one per hiring manager, one Unassigned list for the office manager, and one midweek follow-up. Nothing is emailed. You read the drafts and send them yourself.

## Run it

Needs Python 3.9 or newer. Nothing to install.

```
python3 stuck_digest.py data/sample-export.xlsx --as-of 2026-11-30 --out output
```

- First argument: the export, `.csv` or `.xlsx`.
- `--as-of`: the scan date, `YYYY-MM-DD`. Leave it out to use today.
- `--out`: the folder the drafts are written into.

The last line it prints is the reconciliation: every row in the file is accounted for, and the counts add up.

## Good to know

- Dates written with slashes in a `.csv` (like 11/30/2026) are read as month/day/year (US).
- Rules and thresholds are in `DEFINITION.md` and `DECISIONS.md`.

## Check the tool still works

```
python3 -m unittest discover -s tests -v
```

Runs the tool against messy files (blank fields, mixed dates, duplicates, scrambled columns, empty or broken files, 10,000+ rows) and against the sample. Takes about 10 seconds. The last line should say `OK`.
