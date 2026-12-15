# Stuck candidates digest

Turns the weekly Discovered export into ready-to-send plain-text drafts: one per hiring manager, one Unassigned list for the office manager, and one midweek follow-up. Nothing is emailed. You read the drafts and send them yourself.

## Run it

Needs Python 3.9 or newer. Nothing to install.

**Demo (the sample file, with a fixed date):**

```
python3 stuck_digest.py data/sample-export.xlsx --as-of 2026-11-30 --out output
```

**Real Monday:** save the new export into the `data` folder, then run this. With no `--as-of`, it uses today's date.

```
python3 stuck_digest.py data/your-export-file.xlsx --out output
```

Replace `your-export-file.xlsx` with the name of the file you exported.

- First argument: the export, `.csv` or `.xlsx`. Put the name in quotes if it has spaces.
- `--as-of`: the scan date, `YYYY-MM-DD`. Leave it out to use today.
- `--out`: the folder the drafts are written into.

The last line it prints is the reconciliation: every row in the file is accounted for, and the counts add up.

## What you get

Everything lands in the `output` folder. Each run replaces the old drafts, so last week's are never mixed in.

- `draft-<manager-name>.txt`: one per hiring manager (for example `draft-dana-wu.txt`). Their list of stuck candidates.
- `draft-unassigned.txt`: for you. Applications with no hiring manager, so you can find the owner.
- `draft-midweek-followup.txt`: a short reminder for each hiring manager, to send midweek. No new scan needed.

**Sending a draft:** copy the text above the line `--- internal check, do not send below this line ---` into your email. Do not send anything below that line.

## Good to know

- Dates written with slashes in a `.csv` (like 11/30/2026) are read as month/day/year (US).
- Rules and thresholds are in `DEFINITION.md` and `DECISIONS.md`.

## Check the tool still works

```
python3 -m unittest discover -s tests -v
```

Runs the tool against messy files (blank fields, mixed dates, duplicates, scrambled columns, empty or broken files, 10,000+ rows) and against the sample. Takes about 10 seconds. The last line should say `OK`.
