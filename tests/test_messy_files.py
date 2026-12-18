"""Messy-file tests for stuck_digest.py.

Run from the project folder:   python3 -m unittest discover -s tests -v
Needs nothing but Python (no pytest, no openpyxl).

Every test runs the real command line, the way the office manager would, and checks:
  * it never prints a Python traceback,
  * a problem file stops with a plain "Error: ..." message and writes no drafts,
  * a good run reconciles: rows in the file = rows read (+ blank lines ignored),
    rows read = applications + duplicates folded, applications = the five buckets,
    and the per-manager drafts add up to the whole-file line.
"""
import csv
import io
import random
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unittest
import zipfile
from datetime import date, timedelta
from pathlib import Path
from unittest import mock
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "stuck_digest.py"
SAMPLE = ROOT / "data" / "sample-export.xlsx"
sys.path.insert(0, str(ROOT))
import stuck_digest  # noqa: E402  (only used to read the sample and to test the catch-all)

AS_OF = "2026-11-30"
HEADER = ["Candidate Name", "Email", "Job Title", "Hiring Manager", "Status", "Status Date", "Assessment Score"]
BUCKETS = ["stuck", "confirm outcome", "needs attention", "not yet stuck", "rejected"]


def row(name="Ann Ace", email=None, job="Plumber", manager="Dana Wu", status="Assessment Completed",
        sdate="2026-11-25", score="80"):
    if email is None:
        email = name.lower().replace(" ", ".") + "@example.com" if name else ""
    return [name, email, job, manager, status, sdate, score]


# ---------------------------------------------------------------- building input files

def write_csv(path, rows, encoding="utf-8", header=HEADER):
    with open(path, "w", newline="", encoding=encoding) as f:
        w = csv.writer(f)
        if header is not None:
            w.writerow(header)
        w.writerows(rows)


def _col(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def write_xlsx(path, rows, header=HEADER):
    """A minimal real .xlsx. date objects become date-formatted cells, numbers stay numbers."""
    allrows = ([header] if header is not None else []) + rows
    xml_rows = []
    for r, vals in enumerate(allrows, start=1):
        cells = []
        for c, v in enumerate(vals):
            ref = f"{_col(c)}{r}"
            if v is None or v == "":
                continue
            if isinstance(v, date):
                cells.append(f'<c r="{ref}" s="1"><v>{(v - date(1899, 12, 30)).days}</v></c>')
            elif isinstance(v, tuple) and v[0] == "serial":  # raw date-formatted serial number
                cells.append(f'<c r="{ref}" s="1"><v>{v[1]}</v></c>')
            elif isinstance(v, (int, float)):
                cells.append(f'<c r="{ref}"><v>{v}</v></c>')
            else:
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{escape(str(v))}</t></is></c>')
        xml_rows.append(f'<row r="{r}">{"".join(cells)}</row>')
    ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    parts = {
        "[Content_Types].xml": '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                               '<Default Extension="xml" ContentType="application/xml"/></Types>',
        "xl/workbook.xml": f'<?xml version="1.0"?><workbook {ns} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                           '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                                      '<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
        "xl/styles.xml": f'<?xml version="1.0"?><styleSheet {ns}><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>',
        "xl/worksheets/sheet1.xml": f'<?xml version="1.0"?><worksheet {ns}><sheetData>{"".join(xml_rows)}</sheetData></worksheet>',
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


# ---------------------------------------------------------------- running and reading results

class Result:
    def __init__(self, proc, out_dir):
        self.rc, self.stdout, self.stderr = proc.returncode, proc.stdout, proc.stderr
        self.out_dir = Path(out_dir)

    @property
    def files(self):
        return sorted(p.name for p in self.out_dir.glob("*")) if self.out_dir.exists() else []

    def draft(self, name):
        return (self.out_dir / name).read_text(encoding="utf-8")

    @property
    def manager_drafts(self):
        return [n for n in self.files if n.startswith("draft-") and n != "draft-midweek-followup.txt"]

    @property
    def all_text(self):
        return "\n".join(self.draft(n) for n in self.files)

    @property
    def whole(self):
        """Counts from the whole-file reconciliation line."""
        m = re.search(r"Reconciliation \(whole file\): (\d+) rows? read = (\d+) applications? \+ (\d+) duplicate rows? "
                      r"folded into another entry\. (\d+) applications? = (\d+) stuck \+ (\d+) confirm outcome \+ "
                      r"(\d+) needs attention \+ (\d+) not yet stuck \+ (\d+) rejected", self.stdout)
        assert m, "no whole-file reconciliation line in:\n" + self.stdout
        v = list(map(int, m.groups()))
        d = dict(rows=v[0], apps=v[1], folded=v[2], total=v[3])
        d.update(zip(BUCKETS, v[4:]))
        return d

    def sections(self, draft_name):
        """{1: text, 2: text, 3: text, 4: text} for a manager draft."""
        text = self.draft(draft_name).split("--- internal check")[0]
        parts = re.split(r"\n(?=\d\. [^\n]+\n-+\n)", text)
        return {int(p[0]): p for p in parts[1:]}


class BaseCase(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="digest-test-"))
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)

    def run_tool(self, path, as_of=AS_OF, out="out", extra=()):
        out_dir = self.tmp / out
        args = [sys.executable, "-I", str(SCRIPT), str(path), "--out", str(out_dir)] + (
            ["--as-of", as_of] if as_of else []) + list(extra)
        proc = subprocess.run(args, capture_output=True, text=True, timeout=300)
        res = Result(proc, out_dir)
        self.assertNotIn("Traceback", res.stderr + res.stdout, "a Python traceback reached the user:\n" + res.stderr)
        return res

    def csv_run(self, rows, header=HEADER, **kw):
        p = self.tmp / "in.csv"
        write_csv(p, rows, header=header)
        return self.run_tool(p, **kw)

    def xlsx_run(self, rows, header=HEADER, **kw):
        p = self.tmp / "in.xlsx"
        write_xlsx(p, rows, header=header)
        return self.run_tool(p, **kw)

    # -- shared checks
    def assertReconciles(self, res, data_rows, blank_lines=0):
        self.assertEqual(res.rc, 0, res.stderr)
        w = res.whole
        self.assertEqual(w["rows"] + blank_lines, data_rows, "rows read + blank lines must equal rows in the file")
        self.assertEqual(w["apps"] + w["folded"], w["rows"], "applications + folded duplicates must equal rows read")
        self.assertEqual(sum(w[b] for b in BUCKETS), w["apps"], "the five buckets must add up to the applications")
        self.assertEqual(w["total"], w["apps"])
        # the per-manager drafts must add up to the whole file
        sums = dict.fromkeys(BUCKETS + ["total"], 0)
        for name in res.manager_drafts:
            m = re.search(r"Reconciliation \((.+?)\): (\d+) applications? = (\d+) stuck \+ (\d+) confirm outcome \+ "
                          r"(\d+) needs attention \+ (\d+) not yet stuck \+ (\d+) rejected\.", res.draft(name))
            self.assertTrue(m, f"{name} has no reconciliation line")
            v = list(map(int, m.groups()[1:]))
            self.assertEqual(v[0], sum(v[1:]), f"{name}: its own buckets do not add up")
            sums["total"] += v[0]
            for b, n in zip(BUCKETS, v[1:]):
                sums[b] += n
        self.assertEqual(sums["total"], w["apps"], "per-manager drafts must add up to the whole file")
        for b in BUCKETS:
            self.assertEqual(sums[b], w[b], f"per-manager {b} must add up to the whole file")

    def assertPlainError(self, res, *must_say):
        self.assertEqual(res.rc, 1, f"expected a clean stop, got rc={res.rc}\n{res.stderr}")
        self.assertTrue(res.stderr.startswith("Error: "), res.stderr)
        self.assertEqual(res.stderr.count("\n"), 1, "the error should be one short message, not a dump:\n" + res.stderr)
        for s in must_say:
            self.assertIn(s.lower(), res.stderr.lower())
        self.assertEqual(res.files, [], "a failed run must not leave drafts behind")

    def bucket_of(self, res, name):
        """Which section of any manager draft lists this person: 1..4, or None."""
        hits = []
        for d in res.manager_drafts:
            for n, text in res.sections(d).items():
                if re.search(r"^\* " + re.escape(name) + r"\b", text, re.M):
                    hits.append(n)
        self.assertLessEqual(len(hits), 1, f"{name} is listed more than once: {hits}")
        return hits[0] if hits else None


# ================================================================ the sample must not change

class SampleUnchanged(BaseCase):
    def test_sample_xlsx_counts(self):
        res = self.run_tool(SAMPLE)
        self.assertReconciles(res, 47)
        w = res.whole
        self.assertEqual((w["stuck"], w["confirm outcome"], w["needs attention"], w["not yet stuck"], w["rejected"]),
                         (21, 6, 10, 5, 4))
        self.assertEqual((w["rows"], w["apps"], w["folded"]), (47, 46, 1))

    def test_sample_as_csv_gives_same_counts(self):
        rows = stuck_digest.read_xlsx(SAMPLE)
        p = self.tmp / "sample.csv"
        with open(p, "w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerows([[c.isoformat() if isinstance(c, date) else c for c in r] for r in rows])
        res = self.run_tool(p)
        self.assertReconciles(res, 47)
        w = res.whole
        self.assertEqual((w["stuck"], w["confirm outcome"], w["needs attention"], w["not yet stuck"], w["rejected"]),
                         (21, 6, 10, 5, 4))

    def test_sample_with_reordered_and_extra_columns_gives_identical_drafts(self):
        rows = stuck_digest.read_xlsx(SAMPLE)
        iso = [[c.isoformat() if isinstance(c, date) else c for c in r] + [""] * (7 - len(r)) for r in rows]
        base = self.tmp / "base.csv"
        write_csv(base, iso[1:], header=iso[0])
        a = self.run_tool(base, out="a")
        order = [5, 0, 6, 2, 4, 1, 3]
        scrambled = [["note-%d" % i] + [r[j] for j in order] + ["x"] for i, r in enumerate(iso)]
        scrambled[0][0], scrambled[0][-1] = "Internal Notes", "Extra"
        p = self.tmp / "scrambled.csv"
        write_csv(p, scrambled[1:], header=scrambled[0])
        b = self.run_tool(p, out="b")
        self.assertEqual(a.files, b.files)
        for name in a.files:
            self.assertEqual(a.draft(name), b.draft(name), f"{name} changed when columns moved")


# ================================================================ blank values

class BlankValues(BaseCase):
    def test_blank_manager_goes_to_unassigned_not_dropped(self):
        res = self.csv_run([row("Una Signed", manager=""), row("Ann Ace")])
        self.assertReconciles(res, 2)
        self.assertIn("Una Signed", res.draft("draft-unassigned.txt"))
        self.assertNotIn("Una Signed", res.draft("draft-dana-wu.txt"))
        self.assertEqual(self.bucket_of(res, "Una Signed"), 1)

    def test_manager_of_only_spaces_counts_as_blank(self):
        res = self.csv_run([row("Una Signed", manager="   ")])
        self.assertReconciles(res, 1)
        self.assertIn("Una Signed", res.draft("draft-unassigned.txt"))

    def test_blank_status_date_is_flagged_for_the_manager(self):
        res = self.csv_run([row("Dee Date", sdate="")])
        self.assertReconciles(res, 1)
        self.assertEqual(res.whole["needs attention"], 1)
        self.assertEqual(self.bucket_of(res, "Dee Date"), 4)
        self.assertIn("No status date", res.draft("draft-dana-wu.txt"))

    def test_blank_email_is_still_listed_and_says_so(self):
        res = self.csv_run([row("Ed Mail", email="")])
        self.assertReconciles(res, 1)
        self.assertEqual(self.bucket_of(res, "Ed Mail"), 1)
        self.assertIn("(no email in the file)", res.draft("draft-dana-wu.txt"))

    def test_blank_name_is_still_listed_and_says_so(self):
        res = self.csv_run([row("", email="nameless@example.com")])
        self.assertReconciles(res, 1)
        text = res.draft("draft-dana-wu.txt")
        self.assertIn("(no name)", text)
        self.assertIn("nameless@example.com", text)

    def test_two_rows_with_no_name_and_no_email_are_not_merged(self):
        # nothing identifies these people, so they must not be treated as one person
        res = self.csv_run([row("", email="", sdate="2026-11-20"), row("", email="", sdate="2026-11-10", status="New candidate", score="")])
        self.assertReconciles(res, 2)
        w = res.whole
        self.assertEqual((w["apps"], w["folded"]), (2, 0))
        self.assertEqual((w["stuck"], w["needs attention"]), (2, 0))  # both are past their threshold: listed, problem is a note
        self.assertNotIn("conflicting", res.draft("draft-dana-wu.txt").lower())
        self.assertIn("no name or email", res.draft("draft-dana-wu.txt").lower())

    def test_row_with_every_field_blank_but_an_extra_note_is_not_dropped(self):
        res = self.csv_run([row(), ["", "", "", "", "", "", "", "see me"]], header=HEADER + ["Notes"])
        self.assertReconciles(res, 2)
        self.assertEqual(res.whole["apps"], 2)

    def test_blank_status_is_flagged_in_plain_words(self):
        res = self.csv_run([row("Stan Blank", status="")])
        self.assertReconciles(res, 1)
        self.assertEqual(self.bucket_of(res, "Stan Blank"), 4)
        self.assertIn("no status", res.draft("draft-dana-wu.txt").lower())
        self.assertNotIn('Status ""', res.draft("draft-dana-wu.txt"))

    def test_blank_score_rules_still_apply(self):
        res = self.csv_run([row("Sam Nos", status="Assessment Completed", score="")])
        self.assertReconciles(res, 1)
        self.assertEqual(self.bucket_of(res, "Sam Nos"), 1)  # 5 days, past the 2-day threshold: not hidden any more
        self.assertIn("Assessment Completed with no score", res.sections("draft-dana-wu.txt")[1])  # shown as a note
        res = self.csv_run([row("Sam Nos", status="Assessment Completed", score="", sdate="2026-11-29")])
        self.assertEqual(self.bucket_of(res, "Sam Nos"), 4)  # 1 day, not past the threshold yet: still needs a decision

    def test_blank_lines_are_counted_not_silently_ignored(self):
        p = self.tmp / "gaps.csv"
        p.write_text(",".join(HEADER) + "\n" + ",".join(row("Ann Ace")) + "\n\n\n" + ",".join(row("Bo Bee")) + "\n\n", encoding="utf-8")
        res = self.run_tool(p)
        self.assertReconciles(res, 2, blank_lines=0)  # 2 real rows
        self.assertRegex(res.stdout, r"(?i)3 blank lines? ignored")


# ================================================================ dates

class Dates(BaseCase):
    def test_mixed_date_formats_in_one_csv(self):
        rows = [row("Iso Ian", sdate="2026-11-25"), row("Usa Uma", sdate="11/25/2026"),
                row("Short Sue", sdate="25 Nov 2026"), row("Long Lou", sdate="25 November 2026")]
        res = self.csv_run(rows)
        self.assertReconciles(res, 4)
        self.assertEqual(res.whole["stuck"], 4, "all four are the same date, so all four should be 5 days old")
        self.assertEqual(res.draft("draft-dana-wu.txt").count("for 5 days (since 2026-11-25)"), 4)

    def test_unparseable_date_is_flagged_and_shows_what_was_written(self):
        for bad in ["next Tuesday", "13/45/2026", "31/11/2026", "2026-13-01", "TBD", "??", "2026-11-30T00:00:00", "13/30/26"]:
            with self.subTest(bad=bad):
                res = self.csv_run([row("Bad Bob", sdate=bad)])
                self.assertReconciles(res, 1)
                self.assertEqual(self.bucket_of(res, "Bad Bob"), 4)
                self.assertIn(f'"{bad}" could not be read', res.draft("draft-dana-wu.txt"))

    def test_date_with_a_time_and_two_digit_year_dates_are_read_not_flagged(self):
        rows = [row("Time Tia", sdate="2025-11-25 00:00:00"), row("Time Tom", sdate="2026-11-25 00:00:00"),
                row("Short Sia", sdate="11/25/26"), row("Full Fay", sdate="11/25/2026")]
        res = self.csv_run(rows)
        self.assertReconciles(res, 4)
        self.assertNotIn("could not be read", res.all_text)
        self.assertEqual(self.bucket_of(res, "Time Tom"), 1)
        self.assertEqual(self.bucket_of(res, "Short Sia"), 1)
        sec = res.sections("draft-dana-wu.txt")[1]
        self.assertEqual(sec.count("for 5 days (since 2026-11-25)"), 3)  # Tom, Sia and Fay are the same date
        self.assertIn("for 370 days (since 2025-11-25)", sec)  # Tia: the time of day is ignored

    def test_two_digit_year_is_read_as_20xx_and_a_time_other_than_midnight_still_gives_the_date(self):
        res = self.csv_run([row("Odd Ode", sdate="11/25/26"), row("Late Lee", sdate="2026-11-25 23:59:59")])
        self.assertReconciles(res, 2)
        self.assertEqual(res.draft("draft-dana-wu.txt").count("(since 2026-11-25)"), 2)

    def test_xlsx_text_cells_with_a_time_or_two_digit_year(self):
        res = self.xlsx_run([row("Xl One", sdate="2026-11-25 00:00:00"), row("Xl Two", sdate="11/25/26")])
        self.assertReconciles(res, 2)
        self.assertEqual(res.whole["stuck"], 2)

    def test_future_date_is_flagged(self):
        res = self.csv_run([row("Fut Fay", sdate="2026-12-25")])
        self.assertReconciles(res, 1)
        self.assertEqual(self.bucket_of(res, "Fut Fay"), 4)
        self.assertIn("after the scan date", res.draft("draft-dana-wu.txt"))

    def test_status_date_equal_to_scan_date_is_not_future(self):
        res = self.csv_run([row("Tod Day", sdate=AS_OF, status="New candidate", score="")])
        self.assertReconciles(res, 1)
        self.assertEqual(res.whole["not yet stuck"], 1)

    def test_csv_slash_assumption_is_stated_in_the_draft(self):
        res = self.csv_run([row()])
        self.assertIn("month/day/year", res.draft("draft-dana-wu.txt"))

    def test_xlsx_real_dates_text_dates_and_numbers(self):
        rows = [row("Real Rae", sdate=date(2026, 11, 25)), row("Text Tim", sdate="2026-11-25"),
                row("Usa Una", sdate="11/25/2026")]
        res = self.xlsx_run(rows)
        self.assertReconciles(res, 3)
        self.assertEqual(res.whole["stuck"], 3)

    def test_xlsx_date_too_big_for_a_calendar_is_flagged_not_a_crash(self):
        res = self.xlsx_run([row("Huge Hal", sdate=("serial", 99999999))])
        self.assertReconciles(res, 1)
        self.assertEqual(self.bucket_of(res, "Huge Hal"), 4)

    def test_very_old_date_is_just_very_stuck(self):
        res = self.csv_run([row("Old Ola", sdate="1990-01-01")])
        self.assertReconciles(res, 1)
        self.assertEqual(res.whole["stuck"], 1)

    def test_stale_file_warning_when_every_date_is_old(self):
        res = self.csv_run([row(sdate="2026-10-01")])
        self.assertIn("may be an old export", res.stdout)

    def test_bad_as_of_is_a_plain_message(self):
        p = self.tmp / "in.csv"
        write_csv(p, [row()])
        res = self.run_tool(p, as_of="30/11/2026")
        self.assertEqual(res.rc, 2)
        self.assertIn("--as-of must look like", res.stderr)
        self.assertNotIn("Traceback", res.stderr)

    def test_impossible_as_of_date(self):
        p = self.tmp / "in.csv"
        write_csv(p, [row()])
        res = self.run_tool(p, as_of="2026-02-31")
        self.assertEqual(res.rc, 2)
        self.assertIn("--as-of must look like", res.stderr)


# ================================================================ duplicates and conflicts

class Duplicates(BaseCase):
    def test_exact_duplicate_becomes_one_entry_with_a_note(self):
        res = self.csv_run([row("Dup Dan"), row("Dup Dan")])
        self.assertReconciles(res, 2)
        w = res.whole
        self.assertEqual((w["rows"], w["apps"], w["folded"]), (2, 1, 1))
        text = res.draft("draft-dana-wu.txt")
        self.assertEqual(text.split("--- internal check")[0].count("* Dup Dan"), 1)
        self.assertIn("appeared 2 times in the file (rows 2, 3)", text)

    def test_triple_duplicate_says_three_times(self):
        res = self.csv_run([row("Tri Tom")] * 3)
        self.assertReconciles(res, 3)
        self.assertEqual((res.whole["apps"], res.whole["folded"]), (1, 2))
        self.assertIn("appeared 3 times in the file (rows 2, 3, 4)", res.draft("draft-dana-wu.txt"))

    def test_duplicates_that_differ_only_in_case_and_spacing_are_exact(self):
        res = self.csv_run([row("Case Cal"), row("  case   cal ", email="CASE.CAL@EXAMPLE.COM", job="plumber", manager="dana wu",
                                                   status="assessment completed")])
        self.assertReconciles(res, 2)
        self.assertEqual((res.whole["apps"], res.whole["folded"]), (1, 1))

    def test_conflicting_rows_show_both_and_pick_neither(self):
        res = self.csv_run([row("Con Cat", status="Assessment Completed", sdate="2026-11-25"),
                            row("Con Cat", status="Interview Requested", sdate="2026-11-10")])
        self.assertReconciles(res, 2)
        w = res.whole
        self.assertEqual((w["apps"], w["folded"], w["stuck"], w["needs attention"]), (2, 0, 2, 0))
        sec = res.sections("draft-dana-wu.txt")
        self.assertEqual(self.bucket_of(res, "Con Cat"), 1)  # past its threshold, so in the main list, listed once
        self.assertIn("conflicting rows", sec[1])
        self.assertIn("Assessment Completed", sec[1])
        self.assertIn("Interview Requested", sec[1])
        self.assertIn("neither is picked", sec[1])

    def test_conflict_is_flagged_even_when_one_row_is_brand_new(self):
        res = self.csv_run([row("Con Cat", status="New candidate", sdate="2026-11-29", score=""),
                            row("Con Cat", status="New candidate", sdate="2026-11-28", score="")])
        self.assertReconciles(res, 2)
        self.assertEqual(res.whole["needs attention"], 2)

    def test_conflict_where_one_row_is_rejected_still_shows_both(self):
        res = self.csv_run([row("Con Cat", status="Rejected"), row("Con Cat", status="Offer Sent", sdate="2026-11-01")])
        self.assertReconciles(res, 2)
        self.assertEqual(res.whole["rejected"], 0)
        self.assertEqual((res.whole["stuck"], res.whole["needs attention"]), (2, 0))  # the Offer Sent row is 29 days old
        self.assertEqual(self.bucket_of(res, "Con Cat"), 2)
        self.assertIn("Rejected", res.sections("draft-dana-wu.txt")[2])  # both rows still shown

    def test_conflict_between_two_managers_goes_to_unassigned_with_both_shown(self):
        res = self.csv_run([row("Con Cat", manager="Dana Wu"), row("Con Cat", manager="Mike Torres", status="Offer Sent")])
        self.assertReconciles(res, 2)
        text = res.draft("draft-unassigned.txt")
        self.assertIn("Dana Wu", text)
        self.assertIn("Mike Torres", text)

    def test_same_person_different_jobs_are_separate_applications(self):
        res = self.csv_run([row("Two Tia", job="Plumber"), row("Two Tia", job="Electrician")])
        self.assertReconciles(res, 2)
        w = res.whole
        self.assertEqual((w["apps"], w["folded"], w["stuck"], w["needs attention"]), (2, 0, 2, 0))
        self.assertNotIn("conflicting", res.all_text.lower())

    def test_same_name_different_email_is_not_the_same_person(self):
        res = self.csv_run([row("Sam Same", email="sam1@example.com"), row("Sam Same", email="sam2@example.com")])
        self.assertReconciles(res, 2)
        self.assertEqual((res.whole["apps"], res.whole["stuck"]), (2, 2))

    def test_same_email_different_spelling_of_name_is_flagged_as_a_conflict(self):
        res = self.csv_run([row("Jon Smith", email="js@example.com"), row("John Smith", email="js@example.com")])
        self.assertReconciles(res, 2)
        self.assertEqual((res.whole["stuck"], res.whole["needs attention"]), (2, 0))
        self.assertIn("conflicting rows", res.draft("draft-dana-wu.txt"))


# ================================================================ columns

class Columns(BaseCase):
    def test_columns_in_a_different_order(self):
        order = [6, 4, 2, 0, 5, 1, 3]
        rows = [[r[i] for i in order] for r in [row("Ord Ora"), row("Ord Olly", manager="")]]
        res = self.csv_run(rows, header=[HEADER[i] for i in order])
        self.assertReconciles(res, 2)
        self.assertEqual(self.bucket_of(res, "Ord Ora"), 1)
        self.assertIn("Ord Olly", res.draft("draft-unassigned.txt"))

    def test_extra_columns_are_ignored(self):
        rows = [["99", *row("Ext Eve"), "a note, with a comma", "extra"]]
        res = self.csv_run(rows, header=["ID"] + HEADER + ["Notes", "More"])
        self.assertReconciles(res, 1)
        self.assertEqual(self.bucket_of(res, "Ext Eve"), 1)
        self.assertNotIn("a note", res.all_text)

    def test_header_case_spaces_and_bom_are_forgiven(self):
        p = self.tmp / "in.csv"
        p.write_text("﻿" + ", candidate NAME ,EMAIL,job  title,Hiring Manager,status,STATUS DATE,assessment score\n"
                     + ",".join(row("Hdr Hal")) + "\n", encoding="utf-8")
        res = self.run_tool(p)
        self.assertReconciles(res, 1)

    def test_missing_one_required_column_stops_and_names_it(self):
        keep = [i for i in range(7) if HEADER[i] != "Hiring Manager"]
        res = self.csv_run([[row()[i] for i in keep]], header=[HEADER[i] for i in keep])
        self.assertPlainError(res, "missing these columns", "Hiring Manager")
        self.assertNotIn("Status Date", res.stderr)

    def test_missing_several_columns_names_all_of_them(self):
        res = self.csv_run([["a", "b"]], header=["Candidate Name", "Email"])
        self.assertPlainError(res, "Job Title", "Hiring Manager", "Status", "Status Date", "Assessment Score")

    def test_misspelled_header_counts_as_missing(self):
        h = list(HEADER)
        h[5] = "Date of Status"
        res = self.csv_run([row()], header=h)
        self.assertPlainError(res, "Status Date")

    def test_semicolon_separated_csv_gets_a_helpful_message(self):
        p = self.tmp / "semi.csv"
        p.write_text(";".join(HEADER) + "\n" + ";".join(row()) + "\n", encoding="utf-8")
        res = self.run_tool(p)
        self.assertPlainError(res, "semicolon")

    def test_short_rows_missing_trailing_cells_are_kept(self):
        p = self.tmp / "short.csv"
        p.write_text(",".join(HEADER) + "\nShort Sal,sal@example.com,Plumber,Dana Wu\nLong Lil,l@example.com,Plumber,Dana Wu,New candidate,2026-11-29,\n",
                     encoding="utf-8")
        res = self.run_tool(p)
        self.assertReconciles(res, 2)
        self.assertEqual(res.whole["apps"], 2)
        self.assertEqual(self.bucket_of(res, "Short Sal"), 4)

    def test_long_rows_with_unlabelled_extra_cells_are_kept(self):
        p = self.tmp / "long.csv"
        p.write_text(",".join(HEADER) + "\n" + ",".join(row("Lng Len")) + ",unexpected,cells,here\n", encoding="utf-8")
        res = self.run_tool(p)
        self.assertReconciles(res, 1)

    def test_xlsx_with_reordered_and_extra_columns(self):
        order = [3, 0, 6, 1, 2, 5, 4]
        rows = [["x"] + [r[i] for i in order] for r in [row("Xl Xena", sdate=date(2026, 11, 25), score=80)]]
        res = self.xlsx_run(rows, header=["Junk"] + [HEADER[i] for i in order])
        self.assertReconciles(res, 1)
        self.assertEqual(self.bucket_of(res, "Xl Xena"), 1)

    def test_xlsx_missing_column(self):
        res = self.xlsx_run([["a"]], header=["Candidate Name"])
        self.assertPlainError(res, "missing these columns")

    def test_title_row_above_the_headers_gets_a_clear_message(self):
        res = self.csv_run([HEADER, row()], header=["Weekly export for Monday"])
        self.assertPlainError(res, "missing these columns")


# ================================================================ statuses

class Statuses(BaseCase):
    def test_unknown_status_is_flagged_and_shown(self):
        res = self.csv_run([row("Unk Uli", status="Phone Screen Done")])
        self.assertReconciles(res, 1)
        self.assertEqual(self.bucket_of(res, "Unk Uli"), 4)
        self.assertIn('"Phone Screen Done" is not one this tool knows', res.draft("draft-dana-wu.txt"))

    def test_unknown_status_with_bad_date_and_no_manager(self):
        res = self.csv_run([row("Unk Uli", status="???", sdate="soon", manager="")])
        self.assertReconciles(res, 1)
        self.assertIn("Unk Uli", res.draft("draft-unassigned.txt"))

    def test_status_spelling_case_and_spacing_are_forgiven(self):
        res = self.csv_run([row("Low Lou", status="  assessment   COMPLETED ")])
        self.assertReconciles(res, 1)
        self.assertEqual(self.bucket_of(res, "Low Lou"), 1)

    def test_rejected_is_counted_but_never_listed(self):
        res = self.csv_run([row("Rej Rob", status="Rejected"), row("Rej Ria", status="Rejected", sdate="")])
        self.assertReconciles(res, 2)
        self.assertEqual(res.whole["rejected"], 2)
        self.assertNotIn("Rej Rob", res.draft("draft-dana-wu.txt").split("--- internal check")[0])

    def test_every_known_status_lands_somewhere_and_adds_up(self):
        statuses = ["Assessment Completed", "Send Assessment", "New candidate", "Interview Requested", "Offer Sent",
                    "Interview Scheduled", "Rejected"]
        rows = [row(f"Stat {i}", status=s, sdate="2026-11-01", score="" if s in ("New candidate", "Send Assessment") else "70")
                for i, s in enumerate(statuses)]
        res = self.csv_run(rows)
        self.assertReconciles(res, 7)
        self.assertEqual(res.whole["rejected"], 1)


# ================================================================ past the threshold, with a data problem

# Rule: a candidate past the threshold is always in the main lists (1-3) with reason, days, next action and email.
# A data problem is only a small "Note:" under them. "Needs your decision" (4) is only for "can't tell if they're
# stuck" (date blank/future/unreadable, unknown status) and for data problems on candidates not yet past the threshold.

class DataProblemsDoNotHideStuckCandidates(BaseCase):
    # the thresholds written out again here on purpose, so this does not just echo the tool's own table
    THRESHOLD = {"Assessment Completed": 2, "Send Assessment": 2, "New candidate": 3, "Interview Requested": 7,
                 "Offer Sent": 7, "Interview Scheduled": 7}

    def block(self, res, draft, section, head):
        """The text of one candidate's entry in one section of a draft, or None. head is e.g. 'Kai Brown - Plumber'."""
        text = res.sections(draft)[section]
        m = re.search(r"^\* " + re.escape(head) + r"[^\n]*\n(?:(?:    |      ).*\n?)*", text, re.M)
        return m.group(0) if m else None

    def assertOrder(self, block, *parts):
        """The parts appear in this order (so the problem note comes after reason, days, next action and email)."""
        pos = [block.find(x) for x in parts]
        self.assertNotIn(-1, pos, f"{parts} not all in:\n{block}")
        self.assertEqual(pos, sorted(pos), f"wrong order in:\n{block}")

    @classmethod
    def sample(cls):
        rows = stuck_digest.read_xlsx(SAMPLE)
        head = [str(h).strip().lower() for h in rows[0]]
        return [dict(zip(head, r + [""] * (len(head) - len(r)))) for r in rows[1:]]

    # ---- the three named candidates, from the real sample

    def test_kai_brown_is_in_the_main_stuck_list_with_the_booking_nudge(self):
        res = self.run_tool(SAMPLE)
        self.assertIsNone(self.block(res, "draft-mike-torres.txt", 4, "Kai Brown"), "must not be in Needs your decision")
        b = self.block(res, "draft-mike-torres.txt", 2, "Kai Brown - Plumber")
        self.assertIsNotNone(b)
        self.assertIn("Interview Requested for 19 days", b)
        self.assertIn("Next: Nudge the candidate", b)
        self.assertIn("book a time for your interview", b)
        self.assertIn("kai.brown@example.com", b)
        self.assertOrder(b, "Why: Interview Requested for 19 days", "Next:", "Note: No assessment score on record")

    def test_kai_lopez_is_in_confirm_outcome_with_the_missing_score_as_a_note(self):
        res = self.run_tool(SAMPLE)
        self.assertIsNone(self.block(res, "draft-dana-wu.txt", 4, "Kai Lopez"), "must not be in Needs your decision")
        b = self.block(res, "draft-dana-wu.txt", 3, "Kai Lopez - Office Assistant")
        self.assertIsNotNone(b)
        self.assertIn("Interview Scheduled for 20 days", b)
        self.assertIn("Next: Confirm the interview outcome", b)
        self.assertIn("kai.lopez@example.com", b)
        self.assertOrder(b, "Why: Interview Scheduled for 20 days", "Next:", "Note: No assessment score on record")

    def test_rosa_lopez_assessment_completed_is_in_the_main_stuck_list_with_the_review_action(self):
        res = self.run_tool(SAMPLE)
        self.assertIsNone(self.block(res, "draft-mike-torres.txt", 4, "Rosa Lopez - HVAC Technician"))
        b = self.block(res, "draft-mike-torres.txt", 1, "Rosa Lopez - HVAC Technician")
        self.assertIsNotNone(b)
        self.assertIn("Assessment Completed for 18 days", b)
        self.assertIn("Next: Review the assessment and reply to the candidate.", b)
        self.assertIn("rosa.lopez@example.com", b)
        self.assertOrder(b, "Why: Assessment Completed for 18 days", "Next:", "Note: Assessment Completed with no score")

    def test_rosa_lopez_conflict_shows_both_rows_with_status_and_age_and_asks_to_confirm_the_record(self):
        res = self.run_tool(SAMPLE)
        b = self.block(res, "draft-mike-torres.txt", 3, "Rosa Lopez - Plumber")  # Interview Scheduled row is 13 days old
        self.assertIsNotNone(b)
        self.assertIn("row 6: ", b)
        self.assertIn("Interview Scheduled, 13 days", b)
        self.assertIn("row 48: ", b)
        self.assertIn("New candidate, 2 days", b)
        self.assertIn("Next: Confirm the correct record.", b)
        self.assertOrder(b, "Why:", "row 6", "row 48", "Next: Confirm the correct record.", "Note: Conflicting rows")

    # ---- the general rule

    def test_every_past_threshold_candidate_in_the_sample_is_in_the_main_lists_with_reason_days_and_next_action(self):
        res = self.run_tool(SAMPLE)
        as_of = date(2026, 11, 30)
        past = []
        for r in self.sample():
            status = str(r["status"]).strip()
            d = r["status date"]
            if status not in self.THRESHOLD or not isinstance(d, date) or d > as_of:
                continue  # rejected, unknown status, blank or future date: not decidable, so not part of this rule
            if (as_of - d).days >= self.THRESHOLD[status]:
                past.append((str(r["candidate name"]), str(r["job title"]), (as_of - d).days))
        self.assertGreaterEqual(len(past), 20)  # the sample really has plenty of them
        for name, job, days in past:
            hits = [(d, n) for d in res.manager_drafts for n in (1, 2, 3)
                    if self.block(res, d, n, f"{name} - {job}")]
            self.assertEqual(len(hits), 1, f"{name} - {job} is past its threshold, expected once in sections 1-3: {hits}")
            d, n = hits[0]
            b = self.block(res, d, n, f"{name} - {job}")
            self.assertIn("Why:", b, name)
            self.assertRegex(b, r"\b%d days?\b" % days, f"{name}: days waiting missing")
            self.assertIn("Next:", b, name)
            self.assertRegex(b, r"Email: \S+@\S+", name)
            self.assertIsNone(self.block(res, d, 4, f"{name} - {job}"), f"{name} must not also be in Needs your decision")

    def test_nobody_is_listed_twice_in_the_sample_and_the_counts_add_up(self):
        res = self.run_tool(SAMPLE)
        self.assertReconciles(res, 47)
        seen = {}
        for d in res.manager_drafts:
            for n, text in res.sections(d).items():
                for head in re.findall(r"^\* (.+?)(?: \(row \d+.*\))?(?::.*)?$", text, re.M):
                    seen.setdefault(head, []).append((d, n))
        twice = {k: v for k, v in seen.items() if len(v) > 1}
        self.assertEqual(twice, {}, "listed more than once")

    def test_midweek_includes_the_past_threshold_candidates_with_a_data_problem_and_updated_ages(self):
        res = self.run_tool(SAMPLE)
        mid = res.draft("draft-midweek-followup.txt")
        # Assessment Completed, 18 days, no score (Rosa Lopez) and Send Assessment with a score (Ana Kim, Nia Brown)
        self.assertRegex(mid, r"\* Rosa Lopez - HVAC Technician: Assessment Completed, 20 days as of 2026-12-02")
        self.assertRegex(mid, r"\* Ana Kim - Customer Service Rep: Send Assessment, 21 days as of 2026-12-02")
        self.assertRegex(mid, r"\* Nia Brown - Office Assistant: Send Assessment, 20 days as of 2026-12-02")
        self.assertIn("Assessment Completed with no score", mid)
        self.assertIn("Next: Review the assessment and reply to the candidate.", mid)

    def test_midweek_includes_data_problem_candidates_who_cross_the_threshold_by_wednesday(self):
        res = self.run_tool(SAMPLE)
        mid = res.draft("draft-midweek-followup.txt")
        # Tara Smith: Send Assessment, 1 day on Monday (2-day threshold). Marco Reyes: New candidate, 2 days (3-day threshold).
        ts = re.search(r"^\* Tara Smith - Office Assistant[^\n]*\n(?:    .*\n?)*", mid, re.M)
        mr = re.search(r"^\* Marco Reyes - Customer Service Rep[^\n]*\n(?:    .*\n?)*", mid, re.M)
        self.assertTrue(ts and mr, mid)
        self.assertIn("Send Assessment, 3 days as of 2026-12-02 (reaches the 2-day mark by then)", ts.group(0))
        self.assertIn("New candidate, 4 days as of 2026-12-02 (reaches the 3-day mark by then)", mr.group(0))
        self.assertOrder(ts.group(0), "Send Assessment, 3 days", "Email: tara.smith@example.com",
                         "Next: Send the assessment to the candidate.", "Note: Marked Send Assessment but has a score of 72")
        self.assertOrder(mr.group(0), "New candidate, 4 days", "Email: marco.reyes@example.com",
                         "Next: Give the application a first look", "Note: Marked New candidate but has a score of 85")
        # they are only reminded about midweek: Monday's draft still keeps them in Needs your decision
        self.assertIsNotNone(self.block(res, "draft-dana-wu.txt", 4, "Tara Smith - Office Assistant"))
        self.assertIsNotNone(self.block(res, "draft-dana-wu.txt", 4, "Marco Reyes - Customer Service Rep"))
        # still left out of midweek: no date, and the conflict where no row reaches its threshold by Wednesday
        self.assertNotIn("Pia Lee - Customer Service Rep", mid)
        self.assertNotIn("Quinn Santos", mid)
        self.assertNotIn("Tara Reyes", mid)

    def test_midweek_leaves_out_data_problem_candidates_who_do_not_cross_by_wednesday(self):
        res = self.csv_run([row("Too Early", status="New candidate", sdate="2026-11-30", score="85"),   # 0 days -> 2 on Wednesday, mark is 3
                            row("Blank Day", status="New candidate", sdate="", score="85"),
                            row("Cross Cat", status="New candidate", sdate="2026-11-29", score="85")])  # 1 -> 3
        self.assertReconciles(res, 3)
        mid = res.draft("draft-midweek-followup.txt")
        self.assertIn("* Cross Cat - Plumber: New candidate, 3 days as of 2026-12-02", mid)
        self.assertNotIn("Too Early", mid)
        self.assertNotIn("Blank Day", mid)
        self.assertIn("1 application listed", mid)

    def test_midweek_conflict_that_crosses_by_wednesday_is_listed_once_and_still_needs_a_decision_on_monday(self):
        res = self.csv_run([row("Con Cat", status="New candidate", sdate="2026-11-29", score=""),
                            row("Con Cat", status="Offer Sent", sdate="2026-11-28")])
        self.assertReconciles(res, 2)
        self.assertEqual(self.bucket_of(res, "Con Cat"), 4)
        mid = res.draft("draft-midweek-followup.txt")
        self.assertEqual(mid.count("* Con Cat"), 1)
        self.assertIn("New candidate, 3 days", mid)
        self.assertIn("Next: Confirm the correct record.", mid)
        self.assertIn("2 applications listed", mid)

    # ---- the rule on small made-up files

    def test_score_that_contradicts_the_status_does_not_hide_a_candidate_past_the_threshold(self):
        res = self.csv_run([row("Con Tra", status="New candidate", sdate="2026-11-20", score="85")])
        self.assertReconciles(res, 1)
        b = self.block(res, "draft-dana-wu.txt", 1, "Con Tra - Plumber")
        self.assertIsNotNone(b)
        self.assertIn("New candidate for 10 days", b)
        self.assertIn("Next: Give the application a first look", b)
        self.assertOrder(b, "Why:", "Next:", "Note: Marked New candidate but has a score of 85")

    def test_data_problem_before_the_threshold_still_needs_a_decision(self):
        res = self.csv_run([row("Too Soon", status="New candidate", sdate="2026-11-29", score="85"),
                            row("Not Yet", status="Assessment Completed", sdate="2026-11-30", score="")])
        self.assertReconciles(res, 2)
        self.assertEqual(res.whole["needs attention"], 2)
        self.assertEqual(self.bucket_of(res, "Too Soon"), 4)
        self.assertEqual(self.bucket_of(res, "Not Yet"), 4)

    def test_cannot_tell_if_stuck_still_needs_a_decision_even_when_old(self):
        res = self.csv_run([row("Blank Day", sdate=""), row("Fut Ure", sdate="2026-12-25"), row("Bad Day", sdate="soon"),
                            row("Unk Nown", status="Phone Screen Done", sdate="2026-10-01")])
        self.assertReconciles(res, 4)
        self.assertEqual((res.whole["needs attention"], res.whole["stuck"]), (4, 0))

    def test_conflict_past_threshold_is_listed_once_in_the_section_of_its_past_row(self):
        res = self.csv_run([row("Con Cat", status="Interview Scheduled", sdate="2026-11-10"),
                            row("Con Cat", status="New candidate", sdate="2026-11-29", score="")])
        self.assertReconciles(res, 2)
        self.assertEqual((res.whole["confirm outcome"], res.whole["needs attention"]), (2, 0))
        b = self.block(res, "draft-dana-wu.txt", 3, "Con Cat - Plumber")
        self.assertIsNotNone(b)
        self.assertIn("Interview Scheduled, 20 days", b)
        self.assertIn("New candidate, 1 day", b)
        self.assertEqual(self.bucket_of(res, "Con Cat"), 3)

    def test_conflict_not_past_threshold_stays_in_needs_your_decision(self):
        res = self.csv_run([row("Con Cat", status="New candidate", sdate="2026-11-29", score=""),
                            row("Con Cat", status="Offer Sent", sdate="2026-11-28")])
        self.assertReconciles(res, 2)
        self.assertEqual((res.whole["needs attention"], res.whole["stuck"]), (2, 0))
        self.assertEqual(self.bucket_of(res, "Con Cat"), 4)

    def test_midweek_conflict_past_threshold_is_listed_once_with_both_rows_aged_to_midweek(self):
        res = self.csv_run([row("Con Cat", status="Assessment Completed", sdate="2026-11-25"),
                            row("Con Cat", status="Interview Requested", sdate="2026-11-27")])
        mid = res.draft("draft-midweek-followup.txt")
        self.assertEqual(mid.count("* Con Cat"), 1)
        self.assertIn("Assessment Completed, 7 days", mid)
        self.assertIn("Interview Requested, 5 days", mid)
        self.assertIn("Next: Confirm the correct record.", mid)


# ================================================================ empty and broken files

class EmptyAndBroken(BaseCase):
    def test_zero_byte_csv(self):
        p = self.tmp / "in.csv"
        p.write_bytes(b"")
        self.assertPlainError(self.run_tool(p), "empty")

    def test_csv_of_only_blank_lines_and_commas(self):
        p = self.tmp / "in.csv"
        p.write_text("\n\n,,,\n \n", encoding="utf-8")
        self.assertPlainError(self.run_tool(p), "empty")

    def test_headers_only_csv_says_there_are_no_applicants(self):
        res = self.csv_run([])
        self.assertPlainError(res, "no applicants")

    def test_headers_only_xlsx_says_there_are_no_applicants(self):
        res = self.xlsx_run([])
        self.assertPlainError(res, "no applicants")

    def test_headers_plus_blank_rows_only(self):
        res = self.csv_run([["", "", "", "", "", "", ""], []])
        self.assertPlainError(res, "no applicants")

    def test_xlsx_with_no_rows_at_all(self):
        res = self.xlsx_run([], header=None)
        self.assertPlainError(res, "empty")

    def test_zero_byte_xlsx(self):
        p = self.tmp / "in.xlsx"
        p.write_bytes(b"")
        self.assertPlainError(self.run_tool(p), "excel")

    def test_corrupt_xlsx(self):
        p = self.tmp / "in.xlsx"
        p.write_bytes(b"PK\x03\x04 this is not really a spreadsheet")
        self.assertPlainError(self.run_tool(p), "excel")

    def test_text_file_renamed_to_xlsx(self):
        p = self.tmp / "in.xlsx"
        p.write_text(",".join(HEADER) + "\n" + ",".join(row()) + "\n", encoding="utf-8")
        self.assertPlainError(self.run_tool(p), "excel", "csv")

    def test_zip_that_is_not_a_spreadsheet(self):
        p = self.tmp / "in.xlsx"
        with zipfile.ZipFile(p, "w") as z:
            z.writestr("hello.txt", "hi")
        self.assertPlainError(self.run_tool(p), "excel")

    def test_old_xls_or_other_extensions_get_guidance(self):
        for ext in (".xls", ".txt", ".numbers", ".pdf", ""):
            with self.subTest(ext=ext):
                p = self.tmp / ("in" + ext)
                p.write_bytes(b"whatever")
                res = self.run_tool(p)
                self.assertPlainError(res, ".csv", ".xlsx")

    def test_upper_case_extension_is_fine(self):
        p = self.tmp / "IN.CSV"
        write_csv(p, [row()])
        self.assertReconciles(self.run_tool(p), 1)

    def test_missing_file(self):
        res = self.run_tool(self.tmp / "nope.csv")
        self.assertPlainError(res, "can't find")

    def test_folder_instead_of_file(self):
        d = self.tmp / "folder.csv"
        d.mkdir()
        self.assertPlainError(self.run_tool(d), "can't find")

    def test_binary_garbage_with_csv_extension(self):
        p = self.tmp / "in.csv"
        p.write_bytes(bytes(random.Random(1).randrange(256) for _ in range(5000)))
        res = self.run_tool(p)
        self.assertEqual(res.rc, 1, res.stderr)
        self.assertTrue(res.stderr.startswith("Error: "))
        self.assertEqual(res.files, [])

    def test_nul_bytes_in_csv(self):
        p = self.tmp / "in.csv"
        p.write_bytes(b",".join(h.encode() for h in HEADER) + b"\n" + b"a\x00b,c,d,e,f,g,h\n")
        res = self.run_tool(p)
        self.assertNotIn("Traceback", res.stderr)
        self.assertIn(res.rc, (0, 1))

    def test_excel_style_cp1252_csv_keeps_accents(self):
        p = self.tmp / "in.csv"
        write_csv(p, [row("José Müller")], encoding="cp1252")
        res = self.run_tool(p)
        self.assertReconciles(res, 1)
        self.assertIn("José Müller", res.draft("draft-dana-wu.txt"))

    def test_utf16_csv_from_excel_gets_a_plain_message_or_works(self):
        p = self.tmp / "in.csv"
        write_csv(p, [row("Uni Code")], encoding="utf-16")
        res = self.run_tool(p)
        self.assertNotIn("Traceback", res.stderr)
        if res.rc == 0:
            self.assertReconciles(res, 1)
        else:
            self.assertTrue(res.stderr.startswith("Error: "))
            self.assertEqual(res.files, [])


# ================================================================ leftover drafts from an earlier run

class LeftoverDrafts(BaseCase):
    def good(self):
        p = self.tmp / "in.csv"
        write_csv(p, [row("Ann Ace", manager="Dana Wu")])
        return p

    def test_draft_of_a_manager_who_is_gone_is_removed_on_a_good_run(self):
        out = self.tmp / "out"
        out.mkdir()
        for n in ("draft-mike-torres.txt", "draft-dana-wu.txt", "draft-midweek-followup.txt", "draft-unassigned.txt"):
            (out / n).write_text("LAST WEEK")
        res = self.run_tool(self.good())
        self.assertEqual(res.rc, 0, res.stderr)
        self.assertEqual(res.files, ["draft-dana-wu.txt", "draft-midweek-followup.txt", "draft-unassigned.txt"])
        self.assertNotIn("LAST WEEK", res.all_text, "every remaining draft must be this week's")

    def test_only_draft_txt_files_are_touched(self):
        out = self.tmp / "out"
        (out / "sub").mkdir(parents=True)
        keep = {"notes.txt": "n", "draft.txt": "n", "draft-old.csv": "n", "my-draft-x.txt": "n", "DRAFT-UP.TXT": "n",
                "sub/draft-inside.txt": "n", "draft-mike-torres.txt.bak": "n"}
        for n, t in keep.items():
            (out / n).write_text(t)
        (out / "draft-mike-torres.txt").write_text("old")
        res = self.run_tool(self.good())
        self.assertEqual(res.rc, 0, res.stderr)
        for n in keep:
            self.assertTrue((out / n).exists(), f"{n} must not be deleted")
        self.assertFalse((out / "draft-mike-torres.txt").exists())

    def test_a_folder_named_like_a_draft_is_not_deleted(self):
        out = self.tmp / "out"
        (out / "draft-folder.txt").mkdir(parents=True)
        (out / "draft-folder.txt" / "x").write_text("x")
        res = self.run_tool(self.good())
        self.assertEqual(res.rc, 0, res.stderr)
        self.assertTrue((out / "draft-folder.txt" / "x").exists())

    def test_nothing_is_deleted_when_the_file_is_bad(self):
        out = self.tmp / "out"
        out.mkdir()
        (out / "draft-mike-torres.txt").write_text("LAST WEEK")
        bad = self.tmp / "bad.csv"
        bad.write_bytes(b"")
        res = self.run_tool(bad)
        self.assertEqual(res.rc, 1)
        self.assertEqual(res.draft("draft-mike-torres.txt"), "LAST WEEK")

    def test_nothing_is_deleted_when_columns_are_missing_or_no_applicants(self):
        out = self.tmp / "out"
        out.mkdir()
        (out / "draft-mike-torres.txt").write_text("LAST WEEK")
        for rows, header in (([["a"]], ["Candidate Name"]), ([], HEADER)):
            p = self.tmp / "bad.csv"
            write_csv(p, rows, header=header)
            self.assertEqual(self.run_tool(p).rc, 1)
            self.assertEqual((out / "draft-mike-torres.txt").read_text(), "LAST WEEK")

    def test_nothing_is_deleted_when_the_reconciliation_fails(self):
        out = self.tmp / "o"
        out.mkdir()
        (out / "draft-mike-torres.txt").write_text("LAST WEEK")
        real = stuck_digest.make_entries
        with mock.patch.object(stuck_digest, "make_entries", side_effect=lambda *a: real(*a)[:-1]), \
                mock.patch("sys.stderr", io.StringIO()), mock.patch("sys.stdout", io.StringIO()):
            rc = stuck_digest.main([str(self.good()), "--out", str(out)])
        self.assertEqual(rc, 1)
        self.assertEqual((out / "draft-mike-torres.txt").read_text(), "LAST WEEK")

    def test_nothing_is_deleted_when_saving_the_new_drafts_fails(self):
        out = self.tmp / "o"
        out.mkdir()
        (out / "draft-mike-torres.txt").write_text("LAST WEEK")
        real = Path.write_text

        def flaky(self_, *a, **k):
            if self_.name == "draft-midweek-followup.txt":
                raise PermissionError(13, "Permission denied")
            return real(self_, *a, **k)
        err = io.StringIO()
        with mock.patch.object(Path, "write_text", flaky), mock.patch("sys.stderr", err), mock.patch("sys.stdout", io.StringIO()):
            rc = stuck_digest.main([str(self.good()), "--out", str(out)])
        self.assertEqual(rc, 1)
        self.assertTrue(err.getvalue().startswith("Error: "))
        self.assertEqual((out / "draft-mike-torres.txt").read_text(), "LAST WEEK")

    def test_rerunning_the_same_file_gives_the_same_folder(self):
        p = self.good()
        a = self.run_tool(p)
        before = {n: a.draft(n) for n in a.files}
        b = self.run_tool(p)
        self.assertEqual(before, {n: b.draft(n) for n in b.files})

    def test_a_manager_who_comes_back_next_week_gets_a_fresh_draft(self):
        p = self.tmp / "w1.csv"
        write_csv(p, [row("Ann Ace", manager="Dana Wu"), row("Bo Bee", manager="Mike Torres")])
        self.assertIn("draft-mike-torres.txt", self.run_tool(p).files)
        write_csv(p, [row("Ann Ace", manager="Dana Wu")])
        self.assertNotIn("draft-mike-torres.txt", self.run_tool(p).files)
        write_csv(p, [row("Cy Cee", manager="Mike Torres")])
        res = self.run_tool(p)
        self.assertIn("Cy Cee", res.draft("draft-mike-torres.txt"))
        self.assertNotIn("Bo Bee", res.all_text)


# ================================================================ output problems

class OutputProblems(BaseCase):
    def test_output_folder_is_actually_a_file(self):
        p = self.tmp / "in.csv"
        write_csv(p, [row()])
        (self.tmp / "out").write_text("i am a file")
        res = self.run_tool(p)
        self.assertEqual(res.rc, 1)
        self.assertTrue(res.stderr.startswith("Error: "), res.stderr)
        self.assertIn("folder", res.stderr.lower())

    def test_output_folder_is_created_when_missing_even_if_nested(self):
        p = self.tmp / "in.csv"
        write_csv(p, [row()])
        res = self.run_tool(p, out="a/b/c")
        self.assertEqual(res.rc, 0, res.stderr)

    def test_managers_whose_names_differ_only_in_case_share_one_draft(self):
        res = self.csv_run([row("Ann Ace", manager="Dana Wu"), row("Bo Bee", manager="dana wu"), row("Cy Cee", manager="DANA  WU")])
        self.assertReconciles(res, 3)
        self.assertEqual(res.manager_drafts, ["draft-dana-wu.txt", "draft-unassigned.txt"])  # one manager + Unassigned
        for n in ("Ann Ace", "Bo Bee", "Cy Cee"):
            self.assertIn(n, res.draft("draft-dana-wu.txt"))

    def test_managers_whose_file_names_would_collide_each_get_a_draft(self):
        res = self.csv_run([row("Ann Ace", manager="Dana Wu"), row("Bo Bee", manager="Dana-Wu"), row("Cy Cee", manager="Dana_Wu!")])
        self.assertReconciles(res, 3)
        self.assertEqual(len(res.manager_drafts), 4, res.files)  # three managers + Unassigned
        text = "\n".join(res.draft(d) for d in res.manager_drafts)  # not the midweek file, which repeats items on purpose
        for n in ("Ann Ace", "Bo Bee", "Cy Cee"):
            self.assertEqual(text.count("* " + n + " -"), 1)

    def test_manager_name_with_slashes_and_odd_characters_cannot_escape_the_folder(self):
        res = self.csv_run([row("Ann Ace", manager="../../evil"), row("Bo Bee", manager="???"), row("Cy Cee", manager="!!!")])
        self.assertReconciles(res, 3)
        self.assertFalse((self.tmp / "evil").exists())
        self.assertEqual(len(res.manager_drafts), 4, res.files)  # 3 managers + Unassigned

    def test_unassigned_draft_is_written_even_when_nobody_is_unassigned(self):
        res = self.csv_run([row()])
        self.assertIn("draft-unassigned.txt", res.files)

    def test_unexpected_internal_error_is_a_plain_message_not_a_traceback(self):
        p = self.tmp / "in.csv"
        write_csv(p, [row()])
        err, out = io.StringIO(), io.StringIO()
        with mock.patch.object(stuck_digest, "run", side_effect=ZeroDivisionError("boom")), \
                mock.patch("sys.stderr", err), mock.patch("sys.stdout", out):
            rc = stuck_digest.main([str(p), "--out", str(self.tmp / "o")])
        self.assertEqual(rc, 1)
        self.assertTrue(err.getvalue().startswith("Error: "))
        self.assertIn("nothing was emailed", err.getvalue().lower())
        self.assertNotIn("Traceback", err.getvalue())

    def test_reconciliation_failure_is_a_plain_message(self):
        p = self.tmp / "in.csv"
        write_csv(p, [row()])
        err = io.StringIO()
        real = stuck_digest.make_entries
        with mock.patch.object(stuck_digest, "make_entries", side_effect=lambda *a: real(*a)[:-1]), \
                mock.patch("sys.stderr", err), mock.patch("sys.stdout", io.StringIO()):  # one application goes missing
            rc = stuck_digest.main([str(p), "--out", str(self.tmp / "o")])
        self.assertEqual(rc, 1)
        self.assertTrue(err.getvalue().startswith("Error: "))
        self.assertIn("did not add up", err.getvalue())
        self.assertFalse((self.tmp / "o").exists(), "nothing should be written")


# ================================================================ big files

def big_rows(n, seed=7):
    rnd = random.Random(seed)
    statuses = ["Assessment Completed", "Send Assessment", "New candidate", "Interview Requested", "Offer Sent",
                "Interview Scheduled", "Rejected"]
    jobs = ["Plumber", "Electrician", "HVAC Technician", "Office Assistant", "Welder"]
    mgrs = [f"Manager {i:02d}" for i in range(25)] + [""]
    rows = []
    for i in range(n):
        st = rnd.choice(statuses)
        d = date(2026, 11, 30) - timedelta(days=rnd.randrange(0, 40))
        score = "" if st in ("New candidate", "Send Assessment") else str(rnd.randrange(40, 100))
        rows.append(row(f"Person {i:05d}", job=rnd.choice(jobs), manager=rnd.choice(mgrs), status=st,
                        sdate=d.isoformat(), score=score))
    # sprinkle in messy cases
    for i in range(0, n, 97):
        rows[i][5] = ""                       # blank date
    for i in range(1, n, 101):
        rows[i][5] = "garbage"                # unparseable date
    for i in range(2, n, 103):
        rows[i][4] = "Mystery Status"         # unknown status
    for i in range(3, n, 50):
        rows.append(list(rows[i]))            # exact duplicates
    for i in range(4, n, 120):
        other = list(rows[i])
        other[4] = "Offer Sent" if other[4] != "Offer Sent" else "New candidate"
        rows.append(other)                    # conflicting rows
    return rows


class BigFiles(BaseCase):
    def test_10000_row_csv(self):
        rows = big_rows(10000)
        p = self.tmp / "big.csv"
        write_csv(p, rows)
        t = time.time()
        res = self.run_tool(p)
        secs = time.time() - t
        self.assertReconciles(res, len(rows))
        self.assertGreater(len(rows), 10000)
        self.assertGreater(res.whole["folded"], 100)
        self.assertGreater(res.whole["needs attention"], 100)
        self.assertGreaterEqual(len(res.manager_drafts), 26)
        self.assertLess(secs, 60, f"10,000 rows took {secs:.0f}s")
        print(f"\n    [10,000-row csv: {len(rows)} rows in {secs:.1f}s]", end="")

    def test_10000_row_xlsx(self):
        rows = big_rows(10000)
        rows = [[date.fromisoformat(r[5]) if re.fullmatch(r"\d{4}-\d\d-\d\d", r[5]) else r[5] if i == 5 else r[i]
                 for i in range(7)] for r in rows]
        p = self.tmp / "big.xlsx"
        write_xlsx(p, [[r[0], r[1], r[2], r[3], r[4], r[5], r[6]] for r in rows])
        t = time.time()
        res = self.run_tool(p)
        secs = time.time() - t
        self.assertReconciles(res, len(rows))
        self.assertLess(secs, 60, f"10,000 rows took {secs:.0f}s")
        print(f"\n    [10,000-row xlsx: {len(rows)} rows in {secs:.1f}s]", end="")

    def test_10000_rows_all_one_manager_all_stuck(self):
        rows = [row(f"Same {i:05d}", sdate="2026-11-01") for i in range(10000)]
        p = self.tmp / "one.csv"
        write_csv(p, rows)
        t = time.time()
        res = self.run_tool(p)
        secs = time.time() - t
        self.assertReconciles(res, 10000)
        self.assertEqual(res.whole["stuck"], 10000)
        self.assertLess(secs, 60, f"took {secs:.0f}s")

    def test_10000_rows_all_needing_attention(self):
        rows = [row(f"Flag {i:05d}", sdate="") for i in range(10000)]
        p = self.tmp / "flag.csv"
        write_csv(p, rows)
        res = self.run_tool(p)
        self.assertReconciles(res, 10000)
        self.assertEqual(res.whole["needs attention"], 10000)

    def test_10000_rows_that_are_all_the_same_row(self):
        p = self.tmp / "same.csv"
        write_csv(p, [row("Only One")] * 10000)
        res = self.run_tool(p)
        self.assertReconciles(res, 10000)
        self.assertEqual((res.whole["apps"], res.whole["folded"]), (1, 9999))
        self.assertIn("appeared 10000 times", res.draft("draft-dana-wu.txt"))

    def test_5000_conflicting_pairs(self):
        rows = []
        for i in range(5000):
            rows += [row(f"Pair {i:05d}", status="New candidate", score=""), row(f"Pair {i:05d}", status="Offer Sent")]
        p = self.tmp / "pairs.csv"
        write_csv(p, rows)
        res = self.run_tool(p)
        self.assertReconciles(res, 10000)
        self.assertEqual((res.whole["stuck"], res.whole["needs attention"]), (10000, 0))


if __name__ == "__main__":
    unittest.main(verbosity=2)
