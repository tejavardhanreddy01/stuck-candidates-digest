#!/usr/bin/env python3
"""Stuck-candidates digest: turn a Discovered export into ready-to-send drafts.

Usage: python3 stuck_digest.py EXPORT_FILE --as-of YYYY-MM-DD --out FOLDER

Rules live in DEFINITION.md and DECISIONS.md. Standard library only.
Nothing is ever emailed: the tool only writes plain-text drafts.
"""
import argparse
import csv
import io
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta
from pathlib import Path

# ---------------------------------------------------------------- rules

# status -> (waiting on, threshold in days). Order here is the known list.
HIRING, CANDIDATE, NOBODY, EXCLUDED = "Hiring team", "Candidate", "Hiring manager", "Excluded"
STATUSES = {
    "assessment completed": ("Assessment Completed", HIRING, 2),
    "send assessment": ("Send Assessment", HIRING, 2),
    "new candidate": ("New candidate", HIRING, 3),
    "interview requested": ("Interview Requested", CANDIDATE, 7),
    "offer sent": ("Offer Sent", CANDIDATE, 7),
    "interview scheduled": ("Interview Scheduled", NOBODY, 7),
    "rejected": ("Rejected", EXCLUDED, None),
}
RULE = {v[0]: v for v in STATUSES.values()}  # status name -> (name, waiting on, threshold)
OWNER_RANK = {HIRING: 0, CANDIDATE: 1, NOBODY: 2}  # which section a conflict goes in when rows disagree
OFFER_DECIDE_DAYS = 14
STALE_FILE_DAYS = 7
MIDWEEK_OFFSET_DAYS = 2
INTERNAL = "--- internal check, do not send below this line ---"

REQUIRED = ["Candidate Name", "Email", "Job Title", "Hiring Manager",
            "Status", "Status Date", "Assessment Score"]
NEXT_ACTION = {
    "Assessment Completed": "Review the assessment and reply to the candidate.",
    "Send Assessment": "Send the assessment to the candidate.",
    "New candidate": "Give the application a first look and decide the next step.",
}
REMINDER = {
    "Interview Requested": ("Hi {first}, just checking in. We'd still love to talk with you about the "
                            "{job} role. Could you book a time for your interview when you get a chance?"),
    "Offer Sent": ("Hi {first}, just checking in on the offer we sent for the {job} role. "
                   "Please let us know if you have any questions or when we can expect your answer."),
}
SCORE_NEEDS_STATUS = {"Assessment Completed", "Interview Requested", "Interview Scheduled", "Offer Sent"}


class UserError(Exception):
    """A problem the office manager can fix; shown without a traceback."""


# ---------------------------------------------------------------- reading files

def norm_header(h):
    return re.sub(r"\s+", "", str(h)).lower()


def read_csv(path):
    """Rows of a .csv. Accepts UTF-8, UTF-16 and Windows-1252 (what Excel on Windows often saves)."""
    data = Path(path).read_bytes()
    try:
        if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
            text = data.decode("utf-16")
        else:
            try:
                text = data.decode("utf-8-sig")
            except UnicodeDecodeError:
                text = data.decode("cp1252")
        return list(csv.reader(io.StringIO(text, newline="")))
    except (UnicodeDecodeError, csv.Error):
        raise UserError("I couldn't read this file as a .csv. It may be damaged or not a spreadsheet at all. "
                        "Try opening it in Excel and saving it again as .csv or .xlsx.")


XLSX_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
           "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
           "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}
BUILTIN_DATE_FMTS = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(range(50, 59))


def col_index(ref):
    letters = re.match(r"[A-Z]+", ref).group()
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1


def read_xlsx(path):
    """First sheet of an .xlsx as a list of rows. Date cells come back as date objects."""
    with zipfile.ZipFile(path) as z:
        def parse(name):
            return ET.fromstring(z.read(name))

        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in parse("xl/sharedStrings.xml").findall("m:si", XLSX_NS):
                shared.append("".join(t.text or "" for t in si.iter("{%s}t" % XLSX_NS["m"])))

        date_styles = set()
        if "xl/styles.xml" in z.namelist():
            styles = parse("xl/styles.xml")
            custom = {}
            for nf in styles.iterfind("m:numFmts/m:numFmt", XLSX_NS):
                code = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", nf.get("formatCode", "")).lower()
                custom[int(nf.get("numFmtId"))] = bool(re.search(r"[ymd]", code))
            for i, xf in enumerate(styles.iterfind("m:cellXfs/m:xf", XLSX_NS)):
                fid = int(xf.get("numFmtId", 0))
                if fid in BUILTIN_DATE_FMTS or custom.get(fid):
                    date_styles.add(i)

        wb = parse("xl/workbook.xml")
        first = wb.find("m:sheets/m:sheet", XLSX_NS)
        if first is None:
            raise UserError("The spreadsheet has no sheets in it.")
        rid = first.get("{%s}id" % XLSX_NS["r"])
        target = next(r.get("Target") for r in parse("xl/_rels/workbook.xml.rels").findall("pr:Relationship", XLSX_NS)
                      if r.get("Id") == rid)
        sheet = parse(target.lstrip("/") if target.startswith("/") else "xl/" + target)

        rows = []
        for row in sheet.iterfind("m:sheetData/m:row", XLSX_NS):
            cells = {}
            for c in row.findall("m:c", XLSX_NS):
                t, v = c.get("t"), c.find("m:v", XLSX_NS)
                if t == "inlineStr":
                    val = "".join(x.text or "" for x in c.iter("{%s}t" % XLSX_NS["m"]))
                elif v is None or v.text is None:
                    continue
                elif t == "s":
                    val = shared[int(v.text)]
                elif t in ("str", "e"):
                    val = v.text
                elif t == "b":
                    val = "TRUE" if v.text == "1" else "FALSE"
                else:
                    num = float(v.text)
                    if int(c.get("s", 0)) in date_styles:
                        try:
                            val = date(1899, 12, 30) + timedelta(days=int(num))
                        except (OverflowError, ValueError):
                            val = v.text  # not a real calendar date; it is flagged later
                    else:
                        val = int(num) if num == int(num) else num
                cells[col_index(c.get("r"))] = val
            rows.append([cells.get(i, "") for i in range(max(cells) + 1)] if cells else [])
        return rows


def load_rows(path):
    p = Path(path)
    if not p.is_file():
        raise UserError(f"I can't find the file {path}.")
    ext = p.suffix.lower()
    if ext not in (".csv", ".xlsx"):
        raise UserError("This tool reads .csv or .xlsx files. Please export from Discovered in one of those formats "
                        "(an old .xls file can be opened in Excel and saved as .xlsx).")
    try:
        return read_csv(p) if ext == ".csv" else read_xlsx(p)
    except UserError:
        raise
    except OSError as err:
        raise UserError(f"I couldn't open {p.name}. If it is open in another program, close it and try again. "
                        f"({err.strerror or err})")
    except (zipfile.BadZipFile, KeyError, ET.ParseError, StopIteration, ValueError, IndexError, AttributeError, TypeError):
        raise UserError("This doesn't look like a working Excel (.xlsx) file. It may be damaged, password-protected, "
                        "or a different kind of file that was renamed. Try opening it in Excel and saving it again "
                        "as .xlsx or .csv.")


# ---------------------------------------------------------------- cleaning values

# slash dates are US month/day; a time of day after the date is ignored
DATE_FORMATS = ["%Y-%m-%d", "%d %b %Y", "%d %B %Y", "%m/%d/%Y", "%Y-%m-%d %H:%M:%S", "%m/%d/%y"]


def parse_date(v):
    """Return (date or None, problem or None). problem is 'missing' or 'unparseable'."""
    if isinstance(v, date):
        return v, None
    s = str(v).strip()
    if not s:
        return None, "missing"
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt).date(), None
        except ValueError:
            pass
    return None, "unparseable"


def clean_score(v):
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return str(v).strip()


def build_records(raw_rows):
    if not raw_rows or not any(any(str(c).strip() for c in r) for r in raw_rows):
        raise UserError("The file is empty: I found no header row or applicants.")
    header_pos = next(i for i, r in enumerate(raw_rows) if any(str(c).strip() for c in r))
    names = [norm_header(h) for h in raw_rows[header_pos]]
    missing = [h for h in REQUIRED if norm_header(h) not in names]
    if missing:
        pretty = ", ".join(missing)
        filled = [c for c in raw_rows[header_pos] if str(c).strip()]
        if len(filled) == 1 and re.search(r"[;\t]", str(filled[0])):
            raise UserError("The file looks like it is separated by semicolons or tabs instead of commas, so I can't "
                            "find the columns. In Excel, use Save As and choose \"CSV (Comma delimited)\", or send the "
                            ".xlsx file instead.")
        raise UserError(f"The file is missing these columns: {pretty}. "
                        "Please re-export from Discovered with all columns and try again.")
    idx = {norm_header(h): names.index(norm_header(h)) for h in REQUIRED}

    records, blank = [], 0
    for n, r in enumerate(raw_rows[header_pos + 1:], start=header_pos + 2):
        if not any(str(c).strip() for c in r):
            blank += 1  # a completely blank line is not an application, but it is counted in the reconciliation line
            continue

        def get(h):
            i = idx[norm_header(h)]
            return r[i] if i < len(r) else ""

        status_raw = str(get("status")).strip()
        known = STATUSES.get(re.sub(r"\s+", " ", status_raw).lower())
        d, problem = parse_date(get("status date"))
        records.append({
            "row": n,
            "name": re.sub(r"\s+", " ", str(get("candidate name")).strip()),
            "email": str(get("email")).strip(),
            "job": re.sub(r"\s+", " ", str(get("job title")).strip()),
            "manager": re.sub(r"\s+", " ", str(get("hiring manager")).strip()),
            "status_raw": status_raw,
            "status": known[0] if known else None,
            "date": d,
            "date_raw": str(get("status date")).strip(),
            "date_problem": problem,
            "score": clean_score(get("assessment score")),
        })
    if not records:
        raise UserError("The file has the column headings but no applicants under them, so there is nothing to scan. "
                        "Please check you exported the right week from Discovered.")
    return records, blank


# ---------------------------------------------------------------- classification

def fold(s):
    return re.sub(r"\s+", " ", s).strip().casefold()


def exact_key(r):
    return tuple(fold(str(r[k])) for k in ("name", "email", "job", "manager", "status_raw", "score")) + (
        r["date"] or fold(r["date_raw"]),)


def person_job_key(r):
    who_ = fold(r["email"]) or fold(r["name"])
    if not who_:
        return ("no name or email, row", r["row"])  # nothing identifies this person, so never merge it with another row
    return (who_, fold(r["job"]))


def make_entries(records, as_of):
    """Collapse exact duplicates, group conflicts, add flags and age. One entry per distinct row."""
    groups = {}
    for r in records:
        groups.setdefault(person_job_key(r), []).append(r)

    entries = []
    for group_no, members in enumerate(groups.values()):
        distinct = {}
        for r in members:
            distinct.setdefault(exact_key(r), []).append(r)
        conflict = len(distinct) > 1
        group_entries = []
        for dup_rows in distinct.values():
            e = dict(dup_rows[0])
            e["row_manager"] = e["manager"]  # what this row itself says, kept for the conflict display
            e["rows"] = [x["row"] for x in dup_rows]
            e["flags"] = []
            e["conflict"] = group_no if conflict else None
            e["age"] = (as_of - e["date"]).days if e["date"] else None
            group_entries.append(e)
        # a conflict group is listed once, under its one named manager; otherwise it goes to Unassigned
        named = {fold(e["manager"]): e["manager"] for e in group_entries if e["manager"]}
        owner = next(iter(named.values())) if len(named) == 1 else ""
        for e in group_entries:
            if conflict:
                e["manager"] = owner
        entries.extend(group_entries)

    spelling = {}  # "Dana Wu", "dana wu" and "DANA  WU" are one manager: use the first spelling seen
    for e in entries:
        if e["manager"]:
            e["manager"] = spelling.setdefault(fold(e["manager"]), e["manager"])
        add_flags(e, as_of)
    return entries


def add_flags(e, as_of):
    f = e["flags"]
    st = e["status"]
    if e["conflict"] is not None:
        f.append("Conflicting rows for the same candidate and job. Both are shown, neither is picked. "
                 "Please tell us which one is right.")
    if e["date_problem"] == "missing":
        f.append("No status date, so we can't tell how long this has been waiting. Please confirm where they are.")
    elif e["date_problem"] == "unparseable":
        f.append(f"The status date \"{e['date_raw']}\" could not be read. Please confirm the date.")
    elif e["age"] is not None and e["age"] < 0:
        f.append(f"The status date ({e['date']:%Y-%m-%d}) is after the scan date. Please confirm the date.")
    if st is None and not e["status_raw"]:
        f.append("No status in the file. Please confirm where they are.")
    elif st is None:
        f.append(f"Status \"{e['status_raw']}\" is not one this tool knows. Please confirm where they are.")
    if not e["name"] and not e["email"]:
        f.append(f"No name or email on this row (row {e['rows'][0]} of the file), so we can't tell who this is. "
                 "Please check the original export.")
    if e["score"] and st == "New candidate":
        f.append(f"Marked New candidate but has a score of {e['score']}. Either the score is a mistake or the "
                 "status was never updated. Please confirm the status.")
    if e["score"] and st == "Send Assessment":
        f.append(f"Marked Send Assessment but has a score of {e['score']}. The status may not have been moved to "
                 "Assessment Completed. Please confirm the status.")
    if not e["score"] and st == "Assessment Completed":
        f.append("Assessment Completed with no score. Please confirm the score, review is waiting on it.")
    if not e["score"] and st in ("Interview Requested", "Interview Scheduled", "Offer Sent"):
        f.append("No assessment score on record. Please confirm assessment was done or not required for this job.")


def cannot_decide(e):
    """True when we truly can't tell whether this is stuck: unknown status, or a date that is blank, unreadable or in the future."""
    return e["status"] is None or e["age"] is None or e["age"] < 0


def past_threshold(e):
    if cannot_decide(e):
        return False
    threshold = RULE[e["status"]][2]
    return threshold is not None and e["age"] >= threshold


def classify(e):
    """The one bucket a single (non-conflicting) entry lives in.

    A data problem never hides a candidate who is past the threshold: they stay in the stuck or confirm list and the
    problem is a note under them. Only "can't tell if they're stuck" and "has a data problem but isn't past the
    threshold yet" go to needs attention.
    """
    if e["status"] == "Rejected":
        return "rejected"
    if cannot_decide(e):
        return "attention"
    if past_threshold(e):
        return "confirm" if RULE[e["status"]][1] == NOBODY else "stuck"
    return "attention" if e["flags"] else "not_yet"


def assign_buckets(entries):
    """Set e["bucket"] on every entry. Rows that conflict are placed together, as one unit, so nobody is listed twice.

    A conflicting group goes in the main lists if any of its rows is past its threshold (e["lead"] is that row, only
    used to choose the section; the tool still never picks which record is right). Otherwise it needs a decision.
    """
    groups = {}
    for e in entries:
        if e["conflict"] is None:
            e["lead"], e["bucket"] = None, classify(e)
        else:
            groups.setdefault(e["conflict"], []).append(e)
    for mates in groups.values():
        past = [m for m in mates if past_threshold(m)]
        lead, bucket = None, "attention"
        if past:
            lead = min(past, key=lambda m: (OWNER_RANK[RULE[m["status"]][1]], -m["age"]))
            bucket = "confirm" if RULE[lead["status"]][1] == NOBODY else "stuck"
        for m in mates:
            m["lead"], m["bucket"] = lead, bucket


# ---------------------------------------------------------------- writing drafts

def first_name(name):
    return name.split(" ")[0] if name else "there"


def plural(n, word):
    return f"{n} {word}" + ("" if n == 1 else "s")


def who(e):
    s = f"{e['name'] or '(no name)'} - {e['job'] or '(no job)'}"
    return s


def email_line(email):
    return f"    Email: {email or '(no email in the file)'}"


def row_note(e):
    note = []
    if len(e["rows"]) > 1:
        note.append(f"appeared {len(e['rows'])} times in the file (rows {', '.join(map(str, e['rows']))})")
    else:
        note.append(f"row {e['rows'][0]}")
    return "; ".join(note)


def note_lines(e):
    """Data problems, as small notes under a candidate who is already listed with a reason, days and next action."""
    return [f"    Note: {f}" for f in e["flags"]] + ([f"    Note: {row_note(e)}."] if len(e["rows"]) > 1 else [])


def stuck_lines(e):
    st = e["status"]
    _, owner, threshold = RULE[st]
    lines = [f"* {who(e)}", email_line(e["email"]),
             f"    Why: {st} for {plural(e['age'], 'day')} (since {e['date']:%Y-%m-%d}), waiting on the {owner.lower()}.",
             f"    Next: {NEXT_ACTION.get(st, '')}".rstrip()]
    if st == "Offer Sent" and e["age"] >= OFFER_DECIDE_DAYS:
        lines[3] = "    Next: Decide: extend, withdraw or close."
    elif owner == CANDIDATE:
        lines[3] = "    Next: Nudge the candidate to move forward."
        lines.append("    Suggested reminder to the candidate: " + REMINDER[st].format(
            first=first_name(e["name"]), job=e["job"] or "open"))
    return lines + note_lines(e)


def confirm_lines(e):
    return [f"* {who(e)}", email_line(e["email"]),
            f"    Why: Interview Scheduled for {plural(e['age'], 'day')} (since {e['date']:%Y-%m-%d}). "
            "The file has no interview date, so it may have happened with no outcome recorded.",
            "    Next: Confirm the interview outcome and update the status."] + note_lines(e)


def list_units(items):
    """Group the entries so a candidate is listed once: conflicting rows form one unit, everything else is its own."""
    units, by_conflict = [], {}
    for e in items:
        if e["conflict"] is None:
            units.append([e])
        elif e["conflict"] in by_conflict:
            by_conflict[e["conflict"]].append(e)
        else:
            by_conflict[e["conflict"]] = [e]
            units.append(by_conflict[e["conflict"]])
    return units


def unit_lead(unit):
    """The row that decides which list a unit is in (itself, unless it is a group of conflicting rows)."""
    return unit[0]["lead"] or unit[0]


def conflict_row_line(m):
    status = m["status_raw"] or "(blank)"
    if m["age"] is not None and m["age"] >= 0:
        when = f"{status}, {plural(m['age'], 'day')} (since {m['date']:%Y-%m-%d})"
    else:
        shown = m["date"].strftime("%Y-%m-%d") if m["date"] else m["date_raw"] or "(blank)"
        when = f"{status}, status date {shown}, age unknown"
    return f"      - row {', '.join(map(str, m['rows']))}: manager {m['row_manager'] or '(blank)'}; status {when}; " \
           f"score {m['score'] or '(blank)'}"


def conflict_lines(unit):
    """Conflicting rows: both shown with status and age, neither picked. Past threshold: the next action is to confirm
    the correct record and the conflict itself is the small note. Otherwise it needs a decision, so it is the reason."""
    e = unit[0]
    out = [f"* {e['name']} - {e['job']}: conflicting rows", email_line(next((m["email"] for m in unit if m["email"]), ""))]
    past = [m for m in unit if past_threshold(m)]
    if past:
        out.append("    Why: Past its threshold on at least one row: " + "; ".join(
            f"{m['status']} for {plural(m['age'], 'day')} (since {m['date']:%Y-%m-%d})" for m in past) + ".")
        out += [conflict_row_line(m) for m in unit]
        out += ["    Next: Confirm the correct record.", "    Note: " + e["flags"][0]]
    else:
        out.append("    Why: " + e["flags"][0])
        out += [conflict_row_line(m) for m in unit]
    for m in unit:  # any other problem on one of the rows, such as a score that contradicts its status
        out += [f"    Note (row {', '.join(map(str, m['rows']))}): {f}" for f in m["flags"][1:]]
    return out


def unit_lines(unit):
    if unit[0]["conflict"] is not None:
        return conflict_lines(unit)
    return confirm_lines(unit[0]) if unit[0]["bucket"] == "confirm" else stuck_lines(unit[0])


def attention_lines(items):
    units = []
    for u in list_units(items):
        ages = [m["age"] for m in u if m["age"] is not None and m["age"] >= 0]
        units.append((max(ages) if ages else None, u))
    units.sort(key=lambda t: (t[0] is None, -(t[0] or 0)))  # longest wait first, no usable date last

    out = []
    for _, group in units:
        e = group[0]
        if e["conflict"] is not None:
            out += conflict_lines(group)
            continue
        out.append(f"* {who(e)} ({row_note(e)})")
        out.append(email_line(e["email"]))
        for flag in e["flags"]:
            out.append("    Why: " + flag)
        if e["age"] is not None and e["age"] >= 0 and e["status"]:
            out.append(f"    Status: {e['status']} since {e['date']:%Y-%m-%d} ({plural(e['age'], 'day')})")
    return out


def owner_table():
    lines = ["Who each status is waiting on:"]
    for name, owner, thr in STATUSES.values():
        rule = "never listed" if thr is None else ("to confirm the outcome, no stuck label, listed at 7+ days" if owner == NOBODY
                                                   else f"stuck at {thr}+ days")
        if name == "Offer Sent":
            rule = f"reminder at 7+ days, decide at {OFFER_DECIDE_DAYS}+ days"
        lines.append(f"  {name}: {owner} ({rule})")
    return lines


def section(title, lines, empty):
    return ["", title, "-" * len(title)] + (lines or [empty])


def count_line(label, buckets):
    total = sum(len(v) for v in buckets.values())
    return (f"Reconciliation ({label}): {plural(total, 'application')} = {len(buckets['stuck'])} stuck + "
            f"{len(buckets['confirm'])} confirm outcome + {len(buckets['attention'])} needs attention + "
            f"{len(buckets['not_yet'])} not yet stuck + {len(buckets['rejected'])} rejected.")


def footer(as_of, stale, recon_lines):
    out = ["", INTERNAL, ""]
    out += recon_lines
    out += [""] + owner_table()
    out += ["", f"Ages are calendar days (weekends included) from each candidate's own status date to {as_of:%Y-%m-%d}.",
            "Dates written with slashes in a .csv are read as month/day/year (US).",
            "Score never decides whether someone is stuck. Rejected candidates are never listed."]
    if stale:
        out += ["", stale]
    return out


def manager_draft(manager, bs, as_of, stale, recon):
    unassigned = manager == ""
    stuck = sorted(list_units(bs["stuck"]), key=lambda u: -unit_lead(u)["age"])
    hiring = [u for u in stuck if RULE[unit_lead(u)["status"]][1] == HIRING]
    cand = [u for u in stuck if RULE[unit_lead(u)["status"]][1] == CANDIDATE]
    confirm = sorted(list_units(bs["confirm"]), key=lambda u: -unit_lead(u)["age"])
    out = []
    if unassigned:
        out += ["To: Office manager",
                "Subject: Applications with no hiring manager, please help find the owner", "",
                "Hi,", "",
                "These applications have no hiring manager in the export. Could you find out who owns each job "
                "(for example Electrician) and pass the details on? Everything below is waiting on that."]
    else:
        out += [f"To: {manager}",
                f"Subject: Candidates waiting on you this week ({as_of:%Y-%m-%d})", "",
                f"Hi {first_name(manager)},", "",
                f"Here is your list from the scan on {as_of:%Y-%m-%d}. When you have a moment, "
                "these are the candidates that could use a look."]
    out += section("1. Waiting on the hiring team (please look first, aim for within 48 hours)",
                   [l for u in hiring for l in unit_lines(u)], "Nothing here.")
    out += section("2. Waiting on the candidate (a gentle nudge helps)",
                   [l for u in cand for l in unit_lines(u)], "Nothing here.")
    out += section("3. Interviews to confirm (scheduled a week or more ago)",
                   [l for u in confirm for l in unit_lines(u)], "Nothing here.")
    out += section("4. Needs your decision (we can't tell yet whether they're stuck, longest waiting first)",
                   attention_lines(bs["attention"]), "Nothing here.")
    out += ["", "Thank you!"]
    out += footer(as_of, stale, [recon])
    return "\n".join(out) + "\n"


def midweek_draft(by_mgr, as_of, stale):
    wed = as_of + timedelta(days=MIDWEEK_OFFSET_DAYS)
    scan_day = f"{as_of:%A}"
    blocks, shown = [], 0
    for manager, bs in by_mgr.items():
        if manager == "":
            continue
        items = []
        # Hiring-team items already past their threshold, then those crossing it by midweek. Data problems do not
        # matter here (they are a note), but a row we can't date or don't know the status of can't be judged.
        for u in list_units(bs["stuck"]) + [[e] for e in bs["not_yet"]] + list_units(bs["attention"]):
            rows = [m for m in u if not cannot_decide(m) and RULE[m["status"]][1] == HIRING
                    and m["age"] + MIDWEEK_OFFSET_DAYS >= RULE[m["status"]][2]]
            if not rows:
                continue
            lead = max(rows, key=lambda m: m["age"])
            thr = RULE[lead["status"]][2]
            if lead["age"] >= thr:
                items.append((0, u, "", lead["age"]))
            else:
                items.append((1, u, f" (reaches the {thr}-day mark by then)", lead["age"]))
        if not items:
            continue
        shown += sum(len(u) for _, u, _, _ in items)
        items.sort(key=lambda t: (t[0], -t[3]))
        b = [f"To: {manager}", f"Subject: Quick midweek check-in ({wed:%Y-%m-%d})", "",
             f"Hi {first_name(manager)},", "",
             f"A friendly note from {scan_day}'s scan, ignore if already handled. "
             "These are still waiting on a first look or a reply:", ""]
        for _, u, why, _ in items:
            e = u[0]
            if e["conflict"] is not None:
                rows = "; ".join(f"{m['status_raw'] or '(blank)'}, "
                                 + (plural(m["age"] + MIDWEEK_OFFSET_DAYS, "day") if m["age"] is not None and m["age"] >= 0
                                    else "age unknown") for m in u)
                b.append(f"* {e['name']} - {e['job']}: conflicting rows ({rows}) as of {wed:%Y-%m-%d}{why}.")
                b.append(email_line(next((m["email"] for m in u if m["email"]), "")))
                b.append("    Next: Confirm the correct record.")
                b.append("    Note: " + e["flags"][0])
                continue
            days = e["age"] + MIDWEEK_OFFSET_DAYS
            b.append(f"* {who(e)}: {e['status']}, {plural(days, 'day')} as of {wed:%Y-%m-%d}{why}.")
            b.append(email_line(e["email"]))
            b.append(f"    Next: {NEXT_ACTION[e['status']]}")
            b += note_lines(e)
        b += ["", "Thank you!"]
        blocks.append("\n".join(b))
    body = ("\n\n" + "-" * 60 + "\n\n").join(blocks) if blocks else "No hiring-team items need a midweek nudge."
    tail = ["", INTERNAL, "",
            f"Midweek follow-ups from the {as_of:%Y-%m-%d} scan (no rescan). Each message above is separate, "
            "one per hiring manager.",
            f"Ages are counted to {wed:%Y-%m-%d} (scan date plus {MIDWEEK_OFFSET_DAYS} days).",
            f"{plural(shown, 'application')} listed: hiring-team items already past their threshold plus those crossing it "
            f"by {wed:%Y-%m-%d}, including ones with a data problem (shown as a small note). "
            "Unassigned applications are on the Unassigned list instead."]
    if stale:
        tail += ["", stale]
    return body + "\n" + "\n".join(tail) + "\n"


# ---------------------------------------------------------------- main

def slug(name):
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-") or "manager"


def run(path, as_of, out_dir):
    raw = load_rows(path)
    records, blank = build_records(raw)
    entries = make_entries(records, as_of)

    valid_dates = [e["date"] for e in entries if e["date"] and e["date"] <= as_of]
    stale = ""
    if valid_dates and (as_of - max(valid_dates)).days > STALE_FILE_DAYS:
        stale = (f"Warning: the newest status date in this file is {max(valid_dates):%Y-%m-%d}, more than "
                 f"{STALE_FILE_DAYS} days before the scan date. This may be an old export.")

    assign_buckets(entries)
    by_mgr = {}
    for e in entries:
        key = e["manager"]
        by_mgr.setdefault(key, {"stuck": [], "confirm": [], "attention": [], "not_yet": [], "rejected": []})
        by_mgr[key][e["bucket"]].append(e)

    total = {k: [] for k in ("stuck", "confirm", "attention", "not_yet", "rejected")}
    for bs in by_mgr.values():
        for k, v in bs.items():
            total[k] += v
    n_apps = sum(len(v) for v in total.values())
    # Count the duplicates from the entries themselves (not by subtraction), and check that every row of the file
    # sits in exactly one application. If anything is lost or double-counted, stop before writing a single draft.
    folded = sum(len(e["rows"]) - 1 for e in entries)
    placed = sorted(n for bucket in total.values() for e in bucket for n in e["rows"])
    if (n_apps != len(entries) or n_apps + folded != len(records)
            or placed != sorted(r["row"] for r in records)):
        raise RuntimeError("the counts did not add up (every row in the file must end up in exactly one place)")
    overall = (f"Reconciliation (whole file): {plural(len(records), 'row')} read = {plural(n_apps, 'application')} "
               f"+ {plural(folded, 'duplicate row')} folded into another entry. " + count_line("applications", total)[len("Reconciliation (applications): "):])
    if blank:
        overall += f" {plural(blank, 'blank line')} ignored (not applications)."

    def with_overall(text):
        return text.replace("\n" + INTERNAL + "\n\n", "\n" + INTERNAL + "\n\n" + overall + "\n", 1)

    # build every draft in memory first, so a problem never leaves half a set of drafts behind
    out_dir = Path(out_dir)
    drafts = []
    used = {"unassigned", "midweek-followup"}  # file names already taken, so two managers never share a file
    order = sorted(by_mgr, key=lambda m: (m == "", fold(m)))
    for m in order:
        text = manager_draft(m, by_mgr[m], as_of, stale, count_line(m or "Unassigned", by_mgr[m]))
        if m == "":
            drafts.append((out_dir / "draft-unassigned.txt", with_overall(text)))
            continue
        base, name, n = slug(m), slug(m), 2
        while name in used:
            name, n = f"{base}-{n}", n + 1
        used.add(name)
        drafts.append((out_dir / f"draft-{name}.txt", text))
    drafts.append((out_dir / "draft-midweek-followup.txt", midweek_draft(by_mgr, as_of, stale)))
    # the Unassigned draft is always written, even if empty, so the office manager sees it ran
    if "" not in by_mgr:
        empty = {k: [] for k in total}
        drafts.append((out_dir / "draft-unassigned.txt", with_overall(
            manager_draft("", empty, as_of, stale, count_line("Unassigned", empty)))))

    try:
        out_dir.mkdir(parents=True, exist_ok=True)
        for f, text in drafts:
            f.write_text(text, encoding="utf-8")
        # Only now that every new draft is safely written: remove drafts left over from an earlier run (for example a
        # manager who is not in this week's file), so nobody sends last week's list by mistake. Only draft-*.txt files.
        fresh = {f.name for f, _ in drafts}
        for old in out_dir.glob("draft-*.txt"):
            if old.is_file() and old.name not in fresh:
                old.unlink()
    except OSError as err:
        raise UserError(f"I couldn't save the drafts into the folder {out_dir}. Check that the name is a folder, "
                        f"not a file, and that you are allowed to save there. ({err.strerror or err})")
    return [f for f, _ in drafts], overall, stale


def main(argv=None):
    ap = argparse.ArgumentParser(description="Build stuck-candidate drafts from a Discovered export.")
    ap.add_argument("file", help="the export, .csv or .xlsx")
    ap.add_argument("--as-of", help="scan date, YYYY-MM-DD (default: today)")
    ap.add_argument("--out", required=True, help="folder to write the drafts into")
    a = ap.parse_args(argv)
    try:
        as_of = datetime.strptime(a.as_of, "%Y-%m-%d").date() if a.as_of else date.today()
    except ValueError:
        print("Error: --as-of must look like 2026-11-30 (year-month-day).", file=sys.stderr)
        return 2
    try:
        written, overall, stale = run(a.file, as_of, a.out)
    except UserError as err:
        print(f"Error: {err}", file=sys.stderr)
        return 1
    except Exception as err:  # last safety net: never show the office manager a stack trace
        print("Error: Something unexpected went wrong, so no drafts were finished and nothing was emailed. "
              f"Please send this line to whoever set up the tool: {type(err).__name__}: {err}", file=sys.stderr)
        return 1
    print("Drafts written (nothing was emailed):")
    for f in written:
        print(f"  {f}")
    if stale:
        print(stale)
    print(overall)
    return 0


if __name__ == "__main__":
    sys.exit(main())
