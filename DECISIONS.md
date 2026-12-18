# Decisions

Recorded 2026-12-15. These add detail to DEFINITION.md, which is unchanged.
Demo scan date: 2026-11-30.

## Dates and input

1. **Scan date** is today by default and can be passed in.
2. **Age** is in calendar days, weekends included: scan date minus the candidate's own status date.
3. **CSV slash dates** are read as US MM/DD/YYYY. The footer and the README both state this assumption. Unparseable dates and future dates go to Needs attention.
4. **Stale-file warning:** warn if the scan date is more than 7 days after the newest status date in the file.
5. **Headers** are matched by name, ignoring case and spaces. Extra columns are ignored. A missing required column stops the run with a plain-English message.
6. **Statuses:** the 7 in the sample file are the known list. An unknown status is flagged: no crash, no drop.

## Thresholds (v1)

| Status | Waiting on | Rule |
|---|---|---|
| Assessment Completed | Hiring team | Stuck at 2+ days |
| Send Assessment | Hiring team | Stuck at 2+ days |
| New candidate | Hiring team | Stuck at 3+ days |
| Interview Requested | Candidate | Stuck at 7+ days |
| Offer Sent | Candidate | 7+ days: reminder. 14+ days: "Decide: extend, withdraw or close" |
| Interview Scheduled | No stuck label | 7+ days: goes in the confirm-outcome block |
| Rejected | Excluded | Never listed |

Hiring team items are critical and are shown first. Candidate items come second.
No other thresholds exist in v1. There is no score cutoff in v1.

## Where each application goes

Each application appears once. **Revised 2026-12-17:** a data problem no longer hides a candidate who is past their
threshold. It used to send them to Needs attention, which replaced their stuck reason and next action.

- **Stuck list (hiring team first, then candidate):** past its threshold. Shown with stuck reason, days waiting, next
  action and email first. Any data problem is a small "Note:" underneath:
  - blank score ("No assessment score on record. Confirm the assessment was done or isn't required"),
  - score that contradicts the status (a score on New candidate or Send Assessment),
  - no name or email on the row,
  - an exact duplicate collapsed to one entry ("appeared n times").
  The next action is the normal one for the status. The note does not change it.
- **Confirm-outcome block:** Interview Scheduled at 7+ days, with the same notes. No stuck label.
- **Conflicting rows** (same candidate and job, rows disagree): if any row is past its threshold, the group is listed
  once in the main lists, in the section of its past row (hiring team before candidate before confirm-outcome). Both
  rows are shown with status and age, neither is picked, the next action is "Confirm the correct record", and the
  conflict is the note. If no row is past its threshold, the group stays in Needs your decision.
- **Needs your decision** is only for:
  - candidates where we truly can't tell if they are stuck: the status date is blank, unreadable or in the future,
    or the status is blank or unknown, whatever the other rows say;
  - candidates with a data problem who are **not yet** past their threshold (including conflicts where no row is past).
- **Unassigned list:** blank hiring manager, as in DEFINITION.md. The same rules apply inside it.
- **Not yet stuck:** counted in the reconciliation line, not listed. This includes Interview Scheduled under 7 days.
- **Rejected:** counted, never listed (unless it is one row of a conflicting group, where both rows are shown).

The Needs-your-decision wording by stage is unchanged, and now also serves as the note text:

- Assessment Completed with no score: "confirm the score, review is waiting on it."
- Interview Requested, Interview Scheduled or Offer Sent with no score: "no assessment score on record, confirm
  assessment was done or not required for this job." A candidate may have moved forward without writing the
  assessment. The tool flags it and the manager decides.

The midweek draft includes hiring-team candidates with a data problem too, whether they are already past their
threshold or cross it by Wednesday (even though Monday's draft keeps the second kind in Needs your decision). Reason,
midweek days and next action come first, the problem is a note. A conflicting group with a hiring-team row past or
crossing is listed once with both rows aged to midweek. A candidate whose date is blank, unreadable or in the future,
or whose status is unknown, is never in the midweek draft.

## Output

1. **Status-to-owner mapping** lives in one table and is printed in the footer of every digest.
2. **Reconciliation line** in every output: every input row is accounted for and the counts must add up.
3. **Candidate reminders:** each candidate-pending row gets one suggested reminder line under it. It is suggested text for the manager to send to the candidate. There are no separate candidate drafts.
4. **Midweek draft** is generated in the same Monday run, with no rescan.
   - It includes hiring team items crossing their threshold by Wednesday. "Wednesday" means scan date plus 2 days. No weekday is hardcoded.
   - Wording: "from Monday's scan, ignore if already handled."

## Who gets what

- Drafts go to the hiring manager. The office manager, or whoever scans the file, sends them.
- The Unassigned list goes to the office manager, the person running the scan. She is the coordinator who can find out who owns the job (for example Electrician).
- The candidate reminder line is suggested text for the manager to send to the candidate.
- Nobody else gets anything in v1.

## Open with the customer

- **Send Assessment** counts as waiting on the hiring team. The customer has not confirmed this.
- **Is the assessment required for every job, or only some jobs?** This decides how to read a blank score at the Interview and Offer stages.
