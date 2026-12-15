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

Each application appears once.

- **Stuck list:** aged, status known, no flag that makes the status doubtful, and past its threshold. An exact duplicate collapsed to one entry, with a note ("appeared n times"), can stay here if it is critical.
- **Confirm-outcome block:** Interview Scheduled at 7+ days. No stuck label.
- **Needs attention:**
  - Conflicting rows: grouped together, both rows shown, no winner, whatever their age.
  - Score contradicts status (a score on New candidate or on Send Assessment).
  - Missing, unparseable or future status date.
  - Unknown status.
  - Blank score at Assessment Completed or later, worded by stage:
    - Assessment Completed with no score: "confirm the score, review is waiting on it."
    - Interview Requested, Interview Scheduled or Offer Sent with no score: "no assessment score on record, confirm assessment was done or not required for this job."
    - Why: a candidate may have moved forward without writing the assessment. The tool flags it and the manager decides.
- **Unassigned list:** blank hiring manager, as in DEFINITION.md.
- **Not yet stuck:** counted in the reconciliation line, not listed. This includes Interview Scheduled under 7 days.

Next action follows the flag. A score contradiction reads "confirm the status", not the usual action for that status.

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
