# Definition of done

- Office manager gives the export file, .csv or .xlsx, and tool gives ready to send drafts for each hiring manager, and one Unassigned list. She does not spend two hours figuring out who is stuck.
- Every stuck candidate shows why they are stuck, how many days, and what is the next action. Stuck list and needs attention list are separated per manager.
- Company-pending things are critical in 48 hours. Candidate-pending things get reminders. Customer's 1 week rule is respected where she said it.
- No candidate is silently dropped. Blank manager, blank date, duplicates, conflicting rows, score contradicting status, all flagged for manager to decide.
- No auto emailing in v1. Office manager glances at drafts and sends. Midweek reminder draft also comes from same Monday scan, no rescanning.
- Tool runs from README instructions in under 10 minutes, and does not crash on messy files: missing fields, different date formats, duplicate candidates, columns in different order or extra column, empty file, and very large file.
- Stuck is calculated as of scan date, from each candidate's own status date.

Below is how I reached this definition.

Every Monday, office manager exports last week's applicants from Discovered to a spreadsheet. Then spends two hours figuring out which candidates are stuck, who finished the assessment but nobody called, who was invited to interview but never booked, and who has been sitting in one status for more than a week. Then she emails each hiring manager their list, so they want a tool to make this problem go away.

When a candidate has done their part and is waiting on the company, it becomes a critical step. Company cannot / should not wait 7 days to review a candidate's work, it should be done within 48 hours to review and reply or get reminders every day. Hiring people's work is to review the candidates but candidates may have their actual work that they should do on parallel. So if something is pending from the candidate's side, they should get reminder messages / emails.

Assessment Completed is critical after 48 hours. Send Assessment seems like assessment need to be sent, not already sent, so that is also waiting on the company and critical after 48 hours. Every New candidate should get a first look and proper review, mid week should be good for v1. Interview Requested, customer mentioned 1 week, so 1 week it is, and candidate should get a reminder to book. Offer Sent, I chose 2 weeks but customer wording says 1 week, so at 1 week it should come in the list with a reminder / check-in, and at 2 weeks manager should decide. Interview Scheduled can be interview happened but nobody recorded the outcome or maybe scheduled for a later date since I don't see the scheduled or interview happened date in the file. Once this tool is implemented, recruiters / hiring manager should get some sort of reminder to update the field. Rejected should not come in the list.

It definitely should be customer friendly. They might not know what a .csv or .xlsx file is but I know. And I don't need their go ahead to make the work easy for them, their ultimate goal is to have less manual work. But still it should be mentioned. So tool should accept both.

Blank hiring manager, we cannot just drop this. Tool should be done in a way that when unassigned it should list so and when it is assigned to someone it should list their name like others. Missing status date, flag it and let the hiring manager decide on what to do next.

Duplicates might be duplicate applications or different applications altogether. So tool never decides on which to keep and which to discard, but it should flag it to the hiring manager. Exact duplicated entries becomes 1 entry with a note that says "appeared twice or thrice or n number of times" and flagging all those entries. Same person applying to different jobs is different applications.

Score itself does not decide whether a candidate is stuck or not. Status, status date decides that. But having a score for a New candidate contradicts each other. Candidate is actually a new candidate and score is a mistake there, or candidate status never updated but the score did which is the actual score by the candidate. When a status is Send Assessment and it have corresponding score value, how can we only say that status is correct, maybe status never got updated to Assessment Completed. So flag this also and let manager decide. Cutoff score maybe for v2, if customer has one.

Stuck list needs to be separated from needs attention list per manager. No auto emailing for v1. Ready to send drafts, office manager can glance and send.

If it is scanned on Monday and there are things that are to be done by a recruiter / hiring manager, they should be reminded somehow even without scanning the file one more time in the middle of the week for v1. They should get some sort of reminder like there might be pending things from this week's scan that you should take action.

Candidates apply throughout the week and not just on the day they scan. Stuck should be calculated as of the scan date, from each candidate's own status date. Weekly scan means some candidates will be noticed late depending on which day they applied. Daily scan maybe for v2 when we have fresh data every day, for v1 tool should be built in a way that it can scan every morning and update the list accordingly and show a draft email that can be used to send, if the export comes daily.

## Questions I would ask the customer

- Send Assessment means assessment need to be sent, or already sent and waiting on candidate?
- Who is the hiring manager for Electrician job, since all Electrician candidates are unassigned?
- Do offers expire after some time, and what should be the last email to candidate if no reply?
- Is Status Date the date candidate came into that status?
- Can export have hiring manager email and candidate phone number also?
- Is there a score below which candidates don't move forward, and what usually happens to them?