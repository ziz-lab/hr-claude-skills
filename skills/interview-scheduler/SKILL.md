---
name: interview-scheduler
description: Coordinate job interviews. Finds open slots in Outlook calendars, drafts the invitation and the candidate message, and updates Recruitee. Use for "schedule an interview", "arrange a time with the candidate", "update Recruitee after the interview".
---

# Interview scheduler

Reply briefly, in the user's language. Do not send an invitation or message, or change a stage, until the user approves that candidate and time.

## Inputs (one question for whatever is missing)
Candidate and email, role, interviewers, length (45 minutes by default), in person or on Teams, and preferred days.

## Steps
1. **Slots**: use the Microsoft 365 connector (`find_meeting_availability` or `outlook_find_available_time`). Use the company's working week and time zone (Sunday to Thursday, Riyadh time by default in Saudi Arabia). Suggest three slots when every interviewer is free.
2. **Candidate message**: short, with the role, the three slots and the format. Do not mention salary or a client name unless the user provides it.
3. **Invitation**: once the candidate chooses, prepare the title `Interview | <Role> | <Candidate>`, the attendees and the link or place. Then ask: "Send the invitation?"
4. **For the interviewer**: a five-line summary from the CV, 6 to 8 questions tied to the requirements, and a scorecard. Write "Not mentioned" for anything the CV leaves out.
5. **Recruitee** (app.tellent.com), in the browser with the user's account: search by the candidate's email and check the job. After approval, change the stage and add a note with the interview time. If a stage is unclear, read the stages on screen and ask.
6. **After the interview**: ask for the scorecard, save it as a note and draft the outcome message.

## Follow-up
For "how are the interviews going", show a table: candidate, role, time, interviewer, scorecard received, next step. Flag any scorecard still missing after two working days.

## Never
Reject a candidate or send an offer without clear approval, or assess anyone on age, gender or marital status.
