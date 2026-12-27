---
name: hr-tickets-report
description: Analyse a support ticket export. Classifies requests by keyword, separates automated notifications, and measures resolution time in working hours against a target (4 hours by default). Use for "analyse the tickets", "how long does a ticket take to close", "what do people ask for most".
---

# HR tickets report

## When to use
When asked to analyse a ticket export with columns such as Ticket ID, Subject, Status, Created time, Resolved time, Closed time, First response time, Full name and Contact ID.

## Output
Three sheets: the original data with helper columns, `rules`, and `Analysis` (the dashboard).

## Step 1: the `rules` sheet
- `A:B` = keyword and category. Several keywords can share a category. Row order sets priority, so put automated-message rules first. Use keywords in the language of the tickets.
- `D:E` = sender identifier (part of an email or name, such as zohomain, zohopeople, noreply, microsoftexchange, billing@) and `System / automated`.
- `G:H` = working hours, as inputs in blue text: start `8`, end `17`, hours per day `=H3-H2`, weekend pattern `0000110` (Friday and Saturday). Format the pattern as text (`@`) so the zeros stay.

Done when all three tables are filled in and `H5` shows `0000110` as text.

## Step 2: helper columns in the data sheet
Dates in these exports are usually text. The formulas assume created time in D, resolved time in F, first response in G, contact in H and I. Adjust them to the real columns.
- Category: `=IFERROR(INDEX(rules!$B$2:$B$N,MATCH(TRUE,ISNUMBER(SEARCH(rules!$A$2:$A$N,$B2)),0)),"Other")`
- Date `=DATEVALUE(LEFT(D2,10))`, month `=TEXT(K2,"yyyy-mm")`, hour `=VALUE(MID(D2,12,2))`, day `=TEXT(K2,"dddd")`
- First response in hours: `=TIMEVALUE(G2)*24`
- Calendar resolution time in hours: `=((DATEVALUE(LEFT(F2,10))+TIMEVALUE(MID(F2,12,8)))-(K2+TIMEVALUE(MID(D2,12,8))))*24`
- Sender type: the same INDEX/MATCH/SEARCH pattern on `D:E` with `$I2&" "&$H2`, defaulting to `Person`.
- Created time as a number in `R`, closed time as a number in `S`, then the start and end moved inside working hours:
  - `U =IF(NETWORKDAYS.INTL(R2,R2,wk)=0, WORKDAY.INTL(R2,1,wk)+open, IF(MOD(R2,1)<open, INT(R2)+open, IF(MOD(R2,1)>close, WORKDAY.INTL(R2,1,wk)+open, R2)))`
  - `V =IF(NETWORKDAYS.INTL(S2,S2,wk)=0, WORKDAY.INTL(S2,-1,wk)+close, IF(MOD(S2,1)>close, INT(S2)+close, IF(MOD(S2,1)<open, WORKDAY.INTL(S2,-1,wk)+close, S2)))`
  - **Resolution time in working hours** `T =MAX(0,(NETWORKDAYS.INTL(U2,V2,wk)-1)*dayH-(MOD(U2,1)-open)*24+(MOD(V2,1)-open)*24)`

  Here `open=H2/24`, `close=H3/24`, `dayH=H4` and `wk=H5`, as absolute references to the rules sheet.
- Fill the formulas down and freeze the first row.

Done when the helper columns have no `#` errors and the count of numbers in `T` equals the number of closed tickets.

## Step 3: the `Analysis` dashboard (every number is a formula)
1. Key figures: total tickets, period, daily average, closed and open, people versus system messages, number of different senders, average first response, share answered within an hour.
2. Categories: total, %, requests from people, system messages, average first response, average resolution time. Sort high to low and add a total row.
3. Top senders in two tables, all sources and people only: type, email, count, %, most common category, average first response.
4. By month, weekday and time of day.
5. SLA: an editable target cell (blue text, 4 hours by default) with two columns side by side, **working hours** (the main measure) and **calendar hours** (for comparison). Show average, median, `TEXT(med/24,"[h]:mm")`, number within target, compliance %, and the count and average of tickets over target.
6. Add both time measures to the category and month tables, with red conditional formatting below 50% compliance.
7. Summary sentences built with formulas (`="..."&TEXT(cell,"0.0")&"..."`): share of automated messages, top three requests from people, top requester, peak time, and why the average is above the median.
8. Charts: bars for top categories, columns by month, bars for top senders, columns for peak hours.

Done when the displayed text is formatted correctly and there are no formula errors.

## Fixed rules
- The median is the main measure of typical time. Show the average second, with the number of tickets over target.
- Separate automated messages from people before answering "who asks the most".
- Do not type calculated numbers. Every figure is a formula that refers to the data.
- State that the gap between the two measures is time outside working hours, not a delay by the team.
