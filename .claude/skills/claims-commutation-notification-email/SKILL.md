---
name: "claims-commutation-notification-email"
description: "Draft the monthly 'NCSLT Commutation Payments' email to Hartmut's distribution list once recoveries are applied and validated for the month, pulling the claim/negative-claim-entries/commutation-% figures straight from the master workbook's Total-All-Deals and Comm% rows."
---

# Claims Commutation Check -- Notification Email Draft

This is a drafting-only skill. The output is always the email text (plus the treasury
.xlsx attachment file) handed back for Hartmut to review, paste into Outlook and send
himself -- never an attempt to send anything. The Microsoft 365 connector is signed in
but Ambac's Conditional Access policy blocks it (AADSTS53000, non-compliant device) when
it runs from the cloud, so Outlook cannot be read or written through it. If you need to
look at past sent mail, use Claude in Chrome on Hartmut's own computer (Outlook on the web,
read-only, Sent Items) -- only with his say-so, and never send, reply to or delete anything.

## When to run this

Right after `claims-commutation-apply-recoveries` has successfully validated and written a
new master (every Delta tied, history viewer refreshed), or any time Hartmut asks for this
email. He normally sends it on the 1st-6th business day of the month, after the treasury
file has arrived and recoveries are applied (past sends: 5/6, 6/2, 7/6, 8/3, 9/1/2026).
Always use the CURRENT validated master -- if recoveries have not been applied and
validated for the month yet, say so rather than drafting off provisional figures.

## Where the numbers come from

All from the latest month's tab in the master workbook (e.g. "Sep 2026"), read from a
LibreOffice-recalculated COPY (`soffice --headless --convert-to xlsx` on a scratch copy --
the committed master has formula cached values stripped). Don't hardcode row numbers --
locate them by label:

- **Total applied claim payments**: the `I` column value on the row where column `A`
  reads "Total All Deals for month:" (row 81 as of Sep 2026).
- **Total negative claim entries**: the `AN` column value on that SAME row. Not `AR`
  (treasury Received Amount) and not `AO` (AN negated). Confirmed by Hartmut 2026-09-01.
  (Check: Aug 2026 gave I = 2,702,603.20 and AN = 2,507,779.42, matching the 9/1/2026 email.)
- **% of claims**: the cached value of `AN` on the row where column `AM` reads "Comm %"
  (row 85 as of Sep 2026), shown to 1 decimal (0.9279... -> "92.8%"). Read the cell, do
  not recompute.
- **Commuted par**: fixed at **93.0%** unless Hartmut says it changed.
- **Trust count**: 48 = the number of unique trust names on the tab (the tab has 53 rows
  because some trusts span several rows). If it is not 48, tell Hartmut and adjust.
- **Payment-received date**: the credit date in the treasury CSV (the `AS OF DATE`
  column, e.g. 10/1/2026 for the Sep 2026 cycle). The subject line's date is the same
  date (e.g. "August 31st" for payments received 8/31/2026). Confirm if the file shows
  more than one date.

## Template (exactly as Hartmut sends it; only the bracketed items vary)

To: Lisa Blatt; Gary Stein <gstein@ambac.com>; David Barranco; Jonathan Carchman;
Nicole Padmore; Craig Kasmin; Olga Vakarchuk
Cc: Sam Ponnaiah
(as on the 9/1/2026 email -- verify against the most recent sent copy if you can see it)

```
Subject: NCSLT Commutation Payments - [Month] [day]st/nd/rd/th

Hello,

All commutation payments for the [N] Master Trusts, 07-3, and 07-4 have been reconciled with the underlying trust data.

We received the commutation payments on [M/D/YYYY].

Nicole was able to provide actual receipts and we verified them successfully.

Please see files attached (Master .xlsm file, Treasury data, Summary .html file for historical data)

Summary:

* Total applied claim payments: $[claims]

* Total negative claim entries: $[negative claim entries] ([Comm %]% of claims; commuted par is 93.0%)

* All [N] trusts are actively reimbursing claims

I'll post the negative entries in CORE Claims.

Best,
Hartmut
```

Subject spelling is "NCSLT" (his typed drafts occasionally had "NCLST"; use NCSLT).
Keep the body wording, structure and tone exactly -- no editorializing, no extra bullets.

## Attachments (three files)

1. `Claims Commutation Check - Master.xlsm` (the master, as just written to OneDrive).
2. `Claims_Commutation_History.html` (the refreshed history viewer in the same folder).
3. `AAC Op Oth Ins and AAC Sec.xlsx` -- the treasury data. The bank export arrives as a
   CSV (`AAC Op Oth Ins and AAC Sec <acct numbers>_<MMDDYY>.csv`); convert it with
   `soffice --headless --convert-to xlsx` on a scratch copy, rename the sheet tab to
   `AAC Op Oth Ins and AAC Sec`, and name the file `AAC Op Oth Ins and AAC Sec.xlsx`.

## After drafting

1. Show the subject + body (the email compose card is ideal), and write the text to
   `Email Draft - <Month YYYY>.txt` plus the treasury .xlsx into the OneDrive
   `Claims and Commutations Check` folder (SendUserFile then device_commit_files; never
   overwrite an existing file).
2. Tell Hartmut the three attachments and the recipient list, and flag anything he should
   look at before sending: credits in the treasury file that did not map to any trust row
   (the apply-recoveries check script lists them -- a large unmapped credit should be
   explained before the email says "reconciled"), a Comm % well away from recent months,
   or an unexpected trust count.
3. Do NOT send the email or create a draft in his mailbox unless he explicitly asks for
   that exact action in the current conversation.
4. If anything needed to fill the template is missing or ambiguous (payment date,
   recipient list, unexpected trust count), ask rather than guessing -- this email goes to
   people across the organization who take the dollar figures at face value.

## Verification

- Claim and negative-claim-entries figures match the "Total All Deals for month:" row's `I`
  and `AN` exactly (not `AR`, not `AO`).
- The percentage matches the cached "Comm %" cell of the recalculated copy.
- Commuted par reads 93.0%; the received date and subject date match the treasury file.
- The three attachments exist in the folder and the .xlsx opens with the credits intact.