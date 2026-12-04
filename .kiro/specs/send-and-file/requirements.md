# Requirements: Email for review + open myIR

Status: spec approved for build, 2026-12-04. Source: Sigebolo/SmartAbacus-AI-Accounting#1119
(comment 7395183524). Builder: Hoppi. Module: `modGSTW_Send.bas`.

## R1 Email to accountant for review (Outlook)
- R1.1 Home SHALL show **"5. Email to accountant for review"**.
- R1.2 The recipient SHALL be a configuration value, never a constant in the VBA:
  - Setup SHALL have **"Review email"** (`Cfg_ReviewEmail`, green input cell). The kit command
    SHALL take `--review-email <address>` to prefill it, so each firm builds its own default
    (for example `--review-email office@mengmaailabs.com`). Without the flag the cell is blank.
  - The cell MAY hold several addresses separated by `;` (passed to Outlook `.To` as typed).
  - IF the cell is blank when the button is pressed THEN the workbook SHALL ask for the
    address once (InputBox), check it contains `@` and a `.` after it, save it to
    `Cfg_ReviewEmail`, and continue. Cancel = nothing sent, nothing recorded.
  - A contract test SHALL fail if any `.bas` module contains a literal e-mail address.
- R1.3 Subject: `GST workpaper for review — <Cfg_ClientName> <period>`; body: client, period,
  Box 15 (payable / refundable, with sign words), rows imported, checks result (all passed, or
  the names of the failed checks).
- R1.4 The attachment SHALL be a copy saved with `SaveCopyAs` to the temp folder, then opened,
  `Cfg_LLMKey` cleared, saved and closed. **Before attaching, the copy SHALL be reopened
  read-only and `Cfg_LLMKey` verified empty; if it is not empty the mail SHALL NOT be sent.**
  The temp copy SHALL be deleted after sending or on failure.
- R1.5 Outlook SHALL be reached late-bound (`CreateObject("Outlook.Application")`). IF it is
  not installed or not configured THEN a message SHALL say the mail was not sent and why.
- R1.6 IF checks are not all passing THEN the workbook SHALL ask "Send anyway?" before sending.
- R1.7 After `.Send` returns without error, Audit SHALL record time, recipient, subject and
  "handed to Outlook" (not "delivered"). An error SHALL be reported and nothing recorded.

## R2 Open myIR to file
- R2.1 Home and the GST101 sheet SHALL show **"6. Open myIR to file"**.
- R2.2 It SHALL open `Cfg_MyIRUrl` (default `https://www.ird.govt.nz/myIR`) in the default
  browser (`ThisWorkbook.FollowHyperlink`). It SHALL refuse any URL that is not `https://`.
- R2.3 The workbook SHALL NOT store, ask for or type any IRD credential.
- R2.4 A note next to the button SHALL list the GST101 boxes to type (5, 6, 8, 9, 10, 11, 12,
  13, 14, 15) as cell references to `Box5`… so the numbers on screen are the ones to file.

## Out of scope
IRD Gateway Services direct filing (needs registration as a software provider); other mail
clients; automatic login or form filling.

## Tasks
- [ ] 1. `builder.py`: `Cfg_ReviewEmail` (blank unless `kit --review-email` is given),
      `Cfg_MyIRUrl`, buttons 5 and 6, GST101 note; `kit.py` `--review-email` option; tests
      (including "no literal e-mail address in any .bas").
- [ ] 2. `modGSTW_Send.bas`: `EmailForReview`, `OpenMyIR`, key-clear + verify on the copy.
- [ ] 3. Contract tests: module has `Option Explicit`, `SaveCopyAs`, a reopen check of
      `Cfg_LLMKey`, `CreateObject("Outlook.Application")`, no IRD credential names, https check.
- [ ] 4. Windows run sheet: send on a machine with Outlook (open the received attachment —
      key empty), and on one without Outlook (clear message, no Audit row).
