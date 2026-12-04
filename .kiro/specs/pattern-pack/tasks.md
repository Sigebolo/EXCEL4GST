# Tasks: Pattern Pack (Hoppi)

Order: **after** the Kiroween submission (workpaper-v2 tasks 0–5 come first). Each task ends
green on `python -m pytest -q` and `python scripts/kiro_guard.py`, and is compiled and run in
real Excel on the Windows box before it is called done.

- [ ] 1. Keep bank columns: Eat old workpapers recognises a bank-template layout (header row holds
      a known bank export's columns; see P1b.1) and stores each row's original header cells and
      values unchanged on the History sheet (hidden columns or a side table). _(P1b.1, P1b.4)_
- [ ] 2. Export pattern pack (Home button 7): chart, header map, rules, conflicts, and
      `history_rows` for bank-template rows a person stands behind; `integrity.counts`; UTF-8,
      no BOM; never the API key. _(P1.1–P1.7, P1b.2–P1b.3)_
- [ ] 3. 20k split by financial year. _(P1b.5)_
- [ ] 4. Contract tests for P1.7 and P1b.6. The byte-identical round trip of `bank_values` is the
      one that matters: a consumer re-parses them with its real bank parser.
- [ ] 5. `.gitignore` and `scripts/kiro_guard.py` refuse `GST_PatternPack_*.json` (a pack holds
      client memos).
- [ ] 6. Kit `--chart chart.csv`: generate a client's workbook from that client's real chart, so
      codes match the firm's platform by construction and no mapping is needed.
- [ ] 7. Import pattern pack (Home button 8) with preview and no echo. _(P3)_
- [ ] 8. Email for review attaches the pack. _(P2, with `../send-and-file/`)_
