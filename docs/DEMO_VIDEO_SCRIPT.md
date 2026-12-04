# EXCEL4GST demo video: production plan and script (v3, story version)

**Hard deadline: Kiroween submission closes 2026-12-05 11:00 NZDT.** The video must be on
YouTube as **Public** before the Devpost form is submitted. Target length 2:40, hard cap 2:55
(the rules allow 3:00; judges may stop watching at 3:00).

The story is the owner's: the craft evolved from the workpaper, to the sorting trick, to the
macro, to AI. v3 keeps those four beats. It adds the one beat that makes "Resurrection" land
(the macro dies) and the one that makes the Kiro judges score us (how Kiro built it).

---

## 0. Production plan (today, NZDT). Every gate has an owner and a fallback

| Time | Who | What | Gate / fallback |
|---|---|---|---|
| now–08:45 | Hoppi | **Dry run in real Excel**, on a kit build from `main`. Follow §3 "Beat 4", using `scripts/make_demo_data.py` output. Write down every error. | **G1 08:45**: Beat 4 runs end to end, so record it as written. Any step that errors is cut, and its narration line goes with it (§5). |
| now–09:30 | **Owner** | **Record the narration** (§4) on a phone or PC mic in a quiet room. One take per beat is fine. Send the files to Hoppi. | If no narration arrives by 09:45, ship a **captions-only** cut (§4, fallback). |
| 08:45 | Hoppi | **Feature freeze.** "Eat old workpapers" appears only if it is on `main` **and** passed the dry run. Otherwise it gets one roadmap line (§5). | Never show a feature that is not in the repo. |
| 08:45–09:35 | Hoppi | **Capture** the shots (§2, §3). One file per shot. | A failed shot is re-shot once. If it fails again, cut it. |
| 09:35–10:05 | Hoppi | **Edit** (§2): narration first, then cut the picture to it, blur the 2024 shots, burn in the captions, export. | Length must be ≤ 2:55. |
| 10:05 | Kiro | **Privacy and claims gate** (§6): watch the export end to end. | Any client data on screen means fix and re-export. Do not upload until this gate passes. |
| 10:15 | **Owner** | **Upload to YouTube as Public** (§7). Wait for HD processing, then check it plays in a private window. | Unlisted does not count. |
| 10:30 | **Owner** | **Devpost form**: paste from `docs/DEVPOST_SUBMISSION.md`. **Submit by 10:50.** | 10:50 is the last safe moment. |

---

## 1. Assets (all synthetic except the owner's 2024 workbook copy)

Run `python scripts/make_demo_data.py`. It writes `dist/demo/` (git-ignored):

- `story-statement-2025q1.xlsx`: 144 lines, Jan–Mar, with a blank **Code** column. Use it for the
  cold open and beats 1–2. Sorting Description A→Z puts **BP CONNECT** in one 20-line block.
- `sample-bank-2025q2.csv`: the Q2 statement for beat 4. Opening balance **8,450.00**, closing
  **12,687.30**.
- `sample-bank-next.csv`: 3 lines (bakery, garden service, café). They come back coded from
  memory once the bakery and the garden service have been coded by hand.
- `old-workpapers/`: one horizontal and one vertical old workpaper. Use them only if "Eat old
  workpapers" is on `main`.

The owner's 2024 workbook: use a **copy** named `GST_2024_VIDEO_COPY.xlsm`, **never the
original**. It holds real client data, so it appears only blurred (§2, §6).

Kit build for beat 4:
`python -m gst_workpaper.kit --out dist --client "Demo Client Ltd" --gst "123-456-789" --start 2025-04-01 --end 2025-06-30`.
On Setup, set **Opening bank balance = 8450.00** and keep **API key empty**. If a working key is
used for the optional LLM shot, type it with Setup scrolled away from `Cfg_LLMKey`, and press
**Clear API key** before saving.

## 2. Tools on this machine (checked 2026-12-05 08:05)

| Tool | Use | Notes |
|---|---|---|
| **ffmpeg 8.1.1** (full build, on PATH) | Capture, cut, blur, captions, audio | Tested on this box: `gdigrab` gives **1920×1080 h264 at 30 fps**. The `subtitles`, `boxblur`, `drawtext` and `loudnorm` filters are present. |
| Xbox Game Bar (Win+Alt+R) | Manual fallback capture of the Excel window | Saves MP4 to `%USERPROFILE%\Videos\Captures`. |
| PowerPoint (Office 2019) | Title and end cards: export a slide as PNG | |
| VLC | Review the export | |
| Python: `pyautogui`, `win32com`, `PIL` | Scripted, visible clicks; drive Excel; thumbnail | |
| Not installed | OBS, Clipchamp, Camtasia | Do not install anything now. |

**Display:** 1920×1080 at 150 % scaling. Keep it, because text reads well in a 1080p video. Use
Excel zoom 100 %, auto-hide the taskbar, turn on Focus Assist, and close chat apps.

**Disk: record to C: (8.8 GB free), never D: (3.4 GB free).** The 2026-11-28 recording died at
466 s when D: filled up. Before each take, check that C: has more than 2 GB free.

**Excel UI language is Chinese (zh-cn)** on this machine. For Western viewers an English ribbon
helps. Office has an en-US resource folder, so try this:
```
Set-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\Common\LanguageResources' UILanguageTag 'en-us'
```
Restart Excel. If the ribbon is English, keep it for recording. **Revert after recording**
(`... UILanguageTag 'zh-cn'`). If it stays Chinese, leave it; the captions carry the meaning, and
§3 adds an English caption over every dialog.

**Capture one shot** (press `q` in the ffmpeg window to stop):
```
ffmpeg -f gdigrab -framerate 30 -draw_mouse 1 -i desktop -c:v libx264 -preset veryfast -crf 18 -pix_fmt yuv420p -fs 1500M "%USERPROFILE%\Videos\shot03.mp4"
```

**Edit recipe** (narration first, picture second):
1. Lay the narration WAVs end to end. Trim each shot so it starts with its narration line
   (`-ss` / `-t`).
2. Blur the grid in every 2024-workbook shot. Keep only the ribbon, the formula bar and the dialogs
   sharp, e.g.
   `-filter_complex "[0:v]crop=1920:700:0:260,boxblur=18[b];[0:v][b]overlay=0:260"`.
   Measure y and height on the first frame of that shot.
3. Join the shots with the concat demuxer, add the narration, run `loudnorm` to -16 LUFS, and burn
   in `captions.srt` (`subtitles=captions.srt:force_style='FontSize=22,Outline=2'`).
4. Export H.264 1080p30, AAC 160k. Upload the same `captions.srt` to YouTube as closed captions.

---

## 3. Shot list (timings match the narration in §4)

| # | Time | Asset | On screen (do exactly this) | Caption (burned in) |
|---|---|---|---|---|
| 1 | 0:00–0:08 | story statement | Open the sheet and scroll slowly down 144 lines. Pause on the empty Code column. | — |
| 2 | 0:08–0:28 | story statement | Type codes into 3 rows: SPARK NZ `450`, COFFEE CULTURE `360`, Z ENERGY `390`. The column starts to fill. | **The coding column = the whole job** |
| 3 | 0:28–0:46 | story statement | Select A1:D145, then Data → Sort by Description A→Z. Scroll to the **BP CONNECT** block. Type `390` in the first cell, select the 20 rows, Ctrl+D. | **Code one. You've coded twenty.** |
| 4 | 0:46–1:08 | 2024 copy (**blurred**) | Pan across the sheet tabs, then the summary table and the detail underneath. The grid is blurred. | **My real 2024 workpaper · client data blurred** |
| 5 | 1:08–1:24 | 2024 copy (**blurred**) | Run the macro and the VBA error box appears. Click End. Then select the SUMIF cell, so the formula bar shows the range ending at row 1895. Ctrl+↓ to the last data row; the Name Box shows 2178. | **Run-time error '9'** → **Total stops at row 1,895 · statement runs to 2,178** |
| 6 | 1:24–1:50 | kit workbook | Home: show the KPI cards. Click **1 Import bank file**, pick `sample-bank-2025q2.csv`, and the summary box appears. On the Coding sheet, point at **Method · Confidence · Reason** on a Rule row, then at a **Review** row. | **Every line says why** |
| 7 | 1:50–2:02 | kit workbook | Type a code into KIWI BAKERY (`300`) and GREEN THUMB (`430`); these are the accountant's decisions. Click **4 Build workpaper**. Show the Workpaper sheet, then click a GST101 box so the formula bar shows a formula. Show Checks and point at the **bank reconciliation** line (PASS). Rows still uncoded show up as a FAIL on "every row coded". That is the safety net working; do not hide it. | **GST101 = formulas · 11 checks** |
| 8 | 2:02–2:12 | kit workbook | Click **1 Import bank file** again and pick `sample-bank-next.csv`. The bakery and the garden service arrive already coded, `Method = Memory` with its Reason. | **Remembered. It codes itself.** |
| 9 | 2:12–2:32 | GitHub + terminal | Browser: `github.com/Sigebolo/EXCEL4GST/tree/main/.kiro`. Open `specs/historical-workpaper-import/requirements.md` and scroll the WHEN…SHALL lines, then open `hooks/guardrails.json`. In a terminal, run `python scripts/kiro_guard.py --selftest` (it prints "7 rules fired"). Then show commit `db157d5` ("the generated workbook could not be opened by Excel at all"). | **Built with Kiro: specs · steering · hooks** |
| 10 | 2:32–2:42 | GitHub | The repo home page with the `.kiro` folder and the Apache-2.0 badge visible. End card: logo text "EXCEL4GST", then `github.com/Sigebolo/EXCEL4GST`. | **Your old workpapers aren't waste. They're how it learns.** |

**Optional, only if "Eat old workpapers" passed G1 (insert between shots 5 and 6, +10 s):**
Click Home **0. Eat old workpapers** and pick `dist/demo/old-workpapers`. On History, choose
**Add as new account** for Bodycorp, then click Finish. The summary appears, then the Memory sheet
with `Source = History` rows. Caption: **Years of coding, learned in one click.**

**Optional, only with a working API key confirmed at G1 (in shot 6, +8 s):** click **3 Code the
rest with the LLM**. The confirm box shows the row count. The leftover rows get `Method = LLM`.
Caption: **AI only sees the leftovers.**

---

## 4. Narration: read-along for the owner (about 280 words, about 2 minutes spoken)

Read slowly and pause at every "/". Record one file per beat (N1…N8). Captions
(`captions.srt`) are this exact text.

> **N1 (shot 1).** Every GST return starts the same way: / a bank statement, line after line, / and an empty column.
>
> **N2 (shot 2).** This is the GST workpaper. / On the left, every dollar in and out. / On the right, the coding column: an account for every line. / That column is the whole job. / Get it right, and the return almost writes itself.
>
> **N3 (shot 3).** Then accountants learned a trick. / Sort by memo, and the same supplier lands in one block. / Code one, and you've coded twenty.
>
> **N4 (shot 4).** Then the Excel experts built macros: / sort, carry forward, summarise by formula, reconcile to the bank. / This is my own GST workpaper, from 2024.
>
> **N5 (shot 5).** And then it stopped. / One missing sheet name, and the macro crashes. / One total typed by hand stops at row eighteen ninety-five, / on a statement that runs to twenty-one seventy-eight.
>
> **N6 (shots 6–7).** So we brought it back, rebuilt from specs. / Import the statement: every line the rules can prove is coded, and every line says why. / What they can't prove is left for the accountant. It is never guessed. / Build, and GST101 is formulas, not typed totals, / and eleven checks must pass before you file, including the bank reconciliation.
>
> **N7 (shot 8).** And every decision the accountant makes is remembered. / Next statement, / it codes itself.
>
> **N8 (shots 9–10).** We built it with Kiro, spec first. / Every feature starts as requirements, design and tasks. / Hooks run the repo guard and the tests every time the agent finishes. / And when Kiro opened the workbook in real Excel, / it caught two bugs every test had missed. /
> The accountant still reviews. That's the job. / But the typing, the sorting, the broken macros: gone. / Twenty years of craft, and the machine finally learned it. / EXCEL4GST, built with Kiro for Kiroween.

**Owner to confirm before recording:** "Twenty years of craft" (keep, or say "Years of craft").

**Fallback (no narration by 09:45):** publish a captions-only cut. Burn in the §4 text as
full-sentence captions at the bottom, and add no music. It loses some warmth but stays clear and
safe. **Do not use a synthetic voice** unless the owner explicitly accepts its licence terms.

## 5. Claim gate: each line may only be said if its shot shows it

| Line | Needs on screen | If the shot failed at G1 |
|---|---|---|
| "every line says why" | Method/Confidence/Reason columns filled after import (shot 6) | Cut N6's second sentence. |
| "left for the accountant, never guessed" | At least one row with no code, or in Review, after import (shot 6) | Cut that sentence. |
| "GST101 is formulas … eleven checks must pass" | Formula bar on a box, then the Checks sheet (shot 7) | Keep the formula part. If the Checks sheet will not open, drop the checks clause. |
| "every decision … remembered / codes itself" | Shot 8 shows `Method = Memory` | Replace N7 with: "And every decision the accountant makes is remembered for next period." Then show the Memory sheet. |
| "Years of coding, learned in one click" | The optional Eat-old-workpapers insert | Say instead, after N7: "Next, it reads the old workpapers too." No shot. |
| "caught two bugs every test had missed" | Commit db157d5 on screen (shot 9) | — (already true) |

## 6. Privacy and claims gate (Kiro, before upload)

- No client data anywhere. Shots 4–5 must be blurred everywhere except the ribbon, the formula bar
  and the dialogs. Check the sheet tabs, window title, Name Box and status bar for client names.
- No API key, no e-mail address, no token on screen (the Setup sheet only with the key empty).
- Only synthetic data in shots 1–3 and 6–8.
- Length ≤ 2:55. Captions in sync. Audio peaks below 0 dBFS. No music.
- Every spoken claim passes §5.

## 7. Upload (owner)

- **Title:** `EXCEL4GST: your old GST workpapers teach the new one (Kiroween 2026)`
- **Visibility: Public.**
- **Description:** start with `https://github.com/Sigebolo/EXCEL4GST`, then:
  "A GST workpaper for New Zealand accountants, back from the dead. The bank statement is coded by
  rules and memory, every line says why, GST101 is formulas with eleven checks, and every decision
  the accountant makes is remembered for next period. Built spec-first with Kiro (specs, steering,
  hooks) for Kiroween 2026, category Resurrection. #KiroweenHackathon26"
- Upload `captions.srt` as English subtitles.
- Paste the URL into Devpost and into EXCEL4GST#1.
