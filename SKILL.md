---
name: tag-trail
description: Turns a shutdown, turnaround or maintenance work list (Excel or CSV) into a phone-friendly control board where every equipment tag has its own page, opened by a printed QR label, with work steps, hold points, readings, defects, extra work and full history. Drafts the shift handover from the day's entries, checks the plan for gaps (late material, missing dates, checks that fall due before the next shutdown) and brings phone entries back into Excel. Use it when someone shares a scope list, equipment list or work pack list and wants to track execution on site, put QR codes on equipment, replace a paper shift log, follow defects or extra work to closing, keep equipment history, or find gaps in a shutdown plan, in any language. Part of the Shutdown Sensei skills.
license: MIT
---

# Tag Trail

*Scan the tag, see the whole story.* Part of the Shutdown Sensei skills.

One Excel workbook is the source. `scripts/tag_trail.py` checks it, builds a single-file page from it,
prints QR labels for it, and merges what people entered on their phones back into it.
Needs Python 3.9+ and `openpyxl`; labels also need `segno` (`python3 -m pip install openpyxl segno`).

## Steps

1. **Get the list into a board.** Take the user's own list as it is:
   ```bash
   python3 scripts/tag_trail.py import SCOPE.xlsx -o board.xlsx --lang en --title "Spring shutdown" --next-shutdown 2030-05-01
   ```
   Read the output. It says which columns were understood, which were left out, which rows had no tag and which
   spellings were joined as one equipment. If a column was missed, add `--map "Their header=field"` (fields are in
   `config/columns.json`). Use `--fill-down` when a blank tag means "same as above" and `--month-first` for US text dates.
   With no list yet, `init board.xlsx` writes an empty workbook to fill.
2. **Check the plan before anyone prints anything.**
   ```bash
   python3 scripts/tag_trail.py check board.xlsx --xlsx gaps.xlsx
   ```
   Tell the user the FIX lines first, in plain words, with tags. These are the reason a planner runs this early:
   material that lands after the work starts, a check that falls due before the next shutdown with nothing planned.
   Correct the workbook only with values the user gives. Never fill in a date, an hour count or a tag yourself.
3. **Build the page.** `python3 scripts/tag_trail.py build board.xlsx -o index.html` (languages: en, az, tr, ru).
4. **Decide with the user where it lives**, because that decides whether entries are shared. Read
   `docs/publishing.md` and give them the choice in two lines. Publish only where they say, and say who will be
   able to read it: everyone who can open the page can read everything in it.
5. **Print labels, after the page has its final address.**
   ```bash
   python3 scripts/tag_trail.py labels board.xlsx --url https://THE-PAGE-ADDRESS -o labels.html --size medium
   ```
   `--unit U-10` or `--tag E-101` limits them. Print one, scan it with a phone, and only then print the rest.
   Labels keep working after every rebuild as long as the page address and the tag text stay the same.
6. **Bring entries back** at least once a day, always to a new file name:
   ```bash
   python3 scripts/tag_trail.py merge board.xlsx entries.json -o board_2026-05-12.xlsx
   ```
   `entries.json` is what "Take entries out" gives, or the rows of the page's `log` collection. Merging the same
   entries twice changes nothing. Read out every `CHECK` line. Then rebuild and republish to the **same** address.
7. **Optional: add the WhatsApp story.** If the crew also uses Site Scribe, its report goes into the equipment
   history: `add-log board.xlsx site_scribe_report.xlsx -o board2.xlsx`. It never changes progress.

## What to tell the user about the page

- Progress is weighted by man-hours. The plan line assumes each step advances evenly from start to finish.
- A step after an unreleased hold point is locked. Rejecting sends the step back to 75% and asks for a reason.
- The handover is drafted from the entries of that shift. A person adds safety, permits and the first job for the
  next shift, and someone else accepts it.
- Recording a check sets the last check date to that day and moves the next due date on by the interval.
- Names are what people type. They are not verified signatures.
- **It is not a work permit, an isolation record or an inspection certificate**, and must not replace one.
- It can't send notices to a phone. The board lists what needs attention, and "Copy report text" gives a message to
  paste into a chat. If you can run scheduled tasks for the user, offer a morning summary instead.
- Many process areas do not allow ordinary phones. Site rules decide; a label on the work pack cover works too.

## Editing the workbook

Keep the header rows and sheet names. Hold point: `yes` or `released`. Material: `ready` or `awaited`.
Do not change `Board ID`, step IDs or tag text while the board is in use: entries and labels point at them.
Add rows freely. For a new language, add a block to `assets/i18n.json` with the same keys.

## Privacy

The scripts run locally and send nothing anywhere. The page holds equipment data and names, so never publish a real
board on a public address, and never commit one to a repository. The examples are invented.
