# Tag Trail

<a href="docs/tag-trail-video.mp4"><img src="docs/tag-trail-video.jpg" width="420" alt="Watch the video: a system you could not trace becomes one you can"></a>

**[Watch the video](docs/tag-trail-video.mp4)** (2 minutes, with sound)

**This repository is the simple version, and it is free.** You bring an Excel list that already has tags; it makes a
QR label for every tag, a job board for the phone, history, defects and a shift handover.

**The video shows the full version, which is not in this repository:** blank QR codes stuck on new work, filled in at
the first scan and bound to the equipment, with before and after photos, own-entries-only editing, reports that build
themselves and a draft list for the next shutdown. If you need it, write to me on LinkedIn and we will set it up for
you: [Tural Ahmedzade](https://www.linkedin.com/in/tural-ahmedzade). All data in the video is invented.

---

**Scan the tag, see the whole story.** Turn a shutdown work list into a phone board with a QR label for every equipment.

*Part of Shutdown Sensei: small open tools that turn the noise of plant shutdowns, turnarounds and
maintenance work into something a planner can use.*

![The board, an equipment page and the shift handover](docs/screens.png)

"What happened to this pump two months ago, and who looked at it?" The answer is usually in someone's memory or an
old paper log. Tag Trail is a skill in the open [Agent Skills](https://agentskills.io) format, for Claude and other
assistants that read it. It takes the Excel list you already have and gives every tag its own page. Print the labels,
scan one with a phone camera, and see its work steps, open defects, readings and history. What people enter goes back
into your Excel.

## What you get

- **A plan check before the start.** Material that arrives after the work begins, steps with no dates or man-hours,
  the same tag written two ways, and equipment whose next check falls due before the next shutdown with nothing planned.
- **A board.** Progress against plan by unit, weighted by man-hours, and one list of what needs attention.
- **A page per tag.** Work steps with one-tap progress, hold points that lock the steps after them, readings with their
  trend, defects and extra work followed until closed, and the full history.
- **The next check date sets itself.** Record a check and the due date moves on by that equipment's own interval.
- **A shift handover that writes itself.** Finished, moved, blocked and new items come from the shift's own entries. The
  supervisor adds safety, permits and the first job for the next shift. Someone else has to accept it.
- **Extra work under control.** Man-hours asked for and approved, as a share of the original scope.
- **Excel stays the source.** Phone entries merge back in, once, with who and when.

The page speaks English, Azerbaijani, Turkish and Russian, and reads list headers in all four. You can add more.

## Try it

`examples/` holds an invented plant with invented people. Build its board and open it:

```bash
python3 -m pip install openpyxl segno
python3 scripts/tag_trail.py build examples/sample_board.xlsx -o index.html
```

Or start from an untidy list, the way it happens in real life:

```bash
python3 scripts/tag_trail.py import examples/sample_scope_list.xlsx -o board.xlsx --next-shutdown 2030-05-01
python3 scripts/tag_trail.py check board.xlsx
```

## Install

The folder is an ordinary skill: a `SKILL.md` with its scripts. The scripts need Python 3.9+, `openpyxl` and `segno`.

**Claude**

- **Claude Code:** copy the `tag-trail` folder to `~/.claude/skills/` (or your project's `.claude/skills/`).
- **Claude apps:** zip the `tag-trail` folder and upload it in the Skills section of Claude's settings.

**ChatGPT desktop app and Codex**

- Copy the `tag-trail` folder to `~/.agents/skills/` on your computer, or to `.agents/skills/` in your project.
- Type `@` in the ChatGPT desktop app or `$` in Codex, and pick `tag-trail`.
- ChatGPT on the web and on a phone takes skills inside plugins, and this repository has no plugin yet.
  See [OpenAI's guide](https://learn.chatgpt.com/docs/build-skills) for the current options.

**Not tested in ChatGPT or Codex yet.** The plan check, the board, the QR labels and the merge into Excel are plain
Python scripts, so they don't depend on the assistant. Gathering entries from several phones in one place is ready only
on a claude.ai page. If you try it elsewhere, please open an issue and say how it went.

Then give the assistant your scope list and say, for example, "make a QR board from this and tell me what is missing".

## Commands

| Command | What it does |
|---|---|
| `init board.xlsx` | An empty workbook to fill in |
| `import LIST -o board.xlsx` | Reads your own Excel or CSV list, any column order |
| `check board.xlsx` | Lists the gaps (`--xlsx`, `--json` to save them) |
| `build board.xlsx -o index.html` | Makes the page, one file, nothing loaded from outside |
| `labels board.xlsx --url URL -o labels.html` | QR labels for A4, in three sizes |
| `merge board.xlsx entries.json -o new.xlsx` | Brings phone entries back into Excel |
| `add-log board.xlsx report.xlsx -o new.xlsx` | Adds a [Site Scribe](https://github.com/ShutdownSensei/site-scribe) log to the history |

## Know the limits

- **Sharing entries between phones needs a database.** The page has one when it is published as a claude.ai page, and
  then people need a Claude account with edit access to write. On any other server each phone keeps its own entries.
  See [`docs/publishing.md`](docs/publishing.md).
- **It can't push a notice to a phone.** The board shows what waits, and "Copy report text" gives a message to paste.
- **It is not a permit, an isolation record or an inspection certificate.** Names are typed, not verified.
- **Phones are not allowed in many process areas.** Follow your site's rules.
- **The plan line is simple:** each step is assumed to advance evenly. It does not replace your scheduling software.

## Tests

```bash
python3 -m unittest discover tests      # import, check, merge, labels
npm i jsdom && node tests/test_page.js  # clicks through the page
```

## Privacy

The scripts run on your own machine and upload nothing. A real board holds equipment data and names, so don't commit
one to a public repository, and don't publish one on a public address.

## About Shutdown Sensei

Shutdown Sensei is a set of open agent skills written by a turnaround planning engineer. Each one takes a messy input
from site work and gives back something structured. They share the method only: no company data is included.

## Need the full version?

This repository is the free, simple version. If you need a full version for your plant, we can set it up for you.
Write to **Tural Ahmedzade** on LinkedIn: https://www.linkedin.com/in/tural-ahmedzade

## License

MIT, see `LICENSE`.
