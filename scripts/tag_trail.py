#!/usr/bin/env python3
"""Tag Trail: give every equipment tag in a shutdown its own page, QR label and history.

Commands
    init    board.xlsx                      write an empty board workbook to fill in
    import  LIST.xlsx|csv -o board.xlsx     turn an existing scope or work list into a board workbook
    check   board.xlsx                      find gaps before they cost a shift
    build   board.xlsx -o index.html        make the phone page (one self-contained file)
    labels  board.xlsx --url URL -o labels.html   make printable QR labels
    merge   board.xlsx entries.json -o board_updated.xlsx   bring phone entries back into Excel
    add-log board.xlsx site_scribe_report.xlsx -o out.xlsx  add a Site Scribe log to the history

Everything runs locally. Needs Python 3.9+ and openpyxl; `labels` also needs segno.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import html
import json
import os
import re
import sys
import unicodedata
from collections import Counter, OrderedDict, defaultdict
from datetime import date, datetime, time, timedelta

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError:  # pragma: no cover
    sys.exit("openpyxl is required: python3 -m pip install openpyxl")

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
COLUMNS = os.path.join(ROOT, "config", "columns.json")
I18N = os.path.join(ROOT, "assets", "i18n.json")
TEMPLATE = os.path.join(ROOT, "assets", "board.html")

MONTH_FIRST = False  # set by `import --month-first` for lists that hold 05/12/2026 as text, meaning May 12
DEFAULT_HOURS = 8  # weight of a step whose man-hours are missing; `check` lists those steps

# sheet -> [(key, header, width)]
SHEETS = OrderedDict([
    ("Equipment", [("tag", "Tag", 14), ("name", "Name", 30), ("unit", "Unit", 10), ("type", "Type", 18),
                   ("location", "Location", 22), ("owner", "Responsible", 18), ("last_check", "Last check", 13),
                   ("interval_months", "Interval, months", 11), ("note", "Note", 34)]),
    ("Work", [("id", "Step ID", 12), ("tag", "Tag", 14), ("order", "Step", 7), ("work", "Work", 40),
              ("discipline", "Discipline", 16), ("contractor", "Contractor", 20), ("start", "Start", 17),
              ("finish", "Finish", 17), ("hours", "Man-hours", 11), ("percent", "Percent", 9),
              ("hold", "Hold point", 11), ("material", "Material", 11), ("material_eta", "Material date", 13)]),
    ("Issues", [("id", "Issue ID", 14), ("tag", "Tag", 14), ("kind", "Kind", 12), ("title", "Title", 44),
                ("priority", "Priority", 10), ("raised", "Raised", 17), ("raised_by", "Raised by", 18),
                ("owner", "Responsible", 18), ("due", "Due", 13), ("hours", "Man-hours", 11),
                ("state", "State", 12), ("note", "Decision note", 34)]),
    ("History", [("date", "Date", 17), ("tag", "Tag", 14), ("kind", "Kind", 12), ("text", "Text", 54),
                 ("by", "By", 18), ("measure", "Measured", 20), ("value", "Value", 10), ("munit", "Measured in", 11),
                 ("ref", "Step or issue ID", 14), ("event", "Entry ID", 22), ("undone", "Undone", 9)]),
    ("Handover", [("event", "Entry ID", 22), ("date", "Shift date", 13), ("shift", "Shift", 9), ("unit", "Unit", 10),
                  ("from", "Handed over by", 18), ("at", "Handed over at", 17), ("people", "People", 9),
                  ("safety", "Safety, permits, isolations", 40), ("next", "First for next shift", 40),
                  ("summary", "Summary", 60), ("to", "Accepted by", 18), ("to_at", "Accepted at", 17),
                  ("remark", "Remark", 34)]),
])
SETTINGS = [
    ("title", "Board title", "Shown at the top of the page"),
    ("start", "Shutdown start", "YYYY-MM-DD HH:MM"),
    ("finish", "Shutdown finish", "YYYY-MM-DD HH:MM"),
    ("next_shutdown", "Next shutdown", "YYYY-MM-DD. Checks that fall due before it are flagged"),
    ("day_shift", "Day shift starts", "HH:MM"),
    ("night_shift", "Night shift starts", "HH:MM. Same as the day shift if you work one shift"),
    ("language", "Language", "en, az, tr or ru"),
    ("board_id", "Board ID", "Keeps entries of this board apart from others. Do not change it later"),
    ("clock", "Fixed clock", "Leave empty. Only for demos: the page behaves as if it were this moment"),
]
DATE_KEYS = {"last_check", "start", "finish", "material_eta", "raised", "due", "date", "at", "to_at"}
CYR = str.maketrans("АВЕКМНОРСТУХІавекмнорстухі", "ABEKMHOPCTYXIabekmhopctyxi")

ISSUE_STATES = {"defect": ["open", "fixing", "fixed", "verified"], "extra": ["asked", "approved", "rejected", "done"]}


# ---------------------------------------------------------------- small helpers
def load_json(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def clean(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return ILLEGAL_CHARACTERS_RE.sub("", str(v)).replace("\u00a0", " ").strip()


def tag_key(tag):
    """E-1201A, e 1201a and Е1201А (Cyrillic) are the same equipment."""
    return re.sub(r"[\s\-–—_.]+", "", clean(tag).translate(CYR)).upper()


def head_key(h):
    h = clean(h).replace("İ", "i").replace("I", "i").lower().replace("ı", "i").replace("\u0307", "")
    return re.sub(r"[^\w%]+", " ", h).replace("_", " ").strip()


def slugs(tags):
    """Stable page address per tag. It depends on the tag alone, so printed labels survive a rebuild."""
    out, seen = {}, {}
    for t in tags:
        s = unicodedata.normalize("NFKD", clean(t).translate(CYR).replace("ə", "e").replace("Ə", "E").replace("ı", "i"))
        s = re.sub(r"[^a-z0-9]+", "-", s.encode("ascii", "ignore").decode().lower()).strip("-")
        if not s:
            s = "x" + hashlib.sha1(clean(t).encode()).hexdigest()[:8]
        out[t] = s
        seen.setdefault(s, []).append(t)
    for s, group in seen.items():
        if len(group) > 1:
            for t in group:
                out[t] = s + "-" + hashlib.sha1(clean(t).encode()).hexdigest()[:4]
    return out


def parse_dt(v, end=False):
    """Return a datetime or None. A date with no time means 00:00, or 23:59 when end=True."""
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        if end and v.time() == time(0, 0):
            return v.replace(hour=23, minute=59)
        return v.replace(second=0, microsecond=0)
    if isinstance(v, date):
        return datetime.combine(v, time(23, 59) if end else time(0, 0))
    s = clean(v)
    m = re.match(r"^(\d{4})[-./](\d{1,2})[-./](\d{1,2})(?:[T ]+(\d{1,2}):(\d{2}))?", s)
    if m:
        y, mo, d, hh, mm = m.groups()
    else:
        m = re.match(r"^(\d{1,2})[-./](\d{1,2})[-./](\d{4})(?:[T ,]+(\d{1,2}):(\d{2}))?", s)
        if not m:
            return None
        d, mo, y, hh, mm = m.groups()
        if MONTH_FIRST:
            d, mo = mo, d
    try:
        r = datetime(int(y), int(mo), int(d), int(hh or 0), int(mm or 0))
    except ValueError:
        return None
    return r.replace(hour=23, minute=59) if end and hh is None else r


def iso(dt):
    return dt.strftime("%Y-%m-%dT%H:%M") if dt else ""


def day(dt):
    return dt.strftime("%Y-%m-%d") if dt else ""


def num(v, default=None):
    if isinstance(v, bool) or v is None:
        return default
    if isinstance(v, (int, float)):
        return float(v)
    s = clean(v).replace(" ", "").replace("%", "")
    if re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", s):
        s = s.replace(",", "")
    s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return default


def tidy(n):
    return int(n) if n is not None and float(n).is_integer() else n


def pct(v, fmt=""):
    """60, '60%' and an Excel cell of 0.6 formatted as a percentage all mean 60."""
    n = num(v, 0.0)
    if isinstance(v, (int, float)) and "%" in (fmt or ""):
        n *= 100
    return max(0, min(100, round(n)))


def add_months(d, months):
    y, m = divmod(d.month - 1 + int(months), 12)
    y, m = d.year + y, m + 1
    last = (date(y + (m == 12), m % 12 + 1, 1) - timedelta(days=1)).day
    return d.replace(year=y, month=m, day=min(d.day, last))


def put(cell, value):
    """Write a value; text is always text, so nobody's note can become a formula."""
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)[:32000]
        cell.value = value
        if value[:1] in "=+-@":
            cell.data_type = "s"
            cell.quotePrefix = True
    else:
        cell.value = value


class Words:
    def __init__(self, lang):
        self.all = load_json(I18N)
        self.d = self.all.get(lang) or self.all["en"]

    def t(self, key, **kw):
        s = self.d.get(key, key)
        for k, v in kw.items():
            s = s.replace("{" + k + "}", str(v))
        return s

    def code(self, prefix, value, allowed, default):
        """'Approved', 'Təsdiqlənib' and 'approved' all read as the code 'approved'."""
        v = head_key(value)
        if not v:
            return default
        for c in allowed:
            if v == c or any(head_key(d.get(prefix + c, "")) == v for d in self.all.values()):
                return c
        return default


# ---------------------------------------------------------------- workbook
HEAD_FILL = PatternFill("solid", fgColor="154889")
HEAD_FONT = Font(bold=True, color="FFFFFF")
THIN = Border(bottom=Side(style="thin", color="D5D8DC"))


def style_sheet(ws, cols):
    for i, (_, _, width) in enumerate(cols, 1):
        c = ws.cell(1, i)
        c.fill, c.font = HEAD_FILL, HEAD_FONT
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(ws.max_row, 2)}"


def write_board(path, settings, data):
    wb = Workbook()
    ws = wb.active
    ws.title = "Settings"
    for i, (key, label, hint) in enumerate(SETTINGS, 1):
        ws.cell(i, 1, label).font = Font(bold=True)
        put(ws.cell(i, 2), settings.get(key, ""))
        ws.cell(i, 3, hint).font = Font(color="777777")
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 22, 40, 70
    for name, cols in SHEETS.items():
        ws = wb.create_sheet(name)
        for i, (_, header, _) in enumerate(cols, 1):
            ws.cell(1, i, header)
        for r, row in enumerate(data.get(name, []), 2):
            for i, (key, _, _) in enumerate(cols, 1):
                v = row.get(key, "")
                if key in DATE_KEYS and v not in ("", None):
                    dt = parse_dt(v)
                    if dt:
                        has_time = bool(dt.hour or dt.minute)
                        c = ws.cell(r, i, dt)
                        c.number_format = "yyyy-mm-dd hh:mm" if has_time else "yyyy-mm-dd"
                        c.alignment = Alignment(horizontal="left", vertical="top")
                        c.border = THIN
                        continue
                c = ws.cell(r, i)
                put(c, v)
                c.alignment = Alignment(wrap_text=True, vertical="top")
                c.border = THIN
        style_sheet(ws, cols)
    rules = {"Work": [("K", '"yes,released"'), ("L", '"ready,awaited"')],
             "Issues": [("C", '"defect,extra"'), ("E", '"high,normal,low"'),
                        ("K", '"open,fixing,fixed,verified,asked,approved,rejected,done"')]}
    for name, items in rules.items():
        for col, formula in items:
            dv = DataValidation(type="list", formula1=formula, allow_blank=True, showErrorMessage=False)
            wb[name].add_data_validation(dv)
            dv.add(f"{col}2:{col}5000")
    wb.save(path)


def read_board(path):
    if not os.path.exists(path):
        sys.exit(f"Not found: {path}")
    wb = load_workbook(path, data_only=True)
    if "Equipment" not in wb.sheetnames or "Work" not in wb.sheetnames:
        sys.exit(f"{path} is not a Tag Trail board (no Equipment and Work sheets). "
                 f"For your own list run: tag_trail.py import \"{path}\" -o board.xlsx")
    settings = {}
    if "Settings" in wb.sheetnames:
        labels = {head_key(label): key for key, label, _ in SETTINGS}
        for row in wb["Settings"].iter_rows(min_row=1, max_col=2, values_only=True):
            key = labels.get(head_key(row[0]))
            if key:
                settings[key] = row[1] if row[1] is not None else ""
    data = {}
    for name, cols in SHEETS.items():
        data[name] = []
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        by_head = {head_key(h): k for k, h, _ in cols}
        heads = [by_head.get(head_key(c.value)) for c in ws[1]]
        missing = [h for k, h, _ in cols if k in ("tag", "work") and k not in heads]
        if missing and ws.max_row > 1:
            sys.exit(f"Sheet {name} has no column named {', '.join(missing)}. Keep the header row as it was made.")
        for n, row in enumerate(ws.iter_rows(min_row=2), 2):
            rec = {}
            for key, c in zip(heads, row):
                if key:
                    rec[key] = pct(c.value, c.number_format) if key == "percent" and c.value is not None else c.value
            if any(clean(v) for v in rec.values()):
                rec["_row"] = n
                data[name].append(rec)
    return settings, data


def hhmm(v, default):
    if isinstance(v, (time, datetime)):
        return v.strftime("%H:%M")
    m = re.match(r"^(\d{1,2}):(\d{2})", clean(v))
    return f"{int(m[1]):02d}:{m[2]}" if m and int(m[1]) < 24 and int(m[2]) < 60 else default


def model(settings, data):
    """The one shape that check, build and labels all read."""
    lang = clean(settings.get("language")).lower() or "en"
    w = Words(lang)
    if lang not in w.all:
        lang = "en"
    steps_in = data["Work"]
    canon, equipment = {}, []
    for r in data["Equipment"]:
        k = tag_key(r.get("tag"))
        if not k or k in canon:
            continue
        canon[k] = clean(r["tag"])
        last, every = parse_dt(r.get("last_check")), num(r.get("interval_months"))
        equipment.append({
            "tag": canon[k], "name": clean(r.get("name")), "unit": clean(r.get("unit")), "type": clean(r.get("type")),
            "loc": clean(r.get("location")), "owner": clean(r.get("owner")), "last": day(last), "every": tidy(every),
            "due": day(add_months(last, every)) if last and every and every > 0 else "", "note": clean(r.get("note"))})
    # Work, issues or history that name a tag missing from Equipment still get a card, so no work is hidden.
    for name in ("Work", "Issues", "History"):
        for r in data[name]:
            k = tag_key(r.get("tag"))
            if k and k not in canon:
                canon[k] = clean(r["tag"])
                equipment.append({"tag": canon[k], "name": "", "unit": "", "type": "", "loc": "", "owner": "",
                                  "last": "", "every": None, "due": "", "note": "", "unlisted": 1})
    sl = slugs([e["tag"] for e in equipment])
    for e in equipment:
        e["slug"] = sl[e["tag"]]

    steps, seen, per_tag = [], set(), Counter()
    for i, r in enumerate(steps_in, 1):
        k = tag_key(r.get("tag"))
        if not k:
            continue
        per_tag[k] += 1
        sid = clean(r.get("id")) or f"{sl[canon[k]]}-{per_tag[k]}"
        base, n = sid, 2
        while sid in seen:
            sid, n = f"{base}~{n}", n + 1
        seen.add(sid)
        hold = head_key(r.get("hold"))
        mat = w.code("m_", r.get("material"), ["ready", "awaited"], "")
        steps.append({
            "id": sid, "tag": canon[k], "n": num(r.get("order"), per_tag[k]), "work": clean(r.get("work")),
            "disc": clean(r.get("discipline")), "who": clean(r.get("contractor")),
            "s": iso(parse_dt(r.get("start"))), "f": iso(parse_dt(r.get("finish"), end=True)),
            "h": tidy(num(r.get("hours"))), "p": pct(r.get("percent")),
            "hold": "" if hold in ("", "no", "0", "none", "yox", "hayir", "нет") else
                    "ok" if hold in ("released", "ok", "done", "buraxilib") else "wait",
            "mat": mat, "eta": day(parse_dt(r.get("material_eta")))})
    steps.sort(key=lambda x: (x["tag"], x["n"]))

    issues, seen = [], set()
    for i, r in enumerate(data["Issues"], 1):
        k = tag_key(r.get("tag"))
        if not k:
            continue
        iid = clean(r.get("id")) or f"I-{i:03d}"
        if iid in seen:
            continue
        seen.add(iid)
        kind = "extra" if w.code("k_", r.get("kind"), ["defect", "extra"], "defect") == "extra" else "defect"
        states = ISSUE_STATES[kind]
        issues.append({"id": iid, "tag": canon[k], "kind": kind, "title": clean(r.get("title")),
                       "pr": w.code("p_", r.get("priority"), ["high", "normal", "low"], "normal"),
                       "t": iso(parse_dt(r.get("raised"))), "by": clean(r.get("raised_by")),
                       "owner": clean(r.get("owner")), "due": day(parse_dt(r.get("due"))),
                       "h": tidy(num(r.get("hours"))), "state": w.code("s_", r.get("state"), states, states[0]),
                       "note": clean(r.get("note"))})

    kinds = ["inspection", "repair", "note", "reading", "progress", "hold", "issue", "material", "defect", "extra"]
    history, merged = [], []
    for r in data["History"]:
        ev = clean(r.get("event"))
        if ev:
            merged.append(ev)
        k = tag_key(r.get("tag"))
        if not k or clean(r.get("undone")):
            continue
        kind = w.code("k_", r.get("kind"), kinds, "")
        history.append({"t": iso(parse_dt(r.get("date"))), "tag": canon[k], "kind": kind or "note",
                        "label": "" if kind else clean(r.get("kind")), "text": clean(r.get("text")),
                        "by": clean(r.get("by")), "m": clean(r.get("measure")), "v": clean(r.get("value")),
                        "u": clean(r.get("munit")), "ref": clean(r.get("ref")), "id": ev})
    handovers = []
    for r in data["Handover"]:
        ev = clean(r.get("event"))
        if ev:
            merged.append(ev)
        handovers.append({"id": ev or f"h{r['_row']}", "date": day(parse_dt(r.get("date"))),
                          "shift": "night" if w.code("shift_", r.get("shift"), ["day", "night"], "day") == "night" else "day",
                          "unit": clean(r.get("unit")), "by": clean(r.get("from")), "t": iso(parse_dt(r.get("at"))),
                          "people": clean(r.get("people")), "safety": clean(r.get("safety")), "next": clean(r.get("next")),
                          "sum": clean(r.get("summary")), "to": clean(r.get("to")), "to_t": iso(parse_dt(r.get("to_at"))),
                          "remark": clean(r.get("remark"))})
    title = clean(settings.get("title")) or "Tag Trail"
    starts = [s["s"] for s in steps if s["s"]]
    ends = [s["f"] for s in steps if s["f"]]
    return {
        "v": 1, "id": re.sub(r"[^A-Za-z0-9-]", "", clean(settings.get("board_id"))) or
        hashlib.sha1(title.encode()).hexdigest()[:10],
        "title": title, "lang": lang,
        "start": iso(parse_dt(settings.get("start"))) or min(starts, default=""),
        "finish": iso(parse_dt(settings.get("finish"), end=True)) or max(ends, default=""),
        "next": day(parse_dt(settings.get("next_shutdown"))),
        "day": hhmm(settings.get("day_shift"), "08:00"), "night": hhmm(settings.get("night_shift"), "20:00"),
        "clock": iso(parse_dt(settings.get("clock"))),
        "equipment": equipment, "steps": steps, "issues": issues, "history": history, "handovers": handovers,
        "merged": merged, "defaultHours": DEFAULT_HOURS}


def new_board_id():
    return hashlib.sha1(os.urandom(16)).hexdigest()[:10]


# ---------------------------------------------------------------- commands
def cmd_init(a):
    refuse_overwrite(a.board, a.force)
    write_board(a.board, {"title": "My shutdown", "day_shift": "08:00", "night_shift": "20:00", "language": a.lang,
                          "board_id": new_board_id()}, {})
    print(f"Wrote {a.board}. Fill the Equipment and Work sheets, then run: check")


def refuse_overwrite(path, force=False):
    if os.path.exists(path) and not force:
        sys.exit(f"{path} already exists. Choose another name, or add --force to replace it.")


def read_rows(path, sheet):
    """Yield sheets as (name, rows, formats). CSV files count as one sheet."""
    if path.lower().endswith((".csv", ".tsv", ".txt")):
        with open(path, "rb") as f:
            raw = f.read()
        for enc in ("utf-8-sig", "cp1254", "cp1251"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        first = text.splitlines()[0] if text.strip() else ""
        delim = max(",;\t", key=first.count)
        rows = list(csv.reader(text.splitlines(), delimiter=delim))
        return [("CSV", rows, None)]
    wb = load_workbook(path, data_only=True)
    if sheet and sheet not in wb.sheetnames:
        sys.exit(f"No sheet named {sheet}. Sheets: {', '.join(wb.sheetnames)}")
    out = []
    for ws in ([wb[sheet]] if sheet else [w for w in wb.worksheets if w.sheet_state == "visible"]):
        cells = list(ws.iter_rows())
        out.append((ws.title, [[c.value for c in r] for r in cells], [[c.number_format for c in r] for r in cells]))
    return out


def map_headers(row, words, forced):
    found, used = {}, set()
    for i, h in enumerate(row):
        k = head_key(h)
        if not k:
            continue
        key = forced.get(k) or next((key for key, ws in words.items() if k in ws), None)
        if key and key not in used:
            found[i] = key
            used.add(key)
    return found


def cmd_import(a):
    global MONTH_FIRST
    MONTH_FIRST = a.month_first
    refuse_overwrite(a.output, a.force)
    cfg = {k: list(v) for k, v in load_json(COLUMNS).items() if not k.startswith("_")}
    if a.config:
        for k, v in load_json(a.config).items():
            if k in cfg:
                cfg[k] += v
    words = {k: {head_key(x) for x in v} for k, v in cfg.items()}
    forced = {}
    for pair in a.map or []:
        head, _, key = pair.rpartition("=")
        if key not in words:
            sys.exit(f"--map {pair}: unknown field {key}. Fields: {', '.join(words)}")
        forced[head_key(head)] = key

    best = None
    for name, rows, fmts in read_rows(a.list, a.sheet):
        for r, row in enumerate(rows[:25]):
            m = map_headers(row, words, forced)
            if "tag" in m.values() and (best is None or len(m) > len(best[4])):
                best = (name, rows, fmts, r, m)
    if not best:
        sys.exit("No header row with an equipment tag column was found in the first 25 rows.\n"
                 "Tell me which column holds the tag, for example: --map \"Position no=tag\"")
    name, rows, fmts, head, m = best
    unmapped = [clean(h) for i, h in enumerate(rows[head]) if i not in m and clean(h)]
    equipment, work, skipped, spelled = OrderedDict(), [], [], defaultdict(set)
    last = {}
    for r in range(head + 1, len(rows)):
        rec = {}
        for i, key in m.items():
            v = rows[r][i] if i < len(rows[r]) else None
            rec[key] = pct(v, fmts[r][i] if fmts else "") if key == "percent" and v not in (None, "") else v
        if not any(clean(v) for v in rec.values()):
            continue
        k = tag_key(rec.get("tag"))
        if not k and a.fill_down and clean(rec.get("work")) and last:
            rec = {**{x: last.get(x) for x in ("tag", "name", "unit", "type", "location", "owner")},
                   **{x: v for x, v in rec.items() if clean(v)}}
            k = tag_key(rec["tag"])
        if not k:
            skipped.append(r + 1)
            continue
        last = rec
        spelled[k].add(clean(rec["tag"]))
        e = equipment.setdefault(k, {"tag": clean(rec["tag"])})
        for key, _, _ in SHEETS["Equipment"][1:]:
            if key != "note" and not clean(e.get(key)) and clean(rec.get(key)):
                e[key] = rec[key]
        if clean(rec.get("work")):
            row = {key: rec.get(key) for key, _, _ in SHEETS["Work"]}
            row["tag"] = e["tag"]
            work.append(row)
        elif clean(rec.get("note")) and not clean(e.get("note")):
            e["note"] = rec["note"]
    dates = [clean(w.get(x)) for w in work for x in ("start", "finish", "material_eta") if isinstance(w.get(x), str)]
    dates = [x for x in dates if re.match(r"^\d{1,2}[-./]\d", x)]
    ids = Counter(clean(w.get("id")) for w in work)
    per = Counter()
    for n, w in enumerate(work, 1):
        per[w["tag"]] += 1
        if not clean(w.get("id")) or ids[clean(w["id"])] > 1:
            old = clean(w.get("id"))
            w["id"] = f"{old}-{per[w['tag']]}" if old else f"W-{n:04d}"
        if num(w.get("order")) is None:
            w["order"] = per[w["tag"]]
    # an order number shared by several steps can still repeat after the suffix
    seen = set()
    for n, w in enumerate(work, 1):
        if w["id"] in seen:
            w["id"] = f"W-{n:04d}"
        seen.add(w["id"])
    starts = [d for d in (parse_dt(w.get("start")) for w in work) if d]
    ends = [d for d in (parse_dt(w.get("finish"), end=True) for w in work) if d]
    write_board(a.output, {
        "title": a.title or os.path.splitext(os.path.basename(a.list))[0], "language": a.lang,
        "start": iso(min(starts, default=None)).replace("T", " "), "finish": iso(max(ends, default=None)).replace("T", " "),
        "next_shutdown": a.next_shutdown or "", "day_shift": "08:00", "night_shift": "20:00", "board_id": new_board_id()},
        {"Equipment": list(equipment.values()), "Work": work})
    print(f"Read sheet \"{name}\", header on row {head + 1}.")
    for i, key in m.items():
        print(f"  {clean(rows[head][i])}  ->  {key}")
    if unmapped:
        print("Columns left out: " + "; ".join(unmapped))
    if skipped:
        print(f"Rows with no tag, left out ({len(skipped)}): " + ", ".join(map(str, skipped[:20])) +
              (" ..." if len(skipped) > 20 else "") + ("" if a.fill_down else
              "\n  If a blank tag means \"same as above\", run again with --fill-down."))
    if dates:
        print(f"{len(dates)} dates are text, such as {dates[0]}. Read as " + ("month first." if a.month_first else
              "day first. If the month comes first, run again with --month-first."))
    for k, names in spelled.items():
        if len(names) > 1:
            print("Read as one equipment: " + ", ".join(sorted(names)))
    print(f"Wrote {a.output}: {len(equipment)} equipment, {len(work)} work steps.")


def find_gaps(settings, data):
    """Findings as (level, what, tag, detail). Levels: fix, look."""
    m = model(settings, data)
    out = []

    def add(level, what, tag, detail):
        out.append({"level": level, "what": what, "tag": tag, "detail": detail})

    spell = defaultdict(list)
    for r in data["Equipment"]:
        if tag_key(r.get("tag")):
            spell[tag_key(r["tag"])].append(f"{clean(r['tag'])} (row {r['_row']})")
        else:
            add("fix", "Equipment row without a tag", "", f"Equipment row {r['_row']}: {clean(r.get('name'))}")
    for rows in spell.values():
        if len(rows) > 1:
            add("fix", "Same equipment listed twice", rows[0].split(" (row")[0], ", ".join(rows) + ". Only the first is used.")
    for r in data["Work"]:
        if not tag_key(r.get("tag")):
            add("fix", "Work without a tag", "", f"Work row {r['_row']}: {clean(r.get('work'))}. It is not on the board.")
    ids = Counter(clean(r.get("id")) for r in data["Work"] if clean(r.get("id")))
    for i, n in ids.items():
        if n > 1:
            add("fix", "Step ID used more than once", "", f"{i} is used {n} times. Entries could land on the wrong step.")
    for r in data["Work"]:
        for key in ("start", "finish", "material_eta"):
            if clean(r.get(key)) and not parse_dt(r.get(key)):
                add("fix", "Date not understood", clean(r.get("tag")), f"Work row {r['_row']}: \"{clean(r[key])}\". Use YYYY-MM-DD.")
    if not m["next"]:
        add("look", "No next shutdown date", "", "Fill it in Settings to see which checks fall due before the next shutdown.")

    by_tag = defaultdict(list)
    for s in m["steps"]:
        by_tag[s["tag"]].append(s)
    start, finish, nxt = m["start"], m["finish"], m["next"]
    for e in m["equipment"]:
        t, st = e["tag"], by_tag.get(e["tag"], [])
        if e.get("unlisted"):
            add("fix", "Not in the Equipment sheet", t, "Named in Work, Issues or History only. Name, unit and last check are missing.")
            continue
        if e["due"]:
            if start and e["due"] < start[:10]:
                if not st:
                    add("fix", "Check already overdue, no work planned", t, f"Due {e['due']}, and nothing is planned for it.")
                else:
                    add("look", "Check overdue before the start", t, f"Due {e['due']}. Make sure the planned work includes it.")
            elif nxt and e["due"] < nxt and not st:
                add("fix", "Check falls due before the next shutdown, no work planned", t, f"Due {e['due']}, next shutdown {nxt}.")
        elif not e["last"] or not e["every"]:
            add("look", "Last check or interval missing", t, "The next due date can't be worked out.")
        if not st and not e["due"]:
            add("look", "Equipment without work", t, "Listed, but no work is planned.")
        prev = None
        for s in st:
            who = f"{s['id']} {s['work']}"
            if not s["s"] or not s["f"]:
                add("fix", "Step without dates", t, who + ". It can't count in the plan line.")
            elif s["f"] < s["s"]:
                add("fix", "Finish is before start", t, f"{who}: {s['s'].replace('T', ' ')} to {s['f'].replace('T', ' ')}")
            else:
                if (start and s["s"] < start) or (finish and s["f"] > finish):
                    add("look", "Outside the shutdown window", t, f"{who}: {s['s'].replace('T', ' ')} to {s['f'].replace('T', ' ')}")
                if prev and prev["s"] and s["s"] < prev["s"]:
                    add("fix", "Steps in the wrong order", t, f"{s['work']} starts before {prev['work']}.")
                elif prev and prev["hold"] and prev["f"] and s["s"] < prev["f"]:
                    add("look", "Work starts before a hold point ends", t, f"{s['work']} starts {s['s'].replace('T', ' ')}, hold point {prev['work']} ends {prev['f'].replace('T', ' ')}.")
            if s["mat"] == "awaited":
                if not s["eta"]:
                    add("fix", "Material awaited, no date", t, who)
                elif s["s"] and s["eta"] > s["s"][:10]:
                    late = (parse_dt(s["eta"]) - parse_dt(s["s"][:10])).days
                    add("fix", "Material arrives after the work starts", t, f"{who}: {late} days late, starts {s['s'][:10]}, material {s['eta']}.")
            if not s["h"]:
                add("look", "Step without man-hours", t, f"{who}. Counted as {DEFAULT_HOURS} hours in the progress.")
            if not s["who"]:
                add("look", "Step without a contractor", t, who)
            prev = s
    out.sort(key=lambda x: (x["level"] != "fix", x["what"], x["tag"]))
    return m, out


def cmd_check(a):
    settings, data = read_board(a.board)
    m, gaps = find_gaps(settings, data)
    hours = sum(s["h"] or DEFAULT_HOURS for s in m["steps"])
    print(f"{m['title']}: {len(m['equipment'])} equipment, {len(m['steps'])} steps, {round(hours)} man-hours, "
          f"{m['start'][:10]} to {m['finish'][:10]}")
    groups = OrderedDict()
    for g in gaps:
        groups.setdefault((g["level"], g["what"]), []).append(g)
    for (level, what), items in groups.items():
        print(f"\n[{level.upper()}] {what}: {len(items)}")
        for g in items[:a.max]:
            print("  - " + " | ".join(x for x in (g["tag"], g["detail"]) if x))
        if len(items) > a.max:
            print(f"  ... and {len(items) - a.max} more")
    fix = sum(g["level"] == "fix" for g in gaps)
    print(f"\n{fix} to fix, {len(gaps) - fix} to look at.")
    if a.json:
        with open(a.json, "w", encoding="utf-8") as f:
            json.dump({"equipment": len(m["equipment"]), "steps": len(m["steps"]), "hours": hours, "gaps": gaps}, f, ensure_ascii=False, indent=1)
    if a.xlsx:
        wb = Workbook()
        ws = wb.active
        ws.title = "Gaps"
        cols = [("level", "Level", 9), ("what", "Gap", 44), ("tag", "Tag", 16), ("detail", "Detail", 90)]
        for i, c in enumerate(cols, 1):
            ws.cell(1, i, c[1])
        for r, g in enumerate(gaps, 2):
            for i, c in enumerate(cols, 1):
                put(ws.cell(r, i), g[c[0]])
                ws.cell(r, i).alignment = Alignment(wrap_text=True, vertical="top")
        style_sheet(ws, cols)
        wb.save(a.xlsx)
        print(f"Wrote {a.xlsx}")


def cmd_build(a):
    settings, data = read_board(a.board)
    if a.lang:
        settings["language"] = a.lang
    m = model(settings, data)
    if not m["equipment"]:
        sys.exit("The Equipment sheet is empty, so there is nothing to show.")
    with open(TEMPLATE, encoding="utf-8") as f:
        page = f.read()

    def js(x):
        return json.dumps(x, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c").replace("\u2028", " ").replace("\u2029", " ")

    w = Words(m["lang"])
    page = page.replace("__LANG__", m["lang"]).replace("__TITLE__", html.escape(m["title"]))
    page = page.replace("__I18N__", js(w.all)).replace("__DATA__", js(m))
    out = a.output
    if os.path.isdir(out):
        out = os.path.join(out, "index.html")
    with open(out, "w", encoding="utf-8") as f:
        f.write(page)
    print(f"Wrote {out} ({os.path.getsize(out) // 1024} KB): {len(m['equipment'])} equipment, {len(m['steps'])} steps, language {m['lang']}.")
    print("Everyone who can open the page can read everything in it.")


def cmd_labels(a):
    try:
        import segno
    except ImportError:
        sys.exit("segno is required for QR labels: python3 -m pip install segno")
    url = a.url.split("#")[0].strip()
    if not re.match(r"^https?://[^\s<>\"]+$", url):
        sys.exit("--url must be the address of the published page, starting with https://")
    settings, data = read_board(a.board)
    m = model(settings, data)
    w = Words(m["lang"])
    items = m["equipment"]
    if a.unit:
        items = [e for e in items if e["unit"].lower() == a.unit.lower()]
    if a.tag:
        want = {tag_key(t) for t in a.tag}
        items = [e for e in items if tag_key(e["tag"]) in want]
        for t in want - {tag_key(e["tag"]) for e in items}:
            print(f"Not on the board: {t}")
    if not items:
        sys.exit("No equipment matches.")
    cols, rows = {"large": (2, 4), "medium": (3, 6), "small": (4, 9)}[a.size]
    qr_mm = {"large": 38, "medium": 27, "small": 21}[a.size]
    cards = []
    for e in items:
        qr = segno.make(f"{url}#t-{e['slug']}", error="m" if a.size == "small" else "q", micro=False)
        svg = qr.svg_inline(border=0, omitsize=True, dark="#000")
        cards.append(f'<div class="l"><div class="q">{svg}</div><div class="x"><b>{html.escape(e["tag"])}</b>'
                     f'<span>{html.escape(" · ".join(x for x in (e["unit"], e["name"]) if x))}</span>'
                     f'<small>{html.escape(w.t("label_scan"))}</small></div></div>')
    n = cols * rows
    pages = "".join(f'<section>{"".join(cards[i:i + n])}</section>' for i in range(0, len(cards), n))
    size = {"large": 19, "medium": 13, "small": 10}[a.size]
    doc = f"""<!DOCTYPE html><html lang="{m['lang']}"><head><meta charset="utf-8"><title>{html.escape(m['title'])}: QR</title>
<style>@page{{size:A4;margin:8mm}}*{{box-sizing:border-box}}body{{margin:0;font-family:"Arial Narrow",Arial,"DejaVu Sans",sans-serif;color:#000;background:#fff}}
section{{display:grid;grid-template-columns:repeat({cols},minmax(0,1fr));grid-auto-rows:{(280 // rows)}mm;width:194mm;break-after:page}}section:last-child{{break-after:auto}}
.l{{border:.2mm dashed #999;padding:3mm;display:flex;gap:3mm;align-items:center;overflow:hidden}}.q{{flex:none;width:{qr_mm}mm}}.q svg{{display:block;width:{qr_mm}mm;height:{qr_mm}mm}}
.x{{min-width:0;line-height:1.2;overflow-wrap:anywhere}}b{{display:block;font-size:{size}pt;line-height:1.1}}span{{display:block;font-size:{max(7, size * .55):.1f}pt;margin:1mm 0}}small{{display:block;line-height:1.2;font-size:{max(6, size * .42):.1f}pt;color:#444}}</style></head><body>{pages}</body></html>"""
    with open(a.output, "w", encoding="utf-8") as f:
        f.write(doc)
    print(f"Wrote {a.output}: {len(cards)} labels, {qr_mm} mm codes. Open it in a browser and print at 100% on A4.")
    if a.pdf:
        try:
            from weasyprint import HTML
        except ImportError:
            print("No PDF: weasyprint is not installed. Print the HTML file to PDF from a browser instead.")
            return
        HTML(string=doc).write_pdf(a.pdf)
        print(f"Wrote {a.pdf}")


# ---------------------------------------------------------------- bringing entries back
KINDS = {"progress", "hold", "material", "note", "reading", "check", "issue", "state", "handover", "accept", "void"}


def collect_events(path):
    """Read entries from the page's own file, or from database rows saved as JSON or JSON lines."""
    with open(path, encoding="utf-8-sig") as f:
        text = f.read()
    try:
        roots = [json.loads(text)]
    except json.JSONDecodeError:
        roots = []
        for line in text.splitlines():
            line = line.strip()
            if line.startswith(("{", "[")):
                try:
                    roots.append(json.loads(line))
                except json.JSONDecodeError:
                    pass
    found, boards = {}, set()

    def walk(x):
        if isinstance(x, list):
            for y in x:
                walk(y)
        elif isinstance(x, dict):
            if isinstance(x.get("board"), str):
                boards.add(x["board"])
            if x.get("k") in KINDS and isinstance(x.get("id"), str) and isinstance(x.get("t"), str):
                found[x["id"]] = x
            else:
                for y in x.values():
                    walk(y)
    walk(roots)
    return sorted(found.values(), key=lambda e: (e["t"], e["id"])), boards


def cmd_merge(a):
    settings, data = read_board(a.board)
    if os.path.abspath(a.output) == os.path.abspath(a.board) and not a.force:
        sys.exit("Write to a new file name, so the old workbook stays as a backup (or add --force).")
    m = model(settings, data)
    w = Words(m["lang"])
    events, boards = [], set()
    for p in a.entries:
        ev, b = collect_events(p)
        events += ev
        boards |= b
    events = sorted({e["id"]: e for e in events}.values(), key=lambda e: (e["t"], e["id"]))
    if boards and boards != {m["id"]} and not a.force:
        sys.exit(f"These entries belong to another board ({', '.join(sorted(boards))}), this workbook is {m['id']}. "
                 "Add --force only if you are sure.")
    known = set(m["merged"])
    fresh = [e for e in events if e["id"] not in known]
    voided = {clean(e.get("ref")) for e in fresh if e["k"] == "void"}
    # match raw rows by the same step ids the page uses
    per, step_row, taken = Counter(), {}, set()
    canon = {tag_key(e["tag"]): e["tag"] for e in m["equipment"]}
    sl = {e["tag"]: e["slug"] for e in m["equipment"]}
    for r in data["Work"]:
        k = tag_key(r.get("tag"))
        if not k:
            continue
        per[k] += 1
        sid = clean(r.get("id")) or f"{sl[canon[k]]}-{per[k]}"
        base, n = sid, 2
        while sid in taken:
            sid, n = f"{base}~{n}", n + 1
        taken.add(sid)
        r["id"] = sid
        step_row[sid] = r
    issue_row = {}
    for i, r in enumerate(data["Issues"], 1):
        r["id"] = clean(r.get("id")) or f"I-{i:03d}"
        issue_row.setdefault(r["id"], r)
    hand_row = {clean(r.get("event")) or f"h{r['_row']}": r for r in data["Handover"]}
    warn, count = [], Counter()

    def hist(e, tag, kind, text, ref="", **kw):
        data["History"].append({"date": e["t"].replace("T", " "), "tag": tag, "kind": kind, "text": text,
                                "by": clean(e.get("by")), "ref": ref, "event": e["id"], **kw})

    def tag_of(e):
        return canon.get(tag_key(e.get("tag")), clean(e.get("tag")))

    for e in fresh:
        if e["k"] == "void":
            data["History"].append({"date": e["t"].replace("T", " "), "tag": "", "kind": "", "text": "", "event": e["id"], "ref": clean(e.get("ref")), "undone": "yes"})
            continue
        if e["id"] in voided:
            count["undone"] += 1
            hist(e, tag_of(e), "note", "", undone="yes")
            continue
        k, tag = e["k"], tag_of(e)
        count[k] += 1
        note = clean(e.get("note"))
        if k in ("progress", "hold", "material"):
            r = step_row.get(clean(e.get("step")))
            if r is None:
                warn.append(f"{e['id']}: step {e.get('step')} is not in the workbook. The entry is in History only.")
                hist(e, tag, k, f"{clean(e.get('step'))} {note}", clean(e.get("step")))
                continue
            work = clean(r.get("work"))
            if k == "progress":
                r["percent"] = pct(e.get("pct"))
                hist(e, tag, k, " ".join(x for x in (f"{work}: {r['percent']}%", note) if x), r["id"], value=r["percent"], munit="%")
            elif k == "hold":
                ok = e.get("res") == "ok"
                r["hold"] = "released" if ok else "yes"
                hist(e, tag, k, ": ".join(x for x in (work, w.t("released") if ok else w.t("reject"), note) if x), r["id"])
            else:
                r["material"] = "ready"
                hist(e, tag, k, f"{work}: {w.t('m_ready')}", r["id"])
        elif k == "note":
            hist(e, tag, k, clean(e.get("text")))
        elif k == "check":
            r = next((x for x in data["Equipment"] if tag_key(x.get("tag")) == tag_key(tag)), None)
            if r is None:
                warn.append(f"{e['id']}: {tag} is not in the Equipment sheet, so its last check date was not saved.")
            else:
                r["last_check"] = e["t"][:10]
            hist(e, tag, "inspection", clean(e.get("text")))
        elif k == "reading":
            v = num(e.get("v"))
            hist(e, tag, k, clean(e.get("text")), measure=clean(e.get("m")), value=tidy(v) if v is not None else clean(e.get("v")), munit=clean(e.get("u")))
        elif k == "issue":
            kind = "extra" if e.get("kind") == "extra" else "defect"
            r = {"id": e["id"], "tag": tag, "kind": kind, "title": clean(e.get("title")), "priority": clean(e.get("pr")) or "normal",
                 "raised": e["t"], "raised_by": clean(e.get("by")), "owner": clean(e.get("owner")), "due": clean(e.get("due")),
                 "hours": tidy(num(e.get("h"))), "state": ISSUE_STATES[kind][0], "note": ""}
            if e["id"] not in issue_row:
                data["Issues"].append(r)
                issue_row[e["id"]] = r
            hist(e, tag, kind, r["title"], e["id"])
        elif k == "state":
            r = issue_row.get(clean(e.get("ref")))
            if r is None:
                if clean(e.get("ref")) not in voided:
                    warn.append(f"{e['id']}: issue {e.get('ref')} is not in the workbook.")
                continue
            r["state"] = clean(e.get("state"))
            if note:
                r["note"] = note
            hist(e, clean(r["tag"]), "issue", ": ".join(x for x in (clean(r["title"]), w.t("s_" + r["state"]), note) if x), r["id"])
        elif k == "handover":
            r = {"event": e["id"], "date": clean(e.get("date")), "shift": clean(e.get("shift")), "unit": clean(e.get("unit")),
                 "from": clean(e.get("by")), "at": e["t"], "people": tidy(num(e.get("people"))) or "", "safety": clean(e.get("safety")),
                 "next": clean(e.get("next")), "summary": clean(e.get("sum"))}
            data["Handover"].append(r)
            hand_row[e["id"]] = r
        elif k == "accept":
            r = hand_row.get(clean(e.get("ref")))
            if r is None:
                warn.append(f"{e['id']}: handover {e.get('ref')} is not in the workbook.")
                continue
            r.update({"to": clean(e.get("by")), "to_at": e["t"], "remark": note})
            data["History"].append({"date": e["t"].replace("T", " "), "event": e["id"], "ref": clean(e.get("ref"))})
    # an undo that arrives after its entry was already merged
    for ref in voided & known:
        row = next((r for r in data["History"] if clean(r.get("event")) == ref), None)
        if row is None:
            warn.append(f"{ref} was undone, but it is a handover or not in History. Check it by hand.")
            continue
        row["undone"] = "yes"
        kind, step = clean(row.get("kind")), step_row.get(clean(row.get("ref")))
        if kind == "progress" and step is not None:
            left = [r for r in data["History"] if clean(r.get("kind")) == "progress" and clean(r.get("ref")) == clean(row["ref"])
                    and not clean(r.get("undone"))]
            left.sort(key=lambda r: iso(parse_dt(r.get("date"))))
            if left:
                step["percent"] = pct(left[-1].get("value"))
            else:
                warn.append(f"Progress of {row['ref']} was undone and there is no earlier entry. Its percent stays at {step.get('percent')}. Check it.")
        elif kind not in ("note", "reading"):
            warn.append(f"{ref} ({kind}, {clean(row.get('tag'))}) was undone after it was merged. Check it by hand.")
    settings["board_id"] = m["id"]
    for k in ("start", "finish", "next_shutdown", "clock"):
        dt = parse_dt(settings.get(k))
        if dt:
            settings[k] = dt.strftime("%Y-%m-%d %H:%M") if (dt.hour or dt.minute) else day(dt)
    settings["day_shift"], settings["night_shift"] = m["day"], m["night"]
    write_board(a.output, settings, data)
    print(f"{len(events)} entries read, {len(events) - len(fresh)} already in the workbook, {len(fresh)} new.")
    if count:
        print("  " + ", ".join(f"{k}: {n}" for k, n in count.items()))
    for x in warn:
        print("  CHECK " + x)
    print(f"Wrote {a.output}")


def cmd_add_log(a):
    settings, data = read_board(a.board)
    if os.path.abspath(a.output) == os.path.abspath(a.board) and not a.force:
        sys.exit("Write to a new file name, so the old workbook stays as a backup (or add --force).")
    wb = load_workbook(a.log, data_only=True)
    if "Log" not in wb.sheetnames:
        sys.exit("No Log sheet found. Give the .xlsx that Site Scribe makes.")
    rows = list(wb["Log"].iter_rows(values_only=True))
    head = next((i for i, r in enumerate(rows[:10]) if {"date", "sender"} <= {head_key(c) for c in r}), None)
    if head is None:
        sys.exit("The Log sheet has no Date and Sender columns.")
    col = {head_key(c): i for i, c in enumerate(rows[head]) if c}

    def get(r, *names):
        return next((clean(r[col[n]]) for n in names if n in col and r[col[n]] is not None), "")
    m = model(settings, data)
    canon = {tag_key(e["tag"]): e["tag"] for e in m["equipment"]}
    known, added, other = set(m["merged"]), 0, Counter()
    for r in rows[head + 1:]:
        tags = [t for t in re.split(r"[,;/]\s+|[,;]", get(r, "tag", "tags", "equipment tag")) if t.strip()]
        d = r[col["date"]]
        when = f"{day(parse_dt(d))} {hhmm(r[col['time']], '00:00') if 'time' in col else '00:00'}"
        text = get(r, "description", "text", "message")
        for t in tags:
            k = tag_key(t)
            if k not in canon:
                other[t.strip()] += 1
                continue
            ev = "ss-" + hashlib.sha1(f"{when}|{get(r, 'sender')}|{k}|{text}".encode()).hexdigest()[:14]
            if ev in known:
                continue
            known.add(ev)
            status = get(r, "status")
            data["History"].append({"date": when, "tag": canon[k], "kind": "note",
                                    "text": f"{status}: {text}" if status and status != "Info" else text,
                                    "by": get(r, "sender"), "event": ev})
            added += 1
    write_board(a.output, {**settings, "board_id": m["id"], "day_shift": m["day"], "night_shift": m["night"]}, data)
    print(f"Added {added} messages to the history. Progress was not changed: a chat message is not a measured percent.")
    if other:
        print("Tags in the log that are not on the board: " + ", ".join(f"{t} ({n})" for t, n in other.most_common(20)))
    print(f"Wrote {a.output}")


def main(argv=None):
    p = argparse.ArgumentParser(description="Tag Trail: a page, a QR label and a history for every equipment tag.")
    s = p.add_subparsers(dest="cmd", required=True)
    langs = [k for k in load_json(I18N)]
    x = s.add_parser("init", help="write an empty board workbook")
    x.add_argument("board"); x.add_argument("--lang", default="en", choices=langs); x.add_argument("--force", action="store_true")
    x.set_defaults(f=cmd_init)
    x = s.add_parser("import", help="turn your own list into a board workbook")
    x.add_argument("list"); x.add_argument("-o", "--output", required=True); x.add_argument("--sheet"); x.add_argument("--title")
    x.add_argument("--next-shutdown", metavar="YYYY-MM-DD")
    x.add_argument("--lang", default="en", choices=langs); x.add_argument("--config", help="your own header words (JSON)")
    x.add_argument("--map", action="append", metavar="HEADER=FIELD", help="say what one column is; can repeat")
    x.add_argument("--month-first", action="store_true", help="text dates are month/day/year")
    x.add_argument("--fill-down", action="store_true", help="a blank tag means the same equipment as the row above")
    x.add_argument("--force", action="store_true"); x.set_defaults(f=cmd_import)
    x = s.add_parser("check", help="find gaps in the plan")
    x.add_argument("board"); x.add_argument("--json"); x.add_argument("--xlsx"); x.add_argument("--max", type=int, default=8)
    x.set_defaults(f=cmd_check)
    x = s.add_parser("build", help="make the phone page")
    x.add_argument("board"); x.add_argument("-o", "--output", default="index.html"); x.add_argument("--lang", choices=langs)
    x.set_defaults(f=cmd_build)
    x = s.add_parser("labels", help="make QR labels to print")
    x.add_argument("board"); x.add_argument("--url", required=True); x.add_argument("-o", "--output", default="labels.html")
    x.add_argument("--pdf", help="also write a PDF (needs weasyprint)"); x.add_argument("--unit"); x.add_argument("--tag", action="append")
    x.add_argument("--size", choices=["large", "medium", "small"], default="medium"); x.set_defaults(f=cmd_labels)
    x = s.add_parser("merge", help="bring entries back into the workbook")
    x.add_argument("board"); x.add_argument("entries", nargs="+"); x.add_argument("-o", "--output", required=True)
    x.add_argument("--force", action="store_true"); x.set_defaults(f=cmd_merge)
    x = s.add_parser("add-log", help="add a Site Scribe log to the history")
    x.add_argument("board"); x.add_argument("log"); x.add_argument("-o", "--output", required=True)
    x.add_argument("--force", action="store_true"); x.set_defaults(f=cmd_add_log)
    a = p.parse_args(argv)
    a.f(a)


if __name__ == "__main__":
    main()
