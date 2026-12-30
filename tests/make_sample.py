"""Writes the example files. The plant, the people and every number are invented."""
import os, sys, random
from datetime import datetime, timedelta
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "scripts"))
import tag_trail as tt
from openpyxl import Workbook

random.seed(7)
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "examples")
AZ = "--az" in sys.argv
S = datetime(2026, 5, 4, 8, 0)
NOW = datetime(2026, 5, 11, 15, 20)
L = (lambda en, az: az if AZ else en)

# type -> steps: (work, discipline, contractor, hours, days, hold, material)
JOBS = {
 "ex": [(L("Isolate and open", "Təcrid et və aç"), "Static", 0, 24, .7), (L("Pull the bundle", "Dəstəni çıxar"), "Static", 0, 30, .6),
        (L("Wash the bundle", "Dəstəni yu"), "Cleaning", 1, 36, 1.2), (L("Inspect tubes", "Boruları yoxla"), "Inspection", 2, 12, .5, "yes"),
        (L("Fit bundle, new gaskets", "Dəstəni yığ, yeni araqat"), "Static", 0, 40, 1, "", "g"), (L("Pressure test", "Təzyiq sınağı"), "Static", 0, 20, .5, "yes"), (L("Close and hand back", "Bağla və təhvil ver"), "Static", 0, 12, .4)],
 "co": [(L("Isolate, open manways", "Təcrid et, lyukları aç"), "Static", 0, 40, .8), (L("Scaffold inside", "Daxili ayaqaltı"), "Scaffold", 3, 60, 1),
        (L("Clean trays", "Boşqabları təmizlə"), "Cleaning", 1, 80, 1.6), (L("Internal inspection", "Daxili yoxlama"), "Inspection", 2, 24, .8, "yes"),
        (L("Tray repair", "Boşqab təmiri"), "Static", 0, 160, 3, "", "g"), (L("Final inspection", "Yekun yoxlama"), "Inspection", 2, 16, .5, "yes"), (L("Close manways", "Lyukları bağla"), "Static", 0, 36, .8)],
 "pu": [(L("Uncouple and strip", "Ayır və sök"), "Rotating", 4, 24, .8), (L("Replace seal and bearings", "Kipkəc və yastıqları dəyiş"), "Rotating", 4, 32, 1.2, "", "g"), (L("Align and test run", "Mərkəzlə və sına"), "Rotating", 4, 20, .7, "yes")],
 "sv": [(L("Remove and send to shop", "Sök və sexə göndər"), "Valves", 4, 6, .4), (L("Overhaul and set", "Təmir et və tənzimlə"), "Valves", 4, 12, 1, "yes"), (L("Refit", "Yerinə yığ"), "Valves", 0, 6, .4)],
 "fu": [(L("Cool down, open", "Soyut, aç"), "Static", 0, 30, 1), (L("Scaffold in the firebox", "Ocaqda ayaqaltı"), "Scaffold", 3, 70, 1), (L("Tube thickness survey", "Boru qalınlığının ölçülməsi"), "Inspection", 2, 40, 1.2, "yes"),
        (L("Replace two roof tubes", "Tavanda iki borunu dəyiş"), "Welding", 0, 220, 3.5, "", "g"), (L("Refractory repair", "Odadavamlı hörgünün təmiri"), "Civil", 3, 90, 2), (L("Close, dry out", "Bağla, qurut"), "Static", 0, 40, 1.5)],
 "ve": [(L("Isolate, open", "Təcrid et, aç"), "Static", 0, 20, .6), (L("Clean inside", "Daxilini təmizlə"), "Cleaning", 1, 30, .8), (L("Internal inspection", "Daxili yoxlama"), "Inspection", 2, 12, .5, "yes"), (L("Close", "Bağla"), "Static", 0, 14, .4)],
}
DISC = {"Static": "Statik", "Cleaning": "Yuyulma", "Inspection": "Yoxlama", "Scaffold": "Ayaqaltı", "Rotating": "Dinamik", "Valves": "Klapan", "Welding": "Qaynaq", "Civil": "Tikinti"}
FIRMS = ["Northpier Mechanical", "Clearjet Cleaning", "Tessel Inspection", "Highline Access", "Orbis Rotating"]
PEOPLE = ["Marta Quill", "Idris Vane", "Selin Oru", "Petr Halas", "Nora Blythe"]
T = {"ex": L("Heat exchanger", "İstilikdəyişdirici"), "co": L("Column", "Kolon"), "pu": L("Pump", "Nasos"), "sv": L("Safety valve", "Qoruyucu klapan"), "fu": L("Furnace", "Soba"), "ve": L("Vessel", "Tutum")}
EQ = [  # tag, name, unit, type, place, start day, last check, interval, pace
 ("C-7101", L("Feed splitter", "Xammal ayırıcısı"), "U-71", "co", L("Bay A, 42 m", "A sahəsi, 42 m"), .2, "2022-05-10", 48, 1.0),
 ("E-7104A", L("Feed preheater", "Xammal qızdırıcısı"), "U-71", "ex", L("Bay A, level 2", "A sahəsi, 2-ci mərtəbə"), .4, "2022-05-12", 48, 1.1),
 ("E-7104B", L("Feed preheater", "Xammal qızdırıcısı"), "U-71", "ex", L("Bay A, level 2", "A sahəsi, 2-ci mərtəbə"), 1.6, "2022-05-12", 48, .8),
 ("E-7110", L("Overhead condenser", "Üst kondensator"), "U-71", "ex", L("Bay A, level 4", "A sahəsi, 4-cü mərtəbə"), 2, "2022-05-14", 48, .95),
 ("P-7102A", L("Feed pump", "Xammal nasosu"), "U-71", "pu", L("Pump row 1", "1-ci nasos sırası"), 1, "2025-02-01", 24, 1.1),
 ("P-7102B", L("Feed pump", "Xammal nasosu"), "U-71", "pu", L("Pump row 1", "1-ci nasos sırası"), 3.5, "2025-02-20", 24, .7),
 ("PSV-7121", L("Splitter relief", "Ayırıcının qoruyucusu"), "U-71", "sv", L("Bay A, 45 m", "A sahəsi, 45 m"), .5, "2024-05-02", 24, 1.2),
 ("PSV-7122", L("Condenser relief", "Kondensatorun qoruyucusu"), "U-71", "sv", L("Bay A, level 4", "A sahəsi, 4-cü mərtəbə"), 5.5, "2024-05-02", 24, 1),
 ("H-7201", L("Charge heater", "Yükləmə sobası"), "U-72", "fu", L("North side", "Şimal tərəf"), 0, "2022-05-08", 48, .82),
 ("C-7205", L("Stripper", "Buxarlandırma kolonu"), "U-72", "co", L("Bay B, 31 m", "B sahəsi, 31 m"), 1.2, "2022-05-16", 48, .8),
 ("E-7208", L("Bottoms cooler", "Dib soyuducusu"), "U-72", "ex", L("Bay B, ground", "B sahəsi, yer səviyyəsi"), 1, "2022-05-16", 48, 1),
 ("E-7212", L("Steam generator", "Buxar generatoru"), "U-72", "ex", L("Bay B, level 2", "B sahəsi, 2-ci mərtəbə"), 3, "2022-05-18", 48, .72),
 ("V-7203", L("Reflux drum", "Refluks tutumu"), "U-72", "ve", L("Bay B, level 3", "B sahəsi, 3-cü mərtəbə"), 2, "2022-05-18", 48, 1.1),
 ("P-7206A", L("Bottoms pump", "Dib nasosu"), "U-72", "pu", L("Pump row 2", "2-ci nasos sırası"), 2.2, "2025-03-04", 24, 1),
 ("PSV-7231", L("Drum relief", "Tutumun qoruyucusu"), "U-72", "sv", L("Bay B, level 3", "B sahəsi, 3-cü mərtəbə"), 1.5, "2024-05-06", 24, 1.1),
 ("TK-7301", L("Slop tank", "Tullantı çəni"), "U-73", "ve", L("Tank yard", "Çən meydançası"), 4, "2021-06-01", 60, .9),
 ("V-7304", L("Flare knock-out drum", "Məşəl separatoru"), "U-73", "ve", L("Flare area", "Məşəl sahəsi"), 1, "2022-04-20", 48, 1.15),
 ("P-7302", L("Slop pump", "Tullantı nasosu"), "U-73", "pu", L("Tank yard", "Çən meydançası"), 5, "2025-01-15", 24, 1),
 ("E-7306", L("Drain cooler", "Drenaj soyuducusu"), "U-73", "ex", L("Pipe rack 3", "3-cü estakada"), 3.4, "2022-05-20", 48, .9),
]
EQ.append(("V-7308", L("Air receiver", "Hava yığıcısı"), "U-73", None, L("Compressor house", "Kompressor binası"), 0, "2024-01-10", 48, 1))  # nobody planned it
JOBS[None], T[None] = [], T["ve"]
equipment, work, history = [], [], []
nid = 0
def ev(t):
    global nid
    nid += 1
    return f"sample-{nid:04d}"
for tag, name, unit, kind, loc, off, last, every, pace in EQ:
    equipment.append({"tag": tag, "name": name, "unit": unit, "type": T[kind], "location": loc, "owner": PEOPLE[len(equipment) % 5], "last_check": last, "interval_months": every})
    history.append({"date": last, "tag": tag, "kind": "inspection", "text": L("Checked in the last shutdown, returned to service", "Ötən təmirdə yoxlanıb, istismara qaytarılıb"), "by": "Tessel Inspection"})
    at, real = S + timedelta(days=off), S + timedelta(days=off)
    for n, st in enumerate(JOBS[kind], 1):
        text, disc, firm, hours, d = st[:5]
        hold, mat = (st + ("", ""))[5:7]
        sid = f"{tag}-{n * 10}"
        end = at + timedelta(days=d)
        rend = real + timedelta(days=d / pace)
        done = 100 if rend <= NOW else 0 if real >= NOW else max(25, min(75, round((NOW - real) / (rend - real) * 4) * 25))
        r = {"id": sid, "tag": tag, "order": n * 10, "work": text, "discipline": L(disc, DISC[disc]), "contractor": FIRMS[firm], "start": at.replace(minute=0), "finish": end.replace(minute=0),
             "hours": hours, "percent": done, "hold": ("released" if done == 100 and rend < NOW - timedelta(hours=8) else "yes") if hold else "", "material": "ready" if mat else "", "material_eta": ""}
        work.append(r)
        if done:
            when = min(rend, NOW - timedelta(minutes=random.randint(20, 400)))
            i = ev(when)
            history.append({"date": when.strftime("%Y-%m-%d %H:%M"), "tag": tag, "kind": "progress", "text": f"{text}: {done}%", "by": PEOPLE[(n + len(equipment)) % 5], "value": done, "munit": "%", "ref": sid, "event": i})
        at, real = end + timedelta(hours=2), rend + timedelta(hours=2)
step = {w["id"]: w for w in work}
# a hold that is not released blocks what follows
for tag in {w["tag"] for w in work}:
    blocked = False
    for w in [w for w in work if w["tag"] == tag]:
        if blocked:
            w["percent"] = 0
            history[:] = [h for h in history if h.get("ref") != w["id"]]
        blocked = blocked or w["hold"] == "yes"
for sid, eta in (("E-7212-50", "2026-05-13"), ("C-7205-50", "")):
    step[sid].update(material="awaited", material_eta=eta, percent=0)
    history[:] = [x for x in history if x.get("ref") != sid]

def h(d, tag, kind, text, by, **k):
    history.append({"date": d, "tag": tag, "kind": kind, "text": text, "by": by, **k})
wall = L("Wall thickness", "Divar qalınlığı")
for d, v in (("2014-05-06", 11.8), ("2018-05-07", 11.1), ("2022-05-08", 10.2), ("2026-05-08 14:10", 8.9)):
    h(d, "H-7201", "reading", L("Roof tube 14", "Tavan borusu 14"), "Tessel Inspection", measure=wall, value=v, munit="mm")
for d, v in (("2018-05-14", 9.4), ("2022-05-12", 9.0), ("2026-05-07 11:30", 8.7)):
    h(d, "E-7104A", "reading", L("Shell, north side", "Gövdə, şimal tərəf"), "Tessel Inspection", measure=wall, value=v, munit="mm")
vib = L("Vibration", "Vibrasiya")
for d, v in (("2025-03-02", 2.1), ("2025-09-10", 3.4), ("2026-02-18", 5.2), ("2026-04-20", 6.8)):
    h(d, "P-7102B", "reading", "", "Orbis Rotating", measure=vib, value=v, munit="mm/s")
h("2024-08-17", "P-7102B", "repair", L("Mechanical seal replaced after a leak", "Sızmadan sonra mexaniki kipkəc dəyişdirilib"), "Orbis Rotating")
h("2023-11-03", "E-7212", "repair", L("Four tubes plugged", "Dörd boru tıxaclanıb"), "Northpier Mechanical")
h("2022-05-15", "C-7205", "repair", L("Trays 4 to 6 replaced", "4-6-cı boşqablar dəyişdirilib"), "Northpier Mechanical")

issues = [
 ("D-001", "H-7201", "defect", L("Bulge on roof tube 14, 60 mm long", "Tavan borusu 14-də 60 mm uzunluqda qabarma"), "high", "2026-05-08 14:20", 2, 0, "2026-05-12", "", "fixing", ""),
 ("D-002", "E-7104B", "defect", L("Gasket face scratched on the channel side", "Kanal tərəfdə araqat səthi cızılıb"), "normal", "2026-05-09 10:05", 4, 1, "2026-05-10", "", "open", ""),
 ("D-003", "C-7101", "defect", L("Loose tray clamps, tray 11", "11-ci boşqabın bərkidiciləri boşdur"), "normal", "2026-05-08 16:40", 1, 0, "2026-05-11", "", "fixed", ""),
 ("D-004", "PSV-7121", "defect", L("Seat leak at pop test", "Sınaqda yəhərdə sızma"), "high", "2026-05-06 09:15", 3, 3, "2026-05-08", "", "verified", L("Seat lapped, second test passed", "Yəhər cilalanıb, ikinci sınaq keçib")),
 ("X-001", "H-7201", "extra", L("Replace roof tube 14 as well", "Tavan borusu 14-ü də dəyişmək"), "high", "2026-05-08 17:30", 2, 0, "", 120, "approved", L("Approved, critical path", "Təsdiqlənib, kritik yoldadır")),
 ("X-002", "C-7205", "extra", L("Weld repair on downcomer, tray 9", "9-cu boşqabda axıdıcının qaynaq təmiri"), "normal", "2026-05-10 11:45", 1, 0, "", 46, "asked", ""),
 ("X-003", "E-7110", "extra", L("Paint the shell while the scaffold stands", "Ayaqaltı qurulu ikən gövdəni rəngləmək"), "low", "2026-05-09 08:50", 0, 0, "", 60, "rejected", L("Moved to routine maintenance", "Cari təmirə keçirilib")),
 ("X-004", "V-7304", "extra", L("Replace corroded drain nozzle", "Korroziyaya uğramış drenaj ştuserini dəyişmək"), "high", "2026-05-11 09:30", 3, 0, "", 38, "asked", ""),
]
rows = []
for i, tag, kind, title, pr, t, by, ow, due, hrs, st, note in issues:
    rows.append({"id": i, "tag": tag, "kind": kind, "title": title, "priority": pr, "raised": t, "raised_by": PEOPLE[by], "owner": PEOPLE[ow], "due": due, "hours": hrs, "state": st, "note": note})
    h(t, tag, kind, title, PEOPLE[by], ref=i)
hand = [
 {"event": "sample-h1", "date": "2026-05-10", "shift": "day", "from": "Marta Quill", "at": "2026-05-10 20:05", "people": 84, "safety": L("Hot work permit in the H-7201 firebox closed. U-73 drain line still blinded.", "H-7201 ocağında isti iş icazəsi bağlanıb. U-73 drenaj xəttində tıxac qalır."),
  "next": L("Finish scaffold in C-7205 before the cleaning crew arrives.", "Yuyulma briqadası gələnə qədər C-7205-də ayaqaltını bitirmək."), "summary": L("Finished:\n- E-7104A: Pressure test", "Bitənlər:\n- E-7104A: Təzyiq sınağı"), "to": "Idris Vane", "to_at": "2026-05-10 20:20", "remark": ""},
 {"event": "sample-h2", "date": "2026-05-10", "shift": "night", "from": "Idris Vane", "at": "2026-05-11 08:00", "people": 41, "safety": L("Confined space entry in C-7205 stopped at 03:10, gas reading above the limit. Vented, not yet retested.", "C-7205-də qapalı məkana giriş 03:10-da dayandırılıb, qaz göstəricisi həddən yuxarı idi. Havalandırılıb, təkrar ölçü yoxdur."),
  "next": L("Retest the air in C-7205 before anyone goes in.", "C-7205-ə heç kim girməzdən əvvəl havanı yenidən ölçmək."), "summary": L("Moved forward:\n- C-7205: Clean trays, 50%", "İrəliləyənlər:\n- C-7205: Boşqabları təmizlə, 50%"), "to": "", "to_at": "", "remark": ""}]
history.sort(key=lambda r: str(r["date"]))
settings = {"title": L("Spring shutdown, Saltmarsh plant", "Yaz təmiri, Saltmarsh zavodu"), "start": "2026-05-04 08:00", "finish": "2026-05-20 20:00", "next_shutdown": "2030-05-01", "day_shift": "08:00", "night_shift": "20:00",
            "language": L("en", "az"), "board_id": L("saltmarsh-en", "saltmarsh-az"), "clock": "2026-05-11 15:20"}
name = os.path.join(OUT, L("sample_board.xlsx", "sample_board_az.xlsx"))
tt.write_board(name, settings, {"Equipment": equipment, "Work": work, "Issues": rows, "History": history, "Handover": hand})
print(name, len(equipment), len(work), len(history))

if not AZ:  # a plain, untidy scope list, the kind people really have
    wb = Workbook(); ws = wb.active; ws.title = "Scope rev 3"
    ws["A1"] = "Saltmarsh plant, spring shutdown scope (invented)"
    ws.append([]); ws.append(["No", "Tag No", "Equipment name", "Unit", "Scope of work", "Contractor", "Plan start", "Plan finish", "Man-hours", "Material status", "Material ETA", "Last inspection", "Inspection interval (months)", "Budget code"])
    ls = {e["tag"]: e for e in equipment}
    n = 0
    for w in work[:46]:
        n += 1; e = ls[w["tag"]]
        ws.append([n, w["tag"], e["name"], e["unit"], w["work"], w["contractor"], w["start"], w["finish"].strftime("%d.%m.%Y"), w["hours"], w["material"], "", datetime.fromisoformat(e["last_check"]), e["interval_months"], f"B{n:03d}"])
    ws["B6"] = "c 7101"                      # same tag, written differently
    ws["I9"] = None                           # no man-hours
    ws["J8"], ws["K8"] = "awaited", "12.05.2026"  # arrives after the start
    ws["H14"] = "01.05.2026"                  # finish before start
    ws["B20"] = None                          # no tag
    ws.append([n + 1, "V-7399", "Seal pot", "U-73", None, None, None, None, None, None, None, datetime(2024, 1, 10), 48, "B099"])
    wb.save(os.path.join(OUT, "sample_scope_list.xlsx"))
