"""python3 -m unittest discover tests   (needs openpyxl and segno; the QR scan test also needs opencv and weasyprint)"""
import contextlib, io, json, os, sys, tempfile, unittest
from datetime import datetime

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
sys.path.insert(0, os.path.join(ROOT, "scripts"))
import tag_trail as tt
from openpyxl import Workbook, load_workbook

BOARD = os.path.join(ROOT, "examples", "sample_board.xlsx")


def run(*args):
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        tt.main([str(a) for a in args])
    return out.getvalue()


class Case(unittest.TestCase):
    def setUp(self):
        self.t = tempfile.TemporaryDirectory()
        self.addCleanup(self.t.cleanup)

    def p(self, name):
        return os.path.join(self.t.name, name)

    def read(self, name):
        with open(self.p(name), encoding="utf-8") as f:
            return f.read()

    def sheet(self, rows, name="list.xlsx"):
        wb = Workbook()
        for r in rows:
            wb.active.append(r)
        wb.save(self.p(name))
        return self.p(name)

    def board(self, path):
        return tt.model(*tt.read_board(path))


class Import(Case):
    def test_untidy_list(self):
        out = run("import", os.path.join(ROOT, "examples", "sample_scope_list.xlsx"), "-o", self.p("b.xlsx"))
        self.assertIn("header on row 3", out)
        self.assertIn("Budget code", out)
        self.assertIn("C-7101, c 7101", out)
        self.assertIn("left out (1): 20", out)

    def test_azerbaijani_russian_turkish_headers(self):
        for i, h in enumerate((["Avadanlıq nömrəsi", "Avadanlığın adı", "Qurğu", "Görüləcək iş", "Podratçı", "Başlama tarixi", "Bitmə tarixi", "Adam-saat"],
                               ["Позиция", "Наименование", "Установка", "Описание работ", "Подрядчик", "Начало", "Окончание", "Чел.-час"],
                               ["Ekipman No", "Ekipman Adı", "Ünite", "Yapılacak İş", "Yüklenici", "Başlangıç", "Bitiş", "Adam Saat"])):
            f = self.sheet([h, ["E-10", "x", "U-1", "Clean", "Firm", "04.05.2026", "05.05.2026", "1 200,5"]], f"l{i}.xlsx")
            run("import", f, "-o", self.p(f"o{i}.xlsx"))
            s = self.board(self.p(f"o{i}.xlsx"))["steps"][0]
            self.assertEqual((s["work"], s["who"], s["s"], s["f"], s["h"]), ("Clean", "Firm", "2026-05-04T00:00", "2026-05-05T23:59", 1200.5), h)

    def test_same_tag_in_cyrillic_and_percent_cells(self):
        f = self.sheet([["Tag", "Work", "Progress"], ["E-10A", "a", 0.5], ["Е 10а", "b", "75%"], ["e10a", "c", 100]])
        wb = load_workbook(f)
        wb.active["C2"].number_format = "0%"
        wb.save(f)
        run("import", f, "-o", self.p("b.xlsx"))
        m = self.board(self.p("b.xlsx"))
        self.assertEqual(len(m["equipment"]), 1)
        self.assertEqual([s["p"] for s in m["steps"]], [50, 75, 100])

    def test_fill_down_month_first_csv_and_map(self):
        with open(self.p("l.csv"), "w", encoding="utf-8") as f:
            f.write("Pos;Activity;Start\nP-1;open;05/06/2026\n;close;05/07/2026\n")
        run("import", self.p("l.csv"), "-o", self.p("b.xlsx"), "--map", "Pos=tag", "--fill-down", "--month-first")
        s = self.board(self.p("b.xlsx"))["steps"]
        tt.MONTH_FIRST = False
        self.assertEqual([(x["tag"], x["s"][:10]) for x in s], [("P-1", "2026-05-06"), ("P-1", "2026-05-07")])

    def test_repeated_order_numbers_stay_unique(self):
        f = self.sheet([["Tag", "Work order", "Work"]] + [[t, "4001", w] for t in ("A-1", "A-2") for w in ("x", "y")])
        run("import", f, "-o", self.p("b.xlsx"))
        ids = [s["id"] for s in self.board(self.p("b.xlsx"))["steps"]]
        self.assertEqual(len(ids), len(set(ids)))

    def test_no_tag_column_and_no_overwrite(self):
        with self.assertRaises(SystemExit):
            run("import", self.sheet([["a", "b"], [1, 2]]), "-o", self.p("b.xlsx"))
        f = self.sheet([["Tag"], ["X-1"]])
        run("import", f, "-o", self.p("b.xlsx"))
        with self.assertRaises(SystemExit):
            run("import", f, "-o", self.p("b.xlsx"))


class Check(Case):
    def test_sample_gaps(self):
        run("check", BOARD, "--json", self.p("g.json"), "--xlsx", self.p("g.xlsx"))
        g = json.loads(self.read("g.json"))["gaps"]
        found = {(x["what"], x["tag"]) for x in g}
        self.assertIn(("Check falls due before the next shutdown, no work planned", "V-7308"), found)
        self.assertIn(("Material arrives after the work starts", "E-7212"), found)

    def test_months_at_the_end_of_a_month(self):
        self.assertEqual(tt.add_months(datetime(2024, 1, 31), 1), datetime(2024, 2, 29))
        self.assertEqual(tt.add_months(datetime(2023, 12, 31), 12), datetime(2024, 12, 31))


class Build(Case):
    def test_text_can_not_close_the_script(self):
        f = self.sheet([["Tag", "Name", "Work"], ["X-1", "</script><script>alert(1)</script>", "a"]])
        run("import", f, "-o", self.p("b.xlsx"), "--title", "<b>T & Co</b>")
        run("build", self.p("b.xlsx"), "-o", self.p("p.html"))
        page = self.read("p.html")
        self.assertNotIn("</script><script>alert", page)
        self.assertIn("<title>&lt;b&gt;T &amp; Co&lt;/b&gt;</title>", page)

    def test_addresses_do_not_change_and_do_not_clash(self):
        a = tt.slugs(["E-1101/1", "PSV 12", "Насос 5", "Əlavə-1"])
        self.assertEqual(a["E-1101/1"], "e-1101-1")
        self.assertEqual(a["Əlavə-1"], "elave-1")
        self.assertTrue(all(tt.re.fullmatch(r"[a-z0-9-]+", s) for s in a.values()), a)
        b = tt.slugs(["E-1/1", "E-1-1"])
        self.assertEqual(len(set(b.values())), 2)

    def test_labels_scan_to_the_right_page(self):
        try:
            import cv2, weasyprint, subprocess  # noqa
        except ImportError:
            self.skipTest("opencv or weasyprint not installed")
        url = "https://claude.ai/artifact/AbCdEfGhIjKlMnOpQrStUv"
        for size, per in (("medium", 18), ("small", 36), ("large", 8)):
            run("labels", BOARD, "--url", url, "-o", self.p("l.html"), "--pdf", self.p("l.pdf"), "--size", size)
            subprocess.run(["pdftoppm", "-r", "200", "-png", self.p("l.pdf"), self.p("l")], check=True)
            got = []
            for f in sorted(os.listdir(self.t.name)):
                if f.endswith(".png"):
                    im = cv2.imread(self.p(f))
                    cols, rows = {"medium": (3, 6), "small": (4, 9), "large": (2, 4)}[size]
                    mm = 200 / 25.4
                    for y in range(rows):  # one label at a time, the way a phone sees it
                        for x in range(cols):
                            w, h = 194 / cols, 280 // rows
                            cell = im[int((8 + y * h) * mm):int((8 + (y + 1) * h) * mm), int((8 + x * w) * mm):int((8 + (x + 1) * w) * mm)]
                            for scale in (1, .75, 1.5, 2):  # OpenCV's reader misses some sizes; phones try many frames
                                text, _, _ = cv2.QRCodeDetector().detectAndDecode(cv2.resize(cell, None, fx=scale, fy=scale))
                                if text:
                                    got.append(text)
                                    break
                    os.remove(self.p(f))
            want = {f"{url}#t-{e['slug']}" for e in self.board(BOARD)["equipment"]}
            self.assertEqual(set(got), want, size)


class Merge(Case):
    def entries(self, ev, name="e.json", board="saltmarsh-en"):
        with open(self.p(name), "w", encoding="utf-8") as f:
            json.dump({"tagtrail": 1, "board": board, "events": ev}, f)
        return self.p(name)

    def test_undo_after_merge_goes_back(self):
        a = self.entries([{"id": "a1", "t": "2026-05-11T16:00", "by": "A", "k": "progress", "step": "H-7201-50", "tag": "H-7201", "pct": 25},
                          {"id": "a2", "t": "2026-05-11T17:00", "by": "A", "k": "progress", "step": "H-7201-50", "tag": "H-7201", "pct": 100}])
        run("merge", BOARD, a, "-o", self.p("1.xlsx"))
        b = self.entries([{"id": "a3", "t": "2026-05-11T17:01", "by": "A", "k": "void", "ref": "a2"}], "f.json")
        run("merge", self.p("1.xlsx"), b, "-o", self.p("2.xlsx"))
        p = {s["id"]: s["p"] for s in self.board(self.p("2.xlsx"))["steps"]}
        self.assertEqual(p["H-7201-50"], 25)

    def test_database_rows_as_json_lines(self):
        with open(self.p("rows.txt"), "w", encoding="utf-8") as f:
            f.write('{"count":2}\n<untrusted>\n')
            for i in (1, 2):
                f.write(json.dumps({"id": f"v{i}", "data": {"board": "saltmarsh-en", "events": [
                    {"id": f"n{i}", "t": "2026-05-11T16:00", "by": "A", "k": "note", "tag": "H-7201", "text": "x"}]}}) + "\n")
        self.assertIn("2 new", run("merge", BOARD, self.p("rows.txt"), "-o", self.p("1.xlsx")))

    def test_other_board_and_same_file_are_refused(self):
        with self.assertRaises(SystemExit):
            run("merge", BOARD, self.entries([], board="other"), "-o", self.p("1.xlsx"))
        with self.assertRaises(SystemExit):
            run("merge", BOARD, self.entries([]), "-o", BOARD)

    def test_unknown_step_is_reported_not_dropped(self):
        e = self.entries([{"id": "u1", "t": "2026-05-11T16:00", "by": "A", "k": "progress", "step": "nope", "tag": "H-7201", "pct": 50}])
        self.assertIn("CHECK", run("merge", BOARD, e, "-o", self.p("1.xlsx")))
        self.assertTrue(any(h["id"] == "u1" for h in self.board(self.p("1.xlsx"))["history"]))

    def test_nothing_changes_when_nothing_is_new(self):
        run("merge", BOARD, self.entries([]), "-o", self.p("1.xlsx"))
        a, b = self.board(BOARD), self.board(self.p("1.xlsx"))
        self.assertEqual(a, b)

    def test_site_scribe_log(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Log"
        ws.append(["Date", "Time", "Sender", "Unit", "Equipment tag", "Equipment type", "Discipline", "Status", "Description", "Photos"])
        ws.append(["2026-05-11", "09:10", "Priya N", "U-72", "E 7208", "Heat exchanger", "Static", "Done", "bundle back in", ""])
        ws.append(["2026-05-11", "09:20", "Priya N", "U-99", "E-9999", "Heat exchanger", "Static", "Done", "other plant", ""])
        wb.save(self.p("log.xlsx"))
        out = run("add-log", BOARD, self.p("log.xlsx"), "-o", self.p("1.xlsx"))
        self.assertIn("Added 1", out)
        self.assertIn("E-9999", out)
        self.assertIn("Added 0", run("add-log", self.p("1.xlsx"), self.p("log.xlsx"), "-o", self.p("2.xlsx")))
        h = [x for x in self.board(self.p("1.xlsx"))["history"] if x["id"].startswith("ss-")]
        self.assertEqual((h[0]["tag"], h[0]["t"], h[0]["text"]), ("E-7208", "2026-05-11T09:10", "Done: bundle back in"))


if __name__ == "__main__":
    unittest.main()
