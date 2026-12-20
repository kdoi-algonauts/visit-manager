"""Booking decisions calculated by LibreOffice Calc from the shared formulas.

Developer-only and slow (builds the Calc workbook, about a minute). Skipped
unless VISIT_CALC_TESTS=1 and LibreOffice + UNO Python are available:

    VISIT_CALC_TESTS=1 /usr/bin/python3 -m unittest tests.test_judgment_calc

Each case loads fixed CSV rows (dates relative to today) into the DB sheets
without macros, picks a resident on the reception sheet and reads the
decision cells (氏名検索 L7 / B11). Excel uses the same formulas.json.
"""
import os, shutil, subprocess, sys, tempfile, time, unittest
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
ENABLED = os.environ.get("VISIT_CALC_TESTS") == "1"
try:
    import uno  # noqa: F401
except ImportError:
    ENABLED = False

TODAY = date.today()
def day(n): return (TODAY + timedelta(days=n)).isoformat()

RESIDENTS = [
    ("1", "通常太郎", "ツウジョウ タロウ", "tsujo taro", "従来", "alive"),
    ("2", "看取花子", "ミトリ ハナコ", "mitori hanako", "ユニット", "end_of_life"),
    ("3", "入院次郎", "ニュウイン ジロウ", "nyuin jiro", "従来", "hospitalized"),
    ("4", "間隔三郎", "カンカク サブロウ", "kankaku saburo", "従来", "alive"),
    ("5", "未確四郎", "ミカク シロウ", "mikaku shiro", "従来", "alive"),
    ("6", "予約五郎", "ヨヤク ゴロウ", "yoyaku goro", "従来", "alive"),
    ("7", "満枠六郎", "マンワク ロクロウ", "manwaku rokuro", "従来", "alive"),
    ("8", "埋枠七郎", "ウメワク シチロウ", "umewaku shichiro", "従来", "alive"),
    ("10", "別館太郎", "ベッカン タロウ", "bekkan taro", "別館", "alive"),
    ("9", "ユニット花子", "ユニット ハナコ", "unit hanako", "ユニット", "alive"),
]
RESIDENTS = [(*r,"") for r in RESIDENTS]
SCHEDULE = [
    ("1", "", "", "09:00", "17:00", "ALL", "open", "", ""),
    ("2", "", "", "10:30", "11:00", "従来", "slot", "1", ""),
    ("3", "", "", "11:00", "11:30", "従来", "slot", "1", ""),
]
POLICY = [
    ("min_gap_days", "3", ""), ("gap_mode", "clear_days", ""), ("max_future_bookings", "1", ""),
    ("booking_horizon_days", "90", ""), ("booking_end_date", "", ""),
    ("relationship_options", "子|孫|その他", ""), ("max_visitors", "3", ""),
]
VISITS = [
    # 間隔三郎: completed yesterday -> clear_days 3 (three clear days) -> earliest is +3.
    ("1", "4", "間隔三郎", day(-1), "10:30", "11:00", "従来", "子", "1", "completed", "", ""),
    # 未確四郎: booked yesterday, never confirmed.
    ("2", "5", "未確四郎", day(-1), "10:30", "11:00", "従来", "子", "1", "booked", "", ""),
    # 看取花子: also an unconfirmed past visit; end-of-life is exempt.
    ("3", "2", "看取花子", day(-2), "11:00", "11:30", "従来", "子", "1", "booked", "", ""),
    # 予約五郎: already holds the one allowed future booking.
    ("4", "6", "予約五郎", day(20), "10:30", "11:00", "従来", "子", "1", "booked", "", ""),
    # Fills the +10 10:30 slot for 満枠六郎.
    ("5", "8", "埋枠七郎", day(10), "10:30", "11:00", "従来", "子", "1", "booked", "", ""),
]

# Two records share yesterday's slot; allocate a different identifier per start minute.
VISITS = [(r[3].replace("-","")+r[4].replace(":","")+("ab" if i==1 else "aa")+"M", *r[1:]) for i,r in enumerate(VISITS)]


@unittest.skipUnless(ENABLED, "set VISIT_CALC_TESTS=1 with LibreOffice + UNO Python")
class JudgmentTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import uno
        import build_libreoffice as builder
        import lo_adapter as a
        cls.a = a
        cls.tmp = tempfile.TemporaryDirectory()
        out = Path(cls.tmp.name) / "visit.ods"
        builder.main(out)
        name = "judge" + str(os.getpid())
        cls.proc = subprocess.Popen(["libreoffice", "--headless", "--norestore", "--nodefault", "--nofirststartwizard",
                                     f"-env:UserInstallation={(Path(cls.tmp.name)/'profile').as_uri()}",
                                     f"--accept=pipe,name={name};urp;StarOffice.ComponentContext"],
                                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        for _ in range(60):
            try:
                ctx = resolver.resolve(f"uno:pipe,name={name};urp;StarOffice.ComponentContext"); break
            except Exception:
                time.sleep(.25)
        else:
            raise RuntimeError("LibreOffice UNO connection failed")
        cls.desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        cls.doc = cls.desktop.loadComponentFromURL(uno.systemPathToFileUrl(str(out)), "_blank", 0,
                                                   (builder.prop("Hidden", True), builder.prop("MacroExecutionMode", 0)))
        for i in range(len(cls.doc.Sheets)):
            s = cls.doc.Sheets.getByIndex(i)
            if s.isProtected(): s.unprotect("")
        for i, rows in enumerate((RESIDENTS, SCHEDULE, POLICY, VISITS)):
            decoded = [tuple(a.decode(3, 3, v) if i == 2 and r[0] == "booking_end_date" and j == 1 and v
                             else a.decode(i, j, v) for j, v in enumerate(r)) for r in rows]
            width = len(a.HEADERS[i])
            sheet = cls.doc.Sheets.getByName(a.SHEET_NAMES[i + 1])
            sheet.getCellRangeByPosition(0, 7, width - 1, 6 + a.LIMITS[i]).setDataArray(
                tuple(decoded) + tuple(("",) * width for _ in range(a.LIMITS[i] - len(decoded))))
        a.use_transient_document(cls.doc)
        cls.cell(0, "B3").String = "READY"
        cls.doc.calculateAll()

    @classmethod
    def tearDownClass(cls):
        try:
            cls.doc.close(True)
            cls.desktop.terminate()
        except Exception:
            pass
        cls.proc.terminate()
        try: cls.proc.wait(5)
        except subprocess.TimeoutExpired: cls.proc.kill()
        cls.tmp.cleanup()

    @classmethod
    def cell(cls, n, address):
        return cls.doc.Sheets.getByName(cls.a.SHEET_NAMES[n]).getCellRangeByName(address)

    def choose(self, resident_id):
        r = next(r for r in RESIDENTS if r[0] == resident_id)
        label = f"{r[1]} / {r[4]} / {self.a.RESIDENT[r[5]]}"
        for a in ("B15", "B16", "B17", "B18", "B20", "B21"): self.cell(7, a).String = ""
        self.cell(7, "B4").String = label
        self.cell(0, "O4").String = label
        self.doc.calculateAll()
        self.assertEqual(int(self.cell(0, "L6").Value), int(resident_id))

    def decide(self, resident_id, offset, slot="10:30～11:00"):
        self.choose(resident_id)
        self.cell(7, "B15").Value = self.a.date_serial(TODAY + timedelta(days=offset))
        self.cell(7, "B16").String = slot
        self.doc.calculateAll()
        return self.cell(0, "B11").String

    def test_search_candidates_and_clear_stale_tail(self):
        for query, names in (("太郎", ["通常太郎", "別館太郎"]), ("タロウ", ["通常太郎", "別館太郎"]),
                             ("TARO tsujo", ["通常太郎"]), ("該当なし", [])):
            self.cell(7, "B4").String = query
            self.doc.calculateAll()
            self.assertEqual(self.cell(0, "D4").Value, len(names))
            for i, name in enumerate(names):
                self.assertTrue(self.cell(7, "M"+str(17+i)).String.startswith(name+" / "))
            self.assertEqual(self.cell(7, "M"+str(17+len(names))).String, "")

    def test_ods_session_does_not_request_save(self):
        self.choose("1")
        self.assertFalse(self.doc.isModified())
        self.cell(7,"B4").String="タロウ"
        self.doc.calculateAll()
        self.assertEqual(self.cell(0,"D4").Value,2)
        self.assertFalse(self.doc.isModified())

    def test_reception_geometry(self):
        from unittest.mock import patch
        sheet = self.doc.Sheets.getByName("受付")
        for row in (2,12,26,28):
            self.assertFalse(sheet.Rows.getByIndex(row-1).IsVisible)
        for row,pt in ((1,28),(4,32),(6,24),(14,20),(15,30),(29,46),(98,20),(105,28)):
            self.assertAlmostEqual(sheet.Rows.getByIndex(row-1).Height,pt*2540/72,delta=3,msg=str(row))
        def check_controls():
            self.a.refresh_ui()
            bounds = [(r.Position.Y,r.Size.Height) for r in
                      (self.cell(7,f"A{j}") for j in range(1,111)) if r.Size.Height]
            for i in range(sheet.DrawPage.Count):
                obj = sheet.DrawPage.getByIndex(i)
                if not obj.Control.EnableVisible:
                    continue
                # Every visible control stays inside one visible row, including after folding.
                self.assertGreater(obj.Size.Height, 650, obj.Control.Name)
                self.assertTrue(any(abs(obj.Position.Y-y-70)<20 and abs(obj.Size.Height-h+140)<20
                                    for y,h in bounds), (obj.Control.Name,obj.Position.Y,obj.Size.Height))
        with patch.object(self.a, "doc", return_value=self.doc):
            self.cell(7, "B4").String = "郎"
            self.doc.calculateAll()
            check_controls()
            self.assertTrue(sheet.Rows.getByIndex(23).IsVisible)
            self.decide("1", 3)
            check_controls()
            self.assertFalse(sheet.Rows.getByIndex(23).IsVisible)
            self.assertIn("10:30～11:00", self.cell(7, "A29").String)
            self.assertIn("従来:1", self.cell(7, "A29").String)
            self.assertIn("11:00～11:30", self.cell(7, "C29").String)
            self.a.guide()
            view=self.doc.CurrentController
            self.assertTrue(view.hasFrozenPanes())
            self.assertEqual(view.getSplitColumn(),0)
            # Calc reports the next visible split row when row 5 is folded.
            self.assertIn(view.getSplitRow(),(4,5))
            self.assertEqual(view.getCount(),2)
            panes=sorted((view.getByIndex(i) for i in range(2)),key=lambda pane:pane.getFirstVisibleRow())
            panes[1].setFirstVisibleRow(28)
            self.assertEqual(panes[0].getFirstVisibleRow(),0)
            self.assertGreaterEqual(panes[1].getFirstVisibleRow(),28)
            view.setActiveSheet(self.a.sheet(1))
            self.a.guide()
            self.assertEqual(view.getCount(),2)
            self.assertIn(sorted(view.getByIndex(i).getFirstVisibleRow() for i in range(2)),([0,4],[0,5]))
            self.assertEqual(view.Selection.RangeAddress.StartRow,3)
            self.assertIn("受付可能", self.cell(7,"C14").String)
            self.assertIn("最終面会", self.cell(7,"C6").String)
            self.assertIn("過去未確定", self.cell(7,"C1").String)
            layout=self.doc.CurrentController.Frame.LayoutManager
            initial=layout.isVisible()
            try:
                self.a.set_window_layout(False)
                self.assertFalse(layout.isVisible())
                self.a.toggle_compact_view()
                self.assertTrue(layout.isVisible())
                self.a.toggle_compact_view()
                self.assertFalse(layout.isVisible())
            finally:
                self.a.set_window_layout(initial)
            self.a.show_backup_status("最終 12/21 06:35")
            self.assertIn("12/21 06:35",sheet.DrawPage.Forms.getByName("VisitControls").getByName("manual_backup").Label)
            self.choose("5")
            check_controls()
            self.assertIn("実績が未確定",self.cell(7,"C8").String)
            self.choose("3")
            check_controls()
            self.assertTrue(sheet.Rows.getByIndex(6).IsVisible)
            self.assertIn("新規予約不可",self.cell(7,"B7").String)

    def test_available(self):
        self.assertEqual(self.decide("1", 3), "可能")

    def test_hospitalized(self):
        self.choose("3")
        self.assertEqual(self.cell(0, "L7").String, "対象者状態で不可")

    def test_gap_after_completed_visit(self):
        self.assertEqual(self.decide("4", 2), "面会間隔不足")
        self.assertEqual(self.decide("4", 3), "可能")

    def test_past_unconfirmed_blocks_booking(self):
        self.choose("5")
        self.assertEqual(self.cell(0, "L7").String, "過去未確定あり")
        self.assertEqual(self.decide("5", 5), "過去未確定あり")

    def test_end_of_life_exempt_from_unconfirmed(self):
        self.choose("2")
        self.assertEqual(self.cell(0, "L7").String, "随時可（看取り）")
        self.cell(7, "B15").Value = self.a.date_serial(TODAY + timedelta(days=1))
        self.cell(7, "B17").Value = 14 / 24
        self.cell(7, "B18").Value = 14.5 / 24
        self.doc.calculateAll()
        self.assertEqual(self.cell(0, "B11").String, "可能（看取り）")

    def test_future_booking_limit(self):
        self.choose("6")
        self.assertEqual(self.cell(0, "L7").String, "未来予約あり")

    def test_full_slot(self):
        self.assertEqual(self.decide("7", 11), "可能")
        self.assertEqual(self.cell(0, "AG8").Value, 0)
        self.assertEqual(self.decide("7", 10), "満枠")
        self.assertGreater(self.cell(0, "AG8").Value, 0)
        self.assertEqual(self.decide("7", 10, "11:00～11:30"), "可能")

    def test_custom_affiliation_label_uses_shared_remaining(self):
        rules = self.cell(2, "A11:I12")
        try:
            rules.setDataArray(((4,"","",10.5/24,11/24,"別館","slot",3,""),
                                (5,"","",9/24,17/24,"ALL","capacity",2,"")))
            self.assertEqual(self.decide("10",10), "可能")
            self.assertIn("別館:1",self.cell(7,"A29").String)
        finally:
            rules.clearContents(23)
            self.doc.calculateAll()

    def test_imos_matches_direct_count_every_minute(self):
        # At 10:30 two visits end and two begin. Also check the first and last
        # minute, completed visits, other days, custom affiliations and edits.
        cases = [
            (0, 1, "従来", "予約済み", 0),
            (590, 630, "従来", "実施済み", 0),
            (600, 630, "ユニット", "予約済み", 0),
            (600, 655, "別館", "予約済み", 0),
            (630, 660, "ユニット", "予約済み", 0),
            (630, 661, "別館", "実施済み", 0),
            (0, 1440, "従来", "取消", 0),
            (0, 1440, "別館", "来訪なし", 0),
            (0, 1440, "ユニット", "予約済み", 1),
            (1439, 1440, "別館", "予約済み", 0),
        ]
        day_value = self.a.date_serial(TODAY + timedelta(days=13))
        rows = self.cell(4, "A40:L49")
        change = self.cell(7, "X4")
        try:
            rows.setDataArray(tuple((f"case{i}", 8, "試験", day_value + offset, start/1440,
                                    end/1440, aff, "子", 1, status, "", "")
                                    for i,(start,end,aff,status,offset) in enumerate(cases)))
            self.choose("10")
            self.cell(7, "B15").Value = day_value
            for excluded in (None, 3, 5):
                change.String = "" if excluded is None else f"case{excluded}"
                self.doc.calculateAll()
                data = self.cell(0, "AB8:AD1447").getDataArray()
                selected = self.cell(0, "AT8:AT1447").getDataArray()
                for minute, actual in enumerate(data):
                    active = [aff for i,(start,end,aff,status,offset) in enumerate(cases)
                              if not offset and start <= minute < end and
                              (status == "実施済み" or (status == "予約済み" and i != excluded))]
                    expected = (active.count("ユニット"), active.count("従来"), len(active), active.count("別館"))
                    self.assertEqual((*actual, selected[minute][0]), expected, (minute, excluded))
        finally:
            change.String = ""
            rows.clearContents(23)
            self.doc.calculateAll()

    def test_shared_capacity_and_end_of_life_flag(self):
        # Existing booked 10:30 visit on +10 belongs to 従来. A global limit
        # of one must block a unit even if its own slot still has room.
        s=self.doc.Sheets.getByName("日時管理")
        p=self.doc.Sheets.getByName("制約設定")
        try:
            s.getCellRangeByName("A11:I12").setDataArray((
                (4,"","",10.5/24,11/24,"ユニット","slot",2,""),
                (5,"","",9/24,17/24,"ALL","capacity",1,""),
            ))
            self.assertEqual(self.decide("9",10),"満枠")
            self.choose("2")
            self.cell(7,"B15").Value=self.a.date_serial(TODAY+timedelta(days=10))
            self.cell(7,"B17").Value=10.5/24
            self.cell(7,"B18").Value=11/24
            self.doc.calculateAll()
            self.assertEqual(self.cell(0,"B11").String,"満枠")
            p.getCellRangeByName("A15:C15").setDataArray((("end_of_life_ignore_capacity","true",""),))
            self.doc.calculateAll()
            self.assertEqual(self.cell(0,"B11").String,"可能（看取り）")
        finally:
            s.getCellRangeByName("A11:I12").clearContents(23)
            p.getCellRangeByName("A15:C15").clearContents(23)
            self.doc.calculateAll()


if __name__ == "__main__":
    unittest.main()
