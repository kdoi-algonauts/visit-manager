import json
from pathlib import Path
import sys
import unittest
from unittest.mock import Mock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
import lo_adapter as a


class VisitorPolicyTests(unittest.TestCase):
    def setUp(self):
        with patch.object(a, "db_path", return_value=ROOT/"sample_data/visit_policy.csv"):
            self.rows = a.read_rows(2)

    def test_defaults_and_order(self):
        labels, maximum = a.visitor_policy(self.rows[::-1])
        self.assertEqual(labels, ["配偶者","子","孫","兄弟姉妹","親族","友人","その他"])
        self.assertEqual(maximum, 3)
        self.assertEqual(a.check_visitors(self.rows,"子",3),3)
        for bad in (0,4,1.5,-1,""):
            with self.assertRaises(ValueError):
                a.check_visitors(self.rows,"子",bad)
        for bad in ("","兄弟","子|孫","*","長男"):
            with self.assertRaises(ValueError):
                a.check_visitors(self.rows,bad,1)

    def test_invalid_policy(self):
        for key,invalid in [("max_visitors", [0,-1,"",3.5,32768]),
                            ("relationship_options", ["","子|","孫||子","子|子","子| 孫","子|=1"])]:
            rest = [r for r in self.rows if r[0]!=key]
            with self.assertRaises(ValueError):
                a.validate(2,rest)
            for v in invalid:
                with self.assertRaises(ValueError,msg=str(v)):
                    a.validate(2,rest+[(key,v,"")])

    def test_reconfigure(self):
        cells={}
        def cell(i,k):
            return cells.setdefault((i,k),Mock())
        rows=[("max_visitors",2,""),("relationship_options","知人|子","")]
        with patch.object(a,"cell",side_effect=cell):
            a.configure_visitor_lists(self.rows)
            a.configure_visitor_lists(rows)
        cells[7,"T40:T41"].setDataArray.assert_called_once_with((("知人",),("子",)))
        cells[7,"U40:U41"].setDataArray.assert_called_once_with(((1,),(2,)))
        cells[7,"B20"].Validation.setFormula1.assert_called_with("$T$40:$T$41")
        cells[7,"B21"].Validation.setFormula1.assert_called_with("$U$40:$U$41")
        self.assertEqual(a.check_visitors(rows,"知人",2),2)

    def test_old_values_readable_but_not_allowed_for_new_bookings(self):
        record=(a.next_visit_id([],45000,.5,"M"),1,"架空",45000,.5,.55,"従来","長男",5,"予約済み","","")
        self.assertEqual(a.validate(3,[record])[0][7:9],("長男","5"))
        with self.assertRaises(ValueError):
            a.check_visitors(self.rows,record[7],record[8])

    def test_workbook_contract(self):
        guide=json.loads((ROOT/"src/formulas.json").read_text())["受付"]
        self.assertIn("relationship_options",guide["X7"])
        self.assertIn("max_visitors",guide["V10"])
        self.assertIn("WEEKDAY",guide["B13"])
        self.assertIn("～",guide["D13"])
        self.assertIn("U7",guide["E13"])
        for builder in ["build-windows.ps1","build_libreoffice.py"]:
            code=(ROOT/"src"/builder).read_text()
            self.assertIn('"E1:F1"',code)
            self.assertNotIn("変更 / 中止",code)
        vb=(ROOT/"src/vba/Database.bas").read_text()
        self.assertIn('PolicySetting("max_visitors")',vb)
        self.assertIn('PolicySetting("relationship_options")',vb)
        self.assertIn("If n = 4 Then ConfigureVisitorLists",vb)

    def test_direct_choices_ambiguous_only(self):
        for count,expected in [(0,0),(1,0),(2,2),(3,3),(8,4)]:
            def cell(i,k):
                return Mock(String=k,Value=count if k=="D4" else 0)
            with patch.object(a,"cell",side_effect=cell):
                self.assertEqual(len(a.name_choices()),expected)

    def test_failed_search_restores_calculation(self):
        doc=Mock()
        doc.isAutomaticCalculationEnabled.return_value=True
        with patch.object(a,"doc",return_value=doc):
            with self.assertRaises(ValueError):
                with a.batch_search():
                    raise ValueError("中断")
        doc.enableAutomaticCalculation.assert_called_with(True)
        doc.unlockControllers.assert_called_once()

    def test_ambiguous_search_skips_slot_search(self):
        with patch.object(a,"cell",return_value=Mock(Value=0,String="")), \
             patch.object(a,"refresh_name_list"),patch.object(a,"refresh_next") as refresh:
            a.reset_name_input()
            refresh.assert_not_called()
