"""Shared-capacity schema and navigation contracts (no Office required)."""
import json, sys, unittest
from pathlib import Path
from unittest.mock import Mock, patch
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'src'))
import lo_adapter as a

class SharedCapacityTests(unittest.TestCase):
    def rule(self,id,day="",weekday="",start=9,end=17,aff="ALL",kind="capacity",cap=2):
        return [id,day,weekday,start/24,end/24,aff,kind,cap,""]

    def test_same_histograms_in_both_builds(self):
        arrays=json.loads((ROOT/'src/capacity_arrays.json').read_text())
        self.assertEqual(set(arrays),{f"A{c}8:A{c}1448" for c in "LMNOPQRS"})
        for span,formula in arrays.items():
            self.assertLessEqual(len(formula),255,span)
            self.assertIn("FREQUENCY(",formula)
            self.assertIn("$AK$8:$AK$1447",formula)
            edge="E" if span[1] in "LNPR" else "F"
            self.assertIn(f"${edge}$8:${edge}$3007",formula)
        for script in ("build-windows.ps1","build_libreoffice.py"):
            self.assertIn("capacity_arrays.json",(ROOT/"src"/script).read_text())
        grid=json.loads((ROOT/"src/formulas.json").read_text())["氏名検索"]
        for col,plus,minus in (("AB","AL","AM"),("AC","AN","AO"),("AD","AP","AQ"),("AT","AR","AS")):
            formula=grid[col+"8"]
            self.assertIn(f"N({col}7)+{plus}8-{minus}8",formula)
            self.assertNotIn("予約管理",formula)

    def test_global_capacity_rule(self):
        daily=self.rule(1)
        monday=self.rule(2,weekday="MON",cap=1)
        special=self.rule(3,day=50000,cap=3)
        self.assertEqual(len(a.validate(1,[daily,monday,special])),3)
        for bad in [self.rule(4,aff="従来"),self.rule(5,cap=""),self.rule(6,kind="open")]:
            with self.assertRaises(ValueError):a.validate(1,[bad])

    def test_overlapping_same_priority_rejected(self):
        with self.assertRaisesRegex(ValueError,"重複"):
            a.validate(1,[self.rule(1,end=12),self.rule(2,start=11)])
        self.assertEqual(len(a.validate(1,[self.rule(1,end=12),self.rule(2,start=12)])),2)

    def test_policy_validates_new_settings(self):
        import csv
        with (ROOT/"sample_data/visit_policy.csv").open(encoding="utf-8-sig") as f:
            rows=[tuple(a.decode(2,j,v) for j,v in enumerate(r)) for r in list(csv.reader(f))[1:]]
        self.assertEqual(len(a.validate(2,rows)),12)
        for flag in ("TRUE","False","false","True"):
            changed=[(r[0],flag,r[2]) if r[0]=="end_of_life_ignore_capacity" else r for r in rows]
            self.assertEqual(dict((r[0],r[1]) for r in a.validate(2,changed))["end_of_life_ignore_capacity"],flag.lower())
        for key,bad in (("max_choice_buttons",13),("max_time_slot_buttons",25),("end_of_life_ignore_capacity","yes")):
            changed=[(r[0],bad,r[2]) if r[0]==key else r for r in rows]
            with self.assertRaises(ValueError):a.validate(2,changed)

    def test_three_per_row(self):
        self.assertEqual([a.choice_address("slot",i) for i in range(4)],
                         ["A29:B29","C29:D29","E29:F29","A30:B30"])
        self.assertEqual(a.choice_address("slot",23),"E36:F36")

    def test_direct_today_tab_calls_same_entrypoint(self):
        with patch.object(a,"cell",return_value=Mock(String="READY")),patch.object(a,"today_view") as show,patch.object(a,"_busy",False):
            a.today_focus()
            show.assert_called_once()
        with patch.object(a,"cell",return_value=Mock(String="READY")),patch.object(a,"today_view") as show,patch.object(a,"_busy",True):
            a.today_focus()
            show.assert_not_called()

    def test_native_today_events(self):
        self.assertIn('Then TodayActivated',(ROOT/'src/build-windows.ps1').read_text(encoding='utf-8-sig'))
        self.assertIn('uri("today_focus")',(ROOT/'src/build_libreoffice.py').read_text())

if __name__=="__main__":unittest.main()
