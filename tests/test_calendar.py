"""Check formula templates and rolling-calendar bounds."""
import json, pathlib, re, unittest
F=json.loads((pathlib.Path(__file__).resolve().parents[1]/"src/formulas.json").read_text())
class CalendarTests(unittest.TestCase):
    def test_horizon(self):
        self.assertEqual(F["氏名検索"]["U5"],"=EDATE(TODAY(),1)")
        self.assertIn("$U$5", F["月間カレンダー"]["D3"])
        self.assertIn("$U$5", F["予約管理"]["M8"])
    def test_ranking_tie_uses_relative_row(self):
        for row in (8,9,37):
            formula=F["予約管理"]["M"+str(row)]
            self.assertIn("$C$8:$C"+str(row)+",",formula)
            self.assertIn("$D$8:$D"+str(row)+",",formula)
            self.assertIn("$I$8:$I"+str(row)+",",formula)
            self.assertIn("$C$8:$C$3007,",formula)
    def test_calendar_covers_six_weeks(self):
        for week in range(6):
            for col in "ABCDEFG":
                date=col+str(7+week*8)
                self.assertIn(date,F["月間カレンダー"])
                self.assertIn("$P$5",F["月間カレンダー"][col+str(8+week*8)])
                self.assertIn("他",F["月間カレンダー"][col+str(14+week*8)])
    def test_list_uses_rank(self):
        self.assertIn("MATCH(ROW()-7",F["月間予約一覧"]["I8"])
        self.assertIn("'予約管理'!$P$8:$P$3007",F["月間予約一覧"]["I8"])
if __name__=="__main__": unittest.main()
