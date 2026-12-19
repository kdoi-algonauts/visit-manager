"""Check formula templates and rolling-calendar bounds."""
import json, pathlib, re, unittest
F=json.loads((pathlib.Path(__file__).resolve().parents[1]/"src/formulas.json").read_text())
class CalendarTests(unittest.TestCase):
    def test_horizon(self):
        self.assertEqual(F["氏名検索"]["U5"],"=EDATE('月間カレンダー'!$B$3,1)")
        self.assertIn("$U$5", F["月間カレンダー"]["D3"])
        self.assertIn("$U$5", F["予約管理"]["N8"])
    def test_ranking_tie_uses_relative_row(self):
        for row in (8,9,37):
            formula=F["予約管理"]["N"+str(row)]
            self.assertIn("$D$8:$D"+str(row)+",",formula)
            self.assertIn("$E$8:$E"+str(row)+",",formula)
            self.assertIn("$J$8:$J"+str(row)+",",formula)
            self.assertIn("$D$8:$D$3007,",formula)
    def test_calendar_covers_six_weeks(self):
        for week in range(6):
            for col in "ABCDEFG":
                date=col+str(7+week*8)
                self.assertIn(date,F["月間カレンダー"])
                self.assertIn("$P$5",F["月間カレンダー"][col+str(8+week*8)])
                self.assertIn("他",F["月間カレンダー"][col+str(14+week*8)])
    def test_list_uses_rank(self):
        self.assertIn("MATCH(ROW()-7",F["月間予約一覧"]["I8"])
        self.assertIn("'予約管理'!$Q$8:$Q$3007",F["月間予約一覧"]["I8"])
    def test_all_residents_unfiltered(self):
        self.assertNotIn("$L$6",F["予約管理"]["N8"])
        self.assertNotIn("$H$4",F["月間カレンダー"]["F3"])
        self.assertNotIn("$H$4",F["月間カレンダー"]["A9"])
        self.assertNotIn("$J$4",F["月間予約一覧"]["I8"])
    def test_highlight_uses_id_not_name(self):
        self.assertIn("$L$6",F["月間カレンダー"]["H4"])
        self.assertIn("'予約管理'!$B$8:$B$3007",F["月間カレンダー"]["H9"])
        self.assertIn("'予約管理'!$B$8:$B$3007",F["月間予約一覧"]["J8"])
        self.assertIn('ISNUMBER($H$4)',F["月間カレンダー"]["D4"])
if __name__=="__main__": unittest.main()
