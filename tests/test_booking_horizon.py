import csv,json,sys,tempfile,unittest
from datetime import date
from pathlib import Path
from unittest.mock import Mock, patch
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import lo_adapter as a
from migrate_v017 import migrate

class BookingHorizonTests(unittest.TestCase):
    def test_policy_round_trip(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"policy.csv"
            rows=[("min_gap_days","3",""),("gap_mode","clear_days",""),("max_future_bookings","1",""),("booking_horizon_days","0",""),("booking_end_date","2027-02-28","")]
            with p.open("w",encoding="utf-8-sig",newline="") as f:csv.writer(f).writerows([a.HEADERS[2]]+rows)
            with patch.object(a,"db_path",return_value=p):
                decoded=a.read_rows(2)
                self.assertEqual(decoded[-2][1],0)
                self.assertEqual(decoded[-1][1],a.date_serial(date(2027,2,28)))
                self.assertEqual(a.validate(2,decoded),rows)
                for invalid in (-1,0.5,"abc"):
                    with self.assertRaises(ValueError):a.validate(2,decoded[:-2]+[("booking_horizon_days",invalid,""),decoded[-1]])
    def test_optional_blank_and_required_keys(self):
        rows=[("min_gap_days",3,""),("gap_mode","clear_days",""),("max_future_bookings",1,""),("booking_horizon_days","",""),("booking_end_date","","")]
        self.assertEqual(a.validate(2,rows)[-2:], [("booking_horizon_days","",""),("booking_end_date","","")])
        with self.assertRaises(ValueError):a.validate(2,rows[:-1])
    def test_migration_preserves_previous_values(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"visit_policy.csv"
            data="key,value,description\nmin_gap_days,5,間隔\ngap_mode,date_difference,\nmax_future_bookings,2,\n"
            p.write_text(data,encoding="utf-8-sig")
            original=p.read_bytes()
            backup=migrate(p)
            self.assertEqual(backup.read_bytes(),original)
            with p.open(encoding="utf-8-sig",newline="") as f:rows=list(csv.reader(f))
            self.assertEqual(rows[1:4],[["min_gap_days","5","間隔"],["gap_mode","date_difference",""],["max_future_bookings","2",""]])
            self.assertEqual(rows[4][0:2],["booking_horizon_days","90"])
            self.assertIsNone(migrate(p))
    def test_calc_policy_uses_builtin_standard_format(self):
        keys=["min_gap_days","gap_mode","max_future_bookings","booking_horizon_days","booking_end_date"]
        cells={}
        for row in range(8,21):
            cells[f"A{row}"]=Mock(String=keys[row-8] if row-8<len(keys) else "")
            cells[f"B{row}"]=Mock(Validation=Mock())
        formats=Mock()
        formats.getStandardIndex.return_value=0
        formats.queryKey.return_value=123
        with patch.object(a,"cell",side_effect=lambda n,k:cells[k]),patch.object(a,"doc",return_value=Mock(NumberFormats=formats)):
            a.policy_lists()
        self.assertEqual([cells[f"B{i}"].NumberFormat for i in range(8,13)],[0,0,0,0,123])
        formats.queryKey.assert_called_once()
        self.assertEqual(formats.queryKey.call_args.args[0],"YYYY-MM-DD")
        self.assertEqual(formats.queryKey.call_args.args[1].Language,"en")
        formats.addNew.assert_not_called()

    def test_calendar_month_clamp_and_bounds(self):
        self.assertEqual(a.calendar_shift(date(2027,1,31),1),date(2027,2,28))
        self.assertEqual(a.calendar_shift(date(2027,1,31),-1),date(2026,12,31))
        self.assertFalse(a.valid_calendar_start(0))
        self.assertFalse(a.valid_calendar_start(50000.5))
        self.assertTrue(a.valid_calendar_start(a.date_serial(date(2026,12,19))))
    def test_shared_formula_bound_and_calendar_independence(self):
        f=json.loads((Path(__file__).resolve().parents[1]/"src/formulas.json").read_text())
        self.assertIn("booking_horizon_days",f["氏名検索"]["U6"])
        self.assertIn("booking_end_date",f["氏名検索"]["U6"])
        self.assertIn("$B$10>$U$6",f["氏名検索"]["B11"])
        self.assertIn("月間カレンダー",f["予約管理"]["N8"])
        self.assertNotIn("U$6",f["予約管理"]["N8"])

if __name__=="__main__": unittest.main()
