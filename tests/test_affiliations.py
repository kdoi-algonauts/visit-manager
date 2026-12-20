"""Affiliations come from visit_policy.csv (optional key) instead of fixed values."""
import sys,unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import lo_adapter as a

POLICY=[("min_gap_days","3",""),("gap_mode","clear_days",""),("max_future_bookings","1",""),
        ("booking_horizon_days","90",""),("booking_end_date","",""),
        ("relationship_options","子|孫",""),("max_visitors","3","")]

class AffiliationTests(unittest.TestCase):
    def test_default_when_key_absent(self):
        self.assertEqual(a.policy_affiliations(POLICY),("従来","ユニット"))
        self.assertEqual(len(a.validate(2,POLICY)),7)

    def test_custom_list_is_optional_eighth_key(self):
        rows=POLICY+[("affiliations","1階|2階",""),("affiliation_codes","1階:A|2階:B","")]
        self.assertEqual(a.policy_affiliations(rows),("1階","2階"))
        self.assertEqual(len(a.validate(2,rows)),9)
        with self.assertRaises(ValueError):a.validate(2,rows[1:])

    def test_invalid_lists_rejected(self):
        for value in ("1階|ALL","1階||2階"," 1階","1階|1階",""):
            with self.assertRaises(ValueError,msg=value):a.affiliation_options(value)

    def test_residents_and_schedule_follow_list(self):
        resident=(1,"山田太郎","","","1階","通常","")
        self.assertEqual(a.validate(0,[resident],affiliations=("1階","2階"))[0][4],"1階")
        with self.assertRaises(ValueError):a.validate(0,[resident])
        slot=(1,"","",.4,.45,"2階","slot",1,"")
        a.validate(1,[slot],affiliations=("1階","2階"))
        a.validate(1,[(2,"","",.375,.7,"ALL","open","","")],affiliations=("1階","2階"))
        with self.assertRaises(ValueError):a.validate(1,[slot])

    def test_reservation_keeps_affiliation_at_booking(self):
        old=(a.next_visit_id([],45000,.4,"U"),1,"山田太郎",45000,.4,.45,"旧ユニット","子",1,"実施済み","","")
        self.assertEqual(a.validate(3,[old],{"1"})[0][6],"旧ユニット")
        with self.assertRaises(ValueError):a.validate(3,[old[:6]+("",)+old[7:]],{"1"})

if __name__=="__main__":unittest.main()
