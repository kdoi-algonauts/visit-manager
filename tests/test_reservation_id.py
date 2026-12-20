"""Fixed-width reservation IDs and cross-affiliation allocation."""
import sys,unittest
from pathlib import Path
from datetime import date
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import lo_adapter as a
from archive_visits import partition

class ReservationIDs(unittest.TestCase):
    def setUp(self):
        self.day=a.date_serial(date(2026,12,20))
        self.start=10/24

    def row(self,ident,aff="従来",status="予約済み"):
        return (ident,1,"山田太郎",self.day,self.start,10.5/24,aff,"子",1,status,"","")

    def test_shared_sequence_and_cancelled_history(self):
        rows=[]
        for letter,code,status in zip("abcde","UMUUM",["予約済み","取消","予約済み","取消","予約済み"]):
            ident=a.next_visit_id(rows,self.day,self.start,code)
            self.assertEqual(ident,"202612201000a"+letter+code)
            rows.append(self.row(ident,"ユニット" if code=="U" else "従来",status))
        self.assertEqual(sum(r[9]=="予約済み" for r in rows),3)
        self.assertEqual(a.next_visit_id(rows,self.day,self.start,"U"),"202612201000afU")
        self.assertEqual(a.next_visit_id(rows,self.day+1,self.start,"M"),"202612211000aaM")

    def test_rollover_exhaustion(self):
        for highest,expected in [("az","ba"),("zy","zz")]:
            rows=[self.row("202612201000"+highest+"M",status="取消")]
            self.assertEqual(a.next_visit_id(rows,self.day,self.start,"U"),"202612201000"+expected+"U")
        with self.assertRaisesRegex(ValueError,"zz"):
            a.next_visit_id([self.row("202612201000zzM",status="取消")],self.day,self.start,"M")

    def test_validate_invalid_keys_and_cross_affiliation_duplicate(self):
        row=self.row("202612201000aaM")
        self.assertEqual(a.validate(3,[row])[0][0],row[0])
        for ident in (1,"1","202612201000u1","202612201000AAM","202612201000aam","202612201030aaM"):
            with self.subTest(ident=ident),self.assertRaises(ValueError):a.validate(3,[self.row(ident)])
        with self.assertRaises(ValueError):a.validate(3,[row,self.row("202612201000aaU","ユニット")])

    def test_affiliation_codes(self):
        self.assertEqual(a.policy_affiliation_codes([]),{"従来":"M","ユニット":"U"})
        self.assertEqual(a.policy_affiliation_codes([("affiliations","1階|2階",""),("affiliation_codes","1階:A|2階:B","")]),{"1階":"A","2階":"B"})
        for value in ("1階:a","1階:AA","1階:A|2階:A","1階:A|1階:B"):
            with self.assertRaises(ValueError):a.affiliation_codes(value)

    def test_archive_reschedule_to_earlier_date_and_cycle(self):
        old=["202012201000aaM","1","架空","2020-12-20","10:00","10:30","従来","子","1","cancelled","",""]
        child=["202012191000aaM","1","架空","2020-12-19","10:00","10:30","従来","子","1","booked",old[0],""]
        active,archived=partition([old,child],date(2021,1,1))
        self.assertEqual(active,[child,old])
        self.assertFalse(archived)
        old[10]=child[0]
        with self.assertRaisesRegex(ValueError,"循環"):partition([old,child],date(2021,1,1))
