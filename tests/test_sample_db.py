"""Trial DB: sample dates move forward by whole weeks; other data is copied unchanged."""
import csv,sys,tempfile,unittest
from datetime import date,timedelta
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import sample_db

def rows(path):
    with path.open(encoding="utf-8-sig",newline="") as f:return list(csv.reader(f))

class SampleDbTests(unittest.TestCase):
    def test_shift_is_whole_weeks_and_never_backwards(self):
        anchor=sample_db.SAMPLE_ANCHOR
        self.assertEqual(sample_db.shift_days(anchor-timedelta(days=30)),0)
        self.assertEqual(sample_db.shift_days(anchor+timedelta(days=6)),0)
        self.assertEqual(sample_db.shift_days(anchor+timedelta(days=20)),14)

    def test_create_moves_dates_and_keeps_weekdays(self):
        source=sample_db.ROOT/"sample_data"
        with tempfile.TemporaryDirectory() as d:
            db=Path(d)/"db"
            days=sample_db.create(db,sample_db.SAMPLE_ANCHOR+timedelta(days=60))
            self.assertEqual(days,56)
            for name in ("resident_master.csv","visit_policy.csv"):
                self.assertEqual((db/name).read_bytes(),(source/name).read_bytes())
            for name,column in sample_db.DATE_COLUMN.items():
                before,after=rows(source/name),rows(db/name)
                self.assertEqual(after[0],before[0])
                for old,new in zip(before[1:],after[1:]):
                    if old[column]:
                        moved=date.fromisoformat(new[column])
                        self.assertEqual(moved,date.fromisoformat(old[column])+timedelta(days=56))
                        self.assertEqual(moved.weekday(),date.fromisoformat(old[column]).weekday())
                    ignore={column}
                    if name=="visit_reservations.csv":
                        ignore.update((0,10))
                        self.assertEqual(new[0][:8],moved.strftime("%Y%m%d"))
                        self.assertEqual(new[0][8:],old[0][8:])
                        if old[10]:
                            self.assertEqual(new[10][8:],old[10][8:])
                    self.assertEqual([v for i,v in enumerate(old) if i not in ignore],[v for i,v in enumerate(new) if i not in ignore])
            with self.assertRaises(FileExistsError):sample_db.create(db)

if __name__=="__main__":unittest.main()
