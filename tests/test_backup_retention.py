"""Backup generation retention, lock owner note and conflict type (Calc adapter)."""
import sys,tempfile,unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import lo_adapter as a

class RetentionTests(unittest.TestCase):
    def test_recent_kept_old_months_keep_newest(self):
        with tempfile.TemporaryDirectory() as d:
            folder=Path(d)
            names=["visit_reservations.csv.20261219_090000_000001.bak",  # recent
                   "visit_reservations.csv.20260901_090000_000001.bak",  # old, same month
                   "visit_reservations.csv.20260915_090000_000001.bak",  # old, newest of month
                   "visit_reservations.csv.20260815_101500.bak",         # old, VBA name
                   "visit_reservations.csv.20260815_101500.bak.123",     # old, VBA name, same second
                   "resident_master.csv.20260101_090000_000001.bak",     # other CSV
                   "notes.txt"]
            for n in names:(folder/n).write_text("x")
            a.prune_generations(folder,"visit_reservations.csv",date(2026,12,20))
            left=sorted(p.name for p in folder.iterdir())
        self.assertEqual(left,sorted([names[0],names[2],names[4],names[5],names[6]]))

    def test_lock_owner_shown_when_busy(self):
        with tempfile.TemporaryDirectory() as d:
            lock=Path(d)/".visit-write-lock";lock.mkdir()
            (lock/a.LOCK_OWNER).write_text("\ufeffPC-01 / staff / 2026-12-20 10:00:00",encoding="utf-8")
            self.assertIn("PC-01 / staff",a.lock_busy_message(lock))
            (lock/a.LOCK_OWNER).unlink()
            self.assertNotIn("使用中:",a.lock_busy_message(lock))

    def test_lock_writes_and_removes_owner(self):
        with tempfile.TemporaryDirectory() as d:
            db=Path(d)/"db";db.mkdir()
            with patch.object(a,"db_path",return_value=db/"resident_master.csv"):
                with a.db_lock():
                    self.assertTrue((db/".visit-write-lock"/a.LOCK_OWNER).is_file())
                    with self.assertRaises(ValueError):
                        a._lock_depth=0
                        try:
                            with a.db_lock():pass
                        finally:a._lock_depth=1
                self.assertFalse((db/".visit-write-lock").exists())

    def test_conflict_is_value_error(self):
        self.assertTrue(issubclass(a.DbConflict,ValueError))

if __name__=="__main__":unittest.main()
