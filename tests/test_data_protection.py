"""CSV encoding check on load, and the archive tool taking the shared DB lock."""
import shutil,sys,tempfile,unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"src"))
import archive_visits as av
import lo_adapter as a

class EncodingTests(unittest.TestCase):
    def test_shift_jis_csv_is_refused_in_japanese(self):
        with tempfile.TemporaryDirectory() as d:
            p=Path(d)/"visit_reservations.csv"
            p.write_bytes((",".join(a.HEADERS[3])+"\r\n1,1,山田太郎,2026-12-01,10:30,11:00,従来,子,1,completed,,\r\n").encode("cp932"))
            with patch.object(a,"db_path",return_value=p):
                with self.assertRaisesRegex(ValueError,"UTF-8で保存されていない"):a.read_rows(3)

    def test_excel_reads_csv_through_the_check(self):
        vb=(ROOT/"src/vba/Database.bas").read_text(encoding="utf-8-sig")
        self.assertIn("InStr(s, ChrW(&HFFFD))",vb)
        self.assertEqual(vb.count("Replace(ReadCsvText(n), vbCrLf, vbLf)"),2)  # ReadDb and the backup reader
        self.assertNotIn("Replace(ReadText(DbPath(n)), vbCrLf, vbLf)",vb)

class ArchiveLockTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.src=Path(self.tmp.name)/"db";shutil.copytree(ROOT/"sample_data",self.src)
        self.dst=Path(self.tmp.name)/"out"

    def test_refuses_while_a_ui_holds_the_lock(self):
        (self.src/".visit-write-lock").mkdir()
        with self.assertRaisesRegex(RuntimeError,"DB使用中"):av.archive_visits(self.src,self.dst,date(2020,1,1))
        self.assertTrue((self.src/".visit-write-lock").is_dir())
        self.assertFalse(self.dst.exists())

    def test_holds_the_lock_while_copying_and_releases_it(self):
        seen=[]
        real=av._archive_locked
        def spy(*args):
            seen.append((self.src/".visit-write-lock"/"owner.txt").is_file())
            return real(*args)
        with patch.object(av,"_archive_locked",side_effect=spy):
            av.archive_visits(self.src,self.dst,date(2020,1,1))
        self.assertEqual(seen,[True])
        self.assertFalse((self.src/".visit-write-lock").exists())

if __name__=="__main__":unittest.main()
