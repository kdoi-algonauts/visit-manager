import csv,sys,tempfile,unittest,zipfile
from datetime import date,datetime
from pathlib import Path
from unittest.mock import Mock,patch
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import lo_adapter as a
import schema_sync

class ResilienceTests(unittest.TestCase):
    def setUp(self):
        self.now=datetime(2026,12,19,12)
        self.rows=[]
        for i,name in enumerate(a.NAMES):
            with (schema_sync.ROOT/"sample_data"/(name+".csv")).open(encoding="utf-8-sig",newline="") as f:
                self.rows.append([tuple(a.decode(i,j,v) for j,v in enumerate(r)) for r in list(csv.reader(f))[1:]])

    def test_schema_generated(self):schema_sync.main(True)
    def test_snapshot_contains_all_future_and_no_cancelled(self):
        tables=a.emergency_tables(self.rows,self.now)
        self.assertEqual([t[0] for t in tables],["月間カレンダー","全予約一覧","入居者一覧","緊急時の操作手順"])
        future=tables[1][1][3:]
        self.assertEqual(len(future),48)
        self.assertEqual(sum(r[-1]=="実施済み" for r in future),2)
        self.assertEqual(sum(r[-1]=="実績未確定" for r in future),3)
        self.assertEqual(sum(r[-1]=="予約済み" for r in future),43)
        self.assertEqual(len(tables[2][1][3:]),200)
        self.assertEqual(tables[2][1][3][2:4],("従来","通常"))
        self.assertEqual(tables[2][1][4][2:4],("ユニット","看取り"))
        self.assertEqual(sum("–" in x for r in tables[0][1] for x in r if isinstance(x,str)),48)
        self.assertEqual(list(future),sorted(future,key=lambda r:(r[1],r[2],r[0])))
    def test_november_and_today_demonstration(self):
        november=[r for r in self.rows[3] if a.date_serial(date(2026,11,1))<=r[3]<a.date_serial(date(2026,12,1))]
        self.assertEqual(len(november),24)
        self.assertTrue(all(r[9]=="実施済み" for r in november))
        daily=a.daily_rows(self.rows,self.now)
        self.assertEqual(len(daily),6)
        self.assertEqual(sum(r[8]=="実施済み" for r in daily),2)
        self.assertEqual(sum(r[8]=="実績未確定" for r in daily),3)
        self.assertEqual(sum(r[8]=="予約済み" for r in daily),1)
    def test_month_end_clamps(self):
        self.assertEqual(a.month_end(date(2027,1,31)),date(2027,2,28))
    def test_today_includes_overdue_not_future(self):
        d=a.date_serial(self.now.date())
        r=self.rows[3][0]
        ids=[a.next_visit_id([],d+x,r[4],"M") for x in (-1,0,1)]
        self.rows[3]=[(ids[i],)+r[1:3]+(d+x,)+r[4:9]+(state,"","") for i,(x,state) in enumerate([(-1,"予約済み"),(0,"実施済み"),(1,"予約済み")])]
        self.assertEqual([r[0] for r in a.daily_rows(self.rows,self.now)],ids[:2])
    def test_shared_lock_refuses_existing_and_releases_on_exception(self):
        with tempfile.TemporaryDirectory() as t,patch.object(a,"db_path",return_value=Path(t)/"x.csv"):
            p=Path(t)/".visit-write-lock";p.mkdir()
            with self.assertRaises(ValueError):
                with a.db_lock():pass
            self.assertTrue(p.exists());p.rmdir()
            with self.assertRaises(RuntimeError):
                with a.db_lock():
                    self.assertTrue(p.exists())
                    with a.db_lock():raise RuntimeError("test")
            self.assertFalse(p.exists())
    def test_stale_save_rejected(self):
        with tempfile.TemporaryDirectory() as t,patch.object(a,"db_path",return_value=Path(t)/"x.csv"),patch.object(a,"_baseline",(b"before",)),patch.object(a,"fingerprint",return_value=(b"changed",)),patch.object(a,"_write_locked") as write:
            with self.assertRaises(ValueError):a.write(3)
            write.assert_not_called()
    def test_backup_failure_keeps_previous_latest(self):
        with tempfile.TemporaryDirectory() as t:
            root=Path(t);db=root/"db";db.mkdir()
            for n in a.NAMES:(db/(n+".csv")).write_text("dummy")
            back=root/"backup";back.mkdir();latest=back/"面会予定_最新.xlsx";latest.write_bytes(b"old")
            with patch.object(a,"db_path",side_effect=lambda i:db/(a.NAMES[i]+".csv")),patch.object(a,"persisted_rows",return_value=self.rows),patch.object(a,"export_emergency",side_effect=RuntimeError("failed")):
                with self.assertRaises(RuntimeError):a._backup_locked()
            self.assertEqual(latest.read_bytes(),b"old")
    def test_snapshot_success_replaces_only_after_check(self):
        with tempfile.TemporaryDirectory() as t:
            root=Path(t);db=root/"db";db.mkdir()
            for n in a.NAMES:(db/(n+".csv")).write_text("dummy")
            def exporter(rows,tmp,now):
                with zipfile.ZipFile(tmp,"w") as z:z.writestr("xl/workbook.xml","test")
            with patch.object(a,"db_path",side_effect=lambda i:db/(a.NAMES[i]+".csv")),patch.object(a,"persisted_rows",return_value=self.rows),patch.object(a,"export_emergency",side_effect=exporter),patch.object(a,"show_backup_status") as status:
                a._backup_locked()
                status.assert_called_once_with("最終 "+a._last_backup.strftime("%m/%d %H:%M"))
            self.assertTrue(zipfile.is_zipfile(root/"backup"/"面会予定_最新.xlsx"))
    def test_reschedule_is_single_commit_and_rolls_back_on_failure(self):
        rid=a.next_visit_id([],50001,.5,"M"); old=(rid,1,"山田太郎",50001,.5,.52,"従来","長男",2,"予約済み","","")
        rows=[old]
        values={"L6":1,"B10":50002,"D10":.5,"F10":.52,"J10":2}
        strings={"X4":rid,"B11":"可能","H10":"長男","D6":"山田太郎","F6":"従来"}
        def cell(n,k):
            obj=Mock(Value=values.get(k,0),String=strings.get(k,""))
            obj.getDataArray.return_value=(("長男",),)
            return obj
        for fail in (False,True):
            with patch.object(a,"confirm",return_value=True),patch.object(a,"guard"),patch.object(a,"ensure_saved"),patch.object(a,"calc"),patch.object(a,"guard_selection"),patch.object(a,"raw_rows",side_effect=lambda i:rows if i==3 else [("relationship_options","長男|親族",""),("max_visitors",3,"")]),patch.object(a,"cell",side_effect=cell),patch.object(a,"put") as put,patch.object(a,"write",side_effect=RuntimeError("disk") if fail else None) as w,patch.object(a,"clear_change"),patch.object(a,"clear_draft"),patch.object(a,"refresh_next"),patch.object(a,"notify"):
                if fail:
                    with self.assertRaises(RuntimeError):a.register_visit.__wrapped__()
                    self.assertEqual(put.call_args.args[1],rows)
                else:
                    a.register_visit.__wrapped__()
                    saved=put.call_args.args[1]
                    self.assertEqual(len(saved),2);self.assertEqual(saved[0][9],"取消");self.assertEqual(saved[1][9],"予約済み")
                    self.assertEqual(saved[1][10],rid)
                    self.assertEqual(saved[1][0],a.next_visit_id(rows,50002,.5,"M"))
                w.assert_called_once_with(3)
