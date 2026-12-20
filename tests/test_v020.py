import csv,sys,tempfile,unittest
from datetime import date,datetime
from pathlib import Path
from unittest.mock import patch
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"src"))
import lo_adapter as adapter
from archive_visits import archive_visits, partition, read_csv, SCHEMA, VISITS
import shutil

class Version20(unittest.TestCase):
    def test_scope(self):
        with (ROOT/'sample_data/visit_schedule.csv').open(encoding='utf-8-sig') as f:
            slots=[r for r in csv.DictReader(f) if r['rule_type']=='slot']
        self.assertTrue(slots)
        self.assertTrue(all(r['capacity']=='1' for r in slots))
        self.assertNotIn('slot_capacity',(ROOT/'sample_data/visit_policy.csv').read_text())

    def test_archive_preserves_current_db(self):
        with tempfile.TemporaryDirectory() as folder:
            src = Path(folder)/"db"
            dst = Path(folder)/"compact"
            shutil.copytree(ROOT/"sample_data", src)
            original = {p.name:p.read_bytes() for p in src.iterdir()}
            cutoff = date(2020,1,1)
            path = src/"visit_reservations.csv"
            rows = read_csv(path, SCHEMA[VISITS])
            rows[0][3], rows[0][9] = "2019-12-31", "cancelled"
            rows[0][0]="20191231"+rows[0][0][8:]
            with path.open("w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerows([SCHEMA[VISITS], *rows])
            original[path.name] = path.read_bytes()
            self.assertEqual(archive_visits(src,dst,cutoff), (len(rows)-1,1))
            self.assertEqual(read_csv(dst/"archive_2019.csv",SCHEMA[VISITS]), rows[:1])
            self.assertEqual({p.name:p.read_bytes() for p in src.iterdir()},original)
            for name,data in original.items():
                if name != path.name:
                    self.assertEqual((dst/name).read_bytes(),data)
            with self.assertRaises(FileExistsError):
                archive_visits(src,dst,cutoff)
            again = Path(folder)/"again"
            self.assertEqual(archive_visits(dst,again,cutoff),(len(rows)-1,0))
            self.assertEqual((again/"archive_2019.csv").read_bytes(),(dst/"archive_2019.csv").read_bytes())

    def test_archive_rejects_incomplete_schema(self):
        with tempfile.TemporaryDirectory() as folder:
            for name in ("resident_master","visit_reservations"):
                src = Path(folder)/name
                dst = Path(folder)/"out"
                shutil.copytree(ROOT/"sample_data",src)
                (src/(name+".csv")).write_text(",".join(SCHEMA[name][:-1]))
                with self.assertRaisesRegex(ValueError,"ヘッダー不一致"):
                    archive_visits(src,dst,date(2020,1,1))
                self.assertFalse(dst.exists())

    def test_history_and_archive(self):
        rows=[[f'2020010{i}1000aaM','1','架空',f'2020-01-0{i}','10:00','10:30','従来','家族','2',state,parent,'']
              for i,(state,parent) in enumerate([('completed',''),('completed',''),('cancelled',''),
                  ('booked','202001031000aaM'),('no_show',''),('cancelled','')],1)]
        active,old=partition(rows,date(2021,1,1))
        self.assertEqual([r[0] for r in active],[rows[i-1][0] for i in (2,3,4)])
        self.assertEqual([r[0] for r in old['2020']],[rows[i-1][0] for i in (1,5,6)])

    def test_totals(self):
        def visit(day,n,state):return (1,day,0,0,'','','',n,state)
        items=[visit(1,10,'実績未確定'),visit(2,2,'実績未確定'),visit(2,3,'実施済み'),
               visit(2,1,'来訪なし'),visit(2,2,'予約済み')]
        summary,previous=adapter.daily_summary(items,2)
        self.assertEqual(summary,'本日 4組 / 予定 8名　来訪済 1組　未到着 1組　要確認 1組　来訪なし 1組')
        self.assertIn('前日以前の未確定 1組',previous)

    def test_confirm_and_reverse(self):
        row=(2,1,'架空',44000,.5,.6,'従来','長女',1,'予約済み',1,'')
        with patch.object(adapter,'raw_rows',return_value=[row]) as read,patch.object(adapter,'commit_visit_rows') as save,patch.object(adapter,'confirm',return_value=True):
            adapter.change_visit_status(2,'実施済み',correction=True)
            done=save.call_args.args[1][0]
            self.assertEqual(done[10],1)
            datetime.fromisoformat(done[11])
            read.return_value=[done]
            adapter.change_visit_status(2,'予約済み',correction=True)
            self.assertEqual(save.call_args.args[1][0],row)
