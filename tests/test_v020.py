import csv,sys,tempfile,unittest
from datetime import date,datetime
from pathlib import Path
from unittest.mock import patch
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"src"))
import lo_adapter as adapter
from prepare_v020 import prepare, partition, SCHEMA, VISITS, write

class Version20(unittest.TestCase):
    def test_scope(self):
        with (ROOT/'sample_data/visit_schedule.csv').open(encoding='utf-8-sig') as f:
            slots=[r for r in csv.DictReader(f) if r['rule_type']=='slot']
        self.assertTrue(slots)
        self.assertTrue(all(r['capacity']=='1' for r in slots))
        self.assertNotIn('slot_capacity',(ROOT/'sample_data/visit_policy.csv').read_text())

    def test_migration(self):
        with tempfile.TemporaryDirectory() as td:
            src=Path(td)/'src'
            dst=Path(td)/'dst'
            src.mkdir()
            for name,header in SCHEMA.items():
                path=src/(name+'.csv')
                if name==VISITS:
                    write(path,header[:-2],[['1','1','架空','2020-01-02','10:00','10:30','従来','長男','1','booked']])
                else:path.write_bytes((ROOT/'sample_data'/path.name).read_bytes())
            prior={p.name:p.read_bytes() for p in src.iterdir()}
            self.assertEqual(prepare(src,dst),(1,0))
            with self.assertRaises(FileExistsError):prepare(src,dst)
            self.assertEqual(prior,{p.name:p.read_bytes() for p in src.iterdir()})
            for name in ('visit_schedule.csv','visit_policy.csv'):
                self.assertEqual(prior[name],(dst/name).read_bytes())
            with patch.object(adapter,'db_path',side_effect=lambda i:dst/(adapter.NAMES[i]+'.csv')):
                self.assertEqual(adapter.persisted_rows()[3][0][10:],("",""))

    def test_history_and_archive(self):
        rows=[[str(i),'1','架空',f'2020-01-0{i}','10:00','10:30','従来','家族','2',state,parent,'']
              for i,(state,parent) in enumerate([('completed',''),('completed',''),('cancelled',''),
                  ('booked','3'),('no_show',''),('cancelled','')],1)]
        active,old=partition(rows,date(2021,1,1))
        self.assertEqual([r[0] for r in active],['2','3','4','6'])
        self.assertEqual([r[0] for r in old['2020']],['1','5'])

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
