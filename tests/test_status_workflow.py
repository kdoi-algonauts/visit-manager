"""Persistent status, presentation projection and single write command."""
import json,sys,unittest
from datetime import datetime,timedelta
from pathlib import Path
from unittest.mock import patch,Mock
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import lo_adapter as a

class StatusWorkflow(unittest.TestCase):
    def setUp(self):
        self.now=datetime(2026,12,19,12)
        self.day=a.date_serial(self.now.date())
        self.rid=a.next_visit_id([],self.day,10/24,"M")
        self.record=(self.rid,1,"山田太郎",self.day,10/24,11/24,"従来","長男",2,"予約済み","","")
    def status(self,s):return self.record[:9]+(s,"","")
    def test_projection_no_mutation(self):
        self.assertEqual(a.display_status(self.record,self.now),"実績未確定")
        self.assertEqual(a.display_status(self.record,self.now-timedelta(hours=2)),"予約済み")
        self.assertEqual(a.display_status(self.status("実施済み"),self.now),"実施済み")
        self.assertEqual(self.record[9],"予約済み")
    def test_transitions(self):
        self.assertTrue(a.status_transition(self.record,"実施済み",self.now,True))
        self.assertTrue(a.status_transition(self.status("実施済み"),"予約済み",self.now,True))
        self.assertTrue(a.status_transition(self.status("来訪なし"),"予約済み",self.now,True))
        self.assertFalse(a.status_transition(self.record,"予約済み",self.now,True))
        self.assertTrue(a.status_transition(self.record,"取消",self.now))
        for s,t,correction in [("取消","予約済み",True),("実施済み","予約済み",False),("予約済み","取消",True),("来訪なし","実施済み",True)]:
            with self.assertRaises(ValueError):a.status_transition(self.status(s),t,self.now,correction)
    def test_future_and_premature_no_show(self):
        tomorrow=self.record[:3]+(self.day+1,)+self.record[4:]
        with self.assertRaises(ValueError):a.status_transition(tomorrow,"実施済み",self.now,True)
        with self.assertRaises(ValueError):a.status_transition(self.record,"来訪なし",self.now-timedelta(hours=2),True)
        self.assertTrue(a.status_transition(self.record,"来訪なし",self.now,True))
    def test_one_write_and_rollback(self):
        rows=[self.record]
        with patch.object(a,"raw_rows",return_value=rows),patch.object(a,"put") as put,patch.object(a,"write",side_effect=OSError("disk")) as write:
            with self.assertRaises(OSError):a.change_visit_status(self.rid,"実施済み",correction=True)
            self.assertEqual(put.call_args_list[0].args[1][0][9],"実施済み")
            self.assertEqual(put.call_args_list[-1].args[1],rows)
            write.assert_called_once_with(3)
    def test_confirm_reversal_and_identity(self):
        rows=[self.status("実施済み")]
        with patch.object(a,"raw_rows",return_value=rows),patch.object(a,"confirm",return_value=False) as confirm,patch.object(a,"commit_visit_rows") as commit:
            self.assertFalse(a.change_visit_status(self.rid,"予約済み",correction=True))
            confirm.assert_called_once();commit.assert_not_called()
            with self.assertRaises(ValueError):a.change_visit_status(self.rid,"予約済み",resident=2,correction=True)
    def test_radio_and_past_correction(self):
        people=[(1,"山田太郎")]
        old=self.status("実施済み");old_id=a.next_visit_id([],self.day-1,10/24,"M");old=(old_id,)+old[1:3]+(self.day-1,)+old[4:]
        rows=[people,[],[],[self.record,old]]
        self.assertEqual(len(a.daily_rows(rows,self.now)),1)
        data=a.daily_rows(rows,self.now,{old_id})
        self.assertEqual(data[0][-2:],("○ 未","● 済"))
        self.assertEqual(data[1][-3:],("実績未確定","● 未","○ 済"))
    def test_backup_includes_overdue(self):
        old=self.record[:3]+(self.day-1,)+self.record[4:]
        rows=[[(1,"山田太郎","ヤマダ タロウ","yamada taro","従来","通常","")],[],[],[old]]
        self.assertEqual(a.emergency_tables(rows,self.now)[1][1][3][-1],"実績未確定")
    def test_formula_projection(self):
        f=json.loads((Path(__file__).resolve().parents[1]/"src/formulas.json").read_text())
        self.assertIn('D8+F8<=NOW()',f["予約管理"]["R8"])
        self.assertNotIn("（済）",f["予約管理"]["P8"])
        self.assertIn("'予約管理'!$R$8:$R$3007",f["月間カレンダー"]["O9"])
        self.assertIn("'予約管理'!$R$8:$R$3007",f["月間予約一覧"]["H8"])

if __name__=="__main__":unittest.main()
