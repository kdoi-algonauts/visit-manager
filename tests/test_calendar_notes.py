import sys,unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import lo_adapter as a

class CalendarNoteTests(unittest.TestCase):
    def test_exact_day_rank_and_empty_cells(self):
        calendar=[[""]*7 for _ in range(48)]
        day=50000
        calendar[0][2]=day
        calendar[2][2]="10:00 同姓同名"
        calendar[3][2]="10:00 同姓同名"
        calendar[8][2]=day+7
        calendar[10][2]="11:00 別予約"
        def row(key,rel,n):
            return (1,2,"同姓同名",day,.4,.5,"従来",rel,n,"予約済み",0,0,0,day*10000+8,0,0,0,0,0,0,key)
        records=[row(day*10000+2,"長女",3),row(day*10000+1,"長男",1),row((day+7)*10000+1,"友人",2),row(day*10000+3,"表示なし",5),row(0,"取消済み",4)]
        self.assertEqual(a.calendar_note_plan(calendar,records),{(2,8):"続柄：長男\n人数：1 人",(2,9):"続柄：長女\n人数：3 人",(2,16):"続柄：友人\n人数：2 人"})
    def test_cancellation_drops_note(self):
        grid=[[""]*7 for _ in range(48)]
        grid[0][0]=50000;grid[2][0]="old"
        self.assertEqual(a.calendar_note_plan(grid,[]),{})
