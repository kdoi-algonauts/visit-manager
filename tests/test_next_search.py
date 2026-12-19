"""Exercise on-demand search orchestration without a running office process.
Spreadsheet decisions are supplied by a fake calculation engine; this does not
substitute for Calc/Excel calculation tests.
"""
from unittest.mock import patch
import unittest,sys
from datetime import date,timedelta
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import lo_adapter as a
class Cell:
    def __init__(self,v=""):self.data=v
    @property
    def Value(self):return self.data if isinstance(self.data,(int,float)) else 0
    @Value.setter
    def Value(self,v):self.data=v
    @property
    def String(self):return str(self.data)
    @String.setter
    def String(self,v):self.data=v
    @property
    def Formula(self):return str(self.data)
    @Formula.setter
    def Formula(self,v):self.data=v
class Region:
    def __init__(self,fn):self.fn=fn
    def getDataArray(self):return self.fn()
class NextTests(unittest.TestCase):
    def run_search(self,reason="",available=True,horizon_offset=2,apply=True):
        today=a.date_serial(date.today())
        cells={k:Cell(v) for k,v in {"U6":today+29,"L6":6,"B4":"佐藤","H7":today+horizon_offset,"L7":reason,"B10":"=TODAY()","SLOT":"", "W41":"09:36～10:48","B11":"可能","L5":"","M5":"","N5":""}.items()}
        checked=[]
        def get_rows():
            day=cells["B10"].Value;checked.append(day)
            if not available:return []
            return [(3,.5,.55,1,"可能",0),(2,.4,.45,1,"可能",0),(4,.3,.35,1,"満枠",1)]
        def lookup(_,address):
            return Region(get_rows) if address=="A40:F239" else cells.setdefault(address,Cell())
        with patch.object(a,"cell",lookup),patch.object(a,"input_cell",lambda addr:lookup(7,addr)),patch.object(a,"calc",lambda:None):
            a.search_next(apply)
        return cells,checked,today
    def test_earliest_allowed_date_and_time(self):
        c,days,today=self.run_search()
        self.assertEqual(days,[today+2]);self.assertEqual(c["SLOT"].String,"")
        self.assertEqual(c["B10"].Value,today+2);self.assertEqual(c["N5"].String,(date.today()+timedelta(days=2)).isoformat());self.assertEqual(c["P5"].Value,today+2)
    def test_automatic_search_preserves_booking_input(self):
        c,days,today=self.run_search(apply=False)
        self.assertEqual(days,[today+2])
        self.assertEqual(c["B10"].Formula,"=TODAY()")
        self.assertEqual(c["SLOT"].Formula,"")
        self.assertEqual(c["N5"].String,(date.today()+timedelta(days=2)).isoformat())
    def test_future_reservation_blocks(self):
        c,days,_=self.run_search("未来予約あり")
        self.assertEqual(days,[]);self.assertEqual(c["N5"].String,"未来予約あり")
    def test_end_of_life(self):
        c,days,_=self.run_search("随時可（看取り）")
        self.assertEqual(days,[]);self.assertEqual(c["N5"].String,"随時可（看取り）")
    def test_no_slots_restores_input(self):
        c,days,today=self.run_search(available=False)
        self.assertEqual(days,list(range(today+2,today+30)))
        self.assertEqual(c["B10"].Formula,"=TODAY()")
        self.assertEqual(c["N5"].String,"探索範囲（最大30日）に空きなし")
if __name__=="__main__":unittest.main()
