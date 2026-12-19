import sys, unittest
from pathlib import Path
from unittest.mock import Mock, patch
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import lo_adapter as a

class MinimumDateTests(unittest.TestCase):
    def check(self,value,text,minimum=50003,maximum=50150,enabled=1,show=True):
        field=Mock(Value=value,String=text)
        with patch.object(a,"cell",side_effect=lambda n,k:Mock(Value=enabled if k=="V7" else maximum if k=="U6" else minimum)),patch.object(a,"input_cell",return_value=field),patch.object(a,"calc"),patch.object(a,"clear_draft") as clear,patch.object(a,"notify") as notify:
            rejected=a.enforce_minimum_date(show)
            return rejected,field.String,clear.call_count,notify.call_count
    def test_early_manual_or_paste_rejected(self):
        self.assertEqual(self.check(50002,"2026-12-18"),(True,"",1,1))
    def test_minimum_and_later_allowed(self):
        for day in (50003,50004,50150):
            self.assertEqual(self.check(day,"date"),(False,"date",0,0))
    def test_upper_rejected(self):
        self.assertEqual(self.check(50151,"date"),(True,"",1,1))
    def test_automatic_search_silently_clears_stale_date(self):
        self.assertEqual(self.check(50002,"date",show=False),(True,"",1,0))
    def test_blank_not_rejected(self):
        self.assertEqual(self.check(0,""),(False,"",0,0))
    def test_text_and_fraction_rejected(self):
        self.assertEqual(self.check(0,"abc"),(True,"",1,1))
        self.assertEqual(self.check(50003.5,"date"),(True,"",1,1))
    def test_not_in_booking_flow(self):
        self.assertEqual(self.check(50002,"date",enabled=0),(False,"date",0,0))
