"""Visibility renderer and safe reservation-change orchestration."""
import unittest,sys
from pathlib import Path
from unittest.mock import Mock,patch
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import lo_adapter as a

class WorkflowTests(unittest.TestCase):
    def show(self,flags):
        rows=[Mock(IsVisible=True) for _ in range(30)]
        sheet=Mock();sheet.Rows.getByIndex.side_effect=lambda i:rows[i]
        sheet.DrawPage.Count=0
        cells={}
        def cell(n,key):
            return cells.setdefault((n,key),Mock(Value=flags.get(key,0),String=flags.get(key,"") if key=="X4" else ""))
        with patch.object(a,"sheet",return_value=sheet),patch.object(a,"cell",side_effect=cell),patch.object(a,"calc"):
            a.refresh_ui()
        return {i+1:r.IsVisible for i,r in enumerate(rows)}
    def test_no_person(self):
        visible=self.show({})
        self.assertTrue(visible[4]);self.assertFalse(any(visible[i] for i in range(6,24)))
    def test_booked_only_exposes_existing_reservation(self):
        visible=self.show({"V5":1,"V6":1})
        self.assertTrue(all(visible[i] for i in (6,7,8,9,11,12)))
        self.assertFalse(any(visible[i] for i in range(13,24)))
    def test_available_only_date_until_valid(self):
        visible=self.show({"V5":1,"V7":1,"V11":1})
        self.assertTrue(visible[15] and visible[16] and visible[19])
        self.assertFalse(visible[8] or visible[17] or visible[20] or visible[23])
    def test_valid_time_but_missing_details(self):
        visible=self.show({"V5":1,"V7":1,"V11":1,"V9":1})
        self.assertTrue(visible[20] and visible[21]);self.assertFalse(visible[23])
    def test_look_exception_keeps_existing_and_arbitrary_times(self):
        visible=self.show({"V5":1,"V6":1,"V7":1,"V8":1,"V9":1,"V10":1})
        self.assertTrue(visible[8] and visible[17] and visible[18] and visible[23])
        self.assertFalse(visible[16])
    def test_editing_keeps_actions_visible_without_valid_slot(self):
        visible=self.show({"V5":1,"V6":1,"V7":1,"X4":"202612201000aaM"})
        self.assertTrue(visible[10] and visible[23])
        self.assertFalse(visible[9] or visible[11])
    def test_cancel_requires_confirmation_and_refresh(self):
        rid=a.next_visit_id([],50000,.5,"M")
        rows=[(rid,1,"山田太郎",50000,.5,.55,"従来","長男",2,"予約済み","","")]
        inputs={"B13":Mock(String="12/22 11:00 (予約5)")}
        engine={"X4":Mock(String=""),"B13":Mock(String=rid),"L6":Mock(Value=1),"D6":Mock(String="山田太郎")}
        for yes in (False,True):
            with patch.object(a,"guard"),patch.object(a,"ensure_saved"),patch.object(a,"calc"),patch.object(a,"guard_selection"),patch.object(a,"cell",side_effect=lambda n,k:engine[k]),patch.object(a,"input_cell",side_effect=lambda k:inputs[k]),patch.object(a,"raw_rows",return_value=rows),patch.object(a,"confirm",return_value=yes),patch.object(a,"put") as put,patch.object(a,"write") as write,patch.object(a,"clear_change"),patch.object(a,"clear_draft"),patch.object(a,"refresh_next") as refresh,patch.object(a,"notify"):
                a.cancel_visit.__wrapped__()
                if yes:
                    self.assertEqual(put.call_args.args[1][0][9],"取消")
                    write.assert_called_once_with(3)
                    refresh.assert_called_once()
                else:
                    write.assert_not_called();put.assert_not_called()
