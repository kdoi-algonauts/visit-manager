"""Visibility renderer and safe reservation-change orchestration."""
import unittest,sys
from pathlib import Path
from unittest.mock import Mock,patch
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import lo_adapter as a

class WorkflowTests(unittest.TestCase):
    def show(self,flags,config=None):
        rows=[Mock(IsVisible=i not in (2,12,26,28)) for i in range(1,229)]
        sheet=Mock();sheet.Rows.getByIndex.side_effect=lambda i:rows[i]
        sheet.DrawPage.Count=0
        cells={}
        def cell(n,key):
            return cells.setdefault((n,key),Mock(Value=flags.get(key,0),String="READY" if key=="B3" else flags.get(key,"") if key=="X4" else ""))
        with patch.object(a,"sheet",return_value=sheet),patch.object(a,"cell",side_effect=cell),patch.object(a,"calc"),patch.object(a,"choice_config",return_value=config or {"slot":(10,24),"relation":(7,8),"visitors":(3,8)}):
            a.refresh_ui()
        return {i+1:r.IsVisible for i,r in enumerate(rows)}
    def test_no_person(self):
        visible=self.show({})
        self.assertTrue(visible[4]);self.assertFalse(any(visible[i] for i in range(6,24)))
    def test_booked_only_exposes_existing_reservation(self):
        visible=self.show({"V5":1,"V6":1})
        self.assertTrue(all(visible[i] for i in (6,8,9,11)))
        self.assertFalse(any(visible[i] for i in range(13,24)))
        self.assertFalse(visible[7])
    def test_blocked_without_reservation_keeps_decision(self):
        visible=self.show({"V5":1})
        self.assertTrue(visible[7])
        self.assertFalse(visible[8] or visible[14])
    def test_stable_booking_layout(self):
        base={"V5":1,"V7":1,"V11":1}
        visible=self.show(base)
        self.assertTrue(all(visible[i] for i in (15,27,29,32,98,99,101,104,105,110)))
        self.assertFalse(any(visible[i] for i in (2,5,7,12,16,17,18,19,20,21,22,23,26,28,109)))
        for extra in ({"V9":1},{"V9":1,"V10":1}):
            self.assertEqual(visible,self.show({**base,**extra}))
    def test_dropdown_fallback(self):
        visible=self.show({"V5":1,"V7":1,"V11":1},{"slot":(30,24),"relation":(9,8),"visitors":(10,8)})
        self.assertTrue(all(visible[i] for i in (16,20,21,110)))
        self.assertFalse(any(visible[i] for i in (19,22,98,99,104,105)))
    def test_look_exception_keeps_existing_and_arbitrary_times(self):
        visible=self.show({"V5":1,"V6":1,"V7":1,"V8":1,"V9":1,"V10":1})
        self.assertTrue(all(visible[i] for i in (8,17,18,98,104,110)))
        self.assertFalse(any(visible[i] for i in (5,16,19,22,23,27)))
    def test_editing_keeps_actions_visible_without_valid_slot(self):
        visible=self.show({"V5":1,"V6":1,"V7":1,"X4":"202612201000aaM"})
        self.assertTrue(visible[10] and visible[110])
        self.assertFalse(visible[9] or visible[11] or visible[23])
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
