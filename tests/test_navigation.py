"""Navigation and logical DB mapping independent of worksheet tab order."""
import unittest
from unittest.mock import Mock, patch
import sys
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'src'))
import lo_adapter as a

class NavigationTests(unittest.TestCase):
    def test_logical_sheet_order_is_independent(self):
        document=Mock()
        with patch.object(a,'doc',return_value=document):
            a.sheet(0);a.sheet(7)
        self.assertEqual([c.args for c in document.Sheets.getByName.call_args_list],
                         [('氏名検索',),('受付',)])

    def test_guide_opens_before_database_load(self):
        calls=[]
        with patch.object(a,'guide',side_effect=lambda: calls.append('guide')), \
             patch.object(a,'load_core',side_effect=lambda: calls.append('load')):
            a.open_app.__wrapped__()
        self.assertEqual(calls,['guide','load'])

    def test_all_residents_calendar_clears_selection(self):
        cells={name:Mock(String='selected') for name in ('B4','B5','L4','M4','N4','O4','B14','D10','F10','H10','J10')}
        with patch.object(a,'cell',side_effect=lambda n,addr:cells[addr]), \
             patch.object(a,'clear_next') as next_,patch.object(a,'calc'), \
             patch.object(a,'calendar_view') as view:
            a.calendar_all.__wrapped__()
        self.assertTrue(all(cell.String=='' for cell in cells.values()))
        next_.assert_called_once()
        view.assert_called_once()

    def test_candidate_dropdown_maps_to_internal_id(self):
        values={(7,"B4"):Mock(String="山田"),(7,"B5"):Mock(String="山田花子 / ユニット / 看取り （候補2）"),
                (7,"M17:M36"):Mock(),(0,"L18"):Mock(Value=2)}
        values[7,"M17:M36"].getDataArray.return_value=[("山田太郎",),(values[7,"B5"].String,)]
        def lookup(n,addr):return values.setdefault((n,addr),Mock(String="",Value=0))
        with patch.object(a,"cell",side_effect=lookup),patch.object(a,"calc"),patch.object(a,"refresh_next") as refresh:
            a.apply_candidate()
        self.assertEqual(values[0,"L4"].Value,2)
        self.assertEqual(values[0,"M4"].String,"山田")
        self.assertEqual(values[0,"N4"].String,values[7,"B5"].String)
        refresh.assert_called_once()

    def test_unconfirmed_changed_candidate_cannot_write(self):
        values={(0,"D4"):Mock(Value=2),(7,"B5"):Mock(String="new"),(0,"N4"):Mock(String="old")}
        with patch.object(a,"cell",side_effect=lambda n,addr:values[n,addr]):
            with self.assertRaises(ValueError):a.guard_selection()

    def test_save_current_uses_logical_db_number(self):
        document=Mock()
        document.CurrentController.ActiveSheet.Name='日時管理'
        with patch.object(a,'doc',return_value=document),patch.object(a,'write') as write, \
             patch.object(a,'refresh_next'),patch.object(a,'notify'):
            a.save_current.__wrapped__()
        write.assert_called_once_with(1)

if __name__=='__main__':unittest.main()
