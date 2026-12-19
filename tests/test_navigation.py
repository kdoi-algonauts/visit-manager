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
                         [('氏名検索',),('受付ガイド',)])

    def test_guide_opens_before_database_load(self):
        calls=[]
        with patch.object(a,'guide',side_effect=lambda: calls.append('guide')), \
             patch.object(a,'load_core',side_effect=lambda: calls.append('load')):
            a.open_app.__wrapped__()
        self.assertEqual(calls,['guide','load'])

    def test_all_residents_calendar_clears_selection(self):
        cells={name:Mock(String='selected') for name in ('B4','L4','M4','O4','B13')}
        with patch.object(a,'cell',side_effect=lambda n,addr:cells[addr]), \
             patch.object(a,'clear_next') as next_,patch.object(a,'calc'), \
             patch.object(a,'calendar_view') as view:
            a.calendar_all.__wrapped__()
        self.assertTrue(all(cell.String=='' for cell in cells.values()))
        next_.assert_called_once()
        view.assert_called_once()

    def test_save_current_uses_logical_db_number(self):
        document=Mock()
        document.CurrentController.ActiveSheet.Name='日時管理'
        with patch.object(a,'doc',return_value=document),patch.object(a,'write') as write, \
             patch.object(a,'refresh_next'),patch.object(a,'notify'):
            a.save_current.__wrapped__()
        write.assert_called_once_with(1)

if __name__=='__main__':unittest.main()
