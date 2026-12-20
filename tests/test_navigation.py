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
        with patch.object(a,'doc') as doc, patch.object(a,'set_window_layout') as layout, \
             patch.object(a,'guide',side_effect=lambda: calls.append('guide')), \
             patch.object(a,'load_core',side_effect=lambda: calls.append('load')), patch.object(a,'render_today',side_effect=lambda: calls.append('today')):
            a.open_app.__wrapped__()
            doc.return_value.setModified.assert_called_once_with(False)
            doc.return_value.disableSetModified.assert_called_once_with()
            layout.assert_called_once_with(False)
        self.assertEqual(calls,['guide','load','guide'])

    def test_all_residents_calendar_clears_selection(self):
        cells={name:Mock(String='selected') for name in ('B4','L4','M4','N4','O4','B9','B16','B17','B18','B20','B21','B3')}
        with patch.object(a,'cell',side_effect=lambda n,addr:cells[addr]), \
             patch.object(a,'clear_change'),patch.object(a,'clear_next') as next_,patch.object(a,'calc'), \
             patch.object(a,'calendar_view') as view:
            a.calendar_all.__wrapped__()
        self.assertTrue(all(v.String=='' for k,v in cells.items() if k!='B3'))
        next_.assert_called_once()
        view.assert_called_once()

    def test_partial_search_limits_dropdown_to_two_rows(self):
        name=Mock(String="山田")
        with patch.object(a,"input_cell",return_value=name),patch.object(a,"cell",return_value=Mock(Value=2)),patch.object(a,"calc"):
            a.refresh_name_list()
        name.Validation.setFormula1.assert_called_once_with("$M$17:$M$18")
        self.assertFalse(name.Validation.ShowErrorMessage)

    def test_unprocessed_name_change_cannot_write(self):
        with patch.object(a,"input_cell",return_value=Mock(String="新しい氏名")),patch.object(a,"cell",return_value=Mock(String="以前の氏名")):
            with self.assertRaises(ValueError):a.guard_selection()

    def test_unresolved_partial_name_cannot_write(self):
        with patch.object(a,"input_cell",return_value=Mock(String="山田")),patch.object(a,"cell",return_value=Mock(String="山田",Value=0)):
            with self.assertRaises(ValueError):a.guard_selection()

    def test_visible_input_address_mapping(self):
        with patch.object(a,"cell") as c:
            for address,expected in [("B4","B4"),("B10","B15"),("SLOT","B16"),("D10","B17"),("F10","B18"),("H10","B20"),("J10","B21"),("B13","B9")]:
                a.input_cell(address)
                c.assert_called_with(7,expected)

    def test_save_current_uses_logical_db_number(self):
        document=Mock()
        document.CurrentController.ActiveSheet.Name='日時管理'
        with patch.object(a,'doc',return_value=document),patch.object(a,'write') as write, \
             patch.object(a,'raw_rows',return_value=[]),patch.object(a,'refresh_next'),patch.object(a,'notify'):
            a.save_current.__wrapped__()
        write.assert_called_once_with(1)

if __name__=='__main__':unittest.main()
