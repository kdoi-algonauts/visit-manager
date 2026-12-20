"""Static regression checks for the Windows PowerShell builder (no Excel required)."""
import re
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def cells(address):
    def coordinates(value):
        col, row = re.fullmatch(r"([A-Z]+)([0-9]+)", value).groups()
        c = 0
        for letter in col:
            c = c * 26 + ord(letter) - ord('A') + 1
        return c, int(row)
    result = set()
    for area in address.split(','):
        start, _, end = area.partition(':')
        c1, r1 = coordinates(start)
        c2, r2 = coordinates(end or start)
        result.update((c, r) for c in range(c1, c2 + 1) for r in range(r1, r2 + 1))
    return result


class WindowsBuilderTests(unittest.TestCase):
    def test_no_home_automatic_variable_collision(self):
        script = (Path(__file__).resolve().parents[1] / 'src' / 'build-windows.ps1').read_text(encoding='utf-8-sig')
        self.assertIsNone(re.search(r'\$home\b', script, re.I))
        self.assertIn("$homeSheet = $book.Worksheets.Item('氏名検索')", script)
        self.assertIn('$homeSheet.Visible = 0', script)
        self.assertIn('if ($null -eq $project)', script)

    def test_vba_local_names_do_not_shadow_module_procedures(self):
        code = (ROOT / 'src' / 'vba' / 'Database.bas').read_text(encoding='utf-8-sig')
        procedure = re.compile(r'^\s*(?:Public|Private)\s+(?:Sub|Function)\s+(\w+)\s*\((.*?)\)', re.I)
        names = {m.group(1).casefold() for line in code.splitlines() if (m := procedure.match(line))}
        self.assertIn('w', names)
        declarations = re.compile(r'(?:^|,)\s*(?:Optional\s+)?(?:(?:ByVal|ByRef)\s+)?(\w+)(?:\([^)]*\))?\s+As\b', re.I)
        for number, line in enumerate(code.splitlines(), 1):
            local = re.match(r'^\s*Dim\s+(.+)', line, re.I)
            proc = procedure.match(line)
            if local:
                declared = local.group(1)
            elif proc:
                declared = proc.group(2)
            else:
                continue
            for variable in declarations.findall(declared):
                with self.subTest(line=number, variable=variable):
                    self.assertNotIn(variable.casefold(), names)

    def test_guide_clear_contents_covers_entire_merged_cells(self):
        ns = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        with zipfile.ZipFile(ROOT / 'dist' / '面会管理_template.xlsx') as book:
            wb = ET.fromstring(book.read('xl/workbook.xml'))
            self.assertEqual(wb.find('s:sheets/s:sheet', ns).get('name'), '受付')
            sheet = ET.fromstring(book.read('xl/worksheets/sheet1.xml'))
        merges = [m.get('ref') for m in sheet.findall('s:mergeCells/s:mergeCell', ns)]
        self.assertIn('B15:F15', merges)
        sources = [
            ('src/build-windows.ps1', r"\$guide\.Range\('([^']+)'\)\.ClearContents\("),
            ('src/vba/Database.bas', r'W\(8\)\.Range\("([^"]+)"\)\.ClearContents'),
        ]
        for path, pattern in sources:
            code = (ROOT / path).read_text(encoding='utf-8-sig')
            addresses = re.findall(pattern, code, re.I)
            self.assertTrue(addresses, path)
            for address in addresses:
                cleared = cells(address)
                for merge in merges:
                    merged = cells(merge)
                    with self.subTest(path=path, address=address, merge=merge):
                        self.assertTrue(not cleared.intersection(merged) or merged <= cleared)


if __name__ == '__main__':
    unittest.main()

class CalendarExcelTests(unittest.TestCase):
    def test_native_date_styles(self):
        with zipfile.ZipFile(ROOT/'dist'/'面会管理_template.xlsx') as z:
            styles=ET.fromstring(z.read('xl/styles.xml'))
            formats={n.get('numFmtId'):n.get('formatCode') for n in styles.find('{*}numFmts')}
            for sheet,addresses in [(1,'B13 B15 Q40'),(4,'B8'),(6,'D8 D9'),(7,'B3 D3 D4'),(8,'B3 D3 A8')]:
                xml=ET.fromstring(z.read(f'xl/worksheets/sheet{sheet}.xml'))
                for addr in addresses.split():
                    c=xml.find('.//{*}c[@r="'+addr+'"]')
                    num=styles.find('{*}cellXfs')[int(c.get('s',0))].get('numFmtId')
                    expected = '[$-411]yyyy/mm/dd"（"ddd"）"' if (sheet,addr)==(1,'B15') else 'yyyy-mm-dd'
                    self.assertEqual(formats.get(num),expected,(sheet,addr))

    def test_pending_key_and_note_alignment(self):
        import json
        f=json.loads((ROOT/'src/formulas.json').read_text())
        self.assertIn('J8="予約済み"',f['予約管理']['U8'])
        self.assertNotIn('実施済み',f['予約管理']['U8'])
        for week in range(6):
            for col in 'ABCDEFG':
                self.assertIn('済：',f['月間カレンダー'][col+str(14+8*week)])
                for row in range(9+8*week,14+8*week):
                    self.assertIn('$U$8:$U$3007',f['月間カレンダー'][col+str(row)])
        vb=(ROOT/'src/vba/Database.bas').read_text()
        ps=(ROOT/'src/build-windows.ps1').read_text()
        self.assertIn('Workbook_SheetSelectionChange',ps)
        self.assertIn('M8:U3007',ps)
        self.assertIn('U8:U3007',vb)
        self.assertIn('keys(CStr(data(i, 21)))',vb)
        self.assertLess(vb.index('Then sh.Unprotect',vb.index('Public Sub RefreshCalendarNotes')),vb.index('SetBookingNote booking, message'))


class ReceptionExcelTests(unittest.TestCase):
    def test_reception_grid_and_open(self):
        with zipfile.ZipFile(ROOT/'dist'/'面会管理_template.xlsx') as z:
            sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        heights = {int(row.get('r')):row.get('ht') for row in sheet.findall('.//{*}row')}
        for height, rows in [(20,[8,14,27,98,104]),(24,[6,13]),(28,[1,3,99,102,105,108]),
                             (30,[15]),(32,[4,110]),(46,[29,36,95])]:
            self.assertEqual({float(heights[i]) for i in rows},{height})
        merged = {m.get('ref') for m in sheet.findall('.//{*}mergeCell')}
        self.assertTrue({'A6:B6','C6:D6','C1:D1','C8:F8','C14:F14','C27:F27'} <= merged)
        ps = (ROOT/'src/build-windows.ps1').read_text(encoding='utf-8-sig')
        startup = ps.split("Private Sub Workbook_Open()",1)[1].split("End Sub",1)[0]
        self.assertIn("ShowGuide", startup)
        self.assertNotIn("ShowToday", startup)
        self.assertIn("StartCompactView",startup)
        self.assertIn("Workbook_Deactivate()\n    RestoreWindowView",ps)
        self.assertIn("Workbook_Activate()\n    ApplyCompactView",ps)
        self.assertIn('Add-Button $guide "B1" "表示切替" "ToggleCompactView"',ps)
        self.assertLess(ps.index("A2,A12,A26,A28"), ps.index("function Add-Button"))

    def test_reception_freezes_through_resident(self):
        vb = (ROOT/'src/vba/Database.bas').read_text()
        guide = vb.split('Public Sub ShowGuide()',1)[1].split('End Sub',1)[0]
        self.assertIn('W(8).Range("B4").Select',guide)
        for setting in ('.SplitColumn = 0','.SplitRow = 4','.FreezePanes = True','.ScrollRow = 5'):
            self.assertIn(setting,guide)

    def test_only_runtime_workbook_blocks_saves(self):
        ps = (ROOT/'src/build-windows.ps1').read_text(encoding='utf-8-sig')
        before_save = ps.split('Private Sub Workbook_BeforeSave(',1)[1].split('End Sub',1)[0]
        self.assertIn('Cancel = True',before_save)
        closing = ps.split('Private Sub Workbook_BeforeClose(',1)[1].split('End Sub',1)[0]
        self.assertLess(closing.index('StopCompactView'),closing.index('BackupNow'))
        self.assertLess(closing.index('BackupNow'),closing.index('Me.Saved = True'))
        self.assertLess(closing.index('CancelScheduledBackup'),closing.index('Me.Saved = True'))
        self.assertNotIn('DisplayAlerts',closing)
        build = ps.split('$excel.EnableEvents = $false',1)[1].split('$book.Close($false)',1)[0]
        self.assertIn('$book.SaveAs($output,52)',build)
        self.assertNotIn('$excel.EnableEvents = $true',build)

    def test_picker_sources_match_template(self):
        vb = (ROOT/'src/vba/Database.bas').read_text()
        constants = dict(re.findall(r'Private Const (\w+) As String = "(B\d+)"', vb))
        pairs = re.findall(r'^    RefreshPicker ("B4"|\w+), "([^"]+)", (?:True|False)$', vb, re.M)
        actual = {constants.get(field, field.strip('"')): source for field, source in pairs}
        self.assertEqual(set(actual), {'B4','B9','B15','B16','B17','B18'})
        with zipfile.ZipFile(ROOT/'dist'/'面会管理_template.xlsx') as z:
            sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        for field, source in actual.items():
            rule = sheet.find(f'.//{{*}}dataValidation[@sqref="{field}"]')
            self.assertEqual(rule.findtext('{*}formula1').replace('$',''), source)
        self.assertIn('source.Resize(n, 1)', vb)

    def test_choice_buttons_and_handlers(self):
        vb = (ROOT/'src/vba/Database.bas').read_text()
        ps = (ROOT/'src/build-windows.ps1').read_text(encoding='utf-8-sig')
        self.assertIn('btn.Placement = xlFreeFloating', vb)
        self.assertIn('placementMode = xlMove\n', vb)
        self.assertIn("if ($action -eq 'ChooseReception') { $gap = 0.75 }", ps)
        self.assertIn('inset = 0.75', vb)
        self.assertNotRegex(vb, r'sh\.Rows\("\d+"\)')
        for index, name in enumerate(('ChooseFirst','ChooseSecond','ChooseThird','ChooseFourth'), 1):
            self.assertIn(f'Public Sub {name}()', vb)
            self.assertIn(f'ChooseResident {index}, "{name}"', vb)
            self.assertIn(f'"" "{name}"', ps)
        for file in ('setup.cmd','src/install-windows.ps1','src/build-windows.ps1'):
            self.assertNotIn('excel-reception.ps1', (ROOT/file).read_text())
