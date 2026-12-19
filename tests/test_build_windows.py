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
