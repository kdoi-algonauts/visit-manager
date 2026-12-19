"""Static regression checks for the Windows PowerShell builder (no Excel required)."""
import re
import unittest
from pathlib import Path


class WindowsBuilderTests(unittest.TestCase):
    def test_no_home_automatic_variable_collision(self):
        script = (Path(__file__).resolve().parents[1] / 'src' / 'build-windows.ps1').read_text(encoding='utf-8-sig')
        self.assertIsNone(re.search(r'\$home\b', script, re.I))
        self.assertIn("$homeSheet = $book.Worksheets.Item('氏名検索')", script)
        self.assertIn('$homeSheet.Visible = 0', script)
        self.assertIn('if ($null -eq $project)', script)


if __name__ == '__main__':
    unittest.main()
