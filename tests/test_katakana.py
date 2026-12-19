import json
import sys
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
import lo_adapter as adapter

class KatakanaTests(unittest.TestCase):
    def test_csv_roundtrip(self):
        with patch.object(adapter,"db_path",return_value=ROOT/"sample_data/resident_master.csv"):
            people = adapter.read_rows(0)
        self.assertEqual(adapter.HEADERS[0][-1],"name_katakana")
        self.assertEqual(len(people),100)
        for r in people:
            self.assertRegex(r[5],r"^[ァ-ヿー]+ [ァ-ヿー]+$")
        self.assertEqual(people[0][-1],"ヤマダ タロウ")
        self.assertEqual(people[-1][-1],"タムラ サナエ")
        self.assertEqual(adapter.validate(0,people)[0][-1],"ヤマダ タロウ")

    def test_search_formula_in_release(self):
        with zipfile.ZipFile(ROOT/"dist/面会管理_template.xlsx") as book:
            sheet=ET.fromstring(book.read("xl/worksheets/sheet3.xml"))
        for row in (8,107):
            formula=sheet.find(f'.//{{*}}c[@r="G{row}"]/{{*}}f').text
            for col in "BCF":
                self.assertIn(col+str(row),formula)
            self.assertIn("COUNTIF($G$7:G",formula)
        formulas=json.loads((ROOT/"src/formulas.json").read_text())
        for page,cell in [("氏名検索","D4"),("氏名検索","L6"),("受付","M17")]:
            self.assertIn("'入居者管理'!$G$8:$G$507",formulas[page][cell])
