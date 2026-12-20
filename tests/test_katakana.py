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
        self.assertEqual(adapter.HEADERS[0],("id","name","name_katakana","name_romaji","affiliation","status","room"))
        self.assertEqual(len(people),200)
        self.assertEqual(people[1][2:],("ヤマダ ハナコ","yamada hanako","ユニット","看取り",""))
        self.assertEqual(adapter.validate(0,people)[1][5],"end_of_life")
        for r in people:
            self.assertRegex(r[2],r"^[ァ-ヿー]+ [ァ-ヿー]+$")
        self.assertEqual(people[0][2],"ヤマダ タロウ")
        self.assertEqual(people[99][2],"タムラ サナエ")
        self.assertEqual(adapter.validate(0,people)[0][2],"ヤマダ タロウ")

    def test_search_formula_in_release(self):
        with zipfile.ZipFile(ROOT/"dist/面会管理_template.xlsx") as book:
            sheet=ET.fromstring(book.read("xl/worksheets/sheet3.xml"))
        for row in (8,107,207):
            formula=sheet.find(f'.//{{*}}c[@r="H{row}"]/{{*}}f').text
            key=sheet.find(f'.//{{*}}c[@r="I{row}"]/{{*}}f').text
            self.assertIn(f"FIND('受付'!$H$4,I{row})",formula)
            for col in "BCD":
                self.assertIn(col+str(row),key)
            self.assertIn("COUNTIF($H$7:H",formula)
        formulas=json.loads((ROOT/"src/formulas.json").read_text())
        for cell,col in [("F6","E"),("H6","F"),("C17","E"),("D17","F")]:
            self.assertIn(f"'入居者管理'!${col}$8:${col}$507", formulas["氏名検索"][cell])
        for page,cell in [("氏名検索","D4"),("氏名検索","L6"),("受付","M17")]:
            self.assertIn("'入居者管理'!$H$8:$H$507",formulas[page][cell])
