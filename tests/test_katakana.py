import csv
import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
import lo_adapter as adapter
from prepare_v020 import prepare, write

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

    def test_original_db_kept_and_existing_readings_preserved(self):
        with tempfile.TemporaryDirectory() as folder:
            src = Path(folder)/"old"
            src.mkdir()
            for file in (ROOT/"sample_data").glob("*.csv"):
                if file.stem!="resident_master":
                    (src/file.name).write_bytes(file.read_bytes())
            master="resident_master.csv"
            header=list(adapter.HEADERS[0])
            row=["1","山田太郎","yamada taro","従来","alive"]
            write(src/master,header[:-1],[row])
            initial=(src/master).read_bytes()
            new=Path(folder)/"new"
            prepare(src,new)
            self.assertEqual((src/master).read_bytes(),initial)
            with (new/master).open(encoding="utf-8-sig") as f:
                self.assertEqual(list(csv.reader(f)),[header,row+[""]])
            for file in src.glob("*.csv"):
                if file.name!=master:
                    self.assertEqual(file.read_bytes(),(new/file.name).read_bytes())
            newer=Path(folder)/"newer"
            prepare(ROOT/"sample_data",newer)
            self.assertEqual((newer/master).read_bytes(),(ROOT/"sample_data"/master).read_bytes())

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
