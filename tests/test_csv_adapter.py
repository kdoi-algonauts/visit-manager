"""Test native Calc adapter's CSV decoding and validation without opening Calc.
Run with the developer's UNO-capable Python (/usr/bin/python3 on Debian).
"""
import csv,sys,unittest,tempfile
from unittest.mock import patch
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import lo_adapter as a
class DBTests(unittest.TestCase):
    def setUp(self):
        self.data=[]
        for i,name in enumerate(a.NAMES):
            p=Path(__file__).resolve().parents[1]/"sample_data"/(name+".csv")
            with p.open(encoding="utf-8-sig",newline="") as f:
                rows=list(csv.reader(f))
            self.assertEqual(tuple(rows[0]),a.HEADERS[i])
            self.data.append([tuple(a.decode(i,j,v) for j,v in enumerate(r)) for r in rows[1:]])
    def test_roundtrip(self):
        ids={str(a.positive(r[0])) for r in self.data[0]}
        for i,rows in enumerate(self.data):
            serialized=a.validate(i,rows,ids)
            self.assertEqual(rows,[tuple(a.decode(i,j,v) for j,v in enumerate(r)) for r in serialized])
    def test_sample_residents_for_search(self):
        rows=self.data[0]
        self.assertEqual(len(rows),100)
        self.assertEqual([r[0] for r in rows],list(range(1,101)))
        self.assertEqual(len({r[1] for r in rows}),100)
        for needle,expected in (("山田",2),("山田太郎",1),("佐藤",1),("鈴木",1)):
            self.assertEqual(sum(needle in r[1] for r in rows),expected)
    def test_roman_search_fixture(self):
        rows=self.data[0]
        self.assertTrue(all(r[4] for r in rows))
        for query,ids in (
            ("yamada",[1,2]),("yama taro",[1]),("taro yama",[1]),
            ("山田　太郎",[1]),("山田 HANAKO",[2]),("tamura sanae",[100]),
            ("*",[]),("not found",[])
        ):
            hits=[r[0] for r in rows if all(word.lower() in (r[1]+" "+r[4]).lower() for word in query.split())]
            self.assertEqual(hits,ids,query)
    def test_legacy_resident_csv_read_only_compatibility(self):
        with tempfile.TemporaryDirectory() as temp:
            p=Path(temp)/"resident_master.csv"
            old="id,name,affiliation,status\n1,山田太郎,従来,alive\n"
            p.write_text(old,encoding="utf-8-sig")
            with patch.object(a,"db_path",return_value=p):
                self.assertEqual(a.read_rows(0),[(1,"山田太郎","従来","通常","")])
                self.assertEqual(p.read_text(encoding="utf-8-sig"),old)
                self.assertEqual(a.validated(0,a.read_rows(0)),[("1","山田太郎","従来","alive","")])
                p.write_text(old.replace("alive","alive,extra"),encoding="utf-8-sig")
                with self.assertRaises(ValueError):a.read_rows(0)
    def test_duplicate(self):
        with self.assertRaises(ValueError):
            a.validate(0,self.data[0]+self.data[0][:1])
    def test_status(self):
        with self.assertRaises(KeyError):
            a.decode(0,3,"unknown")
    def test_script_exports(self):
        self.assertEqual(len(set(f.__name__ for f in a.g_exportedScripts)),len(a.g_exportedScripts))
if __name__=="__main__":unittest.main()
