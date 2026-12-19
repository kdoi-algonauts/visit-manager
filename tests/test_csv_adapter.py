"""Test native Calc adapter's CSV decoding and validation without opening Calc.
Run with the developer's UNO-capable Python (/usr/bin/python3 on Debian).
"""
import csv,sys,unittest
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
    def test_duplicate(self):
        with self.assertRaises(ValueError):
            a.validate(0,self.data[0]+self.data[0][:1])
    def test_status(self):
        with self.assertRaises(KeyError):
            a.decode(0,3,"unknown")
    def test_script_exports(self):
        self.assertEqual(len(set(f.__name__ for f in a.g_exportedScripts)),len(a.g_exportedScripts))
if __name__=="__main__":unittest.main()
