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
        self.assertEqual(len(rows),200)
        self.assertEqual([r[0] for r in rows],list(range(1,201)))
        self.assertEqual(len({r[1] for r in rows}),197)
        for needle,expected in (("山田",2),("山田太郎",1),("佐藤",1),("鈴木",1),("北村",5),("北村正一",3),("松井",5)):
            self.assertEqual(sum(needle in r[1] for r in rows),expected)
    def test_optional_room(self):
        rows=self.data[0]
        self.assertEqual(rows[100][6],"花")
        self.assertEqual(rows[101][6],"海")
        self.assertEqual(rows[102][6],"")
        self.assertEqual(rows[105][1:4],rows[106][1:4])
        self.assertNotEqual(rows[105][4],rows[106][4])
        self.assertEqual(rows[105][5:],rows[106][5:])
        for value in ("001","花","海","201-A",""):
            row=rows[0][:6]+(value,)
            self.assertEqual(a.validate(0,[row])[0][6],value)
    def test_roman_search_fixture(self):
        rows=self.data[0]
        self.assertTrue(all(r[3] for r in rows))
        for query,ids in (
            ("yamada",[1,2]),("yama taro",[1]),("taro yama",[1]),
            ("山田　太郎",[1]),("山田 HANAKO",[2]),("tamura sanae",[100]),("kitamura",[101,102,103,104,105]),("kitamura shoichi",[101,102,103]),("菊地 masaru",[200]),
            ("*",[]),("not found",[])
        ):
            hits=[r[0] for r in rows if all(word.lower() in (r[1]+" "+r[3]).lower() for word in query.split())]
            self.assertEqual(hits,ids,query)
    def test_old_header_rejected(self):
        with tempfile.TemporaryDirectory() as temp:
            p=Path(temp)/"resident_master.csv"
            old="id,name,name_romaji,affiliation,status,name_katakana\n1,山田太郎,yamada taro,従来,alive,ヤマダ タロウ\n"
            p.write_text(old,encoding="utf-8-sig")
            with patch.object(a,"db_path",return_value=p):
                with self.assertRaises(ValueError):a.read_rows(0)
                self.assertEqual(p.read_text(encoding="utf-8-sig"),old)
    def test_reservation_samples_and_name_not_key(self):
        people={r[0]:r for r in self.data[0]}
        rows=self.data[3]
        self.assertEqual(len(rows),85)
        self.assertEqual(sum(r[9]=="予約済み" for r in rows),46)
        self.assertTrue(all(r[2]==people[r[1]][1] for r in rows))
        # A changed display name must not change the relational key.
        r=rows[0]
        stale=r[:2]+("旧姓の例",)+r[3:]
        self.assertEqual(a.validate(3,[stale],{str(r[1])})[0][2],"旧姓の例")
        with self.assertRaises(ValueError):a.validate(3,[stale],{"99999"})
    def test_duplicate(self):
        with self.assertRaises(ValueError):
            a.validate(0,self.data[0]+self.data[0][:1])
    def test_status(self):
        with self.assertRaises(KeyError):
            a.decode(0,5,"unknown")
    def test_script_exports(self):
        self.assertEqual(len(set(f.__name__ for f in a.g_exportedScripts)),len(a.g_exportedScripts))
if __name__=="__main__":unittest.main()
