"""Verify batched builder formula transfer and calculation state."""
import json,re,sys,unittest
from pathlib import Path
from unittest.mock import Mock, patch
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"src"))
import build_libreoffice as b

class BuildTests(unittest.TestCase):
    def test_all_formula_cells_preserved(self):
        formulas=json.loads((b.ROOT/"src/formulas.json").read_text())
        total=batches=0
        for sheet, fs in formulas.items():
            actual={}
            for span,data in b.formula_runs(fs):
                m=re.fullmatch(r"([A-Z]+)(\d+):\1(\d+)",span)
                col,start,end=m.group(1),int(m.group(2)),int(m.group(3))
                self.assertEqual(len(data),end-start+1)
                for row,(f,) in enumerate(data,start):
                    addr=f"{col}{row}"
                    self.assertNotIn(addr,actual)
                    actual[addr]=f
                batches+=1
            expected={a:re.sub(r"'([^']+)'!",r"'\1'.",f).replace(",",";") for a,f in fs.items()}
            self.assertEqual(actual,expected,sheet)
            total+=len(fs)
        self.assertLess(batches,total//10)
    def test_calculation_restored_on_success(self):
        d=Mock()
        with patch.object(b,"configure",side_effect=lambda x:x.configured()),patch.object(b,"report"):
            b.build(d)
        names=[c[0] for c in d.mock_calls]
        self.assertEqual(names,["lockControllers","enableAutomaticCalculation","configured","calculateAll","enableAutomaticCalculation","unlockControllers","storeAsURL"])
        self.assertEqual([c.args for c in d.enableAutomaticCalculation.call_args_list],[(False,),(True,)])
    def test_calculation_restored_on_error(self):
        d=Mock()
        with patch.object(b,"configure",side_effect=RuntimeError("test")):
            with self.assertRaises(RuntimeError):b.build(d)
        self.assertEqual(d.enableAutomaticCalculation.call_args.args,(True,))
        d.unlockControllers.assert_called_once()
        d.storeAsURL.assert_not_called()

if __name__=="__main__":unittest.main()
