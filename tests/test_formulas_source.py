"""src/formulas.json must equal what src/build.mjs generates (Node only, no artifact-tool)."""
import shutil,subprocess,unittest
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
NODE=shutil.which("node")

@unittest.skipUnless(NODE,"Node.js is required")
class FormulasSourceTests(unittest.TestCase):
    def test_formulas_json_is_generated_from_build_mjs(self):
        result=subprocess.run([NODE,"src/build.mjs","--check"],cwd=ROOT,capture_output=True,text=True,timeout=120)
        self.assertEqual(result.returncode,0,result.stderr)

if __name__=="__main__":unittest.main()
