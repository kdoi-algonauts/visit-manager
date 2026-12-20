"""setup.cmd: batch launcher plus an embedded PowerShell part that installs a chosen release tag."""
import re,unittest
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]

class SetupCmdTests(unittest.TestCase):
    def setUp(self):
        raw=(ROOT/"setup.cmd").read_bytes()
        self.raw=raw
        self.text=raw.decode("utf-8")
        marker=self.text.index("#"+"#POWERSHELL")
        self.batch,self.ps=self.text[:marker],self.text[marker:]

    def test_crlf_and_no_bom(self):
        self.assertFalse(self.raw.startswith(b"\xef\xbb\xbf"))  # cmd would print the BOM as a command
        self.assertNotRegex(self.raw.decode("utf-8"),r"(?<!\r)\n")

    def test_batch_runs_embedded_part_and_stops_before_it(self):
        self.assertIn("'#'+'#POWERSHELL'",self.batch)
        self.assertNotIn("##POWERSHELL",self.batch)
        self.assertTrue(self.batch.rstrip().endswith("exit /b 1"))
        self.assertIn('set "VISIT_VERSION=%~1"',self.batch)

    def test_downloads_a_tag_and_checks_version(self):
        self.assertIn("/tags?per_page=100",self.ps)
        self.assertIn('"refs/tags/$choice"',self.ps)
        self.assertIn("'^v\\d+\\.\\d+\\.\\d+$'",self.ps)
        self.assertIn('"v$version" -ne $choice',self.ps)
        self.assertIn("refs/heads/main",self.ps)  # only after an explicit main choice and confirmation
        self.assertLess(self.ps.index("Ask-YesNo 'main を使いますか？' $false"),self.ps.index("$ref = "))
        self.assertIn(".visit-manager-version",self.ps)

    def test_questions_stay_few_and_safe(self):
        # Latest by default; sample/empty has no default; a last confirmation before any change.
        self.assertIn('Ask-YesNo ("最新版 {0} にします。よろしいですか？" -f $releases[0]) $true',self.ps)
        self.assertIn("Ask-Choice 'はじめてのセットアップです。どちらで始めますか？'",self.ps)
        self.assertLess(self.ps.index("Ask-YesNo '始めますか？' $true"),self.ps.index("Invoke-WebRequest"))
        self.assertIn("-Start $start",self.ps)
        self.assertIn("if errorlevel 2 goto cancelled",self.batch)
        # In use through 面会管理を起動.cmd: stop before the first question.
        self.assertLess(self.ps.index("'利用状況.txt'"),self.ps.index('Ask-YesNo ("最新版'))
        self.assertIn("「面会管理を起動.cmd」をダブルクリック",self.batch)

    def test_braces_balance(self):
        code=re.sub(r"'[^'\r\n]*'|\"[^\"\r\n]*\"","",self.ps)
        self.assertEqual(code.count("{"),code.count("}"))
        self.assertEqual(code.count("("),code.count(")"))

if __name__=="__main__":unittest.main()
