"""Run the PowerShell embedded in setup.cmd against a disposable release ZIP."""
from pathlib import Path
import os
import shutil
import subprocess
import tempfile
import unittest
import zipfile

ROOT = Path(__file__).resolve().parents[1]
PS = shutil.which('pwsh') or shutil.which('powershell')


@unittest.skipUnless(PS, 'PowerShell required')
class SetupCliTests(unittest.TestCase):
    def exercise(self, requested, expected, version=None, empty=False):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            dest = root/'面会 管理'
            dest.mkdir()
            fixture = root/'fixture.zip'
            with zipfile.ZipFile(fixture, 'w') as z:
                z.writestr('release/VERSION', version or expected[1:])
                z.writestr('release/src/install-windows.ps1',
                           'param($Destination,$Start)\nSet-Content (Join-Path $Destination "mode") $Start')
            # Stub only the network and console. Exercise parsing, choice, expansion and version check.
            wrapper = root/'run.ps1'
            wrapper.write_text("""
function Invoke-RestMethod {
    if ($env:EMPTY -eq '1') { return }
    foreach ($tag in 'v0.25.9','v0.26.1','v0.27.0','v0.26.10','v0.26.2','unrelated') {
        [pscustomobject]@{name=$tag}
    }
}
function Invoke-WebRequest {
    param([switch]$UseBasicParsing,$Uri,$OutFile,$TimeoutSec)
    if (!$Uri.EndsWith('/refs/tags/'+$env:EXPECTED)) { throw "Wrong URL: $Uri" }
    Copy-Item -LiteralPath $env:FIXTURE -Destination $OutFile
}
function Read-Host($prompt) {
    if ($prompt -like '*[0-9]*' -and $prompt -notlike '*Y/n*') {throw 'Unexpected question'}
    if ($prompt -like '番号*') {return '2'}
    return ''
}
$s=[IO.File]::ReadAllText($env:VISIT_SETUP,[Text.Encoding]::UTF8)
Invoke-Expression $s.Substring($s.IndexOf('##POWERSHELL'))
""", encoding='utf-8-sig')
            result = subprocess.run([PS,'-NoProfile','-File',str(wrapper)],capture_output=True,timeout=25,
                env=dict(os.environ, VISIT_SETUP=str(ROOT/'setup.cmd'), VISIT_VERSION=requested,
                         VISIT_DEST=str(dest), TEMP=folder, EXPECTED=expected, FIXTURE=str(fixture),
                         EMPTY=str(int(empty))))
            self.assertEqual(result.returncode, 2 if empty else 1 if version else 0, result.stdout+result.stderr)
            if version or empty:
                self.assertFalse(list(dest.iterdir()))
            else:
                self.assertEqual((dest/'.visit-manager-version').read_text(), expected)
                self.assertEqual((dest/'mode').read_text(encoding='utf-8-sig').strip(),'empty')

    def test_latest(self):
        self.exercise('', 'v0.27.0')

    def test_series_numeric_sort(self):
        self.exercise('v0.26', 'v0.26.10')

    def test_wrong_version(self):
        self.exercise('0.26.2', 'v0.26.2', version='0.26.1')

    def test_empty_catalog(self):
        self.exercise('', '', empty=True)
