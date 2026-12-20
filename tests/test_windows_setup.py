"""Exercise the installer on a disposable copy, substituting only COM calls."""
import csv
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
PS = shutil.which('pwsh') or shutil.which('powershell')
sys.path.insert(0, str(ROOT / 'src'))
import sample_db


@unittest.skipUnless(PS, 'PowerShell is required')
class SetupTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.dest = self.root / '面会 管理 & test'
        self.dest.mkdir()
        self.db = self.dest / 'db'
        self.book = self.dest / '面会管理.xlsm'
        for name in ('sample_data', 'schema'):
            shutil.copytree(ROOT / name, self.root / name)
        shutil.copy(ROOT / 'VERSION', self.root)
        src = self.root / 'src'
        src.mkdir()
        shutil.copy(ROOT / 'start.cmd', self.root)
        shutil.copy(ROOT / 'src/launch-windows.ps1', src)
        self.script = src / 'install-windows.ps1'
        self.source = (ROOT / 'src' / self.script.name).read_text(encoding='utf-8-sig')
        self.builder = src / 'build-windows.ps1'
        self.builder.write_text('# COM build stub')
        with ZipFile(self.root / self.book.name, 'w') as z:
            for part in ('xl/workbook.xml', 'xl/vbaProject.bin'):
                z.writestr(part, 'test')

    def install(self, answer, success=True, start=None):
        lines = self.source.splitlines()
        prompt, = [i for i,line in enumerate(lines) if 'WScript.Shell' in line]
        lines[prompt] = f'    $choice = {answer}'
        self.script.write_text('\n'.join(lines), encoding='utf-8-sig')
        extra = ['-Start', start] if start else []
        result = subprocess.run([PS, '-NoProfile', '-File', str(self.script), '-Destination', str(self.dest)] + extra,
                                capture_output=True, timeout=30)
        self.assertEqual(result.returncode == 0, success, result.stderr)
        return result

    def files(self):
        return {p.name: p.read_bytes() for p in self.db.glob('*.csv')}

    def rows(self, folder):
        rows = {}
        for p in folder.glob('*.csv'):
            with p.open(encoding='utf-8-sig', newline='') as stream:
                rows[p.name] = list(csv.reader(stream))
        return rows

    def test_sample_and_upgrade(self):
        self.install(6)
        expected = self.root / 'expected'
        sample_db.create(expected)  # same week shift as the installer
        self.assertEqual(self.rows(self.db), self.rows(expected))
        for file in ('start.cmd', 'src/launch-windows.ps1'):
            self.assertEqual((self.dest/file).read_bytes(), (ROOT/file).read_bytes())
        old = self.dest/'面会管理を起動.cmd'
        (self.dest/'start.cmd').rename(old)
        self.book.write_bytes(b'previous')
        with (self.db / 'resident_master.csv').open('ab') as f:
            f.write(b'local data')
        saved = self.files()
        self.install(2)
        self.assertFalse(old.exists())
        self.assertTrue((self.dest/'start.cmd').is_file())
        self.assertEqual(self.files(), saved)
        backup, = self.dest.glob('*_*.xlsm')
        self.assertEqual(backup.read_bytes(), b'previous')

    def test_optional_policy_settings_and_missing_required_key(self):
        self.install(7)
        policy = self.db / 'visit_policy.csv'
        lines = policy.read_bytes().splitlines(keepends=True)
        policy.write_bytes(b''.join(lines[:8]))
        saved = self.files()
        self.install(2)
        self.assertEqual(self.files(), saved)
        policy.write_bytes(b''.join(lines[:7]))
        self.install(2, False)

    def test_db_and_build_failure_are_distinct(self):
        self.install(7)
        self.book.write_bytes(b'previous')
        saved = self.files()
        self.builder.write_text("throw [InvalidCastException]::new('Specified cast is not valid.')")
        result = self.install(2, False)
        self.assertIn(b'install-windows.ps1', result.stderr)
        self.assertIn(b'Specified cast', result.stderr)
        self.assertEqual(self.files(), saved)
        self.assertEqual(self.book.read_bytes(), b'previous')
        (self.db/'visit_policy.csv').write_text('bad-header')
        result = self.install(2, False)
        self.assertNotIn(b'Specified cast', result.stderr)
        self.assertIn(b'visit_policy.csv', result.stderr)
        self.assertEqual(self.book.read_bytes(), b'previous')

    def test_excel_source_transfer_and_error_context(self):
        source = (ROOT/'src/build-windows.ps1').read_text(encoding='utf-8-sig')
        self.assertNotIn('.FormulaArray =', source)
        self.assertNotIn('.Shapes.AddTextbox(', source)
        self.assertIn('span.FormulaArray = expression', (ROOT/'src/vba/Database.bas').read_text())
        # Substitute only the Excel object. Exercise the real source transfer
        # and then inject an invalid cast through the real builder error handler.
        src = self.root/'src'
        shutil.copy(ROOT/'src/capacity_arrays.json',src)
        (self.root/self.book.name).unlink()
        stub = """
    $fake = [pscustomobject]@{cells=@{}}
    Add-Member -InputObject $fake -MemberType ScriptMethod -Name Range -Value {
        param($key)
        $this.cells[$key] = [pscustomobject]@{Value2=$null}
        return $this.cells[$key]
    }
    $path = Join-Path $PSScriptRoot 'capacity_arrays.json'
    Set-CapacitySources $fake $path
    $data = Get-Content $path -Encoding UTF8 -Raw | ConvertFrom-Json
    foreach ($entry in $data.PSObject.Properties) {
        $value = $fake.cells[$entry.Name.Substring(0,2)+'5'].Value2
        if ($value -isnot [string] -or ('=' + $value) -cne $entry.Value) {throw 'wrong histogram'}
    }
    Write-Host 'eight strings transferred'
    throw [InvalidCastException]::new('Specified cast is not valid.')
"""
        self.builder.write_text(source.replace('$excel = New-Object -ComObject Excel.Application',stub), encoding='utf-8-sig')
        result = self.install(7, False)
        self.assertIn(b'eight strings transferred',result.stdout, result.stderr.decode(errors='replace'))
        self.assertIn(b'build-windows.ps1',result.stderr)
        self.assertIn(b'Specified cast',result.stderr)
        self.assertFalse(self.book.exists())
        self.assertFalse(self.db.exists())

    def test_opened_during_build(self):
        self.install(7)
        self.book.write_bytes(b'previous')
        self.builder.write_text("Set-Content -LiteralPath (Join-Path $Destination '利用状況.txt') -Value 'PC-A'", encoding='utf-8-sig')
        self.install(2, False)
        self.assertEqual(self.book.read_bytes(), b'previous')

    def test_empty_and_failed_upgrade(self):
        self.install(7)
        self.assertTrue((self.dest / 'sample_data' / 'resident_master.csv').exists())
        for name in ('resident_master.csv','visit_reservations.csv'):
            self.assertEqual(len(self.files()[name].splitlines()), 1)
        self.assertNotIn(b'2026-12-25', self.files()['visit_schedule.csv'])
        self.install(2)
        self.book.write_bytes(b'old')
        self.builder.write_text("throw 'failed'")
        self.install(2, False)
        self.assertEqual(self.book.read_bytes(), b'old')

    def test_start_option_answers_first_run_without_dialog(self):
        # The dialog line is replaced by an invalid answer: only -Start can make this succeed.
        self.install(2, start='empty')
        for name in ('resident_master.csv','visit_reservations.csv'):
            self.assertEqual(len(self.files()[name].splitlines()), 1)

    def test_cancel_and_incomplete_database(self):
        self.install(2, False)
        self.assertFalse(self.db.exists())
        self.db.mkdir()
        self.install(6, False)
        self.assertFalse(self.book.exists())
        self.assertFalse(self.files())
