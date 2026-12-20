"""Exercise the real launcher with the dialog and Office process replaced."""
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import time
import unittest

ROOT = Path(__file__).resolve().parents[1]
PS = shutil.which('pwsh') or shutil.which('powershell')


@unittest.skipUnless(PS, 'PowerShell required')
class LauncherTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name) / '共有 & test'
        self.script = self.root / 'src/launch-windows.ps1'
        self.script.parent.mkdir(parents=True)
        self.status = self.root / '利用状況.txt'
        self.xlsm = self.root / '面会管理.xlsm'
        self.ods = self.root / '面会管理.ods'
        source = (ROOT / 'src/launch-windows.ps1').read_text(encoding='utf-8-sig')
        i = source.index('    return (New-Object')
        j = source.index('\n}',i)
        source = source[:i]+"""    [Console]::WriteLine($message)
    return [int]$env:ANSWER"""+source[j:]
        i = source.index('    if ($path -eq $excel)')
        j = source.index('\n}',i)
        source = source[:i]+"""    if ($env:FAIL) { throw 'start failed' }
    [IO.File]::WriteAllText($marker, $path)"""+source[j:]
        self.script.write_text(source, encoding='utf-8-sig')

    def start(self, pc, answer='6', fail=''):
        proc = subprocess.Popen([PS,'-NoProfile','-File',str(self.script)],
                                env=dict(os.environ,COMPUTERNAME=pc,USERNAME='operator',ANSWER=answer,FAIL=fail),
                                stdout=subprocess.PIPE,stderr=subprocess.STDOUT)
        def finish():
            if proc.poll() is None:
                proc.kill()
            proc.communicate()
        self.addCleanup(finish)
        return proc

    def test_simultaneous(self):
        self.xlsm.touch()
        self.ods.touch()
        a = self.start('PC-A')
        b = self.start('PC-B','7')
        for _ in range(150):
            if a.poll() is not None or b.poll() is not None:
                break
            time.sleep(.1)
        winner, blocked, pc = (a,b,'PC-A') if a.poll() is None else (b,a,'PC-B')
        output = blocked.communicate(timeout=5)[0]
        self.assertEqual(blocked.returncode,0,output)
        self.assertIn(pc.encode(), output)
        info = self.status.read_text(encoding='utf-8-sig')
        self.assertIn(pc,info)
        self.assertIn('operator',info)
        self.assertIn('Excel' if pc=='PC-A' else 'LibreOffice Calc',info)
        lock, = self.root.glob('*~*面会管理.*')
        lock.unlink()
        out = winner.communicate(timeout=10)[0]
        self.assertEqual(winner.returncode,0,out)
        self.assertFalse(self.status.exists())

    def test_cancel_failure_and_stale_marker(self):
        self.xlsm.touch()
        self.ods.touch()
        p = self.start('PC','2')
        p.communicate(timeout=8)
        self.assertEqual(p.returncode,0)
        self.assertFalse(self.status.exists())
        self.xlsm.unlink()
        p = self.start('PC',fail='1')
        self.assertIn(b'start failed',p.communicate(timeout=8)[0])
        self.assertFalse(self.status.exists())
        self.status.write_text('PC-OLD')
        p = self.start('PC')
        self.assertIn(b'PC-OLD',p.communicate(timeout=8)[0])
        self.assertEqual(self.status.read_text(),'PC-OLD')


class LauncherFileTests(unittest.TestCase):
    def test_cmd_runs_from_any_share(self):
        cmd = (ROOT / '面会管理を起動.cmd').read_bytes()
        self.assertIn(b'-ExecutionPolicy Bypass', cmd)
        self.assertNotIn(b'\n', cmd.replace(b'\r\n', b''))

    def test_network_errors_are_explained(self):
        source = (ROOT / 'src/launch-windows.ps1').read_text(encoding='utf-8-sig')
        self.assertIn('直前に使用が終わりました', source)
        self.assertIn('共有フォルダーを確認できなくなりました', source)
