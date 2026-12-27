"""R10B: exact Windows lock errors and no change of native file identity."""
import ctypes as C, hashlib, json, os, pathlib, subprocess, sys, tempfile, time, unittest
from unittest.mock import patch
ROOT=pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from common import ScanBlocked
from office_gui import StudioApp, local_document_scan
from office_studio import batch_report
from package_scan import scan_file
from verify_diff import compare_packages
from repack_lab import fixture_parts, _archive

def codes(r):return [x["code"] for x in r["findings"]]
CHILD="""import ctypes as C,sys
from ctypes import wintypes as W
k=C.WinDLL('kernel32',use_last_error=True)
f=k.CreateFileW;f.argtypes=[W.LPCWSTR,W.DWORD,W.DWORD,C.c_void_p,W.DWORD,W.DWORD,W.HANDLE];f.restype=W.HANDLE
h=f(sys.argv[1],0x80000000,0,None,3,0x80,None)
if h==C.c_void_p(-1).value: raise C.WinError(C.get_last_error())
try:
 print('LOCKED',flush=True);sys.stdin.readline()
finally:
 k.CloseHandle.argtypes=[W.HANDLE];k.CloseHandle(h)
"""
@unittest.skipUnless(os.name=="nt","Win32-only evidence")
class LockTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory(prefix="R10B-lock-")
        self.addCleanup(self.temp.cleanup)
        self.base=pathlib.Path(self.temp.name)
        self.p=self.base/"Generated test.xlsx"
        self.raw=_archive("xlsx",fixture_parts("xlsx"))
        self.sha=hashlib.sha256(self.raw).hexdigest()
        self.p.write_bytes(self.raw)
        self.q=self.base/"Second generated.xlsx";self.q.write_bytes(self.raw)
    def assert_blocked(self,r,code):
        self.assertEqual(r["status"],"blocked");self.assertEqual(codes(r),[code])
        self.assertEqual(r["native_validation"],"NOT_RUN")
        self.assertIs(r["auto_repair"],False);self.assertEqual(r["modified_files"],0)
        self.assertIsNone(r["source"]["sha256"])
        self.assertNotIn(str(self.p),json.dumps(r));self.assertNotIn("Generated test.xlsx",json.dumps(r))
    def test_exact_winerror_classification_and_no_read(self):
        for err,expected in [(32,"PKG-013"),(33,"PKG-013"),(5,"PKG-012"),(2,"PKG-012"),(87,"PKG-012")]:
            with self.subTest(err=err),patch("common.open_read",side_effect=C.WinError(err)),patch("package_scan.file_hash",side_effect=AssertionError("must not read")):
                r=local_document_scan(str(self.p));self.assert_blocked(r,expected)
                self.assertEqual(r["coverage"],{"container":"BLOCKED","domain":"NOT_RUN"})
        with patch("common.open_read",side_effect=PermissionError(13,"private path")):
            self.assert_blocked(local_document_scan(str(self.p)),"PKG-012")
        self.assertEqual(hashlib.sha256(self.p.read_bytes()).hexdigest(),self.sha)
    def test_guard_and_corrupt_not_lock(self):
        with patch("common._guard_path",side_effect=ScanBlocked("identity not verified","PKG-012")):
            self.assert_blocked(scan_file(self.p),"PKG-012")
        broken=self.base/"Corrupt.xlsx";broken.write_bytes(b"not ZIP")
        self.assertIn("PKG-001",codes(scan_file(broken)))
    def test_native_helper_scan_compare_batch_and_retry(self):
        self.assertEqual(local_document_scan(str(self.p))["status"],"observed")
        proc=subprocess.Popen([sys.executable,"-B","-c",CHILD,str(self.p)],stdin=subprocess.PIPE,stdout=subprocess.PIPE,stderr=subprocess.PIPE,text=True,encoding="utf-8",creationflags=subprocess.CREATE_NO_WINDOW)
        try:
            self.assertEqual(proc.stdout.readline().strip(),"LOCKED")
            self.assert_blocked(local_document_scan(str(self.p)),"PKG-013")
            self.assert_blocked(compare_packages(self.p,self.q),"PKG-013")
            r=batch_report(files=[str(self.p),str(self.q)])
            self.assert_blocked(r["reports"][0],"PKG-013")
            self.assertEqual(r["reports"][1]["status"],"observed")
        finally:
            if proc.poll() is None:
                proc.stdin.write("RELEASE\n");proc.stdin.flush();proc.wait(timeout=5)
            for stream in (proc.stdin,proc.stdout,proc.stderr):stream.close()
        r=local_document_scan(str(self.p))
        self.assertEqual(r["status"],"observed");self.assertEqual(r["source"]["sha256"],self.sha)
        self.assertEqual(hashlib.sha256(self.p.read_bytes()).hexdigest(),self.sha)
    def test_hidden_gui_lock_retry_and_export(self):
        import tkinter as tk
        from tkinter import filedialog
        try:root=tk.Tk()
        except tk.TclError:self.skipTest("Tk unavailable")
        root.withdraw(); app=StudioApp(root)
        def wait():
            end=time.monotonic()+8
            while app.busy() and time.monotonic()<end:
                root.update();time.sleep(.02)
            root.update();self.assertFalse(app.busy())
        proc=subprocess.Popen([sys.executable,"-B","-c",CHILD,str(self.p)],stdin=subprocess.PIPE,stdout=subprocess.PIPE,stderr=subprocess.PIPE,text=True,encoding="utf-8",creationflags=subprocess.CREATE_NO_WINDOW)
        try:
            self.assertEqual(proc.stdout.readline().strip(),"LOCKED")
            app.scope.set("local");app.scope_changed()
            with patch.object(filedialog,"askopenfilename",return_value=str(self.p)):
                app.select_button.invoke()
            app.check.invoke();app.start_button.invoke();wait()
            self.assert_blocked(app.report,"PKG-013")
            self.assertIn("PKG-013",str([app.findings.item(i)["values"] for i in app.findings.get_children()]))
            self.assertIn("32/33",app.raw.get("1.0","end"))
            result=self.base/"locked.json"
            with patch.object(filedialog,"asksaveasfilename",return_value=str(result)):
                app.export_button.invoke()
            self.assert_blocked(json.loads(result.read_text("utf-8")),"PKG-013")
            proc.stdin.write("RELEASE\n");proc.stdin.flush();proc.wait(timeout=5)
            self.assertEqual(proc.returncode,0)
            app.start_button.invoke()
            self.assertIsNone(app.report);self.assertEqual(str(app.export_button.cget("state")),"disabled")
            wait()
            self.assertEqual(app.report["status"],"observed");self.assertNotIn("PKG-013",codes(app.report))
            result=self.base/"released.json"
            with patch.object(filedialog,"asksaveasfilename",return_value=str(result)):
                app.export_button.invoke()
            self.assertEqual(json.loads(result.read_text("utf-8"))["source"]["sha256"],self.sha)
            self.assertEqual(hashlib.sha256(self.p.read_bytes()).hexdigest(),self.sha)
        finally:
            if proc.poll() is None:
                proc.stdin.write("RELEASE\n");proc.stdin.flush();proc.wait(timeout=5)
            for stream in (proc.stdin,proc.stdout,proc.stderr):stream.close()
            app.destroy()
            import gc
            del app,root;gc.collect()

if __name__=="__main__":unittest.main()
