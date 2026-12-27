from pathlib import Path
import hashlib
import json
import threading
import tempfile
import time
import unittest
from unittest.mock import patch

from office_gui import Request, run_request, Cancelled, validate_request, summarize, export_report, StudioApp, local_document_scan
from common import ScanBlocked

HERE=Path(__file__).absolute().parents[1]
FIX=HERE/"fixtures"

def request(mode, *names, **kwargs):
    return Request(mode, tuple(str(FIX/n) for n in names), synthetic=True, **kwargs)

class BackendTests(unittest.TestCase):
    def test_ack_required(self):
        with self.assertRaises(ValueError):
            validate_request(Request("scan",(str(FIX/"synthetic.xlsx"),)))
    def test_local_scope_unsupported_in_batch(self):
        with self.assertRaises(ValueError):
            validate_request(request("batch", "synthetic.xlsx", local_static=True))
    def test_scan_each_format(self):
        for name in ("synthetic.xlsx","synthetic.docx","synthetic.pptx"):
            p=FIX/name
            sha=hashlib.sha256(p.read_bytes()).hexdigest()
            r=run_request(request("scan",name),threading.Event(),lambda *_:None)
            self.assertIn(r["status"],("observed","partial"))
            self.assertFalse(r["auto_repair"])
            self.assertEqual(hashlib.sha256(p.read_bytes()).hexdigest(),sha)
    def test_known_fixtures_for_local_path_only(self):
        for name in ("synthetic.xlsx","synthetic.docx","synthetic.pptx"):
            p=FIX/name
            before=p.read_bytes()
            r=run_request(request("scan",name,local_static=True),threading.Event(),lambda *_:None)
            self.assertIn(r["status"],("observed","partial"))
            self.assertEqual(r["evidence_kind"],"local_static_package")
            self.assertEqual(r["source"]["name"],"selected."+p.suffix.lstrip("."))
            self.assertEqual(r["modified_files"],0)
            self.assertEqual(before,p.read_bytes())
            self.assertNotIn(str(p),json.dumps(r))
    def test_local_macro_extension_not_opened(self):
        with patch("office_gui.scan_file",side_effect=AssertionError("must not open")):
            self.assertEqual(local_document_scan("never-read.xlsm")["status"],"unsupported")
    def test_all_advisors(self):
        for mode,name in (("snapshot","office-snapshot.json"),("outlook","v03/outlook-onedrive-snapshot.json"),("m365","v03/m365-windows-snapshot.json")):
            r=run_request(request(mode,name),threading.Event(),lambda *_:None)
            self.assertIn(r["status"],("observed","partial"))
            self.assertEqual(r["native_validation"],"NOT_RUN")
    def test_batch_preserve_mixed_results(self):
        with tempfile.TemporaryDirectory() as tmp:
            a=Path(tmp)/"synthetic-corrupt.xlsx"; a.write_bytes(b"invalid synthetic")
            b=Path(tmp)/"fixture.dat"; b.write_bytes(b"ignore")
            paths=(str(FIX/"synthetic.xlsx"),str(a),str(b))
            r=run_request(Request("batch",paths,synthetic=True),threading.Event(),lambda *_:None)
            self.assertEqual(len(r["reports"]),3)
            self.assertEqual(r["metadata"]["outcome_counts"]["blocked"],1)
            self.assertEqual(r["metadata"]["outcome_counts"]["unsupported"],1)
            self.assertEqual(r["status"],"partial")
    def test_cancel_preflight(self):
        c=threading.Event();c.set()
        with patch("office_gui.scan_file",side_effect=AssertionError("must not open")):
            with self.assertRaises(Cancelled):run_request(request("scan","synthetic.xlsx"),c,lambda *_:None)
    def test_cancel_batch_boundary(self):
        c=threading.Event();calls=[]
        def progress(i,n,label):
            calls.append(i);c.set()
        with self.assertRaises(Cancelled):
            run_request(request("batch","synthetic.xlsx","synthetic.docx"),c,progress)
        self.assertEqual(calls,[1])
    def test_compare_output(self):
        r=run_request(request("compare","synthetic.xlsx","synthetic.xlsx"),threading.Event(),lambda *_:None)
        self.assertEqual(r["metadata"]["comparison"],"identical_part_bytes")
        self.assertEqual(r["metadata"]["document_integrity"],"NOT_VERIFIED")
    def test_export_no_overwrite(self):
        r=run_request(request("scan","synthetic.xlsx"),threading.Event(),lambda *_:None)
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/"report.json"
            export_report(r,p); a=p.read_bytes()
            with self.assertRaises(ScanBlocked): export_report(r,p)
            self.assertEqual(p.read_bytes(),a)
            self.assertEqual(json.loads(a)["modified_files"],0)
    def test_invalid_comparison_grid_partial(self):
        from xml.etree import ElementTree as ET
        import zipfile
        src=FIX/"synthetic.xlsx"
        with tempfile.TemporaryDirectory() as tmp:
            for label in ("bounds","row","ambiguous"):
                dst=Path(tmp)/(label+".xlsx")
                with zipfile.ZipFile(src) as f,zipfile.ZipFile(dst,"w") as g:
                    for name in f.namelist():
                        raw=f.read(name)
                        if name=="xl/worksheets/sheet1.xml":
                            root=ET.fromstring(raw);q=root.tag.split("}")[0]+"}"
                            cell=next(root.iter(q+"c"))
                            if label=="bounds":cell.set("r","ZZZ1")
                            elif label=="row":cell.set("r","A2")
                            else:ET.SubElement(cell,q+"is")
                            raw=ET.tostring(root)
                        g.writestr(name,raw)
                r=run_request(Request("compare",(str(src),str(dst)),synthetic=True),threading.Event(),lambda *_:None)
                self.assertEqual(r["status"],"partial")
                self.assertEqual(r["coverage"]["cell_storage"],"PARTIAL")
                self.assertEqual(r["metadata"]["comparison"],"different_part_bytes")

class HiddenTkEntryTests(unittest.TestCase):
    """Real Tk widget/event dispatch, hidden root; no visible desktop action."""
    def setUp(self):
        import tkinter as tk
        try: self.root=tk.Tk()
        except tk.TclError as e:self.skipTest("Tk desktop unavailable")
        self.root.withdraw()
        self.application=StudioApp(self.root)
        self.addCleanup(self.dispose)
        self.root.update_idletasks()
    def dispose(self):
        import gc
        self.application.destroy()
        self.application=None
        self.root=None
        gc.collect()
    def pump(self):
        end=time.monotonic()+8
        while self.application.busy() and time.monotonic()<end:
            self.root.update();time.sleep(.02)
        self.root.update()
        self.assertFalse(self.application.busy(),"worker did not finish")
    def test_real_widget_demo_and_entrypoint(self):
        a=self.application
        self.assertEqual(str(a.start_button.cget("state")),"disabled")
        self.assertEqual(str(a.export_button.cget("state")),"disabled")
        a.demo_button.invoke()
        self.assertEqual(str(a.start_button.cget("state")),"normal")
        a.start_button.invoke();self.pump()
        self.assertIsNotNone(a.report)
        self.assertEqual(str(a.export_button.cget("state")),"normal")
        self.assertIn("Không sửa tệp",a.overview.get("1.0","end"))
        a.mode.set("compare");a.mode_changed();a.demo_button.invoke();a.start_button.invoke();self.pump()
        self.assertEqual(a.report["metadata"]["document_integrity"],"NOT_VERIFIED")
        self.assertIn("CHƯA XÁC MINH",a.overview.get("1.0","end"))
    def test_actual_widget_cancellation_drops_stale(self):
        a=self.application;a.demo_button.invoke()
        gate=threading.Event()
        def slow(*_):
            gate.wait(2)
            return {"status":"observed","findings":[],"auto_repair":False,"modified_files":0}
        with patch("office_gui.run_request",side_effect=slow):
            a.start_button.invoke();self.assertTrue(a.busy())
            a.cancel_button.invoke();gate.set();self.pump()
        self.assertIsNone(a.report)
        self.assertEqual(str(a.export_button.cget("state")),"disabled")
    def test_local_mode_ack_and_reset(self):
        a=self.application;a.demo_button.invoke()
        a.scope_local.invoke()
        self.assertFalse(a.synthetic.get())
        self.assertEqual(a.paths,())
        a.paths=(str(FIX/"synthetic.docx"),);a.selection_changed()
        a.check.invoke();a.start_button.invoke();self.pump()
        self.assertEqual(a.report["evidence_kind"],"local_static_package")
        a.mode.set("batch");a.mode_changed()
        self.assertEqual(a.scope.get(),"synthetic")
        self.assertIsNone(a.report)
if __name__=="__main__":unittest.main()
