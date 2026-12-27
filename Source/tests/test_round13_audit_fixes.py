"""R13 regression: mixed recognized namespaces, slide numeric ID and UI status."""
import hashlib,json,pathlib,sys,tempfile,time,threading,unittest,zipfile
from unittest.mock import patch
from xml.etree import ElementTree as E
ROOT=pathlib.Path(__file__).resolve().parents[1];sys.path.insert(0,str(ROOT))
from package_scan import scan_file
from verify_diff import compare_packages
from document_scan import analyze_document
from test_document_scan import deck
from office_gui import StudioApp
T="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
Q="{http://purl.oclc.org/ooxml/spreadsheetml/main}"
X="{urn:synthetic-extension}"
class MixedTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory(prefix="R13-mixed-");self.addCleanup(self.tmp.cleanup)
        self.p=pathlib.Path(self.tmp.name)/"sample.xlsx"
        with zipfile.ZipFile(ROOT/"fixtures"/"synthetic.xlsx") as z:self.parts={n:z.read(n) for n in z.namelist()}
    def check(self,edit,expected):
        parts=dict(self.parts)
        wb=E.fromstring(parts["xl/workbook.xml"]);sheet=E.fromstring(parts["xl/worksheets/sheet1.xml"])
        edit(wb,sheet)
        parts["xl/workbook.xml"]=E.tostring(wb);parts["xl/worksheets/sheet1.xml"]=E.tostring(sheet)
        with zipfile.ZipFile(self.p,"w",compression=zipfile.ZIP_STORED) as z:
            for k,v in parts.items():z.writestr(k,v)
        h=hashlib.sha256(self.p.read_bytes()).hexdigest()
        r=scan_file(self.p);d=compare_packages(self.p,self.p)
        self.assertEqual(r["status"],expected);self.assertEqual(d["status"],expected)
        self.assertEqual(d["coverage"]["part_bytes"],"OBSERVED")
        self.assertEqual(d["coverage"]["cell_storage"],expected.upper())
        self.assertEqual(d["metadata"]["document_integrity"],"NOT_VERIFIED")
        self.assertEqual(hashlib.sha256(self.p.read_bytes()).hexdigest(),h)
        if expected=="partial":
            self.assertIn("XLS-STRUCTURE-001",[f["code"] for f in r["findings"]])
            self.assertGreater(r["metadata"]["mixed_core_namespace_count"]+r["metadata"]["mixed_workbook_namespace_count"],0)
    def test_mixed_core_recognized_namespace_positions(self):
        for label,fn in [
          ("sheetData",lambda w,s:setattr(s.find(T+"sheetData"),"tag",Q+"sheetData")),
          ("row",lambda w,s:setattr(s.find(".//"+T+"row"),"tag",Q+"row")),
          ("cell",lambda w,s:setattr(s.find(".//"+T+"c"),"tag",Q+"c")),
          ("value",lambda w,s:setattr(s.find(".//"+T+"v"),"tag",Q+"v")),
          ("formula",lambda w,s:setattr(s.find(".//"+T+"f"),"tag",Q+"f")),
          ("sheet",lambda w,s:setattr(w.find(".//"+T+"sheet"),"tag",Q+"sheet")),
          ("sheets",lambda w,s:setattr(w.find(T+"sheets"),"tag",Q+"sheets"))]:
            with self.subTest(label=label):self.check(fn,"partial")
    def test_consistent_strict_and_unknown_extension_controls(self):
        def strict(w,s):
            for r in (w,s):
                for n in r.iter():
                    if n.tag.startswith(T):n.tag=Q+n.tag[len(T):]
        self.check(strict,"observed")
        def unknown(w,s):
            E.SubElement(s,X+"sheetData")
            E.SubElement(s.find(T+"sheetData"),X+"row")
            E.SubElement(s.find(".//"+T+"row"),X+"c")
            E.SubElement(s.find(".//"+T+"c"),X+"v")
        self.check(unknown,"observed")
class PPTIds(unittest.TestCase):
    def test_range_and_numeric_alias_on_distinct_slides(self):
        for value in ("0","255","2147483648","4294967296","0256","\u0661"):
            with self.subTest(value=value):
                p=deck()
                p.docs[p.main_part]=p.docs[p.main_part].replace('id="257"','id="'+value+'"')
                r=analyze_document(p,"powerpoint")
                self.assertEqual(r["status"],"partial")
                self.assertIn("PPT-001",[x["code"] for x in r["findings"]])
    def test_valid_numeric_bounds_and_unique_leading_zero(self):
        for v in ("2147483647","000257"):
            p=deck();p.docs[p.main_part]=p.docs[p.main_part].replace('id="257"','id="'+v+'"')
            r=analyze_document(p,"powerpoint")
            self.assertEqual(r["status"],"observed");self.assertNotIn("PPT-001",[x["code"] for x in r["findings"]])
class FooterTests(unittest.TestCase):
    def setUp(self):
        import tkinter as tk
        try:self.root=tk.Tk()
        except tk.TclError:self.skipTest("Tk unavailable")
        self.root.withdraw();self.app=StudioApp(self.root)
        self.addCleanup(self.dispose)
    def dispose(self):
        import gc
        self.app.destroy();self.app=None;self.root=None;gc.collect()
    def pump(self):
        end=time.monotonic()+8
        while self.app.busy() and time.monotonic()<end:self.root.update();time.sleep(.02)
        self.root.update();self.assertFalse(self.app.busy())
    def mode(self,k):
        next(x for x in self.app.nav_controls if x.cget("value")==k).invoke()
    def assert_ready(self):
        a=self.app
        self.assertIsNone(a.report);self.assertEqual(str(a.export_button.cget("state")),"disabled")
        self.assertNotIn("Đã kết thúc",a.status.get());self.assertEqual(a.status.get(),a.ready_status())
        self.assertEqual(float(a.progress.cget("value")),0)
    def ack_start(self):
        self.app.check.invoke();self.app.start_button.invoke();self.pump()
        self.assertIsNotNone(self.app.report)
    def test_actual_recovery_choice_and_scope_status(self):
        from tkinter import filedialog
        a=self.app
        with tempfile.TemporaryDirectory(prefix="r13-log-") as td:
            p=pathlib.Path(td)/"repair-log.xml";p.write_text('<recoveryLog xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><removedRecords summary="Synthetic repair list"><removedRecord>Removed Records: Formula from /xl/worksheets/sheet123.xml part</removedRecord></removedRecords></recoveryLog>',encoding="utf-8")
            self.mode("repair-log")
            with patch.object(filedialog,"askopenfilename",return_value=str(p)):a.select_button.invoke()
            self.ack_start();self.assertIn("Đã kết thúc",a.status.get())
            a.recovery_combo.current(1);a.recovery_combo.event_generate("<<ComboboxSelected>>");self.root.update();self.assert_ready()
            self.ack_start();self.assertIn("Đã kết thúc",a.status.get())
            self.mode("scan");self.assert_ready()
            a.demo_button.invoke();a.start_button.invoke();self.pump()
            a.scope_local.invoke();self.assert_ready()
            with patch.object(filedialog,"askopenfilename",return_value=str(ROOT/"fixtures"/"synthetic.xlsx")):a.select_button.invoke()
            self.assert_ready();self.ack_start()
            with patch.object(filedialog,"askopenfilename",return_value=str(ROOT/"fixtures"/"synthetic.docx")):a.select_button.invoke()
            self.assert_ready()
    def test_repack_compare_batch_mode_and_selection(self):
        from tkinter import filedialog
        a=self.app;self.mode("repack-demo");self.ack_start()
        a.repack_combo.current(1);a.repack_combo.event_generate("<<ComboboxSelected>>");self.root.update();self.assert_ready()
        self.mode("compare");a.demo_button.invoke();a.start_button.invoke();self.pump()
        with patch.object(filedialog,"askopenfilename",return_value=str(ROOT/"fixtures"/"synthetic.xlsx")):a.compare_button.invoke()
        self.assert_ready()
        self.mode("batch");a.demo_button.invoke();a.start_button.invoke();self.pump()
        with patch.object(filedialog,"askdirectory",return_value=str(ROOT/"fixtures")):a.dir_button.invoke()
        self.assert_ready()
        self.mode("windows-live");self.assert_ready()
    def test_active_worker_preserves_footer_on_spurious_selection(self):
        a=self.app;a.demo_button.invoke()
        gate=threading.Event()
        def wait(*_):gate.wait(2);return {"status":"observed","findings":[],"metadata":{},"limitations":[],"auto_repair":False,"modified_files":0}
        with patch("office_gui.run_request",side_effect=wait):
            a.start_button.invoke();self.assertTrue(a.busy())
            before=a.status.get();a.selection_changed();self.assertEqual(a.status.get(),before)
            a.cancel_button.invoke();gate.set();self.pump()
        self.assertIsNone(a.report);self.assertIn("Đã dừng",a.status.get())
if __name__=="__main__":unittest.main()
