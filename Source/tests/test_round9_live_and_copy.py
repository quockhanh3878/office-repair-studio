"""R9 native read-only and generated-copy integration tests."""
from pathlib import Path
import hashlib,json,threading,time,unittest
from unittest.mock import patch
from office_gui import Request,validate_request,run_request,Cancelled,summarize,StudioApp
from windows_inventory import collect_windows,FIELDS,VIEWS,SERVICES
import generated_copy_experiment as g
import repack_lab as lab

class FakeReader:
    def __init__(self,mode="ok"):
        self.mode=mode;self.calls=[]
    def office_view(self,view):
        self.calls.append(("view",view))
        if self.mode=="denied":return {n:("access_denied",None) for n in FIELDS}
        if view=="32-bit":
            if self.mode=="conflict":return {FIELDS[0]:("observed","16.0.1.2"),FIELDS[1]:("observed","O365BusinessRetail")}
            return {n:("not_found",None) for n in FIELDS}
        if self.mode=="secret":
            return {FIELDS[0]:("observed","private@example.invalid"),FIELDS[1]:("observed","secret-private@example.invalid")}
        return {FIELDS[0]:("observed","16.0.20326.20498"),FIELDS[1]:("observed","O365ProPlusRetail")}
    def service(self,name):
        self.calls.append(("service",name))
        if self.mode=="secret":return "secret-private@example.invalid"
        if self.mode=="denied":return "access_denied"
        return {"ClickToRunSvc":"running","Spooler":"running","wuauserv":"stopped","BITS":"stopped"}[name]

class NativeInventoryTests(unittest.TestCase):
    def test_only_selected_views_and_services(self):
        reader=FakeReader()
        r=collect_windows(reader)
        self.assertEqual(reader.calls,[("view",v) for v in VIEWS]+[("service",s) for s in SERVICES])
        self.assertEqual(r["status"],"observed")
        self.assertEqual(r["evidence_kind"],"local_windows_metadata")
        self.assertEqual(r["metadata"]["license_state"],"NOT_CHECKED")
        self.assertEqual(r["coverage"]["native_office"],"NOT_RUN")
    def test_denied_partial_not_uninstalled(self):
        r=collect_windows(FakeReader("denied"))
        self.assertEqual(r["status"],"partial")
        self.assertEqual(r["metadata"]["package_versions"],[])
        self.assertIn("WINR9-002",[f["code"] for f in r["findings"]])
        self.assertIn("WINR9-006",[f["code"] for f in r["findings"]])
    def test_conflicting_views_partial(self):
        r=collect_windows(FakeReader("conflict"))
        self.assertEqual(r["status"],"partial")
        self.assertTrue(r["metadata"]["inventory_conflict"])
    def test_unknown_private_strings_never_output(self):
        r=collect_windows(FakeReader("secret"))
        self.assertEqual(r["status"],"partial")
        self.assertNotIn("private@example",json.dumps(r))
        self.assertEqual(r["metadata"]["registry_views"]["64-bit"]["unknown_product_ids"],1)
        self.assertTrue(all(s=="unavailable" for s in r["metadata"]["services"].values()))
    def test_cancel_at_progress_boundary(self):
        reader=FakeReader();cancel=threading.Event()
        def check():
            if cancel.is_set():raise Cancelled()
        with self.assertRaises(Cancelled):collect_windows(reader,lambda *_:cancel.set(),check)
        self.assertEqual(len(reader.calls),1)
    def test_native_dispatch_confirmation_and_no_paths(self):
        with self.assertRaises(ValueError):validate_request(Request("windows-live",()))
        with self.assertRaises(ValueError):validate_request(Request("windows-live",("C:\\file.xlsx",),synthetic=True))
        with patch("windows_inventory.WindowsReader",return_value=FakeReader()):
            r=run_request(Request("windows-live",(),synthetic=True),threading.Event(),lambda *_:None)
        self.assertEqual(r["metadata"]["package_versions"],["16.0.20326.20498"])
        self.assertIn("Metadata Windows tại máy",summarize(r))

class GeneratedCopyTests(unittest.TestCase):
    def test_three_exact_generated_pairs(self):
        for fmt in g.FORMATS:
            r=run_request(Request("repack-demo",(),synthetic=True,repack_format=fmt),threading.Event(),lambda *_:None)
            self.assertEqual(r["status"],"observed",r["findings"])
            m=r["metadata"]
            self.assertTrue(m["source_unchanged"])
            self.assertEqual(m["repair_state"],"NOT_A_REPAIR")
            self.assertEqual(m["document_integrity"],"NOT_VERIFIED")
            self.assertEqual(m["created_files"],2)
            self.assertGreater(m["saved_bytes"],0)
            run=lab.LAB/Path(m["run_folder"]).name
            self.assertEqual(hashlib.sha256((run/m["source_name"]).read_bytes()).hexdigest(),m["source_sha256"])
            self.assertEqual(hashlib.sha256((run/m["copy_name"]).read_bytes()).hexdigest(),m["copy_sha256"])
            self.assertIn("KHÔNG PHẢI SỬA LỖI",summarize(r))
    def test_no_user_path_or_unconfirmed(self):
        for req in (Request("repack-demo",()),Request("repack-demo",("C:\\user.xlsx",),synthetic=True),
                    Request("repack-demo",(),synthetic=True,repack_format="xlsm")):
            with self.assertRaises(ValueError):validate_request(req)
    def test_independent_compare_failure_retains(self):
        with patch("generated_copy_experiment.compare_packages",return_value={"status":"blocked","metadata":{}}):
            r=g.run_experiment("xlsx")
        self.assertEqual(r["status"],"blocked")
        run=lab.LAB/Path(r["metadata"]["run_folder"]).name
        self.assertTrue((run/"source.xlsx").exists())
        self.assertTrue((run/"repacked.xlsx").exists())
        self.assertEqual(r["metadata"]["retained_generated_files"],"POSSIBLE")
    def test_metadata_profile_claim_failure_blocks_and_retains(self):
        real=lab.run_fixture
        def fake(*args):
            r=real(*args);r["zip_metadata_profile_equal"]=False;return r
        with patch("generated_copy_experiment.lab.run_fixture",side_effect=fake):
            r=g.run_experiment("xlsx")
        self.assertEqual(r["status"],"blocked")
        run=lab.LAB/Path(r["metadata"]["run_folder"]).name
        self.assertTrue((run/"source.xlsx").exists())
        self.assertTrue((run/"repacked.xlsx").exists())
    def test_precommit_failure_report(self):
        with patch("generated_copy_experiment.lab.run_fixture",side_effect=lab.ScanBlocked("synthetic fault")):
            r=g.run_experiment("docx")
        self.assertEqual(r["status"],"blocked")
        self.assertIsNotNone(r["metadata"]["run_folder"])
        self.assertNotIn("synthetic fault",json.dumps(r))
    def test_cancel_after_action_does_not_hide_outputs(self):
        c=threading.Event()
        r=run_request(Request("repack-demo",(),synthetic=True,repack_format="pptx"),c,
            lambda i,n,_: c.set() if i==0 else None)
        self.assertEqual(r["status"],"observed")
        self.assertIn("stop_requested_after_start",r["metadata"])
        run=lab.LAB/Path(r["metadata"]["run_folder"]).name
        self.assertTrue((run/"source.pptx").exists())

class HiddenR9Widgets(unittest.TestCase):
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
        while self.app.busy() and time.monotonic()<end:
            self.root.update();time.sleep(.02)
        self.root.update()
        self.assertFalse(self.app.busy())
    def test_windows_entrypoint_confirm_mock(self):
        a=self.app;a.mode.set("windows-live");a.mode_changed()
        self.assertEqual(str(a.start_button.cget("state")),"disabled")
        a.check.invoke()
        with patch("windows_inventory.WindowsReader",return_value=FakeReader()):
            a.start_button.invoke();self.pump()
        self.assertEqual(a.report["evidence_kind"],"local_windows_metadata")
        self.assertIn("16.0.20326.20498",a.overview.get("1.0","end"))
    def test_repack_entrypoint_real_generated(self):
        a=self.app;a.mode.set("repack-demo");a.mode_changed()
        self.assertEqual(str(a.start_button.cget("state")),"disabled")
        a.repack_format.set("docx");a.check.invoke()
        a.start_button.invoke()
        self.assertEqual(str(a.cancel_button.cget("state")),"disabled")
        self.pump()
        self.assertEqual(a.report["metadata"]["repair_state"],"NOT_A_REPAIR")
        self.assertIn("KHÔNG PHẢI SỬA LỖI",a.overview.get("1.0","end"))
if __name__=="__main__":unittest.main()
