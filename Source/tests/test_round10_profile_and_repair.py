"""R10 targeted generated-only boundary, profile and GUI tests."""
from pathlib import Path
import hashlib,io,json,threading,time,unittest,zipfile
from unittest.mock import patch
from xml.etree import ElementTree as ET
from common import ScanBlocked
from office_gui import Request,run_request,validate_request,Cancelled,StudioApp,summarize
import repack_lab as lab
import generated_manifest_repair as repair
import generated_copy_experiment as copy_lab

class PPTProfileTests(unittest.TestCase):
    def test_exact_source_and_all_6_public_parts(self):
        a=lab._archive("pptx")
        self.assertEqual(hashlib.sha256(a).hexdigest(),lab.PPTX_PROFILE_SHA256)
        self.assertEqual(len(a),14803)
        b=lab.repack_bytes(a,"pptx")
        aa=lab.inspect_archive(a,"pptx");bb=lab.inspect_archive(b,"pptx")
        self.assertEqual(len(aa["parts"]),6)
        self.assertEqual({k:v for k,v in aa.items() if k!="methods"},{k:v for k,v in bb.items() if k!="methods"})
        self.assertLess(len(b),len(a))
        self.assertEqual(lab.LIMITS.max_entries,32)
        self.assertEqual(lab.PPTX_LIMITS.max_entries,32)
        self.assertEqual({k:v for k,v in vars(lab.LIMITS).items() if k!="max_entries"},
                         {k:v for k,v in vars(lab.PPTX_LIMITS).items() if k!="max_entries"})
    def test_pin_mismatch_fails_closed(self):
        with patch.object(lab,"PPTX_PROFILE_SHA256","0"*64):
            with self.assertRaises(ScanBlocked):lab.repack_bytes(lab._archive("pptx"),"pptx")
    def test_privacy_sanitized_props_no_thumbnail(self):
        parts=lab.fixture_parts("pptx")
        self.assertNotIn("docProps/thumbnail.jpeg",parts)
        self.assertNotIn(b"thumbnail",parts["_rels/.rels"])
        core=ET.fromstring(parts["docProps/core.xml"])
        fields={x.tag.split("}")[-1]:x.text for x in core}
        self.assertEqual(fields,{"title":"R8 deterministic synthetic fixture"})
        self.assertNotIn("docProps/app.xml",parts)
        self.assertFalse(any(n.startswith(("ppt/slideMasters/","ppt/slideLayouts/","ppt/theme/")) for n in parts))
    def test_mutated_ppt_rejected_before_repack(self):
        parts=lab.fixture_parts("pptx")
        variants=[]
        q=dict(parts);q["ppt/slides/slide1.xml"]=q["ppt/slides/slide1.xml"].replace(b"Public synthetic row",b"Changed synthetic row")
        variants.append(lab._archive("pptx",q))
        q=dict(parts);q["unknown.xml"]=b"<unknown/>";variants.append(lab._archive("pptx",q))
        variants.append(lab._archive("pptx")+b"extra")
        for raw in variants:
            self.assertNotEqual(raw,lab._archive("pptx"))
            with self.assertRaises(ScanBlocked):lab.repack_bytes(raw,"pptx")
    def test_generated_ppt_frontend_independent_compare(self):
        r=run_request(Request("repack-demo",(),synthetic=True,repack_format="pptx"),
                      threading.Event(),lambda *_:None)
        self.assertEqual(r["status"],"observed")
        self.assertEqual(r["metadata"]["parts_verified"],6)
        self.assertEqual(r["metadata"]["repair_state"],"NOT_A_REPAIR")

class RepairTests(unittest.TestCase):
    def test_exact_only_and_single_part_delta(self):
        broken,negative,original=repair.generated_inputs()
        fixed=repair.repair_exact_fixture(broken)
        self.assertEqual(fixed,original)
        with zipfile.ZipFile(io.BytesIO(broken)) as a,zipfile.ZipFile(io.BytesIO(fixed)) as b:
            self.assertEqual(a.namelist(),b.namelist())
            self.assertEqual([n for n in a.namelist() if a.read(n)!=b.read(n)],["[Content_Types].xml"])
        for raw in (negative,original,broken+b"extra",b"not a zip"):
            with self.assertRaises(ScanBlocked):repair.repair_exact_fixture(raw)
    def test_non_manifest_change_holds(self):
        broken,_,_=repair.generated_inputs()
        with zipfile.ZipFile(io.BytesIO(broken)) as z:parts={n:z.read(n) for n in z.namelist()}
        q=dict(parts);q["xl/worksheets/sheet1.xml"]=q["xl/worksheets/sheet1.xml"].replace(b"<v>2</v>",b"<v>8</v>",1)
        with self.assertRaises(ScanBlocked):repair.repair_exact_fixture(lab._archive("xlsx",q))
    def test_real_generated_positive_negative(self):
        r=repair.run_experiment();self.assertEqual(r["status"],"observed")
        m=r["metadata"];p=lab.LAB/Path(m["positive_run"]).name;n=lab.LAB/Path(m["negative_run"]).name
        self.assertEqual(m["negative_missing_workbook"],"HOLD_NO_OUTPUT")
        self.assertEqual(m["document_integrity"],"NOT_VERIFIED")
        self.assertFalse((n/"repacked.xlsx").exists())
        a,b,c=repair.generated_inputs()
        self.assertEqual((p/"source.xlsx").read_bytes(),a)
        self.assertEqual((p/"repacked.xlsx").read_bytes(),c)
        self.assertEqual((n/"source.xlsx").read_bytes(),b)
    def test_late_failure_retains_outputs(self):
        real=lab._read_exact
        def fail_after(path,payload):
            if Path(path).name=="repacked.xlsx":raise ScanBlocked("injected verification failure")
            return real(path,payload)
        # _publish also verifies final; failure after publication must retain.
        with patch.object(lab,"_read_exact",side_effect=fail_after):
            r=repair.run_experiment()
        self.assertEqual(r["status"],"blocked")
        self.assertEqual(r["metadata"]["retained_generated_files"],"POSSIBLE")
        p=lab.LAB/Path(r["metadata"]["positive_run"]).name
        self.assertTrue((p/"source.xlsx").exists())
        self.assertTrue((p/"repacked.xlsx").exists())
        self.assertNotIn("injected verification failure",json.dumps(r))
    def test_controller_ack_no_user_paths_cancel(self):
        for req in (Request("repair-demo",()),Request("repair-demo",("C:\\doc.xlsx",),synthetic=True)):
            with self.assertRaises(ValueError):validate_request(req)
        c=threading.Event();c.set()
        with patch("generated_manifest_repair.lab.new_run",side_effect=AssertionError("no run")):
            with self.assertRaises(Cancelled):run_request(Request("repair-demo",(),synthetic=True),c,lambda *_:None)
    def test_cancel_after_start_retains_report(self):
        c=threading.Event()
        r=run_request(Request("repair-demo",(),synthetic=True),c,lambda i,n,msg:c.set() if i==0 else None)
        self.assertEqual(r["status"],"observed")
        self.assertIn("stop_requested_after_start",r["metadata"])
        self.assertIn("HOLD",summarize(r))

class HiddenR10Widgets(unittest.TestCase):
    def test_real_repair_widget_entrypoint(self):
        import tkinter as tk
        try:root=tk.Tk()
        except tk.TclError:self.skipTest("Tk unavailable")
        root.withdraw();app=StudioApp(root)
        try:
            app.mode.set("repair-demo");app.mode_changed()
            self.assertEqual(str(app.start_button.cget("state")),"disabled")
            app.check.invoke();app.start_button.invoke()
            self.assertEqual(str(app.cancel_button.cget("state")),"disabled")
            end=time.monotonic()+8
            while app.busy() and time.monotonic()<end:
                root.update();time.sleep(.02)
            root.update()
            self.assertFalse(app.busy())
            self.assertEqual(app.report["metadata"]["repair_state"],"GENERATED_FIXTURE_ONLY")
            self.assertIn("KHÔNG SỬA TÀI LIỆU THẬT",app.overview.get("1.0","end"))
        finally:
            app.destroy()
            import gc
            del app,root;gc.collect()

if __name__=="__main__":unittest.main()
