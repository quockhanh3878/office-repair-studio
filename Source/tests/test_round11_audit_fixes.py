"""R11 full-audit fixes, disposable fixtures only."""
import ctypes as C,hashlib,json,os,pathlib,sys,tempfile,time,unittest,zipfile
from unittest.mock import patch
from xml.etree import ElementTree as E
ROOT=pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from package_scan import scan_file
from verify_diff import compare_packages
from office_studio import _snapshot,_advisor,_repair_log
from common import ScanBlocked
from release_info import VERSION,RELEASE
from catalog import load_catalog
from windows_inventory import collect_windows
from office_gui import StudioApp
NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL="http://schemas.openxmlformats.org/package/2006/relationships"
RNS="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT="http://schemas.openxmlformats.org/package/2006/content-types"
Q=lambda n,k:"{"+n+"}"+k
SHEET="xl/worksheets/sheet1.xml"
def parts():
    with zipfile.ZipFile(ROOT/"fixtures"/"synthetic.xlsx") as z:return {n:z.read(n) for n in z.namelist()}
def edit(d,k,fn):
    r=E.fromstring(d[k]);fn(r);d[k]=E.tostring(r)
def codes(r):return [x["code"] for x in r["findings"]]
class Structural(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory(prefix="R11-structure-")
        self.addCleanup(self.tmp.cleanup);self.base=pathlib.Path(self.tmp.name)
    def check(self,d,expected="partial"):
        p=self.base/"synthetic.xlsx"
        with zipfile.ZipFile(p,"w",compression=zipfile.ZIP_STORED) as z:
            for k,v in d.items():z.writestr(k,v)
        h=hashlib.sha256(p.read_bytes()).hexdigest()
        r=scan_file(p)
        self.assertEqual(r["status"],expected,codes(r))
        d=compare_packages(p,p)
        self.assertEqual(d["status"],expected)
        self.assertEqual(d["coverage"]["cell_storage"],"PARTIAL" if expected=="partial" else "OBSERVED")
        self.assertEqual(d["metadata"]["comparison"],"identical_part_bytes")
        self.assertEqual(d["metadata"]["document_integrity"],"NOT_VERIFIED")
        self.assertEqual(hashlib.sha256(p.read_bytes()).hexdigest(),h)
        if expected=="partial":self.assertIn("XLS-STRUCTURE-001",codes(r))
        return r
    def test_four_ambiguous_cell_models(self):
        q=lambda k:Q(NS,k)
        for name,fn in (
            ("double-f",lambda r:E.SubElement(r.findall(".//"+q("c"))[1],q("f"))),
            ("double-v",lambda r:E.SubElement(r.find(".//"+q("c")),q("v"))),
            ("mix-is-v",lambda r:E.SubElement(r.find(".//"+q("c")),q("is"))),
            ("unknown-type",lambda r:r.find(".//"+q("c")).set("t","synthetic-invalid"))):
            with self.subTest(name=name):
                d=parts();edit(d,SHEET,fn);r=self.check(d)
                self.assertEqual(r["metadata"]["unknown_cell_type_count"] if name=="unknown-type" else r["metadata"]["ambiguous_cell_storage_count"],1)
    def test_sheet_id_range_and_ascii(self):
        for idval in ("0","\u0661","4294967296"):
            with self.subTest(idval=idval):
                d=parts();edit(d,"xl/workbook.xml",lambda r:r.find(".//"+Q(NS,"sheet")).set("sheetId",idval))
                self.assertEqual(self.check(d)["metadata"]["invalid_sheet_id_count"],1)
    def test_numeric_alias_distinct_target(self):
        d=parts();d["xl/worksheets/sheet2.xml"]=d[SHEET]
        edit(d,"[Content_Types].xml",lambda r:E.SubElement(r,Q(CT,"Override"),{"PartName":"/xl/worksheets/sheet2.xml","ContentType":"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"}))
        edit(d,"xl/_rels/workbook.xml.rels",lambda r:E.SubElement(r,Q(REL,"Relationship"),{"Id":"rId2","Type":RNS+"/worksheet","Target":"worksheets/sheet2.xml"}))
        edit(d,"xl/workbook.xml",lambda r:E.SubElement(r.find(Q(NS,"sheets")),Q(NS,"sheet"),{"sheetId":"01","name":"Synthetic2",Q(RNS,"id"):"rId2"}))
        self.assertEqual(self.check(d)["metadata"]["duplicate_sheet_id_count"],1)
    def test_valid_sheet_boundary_and_leading_zero(self):
        for val in ("4294967295","01","00000000000001"):
            d=parts();edit(d,"xl/workbook.xml",lambda r:r.find(".//"+Q(NS,"sheet")).set("sheetId",val));self.check(d,"observed")
    def test_valid_inline_and_cached_types(self):
        for kind in ("inlineStr","str","e","b","d","n","s"):
            d=parts()
            def mutate(r):
                c=r.find(".//"+Q(NS,"c"));c.set("t",kind)
                if kind=="inlineStr":
                    for v in list(c):c.remove(v)
                    is_=E.SubElement(c,Q(NS,"is"));E.SubElement(is_,Q(NS,"t")).text="synthetic"
            edit(d,SHEET,mutate);self.check(d,"observed")
class PrivacyAndLock(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory(prefix="R11-privacy-");self.addCleanup(self.tmp.cleanup)
        self.base=pathlib.Path(self.tmp.name);self.snap=self.base/"snapshot.json";self.log=self.base/"repair-log.xml"
    def redacted(self,r,expected=None):
        if expected:self.assertEqual(r["status"],expected)
        self.assertIsNone(r["source"]["sha256"]);self.assertIsNone(r["source"]["size_bytes"])
        self.assertNotIn("private-marker",json.dumps(r));self.assertFalse(r["auto_repair"]);self.assertEqual(r["native_validation"],"NOT_RUN")
    def test_generic_rejected_and_unsupported_fingerprint_removed(self):
        for x,st in (({"schema_version":1,"email":"private-marker@example.invalid"},"blocked"),({"schema_version":999},"unsupported")):
            self.snap.write_text(json.dumps(x),encoding="utf-8");self.redacted(_snapshot(self.snap),st)
        self.snap.write_text('{"schema_version":1}',encoding="utf-8")
        r=_snapshot(self.snap);self.assertEqual(r["status"],"partial");self.assertIsNotNone(r["source"]["sha256"]);self.assertEqual(r["metadata"]["input_freshness"],"NOT_VERIFIED")
    def test_generic_unexpected_result_or_exception_blocked(self):
        self.snap.write_text('{"schema_version":1}',encoding="utf-8")
        for fault in (RuntimeError("private-marker"),ScanBlocked("fake","PKG-013")):
            with patch("ecosystem_snapshot.analyze_snapshot",side_effect=fault):
                r=_snapshot(self.snap);self.redacted(r,"blocked");self.assertNotIn("PKG-013",codes(r))
        for obj in ({"status":"partial","findings":[],"metadata":{"mail":"private-marker@example.invalid"},"limitations":[]},
                    {"status":"junk","findings":[],"metadata":{},"limitations":[]}):
            with patch("ecosystem_snapshot.analyze_snapshot",return_value=obj):self.redacted(_snapshot(self.snap),"blocked")
    def test_recovery_rejected_and_unsupported_fingerprints_removed(self):
        for data,st in ((b'<recoveryLog xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><summary>private-marker@example.invalid</summary></recoveryLog>',"blocked"),(b"<unknown/>","unsupported")):
            self.log.write_bytes(data);self.redacted(_repair_log(self.log),st)
        with patch("repair_log_advisor.analyze_repair_log",side_effect=RuntimeError("private-marker")):self.redacted(_repair_log(self.log),"blocked")
    @unittest.skipUnless(os.name=="nt","Win32 evidence")
    def test_lock_scope_for_all_metadata_adapters(self):
        self.snap.write_text('{"schema_version":1}',encoding="utf-8")
        self.log.write_text("<unknown/>",encoding="utf-8")
        for err in (32,33,5):
            with patch("common.open_read",side_effect=C.WinError(err)):
                for r in (_snapshot(self.snap),_advisor(self.snap,"m365-windows"),_advisor(self.snap,"outlook-onedrive"),_repair_log(self.log),_repair_log(self.log,"word")):
                    self.redacted(r,"blocked");self.assertEqual("PKG-013" in codes(r),err in (32,33))
class InventoryVersionGUI(unittest.TestCase):
    def test_missing_c2r_with_inventory_is_partial_not_health(self):
        class Reader:
            def office_view(self,view):
                if view=="64-bit":return {"OfficePackageVersion":("observed","16.0.20326.20498"),"OfficeProductReleaseIds":("observed","O365ProPlusRetail")}
                return {"OfficePackageVersion":("not_found",None),"OfficeProductReleaseIds":("not_found",None)}
            def service(self,name):return "not_found"
        r=collect_windows(Reader())
        self.assertTrue(r["metadata"]["c2r_inventory_service_mismatch"])
        self.assertEqual(r["status"],"partial");self.assertIn("WINR9-008",codes(r))
        self.assertEqual(r["metadata"]["office_operational_state"],"NOT_CHECKED")
    def test_release_and_diagnostic_catalog(self):
        obj=load_catalog();self.assertEqual(obj["release"],VERSION)
        ids={x["id"]:x for x in obj["entries"]}
        for code in ("DIFF-001","DIFF-002","R10-REPAIR-001","R10-REPAIR-HOLD","XLS-STRUCTURE-001","WINR9-008","R9-COPY-001"):
            self.assertIn(code,ids);self.assertFalse(ids[code]["auto_repair"]);self.assertEqual(ids[code]["native_validation"],"NOT_RUN")
    def test_recovery_combobox_invalidates_old_result(self):
        import tkinter as tk
        from tkinter import filedialog
        try:root=tk.Tk()
        except tk.TclError:self.skipTest("Tk unavailable")
        root.withdraw();a=StudioApp(root)
        with tempfile.TemporaryDirectory() as tmp:
            p=pathlib.Path(tmp)/"repair-log.xml";p.write_text('<recoveryLog xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><removedRecords summary="Synthetic repair list"><removedRecord>Removed Records: Formula from /xl/worksheets/sheet123.xml part</removedRecord></removedRecords></recoveryLog>',encoding="utf-8")
            try:
                next(b for b in a.nav_controls if b.cget("value")=="repair-log").invoke()
                with patch.object(filedialog,"askopenfilename",return_value=str(p)):a.select_button.invoke()
                def run():
                    a.check.invoke();a.start_button.invoke();end=time.monotonic()+8
                    while a.busy() and time.monotonic()<end:root.update();time.sleep(.02)
                    root.update();self.assertFalse(a.busy())
                run();self.assertEqual(a.report["status"],"observed")
                for idx in (1,2,0):
                    a.recovery_combo.current(idx);a.recovery_combo.event_generate("<<ComboboxSelected>>");root.update()
                    self.assertIsNone(a.report);self.assertFalse(a.synthetic.get())
                    self.assertEqual(str(a.export_button.cget("state")),"disabled")
                    self.assertEqual(a.paths,(str(p),));run()
                    self.assertEqual(a.report["status"],"observed" if idx==0 else "unsupported")
                self.assertIn(RELEASE,root.title())
            finally:
                a.destroy();import gc;del a,root;gc.collect()
if __name__=="__main__":unittest.main()

