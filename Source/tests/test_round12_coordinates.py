"""R12 coordinate identity regressions, synthetic packages only."""
import copy,hashlib,pathlib,sys,tempfile,unittest,zipfile
from xml.etree import ElementTree as E
ROOT=pathlib.Path(__file__).resolve().parents[1];sys.path.insert(0,str(ROOT))
from package_scan import scan_file
from verify_diff import compare_packages
from excel_cell_model import worksheet_coordinate_issues
from release_info import VERSION
from catalog import load_catalog
Q="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
class CoordinateTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory(prefix="R12-coordinates-");self.addCleanup(self.tmp.cleanup)
        self.p=pathlib.Path(self.tmp.name)/"synthetic.xlsx"
        with zipfile.ZipFile(ROOT/"fixtures"/"synthetic.xlsx") as z:self.parts={n:z.read(n) for n in z.namelist()}
        self.sheet="xl/worksheets/sheet1.xml"
    def result(self,fn,expected):
        root=E.fromstring(self.parts[self.sheet])
        sd=root.find(Q+"sheetData");row=sd.find(Q+"row");cell=row.find(Q+"c")
        fn(root,sd,row,cell)
        p=dict(self.parts);p[self.sheet]=E.tostring(root)
        with zipfile.ZipFile(self.p,"w",compression=zipfile.ZIP_STORED) as z:
            for n,b in p.items():z.writestr(n,b)
        digest=hashlib.sha256(self.p.read_bytes()).hexdigest()
        s=scan_file(self.p);d=compare_packages(self.p,self.p)
        self.assertEqual(s["status"],expected,[f["code"] for f in s["findings"]])
        self.assertEqual(d["status"],expected)
        self.assertEqual(d["coverage"]["cell_storage"],expected.upper())
        self.assertEqual(d["coverage"]["part_bytes"],"OBSERVED")
        self.assertEqual(d["metadata"]["document_integrity"],"NOT_VERIFIED")
        self.assertEqual(hashlib.sha256(self.p.read_bytes()).hexdigest(),digest)
        self.assertIs(s["auto_repair"],False);self.assertEqual(s["native_validation"],"NOT_RUN")
        if expected=="partial":
            self.assertIn("XLS-STRUCTURE-001",[f["code"] for f in s["findings"]])
            self.assertEqual(s["metadata"]["cycle_skipped_sheet_count"],1)
        return s
    def test_known_coordinate_defects(self):
        cases=[
            ("out-of-grid",lambda r,sd,row,c:c.set("r","XFE1"),"invalid_cell_reference_count"),
            ("mismatch",lambda r,sd,row,c:c.set("r","Z99"),"row_cell_mismatch_count"),
            ("duplicate-cell",lambda r,sd,row,c:row.append(copy.deepcopy(c)),"duplicate_cell_coordinate_count"),
            ("duplicate-row",lambda r,sd,row,c:E.SubElement(sd,Q+"row",{"r":row.get("r")}),"duplicate_row_identity_count"),
            ("invalid-row",lambda r,sd,row,c:E.SubElement(sd,Q+"row",{"r":"0"}),"invalid_row_identity_count"),
            ("alias-row",lambda r,sd,row,c:E.SubElement(sd,Q+"row",{"r":"0"+row.get("r")}),"duplicate_row_identity_count"),
            ("missing-data",lambda r,sd,row,c:r.remove(sd),"sheet_data_cardinality_issue_count"),
            ("duplicate-data",lambda r,sd,row,c:r.append(copy.deepcopy(sd)),"sheet_data_cardinality_issue_count"),
            ("unknown-cell",lambda r,sd,row,c:c.attrib.pop("r",None),"invalid_cell_reference_count"),
            ("unresolved-empty-row",lambda r,sd,row,c:E.SubElement(sd,Q+"row"),"unresolved_row_identity_count")]
        for label,fn,metric in cases:
            with self.subTest(label=label):
                self.assertGreater(self.result(fn,"partial")["metadata"][metric],0)
    def test_omitted_row_identity_mixed_never_infer(self):
        def mutate(r,sd,row,c):row.attrib.pop("r",None);c.set("r","Z99")
        self.assertGreater(self.result(mutate,"partial")["metadata"]["unresolved_row_identity_count"],0)
    def test_valid_row_and_grid_controls(self):
        def upper(r,sd,row,c):
            rr=E.SubElement(sd,Q+"row",{"r":"1048576"});E.SubElement(rr,Q+"c",{"r":"XFD1048576"})
        for label,fn in [
            ("infer-row",lambda r,sd,row,c:row.attrib.pop("r",None)),
            ("leading-zero-unique",lambda r,sd,row,c:row.set("r","00"+row.get("r"))),
            ("max-grid",upper),
            ("valid-explicit-empty-row",lambda r,sd,row,c:E.SubElement(sd,Q+"row",{"r":"100"}))]:
            with self.subTest(label=label):self.result(fn,"observed")
        self.assertEqual(load_catalog()["release"],VERSION)
if __name__=="__main__":unittest.main()
