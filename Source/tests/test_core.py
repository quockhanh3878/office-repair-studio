"""Independent of native Office; bundled or temporary synthetic only."""
import hashlib
import json
from pathlib import Path
import tempfile
import unittest
import zipfile
from common import Limits, ScanBlocked, write_report
from package_scan import scan_file
from office_studio import _snapshot

HERE=Path(__file__).resolve().parent.parent
class CoreTests(unittest.TestCase):
    def test_synthetic_excel_source_unchanged(self):
        p=HERE/"fixtures"/"synthetic.xlsx"
        digest=hashlib.sha256(p.read_bytes()).hexdigest()
        r=scan_file(p)
        self.assertEqual(r["status"],"observed")
        self.assertEqual(r["metadata"]["cell_count"],2)
        self.assertEqual(r["metadata"]["formula_element_count"],1)
        self.assertEqual(r["source"]["name"],"selected.xlsx")
        self.assertEqual(r["source"]["sha256"],digest)
        self.assertEqual(hashlib.sha256(p.read_bytes()).hexdigest(),digest)
        self.assertEqual(r["modified_files"],0)
        self.assertFalse(r["auto_repair"])
    def test_tighter_limits_block(self):
        p=HERE/"fixtures"/"synthetic.xlsx"
        for lim in ({"max_entries":1},{"max_file_bytes":2},{"max_xml_depth":1},
                    {"max_entries":9999999},{"max_file_bytes":True}):
            self.assertEqual(scan_file(p,lim)["status"],"blocked")
    def test_snapshot_advisory_no_values(self):
        p=HERE/"fixtures"/"office-snapshot.json"
        digest=hashlib.sha256(p.read_bytes()).hexdigest()
        r=_snapshot(p); text=json.dumps(r,ensure_ascii=False)
        self.assertIn(r["status"],("observed","partial"))
        self.assertNotIn("O365ProPlusRetail",text)
        self.assertNotIn("16.0.10000.10000",text)
        self.assertEqual(r["source"]["name"],"snapshot.json")
        self.assertEqual(hashlib.sha256(p.read_bytes()).hexdigest(),digest)
        self.assertEqual(r["native_validation"],"NOT_RUN")
    def test_export_exclusive_and_alias_source_name(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/"synthetic-private@example.invalid.xlsx"
            p.write_bytes((HERE/"fixtures"/"synthetic.xlsx").read_bytes())
            r=scan_file(p);self.assertNotIn("private@example",json.dumps(r))
            dest=Path(tmp)/"report.json"
            write_report(r,dest);before=dest.read_bytes()
            with self.assertRaises(ScanBlocked):write_report({},dest)
            self.assertEqual(dest.read_bytes(),before)
    def test_legacy_unsupported(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/"synthetic.xls";p.write_bytes(bytes.fromhex("d0cf11e0a1b11ae1")+b"synthetic")
            r=scan_file(p)
            self.assertEqual(r["status"],"unsupported")
            self.assertEqual(r["native_validation"],"NOT_RUN")

if __name__=="__main__":unittest.main()
