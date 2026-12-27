"""v0.3 route integration only; all inputs are bundled or generated synthetic fixtures."""
from __future__ import annotations
import copy
import hashlib
import json
import os
from pathlib import Path
import tempfile
import subprocess
import sys
import unittest
from unittest.mock import patch
import zipfile
from release_info import VERSION

from catalog import catalog_report, load_catalog
from common import finding
from package_scan import scan_file
from office_studio import _advisor, _repair_log, batch_report
from outlook_onedrive_advisor import catalog_records as c_records
from m365_windows_advisor import catalog_records as d_records
from word_powerpoint_advisor import catalog_records as b_records

HERE=Path(__file__).resolve().parent.parent
F=HERE/"fixtures"
V=F/"v03"
C_FILE=V/"outlook-onedrive-snapshot.json"
D_FILE=V/"m365-windows-snapshot.json"
MARKER="synthetic-private@example.invalid"
E_CODES={"XLS-STYLE-001","XLS-CALC-001","XLS-FORMULA-001","XLS-LINK-001",
         "XLS-NAME-001","XLS-RANGE-001","XLS-CONNECTION-001","XLS-CYCLE-001"}
C_EXPECTED={"OUTA-PST-HOLD","ODVA-LOCAL-CHANGES-HOLD","ODVA-CONFLICT-HOLD"}
D_EXPECTED={"M365A-CHANNEL-TRANSITION","M365A-UPDATE-STAGE","WINA-WU-OFFICE-DISTINCT","M365A-REPAIR-GATE"}


def sha(p):
    return hashlib.sha256(p.read_bytes()).hexdigest()


def codes(report):
    return {x["code"] for x in report.get("findings",[])}


def cli(*args):
    return subprocess.run([sys.executable,"-B",str(HERE/"office_studio.py"),*map(str,args)],
                          cwd=HERE,env={**os.environ,"PYTHONDONTWRITEBYTECODE":"1"},
                          capture_output=True,text=True,encoding="utf-8",timeout=15)


def substitute_part(source, target, part, old, new):
    """Create a new synthetic package from a bundled fixture; do not alter source."""
    with zipfile.ZipFile(source) as src, zipfile.ZipFile(target,"x",zipfile.ZIP_DEFLATED) as out:
        for name in src.namelist():
            b=src.read(name)
            if name==part:
                assert old in b
                b=b.replace(old,new,1)
            out.writestr(name,b)


class RouteIntegrationTests(unittest.TestCase):
    def assert_advisory_only(self,r):
        self.assertEqual(r["native_validation"],"NOT_RUN")
        self.assertFalse(r["auto_repair"])
        self.assertEqual(r["modified_files"],0)

    def test_bundled_c_advice_actual_cli(self):
        before=sha(C_FILE)
        cp=cli("advise","--synthetic","--module","outlook-onedrive","--file",C_FILE)
        self.assertEqual(cp.returncode,0,cp.stderr)
        r=json.loads(cp.stdout)
        self.assertEqual(r["status"],"observed")
        self.assertLessEqual(C_EXPECTED,codes(r))
        self.assertEqual(r["source"]["name"],"advisor-snapshot.json")
        self.assertEqual(r["source"]["sha256"],before)
        self.assertEqual(before,sha(C_FILE))
        self.assert_advisory_only(r)

    def test_bundled_d_advice_actual_cli(self):
        before=sha(D_FILE)
        cp=cli("advise","--synthetic","--module","m365-windows","--file",D_FILE)
        self.assertEqual(cp.returncode,0,cp.stderr)
        r=json.loads(cp.stdout)
        self.assertEqual(r["status"],"partial")
        self.assertLessEqual(D_EXPECTED,codes(r))
        self.assertEqual(before,sha(D_FILE))
        self.assert_advisory_only(r)

    def test_advise_wrong_module_does_not_fallback_to_generic_snapshot(self):
        r=_advisor(C_FILE,"m365-windows")
        self.assertEqual(r["status"],"blocked")
        self.assertIsNone(r["source"]["sha256"])
        self.assertIsNone(r["source"]["size_bytes"])
        self.assertNotIn("OUTA-PST-HOLD",codes(r))
        self.assert_advisory_only(r)

    def test_advise_private_or_invalid_loader_rejects_and_no_source_identity(self):
        with tempfile.TemporaryDirectory() as temp:
            root=Path(temp).resolve()
            p=root/(MARKER+"-snapshot.json")
            d=json.loads(C_FILE.read_text(encoding="utf-8"));d["account"]=MARKER
            p.write_text(json.dumps(d),encoding="utf-8")
            cp=cli("advise","--synthetic","--module","outlook-onedrive","--file",p)
            self.assertEqual(cp.returncode,2)
            r=json.loads(cp.stdout)
            self.assertEqual(r["status"],"blocked")
            self.assertIsNone(r["source"]["sha256"])
            self.assertIsNone(r["source"]["size_bytes"])
            self.assertNotIn(MARKER,cp.stdout+cp.stderr)
            p.write_text('{"schema_version":1,"schema_version":2}',encoding="utf-8")
            with patch("outlook_onedrive_advisor.analyze_outlook_onedrive") as adapter:
                r=_advisor(p,"outlook-onedrive")
                adapter.assert_not_called()
            self.assertEqual(r["status"],"blocked")
            self.assertIn("ADV-001",codes(r))

    def test_advisor_boundary_rejects_untrusted_output_shape_sensitive_text_claims(self):
        bad_results=[
            {"status":"observed","findings":[finding("OUTA-FICTION","info",MARKER,"synthetic")],"metadata":{},"limitations":[]},
            {"status":"observed","findings":[finding("OUTA-FICTION","info","synthetic","synthetic",{"source_url":"https://untrusted.example.invalid/"})],"metadata":{},"limitations":[]},
            {"status":"observed","findings":[],"metadata":{"path":"/home/private/synthetic.xml"},"limitations":[]},
            {"status":"observed","findings":[],"metadata":{"auto_repair":True},"limitations":[]},
            {"status":"observed","findings":[],"metadata":{"native_validation":"PASS"},"limitations":[]},
            {"status":"observed","findings":[finding("WINA-WRONG","info","synthetic","synthetic")],"metadata":{},"limitations":[]},
            {"status":"observed","findings":[],"metadata":{"value":chr(0xd800)},"limitations":[]},
            {"status":"observed","findings":[],"metadata":{},"limitations":[],"raw":MARKER},
        ]
        for bad in bad_results:
            with patch("outlook_onedrive_advisor.analyze_outlook_onedrive",return_value=bad):
                r=_advisor(C_FILE,"outlook-onedrive")
            self.assertEqual(r["status"],"blocked")
            self.assertEqual(codes(r),{"ADV-001"})
            self.assertNotIn(MARKER,json.dumps(r))
            self.assertIsNone(r["source"]["sha256"])
        with patch("outlook_onedrive_advisor.analyze_outlook_onedrive",side_effect=RuntimeError(MARKER)):
            r=_advisor(C_FILE,"outlook-onedrive")
        self.assertIn("ADV-001",codes(r))
        self.assertNotIn(MARKER,json.dumps(r))

    def test_bundle_advice_batch_route_names_and_source_unchanged(self):
        before={p:sha(p) for p in (C_FILE,D_FILE)}
        r=batch_report(directory=V)
        self.assertEqual(r["status"],"partial")
        self.assertEqual(r["metadata"]["selected"],2)
        self.assertEqual([x["input_kind"] for x in r["reports"]],
                         ["advisor-m365-windows","advisor-outlook-onedrive"])
        self.assertEqual([x["status"] for x in r["reports"]],["partial","observed"])
        self.assertEqual(before,{p:sha(p) for p in before})
        self.assert_advisory_only(r)

    def test_v02_generic_snapshot_compatibility_unchanged(self):
        p=F/"office-snapshot.json"; before=sha(p)
        cp=cli("snapshot","--synthetic","--file",p)
        self.assertEqual(cp.returncode,0)
        r=json.loads(cp.stdout)
        self.assertEqual(r["evidence_kind"],"synthetic_metadata")
        self.assertTrue(any(c.startswith("ECO-") for c in codes(r)))
        self.assertEqual(before,sha(p))

    def test_word_supplement_actual_field_indicator_and_baseline_preserved(self):
        src=F/"synthetic.docx";before=sha(src)
        with tempfile.TemporaryDirectory() as temp:
            target=Path(temp).resolve()/"synthetic.docx"
            substitute_part(src,target,"word/document.xml",b"<w:r><w:t>",
                            b'<w:r><w:fldChar w:fldCharType="begin"/><w:t>')
            h=sha(target);cp=cli("scan","--synthetic","--file",target)
            r=json.loads(cp.stdout)
            self.assertIn("DOC-006",codes(r))
            self.assertEqual(r["metadata"]["paragraphs_body"],1)
            self.assertIn("word_powerpoint_supplement",r["metadata"])
            self.assertIn("word_powerpoint_supplement_status",r["metadata"])
            self.assertNotIn("SYNTHETIC DEMO TEXT NOT TO REPORT",cp.stdout)
            self.assertEqual(h,sha(target))
            self.assert_advisory_only(r)
        self.assertEqual(before,sha(src))

    def test_supplement_blocked_status_not_hidden_and_skip_on_baseline_blocked(self):
        fake={"status":"blocked","findings":[finding("DOC-006","high","synthetic blocked","synthetic")],
              "metadata":{},"limitations":["synthetic"]}
        with patch("word_powerpoint_advisor.analyze_word_powerpoint",return_value=fake):
            r=scan_file(F/"synthetic.docx")
        self.assertEqual(r["status"],"blocked")
        self.assertEqual(r["metadata"]["word_powerpoint_supplement_status"],"blocked")
        self.assertIn("DOC-006",codes(r))
        with tempfile.TemporaryDirectory() as temp:
            p=Path(temp).resolve()/"bad.docx";p.write_bytes(b"bad synthetic")
            with patch("word_powerpoint_advisor.analyze_word_powerpoint") as analyzer:
                r=scan_file(p)
            self.assertEqual(r["status"],"blocked")
            analyzer.assert_not_called()

    def test_excel_extended_actual_cli_indicator_no_formula_echo(self):
        src=F/"synthetic.xlsx";before=sha(src)
        with tempfile.TemporaryDirectory() as temp:
            p=Path(temp).resolve()/"volatile.xlsx"
            substitute_part(src,p,"xl/worksheets/sheet1.xml",b"<f>1+1</f>",
                            b"<f>NOW()+123456789</f>")
            h=sha(p);cp=cli("scan","--synthetic","--file",p)
            r=json.loads(cp.stdout)
            self.assertIn("XLS-FORMULA-001",codes(r))
            self.assertIn("XLS-006",codes(r))
            self.assertNotIn("NOW()+123456789",cp.stdout)
            self.assertEqual(h,sha(p))
            self.assert_advisory_only(r)
        self.assertEqual(before,sha(src))

    def test_legacy_recovery_explicit_word_and_ppt_are_unsupported_no_xml_parse_claim(self):
        with tempfile.TemporaryDirectory() as temp:
            root=Path(temp).resolve()
            for app in ("word","powerpoint"):
                for payload,kind in ((b"<unverifiedRepair>"+MARKER.encode()+b"</unverifiedRepair>","schema_unverified_no_parse"),
                                     (bytes.fromhex("504b0304")+b"synthetic","zip_signature_not_confirmed_log"),
                                     (bytes.fromhex("d0cf11e0a1b11ae1")+b"synthetic","cfb_signature_not_confirmed_log")):
                    with self.subTest(app=app,kind=kind):
                        p=root/f"{app}-repair-log.xml"; p.write_bytes(payload)
                        h=sha(p)
                        cp=cli("repair-log","--synthetic","--app",app,"--file",p)
                        self.assertEqual(cp.returncode,3)
                        r=json.loads(cp.stdout)
                        self.assertEqual(r["status"],"unsupported")
                        self.assertEqual(r["app"],"unknown")
                        self.assertEqual(r["metadata"]["wp3_recovery_expected_app"],app)
                        self.assertEqual(r["metadata"]["wp3_recovery_signature"],kind)
                        self.assertFalse(r["metadata"]["wp3_recovery_counts_available"])
                        self.assertIn("RLOG-017",codes(r))
                        self.assertNotIn("RLOG-001",codes(r))
                        self.assertIsNone(r["source"]["sha256"])
                        self.assertNotIn(MARKER,cp.stdout)
                        self.assertEqual(h,sha(p))
                        self.assert_advisory_only(r)

    def test_legacy_recovery_empty_and_oversize_blocked(self):
        with tempfile.TemporaryDirectory() as temp:
            p=Path(temp).resolve()/"word-repair-log.xml"
            for data in (b"",b"x"*(262144+1)):
                p.write_bytes(data)
                r=_repair_log(p,"word")
                self.assertEqual(r["status"],"blocked")
                self.assertIn("RLOG-018",codes(r))
                self.assertIsNone(r["source"]["sha256"])

    def test_batch_mixed_old_and_new_preserves_type_routing(self):
        with tempfile.TemporaryDirectory() as temp:
            root=Path(temp).resolve(); log=root/"powerpoint-repair-log.xml";log.write_bytes(b"<synthetic/>")
            invalid=root/"broken-outlook-onedrive-snapshot.json";invalid.write_text('{"schema_version":1,"secret":"'+MARKER+'"}')
            files=[F/"synthetic.xlsx",C_FILE,D_FILE,log,invalid]
            before={p:sha(p) for p in files}
            r=batch_report(files=files)
            self.assertEqual(r["status"],"partial")
            self.assertEqual([x["input_kind"] for x in r["reports"]],
                ["package","advisor-outlook-onedrive","advisor-m365-windows","repair-log-powerpoint","advisor-outlook-onedrive"])
            self.assertEqual([x["status"] for x in r["reports"]],["observed","observed","partial","unsupported","blocked"])
            self.assertNotIn(MARKER,json.dumps(r))
            self.assertEqual(before,{p:sha(p) for p in files})

    def test_advise_cli_requires_module_and_synthetic_and_preserves_existing_report(self):
        cp=cli("advise","--module","outlook-onedrive","--file",C_FILE)
        self.assertEqual(cp.returncode,2)
        cp=cli("advise","--synthetic","--file",C_FILE)
        self.assertEqual(cp.returncode,2)
        with tempfile.TemporaryDirectory() as temp:
            out=Path(temp).resolve()/"report.json";out.write_text("existing synthetic report")
            b=out.read_bytes()
            cp=cli("advise","--synthetic","--module","outlook-onedrive","--file",C_FILE,"--out",out)
            self.assertEqual(cp.returncode,2)
            self.assertEqual(b,out.read_bytes())

    def test_new_catalog_all_rule_records_and_old_plan_not_promoted(self):
        data=load_catalog();entries={e["id"]:e for e in data["entries"]}
        required=E_CODES|{"ADV-001"}|{e["id"] for e in b_records()+c_records()+d_records()}
        self.assertLessEqual(required,set(entries))
        self.assertEqual(data["release"],VERSION)
        self.assertEqual(len(entries),len(data["entries"]))
        self.assertEqual(entries["PLAN-XLS-011"]["status"],"not-yet")
        self.assertEqual(entries["PLAN-DOC-001"]["status"],"not-yet")
        for code in (next(iter(C_EXPECTED)),next(iter(D_EXPECTED)),"DOC-006","XLS-FORMULA-001","RLOG-017"):
            matches=catalog_report(code)["entries"]
            self.assertEqual([e["id"] for e in matches],[code])
            self.assertFalse(matches[0]["auto_repair"])
            self.assertEqual(matches[0]["native_validation"],"NOT_RUN")


if __name__=="__main__":
    unittest.main()

