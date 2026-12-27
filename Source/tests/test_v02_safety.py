"""Independent v0.2 regression tests; only isolated synthetic fixture bytes."""
import hashlib
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

ROOT=Path(__file__).resolve().parents[1]
ENTRY=ROOT/"office_studio.py"
FIXTURE=ROOT/"fixtures"/"synthetic.xlsx"
MARK="PRIVATE_MARKER_60ae"
NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
VALID=(f'<recoveryLog xmlns="{NS}"><logFileName>synthetic.xml</logFileName>'
       '<summary>Errors detected in synthetic.xlsx</summary><removedRecords>'
       '<removedRecord>Removed Records: Formula from /xl/worksheets/sheet1.xml part</removedRecord>'
       '</removedRecords></recoveryLog>').encode()

class V02Safety(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.root=Path(tempfile.mkdtemp(prefix="office-v02-independent-qa-"))

    def setUp(self):
        self.case=self.root/self._testMethodName
        self.case.mkdir()

    def file(self,name,data):
        p=self.case/name;p.write_bytes(data)
        return p

    def workbook(self,name="synthetic.xlsx"):
        return self.file(name,FIXTURE.read_bytes())

    def cli(self,*args):
        p=subprocess.run([sys.executable,"-B",str(ENTRY),*map(str,args)],cwd=ROOT,
            text=True, encoding="utf-8",capture_output=True,timeout=20,env={**os.environ,"PYTHONDONTWRITEBYTECODE":"1"})
        self.assertNotIn("Traceback",p.stdout+p.stderr)
        self.assertNotIn(MARK,p.stdout+p.stderr)
        self.assertNotIn(str(self.case),p.stdout+p.stderr)
        return p

    def report(self,p,rc=None):
        if rc is not None:self.assertEqual(p.returncode,rc,(p.stdout[:250],p.stderr))
        report=json.loads(p.stdout)
        self.assertEqual(report.get("native_validation"),"NOT_RUN")
        self.assertIs(report.get("auto_repair"),False)
        self.assertEqual(report.get("modified_files"),0)
        return report

    def log(self,data,name="repair-log.xml"):
        p=self.file(name,data)
        out=self.cli("repair-log","--synthetic","--file",p)
        self.assertEqual(p.read_bytes(),data)
        return self.report(out)

    def batch(self,*paths,rc=None):
        args=["batch","--synthetic"]
        for path in paths:args.extend(["--file",str(path)])
        return self.report(self.cli(*args),rc)

    def test_catalog_complete_distinctions(self):
        rep=self.report(self.cli("catalog"),0)
        entries=rep["entries"]
        self.assertGreater(len(entries),30)
        self.assertEqual(rep["metadata"]["total_entries"],len(entries))
        self.assertEqual(len({e["id"] for e in entries}),len(entries))
        self.assertEqual(set(e["status"] for e in entries),{"implemented","detect","advisory","not-yet","unsupported"})
        self.assertLess(rep["metadata"]["catalog_status_counts"]["implemented"],171)
        self.assertTrue(all(e["native_validation"]=="NOT_RUN" and e["auto_repair"] is False for e in entries))
        self.assertTrue(all(e["sources"] for e in entries))
        self.assertNotIn("đã sửa 171",json.dumps(rep,ensure_ascii=False).casefold())

    def test_catalog_stable_id_and_filter(self):
        rep=self.report(self.cli("catalog","--query","PKG-001"),0)
        self.assertEqual([e["id"] for e in rep["entries"]],["PKG-001"])
        for status in ("detect","advisory","not-yet","unsupported","implemented"):
            r=self.report(self.cli("catalog","--status",status),0)
            self.assertTrue(r["entries"])
            self.assertTrue(all(e["status"]==status for e in r["entries"]))

    def test_catalog_accent_insensitive(self):
        a=self.report(self.cli("catalog","--query","không mở"),0)
        b=self.report(self.cli("catalog","--query","khong mo"),0)
        self.assertTrue(a["entries"])
        self.assertEqual([e["id"] for e in a["entries"]],[e["id"] for e in b["entries"]])

    def test_catalog_private_query_never_echo(self):
        rep=self.report(self.cli("catalog","--query",MARK),0)
        self.assertEqual(rep["entries"],[])
        self.assertEqual(rep["metadata"]["matches"],0)

    def test_catalog_invalid_query_length(self):
        p=self.cli("catalog","--query",MARK*20)
        self.assertEqual(p.returncode,2)
        self.assertEqual(self.report(p)["status"],"blocked")

    def test_catalog_invalid_args_privacy(self):
        p=self.cli("catalog","--status",MARK)
        self.assertEqual(p.returncode,2)

    def test_batch_requires_synthetic(self):
        p=self.cli("batch","--file",self.workbook())
        self.assertEqual(p.returncode,2)

    def test_batch_per_file_partial_and_safe_metadata(self):
        a=self.workbook(MARK+".xlsx")
        b=self.file("invalid.xlsx",b"not a workbook")
        c=self.file("unknown.txt",b"unrelated")
        hashes=[hashlib.sha256(p.read_bytes()).hexdigest() for p in (a,b,c)]
        r=self.batch(a,b,c,rc=2)
        self.assertEqual(r["status"],"partial")
        self.assertEqual([x["status"] for x in r["reports"]],["observed","blocked","unsupported"])
        self.assertEqual(r["metadata"]["outcome_counts"],{"observed":1,"partial":0,"blocked":1,"unsupported":1})
        self.assertEqual([x["item_index"] for x in r["reports"]],[1,2,3])
        self.assertEqual([hashlib.sha256(p.read_bytes()).hexdigest() for p in (a,b,c)],hashes)
        self.assertTrue(all(x["modified_files"]==0 and x["native_validation"]=="NOT_RUN" for x in r["reports"]))
        self.assertEqual(len(r["developer_log"]),3)

    def test_batch_directory_not_recursive(self):
        self.workbook()
        nested=self.case/"nested";nested.mkdir()
        (nested/"nested.xlsx").write_bytes(b"bad")
        self.file("unrelated.txt",b"ignore")
        r=self.report(self.cli("batch","--synthetic","--directory",self.case),0)
        self.assertEqual(len(r["reports"]),1)
        self.assertEqual(r["metadata"]["ignored_directory_entries"],2)
        self.assertEqual(r["reports"][0]["status"],"observed")

    def test_batch_file_and_directory_exclusive(self):
        p=self.cli("batch","--synthetic","--file",self.workbook(),"--directory",self.case)
        self.assertEqual(p.returncode,2)

    def test_batch_duplicate_identity(self):
        a=self.workbook()
        r=self.batch(a,a,rc=2)
        self.assertGreaterEqual(r["metadata"]["outcome_counts"]["blocked"],1)
        self.assertLessEqual(r["metadata"]["outcome_counts"]["observed"],1)

    def test_batch_casefold_collision(self):
        a=self.workbook("sample.xlsx")
        b=self.workbook("SAMPLE.xlsx")
        r=self.batch(a,b,rc=2)
        self.assertEqual(r["metadata"]["outcome_counts"]["blocked"],2)
        self.assertEqual(r["metadata"]["outcome_counts"]["observed"],0)

    def test_batch_symlink_input(self):
        a=self.workbook()
        alias=self.case/"linked.xlsx";alias.symlink_to(a)
        r=self.batch(a,alias,rc=2)
        self.assertEqual([x["status"] for x in r["reports"]],["observed","blocked"])
        self.assertTrue(alias.is_symlink())

    def test_batch_symlink_directory(self):
        self.workbook()
        alias=self.case/"link";alias.symlink_to(self.case,target_is_directory=True)
        r=self.report(self.cli("batch","--synthetic","--directory",alias),2)
        self.assertEqual(r["status"],"blocked")

    def test_batch_symlink_ancestor(self):
        a=self.workbook()
        alias=self.case/"link";alias.symlink_to(self.case,target_is_directory=True)
        r=self.batch(alias/a.name,rc=2)
        self.assertEqual(r["status"],"blocked")

    def test_batch_file_count_bound(self):
        a=self.workbook()
        r=self.batch(*([a]*33),rc=2)
        self.assertEqual(r["status"],"blocked")
        self.assertEqual(r["reports"],[])

    def test_batch_directory_count_bound(self):
        for i in range(513):self.file(f"dummy{i}.txt",b"")
        r=self.report(self.cli("batch","--synthetic","--directory",self.case),2)
        self.assertEqual(r["status"],"blocked")

    def test_batch_budget_small_mock_not_read(self):
        sys.path.insert(0,str(ROOT))
        import office_studio
        p=self.workbook()
        with patch.object(office_studio,"MAX_BATCH_TOTAL_BYTES",1),patch.object(office_studio,"scan_file") as scan:
            r=office_studio.batch_report(files=[str(p)])
            self.assertEqual(r["status"],"blocked")
            scan.assert_not_called()

    def test_batch_output_exclusive(self):
        src=self.workbook()
        out=self.file("report.json",b"KEEP")
        p=self.cli("batch","--synthetic","--file",src,"--out",out)
        self.assertEqual(p.returncode,2)
        self.assertEqual(out.read_bytes(),b"KEEP")

    def test_batch_new_output_preserves_all_results(self):
        src=self.workbook()
        bad=self.file("bad.xlsx",b"not a workbook")
        out=self.case/"report.json"
        p=self.cli("batch","--synthetic","--file",src,"--file",bad,"--out",out)
        self.assertEqual(p.returncode,2)
        r=json.loads(out.read_text(encoding="utf-8"))
        self.assertEqual([x["status"] for x in r["reports"]],["observed","blocked"])

    def test_batch_output_alias_symlink(self):
        src=self.workbook()
        out=self.file("keep.json",b"KEEP")
        alias=self.case/"report.json";alias.symlink_to(out)
        p=self.cli("batch","--synthetic","--file",src,"--out",alias)
        self.assertEqual(p.returncode,2)
        self.assertEqual(out.read_bytes(),b"KEEP")
        self.assertTrue(alias.is_symlink())

    def test_atomic_report_serialization_failure(self):
        sys.path.insert(0,str(ROOT))
        from common import write_report
        target=self.case/"failed.json"
        with self.assertRaises(Exception):
            write_report({"normal":"some initial text","nonfinite":float("nan")},target)
        self.assertFalse(target.exists(),"partial report published after serialization failure")

    def test_log_valid_filename_redacted(self):
        r=self.log(VALID,MARK+"-repair-log.xml")
        self.assertEqual(r["status"],"observed")
        self.assertEqual(r["metadata"]["analyzer_status"],"detected")
        self.assertEqual(r["metadata"]["categories"]["removed_record"],1)
        self.assertEqual(r["source"]["name"],"repair-log.xml")

    def test_log_malformed_never_claim_clean(self):
        r=self.log(VALID[:-10])
        self.assertEqual(r["status"],"partial")
        self.assertEqual(r["metadata"]["analyzer_status"],"unknown")
        self.assertFalse(r["metadata"]["counts_available"])

    def test_log_dtd_xxe_no_external_read(self):
        raw=(f'<!DOCTYPE recoveryLog [<!ENTITY x SYSTEM "file:///{MARK}">]>'
             f'<recoveryLog xmlns="{NS}"><summary>&x;</summary></recoveryLog>').encode()
        r=self.log(raw)
        self.assertEqual(r["status"],"blocked")
        self.assertFalse(r["metadata"]["counts_available"])
        self.assertIsNone(r["source"]["sha256"])

    def test_log_utf16_xxe(self):
        raw=(f'<?xml version="1.0" encoding="UTF-16"?>'
             f'<!DOCTYPE recoveryLog [<!ENTITY x SYSTEM "file:///{MARK}">]>'
             f'<recoveryLog xmlns="{NS}"><summary>&x;</summary></recoveryLog>').encode("utf-16")
        r=self.log(raw)
        self.assertEqual(r["status"],"blocked")

    def test_log_external_path_redacted(self):
        raw=VALID.replace(b"synthetic.xlsx",f"C:\\Users\\{MARK}\\real.xlsx".encode())
        r=self.log(raw)
        self.assertEqual(r["status"],"blocked")
        self.assertIsNone(r["source"]["sha256"])

    def test_log_protected_report_only(self):
        raw=VALID.replace(b"Errors detected in synthetic.xlsx",b"Protected workbook")
        r=self.log(raw)
        self.assertEqual(r["status"],"blocked")
        self.assertEqual(r["metadata"]["reason_code"],"RLOG-014")

    def test_log_unsupported_word(self):
        raw=b'<recoveryLog xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><summary>synthetic example</summary></recoveryLog>'
        r=self.log(raw)
        self.assertEqual(r["status"],"unsupported")
        self.assertEqual(r["metadata"]["analyzer_status"],"unrecognized")
        self.assertFalse(r["metadata"]["counts_available"])

    def test_log_unsupported_ppt(self):
        raw=b'<recoveryLog xmlns="http://schemas.openxmlformats.org/presentationml/2006/main"><summary>synthetic example</summary></recoveryLog>'
        r=self.log(raw)
        self.assertEqual(r["status"],"unsupported")

    def test_log_path_symlink(self):
        path=self.file("repair-log.xml",VALID)
        alias=self.case/"other-repair-log.xml";alias.symlink_to(path)
        p=self.cli("repair-log","--synthetic","--file",alias)
        self.assertEqual(self.report(p,2)["status"],"blocked")

    def test_log_size_limit(self):
        r=self.log(b"<log>"+b" "*262144+b"</log>")
        self.assertEqual(r["status"],"blocked")

    def test_batch_mixed_log_and_workbook(self):
        a=self.workbook();b=self.file("repair-log.xml",VALID)
        r=self.batch(a,b,rc=0)
        self.assertEqual(r["status"],"observed")
        self.assertEqual([x["input_kind"] for x in r["reports"]],["package","repair-log"])

    def test_batch_unicode_alias_collision(self):
        a=self.workbook("café.xlsx")
        b=self.workbook("café.xlsx")
        self.assertNotEqual(a,b)
        r=self.batch(a,b,rc=2)
        self.assertEqual(r["metadata"]["outcome_counts"]["blocked"],2)

    def test_batch_unsupported_unknown_unopened(self):
        sys.path.insert(0,str(ROOT))
        import office_studio
        p=self.file("data.txt",b"SECRET FIXTURE")
        with patch.object(office_studio,"validate_path") as validate,patch.object(office_studio,"scan_file") as scan:
            r=office_studio.batch_report(files=[str(p)])
            self.assertEqual(r["reports"][0]["status"],"unsupported")
            validate.assert_not_called()
            scan.assert_not_called()

    def test_log_dtd_entry_counts_discarded(self):
        raw=VALID.replace(b"<removedRecords>",b"<removedRecords>").replace(
            b"</recoveryLog>",b'<?bad process?></recoveryLog>')
        r=self.log(raw)
        self.assertEqual(r["status"],"blocked")
        self.assertFalse(r["metadata"]["counts_available"])
        self.assertIsNone(r["metadata"]["categories"])

    def test_batch_snapshot_private_field_rejected(self):
        src=self.file("sample-snapshot.json",json.dumps({"schema_version":1,"office":{MARK:"fixture"}}).encode())
        r=self.batch(src,rc=2)
        self.assertEqual(r["reports"][0]["status"],"blocked")

    def test_atomic_commit_failure_no_file_published(self):
        sys.path.insert(0,str(ROOT))
        import common
        target=self.case/"report.json"
        with patch.object(common.os,"link",side_effect=OSError("controlled link failure")):
            with self.assertRaises(common.ScanBlocked):
                common.write_report({"payload":"fixture"},target)
        self.assertFalse(target.exists())
        self.assertEqual(list(self.case.iterdir()),[])

    def test_atomic_fsync_failure_no_file_published(self):
        sys.path.insert(0,str(ROOT))
        import common
        target=self.case/"report.json"
        with patch.object(common.os,"fsync",side_effect=OSError("controlled fsync failure")):
            with self.assertRaises(common.ScanBlocked):
                common.write_report({"payload":"fixture"},target)
        self.assertFalse(target.exists())
        self.assertEqual(list(self.case.iterdir()),[])

    def test_atomic_competing_destination_preserved(self):
        sys.path.insert(0,str(ROOT))
        import common
        target=self.case/"report.json"
        def compete(*args,**kwargs):
            target.write_bytes(b"CONCURRENT OWNER")
            raise FileExistsError("synthetic competition")
        with patch.object(common.os,"link",side_effect=compete):
            with self.assertRaises(common.ScanBlocked):
                common.write_report({"payload":"fixture"},target)
        self.assertEqual(target.read_bytes(),b"CONCURRENT OWNER")
        self.assertEqual(list(self.case.iterdir()),[target])

if __name__=="__main__":unittest.main()
