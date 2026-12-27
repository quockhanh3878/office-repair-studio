"""Catalog and batch integration tests using only bundled/temp synthetic inputs."""
from __future__ import annotations

import hashlib
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

from catalog import APPS, STATUSES, catalog_report, load_catalog
from common import make_report, write_report, ScanBlocked
from office_studio import batch_report, _repair_log

HERE = Path(__file__).resolve().parent.parent
FIXTURES = HERE / "fixtures"
MARKER = "synthetic-private@example.invalid"
RECOVERY = (b'<?xml version="1.0" encoding="UTF-8"?>'
            b'<recoveryLog xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            b'<removedRecords><removedRecord>Removed Records: Formula from '
            b'/xl/worksheets/sheet123.xml part</removedRecord></removedRecords></recoveryLog>')


def ids(r):
    return {f["code"] for f in r.get("findings", [])}


def all_item_ids(r):
    return [ids(item) for item in r["reports"]]


def digest(p):
    return hashlib.sha256(p.read_bytes()).hexdigest()


def cli(*argv):
    return subprocess.run([sys.executable, "-B", str(HERE/"office_studio.py"), *map(str, argv)],
                          cwd=HERE, env={**os.environ, "PYTHONDONTWRITEBYTECODE": "1"},
                          capture_output=True, text=True, encoding="utf-8", timeout=15)


class CatalogTests(unittest.TestCase):
    def test_catalog_unique_status_source_and_no_repair(self):
        data = load_catalog()
        entries = data["entries"]
        self.assertGreaterEqual(len(entries), 100)
        self.assertEqual(len(entries), len({x["id"] for x in entries}))
        self.assertEqual(set(STATUSES), {x["status"] for x in entries})
        for entry in entries:
            self.assertIn(entry["app"], APPS)
            self.assertEqual(entry["native_validation"], "NOT_RUN")
            self.assertIs(entry["auto_repair"], False)
            self.assertTrue(entry["sources"])
            self.assertTrue(all(x["url"].startswith("https://") for x in entry["sources"]))

    def test_catalog_contains_static_existing_and_recovery_codes(self):
        declared = {x["id"] for x in load_catalog()["entries"]}
        for module in ("common.py", "package_scan.py", "excel_scan.py", "document_scan.py",
                       "ecosystem_snapshot.py", "repair_log_advisor.py"):
            source = (HERE / module).read_text(encoding="utf-8")
            codes = set(re.findall(r'["\']((?:PKG|XLS|DOC|PPT|ECO|SNAP|RLOG)-[A-Z0-9-]+)["\']', source))
            self.assertLessEqual(codes, declared, (module, codes-declared))

    def test_exact_issue_id_excludes_substring_plan_id(self):
        result = catalog_report("xls-006")
        self.assertEqual([x["id"] for x in result["entries"]], ["XLS-006"])
        self.assertEqual(result["entries"][0]["status"], "detect")

    def test_vietnamese_accent_fold_and_filters(self):
        plain = catalog_report("cong thuc", app="excel")
        accented = catalog_report("CÔNG THỨC", app="excel")
        self.assertEqual([x["id"] for x in plain["entries"]],
                         [x["id"] for x in accented["entries"]])
        self.assertTrue(plain["entries"])
        plan = catalog_report("công thức", app="excel", status="not-yet")
        self.assertTrue(plan["entries"])
        self.assertTrue(all(x["status"]=="not-yet" and x["app"]=="excel" for x in plan["entries"]))

    def test_legacy_is_not_implemented_recovery(self):
        result = catalog_report("PLAN-LEGACY-XLS")
        self.assertEqual(result["entries"][0]["status"], "unsupported")
        self.assertFalse(result["auto_repair"])
        self.assertEqual(result["native_validation"], "NOT_RUN")

    def test_catalog_privacy_no_echo_for_unmatched_invalid_query(self):
        result = catalog_report(MARKER)
        self.assertEqual(result["metadata"]["matches"], 0)
        self.assertNotIn(MARKER, json.dumps(result))
        result = catalog_report(MARKER*20)
        self.assertEqual(result["status"], "blocked")
        self.assertIn("CAT-001", ids(result))
        self.assertNotIn(MARKER, json.dumps(result))

    def test_catalog_invalid_source_schema_is_blocked(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/"catalog.json"
            data=load_catalog()
            data["entries"][0]["sources"][0]["url"]="https://untrusted.example.invalid/script"
            p.write_text(json.dumps(data),encoding="utf-8")
            with patch("catalog.CATALOG_PATH",p):
                result=catalog_report()
        self.assertEqual(result["status"],"blocked")
        self.assertNotIn("untrusted.example.invalid",json.dumps(result))

    def test_cli_help_and_invalid_args_redacted(self):
        cp=cli("--help")
        self.assertEqual(cp.returncode,0)
        self.assertIn("Cách dùng:",cp.stdout)
        self.assertIn("repair-log",cp.stdout)
        cp=cli("catalog","--status",MARKER)
        self.assertEqual(cp.returncode,2)
        self.assertNotIn(MARKER,cp.stderr)
        self.assertIn("Lỗi tham số",cp.stderr)


class BatchTests(unittest.TestCase):
    def assert_synthetic(self, result):
        self.assertEqual(result["native_validation"],"NOT_RUN")
        self.assertFalse(result["auto_repair"])
        self.assertEqual(result["modified_files"],0)

    def test_mixed_batch_preserves_each_result_and_sources(self):
        with tempfile.TemporaryDirectory() as tmp:
            base=Path(tmp).resolve()
            good=base/"synthetic.xlsx";good.write_bytes((FIXTURES/"synthetic.xlsx").read_bytes())
            bad=base/(MARKER+".docx");bad.write_bytes(b"invalid synthetic package")
            legacy=base/"synthetic.xls";legacy.write_bytes(bytes.fromhex("d0cf11e0a1b11ae1")+b"synthetic")
            other=base/"unsupported.txt";other.write_bytes(b"synthetic")
            before={p:digest(p) for p in (good,bad,legacy,other)}
            result=batch_report(files=[good,bad,legacy,other])
            self.assertEqual([x["status"] for x in result["reports"]],["observed","blocked","unsupported","unsupported"])
            self.assertEqual(result["status"],"partial")
            self.assertEqual(result["metadata"]["outcome_counts"],{"observed":1,"partial":0,"blocked":1,"unsupported":2})
            self.assertIn("BATCH-006",ids(result["reports"][3]))
            self.assertEqual(before,{p:digest(p) for p in before})
            self.assertNotIn(MARKER,json.dumps(result))
            self.assertTrue(all("item_index" in event and "finding_codes" in event for event in result["developer_log"]))
            self.assert_synthetic(result)
            for item in result["reports"]:
                self.assert_synthetic(item)

    def test_directory_nonrecursive_unknown_files_not_opened(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp).resolve()
            a=root/"a.xlsx";a.write_bytes((FIXTURES/"synthetic.xlsx").read_bytes())
            b=root/"b.txt";b.write_bytes(b"unknown synthetic")
            sub=root/"nested";sub.mkdir();c=sub/"inside.docx";c.write_bytes((FIXTURES/"synthetic.docx").read_bytes())
            before={p:digest(p) for p in (a,b,c)}
            result=batch_report(directory=root)
            self.assertEqual(result["metadata"]["selected"],1)
            self.assertEqual(result["metadata"]["ignored_directory_entries"],2)
            self.assertEqual(len(result["reports"]),1)
            self.assertEqual(result["reports"][0]["status"],"observed")
            self.assertEqual(before,{p:digest(p) for p in before})

    def test_directory_with_recognized_symlink_is_blocked_not_read(self):
        with tempfile.TemporaryDirectory() as tmp:
            base=Path(tmp).resolve()
            root=base/"selected";root.mkdir()
            outside=base/"outside.xlsx";outside.write_bytes((FIXTURES/"synthetic.xlsx").read_bytes())
            link=root/"link.xlsx"
            try:
                link.symlink_to(outside)
            except (OSError,NotImplementedError):
                self.skipTest("Không hỗ trợ symlink ở fixture này")
            before=digest(outside)
            result=batch_report(directory=root)
            self.assertEqual(result["status"],"blocked")
            self.assertEqual(len(result["reports"]),1)
            self.assertIn("PKG-012",ids(result["reports"][0]))
            self.assertEqual(digest(outside),before)

    def test_duplicate_identity_and_bad_relative_path_rejected_individually(self):
        p=FIXTURES/"synthetic.xlsx"
        result=batch_report(files=[p,p,Path("relative.xlsx"),FIXTURES/"synthetic.docx"])
        self.assertEqual(result["status"],"partial")
        self.assertEqual([x["status"] for x in result["reports"]],["observed","blocked","blocked","observed"])
        self.assertIn("BATCH-004",ids(result["reports"][1]))
        self.assertIn("BATCH-004",ids(result["reports"][2]))

    def test_case_and_unicode_alias_collisions_block_both_before_reads(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp).resolve()
            for names in (("A.xlsx","a.xlsx"),("Café.xlsx","Cafe\u0301.xlsx")):
                paths=[root/name for name in names]
                for path in paths:
                    path.write_bytes((FIXTURES/"synthetic.xlsx").read_bytes())
                with patch("office_studio.scan_file") as scanner:
                    result=batch_report(files=paths)
                scanner.assert_not_called()
                self.assertEqual(result["status"],"blocked")
                self.assertEqual([x["status"] for x in result["reports"]],["blocked","blocked"])
                self.assertTrue(all("BATCH-004" in ids(x) for x in result["reports"]))

    def test_atomic_report_rejects_nonfinite_and_cleans_owned_temp_on_failures(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp).resolve(); dest=root/"report.json"
            with self.assertRaises(ScanBlocked):
                write_report({"normal":"some initial text","nonfinite":float("nan")},dest)
            self.assertFalse(dest.exists())
            self.assertEqual(list(root.iterdir()),[])
            for operation in ("common.os.link","common.os.fsync"):
                with self.subTest(operation=operation):
                    with patch(operation,side_effect=OSError("synthetic failure")):
                        with self.assertRaises(ScanBlocked):
                            write_report({"safe":"fixture"},dest)
                    self.assertFalse(dest.exists())
                    self.assertEqual(list(root.iterdir()),[])
            write_report({"safe":"fixture"},dest)
            self.assertEqual(json.loads(dest.read_text(encoding="utf-8")),{"safe":"fixture"})
            self.assertEqual([x.name for x in root.iterdir()],["report.json"])
            before=dest.read_bytes()
            with self.assertRaises(ScanBlocked):
                write_report({"cannot":"replace"},dest)
            self.assertEqual(dest.read_bytes(),before)

    def test_atomic_report_byte_limit_applies_before_temp(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp).resolve();dest=root/"report.json"
            with patch("common.MAX_REPORT_BYTES",10):
                with self.assertRaises(ScanBlocked):
                    write_report({"synthetic":"long enough"},dest)
            self.assertEqual(list(root.iterdir()),[])

    def test_limits_before_analysis_and_nonrecursive_entries_cap(self):
        with patch("office_studio.MAX_BATCH_FILES",2), patch("office_studio.scan_file") as scanner:
            result=batch_report(files=[FIXTURES/"synthetic.xlsx"]*3)
            self.assertEqual(result["status"],"blocked")
            self.assertIn("BATCH-002",ids(result))
            scanner.assert_not_called()
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp).resolve()
            for i in range(4):
                (root/f"ignored{i}.txt").write_text("synthetic",encoding="utf-8")
            with patch("office_studio.MAX_BATCH_DIRECTORY_ENTRIES",3), patch("office_studio.scan_file") as scanner:
                result=batch_report(directory=root)
                self.assertEqual(result["status"],"blocked")
                self.assertIn("BATCH-002",ids(result))
                scanner.assert_not_called()

    def test_aggregate_budget_reserves_only_admitted_items(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp).resolve(); sizes=(40,16,4); paths=[]
            for i,size in enumerate(sizes):
                p=root/f"synthetic-{i}.xlsx";p.write_bytes(b"x"*size);paths.append(p)
            canned=make_report("excel","xlsx","observed")
            with patch("office_studio.MAX_BATCH_TOTAL_BYTES",48), patch("office_studio.scan_file",return_value=canned) as scanner:
                result=batch_report(files=paths)
            self.assertEqual(scanner.call_count,2)
            self.assertEqual(scanner.call_args_list[0].args[1],{"max_file_bytes":40})
            self.assertEqual(scanner.call_args_list[1].args[1],{"max_file_bytes":4})
            self.assertEqual(result["metadata"]["logical_input_bytes_reserved"],44)
            self.assertIn("BATCH-003",ids(result["reports"][1]))
            self.assertEqual(result["status"],"partial")

    def test_resource_and_unexpected_failures_isolated_and_redacted(self):
        p=FIXTURES/"synthetic.xlsx";q=FIXTURES/"synthetic.docx"
        with patch("office_studio.scan_file",side_effect=[RuntimeError(MARKER),make_report("word","docx","observed")]) as scanner:
            result=batch_report(files=[p,q])
        self.assertEqual(scanner.call_count,2)
        self.assertEqual(result["status"],"partial")
        self.assertIn("BATCH-005",ids(result["reports"][0]))
        self.assertNotIn(MARKER,json.dumps(result))
        with patch("office_studio.scan_file",side_effect=MemoryError(MARKER)) as scanner:
            result=batch_report(files=[p,q])
        self.assertEqual(scanner.call_count,1)
        self.assertEqual(result["status"],"blocked")
        self.assertIn("BATCH-005",ids(result["reports"][1]))
        self.assertNotIn(MARKER,json.dumps(result))

    def test_empty_invalid_and_all_unsupported(self):
        self.assertEqual(batch_report(files=[])["status"],"blocked")
        self.assertEqual(batch_report()["status"],"blocked")
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp).resolve()
            self.assertEqual(batch_report(directory=p)["status"],"blocked")
            unknown=p/"synthetic.txt";unknown.write_text("fixture")
            result=batch_report(files=[unknown])
            self.assertEqual(result["status"],"unsupported")
            self.assertIn("BATCH-006",ids(result["reports"][0]))

    def test_batch_snapshot_recoverylog_and_unmatched_xml(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp).resolve()
            snap=root/"fixture-snapshot.json";snap.write_bytes((FIXTURES/"office-snapshot.json").read_bytes())
            log=root/"repair-log.xml";log.write_bytes(RECOVERY)
            other=root/"arbitrary.xml";other.write_bytes(RECOVERY)
            before={p:digest(p) for p in (snap,log,other)}
            result=batch_report(directory=root)
            self.assertEqual(result["metadata"]["selected"],2)
            self.assertEqual(result["metadata"]["ignored_directory_entries"],1)
            self.assertEqual([r["input_kind"] for r in result["reports"]],["snapshot","repair-log"])
            self.assertIn("RLOG-001",ids(result["reports"][1]))
            self.assertNotIn("sheet123",json.dumps(result))
            self.assertEqual(before,{p:digest(p) for p in before})

    def test_repair_log_cli_blocks_privacy_and_source_alias(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp).resolve()/(MARKER+".xml")
            p.write_bytes(RECOVERY)
            cp=cli("repair-log","--synthetic","--file",p)
            self.assertEqual(cp.returncode,0,cp.stderr)
            result=json.loads(cp.stdout)
            self.assertIn("RLOG-001",ids(result))
            self.assertEqual(result["source"]["name"],"repair-log.xml")
            self.assertNotIn(MARKER,cp.stdout)
            self.assertNotIn("sheet123",cp.stdout)
            self.assert_synthetic(result)
            p.write_bytes(RECOVERY.replace(b"Formula",MARKER.encode()))
            cp=cli("repair-log","--synthetic","--file",p)
            self.assertEqual(cp.returncode,2)
            result=json.loads(cp.stdout)
            self.assertEqual(result["status"],"blocked")
            self.assertIsNone(result["source"]["sha256"])
            self.assertNotIn(MARKER,cp.stdout)
            self.assertIn("RLOG-012",ids(result))

    def test_cli_batch_partial_exit_and_report_exclusive(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp).resolve();good=root/"synthetic.xlsx";bad=root/"synthetic.docx";out=root/"report.json"
            good.write_bytes((FIXTURES/"synthetic.xlsx").read_bytes());bad.write_bytes(b"bad")
            cp=cli("batch","--synthetic","--file",good,"--file",bad,"--out",out)
            self.assertEqual(cp.returncode,2)
            self.assertTrue(out.is_file())
            r=json.loads(out.read_text(encoding="utf-8"))
            self.assertEqual(r["status"],"partial")
            self.assertEqual(len(r["reports"]),2)
            self.assertIn("Mục 1/2",cp.stderr)
            self.assertNotIn(str(root),cp.stderr)
            before=out.read_bytes()
            cp=cli("batch","--synthetic","--file",good,"--out",out)
            self.assertEqual(cp.returncode,2)
            self.assertEqual(out.read_bytes(),before)

    def test_batch_requires_explicit_synthetic_flag_and_no_conflicting_selector(self):
        p=FIXTURES/"synthetic.xlsx"
        cp=cli("batch","--file",p)
        self.assertEqual(cp.returncode,2)
        cp=cli("batch","--synthetic","--file",p,"--directory",FIXTURES)
        self.assertEqual(cp.returncode,2)


if __name__=="__main__":
    unittest.main()

