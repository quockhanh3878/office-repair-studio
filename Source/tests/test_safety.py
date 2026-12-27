"""Independent QA: only synthetic files under an isolated temp directory."""
import hashlib
import json
import os
from pathlib import Path
import struct
import subprocess
import sys
import tempfile
import unittest
import warnings
import zipfile

ROOT = Path(__file__).resolve().parents[1]
ENTRY = ROOT / "office_studio.py"
CTNS = "http://schemas.openxmlformats.org/package/2006/content-types"
RELNS = "http://schemas.openxmlformats.org/package/2006/relationships"
ODREL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SSNS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def minimal_parts(macro=False):
    main_type = ("application/vnd.ms-excel.sheet.macroEnabled.main+xml" if macro
                 else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
    return {
        "[Content_Types].xml": f'<Types xmlns="{CTNS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{main_type}"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
        "_rels/.rels": f'<Relationships xmlns="{RELNS}"><Relationship Id="rId1" Type="{ODREL}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'<workbook xmlns="{SSNS}" xmlns:r="{ODREL}"><sheets><sheet name="Synthetic" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{RELNS}"><Relationship Id="rId1" Type="{ODREL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
        "xl/worksheets/sheet1.xml": f'<worksheet xmlns="{SSNS}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>PRIVATE_FIXTURE_MARKER_7f2d</t></is></c></row></sheetData></worksheet>',
    }


class SafetyTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        # No teardown deleting anything; isolated synthetic data retained for forensic proof.
        cls.sandbox = Path(tempfile.mkdtemp(prefix="office-studio-QA-"))

    def setUp(self):
        self.case = self.sandbox / self._testMethodName
        self.case.mkdir()

    def workbook(self, name="sample.xlsx", parts=None, extras=()):
        path = self.case / name
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
                for k, v in (minimal_parts() if parts is None else parts).items():
                    z.writestr(k, v)
                for k, v in extras:
                    z.writestr(k, v)
        return path

    def cli(self, *args):
        return subprocess.run([sys.executable, "-B", str(ENTRY), *map(str, args)],
                              cwd=ROOT, text=True, encoding="utf-8", capture_output=True, timeout=15,
                              env={**os.environ, "PYTHONDONTWRITEBYTECODE": "1"})

    def scan(self, path, *args, command="scan"):
        before = path.read_bytes() if path.is_file() and not path.is_symlink() else None
        result = self.cli(command, "--synthetic", "--file", path, *args)
        if before is not None:
            self.assertEqual(hashlib.sha256(path.read_bytes()).digest(),
                             hashlib.sha256(before).digest(), "input modified")
        self.assertNotIn("Traceback", result.stderr)
        self.assertNotIn("PRIVATE_FIXTURE_MARKER_7f2d", result.stdout + result.stderr)
        return result

    def parsed(self, process):
        try:
            return json.loads(process.stdout)
        except ValueError:
            self.fail(f"expected JSON result; rc={process.returncode} stderr={process.stderr!r} stdout={process.stdout[:300]!r}")

    def blocked(self, process):
        self.assertNotIn("Traceback", process.stderr)
        self.assertNotIn("PRIVATE_FIXTURE_MARKER_7f2d", process.stdout + process.stderr)
        if process.stdout.strip():
            report = self.parsed(process)
            self.assertIn(str(report.get("status")).lower(), {"blocked", "unsupported", "error", "rejected"})
        else:
            self.assertNotEqual(process.returncode, 0)

    def test_help(self):
        p = self.cli("--help")
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn("scan", p.stdout)

    def test_synthetic_gate_required(self):
        p = self.cli("scan", "--file", self.workbook())
        self.assertNotEqual(p.returncode, 0)
        self.assertNotIn("Traceback", p.stderr)

    def test_valid_workbook_readonly(self):
        p = self.scan(self.workbook())
        self.assertEqual(p.returncode, 0, p.stderr)
        report = self.parsed(p)
        self.assertNotIn(str(report.get("status")).lower(), {"blocked", "unsupported", "error"})
        self.assertEqual(report.get("native_validation"), "NOT_RUN")
        self.assertFalse(report.get("auto_repair", False))
        self.assertEqual(report.get("modified_files", 0), 0)
        self.assertNotIn(str(self.case), p.stdout)
        self.assertEqual(list(self.case.iterdir()), [self.case / "sample.xlsx"])

    def test_path_traversal_member(self):
        p = self.workbook(extras=[("../ESCAPE_MARKER.txt", b"synthetic")])
        self.blocked(self.scan(p))
        self.assertFalse((self.sandbox / "ESCAPE_MARKER.txt").exists())

    def test_backslash_member(self):
        self.blocked(self.scan(self.workbook(extras=[("xl\\..\\ESCAPE.txt", b"x")])))

    def test_absolute_member(self):
        self.blocked(self.scan(self.workbook(extras=[("/escape.txt", b"x")])))

    def test_ads_member(self):
        self.blocked(self.scan(self.workbook(extras=[("xl/test.xml:stream", b"x")])))

    def test_duplicate_member(self):
        self.blocked(self.scan(self.workbook(extras=[("xl/workbook.xml", b"<other/>")])))

    def test_case_alias_member(self):
        self.blocked(self.scan(self.workbook(extras=[("XL/WORKBOOK.XML", b"<other/>")])))

    def test_symlink_member(self):
        link = zipfile.ZipInfo("xl/link")
        link.create_system = 3
        link.external_attr = (0o120777 << 16)
        self.blocked(self.scan(self.workbook(extras=[(link, "missing")])))

    def test_zip_encryption_flag(self):
        path = self.workbook()
        data = bytearray(path.read_bytes())
        # Flag bit 0 in first local header and directory; ZIP is intentionally invalid.
        central = data.index(b"PK\x01\x02")
        for offset in (6, central + 8):
            flags = struct.unpack_from("<H", data, offset)[0]
            struct.pack_into("<H", data, offset, flags | 1)
        path.write_bytes(data)
        self.blocked(self.scan(path))

    def test_zip_high_ratio_bomb(self):
        self.blocked(self.scan(self.workbook(extras=[("xl/extra.xml", b"A" * (5 * 1024 * 1024))])))

    def test_dtd_entity(self):
        parts = minimal_parts()
        parts["xl/workbook.xml"] = f'<!DOCTYPE workbook [<!ENTITY marker "PRIVATE_FIXTURE_MARKER_7f2d">]><workbook xmlns="{SSNS}">&marker;</workbook>'
        self.blocked(self.scan(self.workbook(parts=parts)))

    def test_utf16_dtd_entity(self):
        parts = minimal_parts()
        parts["xl/workbook.xml"] = (f'<?xml version="1.0" encoding="UTF-16"?><!DOCTYPE workbook [<!ENTITY marker "PRIVATE_FIXTURE_MARKER_7f2d">]><workbook xmlns="{SSNS}">&marker;</workbook>').encode("utf-16")
        self.blocked(self.scan(self.workbook(parts=parts)))

    def test_corrupt_zip(self):
        path = self.case / "corrupt.xlsx"
        path.write_bytes(b"PK\x03\x04truncated")
        self.blocked(self.scan(path))

    def test_unknown_file(self):
        path = self.case / "unknown.xlsx"
        path.write_bytes(b"not a package")
        self.blocked(self.scan(path))

    def test_symlink_input(self):
        target = self.workbook("target.xlsx")
        link = self.case / "alias.xlsx"
        link.symlink_to(target)
        self.blocked(self.scan(link))

    def test_symlink_ancestor(self):
        real = self.case / "real"
        real.mkdir()
        path = self.workbook("real/sample.xlsx")
        alias = self.case / "alias"
        alias.symlink_to(real, target_is_directory=True)
        p = self.cli("scan", "--synthetic", "--file", alias / path.name)
        self.blocked(p)

    def test_export_refuses_overwrite(self):
        source = self.workbook()
        output = self.case / "report.json"
        output.write_bytes(b"KEEP THIS")
        p = self.scan(source, "--out", output)
        self.assertEqual(output.read_bytes(), b"KEEP THIS")
        self.assertNotEqual(p.returncode, 0)

    def test_export_refuses_symlink(self):
        source = self.workbook()
        dest = self.case / "keep.json"
        dest.write_bytes(b"KEEP THIS")
        output = self.case / "report.json"
        output.symlink_to(dest)
        p = self.scan(source, "--out", output)
        self.assertEqual(dest.read_bytes(), b"KEEP THIS")
        self.assertTrue(output.is_symlink())
        self.assertNotEqual(p.returncode, 0)

    def test_malformed_snapshot(self):
        path = self.case / "snapshot.json"
        path.write_text('{"invalid JSON":', encoding="utf-8")
        self.blocked(self.scan(path, command="snapshot"))

    def test_valid_export_new(self):
        path = self.workbook()
        dest = self.case / "new-report.json"
        p = self.scan(path, "--out", dest)
        self.assertEqual(p.returncode, 0, p.stderr)
        report = json.loads(dest.read_text(encoding="utf-8"))
        self.assertFalse(report["auto_repair"])
        self.assertEqual(report["modified_files"], 0)
        self.assertEqual(report["source"]["sha256"], hashlib.sha256(path.read_bytes()).hexdigest())
        self.assertNotIn("PRIVATE_FIXTURE_MARKER_7f2d", dest.read_text(encoding="utf-8"))

    def test_macro_report_only(self):
        parts = minimal_parts(macro=True)
        path = self.workbook("sample.xlsm", parts=parts)
        p = self.scan(path)
        report = self.parsed(p)
        self.assertFalse(report["auto_repair"])
        self.assertEqual(report["modified_files"], 0)
        self.assertGreater(report.get("metadata", {}).get("macro_indicators", 0), 0)
        self.assertTrue(any(f["code"] == "PKG-010" for f in report["findings"]))

    def test_signed_report_only(self):
        path = self.workbook(extras=[("_xmlsignatures/sig1.xml", "<Signature/>")])
        p = self.scan(path)
        report = self.parsed(p)
        self.assertFalse(report["auto_repair"])
        self.assertEqual(report["modified_files"], 0)
        self.assertGreater(report.get("metadata", {}).get("signature_indicators", 0), 0)
        self.assertTrue(any(f["code"] == "PKG-010" for f in report["findings"]))

    def test_cfb_encrypted_unsupported(self):
        path = self.case / "sample.xlsx"
        path.write_bytes(bytes.fromhex("d0cf11e0a1b11ae1") + b"synthetic CFB signature only")
        self.blocked(self.scan(path))

    def test_xml_depth_limit(self):
        parts = minimal_parts()
        parts["xl/extra.xml"] = "<e>" * 80 + "</e>" * 80
        self.blocked(self.scan(self.workbook(parts=parts)))

    def test_root_relationship_spoofed_type(self):
        parts = minimal_parts()
        parts["_rels/.rels"] = parts["_rels/.rels"].replace(ODREL, "https://synthetic.invalid/rels")
        self.blocked(self.scan(self.workbook(parts=parts)))

    def test_fake_main_content_type(self):
        parts = minimal_parts()
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
            "application/x-spreadsheetml-fake.main+xml")
        self.blocked(self.scan(self.workbook(parts=parts)))

    def test_invalid_extension_content_type(self):
        self.blocked(self.scan(self.workbook(parts=minimal_parts(macro=True))))

    def test_zip_nul_alias(self):
        path = self.workbook(extras=[("xl/foobar.xml", b"<a/>")])
        data = path.read_bytes()
        self.assertEqual(data.count(b"xl/foobar.xml"), 2)
        path.write_bytes(data.replace(b"xl/foobar.xml", b"xl/foo\x00ar.xml"))
        self.blocked(self.scan(path))

    def test_hardlink_input(self):
        original = self.workbook("source.xlsx")
        link = self.case / "alias.xlsx"
        os.link(original, link)
        self.blocked(self.scan(link))

    def snapshot(self, data):
        path = self.case / "snapshot.json"
        path.write_text(json.dumps(data), encoding="utf-8")
        return self.scan(path, command="snapshot")

    def test_snapshot_unsupported_unknown_pii(self):
        p = self.snapshot({"schema_version": 1, "office": {"PRIVATE_FIXTURE_MARKER_7f2d": "secret"}})
        self.blocked(p)

    def test_snapshot_pii_in_known_field(self):
        p = self.snapshot({"schema_version": 1, "office": {"installer_type": "PRIVATE_FIXTURE_MARKER_7f2d"}})
        self.blocked(p)

    def test_snapshot_duplicate_keys(self):
        path = self.case / "snapshot.json"
        path.write_text('{"schema_version":1,"schema_version":1}', encoding="utf-8")
        self.blocked(self.scan(path, command="snapshot"))

    def test_snapshot_nonfinite(self):
        path = self.case / "snapshot.json"
        path.write_text('{"schema_version":1,"office":{"managed":NaN}}', encoding="utf-8")
        self.blocked(self.scan(path, command="snapshot"))

    def test_snapshot_valid(self):
        p = self.snapshot({"schema_version": 1, "outlook": {
            "variant": "classic", "issue": "data_file", "data_file_type": "pst",
            "backup_verified": False, "cloud_sync_verified": False}})
        self.assertEqual(p.returncode, 0, p.stderr)
        report = self.parsed(p)
        self.assertIn(report["status"], {"observed", "partial"})
        self.assertFalse(report["auto_repair"])
        self.assertEqual(report["modified_files"], 0)
        self.assertEqual(report["native_validation"], "NOT_RUN")

    def test_root_level_main_relationship_valid(self):
        parts = minimal_parts()
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace("/xl/workbook.xml", "/workbook.xml")
        parts["_rels/.rels"] = parts["_rels/.rels"].replace("xl/workbook.xml", "workbook.xml")
        parts["workbook.xml"] = parts.pop("xl/workbook.xml")
        parts["_rels/workbook.xml.rels"] = parts.pop("xl/_rels/workbook.xml.rels").replace("worksheets/", "xl/worksheets/")
        p = self.scan(self.workbook(parts=parts))
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual(self.parsed(p)["status"], "observed")

    def test_wrong_worksheet_content_type_not_observed(self):
        parts = minimal_parts()
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml", "application/xml")
        report = self.parsed(self.scan(self.workbook(parts=parts)))
        self.assertNotEqual(report["status"], "observed")

    def test_external_target_never_echoed(self):
        parts = minimal_parts()
        parts["xl/_rels/workbook.xml.rels"] = parts["xl/_rels/workbook.xml.rels"].replace(
            "</Relationships>", f'<Relationship Id="rId2" Type="{ODREL}/hyperlink" Target="file:///PRIVATE_FIXTURE_MARKER_7f2d" TargetMode="External"/></Relationships>')
        p = self.scan(self.workbook(parts=parts))
        report = self.parsed(p)
        self.assertEqual(report["metadata"]["external_relationship_count"], 1)
        self.assertTrue(any(f["code"] == "PKG-010" for f in report["findings"]))

    def test_opc_parent_relative_internal_allowed(self):
        parts = minimal_parts()
        parts["xl/_rels/workbook.xml.rels"] = parts["xl/_rels/workbook.xml.rels"].replace("worksheets/sheet1.xml", "../shared/sheet1.xml")
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace("/xl/worksheets/sheet1.xml", "/shared/sheet1.xml")
        parts["shared/sheet1.xml"] = parts.pop("xl/worksheets/sheet1.xml")
        p = self.scan(self.workbook(parts=parts))
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual(self.parsed(p)["status"], "observed")

    def test_opc_parent_escape_blocked(self):
        parts = minimal_parts()
        parts["xl/_rels/workbook.xml.rels"] = parts["xl/_rels/workbook.xml.rels"].replace("worksheets/sheet1.xml", "../../escape.xml")
        self.blocked(self.scan(self.workbook(parts=parts)))

    def test_reparse_zip_member(self):
        marker = zipfile.ZipInfo("xl/reparse.dat")
        marker.create_system = 0
        marker.external_attr = 0x400
        self.blocked(self.scan(self.workbook(extras=[(marker, b"not a real link")])))

    def test_dos_device_member(self):
        self.blocked(self.scan(self.workbook(extras=[("xl/CON.xml", b"<a/>")])))

    def test_export_refuses_parent_symlink(self):
        source = self.workbook()
        actual = self.case / "real"
        actual.mkdir()
        alias = self.case / "alias"
        alias.symlink_to(actual, target_is_directory=True)
        p = self.scan(source, "--out", alias / "report.json")
        self.assertNotEqual(p.returncode, 0)
        self.assertFalse((actual / "report.json").exists())

    def test_snapshot_excessive_depth(self):
        path = self.case / "snapshot.json"
        path.write_text('{"schema_version":1,"office":' + "[" * 100 + "0" + "]" * 100 + "}", encoding="utf-8")
        self.blocked(self.scan(path, command="snapshot"))

    def test_snapshot_over_size(self):
        path = self.case / "snapshot.json"
        path.write_bytes(b'{"schema_version":1}' + b" " * (1024 * 1024))
        self.blocked(self.scan(path, command="snapshot"))

    def test_limits_lowered_or_invalid(self):
        sys.path.insert(0, str(ROOT))
        from package_scan import scan_file
        path = self.workbook()
        before = path.read_bytes()
        for limits in ({"max_entries": 4}, {"max_xml_depth": 2}, {"max_file_bytes": 100},
                       {"max_entries": True}, {"max_entries": 2001}, {"unknown": 1}):
            with self.subTest(limits=limits):
                result = scan_file(path, limits=limits)
                self.assertEqual(result["status"], "blocked")
                self.assertEqual(result["modified_files"], 0)
        self.assertEqual(path.read_bytes(), before)

    def test_ambiguous_sheet_relationship_id(self):
        parts = minimal_parts()
        parts["xl/workbook.xml"] = parts["xl/workbook.xml"].replace(
            'xmlns:r="', 'xmlns:s="http://purl.oclc.org/ooxml/officeDocument/relationships" xmlns:r="').replace(
            'r:id="rId1"', 'r:id="rId1" s:id="rId2"')
        report = self.parsed(self.scan(self.workbook(parts=parts)))
        self.assertNotEqual(report["status"], "observed")

    def test_member_parent_collision(self):
        self.blocked(self.scan(self.workbook(extras=[("xl/worksheets", b"not a directory")])))

    def test_document_filename_redacted(self):
        path = self.workbook("PRIVATE_FIXTURE_MARKER_7f2d.xlsx")
        p = self.scan(path)
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertNotIn(path.name, p.stdout)

    def test_snapshot_filename_redacted(self):
        path = self.case / "PRIVATE_FIXTURE_MARKER_7f2d-snapshot.json"
        path.write_text(json.dumps({"schema_version":1}), encoding="utf-8")
        p = self.scan(path, command="snapshot")
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertNotIn(path.name, p.stdout)


if __name__ == "__main__":
    unittest.main()
