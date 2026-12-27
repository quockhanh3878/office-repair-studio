"""Bounded synthetic tests; no real document or Office integration."""
import copy
import io
import os
from pathlib import Path
import struct
import unittest
from unittest import mock
import zipfile
from common import ScanBlocked
import repack_lab as r

class BytesTests(unittest.TestCase):
    def test_three_formats_exact_part_and_wrapper_metadata(self):
        for fmt in r.NAMES:
            with self.subTest(fmt=fmt):
                source = r._archive(fmt)
                out = r.repack_bytes(source,fmt)
                a,b=r.inspect_archive(source,fmt),r.inspect_archive(out,fmt)
                self.assertEqual({k:v for k,v in a.items() if k!="methods"},
                                 {k:v for k,v in b.items() if k!="methods"})
                self.assertTrue(len(out)<len(source))
                self.assertEqual(source,r._archive(fmt))
                with zipfile.ZipFile(io.BytesIO(out)) as z:
                    self.assertIsNone(z.testzip())

    def _reject_parts(self,fmt,parts):
        with self.assertRaises(ScanBlocked):
            r.repack_bytes(r._archive(fmt,parts),fmt)

    def test_wrong_type_and_cfb_encryption_container(self):
        for fmt in ("doc","xlsm","ppt","unknown"):
            with self.subTest(fmt=fmt),self.assertRaises(ScanBlocked):
                r.repack_bytes(r._archive("docx"),fmt)
        with self.assertRaises(ScanBlocked):
            r.repack_bytes(r._archive("docx"),"xlsx")
        with self.assertRaises(ScanBlocked):
            r.repack_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"+b"\x00"*100,"docx")

    def test_document_workbook_sheet_and_presentation_protection(self):
        for fmt,part,tag,needle in [
          ("docx","word/document.xml",b"<w:documentProtection w:enforcement='1'/>",b"</w:document>"),
          ("xlsx","xl/workbook.xml",b"<workbookProtection lockStructure='1'/>",b"</workbook>"),
          ("xlsx","xl/worksheets/sheet1.xml",b"<sheetProtection sheet='1'/>",b"</worksheet>"),
          ("pptx","ppt/presentation.xml",b"<p:modifyVerifier/>",b"</p:presentation>")]:
            parts=r.fixture_parts(fmt)
            parts[part]=parts[part].replace(needle,tag+needle)
            self._reject_parts(fmt,parts)

    def test_extra_signature_macro_irm_and_unknown_parts(self):
        for name,ctype,content in [
          ("_xmlsignatures/sig1.xml","application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml",b"<sig/>"),
          ("xl/vbaProject.bin","application/vnd.ms-office.vbaProject",b"synthetic"),
          ("xl/rightsManagement.xml","application/xml",b"<IRM/>"),
          ("xl/unknown.xml","application/xml",b"<unknown/>")]:
            parts=r.fixture_parts("xlsx")
            parts[name]=content
            parts["[Content_Types].xml"]=parts["[Content_Types].xml"].replace(
                b"</Types>",f'<Override PartName="/{name}" ContentType="{ctype}"/></Types>'.encode())
            self._reject_parts("xlsx",parts)

    def test_external_relationship_is_rejected(self):
        parts=r.fixture_parts("docx")
        parts["_rels/.rels"]=parts["_rels/.rels"].replace(b"</Relationships>",
            b'<Relationship Id="rId3" Type="urn:example" Target="https://example.invalid/" TargetMode="External"/></Relationships>')
        self._reject_parts("docx",parts)

    def test_path_traversal_or_case_alias_rejected(self):
        for name in ("../other.xml","WORD/DOCUMENT.XML","foo%2fbar.xml"):
            parts=r.fixture_parts("docx");parts[name]=b"<fake/>";self._reject_parts("docx",parts)

    def test_xml_dtd_rejected(self):
        parts=r.fixture_parts("docx")
        parts["word/document.xml"]=parts["word/document.xml"].replace(b"<w:document",b"<!DOCTYPE fake [<!ENTITY x 'x'>]><w:document",1)
        self._reject_parts("docx",parts)

    def test_literal_cached_formula_change_each_rejected(self):
        for old,new in [(b"<v>2</v>",b"<v>3</v>"),(b"<f>B1*2</f>",b"<f>B1*3</f>"),
                        (b"<c r=",b'<c s="1" r=')]:
            parts=r.fixture_parts("xlsx")
            parts["xl/worksheets/sheet1.xml"]=parts["xl/worksheets/sheet1.xml"].replace(old,new,1)
            self._reject_parts("xlsx",parts)

    def test_zip_corruption_encrypted_flag_trailing_bytes_rejected(self):
        raw=r._archive("docx")
        part=r.fixture_parts("docx")["word/document.xml"]
        pos=raw.index(part)
        damaged=bytearray(raw);damaged[pos+10]^=1
        encrypted=bytearray(raw)
        struct.pack_into("<H",encrypted,6,1)
        c=encrypted.index(b"PK\x01\x02")
        struct.pack_into("<H",encrypted,c+8,1)
        for bad in (bytes(damaged),bytes(encrypted),raw+b"unexpected",raw[:100]):
            with self.subTest(length=len(bad)),self.assertRaises(ScanBlocked):
                r.repack_bytes(bad,"docx")

    def test_different_secure_wrapper_is_still_not_fixture(self):
        original=r._archive("docx")
        f=io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(original)) as z,zipfile.ZipFile(f,"w") as new:
            new.comment=z.comment
            for i in z.infolist():
                j=copy.copy(i);j.comment=b"different metadata"
                new.writestr(j,z.read(i))
        with self.assertRaises(ScanBlocked):
            r.repack_bytes(f.getvalue(),"docx")
        with self.assertRaises(ScanBlocked):
            r.repack_bytes(r.repack_bytes(original,"docx"),"docx")


class PublishTests(unittest.TestCase):
    # No cleanup of any directory: each tiny fixed-prefix run is kept as evidence.
    def setUp(self):
        self.dir=r.new_run()
        self.payload=r._archive("docx")
        self.target=self.dir/"source.docx"

    def test_new_file_only_and_collision_retains_original(self):
        r._publish(self.payload,self.target)
        self.assertEqual(self.target.read_bytes(),self.payload)
        with self.assertRaises(ScanBlocked):
            r._publish(b"other synthetic payload",self.target)
        self.assertEqual(self.target.read_bytes(),self.payload)
        self.assertFalse(list(self.dir.glob(".r8-*.tmp")))

    def test_precommit_source_failure_no_destination(self):
        def fail():
            raise ScanBlocked("synthetic precommit failure")
        with self.assertRaises(ScanBlocked):
            r._publish(self.payload,self.target,preflight=fail)
        self.assertFalse(self.target.exists())
        self.assertFalse(list(self.dir.glob(".r8-*.tmp")))

    def test_link_failure_no_fallback_overwrite(self):
        with mock.patch.object(r.os,"link",side_effect=OSError("synthetic link failure")):
            with self.assertRaises(OSError):
                r._publish(self.payload,self.target)
        self.assertFalse(self.target.exists())
        self.assertFalse(list(self.dir.glob(".r8-*.tmp")))

    def test_racing_destination_preserved(self):
        def collide():
            with self.target.open("xb") as f:
                f.write(b"synthetic external competitor")
        with self.assertRaises(OSError):
            r._publish(self.payload,self.target,preflight=collide)
        self.assertEqual(self.target.read_bytes(),b"synthetic external competitor")
        self.assertFalse(list(self.dir.glob(".r8-*.tmp")))

    def test_final_verification_failure_explicit_retained(self):
        real=r._read_exact
        def fail_final(path,payload):
            if path==self.target:
                raise ScanBlocked("synthetic final verification fault")
            return real(path,payload)
        with mock.patch.object(r,"_read_exact",side_effect=fail_final):
            with self.assertRaises(r.PublishUnverified):
                r._publish(self.payload,self.target)
        self.assertEqual(self.target.read_bytes(),self.payload)
        self.assertFalse(list(self.dir.glob(".r8-*.tmp")))

    def test_wrong_output_name_blocked(self):
        invalid=self.dir/"real.docx"
        with self.assertRaises(ScanBlocked):
            r._publish(self.payload,invalid)
        self.assertFalse(invalid.exists())

    def test_real_fixture_run_all_three_formats(self):
        for fmt in r.NAMES:
            with self.subTest(fmt=fmt):
                record=r.run_fixture(self.dir,fmt)
                self.assertTrue(record["source_unchanged"])
                self.assertTrue(record["all_part_bytes_equal"])
                self.assertTrue(record["zip_metadata_profile_equal"])
                self.assertEqual(record["real_documents"],"NOT_SUPPORTED")
                self.assertEqual(record["native_office"],"NOT_RUN")
                self.assertEqual((self.dir/f"source.{fmt}").read_bytes(),r._archive(fmt))
                self.assertLess(record["output_bytes"],record["source_bytes"])

if __name__=="__main__":
    unittest.main(verbosity=2)

