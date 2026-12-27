import hashlib
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
import zipfile
from verify_diff import compare_packages

HERE = Path(__file__).absolute().parents[1]
FIX = HERE / "fixtures"

class DiffTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.src = FIX / "synthetic.xlsx"
    def mutate(self, callback, source=None, filename="mutation.xlsx", reverse=False):
        source = source or self.src
        dest = self.root / filename
        with zipfile.ZipFile(source) as f, zipfile.ZipFile(dest, "w", zipfile.ZIP_STORED) as g:
            entries = f.namelist()
            for name in reversed(entries) if reverse else entries:
                raw = callback(name, f.read(name))
                if raw is not None:
                    g.writestr(name, raw)
        return dest
    def compare(self, callback):
        dest = self.mutate(callback)
        original = (self.src.read_bytes(), dest.read_bytes())
        r = compare_packages(self.src, dest)
        self.assertEqual(original, (self.src.read_bytes(), dest.read_bytes()))
        self.assertEqual(r["modified_files"], 0)
        self.assertFalse(r["auto_repair"])
        self.assertEqual(r["metadata"]["document_integrity"], "NOT_VERIFIED")
        self.assertEqual(r["metadata"]["comparison"], "different_part_bytes")
        self.assertEqual(r["metadata"]["part_counts"]["changed"], 1)
        return r
    def mutate_cell(self, transform):
        from xml.etree import ElementTree as ET
        def rewrite(name, raw):
            if name != "xl/worksheets/sheet1.xml":
                return raw
            root = ET.fromstring(raw)
            ns = root.tag.split("}")[0]+"}"
            transform(root, ns)
            return ET.tostring(root)
        return rewrite
    def test_literal_change(self):
        def change(root, q):
            c = next(c for c in root.iter(q+"c") if c.find(q+"f") is None)
            c.find(q+"v").text = "314159265357"
        r = self.compare(self.mutate_cell(change))
        self.assertEqual(r["metadata"]["cell_storage_counts"]["literal_storage_changed"], 1)
        self.assertEqual(r["metadata"]["cell_storage_counts"]["formula_changed"], 0)
        self.assertNotIn("314159265357", json.dumps(r))
    def test_cached_change(self):
        def change(root,q):
            c = next(c for c in root.iter(q+"c") if c.find(q+"f") is not None)
            c.find(q+"v").text = "271828182845"
        r = self.compare(self.mutate_cell(change))
        self.assertEqual(r["metadata"]["cell_storage_counts"]["cached_storage_changed"], 1)
        self.assertEqual(r["metadata"]["cell_storage_counts"]["formula_changed"], 0)
        self.assertNotIn("271828182845", json.dumps(r))
    def test_type_change(self):
        def change(root,q):
            c = next(c for c in root.iter(q+"c") if c.find(q+"f") is None)
            c.set("t","str")
        r = self.compare(self.mutate_cell(change))
        self.assertEqual(r["metadata"]["cell_storage_counts"]["type_changed"], 1)
    def test_formula_and_style_change(self):
        def change(root,q):
            c = next(c for c in root.iter(q+"c") if c.find(q+"f") is not None)
            c.find(q+"f").text = "A1+333"
            c.set("s","2")
        r = self.compare(self.mutate_cell(change))
        self.assertEqual(r["metadata"]["cell_storage_counts"]["formula_changed"],1)
        self.assertEqual(r["metadata"]["cell_storage_counts"]["style_index_changed"],1)
        self.assertNotIn("A1+333", json.dumps(r))
    def test_duplicate_cell_partial(self):
        def change(root,q):
            row = next(root.iter(q+"row"))
            row.append(row[0])
        r = self.compare(self.mutate_cell(change))
        self.assertEqual(r["status"], "partial")
        self.assertIsNone(r["metadata"]["cell_storage_counts"])
    def test_repacked_same_parts(self):
        dest = self.mutate(lambda _, data: data, reverse=True)
        r = compare_packages(self.src, dest)
        self.assertEqual(r["metadata"]["comparison"], "identical_part_bytes")
        self.assertFalse(r["metadata"]["container_bytes_identical"])
        self.assertEqual(r["metadata"]["document_integrity"], "NOT_VERIFIED")
    def test_other_parts_changed(self):
        r = self.compare(lambda name,data: data + b" " if name=="xl/workbook.xml" else data)
        self.assertEqual(sum(r["metadata"]["cell_storage_counts"].values()),0)
    def test_word_ppt_part_change(self):
        for ext, part in (("docx","word/document.xml"),("pptx","ppt/slides/slide1.xml")):
            a = FIX / ("synthetic." + ext)
            b = self.mutate(lambda name,data: data+b" " if name==part else data,
                            source=a, filename="change."+ext)
            r = compare_packages(a,b)
            self.assertEqual(r["metadata"]["comparison"],"different_part_bytes")
            self.assertEqual(r["coverage"]["cell_storage"],"NOT_APPLICABLE")
            self.assertEqual(r["metadata"]["document_integrity"],"NOT_VERIFIED")
    def test_inline_string_change(self):
        def change(root,q):
            c = next(c for c in root.iter(q+"c") if c.find(q+"f") is None)
            from xml.etree import ElementTree as ET
            c.remove(c.find(q+"v"))
            c.set("t","inlineStr")
            ET.SubElement(ET.SubElement(c,q+"is"),q+"t").text="sensitive-synthetic-marker"
        r = self.compare(self.mutate_cell(change))
        self.assertEqual(r["metadata"]["cell_storage_counts"]["literal_storage_changed"],1)
        self.assertEqual(r["metadata"]["cell_storage_counts"]["type_changed"],1)
        self.assertNotIn("sensitive-synthetic-marker",json.dumps(r))
    def test_added_removed_parts(self):
        from xml.etree import ElementTree as ET
        new=self.root/"extra.xlsx"
        with zipfile.ZipFile(self.src) as src, zipfile.ZipFile(new,"w") as dst:
            for name in src.namelist():
                raw=src.read(name)
                if name=="[Content_Types].xml":
                    xml=ET.fromstring(raw)
                    q=xml.tag.split("}")[0]+"}"
                    ET.SubElement(xml,q+"Override",{"PartName":"/private-fixture-marker.xml","ContentType":"application/xml"})
                    raw=ET.tostring(xml)
                dst.writestr(name,raw)
            dst.writestr("private-fixture-marker.xml","<synthetic>private-marker</synthetic>")
        forward=compare_packages(self.src,new)
        backward=compare_packages(new,self.src)
        self.assertEqual(forward["metadata"]["part_counts"],{"added":1,"removed":0,"changed":1})
        self.assertEqual(backward["metadata"]["part_counts"],{"added":0,"removed":1,"changed":1})
        self.assertNotIn("private-fixture-marker",json.dumps(forward))
    def test_added_removed_cells(self):
        def change(root,q):
            from xml.etree import ElementTree as ET
            row=next(root.iter(q+"row"))
            first=row[0]
            row.remove(first)
            c=ET.SubElement(row,q+"c",{"r":"C1","t":"n"})
            ET.SubElement(c,q+"v").text="123"
        r=self.compare(self.mutate_cell(change))
        self.assertEqual(r["metadata"]["cell_storage_counts"]["added"],1)
        self.assertEqual(r["metadata"]["cell_storage_counts"]["removed"],1)
    def test_dtd_blocked(self):
        dest = self.mutate(lambda name,data: b"<!DOCTYPE worksheet [<!ENTITY x 'bad'>]>"+data
                           if name=="xl/worksheets/sheet1.xml" else data)
        r = compare_packages(self.src,dest)
        self.assertEqual(r["status"], "blocked")
        self.assertNotIn("before", r["metadata"])
    def test_unsupported_mismatched_format(self):
        r = compare_packages(self.src, FIX/"synthetic.docx")
        self.assertEqual(r["status"], "unsupported")
    def test_tight_limit(self):
        self.assertEqual(compare_packages(self.src,self.src,{"max_entries":1})["status"],"blocked")
    def test_concurrent_recheck_failure(self):
        from common import ScanBlocked
        with patch("verify_diff.check_unchanged", side_effect=ScanBlocked("changed","PKG-012")):
            r = compare_packages(self.src,self.src)
        self.assertEqual(r["status"],"blocked")
        self.assertNotIn("comparison",r["metadata"])
    def test_cli_requires_synthetic_and_detects_diff(self):
        dest = self.mutate(lambda name,data: data+b" " if name=="xl/workbook.xml" else data)
        cmd = [sys.executable,"-B",str(HERE/"office_studio.py"),"compare","--before",str(self.src),"--after",str(dest)]
        a = subprocess.run(cmd,capture_output=True)
        self.assertEqual(a.returncode,2)
        b = subprocess.run(cmd+["--synthetic"],capture_output=True)
        self.assertEqual(b.returncode,1,b.stderr.decode(errors="replace"))
        self.assertEqual(json.loads(b.stdout)["metadata"]["comparison"],"different_part_bytes")

if __name__ == "__main__":
    unittest.main()
