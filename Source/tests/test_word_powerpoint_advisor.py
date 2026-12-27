"""Synthetic package model + actual bounded in-memory ZIP integration."""
from __future__ import annotations
import io
import json
import unittest
from unittest.mock import patch
import zipfile
from xml.etree import ElementTree as ET

from common import Limits, ScanBlocked
from document_scan import WORD_CT, PPT_CT
from package_scan import Package
from word_powerpoint_advisor import (
    analyze_word_powerpoint as scan, identify_legacy_recovery_log as log,
    catalog_records, MAX_LOG_BYTES, MC,
)
from test_document_scan import (
    WN, PN, AN, RN, STRICT_W, STRICT_P, STRICT_A, STRICT_R,
    FakePackage, word, deck, rel, wroot, proot,
)

C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
SECRET = "SYNTH_PRIVATE_39999"
MAIN = "word/document.xml"
STYLE = "word/styles.xml"
PPT_MAIN = "ppt/presentation.xml"
SLIDE = "ppt/slides/slide9.xml"
MASTER = "ppt/slideMasters/master1.xml"
LAYOUT = "ppt/slideLayouts/layout1.xml"


def codes(result):
    return {row["code"] for row in result["findings"]}


def metric(result, code, indicator):
    return sum(row["evidence"]["count"] for row in result["findings"]
               if row["code"] == code and row["evidence"].get("indicator")==indicator)


def fld(t):
    return f'<w:r><w:fldChar w:fldCharType="{t}"/></w:r>'


def styles(items):
    return word(types={STYLE:WORD_CT+"styles+xml"},
                docs={STYLE:wroot("styles","".join(items))},
                rels={MAIN:[rel("style-rel","styles",STYLE)]})


def style(id_, ty, parent=None):
    return (f'<w:style w:styleId="{id_}" w:type="{ty}">'
            + (f'<w:basedOn w:val="{parent}"/>' if parent is not None else "")
            + '</w:style>')


def cell(span=1, vm=None):
    return ('<w:tc><w:tcPr>'
            + (f'<w:gridSpan w:val="{span}"/>' if span!=1 else "")
            + (('<w:vMerge/>' if vm=="" else f'<w:vMerge w:val="{vm}"/>') if vm is not None else "")
            + '</w:tcPr><w:p/></w:tc>')


def row(cells, offset=0):
    return ('<w:tr>'+ (f'<w:trPr><w:gridBefore w:val="{offset}"/></w:trPr>' if offset else "")
            + "".join(cells)+'</w:tr>')


def table(rows):
    return '<w:tbl><w:tblGrid>'+ '<w:gridCol/>'*4 +'</w:tblGrid>'+"".join(rows)+'</w:tbl>'


def add_ppt(p, part, markup):
    # synthetic string replace at qualified root close.
    x=p.docs[part]
    at=x.rfind("</p:")
    p.docs[part]=x[:at]+markup+x[at:]
    return p


def word_media(markup, relations, types, extra=None):
    package = word(body=f'<w:p xmlns:a="{AN}" xmlns:c="{C}">{markup}</w:p>',
                   types=types,docs=extra or {},
                   rels={MAIN:relations})
    return package


class WordTests(unittest.TestCase):
    def test_valid_nested_fields_across_paragraphs_no_separator_required(self):
        p=word(f'<w:p>{fld("begin")}{fld("begin")}</w:p><w:p>{fld("end")}{fld("separate")}</w:p>'
               f'<w:p><w:r><w:instrText>{SECRET}</w:instrText></w:r>{fld("end")}</w:p>')
        r=scan(p,"word")
        self.assertNotIn("DOC-006",codes(r))
        self.assertEqual(r["metadata"]["wp3_field_markers"],5)
        self.assertNotIn(SECRET,json.dumps(r))

    def test_missing_and_malformed_fields(self):
        r=scan(word(f'<w:p>{fld("end")}{fld("separate")}{fld("begin")}{fld("separate")}'
                    f'{fld("separate")}{fld("junk")}</w:p>'),"word")
        self.assertEqual(metric(r,"DOC-006","field_markers_unbalanced"),5)
        self.assertEqual(r["status"],"partial")

    def test_field_textbox_separate_story(self):
        p=word(f'<w:p>{fld("begin")}<w:txbxContent><w:p>{fld("end")}</w:p></w:txbxContent></w:p>')
        r=scan(p,"word")
        self.assertEqual(metric(r,"DOC-006","field_markers_unbalanced"),2)
        self.assertEqual(r["metadata"]["wp3_field_stories_checked"],2)

    def test_field_alternate_and_revision_skipped(self):
        p=word(f'<w:p xmlns:mc="{MC}"><mc:AlternateContent><mc:Choice>{fld("begin")}</mc:Choice>'
               f'<mc:Fallback>{fld("end")}</mc:Fallback></mc:AlternateContent></w:p>')
        r=scan(p,"word")
        self.assertNotIn("DOC-006",codes(r))
        self.assertEqual(r["metadata"]["wp3_field_story_skipped"],1)
        p=word(f'<w:p><w:del>{fld("end")}</w:del></w:p>')
        self.assertNotIn("DOC-006",codes(scan(p,"word")))

    def test_header_and_notes_are_independent_fields(self):
        h="word/header1.xml"; n="word/footnotes.xml"
        p=word(f'<w:p>{fld("begin")}</w:p><w:sectPr><w:headerReference r:id="header"/></w:sectPr>',
               types={h:WORD_CT+"header+xml",n:WORD_CT+"footnotes+xml"},
               docs={h:wroot("hdr",f"<w:p>{fld('end')}</w:p>"),
                     n:wroot("footnotes",f'<w:footnote w:id="1"><w:p>{fld("begin")}</w:p></w:footnote>'
                       f'<w:footnote w:id="2"><w:p>{fld("end")}</w:p></w:footnote>')},
               rels={MAIN:[rel("header","header",h),rel("notes","footnotes",n)]})
        self.assertEqual(metric(scan(p,"word"),"DOC-006","field_markers_unbalanced"),4)

    def test_style_cycle_count_and_members_no_private_ids(self):
        p=styles([style(SECRET,"paragraph","b"),style("b","paragraph",SECRET),
                  style("x","character","x"),style("c","paragraph",SECRET)])
        r=scan(p,"word")
        self.assertEqual(metric(r,"DOC-007","based_on_cycle_count"),2)
        self.assertEqual(r["metadata"]["wp3_style_cycle_members"],3)
        self.assertNotIn(SECRET,json.dumps(r))

    def test_style_type_mismatch_missing_and_duplicate_are_not_cycles(self):
        p=styles([style("a","paragraph","b"),style("b","character","a"),
                  style("n","numbering","n"),style("c","table","missing"),
                  style("d","paragraph","d"),style("d","paragraph","d")])
        self.assertNotIn("DOC-007",codes(scan(p,"word")))

    def test_long_style_chain_no_recursion(self):
        p=styles([style("s"+str(i),"paragraph","s"+str(i+1)) for i in range(2000)]
                 + [style("s2000","paragraph","s1999")])
        r=scan(p,"word")
        self.assertEqual(metric(r,"DOC-007","based_on_cycle_count"),1)
        self.assertEqual(r["metadata"]["wp3_style_cycle_members"],2)

    def test_page_size_zero_and_left_right_exceed_width(self):
        p=word('<w:sectPr><w:pgSz w:w="100" w:h="0"/>'
               '<w:pgMar w:left="50" w:right="50" w:top="-999"/></w:sectPr>')
        r=scan(p,"word")
        self.assertEqual(metric(r,"DOC-008","nonpositive_page_dimension"),1)
        self.assertEqual(metric(r,"DOC-008","horizontal_margins_consume_page"),1)
        self.assertEqual(r["status"],"observed") # advisory not confirmed damage

    def test_valid_page_negative_top_and_strict_physical_units(self):
        p=word('<w:sectPr><w:pgSz w:w="12000" w:h="15000"/>'
               '<w:pgMar w:left="1000" w:right="1000" w:top="-900"/></w:sectPr>')
        self.assertNotIn("DOC-008",codes(scan(p,"word")))
        p.docs[MAIN]=wroot("document",'<w:body><w:sectPr><w:pgSz w:w="210mm" w:h="297mm"/>'
                           '<w:pgMar w:left="10mm" w:right="10mm"/></w:sectPr></w:body>',
                           STRICT_W,STRICT_R)
        self.assertNotIn("DOC-008",codes(scan(p,"word")))

    def test_vertical_merges_with_grid_before_and_span(self):
        t=table([row([cell(),cell(2,"restart")]),row([cell(2,"")],offset=1)])
        r=scan(word(t),"word")
        self.assertNotIn("DOC-009",codes(r))
        self.assertEqual(r["metadata"]["wp3_vertical_merge_markers"],2)

    def test_vertical_merge_changed_columns_or_ended(self):
        t=table([row([cell(2,"restart")]),row([cell(1,"continue")]),
                 row([cell()]),row([cell(1,"continue")])])
        r=scan(word(t),"word")
        self.assertEqual(metric(r,"DOC-009","vertical_merge_missing_previous_grid_interval"),2)

    def test_ambiguous_nested_wrapped_and_excess_grid_before_skipped(self):
        p=word(table([row([cell(1,"continue")],offset=8)]))
        r=scan(p,"word")
        self.assertNotIn("DOC-009",codes(r))
        self.assertEqual(r["metadata"]["wp3_table_merge_skipped"],1)
        p=word('<w:tbl><w:sdt>'+row([cell(1,"continue")])+'</w:sdt></w:tbl>')
        self.assertNotIn("DOC-009",codes(scan(p,"word")))

    def test_nested_tables_counted_separately(self):
        outer='<w:tbl><w:tr><w:tc>'+table([row([cell(1,"continue")])])+'</w:tc></w:tr></w:tbl>'
        r=scan(word(outer),"word")
        self.assertEqual(metric(r,"DOC-009","vertical_merge_missing_previous_grid_interval"),1)
        self.assertEqual(r["metadata"]["wp3_direct_tables_checked"],2)

    def test_valid_image_and_external_link_no_read(self):
        img="word/media/secret.png"
        p=word_media('<a:blip r:embed="i" r:link="e"/>',
                     [rel("i","image",img),rel("e","image","https://invalid.example/"+SECRET,True)],
                     {img:"image/png"})
        r=scan(p,"word")
        self.assertNotIn("DOC-010",codes(r))
        self.assertEqual(r["metadata"]["wp3_external_image_not_followed"],1)
        self.assertNotIn(img,p.reads)
        self.assertNotIn(SECRET,json.dumps(r))

    def test_wrong_media_kind_and_mime_and_external_embed(self):
        img="word/media/logo.bin"
        p=word_media('<a:blip r:embed="i"/><a:blip r:embed="w"/><a:blip r:embed="e"/>',
                     [rel("i","image",img),rel("w","hyperlink",img),rel("e","image",None,True)],
                     {img:"application/octet-stream"})
        self.assertEqual(metric(scan(p,"word"),"DOC-010","image_relation_kind_or_content_type"),3)
        self.assertNotIn(img,p.reads)

    def test_chart_target_root_check_no_embedded_read(self):
        chart="word/charts/chart.xml"; opaque="word/embeddings/private.bin"
        ctype="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
        p=word_media('<c:chart r:id="chart"/>',[rel("chart","chart",chart)],
                     {chart:ctype,opaque:"application/octet-stream"},
                     {chart:f'<c:chartSpace xmlns:c="{C}"><c:chart/></c:chartSpace>'})
        p.relationships[chart]=[rel("embedded","package",opaque)]
        r=scan(p,"word")
        self.assertNotIn("DOC-010",codes(r))
        self.assertNotIn(opaque,p.reads)
        p.docs[chart]=f'<c:wrong xmlns:c="{C}"/>'
        self.assertEqual(metric(scan(p,"word"),"DOC-010","chart_relation_kind_content_type_or_root"),1)


class PptTests(unittest.TestCase):
    def test_valid_slide_sizes_notes_and_odd_aspect(self):
        p=add_ppt(deck(),PPT_MAIN,'<p:sldSz cx="1500000" cy="8000000"/><p:notesSz cx="1000000" cy="9000000"/>')
        self.assertNotIn("PPT-007",codes(scan(p,"powerpoint")))

    def test_explicit_invalid_dimensions(self):
        p=add_ppt(deck(),PPT_MAIN,'<p:sldSz cx="0" cy="-1"/><p:notesSz cx="5"/>')
        self.assertEqual(metric(scan(p,"powerpoint"),"PPT-007","nonpositive_or_absent_ppt_dimension"),3)

    def test_custom_show_repeated_same_slide_is_legal(self):
        p=add_ppt(deck(),PPT_MAIN,'<p:custShowLst><p:custShow name="'+SECRET+'">'
                  '<p:sldLst><p:sld r:id="relation-first"/><p:sld r:id="relation-first"/></p:sldLst>'
                  '</p:custShow></p:custShowLst>')
        r=scan(p,"powerpoint")
        self.assertNotIn("PPT-008",codes(r))
        self.assertEqual(r["metadata"]["wp3_custom_show_entries"],2)
        self.assertNotIn(SECRET,json.dumps(r))

    def test_custom_show_missing_wrong_and_unlisted_slide(self):
        p=add_ppt(deck(),PPT_MAIN,'<p:custShowLst><p:custShow><p:sldLst><p:sld r:id="bad"/>'
                  '<p:sld r:id="rel-master"/><p:sld r:id="unlisted"/></p:sldLst></p:custShow></p:custShowLst>')
        unlisted="ppt/slides/other.xml"
        p.content_types[unlisted]=PPT_CT+"slide+xml";p.names=frozenset(p.content_types)
        p.relationships[PPT_MAIN].append(rel("unlisted","slide",unlisted))
        self.assertEqual(metric(scan(p,"powerpoint"),"PPT-008","custom_show_slide_not_in_main_list"),3)
        self.assertNotIn(unlisted,p.reads)

    def test_master_layout_list_valid(self):
        p=add_ppt(deck(),MASTER,'<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="layout-backlink"/>'
                  '</p:sldLayoutIdLst>')
        r=scan(p,"powerpoint")
        self.assertNotIn("PPT-009",codes(r))
        self.assertEqual(r["metadata"]["wp3_master_layout_list_entries"],1)

    def test_master_layout_list_wrong_and_used_missing(self):
        p=add_ppt(deck(),MASTER,'<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="bad"/>'
                  '<p:sldLayoutId id="2147483649" r:id="theme"/></p:sldLayoutIdLst>')
        r=scan(p,"powerpoint")
        self.assertEqual(metric(r,"PPT-009","listed_layout_bad_relation"),2)
        self.assertEqual(metric(r,"PPT-009","used_layout_not_in_master_list"),1)
        self.assertEqual(metric(r,"PPT-009","master_layout_ids_invalid_or_duplicate"),1)

    def test_connector_valid_and_invalid_target_no_names(self):
        p=add_ppt(deck(),SLIDE,'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="2" name="'+SECRET+'"/>'
                  '<p:cNvCxnSpPr><a:stCxn id="1" idx="0"/><a:endCxn id="999" idx="0"/></p:cNvCxnSpPr>'
                  '</p:nvCxnSpPr></p:cxnSp>')
        r=scan(p,"powerpoint")
        self.assertEqual(metric(r,"PPT-010","connector_target_absent_or_ambiguous"),1)
        self.assertNotIn(SECRET,json.dumps(r))

    def test_connector_free_endpoint_legal(self):
        p=add_ppt(deck(),SLIDE,'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="2"/><p:cNvCxnSpPr/>'
                  '</p:nvCxnSpPr></p:cxnSp>')
        self.assertNotIn("PPT-010",codes(scan(p,"powerpoint")))

    def test_ppt_image_type_wrong_and_no_media_decode(self):
        p=deck()
        img="ppt/media/image1.bin"
        p.content_types[img]="application/octet-stream"
        r=scan(p,"powerpoint")
        self.assertEqual(metric(r,"PPT-011","image_relation_kind_or_content_type"),1)
        self.assertNotIn(img,p.reads)

    def test_strict_ppt_relationships_and_namespaces(self):
        p=add_ppt(deck(strict=True),MASTER,
                  '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="layout-backlink"/></p:sldLayoutIdLst>')
        self.assertEqual(codes(scan(p,"powerpoint")),set())

    def test_baseline_valid_no_explicit_master_list_no_error(self):
        r=scan(deck(),"powerpoint")
        self.assertEqual(r["status"],"observed")
        self.assertEqual(r["metadata"]["wp3_explicit_master_layout_list_skipped"],1)


class SafetyAndLogTests(unittest.TestCase):
    def test_model_bound_failure_redacted_discard(self):
        p=word()
        p.docs[MAIN]=ScanBlocked(SECRET,"PKG-003")
        r=scan(p,"word")
        self.assertEqual(r["status"],"blocked")
        self.assertEqual(r["metadata"],{})
        self.assertNotIn(SECRET,json.dumps(r))

    def test_unsupported_app_no_xml(self):
        p=word()
        self.assertEqual(scan(p,SECRET)["status"],"unsupported")
        self.assertEqual(p.reads,[])

    def test_log_declined_no_raw_text_even_fake_schema(self):
        for app in ("word","powerpoint"):
            for data in (f'<recoveryLog><summary>{SECRET}</summary></recoveryLog>'.encode(),
                         f'<!DOCTYPE foo SYSTEM "https://invalid.example/{SECRET}"><foo/>'.encode(),
                         f'C:\\Users\\{SECRET}\\work.doc'.encode(), b"AutoRecover: repaired"):
                r=log(data,app)
                self.assertEqual(r["status"],"unrecognized")
                self.assertEqual(codes(r),{"RLOG-017"})
                self.assertFalse(r["metadata"]["wp3_recovery_counts_available"])
                self.assertEqual(r["native_validation"],"NOT_RUN")
                self.assertNotIn(SECRET,json.dumps(r))

    def test_log_signature_distinguish_not_claim(self):
        for data,indicator in ((b"PK\x03\x04stuff","zip_signature_not_confirmed_log"),
                               (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1stuff","cfb_signature_not_confirmed_log")):
            r=log(data,"word")
            self.assertEqual(r["metadata"]["wp3_recovery_signature"],indicator)
            self.assertEqual(r["status"],"unrecognized")

    def test_log_invalid_bounds(self):
        for data,app in ((b"a"*(MAX_LOG_BYTES+1),"word"),(b"","word"),(SECRET,"word"),
                         (b"a",SECRET),(bytearray(b"a"),"powerpoint")):
            r=log(data,app)
            self.assertEqual(codes(r),{"RLOG-018"})
            self.assertEqual(r["status"],"blocked")
            self.assertNotIn(SECRET,json.dumps(r))

    def test_pure_apis_no_open_or_subprocess(self):
        with patch("builtins.open",side_effect=AssertionError("filesystem not allowed")), \
             patch("subprocess.Popen",side_effect=AssertionError("execution not allowed")):
            self.assertEqual(scan(word(),"word")["status"],"observed")
            self.assertEqual(log(b"<log/>","word")["status"],"unrecognized")

    def test_catalog_rows_documented_unique_and_no_native_claim(self):
        records=catalog_records()
        self.assertEqual(len(records),12)
        self.assertEqual(len({row["id"] for row in records}),12)
        for row in records:
            self.assertFalse(row["auto_repair"])
            self.assertEqual(row["native_validation"],"NOT_RUN")
            self.assertTrue(row["sources"])
            self.assertTrue(all(item["kind"]=="microsoft-primary" and
                item["url"].startswith(("https://learn.microsoft.com/","https://support.microsoft.com/"))
                for item in row["sources"]))

    def test_actual_bounded_package_word_with_field_and_redaction(self):
        entries={
            "[Content_Types].xml":'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/word/document.xml" ContentType="{WORD_CT}document.main+xml"/></Types>',
            "_rels/.rels":'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{RN}/officeDocument" Target="word/document.xml"/></Relationships>',
            MAIN:wroot("document",f'<w:body><w:p>{fld("begin")}<w:r><w:t>{SECRET}</w:t></w:r></w:p></w:body>'),
        }
        stream=io.BytesIO()
        with zipfile.ZipFile(stream,"w",zipfile.ZIP_STORED) as z:
            for name,data in entries.items():z.writestr(name,data)
        original=stream.getvalue()
        stream.seek(0)
        with zipfile.ZipFile(stream,"r") as z:
            pkg=Package(z,Limits(),len(entries))
            r=scan(pkg,"word")
        self.assertEqual(metric(r,"DOC-006","field_markers_unbalanced"),1)
        self.assertEqual(stream.getvalue(),original)
        self.assertNotIn(SECRET,json.dumps(r))


if __name__ == "__main__":
    unittest.main()
