"""Synthetic-only domain tests; no actual Office or user files."""
from __future__ import annotations

import io
import json
import unittest
import zipfile
from xml.etree import ElementTree as ET

from common import Limits, ScanBlocked
from document_scan import analyze_document, WORD_CT, PPT_CT, THEME_CT


WN = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
PN = "http://schemas.openxmlformats.org/presentationml/2006/main"
AN = "http://schemas.openxmlformats.org/drawingml/2006/main"
RN = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
STRICT_W = "http://purl.oclc.org/ooxml/wordprocessingml/main"
STRICT_P = "http://purl.oclc.org/ooxml/presentationml/main"
STRICT_A = "http://purl.oclc.org/ooxml/drawingml/main"
STRICT_R = "http://purl.oclc.org/ooxml/officeDocument/relationships"
SENTINEL = "SYNTHETIC_DO_NOT_REPORT_TEXT_941"


def rel(rid, kind, target, external=False, base=RN):
    return {"id": rid, "type": base + "/" + kind,
            "external": external, "target": target}


def wroot(local, inside="", ns=WN, rns=RN):
    return f'<w:{local} xmlns:w="{ns}" xmlns:r="{rns}">{inside}</w:{local}>'


def proot(local, inside="", ns=PN, rns=RN, ans=AN):
    return (f'<p:{local} xmlns:p="{ns}" xmlns:r="{rns}" xmlns:a="{ans}">'
            f'{inside}</p:{local}>')


class FakePackage:
    """A model simulating the shared scanner's validated input contract."""
    def __init__(self, main, content_types, docs, rels=None):
        self.main_part = main
        self.names = frozenset(content_types)
        self.content_types = content_types
        self.relationships = rels or {}
        self.docs = docs
        self.reads = []

    def xml(self, name):
        self.reads.append(name)
        if name not in self.docs:
            raise AssertionError("Domain tried to read an opaque/media part")
        value = self.docs[name]
        if isinstance(value, Exception):
            raise value
        return ET.fromstring(value)


def word(body="<w:p/>", **extras):
    main = "word/document.xml"
    types = {main: WORD_CT + "document.main+xml"}
    docs = {main: wroot("document", f"<w:body>{body}</w:body>")}
    types.update(extras.get("types", {}))
    docs.update(extras.get("docs", {}))
    return FakePackage(main, types, docs, extras.get("rels"))


def deck(*, notes=True, second=True, strict=False):
    pns, ans, rns = (STRICT_P, STRICT_A, STRICT_R) if strict else (PN, AN, RN)
    def root(local, inside=""):
        return proot(local, inside, pns, rns, ans)
    def relation(rid, kind, target, external=False):
        return rel(rid, kind, target, external, rns)
    main = "ppt/presentation.xml"
    slide1 = "ppt/slides/slide9.xml"
    slide2 = "ppt/slides/slide2.xml"
    layout = "ppt/slideLayouts/layout1.xml"
    master = "ppt/slideMasters/master1.xml"
    theme = "ppt/theme/theme1.xml"
    note = "ppt/notesSlides/notes1.xml"
    image = "ppt/media/image1.bin"
    comment = "ppt/comments/comment1.xml"
    slide_ids = '<p:sldId id="256" r:id="relation-first"/>'
    if second:
        slide_ids += '<p:sldId id="257" r:id="relation-second"/>'
    types = {
        main: PPT_CT + "presentation.main+xml", slide1: PPT_CT + "slide+xml",
        layout: PPT_CT + "slideLayout+xml", master: PPT_CT + "slideMaster+xml",
        theme: THEME_CT, image: "image/png",
    }
    docs = {
        main: root("presentation", '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rel-master"/></p:sldMasterIdLst>'
                   f'<p:sldIdLst>{slide_ids}</p:sldIdLst>'),
        slide1: root("sld", '<p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="1" name="'
                     + SENTINEL + '"/></p:nvSpPr><p:txBody><a:p><a:r><a:t>' + SENTINEL
                     + '</a:t></a:r></a:p></p:txBody></p:sp><p:pic><p:blipFill><a:blip r:embed="image"/></p:blipFill></p:pic>'
                     '</p:spTree></p:cSld><p:timing><p:spTgt spid="1"/></p:timing><p:transition/>'),
        layout: root("sldLayout", "<p:cSld/>"),
        master: root("sldMaster", "<p:cSld/>"),
        theme: f'<a:theme xmlns:a="{ans}" name="{SENTINEL}"/>',
    }
    relationships = {
        main: [relation("relation-first", "slide", slide1), relation("rel-master", "slideMaster", master)],
        slide1: [relation("layout", "slideLayout", layout), relation("image", "image", image)],
        layout: [relation("master", "slideMaster", master)],
        master: [relation("theme", "theme", theme), relation("layout-backlink", "slideLayout", layout)],
    }
    if second:
        types[slide2] = PPT_CT + "slide+xml"
        docs[slide2] = root("sld", "<p:cSld/>")
        relationships[main].append(relation("relation-second", "slide", slide2))
        relationships[slide2] = [relation("layout", "slideLayout", layout)]
    if notes:
        types[note] = PPT_CT + "notesSlide+xml"
        types[comment] = PPT_CT + "comments+xml"
        docs[note] = root("notes", "<p:cSld/>")
        relationships[slide1].extend([relation("notes", "notesSlide", note),
                                     relation("comment", "comments", comment)])
    return FakePackage(main, types, docs, relationships)


def codes(result):
    return [f["code"] for f in result["findings"]]


class WordProbeTests(unittest.TestCase):
    def test_minimal_word_counts_and_no_text(self):
        package = word(f"<w:p><w:r><w:t>{SENTINEL}</w:t></w:r></w:p><w:tbl/><w:sectPr/>")
        result = analyze_document(package, "word")
        self.assertEqual(result["status"], "observed")
        self.assertEqual(result["metadata"]["paragraphs_body"], 1)
        self.assertEqual(result["metadata"]["tables_body"], 1)
        self.assertEqual(result["metadata"]["section_markers"], 1)
        self.assertNotIn(SENTINEL, json.dumps(result))
        self.assertEqual(package.reads, [package.main_part])

    def test_strict_word_namespace(self):
        package = word()
        package.docs[package.main_part] = wroot("document", "<w:body><w:p/></w:body>", STRICT_W, STRICT_R)
        result = analyze_document(package, "word")
        self.assertEqual(result["status"], "observed")
        self.assertEqual(result["metadata"]["paragraphs_body"], 1)

    def test_wrong_root_and_missing_or_duplicate_body_are_blocked(self):
        for xml in (wroot("styles"), wroot("document"), wroot("document", "<w:body/><w:body/>"),
                    '<document xmlns="https://example.invalid/fake"><body/></document>'):
            with self.subTest(xml=xml):
                package = word()
                package.docs[package.main_part] = xml
                result = analyze_document(package, "word")
                self.assertEqual(result["status"], "blocked")
                self.assertIn("DOC-001", codes(result))

    def test_main_content_type_must_match_word(self):
        package = word()
        package.content_types[package.main_part] = PPT_CT + "presentation.main+xml"
        result = analyze_document(package, "word")
        self.assertEqual(result["status"], "blocked")
        self.assertEqual(package.reads, [])

    def test_valid_header_footer_styles_numbering_notes_and_settings(self):
        main = "word/document.xml"
        header, footer = "word/header1.xml", "word/footer1.xml"
        styles, numbering = "word/styles.xml", "word/numbering.xml"
        footnotes, endnotes, comments = "word/footnotes.xml", "word/endnotes.xml", "word/comments.xml"
        settings, image = "word/settings.xml", "word/media/image.png"
        body = (
            '<w:p><w:pPr><w:pStyle w:val="PrivateStyle"/><w:numPr><w:numId w:val="5"/></w:numPr></w:pPr>'
            '<w:r><w:footnoteReference w:id="2"/><w:endnoteReference w:id="3"/>'
            '<w:commentReference w:id="4"/></w:r></w:p>'
            '<w:sectPr><w:headerReference r:id="hidden-header-id"/>'
            '<w:footerReference r:id="hidden-footer-id"/></w:sectPr>'
        )
        rels = {main: [
            rel("hidden-header-id", "header", header), rel("hidden-footer-id", "footer", footer),
            rel("styles", "styles", styles), rel("num", "numbering", numbering),
            rel("fn", "footnotes", footnotes), rel("en", "endnotes", endnotes),
            rel("comment", "comments", comments), rel("setting", "settings", settings),
        ], header: [rel("img", "image", image)]}
        types = {
            header: WORD_CT + "header+xml", footer: WORD_CT + "footer+xml",
            styles: WORD_CT + "styles+xml", numbering: WORD_CT + "numbering+xml",
            footnotes: WORD_CT + "footnotes+xml", endnotes: WORD_CT + "endnotes+xml",
            comments: WORD_CT + "comments+xml", settings: WORD_CT + "settings+xml",
            image: "image/png",
        }
        docs = {
            header: wroot("hdr", '<w:p><w:drawing r:embed="img"/></w:p>'),
            footer: wroot("ftr", f"<w:p><w:r><w:t>{SENTINEL}</w:t></w:r></w:p>"),
            styles: wroot("styles", '<w:style w:styleId="PrivateStyle"/>'),
            numbering: wroot("numbering", '<w:abstractNum w:abstractNumId="7"/>'
                             '<w:num w:numId="5"><w:abstractNumId w:val="7"/></w:num>'),
            footnotes: wroot("footnotes", '<w:footnote w:id="2"/>'),
            endnotes: wroot("endnotes", '<w:endnote w:id="3"/>'),
            comments: wroot("comments", f'<w:comment w:id="4"><w:p><w:r><w:t>{SENTINEL}</w:t></w:r></w:p></w:comment>'),
            settings: wroot("settings", f'<w:documentProtection w:enforcement="1" w:hash="{SENTINEL}"/>'),
        }
        package = word(body, rels=rels, types=types, docs=docs)
        result = analyze_document(package, "word")
        self.assertEqual(result["status"], "observed")
        self.assertEqual(result["metadata"]["header_verified_references"], 1)
        self.assertEqual(result["metadata"]["footer_verified_references"], 1)
        self.assertEqual(result["metadata"]["footnotes_defined_ids"], 1)
        self.assertEqual(result["metadata"]["comments_defined_ids"], 1)
        self.assertEqual(result["metadata"]["numbering_instances"], 1)
        self.assertEqual(result["metadata"]["word_protection_markers"], 1)
        self.assertIn("DOC-005", codes(result))
        self.assertNotIn(image, package.reads)
        data = json.dumps(result)
        for sensitive in (SENTINEL, "PrivateStyle", "hidden-header-id", header, settings):
            self.assertNotIn(sensitive, data)

    def test_missing_header_relation_partial(self):
        package = word('<w:sectPr><w:headerReference r:id="missing"/></w:sectPr>')
        result = analyze_document(package, "word")
        self.assertEqual(result["status"], "partial")
        self.assertIn("DOC-001", codes(result))
        self.assertEqual(result["metadata"]["header_verified_references"], 0)

    def test_foreign_relation_suffix_does_not_count_as_header(self):
        main, target = "word/document.xml", "word/header1.xml"
        package = word(
            '<w:sectPr><w:headerReference r:id="hdr"/></w:sectPr>',
            types={target: WORD_CT + "header+xml"},
            docs={target: wroot("hdr")},
            rels={main: [rel("hdr", "header", target, base="https://example.invalid/foreign")]},
        )
        result = analyze_document(package, "word")
        self.assertEqual(result["status"], "partial")
        self.assertIn("DOC-001", codes(result))
        self.assertNotIn(target, package.reads)

    def test_external_or_wrong_content_type_header_is_not_read(self):
        main, target = "word/document.xml", "word/header1.xml"
        for relation, content_type in (
            (rel("hdr", "header", None, True), WORD_CT + "header+xml"),
            (rel("hdr", "header", target), WORD_CT + "footer+xml"),
        ):
            with self.subTest(relation=relation, content_type=content_type):
                package = word('<w:sectPr><w:headerReference r:id="hdr"/></w:sectPr>',
                               types={target: content_type}, docs={target: wroot("hdr")},
                               rels={main: [relation]})
                result = analyze_document(package, "word")
                self.assertEqual(result["status"], "partial")
                self.assertNotIn(target, package.reads)

    def test_dangling_known_rid_and_external_embed(self):
        main = "word/document.xml"
        package = word('<w:p><w:hyperlink r:id="missing"/><w:drawing r:embed="external"/></w:p>',
                       rels={main: [rel("external", "image", None, True)]})
        result = analyze_document(package, "word")
        self.assertEqual(result["status"], "partial")
        found = [f for f in result["findings"] if f["code"] == "DOC-004"]
        self.assertEqual(found[0]["evidence"]["count"], 2)

    def test_legal_external_hyperlink_not_treated_as_missing_internal(self):
        main = "word/document.xml"
        package = word('<w:p><w:hyperlink r:id="link"/></w:p>',
                       rels={main: [rel("link", "hyperlink", None, True)]})
        result = analyze_document(package, "word")
        self.assertEqual(result["status"], "observed")
        self.assertEqual(result["metadata"]["word_external_relationships"], 1)
        self.assertNotIn("DOC-004", codes(result))

    def test_unknown_markup_id_not_diagnosed_by_generic_known_rule(self):
        package = word('<ext:future xmlns:ext="https://example.invalid/extension" r:id="unknown"/>')
        result = analyze_document(package, "word")
        self.assertEqual(result["status"], "observed")
        self.assertNotIn("DOC-004", codes(result))

    def test_notes_reference_missing_definition(self):
        main, footnotes = "word/document.xml", "word/footnotes.xml"
        package = word('<w:p><w:r><w:footnoteReference w:id="99"/></w:r></w:p>',
                       types={footnotes: WORD_CT + "footnotes+xml"},
                       docs={footnotes: wroot("footnotes", '<w:footnote w:id="2"/><w:footnote w:id="2"/>')},
                       rels={main: [rel("notes", "footnotes", footnotes)]})
        result = analyze_document(package, "word")
        self.assertEqual(result["status"], "partial")
        self.assertIn("DOC-003", codes(result))

    def test_numbering_zero_and_style_missing_definition_advisory(self):
        package = word('<w:p><w:pPr><w:pStyle w:val="BuiltInExample"/>'
                       '<w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:p>')
        result = analyze_document(package, "word")
        self.assertEqual(result["status"], "observed")
        self.assertEqual(result["metadata"]["explicit_numbering_ids"], 0)
        self.assertIn("DOC-002", codes(result))
        self.assertTrue(all(f["severity"] == "warning" for f in result["findings"]))

    def test_bookmark_pair_warning_only(self):
        result = analyze_document(word('<w:p><w:bookmarkStart w:id="5" w:name="x"/></w:p>'), "word")
        self.assertEqual(result["status"], "observed")
        self.assertIn("DOC-003", codes(result))

    def test_malformed_or_budget_blocked_xml_redacts_exception(self):
        for failure in (ScanBlocked(SENTINEL, "PKG-003"), ET.ParseError(SENTINEL)):
            with self.subTest(failure=type(failure)):
                package = word()
                package.docs[package.main_part] = failure
                result = analyze_document(package, "word")
                self.assertEqual(result["status"], "blocked")
                self.assertNotIn(SENTINEL, json.dumps(result))


class PowerPointProbeTests(unittest.TestCase):
    def test_deck_order_from_slide_list_not_filename_and_opaque_media_not_read(self):
        package = deck()
        result = analyze_document(package, "powerpoint")
        self.assertEqual(result["status"], "observed")
        metadata = result["metadata"]
        self.assertEqual(metadata["slide_list_entries"], 2)
        self.assertEqual(metadata["verified_slide_parts"], 2)
        self.assertEqual(metadata["verified_layout_parts"], 1)
        self.assertEqual(metadata["verified_master_parts"], 1)
        self.assertEqual(metadata["verified_theme_parts"], 1)
        self.assertEqual(metadata["verified_notes_parts"], 1)
        self.assertEqual(metadata["slide_comment_relationships"], 1)
        self.assertEqual(metadata["slide_timing_markers"], 1)
        self.assertEqual(metadata["slide_transition_markers"], 1)
        self.assertLess(package.reads.index("ppt/slides/slide9.xml"),
                        package.reads.index("ppt/slides/slide2.xml"))
        self.assertEqual(package.reads.count("ppt/slideLayouts/layout1.xml"), 1)
        self.assertNotIn("ppt/media/image1.bin", package.reads)
        self.assertNotIn("ppt/comments/comment1.xml", package.reads)
        data = json.dumps(result)
        for hidden in (SENTINEL, "relation-first", "ppt/slides/slide9.xml"):
            self.assertNotIn(hidden, data)

    def test_strict_ppt_all_graph_relationships_valid(self):
        package = deck(strict=True)
        result = analyze_document(package, "powerpoint")
        self.assertEqual(result["status"], "observed")
        self.assertEqual(result["metadata"]["verified_slide_parts"], 2)

    def test_empty_presentation_without_optional_slide_list(self):
        main = "ppt/presentation.xml"
        package = FakePackage(main, {main: PPT_CT + "presentation.main+xml"},
                              {main: proot("presentation")})
        result = analyze_document(package, "powerpoint")
        self.assertEqual(result["status"], "observed")
        self.assertEqual(result["metadata"]["slide_list_entries"], 0)

    def test_wrong_main_root_is_blocked(self):
        package = deck()
        package.docs[package.main_part] = proot("sld")
        result = analyze_document(package, "powerpoint")
        self.assertEqual(result["status"], "blocked")
        self.assertIn("PPT-001", codes(result))

    def test_duplicate_slide_id_and_relationship_partial(self):
        package = deck()
        package.docs[package.main_part] = proot(
            "presentation",
            '<p:sldIdLst><p:sldId id="256" r:id="relation-first"/><p:sldId id="256" r:id="relation-first"/></p:sldIdLst>')
        result = analyze_document(package, "powerpoint")
        self.assertEqual(result["status"], "partial")
        self.assertIn("PPT-001", codes(result))
        self.assertEqual(result["metadata"]["verified_slide_parts"], 1)

    def test_wrong_type_and_foreign_suffix_slide_not_read(self):
        for base, kind in (("https://example.invalid/foreign", "slide"), (RN, "header")):
            package = deck(second=False)
            package.relationships[package.main_part][0]["type"] = base + "/" + kind
            result = analyze_document(package, "powerpoint")
            self.assertEqual(result["status"], "partial")
            self.assertIn("PPT-001", codes(result))
            self.assertNotIn("ppt/slides/slide9.xml", package.reads)

    def test_missing_layout_or_master_partial(self):
        for owner, kind in (("ppt/slides/slide9.xml", "slideLayout"),
                            ("ppt/slideLayouts/layout1.xml", "slideMaster")):
            with self.subTest(owner=owner, kind=kind):
                package = deck(second=False)
                package.relationships[owner] = [r for r in package.relationships[owner]
                                                if not r["type"].endswith("/" + kind)]
                result = analyze_document(package, "powerpoint")
                self.assertEqual(result["status"], "partial")
                self.assertIn("PPT-002", codes(result))

    def test_some_master_theme_not_verified_warning_not_corrupt(self):
        package = deck(second=False)
        package.relationships["ppt/slideMasters/master1.xml"] = [
            rel("layout-backlink", "slideLayout", "ppt/slideLayouts/layout1.xml")
        ]
        result = analyze_document(package, "powerpoint")
        self.assertEqual(result["status"], "observed")
        self.assertIn("PPT-002", codes(result))
        self.assertEqual(result["metadata"]["verified_theme_parts"], 0)

    def test_master_backlink_and_declared_master_scope(self):
        package = deck(second=False)
        package.relationships["ppt/slideMasters/master1.xml"] = [
            r for r in package.relationships["ppt/slideMasters/master1.xml"]
            if not r["type"].endswith("/slideLayout")
        ]
        result = analyze_document(package, "powerpoint")
        self.assertEqual(result["status"], "partial")
        self.assertIn("PPT-002", codes(result))
        package = deck(second=False)
        package.docs[package.main_part] = proot(
            "presentation", '<p:sldIdLst><p:sldId id="256" r:id="relation-first"/></p:sldIdLst>')
        result = analyze_document(package, "powerpoint")
        self.assertEqual(result["status"], "partial")
        self.assertIn("PPT-002", codes(result))

    def test_notes_external_and_missing_comment_target(self):
        package = deck(second=False)
        for relation in package.relationships["ppt/slides/slide9.xml"]:
            if relation["type"].endswith("/notesSlide"):
                relation["external"], relation["target"] = True, None
            if relation["type"].endswith("/comments"):
                relation["target"] = "not-present"
        result = analyze_document(package, "powerpoint")
        self.assertEqual(result["status"], "partial")
        self.assertIn("PPT-003", codes(result))
        self.assertNotIn("ppt/notesSlides/notes1.xml", package.reads)

    def test_bad_shape_ids_and_animation_targets_warning_only(self):
        package = deck(second=False)
        package.docs["ppt/slides/slide9.xml"] = proot(
            "sld", '<p:cSld><p:spTree><p:cNvPr id="1"/><p:cNvPr id="1"/></p:spTree></p:cSld>'
            '<p:timing><p:spTgt spid="7"/></p:timing>')
        result = analyze_document(package, "powerpoint")
        self.assertEqual(result["status"], "observed")
        self.assertIn("PPT-005", codes(result))
        self.assertTrue(all(f["severity"] == "warning" for f in result["findings"]))

    def test_presentation_protection_marker_only_no_attr_output(self):
        package = deck(second=False)
        package.docs[package.main_part] = proot(
            "presentation", '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rel-master"/></p:sldMasterIdLst>'
            '<p:sldIdLst><p:sldId id="256" r:id="relation-first"/></p:sldIdLst>'
            f'<p:modifyVerifier hashValue="{SENTINEL}"/>')
        result = analyze_document(package, "powerpoint")
        self.assertEqual(result["status"], "observed")
        self.assertIn("PPT-006", codes(result))
        self.assertEqual(result["metadata"]["presentation_protection_markers"], 1)
        self.assertNotIn(SENTINEL, json.dumps(result))

    def test_bad_xml_budget_redacted_status(self):
        package = deck(second=False)
        package.docs["ppt/slides/slide9.xml"] = ScanBlocked(SENTINEL, "PKG-003")
        result = analyze_document(package, "powerpoint")
        self.assertEqual(result["status"], "blocked")
        self.assertIn("PKG-003", codes(result))
        self.assertNotIn(SENTINEL, json.dumps(result))

    def test_unsupported_app_does_not_read(self):
        package = deck()
        result = analyze_document(package, "visio")
        self.assertEqual(result["status"], "unsupported")
        self.assertEqual(package.reads, [])


class InMemoryIntegrationTest(unittest.TestCase):
    def test_shared_package_model_minimal_word(self):
        # In-memory ZIP, synthetic XML only. No filesystem or Office launch.
        from package_scan import Package
        entries = {
            "[Content_Types].xml": (
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                f'<Override PartName="/word/document.xml" ContentType="{WORD_CT}document.main+xml"/>'
                '</Types>'
            ),
            "_rels/.rels": (
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rId1" Type="{RN}/officeDocument" Target="word/document.xml"/>'
                '</Relationships>'
            ),
            "word/document.xml": wroot("document", "<w:body><w:p/></w:body>"),
        }
        stream = io.BytesIO()
        with zipfile.ZipFile(stream, "w", zipfile.ZIP_STORED) as z:
            for name, value in entries.items():
                z.writestr(name, value)
        stream.seek(0)
        with zipfile.ZipFile(stream, "r") as z:
            package = Package(z, Limits(), len(entries))
            result = analyze_document(package, "word")
        self.assertEqual(result["status"], "observed")
        self.assertEqual(result["metadata"]["paragraphs_body"], 1)


if __name__ == "__main__":
    unittest.main()
