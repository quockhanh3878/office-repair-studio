"""Read-only WordprocessingML and PresentationML structural diagnostics.

Consumes only the bounded package model provided by package_scan. It does not
open files, dereference links, inspect media bytes, emit document text, execute
Office, compute formulae, or repair anything. The selected graph and counts
are not schema validation, native validation, recovery, or a security scan.
"""
from __future__ import annotations

from collections import Counter
from typing import Any
from xml.etree import ElementTree as ET

from common import ScanBlocked, finding


W = frozenset((
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "http://purl.oclc.org/ooxml/wordprocessingml/main",
))
P = frozenset((
    "http://schemas.openxmlformats.org/presentationml/2006/main",
    "http://purl.oclc.org/ooxml/presentationml/main",
))
A = frozenset((
    "http://schemas.openxmlformats.org/drawingml/2006/main",
    "http://purl.oclc.org/ooxml/drawingml/main",
))
R = frozenset((
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "http://purl.oclc.org/ooxml/officeDocument/relationships",
))
REL_MARKUP = W | P | A | frozenset((
    "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "http://purl.oclc.org/ooxml/drawingml/picture",
    "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing",
    "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "http://purl.oclc.org/ooxml/drawingml/chart",
    "http://schemas.openxmlformats.org/drawingml/2006/diagram",
    "http://purl.oclc.org/ooxml/drawingml/diagram",
))
WORD_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml."
PPT_CT = "application/vnd.openxmlformats-officedocument.presentationml."
THEME_CT = "application/vnd.openxmlformats-officedocument.theme+xml"
WORD_MAIN_CT = frozenset((
    WORD_CT + "document.main+xml", WORD_CT + "template.main+xml",
    "application/vnd.ms-word.document.macroenabled.main+xml",
    "application/vnd.ms-word.template.macroenabledtemplate.main+xml",
))
PPT_MAIN_CT = frozenset((
    PPT_CT + "presentation.main+xml", PPT_CT + "template.main+xml",
    PPT_CT + "slideshow.main+xml",
    "application/vnd.ms-powerpoint.presentation.macroenabled.main+xml",
    "application/vnd.ms-powerpoint.template.macroenabled.main+xml",
    "application/vnd.ms-powerpoint.slideshow.macroenabled.main+xml",
    "application/vnd.ms-powerpoint.addin.macroenabled.main+xml",
))
LIMITATIONS = [
    "Static counts and selected relationship checks only; not complete OOXML schema validation.",
    "No text, media, linked content or credentials are returned in findings. No external targets are accessed.",
    "No Office native opening, layout/rendering, media decoding, macro execution, signature verification or repair.",
]
NEXT = "Kiểm tra bản sao được cấp quyền trong phiên Office tin cậy; không tự sửa hoặc xóa dữ liệu."
REVIEW = "Kiểm tra thủ công trên bản sao nếu cần; đây không phải kết luận hỏng dữ liệu."
PROTECTION = "Giữ nguyên bảo vệ và file gốc; không bỏ bảo vệ hoặc thay đổi Trust Center."


def _qname(value: Any) -> tuple[str, str]:
    if type(value) is str and value.startswith("{") and "}" in value:
        space, name = value[1:].split("}", 1)
        return space, name
    return "", value if type(value) is str else ""


def _is(node: ET.Element, ns: frozenset[str], name: str) -> bool:
    space, local = _qname(node.tag)
    return space in ns and local == name


def _iter(root: ET.Element, ns: frozenset[str], name: str):
    return (n for n in root.iter() if _is(n, ns, name))


def _direct(root: ET.Element, ns: frozenset[str], name: str):
    return (n for n in root if _is(n, ns, name))


def _attr(node: ET.Element, ns: frozenset[str], name: str) -> str | None:
    # If both strict and transitional attributes are present and disagree,
    # treat the reference as unresolvable rather than selecting arbitrarily.
    values = [node.get("{" + space + "}" + name) for space in ns]
    present = [v for v in values if v is not None]
    return present[0] if len(present) == 1 else None


def _relation_kind(rel: dict, kind: str) -> bool:
    return any(rel["type"] == base + "/" + kind for base in R)


def _mime(package, name: str) -> str:
    value = package.content_types.get(name)
    return value.lower() if type(value) is str else ""


class _Probe:
    def __init__(self, package, app: str):
        self.package = package
        self.app = app
        self.metadata: dict[str, int | bool] = {}
        self.issues: dict[tuple[str, str, str, str], int] = {}
        self.partial = False
        self.blocked = False
        self.roots: dict[str, ET.Element] = {}
        # Relationships indexed internally per owner: bounded by package parser;
        # no ID, target, raw attribute or arbitrary part name is emitted.
        self.rindex: dict[str, dict[str, list[dict]]] = {}

    def note(self, code, severity, message, count=1, *, partial=False,
             recommendation=NEXT):
        if count <= 0:
            return
        key = (code, severity, message, recommendation)
        self.issues[key] = self.issues.get(key, 0) + count
        if partial:
            self.partial = True

    def fail(self, code, message):
        self.note(code, "high", message, partial=True)
        self.blocked = True

    def relations(self, owner: str) -> list[dict]:
        return self.package.relationships.get(owner, [])

    def index(self, owner: str) -> dict[str, list[dict]]:
        if owner not in self.rindex:
            result: dict[str, list[dict]] = {}
            for rel in self.relations(owner):
                result.setdefault(rel["id"], []).append(rel)
            self.rindex[owner] = result
        return self.rindex[owner]

    def _internal_target(self, rel: dict, ct: str | None = None) -> str | None:
        target = rel["target"]
        if rel["external"] or type(target) is not str or target not in self.package.names:
            return None
        if ct is not None and _mime(self.package, target) != ct.lower():
            return None
        return target

    def explicit(self, owner: str, rid: str | None, kind: str, ct: str,
                 code: str) -> str | None:
        matches = self.index(owner).get(rid or "", [])
        if len(matches) != 1 or not _relation_kind(matches[0], kind):
            self.note(code, "high", "Thiếu hoặc không nhất quán quan hệ nội bộ đã tham chiếu.",
                      partial=True)
            return None
        target = self._internal_target(matches[0], ct)
        if target is None:
            self.note(code, "high", "Đích quan hệ nội bộ không có hoặc sai loại phần tài liệu.",
                      partial=True)
        return target

    def implicit(self, owner: str, kind: str, ct: str, code: str, *,
                 required: bool = False) -> str | None:
        matches = [r for r in self.relations(owner) if _relation_kind(r, kind)]
        if not matches and not required:
            return None
        if len(matches) != 1:
            self.note(code, "high",
                      "Thiếu hoặc có nhiều quan hệ nội bộ nơi dự kiến một đích duy nhất.",
                      partial=True)
            return None
        target = self._internal_target(matches[0], ct)
        if target is None:
            self.note(code, "high", "Đích quan hệ nội bộ không có hoặc sai loại phần tài liệu.",
                      partial=True)
        return target

    def load(self, name: str, ns: frozenset[str], local: str, code: str,
             *, required_main=False) -> ET.Element | None:
        if name not in self.roots:
            self.roots[name] = self.package.xml(name)
        root = self.roots[name]
        if not _is(root, ns, local):
            self.note(code, "high", "Không khớp phần tử gốc của phần tài liệu dự kiến.",
                      partial=True)
            if required_main:
                self.blocked = True
            return None
        return root

    def generic_refs(self, owner: str, root: ET.Element, code: str,
                     skip_tags: frozenset[str] = frozenset()) -> None:
        # Limit semantic inspection to familiar qualified markup. Unknown
        # extension/MC markup is not deemed corrupt merely for being unknown.
        indexed = self.index(owner)
        bad = 0
        for node in root.iter():
            space, local = _qname(node.tag)
            if space not in REL_MARKUP or local in skip_tags:
                continue
            for key, rid in node.attrib.items():
                attr_ns, attr_name = _qname(key)
                if attr_ns not in R or attr_name not in ("id", "embed", "link"):
                    continue
                matches = indexed.get(rid, [])
                if not rid or len(matches) != 1:
                    bad += 1
                    continue
                rel = matches[0]
                if rel["external"]:
                    # Hyperlinks/linked media may legitimately be external.
                    # Embedded references, however, require a part.
                    if attr_name == "embed":
                        bad += 1
                elif self._internal_target(rel) is None:
                    bad += 1
        self.note(code, "high",
                  "Tham chiếu quan hệ của markup đã biết không có đích hợp lệ.",
                  bad, partial=True)

    def relationship_counts(self, owner: str, prefix: str) -> None:
        media_kinds = ("image", "audio", "video", "media", "chart", "oleObject", "package")
        rels = self.relations(owner)
        self.metadata[prefix + "_external_relationships"] = (
            self.metadata.get(prefix + "_external_relationships", 0)
            + sum(1 for r in rels if r["external"])
        )
        self.metadata[prefix + "_media_object_relationships"] = (
            self.metadata.get(prefix + "_media_object_relationships", 0)
            + sum(1 for r in rels if any(_relation_kind(r, kind) for kind in media_kinds))
        )

    def finish(self, status: str | None = None) -> dict:
        if status is None:
            status = "blocked" if self.blocked else ("partial" if self.partial else "observed")
        findings = [
            finding(code, severity, message, recommendation, {"count": count})
            for (code, severity, message, recommendation), count in self.issues.items()
        ]
        return {
            "findings": findings,
            "metadata": dict(self.metadata),
            "status": status,
            "limitations": list(LIMITATIONS),
        }


def _ids(root: ET.Element, ns: frozenset[str], item: str, attr: str) -> tuple[set[str], int]:
    counts: Counter[str] = Counter()
    bad = 0
    for node in _direct(root, ns, item):
        value = _attr(node, ns, attr)
        if value is None or value == "":
            bad += 1
        else:
            counts[value] += 1
    bad += sum(n - 1 for n in counts.values() if n > 1)
    return set(counts), bad


def _word_ref_values(roots: list[ET.Element], tags: tuple[str, ...], attr: str):
    values: set[str] = set()
    missing = 0
    for root in roots:
        for tag in tags:
            for node in _iter(root, W, tag):
                value = _attr(node, W, attr)
                if value is None or value == "":
                    missing += 1
                else:
                    values.add(value)
    return values, missing


def _word_notes_comments(probe: _Probe, main: str, stories: list[ET.Element]) -> None:
    for relation, item, tags in (
        ("footnotes", "footnote", ("footnoteReference",)),
        ("endnotes", "endnote", ("endnoteReference",)),
        ("comments", "comment", ("commentReference", "commentRangeStart", "commentRangeEnd")),
    ):
        refs, malformed = _word_ref_values(stories, tags, "id")
        probe.metadata[relation + "_referenced_ids"] = len(refs)
        probe.note("DOC-003", "high", "Tham chiếu ghi chú hoặc bình luận thiếu ID.",
                   malformed, partial=True)
        if not refs:
            continue
        target = probe.implicit(main, relation, WORD_CT + relation + "+xml", "DOC-003",
                                required=True)
        if target is None:
            continue
        root = probe.load(target, W, relation, "DOC-003")
        if root is None:
            continue
        defined, bad = _ids(root, W, item, "id")
        probe.metadata[relation + "_defined_ids"] = len(defined)
        probe.note("DOC-003", "high", "Phần ghi chú hoặc bình luận có ID thiếu hoặc trùng.",
                   bad, partial=True)
        probe.note("DOC-003", "high", "ID ghi chú hoặc bình luận được tham chiếu không có định nghĩa.",
                   len(refs - defined), partial=True)
        probe.generic_refs(target, root, "DOC-004")
        probe.relationship_counts(target, "word")


def _word_style_numbering(probe: _Probe, main: str, stories: list[ET.Element]) -> None:
    style_refs, malformed_style = _word_ref_values(stories, ("pStyle", "rStyle", "tblStyle"), "val")
    probe.metadata["explicit_style_ids"] = len(style_refs)
    probe.note("DOC-002", "warning", "Tham chiếu kiểu định dạng thiếu giá trị rõ ràng.",
               malformed_style, recommendation=REVIEW)
    # The lack of a styles part/definition may be valid for built-in or
    # application-provided styles. Never infer lost formatting from absence alone.
    style_target = probe.implicit(main, "styles", WORD_CT + "styles+xml", "DOC-002")
    if style_target is not None:
        root = probe.load(style_target, W, "styles", "DOC-002")
        if root is not None:
            defined, bad = _ids(root, W, "style", "styleId")
            probe.metadata["defined_styles"] = len(defined)
            probe.note("DOC-002", "warning", "ID kiểu định dạng thiếu hoặc trùng trong định nghĩa.",
                       bad, recommendation=REVIEW)
            probe.note("DOC-002", "warning",
                       "Một số kiểu định dạng tham chiếu không có định nghĩa rõ trong phần styles; có thể là kiểu tích hợp.",
                       len(style_refs - defined), recommendation=REVIEW)
    elif style_refs:
        probe.note("DOC-002", "warning",
                   "Có tham chiếu kiểu định dạng nhưng chưa xác minh được phần styles; có thể là kiểu mặc định.",
                   len(style_refs), recommendation=REVIEW)

    nums, malformed_num = _word_ref_values(stories, ("numId",), "val")
    nums.discard("0")  # explicit removal/no numbering
    probe.metadata["explicit_numbering_ids"] = len(nums)
    probe.note("DOC-002", "warning", "Tham chiếu đánh số thiếu ID.",
               malformed_num, recommendation=REVIEW)
    target = probe.implicit(main, "numbering", WORD_CT + "numbering+xml", "DOC-002")
    if target is None:
        if nums:
            probe.note("DOC-002", "warning", "Có đánh số rõ nhưng chưa xác minh được phần numbering.",
                       len(nums), recommendation=REVIEW)
        return
    root = probe.load(target, W, "numbering", "DOC-002")
    if root is None:
        return
    defined, bad = _ids(root, W, "num", "numId")
    abstracts, abstract_bad = _ids(root, W, "abstractNum", "abstractNumId")
    absent_abstract = 0
    for node in _direct(root, W, "num"):
        values = list(_direct(node, W, "abstractNumId"))
        if len(values) != 1 or _attr(values[0], W, "val") not in abstracts:
            absent_abstract += 1
    probe.metadata["numbering_instances"] = len(defined)
    probe.note("DOC-002", "warning", "Định nghĩa đánh số thiếu, trùng hoặc không nối được abstract numbering.",
               bad + abstract_bad + absent_abstract, recommendation=REVIEW)
    probe.note("DOC-002", "warning", "ID đánh số tham chiếu không có định nghĩa rõ trong numbering.",
               len(nums - defined), recommendation=REVIEW)


def _bookmarks(probe: _Probe, stories: list[ET.Element]) -> None:
    unmatched = 0
    for root in stories:
        start: Counter[str] = Counter()
        end: Counter[str] = Counter()
        for tag, counts in (("bookmarkStart", start), ("bookmarkEnd", end)):
            for node in _iter(root, W, tag):
                value = _attr(node, W, "id")
                if value is None or value == "":
                    unmatched += 1
                else:
                    counts[value] += 1
        unmatched += sum(abs(start[v] - end[v]) for v in start.keys() | end.keys())
    probe.note("DOC-003", "warning", "Cặp ID bookmark trong một story chưa khớp.",
               unmatched, recommendation=REVIEW)


def _analyze_word(probe: _Probe) -> None:
    package = probe.package
    main = package.main_part
    if type(main) is not str or main not in package.names or _mime(package, main) not in WORD_MAIN_CT:
        probe.fail("DOC-001", "Không xác minh được phần tài liệu Word chính.")
        return
    root = probe.load(main, W, "document", "DOC-001", required_main=True)
    if root is None:
        return
    bodies = list(_direct(root, W, "body"))
    if len(bodies) != 1:
        probe.fail("DOC-001", "Phần Word chính không có đúng một body.")
        return
    body = bodies[0]
    probe.metadata["paragraphs_body"] = sum(1 for _ in _iter(body, W, "p"))
    probe.metadata["tables_body"] = sum(1 for _ in _iter(body, W, "tbl"))
    probe.metadata["section_markers"] = sum(1 for _ in _iter(body, W, "sectPr"))
    probe.metadata["drawing_markers_body"] = sum(1 for _ in _iter(body, W, "drawing"))
    probe.metadata["revision_markers_body"] = sum(
        1 for tag in ("ins", "del", "moveFrom", "moveTo") for _ in _iter(body, W, tag)
    )
    probe.generic_refs(main, root, "DOC-004", frozenset(("headerReference", "footerReference")))
    probe.relationship_counts(main, "word")

    stories = [root]
    story_parts: set[str] = {main}
    for relation, tag, expected_root in (
        ("header", "headerReference", "hdr"), ("footer", "footerReference", "ftr")
    ):
        referenced = 0
        verified = 0
        for node in _iter(body, W, tag):
            referenced += 1
            target = probe.explicit(main, _attr(node, R, "id"), relation,
                                    WORD_CT + relation + "+xml", "DOC-001")
            if target is None:
                continue
            story = probe.load(target, W, expected_root, "DOC-001")
            if story is None:
                continue
            verified += 1
            if target not in story_parts:
                story_parts.add(target)
                stories.append(story)
                probe.generic_refs(target, story, "DOC-004")
                probe.relationship_counts(target, "word")
        probe.metadata[relation + "_references"] = referenced
        probe.metadata[relation + "_verified_references"] = verified
    _word_notes_comments(probe, main, stories)
    _word_style_numbering(probe, main, stories)
    _bookmarks(probe, stories)

    settings = probe.implicit(main, "settings", WORD_CT + "settings+xml", "DOC-005")
    if settings is not None:
        settings_root = probe.load(settings, W, "settings", "DOC-005")
        if settings_root is not None:
            markers = sum(1 for tag in ("documentProtection", "writeProtection")
                          for _ in _iter(settings_root, W, tag))
            probe.metadata["word_protection_markers"] = markers
            probe.note("DOC-005", "info",
                       "Có dấu hiệu hạn chế chỉnh sửa hoặc ghi; chỉ báo sự hiện diện, không xác minh bảo vệ.",
                       markers, recommendation=PROTECTION)
            probe.generic_refs(settings, settings_root, "DOC-004")
            probe.relationship_counts(settings, "word")


def _slide_shape_counts(probe: _Probe, root: ET.Element) -> None:
    ids: Counter[str] = Counter()
    missing_ids = 0
    # cNvPr is the non-visual drawing-properties element for common shapes.
    for node in _iter(root, P, "cNvPr"):
        value = node.get("id")
        if value is None or value == "":
            missing_ids += 1
        else:
            ids[value] += 1
    duplicate = sum(n - 1 for n in ids.values() if n > 1)
    probe.metadata["slide_shape_property_markers"] = (
        probe.metadata.get("slide_shape_property_markers", 0) + sum(ids.values()) + missing_ids
    )
    probe.note("PPT-005", "warning", "Có ID thuộc tính hình vẽ thiếu hoặc trùng trong slide.",
               missing_ids + duplicate, recommendation=REVIEW)
    timing = sum(1 for _ in _iter(root, P, "timing"))
    transition = sum(1 for _ in _iter(root, P, "transition"))
    probe.metadata["slide_timing_markers"] = probe.metadata.get("slide_timing_markers", 0) + timing
    probe.metadata["slide_transition_markers"] = (
        probe.metadata.get("slide_transition_markers", 0) + transition
    )
    unmatched = 0
    for node in _iter(root, P, "spTgt"):
        value = node.get("spid")
        if value is None or value not in ids:
            unmatched += 1
    probe.note("PPT-005", "warning",
               "Đích hình vẽ trong timing chưa khớp ID trên slide; chưa xác minh được hiệu ứng.",
               unmatched, recommendation=REVIEW)


def _slide_numeric_id(value):
    # ST_SlideId positive bounded profile: 256 <= id < 2**31.
    # Microsoft protocol CT_SlideEntry and ISO 29500-1 ST_SlideId.
    if type(value) is not str or not value.isascii() or not value.isdecimal():return None
    sig=value.lstrip("0")
    if not sig or len(sig)>10:return None
    n=int(sig)
    return n if 256<=n<2147483648 else None

def _analyze_ppt(probe: _Probe) -> None:
    package = probe.package
    main = package.main_part
    if type(main) is not str or main not in package.names or _mime(package, main) not in PPT_MAIN_CT:
        probe.fail("PPT-001", "Không xác minh được phần trình chiếu chính.")
        return
    root = probe.load(main, P, "presentation", "PPT-001", required_main=True)
    if root is None:
        return
    lists = list(_direct(root, P, "sldIdLst"))
    if len(lists) > 1:
        probe.fail("PPT-001", "Có nhiều danh sách slide chính; không chọn thứ tự tùy ý.")
        return
    entries = list(_direct(lists[0], P, "sldId")) if lists else []
    probe.metadata["slide_list_entries"] = len(entries)
    rel_ids = Counter(_attr(entry, R, "id") for entry in entries)
    slide_ids = Counter(_slide_numeric_id(entry.get("id")) for entry in entries)
    bad_ids = slide_ids.get(None,0)
    bad_ids += sum(count - 1 for value, count in slide_ids.items()
                   if value is not None and count > 1)
    duplicate_rels = sum(count - 1 for value, count in rel_ids.items()
                         if value is not None and count > 1)
    probe.note("PPT-001", "high", "Danh sách slide có ID thiếu, sai kiểu hoặc trùng.",
               bad_ids + duplicate_rels, partial=True)
    # A valid empty presentation can lack sldIdLst. Unlisted relationships are
    # not proof of corruption; data is not removed.
    slide_relations = [r for r in probe.relations(main) if _relation_kind(r, "slide")]
    if not entries and slide_relations:
        probe.note("PPT-001", "warning",
                   "Không có slide liệt kê nhưng có quan hệ slide; có thể còn phần không dùng.",
                   len(slide_relations), recommendation=REVIEW)
    probe.generic_refs(main, root, "PPT-004", frozenset(("sldId", "sldMasterId")))
    probe.relationship_counts(main, "ppt")

    master_ids = []
    for master_list in _direct(root, P, "sldMasterIdLst"):
        master_ids.extend(_direct(master_list, P, "sldMasterId"))
    declared_masters: set[str] = set()
    for entry in master_ids:
        # Check explicit master-list targets but do not traverse unused
        # layouts/masters from this list solely because they exist.
        declared = probe.explicit(main, _attr(entry, R, "id"), "slideMaster",
                                  PPT_CT + "slideMaster+xml", "PPT-002")
        if declared is not None:
            declared_masters.add(declared)
    probe.metadata["presentation_master_entries"] = len(master_ids)

    slides: set[str] = set()
    layouts: set[str] = set()
    masters: set[str] = set()
    themes: set[str] = set()
    notes_parts: set[str] = set()
    verified_slide_entries = 0
    for entry in entries:
        target = probe.explicit(main, _attr(entry, R, "id"), "slide",
                                PPT_CT + "slide+xml", "PPT-001")
        if target is None:
            continue
        if target in slides:
            probe.note("PPT-001", "warning",
                       "Nhiều mục danh sách trỏ cùng phần slide; không đổi thứ tự.",
                       recommendation=REVIEW)
            continue
        slide = probe.load(target, P, "sld", "PPT-001")
        if slide is None:
            continue
        if len(list(_direct(slide, P, "cSld"))) != 1:
            probe.note("PPT-001", "high", "Slide không có đúng một phần nội dung chung.", partial=True)
        slides.add(target)
        verified_slide_entries += 1
        probe.generic_refs(target, slide, "PPT-004")
        probe.relationship_counts(target, "ppt")
        _slide_shape_counts(probe, slide)

        # A slide can have a layout; if none is observed, preview/layout
        # coverage is explicitly partial rather than asserting corruption.
        # Where a layout relation exists, its target/type must be valid.
        layout_rel_count = sum(1 for r in probe.relations(target) if _relation_kind(r, "slideLayout"))
        if not layout_rel_count:
            probe.note("PPT-002", "warning",
                       "Không thấy quan hệ layout của slide; chưa xác minh được chuỗi layout/master.",
                       partial=True, recommendation=REVIEW)
        layout_target = probe.implicit(target, "slideLayout", PPT_CT + "slideLayout+xml", "PPT-002")
        if layout_target is not None and layout_target not in layouts:
            layout = probe.load(layout_target, P, "sldLayout", "PPT-002")
            if layout is not None:
                layouts.add(layout_target)
                probe.generic_refs(layout_target, layout, "PPT-004")
                probe.relationship_counts(layout_target, "ppt")
                master_target = probe.implicit(layout_target, "slideMaster", PPT_CT + "slideMaster+xml",
                                               "PPT-002", required=True)
                if master_target is not None:
                    if master_target not in declared_masters:
                        probe.note("PPT-002", "high",
                                   "Master của layout không nằm trong danh sách master đã xác minh của trình chiếu.",
                                   partial=True)
                    # The same layout must be an explicit target of its Slide
                    # Master relationships. Do not guess a target by file name.
                    backlinks = [r for r in probe.relations(master_target)
                                 if _relation_kind(r, "slideLayout")
                                 and probe._internal_target(r, PPT_CT + "slideLayout+xml") == layout_target]
                    if len(backlinks) != 1:
                        probe.note("PPT-002", "high",
                                   "Không xác minh được quan hệ đối ứng từ master tới layout.",
                                   partial=True)
                if master_target is not None and master_target not in masters:
                    master = probe.load(master_target, P, "sldMaster", "PPT-002")
                    if master is not None:
                        masters.add(master_target)
                        probe.generic_refs(master_target, master, "PPT-004")
                        probe.relationship_counts(master_target, "ppt")
                        # Some compatibility variants may not provide an
                        # explicit theme here; presence is checked, absence is
                        # only noted for manual review, not a hard failure.
                        theme_target = probe.implicit(master_target, "theme", THEME_CT, "PPT-002")
                        if theme_target is not None and theme_target not in themes:
                            theme = probe.load(theme_target, A, "theme", "PPT-002")
                            if theme is not None:
                                themes.add(theme_target)
                        elif theme_target is None:
                            probe.note("PPT-002", "warning",
                                       "Chưa xác minh được theme liên kết master; cần kiểm tra hiển thị.",
                                       recommendation=REVIEW)

        notes_target = probe.implicit(target, "notesSlide", PPT_CT + "notesSlide+xml", "PPT-003")
        if notes_target is not None and notes_target not in notes_parts:
            notes = probe.load(notes_target, P, "notes", "PPT-003")
            if notes is not None:
                notes_parts.add(notes_target)
                probe.generic_refs(notes_target, notes, "PPT-004")
                probe.relationship_counts(notes_target, "ppt")
        # Comments can vary by Office version; inspect relationship presence
        # and target existence only, never parse or output comment text.
        comment_rels = [r for r in probe.relations(target)
                        if _relation_kind(r, "comments") or _relation_kind(r, "comment")]
        probe.metadata["slide_comment_relationships"] = (
            probe.metadata.get("slide_comment_relationships", 0) + len(comment_rels)
        )
        probe.note("PPT-003", "high", "Quan hệ bình luận slide không có đích nội bộ hợp lệ.",
                   sum(1 for r in comment_rels if probe._internal_target(r) is None),
                   partial=True)

    probe.metadata["verified_slide_parts"] = len(slides)
    probe.metadata["verified_slide_list_entries"] = verified_slide_entries
    probe.metadata["verified_layout_parts"] = len(layouts)
    probe.metadata["verified_master_parts"] = len(masters)
    probe.metadata["verified_theme_parts"] = len(themes)
    probe.metadata["verified_notes_parts"] = len(notes_parts)
    markers = sum(1 for _ in _iter(root, P, "modifyVerifier"))
    probe.metadata["presentation_protection_markers"] = markers
    probe.note("PPT-006", "info",
               "Có dấu hiệu hạn chế thay đổi trình chiếu; chỉ báo sự hiện diện, không xác minh bảo vệ.",
               markers, recommendation=PROTECTION)


def analyze_document(package: Any, app: str) -> dict:
    """Inspect selected Word/PPT graph using an already-safe Package model.

    Shared reader owns ZIP/URI/XML security and resource budgets. On its
    ScanBlocked exception, emit a constant message, never exception text.
    No file access or extra package extraction is performed here.
    """
    code = "PPT-001" if app == "powerpoint" else "DOC-001"
    probe = _Probe(package, app)
    if app not in ("word", "powerpoint"):
        probe.note("DOC-000", "info", "Định dạng này chưa có kiểm tra nội dung chuyên biệt.",
                   recommendation=REVIEW)
        return probe.finish("unsupported")
    try:
        if app == "word":
            _analyze_word(probe)
        else:
            _analyze_ppt(probe)
    except ScanBlocked as error:
        safe_code = error.code if error.code in {"PKG-001", "PKG-002", "PKG-003", "PKG-004", "PKG-005", "PKG-006", "PKG-007", "PKG-008", "PKG-010", "PKG-012"} else code
        probe.fail(safe_code, "Dừng kiểm tra cấu trúc vì phần XML không đọc được, không an toàn hoặc vượt giới hạn.")
    except (ET.ParseError, TypeError, AttributeError, KeyError, ValueError):
        # Malformed or budget-limited requested structural part, or invalid
        # model data. Details might contain sensitive user content: never echo.
        probe.fail(code, "Dừng kiểm tra cấu trúc vì phần XML không đọc được, không an toàn hoặc vượt giới hạn.")
    return probe.finish()
