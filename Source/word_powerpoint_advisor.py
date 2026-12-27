"""Additional bounded static Word/PPT probes for Office Repair Studio v0.3.

Only consumes the already-validated package model; no filesystem, ZIP reads,
Office COM, rendering, external access, evaluation, extraction or mutation.
Messages/evidence contain fixed rule descriptions, enum tags and counts only.
"""
from __future__ import annotations

from collections import Counter
import re
from xml.etree import ElementTree as ET

from common import ScanBlocked, finding
from document_scan import (
    W, P, A, R, WORD_CT, PPT_CT, WORD_MAIN_CT, PPT_MAIN_CT,
)

C = frozenset((
    "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "http://purl.oclc.org/ooxml/drawingml/chart",
))
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
MAX_LOG_BYTES = 256 * 1024
REVISION_TAGS = frozenset("{"+ns+"}"+tag for ns in W for tag in
    ("ins","del","moveFrom","moveTo","cellMerge","cellIns","cellDel","sectPrChange",
     "trPrChange","tcPrChange","tblPrChange","tblGridChange"))
AMBIGUOUS_TAGS = REVISION_TAGS | {"{"+MC+"}AlternateContent"}
ADVICE = ("Giữ nguyên file gốc, đối chiếu bản sao tin cậy với bản tốt trước đó; "
          "không tự thay ID, xóa phần hay sửa định dạng theo phỏng đoán.")
LAYOUT_ADVICE = ("Kiểm tra bố cục trên bản sao trong Office tin cậy, đối chiếu PDF/ảnh đúng trước đó; "
                 "không tự chỉnh kích thước hoặc ép căn lề.")
MEDIA_ADVICE = ("Đối chiếu nguồn hình/biểu đồ được phép; kiểm tra bản sao trong Office tin cậy. "
                "Không mở đối tượng nhúng, không theo liên kết ngoài và không thay nội dung tự động.")
LIMITATIONS = [
    "WP3 chỉ bổ sung các luật cấu trúc chọn lọc, không xác thực đầy đủ lược đồ OOXML hay nội dung.",
    "Không chứng minh hiển thị, font, chất lượng hình, trình chiếu, dữ liệu biểu đồ, âm/video, OLE hoặc khả năng khôi phục.",
    "Chỉ duyệt các phần đã được Package kiểm tra ngân sách XML/ZIP; không đọc byte hình, chạy trường, macro hoặc tải đích ngoài.",
    "Bỏ qua các vùng có nhánh AlternateContent, lịch sử sửa đổi hoặc mô hình bảng phức tạp khi không thể diễn giải chắc chắn; cần kiểm tra native.",
]
RECOVERY_WORD = "https://support.microsoft.com/en-us/word/recover-your-word-files-and-documents"
RECOVERY_PPT = "https://support.microsoft.com/en-us/powerpoint/recover-your-powerpoint-files"
RECOVERY_COMMON = "https://support.microsoft.com/en-us/office/collab-files/recover-your-microsoft-365-files"
D = "https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml."
RULES = {
    "DOC-006": ("word", "detect", "Trường phức hợp thiếu cặp điều khiển",
                ["Mục lục không hiện", "trường hoặc kết quả trường mất"],
                [D+"wordprocessing.fieldchar"],
                "Đếm begin/separate/end theo story rõ; không đọc hoặc chạy field code."),
    "DOC-007": ("word", "detect", "Vòng lặp basedOn của kiểu định dạng",
                ["Kiểu định dạng phụ thuộc vòng", "bố cục style không nhất quán"],
                ["https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/2c24fcd8-38fb-467d-b9d1-fd2654e5fea6",
                 D+"wordprocessing.basedon"],
                "Vòng lặp thực sự giữa style ID được định nghĩa duy nhất, không coi style tích hợp thiếu là lỗi."),
    "DOC-008": ("word", "advisory", "Kích thước trang và lề ngang không phù hợp",
                ["Nội dung tràn trang", "kích thước trang bất thường"],
                [D+"wordprocessing.pagesize", D+"wordprocessing.pagemargin"],
                "Chỉ số nguyên dương/không âm rõ ràng theo cùng đơn vị twip; không suy gutter, đơn vị vật lý, lề âm hay vùng in."),
    "DOC-009": ("word", "detect", "Ghép dọc ô bảng thiếu chuỗi cùng cột",
                ["Bảng lệch", "ô ghép mất"],
                [D+"wordprocessing.verticalmerge", D+"wordprocessing.gridbefore", D+"wordprocessing.gridspan"],
                "Bảng có hàng/ô trực tiếp, tính khoảng cột theo gridBefore/gridSpan, không tự sửa bảng."),
    "DOC-010": ("word", "detect", "Loại quan hệ hình hoặc biểu đồ không phù hợp",
                ["Hình không hiện", "biểu đồ lỗi", "đối tượng vẽ lỗi"],
                ["https://learn.microsoft.com/en-us/office/dev/add-ins/word/create-better-add-ins-for-word-with-office-open-xml",
                 D+"drawing.blip", D+"drawing.charts.chartreference"],
                "Hình nhúng/đích liên kết và chart đã biết; chỉ kiểm type, content type, root chart. Không giải mã hình."),
    "PPT-007": ("powerpoint", "advisory", "Kích thước slide/notes không dương",
                ["Slide hoặc trang notes hiển thị bất thường"],
                ["https://learn.microsoft.com/en-us/office/open-xml/presentation/working-with-presentations", D+"presentation.notessize"],
                "Chỉ kích thước rõ là số nguyên không dương hoặc thiếu thuộc tính khi phần tử tồn tại; không giả định tỷ lệ chuẩn."),
    "PPT-008": ("powerpoint", "detect", "Custom show trỏ slide không thuộc danh sách chính",
                ["Custom show thiếu slide", "thứ tự trình chiếu phụ lỗi"],
                [D+"presentation.customshow"],
                "Kiểm ID quan hệ, type/đích slide và membership, không coi lặp slide có chủ ý là lỗi."),
    "PPT-009": ("powerpoint", "detect", "Danh sách layout của slide master không khớp",
                ["Layout bị mất", "slide kế thừa kiểu sai"],
                [D+"presentation.slidelayoutid", D+"presentation.slidelayoutidlist"],
                "Nếu master có danh sách layout rõ, kiểm thành viên, đích, ID trùng và membership layout đang sử dụng."),
    "PPT-010": ("powerpoint", "detect", "Connector tham chiếu hình không tồn tại",
                ["Đầu nối sơ đồ không nối hình", "sơ đồ mất liên kết"],
                [D+"presentation.nonvisualconnectorshapedrawingproperties", D+"drawing.endconnection", D+"drawing.startconnection"],
                "Chỉ connector đã khai báo đích trong cùng part slide; không kiểm chỉ số điểm nối/geometry tùy mẫu."),
    "PPT-011": ("powerpoint", "detect", "Loại quan hệ hình hoặc biểu đồ không phù hợp",
                ["Hình không hiện", "biểu đồ lỗi"],
                [D+"drawing.blip", D+"drawing.charts.chartreference",
                 "https://learn.microsoft.com/en-us/office/open-xml/presentation/how-to-add-a-video-to-a-slide-in-a-presentation"],
                "Hình nhúng/đích liên kết và chart đã biết ở slide, layout, master, notes; không kiểm codec hay chạy media."),
    "RLOG-017": ("office", "unsupported", "Word/PowerPoint Recovery log chưa có schema xác minh",
                 ["Document Recovery", "AutoRecover", "log trình chiếu"],
                 [RECOVERY_WORD, RECOVERY_PPT, RECOVERY_COMMON],
                 "Chỉ nhận dạng signature container ZIP/CFB rõ ràng để loại khỏi log, không suy schema từ tên file/chuỗi XML; không khẳng định đã sửa."),
    "RLOG-018": ("office", "implemented", "Dữ liệu Recovery advisor Word/PPT vượt phạm vi",
                 ["Log lớn", "đầu vào không hợp lệ"],
                 [RECOVERY_COMMON],
                 "Chặn input không phải bytes, sai app hoặc vượt 256 KiB; không parse, không echo dữ liệu."),
}


def catalog_records():
    """Catalog rows consumed by lead integrator; no I/O."""
    return [
        {"id": code, "app": app, "status": status, "title": title,
         "symptoms": list(symptoms), "sources": [{"url": u, "kind": "microsoft-primary"} for u in urls],
         "scope": scope, "implementation": "word_powerpoint_advisor.py",
         "native_validation": "NOT_RUN", "auto_repair": False}
        for code, (app, status, title, symptoms, urls, scope) in RULES.items()
    ]


def _is(node, spaces, local):
    return any(node.tag == "{"+ns+"}"+local for ns in spaces)


def _direct(node, spaces, local):
    return [child for child in node if _is(child, spaces, local)]


def _iter(node, spaces, local):
    return (child for child in node.iter() if _is(child, spaces, local))


def _attr(node, spaces, local):
    values = [node.attrib["{"+ns+"}"+local] for ns in spaces if "{"+ns+"}"+local in node.attrib]
    return values[0] if len(values) == 1 else None


def _number(value):
    # Avoid huge int conversion and recognize only clear integral lexical values.
    # Strict Word may use physical-unit strings, deliberately not interpreted.
    if type(value) is str and re.fullmatch(r"[+-]?[0-9]{1,12}", value.strip()):
        return int(value)
    return None


def _rel_kind(rel, kind):
    return any(rel["type"] == base + "/" + kind for base in R)


def _mime(pack, part):
    return pack.content_types.get(part, "").casefold()


def _compatible_node(node):
    return node.tag != "{"+MC+"}AlternateContent"


def _has_ambiguity(node, *, revisions=False):
    tags = AMBIGUOUS_TAGS if revisions else {"{"+MC+"}AlternateContent"}
    return any(n.tag in tags for n in node.iter())


class _Probe:
    def __init__(self, package):
        self.package = package
        self.metadata = Counter()
        self.findings = Counter()
        self.index = {}
        self.implicit_cache = {}
        self.roots = {}
        self.status = "observed"

    def count(self, key, n=1):
        self.metadata["wp3_"+key] += n

    def note(self, code, metric, n, *, advisory=False):
        if n:
            self.findings[(code, metric, advisory)] += n
            if not advisory:
                self.status = "partial"

    def skip(self, metric):
        self.count(metric+"_skipped")

    def relation(self, owner, rid, kind, *, mime=None, prefix=None, external_ok=False):
        if owner not in self.index:
            self.index[owner] = {}
            for rel in self.package.relationships.get(owner, ()):
                self.index[owner].setdefault(rel["id"], []).append(rel)
        matches = self.index[owner].get(rid, ())
        if len(matches) != 1 or not _rel_kind(matches[0], kind):
            return False, None
        rel = matches[0]
        if rel["external"]:
            return external_ok, None
        target = rel["target"]
        if target not in self.package.names:
            return False, None
        ct = _mime(self.package, target)
        if mime is not None and ct != mime.casefold():
            return False, None
        if prefix is not None and not ct.startswith(prefix.casefold()):
            return False, None
        return True, target

    def implicit(self, owner, kind, mime):
        key = (owner, kind, mime)
        if key not in self.implicit_cache:
            matches = [r for r in self.package.relationships.get(owner, ()) if _rel_kind(r, kind)]
            target = None
            if len(matches)==1:
                ok, resolved = self.relation(owner, matches[0]["id"], kind, mime=mime)
                if ok:
                    target = resolved
            self.implicit_cache[key] = target
        return self.implicit_cache[key]

    def load(self, part, spaces, local):
        if part not in self.roots:
            self.roots[part] = self.package.xml(part)
        node = self.roots[part]
        return node if _is(node, spaces, local) else None

    def finish(self):
        result = []
        for (code, metric, advisory), count in sorted(self.findings.items()):
            rec = LAYOUT_ADVICE if code in {"DOC-008", "DOC-009", "PPT-007", "PPT-009", "PPT-010"} else (
                MEDIA_ADVICE if code in {"DOC-010", "PPT-011"} else ADVICE
            )
            result.append(finding(code, "warning" if advisory else "high", RULES[code][2]+".", rec,
                                  {"count": count, "indicator": metric}))
        return {"status": self.status, "findings": result, "metadata": dict(sorted(self.metadata.items())),
                "limitations": list(LIMITATIONS)}


def _stories(probe, main, root):
    """Known document/story roots, explicit selected headers/footers and each note separately."""
    yield main, root
    seen = {main}
    for kind, tag, local in (("header", "headerReference", "hdr"), ("footer", "footerReference", "ftr")):
        for mark in _iter(root, W, tag):
            ok, name = probe.relation(main, _attr(mark, R, "id"), kind, mime=WORD_CT+kind+"+xml")
            if ok and name not in seen:
                child = probe.load(name, W, local)
                if child is not None:
                    seen.add(name)
                    yield name, child
    for plural, singular in (("footnotes", "footnote"), ("endnotes", "endnote"), ("comments", "comment")):
        name = probe.implicit(main, plural, WORD_CT+plural+"+xml")
        if name is not None and name not in seen:
            child = probe.load(name, W, plural)
            if child is not None:
                seen.add(name)
                for story in _direct(child, W, singular):
                    yield name, story


def _field_story(probe, root):
    # Text boxes constitute separate story boundaries. Skip ambiguous branching
    # or revision-containing stories instead of counting contradictory histories.
    if _has_ambiguity(root, revisions=True):
        probe.skip("field_story")
        return
    roots = [root]
    for node in _iter(root, W, "txbxContent"):
        if node is not root:
            roots.append(node)
    for story in roots:
        stack = []
        bad = 0
        pending = [story]
        while pending:
            node = pending.pop()
            if node is not story and _is(node, W, "txbxContent"):
                continue
            if _is(node, W, "fldChar"):
                probe.count("field_markers")
                val = _attr(node, W, "fldCharType")
                if val == "begin":
                    stack.append(False)
                elif val == "end" and stack:
                    stack.pop()
                elif val == "separate" and stack and not stack[-1]:
                    stack[-1] = True
                else:
                    bad += 1
            pending.extend(reversed(list(node)))
        probe.count("field_stories_checked")
        probe.note("DOC-006", "field_markers_unbalanced", bad+len(stack))


def _styles(probe, main):
    part = probe.implicit(main, "styles", WORD_CT+"styles+xml")
    if part is None:
        return
    root = probe.load(part, W, "styles")
    if root is None or _has_ambiguity(root):
        probe.skip("style_graph")
        return
    styles = _direct(root, W, "style")
    occurrences = Counter(_attr(node, W, "styleId") for node in styles)
    style_types = {_attr(n,W,"styleId"):_attr(n,W,"type") for n in styles
                   if occurrences[_attr(n,W,"styleId")]==1}
    graph = {}
    for node in styles:
        sid = _attr(node, W, "styleId")
        bases = _direct(node, W, "basedOn")
        if sid and occurrences[sid] == 1 and len(bases) == 1:
            parent = _attr(bases[0], W, "val")
            # Parent type mismatch is ignored by Word, numbering style inheritance
            # is not interpreted by this rule. Missing type is left unverified.
            if (parent and occurrences[parent] == 1 and style_types[sid] in
                ("paragraph","character","table") and style_types[sid] == style_types[parent]):
                graph[sid] = parent
    # One outgoing edge per style, O(V+E); no recursion and no output IDs.
    done = set()
    for start in graph:
        if start in done:
            continue
        stack = {}
        current = start
        while current in graph and current not in done and current not in stack:
            stack[current] = len(stack)
            current = graph[current]
        if current in stack:
            probe.note("DOC-007", "based_on_cycle_count", 1)
            probe.count("style_cycle_members", len(stack)-stack[current])
        done.update(stack)
    probe.count("style_edges_checked", len(graph))


def _page_sizes(probe, body):
    if _has_ambiguity(body, revisions=True):
        probe.skip("page_geometry")
        return
    for sec in _iter(body, W, "sectPr"):
        sizes, margins = _direct(sec, W, "pgSz"), _direct(sec, W, "pgMar")
        if len(sizes) != 1:
            continue
        probe.count("explicit_page_sizes")
        width, height = (_number(_attr(sizes[0], W, key)) for key in ("w", "h"))
        if width is None or height is None:
            probe.skip("page_geometry")
        probe.note("DOC-008", "nonpositive_page_dimension",
                   sum(n is not None and n <= 0 for n in (width, height)), advisory=True)
        if len(margins) == 1 and width is not None and width > 0:
            left, right = (_number(_attr(margins[0], W, key)) for key in ("left", "right"))
            if left is not None and right is not None and left >= 0 and right >= 0:
                probe.count("explicit_horizontal_margins_checked")
                probe.note("DOC-008", "horizontal_margins_consume_page", int(left+right >= width), advisory=True)


def _grid_value(parent, local, default, minimum):
    if parent is None:
        return default
    nodes = _direct(parent, W, local)
    if not nodes:
        return default
    if len(nodes) != 1:
        return None
    val = _number(_attr(nodes[0], W, "val"))
    return val if val is not None and minimum <= val <= 10**7 else None


def _vertical_merge(probe, root):
    # One compatibility scan per story, not once per recursively nested table.
    if _has_ambiguity(root,revisions=True):
        probe.skip("table_merge_story")
        return
    for tbl in _iter(root, W, "tbl"):
        # Wrapping revisions/SDT/custom XML may hide rows or cells; conservative
        # direct-only topology, nested tables excluded from row traversal.
        if any(
            not any(_is(n, W, tag) for tag in ("tblPr", "tblGrid", "tr", "bookmarkStart", "bookmarkEnd",
                                               "proofErr", "permStart", "permEnd"))
            for n in tbl
        ):
            probe.skip("table_merge")
            continue
        grids = _direct(tbl,W,"tblGrid")
        if len(grids)>1:
            probe.skip("table_merge")
            continue
        grid_width = len(_direct(grids[0],W,"gridCol")) if grids else 0
        previous = set()
        failures = 0
        merges = 0
        valid = True
        for row in _direct(tbl, W, "tr"):
            if any(not any(_is(n, W, tag) for tag in ("trPr", "tc", "tblPrEx", "bookmarkStart",
                                                     "bookmarkEnd", "proofErr", "permStart", "permEnd"))
                   for n in row):
                valid = False
                break
            props = _direct(row, W, "trPr")
            offset = _grid_value(props[0] if len(props)==1 else None, "gridBefore", 0, 0)
            # Word ignores gridBefore larger than the grid. Skip uncertain
            # geometry (including nonzero gridBefore without an explicit grid).
            if len(props)>1 or offset is None or (offset and offset>grid_width):
                valid = False
                break
            current = set()
            for cell in _direct(row, W, "tc"):
                tcpr = _direct(cell, W, "tcPr")
                if len(tcpr)>1:
                    valid = False
                    break
                prop = tcpr[0] if tcpr else None
                span = _grid_value(prop, "gridSpan", 1, 1)
                vm = _direct(prop, W, "vMerge") if prop is not None else []
                # hMerge and revision history are different geometries.
                if span is None or len(vm)>1 or (prop is not None and _direct(prop,W,"hMerge")):
                    valid = False
                    break
                key = (offset, offset+span)
                offset += span
                if vm:
                    merges += 1
                    val = _attr(vm[0], W, "val")
                    if val == "restart":
                        current.add(key)
                    elif val == "continue" or (val is None and not any("{"+ns+"}val" in vm[0].attrib for ns in W)):
                        if key not in previous:
                            failures += 1
                        # Still follow the local series to avoid cascaded warnings.
                        current.add(key)
                    else:
                        valid = False
                        break
            if not valid:
                break
            previous = current
        if valid:
            probe.count("direct_tables_checked")
            probe.count("vertical_merge_markers", merges)
            probe.note("DOC-009", "vertical_merge_missing_previous_grid_interval", failures)
        else:
            probe.skip("table_merge")


def _media(probe, owner, root, code):
    # Skip ambiguous branch containers rather than deciding which a:blip or
    # c:chart is active. Do not read image, audio/video, OLE or embedded package.
    queue = [root]
    while queue:
        node = queue.pop()
        if node.tag in AMBIGUOUS_TAGS:
            probe.skip("media_ambiguous_branch")
            continue
        if _is(node, A, "blip"):
            for attr, external in (("embed", False), ("link", True)):
                value = _attr(node, R, attr)
                if value is not None:
                    probe.count("image_references_checked")
                    ok, target = probe.relation(owner, value, "image", prefix="image/", external_ok=external)
                    probe.note(code, "image_relation_kind_or_content_type", int(not ok))
                    if ok and target is None:
                        probe.count("external_image_not_followed")
        elif _is(node, C, "chart"):
            probe.count("chart_references_checked")
            ok, target = probe.relation(owner, _attr(node, R, "id"), "chart",
                                        mime="application/vnd.openxmlformats-officedocument.drawingml.chart+xml")
            if ok and target is not None:
                ok = probe.load(target, C, "chartSpace") is not None
            probe.note(code, "chart_relation_kind_content_type_or_root", int(not ok))
        queue.extend(reversed(list(node)))


def _word(probe, main, root):
    for part, story in _stories(probe, main, root):
        _field_story(probe, story)
        _vertical_merge(probe, story)
        _media(probe, part, story, "DOC-010")
    _styles(probe, main)
    for body in _direct(root, W, "body"):
        _page_sizes(probe, body)


def _ppt_geometry(probe, root):
    for name in ("sldSz", "notesSz"):
        for elem in _direct(root,P,name):
            probe.count("explicit_ppt_dimensions")
            count = 0
            for key in ("cx","cy"):
                value = elem.get(key)
                number = _number(value)
                if value is None or (number is not None and number <= 0):
                    count += 1
                elif number is None:
                    probe.skip("ppt_geometry")
            probe.note("PPT-007", "nonpositive_or_absent_ppt_dimension", count, advisory=True)


def _ppt_connectors(probe, slide):
    if _has_ambiguity(slide):
        probe.skip("connector_part")
        return
    ids = Counter(_number(n.get("id")) for n in _iter(slide,P,"cNvPr"))
    for connector in _iter(slide,P,"cNvCxnSpPr"):
        for name in ("stCxn","endCxn"):
            for elem in _direct(connector,A,name):
                probe.count("connector_targets_checked")
                value = _number(elem.get("id"))
                probe.note("PPT-010", "connector_target_absent_or_ambiguous",
                           int(value is None or value < 0 or ids[value] != 1))


def _ppt_master_layouts(probe, master_name, master, used):
    lists = _direct(master, P, "sldLayoutIdLst")
    if not lists:
        # Baseline allows absence; no extra conclusion for unknown generator.
        probe.skip("explicit_master_layout_list")
        return
    if len(lists) != 1 or _has_ambiguity(lists[0]):
        probe.skip("explicit_master_layout_list")
        return
    nodes = _direct(lists[0], P, "sldLayoutId")
    ids = Counter(_number(n.get("id")) for n in nodes)
    probe.count("master_layout_list_entries", len(nodes))
    bad_ids = sum(v for k,v in ids.items() if k is None or k < 0)
    bad_ids += sum(v-1 for k,v in ids.items() if k is not None and v>1)
    probe.note("PPT-009","master_layout_ids_invalid_or_duplicate",bad_ids)
    targets = Counter()
    for n in nodes:
        ok, target = probe.relation(master_name,_attr(n,R,"id"),"slideLayout",mime=PPT_CT+"slideLayout+xml")
        if ok and target is not None:
            targets[target] += 1
        else:
            probe.note("PPT-009","listed_layout_bad_relation",1)
    probe.note("PPT-009","listed_layout_duplicate_target",sum(v-1 for v in targets.values()))
    probe.note("PPT-009","used_layout_not_in_master_list",len(used-targets.keys()))


def _ppt(probe, main, root):
    _ppt_geometry(probe, root)
    slides = {}
    for lst in _direct(root, P, "sldIdLst"):
        for node in _direct(lst, P, "sldId"):
            rid = _attr(node, R, "id")
            ok, target = probe.relation(main, rid, "slide", mime=PPT_CT+"slide+xml")
            if ok and target is not None:
                if target not in slides:
                    s = probe.load(target,P,"sld")
                    if s is not None:
                        slides[target] = s
    for custom_list in _direct(root,P,"custShowLst"):
        if _has_ambiguity(custom_list):
            probe.skip("custom_show_list")
            continue
        for show in _direct(custom_list,P,"custShow"):
            for slide_list in _direct(show,P,"sldLst"):
                for entry in _direct(slide_list,P,"sld"):
                    probe.count("custom_show_entries")
                    rid = _attr(entry,R,"id")
                    ok, target = probe.relation(main,rid,"slide",mime=PPT_CT+"slide+xml")
                    probe.note("PPT-008","custom_show_slide_not_in_main_list",
                               int(not ok or target not in slides))

    used_layouts = {}
    master_roots = {}
    checked = set()
    for name, slide in slides.items():
        _ppt_connectors(probe,slide)
        _media(probe,name,slide,"PPT-011")
        for kind, local in (("notesSlide","notes"),("slideLayout","sldLayout")):
            part = probe.implicit(name,kind,PPT_CT+kind+"+xml")
            if part is None:
                continue
            node = probe.load(part,P,local)
            if node is None:
                continue
            if part not in checked:
                checked.add(part)
                _media(probe,part,node,"PPT-011")
            if kind != "slideLayout":
                continue
            master_name = probe.implicit(part,"slideMaster",PPT_CT+"slideMaster+xml")
            if master_name is not None:
                master = probe.load(master_name,P,"sldMaster")
                if master is not None:
                    if master_name not in master_roots:
                        master_roots[master_name] = master
                        _media(probe,master_name,master,"PPT-011")
                    used_layouts.setdefault(master_name,set()).add(part)
    # Also verify declared, unused masters' explicit layout-list relationship
    # semantics without traversing every unused layout.
    for lst in _direct(root,P,"sldMasterIdLst"):
        for node in _direct(lst,P,"sldMasterId"):
            ok, master_name = probe.relation(main,_attr(node,R,"id"),"slideMaster",mime=PPT_CT+"slideMaster+xml")
            if ok and master_name is not None and master_name not in master_roots:
                master = probe.load(master_name,P,"sldMaster")
                if master is not None:
                    master_roots[master_name] = master
    for master_name, master in master_roots.items():
        _ppt_master_layouts(probe,master_name,master,used_layouts.get(master_name,set()))


def analyze_word_powerpoint(package, app):
    """Supplement analyze_document() for a validated Package. Never read files.

    Caller merges the four keys; blocked > partial > observed. The base scan
    owns validation failures and raw structural missing relation findings.
    """
    if app not in ("word","powerpoint"):
        return {"status":"unsupported","findings":[],"metadata":{},"limitations":list(LIMITATIONS)}
    probe = _Probe(package)
    try:
        main = package.main_part
        roots = W if app == "word" else P
        main_types = WORD_MAIN_CT if app == "word" else PPT_MAIN_CT
        local = "document" if app == "word" else "presentation"
        if main not in package.names or _mime(package,main) not in main_types:
            raise ScanBlocked()
        root = probe.load(main,roots,local)
        if root is None:
            raise ScanBlocked()
        if app == "word":
            _word(probe,main,root)
        else:
            _ppt(probe,main,root)
        return probe.finish()
    except (ScanBlocked, ET.ParseError, AttributeError, KeyError, TypeError, ValueError, OverflowError):
        # All supplementary observations discarded on blocked input, no raw error.
        return {"status":"blocked","findings":[finding("PKG-008","high",
                    "Dừng kiểm tra bổ sung Word/PowerPoint vì mô hình hoặc XML không hợp lệ.",
                    ADVICE,{"indicator":"supplemental_model_blocked"})],
                "metadata":{},"limitations":list(LIMITATIONS)}


def identify_legacy_recovery_log(data: bytes, expected_app: str) -> dict:
    """Explicit synthetic bytes only; no verified Word/PPT recovery schema.

    Never parses XML/HTML or user text; recognizes only container signatures to
    distinguish a document from a log. App argument selects official guidance,
    is not app detection. No raw payload (including unknown type names) returned.
    """
    app = expected_app if type(expected_app) is str and expected_app in ("word","powerpoint") else "unknown"
    invalid = app == "unknown" or type(data) is not bytes or not (0 < len(data) <= MAX_LOG_BYTES)
    code = "RLOG-018" if invalid else "RLOG-017"
    if invalid:
        indicator = "input_out_of_scope"
    elif data.startswith(b"PK\x03\x04") or data.startswith(b"PK\x05\x06"):
        indicator = "zip_signature_not_confirmed_log"
    elif data.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        indicator = "cfb_signature_not_confirmed_log"
    else:
        indicator = "schema_unverified_no_parse"
    return {
        "status":"blocked" if invalid else "unrecognized",
        "findings":[finding(code,"warning" if invalid else "info",RULES[code][2]+".",
                    "Không diễn giải log hoặc chạy Office. Giữ nguyên file gốc; xem hướng dẫn Document Recovery chính thức.",
                    {"indicator":indicator})],
        "metadata":{"wp3_recovery_expected_app":app, "wp3_recovery_signature":indicator,
                    "wp3_recovery_counts_available":False},
        "limitations":["Không có schema recovery log Word/PPT đã xác minh; không phân tích nội dung.",
                       "Chỉ kiểm kiểu input, kích thước, dấu hiệu container; không chứng minh định dạng, nguồn, kết quả sửa.",
                       "Không đọc log thô, nội dung tài liệu, path, thông tin người dùng; không sửa tệp hay chạy Office."],
        "native_validation":"NOT_RUN","auto_repair":False,"modified_files":0,
    }
