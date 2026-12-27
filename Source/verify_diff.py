"""Bounded, static OOXML comparison. No repair, Office launch or data output."""
from __future__ import annotations

import hashlib
from pathlib import Path
import re
import struct
import zipfile
from contextlib import ExitStack

from common import (ScanBlocked, check_unchanged, file_hash, finding,
                    make_report, open_input, validate_limits, lock_finding)
from package_scan import Package, MAIN_CONTENT_TYPES, _eocd
from excel_cell_model import cell_storage_issues, sheet_identity, worksheet_coordinate_issues, workbook_mixed_namespace_count

FORMATS = {"xlsx", "docx", "pptx"}
SHEET_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
SHEET_NAMESPACES = (
    "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "http://purl.oclc.org/ooxml/spreadsheetml/main",
)
CELL_REF = re.compile(r"([A-Z]{1,3})([1-9][0-9]{0,6})\Z")
COUNT_KEYS = ("added", "removed", "type_changed", "literal_storage_changed",
              "formula_changed", "cached_storage_changed", "style_index_changed")
# Tree values stay internal: do not emit part names, addresses, formulas, literal
# content, cached results or per-cell hashes in reports.
def _tree(node):
    if node is None:
        return None
    return (node.tag, tuple(sorted(node.attrib.items())), node.text,
            tuple((_tree(child), child.tail) for child in node))

def _data(node, tag):
    matches = node.findall(tag)
    if len(matches) > 1:
        raise ScanBlocked("Ambiguous cell storage.", "PKG-008")
    return _tree(matches[0]) if matches else None

def _cells(pack):
    # Sheet identifiers participate in the cell interpretation scope. An
    # invalid or aliased ID leaves raw part comparison intact, not cell proof.
    workbook=pack.xml(pack.main_part)
    ns=next((n for n in SHEET_NAMESPACES if workbook.tag=="{"+n+"}workbook"),None)
    if ns is None:raise ScanBlocked("Unsupported workbook structure.","PKG-008")
    if workbook_mixed_namespace_count(workbook,ns):raise ScanBlocked("Mixed recognized workbook namespace.","PKG-008")
    q="{"+ns+"}"; containers=workbook.findall(q+"sheets")
    if len(containers)!=1:raise ScanBlocked("Ambiguous sheet list.","PKG-008")
    ids=set()
    for sh in containers[0].findall(q+"sheet"):
        ident=sheet_identity(sh.get("sheetId"))
        if ident is None or ident in ids:raise ScanBlocked("Unverified sheet identity.","PKG-008")
        ids.add(ident)
    if not ids:raise ScanBlocked("Missing sheet identity.","PKG-008")
    result = {}
    for name, ct in pack.content_types.items():
        if ct.casefold() != SHEET_CT:
            continue
        root = pack.xml(name)
        ns = next((n for n in SHEET_NAMESPACES if root.tag == "{"+n+"}worksheet"), None)
        if ns is None:
            raise ScanBlocked("Unsupported worksheet XML.", "PKG-008")
        q = "{"+ns+"}"
        if any(worksheet_coordinate_issues(root,ns).values()):
            raise ScanBlocked("Unresolved worksheet coordinate identity.","PKG-008")
        sd = root.findall(q+"sheetData")
        for row in sd[0].findall(q+"row"):
            for cell in row.findall(q+"c"):
                ref = cell.get("r")
                # Shared validator already checked bounded canonical coordinate
                # and explicit/inferred numeric row identity for this sheet.
                key = (name, ref)
                if key in result:
                    raise ScanBlocked("Duplicate cell address.", "PKG-008")
                if any(cell_storage_issues(cell,ns)):
                    raise ScanBlocked("Ambiguous or unknown cell storage.","PKG-008")
                formula = _data(cell, q+"f")
                value = _data(cell, q+"v")
                inline = _data(cell, q+"is")
                if value is not None and inline is not None:
                    raise ScanBlocked("Ambiguous cached/inline storage.", "PKG-008")
                result[key] = (cell.get("t"), formula, value, inline, cell.get("s"))
    return result

def _cell_counts(a, b):
    counts = dict.fromkeys(COUNT_KEYS, 0)
    counts["added"], counts["removed"] = len(b.keys()-a.keys()), len(a.keys()-b.keys())
    for key in a.keys() & b.keys():
        at, af, av, ai, ast = a[key]
        bt, bf, bv, bi, bst = b[key]
        counts["type_changed"] += at != bt
        counts["formula_changed"] += af != bf
        # Formula presence changes are already counted separately. Compare the
        # stored data explicitly as well; these categories may overlap.
        if af is None and bf is None:
            counts["literal_storage_changed"] += (av, ai) != (bv, bi)
        elif af is not None and bf is not None:
            counts["cached_storage_changed"] += (av, ai) != (bv, bi)
        else:
            counts["literal_storage_changed"] += (av, ai) != (bv, bi)
            counts["cached_storage_changed"] += (av, ai) != (bv, bi)
        counts["style_index_changed"] += ast != bst
    return counts

def _snapshot_parts(pack):
    result = {}
    for name in sorted(pack.names):
        digest = hashlib.sha256()
        # Package already verified member count, expansion budget, XML and CRC.
        # Read only through the guarded file handle, not via extraction.
        with pack.z.open(name, "r") as stream:
            for chunk in iter(lambda: stream.read(65536), b""):
                digest.update(chunk)
        result[name] = digest.digest()
    return result

def _inspect(stack, path, fmt, lim):
    f, before, p = stack.enter_context(open_input(path, lim.max_file_bytes))
    digest, size = file_hash(f, lim.max_file_bytes)
    expected = _eocd(f, size, lim)
    z = stack.enter_context(zipfile.ZipFile(f))
    pack = Package(z, lim, expected)
    if pack.content_types.get(pack.main_part, "").casefold() != MAIN_CONTENT_TYPES[fmt]:
        raise ScanBlocked("Main part format mismatch.", "PKG-012")
    if any(pack.metadata[k] for k in ("missing_content_type_count", "broken_relationship_count",
                                    "orphan_relationship_count")):
        raise ScanBlocked("Package relationships or types incomplete.", "PKG-006")
    parts = _snapshot_parts(pack)
    cells = None
    if fmt == "xlsx":
        # Cell classification is best-effort only. Failure leaves the part-byte
        # comparison valid but indicates explicitly that cell coverage is absent.
        try:
            cells = _cells(pack)
        except ScanBlocked:
            pass
    return (f, before, p, digest, size, parts, cells)

def compare_packages(before_path, after_path, limits=None):
    """Compare two explicitly selected synthetic packages of the same type."""
    lim = None
    try:
        lim = validate_limits(limits)
        fmt = Path(before_path).suffix.casefold().lstrip(".")
        other = Path(after_path).suffix.casefold().lstrip(".")
        if fmt not in FORMATS or other != fmt:
            return make_report("office", "diff", "unsupported", "synthetic_static_diff",
                limitations=["Only matching XLSX/DOCX/PPTX synthetic pairs supported."],
                coverage={"part_bytes":"NOT_RUN", "cell_storage":"NOT_RUN", "native":"NOT_RUN"},
                limits=lim)
        with ExitStack() as stack:
            a = _inspect(stack, before_path, fmt, lim)
            b = _inspect(stack, after_path, fmt, lim)
            ap, bp = a[5], b[5]
            added = len(bp.keys()-ap.keys())
            removed = len(ap.keys()-bp.keys())
            changed = sum(ap[k] != bp[k] for k in ap.keys() & bp.keys())
            # Exact part identities (including name), not merely XML formulas.
            same_parts = (added == removed == changed == 0)
            cells = _cell_counts(a[6], b[6]) if a[6] is not None and b[6] is not None else None
            # Rehash both selected sources before returning any observations.
            for entry in (a, b):
                check_unchanged(*entry[:4],lim.max_file_bytes)
            r = make_report("office", fmt, "partial" if fmt == "xlsx" and cells is None else "observed",
                "synthetic_static_diff",
                findings=[] if same_parts else [finding("DIFF-001", "warning",
                    "At least one package part differs.",
                    "Review changes independently; do not treat formulas alone as evidence of integrity.")],
                metadata={
                    "comparison": "identical_part_bytes" if same_parts else "different_part_bytes",
                    "container_bytes_identical": a[3] == b[3],
                    "part_counts": {"added": added, "removed": removed, "changed": changed},
                    "cell_storage_counts": cells,
                    "document_integrity": "NOT_VERIFIED",
                    "formula_recalculation": "NOT_RUN",
                    "before": {"size_bytes": a[4], "sha256": a[3]},
                    "after": {"size_bytes": b[4], "sha256": b[3]},
                },
                coverage={"part_bytes":"OBSERVED", "cell_storage":
                    "OBSERVED" if cells is not None else ("PARTIAL" if fmt=="xlsx" else "NOT_APPLICABLE"),
                    "native":"NOT_RUN"}, limits=lim,
                limitations=[
                    "Exact stored package part bytes, excluding ZIP directory markers and container metadata; not semantic equivalence or business correctness.",
                    "Cell storage counts compare raw XML: shared-string index, cached result, formula element, type and style index.",
                    "Shared-string table, styles, named ranges, relationships and other content changes are covered by part-byte counts, not decoded cell values.",
                    "Sheet parts and cell coordinates are paired by stored identity; renames may appear as additions/removals.",
                    "Counts overlap. No verification of calculation, rendering, macros, protection, permissions or native Office behavior."
                ])
        return r
    except (ScanBlocked, OSError, RuntimeError, struct.error, ValueError, TypeError,
            zipfile.BadZipFile, zipfile.LargeZipFile, OverflowError, RecursionError,
            KeyError, ImportError, MemoryError) as exc:
        return make_report("office", "diff", "blocked", "synthetic_static_diff",
            findings=[lock_finding() if isinstance(exc,ScanBlocked) and exc.code=="PKG-013" else finding("DIFF-002", "high", "Static comparison could not be safely completed.",
                              "Retain both inputs; use a bounded valid synthetic pair.")],
            coverage={"part_bytes":"BLOCKED", "cell_storage":"NOT_RUN", "native":"NOT_RUN"},
            limits=lim)
