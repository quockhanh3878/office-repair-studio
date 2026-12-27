"""Bounded shared static cell storage classification; not full schema validation."""
KNOWN_CELL_TYPES=frozenset((None,"b","d","e","inlineStr","n","s","str"))
def cell_storage_issues(cell,ns):
    # Only direct SpreadsheetML children. All XML size/node limits are enforced
    # before this function. Do not parse formula expressions or stored values.
    q="{"+ns+"}"
    f=v=i=0
    for child in cell:
        if child.tag==q+"f":f+=1
        elif child.tag==q+"v":v+=1
        elif child.tag==q+"is":i+=1
    return (cell.get("t") not in KNOWN_CELL_TYPES, f>1 or v>1 or i>1 or bool(v and i))

def sheet_identity(value):
    # Positive uint32 in this diagnostic profile. Parse only bounded
    # significant digits and compare numeric identity, not lexical aliases.
    if type(value) is not str or not value.isascii() or not value.isdecimal():return None
    significant=value.lstrip("0")
    if not significant or len(significant)>10:return None
    n=int(significant)
    return n if n<=4294967295 else None

# Shared coordinate identity for this bounded diagnostic profile. Row r may
# be omitted by the format. Infer only from a nonempty set of valid cell
# positions that all identify one row. Do not guess from document position.
import re
CELL_REF=re.compile(r"([A-Z]{1,3})([1-9][0-9]{0,6})\Z")
COORDINATE_ISSUE_KEYS=("sheet_data_cardinality_issue_count","mixed_core_namespace_count","invalid_row_identity_count",
                      "unresolved_row_identity_count","duplicate_row_identity_count",
                      "invalid_cell_reference_count","row_cell_mismatch_count",
                      "duplicate_cell_coordinate_count")
def row_identity(value):
    if type(value) is not str or not value.isascii() or not value.isdecimal():return None
    significant=value.lstrip("0")
    if not significant or len(significant)>7:return None
    n=int(significant)
    return n if n<=1048576 else None

def cell_position(value):
    m=CELL_REF.fullmatch(value) if type(value) is str else None
    if m is None:return None
    col=0
    for ch in m.group(1):col=col*26+ord(ch)-64
    row=int(m.group(2))
    return (row,col) if row<=1048576 and col<=16384 else None

SPREADSHEET_NAMESPACES=frozenset(("http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                                 "http://purl.oclc.org/ooxml/spreadsheetml/main"))
def _other_core_count(node,ns,names):
    other={"{"+space+"}"+name for space in SPREADSHEET_NAMESPACES if space!=ns for name in names}
    return sum(child.tag in other for child in node)

def workbook_mixed_namespace_count(root,ns):
    q="{"+ns+"}"
    return _other_core_count(root,ns,("sheets",))+sum(_other_core_count(x,ns,("sheet",)) for x in root.findall(q+"sheets"))

def worksheet_coordinate_issues(root,ns):
    counts=dict.fromkeys(COORDINATE_ISSUE_KEYS,0)
    q="{"+ns+"}"
    sections=root.findall(q+"sheetData")
    counts["mixed_core_namespace_count"]+=_other_core_count(root,ns,("sheetData",))
    if len(sections)!=1:counts["sheet_data_cardinality_issue_count"]+=1
    seen_rows=set();seen_cells=set()
    for section in sections:
        counts["mixed_core_namespace_count"]+=_other_core_count(section,ns,("row",))
        for row in section.findall(q+"row"):
            counts["mixed_core_namespace_count"]+=_other_core_count(row,ns,("c",))
            cells=row.findall(q+"c")
            counts["mixed_core_namespace_count"]+=sum(_other_core_count(c,ns,("f","v","is")) for c in cells)
            positions=[cell_position(c.get("r")) for c in cells]
            raw=row.get("r")
            if raw is None:
                candidate={p[0] for p in positions if p is not None}
                ident=next(iter(candidate)) if positions and None not in positions and len(candidate)==1 else None
                if ident is None:counts["unresolved_row_identity_count"]+=1
            else:
                ident=row_identity(raw)
                if ident is None:counts["invalid_row_identity_count"]+=1
            if ident is not None:
                if ident in seen_rows:counts["duplicate_row_identity_count"]+=1
                seen_rows.add(ident)
            for pos in positions:
                if pos is None:
                    counts["invalid_cell_reference_count"]+=1;continue
                if ident is not None and pos[0]!=ident:counts["row_cell_mismatch_count"]+=1
                if pos in seen_cells:counts["duplicate_cell_coordinate_count"]+=1
                seen_cells.add(pos)
    return counts
