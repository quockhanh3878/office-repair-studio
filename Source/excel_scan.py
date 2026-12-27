"""Bounded static Excel OOXML diagnostics; no formula calculation, refresh or edits."""
import re
from common import finding, ScanBlocked
from excel_cell_model import cell_storage_issues, sheet_identity, row_identity, worksheet_coordinate_issues, COORDINATE_ISSUE_KEYS, workbook_mixed_namespace_count

X_NS={"http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "http://purl.oclc.org/ooxml/spreadsheetml/main"}
R_NS={"http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "http://purl.oclc.org/ooxml/officeDocument/relationships"}

def _tag(e):
    return e.tag.rpartition("}")[2] if isinstance(e.tag,str) else ""
def _core(e,name):
    return e.tag in {"{"+ns+"}"+name for ns in X_NS}
def _rid(e):
    values=[e.attrib["{"+ns+"}id"] for ns in R_NS if "{"+ns+"}id" in e.attrib]
    return values[0] if len(values)==1 else None


# These are advisory thresholds, not Excel engine limits or proof of corruption.
STYLE_WARN=10000
STYLE_NEAR_LIMIT=60000
FORMAT_WARN=1000
RANGE_WARN=100000
FORMULA_CHARS=16384
GRAPH_LIMIT=50000
VOLATILE={"NOW","TODAY","RAND","RANDBETWEEN","OFFSET","INDIRECT","CELL","INFO"}
CT_PREFIX="application/vnd.openxmlformats-officedocument.spreadsheetml."
CORE_TYPES={
    "styles":"styles+xml",
    "externalLink":"externallink+xml",
    "connections":"connections+xml",
    "pivotCacheDefinition":"pivotcachedefinition+xml",
    "pivotTable":"pivottable+xml",
    "queryTable":"querytable+xml",
    "table":"table+xml",
}
def _children(root, name):
    return [e for e in root if _core(e,name)]
def _bool(x):
    return x in ("1","true")
def _uint(v, max_value=2**31-1):
    if not isinstance(v,str) or not v.isascii() or not v.isdecimal() or len(v)>10:return None
    n=int(v)
    return n if n<=max_value else None
def _coord(s):
    m=re.fullmatch(r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})",s or "")
    if not m:return None
    col=0
    for c in m.group(1).upper():col=col*26+ord(c)-64
    row=int(m.group(2))
    return (row,col) if row<=1048576 and col<=16384 else None
def _dimension(ref):
    if not isinstance(ref,str) or len(ref)>32:return None
    x=ref.split(":")
    if len(x) not in (1,2):return None
    a,b=_coord(x[0]),_coord(x[-1])
    return (a,b) if a and b and a[0]<=b[0] and a[1]<=b[1] else None
def _lexical(text):
    """Limited lexical indicators only; skip quoted literals, names and [] structured refs.
    Never return formula tokens, text or identifiers. Unclosed quoting -> unknown.
    """
    if not isinstance(text,str) or len(text)>FORMULA_CHARS:return None
    i=0;calls=0;broken=False
    while i<len(text):
        c=text[i]
        if c in ('"',"'"):
            quote=c;i+=1
            while i<len(text):
                if text[i]==quote:
                    if i+1<len(text) and text[i+1]==quote:i+=2;continue
                    i+=1;break
                i+=1
            else:return None
            continue
        if c=="[":
            depth=1;i+=1
            while i<len(text) and depth:
                if text[i]=="'":i+=2;continue
                if text[i]=="[":depth+=1
                elif text[i]=="]":depth-=1
                i+=1
            if depth:return None
            continue
        if text[i:i+5].upper()=="#REF!":
            broken=True;i+=5;continue
        if c.isalpha() or c in "_\\":
            start=i;i+=1
            while i<len(text) and (text[i].isalnum() or text[i] in "_.\\"):i+=1
            name=text[start:i].upper()
            j=i
            while j<len(text) and text[j].isspace():j+=1
            # Built in selected names, not identifier suffixes; dotted prefixes deliberately skipped.
            if name in VOLATILE and j<len(text) and text[j]=="(" and (start==0 or text[start-1] not in "!]."):
                calls+=1
            continue
        i+=1
    return calls,broken

def _related_parts(package, owner, kind, root_name):
    """Use exact trusted OOXML relationship + MIME + root, never dereference external."""
    valid=[];bad=0;seen=set()
    for r in package.relationships.get(owner,[]):
        if r.get("type") not in {prefix+"/"+kind for prefix in R_NS}:continue
        target=r.get("target")
        if r.get("external") or target not in package.names or target in seen or package.content_types.get(target,"").casefold()!=CT_PREFIX+CORE_TYPES[kind]:
            bad+=1;continue
        seen.add(target);node=package.xml(target)
        if not _core(node,root_name):bad+=1;continue
        valid.append((target,node))
    return valid,bad

def _cycle_count(edges):
    # Each node has at most one exact edge. No recursion nor expansion of a range.
    done=set();cycles=cycle_nodes=0
    for start in edges:
        if start in done:continue
        path=[];positions={};n=start
        while n in edges and n not in done and n not in positions:
            positions[n]=len(path);path.append(n);n=edges[n]
        if n in positions:
            cycles+=1;cycle_nodes+=len(path)-positions[n]
        done.update(path)
    return cycles,cycle_nodes

def _deep_excel(package,root,worksheets,coordinate_unsafe_parts=frozenset()):
    findings=[];metadata={};partial=False
    def emit(code,severity,message,advice,evidence):
        findings.append(finding(code,severity,message,advice,evidence))
    styles,bad_styles=_related_parts(package,package.main_part,"styles","styleSheet")
    xf_count=None;declared_style_mismatch=0;style_invalid=0
    if len(styles)>1:bad_styles+=1
    if len(styles)==1:
        xfsets=_children(styles[0][1],"cellXfs")
        if len(xfsets)==1:
            xf_count=len(_children(xfsets[0],"xf"))
            declared=xfsets[0].get("count")
            declared_style_mismatch=int(declared is not None and _uint(declared)!=xf_count)
        elif len(xfsets)>1:bad_styles+=1
    # A legitimate workbook without styles may use default style only.
    counts={"volatile_formula_count":0,"formula_lex_unknown_count":0,
            "format_only_cell_count":0,"large_extent_sheet_count":0,
            "style_cell_reference_invalid_count":0,"styled_row_count":0,
            "styled_column_span_count":0,"cycle_count":0,"cycle_cell_count":0,
            "cycle_skipped_sheet_count":0,"style_index_unverified_count":0}
    for part,sheet in worksheets:
        seen=set();seen_rows=set();edge={};unsafe_graph=part in coordinate_unsafe_parts;all_extent=[0,0];data_extent=[0,0];blank=0
        for cols in _children(sheet,"cols"):
            for col in _children(cols,"col"):
                if "style" in col.attrib:
                    mn=_uint(col.get("min"),16384);mx=_uint(col.get("max"),16384)
                    if mn and mx and mn<=mx:counts["styled_column_span_count"]+=mx-mn+1
                    idx=_uint(col.get("style"))
                    if idx is None or (xf_count is not None and idx>=xf_count):style_invalid+=1
                    elif xf_count is None and idx>0:counts["style_index_unverified_count"]+=1
        data_sections=_children(sheet,"sheetData")
        if len(data_sections)!=1:unsafe_graph=True
        for data in data_sections:
            for row in _children(data,"row"):
                rownum=row_identity(row.get("r"))
                if "r" in row.attrib:
                    if not rownum or rownum in seen_rows:unsafe_graph=True
                    if rownum:seen_rows.add(rownum)
                if "s" in row.attrib:
                    counts["styled_row_count"]+=1
                    idx=_uint(row.get("s"))
                    if idx is None or (xf_count is not None and idx>=xf_count):style_invalid+=1
                    elif xf_count is None and idx>0:counts["style_index_unverified_count"]+=1
                for cell in _children(row,"c"):
                    coord=_coord(cell.get("r"))
                    if not coord or coord in seen or not re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]{0,6}",cell.get("r","")) or (rownum is not None and coord[0]!=rownum):unsafe_graph=True
                    if coord is not None:seen.add(coord)
                    if len(seen)>GRAPH_LIMIT:unsafe_graph=True
                    if "s" in cell.attrib:
                        idx=_uint(cell.get("s"))
                        if idx is None or (xf_count is not None and idx>=xf_count):
                            counts["style_cell_reference_invalid_count"]+=1
                        elif xf_count is None and idx>0:counts["style_index_unverified_count"]+=1
                    if any(cell_storage_issues(cell,sheet.tag[1:].split("}",1)[0])):unsafe_graph=True
                    fs=_children(cell,"f")
                    has_content=bool(fs or _children(cell,"v") or _children(cell,"is"))
                    if coord:
                        all_extent[0]=max(all_extent[0],coord[0]);all_extent[1]=max(all_extent[1],coord[1])
                        if has_content:
                            data_extent[0]=max(data_extent[0],coord[0]);data_extent[1]=max(data_extent[1],coord[1])
                    if "s" in cell.attrib and not has_content:blank+=1
                    for f in fs:
                        value=f.text or ""
                        lex=_lexical(value) if len(f)==0 else None
                        if lex is None:counts["formula_lex_unknown_count"]+=1
                        elif lex[0]:counts["volatile_formula_count"]+=1
                    if len(fs)==1 and len(fs[0])==0 and coord and not unsafe_graph and fs[0].get("t","normal")=="normal" and not any(k not in ("t",) for k in fs[0].attrib):
                        # Only a pure A1 cell reference. No operators, functions, range or qualified refs.
                        target=_coord((fs[0].text or "").strip())
                        if target:edge[coord]=target
        counts["format_only_cell_count"]+=blank
        dim=_children(sheet,"dimension")
        bounds=_dimension(dim[0].get("ref")) if len(dim)==1 else None
        extent=(bounds[1] if bounds else tuple(all_extent))
        gap_row=max(0,extent[0]-data_extent[0]);gap_col=max(0,extent[1]-data_extent[1])
        if blank>=FORMAT_WARN or gap_row>=RANGE_WARN or gap_col>=1000:
            counts["large_extent_sheet_count"]+=1
        if unsafe_graph:
            counts["cycle_skipped_sheet_count"]+=1
        else:
            c,n=_cycle_count(edge);counts["cycle_count"]+=c;counts["cycle_cell_count"]+=n
    metadata.update(counts,cell_xf_count=xf_count,style_parts_invalid_count=bad_styles,
                    style_declared_count_mismatch=declared_style_mismatch,style_row_or_col_invalid_count=style_invalid)
    if bad_styles or declared_style_mismatch or counts["style_cell_reference_invalid_count"] or style_invalid or counts["style_index_unverified_count"] or (xf_count is not None and xf_count>=STYLE_WARN):
        invalid=bad_styles+declared_style_mismatch+counts["style_cell_reference_invalid_count"]+style_invalid
        partial|=bool(invalid or counts["style_index_unverified_count"])
        emit("XLS-STYLE-001","warning","Thấy dấu hiệu style nhiều hoặc chỉ mục style chưa đáng tin.",
             "Đối chiếu định dạng trên bản sao; không gộp/xóa style tự động; count không phải số style độc nhất.",
             {"cell_xf_count":xf_count,"near_limit_indicator":xf_count is not None and xf_count>=STYLE_NEAR_LIMIT,
              "invalid_or_mismatch_count":invalid,"unverified_count":counts["style_index_unverified_count"]})
    if counts["large_extent_sheet_count"] or counts["styled_column_span_count"]>=1000 or counts["styled_row_count"]>=FORMAT_WARN:
        emit("XLS-RANGE-001","warning","Phạm vi khai báo hoặc vùng định dạng có thể lớn hơn dữ liệu hiện thấy.",
             "So sánh vùng thực dùng và định dạng hợp lệ trên bản sao; không xóa hàng/cột.",
             {k:counts[k] for k in ("large_extent_sheet_count","format_only_cell_count","styled_row_count","styled_column_span_count")})
    if counts["volatile_formula_count"]:
        emit("XLS-FORMULA-001","info","Có lời gọi hàm thuộc nhóm có thể volatile trong công thức lưu.",
             "Thử đo thời gian tính toán trên bản sao; CELL/INFO phụ thuộc cách gọi, không thay công thức tự động.",
             {"count":counts["volatile_formula_count"],"lex_unknown_count":counts["formula_lex_unknown_count"]})
    if counts["cycle_count"]:
        emit("XLS-CYCLE-001","warning","Có vòng tham chiếu trực tiếp cùng sheet trong tập công thức A1 đơn giản.",
             "Đối chiếu iterative calculation và nghiệp vụ trên bản sao; không suy ra vòng của công thức phức tạp.",
             {"cycles":counts["cycle_count"],"cells_in_cycles":counts["cycle_cell_count"],"skipped_sheets":counts["cycle_skipped_sheet_count"]})
    calc=_children(root,"calcPr")
    invalid_calc=0;mode="unspecified";iteration=False;full_on_open=False;force_full=False
    if len(calc)==1:
        node=calc[0];mode=node.get("calcMode","unspecified")
        if mode not in ("unspecified","auto","autoNoTable","manual"):mode="unknown";invalid_calc+=1
        iteration=_bool(node.get("iterate"));full_on_open=_bool(node.get("fullCalcOnLoad"));force_full=_bool(node.get("forceFullCalc"))
        invalid_calc+=sum(node.get(k) not in (None,"0","1","true","false") for k in ("iterate","fullCalcOnLoad","forceFullCalc"))
    elif len(calc)>1:invalid_calc+=1
    metadata.update(calc_mode=mode,iterative_calculation_flag=iteration,full_calc_on_load_flag=full_on_open,force_full_calc_flag=force_full,calc_flags_invalid_count=invalid_calc)
    if mode=="autoNoTable" or iteration or invalid_calc:
        partial|=bool(invalid_calc)
        emit("XLS-CALC-001","info" if not invalid_calc else "warning","Có chế độ tính bảng đặc biệt, tính lặp hoặc cờ không nhận dạng.",
             "Kiểm tra mục đích và thiết lập ứng dụng trên bản sao; không đổi chế độ tính toán.",
             {"mode":mode,"iterative":iteration,"invalid_count":invalid_calc})
    names=[n for g in _children(root,"definedNames") for n in _children(g,"definedName")]
    lex=[_lexical(n.text or "") for n in names]
    metadata.update(defined_name_count=len(names),hidden_defined_name_count=sum(_bool(n.get("hidden")) for n in names),
                    defined_name_broken_token_count=sum(x is not None and x[1] for x in lex),
                    defined_name_lex_unknown_count=sum(x is None for x in lex))
    if names:
        emit("XLS-NAME-001","warning" if metadata["defined_name_broken_token_count"] else "info","Có defined names; một số có thể chứa token tham chiếu lỗi.",
             "Kiểm tra Name Manager trên bản sao; tên ẩn có thể hợp lệ, không xóa tự động.",
             {k:metadata[k] for k in ("defined_name_count","hidden_defined_name_count","defined_name_broken_token_count","defined_name_lex_unknown_count")})
    links,bad_links=_related_parts(package,package.main_part,"externalLink","externalLink")
    refs=[r for g in _children(root,"externalReferences") for r in _children(g,"externalReference")]
    workbook_rels={r["id"]:r for r in package.relationships.get(package.main_part,[])}
    link_parts={part for part,_ in links}
    missing_refs=sum(1 for r in refs if not _rid(r) or workbook_rels.get(_rid(r),{}).get("target") not in link_parts or workbook_rels.get(_rid(r),{}).get("type") not in {p+"/externalLink" for p in R_NS})
    metadata.update(external_link_parts_count=len(links),external_link_reference_count=len(refs),external_link_invalid_count=bad_links+missing_refs)
    if links or refs or bad_links:
        partial|=bool(bad_links+missing_refs)
        emit("XLS-LINK-001","warning","Có dấu hiệu liên kết workbook bên ngoài hoặc cấu trúc liên kết chưa xác nhận.",
             "Không refresh hoặc mở nguồn ngoài; xác minh quyền và nguồn qua Workbook Links trên bản sao.",
             {"parts":len(links),"references":len(refs),"invalid_count":bad_links+missing_refs})
    con,bad_con=_related_parts(package,package.main_part,"connections","connections")
    piv,bad_piv=_related_parts(package,package.main_part,"pivotCacheDefinition","pivotCacheDefinition")
    query={};pivtable={};bad_other=0;seen_tables=set()
    for part,_ in worksheets:
        q,bq=_related_parts(package,part,"queryTable","queryTable");p,bp=_related_parts(package,part,"pivotTable","pivotTable")
        query.update(q);pivtable.update(p);bad_other+=bq+bp
        # Normal queryTable links may be via a worksheet table. Follow only exact
        # internal trusted table links, once per table across this bounded package.
        tbl,bt=_related_parts(package,part,"table","table");bad_other+=bt
        for table_part,_ in tbl:
            if table_part in seen_tables:continue
            seen_tables.add(table_part)
            tq,btq=_related_parts(package,table_part,"queryTable","queryTable")
            query.update(tq);bad_other+=btq
    connections=[n for _,node in con for n in _children(node,"connection")]
    refresh=sum(_bool(n.get("refreshOnLoad")) for n in connections)+sum(_bool(n.get("refreshOnLoad")) for _,n in piv)+sum(_bool(n.get("refreshOnLoad")) for n in query.values())
    metadata.update(connection_count=len(connections),connection_part_count=len(con),pivot_cache_count=len(piv),pivot_table_count=len(pivtable),query_table_count=len(query),refresh_on_load_indicator_count=refresh,connection_structure_invalid_count=bad_con+bad_piv+bad_other)
    if con or piv or query or pivtable or bad_con+bad_piv+bad_other:
        partial|=bool(bad_con+bad_piv+bad_other)
        emit("XLS-CONNECTION-001","warning","Có connection/pivot/query hoặc cờ refresh khi mở; không kiểm chứng dữ liệu nguồn.",
             "Giữ nguyên Trust Center, không refresh, không xóa cache/connection; kiểm tra quyền và nguồn qua bản sao.",
             {k:metadata[k] for k in ("connection_count","connection_part_count","pivot_cache_count","pivot_table_count","query_table_count","refresh_on_load_indicator_count","connection_structure_invalid_count")})
    return findings,metadata,partial

def analyze_excel(package):
    root=package.xml(package.main_part)
    if not _core(root,"workbook"):
        raise ScanBlocked("Main Excel part không phải workbook XML hợp lệ.","XLS-001")
    rels={r["id"]:r for r in package.relationships.get(package.main_part,[])}
    containers=[e for e in root if _core(e,"sheets")]
    sheets=[e for container in containers for e in container if _core(e,"sheet")]
    missing=unsupported=0;cells=explicit_formulas=errors=0
    invalid_sheet_ids=duplicate_sheet_ids=unknown_cell_types=ambiguous_cell_storage=0
    coordinate_counts=dict.fromkeys(COORDINATE_ISSUE_KEYS,0);coordinate_unsafe_parts=set()
    mixed_workbook_namespace=workbook_mixed_namespace_count(root,root.tag[1:].split("}",1)[0])
    visited=set();seen_targets=set();seen_ids=set();findings=[];worksheets=[]
    if len(containers)!=1 or not sheets:missing+=1
    for s in sheets:
        sheet_id=sheet_identity(s.get("sheetId"))
        if sheet_id is None:
            invalid_sheet_ids+=1;continue
        if sheet_id in seen_ids:
            duplicate_sheet_ids+=1;continue
        seen_ids.add(sheet_id)
        rel=rels.get(_rid(s))
        if not rel or rel["external"] or rel["target"] not in package.names:
            missing+=1;continue
        target=rel["target"]
        if rel["type"] not in {prefix+"/worksheet" for prefix in R_NS}:
            unsupported+=1;continue
        if target in seen_targets or package.content_types.get(target,"").casefold()!="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml":
            missing+=1;continue
        seen_targets.add(target)
        sheet=package.xml(target)
        if not _core(sheet,"worksheet"):
            missing+=1;continue
        visited.add(target);worksheets.append((target,sheet))
        issues=worksheet_coordinate_issues(sheet,sheet.tag[1:].split("}",1)[0])
        if any(issues.values()):coordinate_unsafe_parts.add(target)
        for k,n in issues.items():coordinate_counts[k]+=n
        for data in sheet:
            if not _core(data,"sheetData"):continue
            for row in data:
                if not _core(row,"row"):continue
                for e in row:
                    if not _core(e,"c"):continue
                    unknown,ambiguous=cell_storage_issues(e,sheet.tag[1:].split("}",1)[0])
                    unknown_cell_types+=int(unknown);ambiguous_cell_storage+=int(ambiguous)
                    cells+=1;errors+=int(e.get("t")=="e")
                    explicit_formulas+=sum(_core(f,"f") for f in e)
    structure_counts={"invalid_sheet_id_count":invalid_sheet_ids,"duplicate_sheet_id_count":duplicate_sheet_ids,
                      "unknown_cell_type_count":unknown_cell_types,"ambiguous_cell_storage_count":ambiguous_cell_storage,"mixed_workbook_namespace_count":mixed_workbook_namespace,**coordinate_counts}
    structure_partial=any(structure_counts.values())
    if structure_partial:
        findings.append(finding("XLS-STRUCTURE-001","warning","Có ID sheet, tọa độ hàng/ô, namespace hoặc cấu trúc lưu trữ chưa xác minh được.",
                                "Chưa kết luận tệp hỏng. Giữ nguồn; kiểm tra trên bản sao. Không suy ra kết quả công thức hay khôi phục nội dung.",structure_counts))
    if missing:
        findings.append(finding("XLS-001","high","Có sheet thiếu hoặc sai relationship.",
                                "Đối chiếu bản sao/sheet gốc, không tái tạo nội dung.",{"count":missing}))
    if unsupported:
        findings.append(finding("XLS-001","warning","Có sheet ngoài phạm vi worksheet.",
                                "Kiểm tra thủ công bằng bản mẫu an toàn.",{"count":unsupported}))
    if errors:
        findings.append(finding("XLS-006","warning","Có cell kiểu lỗi trong dữ liệu đã lưu.",
                                "Xác minh công thức và nguồn dữ liệu; không tự thay giá trị.",{"count":errors}))
    calc=next((e for e in root if _core(e,"calcPr")),None)
    manual=bool(calc is not None and calc.get("calcMode")=="manual")
    force=bool(calc is not None and any(calc.get(k) in ("1","true") for k in ("fullCalcOnLoad","forceFullCalc")))
    if manual or force:
        findings.append(finding("XLS-007","info","Có cờ chế độ tính toán hoặc tính lại khi mở.",
                                "Xác minh mục đích trước khi thay đổi; MVP không thay cờ.",{"manual":manual,"force":force}))
    deep,meta,deep_partial=_deep_excel(package,root,worksheets,coordinate_unsafe_parts)
    findings.extend(deep)
    return {"status":"partial" if missing or unsupported or not sheets or deep_partial or structure_partial else "observed",
            "findings":findings,"metadata":{"sheet_reference_count":len(sheets),"worksheet_parts_observed":len(visited),
            "cell_count":cells,"formula_element_count":explicit_formulas,"cached_error_type_count":errors,**structure_counts,**meta},
            "limitations":["Đếm node/cờ và xét token công thức trong bộ nhớ có giới hạn; không xuất công thức/tên/path/connection string, không xác minh cache.",
                           "Chỉ nhận mẫu vòng A1 trực tiếp đơn giản, không giải dependencies/range/shared/array/cross-sheet hoặc dynamic formula; không phát hiện mọi vòng.",
                           "Dấu hiệu volatile, style và phạm vi là advisory, không chứng minh lỗi hoặc mức cải thiện; chỉ kiểm các quan hệ query/pivot OOXML nối trực tiếp hoặc qua table.",
                           "Không thay thế 171 mục chẩn đoán của ExcelOptimizer v0.7.0; baseline giữ riêng."]}

