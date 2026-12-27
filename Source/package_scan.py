"""Bounded OOXML OPC package inspector; never extracts or follows relationships."""
from __future__ import annotations
from pathlib import Path
import posixpath
import re
import stat
import struct
import unicodedata
from urllib.parse import unquote, urlsplit
import zipfile
from xml.parsers import expat
from xml.etree import ElementTree as ET
from common import ScanBlocked, finding, Limits, validate_limits, open_input, file_hash, check_unchanged, make_report, lock_finding

CT_NS="http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS="http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_REL_PREFIXES=("http://schemas.openxmlformats.org/officeDocument/2006/relationships/","http://purl.oclc.org/ooxml/officeDocument/relationships/")
MAIN_SUFFIX={
    "xlsx":"excel","xlsm":"excel","xlsb":"excel","xls":"excel",
    "docx":"word","docm":"word","doc":"word",
    "pptx":"powerpoint","pptm":"powerpoint","ppt":"powerpoint",
    "vsdx":"visio","vsdm":"visio","vsd":"visio","accdb":"access","mdb":"access","pub":"publisher"
}
OOXML={"xlsx","xlsm","docx","docm","pptx","pptm","xlsb","vsdx","vsdm"}
CFB=b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

def block(message,code="PKG-001"):
    raise ScanBlocked(message,code)

def _segment(s):
    # Strict percent decoding, protect against encoded separators/dot aliases.
    if not s or re.search(r"%(?![0-9a-fA-F]{2})",s):
        block("Tên thành phần OPC không hợp lệ.","PKG-002")
    try: decoded=unquote(s,encoding="utf-8",errors="strict")
    except UnicodeError: block("Tên OPC không phải UTF-8 hợp lệ.","PKG-002")
    if (decoded in (".","..") or any(c in decoded for c in ("/","\\",":","?","#","%")) or
        decoded.endswith(("."," ")) or re.fullmatch(r"(?:con|prn|aux|nul|com[1-9]|lpt[1-9])",decoded.split(".")[0],re.I) or any(ord(c)<32 or ord(c)==127 for c in decoded)):
        block("Tên thành phần OPC chứa alias hoặc đường dẫn không an toàn.","PKG-002")
    return unicodedata.normalize("NFC",decoded)

def _member_key(name):
    if not name or name.startswith("/") or name.endswith("/") or "\\" in name:
        block("Đường dẫn ZIP không phải part OPC hợp lệ.","PKG-002")
    return "/".join(_segment(s) for s in name.split("/")).casefold()

def _resolve(owner,target):
    if not isinstance(target,str) or not target or target.startswith("//") or len(target)>4096 or "\\" in target:
        block("Relationship nội bộ không hợp lệ.","PKG-006")
    try: u=urlsplit(target)
    except ValueError: block("Relationship nội bộ không hợp lệ.","PKG-006")
    if u.scheme or u.netloc or u.query or u.fragment:
        block("Relationship nội bộ chứa URI ngoài phạm vi.","PKG-006")
    stack=[] if target.startswith("/") else [_segment(s) for s in posixpath.dirname(owner).split("/") if s]
    # OPC permits literal relative parent segments within package.
    for raw in target.lstrip("/").split("/"):
        if raw=="..":
            if not stack: block("Relationship thoát khỏi package.","PKG-006")
            stack.pop()
        elif raw==".":
            continue
        else: stack.append(_segment(raw))
    if not stack: block("Relationship có đích rỗng.","PKG-006")
    return "/".join(stack).casefold()

def _eocd(f,size,limits):
    # Preflight central directory size and count before ZipFile allocates entries.
    take=min(size,65557);f.seek(size-take);tail=f.read(take)
    idx=tail.rfind(b"PK\x05\x06")
    if idx<0 or len(tail)-idx<22: block("Không tìm thấy EOCD ZIP.")
    _sig,disk,cd_disk,on_disk,count,cd_size,cd_offset,comment=struct.unpack("<4s4H2LH",tail[idx:idx+22])
    absolute=size-take+idx
    if idx+22+comment!=len(tail) or disk or cd_disk or count!=on_disk or cd_offset+cd_size!=absolute:
        block("ZIP nhiều đĩa, tiền tố/đuôi dữ liệu hoặc cấu trúc EOCD không hỗ trợ.")
    if count in (0,65535) or cd_size==0xffffffff or cd_offset==0xffffffff:
        block("ZIP64 hoặc ZIP rỗng không hỗ trợ.","PKG-003")
    if count>limits.max_entries or cd_size>limits.max_central_bytes:
        block("Central directory vượt giới hạn.","PKG-003")
    f.seek(0)
    return count

def _safe_xml(raw,limits,remaining):
    n=0;depth=0
    p=expat.ParserCreate()
    def reject(*_):block("DTD/entity không được phép.","PKG-008")
    def start(*_):
        nonlocal n,depth
        n+=1;depth+=1
        if n>limits.max_xml_nodes or n>remaining or depth>limits.max_xml_depth:
            block("XML vượt giới hạn node/depth.","PKG-003")
    def end(*_):
        nonlocal depth
        depth-=1
    p.StartDoctypeDeclHandler=reject
    p.EntityDeclHandler=reject
    p.ExternalEntityRefHandler=reject
    p.StartElementHandler=start;p.EndElementHandler=end
    try:
        p.Parse(raw,True)
        return ET.fromstring(raw),n
    except (expat.ExpatError,ET.ParseError,ValueError):
        block("Part XML không hợp lệ.","PKG-008")

class Package:
    def __init__(self,z,limits,expected_count):
        self.z=z;self.limits=limits
        self._aliases={}; self._infos={}; self._xml={}
        self._xml_bytes=0;self._nodes=0
        self.findings=[];self.metadata={}
        self.main_part=None
        self.relationships={};self.content_types={}
        infos=z.infolist()
        if len(infos)!=expected_count or len(infos)>limits.max_entries:
            block("Số part ZIP không khớp EOCD.","PKG-001")
        total=0
        for i in infos:
            # Recognize harmless ZIP directory markers, do not treat as parts.
            if i.orig_filename!=i.filename:
                block("ZIP member có ký tự NUL hoặc tên biến đổi.","PKG-002")
            if i.is_dir():
                marker=i.filename[:-1]
                key=_member_key(marker)
                if i.file_size!=0 or i.flag_bits&1 or stat.S_ISLNK(i.external_attr>>16) or i.external_attr&0x400:
                    block("Marker thư mục ZIP không an toàn.","PKG-002")
                if key in self._aliases:block("Part ZIP trùng tên/alias.","PKG-002")
                self._aliases[key]=None
                continue
            key=_member_key(i.filename)
            if key in self._aliases:block("Part ZIP trùng tên/alias.","PKG-002")
            mode=stat.S_IFMT(i.external_attr>>16)
            if mode not in (0,stat.S_IFREG) or i.external_attr&0x400:
                block("ZIP chứa link, reparse hoặc mục đặc biệt.","PKG-002")
            if i.flag_bits&1:
                block("ZIP mã hóa không hỗ trợ.","PKG-010")
            if i.compress_type not in (zipfile.ZIP_STORED,zipfile.ZIP_DEFLATED):
                block("Phương thức nén không hỗ trợ.","PKG-003")
            if i.file_size>limits.max_member_bytes or (i.file_size and not i.compress_size) or (
                i.file_size>i.compress_size*limits.max_compression_ratio
            ):
                block("Part ZIP vượt giới hạn kích thước/tỷ lệ nén.","PKG-003")
            total+=i.file_size
            if total>limits.max_total_uncompressed_bytes:
                block("Tổng kích thước giải nén vượt giới hạn.","PKG-003")
            self._aliases[key]=i.filename;self._infos[i.filename]=i
        # A part cannot also be an ancestor directory of another part.
        for key,value in self._aliases.items():
            if value is None:continue
            segments=key.split("/")
            if any(self._aliases.get("/".join(segments[:i])) is not None for i in range(1,len(segments))):
                block("Part ZIP trùng vai trò thư mục cha.","PKG-002")
        self.names=frozenset(self._infos)
        if "[Content_Types].xml" not in self.names:
            block("Thiếu [Content_Types].xml.","PKG-004")
        # Stream every part once; CRC and actual lengths checked before analysis.
        actual=0
        for name,i in self._infos.items():
            seen=0
            with z.open(i,"r") as f:
                while True:
                    chunk=f.read(65536)
                    if not chunk:break
                    seen+=len(chunk);actual+=len(chunk)
                    if seen>i.file_size or actual>limits.max_total_uncompressed_bytes:
                        block("Dữ liệu thực vượt giới hạn khai báo.","PKG-003")
            if seen!=i.file_size:block("Kích thước part không khớp.","PKG-001")
        self.metadata.update(member_count=len(self.names),expanded_bytes=actual)
        self._prepare_content_types()
        self._prepare_relationships()
        # Parse all known XML + XML-typed parts even if currently not used by UI.
        for name in sorted(self.names):
            ct=self.content_types.get(name,"").lower()
            if name.lower().endswith((".xml",".rels")) or ct.endswith("+xml") or ct in ("application/xml","text/xml"):
                self.xml(name)
        root=self.relationships.get("",[])
        mains=[r for r in root if r["type"] in {prefix+"officeDocument" for prefix in OFFICE_REL_PREFIXES}]
        if len(mains)!=1 or mains[0]["external"] or mains[0]["target"] not in self.names:
            block("Không xác định duy nhất main document qua root relationships.","PKG-005")
        self.main_part=mains[0]["target"]
        self._security()

    def xml(self,name):
        if name in self._xml:return self._xml[name]
        if name not in self.names:block("Thiếu part XML được yêu cầu.","PKG-008")
        i=self._infos[name]
        if i.file_size>self.limits.max_xml_bytes or self._xml_bytes+i.file_size>self.limits.max_total_xml_bytes:
            block("XML vượt giới hạn dung lượng.","PKG-003")
        raw=self.z.read(i)
        value,n=_safe_xml(raw,self.limits,self.limits.max_total_xml_nodes-self._nodes)
        self._xml_bytes+=len(raw);self._nodes+=n;self._xml[name]=value
        return value

    def _prepare_content_types(self):
        root=self.xml("[Content_Types].xml")
        if root.tag!="{"+CT_NS+"}Types":block("Sai namespace hoặc root Content Types.","PKG-004")
        defaults={};overrides={}
        for e in root:
            ct=e.get("ContentType")
            if not ct or len(ct)>512:
                block("Content Type không hợp lệ.","PKG-004")
            if e.tag=="{"+CT_NS+"}Default":
                ext=e.get("Extension","").casefold()
                if not re.fullmatch(r"[a-z0-9]{1,32}",ext) or ext in defaults:
                    block("Default Content Type trùng hoặc không hợp lệ.","PKG-004")
                defaults[ext]=ct
            elif e.tag=="{"+CT_NS+"}Override":
                raw=e.get("PartName","")
                if not raw.startswith("/"):
                    block("Override PartName không tuyệt đối trong package.","PKG-004")
                key=_member_key(raw[1:])
                if key in overrides or not self._aliases.get(key):
                    block("Override Content Type trùng hoặc thiếu part.","PKG-004")
                overrides[key]=ct
            else: block("Content Types chứa node không hỗ trợ.","PKG-004")
        missing=0
        for name,i in self._infos.items():
            if name=="[Content_Types].xml":continue
            ext=name.rsplit(".",1)[-1].casefold() if "." in name else ""
            ct=overrides.get(_member_key(name),defaults.get(ext))
            if ct:self.content_types[name]=ct
            else:missing+=1
        if missing:
            self.findings.append(finding("PKG-004","high","Có part thiếu Content Type.",
                                         "Kiểm tra nguồn hoặc bản sao hợp lệ; không tự sửa.",{"count":missing}))
        self.metadata["missing_content_type_count"]=missing

    def _prepare_relationships(self):
        broken=orphans=external=0
        for name in sorted(self.names):
            if not name.lower().endswith(".rels"):continue
            if name=="_rels/.rels":owner=""
            elif name.startswith("_rels/") and "/" not in name[len("_rels/"):]:
                owner=name[len("_rels/"):-5]
            elif "/_rels/" in name:
                prefix,leaf=name.rsplit("/_rels/",1)
                if "/" in leaf or not leaf.endswith(".rels"):
                    block("Vị trí part relationships không đúng.","PKG-006")
                owner=prefix+"/"+leaf[:-5]
            else:
                block("Vị trí part relationships không đúng.","PKG-006")
            if owner and owner not in self.names:orphans+=1
            if owner in self.relationships:block("Relationships owner trùng.","PKG-006")
            root=self.xml(name)
            if root.tag!="{"+REL_NS+"}Relationships":
                block("Sai namespace/root Relationships.","PKG-006")
            records=[];ids=set()
            for e in root:
                if e.tag!="{"+REL_NS+"}Relationship":
                    block("Relationships chứa phần tử không hỗ trợ.","PKG-006")
                rid=e.get("Id","");typ=e.get("Type","");target=e.get("Target","");mode=e.get("TargetMode","Internal")
                if not rid or len(rid)>256 or rid in ids or not typ or len(typ)>1024 or not target or len(target)>4096:
                    block("Relationship ID/type/target không hợp lệ.","PKG-006")
                ids.add(rid)
                if mode=="External":
                    external+=1;normalized=None
                elif mode=="Internal":
                    key=_resolve(owner,target)
                    normalized=self._aliases.get(key)
                    if normalized is None:
                        broken+=1
                        # Keep internal missing target as normalized key for domain count.
                        normalized=key
                else:block("Relationship TargetMode không hỗ trợ.","PKG-006")
                records.append({"id":rid,"type":typ,"external":mode=="External","target":normalized})
            self.relationships[owner]=records
        self.metadata.update(external_relationship_count=external,broken_relationship_count=broken,orphan_relationship_count=orphans)
        if broken or orphans:
            self.findings.append(finding("PKG-006","high","Có relationship nội bộ thiếu đích hoặc owner.",
                                         "Kiểm tra bản sao hợp lệ; không tái tạo đích theo phỏng đoán.",
                                         {"missing_targets":broken,"orphan_owners":orphans}))

    def _security(self):
        macro=signature=embedded=active=0
        for name in self.names:
            n=name.casefold(); ct=self.content_types.get(name,"").casefold()
            macro+=int("vbaproject" in n or "vba" in ct or "macrosheet" in ct or "macroenabled" in ct)
            signature+=int(n.startswith("_xmlsignatures/") or "digital-signature" in ct)
            embedded+=int("/embeddings/" in n or "oleobject" in ct)
            active+=int("/activex/" in n or "activex" in ct)
        external=self.metadata["external_relationship_count"]
        self.metadata.update(macro_indicators=macro,signature_indicators=signature,embedded_indicators=embedded,activex_indicators=active)
        if macro or signature or embedded or active or external:
            self.findings.append(finding("PKG-010","warning","Có dấu hiệu nội dung thực thi, chữ ký, liên kết ngoài hoặc nhúng.",
                                         "Không mở hoặc chạy nội dung; chỉ khảo sát tĩnh. Giữ nguyên bảo vệ.",
                                         {"macro":macro,"signature":signature,"embedded":embedded,"activex":active,"external":external}))

def _main_app(ct):
    x=ct.casefold()
    if ("spreadsheetml" in x or "ms-excel" in x) and ".main" in x:return "excel"
    if ("wordprocessingml" in x or "ms-word" in x) and ".main" in x:return "word"
    if ("presentationml" in x or "ms-powerpoint" in x) and ".main" in x:return "powerpoint"
    if "visio" in x:return "visio"
    return "unknown"

MAIN_CONTENT_TYPES={
    "xlsx":"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    "xlsm":"application/vnd.ms-excel.sheet.macroenabled.main+xml",
    "xlsb":"application/vnd.ms-excel.sheet.binary.macroenabled.main",
    "docx":"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    "docm":"application/vnd.ms-word.document.macroenabled.main+xml",
    "pptx":"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    "pptm":"application/vnd.ms-powerpoint.presentation.macroenabled.main+xml",
    "vsdx":"application/vnd.ms-visio.drawing.main+xml",
    "vsdm":"application/vnd.ms-visio.drawing.macroenabled.main+xml",
}

def scan_file(path,limits=None):
    app="unknown";fmt="unknown";source=None;lim=None
    try:
        lim=validate_limits(limits)
        fmt=Path(path).suffix.lower().lstrip(".")
        app=MAIN_SUFFIX.get(fmt,"unknown")
        if app=="unknown":
            return make_report(app,"unknown","unsupported",findings=[finding("PKG-012","info","Định dạng chưa hỗ trợ.","Chọn fixture Office đúng định dạng.")],limits=lim)
        with open_input(path,lim.max_file_bytes) as (f,before,p):
            digest,size=file_hash(f,lim.max_file_bytes)
            source={"name":"selected."+fmt,"size_bytes":size,"sha256":digest}
            sig=f.read(8);f.seek(0)
            if sig==CFB or fmt not in OOXML:
                result=make_report(app,fmt,"unsupported",findings=[finding("PKG-010","info","Định dạng nhị phân cũ hoặc OLE/mã hóa chưa phân tích.",
                                "Không coi là ZIP hỏng; dùng hướng dẫn khôi phục chính thức, không mở tự động.")],
                                source=source,limits=lim,coverage={"container":"UNSUPPORTED","domain":"NOT_RUN"})
            else:
                expected=_eocd(f,size,lim)
                with zipfile.ZipFile(f) as z:
                    pack=Package(z,lim,expected)
                    actual_app=_main_app(pack.content_types.get(pack.main_part,""))
                    if actual_app!=app or pack.content_types.get(pack.main_part,"").casefold()!=MAIN_CONTENT_TYPES[fmt]:
                        block("Loại main part không khớp phần mở rộng.","PKG-012")
                    if fmt in ("xlsb","vsdx","vsdm"):
                        domain={"status":"unsupported","findings":[],"metadata":{},
                                "limitations":["Phân tích nghiệp vụ định dạng này chưa có."]}
                    elif app=="excel":
                        from excel_scan import analyze_excel
                        domain=analyze_excel(pack)
                    else:
                        from document_scan import analyze_document
                        domain=analyze_document(pack,app)
                        # v0.3 supplemental Word/PPT checks use the same
                        # already-bounded Package model and cumulative XML
                        # budget. Do not run if baseline is blocked/unsupported.
                        if app in ("word", "powerpoint") and domain.get("status") in ("observed", "partial"):
                            from word_powerpoint_advisor import analyze_word_powerpoint
                            extra=analyze_word_powerpoint(pack,app)
                            if type(extra) is not dict or set(extra)!={"status","findings","metadata","limitations"}:
                                block("Kết quả kiểm bổ sung không hợp lệ.","PKG-008")
                            ext_status=extra.get("status")
                            if ext_status not in ("observed","partial","blocked","unsupported") or type(extra["findings"]) is not list or type(extra["metadata"]) is not dict or type(extra["limitations"]) is not list:
                                block("Trạng thái kiểm bổ sung không hợp lệ.","PKG-008")
                            # Nest rather than overwrite the baseline metadata.
                            # An unavailable supplemental probe never implies
                            # full domain coverage, and blocked remains blocked.
                            merged_status=("blocked" if ext_status=="blocked" else
                                           "partial" if ext_status in ("partial","unsupported") or domain["status"]=="partial"
                                           else "observed")
                            domain={
                                "status": merged_status,
                                "findings": domain.get("findings",[])+extra["findings"],
                                "metadata": {**domain.get("metadata",{}),
                                             "word_powerpoint_supplement_status": ext_status,
                                             "word_powerpoint_supplement": extra["metadata"]},
                                "limitations": domain.get("limitations",[])+extra["limitations"]
                            }
                    status=domain.get("status","partial")
                    if status=="observed" and (pack.metadata["missing_content_type_count"] or pack.metadata["broken_relationship_count"] or pack.metadata["orphan_relationship_count"]):
                        status="partial"
                    result=make_report(app,fmt,status,findings=pack.findings+domain.get("findings",[]),
                                       metadata={**pack.metadata,**domain.get("metadata",{})},limitations=domain.get("limitations",[]),
                                       source=source,limits=lim,coverage={"container":"OBSERVED","domain":status.upper()})
            check_unchanged(f,before,p,digest,lim.max_file_bytes)
            return result
    except ScanBlocked as e:
        code=e.code;message=str(e)
        if code in ("PKG-012","PKG-013") and source:source={**source,"sha256":None}
    except (zipfile.BadZipFile,zipfile.LargeZipFile,OSError,RuntimeError,struct.error,ValueError,ImportError,KeyError,OverflowError,RecursionError):
        code="PKG-001";message="Không thể kiểm tra package trong giới hạn an toàn."
    return make_report(app,fmt,"blocked",findings=[lock_finding() if code=="PKG-013" else finding(code,"high",message,"Giữ nguyên nguồn; dùng fixture hợp lệ hoặc kiểm tra thủ công.")],
                       source=source,limits=lim,coverage={"container":"BLOCKED","domain":"NOT_RUN"})

