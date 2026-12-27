"""R8 synthetic-only OOXML repack lab. No document path accepted from CLI.

This is a strict experiment, not a real-document repair utility or a hostile-
directory security boundary. Only the deterministic in-process fixtures below
are eligible for compression. No Office/COM or network calls.
"""
from __future__ import annotations
from pathlib import Path
from io import BytesIO
import copy
import hashlib
import json
import os
import stat
import tempfile
import zipfile
from common import (Limits, ScanBlocked, _ancestors, _file_key, _guard_path,
                    _is_link, check_unchanged, file_hash, open_input, validate_path)
from package_scan import Package, _eocd, MAIN_CONTENT_TYPES

LAB = Path(__file__).absolute().parent.parent / "Synthetic-Lab-Runs"
NAMES = {"docx": "word/document.xml", "xlsx": "xl/workbook.xml",
         "pptx": "ppt/presentation.xml"}
LIMITS = Limits(max_file_bytes=2*1024*1024, max_entries=32, max_member_bytes=256*1024,
                max_total_uncompressed_bytes=512*1024, max_compression_ratio=200,
                max_xml_bytes=256*1024, max_total_xml_bytes=512*1024,
                max_xml_nodes=10000, max_total_xml_nodes=20000, max_xml_depth=32,
                max_central_bytes=64*1024)
# Public profile: all fixtures are authored in code; no Office-native assets.
PPTX_LIMITS = LIMITS
PPTX_PROFILE_SHA256 = "7fad7969cb7b741a40feb4f076d0c499c673673e5fe0be4c9329e0ab8e4b5aa8"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
OR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
SHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
PPT = "http://schemas.openxmlformats.org/presentationml/2006/main"
DRAW = "http://schemas.openxmlformats.org/drawingml/2006/main"
CORE = "application/vnd.openxmlformats-package.core-properties+xml"
ARCHIVE_COMMENT = b"OFFICE-R8-SYNTHETIC-LAB, not a real Office document"
INFO_FIELDS = ("filename", "orig_filename", "date_time", "comment", "extra",
               "create_system", "create_version", "extract_version", "reserved",
               "flag_bits", "volume", "internal_attr", "external_attr", "CRC", "file_size")

class PublishUnverified(Exception):
    """A final path may exist; never delete it automatically."""

def _sha(raw):
    return hashlib.sha256(raw).hexdigest()

def _xml(data):
    return ('<?xml version="1.0" encoding="UTF-8"?>'+data).encode("utf-8")

def _rels(rows):
    return _xml(f'<Relationships xmlns="{REL}">'+''.join(
        f'<Relationship Id="{i}" Type="{t}" Target="{u}"/>'
        for i,t,u in rows)+'</Relationships>')

def fixture_parts(fmt):
    if type(fmt) is not str or fmt not in NAMES:
        raise ScanBlocked("Unsupported extension", "R8-FORMAT")
    main = NAMES[fmt]
    types = {main: MAIN_CONTENT_TYPES[fmt], "docProps/core.xml": CORE}
    parts = {
        "_rels/.rels": _rels([("rId1",OR+"officeDocument",main),
                           ("rId2",REL+"/metadata/core-properties","docProps/core.xml")]),
        "docProps/core.xml": _xml('<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>R8 deterministic synthetic fixture</dc:title></cp:coreProperties>')
    }
    # Diverse deterministic values, avoid extreme compression ratios.
    tokens = [hashlib.sha256(f"R8-{k:04d}".encode()).hexdigest()[:20] for k in range(150)]
    if fmt == "docx":
        body = ''.join(f'<w:p><w:r><w:t>Fixture row {k} {v}</w:t></w:r></w:p>' for k,v in enumerate(tokens))
        parts[main] = _xml(f'<w:document xmlns:w="{WORD}"><w:body>{body}<w:sectPr/></w:body></w:document>')
    elif fmt == "xlsx":
        parts[main] = _xml(f'<workbook xmlns="{SHEET}" xmlns:r="{OR[:-1]}"><sheets><sheet name="Fixture" sheetId="1" r:id="rId1"/></sheets></workbook>')
        name = "xl/worksheets/sheet1.xml"
        types[name] = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
        parts["xl/_rels/workbook.xml.rels"] = _rels([("rId1",OR+"worksheet","worksheets/sheet1.xml")])
        rows = ''.join(f'<row r="{k}"><c r="A{k}" t="inlineStr"><is><t>{v}</t></is></c><c r="B{k}"><v>{k}</v></c><c r="C{k}"><f>B{k}*2</f><v>{2*k}</v></c></row>' for k,v in enumerate(tokens,1))
        parts[name] = _xml(f'<worksheet xmlns="{SHEET}"><sheetData>{rows}</sheetData></worksheet>')
    elif fmt == "pptx":
        # Independently authored minimal package for byte/ZIP testing only.
        # It deliberately has no Office default master, theme, layout or images.
        # This is not a native-openable presentation claim.
        name = "ppt/slides/slide1.xml"
        types[name] = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
        parts[main] = _xml(f'<p:presentation xmlns:p="{PPT}" xmlns:r="{OR[:-1]}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>')
        parts["ppt/_rels/presentation.xml.rels"] = _rels([("rId1",OR+"slide","slides/slide1.xml")])
        body = ''.join(f'<a:p><a:r><a:t>Public synthetic row {k} {v}</a:t></a:r></a:p>' for k,v in enumerate(tokens))
        parts[name] = _xml(f'<p:sld xmlns:p="{PPT}" xmlns:a="{DRAW}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name="Synthetic group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Synthetic text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{body}</p:txBody></p:sp></p:spTree></p:cSld></p:sld>')
    ct = _xml(f'<Types xmlns="{CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+''.join(f'<Override PartName="/{name}" ContentType="{content}"/>' for name,content in types.items())+'</Types>')
    return {"[Content_Types].xml": ct, **parts}

def _archive(fmt, parts=None, compression=zipfile.ZIP_STORED):
    fixture = fixture_parts(fmt) if parts is None else parts
    f = BytesIO()
    with zipfile.ZipFile(f, "w", allowZip64=False) as z:
        z.comment = ARCHIVE_COMMENT
        for k,v in fixture.items():
            i = zipfile.ZipInfo(k, (2026,12,26,0,0,0))
            i.create_system = 3
            i.external_attr = (stat.S_IFREG | 0o600) << 16
            i.internal_attr = 1
            i.comment = b"R8 fixture"
            z.writestr(i, v, compress_type=compression, compresslevel=6)
    return f.getvalue()

def inspect_archive(raw, fmt):
    if type(fmt) is not str or fmt not in NAMES:
        raise ScanBlocked("Unsupported extension", "R8-FORMAT")
    if type(raw) is not bytes or not 4 <= len(raw) <= LIMITS.max_file_bytes or raw[:4] != b"PK\x03\x04":
        raise ScanBlocked("Unsupported/non-ZIP/encrypted/oversize input", "R8-FORMAT")
    f = BytesIO(raw)
    limits = PPTX_LIMITS if fmt=="pptx" else LIMITS
    try:
        count = _eocd(f,len(raw),limits)
        with zipfile.ZipFile(f,"r") as z:
            pack = Package(z,limits,count)
            if (pack.main_part != NAMES[fmt] or
                pack.content_types.get(pack.main_part,"").casefold() != MAIN_CONTENT_TYPES[fmt]):
                raise ScanBlocked("Main type mismatch", "R8-FORMAT")
            indicators = ("macro_indicators","signature_indicators","embedded_indicators",
                          "activex_indicators","external_relationship_count",
                          "broken_relationship_count","orphan_relationship_count","missing_content_type_count")
            if any(pack.metadata.get(k,None) != 0 for k in indicators):
                raise ScanBlocked("Active/signed/external/incomplete package","R8-PROTECTED")
            # Reject ZIP metadata not represented by this narrow profile.
            # All unfamiliar parts, attributes, relationships and XML content
            # fail closed via the exact fixture map below.
            infos = z.infolist()
            if (len(infos)!=len(pack.names) or any(i.is_dir() or i.flag_bits or i.extra or
                    i.filename != i.orig_filename or not i.filename.isascii()
                    or i.create_system != 3 or i.external_attr != ((stat.S_IFREG | 0o600)<<16)
                    or i.internal_attr != 1 or i.volume or i.reserved
                    for i in infos) or z.comment != ARCHIVE_COMMENT):
                raise ScanBlocked("Unknown ZIP wrapper metadata","R8-METADATA")
            expected = fixture_parts(fmt)
            if list(expected) != [i.filename for i in infos]:
                raise ScanBlocked("Unknown or missing package part/order","R8-FIXTURE")
            parts = {}
            for i in infos:
                part = z.read(i)
                if part != expected[i.filename]:
                    # Includes protection, IRM, modified formulas, tags,
                    # hidden content and unrecognized metadata, by construction.
                    raise ScanBlocked("Not exact generated synthetic part content","R8-FIXTURE")
                parts[i.filename] = _sha(part)
            return {"parts": parts, "members": [tuple(getattr(i,k) for k in INFO_FIELDS)
                           for i in infos], "comment": z.comment,
                    "relationships": pack.relationships, "types": pack.content_types,
                    "methods": tuple(i.compress_type for i in infos)}
    except (OSError,ValueError,RuntimeError,zipfile.BadZipFile,NotImplementedError) as exc:
        raise ScanBlocked("Unsupported/malformed ZIP wrapper","R8-PACKAGE") from exc

def repack_bytes(raw,fmt):
    # Exact generated-profile pin before package parsing; no broader user file
    # acceptance for any input format.
    if type(raw) is not bytes or raw != _archive(fmt):
        raise ScanBlocked("Source archive is not exact generated stored fixture", "R8-FIXTURE")
    if fmt=="pptx" and _sha(raw)!=PPTX_PROFILE_SHA256:
        raise ScanBlocked("Public PPTX fixture pin mismatch", "R8-FIXTURE")
    before = inspect_archive(raw,fmt)
    f = BytesIO()
    with zipfile.ZipFile(BytesIO(raw),"r") as source, zipfile.ZipFile(f,"w",allowZip64=False) as output:
        output.comment = source.comment
        for i in source.infolist():
            output.writestr(copy.copy(i),source.read(i),compress_type=zipfile.ZIP_DEFLATED,compresslevel=6)
    result = f.getvalue()
    after = inspect_archive(result,fmt)
    if ({k:v for k,v in before.items() if k!="methods"} !=
            {k:v for k,v in after.items() if k!="methods"} or
            after["methods"] != (zipfile.ZIP_DEFLATED,)*len(after["members"])):
        raise ScanBlocked("Part or metadata changed","R8-VERIFY")
    if len(result) >= len(raw):
        raise ScanBlocked("No smaller output; no publish","R8-NOSAVING")
    return result

def _known_parent(p):
    root,_ = validate_path(LAB,directory=True)
    parent,st = validate_path(p,directory=True)
    if parent.parent != root or not parent.name.startswith("run-") or not st.st_ino:
        raise ScanBlocked("Only private synthetic run directory under lab","R8-PATH")
    return _file_key(st),_ancestors(parent)

def _ensure_parent(p,key,anc):
    if _known_parent(p)!=(key,anc):
        raise ScanBlocked("Run directory changed","R8-PATH")

def _read_exact(p,payload):
    with open_input(p,LIMITS.max_file_bytes) as (f,before,path):
        digest,n = file_hash(f,LIMITS.max_file_bytes)
        if n!=len(payload) or digest!=_sha(payload):
            raise ScanBlocked("File content != prepared bytes","R8-VERIFY")
        check_unchanged(f,before,path,digest,LIMITS.max_file_bytes)
        return _file_key(before),before.identity

def _publish(payload,target,preflight=lambda:None):
    """Fully verified staged bytes then atomic no-replace link, no rollback delete.
    On post-publish failure return explicit unverified state via exception.
    """
    p = Path(target)
    if p.name not in {f"{prefix}.{fmt}" for prefix in ("source","repacked") for fmt in NAMES}:
        raise ScanBlocked("Unsupported output path","R8-PATH")
    key,anc = _known_parent(p.parent)
    try:
        p.lstat()
    except FileNotFoundError:
        pass
    else:
        raise ScanBlocked("Destination exists","R8-EXISTS")
    tmp = fd = own = None
    published = False
    try:
        fd,name = tempfile.mkstemp(prefix=".r8-",suffix=".tmp",dir=p.parent)
        tmp = Path(name)
        st = os.fstat(fd)
        own = _file_key(st)
        if not st.st_ino or st.st_nlink!=1 or not stat.S_ISREG(st.st_mode) or _is_link(st):
            raise ScanBlocked("Staging identity unknown","R8-PATH")
        stream = os.fdopen(fd,"wb"); fd=None
        with stream as f:
            if f.write(payload)!=len(payload):
                raise ScanBlocked("Short staging write","R8-VERIFY")
            f.flush(); os.fsync(f.fileno())
            if _file_key(os.fstat(f.fileno()))!=own:
                raise ScanBlocked("Staging identity changed","R8-PATH")
        observed,identity = _read_exact(tmp,payload)
        if observed!=own:
            raise ScanBlocked("Staging replaced","R8-PATH")
        _ensure_parent(p.parent,key,anc)
        preflight()
        _,st = _guard_path(tmp)
        if st.identity!=identity or _file_key(st)!=own:
            raise ScanBlocked("Staging changed before commit","R8-PATH")
        _ensure_parent(p.parent,key,anc)
        os.link(tmp,p,follow_symlinks=False) # same volume, no overwrite
        published = True
        for entry in (tmp,p):
            st = entry.lstat()
            if (_file_key(st)!=own or _is_link(st) or not stat.S_ISREG(st.st_mode)
                or st.st_size!=len(payload) or st.st_nlink!=2):
                raise PublishUnverified("Published path identity unknown; retained")
    except BaseException as exc:
        if published and not isinstance(exc,PublishUnverified):
            raise PublishUnverified("Output may exist; verification failed; retained") from exc
        raise
    finally:
        if fd is not None:
            os.close(fd)
        if tmp is not None and own is not None:
            try:
                _ensure_parent(p.parent,key,anc)
                st = tmp.lstat()
                if _file_key(st)!=own or _is_link(st) or not stat.S_ISREG(st.st_mode):
                    raise ScanBlocked("Unverified temp: retained","R8-PATH")
                tmp.unlink() # only same owned, verified temporary file
            except FileNotFoundError:
                if published:
                    raise PublishUnverified("Staging path disappeared; final retained")
            except (OSError, ScanBlocked) as exc:
                if published:
                    raise PublishUnverified("Temp cleanup unverified; final retained") from exc
                raise
    try:
        _ensure_parent(p.parent,key,anc)
        final,_ = _read_exact(p,payload)
        if final!=own:
            raise PublishUnverified("Final file replaced; retained")
    except (OSError,ScanBlocked) as exc:
        raise PublishUnverified("Final verification failed; retained") from exc

def run_fixture(run_dir,fmt):
    if fmt not in NAMES:
        raise ScanBlocked("Unsupported format","R8-FORMAT")
    directory=Path(run_dir)
    _known_parent(directory)
    source=directory/f"source.{fmt}"
    target=directory/f"repacked.{fmt}"
    generated=_archive(fmt)
    _publish(generated,source)
    result_state="VERIFIED_SYNTHETIC_COPY"
    did_publish=False
    try:
        with open_input(source,LIMITS.max_file_bytes) as (f,before,p):
            original_sha,n=file_hash(f,LIMITS.max_file_bytes)
            raw=f.read(LIMITS.max_file_bytes+1)
            if raw!=generated or n!=len(raw):
                raise ScanBlocked("Source no longer exact fixture","R8-FIXTURE")
            packed=repack_bytes(raw,fmt)
            def source_ok():
                check_unchanged(f,before,p,original_sha,LIMITS.max_file_bytes)
            _publish(packed,target,preflight=source_ok)
            did_publish=True
            source_ok()
        _read_exact(target,packed)
    except (OSError,ScanBlocked) as exc:
        if did_publish:
            raise PublishUnverified("Final copy retained; source verification failed") from exc
        raise
    snapshot=inspect_archive(packed,fmt)
    return {"status":result_state,"format":fmt,"source_sha256":original_sha,
        "output_sha256":_sha(packed),"source_bytes":n,"output_bytes":len(packed),
        "parts_verified":len(snapshot["parts"]),"all_part_bytes_equal":True,
        "zip_metadata_profile_equal":True,"source_unchanged":True,
        "native_office":"NOT_RUN","real_documents":"NOT_SUPPORTED"}

def new_run():
    validate_path(LAB,directory=True)
    directory=Path(tempfile.mkdtemp(prefix="run-",dir=LAB))
    _known_parent(directory)
    return directory

if __name__=="__main__":
    import sys
    if sys.argv[1:]!=["demo"]:
        raise SystemExit("Usage: python -B repack_lab.py demo (no user input path)")
    run=new_run()
    records=[]
    try:
        for fmt in NAMES:
            records.append(run_fixture(run,fmt))
    except BaseException as exc:
        print(json.dumps({"status":"INCOMPLETE_OR_UNVERIFIED","run":run.name,
                          "completed":records,"error_type":type(exc).__name__}))
        raise SystemExit(1)
    print(json.dumps({"run":run.name,"records":records},indent=2))

