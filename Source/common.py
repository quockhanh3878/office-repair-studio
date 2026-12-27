"""Shared report and safe local I/O for synthetic-only Office Diagnostics MVP."""
from __future__ import annotations
from contextlib import contextmanager
from dataclasses import dataclass, asdict, fields
from datetime import datetime, timezone
from pathlib import Path
import hashlib
import math
import json
import os
import re
import stat
import tempfile
from stable_file_identity import path_snapshot, fd_snapshot, open_read

class ScanBlocked(Exception):
    def __init__(self, message="Không thể kiểm tra an toàn.", code="PKG-001"):
        super().__init__(message)
        self.code=code

def is_direct_lock(exc):
    cause=getattr(exc,'__cause__',None)
    return (os.name=='nt' and isinstance(exc,ScanBlocked) and exc.code=='PKG-013' and
            isinstance(cause,OSError) and type(getattr(cause,'winerror',None)) is int and cause.winerror in (32,33))


def lock_finding():
    return finding("PKG-013", "high",
                   "Tệp đang bị khóa đọc hoặc chia sẻ (Windows 32/33).",
                   "Đóng cửa sổ đang dùng tệp hoặc chờ tiến trình ghi hoàn tất, rồi chọn Kiểm tra lại. Không cưỡng bức đóng ứng dụng; chưa kết luận tệp hỏng.")


@dataclass(frozen=True)
class Limits:
    max_file_bytes: int = 64*1024*1024
    max_entries: int = 2000
    max_member_bytes: int = 16*1024*1024
    max_total_uncompressed_bytes: int = 128*1024*1024
    max_compression_ratio: int = 200
    max_xml_bytes: int = 8*1024*1024
    max_total_xml_bytes: int = 32*1024*1024
    max_xml_nodes: int = 50000
    max_total_xml_nodes: int = 200000
    max_xml_depth: int = 64
    max_central_bytes: int = 2*1024*1024

def validate_limits(value=None) -> Limits:
    maximum=Limits()
    if value is None:
        return maximum
    if isinstance(value,Limits):
        data=asdict(value)
    elif type(value) is dict:
        data=dict(value)
    else:
        raise ScanBlocked("Giới hạn không hợp lệ.", "PKG-003")
    allowed={f.name for f in fields(Limits)}
    if set(data)-allowed or any(type(v) is not int or not 1<=v<=getattr(maximum,k)
                                for k,v in data.items()):
        raise ScanBlocked("Giới hạn phải là số nguyên dương, không vượt trần MVP.", "PKG-003")
    return Limits(**data)

def finding(code, severity, message, recommendation, evidence=None):
    if not isinstance(code,str) or not re.fullmatch(r"[A-Z][A-Z0-9-]{1,40}",code):
        raise ValueError("Invalid internal finding code")
    if severity not in ("info","warning","high"):
        raise ValueError("Invalid internal severity")
    return {"code":code,"severity":severity,"message":message,
            "recommendation":recommendation,"evidence":evidence or {}}

def make_report(app="unknown", fmt="unknown", status="blocked", evidence_kind="static_package",
                findings=None, metadata=None, limitations=None, source=None, limits=None, coverage=None):
    return {"schema_version":"1","app":app,"format":fmt,"status":status,
            "evidence_kind":evidence_kind,"native_validation":"NOT_RUN",
            "observed_at":datetime.now(timezone.utc).isoformat(),
            "source":source or {"name":None,"size_bytes":None,"sha256":None},
            "coverage":coverage or {"scope":"NOT_RUN"},
            "findings":findings or [],"metadata":metadata or {},
            "limits":asdict(limits) if isinstance(limits,Limits) else {},
            "limitations":list(dict.fromkeys([
                "Prototype chỉ khảo sát tệp hoặc metadata tổng hợp được chọn rõ.",
                "Không mở Office, không tính lại công thức, không xác nhận nội dung nghiệp vụ.",
                "Không có hành động sửa tệp, đổi registry, tài khoản hoặc hệ thống."
            ]+(limitations or []))),
            "auto_repair":False,"modified_files":0}

def _is_link(st):
    # Offline / recall-on-access placeholders may trigger network hydration.
    flags=(getattr(stat,"FILE_ATTRIBUTE_REPARSE_POINT",0x400) |
           getattr(stat,"FILE_ATTRIBUTE_OFFLINE",0x1000) |
           getattr(stat,"FILE_ATTRIBUTE_RECALL_ON_OPEN",0x40000) |
           getattr(stat,"FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS",0x400000))
    return stat.S_ISLNK(st.st_mode) or bool(getattr(st,"st_file_attributes",0)&flags)

@dataclass(frozen=True)
class _GuardedInput:
    # Preserve legacy st_* API. Compare only the same native schema, never
    # path st_ctime against fstat st_ctime on Windows.
    observed: object
    identity: tuple
    ancestors: tuple
    def __getattr__(self,name):
        if name.startswith("st_"):
            return getattr(self.observed,name)
        raise AttributeError(name)

def _ancestors(path):
    keys=[]
    for component in reversed(tuple(path.parents)):
        st=component.lstat()
        if _is_link(st) or not stat.S_ISDIR(st.st_mode) or not st.st_ino:
            raise ScanBlocked("Khong xac minh duoc thu muc cha an toan.","PKG-012")
        keys.append((st.st_dev,st.st_ino))
    return tuple(keys)

def _guard_path(path):
    p,st=validate_path(path)
    parents=_ancestors(p)
    identity=path_snapshot(p,st)
    if _ancestors(p)!=parents:
        raise ScanBlocked("Thu muc cha thay doi khi kiem tra.","PKG-012")
    return p,_GuardedInput(st,identity,parents)

def _guard_current(fd,before,p):
    last,current=_guard_path(p)
    observed=os.fstat(fd)
    if (last!=p or current.ancestors!=before.ancestors or
        current.identity!=before.identity or _is_link(observed) or
        not stat.S_ISREG(observed.st_mode) or observed.st_nlink!=1 or
        fd_snapshot(fd,observed)!=before.identity):
        raise ScanBlocked("Tep nguon thay doi trong qua trinh kiem tra.","PKG-012")

def _windows_path(path: Path):
    if os.name != "nt":
        return
    anchor=path.anchor
    if len(anchor)!=3 or anchor[0] not in "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz" or anchor[1:]!=":"+chr(92):
        raise ScanBlocked("Chi chap nhan duong dan o cuc bo.","PKG-012")
    isreserved=getattr(os.path,"isreserved",None)
    for x in path.parts[1:]:
        device=x.split(".",1)[0].rstrip(" .").casefold()
        if (x.endswith(("."," ")) or ":" in x or
            device in {"conin$","conout$"} or
            re.fullmatch(r"(?:con|prn|aux|nul|com[1-9¹²³]|lpt[1-9¹²³])",device) or
            (isreserved is not None and isreserved(x))):
            raise ScanBlocked("Duong dan Windows co alias/ADS khong duoc ho tro.","PKG-012")
    try:
        import ctypes
        fn=ctypes.windll.kernel32.GetDriveTypeW
        fn.argtypes=[ctypes.c_wchar_p];fn.restype=ctypes.c_uint
        if fn(path.anchor) not in (2,3,6):
            raise ScanBlocked("Chỉ chấp nhận ổ đĩa cục bộ.","PKG-012")
    except ScanBlocked:
        raise
    except Exception as exc:
        raise ScanBlocked("Không xác định được ổ cục bộ.","PKG-012") from exc

def validate_path(path, *, directory=False):
    raw=os.fspath(path)
    if not raw or raw.startswith(("//","\\\\")):
        raise ScanBlocked("Không chấp nhận UNC, WSL hoặc đường dẫn thiết bị.","PKG-012")
    p=Path(raw)
    if not p.is_absolute() or ".." in p.parts:
        raise ScanBlocked("Cần đường dẫn tuyệt đối, không có '..'.","PKG-012")
    _windows_path(p)
    try:
        for component in reversed((p,*p.parents)):
            st=component.lstat()
            if _is_link(st):
                raise ScanBlocked("Không đi theo symlink/junction/reparse hoặc placeholder offline.","PKG-012")
        st=p.lstat()
        if directory:
            if not stat.S_ISDIR(st.st_mode):
                raise ScanBlocked("Thư mục đích không hợp lệ.","PKG-012")
        elif not stat.S_ISREG(st.st_mode) or not st.st_ino or st.st_nlink!=1:
            raise ScanBlocked("Tệp không thông thường, identity/link count không rõ hoặc hardlink.","PKG-012")
    except OSError as exc:
        raise ScanBlocked("Không thể kiểm metadata đường dẫn đã chọn.","PKG-012") from exc
    return p,st

@contextmanager
def open_input(path,max_bytes):
    fd=None
    try:
        p,before=_guard_path(path)
        if before.st_size>max_bytes:
            raise ScanBlocked("Tep vuot gioi han dung luong dau vao.","PKG-003")
        flags=os.O_RDONLY|getattr(os,"O_BINARY",0)|getattr(os,"O_NOFOLLOW",0)
        fd=open_read(p,flags)
        _guard_current(fd,before,p)
        with os.fdopen(fd,"rb") as f:
            fd=None
            yield f,before,p
            # Also checks a context used solely as a batch identity pin.
            _guard_current(f.fileno(),before,p)
    except OSError as exc:
        # Only direct native sharing/byte-range lock evidence, not EACCES,
        # missing files or identity guard failures. Never retry/bypass here.
        if os.name=="nt" and type(getattr(exc,"winerror",None)) is int and exc.winerror in (32,33):
            raise ScanBlocked("Tệp đang bị khóa đọc hoặc chia sẻ (Windows 32/33).","PKG-013") from exc
        raise ScanBlocked("Khong the doc/xac minh tep da chon.","PKG-012") from exc
    finally:
        if fd is not None: os.close(fd)

def file_hash(f,max_bytes):
    f.seek(0); h=hashlib.sha256(); n=0
    while True:
        chunk=f.read(65536)
        if not chunk: break
        n+=len(chunk)
        if n>max_bytes:raise ScanBlocked("Đầu vào thay đổi hoặc vượt giới hạn.","PKG-003")
        h.update(chunk)
    f.seek(0)
    return h.hexdigest(),n

def check_unchanged(f,before,p,expected,max_bytes):
    digest,n=file_hash(f,max_bytes)
    try:
        _guard_current(f.fileno(),before,p)
    except OSError as exc:
        raise ScanBlocked("Khong xac minh lai duoc nguon.","PKG-012") from exc
    if digest!=expected or n!=before.st_size:
        raise ScanBlocked("SHA nguon thay doi trong qua trinh kiem tra.","PKG-012")

MAX_REPORT_BYTES = 16 * 1024 * 1024

def _serialize_report(data):
    """Complete bounded serialization before creating any output file."""
    result = bytearray()
    try:
        encoder = json.JSONEncoder(ensure_ascii=False, indent=2, allow_nan=False)
        for chunk in encoder.iterencode(data):
            if len(chunk) > MAX_REPORT_BYTES:
                raise ScanBlocked("Báo cáo vượt giới hạn.", "PKG-012")
            part = chunk.encode("utf-8", "strict")
            if len(result) + len(part) + 1 > MAX_REPORT_BYTES:
                raise ScanBlocked("Báo cáo vượt giới hạn.", "PKG-012")
            result.extend(part)
        result.extend(b"\n")
        return bytes(result)
    except (ValueError, TypeError, UnicodeError, RecursionError, MemoryError) as exc:
        raise ScanBlocked("Không thể tuần tự hóa báo cáo hợp lệ.", "PKG-012") from exc

def _file_key(st):
    return (st.st_dev, st.st_ino)

def write_report(data,target):
    """Publish complete JSON atomically without replacing an existing path.

    Same-directory exclusive temp + fsync + hardlink (no-replace) commit.
    Fail closed if the filesystem cannot provide that operation; no fallback
    to replace, truncate, or direct final-file writes. Directory fsync/native
    Windows behavior is not guaranteed. The user-space guards do not defend
    against an adversary replacing paths concurrently.
    """
    try:
        p = Path(target)
        if not p.is_absolute() or ".." in p.parts or p.suffix.lower() != ".json":
            raise ScanBlocked("Chọn đường dẫn tuyệt đối tới báo cáo JSON mới.", "PKG-012")
        _windows_path(p)
        parent, parent_before = validate_path(p.parent, directory=True)
        parent_chain = _ancestors(parent)
        if not parent_before.st_ino:
            raise ScanBlocked("Không xác minh được thư mục báo cáo.", "PKG-012")
        try:
            p.lstat()
        except FileNotFoundError:
            pass
        else:
            raise ScanBlocked("Báo cáo đã tồn tại, không ghi đè.", "PKG-012")
        payload = _serialize_report(data)
    except (OSError, TypeError, ValueError) as exc:
        raise ScanBlocked("Không tạo được báo cáo mới; không ghi đè.", "PKG-012") from exc

    fd = None
    tmp = None
    key = None
    published = False
    payload_digest = hashlib.sha256(payload).hexdigest()
    try:
        fd, name = tempfile.mkstemp(prefix=".office-report-", suffix=".tmp", dir=parent)
        tmp = Path(name)
        initial = os.fstat(fd)
        key = _file_key(initial)
        if not initial.st_ino or not stat.S_ISREG(initial.st_mode) or _is_link(initial) or initial.st_nlink != 1 or tmp.parent != parent:
            raise ScanBlocked("Không xác minh được tệp tạm riêng.", "PKG-012")
        f = os.fdopen(fd, "wb")
        fd = None
        with f:
            if f.write(payload) != len(payload):
                raise ScanBlocked("Ghi báo cáo tạm không đầy đủ.", "PKG-012")
            f.flush()
            os.fsync(f.fileno())
            written = os.fstat(f.fileno())
            if (_file_key(written)!=key or written.st_size!=len(payload)
                    or _is_link(written) or not stat.S_ISREG(written.st_mode)
                    or written.st_nlink!=1):
                raise ScanBlocked("Tệp tạm thay đổi khi ghi.", "PKG-012")
        _, parent_after = validate_path(parent, directory=True)
        if _file_key(parent_after)!=_file_key(parent_before) or _ancestors(parent)!=parent_chain:
            raise ScanBlocked("Thư mục báo cáo đã thay đổi.", "PKG-012")
        # Read back only the owned temporary synthetic report before commit.
        with open_input(tmp, MAX_REPORT_BYTES) as (f, before, _):
            observed, n = file_hash(f, MAX_REPORT_BYTES)
            if _file_key(before) != key or n != len(payload) or observed != payload_digest:
                raise ScanBlocked("Không xác minh được nội dung báo cáo tạm.", "PKG-012")
            check_unchanged(f, before, tmp, observed, MAX_REPORT_BYTES)
        _, st = _guard_path(tmp)
        if st.identity!=before.identity or st.ancestors!=before.ancestors or _file_key(st)!=key or st.st_size!=len(payload):
            raise ScanBlocked("Tệp tạm không còn đúng định danh.", "PKG-012")
        # Atomic no-replace publication. EEXIST and unsupported filesystems
        # stop; never fall back to os.replace, direct open('w') or overwrite.
        os.link(tmp, p, follow_symlinks=False)
        published = True
        final=p.lstat()
        remaining=tmp.lstat()
        # Creation of an owned hardlink legitimately changes ChangeTime/nlink.
        if (_file_key(final)!=key or _file_key(remaining)!=key or
                _is_link(final) or _is_link(remaining) or
                not stat.S_ISREG(final.st_mode) or not stat.S_ISREG(remaining.st_mode) or
                final.st_size!=len(payload) or remaining.st_size!=len(payload) or
                final.st_nlink!=2 or remaining.st_nlink!=2 or
                _ancestors(parent)!=parent_chain or _file_key(parent.lstat())!=_file_key(parent_before)):
            raise ScanBlocked("Không xác minh được kết quả xuất báo cáo.", "PKG-012")
    except (OSError, ValueError, TypeError, NotImplementedError) as exc:
        raise ScanBlocked("Không thể xuất báo cáo nguyên vẹn bằng thao tác không ghi đè.", "PKG-012") from exc
    finally:
        if fd is not None:
            os.close(fd)
        if tmp is not None and key is not None:
            # Remove only the file we exclusively created and whose identity
            # is still known. Never remove the destination or someone else's
            # path if identity changed.
            try:
                current = tmp.lstat()
            except FileNotFoundError:
                current = None
            if current is not None:
                if (_file_key(current)!=key or _is_link(current) or not stat.S_ISREG(current.st_mode)
                        or _ancestors(parent)!=parent_chain or _is_link(parent.lstat())
                        or _file_key(parent.lstat())!=_file_key(parent_before)):
                    raise ScanBlocked("Không xác minh được tệp tạm để thu dọn.", "PKG-012")
                try:
                    tmp.unlink()
                except OSError as exc:
                    raise ScanBlocked("Không thu dọn được tệp tạm đã xác minh; cần kiểm tra thủ công.", "PKG-012") from exc

    if published:
        # Never delete destination on verification failure. Success requires
        # original key, ordinary file with exactly one link and exact bytes.
        try:
            with open_input(p,MAX_REPORT_BYTES) as (f,final_before,final_path):
                digest,n=file_hash(f,MAX_REPORT_BYTES)
                if (_file_key(final_before)!=key or n!=len(payload) or digest!=payload_digest
                        or _ancestors(parent)!=parent_chain
                        or _file_key(parent.lstat())!=_file_key(parent_before)):
                    raise ScanBlocked("Bao cao da xuat nhung khong xac minh duoc; giu nguyen dich.","PKG-012")
                check_unchanged(f,final_before,final_path,digest,MAX_REPORT_BYTES)
        except OSError as exc:
            raise ScanBlocked("Khong xac minh duoc bao cao da xuat; giu nguyen dich.","PKG-012") from exc

def load_snapshot(path):
    p=Path(path)
    if p.suffix.lower()!=".json" or not (p.name=="snapshot.json" or p.name.endswith("-snapshot.json")):
        raise ScanBlocked("Chọn snapshot.json hoặc *-snapshot.json tổng hợp chuẩn bị riêng.","SNAP-001")
    try:
        with open_input(p,1024*1024) as (f,before,p):
            data=f.read(1024*1024+1)
            if len(data)>1024*1024:raise ScanBlocked("Snapshot vượt 1 MiB.","SNAP-001")
            digest=hashlib.sha256(data).hexdigest()
            def pairs(items):
                out={}
                for k,v in items:
                    if k in out:raise ScanBlocked("Snapshot có khóa trùng.","SNAP-001")
                    out[k]=v
                return out
            def bad(_):raise ScanBlocked("Snapshot chứa số không hữu hạn.","SNAP-001")
            def finite(raw):
                value=float(raw)
                if not math.isfinite(value):bad(raw)
                return value
            obj=json.loads(data.decode("utf-8-sig"),object_pairs_hook=pairs,parse_constant=bad,parse_float=finite)
            stack=[(obj,0)];seen=0
            while stack:
                item,depth=stack.pop();seen+=1
                if depth>32 or seen>10000:raise ScanBlocked("Snapshot vượt giới hạn độ sâu/số node.","SNAP-001")
                if type(item) is dict:stack.extend((v,depth+1) for v in item.values())
                elif type(item) is list:stack.extend((v,depth+1) for v in item)
            if type(obj) is not dict:raise ScanBlocked("Snapshot phải là object JSON.","SNAP-001")
            check_unchanged(f,before,p,digest,1024*1024)
            return obj,{"name":"snapshot.json","size_bytes":len(data),"sha256":digest}
    except (UnicodeError,json.JSONDecodeError,RecursionError,ValueError) as exc:
        raise ScanBlocked("Snapshot không phải JSON hợp lệ hoặc vượt giới hạn.","SNAP-001") from exc

