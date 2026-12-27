"""Office Repair Studio 0.3: synthetic diagnostics and advice, no repair."""
from __future__ import annotations

import argparse
from collections import Counter
import hashlib
import json
import os
from pathlib import Path
import sys
import unicodedata
import re
import math
from urllib.parse import urlsplit

from common import (load_snapshot, write_report, make_report, finding, ScanBlocked,
                    validate_path, open_input, check_unchanged, Limits, lock_finding, is_direct_lock)
from release_info import APP_NAME, RELEASE
from package_scan import scan_file, MAIN_SUFFIX
from catalog import catalog_report, APPS, STATUSES

HERE = Path(__file__).absolute().parent
MAX_BATCH_FILES = 32
MAX_BATCH_DIRECTORY_ENTRIES = 512
MAX_BATCH_TOTAL_BYTES = 128 * 1024 * 1024
MAX_SNAPSHOT_BYTES = 1024 * 1024
MAX_REPAIR_LOG_BYTES = 262144
ADVISOR_MODULES = ("outlook-onedrive", "m365-windows")
RECOVERY_APPS = ("excel", "word", "powerpoint")
_ADVISOR_KEYS = frozenset(("status", "findings", "metadata", "limitations"))
_ADVISOR_PREFIXES = {"generic": ("ECO-",), "recovery": ("RLOG-",), "outlook-onedrive": ("OOD-", "OUTA-", "ODVA-"),
                     "m365-windows": ("M365A-", "WINA-")}
_ADVISOR_HOSTS = frozenset(("support.microsoft.com", "learn.microsoft.com"))
_SAFE_KEY = re.compile(r"[A-Za-z][A-Za-z0-9_-]{0,63}")
_FINDING_CODE = re.compile(r"[A-Z][A-Z0-9-]{1,40}")
_PRIVATE_MARKERS = re.compile(r"(?:[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}|\b[A-Za-z]:[\\/]|\\\\|file://|\beyJ[A-Za-z0-9_-]{20,}|\b[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\b)", re.I)
OUTCOMES = ("observed", "partial", "blocked", "unsupported")
EXIT_STATUS = {"observed": 0, "partial": 0, "blocked": 2, "unsupported": 3}


def _snapshot(path):
    try:
        obj, source = load_snapshot(path)
        from ecosystem_snapshot import analyze_snapshot
        r = analyze_snapshot(obj)
        _validate_advisor_result("generic",r)
        status=r["status"]
        meta=r["metadata"]
        # Generic analyzer's known metadata schema; no free-text user fields.
        if set(meta)!={"mode","schema_version_supported","sections_supplied","section_count","verification"} or meta["mode"]!="synthetic_metadata_only" or type(meta["schema_version_supported"]) is not bool or type(meta["sections_supplied"]) is not list or any(x not in ("office","outlook","onedrive","teams","windows") for x in meta["sections_supplied"]) or type(meta["section_count"]) is not int or meta["section_count"]!=len(meta["sections_supplied"]) or meta["verification"]!="NOT_VERIFIED":
            raise ValueError("invalid generic analyzer metadata")
        keep=status in ("observed","partial")
        return make_report("office", "metadata", status, "synthetic_metadata",
                           findings=r["findings"], metadata={**meta,"input_freshness":"NOT_VERIFIED"},
                           limitations=r["limitations"]+["Thời gian báo cáo là lúc phân tích, không xác minh thời điểm thu thập snapshot."],
                           source={"name":"snapshot.json","size_bytes":source["size_bytes"] if keep else None,"sha256":source["sha256"] if keep else None},
                           coverage={"snapshot": status.upper(), "native": "NOT_RUN"})
    except Exception as e:
        code=e.code if isinstance(e,ScanBlocked) and e.code in ("SNAP-001","PKG-003","PKG-012") else "SNAP-001"
        fi=lock_finding() if is_direct_lock(e) else finding(code,"high",
                 "Không thể đánh giá snapshot hợp lệ trong phạm vi cho phép.",
                 "Dùng snapshot tổng hợp đúng schema; không cung cấp tài khoản, log, token.")
        return make_report("office","metadata","blocked","synthetic_metadata",findings=[fi],
                           coverage={"snapshot":"BLOCKED","native":"NOT_RUN"})


def _advice_error(module, *, code="ADV-001", status="blocked", lock=False):
    """Fixed output only, including when strict input/output validation fails."""
    app = "office"
    label = module if module in ADVISOR_MODULES else "unknown"
    return make_report(app, "advice-snapshot", status, "synthetic_metadata",
                       findings=[lock_finding() if lock else finding(code, "warning",
                                         "Không thể đánh giá snapshot chuyên biệt trong phạm vi an toàn.",
                                         "Chọn đúng mô-đun và schema tổng hợp; không đưa tài khoản, đường dẫn, tệp công việc hoặc bí mật.")],
                       metadata={"module": label, "verification": "NOT_VERIFIED"},
                       coverage={"advisor": status.upper(), "native": "NOT_RUN"})


def _safe_advisor_text(value, *, cap=1800):
    if type(value) is not str or not value or len(value) > cap:
        return False
    if any(ord(ch) < 32 or ord(ch) == 127 or unicodedata.category(ch) in ("Cc", "Cf", "Cs") for ch in value):
        return False
    if _PRIVATE_MARKERS.search(value) or re.search(r"(?:^|[\s\"'(])/(?:home|users|mnt|workspace|tmp|var|etc|root|opt|run)/", value, re.I):
        return False
    # Official source links may appear as field or within static text;
    # the adapter does not download/browse them. Do not forward other URLs.
    for match in re.finditer(r"https?://[^\s<>\"]+", value):
        url = urlsplit(match.group(0).rstrip(".,;)]"))
        if url.scheme != "https" or url.netloc not in _ADVISOR_HOSTS or url.query or url.fragment:
            return False
    return True


def _check_advisor_tree(value, *, depth=0, remaining=None):
    """Validate bounded scalar/count/enum response, not a guarantee of PII discovery.

    Domain adapters must themselves reject unexpected/private input and emit
    known static messages and enumerations. This additional boundary prevents
    accidental unbounded output, private-marker paths/e-mails and arbitrary
    source destinations from becoming a public diagnostic report.
    """
    if remaining is None:
        remaining = [1500]
    remaining[0] -= 1
    if remaining[0] < 0 or depth > 8:
        raise ValueError("advisor output exceeds scope")
    if value is None or type(value) is bool:
        return
    if type(value) is int:
        if abs(value) > 10**12:
            raise ValueError("advisor output count invalid")
        return
    if type(value) is float:
        if not math.isfinite(value) or abs(value) > 10**12:
            raise ValueError("advisor output number invalid")
        return
    if type(value) is str:
        if not _safe_advisor_text(value):
            raise ValueError("advisor output text invalid")
        return
    if type(value) is list and len(value) <= 128:
        for item in value:
            _check_advisor_tree(item, depth=depth+1, remaining=remaining)
        return
    if type(value) is dict and len(value) <= 96:
        for key, item in value.items():
            if type(key) is not str or not _SAFE_KEY.fullmatch(key):
                raise ValueError("advisor output key invalid")
            if key in ("native_validation", "verification") and item not in ("NOT_RUN", "NOT_VERIFIED"):
                raise ValueError("advisor verification claim invalid")
            if key in ("auto_repair", "machine_inspected", "actual_machine_inspected") and item is not False:
                raise ValueError("advisor safety claim invalid")
            if key == "modified_files" and (type(item) is not int or item != 0):
                raise ValueError("advisor modification claim invalid")
            _check_advisor_tree(item, depth=depth+1, remaining=remaining)
        return
    raise ValueError("advisor output shape invalid")


def _validate_advisor_result(module, result):
    if type(result) is not dict or not _ADVISOR_KEYS <= set(result) or set(result)-_ADVISOR_KEYS-{"native_validation","auto_repair","modified_files"}:
        raise ValueError("advisor result invalid")
    if ("native_validation" in result and result["native_validation"] != "NOT_RUN" or
            "auto_repair" in result and result["auto_repair"] is not False or
            "modified_files" in result and (type(result["modified_files"]) is not int or result["modified_files"] != 0)):
        raise ValueError("advisor safety flags invalid")
    if result["status"] not in OUTCOMES or type(result["findings"]) is not list or len(result["findings"]) > 128:
        raise ValueError("advisor state invalid")
    if type(result["metadata"]) is not dict or type(result["limitations"]) is not list:
        raise ValueError("advisor result invalid")
    if len(result["limitations"]) > 24 or not all(_safe_advisor_text(x) for x in result["limitations"]):
        raise ValueError("advisor limitations invalid")
    for f in result["findings"]:
        if type(f) is not dict or set(f) != {"code", "severity", "message", "recommendation", "evidence"}:
            raise ValueError("advisor finding invalid")
        code = f["code"]
        if type(code) is not str or not _FINDING_CODE.fullmatch(code) or not code.startswith(_ADVISOR_PREFIXES[module]):
            raise ValueError("advisor code invalid")
        if f["severity"] not in ("info", "warning", "high") or not _safe_advisor_text(f["message"]) or not _safe_advisor_text(f["recommendation"]):
            raise ValueError("advisor finding invalid")
        if type(f["evidence"]) is not dict:
            raise ValueError("advisor evidence invalid")
    _check_advisor_tree(result)


def _advisor(path, module):
    """Invoke only explicitly named pure advisors on a bounded synthetic JSON."""
    if module not in ADVISOR_MODULES:
        return _advice_error(module, status="unsupported")
    try:
        obj, source = load_snapshot(path)
        if module == "outlook-onedrive":
            from outlook_onedrive_advisor import analyze_outlook_onedrive
            result = analyze_outlook_onedrive(obj)
        else:
            from m365_windows_advisor import analyze_m365_windows
            result = analyze_m365_windows(obj)
        _validate_advisor_result(module, result)
        status = result["status"]
        # On rejected/private/unsupported input, even size/hash could link
        # source identity. Do not publish those fields for these outcomes.
        aliased_source = {"name": "advisor-snapshot.json",
                          "size_bytes": source.get("size_bytes") if status in ("observed", "partial") else None,
                          "sha256": source.get("sha256") if status in ("observed", "partial") else None}
        metadata = {**result["metadata"], "module": module, "verification": "NOT_VERIFIED", "input_freshness":"NOT_VERIFIED"}
        return make_report("office", "advice-snapshot", status, "synthetic_metadata",
                           findings=result["findings"], metadata=metadata,
                           limitations=result["limitations"] + ["Chỉ tư vấn từ metadata tổng hợp; không xác minh máy, tài khoản, ứng dụng thật hay thao tác sửa."],
                           source=aliased_source,
                           coverage={"advisor": status.upper(), "native": "NOT_RUN"})
    except Exception as e:
        # Keep adapter failures private. Forward only direct guarded native lock.
        return _advice_error(module,lock=is_direct_lock(e))

def _repair_log(path, expected_app="excel"):
    """Explicit synthetic XML; only bounded local read, aliases source name."""
    try:
        if expected_app not in RECOVERY_APPS:
            raise ScanBlocked("Ứng dụng recovery log ngoài phạm vi.", "RLOG-018")
        legacy = expected_app in ("word", "powerpoint")
        p = Path(path)
        if p.suffix.casefold() != ".xml":
            return make_report("unknown", "recovery-log", "unsupported", "synthetic_recovery_log",
                               findings=[finding("RLOG-017" if legacy else "RLOG-015", "info", "Định dạng đầu vào không phải XML recovery log được chọn.",
                                                 "Chỉ dùng XML recovery log tổng hợp đã khử thông tin riêng tư; không suy đoán loại log.")],
                               coverage={"recovery_log": "UNSUPPORTED", "native": "NOT_RUN"})
        with open_input(p, MAX_REPAIR_LOG_BYTES) as (f, before, p):
            data = f.read(MAX_REPAIR_LOG_BYTES + 1)
            if len(data) > MAX_REPAIR_LOG_BYTES:
                raise ScanBlocked("Recovery log vượt giới hạn.", "RLOG-013")
            digest = hashlib.sha256(data).hexdigest()
            if legacy:
                from word_powerpoint_advisor import identify_legacy_recovery_log
                analysis = identify_legacy_recovery_log(data, expected_app)
            else:
                from repair_log_advisor import analyze_repair_log
                analysis = analyze_repair_log(data)
            check_unchanged(f, before, p, digest, MAX_REPAIR_LOG_BYTES)
        analyzer_status = analysis.get("status")
        if legacy:
            # Explicit Word/PPT choice is not format detection. No verified
            # log grammar exists here; only excluded signatures are observed.
            if analyzer_status not in ("unrecognized","blocked") or analysis.get("native_validation")!="NOT_RUN" or analysis.get("auto_repair") is not False or analysis.get("modified_files")!=0:
                raise ScanBlocked("Kết quả nhận diện Word/PPT ngoài phạm vi.", "RLOG-018")
            legacy_status="blocked" if analyzer_status=="blocked" else "unsupported"
            legacy_meta={"expected_app":expected_app,"analyzer_status":analyzer_status,**analysis.get("metadata",{})}
            _validate_advisor_result("recovery",{"status":legacy_status,"findings":analysis.get("findings",[]),
                                      "metadata":legacy_meta,"limitations":analysis.get("limitations",[])})
            return make_report("unknown", "recovery-log", legacy_status, "synthetic_recovery_log",
                               findings=analysis.get("findings",[]),
                               metadata=legacy_meta,
                               limitations=analysis.get("limitations",[]),
                               source={"name":"recovery-log.xml","size_bytes":None,"sha256":None},
                               coverage={"recovery_log":analyzer_status.upper(),"native":"NOT_RUN"})
        mapped = {"detected": "observed", "partial": "partial", "unknown": "partial",
                  "blocked": "blocked", "unrecognized": "unsupported"}
        if analyzer_status not in mapped:
            raise ScanBlocked("Không xác minh được kết quả parser.", "RLOG-016")
        # Expose only explicitly documented, privacy-minimal parser fields.
        metadata = {"analyzer_status": analyzer_status}
        for key in ("counts_available", "categories", "components", "part_kinds", "unknown_entries", "reason_code", "rule_refs", "limits"):
            if key in analysis:
                metadata[key] = analysis[key]
        if analysis.get("app") not in ("excel","unknown") or analysis.get("native_validation")!="NOT_RUN" or analysis.get("auto_repair") is not False or type(analysis.get("modified_files")) is not int or analysis["modified_files"]!=0:
            raise ValueError("recovery analyzer scope mismatch")
        _validate_advisor_result("recovery",{"status":mapped[analyzer_status],"findings":analysis.get("findings",[]),
                                   "metadata":metadata,"limitations":analysis.get("limitations",[])})
        # Rejected/unsupported raw logs may carry private identity; remove
        # both digest and size from those reports.
        keep=mapped[analyzer_status] in ("observed","partial")
        source = {"name": "repair-log.xml", "size_bytes": len(data) if keep else None, "sha256": digest if keep else None}
        return make_report(analysis.get("app", "unknown"), "recovery-log", mapped[analyzer_status], "synthetic_recovery_log",
                           findings=analysis.get("findings", []), metadata=metadata,
                           limitations=analysis.get("limitations", []), source=source,
                           coverage={"recovery_log": analyzer_status.upper(), "native": "NOT_RUN"})
    except Exception as e:
        raw_code = e.code if isinstance(e,ScanBlocked) else "RLOG-016"
        legacy = expected_app in ("word","powerpoint")
        code = {"PKG-003": "RLOG-018" if legacy else "RLOG-013", "PKG-012": "PKG-012",
                "RLOG-013": "RLOG-018" if legacy else "RLOG-013"}.get(raw_code, raw_code)
        if code not in ("RLOG-013", "RLOG-016", "RLOG-018", "PKG-012"):
            code = "RLOG-018" if legacy else "RLOG-016"
        return make_report("unknown", "recovery-log", "blocked", "synthetic_recovery_log",
                           findings=[lock_finding() if is_direct_lock(e) else finding(code, "warning", "Không thể đọc recovery log tổng hợp trong phạm vi an toàn.",
                                             "Giữ nguyên đầu vào; tạo fixture XML tổng hợp đúng phạm vi, không đưa log tài khoản, đường dẫn thật hoặc bí mật.")],
                           coverage={"recovery_log": "BLOCKED", "native": "NOT_RUN"})


def _classify(path):
    """Metadata-only classification. No extension inferencing into a repair."""
    name = Path(path).name.casefold()
    for module in ADVISOR_MODULES:
        if name == f"{module}-snapshot.json" or name.endswith(f"-{module}-snapshot.json"):
            return f"advisor-{module}"
    for app in ("word", "powerpoint"):
        if name == f"{app}-repair-log.xml" or name.endswith(f"-{app}-repair-log.xml"):
            return f"repair-log-{app}"
    suffix = Path(path).suffix.casefold().lstrip(".")
    if suffix in MAIN_SUFFIX:
        return "package"
    if name == "snapshot.json" or name.endswith("-snapshot.json"):
        return "snapshot"
    if name == "repair-log.xml" or name.endswith("-repair-log.xml"):
        return "repair-log"
    return "unknown"


def _gather_paths(files, directory):
    if (files is None) == (directory is None):
        raise ScanBlocked("Chọn danh sách file hoặc một thư mục, không chọn đồng thời.", "BATCH-001")
    if files is not None:
        if type(files) not in (list, tuple) or not files:
            raise ScanBlocked("Danh sách file không hợp lệ.", "BATCH-001")
        if len(files) > MAX_BATCH_FILES:
            raise ScanBlocked("Vượt số lượng file mỗi batch.", "BATCH-002")
        if any(type(x) is not str and not isinstance(x, Path) for x in files):
            raise ScanBlocked("Danh sách file không hợp lệ.", "BATCH-001")
        return [Path(p) for p in files], 0, "explicit"
    p, before_dir = validate_path(directory, directory=True)
    selected = []
    ignored = 0
    # Never recurse or call is_file(follow_symlinks=True). An Office-suffixed
    # directory/symlink is passed through the file path guard and blocked.
    with os.scandir(p) as iterator:
        for count, entry in enumerate(iterator, 1):
            if count > MAX_BATCH_DIRECTORY_ENTRIES:
                raise ScanBlocked("Thư mục vượt giới hạn số mục trực tiếp.", "BATCH-002")
            candidate = p / entry.name
            if _classify(candidate) == "unknown":
                ignored += 1
                continue
            selected.append(candidate)
            if len(selected) > MAX_BATCH_FILES:
                raise ScanBlocked("Thư mục có quá nhiều file ứng viên; hãy thu hẹp phạm vi.", "BATCH-002")
    # Detect directory mutation during the bounded listing; user-space guard,
    # not a sandbox against adversarial concurrent replacement.
    _, after_dir = validate_path(p, directory=True)
    if (before_dir.st_dev, before_dir.st_ino, before_dir.st_mtime_ns, before_dir.st_ctime_ns) != (after_dir.st_dev, after_dir.st_ino, after_dir.st_mtime_ns, after_dir.st_ctime_ns):
        raise ScanBlocked("Thư mục thay đổi trong lúc lập danh sách.", "BATCH-004")
    selected.sort(key=lambda x: (x.name.casefold(), x.name))
    if not selected:
        raise ScanBlocked("Không có file ứng viên trực tiếp trong thư mục đã chọn.", "BATCH-001")
    return selected, ignored, "directory"


def _item_report(kind, code, severity, msg, rec, status="blocked"):
    return make_report("unknown", kind, status, "synthetic_batch",
                       findings=[finding(code, severity, msg, rec)],
                       coverage={"item": status.upper(), "native": "NOT_RUN"})


def _selection_error(code):
    if code not in ("BATCH-001", "BATCH-002", "BATCH-004", "PKG-012"):
        code = "BATCH-001"
    result = make_report("office", "batch", "blocked", "synthetic_batch",
                         findings=[finding(code, "warning",
                                           "Không thể xác định batch hợp lệ trong phạm vi an toàn.",
                                           "Chọn đường dẫn tuyệt đối cục bộ, danh sách hữu hạn hoặc một thư mục trực tiếp chỉ chứa fixture tổng hợp; không dùng junction hoặc đường dẫn chia sẻ.")],
                         metadata={"selected": 0, "outcome_counts": {s: 0 for s in OUTCOMES}},
                         coverage={"batch": "BLOCKED", "native": "NOT_RUN"})
    result["reports"] = []
    result["developer_log"] = [{"stage": "selection", "outcome": "blocked", "code": code}]
    return result


def _alias_key(path):
    # Reject cross-platform ambiguous spelling of selected paths, even if
    # Linux currently stores them as distinct inodes. Do not resolve links.
    return unicodedata.normalize("NFC", str(path)).casefold()


def batch_report(files=None, directory=None, progress=None):
    """Serial bounded batch, no file content writes; each report survives peers."""
    try:
        paths, ignored, selection = _gather_paths(files, directory)
    except (ScanBlocked, OSError, ValueError, TypeError) as e:
        return _selection_error(getattr(e, "code", "BATCH-001"))

    spelling = {}
    for path in paths:
        if path.is_absolute() and ".." not in path.parts:
            spelling.setdefault(_alias_key(path), set()).add(str(path))
    ambiguous_aliases = {key for key, values in spelling.items() if len(values) > 1}

    reports = []
    events = []
    seen = set()
    reserved = 0
    stop_resource = False
    for index, path in enumerate(paths, 1):
        kind = _classify(path)
        stage = "preflight"
        if stop_resource:
            result = _item_report(kind, "BATCH-005", "high", "Dừng các mục còn lại do thiếu tài nguyên.",
                                  "Giữ nguyên đầu vào; thu hẹp batch và thử lại trên fixture tổng hợp.")
        else:
            try:
                if not path.is_absolute() or ".." in path.parts:
                    raise ScanBlocked("Đường dẫn không hợp lệ.", "BATCH-004")
                if _alias_key(path) in ambiguous_aliases:
                    raise ScanBlocked("Lựa chọn có tên trùng chuẩn hóa chữ hoa/thường hoặc Unicode.", "BATCH-004")
                if kind == "unknown":
                    result = _item_report(kind, "BATCH-006", "info", "Định dạng mục không thuộc phạm vi batch.",
                                          "Mục không được mở; dùng file Office hỗ trợ hoặc snapshot/recovery log tổng hợp đúng tên.", "unsupported")
                else:
                    limit = (Limits().max_file_bytes if kind == "package" else
                             MAX_SNAPSHOT_BYTES if kind == "snapshot" or kind.startswith("advisor-")
                             else MAX_REPAIR_LOG_BYTES)
                    # Hold the read-only identity guard across preflight
                    # and analysis; no input payload is read by the pin.
                    with open_input(path,limit) as (_pin,st,selected_path):
                        identity = (st.st_dev, st.st_ino)
                        if identity in seen:
                            raise ScanBlocked("Mục đầu vào trùng định danh.", "BATCH-004")
                        seen.add(identity)
                        if st.st_size > limit:
                            raise ScanBlocked("Mục vượt giới hạn kích thước.", "BATCH-003")
                        # Worst-case reserve for snapshot/recovery log (fixed readers)
                        # and the observed package size (passed as stricter byte cap).
                        # This also limits aggregate reads if a selected file grows.
                        reserve = max(st.st_size, 1) if kind == "package" else limit
                        if reserved + reserve > MAX_BATCH_TOTAL_BYTES:
                            raise ScanBlocked("Mục vượt ngân sách batch.", "BATCH-003")
                        reserved += reserve
                        stage = "analysis"
                        if kind == "package":
                            result = scan_file(selected_path, {"max_file_bytes": reserve})
                        elif kind == "snapshot":
                            result = _snapshot(selected_path)
                        elif kind.startswith("advisor-"):
                            result = _advisor(selected_path, kind[len("advisor-"):])
                        elif kind.startswith("repair-log-"):
                            result = _repair_log(selected_path, kind[len("repair-log-"):])
                        else:
                            result = _repair_log(selected_path)
                    if type(result) is not dict or result.get("status") not in OUTCOMES or type(result.get("findings")) is not list:
                        raise ValueError("unexpected scoped adapter result")
                    if any(type(f) is not dict or type(f.get("code")) is not str for f in result["findings"]):
                        raise ValueError("unexpected finding shape")
            except ScanBlocked as e:
                if e.code=="PKG-013":
                    result=make_report("unknown",kind,"blocked","synthetic_batch",
                        findings=[lock_finding()],coverage={"item":"BLOCKED","native":"NOT_RUN"})
                else:
                    key = "BATCH-003" if e.code=="PKG-003" else (
                        e.code if e.code in ("BATCH-003", "BATCH-004", "PKG-012") else "BATCH-005")
                    result = _item_report(kind, key, "warning", "Không thể kiểm mục này trong giới hạn định danh/tài nguyên.",
                                          "Mục được giữ nguyên; kiểm đường dẫn cục bộ, kích thước và trùng lặp, thu hẹp lựa chọn nếu cần.")
            except MemoryError:
                stop_resource = True
                result = _item_report(kind, "BATCH-005", "high", "Không đủ tài nguyên để tiếp tục batch.",
                                      "Không thay đổi file; giảm phạm vi hoặc kiểm trên môi trường ổn định.")
            except Exception:
                # Unusual exception details can contain paths or document data.
                # Keep a fixed diagnostic category and continue to next file.
                result = _item_report(kind, "BATCH-005", "high", "Không thể quan sát mục này do lỗi bộ phân tích.",
                                      "Giữ nguyên đầu vào; báo kỹ thuật viên mã lỗi và chỉ số mục trong báo cáo.")
        item = dict(result)
        item["item_index"] = index
        item["input_kind"] = kind
        reports.append(item)
        safe_codes = list(dict.fromkeys(f.get("code", "UNKNOWN") for f in item.get("findings", [])))
        events.append({"item_index": index, "input_kind": kind, "stage": stage,
                       "outcome": item["status"], "finding_codes": safe_codes})
        if progress is not None:
            progress(index, len(paths), item["status"])

    counts = Counter(r["status"] for r in reports)
    if counts["observed"] == len(reports):
        status = "observed"
    elif counts["observed"] or counts["partial"]:
        status = "partial"
    elif counts["blocked"]:
        status = "blocked"
    else:
        status = "unsupported"
    result = make_report("office", "batch", status, "synthetic_batch",
                         metadata={"selection": selection, "selected": len(paths),
                                   "ignored_directory_entries": ignored,
                                   "outcome_counts": {s: counts[s] for s in OUTCOMES},
                                   "logical_input_bytes_reserved": reserved,
                                   "max_files": MAX_BATCH_FILES,
                                   "max_directory_entries": MAX_BATCH_DIRECTORY_ENTRIES,
                                   "max_batch_bytes": MAX_BATCH_TOTAL_BYTES},
                         limitations=["Batch chạy tuần tự, không đọc nội dung ngoài phạm vi lựa chọn hoặc đi vào thư mục con.",
                                      "Mỗi mục có trạng thái riêng. Partial/blocked/unsupported không phải lỗi đã sửa; không có file tối ưu được sinh.",
                                      "Ngân sách byte là trần đầu vào logic, không phải tổng I/O do kiểm SHA trước/sau. Không có process sandbox riêng cho mỗi mục."],
                         coverage={"batch": status.upper(), "native": "NOT_RUN"})
    result["reports"] = reports
    result["developer_log"] = events
    return result


def _demo():
    results = [scan_file(HERE / "fixtures" / name) for name in ("synthetic.xlsx", "synthetic.docx", "synthetic.pptx")]
    overall = "blocked" if any(x["status"] == "blocked" for x in results) else (
        "unsupported" if any(x["status"] == "unsupported" for x in results) else (
            "partial" if any(x["status"] == "partial" for x in results) else "observed"))
    return {"schema_version": "1", "status": overall, "evidence_kind": "synthetic_fixture",
            "native_validation": "NOT_RUN", "reports": results, "auto_repair": False, "modified_files": 0}


class VietnameseArgumentParser(argparse.ArgumentParser):
    """Avoid echoing malformed/unknown arguments (may contain personal data)."""
    def format_help(self):
        s = super().format_help()
        for a, b in (("usage:", "Cách dùng:"), ("positional arguments:", "Lệnh:"),
                     ("options:", "Tuỳ chọn:"), ("optional arguments:", "Tuỳ chọn:"),
                     ("show this help message and exit", "Hiện trợ giúp và thoát"),
                     ("show program's version number and exit", "Hiện phiên bản và thoát")):
            s = s.replace(a, b)
        return s

    def format_usage(self):
        return super().format_usage().replace("usage:", "Cách dùng:")

    def error(self, message):
        self.print_usage(sys.stderr)
        self.exit(2, "Lỗi tham số. Dùng --help để xem cú pháp và phạm vi hỗ trợ.\n")


def _progress(index, count, status):
    labels = {"observed": "đã quan sát phạm vi", "partial": "chưa đầy đủ",
              "blocked": "bị chặn", "unsupported": "chưa hỗ trợ"}
    print(f"Mục {index}/{count}: {labels.get(status, 'chưa rõ')}.", file=sys.stderr)


def main(argv=None):
    p = VietnameseArgumentParser(description="Office Repair Studio 0.3: chẩn đoán trên fixture tổng hợp, chỉ báo cáo và tư vấn; không sửa Office.")
    p.add_argument("--version", action="version", version=APP_NAME+" "+RELEASE+" (chỉ chẩn đoán / thử nghiệm mẫu)")
    sub = p.add_subparsers(dest="command", required=True)
    for mode, title in (("scan", "Kiểm cấu trúc file Office tổng hợp"),
                        ("snapshot", "Đánh giá snapshot metadata tổng hợp"),
                        ("repair-log", "Phân loại XML Excel recovery log tổng hợp đã khử riêng tư")):
        s = sub.add_parser(mode, help=title, description=title)
        s.add_argument("--synthetic", action="store_true", required=True,
                       help="Xác nhận là dữ liệu giả lập, không phải tài liệu/tài khoản công việc")
        s.add_argument("--file", required=True, help="Đường dẫn tuyệt đối cục bộ")
        s.add_argument("--out", help="Báo cáo JSON mới, đường dẫn tuyệt đối, không ghi đè")
        if mode == "repair-log":
            s.add_argument("--app", choices=RECOVERY_APPS, default="excel",
                           help="Chọn loại recovery log; Word/PPT chỉ nhận diện giới hạn, không suy đoán schema")
    compare = sub.add_parser("compare", help="Static comparison of synthetic OOXML pairs")
    compare.add_argument("--synthetic", action="store_true", required=True)
    compare.add_argument("--before", required=True, help="Absolute path to synthetic baseline")
    compare.add_argument("--after", required=True, help="Absolute path to synthetic candidate")
    compare.add_argument("--out", help="New JSON report; no overwrite")
    av = sub.add_parser("advise", help="Tư vấn snapshot chuyên biệt Outlook/OneDrive hoặc Microsoft 365/Windows",
                        description="Metadata tổng hợp có schema riêng; không chạy ứng dụng hoặc sửa cấu hình.")
    av.add_argument("--synthetic", action="store_true", required=True,
                    help="Xác nhận đầu vào metadata tổng hợp, không dùng dữ liệu tài khoản/máy thật")
    av.add_argument("--module", choices=ADVISOR_MODULES, required=True,
                    help="Mô-đun được chọn rõ, không suy đoán từ dữ liệu")
    av.add_argument("--file", required=True, help="Snapshot JSON tuyệt đối cục bộ, đúng schema mô-đun")
    av.add_argument("--out", help="Báo cáo JSON mới, không ghi đè")
    b = sub.add_parser("batch", help="Chẩn đoán tuần tự nhiều file tổng hợp", description="Batch tổng hợp hữu hạn, không đệ quy, báo cáo riêng từng mục.")
    b.add_argument("--synthetic", action="store_true", required=True, help="Xác nhận tất cả đầu vào là fixture tổng hợp")
    selector = b.add_mutually_exclusive_group(required=True)
    selector.add_argument("--file", action="append", help="File tuyệt đối; lặp lại --file cho nhiều đầu vào")
    selector.add_argument("--directory", help="Một thư mục tuyệt đối, chỉ xét mục trực tiếp phù hợp")
    b.add_argument("--out", help="Báo cáo JSON mới, không ghi đè")
    c = sub.add_parser("catalog", help="Tra cứu danh mục lỗi theo ID, triệu chứng hoặc phạm vi", description="Tra cứu offline danh mục lỗi và trạng thái hỗ trợ; không quét máy.")
    c.add_argument("--query", default="", help="ID hoặc từ khóa triệu chứng tiếng Việt/Anh; không nhập dữ liệu cá nhân")
    c.add_argument("--app", choices=APPS, help="Lọc ứng dụng/phạm vi")
    c.add_argument("--status", choices=STATUSES, help="Lọc mức hỗ trợ")
    c.add_argument("--out", help="Báo cáo JSON mới, không ghi đè")
    d = sub.add_parser("demo", help="Chạy 3 fixture Word/Excel/PowerPoint đi kèm")
    d.add_argument("--out", help="Báo cáo JSON mới, không ghi đè")
    a = p.parse_args(argv)
    if a.command == "scan":
        r = scan_file(a.file)
    elif a.command == "compare":
        from verify_diff import compare_packages
        r = compare_packages(a.before, a.after)
    elif a.command == "snapshot":
        r = _snapshot(a.file)
    elif a.command == "repair-log":
        r = _repair_log(a.file, a.app)
    elif a.command == "advise":
        r = _advisor(a.file, a.module)
    elif a.command == "batch":
        r = batch_report(files=a.file, directory=a.directory, progress=_progress)
    elif a.command == "catalog":
        r = catalog_report(a.query, a.app, a.status)
    else:
        r = _demo()
    if a.out:
        try:
            write_report(r, a.out)
        except (ScanBlocked, ValueError, OSError):
            print("Không tạo được báo cáo JSON mới. Không ghi đè.", file=sys.stderr)
            return 2
    else:
        print(json.dumps(r, ensure_ascii=False, indent=2, allow_nan=False))
    # Preserve a partial batch report (including successful items), but
    # nonzero exit when any item was blocked, so scripts cannot miss errors.
    if a.command == "batch" and r.get("metadata", {}).get("outcome_counts", {}).get("blocked", 0):
        return 2
    if a.command == "compare" and r.get("metadata", {}).get("comparison") == "different_part_bytes":
        return 1
    return EXIT_STATUS.get(r.get("status"), 2)


if __name__ == "__main__":
    # Windows legacy console/pipe encodings cannot represent Vietnamese JSON
    # and argparse/progress messages. Set only this child CLI's text streams;
    # leave system locale and caller/library streams untouched.
    if os.name=="nt":
        for stream in (sys.stdout,sys.stderr):
            if hasattr(stream,"reconfigure"):
                stream.reconfigure(encoding="utf-8",errors="strict")
    raise SystemExit(main())

