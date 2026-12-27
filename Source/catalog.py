"""Bundled UTF-8 issue catalog; search is offline, bounded and privacy-minimal."""
from __future__ import annotations

from collections import Counter
import json
from pathlib import Path
import re
import unicodedata
from urllib.parse import urlsplit

from common import ScanBlocked, finding, make_report, open_input, check_unchanged
from release_info import VERSION
import hashlib

HERE = Path(__file__).absolute().parent
CATALOG_PATH = HERE / "catalog.json"
MAX_CATALOG_BYTES = 1024 * 1024
MAX_QUERY_CHARS = 120
STATUSES = ("implemented", "detect", "advisory", "not-yet", "unsupported")
APPS = ("package", "excel", "word", "powerpoint", "office", "onedrive", "outlook",
        "teams", "windows", "workflow", "visio", "access", "publisher")
HOSTS = frozenset(("learn.microsoft.com", "support.microsoft.com", "docs.python.org"))
TOP_KEYS = {"catalog_version", "release", "source_basis", "status_definitions", "entries"}
ENTRY_KEYS = {"id", "app", "status", "title", "symptoms", "sources", "scope",
              "implementation", "native_validation", "auto_repair"}
ID_RE = re.compile(r"[A-Z][A-Z0-9-]{1,40}")


def _fail() -> None:
    raise ScanBlocked("Danh mục hoặc tham số tìm kiếm không hợp lệ.", "CAT-001")


def _pairs(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            _fail()
        result[key] = value
    return result


def _nonfinite(_):
    _fail()


def _text(value, limit):
    return type(value) is str and 0 < len(value) <= limit and all(ord(c) >= 32 and ord(c) != 127 for c in value)


def _valid_url(value):
    if not _text(value, 400):
        return False
    try:
        url = urlsplit(value)
        return (url.scheme == "https" and url.netloc in HOSTS and bool(url.path)
                and not url.fragment and not url.query)
    except ValueError:
        return False


def load_catalog():
    """Only load the bundled, bounded catalog; no URL fetch, user path or query."""
    try:
        with open_input(CATALOG_PATH, MAX_CATALOG_BYTES) as (f, before, path):
            raw = f.read(MAX_CATALOG_BYTES + 1)
            if len(raw) > MAX_CATALOG_BYTES:
                _fail()
            digest = hashlib.sha256(raw).hexdigest()
            obj = json.loads(raw.decode("utf-8"), object_pairs_hook=_pairs, parse_constant=_nonfinite)
            check_unchanged(f, before, path, digest, MAX_CATALOG_BYTES)
        if type(obj) is not dict or set(obj) != TOP_KEYS or type(obj["catalog_version"]) is not int or obj["catalog_version"] != 1:
            _fail()
        if obj["release"]!=VERSION or not _text(obj["source_basis"], 400):
            _fail()
        definitions = obj["status_definitions"]
        if type(definitions) is not dict or set(definitions) != set(STATUSES) or not all(_text(v, 400) for v in definitions.values()):
            _fail()
        entries = obj["entries"]
        if type(entries) is not list or not 1 <= len(entries) <= 500:
            _fail()
        seen = set()
        for e in entries:
            if type(e) is not dict or set(e) != ENTRY_KEYS:
                _fail()
            if not _text(e["id"], 41) or not ID_RE.fullmatch(e["id"]) or e["id"] in seen:
                _fail()
            seen.add(e["id"])
            if e["app"] not in APPS or e["status"] not in STATUSES or e["native_validation"] != "NOT_RUN" or e["auto_repair"] is not False:
                _fail()
            if not all(_text(e[k], lim) for k, lim in (("title", 240), ("scope", 600), ("implementation", 150))):
                _fail()
            if type(e["symptoms"]) is not list or not 1 <= len(e["symptoms"]) <= 16 or not all(_text(x, 100) for x in e["symptoms"]):
                _fail()
            if type(e["sources"]) is not list or not 1 <= len(e["sources"]) <= 8:
                _fail()
            for source in e["sources"]:
                if type(source) is not dict or set(source) != {"url", "kind"} or source["kind"] not in ("microsoft-primary", "primary-technical") or not _valid_url(source["url"]):
                    _fail()
        return obj
    except (ScanBlocked, OSError, ValueError, UnicodeError, TypeError, KeyError, RecursionError) as exc:
        raise ScanBlocked("Không tải được danh mục hợp lệ.", "CAT-001") from exc


def _fold(value):
    decomposed = unicodedata.normalize("NFD", value.casefold())
    return "".join(ch for ch in decomposed if unicodedata.category(ch) != "Mn").replace("đ", "d")


def catalog_report(query="", app=None, status=None):
    """Search by stable ID/title/symptom; never echo user query."""
    try:
        if type(query) is not str or len(query) > MAX_QUERY_CHARS or any(ord(c) < 32 or ord(c) == 127 for c in query):
            _fail()
        if app is not None and app not in APPS:
            _fail()
        if status is not None and status not in STATUSES:
            _fail()
        data = load_catalog()
        q = _fold(query.strip())
        tokens = q.split()
        exact_id = any(q and _fold(e["id"]) == q for e in data["entries"])
        result = []
        for e in data["entries"]:
            if app is not None and e["app"] != app:
                continue
            if status is not None and e["status"] != status:
                continue
            if exact_id and _fold(e["id"]) != q:
                continue
            if q:
                hay = _fold(" ".join([e["id"], e["title"], e["app"], *e["symptoms"]]))
                if not all(token in hay for token in tokens):
                    continue
            result.append(e)
        result.sort(key=lambda e: (0 if q and _fold(e["id"]) == q else 1, e["id"]))
        counts = Counter(e["status"] for e in result)
        catalog_counts = Counter(e["status"] for e in data["entries"])
        report = make_report("office", "catalog", "observed", "bundled_catalog",
                             metadata={"catalog_version": 1, "release": data["release"],
                                       "total_entries": len(data["entries"]), "matches": len(result),
                                       "source_basis": data["source_basis"],
                                       "status_counts": {s: counts[s] for s in STATUSES},
                                       "catalog_status_counts": {s: catalog_counts[s] for s in STATUSES}},
                             limitations=["Danh mục là phạm vi chức năng và hạng mục nghiên cứu; không phải danh sách lỗi đã tìm thấy trên máy.",
                                          "Mọi entry native_validation=NOT_RUN; không sửa dữ liệu hoặc ứng dụng."],
                             coverage={"catalog": "OBSERVED", "native": "NOT_RUN"})
        report["entries"] = result
        report["status_definitions"] = data["status_definitions"]
        return report
    except ScanBlocked:
        return make_report("office", "catalog", "blocked", "bundled_catalog",
                           findings=[finding("CAT-001", "warning", "Không thể tra cứu danh mục trong phạm vi an toàn.",
                                             "Chọn truy vấn ngắn, phạm vi và trạng thái hợp lệ; không đưa dữ liệu riêng.")],
                           coverage={"catalog": "BLOCKED", "native": "NOT_RUN"})

