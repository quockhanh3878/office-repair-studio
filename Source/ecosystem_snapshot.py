"""Advisory-only Microsoft ecosystem snapshot analysis (schema v1).

The entrypoint accepts an already-parsed *synthetic* plain dict. There is no
Windows, filesystem, registry, process, network, tenant or Office access.
The caller owns the bounded JSON loader (including duplicate-key rejection).
Input examples:
    {"schema_version": 1,
     "office": {"installer_type": "click_to_run",
                "inventory": {"OfficePackageVersion": "16.0.19725.20170",
                              "OfficeProductReleaseIds": ["O365ProPlusRetail"]},
                "reported_version": "16.0.19725.20170", "managed": True},
     "outlook": {"variant": "new", "issue": "search"},
     "onedrive": {"sync_state": "pending", "unsynced_changes": True},
     "teams": {"variant": "new", "issue": "missing_chat"},
     "windows": {"update_state": "failed", "spooler_state": "unknown"}}
All sections are optional. Unknown enum values, extra fields and invalid
types are rejected, not normalized. Optional absent fields are unknown.
Results contain fixed text, official URLs, enum/count metadata only; no raw
input, file paths, account or tenant identifiers. A valid result marked
'observed' describes supplied metadata, NOT an inspected or repaired machine.
"""

from __future__ import annotations

import re
from typing import Any, Final, TypedDict

from common import finding


class InventorySnapshot(TypedDict, total=False):
    OfficePackageVersion: str
    OfficeProductReleaseIds: list[str] | str


class OfficeSnapshot(TypedDict, total=False):
    installer_type: str
    inventory: InventorySnapshot
    reported_version: str
    managed: bool
    activation_state: str
    update_state: str


class OutlookSnapshot(TypedDict, total=False):
    variant: str
    issue: str
    data_file_type: str
    backup_verified: bool
    cloud_sync_verified: bool


class OneDriveSnapshot(TypedDict, total=False):
    sync_state: str
    unsynced_changes: bool
    cloud_quota_known: bool
    placeholder: bool
    path_issue: str


class TeamsSnapshot(TypedDict, total=False):
    variant: str
    issue: str


class WindowsSnapshot(TypedDict, total=False):
    update_state: str
    spooler_state: str
    printer_queue_state: str
    disk_state: str
    store_state: str
    network_state: str


class Snapshot(TypedDict, total=False):
    schema_version: int
    office: OfficeSnapshot
    outlook: OutlookSnapshot
    onedrive: OneDriveSnapshot
    teams: TeamsSnapshot
    windows: WindowsSnapshot


class SnapshotResult(TypedDict):
    findings: list[dict[str, Any]]
    metadata: dict[str, Any]
    status: str
    limitations: list[str]


SECTIONS: Final = ("office", "outlook", "onedrive", "teams", "windows")
ROOT_KEYS: Final = frozenset(("schema_version", *SECTIONS))
VERSION_RE: Final = re.compile(r"[0-9]{1,3}\.[0-9]{1,4}\.[0-9]{1,8}\.[0-9]{1,8}", re.ASCII)
# Inventory SKUs are accepted only as bounded identifier-shaped product IDs.
# Do not infer feature entitlement or assert every future ID is known.
PRODUCT_RE: Final = re.compile(r"[A-Za-z][A-Za-z0-9]{0,57}(?:Retail|Volume)", re.ASCII|re.IGNORECASE)
LIMITATIONS: Final = (
    "NOT_VERIFIED: chỉ đối chiếu metadata tổng hợp do người dùng cung cấp; không đọc máy thật.",
    "Không chạy ứng dụng, truy vấn registry/tenant/mạng, sửa cấu hình hoặc sửa dữ liệu.",
    "Các đề xuất là bước kiểm tra thủ công; không xác nhận lỗi thực tế hoặc đã sửa thành công.",
)

SOURCES: Final = {
    "inventory": "https://learn.microsoft.com/en-us/microsoft-365-apps/updates/microsoft-guidance-on-office-build-install",
    "repair": "https://support.microsoft.com/en-gb/office/lifecycle/repair-an-office-application",
    "install": "https://support.microsoft.com/en-us/office/lifecycle/officeinstall/troubleshoot-installing-office",
    "policy": "https://learn.microsoft.com/en-us/microsoft-365-apps/updates/change-update-channels",
    "office_update": "https://learn.microsoft.com/en-us/deployoffice/overview-of-the-update-process-for-office-365-proplus",
    "activation": "https://support.microsoft.com/en-us/microsoft-365-activation-licensing/office-install/unlicensed-product-and-activation-errors-in-office",
    "outlook": "https://support.microsoft.com/en-us/outlook/getstarted/outlook-for-windows-not-responding-hangs-freezes-or-stops-working",
    "outlook_start": "https://support.microsoft.com/en-us/outlook/i-can-t-start-microsoft-outlook-or-receive-the-error-cannot-start-microsoft-outlook-cannot-open-the",
    "outlook_search": "https://support.microsoft.com/en-us/outlook/troubleshooting-outlook-search-issues",
    "outlook_data": "https://support.microsoft.com/en-us/outlook/repair-outlook-data-files-pst-and-ost",
    "outlook_connection": "https://support.microsoft.com/en-us/outlook/i-can-t-send-or-receive-messages-in-outlook",
    "gethelp": "https://learn.microsoft.com/en-us/troubleshoot/microsoft-365/admin/miscellaneous/get-help-command-line-overview",
    "onedrive_limits": "https://support.microsoft.com/en-us/onedrive/restrictions-and-limitations-in-onedrive-and-sharepoint",
    "onedrive_reset": "https://support.microsoft.com/en-us/onedrive/reset-onedrive",
    "onedrive_paths": "https://support.microsoft.com/en-us/onedrive/what-are-file-path-length-limits",
    "sharepoint_sync": "https://support.microsoft.com/en-us/sharepoint/sync/fix-sharepoint-online-sync-problems",
    "teams_cache": "https://learn.microsoft.com/en-us/troubleshoot/microsoftteams/teams-administration/clear-teams-cache",
    "teams_logs": "https://learn.microsoft.com/en-gb/microsoftteams/log-files",
    "teams_device": "https://support.microsoft.com/en-us/teams/notifications-settings/manage-your-device-settings-in-microsoft-teams",
    "store": "https://support.microsoft.com/en-us/accounts-billing/microsoft-store-doesn-t-open",
    "app_repair": "https://support.microsoft.com/en-us/windows/apps/repair-apps-and-programs-in-windows",
    "windows_update": "https://support.microsoft.com/en-us/windows/deployment/updates-lifecycle/troubleshoot-problems-updating-windows",
    "spooler": "https://support.microsoft.com/en-us/windows/hardware/printer/fix-print-spooler-service-not-running-errors-in-windows",
    "network": "https://learn.microsoft.com/en-us/microsoft-365/enterprise/microsoft-365-network-connectivity-principles",
}
ENUMS: Final = {
    "installer_type": frozenset(("click_to_run", "msi", "store", "unknown")),
    "activation_state": frozenset(("activated", "unlicensed", "error", "unknown")),
    "update_state": frozenset(("pending", "failed", "current", "unknown")),
    "outlook_variant": frozenset(("classic", "new", "both", "unknown")),
    "outlook_issue": frozenset(("startup", "search", "connection", "data_file", "unknown")),
    "data_file_type": frozenset(("pst", "ost", "unknown")),
    "sync_state": frozenset(("synced", "pending", "paused", "conflict", "error", "unknown")),
    "path_issue": frozenset(("suspected", "none", "unknown")),
    "teams_variant": frozenset(("new", "classic", "both", "unknown")),
    "teams_issue": frozenset(("missing_chat", "missing_channel", "unread_notifications", "local_startup", "device", "unknown")),
    "spooler_state": frozenset(("running", "stopped", "unknown")),
    "printer_queue_state": frozenset(("empty", "pending", "unknown")),
    "disk_state": frozenset(("low", "ok", "unstable", "unknown")),
    "store_state": frozenset(("launch_error", "update_error", "ok", "unknown")),
    "network_state": frozenset(("offline", "error", "reachable", "unknown")),
}


class _InvalidSnapshot(ValueError):
    """Internal schema error; deliberately does not preserve raw input."""


def _check_object(value: Any, allowed: set[str] | frozenset[str]) -> dict[str, Any]:
    if type(value) is not dict:
        raise _InvalidSnapshot("invalid snapshot object")
    if len(value) > len(allowed):
        raise _InvalidSnapshot("invalid snapshot object")
    if any(type(key) is not str or key not in allowed for key in value):
        raise _InvalidSnapshot("invalid snapshot field")
    return value


def _check_enum(section: dict[str, Any], key: str, enum_name: str | None = None) -> None:
    if key in section:
        value = section[key]
        if type(value) is not str or value not in ENUMS[enum_name or key]:
            raise _InvalidSnapshot("invalid snapshot enum")


def _check_bool(section: dict[str, Any], *keys: str) -> None:
    for key in keys:
        if key in section and type(section[key]) is not bool:
            raise _InvalidSnapshot("invalid snapshot boolean")


def _check_version(value: Any) -> None:
    if type(value) is not str or len(value) > 27 or not VERSION_RE.fullmatch(value):
        raise _InvalidSnapshot("invalid numeric build version")


def _product_count(value: Any) -> int:
    # Registry inventory can provide comma-separated text. Synthetic snapshots
    # may instead supply a list. Limit first, before splitting/iterating.
    if type(value) is str:
        if len(value) > 1024:
            raise _InvalidSnapshot("invalid product inventory")
        products = value.split(",") if value else []
    elif type(value) is list:
        products = value
    else:
        raise _InvalidSnapshot("invalid product inventory")
    if len(products) > 16:
        raise _InvalidSnapshot("invalid product inventory")
    for item in products:
        if type(item) is not str or len(item) > 80 or not PRODUCT_RE.fullmatch(item):
            raise _InvalidSnapshot("invalid product inventory")
    return len(products)


def _validate(data: dict[str, Any]) -> None:
    _check_object(data, ROOT_KEYS)
    if type(data.get("schema_version")) is not int:
        raise _InvalidSnapshot("invalid schema version")
    if "office" in data:
        sec = _check_object(data["office"], {"installer_type", "inventory", "reported_version", "managed", "activation_state", "update_state"})
        for key in ("installer_type", "activation_state", "update_state"):
            _check_enum(sec, key)
        _check_bool(sec, "managed")
        if "reported_version" in sec:
            _check_version(sec["reported_version"])
        if "inventory" in sec:
            inv = _check_object(sec["inventory"], {"OfficePackageVersion", "OfficeProductReleaseIds"})
            if "OfficePackageVersion" in inv:
                _check_version(inv["OfficePackageVersion"])
            if "OfficeProductReleaseIds" in inv:
                _product_count(inv["OfficeProductReleaseIds"])
    if "outlook" in data:
        sec = _check_object(data["outlook"], {"variant", "issue", "data_file_type", "backup_verified", "cloud_sync_verified"})
        _check_enum(sec, "variant", "outlook_variant")
        _check_enum(sec, "issue", "outlook_issue")
        _check_enum(sec, "data_file_type")
        _check_bool(sec, "backup_verified", "cloud_sync_verified")
    if "onedrive" in data:
        sec = _check_object(data["onedrive"], {"sync_state", "unsynced_changes", "cloud_quota_known", "placeholder", "path_issue"})
        _check_enum(sec, "sync_state")
        _check_enum(sec, "path_issue")
        _check_bool(sec, "unsynced_changes", "cloud_quota_known", "placeholder")
    if "teams" in data:
        sec = _check_object(data["teams"], {"variant", "issue"})
        _check_enum(sec, "variant", "teams_variant")
        _check_enum(sec, "issue", "teams_issue")
    if "windows" in data:
        sec = _check_object(data["windows"], {"update_state", "spooler_state", "printer_queue_state", "disk_state", "store_state", "network_state"})
        for key in sec:
            _check_enum(sec, key)


def _advice(code: str, severity: str, message: str, recommendation: str,
            source: str | None = None, **metadata: Any) -> dict[str, Any]:
    # Metadata is assembled only from fixed strings, counts and enums below.
    evidence: dict[str, Any] = {"scope": "synthetic_metadata", "verification": "NOT_VERIFIED"}
    if source:
        evidence["source_url"] = SOURCES[source]
    evidence.update(metadata)
    return finding(code, severity, message, recommendation, evidence=evidence)


def _office(sec: dict[str, Any], out: list[dict[str, Any]]) -> bool:
    """Return whether critical fields are incomplete/ambiguous."""
    installer = sec.get("installer_type", "unknown")
    inv = sec.get("inventory", {})
    version = inv.get("OfficePackageVersion")
    count = _product_count(inv["OfficeProductReleaseIds"]) if "OfficeProductReleaseIds" in inv else 0
    reported = sec.get("reported_version")
    partial = False
    if installer == "click_to_run":
        if version is not None and count:
            out.append(_advice(
                "ECO-C2R-INVENTORY", "info",
                "Snapshot cung cấp đủ hai trường inventory Click-to-Run.",
                "Dùng OfficePackageVersion và OfficeProductReleaseIds khi xác minh bản cài; không coi metadata này là trạng thái cài đặt, bản quyền hay hoạt động thực tế.",
                "inventory", installer_type="click_to_run", inventory_version_present=True, product_count=count))
        else:
            partial = True
            out.append(_advice(
                "ECO-C2R-INVENTORY-INCOMPLETE", "warning",
                "Snapshot Click-to-Run thiếu phiên bản inventory hoặc danh sách sản phẩm.",
                "Xác minh hai trường inventory chính thức. Không thay bằng VersionToReport hoặc kết luận chưa cài/cần nâng cấp.",
                "inventory", installer_type="click_to_run", inventory_version_present=version is not None, product_count=count))
        if reported is not None and version is not None and reported != version:
            out.append(_advice(
                "ECO-C2R-TELEMETRY-DRIFT", "warning",
                "Phiên bản telemetry do snapshot khai báo khác phiên bản inventory.",
                "Dựa vào OfficePackageVersion khi xác minh bản cài. VersionToReport chỉ phục vụ telemetry; chênh lệch không tự chứng minh lỗi cập nhật.",
                "inventory"))
    elif installer in ("msi", "store"):
        if inv:
            partial = True
            out.append(_advice(
                "ECO-INSTALLER-CONFLICT", "warning",
                "Snapshot báo kiểu cài khác Click-to-Run nhưng cũng có dữ liệu inventory Click-to-Run.",
                "Có thể nhiều sản phẩm cùng tồn tại hoặc metadata chưa nhất quán; xác minh riêng ứng dụng cần sửa, không chọn trình sửa Click-to-Run mặc định.",
                "install", installer_type=installer))
        else:
            out.append(_advice(
                "ECO-OFFICE-INSTALLER-DECLARED", "info",
                "Snapshot khai báo kiểu cài MSI hoặc Store, không phải Click-to-Run.",
                "Mở hướng dẫn Microsoft đúng kiểu cài và sản phẩm khi xác minh; không dùng inventory Click-to-Run hay trình sửa sai loại.",
                "repair", installer_type=installer))
    else:
        partial = True
        out.append(_advice(
            "ECO-OFFICE-INSTALLER-UNKNOWN", "info",
            "Chưa xác định kiểu cài Office từ snapshot.",
            "Xác minh ứng dụng và kiểu cài Click-to-Run, MSI hoặc Store trước khi chọn cách sửa. Không suy đoán từ telemetry hoặc một giá trị inventory.",
            "install"))
    if sec.get("managed") is True:
        out.append(_advice(
            "ECO-OFFICE-MANAGED-POLICY", "warning",
            "Snapshot khai báo Office được quản lý.",
            "Chuyển quản trị viên xác minh policy, kênh và phiên bản đích; không tự thay đổi registry, kênh cập nhật hoặc chạy repair.",
            "policy"))
    if sec.get("update_state") == "failed":
        out.append(_advice(
            "ECO-OFFICE-UPDATE-FAILED", "warning",
            "Snapshot báo cập nhật Office thất bại.",
            "Đối chiếu kiểu cài, mã lỗi, dung lượng và policy; dùng luồng cập nhật chính thức được phê duyệt, không giả định lỗi Windows Update.",
            "office_update"))
    elif sec.get("update_state") == "pending":
        out.append(_advice(
            "ECO-OFFICE-UPDATE-PENDING", "info",
            "Snapshot báo cập nhật Office đang chờ.",
            "Người dùng lưu công việc và kiểm tiến độ/cấu hình chính thức; không buộc cập nhật hoặc đóng ứng dụng.",
            "office_update"))
    if sec.get("activation_state") in ("unlicensed", "error"):
        out.append(_advice(
            "ECO-OFFICE-ACTIVATION-REPORTED", "warning",
            "Snapshot báo vấn đề kích hoạt Office.",
            "Người dùng hoặc quản trị viên xác minh tài khoản đúng, quyền sử dụng hợp lệ và hướng dẫn Get Help phù hợp. Không xóa token, thay khóa hoặc vượt cơ chế kích hoạt.",
            "activation"))
    if sec.get("activation_state") == "unknown" or sec.get("update_state") == "unknown":
        partial = True
    return partial


def _outlook(sec: dict[str, Any], out: list[dict[str, Any]]) -> bool:
    variant = sec.get("variant", "unknown")
    issue = sec.get("issue", "unknown")
    if variant in ("both", "unknown"):
        out.append(_advice(
            "ECO-OUTLOOK-VARIANT-UNKNOWN", "warning" if variant == "both" else "info",
            "Chưa xác định đúng ứng dụng Outlook bị ảnh hưởng.",
            "Xác nhận new Outlook hoặc classic Outlook trước khi chọn hướng xử lý; nếu cả hai đã cài, không mặc định một luồng chung. Get Help CLI không hỗ trợ new Outlook theo tài liệu hiện hành.",
            "gethelp", variant=variant))
        return True
    if issue == "unknown":
        out.append(_advice(
            "ECO-OUTLOOK-ISSUE-UNKNOWN", "info",
            "Snapshot xác định biến thể Outlook nhưng chưa xác định triệu chứng.",
            "Người dùng cung cấp triệu chứng và mã lỗi, không cần cung cấp thư, tài khoản hoặc nội dung hộp thư.",
            "outlook", variant=variant))
        return True
    if issue == "startup":
        if variant == "new":
            out.append(_advice("ECO-OUTLOOK-NEW-STARTUP", "warning", "Snapshot báo new Outlook lỗi khởi động.",
                               "Người dùng đóng/mở ứng dụng sau khi lưu, kiểm bản cập nhật và tùy chọn Repair trong Windows nếu có. Không áp cách COM add-in hay profile classic; Reset cần xác nhận riêng.",
                               "outlook", variant="new"))
        else:
            out.append(_advice("ECO-OUTLOOK-CLASSIC-STARTUP", "warning", "Snapshot báo classic Outlook lỗi khởi động.",
                               "Kiểm hộp thoại/hoạt động đang chạy, sau khi người dùng lưu và đóng, cân nhắc Safe Mode chính thức để khoanh vùng add-in. Không vô hiệu hóa bảo mật hay thay đổi profile tự động.",
                               "outlook_start", variant="classic"))
    elif issue == "search":
        if variant == "new":
            out.append(_advice("ECO-OUTLOOK-NEW-SEARCH", "info", "Snapshot báo tìm kiếm trên new Outlook không như mong đợi.",
                               "Kiểm phạm vi tìm kiếm, bộ lọc và thiết lập Search của new Outlook; không áp thủ tục xây lại chỉ mục classic mặc định.",
                               "outlook_search", variant="new"))
        else:
            out.append(_advice("ECO-OUTLOOK-CLASSIC-SEARCH", "info", "Snapshot báo tìm kiếm trên classic Outlook không như mong đợi.",
                               "Kiểm phạm vi tìm kiếm, trạng thái indexing và thư cũ được cache; rebuild chỉ mục chỉ khi có bằng chứng và người dùng chấp thuận thời gian/ảnh hưởng.",
                               "outlook_search", variant="classic"))
    elif issue == "connection":
        out.append(_advice("ECO-OUTLOOK-CONNECTION", "warning", "Snapshot báo kết nối Outlook có vấn đề.",
                           "Người dùng xác minh trạng thái kết nối, account/permission qua giao diện chính thức và quản trị viên nếu cần. Không truy cập thư, gửi thư thử, xóa thông tin đăng nhập hay tự sửa profile.",
                           "outlook_connection", variant=variant))
    elif issue == "data_file":
        if variant == "new":
            out.append(_advice("ECO-OUTLOOK-NEW-DATA-FILE", "warning", "Snapshot báo vấn đề tệp dữ liệu trong new Outlook.",
                               "Đối chiếu khả năng của đúng phiên bản new Outlook; không áp quy trình Inbox Repair hoặc profile classic mặc định.",
                               "outlook", variant="new"))
        else:
            ftype = sec.get("data_file_type", "unknown")
            if ftype == "pst":
                approved_backup = sec.get("backup_verified") is True
                out.append(_advice(
                    "ECO-OUTLOOK-PST-REVIEW" if approved_backup else "ECO-OUTLOOK-PST-BACKUP-REQUIRED",
                    "warning" if approved_backup else "high",
                    "Snapshot báo vấn đề PST; bản sao lưu được khai báo." if approved_backup else "Snapshot báo vấn đề PST nhưng chưa xác nhận bản sao lưu.",
                    "Giữ nguyên bản gốc. Người có quyền cần xác minh tệp/app đã đóng, bản sao đúng và dung lượng rồi mới cân nhắc Inbox Repair trên bản sao; module không chạy công cụ hoặc đọc thư.",
                    "outlook_data", backup_reported=approved_backup))
                return "backup_verified" not in sec
            elif ftype == "ost":
                synced = sec.get("cloud_sync_verified") is True
                out.append(_advice(
                    "ECO-OUTLOOK-OST-REVIEW" if synced else "ECO-OUTLOOK-OST-SYNC-UNCONFIRMED",
                    "warning" if synced else "high",
                    "Snapshot báo vấn đề OST và đã khai báo xác minh đồng bộ." if synced else "Snapshot báo vấn đề OST; đồng bộ máy chủ chưa được xác nhận.",
                    "Chỉ quản trị viên/người dùng có quyền xác minh tài khoản Exchange, thư chưa gửi và dữ liệu cục bộ. Không xóa, đổi tên hoặc dựng lại OST tự động; metadata không chứng minh dữ liệu đã an toàn.",
                    "outlook_data", cloud_sync_reported=synced))
                return "cloud_sync_verified" not in sec
            else:
                out.append(_advice(
                    "ECO-OUTLOOK-DATA-TYPE-UNKNOWN", "high",
                    "Chưa biết tệp dữ liệu classic Outlook là PST hay OST.",
                    "Giữ nguyên dữ liệu, không sửa hoặc xóa. Xác định loại tệp, bản sao lưu và tình trạng đồng bộ qua giao diện chính thức trước khi hành động.",
                    "outlook_data"))
                return True
    return False


def _onedrive(sec: dict[str, Any], out: list[dict[str, Any]]) -> bool:
    state = sec.get("sync_state", "unknown")
    partial = state == "unknown"
    if state in ("pending", "conflict", "error"):
        code = {"pending": "ECO-ONEDRIVE-SYNC-PENDING", "conflict": "ECO-ONEDRIVE-CONFLICT", "error": "ECO-ONEDRIVE-SYNC-ERROR"}[state]
        out.append(_advice(
            code, "high" if state == "conflict" or sec.get("unsynced_changes") is True else "warning",
            "Snapshot báo OneDrive/SharePoint đang đồng bộ, xung đột hoặc có lỗi.",
            "Giữ các phiên bản và thay đổi chưa đồng bộ; người dùng kiểm biểu tượng đồng bộ, dung lượng và trạng thái web đúng tài khoản. Không Reset, Unlink, di chuyển hoặc ghi đè bản cục bộ tự động.",
            "sharepoint_sync", sync_state=state))
    elif state == "paused":
        out.append(_advice("ECO-ONEDRIVE-PAUSED", "info", "Snapshot báo OneDrive tạm dừng đồng bộ.",
                           "Người dùng xác minh lý do tạm dừng trước khi tiếp tục trong ứng dụng; không tự bật sync hay thay đổi thư mục.",
                           "onedrive_limits"))
    elif state == "synced":
        out.append(_advice("ECO-ONEDRIVE-SYNC-REPORTED", "info", "Snapshot khai báo trạng thái đồng bộ.",
                           "Chưa truy cập dữ liệu máy chủ; xác minh trạng thái tệp mong muốn trước khi sửa/reset. Không suy ra dữ liệu cục bộ và cloud khớp chỉ từ snapshot.",
                           "onedrive_reset"))
    else:
        out.append(_advice("ECO-ONEDRIVE-STATE-UNKNOWN", "info", "Chưa có trạng thái đồng bộ đáng tin trong snapshot.",
                           "Người dùng kiểm trạng thái ứng dụng và tệp; không reset hoặc unlink nếu chưa rõ dữ liệu chưa đồng bộ.",
                           "onedrive_reset"))
    if sec.get("unsynced_changes") is True:
        if state == "synced":
            partial = True
            out.append(_advice("ECO-ONEDRIVE-STATE-CONFLICT", "warning", "Snapshot đồng thời khai báo đã đồng bộ và thay đổi chưa đồng bộ.",
                               "Metadata chưa nhất quán; không suy ra cloud đã an toàn. Giữ dữ liệu và xác minh trạng thái từng tệp trước mọi kế hoạch reset.",
                               "onedrive_reset"))
        out.append(_advice("ECO-ONEDRIVE-UNSYNCED-HOLD", "high", "Snapshot khai báo thay đổi chưa đồng bộ.",
                           "Tạm dừng mọi kế hoạch reset/unlink; giữ dữ liệu chưa đồng bộ ở bản sao được xác minh và chỉ xử lý thủ công khi chủ dữ liệu chấp thuận.",
                           "onedrive_reset"))
    if sec.get("cloud_quota_known") is False:
        partial = True
        out.append(_advice("ECO-ONEDRIVE-CLOUD-QUOTA-UNKNOWN", "info", "Snapshot khai báo chưa biết quota cloud.",
                           "Dung lượng ổ cục bộ không chứng minh quota cloud; người dùng/quản trị viên xác minh trong portal được phép.",
                           "onedrive_limits"))
    if sec.get("placeholder") is True:
        out.append(_advice("ECO-ONEDRIVE-PLACEHOLDER-HOLD", "info", "Snapshot khai báo tệp placeholder.",
                           "Không mở, hydrate hoặc sao chép hàng loạt tệp online-only; cần xác minh nhu cầu truy cập offline và phạm vi riêng.",
                           "onedrive_limits"))
    if sec.get("path_issue") == "suspected":
        out.append(_advice("ECO-ONEDRIVE-PATH-REVIEW", "warning", "Snapshot nghi ngờ giới hạn đường dẫn hoặc tên.",
                           "Đối chiếu giới hạn hiện hành theo cloud và ứng dụng local; không xem ngưỡng đếm mục là lỗi cứng. Chỉ đổi tên/di chuyển tệp sau khi đánh giá link và tác động đồng bộ.",
                           "onedrive_paths"))
    elif sec.get("path_issue") == "unknown":
        partial = True
    return partial


def _teams(sec: dict[str, Any], out: list[dict[str, Any]]) -> bool:
    variant = sec.get("variant", "unknown")
    issue = sec.get("issue", "unknown")
    ambiguous = variant in ("unknown", "both")
    if ambiguous:
        out.append(_advice("ECO-TEAMS-VARIANT-UNKNOWN", "info", "Chưa xác định biến thể Teams đang gặp lỗi.",
                           "Xác minh classic hoặc new Teams; không dùng công cụ classic cho new Teams hay dọn cache mặc định.",
                           "gethelp", variant=variant))
    if issue in ("missing_chat", "missing_channel", "unread_notifications"):
        # Microsoft updated this guidance in September 2026: such symptoms
        # are specifically not suitable for routine cache clearing.
        out.append(_advice(
            "ECO-TEAMS-PRESERVE-LOGS", "warning",
            "Snapshot báo chat/kênh/lịch sử hoặc thông báo Teams không đúng.",
            "Không xóa cache cho nhóm triệu chứng này: có thể mất log chẩn đoán mà không xử lý được vấn đề. Giữ bằng chứng, người dùng so sánh web/client và quản trị viên kiểm dịch vụ/chính sách.",
            "teams_cache"))
    elif issue == "local_startup":
        if not ambiguous:
            out.append(_advice(
                "ECO-TEAMS-LOCAL-STARTUP", "warning", "Snapshot báo lỗi khởi động Teams cục bộ.",
                "Kiểm đúng phiên bản, đóng/mở bình thường sau khi lưu và cập nhật/Repair nếu phù hợp; cache/Reset chỉ xem xét theo tài liệu và sau khi giữ log, có xác nhận riêng.",
                "teams_cache", variant=variant))
    elif issue == "device":
        out.append(_advice("ECO-TEAMS-DEVICE-REVIEW", "info", "Snapshot báo thiết bị âm thanh/hình ảnh Teams có vấn đề.",
                           "Người dùng kiểm thiết bị đã chọn, mute và quyền từng ứng dụng. Không mở camera/mic, ghi âm hoặc gọi thử tự động.",
                           "teams_device"))
    if issue == "unknown":
        out.append(_advice("ECO-TEAMS-ISSUE-UNKNOWN", "info", "Chưa xác định triệu chứng Teams.",
                           "Chọn triệu chứng rõ; không dọn cache hoặc Reset dựa vào tên ứng dụng.",
                           "teams_cache"))
    return ambiguous or issue == "unknown"


def _windows(sec: dict[str, Any], out: list[dict[str, Any]]) -> bool:
    if sec.get("disk_state") in ("low", "unstable"):
        out.append(_advice("ECO-WINDOWS-DISK-HOLD", "high" if sec["disk_state"] == "unstable" else "warning",
                           "Snapshot khai báo thiếu dung lượng hoặc ổ đĩa không ổn định.",
                           "Tạm hoãn sửa hệ thống tốn tài nguyên; ưu tiên sao lưu và xác minh vấn đề phần cứng/dung lượng trước. Không xóa tệp hoặc chạy công cụ sửa hệ thống tự động.",
                           "windows_update"))
    if sec.get("update_state") in ("failed", "pending"):
        out.append(_advice("ECO-WINDOWS-UPDATE-REVIEW", "warning" if sec["update_state"] == "failed" else "info",
                           "Snapshot báo Windows Update thất bại hoặc đang chờ.",
                           "Người dùng kiểm Update History/mã lỗi và luồng Get Help chính thức; nếu máy được quản lý, chuyển quản trị viên. Không tự bật dịch vụ, thay policy hoặc suy ra Office Click-to-Run đã lỗi.",
                           "windows_update"))
    if sec.get("store_state") in ("launch_error", "update_error"):
        out.append(_advice("ECO-WINDOWS-STORE-REVIEW", "warning", "Snapshot báo Microsoft Store gặp lỗi mở hoặc cập nhật.",
                           "Xác minh app và lỗi, kiểm update/Repair chính thức. Reset dữ liệu hoặc cache là thao tác riêng cần xác nhận; không chạy lệnh sửa/uninstall tự động.",
                           "store"))
    if sec.get("spooler_state") == "stopped" or sec.get("printer_queue_state") == "pending":
        queue = sec.get("printer_queue_state", "unknown")
        out.append(_advice("ECO-WINDOWS-PRINT-REVIEW", "warning", "Snapshot báo trạng thái spooler/hàng đợi in cần kiểm tra.",
                           "Người dùng kiểm đúng máy in và hàng đợi. Không restart dịch vụ, xóa job, đổi driver hoặc in thử khi chưa được phép; có thể ảnh hưởng tài liệu khác.",
                           "spooler", queue_state=queue))
    if sec.get("network_state") in ("offline", "error"):
        out.append(_advice("ECO-WINDOWS-NETWORK-REVIEW", "warning", "Snapshot báo mạng offline hoặc lỗi kết nối.",
                           "Người dùng xác minh kết nối; chỉ kiểm endpoint Microsoft hiện hành nếu được phép. Không tắt firewall, TLS validation, proxy, VPN hoặc AV; chuyển admin với policy quản lý.",
                           "network"))
    if not sec or any(value == "unknown" for value in sec.values()):
        out.append(_advice("ECO-WINDOWS-METADATA-INCOMPLETE", "info", "Snapshot Windows còn trạng thái chưa rõ.",
                           "Xác minh chỉ dấu và mã lỗi đúng phạm vi; không suy ra dịch vụ hỏng hoặc cần sửa hệ thống khi metadata thiếu.",
                           "windows_update"))
        return True
    return False


def _result(findings: list[dict[str, Any]], status: str,
            sections: tuple[str, ...] = (), *, version_supported: bool = True) -> SnapshotResult:
    return {
        "findings": findings,
        "metadata": {
            "mode": "synthetic_metadata_only",
            "schema_version_supported": version_supported,
            "sections_supplied": list(sections),
            "section_count": len(sections),
            "verification": "NOT_VERIFIED",
        },
        "status": status,
        "limitations": list(LIMITATIONS),
    }


def analyze_snapshot(data: dict[str, Any]) -> SnapshotResult:
    """Validate the schema and return non-executing, privacy-minimal advice.

    Strict schema failures return a fixed blocked finding without echoing
    unexpected field names, input values, exceptions or content. Unsupported
    integer schema versions are reported separately before interpreting them.
    """
    try:
        root = _check_object(data, ROOT_KEYS)
        if type(root.get("schema_version")) is not int:
            raise _InvalidSnapshot("invalid schema version")
        if root["schema_version"] != 1:
            return _result([
                _advice("ECO-SCHEMA-UNSUPPORTED", "info", "Phiên bản schema snapshot không được hỗ trợ.",
                        "Tạo snapshot tổng hợp theo schema v1; không diễn giải các trường của phiên bản khác.")
            ], "unsupported", version_supported=False)
        _validate(root)
    except _InvalidSnapshot:
        return _result([
            _advice("ECO-SNAPSHOT-INVALID", "warning", "Snapshot không phù hợp schema an toàn.",
                    "Chỉ cung cấp các section, trường và kiểu dữ liệu được liệt kê cho schema v1; không đưa tên/tài khoản/tệp/secret hoặc dữ liệu thực.")
        ], "blocked", version_supported=False)

    supplied = tuple(section for section in SECTIONS if section in root)
    if not supplied:
        return _result([
            _advice("ECO-SNAPSHOT-EMPTY", "info", "Snapshot không có thông tin về hệ sinh thái Office.",
                    "Cung cấp metadata tổng hợp thuộc ứng dụng cần khảo sát, không cần nội dung cá nhân.")
        ], "partial")

    findings: list[dict[str, Any]] = []
    partial = False
    analyzers = {"office": _office, "outlook": _outlook, "onedrive": _onedrive,
                 "teams": _teams, "windows": _windows}
    for section in supplied:
        incomplete = analyzers[section](root[section], findings)
        partial = partial or incomplete
    if not findings:
        findings.append(_advice("ECO-NO-RULE-MATCH", "info", "Không có rule tư vấn đặc thù khớp với metadata cung cấp.",
                                "Không thể kết luận hệ thống khỏe hoặc lỗi đã được sửa. Nếu vấn đề tiếp diễn, xác minh triệu chứng qua phương thức được phép."))
    return _result(findings, "partial" if partial else "observed", supplied)

