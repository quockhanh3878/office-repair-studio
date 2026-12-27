"""Outlook + OneDrive advisor v0.3 — pure, synthetic/redacted aggregate metadata.

This module accepts only an already parsed plain dict. No paths, identities,
arbitrary text, logs, credentials, message/file contents, filesystem, network,
registry, Office/OneDrive APIs, account operations or executable repairs.
Caller must bound JSON length/depth and reject duplicate keys/nonfinite JSON.
"""
from __future__ import annotations

from dataclasses import dataclass
from types import MappingProxyType
from typing import Any

# Exact public finite vocabulary. Unknown is explicit; absent means unknown.
# bool values are exact booleans; false is not independently verified.
_OUTLOOK = {
    "variant": ("classic", "new", "both", "unknown"),
    "account_kind": ("exchange_online", "exchange_server", "outlook_com", "imap", "pop", "other", "unknown"),
    "issue": ("startup", "search", "connection", "send_receive", "slow", "data_file", "profile", "quota", "none", "unknown"),
    "web_result": ("works", "fails", "not_checked", "not_available", "unknown"),
    "network_state": ("reachable", "offline", "error", "unknown"),
    "connection_state": ("connected", "disconnected", "work_offline", "signin_required", "unknown"),
    "profile_state": ("normal", "suspected", "multiple", "default_missing", "unknown"),
    "addin_state": ("suspected", "not_seen", "unknown"),
    "data_file_type": ("pst", "ost", "both", "none", "unknown"),
    "data_file_location": ("local", "onedrive_or_sharepoint", "network", "unknown"),
    "data_file_size_state": ("large_reported", "normal_reported", "unknown"),
    "pst_backup_state": ("verified", "unverified", "none", "unknown"),
    "unsynced_changes": bool,
    "server_copy_confirmed": bool,
    "cached_mode": ("cached_exchange", "online_exchange", "not_applicable", "unknown"),
    "cache_window": ("limited", "all", "not_applicable", "unknown"),
    "offline_access": ("enabled", "disabled", "not_applicable", "unknown"),
    "indexing_state": ("pending", "complete", "disabled", "not_included", "not_applicable", "unknown"),
    "search_scope": ("current_folder", "current_mailbox", "all_folders", "all_mailboxes",
                     "archive", "shared_mailbox", "unknown"),
    "search_result": ("old_items_missing", "recent_items_missing", "no_results", "other", "unknown"),
    "mailbox_quota": ("ok", "warning", "prohibit_send", "prohibit_send_receive", "full", "unknown"),
    "consumer_cloud_quota": ("ok", "warning", "full", "not_applicable", "unknown"),
    "service_status": ("incident", "no_incident_reported", "unknown"),
    "local_storage": ("low", "ok", "unknown"),
    "managed": bool,
}
_ONEDRIVE = {
    "platform": ("windows", "mac", "unknown"),
    "account_kind": ("personal", "work_school", "unknown"),
    "scope": ("onedrive", "sharepoint_library", "unknown"),
    "sync_state": ("up_to_date", "syncing", "pending", "processing_changes", "paused",
                   "conflict", "error", "not_signed_in", "not_running", "unknown"),
    "error_category": ("auth", "network", "permission", "quota", "local_disk", "name_path",
                       "file_in_use", "policy", "files_on_demand", "known_folder_move",
                       "unsupported_type", "none", "unknown"),
    "error_code": ("0x8004de40", "0x8004de88", "0x8004de42", "0x8004def7",
                   "0x8004de85", "0x8004de8a", "0x8007016a", "none", "unknown"),
    "unsynced_changes": bool,
    "cloud_copy_confirmed": bool,
    "conflict_state": ("present", "none", "unknown"),
    "cloud_quota": ("ok", "warning", "full", "unknown"),
    "local_storage": ("low", "ok", "unknown"),
    "files_on_demand": ("enabled", "disabled", "unknown"),
    "availability": ("online_only", "locally_available", "always_available", "mixed", "unknown"),
    "offline_need": bool,
    "kfm_state": ("on", "off", "partial", "error", "policy_managed", "unknown"),
    "kfm_issue": ("empty_folders", "backup_error", "duplicate_folders", "other_tenant_suspected",
                  "none", "unknown"),
    "blocking_item_type": ("outlook_pst", "outlook_ost", "office_document", "other", "unknown"),
    "network_state": ("reachable", "offline", "error", "unknown"),
    "web_result": ("works", "fails", "not_checked", "not_available", "unknown"),
    "service_status": ("incident", "no_incident_reported", "unknown"),
    "managed": bool,
}
SCHEMA = MappingProxyType({"outlook": MappingProxyType(_OUTLOOK), "onedrive": MappingProxyType(_ONEDRIVE)})
ROOT_KEYS = frozenset(("schema_version", "outlook", "onedrive"))
SECTIONS = ("outlook", "onedrive")


# Primary sources verified during lane research. URLs never come from input.
SOURCES = MappingProxyType({
    "variant": "https://support.microsoft.com/en-us/outlook/getstarted/feature-comparison-between-new-outlook-and-classic-outlook",
    "search": "https://support.microsoft.com/en-us/outlook/troubleshooting-outlook-search-issues",
    "offline": "https://support.microsoft.com/en-us/outlook/getstarted/how-to-work-offline-in-outlook-for-windows",
    "cached": "https://support.microsoft.com/en-us/outlook/turn-on-cached-exchange-mode",
    "hang": "https://support.microsoft.com/en-us/outlook/getstarted/outlook-for-windows-not-responding-hangs-freezes-or-stops-working",
    "data_network": "https://learn.microsoft.com/en-us/troubleshoot/outlook/data-files/limits-using-pst-files-over-lan-wan",
    "data_size": "https://learn.microsoft.com/en-us/troubleshoot/outlook/performance/application-pauses-if-you-have-large-data-file",
    "profile": "https://support.microsoft.com/en-us/outlook/overview-of-outlook-email-profiles",
    "data": "https://support.microsoft.com/en-us/outlook/repair-outlook-data-files-pst-and-ost",
    "pst": "https://support.microsoft.com/en-us/outlook/open-and-find-items-in-an-outlook-data-file-pst",
    "export": "https://support.microsoft.com/en-us/outlook/export-emails-contacts-and-calendar-items-to-outlook-using-a-pst-file",
    "quota": "https://support.microsoft.com/en-us/outlook/mailbox-storage-limits-in-outlook",
    "exchange_limits": "https://learn.microsoft.com/en-us/office365/servicedescriptions/exchange-online-service-description/exchange-online-limits",
    "consumer_quota": "https://support.microsoft.com/en-us/outlook/storage-limits-in-outlook-com",
    "icons": "https://support.microsoft.com/en-us/onedrive/what-do-the-onedrive-icons-mean",
    "sync": "https://support.microsoft.com/en-us/onedrive/fix-onedrive-sync-problems",
    "processing": "https://support.microsoft.com/en-us/onedrive/troubleshoot-onedrive-sync-issues-stuck-on-processing-changes",
    "pending": "https://support.microsoft.com/en-us/onedrive/onedrive-is-stuck-on-sync-pending",
    "locked": "https://support.microsoft.com/en-us/onedrive/troubleshoot-onedrive-error-this-file-can-t-be-synced",
    "restrictions": "https://support.microsoft.com/en-us/onedrive/restrictions-and-limitations-in-onedrive-and-sharepoint",
    "pst_sync": "https://support.microsoft.com/en-gb/onedrive/how-to-remove-an-outlook-pst-data-file-from-onedrive",
    "fod": "https://support.microsoft.com/en-us/onedrive/save-disk-space-with-onedrive-files-on-demand-for-windows",
    "folder_backup": "https://support.microsoft.com/en-gb/onedrive/back-up-your-folders-with-onedrive",
    "kfm": "https://learn.microsoft.com/en-us/onedrive/redirect-known-folders",
    "policy": "https://learn.microsoft.com/en-us/onedrive/use-group-policy",
    "error_codes": "https://support.microsoft.com/en-us/onedrive/what-do-the-onedrive-error-codes-mean",
    "cloud_connect": "https://learn.microsoft.com/en-us/troubleshoot/sharepoint/sync/error-0x8004de40-in-onedrive",
    "signin": "https://support.microsoft.com/en-us/onedrive/can-t-sign-in-to-onedrive",
    "running": "https://support.microsoft.com/en-us/onedrive/onedrive-isn-t-running",
    "cloud_full": "https://support.microsoft.com/en-us/onedrive/my-onedrive-says-it-s-full",
    "storage_faq": "https://support.microsoft.com/en-us/onedrive/microsoft-storage-faqs",
    "disk_full": "https://support.microsoft.com/en-gb/onedrive/i-m-getting-a-disk-full-message-in-onedrive",
})


@dataclass(frozen=True)
class Rule:
    app: str
    severity: str
    title: str
    message: str
    recommendation: str
    symptoms: tuple[str, ...]
    refs: tuple[str, ...]
    action: str = "diagnose_only"


def _rule(app, severity, title, message, recommendation, symptoms, refs, action="diagnose_only"):
    return Rule(app, severity, title, message, recommendation, tuple(symptoms.split("|")), tuple(refs.split()), action)


# Text is curated and static. Safety guards precede hypothesis rules; no
# recommendation includes executable commands, deletion/reset/unlink actions,
# security downgrades, or requests for account details.
_RULES = {
    "OOD-SNAPSHOT-INVALID": _rule("office","warning","Snapshot không hợp lệ",
        "Snapshot Outlook/OneDrive không đúng schema riêng tư.",
        "Tạo snapshot tổng hợp theo schema v1; bỏ tài khoản, đường dẫn, nội dung thư/tệp, log, token và trường ngoài allowlist. Không gửi raw dữ liệu.",
        "schema|snapshot|privacy","variant icons","hold"),
    "OOD-SCHEMA-UNSUPPORTED": _rule("office","info","Schema chưa hỗ trợ",
        "Phiên bản schema không được module hỗ trợ.",
        "Dùng schema v1; không diễn giải trường phiên bản khác.",
        "schema|version","variant icons","hold"),
    "OOD-SNAPSHOT-EMPTY": _rule("office","info","Chưa có metadata ứng dụng",
        "Snapshot không có section Outlook hoặc OneDrive.",
        "Chỉ chọn ứng dụng cần khảo sát, thêm trạng thái tổng hợp; không gửi thông tin cá nhân.",
        "metadata|snapshot","variant icons"),
    "OOD-NO-RULE-MATCH": _rule("office","info","Chưa có rule phù hợp",
        "Không có rule đặc thù khớp các trạng thái khai báo.",
        "Không kết luận ứng dụng khỏe hoặc sự cố đã hết. Nếu còn lỗi, bổ sung trạng thái tổng hợp đúng phạm vi.",
        "unknown|metadata","variant icons"),
    "OOD-MAIL-SYNC-INTERACTION": _rule("office","high","Nghi giao thoa Outlook và OneDrive",
        "Hai section cùng mô tả mail data file trong vùng sync và một item loại mail data file đang cản đồng bộ. Đây là giả thuyết, chưa chứng minh cùng tệp hoặc cùng tài khoản.",
        "Ưu tiên giữ cả bản cục bộ và bản cloud. Người có quyền xác minh loại tệp, bản sao, trạng thái Outlook đã đóng và sync trước khi lập kế hoạch riêng; không tự di chuyển, đổi tên, xóa hoặc giải phóng dữ liệu.",
        "PST|OST|OneDrive|file in use|processing changes","processing pst_sync data","hold"),

    "OUTA-CONTEXT-MISSING": _rule("outlook","info","Thiếu bối cảnh Outlook",
        "Metadata cần thiết cho nhánh chẩn đoán Outlook còn thiếu hoặc chưa rõ.",
        "Xác định client đang dùng, loại account, triệu chứng và chỉ dấu liên quan; không cần tên account, profile hay nội dung hộp thư.",
        "metadata|unknown|Outlook","variant search"),
    "OUTA-VARIANT-AMBIGUOUS": _rule("outlook","warning","Chưa xác định Outlook đang gặp lỗi",
        "Snapshot chưa phân biệt được classic Outlook và new Outlook đang gặp lỗi.",
        "Xác định ứng dụng/cửa sổ thực tế theo hướng dẫn Microsoft. Không áp dụng profile, Windows Search hay Cached Exchange Mode của classic cho new Outlook.",
        "new Outlook|classic Outlook|both","variant search","hold"),
    "OUTA-METADATA-CONFLICT": _rule("outlook","warning","Chỉ dấu Outlook mâu thuẫn",
        "Một số trạng thái đã khai báo không nhất quán về client, cache, loại tệp hoặc kết nối.",
        "Xác minh lại đúng client và thời điểm quan sát; không ghép cấu hình của hai ứng dụng hay chọn một trạng thái làm sự thật. Giữ các cảnh báo bảo toàn dữ liệu.",
        "metadata|conflict|cache","variant cached data","hold"),
    "OUTA-UNSYNCED-HOLD": _rule("outlook","high","Dữ liệu Outlook chưa đồng bộ",
        "Snapshot báo có thay đổi chưa đồng bộ.",
        "Giữ nguyên profile, cache, Outbox và data file. Người dùng kiểm tra trạng thái đồng bộ/bản máy chủ trong phiên được phép; không reset, xóa OST/PST hoặc gỡ account.",
        "unsynced|Outbox|draft|OST","offline data","hold"),
    "OUTA-PST-HOLD": _rule("outlook","high","PST có thể chứa dữ liệu cục bộ duy nhất",
        "Snapshot khai báo PST nhưng không có xác nhận kiểm tra được về bản sao.",
        "Giữ tệp và profile gốc; nhờ người có quyền xác minh bản sao độc lập và khả năng phục hồi. Không chạy công cụ sửa PST lên bản gốc, không tự export/di chuyển/xóa.",
        "PST|POP|archive|backup","data pst export","hold"),
    "OUTA-PST-REVIEW": _rule("outlook","warning","PST có bản sao được khai báo",
        "Snapshot khai báo đã kiểm bản sao PST; công cụ chưa chứng minh bản sao đầy đủ hoặc dùng được.",
        "Người có quyền xác minh khả năng phục hồi và phạm vi dữ liệu trước khi cân nhắc sửa bản sao thử nghiệm theo hỗ trợ Microsoft. Không sửa bản gốc hay tự mở hộp thư.",
        "PST|backup|archive","data pst export","hold"),
    "OUTA-OST-HOLD": _rule("outlook","high","OST chưa đủ điều kiện xem là cache tái tạo",
        "Snapshot có OST nhưng chưa đủ bằng chứng rằng toàn bộ dữ liệu liên quan đã có bản máy chủ và không có thay đổi cục bộ chờ đồng bộ.",
        "Giữ OST, profile và các item cục bộ; xác minh bằng tài khoản được người dùng cấp quyền. Không xóa hoặc tái tạo OST dựa trên đuôi tệp.",
        "OST|offline|sync|cache","data offline","hold"),
    "OUTA-OST-REVIEW": _rule("outlook","warning","OST được khai báo đã đồng bộ",
        "Snapshot khai báo bản máy chủ đã xác nhận và không có thay đổi chưa đồng bộ; đây không phải kiểm chứng native.",
        "Chỉ ghi nhận khả năng cache có thể tái tạo sau khi chuyên viên xác minh độc lập. Không xóa OST, thay profile hoặc re-sync bằng công cụ này.",
        "OST|server copy|cache","data offline","hold"),
    "OUTA-DATA-TYPE-UNKNOWN": _rule("outlook","warning","Chưa rõ PST hay OST",
        "Triệu chứng liên quan data file nhưng loại tệp chưa được xác định.",
        "Người dùng xác định loại data file qua thông tin phiên bản ứng dụng, không gửi tên/đường dẫn/tệp thật. Không áp dụng quy trình OST cho PST hoặc ngược lại.",
        "data file|PST|OST","data pst variant","hold"),
    "OUTA-DATA-SYNC-FOLDER": _rule("outlook","high","Mail data file trong vùng đồng bộ",
        "Snapshot khai báo data file nằm trong vùng OneDrive/SharePoint. Tệp mail đang được sử dụng có thể gây kẹt sync hoặc rủi ro bảo toàn dữ liệu.",
        "Không chuyển file, unlink, xóa bản cloud/cục bộ hoặc giải phóng chỗ. Người có quyền xác minh loại tệp, Outlook đã đóng, bản sao đọc được và sync rồi lập kế hoạch riêng.",
        "PST|OST|OneDrive|SharePoint","pst_sync processing data","hold"),
    "OUTA-DATA-NETWORK": _rule("outlook","warning","Mail data file trên vùng mạng",
        "Snapshot khai báo data file ở vùng mạng; độ trễ/khả năng truy cập có thể ảnh hưởng client, chưa đủ chứng minh hỏng tệp.",
        "Chuyên viên kiểm phạm vi hỗ trợ cấu hình và dữ liệu cục bộ; giữ nguồn, không copy/move hay đổi quyền tự động.",
        "PST|OST|network|slow","data_network data","hold"),
    "OUTA-DATA-SIZE": _rule("outlook","warning","Data file lớn được khai báo",
        "Snapshot báo data file lớn; kích thước và workload có thể góp phần chậm/treo classic Outlook, không xác nhận nguyên nhân hay quota mailbox.",
        "Chuyên viên kiểm chỉ số tổng hợp và phiên bản, tình trạng disk/cache và account; không compact, archive, di chuyển, export hoặc xóa dữ liệu tự động.",
        "large PST|large OST|slow|data file","data_size hang","hold"),
    "OUTA-NEW-DATA-REVIEW": _rule("outlook","info","Data file và khả năng new Outlook",
        "Triệu chứng data file thuộc new Outlook. Khả năng hỗ trợ PST/định dạng và điều kiện sử dụng thay đổi theo phiên bản; không suy ra giống classic.",
        "Đối chiếu feature comparison và hướng dẫn đúng build/nền tảng; giữ dữ liệu. Không áp dụng sửa PST/OST classic, import/export hoặc chuyển app tự động.",
        "new Outlook|PST|OST|capability","variant pst","hold"),
    "OUTA-CLASSIC-STARTUP": _rule("outlook","warning","Classic Outlook không khởi động/chậm",
        "Triệu chứng khai báo phù hợp nhánh startup hoặc treo của classic Outlook.",
        "Kiểm phiên bản, cập nhật được khai báo, phạm vi một hay nhiều profile; so sánh webmail nếu hỗ trợ. Nếu cần thử safe mode/profile riêng, chuyên viên lập bước được duyệt, giữ nguyên profile và dữ liệu.",
        "startup|hang|freeze|classic","hang profile"),
    "OUTA-NEW-STARTUP": _rule("outlook","warning","New Outlook không khởi động/chậm",
        "Triệu chứng khai báo phù hợp nhánh startup hoặc treo của new Outlook.",
        "Xác minh đúng new Outlook và trạng thái cập nhật/app, so sánh phiên web nếu được phép. Dùng hướng dẫn đúng phiên bản; không chuyển sang quy trình COM add-in, profile classic hay reset app.",
        "startup|hang|new Outlook","hang variant"),
    "OUTA-CLASSIC-PROFILE": _rule("outlook","warning","Nghi cấu hình profile classic",
        "Snapshot mô tả profile classic nghi vấn, có nhiều profile, mất mặc định hoặc triệu chứng profile; chưa chứng minh profile hỏng.",
        "Chuyên viên xác minh profile đang được chọn và số bản lưu cục bộ (không cung cấp tên). Nếu cần phân lập bằng profile thử, xin phép riêng, giữ nguyên profile gốc và dữ liệu.",
        "profile|classic|startup","profile hang","hold"),
    "OUTA-CLASSIC-ADDIN": _rule("outlook","warning","Nghi COM add-in classic",
        "Snapshot classic báo chỉ dấu nghi add-in; chưa xác định add-in cụ thể.",
        "Người có quyền xem trạng thái add-in và cấu hình ứng dụng; phân lập từng thành phần theo hướng dẫn Microsoft với kế hoạch được duyệt. Không tự disable, sửa registry hay tắt bảo vệ.",
        "add-in|COM|hang|classic","hang"),
    "OUTA-NEW-PROFILE-REVIEW": _rule("outlook","info","Bối cảnh profile/new Outlook cần xác minh",
        "Triệu chứng profile được khai báo cho new Outlook; quy trình profile classic không được suy ra tương đương.",
        "Kiểm tra khả năng và hướng dẫn hiện hành của new Outlook. Không thay account, tạo/xóa profile classic hoặc dùng Mail Control Panel làm cách sửa mặc định.",
        "profile|new Outlook","variant profile"),
    "OUTA-CLASSIC-SEARCH-INDEX": _rule("outlook","warning","Chỉ dấu indexing classic",
        "Snapshot classic có trạng thái index đang chờ, không hoạt động hoặc chưa bao gồm dữ liệu. Có thể ảnh hưởng tìm kiếm cục bộ.",
        "Người dùng chỉ xem Search/Indexing Status của classic và trạng thái Windows Search; ghi nhận xu hướng sau thời gian chờ. Không rebuild index, đổi service, registry hay tải dữ liệu hàng loạt.",
        "search|index|Windows Search|classic","search"),
    "OUTA-CLASSIC-SEARCH-REVIEW": _rule("outlook","info","Tìm kiếm classic cần đối chiếu",
        "Triệu chứng tìm kiếm classic được khai báo nhưng chưa đủ chỉ dấu để kết luận do Windows Search.",
        "Kiểm phạm vi search, loại account, vị trí dữ liệu và Indexing Status đúng client; so sánh kết quả webmail được phép. Không rebuild làm bước mặc định.",
        "search|classic|index","search"),
    "OUTA-CLASSIC-ONLINE-SEARCH": _rule("outlook","info","Classic Exchange Online Mode",
        "Snapshot khai báo Online Mode thay vì Cached Exchange Mode. Tìm kiếm và truy cập mailbox có thể phụ thuộc kết nối/dịch vụ, không suy chỉ dấu index cục bộ là nguyên nhân.",
        "Kiểm trạng thái kết nối, scope và kết quả web/server được phép, read-only. Không bật Cached Exchange Mode, tải hộp thư hay rebuild Windows Search mặc định.",
        "classic|Exchange Online Mode|server search|cache","cached search"),
    "OUTA-NEW-SEARCH": _rule("outlook","info","Tìm kiếm new Outlook",
        "Triệu chứng tìm kiếm thuộc new Outlook; không áp dụng mặc định cơ chế indexing classic.",
        "Người dùng kiểm Settings > General > Search, scope/thư mục và trạng thái online/offline; dùng hướng dẫn new Outlook hiện hành. Không rebuild Windows Search hay data file.",
        "search|new Outlook|scope","search offline"),
    "OUTA-CACHE-LIMIT": _rule("outlook","info","Phạm vi mail cache classic giới hạn",
        "Snapshot classic Exchange Cached Mode khai báo khoảng mail lưu offline giới hạn và thiếu mail cũ hoặc đang offline. Không đồng nghĩa thư đã mất.",
        "Kiểm phạm vi mail offline và đối chiếu server/webmail mà người dùng được phép truy cập; không tự đổi Cached Exchange Mode hoặc kéo toàn bộ hộp thư.",
        "old mail|cached exchange|offline","cached search"),
    "OUTA-NEW-OFFLINE-LIMIT": _rule("outlook","info","New Outlook offline có giới hạn",
        "Snapshot new Outlook báo offline hoặc thiếu tính khả dụng offline; nội dung có thể không đầy đủ khi mất mạng.",
        "Đối chiếu Settings > General > Offline và phạm vi đã lưu theo phiên bản; nếu cần thay đổi, xin phép người dùng và xác minh dung lượng. Không tự tải toàn bộ hộp thư.",
        "offline|new Outlook|missing old mail","offline search"),
    "OUTA-SEARCH-SCOPE": _rule("outlook","info","Phạm vi tìm kiếm có thể giới hạn kết quả",
        "Snapshot khai báo phạm vi folder/mailbox/archive/shared mailbox; các client và scope có thể trả kết quả khác nhau.",
        "Người dùng đối chiếu scope đúng loại mailbox trong phiên được phép, không cung cấp nội dung truy vấn/kết quả thư. Không coi khác biệt scope là mất dữ liệu.",
        "search scope|shared mailbox|archive|folder","search variant"),
    "OUTA-OFFLINE": _rule("outlook","warning","Outlook offline hoặc disconnected",
        "Snapshot khai báo kết nối offline/error/disconnected hoặc Work Offline.",
        "Kiểm trạng thái mạng, chế độ kết nối hiển thị và webmail được phép; giữ Outbox/thay đổi chờ. Không đổi profile/account, bật TLS cũ hay tắt firewall.",
        "offline|disconnected|network","offline"),
    "OUTA-REMOTE-REVIEW": _rule("outlook","warning","Nghi phạm vi dịch vụ/ngoài client",
        "Snapshot báo webmail cũng lỗi hoặc chỉ dấu sự cố dịch vụ; chưa chứng minh nguyên nhân server.",
        "Chuyên viên hoặc quản trị viên có quyền kiểm trạng thái dịch vụ, scope tenant và kết nối; không sửa cache/profile để xử lý lỗi chưa phân lập.",
        "webmail|service|tenant|connection","offline quota"),
    "OUTA-LOCAL-REVIEW": _rule("outlook","info","Webmail được khai báo hoạt động",
        "Snapshot báo webmail hoạt động trong khi client lỗi, gợi ý phân lập phía client nhưng không xác nhận nguyên nhân.",
        "Xác minh cùng account do người dùng chọn, trạng thái mạng và client; không chia sẻ địa chỉ mail hoặc nội dung. Giữ nguyên cấu hình.",
        "webmail|client|connection","offline search"),
    "OUTA-SIGNIN": _rule("outlook","warning","Outlook yêu cầu xác thực",
        "Snapshot khai báo cần đăng nhập; chưa phân biệt lỗi account, mạng, chính sách hay phiên.",
        "Người dùng hoặc quản trị viên kiểm phiên và quyền bằng cơ chế hợp lệ. Không chuyển mật khẩu/mã MFA, token, không gỡ account hoặc đổi tenant.",
        "sign-in|authentication|MFA","offline variant","hold"),
    "OUTA-CONNECTION-REVIEW": _rule("outlook","info","Gửi/nhận hoặc kết nối cần phân lập",
        "Snapshot khai báo lỗi kết nối/gửi nhận; trạng thái account, quota, mạng và client có thể khác nhau.",
        "Chỉ kiểm trạng thái kết nối, Outbox ở mức tổng hợp, quota và webmail do người dùng xác minh. Không gửi thư test, đọc nội dung hoặc thay account/profile.",
        "send receive|connection|Outbox","offline quota"),
    "OUTA-QUOTA-WARNING": _rule("outlook","warning","Mailbox gần giới hạn",
        "Snapshot khai báo cảnh báo quota hộp thư; chưa có bằng chứng việc gửi/nhận đã bị chặn.",
        "Người dùng hoặc admin xem tổng dung lượng mailbox và quota áp dụng cho đúng account/plan. Không mặc định 50/100 GB; không xóa thư, dọn Deleted Items hay mua gói.",
        "mailbox|quota|warning|storage","quota exchange_limits"),
    "OUTA-QUOTA-SEND": _rule("outlook","high","Mailbox được khai báo chặn gửi",
        "Snapshot khai báo ngưỡng prohibit-send. Exchange có thể chặn gửi mà chưa chặn nhận; chưa kiểm tra quota thật.",
        "Admin có quyền xác minh đúng ngưỡng và mailbox. Không xóa thư, thay quota/license/retention hoặc sửa file OST/PST; giữ dữ liệu chờ.",
        "quota|prohibit send|mailbox","exchange_limits quota","hold"),
    "OUTA-QUOTA-SEND-RECEIVE": _rule("outlook","high","Mailbox được khai báo chặn gửi/nhận",
        "Snapshot khai báo ngưỡng prohibit-send-receive. Đây có thể là giới hạn mailbox dịch vụ, không phải thiếu đĩa cục bộ.",
        "Admin có quyền xác minh quota thực, account và mail flow; bảo toàn retention/dữ liệu. Không dọn thư, đổi license/quota hay tái tạo OST.",
        "mailbox full|prohibit receive|quota","exchange_limits quota","hold"),
    "OUTA-QUOTA-FULL": _rule("outlook","high","Mailbox đầy, chưa rõ ngưỡng",
        "Snapshot báo mailbox full nhưng chưa phân biệt cảnh báo, chặn gửi hay chặn nhận.",
        "Kiểm dung lượng và ngưỡng thực qua giao diện được phép/IT admin. Không suy ra quota cụ thể hoặc áp dụng quy trình dọn/xóa thư.",
        "mailbox full|quota|send receive","quota exchange_limits","hold"),
    "OUTA-QUOTA-SCOPE-REVIEW": _rule("outlook","warning","Ngưỡng quota chưa khớp loại account",
        "Snapshot dùng nhãn quota chặn gửi/nhận nhưng chưa xác nhận loại Exchange áp dụng.",
        "Xác minh giới hạn thực của đúng dịch vụ/provider qua người được phép. Không chuyển giới hạn Exchange sang Outlook.com, POP/IMAP/khác hoặc kết luận chắc chắn mail flow bị chặn.",
        "quota|Exchange|POP|IMAP","exchange_limits quota consumer_quota","hold"),
    "OUTA-QUOTA-NO-MATCH": _rule("outlook","info","Quota khai báo chưa giải thích sự cố",
        "Triệu chứng quota được khai báo nhưng metadata chưa xác nhận ngưỡng cảnh báo hay đầy của mailbox.",
        "Kiểm đúng scope mailbox, provider và quota cloud cá nhân nếu Outlook.com; không dọn thư hay cache theo suy đoán.",
        "mailbox quota|storage|unknown","quota consumer_quota"),
    "OUTA-CONSUMER-CLOUD-QUOTA": _rule("outlook","high","Quota cloud Outlook.com cá nhân",
        "Snapshot Outlook.com khai báo quota cloud cá nhân đầy. Microsoft mô tả hạn mức kho cloud cá nhân có thể ảnh hưởng gửi/nhận Outlook.com, khác quota mailbox.",
        "Người dùng kiểm cả quota mailbox và kho cloud của đúng tài khoản cá nhân qua giao diện được phép. Không suy từ OneDrive doanh nghiệp/khác tài khoản; không xóa/mua thêm.",
        "Outlook.com|cloud storage|OneDrive|quota","consumer_quota storage_faq","hold"),
    "OUTA-CONSUMER-CLOUD-WARN": _rule("outlook","warning","Quota cloud Outlook.com gần giới hạn",
        "Snapshot Outlook.com cá nhân khai báo cảnh báo quota cloud, chưa xác nhận vượt mức hoặc mail flow bị chặn.",
        "Xem cả dung lượng kho cloud và mailbox đúng account được phép. Không mua thêm, xóa thư/file hay suy ra cùng account OneDrive đang được khảo sát.",
        "Outlook.com|cloud storage|quota warning","consumer_quota storage_faq"),
    "OUTA-LOCAL-STORAGE": _rule("outlook","warning","Đĩa máy được khai báo thiếu chỗ",
        "Snapshot báo dung lượng cục bộ thấp, không chứng minh hết quota hộp thư.",
        "Kiểm tổng dung lượng máy, data file và cache ở mức tổng hợp với người có quyền; không dọn file/mail hay tự thay cache.",
        "disk full|local storage|cache","hang data"),
    "OUTA-MANAGED": _rule("outlook","info","Outlook thuộc môi trường quản lý",
        "Snapshot khai báo môi trường được quản lý.",
        "Chuyển quyết định cấu hình account, profile, policy, bảo mật, license hoặc repair cho quản trị viên được phép; báo cáo này chỉ tư vấn.",
        "managed|policy|admin","variant cached profile"),

    "ODVA-CONTEXT-MISSING": _rule("onedrive","info","Thiếu bối cảnh OneDrive",
        "Metadata cần thiết cho nhánh OneDrive còn thiếu hoặc chưa rõ.",
        "Xác định platform, loại account và trạng thái sync/availability liên quan bằng chỉ dấu tổng hợp; không gửi tên file/account/đường dẫn.",
        "metadata|unknown|sync","icons sync"),
    "ODVA-METADATA-CONFLICT": _rule("onedrive","warning","Chỉ dấu OneDrive không nhất quán",
        "Một số trạng thái sync, thay đổi cục bộ, lỗi hoặc availability đã khai báo mâu thuẫn hoặc khác thời điểm.",
        "Xác minh lại cùng client/account scope và thời điểm; giữ cả phiên bản local/cloud, không lấy nhãn up-to-date làm bằng chứng đủ.",
        "sync status|conflict|metadata","icons fod","hold"),
    "ODVA-LOCAL-CHANGES-HOLD": _rule("onedrive","high","Thay đổi OneDrive chưa đồng bộ",
        "Snapshot báo có thay đổi chưa đồng bộ hoặc bản cloud chưa được xác nhận trong khi có sự cố.",
        "Giữ nguyên bản cục bộ, bản cloud và bất kỳ phiên bản xung đột. Người có quyền xác minh các bản trước mọi quyết định; không reset, unlink, free-up-space, xóa hoặc ép sync.",
        "unsynced|cloud copy|sync pending","sync locked fod","hold"),
    "ODVA-CONFLICT-HOLD": _rule("onedrive","high","Xung đột phiên bản OneDrive",
        "Snapshot khai báo conflict, có thể có nhiều phiên bản độc lập.",
        "Giữ cả hai bản; người sở hữu đối chiếu phiên bản và thay đổi trước khi chọn hợp nhất. Không tự overwrite, đổi tên, xóa bản trùng hoặc reset.",
        "conflict|duplicate|version","restrictions sync","hold"),
    "ODVA-DATA-FILE-HOLD": _rule("onedrive","high","Mail data file cản OneDrive",
        "Snapshot báo item PST/OST liên quan cản đồng bộ. Mail data file đang dùng hoặc lớn có thể ảnh hưởng sync, chưa xác định tệp thật.",
        "Bảo toàn cả local/cloud và dữ liệu mail, xác minh Outlook đã đóng và backup độc lập; cần kế hoạch riêng được duyệt trước việc chuyển tệp. Không di chuyển/xóa/PST repair/unlink.",
        "PST|OST|file in use|processing changes","processing pst_sync locked","hold"),
    "ODVA-PAUSED": _rule("onedrive","info","OneDrive đang tạm dừng",
        "Snapshot khai báo sync paused; tệp có thể chưa cập nhật giữa các thiết bị.",
        "Người dùng kiểm lý do pause và kết nối/băng thông; chỉ xem trạng thái. Không tự resume khi còn conflict, unsynced changes hoặc policy.",
        "paused|sync|pause","icons"),
    "ODVA-SYNCING": _rule("onedrive","info","OneDrive đang đồng bộ",
        "Snapshot nêu sync in progress; đây có thể là trạng thái hoạt động bình thường, không phải xác nhận lỗi.",
        "Quan sát tiến độ tổng hợp và kết nối; không mở item để ép sync, reset, unlink hoặc xóa dữ liệu.",
        "syncing|sync in progress|blue arrows","icons"),
    "ODVA-PENDING": _rule("onedrive","warning","OneDrive đang pending",
        "Snapshot khai báo pending. Có thể là hoạt động bình thường hoặc hàng đợi chậm, chưa đủ chứng minh bị kẹt.",
        "Kiểm trạng thái tổng hợp và xu hướng theo thời gian, dung lượng, kết nối. Chờ kiểm chứng; không xóa cache tạm, reset hoặc ép sync.",
        "pending|syncing|queue","icons pending"),
    "ODVA-PROCESSING": _rule("onedrive","warning","OneDrive đang Processing changes",
        "Snapshot nêu Processing changes; có thể liên quan item mở, item lớn hoặc nhiều thay đổi.",
        "Quan sát chỉ dấu hoạt động tổng hợp và dung lượng; người dùng bảo toàn dữ liệu đang mở. Không tự đóng ứng dụng cưỡng bức, di chuyển tệp hoặc reset.",
        "processing changes|queue|large file","processing"),
    "ODVA-ERROR-REVIEW": _rule("onedrive","warning","OneDrive lỗi sync chưa phân loại",
        "Snapshot báo lỗi nhưng chưa đủ chỉ dấu nguyên nhân cụ thể.",
        "Người dùng xem trạng thái cloud icon, nhóm lỗi, kết nối, quota và bản cloud trong phiên được phép. Chỉ cung cấp mã allowlist/nhóm lỗi tổng hợp; không gửi log.",
        "red x|sync error|error","sync icons error_codes"),
    "ODVA-NOT-RUNNING": _rule("onedrive","warning","OneDrive không chạy được khai báo",
        "Snapshot báo sync client không chạy; không xác nhận tiến trình thật.",
        "Kiểm tình trạng icon/app và platform trong phiên của người dùng. Với máy quản lý, hỏi IT về policy; không tự cài, chạy lại, đổi registry hoặc gỡ account.",
        "not running|missing icon|startup","running policy"),
    "ODVA-SIGNIN": _rule("onedrive","warning","OneDrive chưa kết nối/xác thực",
        "Snapshot báo chưa đăng nhập hoặc nhóm lỗi auth; chưa xác định tenant/account gây lỗi.",
        "Người dùng kiểm phiên hợp lệ hoặc nhờ IT xác minh quyền. Không gửi mật khẩu, mã MFA, token; không unlink, relink hoặc đổi account.",
        "sign-in|auth|not connected","signin error_codes","hold"),
    "ODVA-ACCOUNT-MISMATCH": _rule("onedrive","warning","Mã lỗi account/mismatch được khai báo",
        "Mã 0x8004de85/0x8004de8a được Microsoft liên hệ với vấn đề account hoặc không khớp account cá nhân/công việc. Chưa chứng minh trường hợp cụ thể.",
        "Chuyên viên xác minh loại account và quyền trong phiên được phép, không thu email/tenant ID. Không gỡ, thêm hoặc đổi account để thử.",
        "0x8004de85|0x8004de8a|account mismatch","error_codes signin","hold"),
    "ODVA-NETWORK": _rule("onedrive","warning","OneDrive có chỉ dấu lỗi kết nối",
        "Snapshot khai báo mạng offline/error hoặc nhóm network; chưa xác nhận đường truyền/TLS/policy.",
        "Kiểm kết nối, trạng thái dịch vụ và web cùng scope bằng phiên được phép; chuyển IT nếu cần. Không hạ TLS, tắt firewall/VPN/proxy/AV, sửa DNS hoặc rejoin thiết bị.",
        "network|offline|connection","sync signin"),
    "ODVA-CLOUD-CONNECT-CODE": _rule("onedrive","warning","Mã lỗi kết nối cloud được khai báo",
        "Microsoft ghi nhận 0x8004de40/0x8004de88 liên quan kết nối cloud trong tài liệu OneDrive for Business; cần xác minh khả năng áp dụng cho account/client.",
        "Kiểm mạng và trạng thái dịch vụ với IT. Không tự đổi TLS/cipher, registry, proxy, firewall, VPN hoặc tách/join thiết bị khỏi tổ chức.",
        "0x8004de40|0x8004de88|cloud connection","cloud_connect sync"),
    "ODVA-PROXY-CODE": _rule("onedrive","warning","Mã lỗi proxy được khai báo",
        "Microsoft liên hệ 0x8004de42 với proxy yêu cầu xác thực; đây là gợi ý kiểm tra, không kết luận proxy chắc chắn gây lỗi.",
        "Quản trị viên có quyền kiểm policy proxy và kết nối Microsoft 365; không bỏ qua proxy, giảm bảo mật hoặc nhập credential vào công cụ.",
        "0x8004de42|proxy|connection","error_codes restrictions"),
    "ODVA-PERMISSION-POLICY": _rule("onedrive","warning","Nghi quyền hoặc chính sách sync",
        "Snapshot khai báo nhóm lỗi permission/policy. Tệp thư viện hoặc folder có thể chịu quyền và chính sách tổ chức.",
        "Nhờ owner/admin có quyền xác minh quyền sử dụng, policy và scope. Không đổi ACL, chia sẻ, permission, registry hay bypass policy.",
        "permission|policy|SharePoint|access","locked policy restrictions","hold"),
    "ODVA-CLOUD-QUOTA-FULL": _rule("onedrive","high","OneDrive/cloud quota được khai báo đầy",
        "Snapshot báo cloud quota full; có thể ảnh hưởng upload/edit/sync. Đây không phải phép đo dung lượng ổ máy hay mailbox Exchange.",
        "Người dùng hoặc admin xem usage/quota của đúng personal drive, work drive hoặc thư viện; giữ bản local và cloud. Không xóa file/thùng rác, mua gói hoặc chỉnh quota.",
        "cloud quota|OneDrive full|storage","cloud_full storage_faq","hold"),
    "ODVA-CLOUD-QUOTA-REVIEW": _rule("onedrive","warning","Quota cloud cần xác minh",
        "Snapshot báo warning quota hoặc nhóm lỗi quota nhưng chưa chứng minh vượt mức.",
        "Xem tổng usage/quota trên đúng scope được phép; không gán số GB hay suy ra thiếu dung lượng ổ máy. Không dọn hoặc mua thêm.",
        "quota warning|cloud storage","cloud_full"),
    "ODVA-FROZEN-CODE": _rule("onedrive","high","Mã 0x8004def7 cần xem phạm vi",
        "Microsoft mô tả 0x8004def7 trong FAQ tài khoản cá nhân có thể liên quan vượt quota hoặc ít đăng nhập; chưa xác định account bị frozen hoặc nguyên nhân.",
        "Xác minh đúng phạm vi personal/work với chủ account hoặc IT, giữ dữ liệu local/cloud và kiểm quota. Không tự đăng nhập, gỡ account, xóa hoặc mua thêm.",
        "0x8004def7|frozen|quota","storage_faq cloud_full","hold"),
    "ODVA-LOCAL-STORAGE": _rule("onedrive","warning","Dung lượng đĩa cục bộ thấp",
        "Snapshot báo thiếu đĩa cục bộ hoặc nhóm local_disk; khác cloud quota.",
        "Kiểm dung lượng đĩa và trạng thái availability tổng hợp; chưa được giả định mọi tệp đã có bản cloud. Không dọn thư mục sync, tải toàn bộ hay free-up-space.",
        "disk full|local storage|OneDrive","disk_full fod","hold"),
    "ODVA-FOD-CLOUD-ONLY": _rule("onedrive","info","Placeholder online-only được khai báo",
        "Snapshot báo item online-only hoặc hỗn hợp; cloud placeholder không chứa đầy đủ dữ liệu cục bộ, việc mở có thể tải xuống.",
        "Chỉ khảo sát trạng thái icon; không mở/hydrate, không đọc nội dung, không xóa placeholder. Xóa item sync có thể ảnh hưởng cloud và các thiết bị.",
        "online only|placeholder|Files On-Demand","fod icons","hold"),
    "ODVA-FOD-OFFLINE-NEED": _rule("onedrive","warning","Nhu cầu offline chưa phù hợp availability",
        "Snapshot cần làm việc offline nhưng item được báo online-only/hỗn hợp hoặc chưa rõ availability. Có thể thiếu dữ liệu cục bộ.",
        "Người dùng xác minh item cần thiết, mạng, quyền và dung lượng; nếu cần tải một item cụ thể phải được phép riêng. Không mở placeholder hoặc chọn download all.",
        "offline|online-only|Files On-Demand","fod","hold"),
    "ODVA-FOD-SPACE-REVIEW": _rule("onedrive","info","Dữ liệu giữ cục bộ và dung lượng",
        "Snapshot báo dữ liệu locally/always available hoặc hỗn hợp khi đĩa thấp. Những mục tải xuống chiếm chỗ nhưng không phải tất cả đều có thể bỏ an toàn.",
        "Người dùng xem availability và bản cloud/unsynced trước từng quyết định; không đánh đồng free-up-space với xóa cloud, nhưng công cụ không thực hiện cả hai.",
        "always keep|locally available|disk space","fod disk_full","hold"),
    "ODVA-FOD-PROVIDER": _rule("onedrive","warning","Chỉ dấu lỗi Files On-Demand",
        "Snapshot khai báo nhóm Files On-Demand hoặc mã 0x8007016a. Cần kiểm tra trạng thái provider/client đúng nền tảng, không kết luận file hỏng.",
        "Kiểm icon, platform, trạng thái Files On-Demand và bản cloud với người dùng có quyền. Không reset OneDrive, tắt Files On-Demand, hydrate hoặc tải toàn bộ.",
        "0x8007016a|Files On-Demand|provider","error_codes fod","hold"),
    "ODVA-KFM-ISSUE": _rule("onedrive","high","Known Folder Move/folder backup cần bảo toàn",
        "Snapshot báo folder backup lỗi, thiếu/nhân đôi folder hoặc nghi chuyển hướng sang tổ chức khác; folder có thể thay vị trí mà chưa mất dữ liệu.",
        "Người dùng/IT xác minh Desktop/Documents/Pictures và scope backup bằng trạng thái tổng hợp. Giữ mọi bản local/cloud, không stop backup, move, merge, delete hay đổi redirect.",
        "Known Folder Move|Desktop|Documents|folder backup|empty folder","folder_backup kfm","hold"),
    "ODVA-KFM-POLICY": _rule("onedrive","info","Folder backup thuộc policy",
        "Snapshot khai báo Known Folder Move do policy hoặc máy quản lý có dấu hiệu KFM.",
        "Quản trị viên xác minh chính sách/chuyển hướng đúng tenant; không chỉnh registry/GPO, tắt backup hoặc bypass kiểm soát.",
        "KFM|policy|known folders","kfm policy","hold"),
    "ODVA-LOCKED-FILE": _rule("onedrive","warning","Nghi item đang được ứng dụng sử dụng",
        "Snapshot nêu nhóm lỗi file in use/locked. Item mở hoặc đang được lưu có thể cản sync.",
        "Người dùng xác minh thay đổi đã lưu và ứng dụng sở hữu item; không ép đóng tiến trình, chuyển/xóa tệp hoặc dùng công cụ mở khóa.",
        "file in use|locked|sync","locked processing","hold"),
    "ODVA-PATH-REVIEW": _rule("onedrive","warning","Nghi giới hạn tên/path/loại item",
        "Snapshot báo nhóm lỗi name/path hoặc unsupported type; chưa đo hay phân tích đường dẫn thật.",
        "Người dùng đối chiếu hạn chế hiện hành Microsoft cho đúng loại OneDrive/SharePoint. Chỉ cung cấp nhóm lỗi tổng hợp, không gửi đường dẫn/tên thật; không rename/move/delete tự động.",
        "path length|invalid name|unsupported type","restrictions","hold"),
    "ODVA-REMOTE-REVIEW": _rule("onedrive","warning","Nghi phạm vi dịch vụ/ngoài client",
        "Snapshot báo web cũng lỗi hoặc có chỉ dấu sự cố dịch vụ; chưa xác định là lỗi cloud.",
        "IT hoặc người dùng có quyền kiểm tình trạng dịch vụ, đúng scope và quyền truy cập web; không sửa client trước khi phân lập.",
        "service health|web|cloud","signin sync"),
    "ODVA-LOCAL-REVIEW": _rule("onedrive","info","Web được khai báo hoạt động",
        "Snapshot báo truy cập web hoạt động trong khi sync client lỗi; gợi ý phân lập phía client, không chứng minh bản cloud đã đầy đủ.",
        "Xác minh cùng scope và phiên bản sync client trong phiên được phép; không dùng web truy cập được để tự xóa bản local hay reset.",
        "web works|sync client|local","signin sync","hold"),
    "ODVA-MANAGED": _rule("onedrive","info","OneDrive thuộc môi trường quản lý",
        "Snapshot khai báo môi trường được quản lý.",
        "Chuyển quyền, account, policy, quota, KFM và mọi thay đổi sync client cho quản trị viên được phép; công cụ không thao tác.",
        "admin|managed|policy","policy signin"),
}

RULES = MappingProxyType(_RULES)
LIMITATIONS = (
    "Chỉ phân loại metadata tổng hợp do người dùng khai báo; không xác minh máy, dịch vụ, mailbox, file, profile, account, bản sao hoặc quota thực.",
    "Không mở thư/tệp, PST/OST, placeholder, log hoặc account; không đọc credential, registry, tiến trình, đường dẫn hoặc tenant ID.",
    "Không chạy reset, unlink/relink, repair, index rebuild, đổi profile/cache, account, GPO/registry, security, sync settings, hydrate, xóa, di chuyển hoặc ghi đè.",
    "Classic Outlook và new Outlook khác khả năng theo phiên bản; dùng tài liệu tương ứng hiện hành, không đoán từ tên tệp.",
    "Không có native validation, không tự sửa, mọi thay đổi cần quy trình riêng có phê duyệt và xác minh dữ liệu.",
)


class _Invalid(ValueError):
    pass


def _object(obj: Any, allowed) -> dict:
    if type(obj) is not dict or len(obj) > len(allowed):
        raise _Invalid()
    # Reject every unknown/non-string field without reading its value.
    if any(type(key) is not str or key not in allowed for key in obj):
        raise _Invalid()
    return obj


def _validate_section(section, schema):
    _object(section, schema)
    for key, value in section.items():
        spec = schema[key]
        if spec is bool:
            if type(value) is not bool:
                raise _Invalid()
        else:
            if type(value) is not str or len(value) > 48 or value not in spec:
                raise _Invalid()


def _finding(code):
    r = RULES[code]
    return {"code": code, "severity": r.severity, "message": r.message,
            "recommendation": r.recommendation,
            "evidence": {"basis": "declared_aggregate_snapshot",
                         "confidence": "heuristic_or_scope_guard",
                         "action_class": r.action,
                         "native_validation": "NOT_RUN",
                         "sources": [SOURCES[key] for key in r.refs]}}


def catalog_records() -> list[dict[str, Any]]:
    """Fresh static entries; same source as every possible rule output."""
    return [
        {"id": code, "app": rule.app, "status": "advisory", "title": rule.title,
         "symptoms": list(rule.symptoms),
         "sources": [{"url": SOURCES[key], "kind": "microsoft-primary"} for key in rule.refs],
         "scope": "Metadata tổng hợp Outlook/OneDrive đã khai báo; chẩn đoán/tư vấn thủ công, không bảo đảm nguyên nhân hay thay đổi hệ thống.",
         "implementation": "outlook_onedrive_advisor.py", "native_validation": "NOT_RUN", "auto_repair": False}
        for code, rule in RULES.items()
    ]


def _result(status, codes, sections=(), supported=True):
    # Never include raw input/exception/hash/identity or even unknown field names.
    unique = list(dict.fromkeys(codes))
    return {"status": status, "findings": [_finding(code) for code in unique],
            "metadata": {"mode": "synthetic_metadata_only", "verification": "NOT_VERIFIED",
                         "schema_version_supported": supported, "sections_supplied": list(sections),
                         "section_count": len(sections), "native_validation": "NOT_RUN",
                         "auto_repair": False, "modified_files": 0},
            "limitations": list(LIMITATIONS)}


def _known(section, key):
    return key in section and section[key] != "unknown"


def _outlook(o, codes):
    """Preservation + context guards, then version-aware symptom branching."""
    add = codes.append
    issue = o.get("issue", "unknown")
    variant = o.get("variant", "unknown")
    account = o.get("account_kind", "unknown")
    df = o.get("data_file_type", "unknown")
    location = o.get("data_file_location", "unknown")
    cache = o.get("cached_mode", "unknown")
    win = o.get("cache_window", "unknown")
    offline = o.get("offline_access", "unknown")
    indexing = o.get("indexing_state", "unknown")
    profile = o.get("profile_state", "unknown")
    pending = o.get("unsynced_changes")
    server_confirmed = o.get("server_copy_confirmed")
    partial = False
    ambiguous = variant not in ("classic", "new")
    # Distinct client schemas. Do not infer version from data file or indexing.
    classic_indicator = (cache in ("cached_exchange", "online_exchange")
                         or indexing in ("pending", "complete", "disabled", "not_included")
                         or o.get("addin_state") == "suspected")
    new_indicator = offline in ("enabled", "disabled")
    cache_conflict = ((variant == "new" and classic_indicator)
                      or (variant == "classic" and new_indicator)
                      or (cache in ("cached_exchange", "online_exchange") and account in ("imap", "pop"))
                      or (cache == "online_exchange" and win in ("limited", "all")))
    file_conflict = (df == "none" and (location != "unknown" or o.get("data_file_size_state") in ("large_reported", "normal_reported")))
    link_conflict = (o.get("connection_state") == "connected"
                     and o.get("network_state") in ("offline", "error"))
    cloud_scope_conflict = (account not in ("outlook_com", "unknown")
                            and o.get("consumer_cloud_quota") in ("ok", "warning", "full"))
    if cache_conflict or file_conflict or link_conflict or cloud_scope_conflict:
        add("OUTA-METADATA-CONFLICT")
        partial = True
    if ambiguous:
        add("OUTA-VARIANT-AMBIGUOUS")
        partial = True

    # Preserve evidence even when metadata is incomplete/contradictory.
    if pending is True:
        add("OUTA-UNSYNCED-HOLD")
    if df in ("pst", "both"):
        if o.get("pst_backup_state") == "verified":
            add("OUTA-PST-REVIEW")
        else:
            add("OUTA-PST-HOLD")
            if not _known(o, "pst_backup_state"):
                partial = True
    if df in ("ost", "both"):
        if (pending is False and server_confirmed is True and not cache_conflict
                and variant == "classic" and account in ("exchange_online", "exchange_server", "outlook_com", "imap")):
            add("OUTA-OST-REVIEW")
        else:
            add("OUTA-OST-HOLD")
            if (pending is None or server_confirmed is None or variant != "classic"
                    or account not in ("exchange_online", "exchange_server", "outlook_com", "imap")):
                partial = True
    if (issue == "data_file" or location in ("onedrive_or_sharepoint", "network")) and df in ("unknown", "none"):
        add("OUTA-DATA-TYPE-UNKNOWN")
        partial = True
    if location == "onedrive_or_sharepoint":
        add("OUTA-DATA-SYNC-FOLDER")
    elif location == "network":
        add("OUTA-DATA-NETWORK")
    if (o.get("data_file_size_state") == "large_reported" and variant == "classic"
            and df in ("pst", "ost", "both")):
        add("OUTA-DATA-SIZE")
    if issue == "data_file" and variant == "new":
        add("OUTA-NEW-DATA-REVIEW")

    quota = o.get("mailbox_quota", "unknown")
    quota_rules = {"warning": "OUTA-QUOTA-WARNING", "prohibit_send": "OUTA-QUOTA-SEND",
                   "prohibit_send_receive": "OUTA-QUOTA-SEND-RECEIVE", "full": "OUTA-QUOTA-FULL"}
    if quota in quota_rules:
        if quota in ("prohibit_send", "prohibit_send_receive") and account not in ("exchange_online", "exchange_server"):
            add("OUTA-QUOTA-SCOPE-REVIEW")
            partial = True
        else:
            add(quota_rules[quota])
        if quota == "full" or account == "unknown":
            partial = True
    elif issue == "quota" and not (account == "outlook_com" and o.get("consumer_cloud_quota") in ("warning", "full")):
        add("OUTA-QUOTA-NO-MATCH")
        partial = True
    if account == "outlook_com" and o.get("consumer_cloud_quota") == "full":
        add("OUTA-CONSUMER-CLOUD-QUOTA")
    elif account == "outlook_com" and o.get("consumer_cloud_quota") == "warning":
        add("OUTA-CONSUMER-CLOUD-WARN")
    elif account == "unknown" and o.get("consumer_cloud_quota") == "full":
        partial = True
    if o.get("local_storage") == "low":
        add("OUTA-LOCAL-STORAGE")

    if issue in ("startup", "slow"):
        if variant == "classic":
            add("OUTA-CLASSIC-STARTUP")
        elif variant == "new":
            add("OUTA-NEW-STARTUP")
    if (issue == "profile" or profile in ("suspected", "default_missing")
            or (profile == "multiple" and issue in ("startup", "slow", "search", "connection", "send_receive"))):
        if variant == "classic" and not cache_conflict:
            add("OUTA-CLASSIC-PROFILE")
        elif variant == "new":
            add("OUTA-NEW-PROFILE-REVIEW")
    if variant == "classic" and o.get("addin_state") == "suspected" and not cache_conflict:
        add("OUTA-CLASSIC-ADDIN")

    is_offline = (o.get("network_state") in ("offline", "error")
                  or o.get("connection_state") in ("work_offline", "disconnected"))
    if issue == "search":
        if variant == "classic" and not cache_conflict:
            if account in ("exchange_online", "exchange_server", "outlook_com") and cache == "online_exchange":
                add("OUTA-CLASSIC-ONLINE-SEARCH")
            elif indexing in ("pending", "disabled", "not_included"):
                add("OUTA-CLASSIC-SEARCH-INDEX")
            else:
                add("OUTA-CLASSIC-SEARCH-REVIEW")
                if indexing == "unknown":
                    partial = True
            if (account in ("exchange_online", "exchange_server", "outlook_com")
                    and cache == "cached_exchange" and win == "limited"
                    and (o.get("search_result") == "old_items_missing" or is_offline)):
                add("OUTA-CACHE-LIMIT")
        elif variant == "new":
            add("OUTA-NEW-SEARCH")
            if is_offline:
                add("OUTA-NEW-OFFLINE-LIMIT")
        if o.get("search_scope") in ("current_folder", "current_mailbox", "archive", "shared_mailbox"):
            add("OUTA-SEARCH-SCOPE")
        if not _known(o, "search_scope") or not _known(o, "search_result"):
            partial = True
    if is_offline:
        add("OUTA-OFFLINE")
        if variant == "new":
            add("OUTA-NEW-OFFLINE-LIMIT")
        elif (variant == "classic" and not cache_conflict and cache == "cached_exchange"
              and win == "limited" and account in ("exchange_online", "exchange_server", "outlook_com")):
            add("OUTA-CACHE-LIMIT")
    if o.get("connection_state") == "signin_required":
        add("OUTA-SIGNIN")
    if issue in ("connection", "send_receive"):
        add("OUTA-CONNECTION-REVIEW")
    # A successful web login alone is not comparable to searching local PST,
    # classic profile startup, or mailbox quota. web_result means same symptom
    # in a like-for-like authorized account/scope; local-only stores are excluded.
    web_comparable = (issue in ("connection", "send_receive", "search")
                      and not (issue == "search" and df in ("pst", "both")))
    if o.get("service_status") == "incident" or (web_comparable and o.get("web_result") == "fails"):
        add("OUTA-REMOTE-REVIEW")
    elif web_comparable and o.get("web_result") == "works":
        add("OUTA-LOCAL-REVIEW")

    if o.get("managed") is True:
        add("OUTA-MANAGED")
    if (issue == "unknown" or account == "unknown"
            or (issue in ("connection", "send_receive") and not _known(o, "connection_state"))
            or (issue in ("send_receive", "quota") and quota == "unknown"
                and not (account == "outlook_com" and o.get("consumer_cloud_quota") == "full"))
            or (issue == "data_file" and (df in ("unknown", "none") or location == "unknown"))
            or (issue == "search" and variant == "classic" and account in ("exchange_online", "exchange_server")
                and (cache == "unknown" or (cache == "cached_exchange" and win == "unknown")))
            or (issue == "search" and variant == "new" and offline == "unknown")):
        partial = True
    if partial:
        add("OUTA-CONTEXT-MISSING")
    return partial


def _onedrive(d, codes):
    add = codes.append
    sync = d.get("sync_state", "unknown")
    category = d.get("error_category", "unknown")
    code = d.get("error_code", "unknown")
    conflict = sync == "conflict" or d.get("conflict_state") == "present"
    account = d.get("account_kind", "unknown")
    platform = d.get("platform", "unknown")
    scope = d.get("scope", "unknown")
    kfm = d.get("kfm_state", "unknown")
    kissue = d.get("kfm_issue", "unknown")
    avail = d.get("availability", "unknown")
    fod = d.get("files_on_demand", "unknown")
    pending = d.get("unsynced_changes")
    cloud_confirmed = d.get("cloud_copy_confirmed")
    problem = sync in ("syncing", "pending", "processing_changes", "paused", "conflict", "error",
                       "not_signed_in", "not_running") or conflict or category not in ("unknown", "none") or code not in ("unknown", "none")
    partial = False
    conflict_indicators = (
        (sync == "up_to_date" and (pending is True or conflict or category not in ("unknown", "none")
                                   or code not in ("unknown", "none")))
        or (sync == "conflict" and d.get("conflict_state") == "none")
        or (platform == "windows" and fod == "disabled" and avail == "online_only")
        or (platform == "mac" and code == "0x8007016a")
        or (category == "quota" and d.get("cloud_quota") == "ok")
        or (scope == "sharepoint_library" and (account == "personal" or kfm in ("on", "policy_managed", "error")))
        or (category == "none" and code not in ("unknown", "none"))
        or (d.get("network_state") == "offline" and d.get("web_result") == "works")
    )
    code_category = {
        "0x8004de40": ("network", "auth"), "0x8004de88": ("network", "auth"),
        "0x8004de42": ("network", "auth", "policy"), "0x8004def7": ("quota", "auth"),
        "0x8004de85": ("auth",), "0x8004de8a": ("auth",),
        "0x8007016a": ("files_on_demand",),
    }
    if code in code_category and category not in ("unknown", "none") and category not in code_category[code]:
        conflict_indicators = True
    if conflict_indicators:
        partial = True
        add("ODVA-METADATA-CONFLICT")
    if pending is True or (problem and cloud_confirmed is not True):
        add("ODVA-LOCAL-CHANGES-HOLD")
    if conflict:
        add("ODVA-CONFLICT-HOLD")
    data_block = d.get("blocking_item_type") in ("outlook_pst", "outlook_ost")
    if data_block:
        add("ODVA-DATA-FILE-HOLD")

    if sync == "paused":
        add("ODVA-PAUSED")
    elif sync == "syncing":
        add("ODVA-SYNCING")
    elif sync == "pending":
        add("ODVA-PENDING")
    elif sync == "processing_changes":
        add("ODVA-PROCESSING")
    elif sync == "not_running":
        add("ODVA-NOT-RUNNING")
    elif sync == "not_signed_in":
        add("ODVA-SIGNIN")
    elif sync == "error" and category in ("none", "unknown") and code in ("none", "unknown"):
        add("ODVA-ERROR-REVIEW")
        partial = True

    if category == "auth":
        add("ODVA-SIGNIN")
    if category == "network" or d.get("network_state") in ("offline", "error"):
        add("ODVA-NETWORK")
    if category in ("permission", "policy"):
        add("ODVA-PERMISSION-POLICY")
    if code in ("0x8004de85", "0x8004de8a"):
        add("ODVA-ACCOUNT-MISMATCH")
    if code in ("0x8004de40", "0x8004de88"):
        add("ODVA-CLOUD-CONNECT-CODE")
    if code == "0x8004de42":
        add("ODVA-PROXY-CODE")
    if code == "0x8004def7":
        add("ODVA-FROZEN-CODE")
        if account != "personal":
            partial = True  # source is personal FAQ, never assume same scope
    quota = d.get("cloud_quota", "unknown")
    if quota == "full":
        add("ODVA-CLOUD-QUOTA-FULL")
    elif quota == "warning" or category == "quota":
        add("ODVA-CLOUD-QUOTA-REVIEW")
    disk_low = d.get("local_storage") == "low" or category == "local_disk"
    if disk_low:
        add("ODVA-LOCAL-STORAGE")

    if avail in ("online_only", "mixed"):
        add("ODVA-FOD-CLOUD-ONLY")
    if d.get("offline_need") is True and avail in ("online_only", "mixed", "unknown"):
        add("ODVA-FOD-OFFLINE-NEED")
        if avail == "unknown":
            partial = True
    if disk_low and avail in ("locally_available", "always_available", "mixed"):
        add("ODVA-FOD-SPACE-REVIEW")
    if category == "files_on_demand" or code == "0x8007016a":
        add("ODVA-FOD-PROVIDER")
    kfm_issue = kfm in ("partial", "error") or kissue not in ("unknown", "none") or category == "known_folder_move"
    if kfm_issue:
        add("ODVA-KFM-ISSUE")
    if kfm == "policy_managed" or (d.get("managed") is True and (kfm == "on" or kfm_issue)):
        add("ODVA-KFM-POLICY")
    if category == "file_in_use":
        add("ODVA-LOCKED-FILE")
    if category in ("name_path", "unsupported_type"):
        add("ODVA-PATH-REVIEW")
    if d.get("service_status") == "incident" or (problem and d.get("web_result") == "fails"):
        add("ODVA-REMOTE-REVIEW")
    elif problem and d.get("web_result") == "works":
        add("ODVA-LOCAL-REVIEW")
    if d.get("managed") is True:
        add("ODVA-MANAGED")

    if (sync == "unknown" or account == "unknown" or platform == "unknown" or scope == "unknown"
            or (problem and (pending is None or cloud_confirmed is None))
            or (category == "quota" and quota == "unknown")
            or (kfm_issue and (kfm == "unknown" or kissue == "unknown"))
            or (category == "files_on_demand" and (fod == "unknown" or avail == "unknown"))):
        partial = True
    if partial:
        add("ODVA-CONTEXT-MISSING")
    return partial


def analyze_outlook_onedrive(data: dict[str, Any]) -> dict[str, Any]:
    """Strict finite-schema analyzer; no raw input echo, I/O, mutation or native diagnosis."""
    try:
        root = _object(data, ROOT_KEYS)
        version = root.get("schema_version")
        if type(version) is not int:
            raise _Invalid()
        if version != 1:
            return _result("unsupported", ("OOD-SCHEMA-UNSUPPORTED",), supported=False)
        for section in SECTIONS:
            if section in root:
                _validate_section(root[section], SCHEMA[section])
    except _Invalid:
        return _result("blocked", ("OOD-SNAPSHOT-INVALID",), supported=False)
    sections = tuple(s for s in SECTIONS if s in root)
    if not sections:
        return _result("partial", ("OOD-SNAPSHOT-EMPTY",))
    codes = []
    partial = False
    if "outlook" in sections:
        partial = _outlook(root["outlook"], codes) or partial
    if "onedrive" in sections:
        partial = _onedrive(root["onedrive"], codes) or partial
    if len(sections) == 2:
        o, d = root["outlook"], root["onedrive"]
        df, blocking = o.get("data_file_type"), d.get("blocking_item_type")
        if (o.get("data_file_location") == "onedrive_or_sharepoint"
                and ((blocking == "outlook_pst" and df in ("pst", "both"))
                     or (blocking == "outlook_ost" and df in ("ost", "both")))
                and (d.get("sync_state") in ("pending", "syncing", "processing_changes", "conflict", "error")
                     or d.get("error_category") == "file_in_use")):
            codes.append("OOD-MAIL-SYNC-INTERACTION")
    if not codes:
        codes.append("OOD-NO-RULE-MATCH")
    # Preservation holds/high severity first; deterministic without data echo.
    codes = sorted(dict.fromkeys(codes), key=lambda c: {"high": 0, "warning": 1, "info": 2}[RULES[c].severity])
    return _result("partial" if partial else "observed", codes, sections)


__all__ = ["analyze_outlook_onedrive", "catalog_records", "SCHEMA", "RULES", "SOURCES"]

