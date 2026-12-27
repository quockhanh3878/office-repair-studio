"""M365/Windows advisory from a closed, synthetic metadata schema.

Pure stdlib + shared finding serializer. No registry/services/network/Office/
credentials/logs/system calls. The snapshot is an unverified declaration; rules
recommend manual diagnostic paths, never execute or confirm repair/activation.
"""
from __future__ import annotations

from typing import Any
from common import finding

LIMITATIONS = (
    "Chỉ tư vấn trên snapshot tổng hợp đã được cung cấp; không đọc máy, nhật ký, tài khoản hoặc tệp thật.",
    "Không xác minh phiên bản đã cài, tình trạng license, lỗi phần cứng hoặc nguyên nhân sự cố.",
    "Không chạy Office, Get Help, sửa cài đặt, registry, dịch vụ, kích hoạt, đăng nhập hoặc thay đổi bảo mật.",
    "Phiên bản, channel, vòng đời và quyền quản trị phải được đối chiếu theo tài liệu Microsoft hiện hành.",
    "Mọi sửa đổi, cài đặt, đăng nhập, khởi động lại hoặc xóa hàng đợi cần phạm vi và xác nhận riêng.",
)

SOURCES = {
    "inventory": "https://learn.microsoft.com/en-us/microsoft-365-apps/updates/microsoft-guidance-on-office-build-install",
    "channels": "https://learn.microsoft.com/en-us/microsoft-365-apps/updates/overview-update-channels",
    "unification": "https://learn.microsoft.com/en-us/microsoft-365-apps/updates/unified-update-channels",
    "policy": "https://learn.microsoft.com/en-us/microsoft-365-apps/updates/change-update-channels",
    "c2r_update": "https://learn.microsoft.com/en-us/microsoft-365-apps/updates/overview-update-process-microsoft-365-apps",
    "repair": "https://support.microsoft.com/en-us/office/lifecycle/repair-an-office-application",
    "app_repair": "https://support.microsoft.com/en-us/windows/apps/repair-apps-and-programs-in-windows",
    "activation": "https://support.microsoft.com/en-us/microsoft-365-activation-licensing/office-install/unlicensed-product-and-activation-errors-in-office",
    "licensing": "https://learn.microsoft.com/en-us/microsoft-365-apps/licensing-activation/overview-licensing-activation-microsoft-365-apps",
    "identity": "https://learn.microsoft.com/en-us/troubleshoot/microsoft-365/authentication/automatic-authentication-fails",
    "webview2": "https://learn.microsoft.com/en-us/microsoft-365-apps/deploy/webview2-install",
    "web_addins": "https://learn.microsoft.com/en-us/office/dev/add-ins/concepts/browsers-used-by-office-web-add-ins",
    "addin_help": "https://learn.microsoft.com/en-us/office/dev/add-ins/testing/testing-and-troubleshooting",
    "safe_mode": "https://support.microsoft.com/en-us/office/lifecycle/open-office-apps-in-safe-mode-on-a-windows-pc",
    "crash": "https://support.microsoft.com/en-us/office/lifecycle/i-get-a-stopped-working-error-when-i-start-office-applications-on-my-pc",
    "excel_hang": "https://support.microsoft.com/en-us/excel/excel-not-responding-hangs-freezes-or-stops-working",
    "document": "https://support.microsoft.com/en-gb/word/open-a-document-after-a-file-corruption-error",
    "old_office": "https://learn.microsoft.com/en-us/microsoft-365-apps/end-of-support/resources",
    "ltsc2021": "https://learn.microsoft.com/en-us/lifecycle/announcements/office-ltsc-2021-end-of-support",
    "matrix": "https://learn.microsoft.com/lifecycle/office-windows-configuration-matrix",
    "win10": "https://learn.microsoft.com/en-us/microsoft-365-apps/end-of-support/windows-10-support",
    "server": "https://learn.microsoft.com/en-us/microsoft-365-apps/end-of-support/windows-server-support",
    "windows_update": "https://support.microsoft.com/en-us/windows/deployment/updates-lifecycle/troubleshoot-problems-updating-windows",
    "update_faq": "https://support.microsoft.com/en-us/windows/deployment/updates-lifecycle/windows-update-faq",
    "printing": "https://support.microsoft.com/en-us/windows/hardware/printer/fix-printing-problems-in-word-excel-or-other-apps",
    "spooler": "https://support.microsoft.com/en-us/windows/hardware/printer/fix-print-spooler-service-not-running-errors-in-windows",
    "queue": "https://support.microsoft.com/en-us/windows/hardware/printer/fix-print-job-stuck-in-queue-errors-in-windows",
    "recovery": "https://support.microsoft.com/en-us/windows/experience/backup-recovery/recovery-options-in-windows",
}

# Exact-vocabulary input only. Actual build strings, registry values, product
# identifiers, messages/error logs, paths, user identities and credentials are
# intentionally NOT fields. Optional context omitted => partial, not healthy.
def _choices(*values):
    return frozenset(values)


_CHANNELS = _choices("current", "monthly_enterprise", "semi_annual_enterprise",
                     "current_preview", "beta", "perpetual", "unknown", "not_applicable")
_UPDATE = _choices("reported_current", "failed", "pending", "paused", "unknown", "not_applicable")
_STAGE = _choices("detect", "download", "apply", "policy", "space", "network", "none", "unknown")
_RESULT = _choices("works", "fails", "not_tested", "not_applicable", "unknown")
_STATES = {
    "office": {
        "installer_type": _choices("click_to_run", "msi", "store", "unknown"),
        "product_family": _choices("m365_apps", "office_ltsc_2024", "office_2024", "office_ltsc_2021",
                                   "office_2021", "office_2019", "office_2016", "older", "unknown"),
        "inventory_state": _choices("complete", "incomplete", "telemetry_only", "not_applicable", "unknown"),
        "build_consistency": _choices("match", "different", "not_applicable", "unknown"),
        "build_band": _choices("before_2101", "v2101_to_pre2606", "v2606_or_later", "unknown", "not_applicable"),
        "management": _choices("managed", "personal", "unknown"),
        "configured_channel": _CHANNELS,
        "observed_channel": _CHANNELS,
        "update_state": _UPDATE,
        "update_stage": _STAGE,
        "c2r_service_state": _choices("running", "stopped", "unknown", "not_applicable"),
        "install_state": _choices("installed", "failed", "unknown"),
        "install_count": _choices("one", "multiple", "unknown"),
        "repair_history": _choices("not_attempted", "quick_failed", "quick_completed", "online_failed",
                                   "online_completed", "msi_failed", "store_repair_failed", "unknown"),
    },
    "identity": {
        "sign_in_state": _choices("signed_in", "prompt_loop", "need_password", "error", "not_tested", "unknown"),
        "activation_state": _choices("activated", "unlicensed", "reduced_functionality", "error", "unknown"),
        "license_assignment": _choices("assigned", "not_assigned", "not_applicable", "unknown"),
        "subscription_state": _choices("active", "expired", "not_applicable", "unknown"),
        "licensing_mode": _choices("user_based", "shared_computer", "device_based", "perpetual", "viewer", "unknown"),
        "browser_sign_in": _RESULT,
        "account_match": _choices("confirmed", "mismatch", "unknown", "not_applicable"),
    },
    "addin": {
        "kind": _choices("com", "vsto", "web", "mixed", "none", "unknown"),
        "state": _choices("loading_error", "crashes", "slow", "blocked_by_policy", "works", "not_tested", "unknown"),
        "webview2_runtime": _choices("present", "missing", "update_error", "not_applicable", "unknown"),
        "webview2_compatibility": _choices("confirmed_compatible", "older_or_unsupported", "unknown", "not_applicable"),
        "surface": _choices("web_addin", "web_content", "none", "unknown"),
    },
    "windows": {
        "family": _choices("windows10", "windows11", "server_2016", "server_2019", "server_2022",
                           "server_2025", "other", "unknown"),
        "servicing": _choices("in_support", "end_of_support", "esu", "ltsc", "unknown"),
        "update_state": _UPDATE,
        "update_stage": _STAGE,
        "reboot_state": _choices("pending", "no_pending", "unknown"),
        "disk_state": _choices("adequate", "low", "unstable", "unknown"),
        "network_state": _choices("reachable", "offline", "proxy_error", "tls_error", "unknown"),
        "clock_state": _choices("normal", "suspect", "unknown"),
    },
    "printing": {
        "scope": _choices("office_only", "all_apps", "single_document", "none", "unknown"),
        "other_app_result": _RESULT,
        "test_page_result": _RESULT,
        "spooler_state": _choices("running", "stopped", "crashing", "unknown"),
        "queue_state": _choices("empty", "pending", "stuck", "unknown"),
        "printer_context": _choices("shared", "local", "unknown"),
    },
    "symptom": {
        "app": _choices("excel", "word", "powerpoint", "outlook_classic", "outlook_new", "access",
                        "visio", "publisher", "project", "office_suite", "unknown"),
        "primary": _choices("startup_crash", "hang", "opening_file", "printing", "web_addin",
                            "signin", "activation", "office_update", "install", "none", "unknown"),
        "scope": _choices("single_file", "multiple_files", "all_office_apps", "other_apps_too", "unknown"),
        "blank_result": _RESULT,
        "safe_mode_result": _RESULT,
        "occurrence": _choices("once", "repeated", "unknown"),
        "fault_category": _choices("office", "third_party_addin", "graphics", "printer", "webview2",
                                   "windows", "none", "unknown"),
        "reported_after_update": bool,
        "crash_count": int,
    },
}
_SECTIONS = tuple(_STATES)
_ROOT_KEYS = frozenset(("schema_version", *_SECTIONS))
_DESKTOP_SAFE_APPS = frozenset(("excel", "word", "powerpoint", "outlook_classic", "publisher", "visio"))
_APP_FAILURES = frozenset(("startup_crash", "hang", "opening_file"))
_BAD_SIGNIN = frozenset(("prompt_loop", "need_password", "error"))
_BAD_ACTIVATION = frozenset(("unlicensed", "reduced_functionality", "error"))
_KNOWN_LIFECYCLE_OLD = frozenset(("office_ltsc_2021", "office_2021", "office_2019", "office_2016", "older"))

# Each catalog record is also the source of its static finding. No input
# string is interpolated in advice. Distinct codes extend, not replace ECO.
# code: (app, severity, title, recommendation, sources, symptoms)
_RULES = {
    "M365A-SNAPSHOT-INVALID": ("office", "high", "Snapshot không phù hợp schema an toàn.",
        "Chỉ dùng trường và giá trị tổng hợp đã liệt kê; không đưa dữ liệu tài khoản, đường dẫn, khóa bản quyền hay nhật ký.",
        ("inventory",), ("snapshot không hợp lệ", "metadata riêng tư", "schema")),
    "M365A-SCHEMA-UNSUPPORTED": ("office", "info", "Phiên bản schema chưa được hỗ trợ.",
        "Tạo snapshot tổng hợp schema v1; không suy diễn dữ liệu phiên bản khác.",
        ("inventory",), ("schema", "phiên bản snapshot")),
    "M365A-INPUT-INCOMPLETE": ("office", "info", "Chưa đủ ngữ cảnh để phân luồng nguyên nhân.",
        "Bổ sung loại ứng dụng, kiểu cài hoặc phép thử tổng hợp cần thiết; không cần nội dung thật. Không kết luận hệ thống khỏe.",
        ("safe_mode", "inventory"), ("thiếu bằng chứng", "không rõ lỗi", "snapshot rỗng")),
    "M365A-NO-MATCH": ("office", "info", "Không có nhánh tư vấn đặc thù khớp metadata cung cấp.",
        "Đây không phải kiểm tra tình trạng thực tế hay kết luận đã sửa; nếu lỗi còn xảy ra, xác minh triệu chứng được cấp quyền.",
        ("safe_mode",), ("không có kết luận", "không tìm thấy lỗi")),
    "M365A-INSTALLER-CONTEXT": ("office", "warning", "Kiểu cài hoặc nguồn inventory chưa nhất quán.",
        "Xác minh đúng sản phẩm và kiểu Click-to-Run, MSI hoặc Store. Nhiều sản phẩm có thể cùng tồn tại; không chọn trình sửa chung hoặc tự gỡ một bản.",
        ("inventory", "repair"), ("kiểu cài", "MSI", "Click-to-Run", "Store")),
    "M365A-INVENTORY-AUTHORITY": ("office", "warning", "Bằng chứng phiên bản Click-to-Run chưa đủ hoặc khác telemetry.",
        "Đối chiếu OfficePackageVersion và OfficeProductReleaseIds từ inventory chính thức cùng About trong ứng dụng. VersionToReport không chứng minh cài đặt thành công; không chép hay sửa registry.",
        ("inventory",), ("OfficePackageVersion", "VersionToReport", "lệch build")),
    "M365A-CHANNEL-TRANSITION": ("office", "info", "Hai tên channel enterprise có thể phản ánh giai đoạn hợp nhất.",
        "Microsoft thông báo hợp nhất SAEC và MEC từ bản 2606 tháng 7/2026. Đối chiếu build inventory và công cụ quản lý; khác tên hiển thị không tự chứng minh update lỗi, không tự đổi channel.",
        ("unification", "inventory"), ("SAEC", "MEC", "kênh cập nhật", "2606")),
    "M365A-CHANNEL-POLICY": ("office", "warning", "Channel khai báo và hiển thị cần đối chiếu chính sách.",
        "Kiểm tra channel, nguồn update và quyền quản trị tại nơi quản lý thiết bị. Không thay update policy, downgrade hoặc đổi channel chỉ vì lệch nhãn.",
        ("policy", "channels"), ("channel mismatch", "Cloud Update", "policy")),
    "M365A-UPDATE-STAGE": ("office", "warning", "Snapshot báo update Office lỗi; cần phân biệt bước phát hiện, tải và áp dụng.",
        "Kiểm nhật ký đã khử dữ liệu và nguồn cập nhật do quản trị quy định theo Click-to-Run. Không tải lại, cài update hoặc thay nguồn CDN tự động.",
        ("c2r_update", "policy"), ("Office update failed", "download", "install", "Office CDN")),
    "M365A-UPDATE-PENDING": ("office", "info", "Snapshot báo update Office đang chờ hoặc bị tạm dừng.",
        "Đối chiếu lịch triển khai, ứng dụng đang mở và chính sách quản lý. Chờ hoặc lên kế hoạch cùng người dùng; không buộc đóng ứng dụng, chạy update hay restart.",
        ("c2r_update", "channels"), ("pending update", "paused", "Office update")),
    "M365A-C2R-STATE": ("office", "warning", "Trạng thái dịch vụ Click-to-Run được báo bất thường trong lúc update hoặc cài.",
        "Xác minh kiểu cài, quyền quản trị, chính sách và trạng thái lỗi chính thức. Không khởi động, dừng, sửa service hay registry tự động.",
        ("c2r_update", "repair"), ("Click-to-Run", "service", "lỗi cập nhật")),
    "M365A-INSTALL-REVIEW": ("office", "warning", "Snapshot báo cài Office thất bại hoặc có nhiều bản cài.",
        "Đối chiếu bản cần dùng, giấy phép hợp lệ, kiến trúc và kênh triển khai với quản trị viên. Không tự gỡ bản khác, cài lại hoặc thay đổi kích hoạt.",
        ("activation", "inventory", "repair"), ("install failed", "nhiều bản Office")),
    "M365A-LEGACY-LIFECYCLE": ("office", "warning", "Nhóm Office cũ cần đối chiếu vòng đời và cấu hình được hỗ trợ.",
        "Office 2016/2019 đã qua mốc hỗ trợ tháng 10/2025; Office 2021/LTSC 2021 tháng 10/2026. Xác minh chính xác SKU và hệ điều hành theo Microsoft; chương trình còn mở được không chứng minh còn hỗ trợ. Không tự nâng cấp.",
        ("old_office", "ltsc2021", "matrix"), ("Office 2016", "Office 2019", "Office 2021", "LTSC")),
    "M365A-SYMPTOM-CONFLICT": ("office", "warning", "Phạm vi triệu chứng hoặc phép thử được khai báo chưa nhất quán.",
        "Thu thập kết quả thử file trắng, file khác và ứng dụng khác bằng cách được cấp quyền; chỉ dùng dữ liệu mẫu đáng tin. Không suy ra phải sửa Office hoặc tài liệu.",
        ("safe_mode", "document"), ("triệu chứng mâu thuẫn", "file trắng")),
    "M365A-DOCUMENT-ISOLATION": ("office", "info", "Triệu chứng có vẻ khu trú ở một tài liệu theo phép thử đã khai báo.",
        "Giữ nguyên bản gốc, ưu tiên kiểm tra cấu trúc bản sao tài liệu riêng. Mở hoặc trích xuất bằng Office chỉ khi được phép; không sửa toàn bộ bộ Office chỉ vì một file.",
        ("document", "excel_hang"), ("một file lỗi", "file trắng mở", "Open and Repair")),
    "M365A-SAFE-MODE-REVIEW": ("office", "info", "Office Safe Mode được báo hoạt động tốt hơn chế độ bình thường.",
        "Có thể liên quan add-in, template hoặc phần mở rộng; xác minh từng yếu tố trên phiên thử nghiệm tin cậy, ghi nhận và hoàn tác thủ công với quyền phù hợp. Không tự vô hiệu hóa add-in hoặc mở file lạ.",
        ("safe_mode", "crash"), ("Safe Mode", "add-in", "startup crash")),
    "M365A-SAFE-MODE-CONTEXT": ("office", "warning", "Kết quả Safe Mode chưa áp dụng rõ cho loại ứng dụng khai báo.",
        "Phân biệt Office desktop cổ điển, Outlook mới và Windows Safe Mode. Xác minh phép thử dành đúng ứng dụng; không áp dụng lệnh hay cách sửa của phiên bản khác.",
        ("safe_mode",), ("Outlook mới", "Safe Mode", "khác phiên bản")),
    "M365A-CRASH-CONTEXT": ("office", "warning", "Chưa đủ phép thử để phân biệt lỗi ứng dụng, add-in và tài liệu.",
        "So sánh file trắng, tài liệu mẫu khác và chương trình khác; nếu đúng Office desktop hỗ trợ, người dùng thử Office Safe Mode thủ công trong phạm vi được duyệt. Không chạy lệnh hay tự mở tài liệu.",
        ("safe_mode", "crash", "excel_hang"), ("Office crash", "hang", "file trắng", "chưa test Safe Mode")),
    "M365A-CRASH-CORRELATION": ("office", "warning", "Thời điểm update hoặc nhóm module lỗi chỉ là dấu hiệu tương quan.",
        "Dùng metadata tổng hợp đã được người có quyền xác minh để khoanh vùng. Không kết luận update, driver, WebView2 hay add-in là thủ phạm; không rollback, thay driver hoặc vô hiệu hóa bảo mật tự động.",
        ("crash", "safe_mode"), ("fault module", "sau update", "driver", "crash")),
    "M365A-REPAIR-C2R-QUICK": ("office", "info", "Có thể xem xét nhánh Quick Repair cho bản Click-to-Run đã xác minh.",
        "Chỉ khi lỗi lặp trên bản thử nghiệm và đã loại trừ phạm vi tài liệu. Quick Repair xử lý file cài đặt lỗi; người dùng xem tùy chọn Repair của đúng bộ Office, lưu công việc và duyệt riêng trước khi thay đổi. Không tự chạy.",
        ("repair",), ("Quick Repair", "Click-to-Run", "ứng dụng lỗi")),
    "M365A-REPAIR-C2R-ONLINE": ("office", "warning", "Quick Repair được báo không giải quyết; có thể xem xét Online Repair.",
        "Online Repair rộng hơn và có thể cần tải lại dữ liệu cài đặt, gián đoạn ứng dụng hoặc yêu cầu đăng nhập lại. Xác minh mạng, giấy phép, backup và quyền quản trị; xin duyệt riêng, không tự chạy hay gỡ cài.",
        ("repair",), ("Online Repair", "Quick Repair failed", "Click-to-Run")),
    "M365A-REPAIR-MSI": ("office", "info", "Nếu xác nhận MSI, dùng nhánh Repair tương ứng kiểu cài.",
        "Hướng dẫn Microsoft phân biệt Repair của gói MSI với Quick/Online Repair của Click-to-Run. Kiểm đúng sản phẩm và giấy phép; xin duyệt riêng, không tự chạy.",
        ("repair",), ("MSI Repair", "Office MSI")),
    "M365A-REPAIR-STORE": ("office", "info", "Nếu xác nhận ứng dụng kiểu Store, xem tùy chọn Repair của Windows nếu có.",
        "Không mặc định tùy chọn Repair hoặc Reset có sẵn cho mọi ứng dụng. Reset có thể ảnh hưởng dữ liệu cài đặt; không tự chạy Repair/Reset/gỡ app.",
        ("app_repair",), ("Store", "Advanced options", "Repair app")),
    "M365A-REPAIR-GATE": ("office", "warning", "Chưa đủ điều kiện để khuyến nghị bắt đầu sửa cài đặt.",
        "Xác minh kiểu cài và inventory, quyền quản trị, mạng, dung lượng và sức khỏe ổ đĩa. Máy quản lý cần IT; nếu có dấu hiệu ổ không ổn định, ưu tiên bảo toàn dữ liệu. Chỉ xem lựa chọn repair, chưa chạy thay đổi.",
        ("repair", "inventory", "recovery"), ("repair bị chặn", "máy quản lý", "ổ đĩa")),
    "M365A-REPAIR-RESULT": ("office", "warning", "Lịch sử repair được khai báo không chứng minh nguyên nhân đã hết.",
        "So sánh kết quả phép thử sau sửa trên dữ liệu mẫu và kiểm lại triệu chứng. Nếu repair đã thất bại hoặc hoàn tất mà lỗi còn, chuyển hỗ trợ Microsoft/IT; không lặp hoặc nâng mức repair tự động.",
        ("repair", "crash"), ("repair thất bại", "repair đã chạy", "lỗi còn")),
    "M365A-LICENSE-REVIEW": ("office", "warning", "Snapshot có dấu hiệu license hoặc kích hoạt cần kiểm tra.",
        "Người dùng hoặc quản trị viên xác minh đúng tài khoản, license assignment và subscription hợp lệ qua giao diện Microsoft; đăng nhập và xác thực do chính người được quyền thực hiện. Không sửa kích hoạt, lấy credentials hay bỏ giới hạn.",
        ("activation", "licensing"), ("Unlicensed Product", "license", "activation", "subscription")),
    "M365A-LICENSE-MODE": ("office", "warning", "Cần phân biệt mô hình license và trạng thái kích hoạt.",
        "User-based, shared computer, device-based, viewer và perpetual có điều kiện khác nhau. Không áp dụng quy tắc cấp license cho user đối với mọi mode; quản trị viên đối chiếu SKU/mode đã xác minh, không tự đổi mode hay reset.",
        ("licensing", "activation"), ("shared computer activation", "device license", "viewer", "perpetual")),
    "M365A-SIGNIN-LOCAL": ("office", "warning", "Trình duyệt được báo đăng nhập được nhưng Office desktop vẫn gặp vòng lặp hoặc lỗi.",
        "Khoanh vùng đường xác thực desktop và môi trường/quyền quản lý. Làm theo hướng dẫn sign-in Microsoft với người có quyền; không yêu cầu mật khẩu, xóa token, profile WAM, credential cache hoặc tài khoản.",
        ("identity", "activation"), ("prompt loop", "Need Password", "WAM", "desktop sign-in")),
    "M365A-SIGNIN-REVIEW": ("office", "warning", "Trạng thái đăng nhập chưa tách được lỗi desktop khỏi tài khoản hoặc dịch vụ.",
        "Người dùng tự kiểm kết quả đăng nhập chính thức và quản trị viên xác minh license/dịch vụ/chính sách nếu cần. Không suy ra mật khẩu sai, không reset hoặc xóa tài khoản.",
        ("identity", "activation"), ("sign-in failed", "browser sign-in", "đăng nhập")),
    "M365A-CONNECTIVITY-CLOCK": ("office", "warning", "Metadata cho thấy cần xem kết nối hoặc thời gian thiết bị khi đăng nhập/kích hoạt.",
        "Nhờ IT xác minh kết nối, proxy, TLS và đồng hồ hợp lệ theo chính sách; không bỏ xác thực TLS, đổi chứng chỉ, giảm firewall, VPN hoặc tự thay đổi đồng hồ.",
        ("licensing", "activation"), ("offline", "proxy", "TLS", "clock skew")),
    "M365A-WEBVIEW2-RUNTIME": ("office", "warning", "Bề mặt web/add-in liên quan và runtime WebView2 được báo thiếu hoặc lỗi update.",
        "Kiểm Office build, Windows và Microsoft Edge WebView2 Runtime đúng loại. Runtime có luồng cập nhật riêng với Office; có Edge trình duyệt không tự chứng minh runtime phù hợp. Không tự cài hoặc tải runtime.",
        ("webview2", "web_addins"), ("WebView2 missing", "runtime", "web add-in")),
    "M365A-WEBVIEW2-CONTEXT": ("office", "warning", "Cần xác minh thêm khả năng hỗ trợ WebView2 trong bề mặt đang lỗi.",
        "Từ Microsoft 365 Apps phiên bản 2101, Microsoft triển khai runtime trên các thiết bị Windows thuộc phạm vi; không áp ngưỡng đó cho mọi Office cũ. Kiểm tương thích và chính sách, không suy ra runtime là nguyên nhân khi chỉ có dấu hiệu web.",
        ("webview2", "web_addins"), ("WebView2", "Office build", "add-in load")),
    "M365A-ADDIN-TYPE": ("office", "warning", "Add-in COM/VSTO và web add-in cần các nhánh chẩn đoán riêng.",
        "Lỗi COM/VSTO không tự chứng minh WebView2 thiếu. Xác minh add-in hỏng theo phương pháp cô lập có thể hoàn tác được quyền; không tắt, xóa hoặc cài lại add-in tự động.",
        ("safe_mode", "addin_help", "web_addins"), ("COM add-in", "VSTO", "web add-in")),
    "M365A-ADDIN-POLICY": ("office", "warning", "Snapshot báo add-in bị chính sách chặn.",
        "Xác minh với IT lý do và phạm vi bị chặn. Không vượt chính sách, thêm ngoại lệ antivirus, Trust Center hoặc khôi phục add-in tự động.",
        ("addin_help", "web_addins"), ("add-in blocked", "policy", "Trust Center")),
    "WINA-WIN10-M365-LIFECYCLE": ("windows", "warning", "Microsoft 365 Apps trên Windows 10 có giới hạn vòng đời riêng.",
        "Microsoft công bố Windows 10 kết thúc hỗ trợ chính vào 14/10/2025; chương trình/edition ESU hoặc LTSC cần kiểm tra riêng. Microsoft 365 Apps trên Windows 10 có mốc phiên bản 2608 và cập nhật bảo mật đến 10/10/2028, không đồng nghĩa hệ điều hành hoặc mọi chức năng còn hỗ trợ đầy đủ.",
        ("win10", "matrix"), ("Windows 10", "2608", "ESU", "lifecycle")),
    "WINA-SERVER-MATRIX": ("windows", "warning", "Office trên Windows Server cần đối chiếu ma trận hỗ trợ của đúng phiên bản.",
        "Vòng đời Windows Server và hỗ trợ Microsoft 365 Apps không cùng một mốc. Xác minh phiên bản server, Office build và môi trường RDS/VDI nếu phù hợp với IT; không tự nâng cấp.",
        ("server", "matrix"), ("Windows Server", "RDS", "VDI", "support matrix")),
    "WINA-WU-REVIEW": ("windows", "warning", "Snapshot báo Windows Update cần xem xét.",
        "Kiểm Update History, giai đoạn lỗi, chính sách và dung lượng trên máy có quyền. Get Help hoặc troubleshooter chính thức có thể thay đổi hệ thống, nên chỉ xem trước và xin xác nhận riêng; không reset cache, service, registry hoặc chạy công cụ sửa.",
        ("windows_update", "update_faq"), ("Windows Update", "pending", "update failed")),
    "WINA-WU-OFFICE-DISTINCT": ("windows", "info", "Windows Update và update Click-to-Run của Microsoft 365 Apps là các luồng khác nhau.",
        "Kiểm trạng thái của từng luồng và công cụ quản lý thực tế. Không kết luận Windows Update đã sửa hoặc làm hỏng Office từ bằng chứng luồng còn lại.",
        ("c2r_update", "windows_update"), ("Windows Update vs Office", "Click-to-Run")),
    "WINA-PENDING-RESTART": ("windows", "info", "Snapshot báo đang chờ khởi động lại.",
        "Xác minh nguyên nhân và lưu công việc, hỏi người dùng/IT về thời điểm phù hợp. Không tự restart, shutdown hay ép đóng ứng dụng.",
        ("update_faq",), ("pending reboot", "restart")),
    "WINA-STORAGE-GUARD": ("windows", "high", "Dung lượng thấp hoặc ổ đĩa có dấu hiệu không ổn định; cần bảo toàn dữ liệu trước can thiệp.",
        "Tạm tránh đề xuất repair/update có ghi dữ liệu lớn; yêu cầu xác minh sức khỏe ổ đĩa và bản sao lưu với người dùng. Không stress test, không tự xóa file, dọn cache hoặc chạy sửa ổ.",
        ("windows_update", "recovery"), ("low disk space", "ổ không ổn định", "backup")),
    "WINA-PRINT-SCOPE": ("windows", "info", "Cần phân biệt lỗi in trong một tài liệu hoặc Office với lỗi in toàn hệ thống.",
        "Đối chiếu kết quả từ ứng dụng khác, file mẫu khác và trang test đã được phép; kiểm máy in được chọn và settings tài liệu. Không gửi lệnh in, đổi máy in mặc định hay sửa Office chỉ từ một triệu chứng.",
        ("printing",), ("lỗi in Word", "lỗi in Excel", "print test")),
    "WINA-SPOOLER-REVIEW": ("windows", "warning", "Metadata báo Print Spooler dừng hoặc crash; có thể liên quan hàng đợi in.",
        "Xác minh phạm vi máy in dùng chung, công việc đang chờ và quyền quản trị. Không dừng/khởi động service, xóa spool file, hủy job hoặc in tự động; IT chỉ thao tác sau duyệt riêng.",
        ("spooler", "printing"), ("spooler stopped", "printer crash", "print spooler")),
    "WINA-PRINT-QUEUE": ("windows", "warning", "Hàng đợi in được báo kẹt hoặc có tác vụ đang chờ.",
        "Xem tình trạng hàng đợi được cấp quyền và ghi nhận ảnh hưởng nếu xóa job, đặc biệt máy in chung. Không tự xóa hàng đợi, tài liệu hoặc thay đổi spooler.",
        ("queue",), ("print queue stuck", "pending print", "máy in chung")),
    "WINA-PRINT-CONFLICT": ("windows", "warning", "Phạm vi lỗi in và kết quả phép thử chưa nhất quán.",
        "Xác minh lại ứng dụng và kết quả test đã được người dùng cho phép; không quy lỗi spooler, driver hay Office từ thông tin mâu thuẫn.",
        ("printing",), ("lỗi in mâu thuẫn", "printer test")),
    "WINA-CROSSAPP-CRASH": ("windows", "warning", "Snapshot báo lỗi ngoài Office hoặc ở nhiều chương trình.",
        "Phân luồng chẩn đoán hệ điều hành, driver hoặc tài nguyên với IT; chưa chứng minh Office hỏng. Không tự sửa Windows, registry, driver, service hoặc chạy công cụ hệ thống.",
        ("crash", "recovery"), ("nhiều app crash", "Windows lỗi", "hang toàn hệ thống")),
}


class _Invalid(ValueError):
    pass


def _validate(data: Any) -> tuple[bool, dict[str, Any]]:
    if type(data) is not dict or len(data) > len(_ROOT_KEYS):
        raise _Invalid()
    if any(type(k) is not str or len(k) > 40 or k not in _ROOT_KEYS for k in data):
        raise _Invalid()
    version = data.get("schema_version")
    if type(version) is not int or not 1 <= version <= 1000:
        raise _Invalid()
    if version != 1:
        # No attempt to read or interpret sections from an unknown schema.
        return False, {}
    out: dict[str, Any] = {}
    for name in _SECTIONS:
        if name not in data:
            continue
        section = data[name]
        fields = _STATES[name]
        if type(section) is not dict or len(section) > len(fields):
            raise _Invalid()
        parsed = {}
        for key, value in section.items():
            if type(key) is not str or len(key) > 40 or key not in fields:
                raise _Invalid()
            spec = fields[key]
            if spec is bool:
                if type(value) is not bool:
                    raise _Invalid()
            elif spec is int:
                if type(value) is not int or not 0 <= value <= 1000:
                    raise _Invalid()
            elif type(value) is not str or not 1 <= len(value) <= 48 or value not in spec:
                raise _Invalid()
            parsed[key] = value
        out[name] = parsed
    return True, out


def _record(code: str, **evidence) -> dict:
    _, severity, title, recommendation, src, _ = _RULES[code]
    # Each value is a locally constructed fixed boolean/count/category, never
    # an arbitrary caller-supplied string, name, identifier, path or message.
    return finding(code, severity, title, recommendation, {
        "evidence_kind": "synthetic_metadata",
        "verification": "NOT_VERIFIED",
        "source_urls": [SOURCES[s] for s in src],
        **evidence,
    })


def catalog_records() -> list[dict]:
    """Independent static catalog additions; integration owns catalog.json."""
    return [
        {
            "id": code, "app": app, "status": "advisory", "title": title,
            "symptoms": list(symptoms),
            "sources": [{"url": SOURCES[s], "kind": "microsoft-primary"} for s in src],
            "scope": "Tư vấn từ metadata tổng hợp đã cung cấp; chưa xác minh máy, lỗi, tài khoản hay bản sửa.",
            "implementation": "m365_windows_advisor.py",
            "native_validation": "NOT_RUN", "auto_repair": False,
        }
        for code, (app, _, title, _, src, symptoms) in _RULES.items()
    ]


def _result(status, findings, sections=(), counts=0, gate="review_only",
            *, version_supported=True):
    return {
        "status": status,
        "findings": findings,
        "metadata": {
            "mode": "synthetic_metadata_only",
            "schema_version_supported": version_supported,
            "sections_supplied": list(sections),
            "section_count": len(sections),
            "known_field_count": counts,
            "verification": "NOT_VERIFIED",
            "change_gate": gate,
        },
        "limitations": list(LIMITATIONS),
    }


class _Advisor:
    def __init__(self):
        self.findings: dict[str, dict] = {}
        self.partial = False

    def emit(self, code: str, *, partial=False, **evidence):
        if code not in self.findings:
            self.findings[code] = _record(code, **evidence)
        if partial:
            self.partial = True


def _office_identity_context(office, advisor):
    installer = office.get("installer_type", "unknown")
    inv = office.get("inventory_state", "unknown")
    product = office.get("product_family", "unknown")
    conflict = installer in ("msi", "store") and inv in ("complete", "incomplete", "telemetry_only")
    if installer == "unknown" or conflict:
        advisor.emit("M365A-INSTALLER-CONTEXT", partial=True,
                     installer_conflict=conflict)
    if installer == "click_to_run" and (
        inv != "complete" or office.get("build_consistency") == "different"
    ):
        advisor.emit("M365A-INVENTORY-AUTHORITY", partial=inv != "complete",
                     incomplete_inventory=inv != "complete",
                     telemetry_discrepancy=office.get("build_consistency") == "different")
    if product in _KNOWN_LIFECYCLE_OLD:
        advisor.emit("M365A-LEGACY-LIFECYCLE")
    return installer, inv, product, conflict


def _analyze_office(office, advisor, installer, product):
    configured = office.get("configured_channel", "unknown")
    observed = office.get("observed_channel", "unknown")
    meaningful_channels = configured not in ("unknown", "not_applicable") and observed not in (
        "unknown", "not_applicable"
    )
    if meaningful_channels and configured != observed:
        transition_pair = {configured, observed} == {"semi_annual_enterprise", "monthly_enterprise"}
        if (installer == "click_to_run" and product == "m365_apps" and
                configured == "semi_annual_enterprise" and observed == "monthly_enterprise" and
                office.get("build_band") == "v2606_or_later" and
                office.get("inventory_state") == "complete"):
            advisor.emit("M365A-CHANNEL-TRANSITION", known_transition_pattern=True)
        else:
            advisor.emit("M365A-CHANNEL-POLICY", partial=True, possible_transition=transition_pair)
    elif meaningful_channels and (
        (product == "m365_apps" and configured == observed == "perpetual") or
        (product not in ("m365_apps", "unknown") and configured != "perpetual")
    ):
        advisor.emit("M365A-CHANNEL-POLICY", partial=True, edition_context_conflict=True)

    update = office.get("update_state", "unknown")
    if update == "failed":
        stage = office.get("update_stage", "unknown")
        # Evidence is only a fixed coarse category; no error strings/codes.
        advisor.emit("M365A-UPDATE-STAGE", partial=stage in ("unknown", "none") or installer == "unknown",
                     detect_stage=stage == "detect", download_stage=stage == "download",
                     apply_stage=stage == "apply", policy_or_resource_stage=stage in ("policy", "space", "network"))
    elif update in ("pending", "paused"):
        advisor.emit("M365A-UPDATE-PENDING", paused_reported=update == "paused")
    if (installer == "click_to_run" and office.get("c2r_service_state") == "stopped" and
            (update == "failed" or office.get("install_state") == "failed")):
        advisor.emit("M365A-C2R-STATE")
    if office.get("install_state") == "failed" or office.get("install_count") == "multiple":
        advisor.emit("M365A-INSTALL-REVIEW",
                     install_failed_reported=office.get("install_state") == "failed",
                     multiple_installations_reported=office.get("install_count") == "multiple")


def _analyze_identity(identity, windows, office, advisor):
    mode = identity.get("licensing_mode", "unknown")
    activation = identity.get("activation_state", "unknown")
    assignment = identity.get("license_assignment", "unknown")
    subscription = identity.get("subscription_state", "unknown")
    signin = identity.get("sign_in_state", "unknown")
    browser = identity.get("browser_sign_in", "unknown")
    account = identity.get("account_match", "unknown")
    product = office.get("product_family", "unknown")
    special_mode = mode in ("shared_computer", "device_based", "viewer", "perpetual")
    contradiction = ((product == "m365_apps" and mode == "perpetual") or
                     (product not in ("unknown", "m365_apps") and mode in
                      ("user_based", "shared_computer", "device_based", "viewer")) or
                     (activation == "activated" and (subscription == "expired" or
                      (mode == "user_based" and assignment == "not_assigned"))))
    licensing_issue = (activation in _BAD_ACTIVATION or account == "mismatch" or
                       (mode == "user_based" and assignment == "not_assigned") or
                       (mode == "user_based" and subscription == "expired"))
    if (contradiction or (special_mode and (activation in _BAD_ACTIVATION or assignment == "not_assigned"))
            or (mode == "unknown" and (assignment == "not_assigned" or subscription == "expired"))):
        advisor.emit("M365A-LICENSE-MODE", partial=contradiction or mode == "unknown",
                     mode_specific_review=True, conflicting_evidence=contradiction)
    if licensing_issue and not (contradiction and activation == "activated"):
        advisor.emit("M365A-LICENSE-REVIEW",
                     partial=mode == "unknown" or (mode == "user_based" and assignment == "unknown"),
                     activation_issue_reported=activation in _BAD_ACTIVATION,
                     account_mismatch_reported=account == "mismatch",
                     user_license_review=mode == "user_based")
    if signin in _BAD_SIGNIN:
        if browser == "works":
            advisor.emit("M365A-SIGNIN-LOCAL")
        else:
            advisor.emit("M365A-SIGNIN-REVIEW", partial=browser in ("unknown", "not_tested", "not_applicable"),
                         browser_failure_reported=browser == "fails")
    if (signin in _BAD_SIGNIN or activation in _BAD_ACTIVATION) and (
        windows.get("network_state") in ("offline", "proxy_error", "tls_error") or
        windows.get("clock_state") == "suspect"
    ):
        advisor.emit("M365A-CONNECTIVITY-CLOCK",
                     connectivity_issue_reported=windows.get("network_state") in ("offline", "proxy_error", "tls_error"),
                     clock_suspect_reported=windows.get("clock_state") == "suspect")


def _analyze_addin(addin, symptom, office, windows, advisor):
    kind = addin.get("kind", "unknown")
    state = addin.get("state", "unknown")
    surface = addin.get("surface", "unknown")
    runtime = addin.get("webview2_runtime", "unknown")
    compatibility = addin.get("webview2_compatibility", "unknown")
    relevant = surface in ("web_addin", "web_content") or kind in ("web", "mixed") or (
        symptom.get("primary") == "web_addin"
    )
    problem = state in ("loading_error", "crashes", "slow") or symptom.get("primary") == "web_addin"
    if state == "blocked_by_policy":
        advisor.emit("M365A-ADDIN-POLICY")
        return  # do not recommend circumventing it by runtime/add-in changes
    if problem and kind in ("com", "vsto", "mixed"):
        advisor.emit("M365A-ADDIN-TYPE", mixed_addins_reported=kind == "mixed")
    if relevant and problem:
        windows_family = windows.get("family", "unknown")
        plausible_windows = windows_family in ("windows10", "windows11", "server_2016", "server_2019",
                                               "server_2022", "server_2025")
        old_band = office.get("build_band") == "before_2101"
        if (runtime in ("missing", "update_error") and compatibility == "confirmed_compatible" and
                plausible_windows and not old_band):
            advisor.emit("M365A-WEBVIEW2-RUNTIME", runtime_missing_reported=runtime == "missing")
        else:
            advisor.emit("M365A-WEBVIEW2-CONTEXT",
                         partial=compatibility != "confirmed_compatible" or not plausible_windows or old_band or
                         runtime in ("unknown", "not_applicable"),
                         runtime_presence_reported=runtime == "present")


def _analyze_windows(windows, office, symptom, advisor):
    family = windows.get("family", "unknown")
    product = office.get("product_family", "unknown")
    update = windows.get("update_state", "unknown")
    if product == "m365_apps" and family == "windows10":
        advisor.emit("WINA-WIN10-M365-LIFECYCLE")
    elif product == "m365_apps" and family in ("server_2016", "server_2019", "server_2022", "server_2025"):
        advisor.emit("WINA-SERVER-MATRIX")
    if update in ("failed", "pending", "paused"):
        advisor.emit("WINA-WU-REVIEW", partial=update == "failed" and windows.get("update_stage", "unknown") in ("none", "unknown"),
                     windows_update_failed_reported=update == "failed", paused_reported=update == "paused")
    if (office.get("installer_type") == "click_to_run" and product == "m365_apps" and
            (update in ("failed", "pending", "paused") or office.get("update_state") == "failed")):
        advisor.emit("WINA-WU-OFFICE-DISTINCT")
    if windows.get("reboot_state") == "pending":
        advisor.emit("WINA-PENDING-RESTART")
    if windows.get("disk_state") in ("low", "unstable"):
        advisor.emit("WINA-STORAGE-GUARD", unstable_reported=windows.get("disk_state") == "unstable",
                     low_space_reported=windows.get("disk_state") == "low")
    if symptom.get("scope") == "other_apps_too":
        advisor.emit("WINA-CROSSAPP-CRASH")


def _analyze_print(printing, symptom, advisor):
    scope = printing.get("scope", "unknown")
    other = printing.get("other_app_result", "unknown")
    page = printing.get("test_page_result", "unknown")
    spooler = printing.get("spooler_state", "unknown")
    queue = printing.get("queue_state", "unknown")
    relevant = scope in ("office_only", "all_apps", "single_document") or symptom.get("primary") == "printing"
    if not relevant and spooler not in ("stopped", "crashing") and queue not in ("pending", "stuck"):
        return
    contradictory = (scope in ("office_only", "single_document") and other == "fails") or (
        scope == "all_apps" and other == "works"
    )
    if contradictory:
        advisor.emit("WINA-PRINT-CONFLICT", partial=True)
        # Independent reported spooler/queue issues still advisory; no inferred cause.
    else:
        advisor.emit("WINA-PRINT-SCOPE",
                     partial=scope == "unknown" or other in ("unknown", "not_tested", "not_applicable"),
                     other_app_works_reported=other == "works",
                     test_page_failed_reported=page == "fails")
    if spooler in ("stopped", "crashing"):
        advisor.emit("WINA-SPOOLER-REVIEW", crashed_reported=spooler == "crashing")
    if queue in ("pending", "stuck"):
        advisor.emit("WINA-PRINT-QUEUE", shared_printer_reported=printing.get("printer_context") == "shared",
                     stuck_reported=queue == "stuck")


def _symptom_scope(symptom, advisor):
    primary = symptom.get("primary", "unknown")
    app = symptom.get("app", "unknown")
    scope = symptom.get("scope", "unknown")
    blank = symptom.get("blank_result", "unknown")
    safe = symptom.get("safe_mode_result", "unknown")
    count = symptom.get("crash_count")
    occurrence = symptom.get("occurrence", "unknown")
    if primary not in _APP_FAILURES:
        return False
    if (scope == "single_file" and blank == "fails") or (
        count is not None and occurrence == "repeated" and count < 2
    ) or (count is not None and occurrence == "once" and count > 1):
        advisor.emit("M365A-SYMPTOM-CONFLICT", partial=True)
        return False
    if scope == "single_file" and blank == "works":
        advisor.emit("M365A-DOCUMENT-ISOLATION")
        return False
    if safe in ("works", "fails") and app not in _DESKTOP_SAFE_APPS:
        advisor.emit("M365A-SAFE-MODE-CONTEXT", partial=True)
        return False
    if scope == "other_apps_too":
        return False
    if safe == "works":
        advisor.emit("M365A-SAFE-MODE-REVIEW", partial=blank in ("unknown", "not_tested", "not_applicable"))
        return False
    if symptom.get("reported_after_update") is True or symptom.get("fault_category") not in (
        None, "unknown", "none"
    ):
        advisor.emit("M365A-CRASH-CORRELATION")
    # Candidate installation repair only after contextual blank-document and
    # appropriate Office Safe Mode failures; no conclusions about root cause.
    if (app in _DESKTOP_SAFE_APPS and scope in ("multiple_files", "all_office_apps")
            and blank == "fails" and safe == "fails"):
        return True
    advisor.emit("M365A-CRASH-CONTEXT", partial=True)
    return False


def _repair_advice(office, windows, advisor, installer, inv, conflict, eligible, identity=None):
    history = office.get("repair_history", "unknown")
    if not eligible:
        return
    gate = (conflict or installer == "unknown" or office.get("management", "unknown") != "personal" or
            (installer == "click_to_run" and inv != "complete") or
            windows.get("disk_state", "unknown") != "adequate" or
            windows.get("reboot_state") == "pending" or
            windows.get("network_state") in ("offline", "proxy_error", "tls_error") or
            (identity is not None and (identity.get("activation_state") in _BAD_ACTIVATION or
                                       identity.get("sign_in_state") in _BAD_SIGNIN)))
    if history in ("online_completed", "online_failed", "msi_failed", "store_repair_failed"):
        advisor.emit("M365A-REPAIR-RESULT")
        return
    if gate:
        advisor.emit("M365A-REPAIR-GATE", partial=True,
                     managed_or_unknown=office.get("management", "unknown") != "personal",
                     storage_review_required=windows.get("disk_state", "unknown") != "adequate")
        return
    if installer == "click_to_run":
        if history == "quick_failed":
            # Online repair requires explicit confirmation of connectivity and
            # legitimate reacquisition/activation path, not only lack of error.
            if (windows.get("network_state") == "reachable" and
                    identity is not None and identity.get("activation_state") == "activated"):
                advisor.emit("M365A-REPAIR-C2R-ONLINE")
            else:
                advisor.emit("M365A-REPAIR-GATE", partial=True, online_prerequisites_unverified=True)
        elif history in ("quick_completed", "unknown"):
            advisor.emit("M365A-REPAIR-RESULT", partial=history == "unknown")
        else:
            advisor.emit("M365A-REPAIR-C2R-QUICK")
    elif installer == "msi":
        if history not in ("not_attempted", "unknown"):
            advisor.emit("M365A-REPAIR-RESULT")
        else:
            advisor.emit("M365A-REPAIR-MSI", partial=history == "unknown")
    elif installer == "store":
        advisor.emit("M365A-REPAIR-STORE")


def analyze_m365_windows(data: dict) -> dict:
    """Validate the closed snapshot and emit only static, non-executing advice."""
    try:
        supported, sections = _validate(data)
    except _Invalid:
        return _result("blocked", [_record("M365A-SNAPSHOT-INVALID")],
                       gate="blocked", version_supported=False)
    if not supported:
        return _result("unsupported", [_record("M365A-SCHEMA-UNSUPPORTED")],
                       gate="blocked", version_supported=False)
    names = tuple(sections)
    count = sum(len(s) for s in sections.values())
    if not count:
        return _result("partial", [_record("M365A-INPUT-INCOMPLETE")], names, count,
                       gate="insufficient_context")

    advisor = _Advisor()
    office = sections.get("office", {})
    identity = sections.get("identity", {})
    addin = sections.get("addin", {})
    windows = sections.get("windows", {})
    printing = sections.get("printing", {})
    symptom = sections.get("symptom", {})
    # Preserve absence of sections and unknown context as partial, not
    # "verified healthy"; known categories are still synthetic declarations.
    installer, inv, product, conflict = office.get("installer_type", "unknown"), "unknown", "unknown", False
    if office:
        installer, inv, product, conflict = _office_identity_context(office, advisor)
        _analyze_office(office, advisor, installer, product)
    if identity:
        _analyze_identity(identity, windows, office, advisor)
    if addin or symptom.get("primary") == "web_addin":
        _analyze_addin(addin, symptom, office, windows, advisor)
    if windows or symptom.get("scope") == "other_apps_too":
        _analyze_windows(windows, office, symptom, advisor)
    if printing or symptom.get("primary") == "printing":
        _analyze_print(printing, symptom, advisor)
    candidate = _symptom_scope(symptom, advisor)
    _repair_advice(office, windows, advisor, installer, inv, conflict, candidate, identity)

    # Missing sections/unknown context cannot become a healthy verdict.
    essential_missing = (
        len(names) < len(_SECTIONS) or any(not sections[n] for n in names) or
        any(value == "unknown" for section in sections.values() for value in section.values())
    )
    if not advisor.findings:
        advisor.emit("M365A-NO-MATCH", partial=True)
    gate = "review_only"
    if windows.get("disk_state") in ("low", "unstable"):
        gate = "storage_review_required"
    elif office.get("management") == "managed":
        gate = "admin_review_required"
    elif candidate and "M365A-REPAIR-GATE" in advisor.findings:
        gate = "prerequisite_review_required"
    return _result("partial" if advisor.partial or essential_missing else "observed",
                   list(advisor.findings.values()), names, count, gate=gate)
