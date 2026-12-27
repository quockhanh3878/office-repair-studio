"""Narrow local Windows metadata observation; no enumeration or writes."""
from __future__ import annotations

import os
import re
import sys
from common import make_report, finding

INVENTORY = r"SOFTWARE\Microsoft\Office\ClickToRun\Inventory\Office\16.0"
FIELDS = ("OfficePackageVersion", "OfficeProductReleaseIds")
VIEWS = ("64-bit", "32-bit")
SERVICES = ("ClickToRunSvc", "Spooler", "wuauserv", "BITS")
SERVICE_STATES = {1:"stopped",2:"start_pending",3:"stop_pending",4:"running",
                  5:"continue_pending",6:"pause_pending",7:"paused"}
# Exact vocabulary, never raw unknown release strings, keys, names or paths.
FAMILY_IDS = {
    "o365proplusretail":"Microsoft 365 Apps enterprise",
    "o365businessretail":"Microsoft 365 Apps business",
    "o365homepremretail":"Microsoft 365 personal/family",
    "proplus2024volume":"Office LTSC 2024", "standard2024volume":"Office LTSC 2024",
    "proplus2021volume":"Office LTSC 2021", "standard2021volume":"Office LTSC 2021",
    "proplus2019volume":"Office 2019", "standard2019volume":"Office 2019",
    "proplus2016volume":"Office 2016", "standard2016volume":"Office 2016",
    "homebusiness2024retail":"Office 2024", "home2024retail":"Office 2024",
    "homebusiness2021retail":"Office 2021", "homestudent2021retail":"Office 2021",
    "projectpro2024volume":"Project 2024", "visioPro2024volume".casefold():"Visio 2024",
}
VERSION = re.compile(r"16\.0\.[0-9]{1,6}\.[0-9]{1,6}\Z")
PROBE_STATES = {"observed","not_found","access_denied","invalid_type_or_size","unavailable"}

def _version(value):
    return value if type(value) is str and VERSION.fullmatch(value) else None

def _families(value):
    if type(value) is str: values=re.split(r"[,;\0]",value)
    elif type(value) is tuple: values=list(value)
    else: return [], 0, False
    if len(values)>32 or any(type(v) is not str or len(v)>128 for v in values):
        return [],0,False
    clean={v.strip().casefold() for v in values if v.strip()}
    if not clean:return [],0,False
    known=sorted({FAMILY_IDS[v] for v in clean if v in FAMILY_IDS})
    return known, sum(v not in FAMILY_IDS for v in clean), True

def _api_error(code):
    return {2:"not_found",5:"access_denied",234:"invalid_type_or_size",
            1630:"invalid_type_or_size",1060:"not_found"}.get(code,"unavailable")

class WindowsReader:
    """Exactly two Office registry values per view and four service statuses."""
    def __init__(self):
        if os.name != "nt":raise OSError("Windows only")
        import ctypes as C
        from ctypes import wintypes as W
        import winreg
        self.C,self.W,self.winreg=C,W,winreg
        api=C.WinDLL("advapi32",use_last_error=True)
        self.get_value=api.RegGetValueW
        self.get_value.argtypes=[W.HKEY,W.LPCWSTR,W.LPCWSTR,W.DWORD,C.POINTER(W.DWORD),
                                C.c_void_p,C.POINTER(W.DWORD)]
        self.get_value.restype=W.LONG
        self.open_scm=api.OpenSCManagerW
        self.open_scm.argtypes=[W.LPCWSTR,W.LPCWSTR,W.DWORD];self.open_scm.restype=W.HANDLE
        self.open_service=api.OpenServiceW
        self.open_service.argtypes=[W.HANDLE,W.LPCWSTR,W.DWORD];self.open_service.restype=W.HANDLE
        self.close_service=api.CloseServiceHandle
        self.close_service.argtypes=[W.HANDLE];self.close_service.restype=W.BOOL
        class ServiceStatus(C.Structure):
            _fields_=[(name,W.DWORD) for name in ("service_type","current_state","controls","win32_exit",
                "specific_exit","checkpoint","wait_hint")]
        self.ServiceStatus=ServiceStatus
        self.query_service=api.QueryServiceStatus
        self.query_service.argtypes=[W.HANDLE,C.POINTER(ServiceStatus)];self.query_service.restype=W.BOOL

    def _read_fixed(self,key,name):
        if name not in FIELDS:raise ValueError("outside selected fields")
        C,W=self.C,self.W
        buf=C.create_string_buffer(2048)
        size=W.DWORD(C.sizeof(buf));typ=W.DWORD()
        # RRF_RT_REG_SZ | RRF_RT_REG_MULTI_SZ | RRF_NOEXPAND | RRF_ZEROONFAILURE
        code=self.get_value(int(key),None,name,0x2|0x20|0x10000000|0x20000000,
                            C.byref(typ),buf,C.byref(size))
        if code:return _api_error(code),None
        if size.value<2 or size.value>2048 or size.value%2:
            return "invalid_type_or_size",None
        try: txt=buf.raw[:size.value].decode("utf-16-le","strict")
        except UnicodeError:return "invalid_type_or_size",None
        if typ.value==1 and txt.endswith("\0") and "\0" not in txt[:-1]:
            return "observed",txt[:-1]
        if typ.value==7 and txt.endswith("\0\0") and "\0\0" not in txt[:-2]:
            return "observed",tuple(txt[:-2].split("\0"))
        return "invalid_type_or_size",None

    def office_view(self,view):
        w=self.winreg
        selector={"64-bit":w.KEY_WOW64_64KEY,"32-bit":w.KEY_WOW64_32KEY}[view]
        try:
            # QUERY_VALUE only. No write permissions; no enumeration.
            with w.OpenKey(w.HKEY_LOCAL_MACHINE,INVENTORY,0,w.KEY_QUERY_VALUE|selector) as key:
                return {name:self._read_fixed(key,name) for name in FIELDS}
        except OSError as exc:
            return {name:(_api_error(getattr(exc,"winerror",0)),None) for name in FIELDS}

    def service(self,name):
        if name not in SERVICES:raise ValueError("outside selected services")
        # Connect local SCM; SERVICE_QUERY_STATUS only. QueryServiceStatus has
        # no process identifier, credentials, service config or command line.
        scm=self.open_scm(None,None,1)
        if not scm:return _api_error(self.C.get_last_error())
        service=None
        try:
            service=self.open_service(scm,name,4)
            if not service:return _api_error(self.C.get_last_error())
            state=self.ServiceStatus()
            if not self.query_service(service,self.C.byref(state)):
                return _api_error(self.C.get_last_error())
            return SERVICE_STATES.get(state.current_state,"unavailable")
        finally:
            if service:self.close_service(service)
            self.close_service(scm)

def _state(value):
    return value if type(value) is str and value in PROBE_STATES else "unavailable"

def collect_windows(reader=None, progress=lambda *_:None, check=lambda:None):
    """Read only specified public installation/version/service metadata.

    No writes to registry or services, real document reads or account data.
    The default WindowsReader performs a bounded set of native calls.
    """
    if reader is None:
        try: reader=WindowsReader()
        except (OSError,AttributeError,ImportError):
            return make_report("office","windows-inventory","unsupported","local_windows_metadata",
                findings=[finding("WINR9-001","info","Không truy cập được bộ đọc Windows.",
                                  "Chạy trên Windows hỗ trợ API; không cài hay đổi quyền tự động.")],
                coverage={"native_windows_metadata":"NOT_RUN","native_office":"NOT_RUN"})
    views={}
    for i,view in enumerate(VIEWS,1):
        check()
        try: result=reader.office_view(view)
        except (OSError,ValueError,AttributeError,KeyError):
            result={name:("unavailable",None) for name in FIELDS}
        try: vst,vr=result[FIELDS[0]];pst,pr=result[FIELDS[1]]
        except (TypeError,KeyError,ValueError):
            vst=pst="unavailable";vr=pr=None
        vst,pst=_state(vst),_state(pst)
        version=_version(vr) if vst=="observed" else None
        products,unknown,valid=_families(pr) if pst=="observed" else ([],0,False)
        if vst=="observed" and version is None:vst="invalid_type_or_size"
        if pst=="observed" and not valid:pst="invalid_type_or_size"
        views[view]={"version_state":vst,"package_version":version,
                     "product_state":pst,"product_families":products,
                     "unknown_product_ids":unknown}
        progress(i,6,"Đọc bằng chứng cài đặt Office")
    services={}
    for i,name in enumerate(SERVICES,3):
        check()
        try: state=reader.service(name)
        except (OSError,AttributeError,ValueError):state="unavailable"
        services[name]=state if type(state) is str and state in set(SERVICE_STATES.values())|{"not_found","access_denied","unavailable"} else "unavailable"
        progress(i,6,"Đọc trạng thái dịch vụ")
    check()
    versions=sorted({v["package_version"] for v in views.values() if v["package_version"]})
    products=sorted({p for v in views.values() for p in v["product_families"]})
    complete=any(v["version_state"]==v["product_state"]=="observed" for v in views.values())
    conflict=len(versions)>1 or len({tuple(v["product_families"]) for v in views.values()
                                   if v["product_state"]=="observed"})>1
    service_partial=any(v in ("unavailable","access_denied") for v in services.values())
    views_partial=any(v[f] not in ("observed","not_found") for v in views.values()
                      for f in ("version_state","product_state"))
    c2r_mismatch=bool(versions and services["ClickToRunSvc"]=="not_found")
    partial=not complete or conflict or service_partial or views_partial or c2r_mismatch or any(v["unknown_product_ids"] for v in views.values())
    fi=[]
    if not versions:
        fi.append(finding("WINR9-002","warning","Chưa có bản ghi phiên bản Office Click-to-Run đáng tin cậy.",
                          "Không kết luận chưa cài Office. MSI/Store hoặc quyền đọc cần kiểm tra riêng."))
    if conflict:
        fi.append(finding("WINR9-003","warning","Hai registry view không đồng nhất.",
                          "Đối chiếu inventory trước khi suy luận bản đang cài."))
    if services["ClickToRunSvc"]=="stopped" and versions:
        fi.append(finding("WINR9-004","warning","Click-to-Run đang dừng tại thời điểm kiểm.",
                          "Đối chiếu triệu chứng và trạng thái dịch vụ; không khởi động tự động."))
    if c2r_mismatch:
        fi.append(finding("WINR9-008","warning","Có bản ghi Click-to-Run nhưng không thấy dịch vụ ClickToRunSvc.",
                          "Kiểm tra kiểu cài đặt và triệu chứng. Đây là ảnh chụp metadata, không kết luận Office hỏng hoặc tự sửa."))
    if services["Spooler"]=="stopped":
        fi.append(finding("WINR9-005","info","Print Spooler đang dừng.",
                          "Chỉ liên quan nếu gặp lỗi in; chính sách bảo mật có thể chủ động tắt dịch vụ."))
    if any(v["unknown_product_ids"] for v in views.values()):
        fi.append(finding("WINR9-007","info","Có mã sản phẩm chưa phân loại (không xuất mã thô).",
                          "Phiên bản vẫn lấy từ Inventory; nhóm sản phẩm cần đối chiếu thêm."))
    if service_partial or views_partial:
        fi.append(finding("WINR9-006","warning","Một số trường không đọc được trong phạm vi hiện tại.",
                          "Giữ nguyên quyền, không tự nâng quyền hoặc kết luận hệ thống hỏng."))
    r=make_report("office","windows-inventory","partial" if partial else "observed",
                  "local_windows_metadata",findings=fi,
                  metadata={"registry_views":views,"package_versions":versions,"product_families":products,
                            "services":services,"inventory_conflict":conflict,"c2r_inventory_service_mismatch":c2r_mismatch,
                            "license_state":"NOT_CHECKED","office_operational_state":"NOT_CHECKED",
                            "windows_repairs":"NOT_RUN"},
                  limitations=["Chỉ đọc HKLM Inventory Office 16.0 theo hai registry view và bốn dịch vụ cố định.",
                    "Không đọc VersionToReport, tài khoản, license key, đường dẫn cài đặt hoặc thông tin tiến trình.",
                    "Không xác minh MSI/Store, kênh cập nhật, tính hợp lệ license, khả năng khởi động Office.",
                    "Các probe tuần tự, không phải ảnh chụp đồng thời; dừng hoặc thiếu dịch vụ không đồng nghĩa lỗi.",
                    "Đối chiếu nhóm sản phẩm, không xác minh SKU cụ thể hoặc quyền tính năng.",
                    "Nguồn Microsoft: https://learn.microsoft.com/en-us/microsoft-365-apps/updates/microsoft-guidance-on-office-build-install"],
                  coverage={"native_windows_metadata":"PARTIAL" if partial else "OBSERVED",
                            "native_office":"NOT_RUN","account_license":"NOT_RUN"})
    r["limitations"]=r["limitations"][1:] # replace generic synthetic-only header
    return r

if __name__=="__main__":
    import argparse,json
    p=argparse.ArgumentParser(description="Chỉ đọc metadata Windows/Office cục bộ có phạm vi hẹp")
    p.add_argument("--read-only",action="store_true",required=True)
    p.parse_args()
    r=collect_windows()
    print(json.dumps(r,ensure_ascii=True,indent=2,allow_nan=False))
    raise SystemExit({"observed":0,"partial":0,"blocked":2,"unsupported":3}.get(r["status"],2))
