"""Tk GUI for bounded static Office diagnostics and synthetic advisors.
No Office, account or repair. Narrow read-only Windows inventory and generated-copy lab.
"""
from __future__ import annotations

import argparse
from dataclasses import dataclass
import json
from pathlib import Path
import queue
import threading
from typing import Callable

from common import ScanBlocked, write_report, make_report, finding
from release_info import APP_NAME, RELEASE
from office_studio import (_advisor, _snapshot, _repair_log, batch_report,
                           MAX_BATCH_FILES, RECOVERY_APPS)
from package_scan import scan_file
from verify_diff import compare_packages

HERE = Path(__file__).absolute().parent
STATUS = {"observed": "Đã quan sát", "partial": "Chưa kiểm hết",
          "blocked": "Bị chặn", "unsupported": "Chưa hỗ trợ"}
MODES = {
    "scan": ("01", "Kiểm tài liệu", "Excel / Word / PowerPoint · chọn phạm vi giả lập hoặc kiểm tĩnh tại máy"),
    "batch": ("02", "Kiểm hàng loạt", "Tối đa 32 tệp hoặc một thư mục trực tiếp"),
    "compare": ("03", "Đối chiếu hai bản", "So sánh part và ô Excel; không xác nhận toàn vẹn"),
    "snapshot": ("04", "Snapshot Office", "Phân tích metadata giả lập chung"),
    "outlook": ("05", "Outlook / OneDrive", "Tư vấn từ snapshot JSON có cấu trúc"),
    "m365": ("06", "Microsoft 365 / Windows", "Tư vấn từ snapshot JSON có cấu trúc"),
    "windows-live": ("08", "Chẩn đoán Windows", "Đọc phiên bản Office Click-to-Run và 4 trạng thái dịch vụ cố định"),
    "repack-demo": ("09", "Thử nén bản sao", "Tạo tệp mẫu mới, nén bản sao và đối chiếu byte; không sửa lỗi"),
    "repair-demo": ("10", "Thử sửa manifest XLSX", "Mẫu tự tạo thiếu đúng một Override; giữ nguồn và negative HOLD"),
    "repair-log": ("07", "Recovery log", "Phân loại log giả lập đã khử thông tin riêng tư"),
}
DEMOS = {
    "scan": ("synthetic.xlsx",), "batch": ("synthetic.xlsx", "synthetic.docx", "synthetic.pptx"),
    "compare": ("synthetic.xlsx", "synthetic.xlsx"), "snapshot": ("office-snapshot.json",),
    "outlook": ("v03/outlook-onedrive-snapshot.json",), "m365": ("v03/m365-windows-snapshot.json",),
}

class Cancelled(Exception):
    pass

@dataclass(frozen=True)
class Request:
    mode: str
    paths: tuple[str, ...]
    directory: str | None = None
    synthetic: bool = False
    recovery_app: str = "excel"
    local_static: bool = False
    repack_format: str = "xlsx"

def validate_request(job: Request):
    if not isinstance(job, Request) or job.mode not in MODES:
        raise ValueError("Chế độ không hợp lệ.")
    if job.synthetic is not True:
        raise ValueError("Cần xác nhận phạm vi đọc đã chọn.")
    if type(job.local_static) is not bool or (job.local_static and job.mode != "scan"):
        raise ValueError("Phạm vi tại máy chỉ áp dụng kiểm một tài liệu.")
    if type(job.paths) is not tuple or any(not isinstance(p,str) or not p for p in job.paths):
        raise ValueError("Danh sách đầu vào không hợp lệ.")
    if job.repack_format not in ("xlsx","docx","pptx"):
        raise ValueError("Định dạng mẫu không hợp lệ.")
    if job.mode in ("windows-live","repack-demo","repair-demo"):
        if job.paths or job.directory is not None:
            raise ValueError("Chế độ này không nhận đường dẫn đầu vào.")
    elif job.mode == "batch":
        if bool(job.directory) == bool(job.paths):
            raise ValueError("Chọn danh sách tệp hoặc một thư mục, không chọn cả hai.")
        if len(job.paths) > MAX_BATCH_FILES:
            raise ValueError("Tối đa 32 tệp.")
    elif job.directory is not None or len(job.paths) != (2 if job.mode == "compare" else 1):
        raise ValueError("Chưa chọn đủ tệp cho chế độ này.")
    for p in (*job.paths, *((job.directory,) if job.directory is not None else ())):
        if not isinstance(p,str) or not p or not Path(p).is_absolute() or ".." in Path(p).parts:
            raise ValueError("Chỉ chọn đường dẫn tuyệt đối hợp lệ.")
    if job.recovery_app not in RECOVERY_APPS:
        raise ValueError("Loại recovery log không hợp lệ.")
    return job

def _numeric_metadata(value, depth=0):
    """Local reports deliberately omit arbitrary string/unknown metadata."""
    if depth > 12:
        return None
    if type(value) in (int, float, bool) or value is None:
        return value
    if type(value) is dict:
        # Keys in scanner results are schema fields, not user names.
        return {k:_numeric_metadata(v,depth+1) for k,v in value.items()
                if isinstance(k,str) and k.isascii() and k.replace("_","").isalnum()}
    if type(value) is list:
        return [_numeric_metadata(v,depth+1) for v in value]
    return None

def local_document_scan(path):
    """Explicitly selected local file; static bounded parser; no mutation."""
    fmt=Path(path).suffix.casefold().lstrip(".")
    if fmt not in ("xlsx","docx","pptx"):
        report=make_report("office","unknown","unsupported",findings=[
            finding("PKG-012","info","Chỉ hỗ trợ XLSX, DOCX hoặc PPTX ở chế độ kiểm tĩnh tại máy.",
                    "Không tự chuyển định dạng hoặc mở Office.")])
    else:
        report=scan_file(path)
    report["evidence_kind"]="local_static_package"
    report["metadata"]=_numeric_metadata(report.get("metadata",{}))
    for f in report.get("findings",[]):
        f["evidence"]=_numeric_metadata(f.get("evidence",{}))
    report["limitations"]=[
        "Chỉ kiểm tra tĩnh tệp cục bộ đã chọn; không gửi dữ liệu qua mạng, không mở Office.",
        "Không xác minh đầy đủ tính đúng nghiệp vụ, công thức, kết quả hiển thị hoặc khôi phục.",
        "Chỉ báo cáo. Tệp có dấu hiệu bảo vệ, chữ ký, macro, nội dung nhúng không bị sửa hoặc thực thi.",
    ]+[v for v in report.get("limitations",[])[1:]]
    src=report.get("source",{})
    report["source"]={"name":"selected."+fmt if fmt in ("xlsx","docx","pptx") else None,
                      "size_bytes":src.get("size_bytes"),"sha256":src.get("sha256")}
    return report

def run_request(job: Request, cancel: threading.Event, progress: Callable):
    """Bounded dispatch; only generated-copy mode creates new fixture files."""
    validate_request(job)
    def check():
        if cancel.is_set():
            raise Cancelled()
    check()
    if job.mode=="windows-live":
        from windows_inventory import collect_windows
        result=collect_windows(progress=progress,check=check)
    elif job.mode=="repair-demo":
        from generated_manifest_repair import run_experiment
        progress(0,1,"Đang thử sửa một manifest entry trên mẫu tự tạo")
        result=run_experiment()
        if cancel.is_set():
            result["metadata"]["stop_requested_after_start"]="Tệp đã tạo có thể còn; kết quả vẫn được giữ."
        progress(1,1,STATUS.get(result.get("status"),"Không rõ"))
    elif job.mode=="repack-demo":
        from generated_copy_experiment import run_experiment
        progress(0,1,"Đang tạo và đối chiếu bản sao mẫu")
        result=run_experiment(job.repack_format)
        if cancel.is_set():
            result["metadata"]["stop_requested_after_start"]="Tệp đã tạo có thể còn; kết quả vẫn được giữ."
        progress(1,1,STATUS.get(result.get("status"),"Không rõ"))
    elif job.mode == "batch":
        def step(index, total, outcome):
            progress(index, total, STATUS.get(outcome, "Không rõ"))
            check()
        result = batch_report(files=list(job.paths) or None, directory=job.directory, progress=step)
    else:
        progress(0, 1, "Đang kiểm tra")
        mode = job.mode
        if mode == "scan":
            result = local_document_scan(job.paths[0]) if job.local_static else scan_file(job.paths[0])
        elif mode == "compare":
            result = compare_packages(*job.paths)
        elif mode == "snapshot":
            result = _snapshot(job.paths[0])
        elif mode in ("outlook", "m365"):
            result = _advisor(job.paths[0], {"outlook":"outlook-onedrive", "m365":"m365-windows"}[mode])
        else:
            result = _repair_log(job.paths[0], job.recovery_app)
        progress(1, 1, STATUS.get(result.get("status"), "Không rõ"))
    if job.mode not in ("repack-demo","repair-demo"):check()
    if (type(result) is not dict or result.get("status") not in STATUS or
        result.get("auto_repair") is not False or result.get("modified_files") != 0):
        raise ValueError("Bộ kiểm tra trả về trạng thái không hợp lệ.")
    return result

def finding_rows(report):
    """Yield only report-provided findings; include batch item identity by index."""
    for f in report.get("findings", []):
        yield ("—", f)
    for i, sub in enumerate(report.get("reports", []), 1):
        for f in sub.get("findings", []):
            yield (str(i), f)

def summarize(report):
    outcome = report["status"]
    status = STATUS[outcome]
    metadata = report.get("metadata", {})
    evidence=report.get("evidence_kind")
    scope={"local_static_package":"Tệp cục bộ được chọn","local_windows_metadata":"Metadata Windows tại máy",
           "generated_copy_experiment":"Tệp mẫu tự tạo (nén bản sao)",
           "generated_manifest_repair_experiment":"Tệp XLSX tự tạo (thử sửa manifest)"}.get(evidence,"Dữ liệu giả lập")
    lines = [f"Trạng thái: {status}", f"Phạm vi dữ liệu: {scope}", f"Ứng dụng / định dạng: {report.get('app','—')} / {report.get('format','—')}",
             ("Không sửa tệp nguồn; chỉ tạo bản sao mẫu. Không chạy Office. Phiên app chưa kiểm Office thật."
               if evidence in ("generated_copy_experiment","generated_manifest_repair_experiment")
               else "Không sửa tệp, không chạy Office. Kiểm thử Office thật: CHƯA CHẠY.")]
    if report.get("coverage"):
        lines.append("Phạm vi: " + " · ".join(f"{k}: {v}" for k,v in report["coverage"].items()))
    if metadata.get("comparison") is not None:
        lines.extend(["Đối chiếu: " + ("CÓ PART KHÁC" if metadata["comparison"]=="different_part_bytes" else "PART CÓ CÙNG BYTE"),
                      "Toàn vẹn nghiệp vụ: CHƯA XÁC MINH. Khác phần không đồng nghĩa mất dữ liệu.",
                      "Part: " + str(metadata.get("part_counts",{})),
                      "Ô Excel: " + str(metadata.get("cell_storage_counts") or "Chưa phân loại / không áp dụng")])
    if evidence=="local_windows_metadata":
        lines.extend(["Phiên bản Office (inventory): "+(", ".join(metadata.get("package_versions",[])) or "Chưa xác minh"),
                      "Nhóm sản phẩm: "+(", ".join(metadata.get("product_families",[])) or "Chưa xác minh"),
                      "Tình trạng license / hoạt động ứng dụng: CHƯA KIỂM"])
        service_labels={"running":"Đang chạy","stopped":"Dừng","start_pending":"Đang khởi động",
                        "stop_pending":"Đang dừng","paused":"Tạm dừng","pause_pending":"Đang tạm dừng",
                        "continue_pending":"Đang tiếp tục","not_found":"Không tìm thấy",
                        "access_denied":"Không có quyền","unavailable":"Chưa quan sát"}
        lines.extend(f"  {k}: {service_labels.get(v,'Chưa quan sát')}" for k,v in metadata.get("services",{}).items())
    if evidence=="generated_copy_experiment":
        lines.extend(["Nén bản sao mẫu, KHÔNG PHẢI SỬA LỖI.",
                      "Thư mục phiên: "+str(metadata.get("run_folder") or "Chưa tạo")])
        if outcome=="observed":
            lines.extend([f"Nguồn: {metadata.get('source_bytes',0):,} byte  →  Bản sao: {metadata.get('copy_bytes',0):,} byte",
                          f"Giảm mẫu thử: {metadata.get('saved_bytes',0):,} byte",
                          "Byte part giống nhau; bản gốc giữ nguyên. Toàn vẹn nghiệp vụ: CHƯA XÁC MINH."])
        else:
            lines.append("Bản mẫu/bản sao có thể còn nhưng chưa xác minh; không tự xóa hoặc dùng như tệp đã sửa.")
    if evidence=="generated_manifest_repair_experiment":
        lines.extend(["THỬ NGHIỆM MẪU – KHÔNG SỬA TÀI LIỆU THẬT.",
                       "Phiên dương: "+str(metadata.get("positive_run") or "Chưa tạo"),
                       "Phiên đối chứng thiếu workbook: "+str(metadata.get("negative_run") or "Chưa tạo")])
        if outcome=="observed":
            lines.extend(["Manifest entry đã khôi phục đúng mẫu nguyên vẹn, phần còn lại giữ byte.",
                          "Nguồn lỗi được giữ; bản sao mới: "+str(metadata.get("corrected_copy_name")),
                          "Thiếu workbook: HOLD, không tạo output.",
                          "Toàn vẹn nghiệp vụ/native Office: CHƯA XÁC MINH trong phiên app."])
        else:
            lines.append("Phiên chưa xác minh; các mẫu đã tạo có thể còn. Không xóa hoặc dùng như tài liệu đã sửa.")
    if report.get("reports") is not None:
        lines.append("Mục được chọn: " + str(metadata.get("selected",len(report["reports"]))))
        lines.extend(f"  {STATUS[k]}: {v}" for k,v in metadata.get("outcome_counts",{}).items() if k in STATUS)
        lines.extend(f"  Mục {i}: {STATUS.get(sub.get('status'), 'Không rõ')}"
                     for i,sub in enumerate(report["reports"],1))
    lines.append("Giới hạn:")
    lines.extend("• " + item for item in report.get("limitations", []))
    return "\n".join(lines)

def format_findings(report):
    labels={"high":"Cao", "warning":"Cảnh báo", "info":"Thông tin"}
    for i,f in finding_rows(report):
        yield (i, f.get("code","—"), labels.get(f.get("severity"),"Không rõ"),
               f.get("message",""), f.get("recommendation",""))

def export_report(report, destination):
    if report is None:
        raise ValueError("Chưa có báo cáo hoàn tất.")
    write_report(report, destination)


class StudioApp:
    def __init__(self, root):
        import tkinter as tk
        from tkinter import ttk
        self.tk, self.ttk = tk, ttk
        self.root = root
        self.mode = tk.StringVar(value="scan")
        self.synthetic = tk.BooleanVar(value=False)
        self.scope = tk.StringVar(value="synthetic")
        self.ack_text = tk.StringVar(value="Tôi xác nhận toàn bộ đầu vào là dữ liệu giả lập.")
        self.recovery_app = tk.StringVar(value="excel")
        self.repack_format = tk.StringVar(value="xlsx")
        self.paths = ()
        self.directory = None
        self.report = None
        self.worker = None
        self.cancel = threading.Event()
        self.messages = queue.Queue()
        self.closing = False
        self.details = {}
        self.status = tk.StringVar(value="Chọn dữ liệu giả lập để bắt đầu.")
        self.selection_text = tk.StringVar(value="Chưa chọn tệp")
        self.title_text = tk.StringVar()
        self.subtitle_text = tk.StringVar()
        self.state_text = tk.StringVar(value="SẴN SÀNG")
        self.setup()
        self.mode_changed()
        self.root.protocol("WM_DELETE_WINDOW", self.close)
        self.poll_after=self.root.after(80, self.poll)

    def setup(self):
        tk, ttk = self.tk, self.ttk
        root = self.root
        root.title(APP_NAME+" · "+RELEASE)
        root.geometry("1180x790")
        root.minsize(960, 650)
        bg, white, ink, muted, teal, line = "#F4F7F9", "#FFFFFF", "#193344", "#526575", "#087E83", "#DDE5EA"
        root.configure(bg=bg)
        self.palette={"bg":bg,"white":white,"ink":ink,"muted":muted,"teal":teal,"line":line}
        style=ttk.Style(root)
        try: style.theme_use("clam")
        except tk.TclError: pass
        # ttk styles own typography; avoid option database overriding them.
        style.configure(".",background=bg,foreground=ink,font=("Segoe UI",10),bordercolor=line)
        for name,c in (("Panel",white),("Nav","#EAF1F4"),("Band","#EAF7F6")):
            style.configure(name+".TFrame",background=c)
            style.configure(name+".TLabel",background=c,foreground=ink)
        style.configure("Brand.TLabel",background="#EAF1F4",foreground="#12494B",font=("Segoe UI",16,"bold"))
        style.configure("NavSub.TLabel",background="#EAF1F4",foreground=muted,font=("Segoe UI",9))
        style.configure("NavGroup.TLabel",background="#EAF1F4",foreground="#526575",font=("Segoe UI",9,"bold"))
        style.configure("Nav.TRadiobutton",background="#EAF1F4",foreground=ink,padding=(8,5),indicatorcolor="#BAC9D3",font=("Segoe UI",10))
        style.map("Nav.TRadiobutton",background=[("selected","#D0EBE9"),("active","#DCE8EC")],foreground=[("disabled","#83939C"),("selected","#075C60")],indicatorcolor=[("selected",teal)])
        style.configure("Heading.TLabel",background=white,foreground=ink,font=("Segoe UI",21,"bold"))
        style.configure("Sub.TLabel",background=white,foreground=muted,font=("Segoe UI",10))
        style.configure("Section.TLabel",background=white,foreground=ink,font=("Segoe UI",11,"bold"))
        style.configure("Kicker.TLabel",background=white,foreground=teal,font=("Segoe UI",9,"bold"))
        style.configure("Metric.TLabel",background=white,foreground=ink,font=("Segoe UI",12,"bold"))
        style.configure("MetricCaption.TLabel",background=white,foreground=muted,font=("Segoe UI",9))
        style.configure("State.TLabel",background="#EAF7F6",foreground="#075C60",padding=(8,5),font=("Segoe UI",9,"bold"))
        style.configure("StateAlert.TLabel",background="#FFF1E3",foreground="#873B13",padding=(8,5),font=("Segoe UI",9,"bold"))
        style.configure("TButton",padding=(10,6),background=white,foreground=ink,relief="solid",borderwidth=1)
        style.map("TButton",background=[("disabled","#F0F3F5"),("active","#E5F0F2")],foreground=[("disabled","#8998A3")])
        style.configure("Accent.TButton",background=teal,foreground=white,padding=(14,8),font=("Segoe UI",10,"bold"),borderwidth=0)
        style.map("Accent.TButton",background=[("disabled","#CFDADD"),("active","#086C70")],foreground=[("disabled","#647681")])
        style.configure("TCheckbutton",background=white,foreground=ink,padding=(0,3))
        style.configure("TRadiobutton",background=white,foreground=ink,padding=(0,3))
        style.configure("Treeview",rowheight=28,background=white,fieldbackground=white,foreground=ink,borderwidth=0)
        style.configure("Treeview.Heading",font=("Segoe UI",9,"bold"),background="#EAF1F4",foreground=ink,padding=5)
        style.map("Treeview",background=[("selected","#D0EBE9")],foreground=[("selected","#075C60")])
        style.configure("TNotebook",background=white,borderwidth=0)
        style.configure("TNotebook.Tab",padding=(14,8),background="#EAF1F4",foreground=muted)
        style.map("TNotebook.Tab",background=[("selected",white),("active","#DCE8EC")],foreground=[("selected",teal)])
        style.configure("Horizontal.TProgressbar",troughcolor="#E1E8EC",background=teal,borderwidth=0)
        root.columnconfigure(1,weight=1); root.rowconfigure(0,weight=1)

        nav=ttk.Frame(root,style="Nav.TFrame",padding=(14,18),width=230)
        nav.grid(row=0,column=0,sticky="ns"); nav.columnconfigure(0,weight=1)
        ttk.Label(nav,text="OFFICE",style="Brand.TLabel").grid(row=0,column=0,sticky="w")
        ttk.Label(nav,text="Repair Studio",style="Brand.TLabel").grid(row=1,column=0,sticky="w")
        ttk.Label(nav,text=RELEASE+"  /  Chỉ đọc",style="NavSub.TLabel").grid(row=2,column=0,sticky="w",pady=(2,12))
        self.nav_controls=[]
        nav_groups=(("TÀI LIỆU",("scan","batch","compare")),
                    ("HỆ SINH THÁI",("snapshot","outlook","m365","repair-log","windows-live")),
                    ("PHÒNG THỬ MẪU",("repack-demo","repair-demo")))
        row=3
        for label,keys in nav_groups:
            ttk.Label(nav,text=label,style="NavGroup.TLabel").grid(row=row,column=0,sticky="w",pady=(6,2)); row+=1
            for key in keys:
                num,title,_=MODES[key]
                b=ttk.Radiobutton(nav,text=f"{num}  {title}",variable=self.mode,value=key,command=self.mode_changed,style="Nav.TRadiobutton")
                b.grid(row=row,column=0,sticky="ew",pady=1);self.nav_controls.append(b);row+=1
        nav.rowconfigure(row,weight=1)
        ttk.Label(nav,text="Không sửa dữ liệu nguồn.\nKhông tự mở Office, gửi mạng\nhay thay đổi thiết lập.",style="NavSub.TLabel",
                  justify="left",wraplength=205).grid(row=row,column=0,sticky="sw",pady=(8,0))

        main=ttk.Frame(root,padding=(18,12,18,8)); main.grid(row=0,column=1,sticky="nsew")
        main.columnconfigure(0,weight=1);main.rowconfigure(2,weight=1)
        header=ttk.Frame(main,style="Panel.TFrame",padding=(16,9,16,9))
        header.grid(row=0,column=0,sticky="ew",pady=(0,10));header.columnconfigure(0,weight=1)
        ttk.Label(header,text="KHÔNG GIAN CHẨN ĐOÁN",style="Kicker.TLabel").grid(row=0,column=0,sticky="w")
        self.state_badge=ttk.Label(header,textvariable=self.state_text,style="State.TLabel")
        self.state_badge.grid(row=0,column=1,sticky="e",rowspan=2)
        ttk.Label(header,textvariable=self.title_text,style="Heading.TLabel").grid(row=1,column=0,sticky="w",pady=(2,0))
        self.desc_label=ttk.Label(header,textvariable=self.subtitle_text,style="Sub.TLabel",wraplength=650)
        self.desc_label.grid(row=2,column=0,columnspan=2,sticky="w",pady=(3,0))
        header.bind("<Configure>",lambda e:self.desc_label.configure(wraplength=max(260,e.width-36)))

        form=ttk.Frame(main,style="Panel.TFrame",padding=(16,7,16,8));form.grid(row=1,column=0,sticky="ew",pady=(0,10));form.columnconfigure(0,weight=1)
        self.input_title=tk.StringVar(value="1  /  Đầu vào")
        ttk.Label(form,textvariable=self.input_title,style="Section.TLabel").grid(row=0,column=0,sticky="w",pady=(0,7))
        self.scope_panel=ttk.Frame(form,style="Panel.TFrame");self.scope_panel.grid(row=1,column=0,sticky="ew",pady=(0,5))
        self.scope_synthetic=ttk.Radiobutton(self.scope_panel,text="Dữ liệu mẫu / giả lập",variable=self.scope,value="synthetic",command=self.scope_changed)
        self.scope_synthetic.pack(side="left")
        self.scope_local=ttk.Radiobutton(self.scope_panel,text="Tệp cục bộ (chỉ đọc)",variable=self.scope,value="local",command=self.scope_changed)
        self.scope_local.pack(side="left",padx=(18,0))

        self.choice_panel=ttk.Frame(form,style="Panel.TFrame");self.choice_panel.grid(row=2,column=0,sticky="ew")
        self.choice_panel.columnconfigure(2,weight=1)
        self.select_button=ttk.Button(self.choice_panel,text="Chọn tệp",command=self.select_file)
        self.select_button.grid(row=0,column=0,sticky="w")
        self.dir_button=ttk.Button(self.choice_panel,text="Chọn thư mục",command=self.select_directory)
        self.dir_button.grid(row=0,column=1,sticky="w",padx=6)
        self.compare_button=ttk.Button(self.choice_panel,text="Chọn bản sau",command=lambda:self.select_compare(1))
        self.compare_button.grid(row=0,column=1,sticky="w",padx=6)
        self.demo_button=ttk.Button(self.choice_panel,text="Dùng mẫu đi kèm",command=self.load_demo)
        self.demo_button.grid(row=0,column=2,sticky="e")
        self.repack_combo=ttk.Combobox(self.choice_panel,textvariable=self.repack_format,values=("xlsx","docx","pptx"),state="readonly",width=14)
        self.repack_combo.grid(row=0,column=0,sticky="w")
        self.repack_combo.bind("<<ComboboxSelected>>",lambda _:self.selection_changed())
        self.recovery_panel=ttk.Frame(form,style="Panel.TFrame");self.recovery_panel.grid(row=3,column=0,sticky="ew",pady=(6,0))
        ttk.Label(self.recovery_panel,text="Ứng dụng:",style="Panel.TLabel").pack(side="left")
        self.recovery_combo=ttk.Combobox(self.recovery_panel,textvariable=self.recovery_app,values=RECOVERY_APPS,state="readonly",width=17)
        self.recovery_combo.pack(side="left",padx=8);self.recovery_combo.bind("<<ComboboxSelected>>",lambda _:self.selection_changed())
        sel=ttk.Frame(form,style="Panel.TFrame");sel.grid(row=4,column=0,sticky="ew",pady=(5,5));sel.columnconfigure(0,weight=1)
        self.selection=tk.Text(sel,height=2,wrap="word",font=("Segoe UI",9),bg="#F1F5F7",fg=ink,relief="flat",padx=9,pady=5)
        self.selection.grid(row=0,column=0,sticky="ew")
        scroll=ttk.Scrollbar(sel,orient="vertical",command=self.selection.yview);scroll.grid(row=0,column=1,sticky="ns")
        self.selection.configure(state="disabled",yscrollcommand=scroll.set)
        self.check=ttk.Checkbutton(form,textvariable=self.ack_text,variable=self.synthetic,command=self.acknowledgement_changed)
        self.check.grid(row=5,column=0,sticky="w",pady=(0,6))
        ttk.Separator(form).grid(row=6,column=0,sticky="ew",pady=(0,8))
        actions=ttk.Frame(form,style="Panel.TFrame");actions.grid(row=7,column=0,sticky="ew")
        self.start_button=ttk.Button(actions,text="Bắt đầu kiểm",command=self.start,style="Accent.TButton")
        self.start_button.pack(side="left")
        self.cancel_button=ttk.Button(actions,text="Dừng",command=self.stop)
        self.cancel_button.pack(side="left",padx=8)
        self.export_button=ttk.Button(actions,text="Xuất JSON",command=self.export)
        self.export_button.pack(side="right")

        results=ttk.Frame(main,style="Panel.TFrame",padding=(12,7,12,6))
        results.grid(row=2,column=0,sticky="nsew");results.columnconfigure(0,weight=1);results.rowconfigure(3,weight=1)
        ttk.Label(results,text="2  /  Kết quả",style="Section.TLabel").grid(row=0,column=0,sticky="w",pady=(0,6))
        metrics=ttk.Frame(results,style="Panel.TFrame");metrics.grid(row=1,column=0,sticky="ew",pady=(0,6))
        self.metric_values=[tk.StringVar(value="—") for _ in range(3)]
        for idx,(caption,var) in enumerate(zip(("Phạm vi","Phát hiện","Sửa nguồn"),self.metric_values)):
            metrics.columnconfigure(idx,weight=1,uniform="metrics")
            box=ttk.Frame(metrics,style="Panel.TFrame",padding=(0,0,8,0));box.grid(row=0,column=idx,sticky="ew",padx=(0,5))
            ttk.Label(box,text=caption,style="MetricCaption.TLabel").pack(side="left",padx=(0,7))
            ttk.Label(box,textvariable=var,style="Metric.TLabel").pack(side="left")
        ttk.Separator(results).grid(row=2,column=0,sticky="ew",pady=(0,5))
        self.notebook=ttk.Notebook(results);self.notebook.grid(row=3,column=0,sticky="nsew")
        self.overview=self.text_tab("Tổng quan")
        tab=ttk.Frame(self.notebook,style="Panel.TFrame",padding=(3,4));self.notebook.add(tab,text="Phát hiện")
        tab.columnconfigure(0,weight=1);tab.rowconfigure(0,weight=1)
        self.findings=ttk.Treeview(tab,columns=("item","code","level","message"),show="headings",selectmode="browse")
        self.findings.grid(row=0,column=0,sticky="nsew")
        for col,name,width in (("item","Mục",45),("code","Mã",104),("level","Mức",88),("message","Nội dung",360)):
            self.findings.heading(col,text=name);self.findings.column(col,width=width,minwidth=35,stretch=(col=="message"))
        for tag,color in (("high","#FDEBEC"),("warning","#FFF4E0"),("info","#FFFFFF")):
            self.findings.tag_configure(tag,background=color)
        vs=ttk.Scrollbar(tab,orient="vertical",command=self.findings.yview);vs.grid(row=0,column=1,sticky="ns")
        hs=ttk.Scrollbar(tab,orient="horizontal",command=self.findings.xview);hs.grid(row=1,column=0,sticky="ew")
        self.findings.configure(yscrollcommand=vs.set,xscrollcommand=hs.set)
        self.detail=self.text_tab("Chi tiết phát hiện")
        self.detail_tab=self.notebook.tabs()[-1]
        self.findings.bind("<<TreeviewSelect>>",self.selected_finding)
        self.findings.bind("<Double-1>",self.open_finding_detail)
        self.findings.bind("<Return>",self.open_finding_detail)
        self.raw=self.text_tab("JSON · xem trước")
        footer=ttk.Frame(main,padding=(0,9,0,0));footer.grid(row=3,column=0,sticky="ew");footer.columnconfigure(0,weight=1)
        self.footer_label=ttk.Label(footer,textvariable=self.status,wraplength=520)
        self.footer_label.grid(row=0,column=0,sticky="w")
        self.progress=ttk.Progressbar(footer,length=155,mode="determinate",maximum=1,value=0)
        self.progress.grid(row=0,column=1,sticky="e",padx=(10,0))
        footer.bind("<Configure>",lambda e:self.footer_label.configure(wraplength=max(230,e.width-180)))
        self.state_text.trace_add("write",self.update_badge)
        root.bind("<Control-Return>",lambda _:self.start_button.invoke())
        root.bind("<Control-s>",lambda _:self.export_button.invoke())
        root.bind("<Escape>",lambda _:self.cancel_button.invoke())

    def update_badge(self,*_):
        val=self.state_text.get()
        self.state_badge.configure(style="StateAlert.TLabel" if val in ("BỊ CHẶN","CHƯA KIỂM HẾT","CHƯA HỖ TRỢ","CÓ PART KHÁC","ĐANG DỪNG","ĐÃ DỪNG") else "State.TLabel")

    def text_tab(self, title):
        tk,ttk = self.tk,self.ttk
        panel=ttk.Frame(self.notebook,padding=6); self.notebook.add(panel,text=title)
        panel.rowconfigure(0,weight=1); panel.columnconfigure(0,weight=1)
        txt=tk.Text(panel,wrap="word",font=("Segoe UI",10),bg="white",fg="#24384D",
                    relief="flat",padx=12,pady=8)
        txt.grid(row=0,column=0,sticky="nsew")
        v=ttk.Scrollbar(panel,orient="vertical",command=txt.yview)
        v.grid(row=0,column=1,sticky="ns"); txt.configure(yscrollcommand=v.set,state="disabled")
        return txt

    def text_set(self, widget, text):
        widget.configure(state="normal"); widget.delete("1.0","end"); widget.insert("1.0",text)
        widget.configure(state="disabled")

    def busy(self):
        return self.worker is not None

    def mode_changed(self):
        if self.busy(): return
        mode=self.mode.get()
        _, title, desc=MODES[mode]
        self.title_text.set(title); self.subtitle_text.set(desc)
        self.input_title.set("1  /  Phạm vi kiểm tra" if mode in ("windows-live","repair-demo","repack-demo") else "1  /  Đầu vào")
        self.paths=(); self.directory=None; self.synthetic.set(False)
        self.scope.set("synthetic"); self.ack_text.set("Tôi xác nhận toàn bộ đầu vào là dữ liệu giả lập.")
        if mode=="scan": self.scope_panel.grid()
        else: self.scope_panel.grid_remove()
        self.dir_button.grid_remove(); self.compare_button.grid_remove(); self.recovery_panel.grid_remove()
        self.repack_combo.grid_remove(); self.select_button.grid(); self.demo_button.grid()
        self.start_button.configure(text="Bắt đầu kiểm")
        if mode in ("windows-live","repack-demo","repair-demo"):
            self.select_button.grid_remove(); self.demo_button.grid_remove()
            if mode=="windows-live":
                self.ack_text.set("Tôi đồng ý đọc metadata Office và 4 trạng thái dịch vụ cục bộ; không sửa hệ thống.")
            elif mode=="repack-demo":
                self.repack_combo.grid()
                self.ack_text.set("Tôi đồng ý tạo 2 tệp mẫu mới trong thư mục phiên; giữ nguyên nguồn.")
                self.start_button.configure(text="Tạo mẫu và nén bản sao")
            else:
                self.ack_text.set("Tôi đồng ý tạo 3 tệp mẫu; giữ nguyên nguồn lỗi, không sửa tài liệu thật.")
                self.start_button.configure(text="Tạo mẫu và thử sửa")
        self.select_button.configure(text="Chọn bản trước" if mode=="compare" else ("Chọn các tệp" if mode=="batch" else "Chọn tệp"))
        if mode=="batch": self.dir_button.grid()
        elif mode=="compare": self.compare_button.grid()
        elif mode=="repair-log": self.recovery_panel.grid()
        self.update_selection(); self.clear_report()
        self.refresh_controls()

    def scope_changed(self):
        if self.busy(): return
        self.synthetic.set(False)
        self.paths=(); self.directory=None
        self.ack_text.set("Tôi đồng ý đọc tĩnh tệp cục bộ đã chọn; không sửa, mở Office hoặc gửi mạng."
                          if self.scope.get()=="local" else "Tôi xác nhận toàn bộ đầu vào là dữ liệu giả lập.")
        self.update_selection(); self.clear_report(); self.refresh_controls()

    def ready_status(self):
        mode=self.mode.get()
        if self.synthetic.get():
            try:validate_request(self.request())
            except ValueError:pass
            else:return "Đã xác nhận phạm vi. Sẵn sàng bắt đầu."
        if mode=="windows-live":return "Xác nhận đọc metadata Windows tại máy để bắt đầu."
        if mode in ("repack-demo","repair-demo"):return "Xác nhận tạo tệp mẫu mới để bắt đầu."
        if mode=="compare" and (len(self.paths)!=2 or not all(self.paths)):return "Chọn đủ hai bản mẫu cần đối chiếu."
        if self.paths or self.directory:return "Đã chọn đầu vào. Xác nhận phạm vi rồi bắt đầu."
        if self.scope.get()=="local":return "Chọn tệp cục bộ cần kiểm tra."
        return "Chọn dữ liệu giả lập hoặc sử dụng mẫu đi kèm."

    def acknowledgement_changed(self):
        if not self.busy() and self.report is None:self.status.set(self.ready_status())
        self.refresh_controls()

    def clear_report(self):
        self.report=None; self.state_text.set("SẴN SÀNG")
        self.status.set(self.ready_status())
        self.progress.stop();self.progress.configure(mode="determinate",maximum=1,value=0)
        for var in self.metric_values:var.set("—")
        self.text_set(self.overview,"Chưa có báo cáo.\n\n1. Chọn đúng phạm vi hoặc mẫu đi kèm.\n2. Xác nhận và bắt đầu kiểm.\n3. Đọc phát hiện, giới hạn và xuất JSON nếu cần.\n\nCác kết quả chỉ là khảo sát tĩnh, không phải sửa lỗi.")
        self.text_set(self.raw,""); self.text_set(self.detail,"")
        self.findings.delete(*self.findings.get_children()); self.details={}

    def update_selection(self):
        if self.mode.get()=="windows-live":
            s="HKLM Click-to-Run Inventory 16.0 (2 giá trị / 2 registry view)\nClickToRunSvc, Spooler, Windows Update, BITS · chỉ đọc"
        elif self.mode.get()=="repack-demo":
            s="Mẫu "+self.repack_format.get().upper()+" tự tạo. Không nhận nguồn tài liệu người dùng.\nĐầu ra: Synthetic-Lab-Runs/run-… (giữ cả nguồn và bản sao)."
        elif self.mode.get()=="repair-demo":
            s="Mẫu XLSX tự tạo thiếu đúng Override worksheet. Không nhận tài liệu người dùng.\nSinh bản sao mới; mẫu thiếu workbook phải HOLD không output."
        elif self.directory:
            s="Thư mục: "+self.directory
        elif self.mode.get()=="compare":
            s="Bản trước: "+(self.paths[0] if len(self.paths)>0 and self.paths[0] else "(chưa chọn)")
            s+="\nBản sau: "+(self.paths[1] if len(self.paths)>1 and self.paths[1] else "(chưa chọn)")
        else:
            s="\n".join(self.paths) if self.paths else "Chưa chọn tệp"
        self.text_set(self.selection,s)

    def selection_changed(self):
        if self.busy():return
        self.synthetic.set(False); self.update_selection(); self.clear_report(); self.refresh_controls()

    def select_file(self):
        if self.busy(): return
        from tkinter import filedialog, messagebox
        mode=self.mode.get()
        if mode in ("windows-live","repack-demo","repair-demo"):return
        if mode=="compare": return self.select_compare(0)
        if mode=="batch":
            values=filedialog.askopenfilenames(parent=self.root,title="Chọn tệp giả lập",
                    filetypes=[("Office / snapshot","*.xlsx *.xlsm *.docx *.docm *.pptx *.pptm *.json *.xml"),("Tất cả","*")])
            if not values: return
            if len(values)>MAX_BATCH_FILES:
                messagebox.showwarning("Giới hạn","Tối đa 32 tệp.",parent=self.root); return
            self.paths=tuple(values)
        else:
            types=[("Tài liệu Office","*.xlsx *.xlsm *.xlsb *.xls *.docx *.docm *.doc *.pptx *.pptm *.ppt *.vsdx *.vsdm"),("Tất cả","*")] if mode=="scan" else ([("Recovery log","*.xml"),("Tất cả","*")] if mode=="repair-log" else [("Snapshot JSON","*.json"),("Tất cả","*")])
            if mode=="scan" and self.scope.get()=="local":
                types=[("XLSX / DOCX / PPTX","*.xlsx *.docx *.pptx")]
            value=filedialog.askopenfilename(parent=self.root,title="Chọn tài liệu cục bộ" if self.scope.get()=="local" else "Chọn tệp giả lập",filetypes=types)
            if not value:return
            self.paths=(value,)
        self.directory=None; self.selection_changed()

    def select_compare(self, index):
        if self.busy():return
        from tkinter import filedialog
        value=filedialog.askopenfilename(parent=self.root,title="Chọn bản "+("trước" if index==0 else "sau"),
                     filetypes=[("XLSX / DOCX / PPTX","*.xlsx *.docx *.pptx"),("Tất cả","*")])
        if not value:return
        paths=list(self.paths) if len(self.paths)==2 else ["",""]; paths[index]=value
        self.paths=tuple(paths); self.directory=None; self.selection_changed()

    def select_directory(self):
        if self.busy() or self.mode.get()!="batch": return
        from tkinter import filedialog
        value=filedialog.askdirectory(parent=self.root,title="Chọn thư mục chỉ có dữ liệu giả lập",mustexist=True)
        if value:
            self.directory=value; self.paths=(); self.selection_changed()

    def load_demo(self):
        if self.busy():return
        values=DEMOS.get(self.mode.get())
        if not values:return
        self.scope.set("synthetic"); self.ack_text.set("Tôi xác nhận toàn bộ đầu vào là dữ liệu giả lập.")
        self.paths=tuple(str(HERE/"fixtures"/v) for v in values); self.directory=None
        self.selection_changed(); self.synthetic.set(True); self.refresh_controls()
        self.status.set("Đã chọn mẫu đi kèm. Nhấn Bắt đầu kiểm.")
        if self.mode.get()=="compare":
            self.status.set("Mẫu đối chiếu cùng một tệp; chọn bản sau khác để kiểm thay đổi.")

    def request(self):
        return Request(self.mode.get(),self.paths,self.directory,self.synthetic.get(),self.recovery_app.get(),self.scope.get()=="local",self.repack_format.get())

    def refresh_controls(self):
        active=self.busy()
        for b in [*self.nav_controls,self.select_button,self.dir_button,self.compare_button,self.check,self.scope_synthetic,self.scope_local]:
            b.configure(state="disabled" if active else "normal")
        self.demo_button.configure(state="normal" if not active and self.mode.get() in DEMOS else "disabled")
        self.recovery_combo.configure(state="disabled" if active else "readonly")
        self.repack_combo.configure(state="disabled" if active else "readonly")
        try: validate_request(self.request()); ready=True
        except ValueError: ready=False
        self.start_button.configure(state="normal" if ready and not active else "disabled")
        self.cancel_button.configure(state="normal" if active and not self.cancel.is_set() and self.mode.get() not in ("repack-demo","repair-demo") else "disabled")
        self.export_button.configure(state="normal" if self.report is not None and not active else "disabled")

    def start(self):
        if self.busy():return
        try: job=validate_request(self.request())
        except ValueError as exc:
            self.status.set(str(exc)); return
        self.clear_report(); self.cancel=threading.Event(); self.state_text.set("ĐANG KIỂM")
        self.status.set("Đang kiểm tra đầu vào trong giới hạn an toàn…")
        self.progress.configure(mode="indeterminate"); self.progress.start(12)
        # Do not capture Tk objects in the worker, including via self.
        messages, cancel = self.messages, self.cancel
        def worker():
            try:
                report=run_request(job,cancel,lambda i,n,label:messages.put(("progress",i,n,label)))
                messages.put(("done",report))
            except Cancelled: messages.put(("cancelled",))
            except Exception: messages.put(("error",))
        self.worker=threading.Thread(target=worker,name="OfficeSyntheticDiagnostics",daemon=True)
        self.worker.start(); self.refresh_controls()

    def stop(self):
        if not self.busy():return
        if self.mode.get() in ("repack-demo","repair-demo"):
            self.status.set("Đang hoàn tất phiên mẫu; giữ kết quả, không cưỡng bức tiến trình."); return
        self.cancel.set(); self.status.set("Đang dừng sau mục hiện tại; không cưỡng bức tiến trình.")
        self.state_text.set("ĐANG DỪNG"); self.refresh_controls()

    def poll(self):
        self.poll_after=None
        while True:
            try: message=self.messages.get_nowait()
            except queue.Empty:break
            kind=message[0]
            if kind=="progress":
                if not self.cancel.is_set():
                    _, i,n,label=message
                    self.progress.stop(); self.progress.configure(mode="determinate",maximum=max(1,n),value=i)
                    self.status.set(f"{i}/{n}: {label}")
            else:
                # Worker has completed the bounded operation. Drop result if a
                # cancellation raced its publication; never export stale output.
                self.progress.stop(); cancelled=self.cancel.is_set() or kind=="cancelled"
                self.worker=None
                if cancelled:
                    self.clear_report(); self.state_text.set("ĐÃ DỪNG")
                    self.status.set("Đã dừng. Không giữ kết quả dở dang.")
                elif kind=="error":
                    self.clear_report(); self.state_text.set("BỊ CHẶN")
                    self.status.set("Không thể hoàn thành kiểm tra. Không sửa tệp; thử dữ liệu mẫu.")
                else:
                    self.show_report(message[1])
                self.refresh_controls()
                if self.closing:
                    self.destroy(); return
        self.poll_after=self.root.after(80,self.poll)

    def show_report(self, report):
        self.report=report
        self.state_text.set(STATUS[report["status"]].upper())
        if report["status"]=="observed" and report.get("metadata",{}).get("comparison")=="different_part_bytes":
            self.state_text.set("CÓ PART KHÁC")
        self.status.set("Đã kết thúc: "+STATUS[report["status"]]+". Không sửa dữ liệu.")
        scope={"local_static_package":"Cục bộ","local_windows_metadata":"Windows","generated_copy_experiment":"Mẫu nén","generated_manifest_repair_experiment":"Mẫu manifest"}.get(report.get("evidence_kind"),"Giả lập")
        for var,value in zip(self.metric_values,(scope,str(sum(1 for _ in finding_rows(report))),"0 tệp")):var.set(value)
        self.text_set(self.overview,summarize(report))
        self.text_set(self.detail,"Chọn một dòng phát hiện; mở tab này hoặc nhấn Enter trên dòng để đọc khuyến nghị.")
        self.findings.delete(*self.findings.get_children()); self.details={}
        for index,row in enumerate(format_findings(report)):
            if index>=2000:
                self.status.set("Hiển thị tối đa 2.000 phát hiện; xuất JSON để xem đầy đủ."); break
            ident=self.findings.insert("","end",values=row[:4],tags=({"Cao":"high","Cảnh báo":"warning"}.get(row[2],"info"),)); self.details[ident]=row[3]+"\n\nKhuyến nghị:\n"+row[4]
        raw=json.dumps(report,ensure_ascii=False,indent=2,allow_nan=False)
        if len(raw)>100_000: raw=raw[:100_000]+"\n\n[Xem trước đã rút gọn; xuất JSON để xem toàn bộ.]"
        self.text_set(self.raw,raw); self.notebook.select(0)

    def open_finding_detail(self,_=None):
        if self.findings.selection():
            self.selected_finding();self.notebook.select(self.detail_tab)

    def selected_finding(self,_=None):
        sel=self.findings.selection()
        if sel:self.text_set(self.detail,self.details.get(sel[0],""))

    def export(self):
        if self.busy() or self.report is None:return
        from tkinter import filedialog,messagebox
        target=filedialog.asksaveasfilename(parent=self.root,title="Xuất báo cáo JSON mới (không ghi đè)",
                    defaultextension=".json",filetypes=[("JSON","*.json")],initialfile="office-report.json")
        if not target:return
        try:
            export_report(self.report,target)
        except (ScanBlocked,ValueError,OSError):
            messagebox.showerror("Không xuất được","Không ghi đè tệp có sẵn hoặc đích không an toàn. Chọn tên mới.",parent=self.root)
            return
        self.status.set("Đã xuất báo cáo mới. Đầu vào không bị thay đổi.")

    def close(self):
        if self.busy():
            if self.mode.get() in ("repack-demo","repair-demo"):
                self.status.set("Chờ phiên mẫu hoàn tất để xem kết quả trước khi đóng.")
                return
            self.closing=True; self.stop(); return
        self.destroy()

    def destroy(self):
        if self.poll_after is not None:
            self.root.after_cancel(self.poll_after); self.poll_after=None
        self.root.destroy()


def main():
    import tkinter as tk
    root=tk.Tk()
    StudioApp(root)
    root.mainloop()

if __name__=="__main__":
    main()
