"""R10 exact generated XLSX missing-override repair exercise.
No arbitrary source paths, documents, Office launch or automatic delete.
"""
from __future__ import annotations

from io import BytesIO
import hashlib
import zipfile
from common import (ScanBlocked,check_unchanged,file_hash,open_input,
                    make_report,finding)
from package_scan import Package,_eocd,scan_file
import repack_lab as lab

ENTRY=b'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
WORKBOOK_ENTRY=b'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'

def _sha(raw):return hashlib.sha256(raw).hexdigest()

def generated_inputs():
    original=lab.fixture_parts("xlsx")
    if original["[Content_Types].xml"].count(ENTRY)!=1:
        raise ScanBlocked("Generated profile changed","R10-REPAIR-HOLD")
    missing=dict(original)
    missing["[Content_Types].xml"]=original["[Content_Types].xml"].replace(ENTRY,b"",1)
    absent=dict(original);del absent["xl/workbook.xml"]
    if absent["[Content_Types].xml"].count(WORKBOOK_ENTRY)!=1:
        raise ScanBlocked("Generated profile changed","R10-REPAIR-HOLD")
    absent["[Content_Types].xml"]=absent["[Content_Types].xml"].replace(WORKBOOK_ENTRY,b"",1)
    return lab._archive("xlsx",missing),lab._archive("xlsx",absent),lab._archive("xlsx",original)

def repair_exact_fixture(raw):
    """Accept only one exact generated broken archive; every other byte HOLD."""
    missing,_absent,original=generated_inputs()
    if type(raw) is not bytes or raw!=missing:
        raise ScanBlocked("Not exact eligible generated fixture","R10-REPAIR-HOLD")
    f=BytesIO(raw);count=_eocd(f,len(raw),lab.LIMITS)
    with zipfile.ZipFile(f) as z:
        pack=Package(z,lab.LIMITS,count)
        if pack.metadata.get("missing_content_type_count")!=1:
            raise ScanBlocked("Unexpected missing type count","R10-REPAIR-HOLD")
        if any(pack.metadata.get(k)!=0 for k in ("macro_indicators","signature_indicators","embedded_indicators",
                  "activex_indicators","external_relationship_count","broken_relationship_count","orphan_relationship_count")):
            raise ScanBlocked("Additional package condition","R10-REPAIR-HOLD")
    with zipfile.ZipFile(BytesIO(raw)) as a,zipfile.ZipFile(BytesIO(original)) as b:
        if a.namelist()!=b.namelist():
            raise ScanBlocked("Unexpected part set","R10-REPAIR-HOLD")
        delta=[n for n in a.namelist() if a.read(n)!=b.read(n)]
        if delta!=["[Content_Types].xml"]:
            raise ScanBlocked("Unexpected part delta","R10-REPAIR-HOLD")
        if a.read(delta[0]).replace(b"</Types>",ENTRY+b"</Types>")!=b.read(delta[0]):
            raise ScanBlocked("Unexpected generated insertion position","R10-REPAIR-HOLD")
        if a.testzip() is not None or b.testzip() is not None:
            raise ScanBlocked("CRC mismatch","R10-REPAIR-HOLD")
        # All non-manifest part bytes are preserved (including formulas/values).
    lab.inspect_archive(original,"xlsx")
    return original

def run_experiment():
    positive=negative=None
    try:
        broken,absent,original=generated_inputs()
        positive=lab.new_run();source=positive/"source.xlsx";output=positive/"repacked.xlsx"
        lab._publish(broken,source)
        with open_input(source,lab.LIMITS.max_file_bytes) as (f,before,p):
            digest,n=file_hash(f,lab.LIMITS.max_file_bytes)
            raw=f.read(lab.LIMITS.max_file_bytes+1)
            if n!=len(broken) or raw!=broken:
                raise ScanBlocked("Source not exact fixture","R10-REPAIR-HOLD")
            restored=repair_exact_fixture(raw)
            if restored!=original:
                raise ScanBlocked("Corrected copy not exact known fixture","R10-REPAIR-HOLD")
            def source_ok():check_unchanged(f,before,p,digest,lab.LIMITS.max_file_bytes)
            lab._publish(restored,output,preflight=source_ok);source_ok()
        lab._read_exact(source,broken);lab._read_exact(output,original)
        before_report=scan_file(source);after_report=scan_file(output)
        if before_report.get("status")!="partial" or after_report.get("status")!="observed":
            raise ScanBlocked("Static evidence inconsistent","R10-REPAIR-HOLD")
        negative=lab.new_run();neg_source=negative/"source.xlsx";neg_output=negative/"repacked.xlsx"
        lab._publish(absent,neg_source)
        with open_input(neg_source,lab.LIMITS.max_file_bytes) as (f,before,p):
            digest,n=file_hash(f,lab.LIMITS.max_file_bytes)
            raw=f.read(lab.LIMITS.max_file_bytes+1)
            if raw!=absent or n!=len(absent):
                raise ScanBlocked("Negative profile changed","R10-REPAIR-HOLD")
            held=False
            try:repair_exact_fixture(raw)
            except ScanBlocked:held=True
            if not held or neg_output.exists():
                raise ScanBlocked("Negative HOLD unverified","R10-REPAIR-HOLD")
            check_unchanged(f,before,p,digest,lab.LIMITS.max_file_bytes)
        if scan_file(neg_source).get("status")!="blocked":
            raise ScanBlocked("Negative scanner evidence unverified","R10-REPAIR-HOLD")
        lab._read_exact(neg_source,absent)
        lab._read_exact(source,broken);lab._read_exact(output,original)
        result=make_report("office","xlsx","observed","generated_manifest_repair_experiment",
            metadata={"positive_run":"Synthetic-Lab-Runs/"+positive.name,
                      "negative_run":"Synthetic-Lab-Runs/"+negative.name,
                      "source_name":"source.xlsx","corrected_copy_name":"repacked.xlsx",
                      "source_sha256":_sha(broken),"corrected_copy_sha256":_sha(original),
                      "source_unchanged":True,"original_known_fixture_equal":True,
                      "part_delta":["[Content_Types].xml"],"all_other_part_bytes_equal":True,
                      "scanner_before":"partial","scanner_after":"observed",
                      "negative_missing_workbook":"HOLD_NO_OUTPUT","negative_source_unchanged":True,
                      "document_integrity":"NOT_VERIFIED","repair_state":"GENERATED_FIXTURE_ONLY",
                      "created_files":3,"real_documents":"NOT_SUPPORTED","native_office":"NOT_RUN"},
            limitations=["Chỉ thử sửa đúng một Override thiếu trên mẫu XLSX tự tạo có byte đã biết.",
                         "Không nhận tệp người dùng, không suy đoán workbook/worksheet hoặc nội dung thiếu.",
                         "Giữ nguồn lỗi, sinh bản sao mới và negative HOLD; không tự ghi đè/xóa khi thất bại.",
                         "Bản sao bằng byte mẫu nguyên vẹn đã biết; mọi part ngoài manifest giữ nguyên.",
                         "Không mở Office, không tính lại công thức, không xác nhận toàn vẹn nghiệp vụ.",
                         "Đây không phải tính năng sửa lỗi tài liệu thật."],
            coverage={"exact_manifest_restoration":"OBSERVED","negative_missing_workbook":"HOLD",
                      "native_office":"NOT_RUN"})
        result["limitations"]=result["limitations"][1:]
        return result
    except (lab.PublishUnverified,ScanBlocked,OSError,ValueError,TypeError,RuntimeError,KeyError):
        r=make_report("office","xlsx","blocked","generated_manifest_repair_experiment",
            findings=[finding("R10-REPAIR-001","high","Phiên thử sửa manifest chưa được xác minh.",
                              "Giữ các tệp đã tạo để kiểm tra; không dùng như tài liệu đã sửa.")],
            metadata={"positive_run":"Synthetic-Lab-Runs/"+positive.name if positive else None,
                      "negative_run":"Synthetic-Lab-Runs/"+negative.name if negative else None,
                      "retained_generated_files":"POSSIBLE" if positive or negative else "NO_RUN_CREATED",
                      "document_integrity":"NOT_VERIFIED","repair_state":"NOT_VERIFIED"},
            limitations=["Không xóa hoặc ghi đè khi có lỗi; chỉ dùng mẫu tự tạo.",
                         "Không thực hiện sửa tài liệu người dùng hoặc Office thật."],
            coverage={"exact_manifest_restoration":"BLOCKED","native_office":"NOT_RUN"})
        r["limitations"]=r["limitations"][1:]
        return r

if __name__=="__main__":
    import argparse,json
    p=argparse.ArgumentParser(description="Thử sửa đúng một manifest entry trên mẫu XLSX tự tạo")
    p.add_argument("--generated-fixture",action="store_true",required=True);p.parse_args()
    r=run_experiment()
    print(json.dumps(r,ensure_ascii=True,indent=2,allow_nan=False))
    raise SystemExit(0 if r["status"]=="observed" else 2)
