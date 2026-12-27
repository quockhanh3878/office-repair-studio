"""Copy-only generated OOXML fixture exercise; not a real-document repair."""
from __future__ import annotations
from common import make_report, finding, ScanBlocked
from verify_diff import compare_packages
import repack_lab as lab

FORMATS=("xlsx","docx","pptx")

def run_experiment(fmt):
    if fmt not in FORMATS:
        raise ValueError("Chỉ hỗ trợ ba định dạng mẫu.")
    run=None
    try:
        run=lab.new_run()
        record=lab.run_fixture(run,fmt)
        if (type(record) is not dict or record.get("status")!="VERIFIED_SYNTHETIC_COPY"
                or record.get("format")!=fmt or record.get("zip_metadata_profile_equal") is not True
                or type(record.get("source_bytes")) is not int or type(record.get("output_bytes")) is not int
                or not 0 < record["output_bytes"] < record["source_bytes"]
                or type(record.get("parts_verified")) is not int or record["parts_verified"]<=0):
            raise lab.PublishUnverified("Generated copy metadata profile not verified; retained")
        # Independent comparer re-opens both generated files; it does not
        # trust the repacker's assertion or use a real user path.
        diff=compare_packages(run/f"source.{fmt}",run/f"repacked.{fmt}")
        meta=diff.get("metadata",{})
        if (diff.get("status")!="observed" or
                meta.get("comparison")!="identical_part_bytes" or
                meta.get("document_integrity")!="NOT_VERIFIED" or
                meta.get("before",{}).get("sha256")!=record["source_sha256"] or
                meta.get("after",{}).get("sha256")!=record["output_sha256"] or
                meta.get("before",{}).get("size_bytes")!=record["source_bytes"] or
                meta.get("after",{}).get("size_bytes")!=record["output_bytes"] or
                record.get("source_unchanged") is not True or record.get("all_part_bytes_equal") is not True):
            raise lab.PublishUnverified("Independent compare was not verified; files retained")
        r=make_report("office",fmt,"observed","generated_copy_experiment",
            metadata={"run_folder":"Synthetic-Lab-Runs/"+run.name,"source_name":f"source.{fmt}",
                      "copy_name":f"repacked.{fmt}","source_bytes":record["source_bytes"],
                      "copy_bytes":record["output_bytes"],
                      "saved_bytes":record["source_bytes"]-record["output_bytes"],
                      "source_sha256":record["source_sha256"],"copy_sha256":record["output_sha256"],
                      "parts_verified":record["parts_verified"],"all_part_bytes_equal":True,
                      "zip_metadata_profile_equal":record["zip_metadata_profile_equal"],
                      "source_unchanged":True,"document_integrity":"NOT_VERIFIED",
                      "repair_state":"NOT_A_REPAIR","created_files":2,
                      "independent_part_comparison":"OBSERVED"},
            limitations=["Chỉ nén lại tệp mẫu được tạo mới trong phiên. Không chấp nhận tài liệu người dùng.",
                         "Hai tệp được giữ nguyên trong thư mục phiên mới; không ghi đè/tự xóa.",
                         "Giữ byte từng part và metadata ZIP trong profile kiểm thử; không xác nhận tính đúng nghiệp vụ hoặc native Office.",
                         "Không sửa lỗi hỏng tệp, không thay đổi công thức hay dữ liệu, không mở Office.",
                         "Tỷ lệ giảm dung lượng của mẫu cố ý không nén không đại diện tài liệu Office thật.",
                         "Không chứng minh độ bền mất điện hoặc chống đối thủ sửa thư mục song song."],
            coverage={"copy_bytes":"OBSERVED","part_bytes":"OBSERVED","native_office":"NOT_RUN"})
        r["limitations"]=r["limitations"][1:]
        return r
    except (lab.PublishUnverified, ScanBlocked,OSError,ValueError,RuntimeError,KeyError,TypeError):
        # No rollback deletion. Even a failure may leave a generated original
        # or output; report explicitly and keep the run folder for inspection.
        r=make_report("office",fmt,"blocked","generated_copy_experiment",
            findings=[finding("R9-COPY-001","high","Thử nghiệm nén bản sao chưa được xác minh.",
                              "Giữ các tệp đã tạo; không dùng làm tài liệu thật hoặc xem là đã sửa.")],
            metadata={"run_folder":"Synthetic-Lab-Runs/"+run.name if run else None,
                      "retained_generated_files":"POSSIBLE" if run else "NO_RUN_CREATED",
                      "source_unchanged":"NOT_VERIFIED","document_integrity":"NOT_VERIFIED",
                      "repair_state":"NOT_A_REPAIR"},
            limitations=["Không xóa/ghi đè tự động khi thất bại; tệp trong phiên có thể chưa xác minh.",
                         "Không chấp nhận nguồn người dùng, chỉ thực nghiệm tệp tạo mới."],
            coverage={"copy_bytes":"BLOCKED","part_bytes":"NOT_RUN","native_office":"NOT_RUN"})
        r["limitations"]=r["limitations"][1:]
        return r

if __name__=="__main__":
    import argparse,json
    p=argparse.ArgumentParser(description="Tạo và nén bản sao của một fixture mẫu; không nhận đường dẫn")
    p.add_argument("--generated-fixture",action="store_true",required=True)
    p.add_argument("--format",choices=FORMATS,required=True)
    a=p.parse_args();r=run_experiment(a.format)
    print(json.dumps(r,ensure_ascii=True,indent=2,allow_nan=False))
    raise SystemExit(0 if r["status"]=="observed" else 2)
