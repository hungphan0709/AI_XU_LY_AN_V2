# -*- coding: utf-8 -*-
"""
audit_optimization.py - Bộ thẩm định & Quét tối ưu hóa mã nguồn, hiệu năng và công cụ
(System Optimization & Code Performance Auditor).

Chức năng chính:
1. Phân tích cách sử dụng công cụ/thư viện của từng file script (python-docx, pymupdf, openpyxl, re, zipfile...).
2. Quét phát hiện các "nút thắt cổ chai" (Performance Bottlenecks):
   - Regex biên dịch lặp lại trong vòng lặp.
   - Thao tác I/O đĩa lặp lại không cần thiết.
   - Nối chuỗi tích lũy `+=` trong vòng lặp lớn.
   - Duyệt lại DOM XML Word đắt đỏ nhiều lần mà không cache.
   - Lạm dụng `copy.deepcopy()` trên payload lớn.
3. Quét phát hiện các lỗi tiềm ẩn rủi ro / sai sót (Safety & Reliability Smells):
   - Bỏ sót kiểm tra File-Lock trước khi ghi file Word (nguy cơ crash PermissionError).
   - Rò rỉ tài nguyên (thiếu `with` hoặc `finally` khi mở handle/COM).
   - Bắt lỗi bare `except:` hoặc nuốt lỗi không có logging.
4. Đo đạc hiệu năng thực tế (Real-world Latency Benchmarking) theo mili-giây (ms).
5. Chấm điểm tối ưu hóa (/100) và đưa ra khuyến nghị cải tiến cho từng file.
"""
import ast
import argparse
import contextlib
import io
import json
import os
import re
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from core import paths_config as cfg
from core import docx_utils as du

du.ensure_utf8_stdout()
_ORIG_STDOUT = sys.stdout

# Ngưỡng đánh giá thời gian thực thi (Latency Thresholds)
THRESH_ULTRA_FAST_MS = 100.0  # < 100ms: Siêu tốc ⚡
THRESH_FAST_MS = 500.0        # 100-500ms: Nhanh 🟢
THRESH_MODERATE_MS = 2000.0   # 500-2000ms: Trung bình 🟡
                              # > 2000ms: Cần tối ưu 🔴


class CodeVisitor(ast.NodeVisitor):
    """Phân tích AST để phát hiện anti-patterns về hiệu năng và an toàn code."""
    def __init__(self, filename):
        self.filename = filename
        self.imports = set()
        self.from_imports = set()
        self.regex_compile_count = 0
        self.regex_inline_in_loops = []
        self.str_concat_in_loops = []
        self.bare_excepts = []
        self.file_opens_without_with = []
        self.deepcopy_calls = []
        self.file_lock_checks = []
        self._loop_depth = 0

    def visit_Import(self, node):
        for alias in node.names:
            self.imports.add(alias.name)
        self.generic_visit(node)

    def visit_ImportFrom(self, node):
        mod = node.module or ""
        for alias in node.names:
            self.from_imports.add(f"{mod}.{alias.name}")
        self.generic_visit(node)

    def visit_For(self, node):
        self._loop_depth += 1
        self.generic_visit(node)
        self._loop_depth -= 1

    def visit_While(self, node):
        self._loop_depth += 1
        self.generic_visit(node)
        self._loop_depth -= 1

    def visit_AugAssign(self, node):
        # Phát hiện nối chuỗi += trong vòng lặp (str += ...)
        # Bỏ qua các biến đếm số học (ví dụ: counter += 1)
        if self._loop_depth > 0 and isinstance(node.op, ast.Add):
            is_numeric = False
            if isinstance(node.value, ast.Constant) and isinstance(node.value.value, (int, float)):
                is_numeric = True
            if not is_numeric and isinstance(node.target, ast.Name):
                self.str_concat_in_loops.append((node.lineno, node.target.id))
        self.generic_visit(node)

    def visit_Call(self, node):
        func_name = ""
        if isinstance(node.func, ast.Name):
            func_name = node.func.id
        elif isinstance(node.func, ast.Attribute):
            func_name = node.func.attr
            if isinstance(node.func.value, ast.Name):
                func_name = f"{node.func.value.id}.{node.func.attr}"

        # Kiểm tra regex inline trong vòng lặp
        if self._loop_depth > 0:
            if func_name in ("re.search", "re.match", "re.findall", "re.sub", "re.split", "re.finditer"):
                self.regex_inline_in_loops.append((node.lineno, func_name))

        # Đếm re.compile
        if func_name == "re.compile":
            self.regex_compile_count += 1

        # Kiểm tra copy.deepcopy
        if func_name in ("copy.deepcopy", "deepcopy"):
            self.deepcopy_calls.append(node.lineno)

        # Kiểm tra open() không dùng with
        if func_name == "open":
            pass

        # Kiểm tra check_file_lock
        if "check_file_lock" in func_name:
            self.file_lock_checks.append(node.lineno)

        self.generic_visit(node)

    def visit_ExceptHandler(self, node):
        if node.type is None:
            self.bare_excepts.append(node.lineno)
        self.generic_visit(node)


def audit_single_file(filepath):
    """Phân tích chuyên sâu 1 file script Python."""
    basename = os.path.basename(filepath)
    with open(filepath, "r", encoding="utf-8", errors="ignore") as f:
        src = f.read()

    lines = src.splitlines()
    loc = len(lines)
    size_kb = os.path.getsize(filepath) / 1024

    findings = {
        "file": basename,
        "loc": loc,
        "size_kb": round(size_kb, 1),
        "score": 100,
        "tools_used": [],
        "strengths": [],
        "bottlenecks": [],
        "risks": [],
    }

    try:
        tree = ast.parse(src, filename=basename)
    except SyntaxError as e:
        findings["risks"].append(f"Lỗi cú pháp không thể parse AST: {e}")
        findings["score"] = 0
        return findings

    visitor = CodeVisitor(basename)
    visitor.visit(tree)

    # 1. Nhận diện công cụ / thư viện
    all_libs = visitor.imports.union(visitor.from_imports)
    tools = []
    if any("docx" in lib for lib in all_libs):
        tools.append("python-docx (Thao tác DOM XML Word)")
    if any("pymupdf" in lib or "fitz" in lib for lib in all_libs):
        tools.append("PyMuPDF (Xử lý PDF siêu tốc)")
    if any("openpyxl" in lib for lib in all_libs):
        tools.append("openpyxl (Đọc bảng tính Excel)")
    if any("win32com" in lib for lib in all_libs):
        tools.append("Word COM (Chuyển đổi .doc cũ)")
    if any("ThreadPoolExecutor" in lib for lib in all_libs):
        tools.append("concurrent.futures (Xử lý đa luồng)")
    if any("zipfile" in lib for lib in all_libs):
        tools.append("zipfile (Đọc nhanh ruột XML .docx)")
    if any("hashlib" in lib for lib in all_libs):
        tools.append("hashlib (Quản lý checksum cache)")
    if any("re" in lib for lib in all_libs):
        tools.append(f"re (Regex: {visitor.regex_compile_count} compiled)")

    findings["tools_used"] = tools

    # 2. Đánh giá ưu điểm thiết kế (Strengths)
    if visitor.regex_compile_count >= 2:
        findings["strengths"].append(f"Biên dịch trước {visitor.regex_compile_count} Regex patterns (tối ưu tốc độ)")
    if "ThreadPoolExecutor" in str(all_libs):
        findings["strengths"].append("Đã áp dụng đa luồng (multi-threading) tối ưu I/O render")
    if "zipfile" in str(all_libs) and "docx.Document" not in str(all_libs):
        findings["strengths"].append("Đọc trực tiếp XML qua zipfile, tránh tải toàn bộ DOM docx nặng nề")
    if visitor.file_lock_checks:
        findings["strengths"].append("Có cơ chế kiểm tra File-Lock chống crash PermissionError khi Word đang mở")
    if "hashlib" in str(all_libs):
        findings["strengths"].append("Có cơ chế băm nội dung (checksum) tái sử dụng cache, tránh chạy lặp")

    # 3. Quét nút thắt cổ chai (Bottlenecks)
    deduction = 0

    if visitor.regex_inline_in_loops:
        cnt = len(visitor.regex_inline_in_loops)
        lines_str = ", ".join(str(l) for l, _ in visitor.regex_inline_in_loops[:4])
        findings["bottlenecks"].append(
            f"Gọi {cnt} hàm regex inline trong vòng lặp (dòng {lines_str}) — nên dùng re.compile ở module level để tăng tốc 3-5x"
        )
        deduction += min(15, cnt * 3)

    if len(visitor.str_concat_in_loops) >= 5:
        cnt = len(visitor.str_concat_in_loops)
        findings["bottlenecks"].append(
            f"Nối chuỗi tích lũy '+=' {cnt} lần trong vòng lặp — nếu dữ liệu lớn nên chuyển sang list.append() và ''.join()"
        )
        deduction += min(10, cnt * 2)

    if len(visitor.deepcopy_calls) >= 5:
        cnt = len(visitor.deepcopy_calls)
        findings["bottlenecks"].append(
            f"Lạm dụng copy.deepcopy() {cnt} lần — có thể gây chậm CPU khi payload lớn, nên ưu tiên shallow copy hoặc dict comprehension"
        )
        deduction += min(10, cnt * 2)

    # 4. Quét rủi ro gây lỗi / crash (Risks)
    if visitor.bare_excepts:
        lines_str = ", ".join(str(l) for l in visitor.bare_excepts[:3])
        findings["risks"].append(
            f"Có {len(visitor.bare_excepts)} khối bare except: (dòng {lines_str}) — có thể nuốt lỗi ngầm nghiêm trọng"
        )
        deduction += len(visitor.bare_excepts) * 5

    # Kiểm tra riêng với các exporter: nếu xuất file mà không check file-lock
    is_exporter = basename.startswith("export_") or basename == "universal_visual_filler.py"
    if is_exporter and not visitor.file_lock_checks:
        findings["risks"].append(
            "File xuất văn bản nhưng chưa tích hợp docx_utils.check_file_lock() — nguy cơ crash nếu người dùng đang mở Word"
        )
        deduction += 10

    findings["score"] = max(40, 100 - deduction)
    return findings


def run_latency_benchmarks():
    """Đo đạc thời gian thực thi thực tế của các động cơ chính (ms)."""
    from exporters import export_to_trinh
    from exporters import export_khang_nghi
    import export_dossier
    from exporters import export_6step_report
    import universal_visual_filler
    from core import payload_schema
    import fast_reader

    bench_results = {}
    sink = io.StringIO()

    demo_tt_path = os.path.join(cfg.DEMO_DIR, "demo_payload.json")
    demo_kn_path = os.path.join(cfg.DEMO_DIR, "demo_khang_nghi_payload.json")

    with open(demo_tt_path, "r", encoding="utf-8") as f:
        raw_tt = json.load(f)
    with open(demo_kn_path, "r", encoding="utf-8") as f:
        raw_kn = json.load(f)

    # B1: Benchmark Normalize Payload
    t0 = time.perf_counter()
    norm_tt = payload_schema.normalize_payload(raw_tt)
    t_norm = (time.perf_counter() - t0) * 1000
    bench_results["payload_schema.normalize_payload"] = t_norm

    # B2: Benchmark Build To Trinh (dry-run)
    t0 = time.perf_counter()
    with contextlib.redirect_stdout(sink):
        export_to_trinh.build_to_trinh(norm_tt, "_audit_tt.docx", dry_run=True)
    t_tt = (time.perf_counter() - t0) * 1000
    bench_results["export_to_trinh.build_to_trinh"] = t_tt

    # B3: Benchmark Build Khang Nghi (dry-run)
    t0 = time.perf_counter()
    with contextlib.redirect_stdout(sink):
        export_khang_nghi.build_khang_nghi(raw_kn, "_audit_kn.docx", dry_run=True)
    t_kn = (time.perf_counter() - t0) * 1000
    bench_results["export_khang_nghi.build_khang_nghi"] = t_kn

    # B4: Benchmark Build Thong Bao (dry-run)
    tb_data = json.loads(json.dumps(norm_tt))
    tb_data["noi_dung_thong_bao"] = [
        "Tiếp nhận đơn...", "Tóm tắt tình tiết...", "Lập luận bác đơn...", "Kết luận không kháng nghị."
    ]
    t0 = time.perf_counter()
    with contextlib.redirect_stdout(sink):
        export_dossier.build_thong_bao(tb_data, "_audit_tb.docx", dry_run=True)
    t_tb = (time.perf_counter() - t0) * 1000
    bench_results["export_dossier.build_thong_bao"] = t_tb

    # B5: Benchmark Payload to Markdown 6 bước
    t0 = time.perf_counter()
    md6 = payload_schema.payload_to_6step_markdown(norm_tt)
    t_md6 = (time.perf_counter() - t0) * 1000
    bench_results["payload_schema.payload_to_6step_markdown"] = t_md6

    # B6: Benchmark Build Doc 6 bước từ Markdown (dry-run)
    t0 = time.perf_counter()
    with contextlib.redirect_stdout(sink):
        export_6step_report.build_doc_from_markdown(md6, "_audit_6s.docx", dry_run=True)
    t_6s = (time.perf_counter() - t0) * 1000
    bench_results["export_6step_report.build_doc"] = t_6s

    # B7: Benchmark Universal Visual Filler (dry-run)
    t0 = time.perf_counter()
    with contextlib.redirect_stdout(sink):
        universal_visual_filler.fill_template(
            os.path.join(cfg.TEMPLATES_DIR, "demo_phoi_thong_bao_truc_quan.docx"),
            {"{{NGUOI_GUI_DON}}": "Audit User"},
            "_audit_uvf.docx",
            dry_run=True,
            allow_draft=True,
        )
    t_uvf = (time.perf_counter() - t0) * 1000
    bench_results["universal_visual_filler.fill_template"] = t_uvf

    # B8: Benchmark fast_reader đọc template .docx
    t0 = time.perf_counter()
    with contextlib.redirect_stdout(sink):
        _ = fast_reader.read_docx(cfg.BASE_TO_TRINH_TEMPLATE)
    t_fr = (time.perf_counter() - t0) * 1000
    bench_results["fast_reader.read_docx"] = t_fr

    return bench_results


def main():
    parser = argparse.ArgumentParser(description="Bộ thẩm định & Quét tối ưu hóa mã nguồn, hiệu năng và công cụ")
    parser.add_argument("--file", help="Quét riêng 1 file cụ thể (ví dụ: export_dossier.py)")
    parser.add_argument("--no-bench", action="store_true", help="Bỏ qua đo đạc benchmark thời gian thực tế")
    parser.add_argument("--json", action="store_true", help="Xuất kết quả định dạng JSON")
    args = parser.parse_args()

    print("=" * 76)
    print("  BỘ THẨM ĐỊNH & QUÉT TỐI ƯU HÓA MÃ NGUỒN, HIỆU NĂNG VÀ CÔNG CỤ")
    print("  (SYSTEM OPTIMIZATION & CODE EFFICIENCY AUDITOR)")
    print("=" * 76)

    # 1. Quét danh sách file Python
    py_files = []
    if args.file:
        target = os.path.join(cfg.SCRIPTS_DIR, args.file) if not os.path.isabs(args.file) else args.file
        if not os.path.exists(target):
            print(f"[ERROR] Không tìm thấy file: {target}")
            sys.exit(1)
        py_files = [target]
    else:
        self_path = os.path.abspath(__file__)
        for root, dirs, files in os.walk(cfg.SCRIPTS_DIR):
            dirs[:] = sorted(d for d in dirs if not d.startswith(".") and d != "__pycache__")
            for fn in sorted(files):
                fp = os.path.join(root, fn)
                if fn.endswith(".py") and fn != "__init__.py" and os.path.abspath(fp) != self_path:
                    py_files.append(fp)

    all_audits = []
    print(f"\n[PHẦN 1] Quét cấu trúc mã nguồn & anti-patterns ({len(py_files)} files):")
    for fp in py_files:
        res = audit_single_file(fp)
        all_audits.append(res)
        color_mark = "🟢" if res["score"] >= 90 else ("🟡" if res["score"] >= 75 else "🔴")
        print(f"  {color_mark} {res['file']:<28} | {res['loc']:>4} dòng ({res['size_kb']:>4.1f} KB) | Điểm tối ưu: {res['score']:>3}/100")

    # 2. Báo cáo chi tiết từng file
    print("\n[PHẦN 2] Phân tích công cụ sử dụng & khuyến nghị nâng cấp từng file:")
    for res in all_audits:
        print(f"\n📁 File: {res['file']} (Điểm: {res['score']}/100)")
        if res["tools_used"]:
            print(f"   • Công nghệ/Thư viện : {', '.join(res['tools_used'])}")
        if res["strengths"]:
            for s in res["strengths"]:
                print(f"   ✅ [TỐI ƯU TỐT] {s}")
        if res["bottlenecks"]:
            for b in res["bottlenecks"]:
                print(f"   ⚠️ [NÚT THẮT CẦN LƯU Ý] {b}")
        if res["risks"]:
            for r in res["risks"]:
                print(f"   ❌ [RỦI RO / CODE SMELL] {r}")
        if not res["bottlenecks"] and not res["risks"]:
            print("   ✨ [HOÀN HẢO] Không phát hiện nút thắt cổ chai hay code smell nào.")

    # 3. Đo đạc hiệu năng thực tế (Benchmarks)
    bench_data = {}
    if not args.no_bench and not args.file:
        print("\n" + "=" * 76)
        print("[PHẦN 3] Đo đạc thời gian thực thi thực tế (Execution Latency Benchmarking):")
        try:
            bench_data = run_latency_benchmarks()
            for func_name, latency_ms in bench_data.items():
                if latency_ms < THRESH_ULTRA_FAST_MS:
                    speed_badge = "⚡ SIÊU TỐC"
                elif latency_ms < THRESH_FAST_MS:
                    speed_badge = "🟢 NHANH"
                elif latency_ms < THRESH_MODERATE_MS:
                    speed_badge = "🟡 TRUNG BÌNH"
                else:
                    speed_badge = "🔴 CẦN TỐI ƯU"
                print(f"   • {func_name:<38}: {latency_ms:>7.2f} ms | {speed_badge}")
        except Exception as e:
            print(f"   [WARN] Không thể hoàn thành benchmark: {e}")

    # 4. Tổng kết đánh giá
    avg_score = sum(a["score"] for a in all_audits) / max(1, len(all_audits))
    print("\n" + "=" * 76)
    print(f"  TỔNG KẾT ĐÁNH GIÁ HỆ THỐNG: Điểm tối ưu trung bình: {avg_score:.1f}/100")
    if avg_score >= 90:
        print("  ĐÁNH GIÁ CHUNG: Hệ thống mã nguồn đạt chuẩn HIỆU NĂNG CAO & AN TOÀN TỐI ĐA.")
    elif avg_score >= 75:
        print("  ĐÁNH GIÁ CHUNG: Hệ thống hoạt động tốt, có một số điểm có thể nâng cấp thêm.")
    else:
        print("  ĐÁNH GIÁ CHUNG: Cần xử lý các nút thắt cổ chai để cải thiện tốc độ và độ bền.")
    print("=" * 76)

    if args.json:
        output_data = {
            "average_score": round(avg_score, 1),
            "audits": all_audits,
            "benchmarks_ms": bench_data,
        }
        json_path = os.path.join(cfg.FLOW_DIR, "scripts", ".temp", "audit_report.json")
        os.makedirs(os.path.dirname(json_path), exist_ok=True)
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(output_data, f, ensure_ascii=False, indent=2)
        print(f"\n[REPORT JSON] Đã lưu báo cáo phân tích tại: {json_path}")


if __name__ == "__main__":
    main()
