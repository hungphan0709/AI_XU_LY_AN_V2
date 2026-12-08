# -*- coding: utf-8 -*-
"""
verify_system.py - Bộ kiểm định toàn vẹn hệ thống (System Integrity Guard).
Chạy lệnh `python 01_Flow_Xu_Ly_Don/scripts/verify_system.py` sau mỗi lần tái cấu trúc
luồng, sửa biểu mẫu, sửa AGENTS.md hoặc cập nhật script để bảo đảm mọi thành phần
khớp nhau 100% và không phát sinh lỗi ngầm.
"""
import contextlib
import io
import json
import os
import py_compile
import re
import sys
from urllib.parse import unquote
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from core import paths_config as cfg
from core import docx_utils as du

du.ensure_utf8_stdout()
_ORIG_STDOUT = sys.stdout

ERRORS = []
WARNINGS = []


def ok(msg):
    print(f"  [PASS] {msg}")


def err(msg):
    ERRORS.append(msg)
    print(f"  [FAIL] {msg}", file=_ORIG_STDOUT)


def warn(msg):
    WARNINGS.append(msg)
    print(f"  [WARN] {msg}", file=_ORIG_STDOUT)


def check_1_agents_size():
    print("\n[1] Kiểm tra dung lượng .agents/AGENTS.md (chống cắt cụt ngữ cảnh)")
    if not os.path.exists(cfg.AGENTS_MD_PATH):
        err(f"Không tìm thấy {cfg.AGENTS_MD_PATH}")
        return
    size = os.path.getsize(cfg.AGENTS_MD_PATH)
    if size > 23000:
        err(f"AGENTS.md quá lớn ({size} bytes > 23.000 bytes) — có nguy cơ bị hệ thống cắt cụt!")
    else:
        ok(f"AGENTS.md gọn sạch: {size} bytes ({size/1024:.1f} KB < 22.5 KB)")


def check_2_markdown_links():
    print("\n[2] Kiểm tra 100% liên kết tương đối trong các file Markdown")
    md_files = []
    for top in [os.path.join(cfg.ROOT_DIR, "README.md"), cfg.AGENTS_MD_PATH]:
        if os.path.exists(top):
            md_files.append(top)
    for folder in [cfg.FLOW_DIR, cfg.OUTPUT_ROOT_DIR, cfg.LEGAL_DOCS_DIR, cfg.WORKFLOW_DOCS_DIR]:
        if not os.path.exists(folder):
            continue
        for root, dirs, files in os.walk(folder):
            dirs[:] = [d for d in dirs if not d.startswith(".")]
            for fn in files:
                if fn.endswith(".md"):
                    md_files.append(os.path.join(root, fn))

    broken = []
    link_re = re.compile(r"\[[^\]]+\]\(([^)#]+)(?:#[^)]+)?\)")
    for mf in md_files:
        mdir = os.path.dirname(mf)
        with open(mf, "r", encoding="utf-8") as f:
            txt = f.read()
        for m in link_re.finditer(txt):
            lnk = m.group(1).strip()
            if lnk.startswith(("http://", "https://", "mailto:", "file:")):
                continue
            target = os.path.normpath(os.path.join(mdir, unquote(lnk).strip("<>")))
            if not os.path.exists(target):
                broken.append(f"{os.path.relpath(mf, cfg.ROOT_DIR)} -> ({lnk})")

    if broken:
        for b in broken:
            err(f"Link hỏng: {b}")
    else:
        ok(f"Toàn bộ {len(md_files)} file Markdown có 0 link hỏng")


def check_3_stale_refs_and_hardcoded_paths():
    print("\n[3] Kiểm tra tên thư mục cũ & đường dẫn ổ đĩa cứng (Portable 3 máy)")
    stale_re = re.compile(
        r"\b(03_To_trinh|04_Don_khang_nghi|07_Tra_loi_don|05_van_ban_phap_ly|06_Quy_trinh"
        r"|05_Quy_trinh_Chuc_danh|01_Dan_su_va_Hop_dong|03_Hon_nhan_Gia_dinh_va_Thua_ke)\b"
        r"|01/2025/NQ-HĐTP[^\n]{0,20}14/02/2025"
    )
    drive_re = re.compile(r"[A-Za-z]:[\\/](AI_XU_LY_AN|Users|Documents|Desktop|OneDrive|Downloads)")

    scan_files = [
        os.path.join(cfg.ROOT_DIR, "README.md"),
        cfg.AGENTS_MD_PATH,
    ]
    os_tools_dir = os.path.join(cfg.ROOT_DIR, "00_Cong_cu_He_dieu_hanh")
    for folder in [os_tools_dir, cfg.FLOW_DIR, cfg.OUTPUT_ROOT_DIR, cfg.LEGAL_DOCS_DIR, cfg.WORKFLOW_DOCS_DIR]:
        if not os.path.exists(folder):
            continue
        for root, dirs, files in os.walk(folder):
            dirs[:] = [d for d in dirs if not d.startswith(".") and d != "__pycache__"]
            for fn in files:
                if os.path.splitext(fn)[1].lower() in (".md", ".py", ".json", ".svg", ".html", ".bat", ".sh", ".txt"):
                    scan_files.append(os.path.join(root, fn))

    stale_hits = []
    drive_hits = []
    self_path = os.path.abspath(__file__)
    for fp in scan_files:
        if not os.path.exists(fp) or os.path.abspath(fp) == self_path:
            continue
        with open(fp, "r", encoding="utf-8", errors="ignore") as f:
            for idx, line in enumerate(f, 1):
                if stale_re.search(line):
                    stale_hits.append(f"{os.path.relpath(fp, cfg.ROOT_DIR)}:{idx}")
                if drive_re.search(line):
                    drive_hits.append(f"{os.path.relpath(fp, cfg.ROOT_DIR)}:{idx}")

    if stale_hits:
        for h in stale_hits:
            err(f"Còn sót tên thư mục cũ tại {h}")
    else:
        ok("Không còn sót tên thư mục cũ nào")

    if drive_hits:
        for h in drive_hits:
            err(f"Còn đường dẫn ổ đĩa cứng tại {h}")
    else:
        ok("100% đường dẫn tương đối (0 ổ đĩa cứng)")


def check_4_python_scripts_and_fallbacks():
    print("\n[4] Kiểm tra cú pháp Python & chống hardcode tên người ký mặc định")
    py_files = []
    for root, dirs, files in os.walk(cfg.SCRIPTS_DIR):
        dirs[:] = sorted(d for d in dirs if not d.startswith(".") and d != "__pycache__")
        for fn in sorted(files):
            if fn.endswith(".py") and fn != "__init__.py":
                py_files.append(os.path.join(root, fn))
    compiled_ok = True
    for pf in py_files:
        try:
            py_compile.compile(pf, doraise=True)
        except py_compile.PyCompileError as e:
            err(f"Lỗi cú pháp Python tại {os.path.basename(pf)}: {e}")
            compiled_ok = False
    if compiled_ok:
        ok(f"Toàn bộ {len(py_files)} script Python biên dịch sạch (0 lỗi cú pháp)")

    hardcoded_names = ["Trần Hồng Hà", "Nguyễn Văn Tiến", "Đào Thị Minh Thủy", "Phan Thị Vân Hương", "Phan Hương Trà"]
    self_path = os.path.abspath(__file__)
    hc_hits = []
    for pf in py_files:
        if os.path.abspath(pf) == self_path:
            continue
        with open(pf, "r", encoding="utf-8") as f:
            for idx, line in enumerate(f, 1):
                for nm in hardcoded_names:
                    if nm in line:
                        hc_hits.append(f"{os.path.basename(pf)}:{idx} ('{nm}')")
    if hc_hits:
        for h in hc_hits:
            err(f"Còn hardcode tên người ký mặc định trong code: {h}")
    else:
        ok("Không hardcode tên Thẩm phán/Lãnh đạo/TKV làm mặc định trong script")


def check_5_templates_integrity():
    print("\n[5] Kiểm tra phôi Word (.docx): dung lượng, VML, cấu trúc DOM & chuẩn placeholder ASCII")
    from docx import Document
    from exporters import export_to_trinh
    from exporters import export_khang_nghi

    required = [
        ("base_to_trinh_tandtc.docx", 200, True),
        ("base_khang_nghi_tandtc.docx", 200, True),
        ("base_thong_bao_tld_tandtc.docx", 200, True),
        ("demo_phoi_to_trinh_truc_quan.docx", 200, True),
        ("demo_phoi_khang_nghi_truc_quan.docx", 200, True),
        ("demo_phoi_thong_bao_truc_quan.docx", 200, True),
    ]
    ascii_tag_re = re.compile(r"^\{\{[A-Z0-9_]+\}\}$")
    any_tag_re = re.compile(r"\{\{[^}]+\}\}")
    xml_strip_re = re.compile(r"<[^>]+>")
    tb_tags = set()
    local_errs = 0

    for fn, max_kb, check_vml in required:
        fp = os.path.join(cfg.TEMPLATES_DIR, fn)
        if not os.path.exists(fp):
            err(f"Thiếu phôi chuẩn bắt buộc: {fn}")
            local_errs += 1
            continue
        size_kb = os.path.getsize(fp) / 1024
        if size_kb > max_kb:
            warn(f"Phôi {fn} hơi nặng ({size_kb:.1f} KB > {max_kb} KB) — kiểm tra font nhúng")
        with zipfile.ZipFile(fp, "r") as z:
            xml = z.read("word/document.xml").decode("utf-8", errors="ignore")
            if check_vml and ("v:line" not in xml and "v:shape" not in xml and "Straight Connector" not in xml):
                err(f"Phôi {fn} thiếu đường kẻ VML gốc!")
                local_errs += 1
            plain = xml_strip_re.sub("", xml)
            tags = sorted(set(any_tag_re.findall(plain)))
            bad_tags = [t for t in tags if not ascii_tag_re.match(t)]
            if bad_tags:
                err(f"Phôi {fn} có placeholder chứa ký tự có dấu/không chuẩn ASCII: {bad_tags}")
                local_errs += 1
            if fn in ("base_thong_bao_tld_tandtc.docx", "demo_phoi_thong_bao_truc_quan.docx"):
                if "w:smartTag" in xml:
                    err(f"Phôi {fn} vẫn còn thẻ rác XML <w:smartTag>!")
                    local_errs += 1
                if "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" not in plain:
                    err(f"Phôi {fn} thiếu Quốc hiệu chuẩn 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'!")
                    local_errs += 1
            if fn == "demo_phoi_to_trinh_truc_quan.docx":
                required_tt_markers = (
                    "II. QUÁ TRÌNH GIẢI QUYẾT",
                    "III. ĐỀ NGHỊ CỦA ĐƯƠNG SỰ",
                    "IV. ĐỀ XUẤT GIẢI QUYẾT ĐƠN ĐỀ NGHỊ",
                    "{{CHUC_DANH_CAN_BO}}",
                )
                for marker in required_tt_markers:
                    if marker not in plain:
                        err(f"Phôi {fn} thiếu mục/tag chuẩn '{marker}'!")
                        local_errs += 1
                if "THẨM TRA VIÊN / THƯ KÝ VIÊN" in plain:
                    err(f"Phôi {fn} vẫn còn chuỗi hardcode cũ 'THẨM TRA VIÊN / THƯ KÝ VIÊN'!")
                    local_errs += 1
            if fn == "base_thong_bao_tld_tandtc.docx":
                tb_tags = set(tags)

    # Kiểm định bất biến cấu trúc DOM của 2 phôi XML gốc
    try:
        export_to_trinh.verify_template_dom(Document(cfg.BASE_TO_TRINH_TEMPLATE))
        export_khang_nghi.verify_template_dom(Document(cfg.BASE_KHANG_NGHI_TEMPLATE))
    except Exception as dom_err:
        err(f"Lỗi cấu trúc DOM phôi gốc: {dom_err}")
        local_errs += 1

    # Đối chiếu 1-1 placeholder của base_thong_bao_tld_tandtc.docx với export_dossier.py
    dossier_py = os.path.join(cfg.SCRIPTS_DIR, "export_dossier.py")
    with open(dossier_py, "r", encoding="utf-8") as f:
        dossier_src = f.read()
    missing_in_code = sorted(t for t in tb_tags if t not in dossier_src)
    if missing_in_code:
        err(f"export_dossier.py thiếu xử lý tag Thông báo: {missing_in_code}")
        local_errs += 1

    if local_errs == 0 and tb_tags:
        ok(
            f"Tất cả 6 phôi Word hợp lệ, VML & DOM nguyên vẹn, 100% tag ASCII & "
            f"{len(tb_tags)}/{len(tb_tags)} tag Thông báo khớp code"
        )


def check_6_case_registry_and_order():
    print("\n[6] Kiểm tra đồng bộ sổ ngày tạo (case_registry.json) & thứ tự 03_Ket_qua_Xu_ly/")
    if not os.path.exists(cfg.REGISTRY_PATH):
        err("Thiếu file 01_Flow_Xu_Ly_Don/case_registry.json")
        return
    with open(cfg.REGISTRY_PATH, "r", encoding="utf-8") as f:
        reg = json.load(f)

    dirs = sorted(
        d for d in os.listdir(cfg.OUTPUT_ROOT_DIR)
        if os.path.isdir(os.path.join(cfg.OUTPUT_ROOT_DIR, d))
        and "Mau_Template_Demo" not in d
        and not d.startswith(".__")
    )
    local_errs = 0
    dates_in_display_order = []
    case_folder_re = re.compile(r"^(\d+)_(?:DONE_)?(.+)$", re.IGNORECASE)
    for idx, d in enumerate(dirs, 1):
        m = case_folder_re.match(d)
        if not m:
            err(f"Thư mục '{d}' không theo định dạng '<Số>_[DONE_]Vu_<Ten_ho_so>'")
            local_errs += 1
            continue
        num, base = int(m.group(1)), m.group(2)
        if num != idx:
            warn(f"Số thứ tự thư mục '{d}' chưa liên tục (kỳ vọng {idx:02d}_)")
        if base not in reg:
            err(f"Thư mục '{d}' chưa có mốc ngày tạo trong case_registry.json")
            local_errs += 1
        else:
            dates_in_display_order.append((d, reg[base]))

    for i in range(len(dates_in_display_order) - 1):
        d1, t1 = dates_in_display_order[i]
        d2, t2 = dates_in_display_order[i + 1]
        if t1 < t2:
            err(f"Sai thứ tự ngày tạo: '{d1}' ({t1}) đứng trên '{d2}' ({t2})")
            local_errs += 1

    if local_errs == 0:
        ok(f"Toàn bộ {len(dirs)} thư mục vụ án khớp case_registry.json và xếp đúng ngày tạo mới nhất ở trên cùng")


def check_7_dry_run_smoke_tests():
    print("\n[7] Kiểm thử tự động end-to-end (Dry-run, tương thích chéo Schema & bảo toàn định dạng)")
    from docx import Document
    from exporters import export_to_trinh
    from exporters import export_khang_nghi
    from exporters import export_6step_report
    import export_dossier
    from core import payload_schema as ps
    from tools import sync_legal_knowledge as slk

    demo_tt_path = os.path.join(cfg.DEMO_DIR, "demo_payload.json")
    demo_kn_path = os.path.join(cfg.DEMO_DIR, "demo_khang_nghi_payload.json")
    local_errs = 0

    with open(demo_tt_path, "r", encoding="utf-8") as f:
        tt_data = json.load(f)
    with open(demo_kn_path, "r", encoding="utf-8") as f:
        kn_data = json.load(f)

    sink = io.StringIO()
    with contextlib.redirect_stdout(sink):
        # 7.1 Tờ trình (Toàn diện + Rút gọn TB 383/679)
        try:
            export_to_trinh.build_to_trinh(tt_data, "_smoke_tt.docx", dry_run=True)
            tt_rg = json.loads(json.dumps(tt_data))
            tt_rg["metadata"]["che_do_rut_gon"] = True
            export_to_trinh.build_to_trinh(tt_rg, "_smoke_tt_rg.docx", dry_run=True)
        except Exception as e:
            err(f"Smoke test Tờ trình thất bại: {e}")
            local_errs += 1

        # 7.2 Quyết định Kháng nghị với demo_khang_nghi_payload.json
        try:
            export_khang_nghi.build_khang_nghi(kn_data, "_smoke_kn.docx", dry_run=True)
        except Exception as e:
            err(f"Smoke test Kháng nghị thất bại: {e}")
            local_errs += 1

        # 7.3 Tương thích chéo Schema 2 chiều (chống lỗi dai_dien dict/list & mo_ta/ho_ten)
        try:
            export_khang_nghi.build_khang_nghi(tt_data, "_smoke_cross_kn.docx", dry_run=True, allow_draft=True)
            export_to_trinh.build_to_trinh(kn_data, "_smoke_cross_tt.docx", dry_run=True, allow_draft=True)
        except Exception as e:
            err(f"Smoke test tương thích chéo Schema thất bại: {e}")
            local_errs += 1

        # 7.4 Thông báo giải quyết đơn + xác minh Zero Hallucination (chặn thiếu nguoi_de_nghi & chặn thiếu lập luận cụ thể)
        tb_ok_data = json.loads(json.dumps(tt_data))
        tb_ok_data["noi_dung_thong_bao"] = [
            "Tòa án nhân dân tối cao nhận được đơn của ông Lê Điền Phi đề nghị xem xét theo thủ tục giám đốc thẩm đối với Bản án dân sự phúc thẩm số 233/2024/DS-PT ngày 25/3/2024 của Tòa án nhân dân tỉnh Bến Tre.",
            "Nội dung tranh chấp liên quan đến thửa đất số 110, tờ bản đồ số 15 tại huyện Mỏ Cày Nam, tỉnh Bến Tre.\nQuá trình giải quyết vụ án đã được Tòa án hai cấp thu thập đầy đủ chứng cứ.",
            "Tòa án cấp sơ thẩm và phúc thẩm đã đánh giá đầy đủ chứng cứ theo quy định của pháp luật; lý do trong đơn không có căn cứ chấp nhận.",
            "Vì vậy, không có căn cứ kháng nghị theo thủ tục giám đốc thẩm đối với Bản án dân sự phúc thẩm nêu trên.\nTòa án nhân dân tối cao thông báo để ông được biết.",
        ]
        try:
            export_dossier.build_thong_bao(tb_ok_data, "_smoke_tb.docx", dry_run=True)
            if export_dossier._format_don_vi_short("VỤ GIÁM ĐỐC KIỂM TRA II") != "Vụ GĐKT II":
                err("Lỗi chuẩn hóa tên đơn vị ngắn trong build_thong_bao!")
                local_errs += 1
        except Exception as e:
            err(f"Smoke test Thông báo thất bại: {e}")
            local_errs += 1

        # Phải CHẶN khi thiếu noi_dung_thong_bao (cấm tự điền văn mẫu chung chung)
        try:
            export_dossier.build_thong_bao(tt_data, "_smoke_tb_no_body.docx", dry_run=True)
            err("Lỗi Zero Hallucination: Thông báo không chặn khi thiếu noi_dung_thong_bao!")
            local_errs += 1
        except ValueError:
            pass  # Kỳ vọng phải chặn đúng!

        no_sender = json.loads(json.dumps(tb_ok_data))
        no_sender["duong_su"].pop("nguoi_de_nghi", None)
        try:
            export_dossier.build_thong_bao(no_sender, "_smoke_tb_fail.docx", dry_run=True)
            err("Lỗi Zero Hallucination: Thông báo không chặn khi thiếu nguoi_de_nghi!")
            local_errs += 1
        except ValueError:
            pass  # Kỳ vọng phải chặn đúng!

        # 7.4b Kiểm thử đồng bộ chức danh Thẩm tra viên (- TTV: & Thẩm tra viên đề xuất) & xuất ĐA PHƯƠNG ÁN (3 phương án A/B/C)
        try:
            tt_ttv = json.loads(json.dumps(tt_data))
            tt_ttv["metadata"]["chuc_danh_ky_tkv"] = "Thẩm tra viên"
            tt_ttv["muc_4_de_xuat"]["nhan_dinh_chung"] = "Nhận định tổng quát 4 trụ cột theo hồ sơ vụ án."
            tt_ttv["muc_4_de_xuat"]["cac_muc_phan_tich"] = [
                {"tieu_de": "Đánh giá về nội dung giao dịch:", "doan_van": ["Tòa án hai cấp áp dụng chưa đúng Điều 133 BLDS 2015."]}
            ]
            export_to_trinh.build_to_trinh(tt_ttv, "_smoke_tt_ttv.docx", dry_run=True)

            multi_data = json.loads(json.dumps(tb_ok_data))
            multi_data["phuong_an_list"] = [
                {
                    "ma": "A",
                    "ten": "Khang_nghi_Huy_ST_PT",
                    "loai": "khang_nghi",
                    "mo_ta": "Kháng nghị hủy BA PT và BA ST",
                    "ky_duyet": {"chuc_danh_lines": ["KT. CHÁNH ÁN", "PHÓ CHÁNH ÁN"], "ho_ten_nguoi_ky": "Lãnh đạo TANDTC"},
                    "xet_thay": ["[1]. Tòa án hai cấp chưa áp dụng đúng khoản 2 Điều 133 BLDS 2015."],
                    "quyet_dinh": [
                        "1. Kháng nghị Bản án dân sự phúc thẩm số 233/2024/DS-PT ngày 25/3/2024 của Tòa án nhân dân tỉnh Bến Tre.",
                        "2. Đề nghị Hội đồng Thẩm phán TANDTC xét xử giám đốc thẩm, hủy Bản án phúc thẩm và Bản án sơ thẩm.",
                    ],
                },
                {
                    "ma": "B",
                    "ten": "Tra_loi_don",
                    "loai": "tra_loi_don",
                    "mo_ta": "Không có căn cứ kháng nghị",
                    "noi_dung_thong_bao": tb_ok_data["noi_dung_thong_bao"],
                },
                {
                    "ma": "C",
                    "ten": "Rut_ho_so",
                    "loai": "trung_gian",
                    "mo_ta": "Đề xuất rút hồ sơ gốc",
                    "van_ban_trung_gian": {
                        "loai_van_ban": "de_xuat_rut_ho_so",
                        "kinh_gui": ["Lãnh đạo Vụ Giám đốc kiểm tra II"],
                        "noi_dung": ["Đề xuất rút toàn bộ hồ sơ vụ án để nghiên cứu."],
                        "nguoi_ky": "Cán bộ nghiên cứu",
                    },
                },
            ]
            norm_multi = ps.normalize_payload(multi_data)
            res_tt_only = export_dossier.export_multi_options(norm_multi, "_smoke_multi", "Test_Multi", only_to_trinh=True, dry_run=True)
            res_full = export_dossier.export_multi_options(norm_multi, "_smoke_multi", "Test_Multi", only_to_trinh=False, dry_run=True)
            if len(res_tt_only) != 3 or len(res_full) != 5:
                err(f"Smoke test đa phương án (3 phương án A/B/C) sai số lượng file kỳ vọng: only_tt={len(res_tt_only)}, full={len(res_full)}")
                local_errs += 1
        except Exception as e:
            err(f"Smoke test đồng bộ TTV / Đa phương án thất bại: {e}")
            local_errs += 1

        # 7.5 Báo cáo 6 bước từ JSON chuẩn hóa (kèm 4 trụ cột toàn diện, số học & phản biện ngược)
        try:
            tt_ext = json.loads(json.dumps(tt_data))
            tt_ext["bao_cao_6_buoc"] = {
                "buoc_2_tinh_trang_tha": ["Chưa thi hành án."],
                "buoc_3_van_de_cot_loi": ["Hiệu lực HĐCN ngày 19/5/2020 và người thứ ba ngay tình."],
                "buoc_4_danh_gia_toan_dien": {
                    "to_tung": ["Đủ tư cách tố tụng."],
                    "chung_cu": ["Đã có kết luận giám định."],
                    "noi_dung": ["Đánh giá lại Điều 133 BLDS 2015."],
                    "quyet_dinh_tha": ["Án phí tính lại theo mức bồi thường."],
                },
                "buoc_4_kiem_tra_so_hoc": {
                    "headers": ["Hạng mục", "Bản án tuyên", "Kiểm tra"],
                    "rows": [["Án phí DSST", "Theo giá ngạch", "Cần đối chiếu NQ 326/2016"]],
                },
                "buoc_5_phan_bien_nguoc": ["Kiểm tra ngưỡng vi phạm nghiêm trọng theo Điều 326 BLTTDS."],
            }
            md6 = ps.payload_to_6step_markdown(tt_ext)
            for marker in ("[TRẠNG THÁI HỒ SƠ ĐÃ KHÓA]", "4A. Đánh giá toàn diện", "Bảng kiểm số học", "Phản biện ngược"):
                if marker not in md6:
                    err(f"Báo cáo 6 bước thiếu mục bắt buộc: '{marker}'!")
                    local_errs += 1
            export_6step_report.build_doc_from_markdown(md6, "_smoke_6step.docx", dry_run=True)
        except Exception as e:
            err(f"Smoke test Báo cáo 6 bước thất bại: {e}")
            local_errs += 1

        # 7.5b Văn bản trung gian / Early Exit (--option trung_gian, gồm cả trường hợp yêu cầu bổ sung thiếu bản án)
        try:
            vbtg_data = json.loads(json.dumps(tt_data))
            vbtg_data["van_ban_trung_gian"] = {
                "loai_van_ban": "phieu_chuyen_don",
                "kinh_gui": ["Tòa án nhân dân tỉnh Bến Tre"],
                "noi_dung": ["Chuyển đơn theo thẩm quyền quy định tại Điều 4 NQ 01/2025/NQ-HĐTP."],
                "nguoi_ky": "Lãnh đạo Vụ",
            }
            export_dossier.build_van_ban_trung_gian(vbtg_data, "_smoke_vbtg.docx", dry_run=True)

            vbtg_bs = json.loads(json.dumps(tt_data))
            vbtg_bs["metadata"]["so_ba_pt"] = ""
            vbtg_bs["metadata"]["ngay_ba_pt"] = ""
            vbtg_bs["metadata"]["toa_an_pt"] = ""
            vbtg_bs["van_ban_trung_gian"] = {
                "loai_van_ban": "yeu_cau_bo_sung",
                "kinh_gui": ["Ông Lê Điền Phi"],
                "noi_dung": ["Đề nghị bổ sung bản sao Bản án sơ thẩm, phúc thẩm có hiệu lực pháp luật."],
                "nguoi_ky": "Lãnh đạo Vụ",
            }
            export_dossier.build_van_ban_trung_gian(vbtg_bs, "_smoke_vbtg_bs.docx", dry_run=True)
            md_bs = ps.payload_to_6step_markdown(vbtg_bs)
            if "[Chưa cung cấp bản án / quyết định]" not in md_bs or "Phúc thẩm số  ngày" in md_bs:
                err("Lỗi hiển thị fallback trạng thái khóa khi thiếu bản án (yeu_cau_bo_sung)!")
                local_errs += 1
        except Exception as e:
            err(f"Smoke test Văn bản trung gian (--option trung_gian) thất bại: {e}")
            local_errs += 1

    # 7.6 Kiểm thử thay tag bảo toàn định dạng nội dòng (kể cả khi tag bị Word tách nhiều run)
    try:
        test_doc = Document()
        p = test_doc.add_paragraph()
        r0 = p.add_run("Kính gửi: ")
        r0.bold = True
        r1 = p.add_run("{{NGUOI_")
        r1.bold = False
        r2 = p.add_run("GUI_DON}}")
        r2.bold = False
        du.replace_tags_preserve_format(p, {"{{NGUOI_GUI_DON}}": "Ông Nguyễn Văn A"})
        if p.text != "Kính gửi: Ông Nguyễn Văn A" or not p.runs[0].bold or p.runs[1].bold:
            err("Lỗi bảo toàn định dạng nội dòng khi thay thế tag trong docx_utils!")
            local_errs += 1
    except Exception as e:
        err(f"Smoke test replace_tags_preserve_format thất bại: {e}")
        local_errs += 1

    # 7.7 Kiểm thử phân loại vòng đời văn bản pháp lý trong sync_legal_knowledge.py
    s_nq = slk.determine_lifecycle_status("04_01/a.pdf", "Nghị quyết số 01-2003-NQ-HĐTP.pdf")
    s_ttds = slk.determine_lifecycle_status("04_01/b.pdf", "1. Bộ luật tố tụng dân sự 2014, sđbs 2025.pdf")
    s_ldd = slk.determine_lifecycle_status("04_01/c.docx", "12. Luật đất đai 2003.docx")
    s_al = slk.determine_lifecycle_status("04_04_An_le_TANDTC/_Ban_goc/An_le_01.pdf", "An_le_01.pdf")
    if "🔵" not in s_nq or "🟢" not in s_ttds or "🟡" not in s_ldd or "ÁN LỆ" not in s_al:
        err(f"Lỗi phân loại vòng đời văn bản pháp lý: NQ={s_nq} | TTDS={s_ttds} | LDD2003={s_ldd} | AL={s_al}")
        local_errs += 1

    # 7.8 Kiểm thử bổ sung: Bản án sơ thẩm có hiệu lực (không có PT), thẻ [CẦN SOẠN]/[CẦN KIỂM CHỨNG], fast_reader & visual filler
    try:
        import fast_reader
        import universal_visual_filler as uvf

        # a) Bản án sơ thẩm có hiệu lực luôn (không có so_ba_pt)
        st_only = json.loads(json.dumps(tt_data))
        st_only["metadata"]["so_ba_pt"] = ""
        st_only["metadata"]["ngay_ba_pt"] = ""
        st_only["metadata"]["toa_an_pt"] = ""
        st_only["metadata"]["loai_ban_an_pt"] = ""
        st_only["metadata"]["so_ba_st"] = "146/2023/DS-ST"
        st_only["metadata"]["ngay_ba_st"] = "05/10/2023"
        st_only["metadata"]["toa_an_st"] = "Tòa án nhân dân huyện Mỏ Cày Nam"
        norm_st = ps.normalize_payload(st_only)
        md_st = ps.payload_to_6step_markdown(st_only)
        sub_st = ps.format_ban_an_subtitle(norm_st["metadata"])
        if (
            norm_st["metadata"]["so_ba_pt"] != "146/2023/DS-ST"
            or "sơ thẩm" not in norm_st["metadata"]["loai_ban_an_pt"].lower()
            or "Phúc thẩm số 146/2023/DS-ST" in md_st
            or sub_st != "Bản án sơ thẩm số: 146/2023/DS-ST"
        ):
            err("Lỗi fallback bản án sơ thẩm có hiệu lực trong payload_schema!")
            local_errs += 1

        # b) Quét [CẦN SOẠN...] (chặn) và [CẦN KIỂM CHỨNG] (cảnh báo)
        _, unfilled_t = du.scan_unfilled_tokens("Đoạn 1 [CẦN SOẠN NỘI DUNG]")
        v_tags, v_cnt = du.scan_verify_markers("Ngày tuyên [CẦN KIỂM CHỨNG] và bút lục [CẦN KIỂM CHỨNG]")
        if not unfilled_t or v_cnt != 2 or not v_tags:
            err("Lỗi bộ quét thẻ [CẦN SOẠN...] / [CẦN KIỂM CHỨNG] trong docx_utils!")
            local_errs += 1

        # c) fast_reader đọc .docx & pipeline PDF scan thật (skip-blank, tách trang ngang, grid, rotate, enhance)
        docx_out = fast_reader.read_docx(cfg.BASE_TO_TRINH_TEMPLATE)
        if "TỜ TRÌNH" not in docx_out:
            err("Smoke test fast_reader.read_docx thất bại!")
            local_errs += 1

        import pymupdf
        import shutil
        scan_pdf_tmp = os.path.join(cfg.TEMP_DIR, "_smoke_scan.pdf")
        scan_out_dir = os.path.join(cfg.TEMP_DIR, "_smoke_scan_imgs")
        try:
            os.makedirs(cfg.TEMP_DIR, exist_ok=True)
            sdoc = pymupdf.open()
            p1 = sdoc.new_page(width=595, height=842)
            p1.draw_rect(pymupdf.Rect(60, 60, 520, 760), color=(0, 0, 0), width=3)
            sdoc.new_page(width=595, height=842)  # Trang 2 trắng hoàn toàn
            p3 = sdoc.new_page(width=1190, height=842)  # Trang 3 A3 ngang
            p3.draw_rect(pymupdf.Rect(80, 80, 1100, 760), color=(0.8, 0, 0), width=3)
            p4 = sdoc.new_page(width=595, height=842)
            p4.draw_rect(pymupdf.Rect(60, 60, 520, 760), color=(0, 0, 0.8), width=3)
            sdoc.save(scan_pdf_tmp)
            sdoc.close()

            res_stitch = fast_reader.read_pdf(
                scan_pdf_tmp, render_images=True, stitch=2, skip_blank=True,
                out_dir=scan_out_dir, force=True,
            )
            if "Bỏ qua trang trắng: 1 trang (trang 2)" not in res_stitch or "3 file ảnh tối ưu" not in res_stitch:
                err(f"Lỗi skip_blank/split_landscape trong fast_reader.read_pdf:\n{res_stitch}")
                local_errs += 1

            res_grid = fast_reader.read_pdf(
                scan_pdf_tmp, grid="2x2", skip_blank=True, out_dir=scan_out_dir, force=True,
            )
            if "1 file ảnh tối ưu" not in res_grid or "Lưới 2x2" not in res_grid:
                err(f"Lỗi chế độ lưới --grid trong fast_reader.read_pdf:\n{res_grid}")
                local_errs += 1

            res_rot = fast_reader.read_pdf(
                scan_pdf_tmp, pages_str="1", render_images=True, stitch=1,
                rotate=90, enhance=True, out_dir=scan_out_dir, force=True,
            )
            rot_files = [fn for fn in os.listdir(scan_out_dir) if "rot90_enh" in fn]
            if "Xoay 90°" not in res_rot or not rot_files:
                err(f"Lỗi --rotate / --enhance trong fast_reader.read_pdf:\n{res_rot}")
                local_errs += 1
            else:
                rpix = pymupdf.Pixmap(os.path.join(scan_out_dir, rot_files[0]))
                if rpix.width <= rpix.height:
                    err(f"Ảnh sau rotate=90 chưa xoay sang khổ ngang ({rpix.width}x{rpix.height})!")
                    local_errs += 1
        finally:
            if os.path.exists(scan_pdf_tmp):
                os.remove(scan_pdf_tmp)
            if os.path.exists(scan_out_dir):
                shutil.rmtree(scan_out_dir, ignore_errors=True)

        # d) universal_visual_filler dry-run với allow_draft=True + tách đoạn nhiều dòng
        with contextlib.redirect_stdout(sink):
            uvf.fill_template(
                os.path.join(cfg.TEMPLATES_DIR, "demo_phoi_thong_bao_truc_quan.docx"),
                {"{{NGUOI_GUI_DON}}": "Ông Nguyễn Văn A"},
                "_smoke_uvf.docx",
                dry_run=True,
                allow_draft=True,
            )
        multi_doc = Document()
        mp = multi_doc.add_paragraph("{{BODY_MULTI}}")
        mp.runs[0].bold = True
        du.expand_multiline_tags_in_doc(multi_doc, {"{{BODY_MULTI}}": "Dòng 1\nDòng 2"})
        if [p.text for p in multi_doc.paragraphs] != ["Dòng 1", "Dòng 2"] or any("\n" in p.text for p in multi_doc.paragraphs):
            err("Lỗi tách đoạn nhiều dòng trong docx_utils.expand_multiline_tags_in_doc!")
            local_errs += 1

        # e) Bảo vệ không xóa file gốc ngoài .temp/ & không xóa snapshots/
        if (
            export_dossier.is_safe_temp_payload(demo_tt_path)
            or export_dossier.is_safe_temp_payload(os.path.join(cfg.SNAPSHOTS_DIR, "test.json"))
            or not export_dossier.is_safe_temp_payload(os.path.join(cfg.TEMP_DIR, "payload_test.json"))
        ):
            err("Lỗi bảo vệ phạm vi xóa payload tạm (is_safe_temp_payload) trong export_dossier!")
            local_errs += 1

        # f) Vụ án chỉ có sơ thẩm (is_st_only): không sinh đề mục PT rỗng & không lặp Tòa trong Nơi nhận Thông báo
        if "2. Tòa án cấp phúc thẩm" in md_st:
            err("Lỗi payload_to_6step_markdown: vẫn sinh đề mục phúc thẩm khi is_st_only=True!")
            local_errs += 1
        st_tt_tmp = os.path.join(cfg.TEMP_DIR, "_smoke_st_tt.docx")
        st_tb_tmp = os.path.join(cfg.TEMP_DIR, "_smoke_st_tb.docx")
        try:
            st_tb_data = json.loads(json.dumps(st_only))
            st_tb_data["noi_dung_thong_bao"] = tb_ok_data["noi_dung_thong_bao"]
            with contextlib.redirect_stdout(sink):
                export_to_trinh.build_to_trinh(st_only, st_tt_tmp)
                export_dossier.build_thong_bao(st_tb_data, st_tb_tmp)
            st_tt_txt = du.collect_all_text(Document(st_tt_tmp))
            st_tb_txt = du.collect_all_text(Document(st_tb_tmp))
            if "2. Tòa án cấp phúc thẩm tuyên xử:" in st_tt_txt:
                err("Lỗi build_to_trinh: vẫn in tiêu đề phúc thẩm rỗng khi is_st_only=True!")
                local_errs += 1
            if st_tb_txt.count("Tòa án nhân dân huyện Mỏ Cày Nam") > 1:
                err("Lỗi build_thong_bao: lặp tên Tòa án sơ thẩm 2 lần trong Nơi nhận khi is_st_only=True!")
                local_errs += 1
        finally:
            for tmp_f in (st_tt_tmp, st_tb_tmp):
                if os.path.exists(tmp_f):
                    os.remove(tmp_f)

        # g) build_khang_nghi_payload: bỏ gạch đầu dòng '- ' & không đổ trùng alias noi_dung_khang_nghi
        kn_alias = json.loads(json.dumps(tt_data))
        kn_alias["muc_4_de_xuat"] = {
            "noi_dung_khang_nghi": ["- Đối với hợp đồng ngày 19/5/2020: vi phạm Điều 133 BLDS."],
            "de_xuat_chot": "Kháng nghị giám đốc thẩm hủy Bản án phúc thẩm.",
        }
        kn_built = ps.build_khang_nghi_payload(ps.normalize_payload(kn_alias))
        if kn_built["xet_thay"][0].startswith("[1]. -") or "[1]. Đối với" not in kn_built["xet_thay"][0]:
            err(f"Lỗi build_khang_nghi_payload chuẩn hóa gạch đầu dòng: {kn_built['xet_thay'][0]}")
            local_errs += 1
        if any("vi phạm Điều 133" in q for q in kn_built["quyet_dinh"]):
            err("Lỗi build_khang_nghi_payload: đổ trùng alias noi_dung_khang_nghi sang phần QUYẾT ĐỊNH!")
            local_errs += 1

        # h) Luật lịch sử năm 2010 / 2014 vs Luật HNGĐ 2014 hiện hành
        s_nhao_2014 = slk.determine_lifecycle_status("04_01/d.docx", "Luật Nhà ở 2014.docx")
        s_hngd_2014 = slk.determine_lifecycle_status("04_01/e.docx", "16. Luật HNGĐ 2014.docx")
        if "🟡" not in s_nhao_2014 or "🟢" not in s_hngd_2014:
            err(f"Lỗi phân loại vòng đời năm 2014: NhaO2014={s_nhao_2014} | HNGD2014={s_hngd_2014}")
            local_errs += 1

        # i) Hỗ trợ nhãn DONE_ trên thư mục kết quả vụ án
        if (
            export_dossier._strip_num_prefix("01_DONE_Vu_Test") != "Vu_Test"
            or export_dossier.FOLDER_ENTRY_RE.match("01_DONE_Vu_Test").groups() != ("01", "DONE_", "Vu_Test")
        ):
            err("Lỗi nhận diện tiền tố DONE_ trong export_dossier!")
            local_errs += 1
    except Exception as e:
        err(f"Smoke test bổ sung (ST-only / markers / fast_reader / visual_filler) thất bại: {e}")
        local_errs += 1

    if local_errs == 0:
        ok("Toàn bộ bài kiểm thử tự động (Dry-run, Đa phương án A/B/C, ST-only, Zero Hallucination, fast_reader, visual_filler, bảo toàn run, vòng đời luật) PASS 100%")


def check_8_semantic_and_linkage_integrity():
    print("\n[8] Kiểm định liên kết nội dung, thuật ngữ & cầu nối hệ thống (verify_linkages.py)")
    from tools import verify_linkages as vl
    vl.ERRORS.clear()
    vl.WARNINGS.clear()
    sink = io.StringIO()
    with contextlib.redirect_stdout(sink):
        vl.check_1_architectural_partitions()
        vl.check_2_judicial_canon_and_terminology()
        vl.check_3_claim_groups_and_review_pillars()
        vl.check_4_workflow_and_checkpoint_chain()
        vl.check_5_regulatory_and_cẩm_nang_bridges()
        vl.check_6_template_schema_and_placeholder_parity()
        vl.check_7_visual_vs_base_template_parity()
    if vl.ERRORS:
        for e in vl.ERRORS:
            err(f"Lỗi liên kết: {e}")
    else:
        ok("Toàn bộ 7 hạng mục liên kết nội dung, thuật ngữ và cầu nối hệ thống ĐẠT 100%")


def main():
    print("=" * 68)
    print("  KIỂM ĐỊNH TOÀN VẸN HỆ THỐNG XỬ LÝ ÁN TANDTC (SYSTEM VERIFIER)")
    print("=" * 68)
    check_1_agents_size()
    check_2_markdown_links()
    check_3_stale_refs_and_hardcoded_paths()
    check_4_python_scripts_and_fallbacks()
    check_5_templates_integrity()
    check_6_case_registry_and_order()
    check_7_dry_run_smoke_tests()
    check_8_semantic_and_linkage_integrity()

    print("\n" + "=" * 68)
    if ERRORS:
        print(f"[THẤT BẠI] Phát hiện {len(ERRORS)} lỗi nghiêm trọng, {len(WARNINGS)} cảnh báo.")
        sys.exit(1)
    else:
        print(f"[ĐẠT CHUẨN 100%] 0 lỗi nghiêm trọng, {len(WARNINGS)} cảnh báo.")
        sys.exit(0)


if __name__ == "__main__":
    main()
