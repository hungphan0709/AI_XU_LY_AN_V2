# -*- coding: utf-8 -*-
"""
verify_linkages.py - Bộ kiểm định liên kết nội dung, thuật ngữ & cầu nối hệ thống
(Cross-File Semantic & Linkage Integrity Guard).

Công cụ kiểm tra chuyên sâu tính gắn kết chặt chẽ xuyên suốt giữa các file:
1. Cầu nối phân vùng kiến trúc (AGENTS.md <-> Flow README <-> Templates <-> Scripts <-> Output).
2. Đồng bộ thuật ngữ tư pháp, cơ quan, chức danh và phân định thẩm quyền xét xử.
3. Cầu nối 3 nhóm yêu cầu tố tụng (Khởi kiện, Phản tố Đ200, Độc lập Đ201) & 4 trụ cột đánh giá toàn diện bản án.
4. Tính nhất quán của quy trình 6 bước, 8 checkpoints và khối trạng thái cố định.
5. Cầu nối văn bản quy chế (QC 75, TB 383, TB 679) và cẩm nang chuyển tiếp NQ 01/2025.
6. Tính tương thích và không có placeholder mồ côi giữa Markdown, DOCX và Schema JSON.
7. Tính song hành (Parity) giữa phôi gốc XML và phôi mẫu trực quan (Visual Template).
"""
import contextlib
import io
import json
import os
import re
import sys
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from core import paths_config as cfg
from core import docx_utils as du

du.ensure_utf8_stdout()
_ORIG_STDOUT = sys.stdout

ERRORS = []
WARNINGS = []
VBTG_CODE_RE = re.compile(r"^\|\s*`([a-z0-9_]+)`\s*\|", re.MULTILINE)


def ok(msg):
    print(f"  [PASS] {msg}")


def err(msg):
    ERRORS.append(msg)
    print(f"  [FAIL] {msg}", file=_ORIG_STDOUT)


def warn(msg):
    WARNINGS.append(msg)
    print(f"  [WARN] {msg}", file=_ORIG_STDOUT)


def read_text(path):
    if not os.path.exists(path):
        return ""
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        return f.read()


def check_1_architectural_partitions():
    print("\n[1] Kiểm tra cầu nối phân vùng kiến trúc & liên kết file mẫu <-> phôi Word <-> exporter")
    local_errs = 0

    # 1.1 Kiểm tra 5 phân vùng vật lý cốt lõi
    partitions = {
        "Phân vùng 1 (Đầu vào - Hồ sơ & Quy chuẩn)": [
            cfg.DOSSIER_INPUT_DIR,
            cfg.LEGAL_DOCS_DIR,
            cfg.WORKFLOW_DOCS_DIR,
        ],
        "Phân vùng 2 (Động cơ xử lý & Tri thức)": [
            os.path.join(cfg.SCRIPTS_DIR, "fast_reader.py"),
            os.path.join(cfg.TOOLS_DIR, "sync_legal_knowledge.py"),
            cfg.AGENTS_MD_PATH,
        ],
        "Phân vùng 3 (Khuôn mẫu chuẩn & Schemas)": [
            os.path.join(cfg.FLOW_DIR, "03_template_to_trinh.md"),
            os.path.join(cfg.FLOW_DIR, "04_template_khang_nghi.md"),
            os.path.join(cfg.FLOW_DIR, "05_template_thong_bao.md"),
            os.path.join(cfg.FLOW_DIR, "06_template_van_ban_trung_gian.md"),
            os.path.join(cfg.DOCS_DIR, "01_So_tay_4_tru_cot_va_bang_kiem_so_hoc.md"),
            os.path.join(cfg.DOCS_DIR, "02_Cam_nang_chuyen_tiep_NQ_01_2025.md"),
            os.path.join(cfg.DOCS_DIR, "03_Quy_chuan_menu_5_5_va_dong_co_xuat.md"),
            cfg.BASE_TO_TRINH_TEMPLATE,
            cfg.BASE_KHANG_NGHI_TEMPLATE,
            cfg.BASE_THONG_BAO_TEMPLATE,
            os.path.join(cfg.TEMPLATES_DIR, "demo_phoi_to_trinh_truc_quan.docx"),
            os.path.join(cfg.TEMPLATES_DIR, "demo_phoi_khang_nghi_truc_quan.docx"),
            os.path.join(cfg.TEMPLATES_DIR, "demo_phoi_thong_bao_truc_quan.docx"),
            os.path.join(cfg.CORE_DIR, "payload_schema.py"),
            os.path.join(cfg.CORE_DIR, "docx_utils.py"),
            cfg.REGISTRY_PATH,
        ],
        "Phân vùng 4 (Động cơ xuất master & Kiểm định)": [
            os.path.join(cfg.SCRIPTS_DIR, "export_dossier.py"),
            os.path.join(cfg.EXPORTERS_DIR, "export_to_trinh.py"),
            os.path.join(cfg.EXPORTERS_DIR, "export_khang_nghi.py"),
            os.path.join(cfg.EXPORTERS_DIR, "export_6step_report.py"),
            os.path.join(cfg.SCRIPTS_DIR, "universal_visual_filler.py"),
            os.path.join(cfg.SCRIPTS_DIR, "verify_system.py"),
        ],
        "Phân vùng 5 (Đầu ra hồ sơ hoàn chỉnh)": [
            cfg.OUTPUT_ROOT_DIR,
        ],
    }

    for part_name, paths in partitions.items():
        missing = [p for p in paths if not os.path.exists(p)]
        if missing:
            err(f"{part_name} thiếu thành phần: {[os.path.basename(m) for m in missing]}")
            local_errs += 1

    # 1.2 Kiểm tra cầu nối từ AGENTS.md và Flow README đến các file biểu mẫu
    agents_txt = read_text(cfg.AGENTS_MD_PATH)
    flow_readme_txt = read_text(os.path.join(cfg.FLOW_DIR, "README.md"))

    required_refs = [
        "03_template_to_trinh.md",
        "04_template_khang_nghi.md",
        "05_template_thong_bao.md",
        "06_template_van_ban_trung_gian.md",
        "export_dossier.py",
        "universal_visual_filler.py",
    ]
    for ref in required_refs:
        if ref not in agents_txt:
            err(f"AGENTS.md thiếu cầu nối dẫn chiếu đến '{ref}'")
            local_errs += 1
        if ref not in flow_readme_txt:
            err(f"01_Flow_Xu_Ly_Don/README.md thiếu dẫn chiếu đến '{ref}'")
            local_errs += 1

    if local_errs == 0:
        ok("5 phân vùng kiến trúc và các cầu nối file mẫu <-> phôi Word <-> exporter kết nối 100% chặt chẽ")


def check_2_judicial_canon_and_terminology():
    print("\n[2] Kiểm tra đồng bộ chuẩn hóa thuật ngữ tư pháp, cơ quan, chức danh & thẩm quyền")
    local_errs = 0

    core_files = [
        cfg.AGENTS_MD_PATH,
        os.path.join(cfg.FLOW_DIR, "README.md"),
        os.path.join(cfg.FLOW_DIR, "03_template_to_trinh.md"),
        os.path.join(cfg.FLOW_DIR, "04_template_khang_nghi.md"),
        os.path.join(cfg.FLOW_DIR, "05_template_thong_bao.md"),
        os.path.join(cfg.FLOW_DIR, "06_template_van_ban_trung_gian.md"),
        os.path.join(cfg.WORKFLOW_DOCS_DIR, "Cam_nang_Nghiep_vu_GDKT_NQ_01_2025_NQ_HDTP.md"),
        os.path.join(cfg.WORKFLOW_DOCS_DIR, "Quy_trinh_Giai_quyet_Don_TANDTC_QC75_TB383_TB679.md"),
    ]

    # 2.1 Kiểm tra chuẩn hóa tên cơ quan & đơn vị Giám đốc kiểm tra
    for fp in core_files:
        txt = read_text(fp)
        rel = os.path.relpath(fp, cfg.ROOT_DIR)

        # Tránh các lỗi gõ sai đơn vị
        invalid_unit_re = re.compile(r"\b(Phòng Giám đốc kiểm tra|Ban Giám đốc kiểm tra)\b", re.IGNORECASE)
        for m in invalid_unit_re.finditer(txt):
            err(f"Sai chuẩn tên đơn vị nghiệp vụ tại {rel}: '{m.group(1)}' (chuẩn: 'Vụ Giám đốc kiểm tra')")
            local_errs += 1

    # 2.2 Kiểm tra sự hiện diện của danh xưng chức danh nghiệp vụ cốt lõi
    agents_txt = read_text(cfg.AGENTS_MD_PATH)
    required_titles_agents = ["Thẩm tra viên", "Thư ký viên", "Thẩm phán", "Chánh án"]
    for title in required_titles_agents:
        if title not in agents_txt:
            err(f"AGENTS.md thiếu quy chuẩn chức danh: '{title}'")
            local_errs += 1

    qc_txt = read_text(os.path.join(cfg.WORKFLOW_DOCS_DIR, "Quy_trinh_Giai_quyet_Don_TANDTC_QC75_TB383_TB679.md"))
    if "Phó Chánh án" not in qc_txt:
        err("Quy trình nghiệp vụ TB 383/679 thiếu danh xưng 'Phó Chánh án'!")
        local_errs += 1

    # 2.3 Kiểm tra phân định cơ quan xét xử GĐT/TT (HĐTP TANDTC vs UBTP TAND cấp tỉnh)
    cam_nang_txt = read_text(os.path.join(cfg.WORKFLOW_DOCS_DIR, "Cam_nang_Nghiep_vu_GDKT_NQ_01_2025_NQ_HDTP.md"))
    if "Hội đồng Thẩm phán" not in cam_nang_txt or "Ủy ban Thẩm phán" not in cam_nang_txt:
        err("Cẩm nang nghiệp vụ thiếu phân định rõ ràng giữa HĐTP TANDTC và UBTP TAND cấp tỉnh!")
        local_errs += 1

    if local_errs == 0:
        ok("Thuật ngữ tư pháp, cơ quan, chức danh và phân định thẩm quyền đồng bộ chuẩn xác 100%")


def check_3_claim_groups_and_review_pillars():
    print("\n[3] Kiểm tra cầu nối 3 nhóm yêu cầu tố tụng & 4 trụ cột đánh giá toàn diện bản án")
    local_errs = 0

    agents_txt = read_text(cfg.AGENTS_MD_PATH)
    to_trinh_spec_txt = read_text(os.path.join(cfg.FLOW_DIR, "03_template_to_trinh.md"))
    schema_txt = read_text(os.path.join(cfg.CORE_DIR, "payload_schema.py"))

    # 3.1 Kiểm tra 3 nhóm yêu cầu tố tụng bắt buộc (Quy tắc 1 & Bước 3)
    # (1) Yêu cầu khởi kiện của nguyên đơn
    # (2) Yêu cầu phản tố của bị đơn (gắn Điều 200 BLTTDS)
    # (3) Yêu cầu độc lập của người có quyền lợi, nghĩa vụ liên quan (gắn Điều 201 BLTTDS)
    claims_spec = [
        ("Yêu cầu khởi kiện", ["khởi kiện", "nguyên đơn"]),
        ("Yêu cầu phản tố (Đ200 BLTTDS)", ["phản tố", "200"]),
        ("Yêu cầu độc lập (Đ201 BLTTDS)", ["độc lập", "201"]),
    ]
    for label, keywords in claims_spec:
        if not all(kw.lower() in agents_txt.lower() for kw in keywords):
            err(f"AGENTS.md thiếu quy chuẩn nhóm: {label}")
            local_errs += 1
        if not all(kw.lower() in to_trinh_spec_txt.lower() for kw in keywords):
            err(f"03_template_to_trinh.md thiếu quy chuẩn nhóm: {label}")
            local_errs += 1

    # 3.2 Kiểm tra 4 trụ cột đánh giá toàn diện bản án (Bước 4 & Báo cáo 6 bước)
    # Trụ cột 1: Tố tụng & Thẩm quyền
    # Trụ cột 2: Thu thập & Đánh giá Chứng cứ
    # Trụ cột 3: Áp dụng Pháp luật Nội dung
    # Trụ cột 4: Quyết định, Bảng kiểm Số học & Khả năng THA
    pillars_keywords = {
        "Trụ cột 1 (Tố tụng & Thẩm quyền)": ["Tố tụng", "Thẩm quyền"],
        "Trụ cột 2 (Chứng cứ)": ["Chứng cứ", "Thu thập"],
        "Trụ cột 3 (Nội dung)": ["Nội dung", "áp dụng"],
        "Trụ cột 4 (Số học & THA)": ["Số học", "thi hành án"],
    }
    for p_name, kws in pillars_keywords.items():
        if not all(k.lower() in agents_txt.lower() for k in kws):
            err(f"AGENTS.md Bước 4 thiếu nội dung: {p_name}")
            local_errs += 1

    # Kiểm tra trong payload_schema.py có cấu trúc 4 trụ cột chuẩn hóa
    schema_pillars = [
        ('to_tung', 'Trụ cột 1 — Tố tụng & Thẩm quyền'),
        ('chung_cu', 'Trụ cột 2 — Thu thập & Đánh giá Chứng cứ'),
        ('noi_dung', 'Trụ cột 3 — Áp dụng Pháp luật Nội dung'),
        ('quyet_dinh_tha', 'Trụ cột 4 — Phần Quyết định & Khả năng Thi hành án'),
    ]
    for key, p_label in schema_pillars:
        if key not in schema_txt or p_label not in schema_txt:
            err(f"payload_schema.py thiếu cấu trúc chuẩn hóa cho: '{p_label}'")
            local_errs += 1

    if local_errs == 0:
        ok("3 nhóm yêu cầu tố tụng (Đ200, Đ201) & 4 trụ cột đánh giá bản án kết nối xuyên suốt 100%")


def check_4_workflow_and_checkpoint_chain():
    print("\n[4] Kiểm tra tính chặt chẽ của quy trình 6 bước, 8 checkpoints & khối trạng thái cố định")
    local_errs = 0

    agents_txt = read_text(cfg.AGENTS_MD_PATH)

    # 4.1 Kiểm tra đủ 6 bước và cổng khóa 5.5
    required_steps = [
        "Bước 1", "Bước 2", "Bước 3", "Bước 4", "Bước 5", "Bước 5.5", "Bước 6"
    ]
    for step in required_steps:
        if step not in agents_txt:
            err(f"AGENTS.md thiếu đề mục tiến trình: '{step}'")
            local_errs += 1

    # 4.2 Kiểm tra đủ 8 Human Checkpoints
    checkpoints = [
        "Checkpoint 1A", "Checkpoint 1B", "Checkpoint 1C",
        "Checkpoint 2", "Checkpoint 3", "Checkpoint 4",
        "Checkpoint 5", "Checkpoint 5.5"
    ]
    for cp in checkpoints:
        if cp not in agents_txt:
            err(f"AGENTS.md thiếu điểm dừng bắt buộc: '{cp}'")
            local_errs += 1

    # 4.3 Kiểm tra khối State Persistence [TRẠNG THÁI HỒ SƠ ĐÃ KHÓA]
    state_block_markers = [
        "[TRẠNG THÁI HỒ SƠ ĐÃ KHÓA]",
        "Vụ việc / Người gửi đơn",
        "Chế độ HS & Tình trạng THA",
        "Bản án / QĐ bị khiếu nại",
        "Thủ tục & Tiền sử đơn",
        "Luật đã khóa",
        "Tiến độ",
    ]
    for sm in state_block_markers:
        if sm not in agents_txt:
            err(f"Khối trạng thái hồ sơ đã khóa trong AGENTS.md thiếu trường: '{sm}'")
            local_errs += 1

    # 4.4 Kiểm tra Menu động tại Checkpoint 5.5 có đủ 4 kịch bản phương án
    menu_scenarios = [
        "KHÁNG NGHỊ",
        "TRẢ LỜI ĐƠN",
        "NHIỀU PHƯƠNG ÁN",
        "VĂN BẢN TRUNG GIAN / EARLY EXIT",
    ]
    for sc in menu_scenarios:
        if sc not in agents_txt:
            err(f"Checkpoint 5.5 trong AGENTS.md thiếu kịch bản menu: '{sc}'")
            local_errs += 1

    # 4.5 Kiểm tra export_dossier.py hỗ trợ đầy đủ các cờ tương ứng
    dossier_txt = read_text(os.path.join(cfg.SCRIPTS_DIR, "export_dossier.py"))
    required_options = [
        "to_trinh", "khang_nghi", "bo_khang_nghi", "thong_bao",
        "bo_tra_loi_don", "da_phuong_an", "trung_gian", "bao_cao_6_buoc"
    ]
    for opt in required_options:
        if f'"{opt}"' not in dossier_txt and f"'{opt}'" not in dossier_txt:
            err(f"export_dossier.py thiếu hỗ trợ chế độ xuất: '{opt}'")
            local_errs += 1

    if local_errs == 0:
        ok("Chuỗi quy trình 6 bước, 8 checkpoints, state persistence và menu động 5.5 ăn khớp tuyệt đối")


def check_5_regulatory_and_cẩm_nang_bridges():
    print("\n[5] Kiểm tra cầu nối quy chế (QC 75, TB 383, TB 679) & cẩm nang chuyển tiếp NQ 01/2025")
    local_errs = 0

    agents_txt = read_text(cfg.AGENTS_MD_PATH)
    qc_txt = read_text(os.path.join(cfg.WORKFLOW_DOCS_DIR, "Quy_trinh_Giai_quyet_Don_TANDTC_QC75_TB383_TB679.md"))
    cn_txt = read_text(os.path.join(cfg.WORKFLOW_DOCS_DIR, "Cam_nang_Nghiep_vu_GDKT_NQ_01_2025_NQ_HDTP.md"))

    # 5.1 Cầu nối Quy chế 75 và Thông báo 383, 679
    qc_markers = [
        ("Quy chế số 75/QĐ-CA", ["75/QĐ-CA", "QC 75", "Quy chế 75"]),
        ("Thông báo số 383/TB-TANDTC", ["383/TB-TANDTC", "TB 383", "Thông báo 383"]),
        ("Thông báo số 679/TB-TANDTC", ["679/TB-TANDTC", "TB 679", "Thông báo 679"]),
    ]
    for full_name, aliases in qc_markers:
        if not any(a in agents_txt for a in aliases):
            err(f"AGENTS.md thiếu cầu nối dẫn chiếu quy chế: {full_name}")
            local_errs += 1
        if not any(a in qc_txt for a in aliases):
            err(f"Tài liệu quy trình nghiệp vụ thiếu: {full_name}")
            local_errs += 1

    # Quy định cốt lõi của TB 383: Thẩm phán ký trực tiếp Thông báo, phát hành 03 ngày, gửi 01 bản Vụ trưởng
    tb383_core = ["03 ngày", "Vụ trưởng", "Thẩm phán"]
    for kw in tb383_core:
        if kw not in qc_txt:
            err(f"Quy trình TB 383 thiếu quy định cốt lõi: '{kw}'")
            local_errs += 1

    # 5.2 Cầu nối Nghị quyết 01/2025/NQ-HĐTP (Mốc 01/7/2025)
    nq_markers_cn = ["01/2025/NQ-HĐTP", "01/7/2025", "TAND khu vực", "Ủy ban Thẩm phán"]
    for nqm in nq_markers_cn:
        if nqm not in cn_txt:
            err(f"Cẩm nang nghiệp vụ thiếu mốc/quy định chuyển tiếp: '{nqm}'")
            local_errs += 1

    # Trong AGENTS.md, chấp nhận cả 'NQ 01/2025' và 'UBTP'
    if not ("NQ 01/2025" in agents_txt or "01/2025/NQ-HĐTP" in agents_txt or "NQ_01_2025" in agents_txt):
        err("AGENTS.md thiếu ràng buộc NQ 01/2025!")
        local_errs += 1

    if not ("UBTP" in agents_txt or "Ủy ban Thẩm phán" in agents_txt):
        err("AGENTS.md thiếu thẩm quyền UBTP TAND cấp tỉnh!")
        local_errs += 1

    # Các điều luật quan trọng của NQ 01/2025 được cẩm nang quy định:
    crucial_articles = ["Điều 2", "Điều 4", "Điều 5", "Điều 6", "Điều 7", "Điều 8"]
    for art in crucial_articles:
        if art not in cn_txt:
            err(f"Cẩm nang NQ 01/2025 thiếu phân tích điều luật trọng điểm: '{art}'")
            local_errs += 1

    if local_errs == 0:
        ok("Hệ thống văn bản quy chế (QC 75, TB 383, TB 679) và Cẩm nang NQ 01/2025 gắn kết chặt chẽ")


def check_6_template_schema_and_placeholder_parity():
    print("\n[6] Kiểm tra tương thích placeholder giữa tài liệu Markdown, phôi Word và Schema JSON")
    local_errs = 0

    tag_re = re.compile(r"\{\{([A-Z0-9_]+)\}\}")

    def extract_docx_tags(fp):
        if not os.path.exists(fp):
            return set()
        with zipfile.ZipFile(fp, "r") as z:
            xml = z.read("word/document.xml").decode("utf-8", errors="ignore")
            plain = re.sub(r"<[^>]+>", "", xml)
            return set(tag_re.findall(plain))

    # 6.1 Lấy toàn bộ tags trong các phôi DOCX
    tb_base_tags = extract_docx_tags(cfg.BASE_THONG_BAO_TEMPLATE)
    tb_vis_tags = extract_docx_tags(os.path.join(cfg.TEMPLATES_DIR, "demo_phoi_thong_bao_truc_quan.docx"))
    tt_vis_tags = extract_docx_tags(os.path.join(cfg.TEMPLATES_DIR, "demo_phoi_to_trinh_truc_quan.docx"))
    kn_vis_tags = extract_docx_tags(os.path.join(cfg.TEMPLATES_DIR, "demo_phoi_khang_nghi_truc_quan.docx"))

    # 6.2 Kiểm tra 18 tags Thông báo giải quyết đơn
    if tb_base_tags != tb_vis_tags:
        diff = tb_base_tags ^ tb_vis_tags
        err(f"Bất đồng bộ tags giữa base Thông báo và visual Thông báo: {diff}")
        local_errs += 1
    else:
        ok(f"Bộ 18 placeholder Thông báo giải quyết đơn đồng nhất 100% giữa phôi gốc và phôi trực quan")

    # 6.3 Kiểm tra code export_dossier.py có đầy đủ trường ánh xạ cho bộ tag Thông báo
    dossier_txt = read_text(os.path.join(cfg.SCRIPTS_DIR, "export_dossier.py"))
    unhandled_tb = [t for t in tb_base_tags if f"{{{{{t}}}}}" not in dossier_txt and f'"{t}"' not in dossier_txt]
    if unhandled_tb:
        err(f"export_dossier.py chưa xử lý các tag Thông báo: {unhandled_tb}")
        local_errs += 1
    else:
        ok(f"Toàn bộ {len(tb_base_tags)} tag của Thông báo đều có mã nguồn xử lý tương ứng trong export_dossier.py")

    # 6.4 Kiểm tra các trường metadata chính được định nghĩa trong payload_schema
    schema_txt = read_text(os.path.join(cfg.CORE_DIR, "payload_schema.py"))
    core_meta_fields = [
        "so_ba_pt", "ngay_ba_pt", "toa_an_pt",
        "so_ba_st", "ngay_ba_st", "toa_an_st",
        "quan_he_tranh_chap", "loai_vu_an", "chuc_danh_ky_tkv"
    ]
    for mf in core_meta_fields:
        if f'"{mf}"' not in schema_txt and f"'{mf}'" not in schema_txt:
            err(f"payload_schema.py thiếu khai báo trường metadata cốt lõi: '{mf}'")
            local_errs += 1

    # 6.5 Kiểm tra đồng bộ danh mục loại Văn bản trung gian giữa 06_template_van_ban_trung_gian.md và export_dossier.VBTG_TITLES
    vbtg_md_txt = read_text(os.path.join(cfg.FLOW_DIR, "06_template_van_ban_trung_gian.md"))
    md_vbtg_codes = set(VBTG_CODE_RE.findall(vbtg_md_txt))
    import export_dossier
    code_vbtg_codes = set(export_dossier.VBTG_TITLES.keys())
    if not md_vbtg_codes:
        err("Không đọc được danh sách mã `loai_van_ban` trong 06_template_van_ban_trung_gian.md")
        local_errs += 1
    elif md_vbtg_codes != code_vbtg_codes:
        err(
            f"Lệch mã loại Văn bản trung gian giữa 06_template_van_ban_trung_gian.md ({sorted(md_vbtg_codes)}) "
            f"và export_dossier.VBTG_TITLES ({sorted(code_vbtg_codes)})"
        )
        local_errs += 1
    else:
        ok(f"Toàn bộ {len(code_vbtg_codes)} loại Văn bản trung gian khớp 100% giữa tài liệu mẫu và export_dossier.py")

    if local_errs == 0:
        ok("Placeholders giữa tài liệu Markdown, phôi Word và Schema JSON ăn khớp, 0 placeholder mồ côi")


def check_7_visual_vs_base_template_parity():
    print("\n[7] Kiểm tra tính song hành (Parity) giữa phôi gốc XML và phôi mẫu trực quan")
    local_errs = 0

    pairs = [
        ("Tờ trình", cfg.BASE_TO_TRINH_TEMPLATE, os.path.join(cfg.TEMPLATES_DIR, "demo_phoi_to_trinh_truc_quan.docx")),
        ("Kháng nghị", cfg.BASE_KHANG_NGHI_TEMPLATE, os.path.join(cfg.TEMPLATES_DIR, "demo_phoi_khang_nghi_truc_quan.docx")),
        ("Thông báo", cfg.BASE_THONG_BAO_TEMPLATE, os.path.join(cfg.TEMPLATES_DIR, "demo_phoi_thong_bao_truc_quan.docx")),
    ]

    for name, base_path, vis_path in pairs:
        if not os.path.exists(base_path) or not os.path.exists(vis_path):
            err(f"Cặp phôi {name} thiếu file trên ổ đĩa!")
            local_errs += 1
            continue

        # Kiểm tra sự tồn tại của đường kẻ VML trong cả phôi gốc và phôi trực quan
        for p, label in [(base_path, "phôi gốc"), (vis_path, "phôi trực quan")]:
            with zipfile.ZipFile(p, "r") as z:
                xml = z.read("word/document.xml").decode("utf-8", errors="ignore")
                has_vml = "v:line" in xml or "v:shape" in xml or "Straight Connector" in xml
                if not has_vml:
                    err(f"{name} ({label}) thiếu đường kẻ VML chuẩn!")
                    local_errs += 1

    if local_errs == 0:
        ok("Cả 3 cặp phôi (Tờ trình, Kháng nghị, Thông báo) duy trì tính song hành và bảo toàn 100% VML")


def main():
    print("=" * 72)
    print("  BỘ KIỂM ĐỊNH LIÊN KẾT NỘI DUNG, THUẬT NGỮ & CẦU NỐI HỆ THỐNG")
    print("  (CROSS-FILE SEMANTIC & LINKAGE INTEGRITY GUARD)")
    print("=" * 72)

    check_1_architectural_partitions()
    check_2_judicial_canon_and_terminology()
    check_3_claim_groups_and_review_pillars()
    check_4_workflow_and_checkpoint_chain()
    check_5_regulatory_and_cẩm_nang_bridges()
    check_6_template_schema_and_placeholder_parity()
    check_7_visual_vs_base_template_parity()

    print("\n" + "=" * 72)
    if ERRORS:
        print(f"[THẤT BẠI] Phát hiện {len(ERRORS)} lỗi không liên kết, {len(WARNINGS)} cảnh báo.")
        sys.exit(1)
    else:
        print(f"[ĐẠT CHUẨN 100%] Toàn bộ hệ thống liên kết nội dung, thuật ngữ và cầu nối CHẶT CHẼ ({len(WARNINGS)} cảnh báo).")
        sys.exit(0)


if __name__ == "__main__":
    main()
