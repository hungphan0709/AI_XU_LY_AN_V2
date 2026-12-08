# -*- coding: utf-8 -*-
"""
export_dossier.py - Động cơ xuất hồ sơ văn bản toàn diện (All-in-One Judicial Exporter)
Chức năng:
- Nhận payload JSON tổng hợp từ Bước 5.5, chuẩn hóa qua payload_schema (Single Contract).
- Thực thi xuất file theo các chế độ (`to_trinh`, `khang_nghi`, `bo_khang_nghi`, `thong_bao`,
  `bo_tra_loi_don`, `da_phuong_an`, `da_phuong_an_to_trinh`, `trung_gian`, `bao_cao_6_buoc`) trong < 0.5 giây.
- Tự động gom toàn bộ văn bản của cùng 1 hồ sơ vào 03_Ket_qua_Xu_ly/<Số>_Vu_<case_slug>/ (01_ = mới nhất)
  với cơ chế đổi tên có Rollback an toàn khi file/thư mục đang mở.
- Tích hợp --dry-run, File-lock check, kiểm tra sót placeholder/[CẦN ĐIỀN], đối chiếu chéo đa văn bản
  và chỉ dọn file payload tạm + cache ảnh PDF scan (rendered_cache) sau khi xuất THÀNH CÔNG.
"""
import argparse
from datetime import datetime
import json
import os
import re
import shutil
import sys
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm

# Setup paths via centralized paths_config (Single Source of Truth)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from core import paths_config as cfg
from core import docx_utils as du
from core import payload_schema as ps

du.ensure_utf8_stdout()

ROOT_DIR = cfg.ROOT_DIR
SCRIPTS_DIR = cfg.SCRIPTS_DIR
OUTPUT_ROOT_DIR = cfg.OUTPUT_ROOT_DIR
REGISTRY_PATH = cfg.REGISTRY_PATH
TEMP_DIR = cfg.TEMP_DIR

os.makedirs(OUTPUT_ROOT_DIR, exist_ok=True)
os.makedirs(TEMP_DIR, exist_ok=True)

from exporters import export_to_trinh
from exporters import export_khang_nghi
from exporters import export_6step_report

# Tái xuất hàm chuyển đổi 6 bước để tương thích ngược
payload_to_6step_markdown = ps.payload_to_6step_markdown

FOLDER_NUM_PREFIX_RE = re.compile(r"^\d+_(?:DONE_)?", re.IGNORECASE)
FOLDER_ENTRY_RE = re.compile(r"^(\d+)_(DONE_)?(.+)$", re.IGNORECASE)


def _strip_num_prefix(folder_name):
    """Tách bỏ tiền tố số thứ tự '01_' (và nhãn 'DONE_' nếu có) để lấy tên chuẩn 'Vu_...'."""
    return FOLDER_NUM_PREFIX_RE.sub("", folder_name)


def _load_registry():
    if os.path.exists(REGISTRY_PATH):
        try:
            with open(REGISTRY_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def _save_registry(reg):
    with open(REGISTRY_PATH, "w", encoding="utf-8") as f:
        json.dump(reg, f, ensure_ascii=False, indent=2)


def _format_vn_date(iso_str):
    try:
        dt = datetime.strptime(iso_str[:10], "%Y-%m-%d")
        return dt.strftime("%d/%m/%Y")
    except Exception:
        return iso_str[:10] if iso_str else ""


def sync_case_folder_order(target_base_name, dry_run=False):
    """
    Quản lý thứ tự thư mục con trong 03_Ket_qua_Xu_ly/:
    - Định dạng: <Số>_Vu_<Ten_ho_so> (01_ luôn là hồ sơ có ngày tạo gần hiện tại nhất).
    - Cơ chế đổi tên 2 pha CÓ ROLLBACK: nếu bất kỳ thư mục nào bị khóa, khôi phục nguyên trạng 100%,
      tuyệt đối không để kẹt thư mục tên ẩn '.__reorder_*'.
    - Tự động dọn bản ghi mồ côi trong case_registry.json khi thư mục tương ứng không còn tồn tại.
    """
    reg = _load_registry()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    is_new_case = target_base_name not in reg

    existing = {}
    status_prefixes = {}
    for entry in os.listdir(OUTPUT_ROOT_DIR):
        full = os.path.join(OUTPUT_ROOT_DIR, entry)
        if not os.path.isdir(full) or entry.startswith(".__"):
            continue
        if "Mau_Template_Demo" in entry:
            continue
        m_entry = FOLDER_ENTRY_RE.match(entry)
        if m_entry:
            status_prefix = (m_entry.group(2) or "").upper()
            base = m_entry.group(3)
        else:
            status_prefix = ""
            base = _strip_num_prefix(entry)
        existing[base] = entry
        status_prefixes[base] = status_prefix
        if base not in reg:
            mtime = os.path.getmtime(full)
            reg[base] = datetime.fromtimestamp(mtime).strftime("%Y-%m-%d %H:%M:%S")

    if is_new_case:
        reg[target_base_name] = now_str

    active_bases = set(existing.keys()) | {target_base_name}
    all_bases = sorted(
        active_bases,
        key=lambda b: (reg.get(b, ""), b),
        reverse=True,
    )
    pad = 3 if len(all_bases) >= 99 else 2
    desired_names = {b: f"{idx:0{pad}d}_{status_prefixes.get(b, '')}{b}" for idx, b in enumerate(all_bases, 1)}

    if dry_run:
        return os.path.join(OUTPUT_ROOT_DIR, desired_names[target_base_name])

    # Dọn các key cũ không còn tồn tại trên đĩa
    cleaned_reg = {b: reg[b] for b in all_bases if b in reg}

    renames = [
        (base, cur_name, desired_names[base])
        for base, cur_name in existing.items()
        if cur_name != desired_names[base]
    ]

    # Pha 1: đổi sang tên tạm; nếu lỗi bất kỳ thư mục nào -> rollback ngay toàn bộ Pha 1
    moved_phase1 = []
    phase1_failed = False
    for base, cur_name, new_name in renames:
        cur_path = os.path.join(OUTPUT_ROOT_DIR, cur_name)
        tmp_path = os.path.join(OUTPUT_ROOT_DIR, f".__reorder_{base}")
        try:
            os.rename(cur_path, tmp_path)
            moved_phase1.append((cur_path, tmp_path, os.path.join(OUTPUT_ROOT_DIR, new_name), base))
        except OSError as e:
            print(f"[WARN] Thư mục đang bị khóa ({cur_name}), hủy sắp xếp lại thứ tự và khôi phục an toàn: {e}")
            phase1_failed = True
            break

    if phase1_failed:
        for orig_path, tmp_path, _, _ in reversed(moved_phase1):
            try:
                os.rename(tmp_path, orig_path)
            except OSError as rb_err:
                print(f"[ERROR] Không thể rollback thư mục {tmp_path}: {rb_err}")
        # Trả về thư mục hiện có của target (nếu đã có) hoặc tạo mới theo tên mong muốn
        if target_base_name in existing:
            target_dir = os.path.join(OUTPUT_ROOT_DIR, existing[target_base_name])
        else:
            target_dir = os.path.join(OUTPUT_ROOT_DIR, desired_names[target_base_name])
            os.makedirs(target_dir, exist_ok=True)
        _save_registry(cleaned_reg)
        return target_dir

    # Pha 2: đổi từ tên tạm sang tên đích
    for orig_path, tmp_path, dst_path, base in moved_phase1:
        try:
            os.rename(tmp_path, dst_path)
        except OSError as e:
            print(f"[WARN] Không thể hoàn tất đổi tên {base}, khôi phục tên gốc: {e}")
            try:
                os.rename(tmp_path, orig_path)
            except OSError:
                pass

    target_dir = os.path.join(OUTPUT_ROOT_DIR, desired_names[target_base_name])
    os.makedirs(target_dir, exist_ok=True)
    _save_registry(cleaned_reg)
    return target_dir


def update_output_readme():
    """Cập nhật tự động bảng Mục lục hồ sơ (mới nhất ở trên cùng) trong 03_Ket_qua_Xu_ly/README.md."""
    reg = _load_registry()
    rows = []
    for entry in sorted(os.listdir(OUTPUT_ROOT_DIR)):
        full = os.path.join(OUTPUT_ROOT_DIR, entry)
        if not os.path.isdir(full) or entry.startswith(".__"):
            continue
        cnt = 0
        for _r, _ds, _fs in os.walk(full):
            cnt += sum(1 for f in _fs if not f.startswith("~$") and f.lower().endswith(".docx"))
        m = FOLDER_ENTRY_RE.match(entry)
        stt = m.group(1) if m else "--"
        base = m.group(3) if m else entry
        ngay = "Mẫu" if "Mau_Template_Demo" in entry else _format_vn_date(reg.get(base, ""))
        rows.append(f"| {stt} | {ngay} | [`{entry}/`]({entry}/) | {cnt} |")

    readme_text = (
        "# 03_Ket_qua_Xu_ly — KẾT QUẢ XỬ LÝ HỒ SƠ (XẾP NGÀY TẠO MỚI NHẤT Ở TRÊN CÙNG)\n\n"
        "Thư mục tổng hợp toàn bộ sản phẩm văn bản đầu ra của hệ thống (Tờ trình, Quyết định Kháng nghị, Thông báo giải quyết đơn, Báo cáo nghiên cứu 6 bước).\n\n"
        "## Quy tắc tổ chức & Sắp xếp tự động\n"
        "- **Định dạng tên thư mục con:** `<Số>_[DONE_]Vu_<Ten_ho_so>/` (ví dụ: `01_Vu_Ho_Van_Phon_Pham_Thi_Vong/` hoặc `01_DONE_Vu_Ho_Van_Phon_Pham_Thi_Vong/`).\n"
        "- **Thứ tự sắp xếp:** Số **`01_`** luôn là hồ sơ có **ngày tạo gần hiện tại nhất**, giảm dần theo thời gian tạo; thư mục mẫu demo luôn nằm cuối (`99_Mau_Template_Demo/`).\n"
        "- **Cơ chế tự động:** Mỗi khi [`export_dossier.py`](../01_Flow_Xu_Ly_Don/scripts/export_dossier.py) xuất hồ sơ mới ở Bước 6, hệ thống tự động ghi nhận ngày tạo vào [`01_Flow_Xu_Ly_Don/case_registry.json`](../01_Flow_Xu_Ly_Don/case_registry.json), đánh lại số thứ tự để vụ mới nhất nhảy lên vị trí `01_` trên cùng và cập nhật bảng mục lục bên dưới.\n\n"
        "## Danh mục hồ sơ hiện có (Mới nhất → Cũ nhất)\n\n"
        "| STT | Ngày tạo | Thư mục hồ sơ | Số văn bản |\n"
        "| :---: | :---: | :--- | :---: |\n"
        + "\n".join(rows)
        + "\n"
    )
    with open(os.path.join(OUTPUT_ROOT_DIR, "README.md"), "w", encoding="utf-8") as f:
        f.write(readme_text)


_format_don_vi_short = du.format_don_vi_short


def is_safe_temp_payload(payload_path, snap_path=None):
    """Chỉ cho phép tự động xóa file JSON nằm trực tiếp trong .temp/ (tuyệt đối không xóa snapshots/ hoặc file gốc)."""
    if not payload_path:
        return False
    abs_payload = os.path.abspath(payload_path)
    abs_temp = os.path.abspath(cfg.TEMP_DIR)
    abs_snaps = os.path.abspath(cfg.SNAPSHOTS_DIR)
    if snap_path and abs_payload == os.path.abspath(snap_path):
        return False
    try:
        if os.path.commonpath([abs_payload, abs_temp]) != abs_temp:
            return False
        if os.path.commonpath([abs_payload, abs_snaps]) == abs_snaps:
            return False
    except ValueError:
        return False
    return abs_payload != abs_temp


def _cleanup_rendered_cache():
    """Dọn sạch thư mục .temp/rendered_cache/ sau khi xuất xong hồ sơ (giữ nguyên snapshots/ và __pycache__/)."""
    abs_cache = os.path.abspath(cfg.RENDERED_CACHE_DIR)
    abs_temp = os.path.abspath(cfg.TEMP_DIR)
    abs_snaps = os.path.abspath(cfg.SNAPSHOTS_DIR)
    if not os.path.isdir(abs_cache):
        return
    try:
        if os.path.commonpath([abs_cache, abs_temp]) != abs_temp:
            return
        if abs_cache in (abs_temp, abs_snaps):
            return
    except ValueError:
        return
    try:
        shutil.rmtree(abs_cache)
        print(f"[CLEANUP] Đã dọn cache ảnh PDF scan: {abs_cache}")
    except OSError as e:
        print(f"[WARN] Không thể dọn cache ảnh PDF scan ({abs_cache}): {e}")


def build_thong_bao(payload, output_path, dry_run=False, allow_draft=False):
    """Xuất Thông báo giải quyết đơn theo chuẩn Thẩm phán TANDTC duyệt ký (TB 383/679)."""
    template_path = cfg.BASE_THONG_BAO_TEMPLATE

    norm = ps.normalize_payload(payload)
    errors, warnings = ps.validate_payload(norm, "thong_bao", allow_draft=allow_draft)

    meta = norm["metadata"]
    ds = norm["duong_su"]

    # KHÔNG tự suy diễn bi_don[0]; địa chỉ chỉ tra cứu khớp chính xác theo tên người gửi đơn
    ng_de_nghi = ds.get("nguoi_de_nghi") or "[CẦN ĐIỀN TÊN NGƯỜI GỬI ĐƠN]"
    dia_chi_ng = ds.get("dia_chi_nguoi_gui") or "Theo địa chỉ trong hồ sơ vụ án"

    so_ba = meta.get("so_ba_pt", "...")
    ngay_ba = meta.get("ngay_ba_pt", "...")
    toa_an = meta.get("toa_an_pt", "Tòa án nhân dân...")
    loai_ba = meta.get("loai_ban_an_pt", "dân sự phúc thẩm")
    thu_tuc = meta.get("thu_tuc", "GIÁM ĐỐC THẨM").upper()

    noi_dung_custom = [str(x).strip() for x in (norm.get("noi_dung_thong_bao") or []) if str(x).strip()]
    if len(noi_dung_custom) >= 4:
        d1, d2, d3, d4 = noi_dung_custom[0], noi_dung_custom[1], noi_dung_custom[2], noi_dung_custom[3]
    else:
        # CẤM tự điền văn mẫu chung chung (chống bịa đặt); chỉ giữ placeholder khi chạy allow_draft=True
        d1 = noi_dung_custom[0] if len(noi_dung_custom) > 0 else "[CẦN SOẠN ĐOẠN 1: TIẾP NHẬN ĐƠN & BẢN ÁN BỊ KHIẾU NẠI]"
        d2 = noi_dung_custom[1] if len(noi_dung_custom) > 1 else "[CẦN SOẠN ĐOẠN 2: TÓM TẮT TÌNH TIẾT CỐT LÕI VỤ ÁN THEO HỒ SƠ]"
        d3 = noi_dung_custom[2] if len(noi_dung_custom) > 2 else "[CẦN SOẠN ĐOẠN 3: LẬP LUẬN CỤ THỂ BÁC TỪNG LÝ DO TRONG ĐƠN]"
        d4 = noi_dung_custom[3] if len(noi_dung_custom) > 3 else "[CẦN SOẠN ĐOẠN 4: KẾT LUẬN KHÔNG CÓ CĂN CỨ KHÁNG NGHỊ & THÔNG BÁO]"

    da_rut_hs = meta.get("da_rut_ho_so", True)
    ghi_chu_hs_tinh = " (kèm hồ sơ vụ án)" if da_rut_hs else ""

    toa_an_tinh_val = meta.get("toa_an_tinh", toa_an)
    toa_an_huyen_val = meta.get("toa_an_huyen", meta.get("toa_an_st", "TAND khu vực có thẩm quyền"))
    same_court_tinh_huyen = (
        str(toa_an_tinh_val or "").strip().lower() == str(toa_an_huyen_val or "").strip().lower()
        and bool(str(toa_an_tinh_val or "").strip())
    )

    replacements = {
        "{{SO_THONG_BAO}}": meta.get("so_thong_bao", "        "),
        "{{NGAY}}": meta.get("ngay") or meta.get("ngay_trinh") or "      ",
        "{{THANG}}": meta.get("thang") or meta.get("thang_trinh") or "     ",
        "{{NAM}}": meta.get("nam") or meta.get("nam_trinh") or "2026",
        "{{THU_TUC_VIET_HOA}}": thu_tuc,
        "{{NGUOI_GUI_DON}}": ng_de_nghi,
        "{{DIA_CHI_NGUOI_GUI}}": dia_chi_ng,
        "{{DOAN_1_TIEP_NHAN_DON}}": d1,
        "{{DOAN_2_TINH_TIET_VU_AN}}": d2,
        "{{DOAN_3_LAP_LUAN_BAC_DON}}": d3,
        "{{DOAN_4_THONG_BAO_KET_LUAN}}": d4,
        "{{VU_VKSNDTC}}": meta.get("vu_vksndtc", "Vụ 9 - VKSNDTC"),
        "{{TOA_AN_TINH}}": toa_an_tinh_val,
        "{{GHI_CHU_HO_SO_TINH}}": ghi_chu_hs_tinh,
        "{{TOA_AN_HUYEN}}": toa_an_huyen_val,
        "{{CO_QUAN_THADS}}": meta.get("co_quan_thads", "Cơ quan Thi hành án dân sự có thẩm quyền"),
        "{{TEN_THAM_PHAN}}": meta.get("ho_ten_tham_phan") or "[CẦN ĐIỀN TÊN THẨM PHÁN]",
        "{{VU_GDKT}}": du.format_don_vi_short(meta.get("don_vi_trinh", "Vụ GĐKT II")),
    }

    # Hỗ trợ linh hoạt chức danh ký theo TB 383/679: Thẩm phán TANDTC hoặc Thẩm phán TAND bậc 3
    cd_tp = (meta.get("chuc_danh_tham_phan") or "Thẩm phán TANDTC").strip()
    if "bậc 3" in cd_tp.lower():
        replacements["THẨM PHÁN TÒA ÁN NHÂN DÂN TỐI CAO"] = "THẨM PHÁN TÒA ÁN NHÂN DÂN BẬC 3"
        replacements["Thẩm phán TANDTC "] = "Thẩm phán TAND bậc 3 "

    if os.path.exists(template_path):
        doc = docx.Document(template_path)
        body_tags = [
            ("{{DOAN_1_TIEP_NHAN_DON}}", d1),
            ("{{DOAN_2_TINH_TIET_VU_AN}}", d2),
            ("{{DOAN_3_LAP_LUAN_BAC_DON}}", d3),
            ("{{DOAN_4_THONG_BAO_KET_LUAN}}", d4),
        ]
        extra_paras_map = {}
        for tag, raw_val in body_tags:
            lines = [ln.strip() for ln in str(raw_val).splitlines() if ln.strip()]
            replacements[tag] = lines[0] if lines else str(raw_val)
            if len(lines) > 1:
                extra_paras_map[tag] = lines[1:]

        tag_anchors = {}
        paras_to_remove = []
        for p in du.iter_document_paragraphs(doc):
            if same_court_tinh_huyen and "{{TOA_AN_HUYEN}}" in p.text:
                paras_to_remove.append(p)
                continue
            for tag in extra_paras_map:
                if tag in p.text:
                    tag_anchors[tag] = p
            du.replace_tags_preserve_format(p, replacements)

        for rem_p in paras_to_remove:
            parent = rem_p._p.getparent()
            if parent is not None and len(parent.findall(rem_p._p.tag)) > 1:
                parent.remove(rem_p._p)

        # Tách các dòng bổ sung của Đoạn 1–4 thành đoạn văn độc lập chuẩn thụt lề 1.06 cm (tránh soft-break bị giãn chữ)
        for tag, extra_lines in extra_paras_map.items():
            anchor_p = tag_anchors.get(tag)
            if anchor_p is None:
                continue
            anchor = anchor_p._p
            for extra_line in extra_lines:
                new_p = doc.add_paragraph()
                du.format_para(
                    new_p,
                    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                    first_line_cm=1.06,
                    before_pt=6,
                    after_pt=6,
                    line_spacing=1.15,
                )
                du.set_run_font(new_p.add_run(extra_line), size_pt=14)
                anchor.addnext(new_p._p)
                anchor = new_p._p
    else:
        doc = docx.Document()
        sec = doc.sections[0]
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(2.0)

        tbl = doc.add_table(rows=1, cols=2)
        du.set_no_borders(tbl)
        du.set_table_widths_and_indent(tbl, 9060, [4530, 4530], 0)
        c0 = tbl.cell(0, 0)
        export_to_trinh.add_rich_para(c0, [("TÒA ÁN NHÂN DÂN TỐI CAO", 12, True, False), (f"\nSố: {replacements['{{SO_THONG_BAO}}']}/TB-TA", 14, False, False)], first_line_cm=0)
        c1 = tbl.cell(0, 1)
        export_to_trinh.add_rich_para(c1, [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc", 12, True, False), (f"\nHà Nội, ngày ... tháng ... năm {replacements['{{NAM}}']}", 14, False, True)], first_line_cm=0)

        p_t = doc.add_paragraph()
        du.format_para(p_t, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0, before_pt=18, after_pt=12)
        r_t = p_t.add_run(f"THÔNG BÁO\nGIẢI QUYẾT ĐƠN ĐỀ NGHỊ {thu_tuc}")
        du.set_run_font(r_t, size_pt=14, bold=True)

        for raw_block in [d1, d2, d3, d4]:
            for line in [ln.strip() for ln in str(raw_block).splitlines() if ln.strip()]:
                p = doc.add_paragraph()
                du.format_para(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=1.06, after_pt=6, before_pt=6, line_spacing=1.15)
                r = p.add_run(line)
                du.set_run_font(r, size_pt=14)

    full_text = du.collect_all_text(doc)
    placeholders, unfilled = du.scan_unfilled_tokens(full_text)
    if placeholders:
        errors.append(f"Thông báo còn sót placeholder chưa điền: {placeholders}")
    if unfilled:
        (warnings if allow_draft else errors).append(f"Thông báo còn thẻ thiếu dữ liệu: {unfilled}")
    verify_tags, verify_cnt = du.scan_verify_markers(full_text)
    if verify_cnt:
        warnings.append(f"Thông báo còn {verify_cnt} vị trí gắn nhãn cần kiểm chứng trước khi phát hành: {verify_tags}")

    for label, val in (("Số bản án", so_ba), ("Ngày bản án", ngay_ba)):
        val_s = str(val or "").strip()
        if val_s and val_s != "..." and val_s not in full_text:
            warnings.append(f"Thông báo không thấy nhắc tới {label} ('{val_s}') trong nội dung — cần rà soát tính nhất quán.")

    for w in warnings:
        print(f"  [WARN]  {w}")
    if errors:
        for e in errors:
            print(f"  [ERROR] {e}")
        raise ValueError("Dừng xuất Thông báo: " + "; ".join(errors))

    if dry_run:
        print(f"[DRY-RUN OK] Thông báo giải quyết đơn hợp lệ 100% (chưa ghi file): {output_path}")
        return

    ok, lock_err = du.check_file_lock(output_path)
    if not ok:
        raise PermissionError(lock_err)

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
    print(f"[SUCCESS] Đã xuất Thông báo giải quyết đơn tại: {output_path}")


VBTG_TITLES = {
    "phieu_chuyen_don": ("PHIẾU CHUYỂN ĐƠN", "Về việc chuyển đơn đề nghị giám đốc thẩm, tái thẩm"),
    "de_xuat_rut_ho_so": ("PHIẾU ĐỀ XUẤT RÚT HỒ SƠ VỤ ÁN", "Về việc đề nghị rút hồ sơ vụ án để nghiên cứu giải quyết đơn"),
    "yeu_cau_bo_sung": ("THÔNG BÁO", "Về việc yêu cầu bổ sung tài liệu, chứng cứ kèm theo đơn"),
    "bao_cao_co_quan_chuyen_don": ("CÔNG VĂN BÁO CÁO", "Về kết quả giải quyết đơn do cơ quan có thẩm quyền chuyển đến"),
    "yeu_cau_dinh_chinh": ("CÔNG VĂN YÊU CẦU KIỂM TRA, ĐÍNH CHÍNH", "Về việc kiểm tra, đính chính bản án, quyết định theo Điều 268 Bộ luật Tố tụng dân sự"),
}


def build_van_ban_trung_gian(payload, output_path, dry_run=False, allow_draft=False):
    """Xuất Văn bản trung gian / Early Exit (--option trung_gian) chuẩn thể thức hành chính tư pháp TANDTC."""
    norm = ps.normalize_payload(payload)
    errors, warnings = ps.validate_payload(norm, "van_ban_trung_gian", allow_draft=allow_draft)

    meta = norm["metadata"]
    vbtg = norm.get("van_ban_trung_gian") or {}
    loai = (vbtg.get("loai_van_ban") or "phieu_chuyen_don").strip().lower()
    default_title, default_sub = VBTG_TITLES.get(loai, ("VĂN BẢN XỬ LÝ ĐƠN", ""))

    tieu_de = vbtg.get("tieu_de") or default_title
    trich_yeu = vbtg.get("trich_yeu") or default_sub
    don_vi = meta.get("don_vi_trinh") or ps.DEFAULT_DON_VI
    don_vi_short = re.sub(r"^VỤ\s+GIÁM\s+ĐỐC\s+KIỂM\s+TRA\s+", "Vụ ", don_vi, flags=re.IGNORECASE).strip() or "Vụ GĐKT"
    so_vb = vbtg.get("so_van_ban") or f"        /TANDTC-{don_vi_short}"
    ngay = meta.get("ngay_ky") or meta.get("ngay_trinh") or "    "
    thang = meta.get("thang_ky") or meta.get("thang_trinh") or "    "
    nam = meta.get("nam_ky") or meta.get("nam_trinh") or "2026"
    dia_danh = meta.get("dia_danh") or "Hà Nội"

    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(2.0)

    # Bảng 1: Quốc hiệu - Tiêu ngữ - Đường kẻ phân cách - Số văn bản - Ngày tháng
    tbl = doc.add_table(rows=1, cols=2)
    du.set_no_borders(tbl)
    du.set_table_widths_and_indent(tbl, 9060, [3822, 5238], 0)
    c0, c1 = tbl.cell(0, 0), tbl.cell(0, 1)
    du.clear_cell_paragraphs(c0)
    du.clear_cell_paragraphs(c1)
    export_to_trinh.add_rich_para(
        c0,
        [
            (meta.get("co_quan_cap_tren", ps.DEFAULT_CO_QUAN), 12, False, False),
            (f"\n{don_vi}", 12, True, False),
            ("\n──────────", 11, False, False),
            (f"\nSố: {so_vb}", 13, False, False),
        ],
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        after_pt=4,
    )
    export_to_trinh.add_rich_para(
        c1,
        [
            ("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", 12, True, False),
            ("\nĐộc lập - Tự do - Hạnh phúc", 13, True, False),
            ("\n──────────────────", 11, False, False),
            (f"\n{dia_danh}, ngày {ngay} tháng {thang} năm {nam}", 13, False, True),
        ],
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        after_pt=4,
    )

    # Tiêu đề & Trích yếu
    p_t = doc.add_paragraph()
    du.format_para(p_t, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0, before_pt=14, after_pt=4)
    du.set_run_font(p_t.add_run(tieu_de), size_pt=14, bold=True)
    if trich_yeu:
        p_sub = doc.add_paragraph()
        du.format_para(p_sub, align=WD_ALIGN_PARAGRAPH.CENTER, first_line_cm=0, before_pt=0, after_pt=10)
        du.set_run_font(p_sub.add_run(trich_yeu), size_pt=13, italic=True)

    # Kính gửi
    kinh_gui = vbtg.get("kinh_gui") or "[CẦN ĐIỀN NƠI NHẬN CHÍNH]"
    kg_list = kinh_gui if isinstance(kinh_gui, list) else [str(kinh_gui)]
    for idx, kg in enumerate(kg_list):
        prefix = "Kính gửi: " if idx == 0 else "          "
        export_to_trinh.add_rich_para(
            doc,
            [(prefix, 14, idx == 0, False), (str(kg), 14, False, False)],
            align=WD_ALIGN_PARAGRAPH.LEFT,
            first_line_cm=1.0,
            after_pt=6,
        )

    # Nội dung chính
    noi_dung = vbtg.get("noi_dung") or []
    if isinstance(noi_dung, str):
        noi_dung = [noi_dung]
    for para in noi_dung:
        p = doc.add_paragraph()
        du.format_para(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_cm=1.06, before_pt=4, after_pt=6, line_spacing=1.15)
        du.set_run_font(p.add_run(str(para)), size_pt=14)

    # Bảng 2: Nơi nhận & Chữ ký
    tbl_sig = doc.add_table(rows=1, cols=2)
    du.set_no_borders(tbl_sig)
    du.set_table_widths_and_indent(tbl_sig, 9060, [4800, 4260], 0)
    cl, cr = tbl_sig.cell(0, 0), tbl_sig.cell(0, 1)
    du.clear_cell_paragraphs(cl)
    du.clear_cell_paragraphs(cr)

    noi_nhan = vbtg.get("noi_nhan") or ["- Như trên;", f"- Lưu: VT, {du.format_don_vi_short(don_vi)}."]
    export_to_trinh.add_rich_para(cl, [("Nơi nhận:", 12, True, True)], align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0, after_pt=2)
    for nn in noi_nhan:
        export_to_trinh.add_rich_para(cl, [(str(nn), 11, False, False)], align=WD_ALIGN_PARAGRAPH.LEFT, first_line_cm=0, after_pt=1)

    chuc_danh_cb_upper = (meta.get("chuc_danh_ky_tkv") or "Thư ký viên").strip().upper()
    chuc_danh_ky = vbtg.get("chuc_danh_ky") or (
        "TL. CHÁNH ÁN\nVỤ TRƯỞNG" if loai != "de_xuat_rut_ho_so" else chuc_danh_cb_upper
    )
    nguoi_ky = vbtg.get("nguoi_ky") or meta.get("ho_ten_tkv") or "[CẦN ĐIỀN NGƯỜI KÝ]"
    export_to_trinh.add_rich_para(
        cr,
        [(chuc_danh_ky, 12, True, False)],
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        after_pt=48,
    )
    export_to_trinh.add_rich_para(
        cr,
        [(nguoi_ky, 14, True, False)],
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_cm=0,
        after_pt=4,
    )

    full_text = du.collect_all_text(doc)
    placeholders, unfilled = du.scan_unfilled_tokens(full_text)
    if placeholders:
        errors.append(f"Văn bản trung gian còn sót placeholder: {placeholders}")
    if unfilled:
        (warnings if allow_draft else errors).append(f"Văn bản trung gian còn thẻ thiếu dữ liệu: {unfilled}")
    verify_tags, verify_cnt = du.scan_verify_markers(full_text)
    if verify_cnt:
        warnings.append(f"Văn bản trung gian còn {verify_cnt} vị trí cần kiểm chứng: {verify_tags}")

    for w in warnings:
        print(f"  [WARN]  {w}")
    if errors:
        for e in errors:
            print(f"  [ERROR] {e}")
        raise ValueError("Dừng xuất Văn bản trung gian: " + "; ".join(errors))

    if dry_run:
        print(f"[DRY-RUN OK] Văn bản trung gian ({loai}) hợp lệ 100% (chưa ghi file): {output_path}")
        return

    ok, lock_err = du.check_file_lock(output_path)
    if not ok:
        raise PermissionError(lock_err)

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
    print(f"[SUCCESS] Đã xuất Văn bản trung gian ({loai}) tại: {output_path}")


def _verify_cross_document_consistency(exported_paths, norm_data):
    """Đối chiếu chéo nhất quán số/ngày bản án giữa nhiều văn bản cùng bộ hồ sơ."""
    if len(exported_paths) < 2:
        return
    meta = norm_data.get("metadata", {})
    key_vals = [
        ("Số bản án PT", meta.get("so_ba_pt", "")),
        ("Ngày bản án PT", meta.get("ngay_ba_pt", "")),
    ]
    for path in exported_paths:
        if not os.path.exists(path):
            continue
        txt = du.collect_all_text(docx.Document(path))
        for label, val in key_vals:
            val_s = str(val or "").strip()
            if val_s and val_s != "..." and val_s not in txt:
                print(f"[WARN] Đối chiếu chéo: {os.path.basename(path)} không thấy {label} ('{val_s}').")


OPTION_ALIASES = {
    "1": "to_trinh",
    "to_trinh": "to_trinh",
    "2": "khang_nghi",
    "khang_nghi": "khang_nghi",
    "3": "bo_khang_nghi",
    "bo_khang_nghi": "bo_khang_nghi",
    "4": "thong_bao",
    "thong_bao": "thong_bao",
    "5": "bo_tra_loi_don",
    "bo_tra_loi_don": "bo_tra_loi_don",
    "6": "da_phuong_an",
    "all": "da_phuong_an",
    "ca_hai_phuong_an": "da_phuong_an",
    "da_phuong_an": "da_phuong_an",
    "da_phuong_an_to_trinh": "da_phuong_an_to_trinh",
    "7": "trung_gian",
    "trung_gian": "trung_gian",
    "8": "bao_cao_6_buoc",
    "bao_cao_6_buoc": "bao_cao_6_buoc",
}


def _resolve_multi_option_list(data):
    """Trả về danh sách các phương án xử lý (2, 3, 4... phương án) để tách thư mục con rõ ràng."""
    pa_list = data.get("phuong_an_list") or []
    if pa_list:
        return pa_list

    synthesized = []
    if data.get("xet_thay") or data.get("quyet_dinh") or (data.get("muc_4_de_xuat") or {}).get("noi_dung_phan_tich"):
        synthesized.append({"ma": "A", "ten": "Khang_nghi", "loai": "khang_nghi"})
    if data.get("noi_dung_thong_bao"):
        synthesized.append({"ma": "B", "ten": "Tra_loi_don", "loai": "tra_loi_don"})
    if data.get("van_ban_trung_gian"):
        synthesized.append({"ma": "C", "ten": "Trung_gian", "loai": "trung_gian"})
    return synthesized


def export_multi_options(data, case_dir, case_slug, only_to_trinh=False, dry_run=False, allow_draft=False):
    """
    Xuất song song nhiều phương án (2, 3, 4... phương án bất kỳ theo lựa chọn ở Bước 5).
    Mỗi phương án được tách riêng 01 thư mục con `Phuong_an_<Ma>_<Ten>/` để không bao giờ đè hoặc lẫn file.
    """
    pa_list = _resolve_multi_option_list(data)
    if not pa_list:
        raise ValueError(
            "Chế độ đa phương án yêu cầu khai báo danh sách `phuong_an_list` (hoặc dữ liệu cụ thể từng phương án)."
        )

    exported = []
    for idx, pa in enumerate(pa_list, 1):
        ma = du.slugify_vn(str(pa.get("ma") or chr(64 + idx))) or str(idx)
        loai = (pa.get("loai") or "khang_nghi").strip().lower()
        default_ten = {
            "khang_nghi": "Khang_nghi",
            "tra_loi_don": "Tra_loi_don",
            "trung_gian": "Trung_gian",
        }.get(loai, f"Phuong_an_{ma}")
        ten_slug = du.slugify_vn(str(pa.get("ten") or default_ten)) or default_ten
        pa_folder = f"Phuong_an_{ma}_{ten_slug}"
        pa_dir = os.path.join(case_dir, pa_folder)
        if not dry_run:
            os.makedirs(pa_dir, exist_ok=True)

        pa_data = ps.build_option_payload(data, pa)
        print(f"  >> Đang xử lý {pa_folder} (loại: {loai})...")

        if loai == "khang_nghi":
            f_tt = os.path.join(pa_dir, f"To_trinh_{ma}_{case_slug}.docx")
            export_to_trinh.build_to_trinh(pa_data, f_tt, dry_run=dry_run, allow_draft=allow_draft)
            exported.append(f_tt)
            if not only_to_trinh:
                f_kn = os.path.join(pa_dir, f"Quyet_dinh_Khang_nghi_{ma}_{case_slug}.docx")
                kn_data = ps.build_khang_nghi_payload(pa_data)
                export_khang_nghi.build_khang_nghi(kn_data, f_kn, dry_run=dry_run, allow_draft=allow_draft)
                exported.append(f_kn)

        elif loai == "tra_loi_don":
            f_tt = os.path.join(pa_dir, f"To_trinh_{ma}_{case_slug}.docx")
            export_to_trinh.build_to_trinh(pa_data, f_tt, dry_run=dry_run, allow_draft=allow_draft)
            exported.append(f_tt)
            if not only_to_trinh:
                f_tb = os.path.join(pa_dir, f"Thong_bao_Giai_quyet_don_{ma}_{case_slug}.docx")
                build_thong_bao(pa_data, f_tb, dry_run=dry_run, allow_draft=allow_draft)
                exported.append(f_tb)

        elif loai == "trung_gian":
            loai_vb = du.slugify_vn((pa_data.get("van_ban_trung_gian") or {}).get("loai_van_ban") or "Van_ban_trung_gian")
            f_vb = os.path.join(pa_dir, f"{loai_vb}_{ma}_{case_slug}.docx")
            build_van_ban_trung_gian(pa_data, f_vb, dry_run=dry_run, allow_draft=allow_draft)
            exported.append(f_vb)
            if pa.get("kem_to_trinh"):
                f_tt = os.path.join(pa_dir, f"To_trinh_{ma}_{case_slug}.docx")
                export_to_trinh.build_to_trinh(pa_data, f_tt, dry_run=dry_run, allow_draft=allow_draft)
                exported.append(f_tt)
        else:
            raise ValueError(f"Loại phương án không hợp lệ ('{loai}') ở {pa_folder}. Chỉ hỗ trợ: khang_nghi, tra_loi_don, trung_gian.")

    return exported


def _save_case_snapshot(data, case_slug):
    """Lưu bản sao dữ liệu đã chốt vào .temp/snapshots/ để tái sử dụng nhanh ở Giai đoạn 2 (sau duyệt Tờ trình)."""
    snap_dir = cfg.SNAPSHOTS_DIR
    os.makedirs(snap_dir, exist_ok=True)
    snap_path = os.path.join(snap_dir, f"{case_slug}.json")
    with open(snap_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return snap_path


def main():
    parser = argparse.ArgumentParser(description="Động cơ xuất hồ sơ văn bản toàn diện (All-in-One Judicial Exporter)")
    parser.add_argument("--payload", default="", help="Đường dẫn file JSON chứa dữ liệu vụ án")
    parser.add_argument(
        "--option",
        default=None,
        choices=sorted(OPTION_ALIASES.keys()),
        help=(
            "Chế độ xuất văn bản: to_trinh(1), khang_nghi(2), bo_khang_nghi(3), thong_bao(4), "
            "bo_tra_loi_don(5), da_phuong_an(6/all), da_phuong_an_to_trinh, trung_gian(7), bao_cao_6_buoc(8)"
        ),
    )
    parser.add_argument("--case-slug", default="", help="Tên viết tắt vụ việc (dùng đặt tên thư mục con và file)")
    parser.add_argument("--with-report", action="store_true", help="Xuất kèm Báo cáo toàn diện 6 bước")
    parser.add_argument("--dry-run", action="store_true", help="Chỉ kiểm tra cấu trúc dữ liệu, không ghi file")
    parser.add_argument("--allow-draft", action="store_true", help="Cho phép xuất bản nháp khi còn thẻ [CẦN ĐIỀN...]")
    parser.add_argument("--keep-temp", action="store_true", help="Giữ lại file payload tạm và cache ảnh PDF scan (rendered_cache) sau khi chạy xong")
    parser.add_argument("--sync-index", action="store_true", help="Đồng bộ lại mục lục 03_Ket_qua_Xu_ly/README.md theo thư mục hiện có")
    args = parser.parse_args()

    if args.sync_index:
        update_output_readme()
        print(f"[SUCCESS] Đã đồng bộ lại mục lục hồ sơ tại: {os.path.join(OUTPUT_ROOT_DIR, 'README.md')}")
        return

    if not args.payload or not args.option:
        parser.error("Cần truyền đầy đủ --payload và --option (hoặc dùng --sync-index).")

    if not os.path.exists(args.payload):
        print(f"[ERROR] Không tìm thấy file payload: {args.payload}")
        sys.exit(1)

    with open(args.payload, "r", encoding="utf-8") as f:
        raw_data = json.load(f)

    data = ps.normalize_payload(raw_data)
    meta = data["metadata"]
    ds = data["duong_su"]

    case_slug = du.slugify_vn(args.case_slug.strip())
    if not case_slug:
        ng_don = ds["nguyen_don"][0].get("ho_ten", "") if ds.get("nguyen_don") else ""
        bi_don = ds["bi_don"][0].get("ho_ten", "") if ds.get("bi_don") else ""
        if ng_don and bi_don:
            clean_nd = re.sub(r"^(Ông|Bà|Anh|Chị|Cụ)\s+", "", ng_don, flags=re.IGNORECASE)
            clean_bd = re.sub(r"^(Ông|Bà|Anh|Chị|Cụ)\s+", "", bi_don, flags=re.IGNORECASE)
            case_slug = du.slugify_vn(f"{clean_nd}_{clean_bd}") or "Vu_an"
        else:
            case_slug = "Vu_an"

    case_base_name = _strip_num_prefix(case_slug)
    if not case_base_name.startswith("Vu_"):
        case_base_name = f"Vu_{case_base_name}"
    file_slug = re.sub(r"^Vu_", "", case_base_name) or "Vu_an"
    case_dir = sync_case_folder_order(case_base_name, dry_run=args.dry_run)

    file_to_trinh = os.path.join(case_dir, f"To_trinh_{file_slug}.docx")
    file_khang_nghi = os.path.join(case_dir, f"Quyet_dinh_Khang_nghi_{file_slug}.docx")
    file_thong_bao = os.path.join(case_dir, f"Thong_bao_Giai_quyet_don_{file_slug}.docx")
    file_6step = os.path.join(case_dir, f"Bao_cao_Nghien_cuu_6_buoc_{file_slug}.docx")
    loai_vbtg = du.slugify_vn((data.get("van_ban_trung_gian") or {}).get("loai_van_ban") or "Van_ban_trung_gian")
    file_vbtg = os.path.join(case_dir, f"{loai_vbtg}_{file_slug}.docx")

    mode = OPTION_ALIASES[args.option]
    exported_files = []
    export_succeeded = False
    snap_path = None

    try:
        if mode in ("da_phuong_an", "da_phuong_an_to_trinh") or (
            mode == "to_trinh" and len(data.get("phuong_an_list") or []) >= 2
        ):
            only_tt = (mode in ("da_phuong_an_to_trinh", "to_trinh"))
            label = "Tờ trình chi tiết từng phương án" if only_tt else "Trọn bộ các phương án đã chọn"
            print(f"[MULTI] Đang xuất {label}...")
            exported_files.extend(
                export_multi_options(
                    data, case_dir, file_slug,
                    only_to_trinh=only_tt,
                    dry_run=args.dry_run,
                    allow_draft=args.allow_draft,
                )
            )
        else:
            if mode in ("to_trinh", "bo_khang_nghi", "bo_tra_loi_don"):
                print("[1] Đang xuất Tờ trình chi tiết...")
                export_to_trinh.build_to_trinh(data, file_to_trinh, dry_run=args.dry_run, allow_draft=args.allow_draft)
                exported_files.append(file_to_trinh)

            if mode in ("khang_nghi", "bo_khang_nghi"):
                print("[2] Đang xuất Quyết định Kháng nghị...")
                kn_data = ps.build_khang_nghi_payload(data)
                export_khang_nghi.build_khang_nghi(kn_data, file_khang_nghi, dry_run=args.dry_run, allow_draft=args.allow_draft)
                exported_files.append(file_khang_nghi)

            if mode in ("thong_bao", "bo_tra_loi_don"):
                print("[3] Đang xuất Thông báo giải quyết đơn (Trả lời đơn)...")
                build_thong_bao(data, file_thong_bao, dry_run=args.dry_run, allow_draft=args.allow_draft)
                exported_files.append(file_thong_bao)

            if mode == "trung_gian":
                print("[4] Đang xuất Văn bản trung gian / Early Exit...")
                build_van_ban_trung_gian(data, file_vbtg, dry_run=args.dry_run, allow_draft=args.allow_draft)
                exported_files.append(file_vbtg)

        if mode == "bao_cao_6_buoc" or args.with_report:
            print("[R] Đang xuất Báo cáo toàn diện 6 bước...")
            full_md = ps.payload_to_6step_markdown(data)
            export_6step_report.build_doc_from_markdown(
                full_md,
                file_6step,
                title_case=meta.get("tieu_de_vu_an") or meta.get("quan_he_tranh_chap", "BÁO CÁO TOÀN DIỆN 6 BƯỚC"),
                subtitle=ps.format_ban_an_subtitle(meta),
                dry_run=args.dry_run,
                don_vi_trinh=meta.get("don_vi_trinh", ps.DEFAULT_DON_VI),
                thu_tuc=meta.get("thu_tuc", "GIÁM ĐỐC THẨM"),
                allow_draft=args.allow_draft,
            )
            exported_files.append(file_6step)

        if not args.dry_run:
            _verify_cross_document_consistency(exported_files, data)
            update_output_readme()
            snap_path = _save_case_snapshot(data, file_slug)

        export_succeeded = True
        mode_label = "DRY-RUN HỢP LỆ" if args.dry_run else "HOÀN TẤT THÀNH CÔNG"
        print("\n" + "=" * 50)
        print(f"[{mode_label}] {len(exported_files)} văn bản Word (.docx) tại {case_dir}:")
        for f in exported_files:
            print(f"  - {f}")
        if snap_path:
            print(f"[SNAPSHOT] Đã lưu bản sao dữ liệu cho Giai đoạn 2 tại: {snap_path}")
        print("=" * 50)

    finally:
        if export_succeeded and not args.keep_temp and not args.dry_run:
            if os.path.exists(args.payload) and is_safe_temp_payload(args.payload, snap_path):
                try:
                    os.remove(args.payload)
                    print(f"[CLEANUP] Đã xóa an toàn file payload tạm: {args.payload}")
                except OSError as e:
                    print(f"[WARN] Không thể xóa file payload tạm ({args.payload}): {e}")
            _cleanup_rendered_cache()


if __name__ == "__main__":
    main()
