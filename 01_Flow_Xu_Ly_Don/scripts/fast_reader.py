# -*- coding: utf-8 -*-
"""
fast_reader.py - Bộ công cụ đọc & trích xuất siêu tốc cho mọi định dạng hồ sơ:
- Word (.docx): Trích xuất Header/Footer, văn bản, Textbox và bảng biểu lồng đa cấp (chống lặp ô gộp).
- Excel (.xlsx): Trích xuất các sheet (có kiểm tra tên sheet & giới hạn --max-rows).
- PDF có text layer & Hybrid PDF: Trích xuất text siêu tốc, tự động cảnh báo từng trang scan ảnh
  ẩn bên trong PDF gộp (Hybrid PDF) để không bỏ sót chứng cứ viết tay/scan.
- PDF Scan (ảnh): Xuất ảnh màu JPEG chất lượng cao (Q85, nhẹ hơn PNG 5-8 lần, giữ nguyên dấu đỏ/sơ đồ),
  hỗ trợ tùy chọn --format png --dpi 200 cho trang chữ siêu nhỏ, tái sử dụng cache theo mtime+thông số,
  và render đa luồng an toàn (mỗi luồng mở handle PyMuPDF độc lập).
"""
import argparse
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
import hashlib
import os
import re
import shutil
import sys
import threading
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from core import paths_config as cfg
from core import docx_utils as du

du.ensure_utf8_stdout()

SCRIPTS_DIR = cfg.SCRIPTS_DIR
DEFAULT_CACHE_ROOT = cfg.RENDERED_CACHE_DIR
GRID_SPEC_RE = re.compile(r"^([1-6])x([1-6])$", re.IGNORECASE)


def _build_enhance_lut(black_pt=25, white_pt=230, gamma=1.25):
    """Tạo bảng tra 256 byte tăng tương phản bản scan mờ/ố vàng (giữ nguyên màu dấu đỏ & chữ xanh)."""
    span = max(1, white_pt - black_pt)
    lut = bytearray(256)
    for v in range(256):
        if v <= black_pt:
            lut[v] = 0
        elif v >= white_pt:
            lut[v] = 255
        else:
            norm = (v - black_pt) / span
            lut[v] = min(255, max(0, int(round((norm ** gamma) * 255))))
    return bytes(lut)


ENHANCE_LUT = _build_enhance_lut()


def _parse_grid_spec(grid_str):
    """Phân giải chuỗi lưới (VD: '3x2') thành (cols, rows)."""
    if not grid_str:
        return None
    m = GRID_SPEC_RE.match(str(grid_str).strip())
    if not m:
        raise ValueError(f"Định dạng --grid không hợp lệ ('{grid_str}'). Hãy dùng dạng CxR từ 1x1 đến 6x6 (VD: 3x2).")
    return int(m.group(1)), int(m.group(2))


def _is_blank_page(page, dark_threshold=200, min_dark_ratio=0.002):
    """Kiểm tra trang PDF scan có phải trang trắng không (bỏ qua 8% viền đen máy scan)."""
    import pymupdf

    if len(page.get_text().strip()) > 0:
        return False
    rect = page.rect
    if rect.width <= 0 or rect.height <= 0:
        return True
    clip = pymupdf.Rect(
        rect.x0 + rect.width * 0.08,
        rect.y0 + rect.height * 0.08,
        rect.x1 - rect.width * 0.08,
        rect.y1 - rect.height * 0.08,
    )
    pix = page.get_pixmap(dpi=24, colorspace=pymupdf.csGRAY, clip=clip, alpha=False)
    samples = pix.samples
    total_px = len(samples)
    if total_px == 0:
        return True
    counts = Counter(samples)
    dark_px = sum(cnt for val, cnt in counts.items() if val < dark_threshold)
    return (dark_px / total_px) < min_dark_ratio


def _effective_page_size(page, rotate=0):
    """Trả về (width, height) thực tế của trang sau khi xoay 0/90/180/270 độ."""
    w, h = page.rect.width, page.rect.height
    if rotate in (90, 270):
        return h, w
    return w, h


def _build_render_chunks(doc, target_pages, stitch, grid_dims, rotate, split_landscape):
    """Gom nhóm trang cần render (hỗ trợ chế độ lưới --grid và tự tách trang ngang A3/Sổ đỏ)."""
    if grid_dims:
        per_page = grid_dims[0] * grid_dims[1]
        return [target_pages[i:i + per_page] for i in range(0, len(target_pages), per_page)]

    if stitch <= 1 or not split_landscape:
        return [target_pages[i:i + stitch] for i in range(0, len(target_pages), stitch)]

    chunks = []
    buf = []
    for pno in target_pages:
        eff_w, eff_h = _effective_page_size(doc[pno], rotate)
        if eff_w > eff_h * 1.05:
            if buf:
                chunks.append(buf)
                buf = []
            chunks.append([pno])
        else:
            buf.append(pno)
            if len(buf) == stitch:
                chunks.append(buf)
                buf = []
    if buf:
        chunks.append(buf)
    return chunks


def _escape_md_cell(val):
    return str(val or "").replace("\r", "").replace("\n", " ").replace("|", "\\|").strip()


_extract_para_text = du.extract_para_text


def _extract_table_markdown(tbl, depth=0):
    """Trích xuất bảng Word sang Markdown, chống lặp ô gộp ngang và hỗ trợ bảng lồng."""
    lines = ["\n[BẢNG BIỂU]" if depth == 0 else "\n[BẢNG LỒNG]"]
    rows_data = []
    nested_blocks = []

    for row in tbl.rows:
        row_vals = []
        seen_tcs = set()
        for cell in row.cells:
            tc = cell._tc
            if tc in seen_tcs:
                continue
            seen_tcs.add(tc)
            cell_paras = [t for t in (_extract_para_text(p._p) for p in cell.paragraphs) if t]
            row_vals.append(_escape_md_cell(" ".join(cell_paras)))
            for ntbl in cell.tables:
                nested_blocks.append(_extract_table_markdown(ntbl, depth=depth + 1))
        if any(row_vals):
            rows_data.append(row_vals)

    if rows_data:
        max_cols = max(len(r) for r in rows_data)
        norm_rows = [r + [""] * (max_cols - len(r)) for r in rows_data]
        lines.append("| " + " | ".join(norm_rows[0]) + " |")
        lines.append("| " + " | ".join(["---"] * max_cols) + " |")
        for r in norm_rows[1:]:
            lines.append("| " + " | ".join(r) + " |")

    for nb in nested_blocks:
        lines.append(nb)
    lines.append("[HẾT BẢNG]\n" if depth == 0 else "[HẾT BẢNG LỒNG]\n")
    return "\n".join(lines)


def _extract_textbox_lines(element):
    """Trích xuất văn bản bên trong Textbox (w:txbxContent) nếu có (bỏ delText/instrText)."""
    from docx.oxml.ns import qn
    texts = []
    for txbx in element.findall(".//" + qn("w:txbxContent")):
        for p_el in txbx.findall(".//" + qn("w:p")):
            joined = du.extract_para_text(p_el, skip_txbx=False)
            if joined:
                texts.append(joined)
    return texts


def read_docx(file_path):
    import docx
    doc = docx.Document(file_path)
    output = [f"# NỘI DUNG TÀI LIỆU WORD: {os.path.basename(file_path)}\n"]

    # 1. Header / Footer (đủ 6 loại: mặc định, trang đầu, trang chẵn — kể cả bảng trong header/footer)
    seen_hf = set()
    hf_lines = []
    for sec in doc.sections:
        for label, hf in (
            ("Header", sec.header),
            ("Header (Trang đầu)", sec.first_page_header),
            ("Header (Trang chẵn)", sec.even_page_header),
            ("Footer", sec.footer),
            ("Footer (Trang đầu)", sec.first_page_footer),
            ("Footer (Trang chẵn)", sec.even_page_footer),
        ):
            if hf is None:
                continue
            try:
                hf_el = hf._element
            except Exception:
                continue
            if hf_el in seen_hf:
                continue
            seen_hf.add(hf_el)
            para_txts = [t for t in (_extract_para_text(p._p) for p in hf.paragraphs) if t]
            tbl_txts = [_extract_table_markdown(ntbl, depth=0) for ntbl in hf.tables]
            parts = []
            if para_txts:
                parts.append(" | ".join(para_txts))
            if tbl_txts:
                parts.extend(tbl_txts)
            if parts:
                hf_lines.append(f"- [{label}]: " + "\n".join(parts))
    if hf_lines:
        output.append("[ĐẦU TRANG / CHÂN TRANG]")
        output.extend(hf_lines)
        output.append("")

    # 2. Đọc tuần tự đoạn văn, bảng (kể cả bảng lồng) và Textbox trong cả đoạn văn lẫn bảng
    seen_txbx = set()
    for element in doc.element.body:
        tag = element.tag.split("}")[-1] if "}" in element.tag else element.tag
        if tag == "p":
            text = _extract_para_text(element)
            if text:
                output.append(text)
            for tb_line in _extract_textbox_lines(element):
                if tb_line not in seen_txbx:
                    seen_txbx.add(tb_line)
                    output.append(f"[TEXTBOX] {tb_line}")
        elif tag == "tbl":
            tbl = docx.table.Table(element, doc)
            output.append(_extract_table_markdown(tbl, depth=0))
            for tb_line in _extract_textbox_lines(element):
                if tb_line not in seen_txbx:
                    seen_txbx.add(tb_line)
                    output.append(f"[TEXTBOX] {tb_line}")

    return "\n".join(output)


def read_xlsx(file_path, sheet_name=None, max_rows=500):
    import openpyxl
    wb = openpyxl.load_workbook(file_path, data_only=True)
    try:
        output = [f"# NỘI DUNG FILE EXCEL: {os.path.basename(file_path)}\n"]

        if sheet_name:
            if sheet_name not in wb.sheetnames:
                raise ValueError(
                    f"Không tìm thấy sheet '{sheet_name}'. Các sheet hiện có: {wb.sheetnames}"
                )
            target_sheets = [wb[sheet_name]]
        else:
            target_sheets = wb.worksheets

        for sheet in target_sheets:
            output.append(f"## Sheet: {sheet.title} (Tổng {sheet.max_row} dòng, {sheet.max_column} cột)")
            clean_rows = []
            for r in sheet.iter_rows(values_only=True):
                if any(cell is not None and str(cell).strip() != "" for cell in r):
                    clean_rows.append([_escape_md_cell(c) if c is not None else "" for c in r])

            if not clean_rows:
                output.append("*(Sheet rỗng)*\n")
                continue

            display_rows = clean_rows[:max_rows]
            header = display_rows[0]
            output.append("| " + " | ".join(header) + " |")
            output.append("| " + " | ".join(["---"] * len(header)) + " |")
            for r in display_rows[1:]:
                output.append("| " + " | ".join(r) + " |")

            if len(clean_rows) > max_rows:
                output.append(f"\n*(Đã cắt bớt {len(clean_rows) - max_rows} dòng phía dưới — dùng `--max-rows` để xem thêm)*")
            output.append("\n")

        return "\n".join(output)
    finally:
        wb.close()


def parse_page_ranges(range_str, total_pages):
    """Phân giải chuỗi range như '1-3,160-166' thành danh sách 0-indexed page numbers."""
    pages = set()
    for part in range_str.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            s_str, e_str = part.split("-", 1)
            s = max(1, int(s_str.strip()))
            e = min(total_pages, int(e_str.strip()))
            if s > e:
                s, e = e, s
            for p in range(s, e + 1):
                pages.add(p - 1)
        else:
            p = int(part.strip())
            if 1 <= p <= total_pages:
                pages.add(p - 1)
    return sorted(pages)


def _compress_page_numbers(one_indexed_pages):
    """Gom danh sách trang [5,6,7,12,13] thành chuỗi gọn '5-7,12-13'."""
    if not one_indexed_pages:
        return ""
    pages = sorted(set(one_indexed_pages))
    ranges = []
    start = prev = pages[0]
    for p in pages[1:]:
        if p == prev + 1:
            prev = p
        else:
            ranges.append(f"{start}-{prev}" if start != prev else str(start))
            start = prev = p
    ranges.append(f"{start}-{prev}" if start != prev else str(start))
    return ",".join(ranges)


def _render_single_chunk(doc, chunk, out_file, dpi, img_format, quality, grayscale,
                         rotate=0, enhance=False, grid_dims=None, label_pages=True, max_width=0):
    """Render 1 trang, ghép ngang (--stitch) hoặc ghép lưới (--grid), có nhãn trang, xoay & tăng tương phản."""
    import pymupdf

    cs = pymupdf.csGRAY if grayscale else pymupdf.csRGB
    header_h = 18.0 if label_pages else 0.0

    if grid_dims:
        cols, rows = grid_dims
        eff_sizes = [_effective_page_size(doc[pno], rotate) for pno in chunk]
        cell_w = max(w for w, _ in eff_sizes)
        cell_h = max(h for _, h in eff_sizes)
        total_w = cols * cell_w
        total_h = rows * (cell_h + header_h)
        eff_dpi = max(60, int(max_width * 72.0 / total_w)) if (max_width > 0 and total_w * dpi / 72.0 > max_width) else dpi

        comb_doc = pymupdf.open()
        try:
            comb_page = comb_doc.new_page(width=total_w, height=total_h)
            for idx, pno in enumerate(chunk):
                r_idx = idx // cols
                c_idx = idx % cols
                x0 = c_idx * cell_w
                y0 = r_idx * (cell_h + header_h)
                if label_pages:
                    bar_rect = pymupdf.Rect(x0, y0, x0 + cell_w, y0 + header_h)
                    comb_page.draw_rect(bar_rect, color=(0.75, 0.75, 0.75), fill=(0.95, 0.96, 0.98), width=0.8)
                    comb_page.insert_text((x0 + 6, y0 + header_h - 4.5), f"Trang {pno + 1}", fontsize=11, fontname="hebo", color=(0.78, 0.1, 0.1))
                content_rect = pymupdf.Rect(x0 + 1, y0 + header_h + 1, x0 + cell_w - 1, y0 + header_h + cell_h - 1)
                comb_page.show_pdf_page(content_rect, doc, pno, rotate=rotate, keep_proportion=True)
                comb_page.draw_rect(pymupdf.Rect(x0, y0, x0 + cell_w, y0 + header_h + cell_h), color=(0.75, 0.75, 0.75), width=0.8)
            pix = comb_page.get_pixmap(dpi=eff_dpi, colorspace=cs, alpha=False)
        finally:
            comb_doc.close()
    elif len(chunk) > 1:
        eff_sizes = [_effective_page_size(doc[pno], rotate) for pno in chunk]
        total_w = sum(w for w, _ in eff_sizes)
        max_h = max(h for _, h in eff_sizes)
        eff_dpi = max(60, int(max_width * 72.0 / total_w)) if (max_width > 0 and total_w * dpi / 72.0 > max_width) else dpi

        comb_doc = pymupdf.open()
        try:
            comb_page = comb_doc.new_page(width=total_w, height=max_h + header_h)
            x_cursor = 0.0
            for idx, (pno, (pw, ph)) in enumerate(zip(chunk, eff_sizes)):
                if label_pages:
                    bar_rect = pymupdf.Rect(x_cursor, 0, x_cursor + pw, header_h)
                    comb_page.draw_rect(bar_rect, color=None, fill=(0.95, 0.96, 0.98))
                    comb_page.insert_text((x_cursor + 8, header_h - 4.5), f"Trang {pno + 1}", fontsize=11, fontname="hebo", color=(0.78, 0.1, 0.1))
                target_rect = pymupdf.Rect(x_cursor, header_h, x_cursor + pw, header_h + ph)
                comb_page.show_pdf_page(target_rect, doc, pno, rotate=rotate, keep_proportion=True)
                if idx > 0 and label_pages:
                    comb_page.draw_line((x_cursor, 0), (x_cursor, max_h + header_h), color=(0.78, 0.2, 0.2), width=1.2)
                x_cursor = x_cursor + pw
            pix = comb_page.get_pixmap(dpi=eff_dpi, colorspace=cs, alpha=False)
        finally:
            comb_doc.close()
    else:
        eff_w, _ = _effective_page_size(doc[chunk[0]], rotate)
        eff_dpi = max(60, int(max_width * 72.0 / eff_w)) if (max_width > 0 and eff_w * dpi / 72.0 > max_width) else dpi
        if rotate == 0:
            pix = doc[chunk[0]].get_pixmap(dpi=eff_dpi, colorspace=cs, alpha=False)
        else:
            mat = pymupdf.Matrix(eff_dpi / 72.0, eff_dpi / 72.0).prerotate(rotate)
            pix = doc[chunk[0]].get_pixmap(matrix=mat, colorspace=cs, alpha=False)

    if enhance:
        pix = pymupdf.Pixmap(pix.colorspace, pix.width, pix.height, pix.samples.translate(ENHANCE_LUT), False)

    if img_format == "jpg":
        pix.save(out_file, jpg_quality=quality)
    else:
        pix.save(out_file)


def read_pdf(file_path, pages_str=None, search_keyword=None, render_images=False,
             stitch=2, dpi=None, out_dir=None, img_format="jpg", quality=85,
             grayscale=False, workers=None, force=False,
             rotate=0, enhance=False, skip_blank=False, grid=None,
             label_pages=True, split_landscape=True, max_width=None):
    import pymupdf

    img_format = (img_format or "jpg").strip().lower()
    if img_format not in ("jpg", "png"):
        img_format = "jpg"
    quality = max(50, min(95, int(quality or 85)))
    stitch = max(1, int(stitch or 2))
    rotate = int(rotate or 0) % 360
    if rotate not in (0, 90, 180, 270):
        raise ValueError(f"Góc xoay --rotate không hợp lệ ({rotate}). Chỉ hỗ trợ: 0, 90, 180, 270.")

    grid_dims = _parse_grid_spec(grid)
    if grid_dims:
        render_images = True
    if dpi is None:
        dpi = 75 if grid_dims else 135
    dpi = max(50, int(dpi))
    if max_width is None:
        max_width = 2000 if (grid_dims or stitch > 1) else 0
    max_width = max(0, int(max_width))

    doc = pymupdf.open(file_path)
    try:
        total_pages = len(doc)
        if total_pages == 0:
            return f"[WARN] File PDF rỗng (0 trang): {file_path}"

        if pages_str:
            target_pages = parse_page_ranges(pages_str, total_pages)
            if not target_pages:
                return (
                    f"[WARN] Dải trang '{pages_str}' không hợp lệ hoặc nằm ngoài phạm vi "
                    f"1..{total_pages} của file: {file_path}"
                )
        else:
            target_pages = list(range(total_pages))

        # 1. Kiểm tra tỷ lệ lớp chữ trên phạm vi xử lý (chính xác cả với Hybrid PDF)
        sample_indices = target_pages if len(target_pages) <= 40 else (
            target_pages[:15] + target_pages[len(target_pages) // 2 - 5 : len(target_pages) // 2 + 5] + target_pages[-15:]
        )
        text_count = sum(1 for pno in sample_indices if len(doc[pno].get_text().strip()) > 40)
        has_text_layer = (text_count / max(1, len(sample_indices))) > 0.4

        output = [
            f"================ BÁO CÁO PHÂN TÍCH PDF: {os.path.basename(file_path)} ================",
            f"- Tổng số trang : {total_pages} trang",
            f"- Định dạng     : {'PDF có lớp chữ số (Digital/Hybrid PDF)' if has_text_layer else 'PDF Scan ảnh (Scanned Document)'}",
            f"- Phạm vi xử lý : {len(target_pages)} trang ({pages_str or 'Toàn bộ'})",
        ]

        # Tìm kiếm từ khóa trong lớp chữ
        if search_keyword:
            kw = search_keyword.strip().lower()
            output.append(f"\n--- KẾT QUẢ TÌM KIẾM TỪ KHÓA: '{search_keyword}' ---")
            matches = 0
            scanned_pages = []
            for pno in range(total_pages):
                txt = doc[pno].get_text()
                if len(txt.strip()) <= 40 and doc[pno].get_images():
                    scanned_pages.append(pno + 1)
                if kw in txt.lower():
                    matches += 1
                    idx = txt.lower().find(kw)
                    snippet = txt[max(0, idx - 100):min(len(txt), idx + 200)].replace("\n", " ")
                    output.append(f"- Trang {pno + 1}: ...{snippet}...")
            if matches == 0:
                output.append("- Không tìm thấy từ khóa trong lớp chữ (hoặc file là PDF scan).")
            if scanned_pages:
                output.append(
                    f"\n[CẢNH BÁO HYBRID PDF] Có {len(scanned_pages)} trang scan ảnh không tìm được bằng từ khóa: "
                    f"trang {_compress_page_numbers(scanned_pages)}."
                )
            return "\n".join(output)

        # Trích xuất lớp chữ số (kèm phát hiện từng trang scan ẩn bên trong Hybrid PDF)
        if has_text_layer and not render_images:
            output.append("\n--- NỘI DUNG TRÍCH XUẤT TỪ LỚP CHỮ SỐ ---")
            scanned_in_target = []
            for pno in target_pages:
                page = doc[pno]
                txt = page.get_text().strip()
                output.append(f"\n=== [Trang {pno + 1} / {total_pages}] ===")
                if len(txt) <= 40 and page.get_images():
                    scanned_in_target.append(pno + 1)
                    output.append(txt if txt else "*(Trang scan ảnh không có lớp chữ — cần render ảnh để đọc!)*")
                else:
                    output.append(txt if txt else "*(Trang trống)*")

            if scanned_in_target:
                compact = _compress_page_numbers(scanned_in_target)
                output.append(
                    f"\n[CẢNH BÁO HYBRID PDF] Phát hiện {len(scanned_in_target)} trang scan ảnh ẩn trong phạm vi đọc "
                    f"(trang {compact}). Để không bỏ sót chứng cứ, hãy chạy thêm:\n"
                    f"  python 01_Flow_Xu_Ly_Don/scripts/fast_reader.py --input \"{file_path}\" --render --pages \"{compact}\" --stitch 2"
                )
            return "\n".join(output)

        # Tự động dọn thư mục cache ảnh cũ quá 14 ngày (tránh phình dung lượng ổ đĩa)
        prune_old_rendered_cache(max_age_days=14)

        # Lọc trang trắng (nếu bật --skip-blank cho hồ sơ scan 2 mặt)
        render_pages = target_pages
        if skip_blank:
            kept_pages = []
            blank_pages = []
            for pno in target_pages:
                if _is_blank_page(doc[pno]):
                    blank_pages.append(pno + 1)
                else:
                    kept_pages.append(pno)
            render_pages = kept_pages
            if blank_pages:
                output.append(f"- Bỏ qua trang trắng: {len(blank_pages)} trang (trang {_compress_page_numbers(blank_pages)})")
            if not render_pages:
                output.append("\n[INFO] Toàn bộ các trang trong phạm vi đều là trang trắng.")
                return "\n".join(output)

        # Render ảnh vào .temp/rendered_cache/<safe_name>_<hash8>/ (hash gồm đường dẫn + size + mtime chống cache cũ)
        if not out_dir:
            base_name = os.path.splitext(os.path.basename(file_path))[0].strip()
            safe_name = du.slugify_vn(base_name)[:32] or "pdf_pages"
            st = os.stat(file_path)
            sig = f"{os.path.abspath(file_path).lower()}|{st.st_size}|{st.st_mtime_ns}"
            path_hash = hashlib.md5(sig.encode("utf-8")).hexdigest()[:8]
            out_dir = os.path.join(DEFAULT_CACHE_ROOT, f"{safe_name}_{path_hash}")
        os.makedirs(out_dir, exist_ok=True)

        output.append(f"- Thư mục ảnh   : {out_dir}")

        # Chia nhóm trang & lập danh sách tác vụ (kèm tên file mã hóa tham số render)
        suffix_parts = [f"d{dpi}"]
        if img_format == "jpg":
            suffix_parts.append(f"q{quality}")
        if grayscale:
            suffix_parts.append("gray")
        if rotate:
            suffix_parts.append(f"rot{rotate}")
        if enhance:
            suffix_parts.append("enh")
        if grid_dims:
            suffix_parts.append(f"g{grid_dims[0]}x{grid_dims[1]}")
        if not label_pages:
            suffix_parts.append("nolbl")
        if max_width:
            suffix_parts.append(f"mw{max_width}")
        param_tag = "_".join(suffix_parts)

        chunks = _build_render_chunks(doc, render_pages, stitch, grid_dims, rotate, split_landscape)
        jobs = []
        for chunk in chunks:
            page_labels = [str(pno + 1) for pno in chunk]
            if len(chunk) > 3:
                fname = f"grid_{chunk[0] + 1}_to_{chunk[-1] + 1}_{param_tag}.{img_format}"
                label = f"Trang {_compress_page_numbers([p + 1 for p in chunk])}"
            elif len(chunk) > 1:
                fname = f"pages_{'_'.join(page_labels)}_{param_tag}.{img_format}"
                label = f"Trang {', '.join(page_labels)}"
            else:
                fname = f"page_{chunk[0] + 1:03d}_{param_tag}.{img_format}"
                label = f"Trang {chunk[0] + 1}"
            out_file = os.path.join(out_dir, fname)
            is_cached = (not force) and os.path.exists(out_file) and os.path.getsize(out_file) > 0
            jobs.append((chunk, out_file, label, is_cached))

        pending = [j for j in jobs if not j[3]]
        cached_count = len(jobs) - len(pending)

        if pending:
            if workers is not None:
                max_workers = max(1, min(int(workers), len(pending)))
            elif len(pending) >= 12:
                max_workers = min(4, max(2, os.cpu_count() or 2))
            else:
                max_workers = 1

            if max_workers == 1:
                for chunk, out_file, _label, _cached in pending:
                    _render_single_chunk(
                        doc, chunk, out_file, dpi, img_format, quality, grayscale,
                        rotate=rotate, enhance=enhance, grid_dims=grid_dims,
                        label_pages=label_pages, max_width=max_width,
                    )
            else:
                # Mỗi luồng giữ 01 handle pymupdf.Document độc lập (đảm bảo thread-safe 100%)
                tls = threading.local()
                opened_docs = []
                lock = threading.Lock()

                def _worker(job):
                    chunk, out_file, _label, _cached = job
                    w_doc = getattr(tls, "doc", None)
                    if w_doc is None:
                        w_doc = pymupdf.open(file_path)
                        tls.doc = w_doc
                        with lock:
                            opened_docs.append(w_doc)
                    _render_single_chunk(
                        w_doc, chunk, out_file, dpi, img_format, quality, grayscale,
                        rotate=rotate, enhance=enhance, grid_dims=grid_dims,
                        label_pages=label_pages, max_width=max_width,
                    )

                try:
                    with ThreadPoolExecutor(max_workers=max_workers) as pool:
                        list(pool.map(_worker, pending))
                finally:
                    for w_doc in opened_docs:
                        try:
                            w_doc.close()
                        except Exception:
                            pass

        total_bytes = sum(os.path.getsize(j[1]) for j in jobs if os.path.exists(j[1]))
        fmt_desc = f"{img_format.upper()}" + (f" Q{quality}" if img_format == "jpg" else "") + (" xám" if grayscale else " màu")
        mode_desc = f"Lưới {grid_dims[0]}x{grid_dims[1]}" if grid_dims else f"Ghép {stitch} trang/ảnh"
        extras = []
        if rotate:
            extras.append(f"Xoay {rotate}°")
        if enhance:
            extras.append("Tăng nét")
        extra_str = (", " + ", ".join(extras)) if extras else ""
        cache_note = f", tái sử dụng cache {cached_count}/{len(jobs)}" if cached_count else ""
        output.append(
            f"\n[THÀNH CÔNG] {len(jobs)} file ảnh tối ưu ({fmt_desc}, DPI={dpi}, {mode_desc}{extra_str}, "
            f"tổng {total_bytes / 1024:.0f} KB{cache_note}):"
        )
        for _chunk, fpath, label, is_cached in jobs:
            sz_kb = os.path.getsize(fpath) / 1024 if os.path.exists(fpath) else 0
            tag = " [cache]" if is_cached else ""
            output.append(f"  + {label} ({sz_kb:.0f} KB{tag}): {fpath}")

        output.append("\n[GỢI Ý ĐỌC CHO AI AGENT]: Hãy gọi lệnh đọc các file ảnh trên ĐỒNG THỜI trong 1 turn (batch read) để tiết kiệm 80% thời gian!")
        return "\n".join(output)
    finally:
        doc.close()


def prune_old_rendered_cache(max_age_days=14):
    """Tự động dọn các thư mục cache ảnh scan đã cũ quá max_age_days ngày."""
    if not os.path.exists(DEFAULT_CACHE_ROOT):
        return 0
    cutoff = time.time() - max_age_days * 86400
    removed = 0
    try:
        for entry in os.listdir(DEFAULT_CACHE_ROOT):
            full = os.path.join(DEFAULT_CACHE_ROOT, entry)
            try:
                if os.path.getmtime(full) < cutoff:
                    if os.path.isdir(full):
                        shutil.rmtree(full, ignore_errors=True)
                    else:
                        os.remove(full)
                    removed += 1
            except OSError:
                pass
    except OSError:
        pass
    return removed


def clean_rendered_cache():
    """Dọn sạch toàn bộ ảnh render tạm trong scripts/.temp/rendered_cache/."""
    if os.path.exists(DEFAULT_CACHE_ROOT):
        shutil.rmtree(DEFAULT_CACHE_ROOT, ignore_errors=True)
        print(f"[CLEANUP] Đã dọn sạch cache ảnh render: {DEFAULT_CACHE_ROOT}")
    else:
        print("[INFO] Thư mục cache ảnh render hiện đang trống.")


def main():
    parser = argparse.ArgumentParser(description="fast_reader: Bộ đọc siêu tốc Word, Excel, PDF và Ảnh")
    parser.add_argument("--input", "-i", help="Đường dẫn file cần đọc (.docx, .xlsx, .pdf, ảnh)")
    parser.add_argument("--pages", "-p", help="Dải trang PDF cần đọc (VD: '1-3,160-166')")
    parser.add_argument("--search", "-s", help="Tìm kiếm từ khóa trong PDF")
    parser.add_argument("--render", "-r", action="store_true", help="Ép render ảnh cho PDF")
    parser.add_argument("--stitch", type=int, default=2, help="Số trang ghép vào 1 ảnh (mặc định 2)")
    parser.add_argument("--grid", help="Chế độ lưới định vị mục lục (VD: '3x2' = 6 trang/ảnh để quét nhanh file dày)")
    parser.add_argument("--dpi", type=int, default=None, help="Độ phân giải DPI (mặc định 135; 75 cho --grid)")
    parser.add_argument("--format", choices=["jpg", "png"], default="jpg", help="Định dạng ảnh render (mặc định jpg chất lượng cao; dùng png cho sơ đồ chữ siêu nhỏ)")
    parser.add_argument("--quality", type=int, default=85, help="Chất lượng nén JPEG từ 50-95 (mặc định 85)")
    parser.add_argument("--grayscale", action="store_true", help="Chuyển ảnh sang thang xám (mặc định giữ nguyên ảnh màu RGB)")
    parser.add_argument("--rotate", type=int, choices=[0, 90, 180, 270], default=0, help="Xoay trang PDF scan (0, 90, 180, 270 độ)")
    parser.add_argument("--enhance", action="store_true", help="Tăng tương phản bản scan/photo mờ (vẫn giữ màu dấu đỏ)")
    parser.add_argument("--skip-blank", action="store_true", help="Tự động bỏ qua trang trắng khi scan 2 mặt")
    parser.add_argument("--no-page-label", action="store_true", help="Tắt thanh nhãn số trang & vạch phân cách khi ghép ảnh")
    parser.add_argument("--no-split-landscape", action="store_true", help="Không tự tách riêng trang nằm ngang (A3/Sổ đỏ) khi ghép đôi")
    parser.add_argument("--max-width", type=int, default=None, help="Giới hạn bề rộng ảnh tối đa (px) để tránh nén mờ (mặc định 2000 khi ghép, 0 khi 1 trang)")
    parser.add_argument("--workers", type=int, default=None, help="Số luồng render song song (mặc định tự tối ưu theo CPU, tối đa 4)")
    parser.add_argument("--force", action="store_true", help="Ép render lại kể cả khi đã có file trong cache")
    parser.add_argument("--out-dir", "-o", help="Thư mục lưu ảnh render")
    parser.add_argument("--sheet", help="Tên sheet Excel cần đọc")
    parser.add_argument("--max-rows", type=int, default=500, help="Số dòng tối đa mỗi sheet Excel (mặc định 500)")
    parser.add_argument("--clean-cache", action="store_true", help="Dọn sạch thư mục .temp/rendered_cache/")
    args = parser.parse_args()

    if args.clean_cache:
        clean_rendered_cache()
        if not args.input:
            return

    if not args.input:
        parser.error("Cần truyền --input <file> (hoặc dùng --clean-cache).")

    input_path = os.path.abspath(args.input)
    if not os.path.exists(input_path):
        print(f"[ERROR] Không tìm thấy file: {input_path}")
        sys.exit(1)

    ext = os.path.splitext(input_path)[1].lower()

    if ext == ".docx":
        print(read_docx(input_path))
    elif ext == ".doc":
        print(
            f"[ERROR] File '{os.path.basename(input_path)}' là định dạng Word 97-2003 (.doc) mà python-docx không đọc trực tiếp được.\n"
            "👉 Vui lòng mở bằng Word và Lưu thành .docx hoặc .pdf trước khi đọc."
        )
        sys.exit(1)
    elif ext == ".xlsx":
        print(read_xlsx(input_path, sheet_name=args.sheet, max_rows=args.max_rows))
    elif ext == ".xls":
        print(
            f"[ERROR] File '{os.path.basename(input_path)}' là định dạng Excel 97-2003 (.xls) mà openpyxl không đọc trực tiếp được.\n"
            "👉 Vui lòng mở bằng Excel và Lưu thành .xlsx trước khi đọc."
        )
        sys.exit(1)
    elif ext == ".pdf":
        print(read_pdf(
            input_path,
            pages_str=args.pages,
            search_keyword=args.search,
            render_images=args.render,
            stitch=args.stitch,
            dpi=args.dpi,
            out_dir=args.out_dir,
            img_format=args.format,
            quality=args.quality,
            grayscale=args.grayscale,
            workers=args.workers,
            force=args.force,
            rotate=args.rotate,
            enhance=args.enhance,
            skip_blank=args.skip_blank,
            grid=args.grid,
            label_pages=not args.no_page_label,
            split_landscape=not args.no_split_landscape,
            max_width=args.max_width,
        ))
    else:
        print(f"[INFO] Định dạng {ext} — nếu là file ảnh, hãy mở trực tiếp bằng công cụ đọc ảnh (read_file).")


if __name__ == "__main__":
    main()
