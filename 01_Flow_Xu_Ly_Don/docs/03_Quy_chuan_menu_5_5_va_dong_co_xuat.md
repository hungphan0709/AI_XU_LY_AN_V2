# QUY CHUẨN MENU ĐỘNG CHECKPOINT 5.5 & ĐỘNG CƠ XUẤT MASTER STEP 6
*(Tài liệu nghiệp vụ chuyên sâu phục vụ Bước 5.5 và Bước 6 của Hệ thống Xử lý Đơn TANDTC)*

---

## I. 4 Khung Menu Động Chuẩn Hóa Tại Checkpoint 5.5

Tại Checkpoint 5.5, sau khi trình bày Bảng Rà Soát Tiếng Việt 6 nhóm thông tin, AI Agent bắt buộc phải in **ĐÚNG 01 KHUNG MENU** phù hợp với phương án đã được Thẩm tra viên chốt ở Bước 5:

### 1. Kịch bản 1: Đã chốt phương án `KHÁNG NGHỊ`
```text
🛑 CHECKPOINT 5.5 — CHỌN VĂN BẢN CẦN XUẤT (Phương án: KHÁNG NGHỊ):
1. Chỉ Tờ trình chi tiết (đề xuất Kháng nghị — trình duyệt trước)
2. Chỉ Quyết định Kháng nghị (khi Tờ trình đã được chấp thuận)
3. Trọn bộ Phương án Kháng nghị (Tờ trình chi tiết + Quyết định Kháng nghị)
4. Chỉ Báo cáo 6 Bước (có thể ghép: "1+4", "3+4")
👉 Mời chọn số (1, 2, 3, 4 hoặc "1+4", "3+4").
```

### 2. Kịch bản 2: Đã chốt phương án `TRẢ LỜI ĐƠN`
```text
🛑 CHECKPOINT 5.5 — CHỌN VĂN BẢN CẦN XUẤT (Phương án: TRẢ LỜI ĐƠN):
1. Chỉ Tờ trình chi tiết (đề xuất Trả lời đơn — trình duyệt trước)
2. Chỉ Thông báo giải quyết đơn / Trả lời đơn (khi Tờ trình đã được chấp thuận)
3. Trọn bộ Phương án Trả lời đơn (Tờ trình chi tiết + Thông báo giải quyết đơn)
4. Chỉ Báo cáo 6 Bước (có thể ghép: "1+4", "3+4")
👉 Mời chọn số (1, 2, 3, 4 hoặc "1+4", "3+4").
```

### 3. Kịch bản 3: Đã chốt `NHIỀU PHƯƠNG ÁN` (Đa phương án 2, 3, 4...)
```text
🛑 CHECKPOINT 5.5 — CHỌN VĂN BẢN CẦN XUẤT (ĐA PHƯƠNG ÁN — tách thư mục con từng phương án):
1. Chỉ Tờ trình chi tiết (và/hoặc VB trung gian) cho TỪNG phương án đã chọn
2. Trọn bộ cho TẤT CẢ các phương án đã chọn (đủ Tờ trình + QĐ Kháng nghị / Thông báo / VB trung gian)
3. Trọn bộ tất cả phương án đã chọn + Báo cáo 6 Bước
4. Chỉ Báo cáo 6 Bước (tổng hợp đủ các phương án)
👉 Mời chọn số (1, 2, 3 hoặc 4).
```

### 4. Kịch bản 4: `Early Exit` (tại Bước 2) hoặc 01 phương án `TRUNG GIAN`
```text
🛑 CHECKPOINT 5.5 — CHỌN VĂN BẢN CẦN XUẤT (VĂN BẢN TRUNG GIAN / EARLY EXIT):
1. Văn bản trung gian (Chuyển đơn / Rút hồ sơ / Yêu cầu bổ sung / Báo cáo CQ chuyển đơn / Đính chính Đ268)
2. Văn bản trung gian + Báo cáo 6 Bước
👉 Mời chọn số (1 hoặc 2).
```

---

## II. Bảng Ánh Xạ Tham Số Động Cơ Master `export_dossier.py` (Bước 6)

Khi Thẩm tra viên chọn số tại Checkpoint 5.5, lệnh thực thi Bước 6 sẽ ánh xạ tương ứng vào tham số `--option`:

| Kịch bản 5.5 | Lựa chọn của User | Tham số `--option` | Tên văn bản đầu ra tương ứng |
| :--- | :---: | :--- | :--- |
| **KHÁNG NGHỊ** | `1` | `to_trinh` | `To_trinh_<slug>.docx` (đề xuất Kháng nghị) |
| | `2` | `khang_nghi` | `Quyet_dinh_Khang_nghi_<slug>.docx` |
| | `3` | `bo_khang_nghi` | Cả 2 file: Tờ trình + Quyết định Kháng nghị |
| | `4` | `bao_cao_6_buoc` | `Bao_cao_Nghien_cuu_6_buoc_<slug>.docx` |
| | `1+4` / `3+4` | `--option ... --with-report` | Xuất văn bản chính + Báo cáo 6 bước |
| **TRẢ LỜI ĐƠN** | `1` | `to_trinh` | `To_trinh_<slug>.docx` (đề xuất Trả lời đơn) |
| | `2` | `thong_bao` | `Thong_bao_Giai_quyet_don_<slug>.docx` |
| | `3` | `bo_tra_loi_don` | Cả 2 file: Tờ trình + Thông báo giải quyết đơn |
| | `4` | `bao_cao_6_buoc` | `Bao_cao_Nghien_cuu_6_buoc_<slug>.docx` |
| **ĐA PHƯƠNG ÁN** | `1` | `da_phuong_an_to_trinh` | Thư mục tách rời: `Phuong_an_A/To_trinh...`, `Phuong_an_B/To_trinh...` |
| | `2` | `da_phuong_an` | Trọn bộ văn bản cho từng phương án trong từng thư mục con |
| | `3` | `da_phuong_an --with-report`| Trọn bộ các phương án + Báo cáo 6 bước tổng hợp |
| | `4` | `bao_cao_6_buoc` | Báo cáo 6 bước tổng hợp đa phương án |
| **TRUNG GIAN** | `1` | `trung_gian` | `Van_ban_Trung_gian_<slug>.docx` |
| | `2` | `trung_gian --with-report` | Văn bản trung gian + Báo cáo 6 bước |

---

## III. Giao Thức Thực Thi 01 Turn Duy Nhất Tại Bước 6

1. **Thao tác 1 (`write_file`):** Ghi dữ liệu đã khóa ngầm vào `01_Flow_Xu_Ly_Don/scripts/.temp/payload_<ten_slug>.json` *(CẤM in JSON ra chat)*.
2. **Thao tác 2 (`run_command`):** Gọi duy nhất:
   ```bash
   python 01_Flow_Xu_Ly_Don/scripts/export_dossier.py --payload "01_Flow_Xu_Ly_Don/scripts/.temp/payload_<ten_slug>.json" --option <che_do> --case-slug "<ten_slug>" [--with-report]
   ```
3. `export_dossier.py` tự động:
   - Kiểm tra file-lock và placeholder sót.
   - Tạo thư mục `03_Ket_qua_Xu_ly/01_Vu_<ten_slug>/` (tự đảo số mới nhất `01_` lên đầu).
   - Xuất các file Word tương ứng chuẩn phôi XML gốc.
   - Lưu snapshot tái nạp Giai đoạn 2 vào `.temp/snapshots/<ten_slug>.json`.
   - Cập nhật mục lục `03_Ket_qua_Xu_ly/README.md`.
   - Xóa file payload tạm và dọn cache ảnh PDF scan (`rendered_cache/`) trong `.temp/` (giữ nguyên `snapshots/`).
