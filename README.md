# AI_XU_LY_AN
Hệ thống AI Hỗ trợ Thẩm tra viên & Thư ký Tòa án nhân dân tối cao (TANDTC) xử lý đơn khiếu nại, đề nghị giám đốc thẩm, tái thẩm.

## Bộ công cụ hỗ trợ siêu tốc (100% Portable & Offline):
1. **Động cơ xuất hồ sơ toàn diện All-in-One (`export_dossier.py`)**:
   - Xuất trọn gói Tờ trình chi tiết, Quyết định Kháng nghị, Thông báo giải quyết đơn, Văn bản trung gian và Báo cáo 6 bước (hỗ trợ cả đơn phương án lẫn đa phương án 2–4+ tách riêng thư mục con `Phuong_an_*`) trong < 1 giây qua 1 lệnh CLI duy nhất; tự lưu snapshot cho Giai đoạn 2 sau khi duyệt Tờ trình.
2. **Bộ đọc hồ sơ & tài liệu siêu tốc (`fast_reader.py`)**:
   - Trích xuất Word (`.docx` — đọc đủ cả chữ trong `<w:smartTag>` và bảng lồng), Excel (`.xlsx`), PDF chữ trong 0,2 – 1,4 giây.
   - Xử lý PDF scan 100–300 trang bằng cơ chế định vị trúng đích, ghép trang thông minh (`--stitch 2`) ra ảnh màu **JPEG chất lượng cao (Q85)** nhẹ hơn PNG 4–7 lần, tái sử dụng cache, đa luồng và tự dọn cache cũ quá 14 ngày.
3. **Bộ xuất Tờ trình Chánh án TANDTC (`export_to_trinh.py`)**:
   - Xuất file `.docx` chuẩn 100% phôi gốc (giữ 2 đường kẻ VML, lề, font Times New Roman, styles) trong < 1s.
4. **Bộ xuất Quyết định Kháng nghị GĐT / Tái thẩm (`export_khang_nghi.py`)**:
   - Xuất file `.docx` chuẩn bản phát hành gốc trong < 1s.
5. **Bộ xuất Báo cáo Toàn diện 6 bước (`export_6step_report.py`)**:
   - Xuất file `.docx` Báo cáo nghiên cứu hồ sơ từ Bước 1 đến Bước 6 (bảng ma trận, callout box, header TANDTC) trong < 1s.
6. **Động cơ Phôi Mẫu Word Trực Quan (`universal_visual_filler.py`)**:
   - Tự do mở trực tiếp phôi Word mẫu (`demo_phoi_to_trinh_truc_quan.docx`, `demo_phoi_khang_nghi_truc_quan.docx`, `demo_phoi_thong_bao_truc_quan.docx`) để chỉnh sửa kiểu dáng, thêm bớt mục bằng chuột; máy tự động rót dữ liệu trong < 0.1s mà không cần sửa bất kỳ dòng code nào.

7. **Kiểm định toàn vẹn, cài đặt tự động & cấu hình tập trung (`00_Cong_cu_He_dieu_hanh/`, `paths_config.py`, `verify_system.py`)**:
   - **Trên Windows (`00_Cong_cu_He_dieu_hanh/Windows/`):** Nhấp đúp [`kiem_tra_moi_truong.bat`](00_Cong_cu_He_dieu_hanh/Windows/kiem_tra_moi_truong.bat) để tự động kiểm tra/cài đủ Git, Python 3.12, thư viện từ `requirements.txt` và chạy `verify_system.py`; nhấp đúp [`sap_xep_ho_so.bat`](00_Cong_cu_He_dieu_hanh/Windows/sap_xep_ho_so.bat) để sắp xếp `02_Ho_so`.
   - **Trên Ubuntu / Linux (`00_Cong_cu_He_dieu_hanh/Ubuntu/`):** Chạy `./00_Cong_cu_He_dieu_hanh/Ubuntu/kiem_tra_moi_truong.sh` ([`kiem_tra_moi_truong.sh`](00_Cong_cu_He_dieu_hanh/Ubuntu/kiem_tra_moi_truong.sh)) để kiểm tra/cài đặt môi trường & chạy `verify_system.py`; chạy `./00_Cong_cu_He_dieu_hanh/Ubuntu/sap_xep_ho_so.sh` ([`sap_xep_ho_so.sh`](00_Cong_cu_He_dieu_hanh/Ubuntu/sap_xep_ho_so.sh)) để sắp xếp `02_Ho_so`.

## Cấu trúc thư mục Workspace:
- `00_Cong_cu_He_dieu_hanh/`: Gom riêng script chạy theo từng hệ điều hành gồm `Windows/` (`.bat`) và `Ubuntu/` (`.sh`). Các thư mục `01_` đến `05_` bên dưới dùng chung 100% cho cả 2 hệ điều hành.
- `01_Flow_Xu_Ly_Don/`: Quy trình xử lý đơn, các biểu mẫu chuẩn, `case_registry.json` và script công cụ lõi. *(Xem sơ đồ luồng dữ liệu tại [01_Flow_Xu_Ly_Don/README.md](01_Flow_Xu_Ly_Don/README.md) và [So_do_kien_truc_luong_file.svg](01_Flow_Xu_Ly_Don/So_do_kien_truc_luong_file.svg))*.
- `02_Ho_so/`: Chứa hồ sơ tài liệu các vụ việc cần xử lý.
- `03_Ket_qua_Xu_ly/`: Thư mục tổng hợp đầu ra (.docx) phân chia thành từng thư mục con theo từng hồ sơ vụ án (`<Số>_Vu_<Ten_vu>/`, tự động xếp `01_` ngày tạo mới nhất ở trên cùng), chứa trọn bộ Tờ trình Chánh án, Dự thảo Quyết định Kháng nghị GĐT/Tái thẩm, Thông báo giải quyết đơn (Trả lời đơn - TLĐ) và Báo cáo nghiên cứu 6 bước.
- `04_Van_ban_phap_ly/`: Thư viện văn bản pháp luật, Nghị quyết HĐTP (gồm NQ 01/2025/NQ-HĐTP), án lệ, giải đáp nghiệp vụ.
- `05_Quy_trinh_va_Pham_vi_Chuc_danh/`: Quy trình làm việc nội bộ (QC 75, TB 383, TB 679), cẩm nang nghiệp vụ và phạm vi thẩm quyền các cấp chức danh.
