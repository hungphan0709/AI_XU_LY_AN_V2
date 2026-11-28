# KIẾN TRÚC LUỒNG DỮ LIỆU & QUY TRÌNH XỬ LÝ FILE (FILE FLOW ARCHITECTURE)

Tài liệu này mô tả chi tiết sơ đồ luồng dữ liệu, cách các file trong hệ thống liên kết với nhau từ lúc nạp hồ sơ gốc đến khi xuất bản văn bản Word hoàn chỉnh (.docx).

---

## 🏛️ Sơ Đồ Kiến Trúc Luồng Chạy File

![Sơ đồ kiến trúc luồng file](So_do_kien_truc_luong_file.svg)

```mermaid
flowchart TD
    subgraph INPUT["1. NGUỒN DỮ LIỆU ĐẦU VÀO"]
        HS["02_Ho_so/ (File PDF Scan / Word / Excel)"]
        PL["04_Van_ban_phap_ly/ (Luật, NQ 01/2025, Án lệ)"]
        QC["05_Quy_trinh_va_Pham_vi_Chuc_danh/ (QC 75, TB 383, TB 679, Cẩm nang GĐKT)"]
    end

    subgraph ENGINE["2. CÔNG CỤ XỬ LÝ & KHO TRI THỨC (01_Flow_Xu_Ly_Don/scripts/)"]
        FR["fast_reader.py (Trích xuất siêu tốc & Stitch ghép ảnh)"]
        SYNC["sync_legal_knowledge.py (Đồng bộ kho 04 sang Markdown 2 tầng)"]
        AG["AGENTS.md (.agents/AGENTS.md: Điều phối 6 bước + 8 Checkpoints)"]
        TEMP["scripts/.temp/ & snapshots/ (Payload tạm & Snapshot Giai đoạn 2)"]
    end

    subgraph TEMPLATES["3. SINGLE SOURCE OF TRUTH (Templates & Schemas)"]
        MD3["03_template_to_trinh.md"]
        MD4["04_template_khang_nghi.md"]
        MD5["05_template_thong_bao.md"]
        MD6["06_template_van_ban_trung_gian.md"]
        TPL_TT["templates/base_to_trinh_tandtc.docx & demo_phoi_to_trinh_truc_quan.docx"]
        TPL_KN["templates/base_khang_nghi_tandtc.docx & demo_phoi_khang_nghi_truc_quan.docx"]
        TPL_TB["templates/base_thong_bao_tld_tandtc.docx & demo_phoi_thong_bao_truc_quan.docx"]
        CORE_MOD["payload_schema.py & docx_utils.py (Single Payload Contract & XML Helpers)"]
        SCHEMA_TT["demo_payload.json & demo_khang_nghi_payload.json"]
        REG["case_registry.json (Sổ ngày tạo hồ sơ)"]
    end

    subgraph EXPORTERS["4. ĐỘNG CƠ XUẤT FILE MASTER & KIỂM ĐỊNH (Bước 6)"]
        EXP_ALL["export_dossier.py (Động cơ Master All-in-One: Đơn/Đa phương án & VB trung gian)"]
        EXP_TT["export_to_trinh.py (Xuất Tờ trình chuẩn phôi gốc)"]
        EXP_KN["export_khang_nghi.py (Xuất QĐ Kháng nghị chuẩn bản phát hành)"]
        EXP_6S["export_6step_report.py (Xuất Báo cáo toàn diện 6 bước)"]
        EXP_UVF["universal_visual_filler.py (Rót dữ liệu vào Phôi Mẫu Trực Quan)"]
        VER["verify_system.py, verify_linkages.py & paths_config.py (Kiểm định toàn vẹn & Liên kết)"]
    end

    subgraph OUTPUT["5. SẢN PHẨM HOÀN CHỈNH ĐẦU RA (GOM THEO TỪNG HỒ SƠ — 01_ MỚI NHẤT)"]
        OUT_TT["03_Ket_qua_Xu_ly/<Số>_Vu_<ten_vu>/To_trinh_...docx"]
        OUT_KN["03_Ket_qua_Xu_ly/<Số>_Vu_<ten_vu>/Quyet_dinh_Khang_nghi_...docx"]
        OUT_TB["03_Ket_qua_Xu_ly/<Số>_Vu_<ten_vu>/Thong_bao_Giai_quyet_don_...docx"]
        OUT_VBTG["03_Ket_qua_Xu_ly/<Số>_Vu_<ten_vu>/<Loai_VBTG>_...docx & Phuong_an_*/"]
        OUT_6S["03_Ket_qua_Xu_ly/<Số>_Vu_<ten_vu>/Bao_cao_Nghien_cuu_6_buoc_...docx"]
    end

    %% Flow connections
    HS -->|Đọc hồ sơ| FR
    PL -->|Đồng bộ 2 tầng| SYNC
    PL & QC -->|Khóa bộ lọc luật| AG
    FR -->|Dữ liệu trích xuất| AG
    AG -->|Chốt thông tin Bước 5.5| TEMP
    
    SCHEMA_TT -.->|Khuôn mẫu JSON| TEMP
    CORE_MOD -.->|Chuẩn hóa & Kiểm định| EXP_ALL
    
    TEMP --> EXP_ALL
    EXP_ALL --> EXP_TT & EXP_KN & EXP_6S
    EXP_UVF -.->|Phôi trực quan| OUTPUT
    TPL_TT -->|Phôi XML gốc| EXP_TT & EXP_UVF
    TPL_KN -->|Phôi XML gốc| EXP_KN & EXP_UVF
    TPL_TB -->|Phôi XML gốc| EXP_ALL & EXP_UVF
    MD3 -.->|Quy chuẩn thể thức| EXP_TT
    MD4 -.->|Quy chuẩn thể thức| EXP_KN
    MD5 -.->|Quy chuẩn thể thức| EXP_ALL
    MD6 -.->|Quy chuẩn thể thức| EXP_ALL
    REG <-->|Xếp số 01_ mới nhất| EXP_ALL

    EXP_TT --> OUT_TT
    EXP_KN --> OUT_KN
    EXP_ALL --> OUT_TB & OUT_VBTG
    EXP_6S --> OUT_6S
    VER -.->|Kiểm định toàn vẹn| EXPORTERS
```

---

## 📂 Chi Tiết 5 Phân Vùng Trong Luồng Xử Lý

1. **Phân vùng 1 - Đầu vào (`02_Ho_so/`, `04_Van_ban_phap_ly/`, `05_Quy_trinh_va_Pham_vi_Chuc_danh/`):**
   - Hồ sơ do người dùng nạp vào thư mục `02_Ho_so/`.
   - Hệ thống quét, đồng bộ kho tri thức qua `sync_legal_knowledge.py` và khóa văn bản pháp lý áp dụng tại Bước 1.

2. **Phân vùng 2 - Động cơ xử lý (`scripts/fast_reader.py`, `scripts/sync_legal_knowledge.py` & `.agents/AGENTS.md`):**
   - `fast_reader.py` đọc sạch nội dung văn bản text hoặc ghép đôi trang scan (`--stitch 2`) để đọc song song trong 1 turn.
   - `AGENTS.md` duy trì trạng thái cố định qua 6 bước (+ Cổng khóa 5.5) và 8 điểm dừng (Human Checkpoints).

3. **Phân vùng 3 - Khuôn mẫu chuẩn & Sổ tay (`templates/`, `docs/`, `03/04/05/06_template_*.md`, `payload_schema.py`, `docx_utils.py`, `demo_*.json`, `case_registry.json`):**
   - **Sổ tay & Cẩm nang nghiệp vụ Tầng 2 (`docs/`):**
     + [01_So_tay_4_tru_cot_va_bang_kiem_so_hoc.md](docs/01_So_tay_4_tru_cot_va_bang_kiem_so_hoc.md): Sổ tay 4 trụ cột đánh giá toàn diện bản án & Bảng kiểm số học.
     + [02_Cam_nang_chuyen_tiep_NQ_01_2025.md](docs/02_Cam_nang_chuyen_tiep_NQ_01_2025.md): Cẩm nang 3 lỗi hủy án & 4 bộ lọc chuyển tiếp NQ 01/2025/NQ-HĐTP.
     + [03_Quy_chuan_menu_5_5_va_dong_co_xuat.md](docs/03_Quy_chuan_menu_5_5_va_dong_co_xuat.md): Quy chuẩn 4 kịch bản menu Checkpoint 5.5 và ánh xạ CLI export.
   - **Cơ chế Phôi Mẫu Word Trực Quan (Visual Template):** Cho phép Thẩm tra viên mở trực tiếp các file Word mẫu bằng Microsoft Word để sửa phông chữ, kẻ lại bảng, đổi màu hoặc thêm bớt các mục bằng chuột 100%:
     + [demo_phoi_to_trinh_truc_quan.docx](templates/demo_phoi_to_trinh_truc_quan.docx) (Mẫu Tờ trình trực quan)
     + [demo_phoi_khang_nghi_truc_quan.docx](templates/demo_phoi_khang_nghi_truc_quan.docx) (Mẫu Kháng nghị trực quan)
     + [demo_phoi_thong_bao_truc_quan.docx](templates/demo_phoi_thong_bao_truc_quan.docx) (Mẫu Thông báo trả lời đơn trực quan)
   - `base_to_trinh_tandtc.docx`, `base_khang_nghi_tandtc.docx` và `base_thong_bao_tld_tandtc.docx` lưu giữ phôi XML gốc (đường kẻ VML, lề A4, footer).
   - `payload_schema.py` & `docx_utils.py` cung cấp chuẩn hóa dữ liệu (Single Payload Contract) và xử lý XML/Font/VML dùng chung; `demo_payload.json` và `demo_khang_nghi_payload.json` minh họa cấu trúc mẫu; `case_registry.json` lưu mốc ngày tạo các hồ sơ để xếp thứ tự mới nhất lên đầu.

4. **Phân vùng 4 - Động cơ xuất hồ sơ Master, Cấu hình tập trung & Kiểm định (`scripts/`):**
   - `paths_config.py`: Điểm cấu hình đường dẫn tập trung duy nhất cho mọi script khi tái cấu trúc.
   - `verify_system.py`: Bộ kiểm định tự động toàn vẹn hệ thống (link, dung lượng `AGENTS.md`, phôi Word, placeholder ASCII, cú pháp Python, thứ tự ngày tạo, dry-run end-to-end).
   - `export_dossier.py`: Động cơ Master xuất trọn gói mọi loại văn bản (Tờ trình chi tiết, Kháng nghị, Thông báo trả lời đơn, Văn bản trung gian, Báo cáo 6 bước — hỗ trợ đa phương án 2–4+ tách thư mục con `Phuong_an_*`) trong < 1s chỉ với 1 lệnh CLI duy nhất, tự xếp `01_` mới nhất và lưu snapshot Giai đoạn 2.
   - `universal_visual_filler.py`: Động cơ rót dữ liệu vào Phôi Mẫu Word Trực Quan trong < 0.2s (hỗ trợ tự tách đoạn khi có nhiều dòng).
   - `export_to_trinh.py`, `export_khang_nghi.py`, `export_6step_report.py`: Các công cụ xuất tự động theo phôi XML gốc.
   - Dữ liệu payload JSON tạm và cache ảnh render được lưu gọn trong `scripts/.temp/` và tự động dọn sạch.

5. **Phân vùng 5 - Đầu ra hoàn chỉnh (`03_Ket_qua_Xu_ly/`):**
   - Tất cả văn bản của cùng 01 hồ sơ vụ án được gom chung vào 01 thư mục con `03_Ket_qua_Xu_ly/<Số>_Vu_<ten_vu>/` *(số `01_` luôn là ngày tạo gần hiện tại nhất; khi xuất đa phương án sẽ tách thư mục con `Phuong_an_<Ma>_<Ten>/`)* bao gồm: Tờ trình Chánh án TANDTC, Dự thảo Quyết định Kháng nghị GĐT/Tái thẩm, Thông báo giải quyết đơn (Trả lời đơn - TLĐ), Văn bản trung gian (khi áp dụng) và Báo cáo nghiên cứu 6 bước.
