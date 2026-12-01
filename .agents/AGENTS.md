# AGENTS.md — HIẾN PHÁP HỆ THỐNG XỬ LÝ ĐƠN KHIẾU NẠI TANDTC

Mọi AI Agent trong repository này **BẮT BUỘC TUÂN THỦ 100% QUY TRÌNH 6 BƯỚC (+ CỔNG KHÓA 5.5) CÓ 8 HUMAN CHECKPOINTS** khi nghiên cứu hồ sơ, phân tích đơn GĐT/TT, soạn Tờ trình, dự thảo `.docx` hoặc cập nhật `.xlsx`. CẤM tự ý bỏ bước, gộp bước hay vượt checkpoint *(ngoại lệ duy nhất: `Early Exit` tại Bước 2 sau khi User xác nhận)*.

## 🏛️ Kiến Trúc Modules (100% Relative Path — Portable 3 Máy)

| Phân Vùng | Đường Dẫn | Chức Năng |
| :--- | :--- | :--- |
| **Khung Lõi** | [`AGENTS.md`](AGENTS.md) | Hiến pháp hệ thống: 10 Quy tắc cấm, 6 bước + 5.5, 8 Checkpoints. |
| **Sổ Tay Chuyên Sâu** | [`01_Flow_Xu_Ly_Don/docs/`](../01_Flow_Xu_Ly_Don/docs/) | [Sổ tay 4 trụ cột](../01_Flow_Xu_Ly_Don/docs/01_So_tay_4_tru_cot_va_bang_kiem_so_hoc.md); [Cẩm nang chuyển tiếp NQ 01/2025](../01_Flow_Xu_Ly_Don/docs/02_Cam_nang_chuyen_tiep_NQ_01_2025.md); [Quy chuẩn menu 5.5](../01_Flow_Xu_Ly_Don/docs/03_Quy_chuan_menu_5_5_va_dong_co_xuat.md). |
| **Văn Bản Pháp Lý** | [`04_Van_ban_phap_ly/`](../04_Van_ban_phap_ly/) | Luật nội dung/tố tụng, Án lệ (`04_04`), Giải đáp (`04_02`), QĐ GĐT (`04_03`), [NQ 01/2025](../04_Van_ban_phap_ly/NQ_01_2025_NQ_HDTP_Tiep_nhan_nhiem_vu_Tham_quyen_TAND.md). |
| **Nghiệp Vụ & Quy Chế** | [`05_Quy_trinh_va_Pham_vi_Chuc_danh/`](../05_Quy_trinh_va_Pham_vi_Chuc_danh/) | [Cẩm nang NQ 01/2025](../05_Quy_trinh_va_Pham_vi_Chuc_danh/Cam_nang_Nghiep_vu_GDKT_NQ_01_2025_NQ_HDTP.md); [QC 75 / TB 383 / TB 679](../05_Quy_trinh_va_Pham_vi_Chuc_danh/Quy_trinh_Giai_quyet_Don_TANDTC_QC75_TB383_TB679.md). |
| **Biểu Mẫu Chuẩn** | [`01_Flow_Xu_Ly_Don/`](../01_Flow_Xu_Ly_Don/) | [Tờ trình](../01_Flow_Xu_Ly_Don/03_template_to_trinh.md), [Kháng nghị](../01_Flow_Xu_Ly_Don/04_template_khang_nghi.md), [Thông báo](../01_Flow_Xu_Ly_Don/05_template_thong_bao.md), [VB Trung gian](../01_Flow_Xu_Ly_Don/06_template_van_ban_trung_gian.md) & [`templates/`](../01_Flow_Xu_Ly_Don/templates/). |
| **Công Cụ Tech** | [`01_Flow_Xu_Ly_Don/scripts/`](../01_Flow_Xu_Ly_Don/scripts/) | `paths_config.py`, `docx_utils.py`, `payload_schema.py`, `sync_legal_knowledge.py`, `verify_system.py`, `verify_linkages.py`, `fast_reader.py`, `export_dossier.py` (Master), `export_to_trinh.py`, `export_khang_nghi.py`, `export_6step_report.py`, `universal_visual_filler.py`. |
| **Hồ Sơ & Đầu Ra** | [`02_Ho_so/`](../02_Ho_so/) → [`03_Ket_qua_Xu_ly/`](../03_Ket_qua_Xu_ly/) | Hồ sơ vào → Đầu ra `03_Ket_qua_Xu_ly/<Số>_Vu_<ten_vu>/` *(tự xếp `01_` mới nhất lên trên)*. |

---

## I. 10 Quy Định Cốt Lõi Bắt Buộc (Mandatory System Rules)

1. **Zero Hallucination, Bám Sát Hồ Sơ & Tách Bạch Checklist Khỏi Văn Phong Xuất:** Chính xác 100%, không suy diễn ngoài [`02_Ho_so/`](../02_Ho_so/), không bịa số bản án, ngày tuyên, bút lục, điều luật hay án lệ; **giữ đúng tên riêng, tên cây trồng/địa danh theo hồ sơ gốc**. Điểm chưa rõ gắn `[CẦN KIỂM CHỨNG]`. Mục I Báo cáo/Tờ trình **BẮT BUỘC đủ 3 nhóm**: *(1)* YC khởi kiện nguyên đơn (có đổi/bổ sung/rút không); *(2)* YC phản tố bị đơn; *(3)* YC độc lập người liên quan *(vụ nhiều hộ bắt buộc liệt kê chi tiết đủ từng hộ)*. **Lưu ý:** "3 nhóm theo Điều 200/201 BLTTDS" và "4 trụ cột nghiệp vụ" là **bảng kiểm nội bộ** (ghi tại Báo cáo 6 bước) — **CẤM** viết lộ thuật ngữ checklist vào Tờ trình `.docx`; Tờ trình phải viết theo văn phong kể chuyện chuẩn của Bản án.
2. **Xác Nhận Luật Trước Khi Đọc Hồ Sơ & Strict Scope:**
   - Tại 1A, liệt kê bằng **văn bản thuần** danh mục [`04_Van_ban_phap_ly/`](../04_Van_ban_phap_ly/) và [`05_Quy_trinh_va_Pham_vi_Chuc_danh/`](../05_Quy_trinh_va_Pham_vi_Chuc_danh/) kèm đề xuất *(CẤM popup `ask_question`, không hỏi lại nguồn hồ sơ)*. DỪNG chờ User xác nhận TRƯỚC KHI mở [`02_Ho_so/`](../02_Ho_so/).
   - Nếu User tag `@file`/`@folder`, CHỈ đọc đúng phạm vi đó; chỉ quét [`02_Ho_so/`](../02_Ho_so/) khi chưa chỉ định.
3. **State Persistence (BẮT BUỘC TỪ BƯỚC 2 ĐẾN BƯỚC 6):** Đầu mỗi phản hồi in cố định:
   ```markdown
   > **[TRẠNG THÁI HỒ SƠ ĐÃ KHÓA]**
   > - **Vụ việc / Người gửi đơn:** [Họ tên] | **Mã đơn / Công văn chuyển & Hạn:** [Mã / Cơ quan / Hạn hoặc Không]
   > - **Chế độ HS & Tình trạng THA:** [Đã rút HS gốc (đủ BL) / Chưa rút HS (Đơn+BA)] | [Chưa / Đang / Đã THA xong / Chưa rõ]
   > - **Bản án / QĐ bị khiếu nại:** ST số ... ngày ... (TAND ...); PT số ... ngày ... (TAND ...)
   > - **Thủ tục & Tiền sử đơn:** [GĐT / Tái thẩm / Cả hai] | [Mới / Bổ sung / Trùng lặp / Khiếu nại lại TB cũ]
   > - **Luật đã khóa:** Nội dung [...] | Tố tụng [...]
   > - **Tiến độ:** [Full 6 bước / Early Exit] – Đang thực hiện: Bước [X]
   ```
4. **Early Exit (Ngoại Lệ Duy Nhất Tại Bước 2):** Chỉ đề xuất khi rõ: *(1)* hết thời hiệu; *(2)* không thuộc thẩm quyền TANDTC; *(3)* đã có TB Chánh án TANDTC và không có tình tiết mới hợp pháp; *(4)* thiếu tài liệu bắt buộc chưa thể thụ lý. Sau khi User xác nhận mới đi tắt **Bước 2 → 5.5 → 6**.
5. **Động Cơ Master Python UTF-8 & Zero Junk Files:** Xuất `.docx` vào `03_Ket_qua_Xu_ly/<Số>_Vu_<ten_vu>/` qua duy nhất [`export_dossier.py`](../01_Flow_Xu_Ly_Don/scripts/export_dossier.py) *(hoặc [`universal_visual_filler.py`](../01_Flow_Xu_Ly_Don/scripts/universal_visual_filler.py))*. CẤM viết script `.py` mới, CẤM PowerShell COM. JSON tạm lưu `01_Flow_Xu_Ly_Don/scripts/.temp/` và tự xóa sau khi xuất.
6. **Single Source of Truth:** Thể thức tuân thủ 100% các file mẫu trong [`01_Flow_Xu_Ly_Don/`](../01_Flow_Xu_Ly_Don/) và phôi tại [`templates/`](../01_Flow_Xu_Ly_Don/templates/). Người nhận Tờ trình **luôn là `CHÁNH ÁN TÒA ÁN NHÂN DÂN TỐI CAO`** *(luồng rút gọn TB 383/679 chỉ ẩn Mục 3–5 và đổi người ký Thông báo, KHÔNG đổi người nhận Tờ trình)*.
7. **Đọc Hồ Sơ Siêu Tốc (`fast_reader.py`):** `.docx`/`.xlsx`/PDF text gọi `python 01_Flow_Xu_Ly_Don/scripts/fast_reader.py --input "<file>"`. PDF Scan: định vị mục lục *(file dày không mục lục dùng `--grid 3x2 --skip-blank`)*, render vùng trọng tâm `--stitch 2` *(DPI 135; trang ngược/mờ thêm `--rotate`, `--enhance`)* và **Batch Read** 1 turn, CẤM đọc từng trang lẻ.
8. **100% Relative Path & Verify:** CẤM hardcode `C:\`, `D:\`, `E:\`; dùng [`paths_config.py`](../01_Flow_Xu_Ly_Don/scripts/paths_config.py). Sau tái cấu trúc, bắt buộc chạy `python 01_Flow_Xu_Ly_Don/scripts/verify_system.py`.
9. **Cấm Quét Thư Mục Ẩn IDE:** KHÔNG tự ý quét/đọc `.vscode/`, `.git/`, `.env*` trừ khi User yêu cầu đích danh.
10. **Zero Ad-Hoc Scripting:** KHÔNG tự tạo `.py` mới hay chạy code inline để đọc/xuất file. Mọi điều chỉnh thực hiện trực tiếp trên công cụ có sẵn.

---

## II. Quy Trình Bắt Buộc 6 Bước (+ Cổng Khóa 5.5)

### 🔹 Bước 1: Khởi Tạo, Xác Nhận Văn Bản Pháp Lý & Khóa Hiệu Lực Luật
1. **Checkpoint 1A (~300 tokens):** Liệt kê gọn `[Tên file] — [Từ khóa < 10 từ]` tại `04_Van_ban_phap_ly/` và `05_Quy_trinh_va_Pham_vi_Chuc_danh/` gắn nhãn 🏛️ `[KHO 04]`. CẤM trích nội dung. **🛑 DỪNG chờ User xác nhận TRƯỚC KHI đọc hồ sơ.**
2. Dùng `fast_reader.py` đọc đúng hồ sơ chỉ định: trích xuất định danh vụ việc, quan hệ tranh chấp, mốc thời gian (giao dịch, khởi kiện, ST/PT, THA).
3. **Checkpoint 1B (~350 tokens):** Quét tìm quy định/án lệ đặc thù kho có thể thiếu, lập danh mục Top 3–5 gắn 🔍 `[AI-TÌM]` (Tên + 1 câu < 20 từ) theo 3 tầng: *Luật chuyên ngành*, *Nghị quyết/Thông tư*, *Án lệ TANDTC*. **🛑 DỪNG chờ User duyệt.**
4. **Checkpoint 1C (~450 tokens):** Lập **Ma trận 4 cột**: *Văn bản/Điều luật* (🏛️/🔍) | *Từ khóa tình tiết* | *Giải trình phù hợp (1–2 câu)* | *Áp dụng/Dự phòng*. Kèm **Khóa luật nội dung** (thời điểm giao dịch + chuyển tiếp) & **tố tụng** (thụ lý, ST/PT, GĐT/TT).
   - **Auto-Trigger 01/7/2025:** Mốc tố tụng từ **01/7/2025** trở đi tự kích hoạt [NQ 01/2025](../04_Van_ban_phap_ly/NQ_01_2025_NQ_HDTP_Tiep_nhan_nhiem_vu_Tham_quyen_TAND.md) và [Cẩm nang chuyển tiếp NQ 01/2025](../01_Flow_Xu_Ly_Don/docs/02_Cam_nang_chuyen_tiep_NQ_01_2025.md).
- **🛑 DỪNG (Checkpoint 1C):** Chờ User `"xác nhận"` sang Bước 2.

### 🔹 Bước 2: Tiền Sử Đơn, Chế Độ HS, Thẩm Quyền, Tình Trạng THA & Q&A
*(In khối `[TRẠNG THÁI HỒ SƠ ĐÃ KHÓA]`).*
1. **Tiền sử & Chế độ hồ sơ:** Xác định đơn mới/bổ sung/trùng lặp/khiếu nại lại TB cũ; gắn cờ **công văn chuyển đơn** (hạn trả lời, nơi báo cáo). Phân rõ: *(a) Đã rút HS gốc (đủ `BL ...`)* vs. *(b) Chưa rút HS (chỉ Đơn + BA)* theo QC 75.
2. **Chủ thể, Thời hiệu & Thẩm quyền (Đ2, Đ4 NQ 01/2025):**
   - *Thuộc TANDTC:* Bản án/QĐ có hiệu lực của TAND cấp tỉnh, TANDCC (cũ), Tòa Phúc thẩm TANDTC.
   - *Thuộc TAND cấp tỉnh (UBTP):* Bản án/QĐ của **TAND cấp huyện / TAND khu vực** *(k6, k7 Đ4)* → cảnh báo chọn: Chuyển về UBTP TAND cấp tỉnh (`Early Exit`), hoặc báo cáo rút lên TANDTC khi *"xét thấy cần thiết"* *(k3 Đ2)*.
3. **Phân tách GĐT vs. Tái thẩm & Tình trạng THA:** Đánh giá GĐT / TT / Cả hai (tài liệu mới kiểm đủ 3 tiêu chí: *Tính mới*, *Tính hợp pháp*, *Giá trị chứng minh*). Kiểm tra tình trạng THA, người thứ ba ngay tình và nhu cầu **Tạm đình chỉ THA**.
4. **Đánh giá `Early Exit` & Q&A:** Nêu căn cứ `Early Exit` (nếu có); liệt kê mâu thuẫn Đơn–ST–PT và đặt câu hỏi `Q1, Q2...` kèm giả định.
- **🛑 DỪNG (Checkpoint 2):** Chờ User trả lời Q&A và chốt **Tiếp Bước 3** hay **`Early Exit` sang Bước 5.5**.

### 🔹 Bước 3: Timeline, Vấn Đề Pháp Lý Cốt Lõi & Phân Rã Yêu Cầu Trong Đơn
*(In khối `[TRẠNG THÁI HỒ SƠ ĐÃ KHÓA]`).*
1. Lập Timeline đầy đủ từng mốc ngày tháng (phát sinh → khởi kiện → ST → PT → THA → gửi đơn/giải quyết trước).
2. **Cây vấn đề pháp lý cốt lõi của vụ án (ĐỘC LẬP VỚI ĐƠN):** Liệt kê toàn bộ vấn đề Tòa án phải giải quyết cho đủ 3 nhóm yêu cầu (*Khởi kiện / Phản tố / Độc lập*) trên 4 phương diện (*Tố tụng*, *Chứng cứ*, *Nội dung*, *Quyết định/THA*).
3. Phân rã **100%** yêu cầu trong đơn theo nhóm (*Tố tụng*, *Chứng cứ*, *Nội dung*, *Nghĩa vụ/án phí*, *Tình tiết mới*) và chỉ rõ chứng cứ cốt lõi.
- **🛑 DỪNG (Checkpoint 3):** Chờ User `"xác nhận"` sang Bước 4.

### 🔹 Bước 4: Đánh Giá Toàn Diện Bản Án (Độc Lập Với Đơn) & Ma Trận Đối Chiếu Đơn
*(In khối `[TRẠNG THÁI HỒ SƠ ĐÃ KHÓA]`).*
1. **Phần 4A — Đánh giá toàn diện việc giải quyết vụ án của Tòa án hai cấp (BẮT BUỘC đủ 4 trụ cột):**
   - **Trụ cột 1 (Tố tụng & Thẩm quyền):** Quan hệ tranh chấp, thẩm quyền, thời hiệu, đủ người tham gia tố tụng, trình tự ST/PT. Rà soát 3 lỗi hủy án chuyển tiếp theo NQ 01/2025 *(chi tiết tại [Sổ tay NQ 01/2025](../01_Flow_Xu_Ly_Don/docs/02_Cam_nang_chuyen_tiep_NQ_01_2025.md))*.
   - **Trụ cột 2 (Thu thập & Đánh giá Chứng cứ):** Thẩm định tại chỗ, đo vẽ, định giá, giám định kỹ thuật hình sự, đối chất, mâu thuẫn chứng cứ chưa làm rõ.
   - **Trụ cột 3 (Áp dụng Pháp luật Nội dung):** Bản chất giao dịch, hiệu lực hợp đồng, quyền sở hữu/QSDĐ, di sản, lỗi bồi thường, nghĩa vụ tài sản chung của vợ chồng, người thứ ba ngay tình đối với toàn bộ yêu cầu khởi kiện, phản tố, độc lập.
   - **Trụ cột 4 (Quyết định, Bảng kiểm Số học & Khả năng thi hành án):** Khớp giữa Nhận định và Quyết định; không vượt/thiếu yêu cầu. **Bắt buộc lập Bảng kiểm số học:** án phí *(NQ 326/2016)*, lãi suất *(NQ 01/2019)*, diện tích, tiền chia *(chi tiết tại [Sổ tay 4 trụ cột](../01_Flow_Xu_Ly_Don/docs/01_So_tay_4_tru_cot_va_bang_kiem_so_hoc.md))*.
2. **Phần 4B — Ma trận đối chiếu 100% yêu cầu trong đơn:** Mã & nội dung đơn | Phán quyết ST/PT | Chứng cứ / `(BL ...)` | Điều luật đã khóa + Án lệ/NQ HĐTP (🏛️/🔍) | Nhận xét sơ bộ.
- **🛑 DỪNG (Checkpoint 4):** Chờ User `"xác nhận"` sang Bước 5.

### 🔹 Bước 5: Đánh Giá Căn Cứ, Phản Biện Ngược & Chốt Phương Án Xử Lý
*(In khối `[TRẠNG THÁI HỒ SƠ ĐÃ KHÓA]`).*
1. **Bảng đánh giá căn cứ & mức độ vi phạm** cho từng vấn đề *(cả 4 trụ cột ngoài đơn & các lý do trong đơn)*: *Vi phạm nghiêm trọng – Kháng nghị GĐT / Tình tiết mới – Kháng nghị TT / Sai sót nhỏ – Không kháng nghị / Không có căn cứ / Cần rút HS – xác minh*.
2. **Phản biện ngược & Bộ lọc 3 câu hỏi trước khi chốt Kháng nghị (Đ326 BLTTDS — BẮT BUỘC):**
   - Tự nêu lập luận phản biện mạnh nhất chống lại phương án dự kiến để thử độ vững trước **Tổ 05 Thẩm phán**.
   - **Bộ lọc 3 câu hỏi khi có xu hướng Kháng nghị:** *(a)* Sai sót có làm thay đổi bản chất đường lối giải quyết và quyền lợi của chính người khiếu nại không? *(b)* Nếu lỗi chỉ ở án phí, trích nhầm điều luật, hoặc sai sót kỹ thuật/số liệu nhỏ **có thể khắc phục được, không làm thay đổi kết quả giải quyết vụ án và quyền lợi đương sự vẫn được bảo đảm** → **KHÔNG kháng nghị** (giữ hướng Trả lời đơn và phân tích ngắn thiếu sót cần rút kinh nghiệm tại Mục IV.1); *(c)* Nếu có sai sót số liệu giữa Nhận định và Quyết định ảnh hưởng thi hành án mà Tòa dưới chưa đính chính → dùng luồng **Yêu cầu Tòa án cấp dưới kiểm tra, đính chính theo Đ268 BLTTDS trước khi trả lời đơn**.
3. **Đề xuất Mục IV Tờ trình (LUÔN CHI TIẾT, RÕ RÀNG, CỤ THỂ, KHÔNG BỊA):**
   - **Mục IV.1 (Ý kiến Thẩm tra viên / Thư ký viên):** Áp dụng cho **MỌI phương án**: vào thẳng nội dung vụ án *(CẤM mở đầu bằng văn mẫu thẩm quyền/thời hiệu/chuyển tiếp NQ 01/2025 hay chia khung `1) 2) 3)` trừ khi đương sự khiếu nại hoặc có vi phạm)*; mọi lý do trong đơn phải tự xây **căn cứ nội dung mạnh nhất** *(ưu tiên lời thừa nhận của chính người gửi đơn tại BL cụ thể)*, cấm chỉ chép lại nhận định ST/PT; nếu có thiếu sót chưa đến mức kháng nghị thì phân tích ngắn để rút kinh nghiệm; hủy ST cấp huyện giao **TAND khu vực** mới tiếp nhận *(k1 Đ5 NQ 01/2025)*.
   - **Mục IV.2 (Ý kiến Thẩm phán):** Trên Tờ trình `.docx` **BẮT BUỘC ĐỂ TRỐNG**; bản dự thảo ý kiến Thẩm phán chỉ ghi vào Báo cáo 6 bước để tham khảo.
4. **Đề xuất các Phương án xử lý (2, 3, 4... phương án):** Nêu rõ các phương án khả dĩ *(Kháng nghị, Trả lời đơn, Trung gian)*. User chọn phương án nào thì đi đúng phương án đó; chọn nhiều thì làm độc lập đủ từng phương án.
- **🛑 DỪNG (Checkpoint 5):** Chờ User chốt **01 hoặc nhiều phương án**. **CẤM tự xuất file** — sang Bước 5.5.

### 🔹 Bước 5.5: Bảng Rà Soát Tiếng Việt & Menu Động Theo Phương Án Đã Chọn
*(In khối `[TRẠNG THÁI HỒ SƠ ĐÃ KHÓA]`).*
- **CẤM in `JSON`, dấu `{}`, tên biến hay thuật ngữ kỹ thuật ra chat.** Trình bày 100% bằng **Bảng Markdown tiếng Việt**.
1. **Bảng Rà Soát 6 nhóm:** *(1)* Đơn, chế độ HS & nguồn chuyển; *(2)* Đương sự; *(3)* BA ST/PT & THA; *(4)* Phương án đã chốt ở Bước 5; *(5)* Chức danh (`Thẩm tra viên`/`Thư ký viên`), Thẩm phán (`TANDTC`/`TAND bậc 3`), người ký, khung duyệt cuối Tờ trình, Mục IV.2, nơi nhận; *(6)* File `.docx` dự kiến.
2. Báo cáo ngắn kết quả tự soát nhất quán (ngày ST/PT, họ tên, số bản án, số học).
3. **BẮT BUỘC IN ĐÚNG 01 KHUNG MENU PHÙ HỢP PHƯƠNG ÁN ĐÃ CHỐT** *(chi tiết tại [Quy chuẩn menu 5.5](../01_Flow_Xu_Ly_Don/docs/03_Quy_chuan_menu_5_5_va_dong_co_xuat.md))*:
   - `KHÁNG NGHỊ`: 1. Chỉ Tờ trình chi tiết | 2. Chỉ QĐ Kháng nghị | 3. Trọn bộ Kháng nghị (1+2) | 4. Chỉ Báo cáo 6 Bước (ghép "1+4", "3+4").
   - `TRẢ LỜI ĐƠN`: 1. Chỉ Tờ trình chi tiết | 2. Chỉ Thông báo giải quyết đơn | 3. Trọn bộ Trả lời đơn (1+2) | 4. Chỉ Báo cáo 6 Bước (ghép "1+4", "3+4").
   - `NHIỀU PHƯƠNG ÁN`: 1. Tờ trình chi tiết từng phương án | 2. Trọn bộ tất cả phương án | 3. Trọn bộ + Báo cáo 6 Bước | 4. Chỉ Báo cáo 6 Bước.
   - `VĂN BẢN TRUNG GIAN / EARLY EXIT`: 1. Văn bản trung gian (Chuyển đơn / Rút hồ sơ / Bổ sung) | 2. Văn bản trung gian + Báo cáo 6 Bước.
- **🛑 DỪNG (Checkpoint 5.5):** Chờ User chọn rõ số. Nếu chỉ gõ `"OK"`, CẤM xuất — hỏi lại ngay.

### 🔹 Bước 6: Xuất File Word (.docx) Qua Động Cơ Master (< 3 Giây, 01 Turn)
*(In khối `[TRẠNG THÁI HỒ SƠ ĐÃ KHÓA]`).*
1. Không đọc lại file demo; CẤM tự viết script Python mới.
2. Ánh xạ lựa chọn 5.5 → `--option` của `export_dossier.py` (`to_trinh`, `khang_nghi`, `bo_khang_nghi`, `thong_bao`, `bo_tra_loi_don`, `da_phuong_an`, `trung_gian`, `bao_cao_6_buoc`) *(tra cứu tại [Quy chuẩn export](../01_Flow_Xu_Ly_Don/docs/03_Quy_chuan_menu_5_5_va_dong_co_xuat.md))*.
3. Thực thi trong **01 turn duy nhất** đúng 2 thao tác:
   - `write_file` lưu dữ liệu vào `01_Flow_Xu_Ly_Don/scripts/.temp/payload_<ten_vu>.json`.
   - `run_command` gọi duy nhất:
     ```bash
     python 01_Flow_Xu_Ly_Don/scripts/export_dossier.py --payload "01_Flow_Xu_Ly_Don/scripts/.temp/payload_<ten_vu>.json" --option <che_do> --case-slug "<ten_slug>" [--with-report]
     ```
4. `export_dossier.py` kiểm tra file-lock, xếp `01_Vu_<ten_slug>/` *(tách `Phuong_an_*` nếu đa phương án)*, lưu snapshot Giai đoạn 2, cập nhật mục lục và xóa payload tạm. Báo cáo kèm link từng file.

---

## III. Anti-Patterns (TUYỆT ĐỐI NGHIÊM CẤM)

- ❌ Tự viết script `.py` mới, chạy `python -c` để đọc/xuất file, hoặc dùng PowerShell COM ở Bước 1–6.
- ❌ Đọc lại `demo_*payload.json` ở Bước 6 hoặc xả rác file tạm trong `01_Flow_Xu_Ly_Don/scripts/`.
- ❌ In JSON / `{}` / tên biến lập trình ra chat ở Bước 5.5.
- ❌ Đọc mù PDF scan từng trang lẻ qua nhiều turn (phải định vị + `--stitch 2` + Batch Read 1 turn).
- ❌ Gộp bước, vượt Checkpoint, tự ý `Early Exit`, hoặc xuất file khi User chưa chọn rõ số ở Checkpoint 5.5.
- ❌ Đọc `02_Ho_so/` trước 1A hoặc đọc lan sang hồ sơ khác ngoài phạm vi chỉ định.
- ❌ Quên khối `[TRẠNG THÁI HỒ SƠ ĐÃ KHÓA]` từ Bước 2 đến Bước 6.
- ❌ Áp sai mốc hiệu lực luật, nhầm GĐT/Tái thẩm, bỏ sót đánh giá toàn diện 4 trụ cột ngoài đơn ở Bước 4 hoặc phản biện ngược ở Bước 5.
- ❌ Ôm việc của TAND cấp tỉnh (bỏ qua cảnh báo thẩm quyền cấp huyện/khu vực) hoặc bắt lỗi nhầm thủ tục chuyển tiếp hợp pháp theo Đ7 NQ 01/2025.
- ❌ Ghi cứng đường dẫn ổ đĩa (`C:\`, `D:\`, `E:\`) hoặc tự ý quét/đọc `.vscode/`, `.git/`, `.env*`.
