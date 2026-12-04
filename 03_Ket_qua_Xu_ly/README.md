# 03_Ket_qua_Xu_ly — KẾT QUẢ XỬ LÝ HỒ SƠ (XẾP NGÀY TẠO MỚI NHẤT Ở TRÊN CÙNG)

Thư mục tổng hợp toàn bộ sản phẩm văn bản đầu ra của hệ thống (Tờ trình, Quyết định Kháng nghị, Thông báo giải quyết đơn, Báo cáo nghiên cứu 6 bước).

## Quy tắc tổ chức & Sắp xếp tự động
- **Định dạng tên thư mục con:** `<Số>_[DONE_]Vu_<Ten_ho_so>/` (ví dụ: `01_Vu_Ho_Van_Phon_Pham_Thi_Vong/` hoặc `01_DONE_Vu_Ho_Van_Phon_Pham_Thi_Vong/`).
- **Thứ tự sắp xếp:** Số **`01_`** luôn là hồ sơ có **ngày tạo gần hiện tại nhất**, giảm dần theo thời gian tạo; thư mục mẫu demo luôn nằm cuối (`99_Mau_Template_Demo/`).
- **Cơ chế tự động:** Mỗi khi [`export_dossier.py`](../01_Flow_Xu_Ly_Don/scripts/export_dossier.py) xuất hồ sơ mới ở Bước 6, hệ thống tự động ghi nhận ngày tạo vào [`01_Flow_Xu_Ly_Don/case_registry.json`](../01_Flow_Xu_Ly_Don/case_registry.json), đánh lại số thứ tự để vụ mới nhất nhảy lên vị trí `01_` trên cùng và cập nhật bảng mục lục bên dưới.

## Danh mục hồ sơ hiện có (Mới nhất → Cũ nhất)

| STT | Ngày tạo | Thư mục hồ sơ | Số văn bản |
| :---: | :---: | :--- | :---: |
| 01 | 04/12/2026 | [`01_Vu_Cong_ty_MD_MBBank/`](01_Vu_Cong_ty_MD_MBBank/) | 5 |
| 02 | 01/12/2026 | [`02_Vu_Tuyen_Phuong_Nam/`](02_Vu_Tuyen_Phuong_Nam/) | 7 |
| 03 | 01/12/2026 | [`03_Vu_quach_thi_that/`](03_Vu_quach_thi_that/) | 7 |
| 04 | 01/12/2026 | [`04_Vu_Ta_Thi_Muoi_Ta_Van_Cac/`](04_Vu_Ta_Thi_Muoi_Ta_Van_Cac/) | 7 |
| 05 | 29/11/2026 | [`05_DONE_Vu_Duong_Thi_Phuong_Duong_Hoang_Dung/`](05_DONE_Vu_Duong_Thi_Phuong_Duong_Hoang_Dung/) | 4 |
| 06 | 27/11/2026 | [`06_DONE_Vu_Duong_Thi_Ty_La_Thi_Loan_Khong_KN/`](06_DONE_Vu_Duong_Thi_Ty_La_Thi_Loan_Khong_KN/) | 3 |
| 07 | 27/11/2026 | [`07_DONE_Vu_Nguyen_Thai_Y_Nguyen_Thi_Nguyet/`](07_DONE_Vu_Nguyen_Thai_Y_Nguyen_Thi_Nguyet/) | 5 |
| 08 | 27/11/2026 | [`08_DONE_Vu_Le_Thi_Tim_Nguyen_Thi_Tuyet/`](08_DONE_Vu_Le_Thi_Tim_Nguyen_Thi_Tuyet/) | 5 |
| 09 | 27/11/2026 | [`09_DONE_Vu_Duong_Thi_Ty_La_Thi_Loan/`](09_DONE_Vu_Duong_Thi_Ty_La_Thi_Loan/) | 4 |
| 10 | 27/11/2026 | [`10_DONE_Vu_Le_Thi_Hoan_Thai_Quyen_Anh/`](10_DONE_Vu_Le_Thi_Hoan_Thai_Quyen_Anh/) | 4 |
| 11 | 27/11/2026 | [`11_DONE_Vu_Ho_Van_Phon_Pham_Thi_Vong/`](11_DONE_Vu_Ho_Van_Phon_Pham_Thi_Vong/) | 2 |
| 12 | 26/11/2026 | [`12_Vu_Tran_Thi_Lien_Nguyen_Thi_Huong/`](12_Vu_Tran_Thi_Lien_Nguyen_Thi_Huong/) | 7 |
| 13 | 26/11/2026 | [`13_Vu_Vo_Van_Ut_Vo_Thi_Ut/`](13_Vu_Vo_Van_Ut_Vo_Thi_Ut/) | 5 |
| 14 | 26/11/2026 | [`14_Vu_Bui_Van_Cuoc_Pham_Thi_Qui/`](14_Vu_Bui_Van_Cuoc_Pham_Thi_Qui/) | 7 |
| 15 | 26/11/2026 | [`15_Vu_Le_Thi_Tuyet_Mai_Au_Thi_Kieu_Trang/`](15_Vu_Le_Thi_Tuyet_Mai_Au_Thi_Kieu_Trang/) | 5 |
| 16 | 25/11/2026 | [`16_DONE_Vu_Phan_Van_Bay_Tran_Van_Mung/`](16_DONE_Vu_Phan_Van_Bay_Tran_Van_Mung/) | 2 |
| 17 | 05/11/2026 | [`17_Vu_Nguyen_Ngoc_Hien_Nguyen_Kien_Thanh/`](17_Vu_Nguyen_Ngoc_Hien_Nguyen_Kien_Thanh/) | 4 |
| 18 | 07/04/2026 | [`18_Vu_Lam_Thi_Deo_Vu_Thanh_Do/`](18_Vu_Lam_Thi_Deo_Vu_Thanh_Do/) | 1 |
| 99 | Mẫu | [`99_Mau_Template_Demo/`](99_Mau_Template_Demo/) | 1 |
