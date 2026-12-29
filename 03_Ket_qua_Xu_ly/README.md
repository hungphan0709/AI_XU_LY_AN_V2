# 03_Ket_qua_Xu_ly — KẾT QUẢ XỬ LÝ HỒ SƠ (XẾP NGÀY TẠO MỚI NHẤT Ở TRÊN CÙNG)

Thư mục tổng hợp toàn bộ sản phẩm văn bản đầu ra của hệ thống (Tờ trình, Quyết định Kháng nghị, Thông báo giải quyết đơn, Báo cáo nghiên cứu 6 bước).

## Quy tắc tổ chức & Sắp xếp tự động
- **Định dạng tên thư mục con:** `<Số>_[DONE_]Vu_<Ten_ho_so>/` (ví dụ: `01_Vu_Ho_Van_Phon_Pham_Thi_Vong/` hoặc `01_DONE_Vu_Ho_Van_Phon_Pham_Thi_Vong/`).
- **Thứ tự sắp xếp:** Số **`01_`** luôn là hồ sơ có **ngày tạo gần hiện tại nhất**, giảm dần theo thời gian tạo; thư mục mẫu demo luôn nằm cuối (`99_Mau_Template_Demo/`).
- **Cơ chế tự động:** Mỗi khi [`export_dossier.py`](../01_Flow_Xu_Ly_Don/scripts/export_dossier.py) xuất hồ sơ mới ở Bước 6, hệ thống tự động ghi nhận ngày tạo vào [`01_Flow_Xu_Ly_Don/case_registry.json`](../01_Flow_Xu_Ly_Don/case_registry.json), đánh lại số thứ tự để vụ mới nhất nhảy lên vị trí `01_` trên cùng và cập nhật bảng mục lục bên dưới.

## Danh mục hồ sơ hiện có (Mới nhất → Cũ nhất)

| STT | Ngày tạo | Thư mục hồ sơ | Số văn bản |
| :---: | :---: | :--- | :---: |
| 01 | 17/12/2026 | [`01_Vu_Nguyen_Van_Tu_Lam_Thi_Chat/`](01_Vu_Nguyen_Van_Tu_Lam_Thi_Chat/) | 6 |
| 02 | 17/12/2026 | [`02_Vu_tran_thi_lieu_dang_hong_thao/`](02_Vu_tran_thi_lieu_dang_hong_thao/) | 5 |
| 03 | 17/12/2026 | [`03_Vu_Truong_Tu_Anh_Huynh_Thi_Hong_Hoa/`](03_Vu_Truong_Tu_Anh_Huynh_Thi_Hong_Hoa/) | 7 |
| 04 | 17/12/2026 | [`04_Vu_Nguyen_Van_Cop_Phan_Minh_Sang/`](04_Vu_Nguyen_Van_Cop_Phan_Minh_Sang/) | 5 |
| 05 | 17/12/2026 | [`05_Vu_Nguyen_The_Que_VPBank_Mars/`](05_Vu_Nguyen_The_Que_VPBank_Mars/) | 5 |
| 06 | 17/12/2026 | [`06_Vu_Tong_Van_Dien/`](06_Vu_Tong_Van_Dien/) | 6 |
| 07 | 04/12/2026 | [`07_Vu_Cong_ty_MD_MBBank/`](07_Vu_Cong_ty_MD_MBBank/) | 5 |
| 08 | 01/12/2026 | [`08_Vu_Tuyen_Phuong_Nam/`](08_Vu_Tuyen_Phuong_Nam/) | 7 |
| 09 | 01/12/2026 | [`09_Vu_quach_thi_that/`](09_Vu_quach_thi_that/) | 7 |
| 10 | 01/12/2026 | [`10_Vu_Ta_Thi_Muoi_Ta_Van_Cac/`](10_Vu_Ta_Thi_Muoi_Ta_Van_Cac/) | 7 |
| 11 | 29/11/2026 | [`11_DONE_Vu_Duong_Thi_Phuong_Duong_Hoang_Dung/`](11_DONE_Vu_Duong_Thi_Phuong_Duong_Hoang_Dung/) | 4 |
| 12 | 27/11/2026 | [`12_DONE_Vu_Duong_Thi_Ty_La_Thi_Loan_Khong_KN/`](12_DONE_Vu_Duong_Thi_Ty_La_Thi_Loan_Khong_KN/) | 3 |
| 13 | 27/11/2026 | [`13_DONE_Vu_Nguyen_Thai_Y_Nguyen_Thi_Nguyet/`](13_DONE_Vu_Nguyen_Thai_Y_Nguyen_Thi_Nguyet/) | 5 |
| 14 | 27/11/2026 | [`14_DONE_Vu_Le_Thi_Tim_Nguyen_Thi_Tuyet/`](14_DONE_Vu_Le_Thi_Tim_Nguyen_Thi_Tuyet/) | 5 |
| 15 | 27/11/2026 | [`15_DONE_Vu_Duong_Thi_Ty_La_Thi_Loan/`](15_DONE_Vu_Duong_Thi_Ty_La_Thi_Loan/) | 4 |
| 16 | 27/11/2026 | [`16_DONE_Vu_Le_Thi_Hoan_Thai_Quyen_Anh/`](16_DONE_Vu_Le_Thi_Hoan_Thai_Quyen_Anh/) | 4 |
| 17 | 27/11/2026 | [`17_DONE_Vu_Ho_Van_Phon_Pham_Thi_Vong/`](17_DONE_Vu_Ho_Van_Phon_Pham_Thi_Vong/) | 2 |
| 18 | 26/11/2026 | [`18_Vu_Tran_Thi_Lien_Nguyen_Thi_Huong/`](18_Vu_Tran_Thi_Lien_Nguyen_Thi_Huong/) | 7 |
| 19 | 26/11/2026 | [`19_Vu_Vo_Van_Ut_Vo_Thi_Ut/`](19_Vu_Vo_Van_Ut_Vo_Thi_Ut/) | 5 |
| 20 | 26/11/2026 | [`20_Vu_Bui_Van_Cuoc_Pham_Thi_Qui/`](20_Vu_Bui_Van_Cuoc_Pham_Thi_Qui/) | 13 |
| 21 | 26/11/2026 | [`21_Vu_Le_Thi_Tuyet_Mai_Au_Thi_Kieu_Trang/`](21_Vu_Le_Thi_Tuyet_Mai_Au_Thi_Kieu_Trang/) | 5 |
| 22 | 25/11/2026 | [`22_DONE_Vu_Phan_Van_Bay_Tran_Van_Mung/`](22_DONE_Vu_Phan_Van_Bay_Tran_Van_Mung/) | 2 |
| 23 | 05/11/2026 | [`23_Vu_Nguyen_Ngoc_Hien_Nguyen_Kien_Thanh/`](23_Vu_Nguyen_Ngoc_Hien_Nguyen_Kien_Thanh/) | 4 |
| 24 | 07/04/2026 | [`24_Vu_Lam_Thi_Deo_Vu_Thanh_Do/`](24_Vu_Lam_Thi_Deo_Vu_Thanh_Do/) | 1 |
| 99 | Mẫu | [`99_Mau_Template_Demo/`](99_Mau_Template_Demo/) | 1 |
