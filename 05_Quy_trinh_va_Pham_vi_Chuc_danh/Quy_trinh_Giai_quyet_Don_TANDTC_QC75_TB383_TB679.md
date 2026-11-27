# QUY TRÌNH NỘI BỘ GIẢI QUYẾT ĐƠN ĐỀ NGHỊ GIÁM ĐỐC THẨM, TÁI THẨM TẠI TANDTC
## (TỔNG HỢP THEO QUY CHẾ 75/QĐ-CA, THÔNG BÁO 383/TB-TANDTC VÀ THÔNG BÁO 679/TB-TANDTC NĂM 2026)

---

> **MỤC TIÊU & TẦM QUAN TRỌNG:**
> Đây là cẩm nang pháp lý và quy chuẩn vận hành nội bộ chuẩn xác nhất tại TANDTC trong năm 2026, phản ánh đúng cơ chế làm việc thực tế hàng ngày của Thẩm tra viên và Thư ký viên các Vụ Giám đốc kiểm tra (Vụ GĐKT I, II, III, IV).
> 
> Hệ thống quy định này gồm 3 văn bản cốt lõi:
> 1. **Quy chế số 75/QĐ-CA** ngày 06/4/2026 của Chánh án TANDTC Nguyễn Văn Quảng: Khung quy chế tổng thể về quy trình giải quyết đơn GĐT/TT.
> 2. **Thông báo số 383/TB-TANDTC** ngày 22/6/2026 của Chánh án TANDTC Nguyễn Văn Quảng: **Cải cách đột phá rút gọn quy trình**, giảm tải tầng nấc duyệt để đẩy nhanh tiến độ giải quyết đơn.
> 3. **Thông báo số 679/TB-TANDTC** ngày 03/11/2026 của Phó Chánh án TANDTC Nguyễn Văn Tiến: **Chỉ đạo tiếp tục áp dụng toàn diện quy trình rút gọn theo Thông báo 383** cho tới khi có văn bản mới.

---

## PHẦN I: SƠ ĐỒ 2 LUỒNG GIẢI QUYẾT ĐƠN THEO CƠ CHẾ RÚT GỌN (TB 383 & TB 679)

```mermaid
flowchart TD
    Dossier["Hồ sơ / Đơn đề nghị GĐT, TT tại TANDTC"] --> StepResearch["Thẩm tra viên / Thư ký Vụ GĐKT<br>Nghiên cứu hồ sơ & Lập Tờ trình"]
    
    StepResearch --> Decision{"Kết quả nghiên cứu<br>tại Bước 5?"}
    
    Decision -- "KHÔNG CÓ CĂN CỨ KHÁNG NGHỊ<br>(Đề xuất trả lời đơn)" --> FlowRutGon["<b>LUỒNG RÚT GỌN (Mục 2.3 TB 383):</b><br>1. Lập Tờ trình rút gọn.<br>2. Dự thảo Thông báo trả lời đơn.<br>3. Trực tiếp làm việc với Thẩm phán.<br><i>(Không bắt buộc qua Lãnh đạo Vụ)</i>"]
    
    FlowRutGon --> TP_Sign["<b>Thẩm phán duyệt ký Thông báo</b><br>- Tự chịu trách nhiệm về quyết định.<br>- Công chức ký nháy văn bản.<br>- Phát hành trong <b>03 ngày làm việc</b>.<br>- Gửi 01 bản cho Vụ trưởng để theo dõi."]
    
    Decision -- "CÓ CĂN CỨ KHÁNG NGHỊ<br>hoặc Vụ việc phức tạp" --> FlowPhucTap["<b>LUỒNG TẬP THỂ (Mục 2.3c TB 383):</b><br>1. Lập Tờ trình toàn diện 6 bước.<br>2. Báo cáo Vụ trưởng Vụ GĐKT.<br>3. Báo cáo Phó Chánh án phụ trách đơn vị."]
    
    FlowPhucTap --> HopTo5["<b>Họp Tổ Thẩm phán:</b><br>- Phó Chánh án chủ trì.<br>- Gồm <b>05 Thẩm phán TANDTC</b> xem xét.<br>- Ban hành Dự thảo QĐ Kháng nghị<br>hoặc Thông báo giải quyết trong <b>05 ngày</b>."]
    
    HopTo5 --> CA_Review["Vụ việc nhạy cảm / có ý kiến khác nhau<br>$\rightarrow$ Báo cáo Chánh án TANDTC xem xét, quyết định."]

    style FlowRutGon fill:#e8f8f5,stroke:#27ae60,stroke-width:2px
    style FlowPhucTap fill:#fff3e0,stroke:#f57c00,stroke-width:2px
    style TP_Sign fill:#d4efdf,stroke:#1e8449,stroke-width:2px
    style HopTo5 fill:#fdebd0,stroke:#d35400,stroke-width:2px
```

---

## PHẦN II: CHI TIẾT 2 LUỒNG NGHIỆP VỤ & TRÁCH NHIỆM CHỨC DANH

### LUỒNG 1: ĐỀ XUẤT TRẢ LỜI ĐƠN — "QUY TRÌNH RÚT GỌN ĐẶC BIỆT" (MỤC 2.3 TB 383)
Đây là cải cách then chốt nhất giúp Thẩm tra viên, Thư ký giải quyết nhanh số lượng lớn các đơn khiếu nại không có căn cứ mà không bị nghẽn ở khâu ký duyệt:

1. **Trách nhiệm của Công chức nghiên cứu (Thẩm tra viên / Thư ký):**
   - Lập **Tờ trình rút gọn**: Tập trung phân tích ngắn gọn, sắc bén các lý do đương sự khiếu nại và chỉ rõ căn cứ bản án cấp dưới đã giải quyết đúng pháp luật.
   - **Bắt buộc dự thảo sẵn Thông báo giải quyết đơn** đính kèm theo Tờ trình.
   - **Ký nháy văn bản:** 
     + Công chức nghiên cứu chịu trách nhiệm ký nháy vào văn bản trả lời của Thẩm phán TAND bậc 3.
     + Công chức giúp việc của Thẩm phán TANDTC chịu trách nhiệm ký nháy vào văn bản trả lời của Thẩm phán TANDTC.
2. **Trách nhiệm của Thẩm phán (`Thẩm phán TANDTC` / `Thẩm phán TAND bậc 3`):**
   - Nghiên cứu trực tiếp hồ sơ cùng công chức nghiên cứu **mà KHÔNG BẮT BUỘC phải có sự tham gia của Lãnh đạo Vụ**.
   - Thẩm phán phải có quan điểm giải quyết rõ ràng, cụ thể.
   - **Duyệt ký Thông báo giải quyết đơn và tự chịu trách nhiệm về quyết định của mình**.
3. **Thời hạn phát hành & Lưu trữ:**
   - Trong thời hạn **03 ngày làm việc** kể từ ngày Thẩm phán ký duyệt, công chức phải phát hành Thông báo giải quyết đơn.
   - Đồng thời gửi **01 bản tới Vụ trưởng Vụ Giám đốc kiểm tra** để theo dõi, tổng hợp quản lý.

---

### LUỒNG 2: ĐỀ XUẤT CÓ CĂN CỨ KHÁNG NGHỊ HOẶC VỤ ÁN PHỨC TẠP
Áp dụng đối với các vụ việc phát hiện sai lầm nghiêm trọng của Tòa cấp dưới cần kháng nghị, hoặc vụ án có vướng mắc phức tạp về đánh giá chứng cứ:

1. **Thẩm tra viên / Thư ký:**
   - Soạn thảo **Tờ trình toàn diện 6 bước** đầy đủ bút lục, đối chiếu chứng cứ và ma trận phân tích điều luật.
   - Soạn sẵn **Dự thảo Quyết định Kháng nghị** theo đúng phôi phát hành gốc của TANDTC.
2. **Lãnh đạo Vụ Giám đốc kiểm tra (Vụ trưởng / Phó Vụ trưởng):**
   - Tổng hợp, cho ý kiến chỉ đạo nghiệp vụ và báo cáo Phó Chánh án TANDTC phụ trách khối.
3. **Phiên họp Tổ 05 Thẩm phán (Phó Chánh án chủ trì):**
   - Phó Chánh án phụ trách (với tư cách Tổ trưởng Tổ Thẩm phán) quyết định tổ chức và chủ trì phiên họp gồm **05 Thẩm phán TANDTC** để thảo luận tập thể.
   - **Thời hạn chốt:** Trong thời hạn **05 ngày làm việc** kể từ khi kết thúc phiên họp, phải ban hành Thông báo giải quyết hoặc hoàn thiện Dự thảo Quyết định Kháng nghị.
   - Nếu có nhiều ý kiến không thống nhất hoặc vụ án nhạy cảm, phức tạp $\rightarrow$ Báo cáo Chánh án TANDTC xem xét, quyết định.

---

## PHẦN III: PHẠM VI THẨM QUYỀN CÁC CẤP CHỨC DANH THEO QUY CHẾ 75

| Cấp Chức danh | Thẩm quyền & Trách nhiệm chính trong công tác Đơn GĐT/TT |
| :--- | :--- |
| **Chánh án TANDTC** | - Quyết định kháng nghị hoặc không kháng nghị các vụ án lớn, phức tạp, nhạy cảm chính trị/xã hội.<br>- Phân công giải quyết án; ủy quyền cho Phó Chánh án phân công Thẩm phán.<br>- Kháng nghị bản án của TAND cấp huyện/khu vực khi xét thấy cần thiết *(Khoản 3 Điều 2 NQ 01)*. |
| **Phó Chánh án TANDTC** *(phụ trách lĩnh vực)* | - Phụ trách chỉ đạo, đôn đốc toàn diện công tác giải quyết đơn của khối.<br>- Làm Tổ trưởng Tổ Thẩm phán, chủ trì họp Tổ 05 Thẩm phán giải quyết án phức tạp/đề xuất kháng nghị.<br>- Duyệt ký Quyết định kháng nghị, Thông báo giải quyết theo ủy quyền của Chánh án.<br>- Ký quyết định tạm đình chỉ hoặc hoãn thi hành án khi có căn cứ. |
| **Thẩm phán TANDTC & Thẩm phán TAND bậc 3** | - Trực tiếp nghiên cứu hồ sơ cùng công chức Vụ GĐKT.<br>- **Ký duyệt Thông báo trả lời đơn** đối với các vụ việc không có căn cứ kháng nghị (theo TB 383 & 679).<br>- Tham gia phiên họp Tổ Thẩm phán, biểu quyết đường lối xử lý vụ án.<br>- Chịu trách nhiệm cá nhân về quan điểm và quyết định ký duyệt của mình. |
| **Vụ trưởng Vụ GĐKT** | - Quản lý, điều phối tổng thể tiến độ giải quyết đơn của Vụ.<br>- Rà soát, xác định các vụ việc cần rút hồ sơ hoặc có đủ điều kiện giải quyết không cần rút hồ sơ.<br>- Báo cáo Phó Chánh án tổ chức họp Tổ Thẩm phán đối với án phức tạp/đề xuất kháng nghị.<br>- Nhận 01 bản Thông báo giải quyết rút gọn của Thẩm phán để theo dõi số liệu. |
| **Thẩm tra viên / Thư ký Vụ GĐKT** | - Tiếp nhận hồ sơ, nghiên cứu chuyên sâu, phát hiện sai sót của bản án cấp dưới.<br>- Soạn Tờ trình (rút gọn hoặc toàn diện) và Dự thảo văn bản (Thông báo trả lời đơn hoặc QĐ Kháng nghị).<br>- Ký nháy vào văn bản trả lời theo phân công.<br>- Hoàn tất phát hành văn bản trong thời hạn 03 ngày làm việc sau khi Thẩm phán ký. |

---

## PHẦN IV: CẬP NHẬT TRỰC TIẾP VÀO WORKFLOW 6 BƯỚC CỦA HỆ THỐNG AI

Hệ thống AI vận hành kết hợp chặt chẽ giữa **chất lượng phân tích hồ sơ chi tiết (0% bịa đặt)** và **cơ chế rút gọn tầng nấc duyệt ký theo Thông báo 383 & 679**:

1. **Nguyên tắc soạn Tờ trình tại Bước 5 (áp dụng cho MỌI phương án):**
   - **Không cắt xén, viết sơ sài nội dung Tờ trình:** Dù đề xuất **Kháng nghị**, **Trả lời đơn (Không kháng nghị)** hay **nhiều phương án song song (2, 3, 4... phương án)**, nội dung Tờ trình vẫn phải phân tích **chi tiết, rõ ràng, cụ thể, bám sát 100% tài liệu trong hồ sơ**, không tự suy diễn/bịa nội dung.
   - Chế độ rút gọn theo TB 383/679 chỉ áp dụng cho **tầng nấc duyệt ký** (tùy chọn ẩn Mục 3–5 Lãnh đạo ở cuối Tờ trình khi trình trực tiếp Thẩm phán duyệt ký Thông báo trả lời đơn; mặc định giữ đầy đủ mục duyệt trừ khi User yêu cầu).
   - User chọn phương án nào tại Bước 5 thì hệ thống đi đúng phương án đó; chọn 2, 3 hay 4 phương án cùng lúc thì soạn lập luận độc lập cho từng phương án.

2. **Tại Bước 5.5 & 6 (Menu động theo phương án đã chốt & Xuất văn bản):**
   - **Nhánh Kháng nghị:** Cho phép xuất chỉ `Tờ trình chi tiết` (trình duyệt trước), chỉ `Quyết định Kháng nghị` (khi Tờ trình được chấp thuận), hoặc trọn bộ `Tờ trình + Quyết định Kháng nghị` (+ tùy chọn Báo cáo 6 bước).
   - **Nhánh Trả lời đơn:** Cho phép xuất chỉ `Tờ trình chi tiết` (trình duyệt trước), chỉ `Thông báo giải quyết đơn` (khi Tờ trình được chấp thuận), hoặc trọn bộ `Tờ trình + Thông báo giải quyết đơn` (+ tùy chọn Báo cáo 6 bước).
   - **Nhánh Đa phương án (2, 3, 4... phương án):** Tự động tách riêng từng thư mục con `Phuong_an_<Ma>_<Ten>/` bên trong thư mục vụ án để tránh đè hoặc lẫn file; hỗ trợ xuất chỉ Tờ trình từng phương án (để trình chọn hướng trước) hoặc trọn bộ tất cả các phương án đã chọn.
   - Luôn ghi đúng chức danh cán bộ (`Thẩm tra viên` / `Thư ký viên`) và chức danh ký duyệt (`THẨM PHÁN TANDTC` hoặc `THẨM PHÁN TAND BẬC 3`).
