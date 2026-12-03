# DMAIC White Belt – Bài giảng (tiếng Việt)

Xem online: https://binhfoodsafety.github.io/dmaic-white-belt-training/

Bộ slide đào tạo **DMAIC White Belt** cho trụ cột Cải tiến Trọng tâm (Focused Improvement – FI) trong TPM, viết lại theo bối cảnh **nhà máy cà phê hòa tan sấy lạnh (freeze-dried)** (rang & trích ly → ly tâm & cô đặc, thu hồi hương → bồn dịch đặc → tạo bọt N2 → cấp đông & nghiền → sấy thăng hoa → QC → đóng gói).

- File bài giảng: [`output/DMAIC_White_Belt_Training_VN.pptx`](output/DMAIC_White_Belt_Training_VN.pptx) – 36 slide, có ghi chú cho giảng viên (speaker notes) ở từng slide.
- Bản trực quan: ít chữ, chủ yếu là icon, ảnh, biểu đồ và sơ đồ (bản đồ quy trình, Pareto, xương cá, chuỗi 5 Why, ma trận ưu tiên, thang chống tái diễn). Phần giải thích chi tiết nằm trong speaker notes.
- Có lồng ghép best practice cập nhật: Gemba & Coaching Kata, "lỗi con người" theo HOP, đo chuyển đổi đến hàng đạt đầu tiên, dùng dữ liệu/AI nhưng kiểm chứng tại xưởng, thang chống tái diễn. Nguồn ở slide "Tài liệu tham khảo".
- Ví dụ xuyên suốt: dự án giảm thành phẩm **out density** sau chuyển đổi PO. Các ví dụ "tại nhà máy" được ẩn danh hóa từ các sự cố/RCA thực tế (không tên người, khách hàng, mã PO, mã thiết bị).
- Tài liệu đã loại bỏ toàn bộ nhãn hiệu công ty, tên thương mại, hệ thống nội bộ và tên người. Mọi số liệu trong ví dụ (tỷ lệ lỗi, đơn giá, lợi ích) là **giả định để minh họa** – hãy thay bằng số liệu thực tế của nhà máy trước khi giảng.

## Nội dung

| Phần | Nội dung chính |
|---|---|
| Mở đầu | Câu nói quen thuộc ở xưởng, bức tranh 74 RCA, mục tiêu & chương trình |
| 1. DMAIC là gì | Bản đồ quy trình & điểm hay xảy ra sự cố, 5 câu hỏi, khi nào cần DMAIC, ai làm gì, 5 thói quen tốt (best practice) |
| 2. DEFINE | Is/Is not, biểu đồ thời gian & mục tiêu, Project charter 1 trang |
| 3. MEASURE | Check-sheet, Pareto, lưu đồ, vấn đề trọng tâm |
| 4. ANALYSE | Xuống xưởng & điều kiện cơ bản, "2 màu" là 2 bệnh, bản đồ lỗi – công đoạn sấy lạnh, xương cá, 5 Why, "lỗi do vận hành" (HOP), kiểm chứng |
| 5. IMPROVE | Ma trận Tác động × Nỗ lực, 5W2H, trước/sau |
| 6. CONTROL | Thang chống tái diễn, OPL, bàn giao & lợi ích, 5 câu hỏi Coaching Kata |
| 7. Thực hành | Bài tập 12 task, kiểm tra nhanh (đáp án trong ghi chú), tài liệu tham khảo |

## Chỉnh sửa và tạo lại file

Toàn bộ slide được sinh từ [`src/build.js`](src/build.js) (thư viện `pptxgenjs`). Sửa nội dung, màu sắc hoặc số liệu trong file này rồi chạy:

```bash
npm install
npm run build
```

`npm install` sẽ cài `pptxgenjs`, `sharp` và `@tabler/icons` (dùng để vẽ icon).

## Hình ảnh & icon

- Icon: [Tabler Icons](https://tabler.io/icons) – giấy phép MIT.
- Ảnh thiết bị & sản phẩm sấy lạnh (`assets/img/fd_*.jpg`) lấy từ tài liệu đào tạo nội bộ.
- Các ảnh còn lại trong [`assets/img/`](assets/img) lấy từ Wikimedia Commons (CC BY / CC BY-SA / Public domain). Tác giả, giấy phép và link gốc của từng ảnh nằm trong [`assets/img/credits.json`](assets/img/credits.json) và được ghi ở slide "Nguồn tham khảo & hình ảnh".
- Slide OPL có ô trống "[ảnh màn hình SCADA]": thay bằng ảnh chụp màn hình thật của nhà máy.
