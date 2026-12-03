# DMAIC White Belt – Bài giảng (tiếng Việt)

Bộ slide đào tạo **DMAIC White Belt** cho trụ cột Cải tiến Trọng tâm (Focused Improvement – FI) trong TPM, viết lại theo bối cảnh **nhà máy cà phê hòa tan sấy lạnh (freeze-dried)** (rang & trích ly → ly tâm & cô đặc, thu hồi hương → bồn dịch đặc → tạo bọt N2 → cấp đông & nghiền → sấy thăng hoa → QC → đóng gói).

- File bài giảng: [`output/DMAIC_White_Belt_Training_VN.pptx`](output/DMAIC_White_Belt_Training_VN.pptx) – 55 slide, có ghi chú cho giảng viên (speaker notes) ở từng slide.
- Thời lượng đề xuất: 2 ngày (lý thuyết + bài tập tình huống + đi Gemba).
- Ví dụ xuyên suốt: dự án giảm thành phẩm **out density** sau chuyển đổi PO. Các ví dụ "tại nhà máy" được ẩn danh hóa từ các sự cố/RCA thực tế (không tên người, khách hàng, mã PO, mã thiết bị).
- Tài liệu đã loại bỏ toàn bộ nhãn hiệu công ty, tên thương mại, hệ thống nội bộ và tên người. Mọi số liệu trong ví dụ (tỷ lệ lỗi, đơn giá, lợi ích) là **giả định để minh họa** – hãy thay bằng số liệu thực tế của nhà máy trước khi giảng.

## Nội dung

| Phần | Nội dung chính |
|---|---|
| Mở đầu | Mục tiêu, chương trình 2 ngày, nội quy & an toàn |
| 1. Giới thiệu | Thống kê sự cố chất lượng tại nhà máy, DMAIC 5 bước, 3 kết quả chính, vai trò, lộ trình Belt, chọn công cụ theo độ phức tạp |
| 2. DEFINE | Is/Is not, biểu đồ thời gian, công thức mục tiêu, SMART, lợi ích, nhóm, ma trận năng lực, kế hoạch, Project charter |
| 3. MEASURE | Phân tầng, độ tin cậy dữ liệu, kế hoạch 5W1H, check-sheet, Pareto, lưu đồ, phát biểu vấn đề trọng tâm |
| 4. ANALYSE | Điều kiện cơ bản, Go & See, brainstorming, xương cá 6M, 5 Why, kiểm chứng nguyên nhân |
| 5. IMPROVE | Ma trận Tác động × Nỗ lực, kế hoạch 5W2H, đánh giá trước/sau, khi chưa đạt mục tiêu |
| 6. CONTROL | Các loại tiêu chuẩn, OPL mẫu, đào tạo & kiểm tra hiệu lực, lợi ích & bàn giao, SWOT, Storyboard |
| 7. Thực hành | Bài tập tình huống 12 task, câu hỏi kiểm tra trước/sau (đáp án trong ghi chú) |

## Chỉnh sửa và tạo lại file

Toàn bộ slide được sinh từ [`src/build.js`](src/build.js) (thư viện `pptxgenjs`). Sửa nội dung, màu sắc hoặc số liệu trong file này rồi chạy:

```bash
npm install
npm run build
```
