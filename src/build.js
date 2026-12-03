// Bài giảng DMAIC White Belt – phiên bản trung lập (không nhãn hiệu, không tên người/khách hàng/mã PO)
// Bối cảnh: nhà máy cà phê hòa tan sấy lạnh (freeze-dried): rang → trích ly → cô đặc → bồn dịch đặc
//           → tạo bọt (N2) → cấp đông & nghiền → sấy thăng hoa → đóng gói
// Ví dụ lấy từ các dạng sự cố thực tế của nhà máy (đã ẩn danh, số liệu làm tròn/minh họa).
// Chạy: node src/build.js  → output/DMAIC_White_Belt_Training_VN.pptx
const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");

const OUT_DIR = path.join(__dirname, "..", "output");
fs.mkdirSync(OUT_DIR, { recursive: true });
const OUT = process.argv[2] ? path.resolve(process.argv[2]) : path.join(OUT_DIR, "DMAIC_White_Belt_Training_VN.pptx");

// ---------- Theme ----------
const THEME = {
  name: "Espresso Line",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "2B1B14", lt1: "FFFFFF", dk2: "4A3B33", lt2: "F3EFEC",
    accent1: "8C4A2F", accent2: "C8873F", accent3: "2E6E62",
    accent4: "3E5C8A", accent5: "6B3F69", accent6: "B23A3A",
    hlink: "3E5C8A", folHlink: "6B3F69",
  },
};
const T = THEME.colors;
const FOOT = "Đào tạo DMAIC White Belt  |  Cà phê hòa tan sấy lạnh  |  Trụ cột FI – TPM";

const PH = {
  D: { name: "DEFINE", vn: "Xác định", color: T.accent1 },
  M: { name: "MEASURE", vn: "Đo lường", color: T.accent2 },
  A: { name: "ANALYSE", vn: "Phân tích", color: T.accent3 },
  I: { name: "IMPROVE", vn: "Cải tiến", color: T.accent4 },
  C: { name: "CONTROL", vn: "Kiểm soát", color: T.accent5 },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
pres.title = "DMAIC White Belt – Bài giảng";
pres.author = "FI Pillar";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };

// ---------- Layouts ----------
pres.defineSlideMaster({
  title: "DARK_TITLE",
  background: { color: T.dk1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.2, w: 11.7, h: 1.6, fontFace: THEME.headFontFace, fontSize: 44, bold: true, color: "FFFFFF", valign: "bottom" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.95, w: 11.7, h: 1.4, fontFace: THEME.bodyFontFace, fontSize: 20, color: "E8D9CC", valign: "top" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "DIVIDER",
  background: { color: T.dk1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 4.6, y: 1.7, w: 8.1, h: 1.3, fontFace: THEME.headFontFace, fontSize: 40, bold: true, color: "FFFFFF", valign: "bottom" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 4.6, y: 3.15, w: 8.1, h: 3.2, fontFace: THEME.bodyFontFace, fontSize: 18, color: "E8D9CC", valign: "top" }, text: "" } },
    { text: { text: FOOT, options: { x: 0.6, y: 7.0, w: 9, h: 0.3, fontSize: 10, color: "B9A79A", isTextBox: true, margin: 0 } } },
  ],
  slideNumber: { x: 12.3, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: "B9A79A", align: "right" },
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: "FFFFFF" },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.35, w: 11.0, h: 0.85, fontFace: THEME.headFontFace, fontSize: 30, bold: true, color: T.dk1, valign: "middle", align: "left", margin: 0 }, text: "" } },
    { text: { text: FOOT, options: { x: 0.6, y: 7.0, w: 9, h: 0.3, fontSize: 10, color: "8A7B72", isTextBox: true, margin: 0 } } },
  ],
  slideNumber: { x: 12.3, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: "8A7B72", align: "right" },
});

// ---------- Helpers ----------
let currentSection = "";
function section(title) { pres.addSection({ title }); currentSection = title; }
function newSlide(master) { return pres.addSlide({ masterName: master, sectionTitle: currentSection }); }

function badge(s, key, x = 12.05, y = 0.4, d = 0.75) {
  const p = PH[key];
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: p.color }, line: { color: p.color }, objectName: "PhaseBadge" });
  s.addText(key, { x, y, w: d, h: d, align: "center", valign: "middle", fontSize: d * 32, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
}

function content(title, key, notes) {
  const s = newSlide("CONTENT");
  s.addText(title, { placeholder: "title" });
  if (key) badge(s, key);
  if (notes) s.addNotes(notes);
  return s;
}

function card(s, x, y, w, h, head, body, color, o = {}) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: o.fill || T.lt2 }, line: { color: o.fill || T.lt2 }, objectName: "Card" });
  s.addText(head, { x: x + 0.2, y: y + 0.12, w: w - 0.4, h: 0.5, fontSize: o.headSize || 17, bold: true, color: color || T.dk1, valign: "middle", isTextBox: true, margin: 0 });
  if (body) {
    const opts = { x: x + 0.2, y: y + 0.65, w: w - 0.4, h: h - 0.8, fontSize: o.bodySize || 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 };
    if (Array.isArray(body)) {
      s.addText(body.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < body.length - 1, paraSpaceAfter: 4 } })), opts);
    } else s.addText(body, opts);
  }
}

function numCircle(s, x, y, n, color, d = 0.55) {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color }, line: { color } });
  s.addText(String(n), { x, y, w: d, h: d, align: "center", valign: "middle", fontSize: 16, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
}

// Thanh "Ví dụ thực tế" ở cuối slide
function realCase(s, text, y = 6.05, h = 0.75, color = T.accent6) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y, w: 12.1, h, rectRadius: 0.06, fill: { color: "FBEFEA" }, line: { color: "FBEFEA" }, objectName: "RealCase" });
  s.addText([
    { text: "Ví dụ thực tế tại nhà máy: ", options: { bold: true, color } },
    { text },
  ], { x: 0.8, y, w: 11.7, h, fontSize: 14, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
}

const HDR = (cols, color) => cols.map((c) => ({ text: c, options: { bold: true, color: "FFFFFF", fill: { color: color || T.dk1 }, fontSize: 13 } }));
function table(s, rows, o) {
  s.addTable(rows, Object.assign({ x: 0.6, y: 1.5, w: 12.1, fontSize: 13, color: T.dk2, border: { type: "solid", pt: 0.75, color: "D6CCC5" }, valign: "middle", margin: 0.06 }, o));
}

function roadmap(key, rows, notes) {
  const p = PH[key];
  const s = content(`Lộ trình ${p.name} – ${p.vn}`, key, notes);
  const data = [HDR(["Bước", "Mục tiêu", "Công cụ"], p.color)];
  rows.forEach((r, i) => data.push([
    { text: `${i + 1}. ${r[0]}`, options: { bold: true, color: T.dk1 } },
    { text: r[1] },
    { text: r[2], options: { color: p.color, bold: true } },
  ]));
  table(s, data, { colW: [3.4, 5.6, 3.1], y: 1.45, fontSize: 14, rowH: 0.48 });
  return s;
}

function divider(key, goal, output, notes) {
  const p = PH[key];
  const s = newSlide("DIVIDER");
  s.addShape(pres.shapes.OVAL, { x: 0.9, y: 1.7, w: 3.0, h: 3.0, fill: { color: p.color }, line: { color: p.color }, objectName: "PhaseDisc" });
  s.addText(key, { x: 0.9, y: 1.7, w: 3.0, h: 3.0, align: "center", valign: "middle", fontSize: 110, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  s.addText(`${p.name} – ${p.vn}`, { placeholder: "title" });
  s.addText([
    { text: "Mục tiêu: ", options: { bold: true, color: "FFFFFF" } },
    { text: goal, options: { breakLine: true } },
    { text: " ", options: { breakLine: true, fontSize: 10 } },
    { text: "Đầu ra: ", options: { bold: true, color: "FFFFFF" } },
    { text: output },
  ], { placeholder: "body" });
  if (notes) s.addNotes(notes);
}

const AXIS = {
  catAxisLabelColor: "6B5D55", valAxisLabelColor: "6B5D55", catAxisLabelFontSize: 12, valAxisLabelFontSize: 12,
  catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
  titleFontSize: 14, titleColor: T.dk1, titleFontFace: "+mn-lt", legendFontSize: 12, legendFontFace: "+mn-lt",
};

// =====================================================================
// SECTION 0 – MỞ ĐẦU
// =====================================================================
section("Mở đầu");
{
  const s = newSlide("DARK_TITLE");
  s.addText("DMAIC White Belt", { placeholder: "title" });
  s.addText("Giải quyết vấn đề có hệ thống tại nhà máy cà phê hòa tan sấy lạnh\nTrụ cột Cải tiến Trọng tâm (Focused Improvement – FI) | TPM", { placeholder: "body" });
  ["D", "M", "A", "I", "C"].forEach((k, i) => {
    s.addShape(pres.shapes.OVAL, { x: 0.8 + i * 0.85, y: 1.2, w: 0.65, h: 0.65, fill: { color: PH[k].color }, line: { color: PH[k].color } });
    s.addText(k, { x: 0.8 + i * 0.85, y: 1.2, w: 0.65, h: 0.65, align: "center", valign: "middle", fontSize: 22, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  });
  s.addNotes("Chào mừng học viên. Mục đích khóa học: trang bị năng lực dẫn dắt một dự án DMAIC cấp White Belt trên chính công đoạn của mình (rang, trích ly, cô đặc, sấy lạnh, đóng gói, QA, kho). Toàn bộ ví dụ trong khóa học lấy từ các dạng sự cố thực tế của nhà máy, đã ẩn tên người, khách hàng và mã lô; số liệu được làm tròn để minh họa. Thời lượng đề xuất: 2 ngày.");
}
{
  const s = content("Mục tiêu khóa học", null, "Nhấn mạnh: khóa học KHÔNG phải lớp thống kê. Trọng tâm là áp dụng thực tế trên dự án thật. Sau khóa học, mỗi nhóm khởi động một dự án WB từ danh sách sự cố lặp lại của nhà máy và trình bày Toll gate Define trong 2–4 tuần.");
  const items = [
    ["Hiểu", "DMAIC là gì, khác gì so với một RCA nhanh, và khi nào dùng cấp White Belt", T.accent1],
    ["Áp dụng", "Công cụ cơ bản: Is/Is not, biểu đồ thời gian, Pareto, xương cá, 5 Why, 5W2H, SOP/OPL", T.accent2],
    ["Dẫn dắt", "Một dự án WB thực tế: thành lập nhóm, lập kế hoạch, qua các Toll gate", T.accent3],
    ["Duy trì", "Chuẩn hóa để sự cố không lặp lại, đào tạo vận hành và nhân rộng sang công đoạn khác", T.accent5],
  ];
  items.forEach((it, i) => card(s, 0.6 + i * 3.05, 1.6, 2.85, 3.4, it[0], it[1], it[2], { headSize: 22, bodySize: 16 }));
  realCase(s, "nhiều sự cố chất lượng trong năm có cùng nguyên nhân gốc và lặp lại 2–3 lần dù đã làm RCA. DMAIC giúp xử lý dứt điểm các vấn đề lặp lại đó.", 5.4, 0.9);
}
{
  const s = content("Chương trình 2 ngày", null, "Điều chỉnh thời gian theo ca sản xuất của học viên. Phiên Gemba nên thực hiện tại khu vực tạo bọt/sấy lạnh hoặc trích ly khi đang chạy, có leadman đi cùng, tuân thủ bảo hộ, GMP và quy định phòng lạnh.");
  const rows = [
    HDR(["Thời gian", "Ngày 1", "Ngày 2"]),
    ["08:00 – 09:30", "Giới thiệu, đánh giá đầu vào, bức tranh sự cố nhà máy, tổng quan DMAIC & vai trò", "ANALYSE: điều kiện cơ bản, brainstorming, xương cá, 5 Why"],
    ["09:45 – 12:00", "DEFINE: Is/Is not, KPI, mục tiêu, lợi ích, nhóm, Project charter", "Thực hành Task 8–9 + Go & See tại khu tạo bọt / sấy lạnh"],
    ["13:00 – 15:00", "MEASURE: phân tầng, độ tin cậy dữ liệu, kế hoạch thu thập, Pareto", "IMPROVE: ma trận Tác động × Nỗ lực, kế hoạch hành động 5W2H"],
    ["15:15 – 17:00", "Lưu đồ quy trình, phát biểu vấn đề trọng tâm – Thực hành Task 1–7", "CONTROL: SOP, OPL, Poka-yoke, nhân rộng, Storyboard, đánh giá cuối khóa"],
  ];
  table(s, rows, { colW: [2.1, 5.0, 5.0], y: 1.6, fontSize: 15, rowH: 0.95 });
}
{
  const s = content("Nội quy lớp học & an toàn", null, "Nhắc quy định an toàn khi xuống xưởng: bảo hộ lao động, GMP, không mang vật dụng rời (đèn pin, bút…) vào khu vực có sản phẩm hở, cảnh giác nước nóng/hơi tại khu trích ly, quần áo ấm và làm việc theo cặp trong phòng lạnh.");
  const rules = [
    ["Đúng giờ", "Bắt đầu và kết thúc đúng giờ, kể cả sau giải lao"],
    ["Điện thoại im lặng", "Chỉ nghe máy khi khẩn cấp từ sản xuất"],
    ["Tôn trọng", "Không nói chuyện riêng, mọi ý kiến đều có giá trị"],
    ["Tham gia", "Chia sẻ sự cố thật từ công đoạn của mình"],
    ["An toàn trước tiên", "Bảo hộ, GMP, nước nóng/hơi, phòng lạnh khi xuống Gemba"],
    ["Dữ liệu là sự thật", "Nói bằng số liệu, kiểm chứng tại hiện trường"],
  ];
  rules.forEach((r, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.6 + col * 6.1, y = 1.6 + row * 1.7;
    numCircle(s, x, y + 0.1, i + 1, i === 4 ? T.accent6 : T.accent1, 0.7);
    s.addText(r[0], { x: x + 0.95, y, w: 4.9, h: 0.5, fontSize: 19, bold: true, color: T.dk1, isTextBox: true, margin: 0 });
    s.addText(r[1], { x: x + 0.95, y: y + 0.5, w: 4.9, h: 0.8, fontSize: 15, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
}

// =====================================================================
// SECTION 1 – GIỚI THIỆU DMAIC
// =====================================================================
section("1. Giới thiệu DMAIC");
{
  const s = newSlide("DIVIDER");
  s.addShape(pres.shapes.OVAL, { x: 0.9, y: 1.7, w: 3.0, h: 3.0, fill: { color: T.accent2 }, line: { color: T.accent2 } });
  s.addText("1", { x: 0.9, y: 1.7, w: 3.0, h: 3.0, align: "center", valign: "middle", fontSize: 110, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  s.addText("Giới thiệu DMAIC", { placeholder: "title" });
  s.addText("Bức tranh sự cố của nhà máy\nDMAIC trong TPM và trụ cột Cải tiến Trọng tâm\nVai trò trong dự án và lộ trình năng lực", { placeholder: "body" });
}
{
  const s = content("Bức tranh sự cố của nhà máy trong 12 tháng", null, "Tổng hợp từ danh sách RCA của nhà máy trong 12 tháng gần nhất, đã gom theo nhóm dạng lỗi. Hỏi học viên: nhóm nào lặp lại nhiều nhất ở công đoạn của mình? Lưu ý: một số nhóm (density, ẩm sau sự cố sấy, vi sinh dịch đặc) xuất hiện nhiều lần với cùng nguyên nhân gốc → ứng viên tốt cho dự án DMAIC.");
  const labels = ["Bao bì, nhãn, kho", "Density thành phẩm", "Ẩm, vón, 2 màu (sấy)", "Nhiễm chéo khi chuyển đổi", "Màu, hương, acidity", "Vi sinh", "Vật thể lạ", "Thiết bị khác"];
  const vals = [10, 8, 8, 6, 6, 5, 4, 2];
  s.addChart(pres.charts.BAR, [{ name: "Số RCA chất lượng", labels, values: vals }], Object.assign({}, AXIS, {
    x: 0.6, y: 1.45, w: 7.6, h: 5.3, barDir: "bar", chartColors: [T.accent1], barGapWidthPct: 45,
    catAxisOrientation: "maxMin", showValue: true, dataLabelPosition: "outEnd", dataLabelColor: T.dk2, dataLabelFontSize: 12, dataLabelFontFace: "+mn-lt",
    showTitle: true, title: "RCA chất lượng theo nhóm dạng lỗi (49 hồ sơ)", showLegend: false,
    valGridLine: { color: "E5DDD8", size: 0.5 }, catGridLine: { style: "none" }, valAxisMinVal: 0,
  }));
  const st = [["74", "hồ sơ RCA trong 12 tháng", T.accent1], ["66%", "là sự cố chất lượng", T.accent2], ["3+", "nhóm lỗi lặp lại cùng nguyên nhân gốc", T.accent6]];
  st.forEach((x, i) => {
    s.addText(x[0], { x: 8.6, y: 1.5 + i * 1.75, w: 4.1, h: 0.95, fontSize: 48, bold: true, color: x[2], fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
    s.addText(x[1], { x: 8.6, y: 2.45 + i * 1.75, w: 4.1, h: 0.5, fontSize: 15, color: T.dk2, isTextBox: true, margin: 0 });
  });
}
{
  const s = content("DMAIC: 5 bước giải quyết vấn đề có cấu trúc", null, "DMAIC là phương pháp giải quyết vấn đề từng bước, dựa trên dữ liệu, để cải tiến bền vững. Khác với RCA nhanh (xử lý 1 sự cố), DMAIC nhìn vào chuỗi dữ liệu nhiều tháng để tìm nguyên nhân chung của các sự cố lặp lại. Một số bước có tính lặp: nếu Improve không đạt mục tiêu có thể phải quay lại Measure/Analyse.");
  const steps = [
    ["D", ["Mô tả vấn đề & mục tiêu", "Lợi ích tài chính, an toàn, chất lượng", "Nhóm & kế hoạch"]],
    ["M", ["Lập kế hoạch & thu thập dữ liệu", "Đánh giá độ tin cậy dữ liệu", "Xác định vùng trọng tâm"]],
    ["A", ["Khôi phục điều kiện cơ bản", "Tìm nguyên nhân gốc", "Kiểm chứng bằng dữ liệu"]],
    ["I", ["Xây dựng & ưu tiên giải pháp", "Thực hiện kế hoạch hành động", "Đánh giá đạt mục tiêu"]],
    ["C", ["Chuẩn hóa cải tiến", "Đào tạo người liên quan", "Theo dõi & nhân rộng"]],
  ];
  steps.forEach((st, i) => {
    const p = PH[st[0]];
    const x = 0.6 + i * 2.47;
    s.addShape(pres.shapes.CHEVRON, { x, y: 1.55, w: 2.4, h: 1.0, fill: { color: p.color }, line: { color: p.color } });
    s.addText(`${p.name}\n${p.vn}`, { x: x + 0.35, y: 1.55, w: 1.75, h: 1.0, align: "center", valign: "middle", fontSize: 14, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.05, y: 2.8, w: 2.25, h: 2.9, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
    s.addText(st[1].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < 2, paraSpaceAfter: 8 } })), { x: x + 0.15, y: 2.95, w: 2.05, h: 2.6, fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
  s.addText("Quay lại Measure/Analyse nếu Improve chưa đạt mục tiêu", { x: 0.6, y: 6.0, w: 12.1, h: 0.45, fontSize: 15, italic: true, color: T.accent6, isTextBox: true, margin: 0 });
}
{
  const s = content("Ba kết quả chính của một dự án DMAIC", null, "Một dự án DMAIC thành công không chỉ cải thiện KPI. Nó còn để lại tiêu chuẩn giúp duy trì kết quả, và nâng năng lực của các thành viên (cập nhật Ma trận năng lực trước/sau dự án).");
  const d = [
    ["Kết quả KPI", "Đạt mục tiêu đo được: giảm tấn hàng không phù hợp, giảm hàng phải dry mix / rework, giảm dừng máy… và lợi ích được xác nhận", T.accent1, "1"],
    ["Tiêu chuẩn bền vững", "SOP chuyển đổi, bảng thông số chuẩn, CIL, OPL, alarm/interlock trên SCADA… giúp sự cố không lặp lại", T.accent3, "2"],
    ["Năng lực con người", "Thành viên nhóm học và áp dụng công cụ, nâng cấp độ trên Ma trận năng lực, sẵn sàng dẫn dắt dự án tiếp theo", T.accent5, "3"],
  ];
  d.forEach((it, i) => {
    const x = 0.6 + i * 4.1;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.6, w: 3.85, h: 4.6, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
    numCircle(s, x + 0.3, 1.9, it[3], it[2], 0.9);
    s.addText(it[0], { x: x + 0.3, y: 3.0, w: 3.3, h: 0.6, fontSize: 22, bold: true, color: it[2], isTextBox: true, margin: 0 });
    s.addText(it[1], { x: x + 0.3, y: 3.7, w: 3.3, h: 2.3, fontSize: 16, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
}
{
  const s = content("Vai trò trong dự án DMAIC", null, "Sponsor (thường là Trưởng bộ phận sản xuất/QA) phê duyệt và gỡ rào cản; Process owner (ví dụ phụ trách công đoạn sấy lạnh) nhận bàn giao ở Control. Kế toán/Tài chính xác nhận lợi ích tài chính khi dự án có tiết kiệm.");
  const roles = [
    ["Nhà tài trợ (Sponsor)", "Chọn & phê duyệt dự án, cấp nguồn lực, chủ trì Toll gate, gỡ rào cản giữa các bộ phận", T.accent1],
    ["Chủ quy trình (Process owner)", "Phụ trách công đoạn liên quan; nhận bàn giao và duy trì tiêu chuẩn sau dự án", T.accent2],
    ["Trưởng nhóm dự án", "Dẫn dắt nhóm theo DMAIC, lập kế hoạch, báo cáo tiến độ, đảm bảo đúng thời hạn", T.accent3],
    ["Thành viên nhóm", "Đa chức năng: vận hành, leadman, bảo trì cơ – điện, QA/QC lab, kế hoạch sản xuất", T.accent4],
    ["Coach FI", "Hướng dẫn phương pháp và công cụ, kiểm tra chất lượng đầu ra từng bước", T.accent5],
    ["Kế toán / Tài chính", "Xác nhận chi phí tổn thất ban đầu và lợi ích tài chính thực tế", T.accent6],
  ];
  roles.forEach((r, i) => {
    const col = i % 3, row = Math.floor(i / 3);
    card(s, 0.6 + col * 4.1, 1.55 + row * 2.6, 3.85, 2.35, r[0], r[1], r[2], { bodySize: 15 });
  });
}
{
  const s = content("Lộ trình năng lực DMAIC theo cấp Belt", null, "Tiêu chí dưới đây là đề xuất – điều chỉnh theo chính sách đào tạo của nhà máy. White Belt là bước đầu: dẫn dắt dự án có nguyên nhân tương đối rõ, phạm vi một công đoạn/thiết bị.");
  const rows = [
    HDR(["Tiêu chí", "White Belt", "Yellow Belt", "Green Belt", "Black Belt"]),
    ["Đối tượng", "Vận hành, leadman, kỹ thuật viên, QC", "Kỹ sư, trưởng ca", "Kỹ sư chính, trưởng bộ phận", "Chuyên gia cải tiến"],
    ["Phạm vi dự án", "1 công đoạn / 1 thiết bị", "1 dây chuyền", "Liên công đoạn / liên phòng ban", "Toàn nhà máy"],
    ["Độ phức tạp nguyên nhân", "Thấp – trực quan", "Trung bình", "Cao – cần thống kê", "Rất cao – nhiều biến"],
    ["Đào tạo", "2 ngày", "+3 ngày", "+5–8 ngày", "+10 ngày"],
    ["Chứng nhận", "1 dự án đạt Toll gate + đánh giá kiến thức", "1–2 dự án", "2 dự án có lợi ích tài chính", "Dự án chiến lược + huấn luyện GB"],
  ];
  table(s, rows, { colW: [2.5, 2.4, 2.3, 2.5, 2.4], y: 1.6, fontSize: 14, rowH: 0.78 });
}
{
  const s = content("Chọn đúng công cụ theo độ phức tạp của vấn đề", null, "Không phải sự cố nào cũng cần DMAIC. Sự cố đơn lẻ, nguyên nhân rõ: xử lý bằng RCA nhanh/Kaizen. Sự cố lặp lại, nguyên nhân chưa rõ, phạm vi 1 công đoạn: DMAIC WB. Nhiều nguồn nguyên nhân trải dài nhiều công đoạn: YB/GB. Các ví dụ đều lấy từ hồ sơ RCA của nhà máy.");
  const lv = [
    ["RCA nhanh / Kaizen", "Nguyên nhân rõ, sửa ngay. VD: đèn pin cầm tay rơi vào máy nghiền → chuyển sang đèn đội đầu", T.accent2],
    ["DMAIC White Belt", "Lặp lại, 1 công đoạn. VD: thành phẩm out density sau chuyển đổi PO tại công đoạn tạo bọt", T.accent1],
    ["DMAIC Yellow Belt", "Nhiều nguyên nhân, cả dây chuyền. VD: ẩm, vón, 2 màu sau sự cố hệ sấy", T.accent4],
    ["DMAIC Green / Black Belt", "Nhiều nguồn, nhiều biến. VD: nhiễm vi sinh dịch đặc (sediment, gasket HX, đoạn ống chết)", T.accent5],
  ];
  lv.forEach((l, i) => {
    const w = 4.2 + i * 1.5;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 1.6 + i * 1.2, w, h: 1.0, fill: { color: l[2] }, line: { color: l[2] } });
    s.addText(l[0], { x: 0.8, y: 1.6 + i * 1.2, w: 3.9, h: 1.0, fontSize: 16, bold: true, color: "FFFFFF", valign: "middle", isTextBox: true, margin: 0 });
    s.addText(l[1], { x: 0.6 + w + 0.25, y: 1.6 + i * 1.2, w: 12.1 - w - 0.25, h: 1.0, fontSize: 14, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
  });
  s.addText("Độ phức tạp của nguyên nhân tăng dần →", { x: 0.6, y: 6.45, w: 8, h: 0.4, fontSize: 14, italic: true, color: T.dk2, isTextBox: true, margin: 0 });
}

// =====================================================================
// SECTION 2 – DEFINE
// =====================================================================
section("2. DEFINE");
divider("D", "Xác định mục đích, phạm vi dự án và đặt trong bối cảnh kinh doanh của nhà máy.", "Phát biểu rõ ràng về cải tiến mong muốn, cách đo lường, và Project charter được phê duyệt.",
  "Tình huống xuyên suốt khóa học: thành phẩm sấy lạnh bị out density (> 240 g/L, vượt ngưỡng kiểm soát nội bộ), lặp lại nhiều lần trong năm, phần lớn sau khi chuyển đổi PO (change-over) sang dịch có độ khô (TS) khác. Số liệu đã làm tròn để minh họa.");
roadmap("D", [
  ["Phạm vi & mô tả vấn đề", "Xác định phạm vi vấn đề: là gì / không phải là gì", "Is / Is not"],
  ["Xác định mục tiêu", "Xác định KPI, xem xu hướng dữ liệu lịch sử, đặt mục tiêu", "Biểu đồ thời gian"],
  ["Lợi ích ban đầu", "Ước tính tác động tài chính, an toàn–môi trường, chất lượng", "Bảng tác động"],
  ["Thành lập nhóm", "Nhóm đa chức năng với năng lực phù hợp", "Team charter"],
  ["Năng lực nhóm", "Đánh giá năng lực ban đầu của từng thành viên", "Ma trận năng lực"],
  ["Kế hoạch thời gian", "Hoạt động và thời hạn rõ ràng cho từng bước", "Kế hoạch (Gantt)"],
  ["Phê duyệt", "Tóm tắt dự án và xin phê duyệt để tiếp tục", "Project charter, Toll gate"],
], "Đây là bản đồ của bước Define. Lướt nhanh, mỗi công cụ sẽ được giới thiệu chi tiết ở các slide tiếp theo.");
{
  const s = content("Mô tả vấn đề bằng Is / Is not", "D", "Dùng nguyên tắc bao hàm – loại trừ để khoanh vùng. Cột 'Không phải' quan trọng không kém: lỗi KHÔNG xảy ra khi chạy ổn định cùng một PO gợi ý nguyên nhân nằm ở thao tác/thông số lúc chuyển đổi. Số liệu làm tròn từ các hồ sơ RCA density.");
  const rows = [
    HDR(["Câu hỏi", "LÀ (Is)", "KHÔNG PHẢI (Is not)"], T.accent1),
    [{ text: "Cái gì?", options: { bold: true } }, "Thành phẩm sấy lạnh có density 241–248 g/L (vượt ngưỡng nội bộ 240 g/L)", "Không phải lỗi ẩm hay màu (dù đôi khi đi kèm)"],
    [{ text: "Ở đâu?", options: { bold: true } }, "Phát hiện ở QC thành phẩm; phát sinh từ công đoạn tạo bọt (foaming)", "Không phát sinh tại buồng sấy hay khâu đóng gói"],
    [{ text: "Khi nào?", options: { bold: true } }, "Trong 2–6 giờ sau chuyển đổi PO sang dịch có TS khác; khi dry mix hàng lỗi tỷ lệ cao", "Không xảy ra khi chạy ổn định cùng PO > 8 giờ"],
    [{ text: "Ai?", options: { bold: true } }, "Cả 3 ca; nhiều hơn khi chuyển đổi rơi vào ca đêm", "Không phụ thuộc quy cách đóng gói (bao lớn hay thùng)"],
    [{ text: "Bao nhiêu?", options: { bold: true } }, "Trung bình 6,0 tấn/tháng (≈ 20 pallet), mỗi lần 1,3–4,8 tấn", "Tháng tốt nhất: ≈ 1,0 tấn"],
  ];
  table(s, rows, { colW: [1.9, 5.5, 4.7], y: 1.55, fontSize: 15, rowH: 0.85 });
}
{
  const s = content("Biểu đồ thời gian: nhìn xu hướng của KPI", "D", "Biểu đồ thời gian thể hiện KPI theo thời gian. Cần có: tiêu đề, đơn vị, trục thời gian, mốc tham chiếu (benchmark/mục tiêu). Đọc biểu đồ: xu hướng, chu kỳ, điểm bất thường. Đối chiếu đỉnh với lịch sản xuất: tháng nhiều PO ngắn, nhiều lần đổi TS → nhiều hàng out density. Số liệu minh họa.");
  const months = ["T1", "T2", "T3", "T4", "T5", "T6", "T7", "T8", "T9", "T10", "T11", "T12"];
  const vals = [2.1, 4.1, 6.4, 8.3, 5.2, 7.0, 4.8, 6.5, 5.9, 7.2, 6.1, 8.4];
  s.addChart(pres.charts.LINE, [
    { name: "Thành phẩm out density (tấn)", labels: months, values: vals },
    { name: "Benchmark 1,0 tấn", labels: months, values: months.map(() => 1.0) },
  ], Object.assign({}, AXIS, {
    x: 0.6, y: 1.5, w: 8.2, h: 5.1,
    chartColors: [T.accent1, T.accent3], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7,
    showTitle: true, title: "Thành phẩm sấy lạnh out density theo tháng (tấn)",
    showLegend: true, legendPos: "b",
    valGridLine: { color: "E5DDD8", size: 0.5 }, catGridLine: { style: "none" }, valAxisMinVal: 0, valAxisLabelFormatCode: "0",
  }));
  card(s, 9.1, 1.5, 3.6, 5.1, "Đọc biểu đồ", [
    "Trung bình 12 tháng: 6,0 tấn/tháng",
    "Dao động lớn, không có xu hướng giảm",
    "Đỉnh tháng 4 và 12 trùng các tháng có nhiều PO ngắn, đổi TS liên tục",
    "Luôn ghi tiêu đề, đơn vị, nguồn dữ liệu",
  ], T.accent1, { bodySize: 15 });
}
{
  const s = content("Tính giá trị mục tiêu", "D", "Khoảng cách (Gap) = Hiện trạng trung bình – Benchmark. Benchmark có thể là mức tốt nhất từng đạt, dây chuyền/nhà máy tương tự. Mục tiêu không nhất thiết bằng benchmark. Thời hạn phù hợp với độ phức tạp và kinh nghiệm của nhóm.");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 1.55, w: 12.1, h: 1.1, rectRadius: 0.08, fill: { color: T.dk1 }, line: { color: T.dk1 } });
  s.addText([
    { text: "Mục tiêu = Hiện trạng – (% giảm × Khoảng cách)", options: { bold: true, color: "FFFFFF", breakLine: true } },
    { text: "KPI càng nhỏ càng tốt dùng dấu “–”; KPI càng lớn càng tốt (OEE, hiệu suất thu hồi) dùng dấu “+”", options: { fontSize: 14, color: "E8D9CC" } },
  ], { x: 0.85, y: 1.6, w: 11.6, h: 1.0, fontSize: 22, valign: "middle", isTextBox: true, margin: 0 });
  const stats = [["6,0 t", "Hiện trạng (tấn/tháng)", T.accent1], ["1,0 t", "Benchmark (tháng tốt nhất)", T.accent3], ["5,0 t", "Khoảng cách (Gap)", T.accent2], ["3,5 t", "Mục tiêu (giảm 50% Gap)", T.accent4]];
  stats.forEach((st, i) => {
    const x = 0.6 + i * 3.05;
    s.addText(st[0], { x, y: 3.0, w: 2.85, h: 1.1, fontSize: 48, bold: true, color: st[2], fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
    s.addText(st[1], { x, y: 4.1, w: 2.85, h: 0.5, fontSize: 15, color: T.dk2, isTextBox: true, margin: 0 });
  });
  s.addText([
    { text: "Phát biểu mục tiêu: ", options: { bold: true, color: T.dk1 } },
    { text: "Giảm lượng thành phẩm sấy lạnh out density từ 6,0 xuống 3,5 tấn/tháng trước 30/09." },
  ], { x: 0.6, y: 5.1, w: 12.1, h: 0.9, fontSize: 18, color: T.dk2, isTextBox: true, margin: 0 });
  s.addText("Mục tiêu = Đối tượng + Giá trị + Thời hạn", { x: 0.6, y: 6.05, w: 12.1, h: 0.45, fontSize: 15, italic: true, color: T.accent1, isTextBox: true, margin: 0 });
}
{
  const s = content("Mục tiêu phải SMART", "D", "Bài tập nhanh: chỉ phát biểu thứ 4 là mục tiêu đầy đủ. Hỏi: thiếu gì ở 3 câu còn lại? Chữ A có thể hiểu thêm là 'Ambitious' – thách thức nhưng khả thi.");
  const sm = [["S", "Cụ thể", "Rõ cái gì, ở đâu"], ["M", "Đo được", "Có KPI và đơn vị"], ["A", "Khả thi", "Phù hợp nguồn lực, thách thức"], ["R", "Thực tế", "Gắn với mục tiêu của quy trình"], ["T", "Có thời hạn", "Ngày hoàn thành cụ thể"]];
  sm.forEach((x, i) => {
    const xx = 0.6 + i * 2.47;
    s.addShape(pres.shapes.OVAL, { x: xx + 0.6, y: 1.5, w: 1.0, h: 1.0, fill: { color: T.accent1 }, line: { color: T.accent1 } });
    s.addText(x[0], { x: xx + 0.6, y: 1.5, w: 1.0, h: 1.0, align: "center", valign: "middle", fontSize: 32, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
    s.addText(x[1], { x: xx, y: 2.6, w: 2.2, h: 0.45, align: "center", fontSize: 17, bold: true, color: T.dk1, isTextBox: true, margin: 0 });
    s.addText(x[2], { x: xx, y: 3.05, w: 2.2, h: 0.6, align: "center", fontSize: 14, color: T.dk2, isTextBox: true, margin: 0 });
  });
  const rows = [
    HDR(["Phát biểu", "Có phải mục tiêu?"], T.dk2),
    ["Cải thiện chất lượng hàng sấy lạnh", "Không – thiếu giá trị và thời hạn"],
    ["Giảm 25% thời gian dừng hệ vận chuyển khay trong buồng sấy", "Không – thiếu thời hạn"],
    ["Tăng sản lượng sấy lạnh trước cuối quý 3", "Không – thiếu giá trị"],
    [{ text: "Giảm thành phẩm out density từ 6,0 xuống 3,5 tấn/tháng trước 30/09", options: { bold: true } }, { text: "Có – đủ Đối tượng + Giá trị + Thời hạn", options: { bold: true, color: T.accent3 } }],
  ];
  table(s, rows, { colW: [8.1, 4.0], y: 3.95, fontSize: 14, rowH: 0.5 });
}
{
  const s = content("Lợi ích: Tài chính – An toàn & Môi trường – Chất lượng", "D", "Ước tính lợi ích ban đầu ở Define, xác nhận lại ở Control cùng bộ phận Tài chính. Hàng out density thường phải giữ lại, phân tích lại, dry mix vào lô khác, rework hoặc xin chấp nhận ngoại lệ. Chi phí xử lý 10.000 đ/kg là GIẢ ĐỊNH – thay bằng số liệu thực tế.");
  card(s, 0.6, 1.55, 3.85, 2.6, "Tài chính (hữu hình)", ["Dry mix / rework, sấy lại", "Phân tích lại, lưu kho chờ xử lý", "Giảm giá, hạ cấp hàng"], T.accent1);
  card(s, 4.7, 1.55, 3.85, 2.6, "An toàn & Môi trường", ["Ít can thiệp xử lý sự cố → giảm rủi ro (VD: bỏng nước nóng khi lấy mẫu)", "Giảm năng lượng sấy lại"], T.accent3);
  card(s, 8.8, 1.55, 3.9, 2.6, "Chất lượng (vô hình)", ["Giảm hàng giữ / chấp nhận ngoại lệ", "Giảm rủi ro khiếu nại khách hàng", "Density ổn định → màu ổn định"], T.accent4);
  const rows = [
    HDR(["Ví dụ tính (giả định)", "Hiện trạng", "Mục tiêu", "Lợi ích/năm"], T.accent1),
    ["Thành phẩm out density (tấn/tháng)", "6,0", "3,5", "30 tấn"],
    ["Chi phí xử lý giả định 10.000 đ/kg", "60 tr đ/tháng", "35 tr đ/tháng", { text: "≈ 300 triệu đồng", options: { bold: true, color: T.accent1 } }],
  ];
  table(s, rows, { colW: [5.3, 2.2, 2.2, 2.4], y: 4.45, fontSize: 14, rowH: 0.55 });
}
{
  const s = content("Thành lập nhóm & Team charter", "D", "Nhóm White Belt thường 4–6 người, đa chức năng. Với vấn đề density cần đủ góc nhìn: công đoạn cô đặc (TS dịch), tạo bọt/sấy lạnh (N2, density foaming), QC (đo thành phẩm), kế hoạch (độ dài PO, thứ tự chuyển đổi).");
  const team = [["Trưởng nhóm", "Kỹ sư quy trình sấy lạnh", T.accent1], ["Vận hành", "Leadman + vận hành tạo bọt (ca 1 & ca 3)", T.accent2], ["Cô đặc", "Vận hành bồn dịch đặc / cô đặc", T.accent3], ["Chất lượng", "QC đo density, ẩm, màu thành phẩm", T.accent4], ["Coach", "Coach FI (Yellow/Green Belt)", T.accent5]];
  team.forEach((t, i) => {
    const y = 1.55 + i * 0.95;
    numCircle(s, 0.6, y + 0.1, i + 1, t[2], 0.6);
    s.addText(t[0], { x: 1.4, y, w: 2.0, h: 0.8, fontSize: 17, bold: true, color: T.dk1, valign: "middle", isTextBox: true, margin: 0 });
    s.addText(t[1], { x: 3.4, y, w: 3.6, h: 0.8, fontSize: 15, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
  });
  card(s, 7.3, 1.55, 5.4, 4.75, "Nội dung Team charter", [
    "Tên dự án, sponsor, trưởng nhóm, coach",
    "Vai trò & trách nhiệm từng thành viên",
    "Lịch họp cố định (VD: 30 phút, thứ 3 hằng tuần, sau giao ca)",
    "Quy tắc nhóm: đúng giờ, dữ liệu trước – ý kiến sau",
    "Cách ra quyết định và báo cáo",
    "Chữ ký cam kết của các thành viên",
  ], T.accent1, { bodySize: 16 });
}
{
  const s = content("Ma trận năng lực của nhóm dự án", "D", "Mỗi thành viên tự đánh giá đầu dự án và đánh giá lại ở Control. Trưởng nhóm cần mức 3 (áp dụng độc lập) ở hầu hết công cụ WB; thành viên cần mức 2. Dùng file Ma trận năng lực của trụ cột FI.");
  const lv = ["Biết", "Hiểu", "Áp dụng có hỗ trợ", "Áp dụng độc lập", "Hướng dẫn người khác"];
  lv.forEach((l, i) => {
    const x = 0.6 + i * 2.47;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 1.55, w: 2.35, h: 0.75, fill: { color: [T.lt2, "E5D3C4", T.accent2, T.accent1, T.dk1][i] }, line: { color: "FFFFFF" } });
    s.addText(`${i} – ${l}`, { x, y: 1.55, w: 2.35, h: 0.75, align: "center", valign: "middle", fontSize: 14, bold: true, color: i < 2 ? T.dk1 : "FFFFFF", isTextBox: true, margin: 0 });
  });
  const tools = ["Is / Is not", "Biểu đồ thời gian", "Pareto", "Xương cá", "5 Why", "5W2H", "SOP / OPL"];
  const rows = [HDR(["Thành viên", ...tools], T.dk2)];
  const data = [["Trưởng nhóm", [2, 1, 2, 2, 1, 2, 2], [3, 3, 3, 3, 3, 3, 3]], ["Leadman sấy", [1, 0, 1, 1, 1, 1, 2], [2, 2, 2, 2, 2, 2, 3]], ["Vận hành cô đặc", [1, 0, 1, 1, 1, 1, 1], [2, 2, 2, 2, 2, 2, 2]], ["QC", [2, 2, 2, 1, 1, 1, 2], [3, 3, 3, 2, 2, 2, 3]]];
  data.forEach((d) => rows.push([{ text: d[0], options: { bold: true } }, ...d[1].map((v, j) => ({ text: `${v} → ${d[2][j]}`, options: { align: "center" } }))]));
  table(s, rows, { colW: [2.0, ...tools.map(() => 1.4428)], y: 2.6, fontSize: 14, rowH: 0.6 });
  s.addText("Ô ghi: mức hiện tại → mức kỳ vọng cuối dự án", { x: 0.6, y: 5.85, w: 12.1, h: 0.4, fontSize: 14, italic: true, color: T.dk2, isTextBox: true, margin: 0 });
}
{
  const s = content("Kế hoạch thời gian dự án (12 tuần)", "D", "Lập kế hoạch bao gồm tất cả hoạt động của 5 bước và các mốc Toll gate. Dự án WB điển hình: 8–16 tuần. Lưu ý lịch dừng máy/overhaul, CIP lớn và kế hoạch PO (cần đủ số lần chuyển đổi để thu thập dữ liệu).");
  const ph = [["D", 0, 2], ["M", 2, 3], ["A", 4, 3], ["I", 6, 4], ["C", 9, 3]];
  const x0 = 2.6, wk = 0.84;
  for (let i = 0; i < 12; i++) s.addText(`T${i + 1}`, { x: x0 + i * wk, y: 1.55, w: wk, h: 0.4, align: "center", fontSize: 13, color: T.dk2, isTextBox: true, margin: 0 });
  ph.forEach((p, i) => {
    const y = 2.05 + i * 0.8;
    s.addText(`${PH[p[0]].name}`, { x: 0.6, y, w: 1.9, h: 0.6, fontSize: 15, bold: true, color: PH[p[0]].color, valign: "middle", isTextBox: true, margin: 0 });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x0 + p[1] * wk + 0.03, y: y + 0.05, w: p[2] * wk - 0.06, h: 0.5, rectRadius: 0.06, fill: { color: PH[p[0]].color }, line: { color: PH[p[0]].color } });
    s.addShape(pres.shapes.DIAMOND, { x: x0 + (p[1] + p[2]) * wk - 0.22, y: y + 0.1, w: 0.4, h: 0.4, fill: { color: T.dk1 }, line: { color: "FFFFFF", width: 1 } });
  });
  s.addShape(pres.shapes.DIAMOND, { x: 0.6, y: 6.2, w: 0.35, h: 0.35, fill: { color: T.dk1 }, line: { color: T.dk1 } });
  s.addText("Toll gate – review với Sponsor & Coach cuối mỗi bước (A và I có thể chồng lấn)", { x: 1.1, y: 6.15, w: 11, h: 0.45, fontSize: 14, color: T.dk2, isTextBox: true, margin: 0 });
}
{
  const s = content("Project charter & Toll gate Define", "D", "Project charter là tóm tắt 1 trang của dự án, là 'hợp đồng' giữa nhóm và Sponsor. Toll gate: Sponsor và Coach kiểm tra đầu ra của bước trước khi cho phép đi tiếp. Dùng bảng kiểm Toll gate WB của nhà máy.");
  const el = [["Bối cảnh", "Vì sao dự án quan trọng lúc này?"], ["Mô tả vấn đề", "Is/Is not, dữ liệu lịch sử"], ["Mục tiêu", "Đối tượng + Giá trị + Thời hạn"], ["Phạm vi", "Trong: bồn dịch đặc → tạo bọt. Ngoài: rang, trích ly"], ["Lợi ích", "Tài chính, an toàn–môi trường, chất lượng"], ["Nhóm & kế hoạch", "Thành viên, vai trò, các mốc"]];
  el.forEach((e, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.6 + col * 3.75, y = 1.55 + row * 1.6;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.55, h: 1.4, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
    s.addText(e[0], { x: x + 0.2, y: y + 0.15, w: 3.15, h: 0.45, fontSize: 16, bold: true, color: T.accent1, isTextBox: true, margin: 0 });
    s.addText(e[1], { x: x + 0.2, y: y + 0.65, w: 3.15, h: 0.65, fontSize: 14, color: T.dk2, isTextBox: true, margin: 0 });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 8.3, y: 1.55, w: 4.4, h: 4.6, rectRadius: 0.08, fill: { color: T.dk1 }, line: { color: T.dk1 } });
  s.addText("Bảng kiểm Toll gate Define", { x: 8.5, y: 1.7, w: 4.0, h: 0.5, fontSize: 17, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
  s.addText(["Vấn đề mô tả bằng dữ liệu?", "KPI & mục tiêu SMART?", "Lợi ích ước tính có cơ sở?", "Nhóm đa chức năng, có cam kết?", "Kế hoạch có mốc Toll gate?", "Sponsor đã ký?"].map((t, i) => ({ text: t, options: { bullet: { code: "2610" }, breakLine: i < 5, paraSpaceAfter: 8 } })), { x: 8.5, y: 2.3, w: 4.0, h: 3.7, fontSize: 15, color: "F3EFEC", valign: "top", isTextBox: true, margin: 0 });
}

// =====================================================================
// SECTION 3 – MEASURE
// =====================================================================
section("3. MEASURE");
divider("M", "Thu hẹp nỗ lực cải tiến bằng dữ liệu về hiện trạng.", "1–2 phát biểu vấn đề trọng tâm (Focused Problem Statement).",
  "Measure: thu thập dữ liệu nền, phân tầng, vẽ Pareto, lập lưu đồ quy trình và viết phát biểu vấn đề trọng tâm. Mỗi phát biểu vấn đề trọng tâm sẽ có một biểu đồ xương cá riêng ở Analyse.");
roadmap("M", [
  ["Tiêu chí phân tầng", "Cách chia dữ liệu: tình huống vận hành, ca, sản phẩm/TS, thời điểm", "Phân tầng"],
  ["Dữ liệu đủ & tin cậy?", "Kiểm tra tính nhất quán, chính xác, đủ chi tiết", "Kiểm tra dữ liệu"],
  ["Thu thập dữ liệu", "Nếu chưa đủ: lập kế hoạch và phiếu thu thập dữ liệu", "Kế hoạch 5W1H, phiếu"],
  ["Phân tích dữ liệu", "Xếp hạng theo tổn thất, vẽ KPI theo thời gian", "Pareto, biểu đồ thời gian"],
  ["Lưu đồ quy trình", "Cả nhóm hiểu chung các bước của quy trình", "Lưu đồ"],
  ["Vấn đề trọng tâm", "Viết 1–2 phát biểu vấn đề trọng tâm", "5W1H"],
  ["Phê duyệt", "Xin phê duyệt để sang Analyse", "Toll gate"],
], "Lướt nhanh bản đồ của bước Measure.");
{
  const s = content("Phân tầng dữ liệu: chia nhỏ để thấy rõ", "M", "Phân tầng = chia dữ liệu thành nhóm có ý nghĩa để tìm nơi tập trung vấn đề. Với out density: chia theo tình huống vận hành (chuyển đổi PO, khởi động PO, dry mix hàng lỗi, chạy ổn định), theo TS dịch, theo ca. Mỗi tầng nên kết thúc bằng một Pareto.");
  const levels = [["Tổng hàng không phù hợp", "Tất cả thành phẩm sấy lạnh bị giữ / xử lý"], ["Theo chỉ tiêu", "Density, ẩm, màu, vi sinh, vật thể lạ…"], ["Theo tình huống vận hành", "Chuyển đổi PO, khởi động, dry mix, ổn định"], ["Theo đặc tính dịch", "TS dịch đặc 46–49%, màu rang, công thức"], ["Theo thời điểm", "Ca, giờ sau chuyển đổi, độ dài PO"]];
  levels.forEach((l, i) => {
    const w = 6.2 - i * 0.9, x = 0.6 + i * 0.45, y = 1.55 + i * 0.98;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w, h: 0.85, fill: { color: PH.M.color }, line: { color: "FFFFFF" }, transparency: i * 12 });
    s.addText(l[0], { x: x + 0.2, y, w: w - 0.4, h: 0.85, fontSize: 16, bold: true, color: i < 3 ? "FFFFFF" : T.dk1, valign: "middle", isTextBox: true, margin: 0 });
    s.addText(l[1], { x: 7.3, y, w: 5.4, h: 0.85, fontSize: 15, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
  });
  s.addText("Mỗi tầng: vẽ Pareto → chọn nhóm lớn nhất → phân tầng tiếp", { x: 0.6, y: 6.5, w: 12.1, h: 0.4, fontSize: 14, italic: true, color: T.accent1, isTextBox: true, margin: 0 });
}
{
  const s = content("Dữ liệu có đủ và đáng tin cậy?", "M", "Dữ liệu sai dẫn tới kết luận sai. Hai ví dụ thực tế: (1) kết quả acidity 'out' nhưng nguyên nhân là điện cực máy chuẩn độ hỏng – sản phẩm không lỗi; (2) TS nhập tay vào SCADA không đúng nên lượng bổ sung hương bị thiếu. Luôn kiểm tra hệ thống đo trước khi phân tích.");
  card(s, 0.6, 1.55, 5.9, 4.75, "Yêu cầu cơ bản của dữ liệu tốt", [
    "Định nghĩa lỗi và ngưỡng rõ ràng (VD: kiểm soát nội bộ ≤ 240 g/L)",
    "Thiết bị đo (cân density, máy đo ẩm, máy chuẩn độ, máy đo màu) được hiệu chuẩn",
    "Đủ chi tiết để phân tầng: PO, TS dịch, ca, giờ, tình huống vận hành",
    "Ghi ngay tại chỗ; đối chiếu với trend SCADA",
    "Đủ dài để thấy xu hướng (≥ 6–8 tuần, đủ nhiều lần chuyển đổi)",
  ], T.accent2, { bodySize: 16 });
  card(s, 6.8, 1.55, 5.9, 4.75, "Bài học thực tế từ hồ sơ RCA", [
    "Acidity “out” do điện cực máy chuẩn độ hỏng → bổ sung quy định hạn dùng điện cực",
    "TS nhập tay vào SCADA sai → lượng hương bổ sung thiếu → hàng yếu hương",
    "Người đo mẫu foaming bị điều đi việc khác → mất 1 giờ dữ liệu → 4 pallet out density",
    "Kết quả thành phẩm có sau foaming 4–5 giờ → dữ liệu đến muộn",
  ], T.accent6, { bodySize: 15 });
}
{
  const s = content("Kế hoạch thu thập dữ liệu (5W1H)", "M", "Trả lời 5W1H trước khi thu thập để tránh thu thập thừa hoặc thiếu. Ví dụ cho dự án out density. Kết hợp dữ liệu sẵn có (trend SCADA, kết quả QC) với phiếu ghi tại chỗ khi chuyển đổi.");
  const rows = [
    HDR(["Câu hỏi", "Nội dung", "Ví dụ – dự án out density"], T.accent2),
    [{ text: "What", options: { bold: true } }, "Thu thập dữ liệu gì?", "TS dịch sau bồn melting, % mở valve N2, density foaming, density từng pallet, thời điểm chuyển đổi, tỷ lệ dry mix"],
    [{ text: "Why", options: { bold: true } }, "Để làm gì?", "Tìm quan hệ TS – N2 – density và tình huống gây out"],
    [{ text: "Where", options: { bold: true } }, "Ở đâu?", "Bồn dịch đặc, cụm tạo bọt, phòng QC"],
    [{ text: "When", options: { bold: true } }, "Khi nào, bao lâu?", "Mỗi lần chuyển đổi + mỗi giờ trong 6 giờ đầu; liên tục 6 tuần"],
    [{ text: "Who", options: { bold: true } }, "Ai thu thập?", "Vận hành tạo bọt ghi phiếu; QC đo thành phẩm; leadman xác nhận cuối ca"],
    [{ text: "How", options: { bold: true } }, "Thu thập thế nào?", "Phiếu chuyển đổi PO + trích trend SCADA + kết quả QC theo pallet"],
  ];
  table(s, rows, { colW: [1.6, 3.0, 7.5], y: 1.55, fontSize: 15, rowH: 0.7 });
}
{
  const s = content("Phiếu thu thập dữ liệu (Check-sheet)", "M", "Phiếu phải đơn giản, ghi nhanh trong ca. Ví dụ: số pallet out density trong 6 tuần, chia theo tình huống vận hành và ca. Số liệu minh họa.");
  const cols = ["Ca 1", "Ca 2", "Ca 3", "Tổng"];
  const d = [["Chuyển đổi PO (đổi TS)", [9, 7, 12]], ["Khởi động PO mới", [5, 4, 6]], ["Dry mix hàng lỗi", [6, 2, 1]], ["Chạy ổn định cùng PO", [1, 2, 1]]];
  const rows = [HDR(["Tình huống \\ Ca", ...cols], T.accent2)];
  d.forEach((r) => {
    const sum = r[1].reduce((a, b) => a + b, 0);
    rows.push([{ text: r[0], options: { bold: true } }, ...r[1].map((v) => ({ text: String(v), options: { align: "center", fill: { color: v >= 6 ? "F6D9C4" : "FFFFFF" }, bold: v >= 6 } })), { text: String(sum), options: { align: "center", bold: true } }]);
  });
  const tot = [0, 1, 2].map((j) => d.reduce((a, r) => a + r[1][j], 0));
  rows.push([{ text: "Tổng", options: { bold: true } }, ...tot.map((v) => ({ text: String(v), options: { align: "center", bold: true } })), { text: String(tot.reduce((a, b) => a + b, 0)), options: { align: "center", bold: true } }]);
  table(s, rows, { colW: [4.5, 1.9, 1.9, 1.9, 1.9], y: 1.55, fontSize: 15, rowH: 0.6 });
  s.addText("Đơn vị: số pallet out density – 6 tuần – Người ghi: ……… – QC xác nhận: ………", { x: 0.6, y: 5.3, w: 12.1, h: 0.4, fontSize: 14, color: T.dk2, isTextBox: true, margin: 0 });
  s.addText("Chuyển đổi + khởi động PO chiếm 43/56 = 77% → vùng trọng tâm", { x: 0.6, y: 5.8, w: 12.1, h: 0.5, fontSize: 18, bold: true, color: T.accent1, isTextBox: true, margin: 0 });
}
{
  const s = content("Biểu đồ Pareto: tập trung vào số ít quan trọng", "M", "Nguyên tắc 80/20. Sắp xếp giảm dần, thêm đường tích lũy %. Chọn đơn vị theo tổn thất (tấn, tiền) chứ không chỉ số lần. Số liệu làm tròn theo các hồ sơ RCA density trong 6 tháng.");
  const labels = ["Chuyển đổi PO / đổi TS", "Khởi động PO mới", "Dry mix hàng lỗi", "Gián đoạn đo foaming", "Sự cố thiết bị", "Khác"];
  const vals = [19.5, 8.0, 5.0, 1.6, 1.2, 0.7];
  const total = vals.reduce((a, b) => a + b, 0);
  let acc = 0; const cum = vals.map((v) => Math.round(((acc += v) / total) * 100));
  s.addChart([
    { type: pres.charts.BAR, data: [{ name: "Tấn out density (6 tháng)", labels, values: vals }], options: { chartColors: [T.accent2], barGapWidthPct: 40, showValue: true, dataLabelPosition: "outEnd", dataLabelColor: T.dk2, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "0.0" } },
    { type: pres.charts.LINE, data: [{ name: "Tích lũy %", labels, values: cum }], options: { chartColors: [T.accent1], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7, secondaryValAxis: true, secondaryCatAxis: true, showValue: true, dataLabelPosition: "t", dataLabelColor: T.accent1, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "0\"%\"" } },
  ], {
    x: 0.6, y: 1.45, w: 8.4, h: 5.25, barDir: "col",
    showTitle: true, title: "Pareto thành phẩm out density theo tình huống vận hành", titleFontSize: 14, titleColor: T.dk1, titleFontFace: "+mn-lt",
    showLegend: true, legendPos: "b", legendFontSize: 12, legendFontFace: "+mn-lt",
    valAxes: [
      { showValAxisTitle: false, valAxisMinVal: 0, valAxisLabelColor: "6B5D55", valAxisLabelFontSize: 11, valAxisLabelFontFace: "+mn-lt", valGridLine: { color: "E5DDD8", size: 0.5 } },
      { showValAxisTitle: false, valAxisMinVal: 0, valAxisMaxVal: 100, valAxisLabelColor: "6B5D55", valAxisLabelFontSize: 11, valAxisLabelFontFace: "+mn-lt", valGridLine: { style: "none" } },
    ],
    catAxes: [{ catAxisLabelColor: "6B5D55", catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt" }, { catAxisHidden: true }],
  });
  card(s, 9.3, 1.45, 3.4, 5.25, "Nhận xét", [
    "Chuyển đổi + khởi động PO chiếm 76% tổn thất",
    "Dry mix hàng lỗi là nhóm thứ 3 → xử lý song song bằng quy tắc dry mix",
    "Phân tầng tiếp nhóm 1 theo mức thay đổi TS",
    "Vẽ lại Pareto ở Improve để so sánh",
  ], T.accent2, { bodySize: 15 });
}
{
  const s = content("Lưu đồ quy trình cà phê hòa tan sấy lạnh", "M", "Lưu đồ giúp cả nhóm hiểu chung quy trình và khoanh vùng bước phát sinh lỗi. Vẽ tổng quát trước, sau đó chi tiết hóa bước trọng tâm. Lưu ý độ trễ: từ lúc tạo bọt đến khi có kết quả density thành phẩm mất khoảng 4–5 giờ, nên lỗi được phát hiện muộn.");
  const steps = ["Rang & trích ly", "Ly tâm & cô đặc (thu hồi hương)", "Bồn dịch đặc", "Tạo bọt (bơm N2)", "Cấp đông & nghiền hạt", "Sấy thăng hoa", "QC: density, ẩm, màu", "Đóng gói"];
  const w = 1.3, gap = 0.243;
  steps.forEach((t, i) => {
    const x = 0.6 + i * (w + gap), y = 2.0;
    const isCheck = i === 6, isFocus = i === 2 || i === 3;
    s.addShape(isCheck ? pres.shapes.DIAMOND : pres.shapes.ROUNDED_RECTANGLE, Object.assign({ x, y, w, h: 1.4, fill: { color: isFocus ? T.accent1 : isCheck ? T.accent3 : T.lt2 }, line: { color: isFocus ? T.accent1 : isCheck ? T.accent3 : "D6CCC5" } }, isCheck ? {} : { rectRadius: 0.08 }));
    s.addText(t, { x: x + (isCheck ? 0.2 : 0.08), y, w: w - (isCheck ? 0.4 : 0.16), h: 1.4, align: "center", valign: "middle", fontSize: isCheck ? 11 : 13, bold: true, color: isFocus || isCheck ? "FFFFFF" : T.dk1, isTextBox: true, margin: 0 });
    if (i < steps.length - 1) s.addShape(pres.shapes.LINE, { x: x + w, y: y + 0.7, w: gap, h: 0, line: { color: T.dk2, width: 1.5, endArrowType: "triangle" } });
  });
  const xr = 0.6 + 6 * (w + gap) + w / 2;
  s.addShape(pres.shapes.LINE, { x: xr, y: 3.4, w: 0, h: 0.6, line: { color: T.accent6, width: 1.5, endArrowType: "triangle" } });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: xr - 1.1, y: 4.0, w: 2.2, h: 0.7, rectRadius: 0.08, fill: { color: "F6D9C4" }, line: { color: T.accent6 } });
  s.addText("Giữ hàng / dry mix / rework", { x: xr - 1.1, y: 4.0, w: 2.2, h: 0.7, align: "center", valign: "middle", fontSize: 13, bold: true, color: T.accent6, isTextBox: true, margin: 0 });
  s.addText("Không đạt", { x: xr + 0.1, y: 3.45, w: 1.2, h: 0.4, fontSize: 12, color: T.accent6, isTextBox: true, margin: 0 });
  card(s, 0.6, 5.0, 8.0, 1.75, "Bước trọng tâm (màu nâu)", "Bồn dịch đặc (TS, bọt khí trong dịch) → Tạo bọt (lưu lượng N2, density foaming). Chi tiết hóa các bước con khi chuyển đổi: xả bồn melting, nhận dịch mới, đo TS, đặt N2, đo density foaming.", T.accent1, { bodySize: 14 });
}
{
  const s = content("Phát biểu vấn đề trọng tâm (5W1H)", "M", "Cấu trúc: CÁI GÌ + BAO NHIÊU + KIỂU NÀO + KHI NÀO + Ở ĐÂU + AI. Mỗi phát biểu vấn đề trọng tâm cần một biểu đồ xương cá riêng. Vấn đề trọng tâm #2 có thể là 'dry mix hàng lỗi tỷ lệ cao làm tăng density' – xử lý bằng một xương cá riêng.");
  const parts = [["Cái gì", "Thành phẩm out density"], ["Bao nhiêu", "≈ 3,3 tấn/tháng (54% tổng out density)"], ["Kiểu nào", "241–248 g/L, density foaming cao hơn chuẩn"], ["Khi nào", "2–6 giờ đầu sau chuyển đổi PO sang dịch có TS khác"], ["Ở đâu", "Cụm tạo bọt – dây chuyền sấy lạnh"], ["Ai", "Cả 3 ca, nhiều hơn ở ca đêm"]];
  parts.forEach((p, i) => {
    const x = 0.6 + i * 2.03;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.55, w: 1.9, h: 2.3, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
    s.addText(p[0], { x: x + 0.12, y: 1.65, w: 1.66, h: 0.45, fontSize: 16, bold: true, color: T.accent2, isTextBox: true, margin: 0 });
    s.addText(p[1], { x: x + 0.12, y: 2.15, w: 1.66, h: 1.6, fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 4.2, w: 12.1, h: 1.6, rectRadius: 0.08, fill: { color: T.dk1 }, line: { color: T.dk1 } });
  s.addText([
    { text: "Phát biểu vấn đề trọng tâm #1", options: { bold: true, color: T.accent2, fontSize: 15, breakLine: true } },
    { text: "Tại cụm tạo bọt dây chuyền sấy lạnh, trung bình 3,3 tấn/tháng thành phẩm có density 241–248 g/L, xảy ra trong 2–6 giờ đầu sau chuyển đổi PO sang dịch có TS khác, ở cả 3 ca.", options: { color: "FFFFFF", fontSize: 18 } },
  ], { x: 0.85, y: 4.3, w: 11.6, h: 1.4, valign: "middle", isTextBox: true, margin: 0 });
  s.addText("1 phát biểu vấn đề trọng tâm = 1 biểu đồ xương cá", { x: 0.6, y: 6.05, w: 12.1, h: 0.4, fontSize: 15, italic: true, color: T.accent1, isTextBox: true, margin: 0 });
}

// =====================================================================
// SECTION 4 – ANALYSE
// =====================================================================
section("4. ANALYSE");
divider("A", "Tìm ra nguyên nhân gốc và kiểm chứng bằng dữ kiện, dữ liệu.", "Giả thuyết nguyên nhân đã được kiểm tra và xác nhận tại hiện trường.",
  "Analyse: trước tiên khôi phục điều kiện cơ bản, sau đó brainstorming, xương cá, 5 Why, và kiểm chứng tại Gemba/trend SCADA. Analyse và Improve thường lặp lại cho đến khi xác nhận được nguyên nhân gốc thực sự.");
roadmap("A", [
  ["Khôi phục điều kiện cơ bản", "Loại bỏ các bất thường hiển nhiên: bẩn, lỏng, mòn, rò, sai thông số", "Just do it, CIL"],
  ["Liệt kê nguyên nhân có thể", "Cả nhóm liệt kê mọi nguyên nhân tiềm năng", "Brainstorming"],
  ["Nhóm các nguyên nhân", "Sắp xếp nguyên nhân theo nhóm, trực quan", "Xương cá (6M)"],
  ["Tìm nguyên nhân gốc", "Đào sâu từ xương cá bằng câu hỏi Tại sao", "5 Why"],
  ["Kiểm chứng nguyên nhân", "Xác nhận bằng dữ kiện và dữ liệu", "Go & See, trend SCADA"],
  ["Phê duyệt", "Xin phê duyệt để sang Improve", "Toll gate"],
], "Lướt nhanh bản đồ của bước Analyse.");
{
  const s = content("Khôi phục điều kiện cơ bản trước khi phân tích", "A", "Nhiều sự cố biến mất chỉ bằng việc đưa thiết bị về điều kiện cơ bản. Các ví dụ dưới đây đều từ hồ sơ RCA của nhà máy: hộp số hệ vận chuyển khay hỏng do nước vệ sinh lọt vào; nắp đường hồi bụi bồn melting không kín làm nước vệ sinh lọt vào dịch (nhiễm vi sinh); không xả air buồng bơm gia nhiệt sau emergency cooling (ẩm, 2 màu).");
  const bc = [["Làm sạch", "Lọc hệ phun dầu hương, airlock khi dừng máy", T.accent3], ["Kiểm tra", "Gasket bộ trao đổi nhiệt, thắng từ motor thang nâng khay", T.accent4], ["Bảo vệ", "Không để nước vệ sinh lọt vào hộp số, tủ điện", T.accent2], ["Làm kín", "Nắp đường hồi bụi bồn melting, van tay khu trích ly", T.accent1], ["Đúng thông số", "Xả air buồng bơm gia nhiệt sau emergency cooling", T.accent5]];
  bc.forEach((b, i) => {
    const x = 0.6 + i * 2.47;
    s.addShape(pres.shapes.OVAL, { x: x + 0.55, y: 1.6, w: 1.2, h: 1.2, fill: { color: b[2] }, line: { color: b[2] } });
    s.addText(String(i + 1), { x: x + 0.55, y: 1.6, w: 1.2, h: 1.2, align: "center", valign: "middle", fontSize: 30, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
    s.addText(b[0], { x, y: 2.95, w: 2.3, h: 0.5, align: "center", fontSize: 17, bold: true, color: T.dk1, isTextBox: true, margin: 0 });
    s.addText(b[1], { x: x + 0.05, y: 3.45, w: 2.2, h: 1.3, align: "center", fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 5.0, w: 12.1, h: 1.3, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
  s.addText([
    { text: "Với dự án density: ", options: { bold: true, color: T.accent3 } },
    { text: "hiệu chuẩn cân và ống đong đo density, kiểm tra van điều khiển N2, áp N2 cấp (≥ 5 bar), cánh khuấy bồn dịch đặc. Đo lại KPI sau khi khôi phục – phần còn lại mới là đối tượng phân tích nguyên nhân gốc." },
  ], { x: 0.85, y: 5.05, w: 11.6, h: 1.2, fontSize: 15, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
}
{
  const s = content("Go & See và Brainstorming", "A", "Go & See: đến tận nơi, quan sát một lần chuyển đổi PO từ đầu đến cuối, đọc trend SCADA, cầm mẫu foaming. Brainstorming: tạo nhiều ý tưởng nguyên nhân trong thời gian ngắn. Câu 'giết ý tưởng' cần tránh: 'Cái đó thử rồi', 'Máy này vốn vậy', 'Lỗi của bộ phận khác'.");
  card(s, 0.6, 1.55, 3.85, 4.3, "Go & See tại Gemba", ["Đứng xem một lần chuyển đổi PO trọn vẹn", "Đọc trend TS, valve N2, density foaming trên SCADA", "So sánh mẫu thành phẩm đạt / không đạt", "Hỏi vận hành cả 3 ca: chỉnh N2 dựa vào đâu?"], T.accent3, { bodySize: 15 });
  card(s, 4.7, 1.55, 3.85, 4.3, "Quy tắc Brainstorming", ["Mục tiêu rõ: 1 vấn đề trọng tâm", "Không phê bình, không tranh luận", "Số lượng trước, chất lượng sau", "Phát triển ý tưởng của người khác", "Có người điều phối và thư ký"], T.accent4, { bodySize: 15 });
  card(s, 8.8, 1.55, 3.9, 4.3, "Các giai đoạn", ["Chuẩn bị: mời đủ cô đặc, tạo bọt, QC, kế hoạch", "Tạo ý tưởng: mỗi người viết giấy note", "Làm rõ: đọc to, gộp ý trùng", "Phân nhóm: đưa vào xương cá 6M"], T.accent5, { bodySize: 15 });
  realCase(s, "khi xử lý nghẹt sàng rung trong phòng lạnh, một đèn pin cầm tay rơi vào máy nghiền → phải dừng dây chuyền. Go & See giúp thấy thiếu dụng cụ phù hợp (đèn đội đầu) và thiếu hướng dẫn xử lý sự cố.", 6.05, 0.75);
}
{
  const s = content("Biểu đồ xương cá (6M) – ví dụ out density", "A", "Mỗi nhánh là một nhóm 6M: Con người, Máy móc, Phương pháp, Nguyên vật liệu, Đo lường, Môi trường. Đầu cá là phát biểu vấn đề trọng tâm. Nguyên nhân đánh dấu (★) được chọn để phân tích 5 Why sau khi kiểm chứng. Các nguyên nhân lấy từ hồ sơ RCA density của nhà máy.");
  s.addShape(pres.shapes.LINE, { x: 0.8, y: 4.0, w: 9.2, h: 0, line: { color: T.dk1, width: 3, endArrowType: "triangle" } });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 10.1, y: 3.2, w: 2.6, h: 1.6, rectRadius: 0.08, fill: { color: T.accent3 }, line: { color: T.accent3 } });
  s.addText("Out density > 240 g/L trong 2–6 giờ sau chuyển đổi PO", { x: 10.2, y: 3.2, w: 2.4, h: 1.6, align: "center", valign: "middle", fontSize: 13, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
  const top = [
    ["Con người", ["Chỉnh N2 theo kinh nghiệm ★", "Người đo foaming bị điều việc khác"]],
    ["Máy móc", ["Cánh khuấy bồn dịch đặc không chỉnh được tốc độ", "Lệch belt / cảm biến"]],
    ["Phương pháp", ["Chưa có bảng density foaming theo TS ★", "Không đo TS khi chuyển đổi ★"]],
  ];
  const bot = [
    ["Nguyên vật liệu", ["TS dịch đặc thay đổi 46–49%", "Dry mix hàng lỗi tỷ lệ cao"]],
    ["Đo lường", ["Kết quả thành phẩm trễ 4–5 giờ", "TS nhập tay vào SCADA"]],
    ["Môi trường", ["Dịch nhiều bọt khí", "Áp N2 cấp giảm khi máy nén sự cố"]],
  ];
  const xs = [1.2, 4.2, 7.2];
  top.forEach((b, i) => {
    const x = xs[i];
    s.addShape(pres.shapes.LINE, { x: x + 1.9, y: 1.95, w: 0.9, h: 2.05, line: { color: T.dk2, width: 1.5 } });
    s.addText(b[0], { x, y: 1.45, w: 2.6, h: 0.45, fontSize: 15, bold: true, color: T.accent3, isTextBox: true, margin: 0 });
    s.addText(b[1].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < b[1].length - 1, bold: t.includes("★") } })), { x: x - 0.1, y: 2.05, w: 1.85, h: 1.8, fontSize: 13, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
  bot.forEach((b, i) => {
    const x = xs[i];
    s.addShape(pres.shapes.LINE, { x: x + 1.9, y: 4.0, w: 0.9, h: 2.05, flipV: true, line: { color: T.dk2, width: 1.5 } });
    s.addText(b[0], { x, y: 6.15, w: 2.6, h: 0.45, fontSize: 15, bold: true, color: T.accent3, isTextBox: true, margin: 0 });
    s.addText(b[1].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < b[1].length - 1, bold: t.includes("★") } })), { x: x - 0.1, y: 4.25, w: 1.85, h: 1.8, fontSize: 13, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
}
{
  const s = content("5 Why – đào sâu đến nguyên nhân gốc", "A", "Với mỗi nguyên nhân (★) từ xương cá: kiểm chứng trước khi hỏi Tại sao. Nếu xác nhận (CÓ) → hỏi tiếp; nếu không (KHÔNG) → dừng nhánh đó. Hành động phải nhắm vào nguyên nhân gốc (thiếu tiêu chuẩn), không chỉ 'coaching lại vận hành'. Kiểm tra ngược: đọc từ phải sang trái bằng 'vì vậy'.");
  const rows = [
    HDR(["Tại sao 1", "Tại sao 2", "Tại sao 3", "Tại sao 4", "Tại sao 5", "Hành động"], T.accent3),
    ["Density foaming cao hơn chuẩn sau chuyển đổi [CÓ]", "Lưu lượng N2 giữ theo setpoint của PO trước [CÓ]", "Vận hành không biết TS dịch mới đã giảm (49% → 46,5%) [CÓ]", "Không đo TS sau bồn melting khi chuyển đổi [CÓ]", "SOP chuyển đổi chưa có bước đo TS; chưa có bảng density foaming theo TS [CÓ]", { text: "Bổ sung bước đo TS vào SOP + bảng chuẩn density foaming theo TS", options: { bold: true, color: T.accent3 } }],
    ["Dry mix hàng lỗi tỷ lệ 30% [CÓ]", "Không có quy định tỷ lệ dry mix theo loại lỗi [CÓ]", "Chưa có ma trận dry mix và bước QA xác nhận [CÓ]", "—", "—", { text: "Ma trận dry mix hàng lỗi + QA xác nhận trước khi mix", options: { bold: true, color: T.accent3 } }],
    ["Cân đo density sai [KHÔNG]", { text: "Dừng – kiểm tra chéo 2 cân đạt", options: { italic: true, color: "8A7B72" } }, "", "", "", ""],
  ];
  table(s, rows, { colW: [2.05, 2.0, 2.0, 1.95, 2.0, 2.1], y: 1.55, fontSize: 13, rowH: [0.5, 1.6, 1.2, 0.7] });
  s.addText("Đọc ngược: thiếu tiêu chuẩn → không đo TS → không biết TS đổi → giữ N2 cũ → density foaming cao → out density", { x: 0.6, y: 5.8, w: 12.1, h: 0.6, fontSize: 15, italic: true, color: T.accent1, isTextBox: true, margin: 0 });
}
{
  const s = content("Kiểm chứng nguyên nhân gốc bằng dữ liệu", "A", "Không được kết luận nguyên nhân chỉ bằng ý kiến. Mỗi nguyên nhân gốc cần một bằng chứng: trend SCADA, đo lại, thử nghiệm. Số liệu minh họa.");
  const rows = [
    HDR(["Nguyên nhân giả thuyết", "Cách kiểm chứng", "Kết quả", "Kết luận"], T.accent3),
    ["N2 không được chỉnh theo TS mới khi chuyển đổi", "Đối chiếu trend TS, % valve N2, density foaming của 10 lần chuyển đổi", "8/10 lần có TS đổi ≥ 1,5% đều out density; 2 lần TS gần như không đổi đều đạt", { text: "Xác nhận", options: { bold: true, color: T.accent3 } }],
    ["Dry mix hàng lỗi tỷ lệ cao", "So sánh tỷ lệ dry mix với density pallet", "Tỷ lệ ≥ 20% → density tăng 6–10 g/L", { text: "Xác nhận", options: { bold: true, color: T.accent3 } }],
    ["Cân đo density sai", "Kiểm tra chéo 2 cân + mẫu chuẩn", "Sai lệch ≤ 1 g/L", { text: "Loại bỏ", options: { bold: true, color: T.accent6 } }],
    ["Áp N2 cấp thấp", "Trend áp N2 trong các ca out density", "≥ 5 bar trong 95% thời gian; 1 lần sự cố máy nén xử lý riêng", { text: "Loại bỏ", options: { bold: true, color: T.accent6 } }],
  ];
  table(s, rows, { colW: [3.0, 3.8, 3.7, 1.6], y: 1.55, fontSize: 14, rowH: 0.9 });
}

// =====================================================================
// SECTION 5 – IMPROVE
// =====================================================================
section("5. IMPROVE");
divider("I", "Xây dựng, thử nghiệm và triển khai giải pháp cho các nguyên nhân gốc; đánh giá bằng dữ liệu.", "Giải pháp đã triển khai, so sánh kế hoạch – thực tế, và bằng chứng đạt mục tiêu.",
  "Improve: đề xuất giải pháp cho từng nguyên nhân gốc, ưu tiên bằng ma trận Tác động × Nỗ lực, lập kế hoạch 5W2H, thực hiện và kiểm tra hiệu quả. Nếu không đạt mục tiêu: có thể chưa tìm đúng nguyên nhân gốc → quay lại Analyse/Measure.");
roadmap("I", [
  ["Tìm giải pháp", "Đề xuất hành động cho từng nguyên nhân gốc", "Brainstorming"],
  ["Ưu tiên giải pháp", "Xếp hạng theo tác động và nỗ lực", "Ma trận Tác động × Nỗ lực"],
  ["Lập kế hoạch hành động", "Hành động, thời hạn, người chịu trách nhiệm", "5W2H"],
  ["Thực hiện", "Triển khai và theo dõi tiến độ", "5W2H – cập nhật trạng thái"],
  ["Đánh giá", "Có đạt mục tiêu không? Kiểm chứng bằng dữ liệu", "Trước/Sau: biểu đồ thời gian, Pareto"],
  ["Phê duyệt", "Đạt: sang Control. Không đạt: quay lại M/A", "Toll gate"],
], "Lướt nhanh bản đồ của bước Improve.");
{
  const s = content("Ma trận Tác động × Nỗ lực", "I", "Tác động = mức giải pháp giải quyết vấn đề. Nỗ lực = thời gian, chi phí, thời hạn thực hiện. Ưu tiên: (1) Tác động cao – Nỗ lực thấp; (2) Tác động cao – Nỗ lực cao; (3) Tác động thấp – Nỗ lực thấp; loại bỏ Tác động thấp – Nỗ lực cao. Các giải pháp lấy từ hành động thực tế trong hồ sơ RCA.");
  const X = 1.3, Y = 1.5, W = 5.6, H = 4.8;
  const q = [
    [X, Y, "Làm ngay!", T.accent3, ["A1 Đo TS sau bồn melting khi chuyển đổi", "A2 Bảng density foaming theo TS", "A3 Ma trận dry mix hàng lỗi"]],
    [X + W / 2, Y, "Chiến lược – chia nhỏ", T.accent4, ["A4 Biến tần + timer cánh khuấy bồn dịch đặc", "A5 Cảnh báo density foaming trên SCADA"]],
    [X, Y + H / 2, "Làm khi có thời gian", T.accent2, ["A6 Vận hành tự đo foaming khi thiếu người lấy mẫu"]],
    [X + W / 2, Y + H / 2, "Loại bỏ", "8A7B72", ["A7 Đo thành phẩm mỗi 30 phút (tốn công, vẫn phát hiện muộn)"]],
  ];
  q.forEach((c) => {
    s.addShape(pres.shapes.RECTANGLE, { x: c[0], y: c[1], w: W / 2, h: H / 2, fill: { color: c[3] }, line: { color: "FFFFFF", width: 2 } });
    s.addText(c[2], { x: c[0] + 0.15, y: c[1] + 0.1, w: W / 2 - 0.3, h: 0.45, fontSize: 15, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
    s.addText(c[4].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < c[4].length - 1, paraSpaceAfter: 4 } })), { x: c[0] + 0.15, y: c[1] + 0.6, w: W / 2 - 0.3, h: H / 2 - 0.75, fontSize: 14, color: "FFFFFF", valign: "top", isTextBox: true, margin: 0 });
  });
  s.addText("Tác động", { x: 0.35, y: Y, w: 0.8, h: H, fontSize: 14, bold: true, color: T.dk1, align: "center", valign: "middle", vert: "vert270", isTextBox: true, margin: 0 });
  s.addText("Cao", { x: 0.6, y: Y + 0.1, w: 0.65, h: 0.4, fontSize: 12, color: T.dk2, align: "right", isTextBox: true, margin: 0 });
  s.addText("Thấp", { x: 0.6, y: Y + H - 0.5, w: 0.65, h: 0.4, fontSize: 12, color: T.dk2, align: "right", isTextBox: true, margin: 0 });
  s.addText("Thấp            Nỗ lực            Cao", { x: X, y: Y + H + 0.08, w: W, h: 0.4, fontSize: 14, bold: true, color: T.dk1, align: "center", isTextBox: true, margin: 0 });
  card(s, 7.4, 1.5, 5.3, 4.8, "Thứ tự ưu tiên", [
    "1. Tác động cao – Nỗ lực thấp: làm ngay",
    "2. Tác động cao – Nỗ lực cao: lập kế hoạch, chia nhỏ",
    "3. Tác động thấp – Nỗ lực thấp: làm khi có nguồn lực",
    "4. Tác động thấp – Nỗ lực cao: loại bỏ",
    "Ghi tên, ngày và người quyết định trên ma trận",
  ], T.accent4, { bodySize: 15 });
}
{
  const s = content("Kế hoạch hành động 5W2H", "I", "Mỗi hành động phải có một người chịu trách nhiệm cụ thể và thời hạn. Cập nhật trạng thái hằng tuần trong buổi họp nhóm. Truyền thông kế hoạch đến các ca và bộ phận liên quan (cô đặc, sấy lạnh, QC, kế hoạch).");
  const rows = [
    HDR(["What – Làm gì", "Why – Vì sao", "Who – Ai", "Where", "When", "How – Cách làm", "How much", "Trạng thái"], T.accent4),
    ["A1 Đo TS sau bồn melting khi chuyển đổi", "Không biết TS đổi", "Kỹ sư quy trình", "Cụm tạo bọt", "Tuần 7", "Thêm bước vào SOP chuyển đổi + phiếu ghi", "0 đ", { text: "Xong", options: { color: T.accent3, bold: true } }],
    ["A2 Bảng density foaming theo TS", "Thiếu thông số chuẩn", "Kỹ sư quy trình + QC", "Sấy lạnh", "Tuần 8", "Tổng hợp dữ liệu đạt, lập bảng TS 46–49%", "0 đ", { text: "Xong", options: { color: T.accent3, bold: true } }],
    ["A3 Ma trận dry mix hàng lỗi", "Dry mix tỷ lệ cao", "QA", "QA / kho", "Tuần 8", "Tỷ lệ tối đa theo loại lỗi, QA ký trước khi mix", "0 đ", { text: "Đang làm", options: { color: T.accent2, bold: true } }],
    ["A4 Biến tần cánh khuấy bồn dịch đặc", "Dịch nhiều bọt", "Bảo trì điện", "Bồn dịch đặc", "Tuần 10", "Lắp biến tần, cài timer khuấy", "Theo báo giá", { text: "Chờ hàng", options: { color: T.accent6, bold: true } }],
    ["A6 Vận hành tự đo foaming", "Thiếu người lấy mẫu", "Leadman sấy", "Cụm tạo bọt", "Tuần 9", "OPL + thực hành đo mẫu", "0 đ", { text: "Kế hoạch", options: { color: T.dk2 } }],
  ];
  table(s, rows, { colW: [2.1, 1.65, 1.4, 1.15, 0.85, 2.55, 1.2, 1.2], y: 1.5, fontSize: 12, rowH: 0.8 });
}
{
  const s = content("Đánh giá: đã đạt mục tiêu chưa?", "I", "So sánh trước/sau bằng cùng KPI, cùng cách đo và cùng đơn vị như ở Define. Cần thời gian đủ dài sau cải tiến (≥ 8 tuần, đủ nhiều lần chuyển đổi PO) để chắc chắn kết quả ổn định. Số liệu minh họa.");
  const labels = ["T1", "T2", "T3", "T4", "T5", "T6", "T7", "T8", "T9", "T10", "T11", "T12"];
  s.addChart(pres.charts.BAR, [
    { name: "Trước cải tiến", labels, values: [5.8, 6.4, 5.6, 6.3, 5.9, 6.0, 0, 0, 0, 0, 0, 0] },
    { name: "Sau cải tiến", labels, values: [0, 0, 0, 0, 0, 0, 4.6, 3.1, 2.3, 1.9, 2.0, 1.8] },
  ], Object.assign({}, AXIS, {
    x: 0.6, y: 1.5, w: 8.2, h: 5.1, barDir: "col", barGrouping: "stacked", barGapWidthPct: 50,
    chartColors: ["B9A79A", T.accent4],
    showTitle: true, title: "Thành phẩm out density (tấn/tháng): trước và sau",
    showLegend: true, legendPos: "b", showValue: false,
    valGridLine: { color: "E5DDD8", size: 0.5 }, catGridLine: { style: "none" }, valAxisMinVal: 0, valAxisMaxVal: 7, valAxisLabelFormatCode: "0",
  }));
  s.addText("6,0 t", { x: 9.1, y: 1.5, w: 3.6, h: 0.9, fontSize: 44, bold: true, color: "8A7B72", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  s.addText("Trung bình 6 tháng trước", { x: 9.1, y: 2.4, w: 3.6, h: 0.4, fontSize: 14, color: T.dk2, isTextBox: true, margin: 0 });
  s.addText("2,0 t", { x: 9.1, y: 3.1, w: 3.6, h: 0.9, fontSize: 44, bold: true, color: T.accent4, fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  s.addText("Trung bình 4 tháng cuối (ổn định)", { x: 9.1, y: 4.0, w: 3.6, h: 0.4, fontSize: 14, color: T.dk2, isTextBox: true, margin: 0 });
  s.addText("Mục tiêu 3,5 t → ĐẠT", { x: 9.1, y: 4.8, w: 3.6, h: 0.5, fontSize: 18, bold: true, color: T.accent3, isTextBox: true, margin: 0 });
  s.addText("Vẽ lại Pareto sau cải tiến để thấy tình huống nào còn lại", { x: 9.1, y: 5.4, w: 3.6, h: 0.9, fontSize: 14, italic: true, color: T.dk2, isTextBox: true, margin: 0 });
}
{
  const s = content("Nếu chưa đạt mục tiêu", "I", "Không đạt mục tiêu không phải thất bại – đó là dữ liệu. Ví dụ thực tế: lỗi ẩm/vón/2 màu sau emergency cooling của hệ sấy lặp lại 3 lần trong năm dù đã cập nhật SOP và đào tạo lại. Chỉ khi thêm cảnh báo pop-up trên SCADA nhắc xả air mỗi lần nhả emergency cooling thì mới chặn được – giải pháp dựa vào trí nhớ con người thường không bền.");
  const q = [
    ["Hành động đã làm đủ và đúng chưa?", "Kiểm tra lại 5W2H tại hiện trường", "Hoàn thành hành động còn thiếu"],
    ["Giải pháp có được duy trì?", "Quan sát các ca, đọc lại phiếu chuyển đổi", "Chuẩn hóa sớm (OPL, alarm)"],
    ["Nguyên nhân gốc đã đúng?", "Xem lại kiểm chứng ở Analyse", "Quay lại Analyse – 5 Why mới"],
    ["Vấn đề trọng tâm đã đúng?", "Phân tầng lại dữ liệu mới", "Quay lại Measure"],
  ];
  q.forEach((r, i) => {
    const y = 1.5 + i * 1.0;
    numCircle(s, 0.6, y + 0.12, i + 1, T.accent4, 0.6);
    s.addText(r[0], { x: 1.5, y, w: 4.0, h: 0.85, fontSize: 17, bold: true, color: T.dk1, valign: "middle", isTextBox: true, margin: 0 });
    s.addText(r[1], { x: 5.6, y, w: 3.4, h: 0.85, fontSize: 15, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 9.2, y: y + 0.05, w: 3.5, h: 0.75, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
    s.addText(r[2], { x: 9.35, y: y + 0.05, w: 3.2, h: 0.75, fontSize: 14, bold: true, color: T.accent4, valign: "middle", isTextBox: true, margin: 0 });
  });
  realCase(s, "lỗi ẩm/2 màu sau emergency cooling của hệ sấy lặp lại 3 lần dù đã sửa SOP và đào tạo lại. Chỉ khi thêm pop-up nhắc xả air trên SCADA mới chặn được.", 5.65, 1.0);
}

// =====================================================================
// SECTION 6 – CONTROL
// =====================================================================
section("6. CONTROL");
divider("C", "Duy trì kết quả bằng chuẩn hóa phương pháp làm việc; rút bài học và nhân rộng.", "Tiêu chuẩn mới, người liên quan được đào tạo, kế hoạch theo dõi, lợi ích được xác nhận, Storyboard hoàn chỉnh.",
  "Control: chuẩn hóa, đào tạo, theo dõi, xác nhận lợi ích tài chính, cập nhật ma trận năng lực, nhân rộng và ăn mừng thành công. Theo dõi tiếp tối thiểu 3–12 tháng sau khi đóng dự án.");
roadmap("C", [
  ["Chuẩn hóa thay đổi", "Tạo mới / cập nhật và phê duyệt tiêu chuẩn", "SOP, OPL, Poka-yoke, checklist"],
  ["Truyền đạt tiêu chuẩn", "Đào tạo người bị ảnh hưởng ở mọi ca", "Đào tạo, OPL"],
  ["Cập nhật lợi ích", "Xác nhận lợi ích tài chính, an toàn–MT, chất lượng", "Bảng tác động"],
  ["Kế hoạch kiểm soát", "Hành động phòng ngừa tái diễn, bàn giao Process owner", "Kế hoạch theo dõi"],
  ["Cập nhật năng lực", "Đánh giá lại năng lực thành viên", "Ma trận năng lực"],
  ["Chia sẻ & nhân rộng", "Bài học kinh nghiệm cho công đoạn khác", "SWOT, Storyboard"],
  ["Phê duyệt & ăn mừng", "Toll gate cuối, ghi nhận nhóm", "Toll gate"],
], "Lướt nhanh bản đồ của bước Control.");
{
  const s = content("Các loại tiêu chuẩn tại nhà máy", "C", "Chọn dạng tiêu chuẩn phù hợp với nguyên nhân gốc: thao tác → SOP; thông số → bảng thông số chuẩn (centerline); kiến thức ngắn → OPL; ngăn sai lỗi → Poka-yoke (alarm, interlock, khóa file); duy trì điều kiện → CIL/PM. Các ví dụ đều là tiêu chuẩn đã được tạo từ hồ sơ RCA của nhà máy.");
  const st = [
    ["SOP / Hướng dẫn công việc", "SOP chuyển đổi PO có bước đo TS sau bồn melting; SOP xử lý sự cố hệ sấy", T.accent5],
    ["Thông số chuẩn (centerline)", "Bảng density foaming & % valve N2 theo TS dịch đặc 46–49% và màu rang", T.accent1],
    ["CIL / Bảo trì định kỳ", "Xả air buồng bơm gia nhiệt 2 tuần/lần; thay gasket bộ trao đổi nhiệt 6 tháng/lần", T.accent3],
    ["OPL – Bài học 1 điểm", "Chỉnh valve N2 khi chuyển đổi; đo density foaming đúng cách", T.accent2],
    ["Quản lý trực quan", "Sheet “QA input” khóa trong kế hoạch sản xuất; vị trí van lấy mẫu được đánh dấu", T.accent4],
    ["Poka-yoke (chống sai lỗi)", "Pop-up nhắc xả air sau emergency cooling; interlock nước cooling bộ trao đổi nhiệt", T.accent6],
  ];
  st.forEach((r, i) => {
    const col = i % 3, row = Math.floor(i / 3);
    card(s, 0.6 + col * 4.1, 1.55 + row * 2.55, 3.85, 2.3, r[0], r[1], r[2], { bodySize: 15 });
  });
}
{
  const s = content("Ví dụ OPL: chỉnh N2 khi chuyển đổi PO", "C", "OPL (One Point Lesson) – 1 trang, 1 chủ đề, nhiều hình ảnh, ít chữ, đào tạo trong 5–10 phút tại chỗ. Người tạo thường là thành viên nhóm. Ký xác nhận người đào tạo và người được đào tạo. Thay khung hình bằng ảnh màn hình SCADA và ảnh thực tế.");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 1.5, w: 7.4, h: 5.2, rectRadius: 0.06, fill: { color: "FFFFFF" }, line: { color: T.accent5, width: 1.5 } });
  s.addText("OPL số: FD-CHO-001   |   Loại: Kiến thức cơ bản   |   Sấy lạnh – Cụm tạo bọt", { x: 0.8, y: 1.6, w: 7.0, h: 0.4, fontSize: 13, bold: true, color: T.accent5, isTextBox: true, margin: 0 });
  [["ĐÚNG", "Đo TS → tra bảng → đặt N2", T.accent3], ["SAI", "Giữ N2 của PO cũ → density cao", T.accent6]].forEach((b, i) => {
    const x = 0.9 + i * 3.55;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 2.15, w: 3.3, h: 2.6, fill: { color: T.lt2 }, line: { color: b[2], width: 2 } });
    s.addText("[Ảnh màn hình SCADA / thực tế]", { x, y: 2.15, w: 3.3, h: 2.1, align: "center", valign: "middle", fontSize: 13, italic: true, color: "8A7B72", isTextBox: true, margin: 0 });
    s.addText(`${b[0]}: ${b[1]}`, { x: x + 0.1, y: 4.25, w: 3.1, h: 0.45, fontSize: 13, bold: true, color: b[2], isTextBox: true, margin: 0 });
  });
  s.addText(["Đo TS dịch ngay sau bồn melting khi nhận dịch PO mới", "Tra bảng density foaming theo TS, đặt valve N2 (thường 25–30%)", "Đo density foaming mỗi 30 phút trong 2 giờ đầu, ghi phiếu chuyển đổi"].map((t, i) => ({ text: t, options: { bullet: { type: "number" }, breakLine: i < 2 } })), { x: 0.9, y: 4.9, w: 6.9, h: 1.2, fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  s.addText("Người đào tạo: ………   Người được đào tạo: ………   Ngày: ………", { x: 0.9, y: 6.15, w: 6.9, h: 0.4, fontSize: 12, color: T.dk2, isTextBox: true, margin: 0 });
  card(s, 8.3, 1.5, 4.4, 5.2, "Nguyên tắc OPL tốt", ["1 trang – 1 chủ đề", "Hình ảnh nhiều hơn chữ", "So sánh ĐÚNG / SAI", "Đào tạo trong 5–10 phút tại chỗ", "Có chữ ký xác nhận", "Lưu tại khu vực làm việc và trong hồ sơ đào tạo"], T.accent5, { bodySize: 16 });
}
{
  const s = content("Truyền đạt, đào tạo và kiểm tra hiệu lực tiêu chuẩn", "C", "Tiêu chuẩn chỉ có giá trị khi mọi người ở mọi ca hiểu và làm theo. Ví dụ thực tế: một lô bị nhiễm chéo khi chuyển đổi vì vận hành chưa áp dụng phương pháp chuyển đổi mới – tiêu chuẩn đã có nhưng chưa được đào tạo đủ. Nếu không tuân thủ: tìm hiểu lý do, có thể phải sửa tiêu chuẩn chứ không chỉ nhắc nhở.");
  const steps = [["Xác định người cần đào tạo", "Vận hành cô đặc & sấy lạnh 3 ca, QC, leadman"], ["Đào tạo tại chỗ", "OPL + làm mẫu + học viên tự làm"], ["Ghi nhận", "Ký hồ sơ đào tạo, cập nhật ma trận kỹ năng"], ["Kiểm tra sau 2–4 tuần", "Quan sát chuyển đổi, đọc phiếu, hỏi đáp"], ["Điều chỉnh", "Sửa tiêu chuẩn nếu khó áp dụng"]];
  steps.forEach((st, i) => {
    const x = 0.6 + i * 2.47;
    s.addShape(pres.shapes.CHEVRON, { x, y: 1.7, w: 2.4, h: 0.9, fill: { color: PH.C.color }, line: { color: PH.C.color }, transparency: i * 10 });
    s.addText(String(i + 1), { x: x + 0.4, y: 1.7, w: 1.6, h: 0.9, align: "center", valign: "middle", fontSize: 22, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
    s.addText(st[0], { x, y: 2.8, w: 2.3, h: 0.8, fontSize: 16, bold: true, color: T.dk1, valign: "top", isTextBox: true, margin: 0 });
    s.addText(st[1], { x, y: 3.6, w: 2.3, h: 1.2, fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
  realCase(s, "một lô bị nhiễm chéo khi chuyển đổi vì vận hành chưa làm theo phương pháp chuyển đổi mới. Tiêu chuẩn đã có nhưng chưa được đào tạo đủ cho mọi ca, nên phải kiểm tra hiệu lực sau đào tạo.", 5.1, 1.2);
}
{
  const s = content("Xác nhận lợi ích & bàn giao cho chủ quy trình", "C", "Lợi ích thực tế = (KPI trước – KPI sau) × chi phí xử lý, trừ chi phí thực hiện. Xác nhận cùng bộ phận Tài chính. Bàn giao cho Process owner kèm kế hoạch theo dõi: KPI gì, tần suất, ai theo dõi, ngưỡng cảnh báo, hành động khi vượt ngưỡng. Số liệu giả định.");
  const rows = [
    HDR(["Hạng mục (giả định)", "Giá trị"], T.accent5),
    ["Giảm out density: (6,0 – 2,0) tấn/tháng × 12", "48 tấn/năm"],
    ["Chi phí xử lý giả định 10.000 đ/kg", "≈ 480 triệu đồng/năm"],
    ["Chi phí thực hiện (biến tần, công)", "≈ 80 triệu đồng"],
    [{ text: "Lợi ích ròng năm đầu", options: { bold: true } }, { text: "≈ 400 triệu đồng", options: { bold: true, color: T.accent5 } }],
  ];
  table(s, rows, { colW: [4.6, 2.2], y: 1.55, fontSize: 14, rowH: 0.65 });
  card(s, 7.7, 1.55, 5.0, 4.75, "Kế hoạch theo dõi khi bàn giao", [
    "KPI: tấn out density/tháng; density từng pallet",
    "Theo dõi: leadman sấy lạnh, báo cáo tại họp đầu ca",
    "Ngưỡng cảnh báo: 2 pallet liên tiếp > 238 g/L",
    "Hành động: kiểm tra TS & N2 theo OPL, báo kỹ sư quy trình",
    "Thời gian theo dõi: 6–12 tháng",
  ], T.accent5, { bodySize: 15 });
}
{
  const s = content("Nhân rộng và rút kinh nghiệm (SWOT)", "C", "Nhân rộng: cách làm 'đo thông số khi chuyển đổi + bảng thông số chuẩn' áp dụng được cho out màu, nhiễm hương khi chuyển đổi và nhiễm chéo giữa các công thức. SWOT giúp nhóm tự đánh giá quá trình để làm tốt hơn ở dự án sau. Ví dụ minh họa.");
  const sw = [
    ["Điểm mạnh", ["Có sẵn trend SCADA và hồ sơ RCA", "Nhóm đủ cô đặc – sấy – QC"], T.accent3],
    ["Điểm yếu", ["Kết quả thành phẩm trễ 4–5 giờ", "Nhiều PO ngắn, khó ổn định"], T.accent6],
    ["Cơ hội", ["Áp dụng cho out màu, nhiễm hương", "Đề xuất PO dài hơn 10 tấn"], T.accent4],
    ["Thách thức", ["Công thức / TS mới thay đổi liên tục", "Thay đổi nhân sự vận hành"], T.accent2],
  ];
  sw.forEach((r, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    card(s, 0.6 + col * 3.75, 1.55 + row * 2.45, 3.55, 2.25, r[0], r[1], r[2], { bodySize: 15 });
  });
  card(s, 8.3, 1.55, 4.4, 4.7, "Mẹo nhân rộng", ["Lập danh sách lỗi có cùng cơ chế (chuyển đổi, khởi động)", "Chia sẻ Storyboard ở họp TPM", "Chuyển giao OPL & bảng thông số chuẩn", "Theo dõi KPI nơi nhân rộng", "Ghi nhận nhóm nhân rộng"], T.accent5, { bodySize: 15 });
}
{
  const s = content("Storyboard DMAIC: kể lại câu chuyện dự án", "C", "Storyboard là bản tóm tắt dự án 1–2 trang (A3), trình bày tại Toll gate cuối và dán tại bảng hoạt động của khu vực. Mỗi ô dùng hình ảnh/biểu đồ chính của bước đó. Dùng mẫu White Belt A4/A3 của nhà máy.");
  const boxes = [
    ["D", "Vấn đề & mục tiêu", "Is/Is not, biểu đồ tấn out density, mục tiêu SMART, nhóm"],
    ["M", "Vấn đề trọng tâm", "Pareto theo tình huống vận hành, lưu đồ, 5W1H"],
    ["A", "Nguyên nhân gốc", "Điều kiện cơ bản, xương cá, 5 Why, trend SCADA"],
    ["I", "Giải pháp & kết quả", "Ma trận ưu tiên, 5W2H, trước/sau"],
    ["C", "Duy trì & nhân rộng", "SOP, bảng thông số, OPL, lợi ích, SWOT"],
  ];
  boxes.forEach((b, i) => {
    const x = 0.6 + i * 2.47;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.55, w: 2.3, h: 3.9, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: PH[b[0]].color, width: 1.5 } });
    badge(s, b[0], x + 0.75, 1.75, 0.8);
    s.addText(b[1], { x: x + 0.15, y: 2.75, w: 2.0, h: 0.8, align: "center", fontSize: 16, bold: true, color: PH[b[0]].color, valign: "middle", isTextBox: true, margin: 0 });
    s.addText(b[2], { x: x + 0.15, y: 3.65, w: 2.0, h: 1.6, align: "center", fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
}

// =====================================================================
// SECTION 7 – THỰC HÀNH & TỔNG KẾT
// =====================================================================
section("7. Thực hành & tổng kết");
{
  const s = content("Bài tập tình huống: chọn một sự cố lặp lại", null, "Chia nhóm 4–5 người, mỗi nhóm chọn một sự cố lặp lại trong danh sách RCA của nhà máy. Gợi ý đề tài: ẩm/vón/2 màu sau sự cố hệ sấy; nhiễm vi sinh dịch đặc; nhiễm hương hoặc nhiễm chéo khi chuyển đổi; vật thể lạ trong phòng lạnh; out màu; bao lớn bị rách khi bốc xếp. Mỗi task 15–30 phút, trình bày 3 phút/nhóm.");
  const rows = [
    HDR(["Task", "Bước", "Nội dung", "Công cụ"]),
    ["1–2", { text: "D", options: { bold: true, color: PH.D.color } }, "Mô tả vấn đề, vẽ dữ liệu lịch sử từ hồ sơ RCA / QC", "Is/Is not, biểu đồ thời gian"],
    ["3–4", { text: "D", options: { bold: true, color: PH.D.color } }, "Đặt mục tiêu SMART, lập nhóm và kế hoạch", "Công thức mục tiêu, Team charter"],
    ["5–7", { text: "M", options: { bold: true, color: PH.M.color } }, "Phân tầng, Pareto, phát biểu vấn đề trọng tâm", "Pareto, 5W1H"],
    ["8–9", { text: "A", options: { bold: true, color: PH.A.color } }, "Xương cá, 5 Why, kế hoạch kiểm chứng tại Gemba / SCADA", "6M, 5 Why"],
    ["10–11", { text: "I", options: { bold: true, color: PH.I.color } }, "Ưu tiên giải pháp, lập kế hoạch hành động", "Tác động × Nỗ lực, 5W2H"],
    ["12", { text: "C", options: { bold: true, color: PH.C.color } }, "Soạn 1 OPL và kế hoạch theo dõi", "OPL, kế hoạch kiểm soát"],
  ];
  table(s, rows, { colW: [1.2, 1.0, 5.6, 4.3], y: 1.55, fontSize: 15, rowH: 0.68 });
}
{
  const s = content("Kiểm tra kiến thức (trước & sau khóa học)", null, "Đáp án: 1-B (Đối tượng + Giá trị + Thời hạn); 2-C (khôi phục điều kiện cơ bản); 3-A (Tác động cao – Nỗ lực thấp); 4-B (một biểu đồ xương cá cho mỗi vấn đề trọng tâm); 5-C (alarm/interlock chặn được sai lỗi, bền hơn nhắc nhở và đào tạo lại – như bài học emergency cooling). Cho học viên làm đầu khóa và cuối khóa.");
  const qs = [
    "1. Một mục tiêu đầy đủ gồm: (A) KPI + Người phụ trách  (B) Đối tượng + Giá trị + Thời hạn  (C) Vấn đề + Nguyên nhân",
    "2. Việc đầu tiên ở bước Analyse là: (A) Vẽ xương cá  (B) Hỏi 5 Why  (C) Khôi phục điều kiện cơ bản",
    "3. Trong ma trận Tác động × Nỗ lực, ưu tiên số 1 là: (A) Cao – Thấp  (B) Cao – Cao  (C) Thấp – Thấp",
    "4. Có 2 phát biểu vấn đề trọng tâm thì cần: (A) 1 xương cá chung  (B) 2 xương cá  (C) Không cần xương cá",
    "5. Một lỗi thao tác đã lặp lại 3 lần dù đã đào tạo lại. Giải pháp bền nhất: (A) Nhắc nhở hằng ngày  (B) Đào tạo thêm lần nữa  (C) Alarm / interlock trên hệ thống",
  ];
  s.addText(qs.map((q, i) => ({ text: q, options: { breakLine: i < qs.length - 1, paraSpaceAfter: 14 } })), { x: 0.6, y: 1.55, w: 12.1, h: 4.9, fontSize: 17, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
}
{
  const s = newSlide("DARK_TITLE");
  s.addText("Bắt đầu dự án White Belt của bạn", { placeholder: "title" });
  s.addText("Trong 2 tuần: chọn một sự cố lặp lại, gặp Sponsor, lập Project charter và đăng ký Toll gate Define.\nNói bằng dữ liệu – Kiểm chứng tại hiện trường – Chuẩn hóa để sự cố không lặp lại.", { placeholder: "body" });
  ["D", "M", "A", "I", "C"].forEach((k, i) => {
    s.addShape(pres.shapes.OVAL, { x: 0.8 + i * 0.85, y: 1.2, w: 0.65, h: 0.65, fill: { color: PH[k].color }, line: { color: PH[k].color } });
    s.addText(k, { x: 0.8 + i * 0.85, y: 1.2, w: 0.65, h: 0.65, align: "center", valign: "middle", fontSize: 22, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  });
  s.addNotes("Tổng kết: mời học viên chia sẻ 1 điều học được và 1 sự cố lặp lại sẽ chọn làm dự án. Phát chứng nhận tham dự; chứng nhận White Belt chỉ cấp sau khi dự án qua Toll gate Control.");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  try {
    const { applyTheme } = require("./apply_theme.js");
    await applyTheme(OUT, THEME);
  } catch (e) { console.warn("applyTheme skipped:", e.message); }
  console.log("Wrote", OUT);
})();
