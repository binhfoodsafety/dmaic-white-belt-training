// Bài giảng DMAIC White Belt – bản gọn (36 slide), không nhãn hiệu, không tên người/khách hàng/mã PO
// Bối cảnh: nhà máy cà phê hòa tan sấy lạnh (freeze-dried): rang → trích ly → cô đặc → bồn dịch đặc
//           → tạo bọt (N2) → cấp đông & nghiền → sấy thăng hoa → đóng gói
// Ví dụ từ sự cố thực tế của nhà máy (đã ẩn danh, số liệu làm tròn/minh họa) + best practice cập nhật.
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

// Thanh "Best practice" (thực hành tốt từ các nhà máy dẫn đầu)
function tip(s, text, y = 6.05, h = 0.75) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y, w: 12.1, h, rectRadius: 0.06, fill: { color: "E3EFEC" }, line: { color: "E3EFEC" }, objectName: "BestPractice" });
  s.addText([
    { text: "Best practice: ", options: { bold: true, color: T.accent3 } },
    { text },
  ], { x: 0.8, y, w: 11.7, h, fontSize: 14, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
}

// Bong bóng "câu nói quen thuộc ở xưởng"
function bubble(s, x, y, w, h, text, who) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.1, fill: { color: T.lt2 }, line: { color: T.lt2 }, objectName: "Quote" });
  s.addText("“", { x: x + 0.15, y: y - 0.05, w: 0.6, h: 0.8, fontSize: 54, bold: true, color: T.accent2, fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  s.addText([
    { text, options: { italic: true, color: T.dk1, fontSize: 17, breakLine: !!who } },
    ...(who ? [{ text: who, options: { fontSize: 13, color: "8A7B72" } }] : []),
  ], { x: x + 0.8, y: y + 0.1, w: w - 1.0, h: h - 0.2, valign: "middle", isTextBox: true, margin: 0 });
}

function chips(s, x, y, w, items, color) {
  s.addText(items.join("  ·  "), { x, y, w, h: 0.4, fontSize: 13, bold: true, color, isTextBox: true, margin: 0 });
}

// =====================================================================
// MỞ ĐẦU
// =====================================================================
section("Mở đầu");
{
  const s = newSlide("DARK_TITLE");
  s.addText("DMAIC White Belt", { placeholder: "title" });
  s.addText("Để sự cố không quay lại lần thứ hai\nKhóa thực hành cho nhà máy cà phê hòa tan sấy lạnh  |  Trụ cột FI – TPM", { placeholder: "body" });
  ["D", "M", "A", "I", "C"].forEach((k, i) => {
    s.addShape(pres.shapes.OVAL, { x: 0.8 + i * 0.85, y: 1.2, w: 0.65, h: 0.65, fill: { color: PH[k].color }, line: { color: PH[k].color } });
    s.addText(k, { x: 0.8 + i * 0.85, y: 1.2, w: 0.65, h: 0.65, align: "center", valign: "middle", fontSize: 22, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  });
  s.addNotes("Chào lớp. Khóa này không phải lớp thống kê: mỗi ví dụ đều lấy từ sự cố thật của nhà máy (đã ẩn tên người, khách hàng, mã lô; số liệu làm tròn). Cuối khóa mỗi nhóm chọn một sự cố lặp lại để làm dự án thật. Thời lượng: 2 ngày, có 1 buổi xuống xưởng.");
}
{
  const s = content("Nghe có quen không?", null, "Mở đầu bằng câu hỏi: ai từng nghe những câu này trong tuần qua? Mời 2–3 học viên kể một sự cố 'quen mặt' ở công đoạn mình. Dẫn dắt: vấn đề không phải mình làm RCA kém, mà là sự cố lặp lại cần cách làm có hệ thống hơn – đó là DMAIC.");
  bubble(s, 0.6, 1.5, 7.4, 1.35, "Lại out density nữa rồi… chắc ca đêm chỉnh N2 sai.", "— leadman sấy lạnh, sau một lần chuyển đổi PO");
  bubble(s, 0.6, 3.05, 7.4, 1.35, "Đã làm RCA, đã đào tạo lại, vậy mà tháng sau lỗi vẫn quay lại.", "— kỹ sư QA");
  bubble(s, 0.6, 4.6, 7.4, 1.35, "Có kết quả QC thì hàng đã sấy xong 4 tiếng rồi.", "— vận hành tạo bọt");
  const st = [["74", "hồ sơ RCA trong 12 tháng", T.accent1], ["2/3", "là sự cố chất lượng", T.accent2], ["3+", "nhóm lỗi lặp lại cùng một nguyên nhân", T.accent6]];
  st.forEach((x, i) => {
    s.addText(x[0], { x: 8.6, y: 1.45 + i * 1.55, w: 4.1, h: 0.9, fontSize: 46, bold: true, color: x[2], fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
    s.addText(x[1], { x: 8.6, y: 2.3 + i * 1.55, w: 4.1, h: 0.45, fontSize: 15, color: T.dk2, isTextBox: true, margin: 0 });
  });
  s.addText("DMAIC giúp trả lời: vì sao lỗi cứ quay lại – và chặn nó dứt điểm.", { x: 0.6, y: 6.2, w: 12.1, h: 0.5, fontSize: 18, bold: true, color: T.accent1, isTextBox: true, margin: 0 });
}
{
  const s = content("Sự cố nào hay quay lại nhất?", null, "Tổng hợp 49 hồ sơ RCA chất lượng trong 12 tháng, gom theo dạng lỗi. Hỏi lớp: nhóm nào xảy ra ở công đoạn của anh chị? Density, ẩm/2 màu sau sự cố sấy và vi sinh dịch đặc đều lặp lại với cùng nguyên nhân gốc – ứng viên tốt cho dự án DMAIC.");
  const labels = ["Bao bì, nhãn, kho", "Density thành phẩm", "Ẩm, vón, 2 màu (sấy)", "Nhiễm chéo khi chuyển đổi", "Màu, hương, acidity", "Vi sinh", "Vật thể lạ", "Thiết bị khác"];
  const vals = [10, 8, 8, 6, 6, 5, 4, 2];
  s.addChart(pres.charts.BAR, [{ name: "Số RCA chất lượng", labels, values: vals }], Object.assign({}, AXIS, {
    x: 0.6, y: 1.45, w: 7.8, h: 5.3, barDir: "bar", chartColors: [T.accent1], barGapWidthPct: 45,
    catAxisOrientation: "maxMin", showValue: true, dataLabelPosition: "outEnd", dataLabelColor: T.dk2, dataLabelFontSize: 12, dataLabelFontFace: "+mn-lt",
    showTitle: true, title: "RCA chất lượng theo dạng lỗi (49 hồ sơ, 12 tháng)", showLegend: false,
    valGridLine: { color: "E5DDD8", size: 0.5 }, catGridLine: { style: "none" }, valAxisMinVal: 0,
  }));
  card(s, 8.8, 1.45, 3.9, 5.3, "Cùng nhau nghĩ", [
    "Nhóm nào xảy ra ở công đoạn của anh chị?",
    "Lỗi nào đã làm RCA mà vẫn quay lại?",
    "Nếu chặn được 1 nhóm, ca của mình đỡ được bao nhiêu việc?",
  ], T.accent1, { bodySize: 16 });
}
{
  const s = content("Sau 2 ngày, anh chị sẽ…", null, "Nhắc an toàn khi xuống xưởng: bảo hộ, GMP, không mang vật dụng rời (đèn pin, bút…) vào khu có sản phẩm hở, cẩn thận nước nóng/hơi ở trích ly, mặc ấm và đi theo cặp trong phòng lạnh. Nội quy: đúng giờ, điện thoại im lặng, nói bằng dữ liệu.");
  const items = [
    ["Hiểu", "DMAIC khác gì một RCA nhanh", T.accent1],
    ["Dùng được", "Is/Is not, Pareto, xương cá, 5 Why, 5W2H, OPL", T.accent2],
    ["Dẫn dắt", "Một dự án thật trên chính công đoạn mình", T.accent3],
    ["Giữ được", "Chuẩn hóa để lỗi không quay lại", T.accent5],
  ];
  items.forEach((it, i) => card(s, 0.6 + i * 3.05, 1.5, 2.85, 1.9, it[0], it[1], it[2], { headSize: 20, bodySize: 15 }));
  const rows = [
    HDR(["", "Sáng", "Chiều"]),
    [{ text: "Ngày 1", options: { bold: true } }, "Sự cố của nhà máy · DMAIC là gì · DEFINE", "MEASURE · thực hành Task 1–7"],
    [{ text: "Ngày 2", options: { bold: true } }, "ANALYSE · xuống xưởng khu tạo bọt / sấy lạnh", "IMPROVE · CONTROL · trình bày nhóm"],
  ];
  table(s, rows, { colW: [1.6, 5.25, 5.25], y: 3.8, fontSize: 15, rowH: 0.65 });
  s.addText("An toàn khi xuống xưởng: bảo hộ & GMP · không mang đồ rời vào khu sản phẩm hở · đi theo cặp trong phòng lạnh", { x: 0.6, y: 6.05, w: 12.1, h: 0.5, fontSize: 14, italic: true, color: T.accent6, isTextBox: true, margin: 0 });
}

// =====================================================================
// 1. DMAIC LÀ GÌ
// =====================================================================
section("1. DMAIC là gì");
{
  const s = content("DMAIC = 5 câu hỏi đơn giản", null, "Đừng nhớ tên tiếng Anh, hãy nhớ 5 câu hỏi. RCA nhanh xử lý 1 sự cố; DMAIC nhìn dữ liệu nhiều tháng để tìm nguyên nhân chung của các sự cố lặp lại. Nếu Improve chưa đạt, quay lại Measure/Analyse – đó là bình thường.");
  const steps = [
    ["D", "Vấn đề là gì, lớn cỡ nào?", ["Is/Is not", "Biểu đồ thời gian", "Charter"]],
    ["M", "Xảy ra ở đâu, khi nào nhiều nhất?", ["Check-sheet", "Pareto", "Lưu đồ"]],
    ["A", "Tại sao? Có bằng chứng chưa?", ["Gemba", "Xương cá", "5 Why"]],
    ["I", "Làm gì để hết lỗi?", ["Ma trận ưu tiên", "5W2H", "Trước/sau"]],
    ["C", "Làm sao giữ được?", ["SOP", "OPL", "Poka-yoke"]],
  ];
  steps.forEach((st, i) => {
    const p = PH[st[0]];
    const x = 0.6 + i * 2.47;
    s.addShape(pres.shapes.CHEVRON, { x, y: 1.55, w: 2.4, h: 1.0, fill: { color: p.color }, line: { color: p.color } });
    s.addText(`${p.name}`, { x: x + 0.35, y: 1.55, w: 1.75, h: 1.0, align: "center", valign: "middle", fontSize: 15, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.05, y: 2.8, w: 2.25, h: 3.0, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
    s.addText(st[1], { x: x + 0.2, y: 2.95, w: 1.95, h: 1.3, fontSize: 18, bold: true, color: p.color, valign: "top", isTextBox: true, margin: 0 });
    s.addText(st[2].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < 2 } })), { x: x + 0.2, y: 4.35, w: 1.95, h: 1.3, fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
  s.addText("Chưa đạt ở Improve? Quay lại Measure/Analyse – đó là bình thường.", { x: 0.6, y: 6.1, w: 12.1, h: 0.45, fontSize: 15, italic: true, color: T.accent6, isTextBox: true, margin: 0 });
}
{
  const s = content("Không phải chuyện gì cũng cần DMAIC", null, "Nguyên nhân rõ thì sửa ngay. Lặp lại, nguyên nhân chưa rõ, trong 1 công đoạn: DMAIC White Belt. Nhiều nguồn, nhiều công đoạn: Yellow/Green Belt. Lộ trình Belt (tham khảo): WB 2 ngày + 1 dự án; YB +3 ngày; GB +5–8 ngày, có lợi ích tài chính.");
  const lv = [
    ["Sửa ngay / Kaizen", "Nguyên nhân rõ. VD: đèn pin cầm tay rơi vào máy nghiền → đổi sang đèn đội đầu", T.accent2],
    ["DMAIC White Belt", "Lặp lại, trong 1 công đoạn. VD: out density sau chuyển đổi PO ở khu tạo bọt", T.accent1],
    ["DMAIC Yellow Belt", "Nhiều nguyên nhân, cả dây chuyền. VD: ẩm, vón, 2 màu sau sự cố hệ sấy", T.accent4],
    ["Green / Black Belt", "Nhiều nguồn, nhiều biến. VD: vi sinh dịch đặc (cặn, gasket, đoạn ống chết)", T.accent5],
  ];
  lv.forEach((l, i) => {
    const w = 4.2 + i * 1.5;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 1.6 + i * 1.2, w, h: 1.0, fill: { color: l[2] }, line: { color: l[2] } });
    s.addText(l[0], { x: 0.8, y: 1.6 + i * 1.2, w: 3.9, h: 1.0, fontSize: 16, bold: true, color: "FFFFFF", valign: "middle", isTextBox: true, margin: 0 });
    s.addText(l[1], { x: 0.6 + w + 0.25, y: 1.6 + i * 1.2, w: 12.1 - w - 0.25, h: 1.0, fontSize: 14, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
  });
  s.addText("Nguyên nhân càng phức tạp → bậc càng cao", { x: 0.6, y: 6.45, w: 8, h: 0.4, fontSize: 14, italic: true, color: T.dk2, isTextBox: true, margin: 0 });
}
{
  const s = content("Ai làm gì trong dự án?", null, "Sponsor thường là trưởng bộ phận sản xuất/QA. Process owner (VD phụ trách sấy lạnh) nhận bàn giao ở Control. Tài chính xác nhận lợi ích khi có tiết kiệm. Nhóm WB 4–6 người, đủ góc nhìn: vận hành, bảo trì, QC, kế hoạch.");
  const roles = [
    ["Sponsor", "Chọn đề tài, cấp người và thời gian, gỡ vướng giữa các bộ phận, duyệt Toll gate", T.accent1],
    ["Trưởng nhóm", "Dẫn nhóm đi đủ 5 bước, giữ lịch họp, báo cáo tiến độ", T.accent3],
    ["Thành viên", "Người làm thật: vận hành, leadman, bảo trì, QC, kế hoạch", T.accent4],
    ["Coach FI", "Hỏi đúng câu, kiểm tra chất lượng từng bước – không làm thay", T.accent5],
  ];
  roles.forEach((r, i) => card(s, 0.6 + i * 3.05, 1.55, 2.85, 2.5, r[0], r[1], r[2], { headSize: 20, bodySize: 16 }));
  s.addText([
    { text: "Thêm: ", options: { bold: true, color: T.dk1 } },
    { text: "Chủ quy trình nhận bàn giao và giữ tiêu chuẩn sau dự án · Tài chính xác nhận lợi ích." },
  ], { x: 0.6, y: 4.35, w: 12.1, h: 0.5, fontSize: 15, color: T.dk2, isTextBox: true, margin: 0 });
}
{
  const s = content("5 thói quen của các nhà máy giải quyết sự cố giỏi", null,
    "Tổng hợp từ các nguồn cập nhật 2024–2026 (xem slide Tài liệu tham khảo):\n" +
    "1) Gemba/Toyota Kata: xem quy trình thật trước khi đặt mục tiêu; dữ kiện thay ý kiến.\n" +
    "2) Human & Organizational Performance (HOP): 'lỗi do vận hành' là triệu chứng; đào tạo lại chỉ là biện pháp tạm. Hỏi điều kiện nào khiến dễ làm sai.\n" +
    "3) Chuyển đổi/SMED trong ngành thực phẩm: đo từ đơn vị đạt cuối của sản phẩm cũ đến đơn vị đạt đầu của sản phẩm mới; tổn thất lúc khởi động là KPI riêng; dùng thông số chuẩn (centerline) cho từng sản phẩm.\n" +
    "4) Phân tích dữ liệu/AI: giúp tìm tương quan nhanh nhưng tương quan chưa phải nguyên nhân – kiểm chứng tại hiện trường.\n" +
    "5) Coaching Kata: quản lý hỏi 5 câu thay vì đưa đáp án, 10 phút mỗi ngày.");
  const hb = [
    ["Đi xem trước, kết luận sau", "Đứng xem một lần chuyển đổi thật trước khi đặt mục tiêu – dữ kiện thay cho phỏng đoán", T.accent3],
    ["“Lỗi do vận hành” chưa phải nguyên nhân gốc", "Hỏi tiếp: điều kiện nào khiến người giỏi cũng dễ làm sai?", T.accent6],
    ["Đo chuyển đổi từ pallet đạt cuối → pallet đạt đầu", "Hàng hỏng lúc khởi động cũng là tổn thất chuyển đổi, cần đo riêng", T.accent2],
    ["Máy tìm tương quan, người kiểm chứng", "Trend SCADA/AI chỉ ra chỗ nghi ngờ; kết luận phải có bằng chứng tại xưởng", T.accent4],
    ["Hỏi thay vì bảo", "Mỗi ngày 10 phút, quản lý hỏi 5 câu Kata thay vì đưa đáp án", T.accent5],
  ];
  hb.forEach((h, i) => {
    const y = 1.5 + i * 1.02;
    numCircle(s, 0.6, y + 0.12, i + 1, h[2], 0.62);
    s.addText(h[0], { x: 1.45, y, w: 5.2, h: 0.85, fontSize: 17, bold: true, color: T.dk1, valign: "middle", isTextBox: true, margin: 0 });
    s.addText(h[1], { x: 6.8, y, w: 5.9, h: 0.85, fontSize: 15, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
  });
  s.addText("Mỗi thói quen sẽ xuất hiện lại ở bước tương ứng trong khóa học.", { x: 0.6, y: 6.6, w: 12.1, h: 0.35, fontSize: 13, italic: true, color: "8A7B72", isTextBox: true, margin: 0 });
}

// =====================================================================
// 2. DEFINE
// =====================================================================
section("2. DEFINE");
divider("D", "Vấn đề là gì, lớn cỡ nào, muốn giảm đến đâu?", "Project charter 1 trang được Sponsor ký.",
  "Tình huống xuyên suốt: thành phẩm sấy lạnh bị out density (> 240 g/L, ngưỡng nội bộ), lặp lại nhiều lần trong năm, phần lớn sau khi chuyển đổi PO sang dịch có độ khô (TS) khác. Số liệu đã làm tròn để minh họa.");
{
  const s = content("Khoanh vùng: LÀ gì – KHÔNG PHẢI là gì", "D", "Cột 'Không phải' quan trọng không kém: lỗi KHÔNG xảy ra khi chạy ổn định cùng một PO → nghi vấn nằm ở lúc chuyển đổi. Làm bài này cùng vận hành, không làm một mình trong phòng.");
  const rows = [
    HDR(["Câu hỏi", "LÀ", "KHÔNG PHẢI"], T.accent1),
    [{ text: "Cái gì?", options: { bold: true } }, "Thành phẩm density 241–248 g/L (ngưỡng nội bộ 240)", "Không phải lỗi ẩm hay màu"],
    [{ text: "Ở đâu?", options: { bold: true } }, "QC phát hiện; phát sinh ở khu tạo bọt", "Không phải buồng sấy hay đóng gói"],
    [{ text: "Khi nào?", options: { bold: true } }, "2–6 giờ sau chuyển đổi PO sang dịch có TS khác", "Không xảy ra khi chạy ổn định cùng PO > 8 giờ"],
    [{ text: "Ai?", options: { bold: true } }, "Cả 3 ca, ca đêm nhiều hơn", "Không phụ thuộc quy cách đóng gói"],
    [{ text: "Bao nhiêu?", options: { bold: true } }, "Trung bình 6,0 tấn/tháng (≈ 20 pallet)", "Tháng tốt nhất ≈ 1,0 tấn"],
  ];
  table(s, rows, { colW: [1.9, 5.6, 4.6], y: 1.5, fontSize: 15, rowH: 0.72 });
  tip(s, "đi xem một lần chuyển đổi thật trước khi viết bảng này – điền bằng điều mình thấy, không phải điều mình nghĩ.", 6.0, 0.75);
}
{
  const s = content("Vẽ ra để thấy – rồi đặt mục tiêu", "D", "Biểu đồ thời gian: có tiêu đề, đơn vị, mốc so sánh. Đỉnh tháng 4 và 12 trùng các tháng nhiều PO ngắn. Mục tiêu = Hiện trạng – (% giảm × Khoảng cách). Mục tiêu đủ: Đối tượng + Giá trị + Thời hạn (SMART). Số liệu minh họa.");
  const months = ["T1", "T2", "T3", "T4", "T5", "T6", "T7", "T8", "T9", "T10", "T11", "T12"];
  const vals = [2.1, 4.1, 6.4, 8.3, 5.2, 7.0, 4.8, 6.5, 5.9, 7.2, 6.1, 8.4];
  s.addChart(pres.charts.LINE, [
    { name: "Out density (tấn)", labels: months, values: vals },
    { name: "Tháng tốt nhất 1,0 tấn", labels: months, values: months.map(() => 1.0) },
  ], Object.assign({}, AXIS, {
    x: 0.6, y: 1.45, w: 7.4, h: 5.2,
    chartColors: [T.accent1, T.accent3], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7,
    showTitle: true, title: "Thành phẩm out density theo tháng (tấn)",
    showLegend: true, legendPos: "b",
    valGridLine: { color: "E5DDD8", size: 0.5 }, catGridLine: { style: "none" }, valAxisMinVal: 0, valAxisLabelFormatCode: "0",
  }));
  const nums = [["6,0", "hiện trạng (tấn/tháng)", T.accent1], ["1,0", "tháng tốt nhất", T.accent3], ["3,5", "mục tiêu = 6,0 – 50% × 5,0", T.accent4]];
  nums.forEach((n, i) => {
    s.addText(n[0], { x: 8.4, y: 1.45 + i * 1.15, w: 1.6, h: 0.9, fontSize: 40, bold: true, color: n[2], fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
    s.addText(n[1], { x: 10.0, y: 1.45 + i * 1.15, w: 2.7, h: 0.9, fontSize: 15, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 8.4, y: 5.0, w: 4.3, h: 1.65, rectRadius: 0.08, fill: { color: T.dk1 }, line: { color: T.dk1 } });
  s.addText("Giảm out density từ 6,0 xuống 3,5 tấn/tháng trước 30/09", { x: 8.6, y: 5.05, w: 3.9, h: 1.0, fontSize: 16, bold: true, color: "FFFFFF", valign: "middle", isTextBox: true, margin: 0 });
  s.addText("Cái gì + Bao nhiêu + Khi nào", { x: 8.6, y: 6.05, w: 3.9, h: 0.45, fontSize: 13, italic: true, color: T.accent2, isTextBox: true, margin: 0 });
}
{
  const s = content("Project charter 1 trang – ví dụ", "D", "Charter là 'hợp đồng' giữa nhóm và Sponsor. Lợi ích dùng chi phí xử lý GIẢ ĐỊNH 10.000 đ/kg – thay bằng số thật cùng Tài chính. Nhóm họp 30 phút/tuần sau giao ca. Kế hoạch 12 tuần, Toll gate cuối mỗi bước.");
  const el = [
    ["Vấn đề", "6,0 tấn/tháng thành phẩm out density, chủ yếu sau chuyển đổi PO", T.accent1],
    ["Mục tiêu", "3,5 tấn/tháng trước 30/09", T.accent1],
    ["Phạm vi", "Trong: bồn dịch đặc → tạo bọt\nNgoài: rang, trích ly", T.accent2],
    ["Lợi ích (giả định)", "Giảm 2,5 tấn/tháng × 12 × 10.000 đ/kg ≈ 300 triệu đ/năm", T.accent3],
    ["Nhóm", "Kỹ sư quy trình (trưởng nhóm), leadman sấy, vận hành cô đặc, QC, coach FI", T.accent4],
    ["Kế hoạch", "12 tuần: D 2 · M 3 · A 3 · I 4 · C 3 (A và I chồng lấn)", T.accent5],
  ];
  el.forEach((e, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    card(s, 0.6 + col * 3.85, 1.5 + row * 1.68, 3.7, 1.55, e[0], e[1], e[2], { headSize: 16, bodySize: 14 });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 8.5, y: 1.5, w: 4.2, h: 4.9, rectRadius: 0.08, fill: { color: T.dk1 }, line: { color: T.dk1 } });
  s.addText("Toll gate Define – Sponsor hỏi", { x: 8.7, y: 1.65, w: 3.8, h: 0.5, fontSize: 17, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
  s.addText(["Có dữ liệu chứng minh vấn đề?", "Mục tiêu đủ Cái gì + Bao nhiêu + Khi nào?", "Lợi ích có cơ sở?", "Nhóm có đủ người làm thật?", "Lịch họp và mốc rõ ràng?"].map((t, i) => ({ text: t, options: { bullet: { code: "2610" }, breakLine: i < 4, paraSpaceAfter: 10 } })), { x: 8.7, y: 2.3, w: 3.8, h: 3.9, fontSize: 15, color: "F3EFEC", valign: "top", isTextBox: true, margin: 0 });
}

// =====================================================================
// 3. MEASURE
// =====================================================================
section("3. MEASURE");
divider("M", "Lỗi xảy ra ở đâu, khi nào nhiều nhất?", "1–2 phát biểu vấn đề trọng tâm.",
  "Measure: thu dữ liệu, chia nhỏ (phân tầng) theo tình huống vận hành/ca/TS, vẽ Pareto, vẽ lưu đồ, viết vấn đề trọng tâm. Mỗi vấn đề trọng tâm sẽ có một xương cá riêng.");
{
  const s = content("Ghi lại ngay khi chuyện xảy ra: check-sheet", "M", "Phiếu phải ghi được trong 1 phút giữa ca. Kế hoạch thu thập trả lời 5W1H: ghi gì (TS sau bồn melting, % valve N2, density foaming, density từng pallet), ai ghi (vận hành tạo bọt, QC xác nhận), bao lâu (6 tuần). Trước khi tin số liệu, kiểm tra thiết bị đo. Số liệu minh họa.");
  const cols = ["Ca 1", "Ca 2", "Ca 3", "Tổng"];
  const d = [["Chuyển đổi PO (đổi TS)", [9, 7, 12]], ["Khởi động PO mới", [5, 4, 6]], ["Dry mix hàng lỗi", [6, 2, 1]], ["Chạy ổn định cùng PO", [1, 2, 1]]];
  const rows = [HDR(["Pallet out density – 6 tuần", ...cols], T.accent2)];
  d.forEach((r) => {
    const sum = r[1].reduce((a, b) => a + b, 0);
    rows.push([{ text: r[0], options: { bold: true } }, ...r[1].map((v) => ({ text: String(v), options: { align: "center", fill: { color: v >= 6 ? "F6D9C4" : "FFFFFF" }, bold: v >= 6 } })), { text: String(sum), options: { align: "center", bold: true } }]);
  });
  const tot = [0, 1, 2].map((j) => d.reduce((a, r) => a + r[1][j], 0));
  rows.push([{ text: "Tổng", options: { bold: true } }, ...tot.map((v) => ({ text: String(v), options: { align: "center", bold: true } })), { text: String(tot.reduce((a, b) => a + b, 0)), options: { align: "center", bold: true } }]);
  table(s, rows, { colW: [4.5, 1.9, 1.9, 1.9, 1.9], y: 1.5, fontSize: 15, rowH: 0.55 });
  s.addText("Chuyển đổi + khởi động PO = 43/56 pallet (77%) → đây là chỗ cần nhìn kỹ", { x: 0.6, y: 4.95, w: 12.1, h: 0.5, fontSize: 18, bold: true, color: T.accent1, isTextBox: true, margin: 0 });
  realCase(s, "acidity báo “out” nhưng thật ra điện cực máy chuẩn độ đã hỏng; TS nhập tay vào SCADA sai làm thiếu hương. Kiểm tra thiết bị đo trước khi tin số liệu.", 5.75, 0.95);
}
{
  const s = content("Pareto: dồn sức vào vài nhóm lớn nhất", "M", "Nguyên tắc 80/20. Sắp giảm dần, có đường tích lũy %. Dùng đơn vị tổn thất (tấn, tiền) chứ không chỉ số lần. Số liệu làm tròn từ hồ sơ RCA density 6 tháng.");
  const labels = ["Chuyển đổi PO / đổi TS", "Khởi động PO mới", "Dry mix hàng lỗi", "Gián đoạn đo foaming", "Sự cố thiết bị", "Khác"];
  const vals = [19.5, 8.0, 5.0, 1.6, 1.2, 0.7];
  const total = vals.reduce((a, b) => a + b, 0);
  let acc = 0; const cum = vals.map((v) => Math.round(((acc += v) / total) * 100));
  s.addChart([
    { type: pres.charts.BAR, data: [{ name: "Tấn out density (6 tháng)", labels, values: vals }], options: { chartColors: [T.accent2], barGapWidthPct: 40, showValue: true, dataLabelPosition: "outEnd", dataLabelColor: T.dk2, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "0.0" } },
    { type: pres.charts.LINE, data: [{ name: "Tích lũy %", labels, values: cum }], options: { chartColors: [T.accent1], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7, secondaryValAxis: true, secondaryCatAxis: true, showValue: true, dataLabelPosition: "t", dataLabelColor: T.accent1, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "0\"%\"" } },
  ], {
    x: 0.6, y: 1.45, w: 8.4, h: 5.25, barDir: "col",
    showTitle: true, title: "Out density theo tình huống vận hành (6 tháng)", titleFontSize: 14, titleColor: T.dk1, titleFontFace: "+mn-lt",
    showLegend: true, legendPos: "b", legendFontSize: 12, legendFontFace: "+mn-lt",
    valAxes: [
      { showValAxisTitle: false, valAxisMinVal: 0, valAxisLabelColor: "6B5D55", valAxisLabelFontSize: 11, valAxisLabelFontFace: "+mn-lt", valGridLine: { color: "E5DDD8", size: 0.5 } },
      { showValAxisTitle: false, valAxisMinVal: 0, valAxisMaxVal: 100, valAxisLabelColor: "6B5D55", valAxisLabelFontSize: 11, valAxisLabelFontFace: "+mn-lt", valGridLine: { style: "none" } },
    ],
    catAxes: [{ catAxisLabelColor: "6B5D55", catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt" }, { catAxisHidden: true }],
  });
  card(s, 9.3, 1.45, 3.4, 5.25, "Đọc nhanh", [
    "2 cột đầu = 76% tổn thất",
    "Dry mix hàng lỗi: xử lý song song bằng quy tắc dry mix",
    "Chia nhỏ tiếp cột 1 theo mức thay đổi TS",
  ], T.accent2, { bodySize: 16 });
}
{
  const s = content("Lưu đồ: lỗi sinh ra ở bước nào?", "M", "Vẽ tổng quát trước, chi tiết hóa bước trọng tâm sau. Độ trễ: từ tạo bọt đến khi có kết quả density thành phẩm mất 4–5 giờ, nên lỗi bị phát hiện muộn. Best practice về chuyển đổi (SMED trong ngành thực phẩm): tính thời gian chuyển đổi đến khi ra hàng đạt đầu tiên, không chỉ đến khi máy chạy lại; tổn thất lúc khởi động nằm ở chất lượng nên SMED đơn thuần không giải quyết được.");
  const steps = ["Rang & trích ly", "Ly tâm & cô đặc", "Bồn dịch đặc", "Tạo bọt (bơm N2)", "Cấp đông & nghiền", "Sấy thăng hoa", "QC: density, ẩm, màu", "Đóng gói"];
  const w = 1.3, gap = 0.243;
  steps.forEach((t, i) => {
    const x = 0.6 + i * (w + gap), y = 1.7;
    const isCheck = i === 6, isFocus = i === 2 || i === 3;
    s.addShape(isCheck ? pres.shapes.DIAMOND : pres.shapes.ROUNDED_RECTANGLE, Object.assign({ x, y, w, h: 1.4, fill: { color: isFocus ? T.accent1 : isCheck ? T.accent3 : T.lt2 }, line: { color: isFocus ? T.accent1 : isCheck ? T.accent3 : "D6CCC5" } }, isCheck ? {} : { rectRadius: 0.08 }));
    s.addText(t, { x: x + (isCheck ? 0.2 : 0.08), y, w: w - (isCheck ? 0.4 : 0.16), h: 1.4, align: "center", valign: "middle", fontSize: isCheck ? 11 : 13, bold: true, color: isFocus || isCheck ? "FFFFFF" : T.dk1, isTextBox: true, margin: 0 });
    if (i < steps.length - 1) s.addShape(pres.shapes.LINE, { x: x + w, y: y + 0.7, w: gap, h: 0, line: { color: T.dk2, width: 1.5, endArrowType: "triangle" } });
  });
  const xr = 0.6 + 6 * (w + gap) + w / 2;
  s.addShape(pres.shapes.LINE, { x: xr, y: 3.1, w: 0, h: 0.5, line: { color: T.accent6, width: 1.5, endArrowType: "triangle" } });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: xr - 1.1, y: 3.6, w: 2.2, h: 0.65, rectRadius: 0.08, fill: { color: "F6D9C4" }, line: { color: T.accent6 } });
  s.addText("Giữ hàng / dry mix", { x: xr - 1.1, y: 3.6, w: 2.2, h: 0.65, align: "center", valign: "middle", fontSize: 13, bold: true, color: T.accent6, isTextBox: true, margin: 0 });
  s.addShape(pres.shapes.LINE, { x: 0.6 + 3 * (w + gap) + w / 2, y: 3.35, w: xr - (0.6 + 3 * (w + gap) + w / 2), h: 0, line: { color: "8A7B72", width: 1, dashType: "dash" } });
  s.addText("trễ 4–5 giờ mới biết kết quả", { x: 0.6 + 3 * (w + gap) + 0.9, y: 3.4, w: 3.2, h: 0.4, fontSize: 13, italic: true, color: "8A7B72", isTextBox: true, margin: 0 });
  card(s, 0.6, 4.5, 6.6, 1.3, "Bước trọng tâm (màu nâu)", "Khi chuyển đổi: xả bồn melting → nhận dịch mới → đo TS → đặt N2 → đo density foaming", T.accent1, { bodySize: 14 });
  tip(s, "tính chuyển đổi từ pallet đạt cuối của PO cũ đến pallet đạt đầu của PO mới – hàng hỏng lúc khởi động cũng là tổn thất chuyển đổi.", 6.0, 0.75);
}
{
  const s = content("Viết vấn đề trọng tâm trong 1 câu", "M", "Cấu trúc: Cái gì + Bao nhiêu + Kiểu nào + Khi nào + Ở đâu + Ai. Mỗi vấn đề trọng tâm = 1 xương cá. Vấn đề trọng tâm #2 có thể là dry mix hàng lỗi tỷ lệ cao.");
  const parts = [["Cái gì", "Thành phẩm out density"], ["Bao nhiêu", "≈ 3,3 tấn/tháng (54% tổng)"], ["Kiểu nào", "241–248 g/L"], ["Khi nào", "2–6 giờ đầu sau chuyển đổi sang dịch TS khác"], ["Ở đâu", "Khu tạo bọt, dây chuyền sấy lạnh"], ["Ai", "Cả 3 ca, ca đêm nhiều hơn"]];
  parts.forEach((p, i) => {
    const x = 0.6 + i * 2.03;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.5, w: 1.9, h: 2.1, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
    s.addText(p[0], { x: x + 0.12, y: 1.6, w: 1.66, h: 0.45, fontSize: 16, bold: true, color: T.accent2, isTextBox: true, margin: 0 });
    s.addText(p[1], { x: x + 0.12, y: 2.1, w: 1.66, h: 1.4, fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 3.95, w: 12.1, h: 1.6, rectRadius: 0.08, fill: { color: T.dk1 }, line: { color: T.dk1 } });
  s.addText([
    { text: "Vấn đề trọng tâm #1", options: { bold: true, color: T.accent2, fontSize: 15, breakLine: true } },
    { text: "Tại khu tạo bọt, trung bình 3,3 tấn/tháng thành phẩm có density 241–248 g/L, xảy ra trong 2–6 giờ đầu sau chuyển đổi PO sang dịch có TS khác, ở cả 3 ca.", options: { color: "FFFFFF", fontSize: 18 } },
  ], { x: 0.85, y: 4.05, w: 11.6, h: 1.4, valign: "middle", isTextBox: true, margin: 0 });
  s.addText("1 vấn đề trọng tâm = 1 biểu đồ xương cá", { x: 0.6, y: 5.8, w: 12.1, h: 0.4, fontSize: 15, italic: true, color: T.accent1, isTextBox: true, margin: 0 });
}

// =====================================================================
// 4. ANALYSE
// =====================================================================
section("4. ANALYSE");
divider("A", "Tại sao lỗi xảy ra – và bằng chứng ở đâu?", "Nguyên nhân gốc đã được kiểm chứng tại xưởng.",
  "Analyse: xuống xưởng, khôi phục điều kiện cơ bản, rồi mới xương cá, 5 Why và kiểm chứng. Analyse và Improve thường lặp lại vài vòng.");
{
  const s = content("Xuống xưởng trước, đưa máy về chuẩn trước", "A", "Nhiều sự cố biến mất chỉ bằng việc đưa thiết bị về điều kiện cơ bản. Ví dụ từ hồ sơ RCA: nước vệ sinh lọt vào hộp số hệ vận chuyển khay; nắp đường hồi bụi bồn melting không kín (vi sinh); không xả air buồng bơm gia nhiệt sau emergency cooling (ẩm, 2 màu). Với dự án density: hiệu chuẩn cân và ống đong, kiểm tra van N2, áp N2 cấp ≥ 5 bar, cánh khuấy bồn dịch đặc – đo lại KPI rồi mới phân tích phần còn lại.");
  card(s, 0.6, 1.5, 5.9, 3.2, "Go & See – nhìn gì?", [
    "Đứng xem trọn một lần chuyển đổi PO",
    "Đọc trend TS, valve N2, density foaming trên SCADA",
    "Cầm mẫu đạt và không đạt so sánh",
    "Hỏi cả 3 ca: “Anh chị chỉnh N2 dựa vào đâu?”",
  ], T.accent3, { bodySize: 16 });
  card(s, 6.8, 1.5, 5.9, 3.2, "Điều kiện cơ bản – ví dụ ở nhà máy", [
    "Làm sạch: lọc hệ phun dầu hương, airlock",
    "Kiểm tra: gasket bộ trao đổi nhiệt",
    "Bảo vệ: không để nước vệ sinh lọt vào hộp số, tủ điện",
    "Làm kín: nắp đường hồi bụi bồn melting",
    "Đúng thông số: xả air sau emergency cooling; áp N2 ≥ 5 bar",
  ], T.accent1, { bodySize: 16 });
  realCase(s, "một đèn pin cầm tay rơi vào máy nghiền khi xử lý nghẹt sàng rung trong phòng lạnh. Xuống xưởng mới thấy thiếu dụng cụ phù hợp (đèn đội đầu) và thiếu hướng dẫn xử lý sự cố.", 4.95, 0.9);
}
{
  const s = content("Xương cá: gom mọi khả năng vào 6 nhánh", "A", "Brainstorming: mỗi người viết giấy note, không phê bình, số lượng trước – chất lượng sau, rồi xếp vào 6M. Tránh câu 'giết ý tưởng': 'Thử rồi', 'Máy này vốn vậy', 'Lỗi bộ phận khác'. Nguyên nhân (★) được chọn để kiểm chứng và hỏi 5 Why.");
  s.addShape(pres.shapes.LINE, { x: 0.8, y: 4.0, w: 9.2, h: 0, line: { color: T.dk1, width: 3, endArrowType: "triangle" } });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 10.1, y: 3.2, w: 2.6, h: 1.6, rectRadius: 0.08, fill: { color: T.accent3 }, line: { color: T.accent3 } });
  s.addText("Out density 2–6 giờ sau chuyển đổi PO", { x: 10.2, y: 3.2, w: 2.4, h: 1.6, align: "center", valign: "middle", fontSize: 14, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
  const top = [
    ["Con người", ["Chỉnh N2 theo kinh nghiệm ★", "Người đo foaming bị điều đi việc khác"]],
    ["Máy móc", ["Cánh khuấy bồn dịch đặc không chỉnh tốc độ", "Lệch belt / cảm biến"]],
    ["Phương pháp", ["Chưa có bảng density foaming theo TS ★", "Không đo TS khi chuyển đổi ★"]],
  ];
  const bot = [
    ["Nguyên vật liệu", ["TS dịch đặc thay đổi 46–49%", "Dry mix hàng lỗi tỷ lệ cao"]],
    ["Đo lường", ["Kết quả thành phẩm trễ 4–5 giờ", "TS nhập tay vào SCADA"]],
    ["Môi trường", ["Dịch nhiều bọt khí", "Áp N2 giảm khi máy nén sự cố"]],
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
  const s = content("5 Why: hỏi “tại sao” đến khi chạm vào hệ thống", "A", "Kiểm chứng từng tầng trước khi hỏi tiếp: CÓ → hỏi tiếp, KHÔNG → dừng nhánh. Dừng khi chạm tới thứ mình sửa được trong hệ thống (tiêu chuẩn, thiết bị, thông tin) – không dừng ở 'vận hành chưa cẩn thận'. Kiểm tra ngược bằng 'vì vậy'.");
  const rows = [
    HDR(["Tại sao 1", "Tại sao 2", "Tại sao 3", "Tại sao 4", "Tại sao 5", "Hành động"], T.accent3),
    ["Density foaming cao hơn chuẩn sau chuyển đổi [CÓ]", "N2 giữ setpoint của PO trước [CÓ]", "Vận hành không biết TS đã giảm 49% → 46,5% [CÓ]", "Không đo TS sau bồn melting khi chuyển đổi [CÓ]", "SOP chưa có bước đo TS; chưa có bảng N2 theo TS [CÓ]", { text: "Thêm bước đo TS vào SOP + bảng density foaming theo TS", options: { bold: true, color: T.accent3 } }],
    ["Dry mix hàng lỗi 30% [CÓ]", "Không có quy định tỷ lệ theo loại lỗi [CÓ]", "Chưa có ma trận dry mix và QA xác nhận [CÓ]", "—", "—", { text: "Ma trận dry mix + QA ký trước khi mix", options: { bold: true, color: T.accent3 } }],
    ["Cân density sai [KHÔNG]", { text: "Dừng – 2 cân kiểm tra chéo đều đạt", options: { italic: true, color: "8A7B72" } }, "", "", "", ""],
  ];
  table(s, rows, { colW: [2.05, 2.0, 2.0, 1.95, 2.0, 2.1], y: 1.5, fontSize: 13, rowH: [0.5, 1.5, 1.1, 0.65] });
  s.addText("Đọc ngược: thiếu tiêu chuẩn → không đo TS → không biết TS đổi → giữ N2 cũ → density cao", { x: 0.6, y: 5.55, w: 12.1, h: 0.5, fontSize: 15, italic: true, color: T.accent1, isTextBox: true, margin: 0 });
}
{
  const s = content("“Lỗi do vận hành” chưa phải nguyên nhân gốc", "A", "Best practice HOP (Human & Organizational Performance): lỗi con người là triệu chứng của điều kiện làm việc; đào tạo lại chỉ là biện pháp tạm thời. Câu hỏi đúng không phải 'ai sai' mà là 'điều gì khiến người giỏi cũng dễ sai'. Ví dụ thật: lỗi ẩm/2 màu sau emergency cooling lặp lại 3 lần trong năm dù đã sửa SOP và đào tạo lại; chỉ khi thêm pop-up nhắc xả air trên SCADA mới chặn được.");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 1.5, w: 5.9, h: 2.5, rectRadius: 0.08, fill: { color: "F6E3DD" }, line: { color: "F6E3DD" } });
  s.addText([
    { text: "Cách cũ", options: { bold: true, color: T.accent6, fontSize: 18, breakLine: true } },
    { text: "Nguyên nhân: vận hành quên xả air sau emergency cooling", options: { breakLine: true } },
    { text: "Hành động: nhắc nhở, đào tạo lại", options: { breakLine: true } },
    { text: "Kết quả: lỗi quay lại 3 lần trong năm", options: { bold: true, color: T.accent6 } },
  ], { x: 0.85, y: 1.6, w: 5.4, h: 2.3, fontSize: 16, color: T.dk2, valign: "top", paraSpaceAfter: 8, isTextBox: true, margin: 0 });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.8, y: 1.5, w: 5.9, h: 2.5, rectRadius: 0.08, fill: { color: "E3EFEC" }, line: { color: "E3EFEC" } });
  s.addText([
    { text: "Cách mới", options: { bold: true, color: T.accent3, fontSize: 18, breakLine: true } },
    { text: "Hỏi: vì sao người làm đúng nhiều năm vẫn quên?", options: { breakLine: true } },
    { text: "→ sự cố hiếm gặp, không có gì nhắc trên màn hình, ca đêm ít người", options: { breakLine: true } },
    { text: "Hành động: pop-up nhắc xả air trên SCADA → hết lặp lại", options: { bold: true, color: T.accent3 } },
  ], { x: 7.05, y: 1.6, w: 5.4, h: 2.3, fontSize: 16, color: T.dk2, valign: "top", paraSpaceAfter: 8, isTextBox: true, margin: 0 });
  s.addText("4 câu hỏi khi thấy “lỗi do người”", { x: 0.6, y: 4.3, w: 12.1, h: 0.45, fontSize: 17, bold: true, color: T.dk1, isTextBox: true, margin: 0 });
  const q = ["Thao tác có dễ nhầm, dễ quên không?", "Có áp lực thời gian, thiếu người không?", "Thông tin có sẵn đúng lúc cần không?", "Người làm có hiểu “tại sao” phải làm vậy?"];
  q.forEach((t, i) => {
    const x = 0.6 + i * 3.05;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 4.85, w: 2.85, h: 1.15, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
    s.addText(t, { x: x + 0.15, y: 4.85, w: 2.55, h: 1.15, fontSize: 14, color: T.dk1, valign: "middle", isTextBox: true, margin: 0 });
  });
}
{
  const s = content("Có bằng chứng chưa? Kiểm chứng nguyên nhân", "A", "Không kết luận bằng ý kiến. Mỗi nguyên nhân cần một bằng chứng: trend SCADA, đo lại, thử nghiệm. Công cụ phân tích dữ liệu/AI giúp lọc nhanh những biến có tương quan, nhưng tương quan chưa phải nguyên nhân – phải xác nhận tại xưởng. Số liệu minh họa.");
  const rows = [
    HDR(["Nghi ngờ", "Kiểm chứng thế nào?", "Thấy gì?", "Kết luận"], T.accent3),
    ["N2 không chỉnh theo TS mới", "Đối chiếu trend TS, % valve N2, density của 10 lần chuyển đổi", "8/10 lần TS đổi ≥ 1,5% đều out; 2 lần TS gần như không đổi đều đạt", { text: "Đúng", options: { bold: true, color: T.accent3 } }],
    ["Dry mix hàng lỗi tỷ lệ cao", "So tỷ lệ dry mix với density pallet", "≥ 20% → density tăng 6–10 g/L", { text: "Đúng", options: { bold: true, color: T.accent3 } }],
    ["Cân đo density sai", "Kiểm tra chéo 2 cân + mẫu chuẩn", "Lệch ≤ 1 g/L", { text: "Loại", options: { bold: true, color: T.accent6 } }],
    ["Áp N2 cấp thấp", "Trend áp N2 trong các ca out", "≥ 5 bar 95% thời gian", { text: "Loại", options: { bold: true, color: T.accent6 } }],
  ];
  table(s, rows, { colW: [2.9, 3.9, 3.9, 1.4], y: 1.5, fontSize: 14, rowH: 0.8 });
  tip(s, "trend SCADA hay công cụ AI giúp tìm chỗ nghi ngờ rất nhanh – nhưng tương quan chưa phải nguyên nhân. Kết luận khi đã thấy tận mắt tại xưởng.", 5.85, 0.85);
}

// =====================================================================
// 5. IMPROVE
// =====================================================================
section("5. IMPROVE");
divider("I", "Làm gì để hết lỗi – và có hết thật không?", "Giải pháp đã làm xong, có số liệu trước/sau chứng minh.",
  "Improve: đề xuất giải pháp cho từng nguyên nhân gốc, ưu tiên bằng ma trận Tác động × Nỗ lực, lập kế hoạch 5W2H, làm và đo lại.");
{
  const s = content("Làm gì trước? Ma trận Tác động × Nỗ lực", "I", "Tác động = giải quyết được bao nhiêu vấn đề. Nỗ lực = thời gian, tiền, công. Các giải pháp lấy từ hành động thực tế trong hồ sơ RCA.");
  const X = 1.3, Y = 1.5, W = 6.4, H = 4.8;
  const q = [
    [X, Y, "Làm ngay!", T.accent3, ["A1 Đo TS sau bồn melting khi chuyển đổi", "A2 Bảng density foaming theo TS", "A3 Ma trận dry mix hàng lỗi"]],
    [X + W / 2, Y, "Lên kế hoạch, chia nhỏ", T.accent4, ["A4 Biến tần + timer cánh khuấy bồn dịch đặc", "A5 Cảnh báo density foaming trên SCADA"]],
    [X, Y + H / 2, "Làm khi rảnh tay", T.accent2, ["A6 Vận hành tự đo foaming khi thiếu người lấy mẫu"]],
    [X + W / 2, Y + H / 2, "Bỏ qua", "8A7B72", ["A7 Đo thành phẩm mỗi 30 phút (tốn công, vẫn biết muộn)"]],
  ];
  q.forEach((c) => {
    s.addShape(pres.shapes.RECTANGLE, { x: c[0], y: c[1], w: W / 2, h: H / 2, fill: { color: c[3] }, line: { color: "FFFFFF", width: 2 } });
    s.addText(c[2], { x: c[0] + 0.15, y: c[1] + 0.1, w: W / 2 - 0.3, h: 0.45, fontSize: 16, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
    s.addText(c[4].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < c[4].length - 1, paraSpaceAfter: 4 } })), { x: c[0] + 0.15, y: c[1] + 0.6, w: W / 2 - 0.3, h: H / 2 - 0.75, fontSize: 14, color: "FFFFFF", valign: "top", isTextBox: true, margin: 0 });
  });
  s.addText("Tác động", { x: 0.35, y: Y, w: 0.8, h: H, fontSize: 14, bold: true, color: T.dk1, align: "center", valign: "middle", vert: "vert270", isTextBox: true, margin: 0 });
  s.addText("Cao", { x: 0.6, y: Y + 0.1, w: 0.65, h: 0.4, fontSize: 12, color: T.dk2, align: "right", isTextBox: true, margin: 0 });
  s.addText("Thấp", { x: 0.6, y: Y + H - 0.5, w: 0.65, h: 0.4, fontSize: 12, color: T.dk2, align: "right", isTextBox: true, margin: 0 });
  s.addText("Thấp            Nỗ lực            Cao", { x: X, y: Y + H + 0.08, w: W, h: 0.4, fontSize: 14, bold: true, color: T.dk1, align: "center", isTextBox: true, margin: 0 });
  card(s, 8.1, 1.5, 4.6, 4.8, "Mẹo khi chọn", [
    "Ưu tiên giải pháp chặn lỗi bằng hệ thống, không chỉ dựa vào trí nhớ",
    "Thử nhỏ trước (1 ca, vài lần chuyển đổi) rồi mới làm cả dây chuyền",
    "Ghi ngày và người quyết định trên ma trận",
  ], T.accent4, { bodySize: 16 });
}
{
  const s = content("Kế hoạch hành động 5W2H", "I", "Mỗi việc có 1 người chịu trách nhiệm và 1 hạn chót. Cập nhật trạng thái trong buổi họp nhóm hằng tuần; báo cho các ca và bộ phận liên quan.");
  const rows = [
    HDR(["Làm gì", "Vì sao", "Ai", "Ở đâu", "Khi nào", "Làm thế nào", "Chi phí", "Trạng thái"], T.accent4),
    ["A1 Đo TS sau bồn melting khi chuyển đổi", "Không biết TS đổi", "Kỹ sư quy trình", "Khu tạo bọt", "Tuần 7", "Thêm bước vào SOP chuyển đổi + phiếu ghi", "0 đ", { text: "Xong", options: { color: T.accent3, bold: true } }],
    ["A2 Bảng density foaming theo TS", "Thiếu thông số chuẩn", "Kỹ sư quy trình + QC", "Sấy lạnh", "Tuần 8", "Lập bảng từ dữ liệu đạt, TS 46–49%", "0 đ", { text: "Xong", options: { color: T.accent3, bold: true } }],
    ["A3 Ma trận dry mix hàng lỗi", "Dry mix tỷ lệ cao", "QA", "QA / kho", "Tuần 8", "Tỷ lệ tối đa theo loại lỗi, QA ký trước khi mix", "0 đ", { text: "Đang làm", options: { color: T.accent2, bold: true } }],
    ["A4 Biến tần cánh khuấy bồn dịch đặc", "Dịch nhiều bọt", "Bảo trì điện", "Bồn dịch đặc", "Tuần 10", "Lắp biến tần, cài timer khuấy", "Theo báo giá", { text: "Chờ hàng", options: { color: T.accent6, bold: true } }],
    ["A6 Vận hành tự đo foaming", "Thiếu người lấy mẫu", "Leadman sấy", "Khu tạo bọt", "Tuần 9", "OPL + thực hành đo mẫu", "0 đ", { text: "Kế hoạch", options: { color: T.dk2 } }],
  ];
  table(s, rows, { colW: [2.1, 1.65, 1.4, 1.15, 0.85, 2.55, 1.2, 1.2], y: 1.5, fontSize: 12, rowH: 0.8 });
}
{
  const s = content("Hết lỗi thật chưa? So sánh trước – sau", "I", "So sánh cùng KPI, cùng cách đo như ở Define. Theo dõi đủ lâu (≥ 8 tuần, đủ nhiều lần chuyển đổi). Nếu chưa đạt: không phải thất bại, đó là dữ liệu – quay lại bước phù hợp. Số liệu minh họa.");
  const labels = ["T1", "T2", "T3", "T4", "T5", "T6", "T7", "T8", "T9", "T10", "T11", "T12"];
  s.addChart(pres.charts.BAR, [
    { name: "Trước cải tiến", labels, values: [5.8, 6.4, 5.6, 6.3, 5.9, 6.0, 0, 0, 0, 0, 0, 0] },
    { name: "Sau cải tiến", labels, values: [0, 0, 0, 0, 0, 0, 4.6, 3.1, 2.3, 1.9, 2.0, 1.8] },
  ], Object.assign({}, AXIS, {
    x: 0.6, y: 1.45, w: 7.4, h: 5.2, barDir: "col", barGrouping: "stacked", barGapWidthPct: 50,
    chartColors: ["B9A79A", T.accent4],
    showTitle: true, title: "Out density (tấn/tháng): trước và sau",
    showLegend: true, legendPos: "b", showValue: false,
    valGridLine: { color: "E5DDD8", size: 0.5 }, catGridLine: { style: "none" }, valAxisMinVal: 0, valAxisMaxVal: 7, valAxisLabelFormatCode: "0",
  }));
  s.addText([
    { text: "6,0 → 2,0 tấn", options: { fontSize: 34, bold: true, color: T.accent4, fontFace: THEME.headFontFace, breakLine: true } },
    { text: "Mục tiêu 3,5 tấn → ĐẠT", options: { fontSize: 18, bold: true, color: T.accent3 } },
  ], { x: 8.4, y: 1.45, w: 4.3, h: 1.5, valign: "top", isTextBox: true, margin: 0 });
  card(s, 8.4, 3.15, 4.3, 3.5, "Chưa đạt? Hỏi lần lượt", [
    "Đã làm đủ, đúng chưa? → làm nốt",
    "Có giữ được ở mọi ca? → chuẩn hóa sớm",
    "Đúng nguyên nhân gốc? → quay lại Analyse",
    "Đúng vấn đề trọng tâm? → quay lại Measure",
  ], T.accent4, { bodySize: 15 });
}

// =====================================================================
// 6. CONTROL
// =====================================================================
section("6. CONTROL");
divider("C", "Làm sao để lỗi không quay lại khi nhóm đã giải tán?", "Tiêu chuẩn mới, mọi ca được đào tạo, chủ quy trình nhận bàn giao.",
  "Control: chuẩn hóa, đào tạo, theo dõi, xác nhận lợi ích, bàn giao, chia sẻ (Storyboard 1 trang A3 dán tại bảng hoạt động khu vực). Theo dõi 6–12 tháng.");
{
  const s = content("Thang chống tái diễn: từ yếu đến mạnh", "C", "Càng lên cao càng ít phụ thuộc vào trí nhớ con người. Nhắc nhở và đào tạo lại cần có, nhưng nếu chỉ dừng ở đó thì lỗi dễ quay lại. Ví dụ đều là tiêu chuẩn đã tạo ra từ hồ sơ RCA của nhà máy. Chọn mức cao nhất mà chi phí còn hợp lý.");
  const lad = [
    ["Nhắc nhở, họp ca", "“Nhớ chỉnh N2 khi đổi PO nhé”", "B9A79A"],
    ["Đào tạo lại", "Học lại SOP xử lý sự cố hệ sấy", T.accent2],
    ["SOP / OPL", "SOP chuyển đổi có bước đo TS; OPL chỉnh N2", T.accent1],
    ["Thông số chuẩn & quản lý trực quan", "Bảng density foaming theo TS; van lấy mẫu được đánh dấu", T.accent4],
    ["Poka-yoke: alarm, interlock", "Pop-up nhắc xả air sau emergency cooling; interlock nước cooling", T.accent3],
  ];
  lad.forEach((l, i) => {
    const w = 3.2 + i * 0.9, y = 5.5 - i * 0.98;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y, w, h: 0.85, fill: { color: l[2] }, line: { color: l[2] } });
    s.addText(l[0], { x: 0.75, y, w: w - 0.3, h: 0.85, fontSize: 15, bold: true, color: "FFFFFF", valign: "middle", isTextBox: true, margin: 0 });
    s.addText(l[1], { x: 0.6 + w + 0.25, y, w: 12.1 - w - 0.25, h: 0.85, fontSize: 14, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
  });
  s.addText("Mạnh ↑", { x: 0.6, y: 1.05, w: 2, h: 0.4, fontSize: 13, bold: true, color: T.accent3, isTextBox: true, margin: 0 });
  s.addText("Yếu – dựa vào trí nhớ", { x: 0.6, y: 6.4, w: 4, h: 0.4, fontSize: 13, italic: true, color: "8A7B72", isTextBox: true, margin: 0 });
}
{
  const s = content("Ví dụ OPL: chỉnh N2 khi chuyển đổi PO", "C", "OPL: 1 trang, 1 chủ đề, nhiều hình ít chữ, đào tạo 5–10 phút tại chỗ. Thay khung ảnh bằng ảnh màn hình SCADA và ảnh thực tế. Ghi luôn 'vì sao' – người làm hiểu lý do sẽ ít bỏ bước hơn.");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 1.5, w: 7.4, h: 5.2, rectRadius: 0.06, fill: { color: "FFFFFF" }, line: { color: T.accent5, width: 1.5 } });
  s.addText("OPL FD-CHO-001   |   Sấy lạnh – Khu tạo bọt", { x: 0.8, y: 1.6, w: 7.0, h: 0.4, fontSize: 13, bold: true, color: T.accent5, isTextBox: true, margin: 0 });
  [["ĐÚNG", "Đo TS → tra bảng → đặt N2", T.accent3], ["SAI", "Giữ N2 của PO cũ → density cao", T.accent6]].forEach((b, i) => {
    const x = 0.9 + i * 3.55;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 2.1, w: 3.3, h: 2.5, fill: { color: T.lt2 }, line: { color: b[2], width: 2 } });
    s.addText("[Ảnh màn hình SCADA / thực tế]", { x, y: 2.1, w: 3.3, h: 2.0, align: "center", valign: "middle", fontSize: 13, italic: true, color: "8A7B72", isTextBox: true, margin: 0 });
    s.addText(`${b[0]}: ${b[1]}`, { x: x + 0.1, y: 4.12, w: 3.1, h: 0.45, fontSize: 13, bold: true, color: b[2], isTextBox: true, margin: 0 });
  });
  s.addText(["Đo TS dịch ngay sau bồn melting khi nhận dịch PO mới", "Tra bảng density foaming theo TS, đặt valve N2", "Đo density foaming mỗi 30 phút trong 2 giờ đầu"].map((t, i) => ({ text: t, options: { bullet: { type: "number" }, breakLine: i < 2 } })), { x: 0.9, y: 4.75, w: 6.9, h: 1.0, fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  s.addText([{ text: "Vì sao? ", options: { bold: true, color: T.accent5 } }, { text: "TS giảm 1,5% mà giữ N2 cũ → density tăng, 4–5 giờ sau mới biết." }], { x: 0.9, y: 5.75, w: 6.9, h: 0.45, fontSize: 13, color: T.dk2, isTextBox: true, margin: 0 });
  s.addText("Người đào tạo: ………   Người được đào tạo: ………   Ngày: ………", { x: 0.9, y: 6.2, w: 6.9, h: 0.4, fontSize: 12, color: T.dk2, isTextBox: true, margin: 0 });
  card(s, 8.3, 1.5, 4.4, 5.2, "OPL tốt", ["1 trang – 1 chủ đề", "Hình nhiều hơn chữ", "So sánh ĐÚNG / SAI", "Có dòng “Vì sao?”", "Đào tạo 5–10 phút tại chỗ, có ký xác nhận", "Dán ở nơi làm việc"], T.accent5, { bodySize: 16 });
}
{
  const s = content("Bàn giao và xác nhận lợi ích", "C", "Lợi ích thực = (KPI trước – KPI sau) × chi phí xử lý – chi phí thực hiện; xác nhận cùng Tài chính. Bàn giao cho chủ quy trình kèm kế hoạch theo dõi. Kiểm tra hiệu lực đào tạo sau 2–4 tuần: quan sát chuyển đổi, đọc phiếu. Số liệu giả định.");
  const rows = [
    HDR(["Hạng mục (giả định)", "Giá trị"], T.accent5),
    ["Giảm out density: (6,0 – 2,0) × 12 tháng", "48 tấn/năm"],
    ["Chi phí xử lý giả định 10.000 đ/kg", "≈ 480 triệu đ/năm"],
    ["Chi phí thực hiện (biến tần, công)", "≈ 80 triệu đ"],
    [{ text: "Lợi ích ròng năm đầu", options: { bold: true } }, { text: "≈ 400 triệu đ", options: { bold: true, color: T.accent5 } }],
  ];
  table(s, rows, { colW: [4.6, 2.2], y: 1.5, fontSize: 14, rowH: 0.6 });
  card(s, 7.7, 1.5, 5.0, 3.2, "Kế hoạch theo dõi", [
    "KPI: tấn out density/tháng",
    "Ai: leadman sấy, báo ở họp đầu ca",
    "Ngưỡng: 2 pallet liên tiếp > 238 g/L",
    "Khi vượt: kiểm tra TS & N2 theo OPL",
  ], T.accent5, { bodySize: 15 });
  realCase(s, "một lô bị nhiễm chéo khi chuyển đổi vì một ca chưa được đào tạo phương pháp mới. Tiêu chuẩn có rồi chưa đủ – phải kiểm tra mọi ca đã làm đúng sau 2–4 tuần.", 5.0, 0.95);
}
{
  const s = content("Giữ thói quen: 10 phút mỗi ngày, 5 câu hỏi", "C", "Best practice Coaching Kata (Toyota Kata): người quản lý không đưa đáp án mà hỏi 5 câu, mỗi ngày khoảng 10 phút tại bảng KPI khu vực. Cần duy trì vài tháng thì thành thói quen. Áp dụng ngay ở họp đầu ca khu sấy lạnh.");
  const q = [
    ["Mục tiêu của mình là gì?", "≤ 3,5 tấn out density/tháng"],
    ["Hiện giờ đang ở đâu?", "Tuần này 0,4 tấn; 1 lần out sau chuyển đổi"],
    ["Điều gì đang cản trở? Đang xử lý cái nào?", "Ca 3 thiếu người đo foaming"],
    ["Bước tiếp theo là gì? Mong thấy gì?", "Leadman tự đo theo OPL → không có pallet out"],
    ["Khi nào mình xem lại kết quả?", "Họp đầu ca thứ Sáu"],
  ];
  q.forEach((r, i) => {
    const y = 1.5 + i * 0.98;
    numCircle(s, 0.6, y + 0.12, i + 1, T.accent5, 0.6);
    s.addText(r[0], { x: 1.45, y, w: 5.6, h: 0.85, fontSize: 18, bold: true, color: T.dk1, valign: "middle", isTextBox: true, margin: 0 });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 7.2, y: y + 0.05, w: 5.5, h: 0.75, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
    s.addText(r[1], { x: 7.4, y: y + 0.05, w: 5.2, h: 0.75, fontSize: 15, italic: true, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
  });
  s.addText("Người quản lý hỏi – người làm tự tìm câu trả lời.", { x: 0.6, y: 6.5, w: 12.1, h: 0.4, fontSize: 15, italic: true, color: T.accent5, isTextBox: true, margin: 0 });
}

// =====================================================================
// 7. THỰC HÀNH & TỔNG KẾT
// =====================================================================
section("7. Thực hành & tổng kết");
{
  const s = content("Bài tập: chọn một sự cố “quen mặt”", null, "Nhóm 4–5 người, chọn một sự cố lặp lại trong danh sách RCA. Gợi ý: ẩm/vón/2 màu sau sự cố sấy; vi sinh dịch đặc; nhiễm hương/nhiễm chéo khi chuyển đổi; vật thể lạ trong phòng lạnh; out màu; bao lớn rách khi bốc xếp. Mỗi task 15–30 phút, trình bày 3 phút/nhóm. Cuối khóa ghép thành Storyboard 1 trang.");
  const rows = [
    HDR(["Task", "Bước", "Làm gì", "Công cụ"]),
    ["1–3", { text: "D", options: { bold: true, color: PH.D.color } }, "Mô tả vấn đề, vẽ dữ liệu lịch sử, đặt mục tiêu", "Is/Is not, biểu đồ thời gian"],
    ["4–6", { text: "M", options: { bold: true, color: PH.M.color } }, "Phân tầng, Pareto, viết vấn đề trọng tâm", "Check-sheet, Pareto"],
    ["7–9", { text: "A", options: { bold: true, color: PH.A.color } }, "Xuống xưởng, xương cá, 5 Why, kế hoạch kiểm chứng", "Gemba, 6M, 5 Why"],
    ["10–11", { text: "I", options: { bold: true, color: PH.I.color } }, "Ưu tiên giải pháp, lập kế hoạch", "Ma trận, 5W2H"],
    ["12", { text: "C", options: { bold: true, color: PH.C.color } }, "Chọn bậc trên thang chống tái diễn, soạn 1 OPL", "Thang chống tái diễn, OPL"],
  ];
  table(s, rows, { colW: [1.2, 1.0, 5.6, 4.3], y: 1.5, fontSize: 15, rowH: 0.7 });
  s.addText("Cuối khóa: ghép kết quả thành Storyboard 1 trang A3, trình bày 3 phút/nhóm.", { x: 0.6, y: 6.0, w: 12.1, h: 0.45, fontSize: 15, italic: true, color: T.accent1, isTextBox: true, margin: 0 });
}
{
  const s = content("Kiểm tra nhanh (đầu và cuối khóa)", null, "Đáp án: 1-B; 2-C (khôi phục điều kiện cơ bản / xuống xưởng); 3-A; 4-B (hỏi điều kiện khiến dễ sai – HOP); 5-C (alarm/interlock bền hơn nhắc nhở và đào tạo lại – bài học emergency cooling).");
  const qs = [
    "1. Mục tiêu đầy đủ gồm: (A) KPI + Người phụ trách  (B) Cái gì + Bao nhiêu + Khi nào  (C) Vấn đề + Nguyên nhân",
    "2. Việc đầu tiên ở Analyse: (A) Vẽ xương cá  (B) Hỏi 5 Why  (C) Xuống xưởng, đưa máy về điều kiện cơ bản",
    "3. Trong ma trận Tác động × Nỗ lực, làm trước: (A) Cao – Thấp  (B) Cao – Cao  (C) Thấp – Thấp",
    "4. RCA kết luận “lỗi do vận hành”. Nên hỏi tiếp: (A) Ai làm sai?  (B) Điều gì khiến người làm dễ sai?  (C) Phạt thế nào?",
    "5. Lỗi thao tác lặp lại 3 lần dù đã đào tạo lại. Bền nhất: (A) Nhắc hằng ngày  (B) Đào tạo thêm  (C) Alarm / interlock",
  ];
  s.addText(qs.map((q, i) => ({ text: q, options: { breakLine: i < qs.length - 1, paraSpaceAfter: 16 } })), { x: 0.6, y: 1.5, w: 12.1, h: 5.0, fontSize: 17, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
}
{
  const s = content("Tài liệu tham khảo (best practice)", null, "Các nguồn dùng cho slide '5 thói quen', 'Lỗi do vận hành', 'Lưu đồ' và 'Giữ thói quen'. Phần lớn là bài tổng hợp và nghiên cứu điển hình; số liệu của nhà cung cấp phần mềm chưa được kiểm chứng độc lập nên không đưa vào slide.");
  const refs = [
    ["Gemba & Coaching Kata", "Mike Rother – Toyota Kata (Univ. of Michigan); NIST MEP: Toyota Kata helps create continuous improvement mindset"],
    ["Lỗi con người (HOP)", "Ease.io (2026): Human error in RCA findings; Harvard DASH: HOP trong sản xuất dược sinh học; Fabrico: The human error trap in manufacturing RCA"],
    ["Chuyển đổi trong ngành thực phẩm", "Univ. of Groningen: Eliminating production losses in changeover operations; MDPI Sustainability 14(14):8279; Penn State IE 450 ch.5"],
    ["Dữ liệu & AI trong RCA", "Databricks (2025): Manufacturing root cause analysis with causal AI; iSixSigma: AI trong DMAIC"],
    ["TPM trong ngành thực phẩm", "Food Engineering: Continuous improvement culture; Kaizen Institute: Boost OEE in food manufacturing"],
  ];
  const rows = [HDR(["Chủ đề", "Nguồn"])];
  refs.forEach((r) => rows.push([{ text: r[0], options: { bold: true } }, r[1]]));
  table(s, rows, { colW: [3.2, 8.9], y: 1.5, fontSize: 13, rowH: 0.75 });
}
{
  const s = newSlide("DARK_TITLE");
  s.addText("Bắt đầu dự án của bạn", { placeholder: "title" });
  s.addText("Trong 2 tuần: chọn một sự cố quen mặt, gặp Sponsor, viết Project charter 1 trang.\nĐi xem tận nơi – Nói bằng dữ liệu – Chặn lỗi bằng hệ thống.", { placeholder: "body" });
  ["D", "M", "A", "I", "C"].forEach((k, i) => {
    s.addShape(pres.shapes.OVAL, { x: 0.8 + i * 0.85, y: 1.2, w: 0.65, h: 0.65, fill: { color: PH[k].color }, line: { color: PH[k].color } });
    s.addText(k, { x: 0.8 + i * 0.85, y: 1.2, w: 0.65, h: 0.65, align: "center", valign: "middle", fontSize: 22, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  });
  s.addNotes("Mời mỗi học viên nói 1 điều mang về và 1 sự cố sẽ chọn làm dự án. Chứng nhận White Belt cấp sau khi dự án qua Toll gate Control.");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  try {
    const { applyTheme } = require("./apply_theme.js");
    await applyTheme(OUT, THEME);
  } catch (e) { console.warn("applyTheme skipped:", e.message); }
  console.log("Wrote", OUT);
})();
