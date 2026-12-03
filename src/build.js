// Bài giảng DMAIC White Belt – phiên bản trung lập (không nhãn hiệu)
// Bối cảnh: nhà máy sản xuất capsule cà phê (chiết rót – nén – hàn màng – đóng hộp)
// Chạy: node src/build.js  → output/DMAIC_White_Belt_Training_VN.pptx
const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");

const OUT_DIR = path.join(__dirname, "..", "output");
fs.mkdirSync(OUT_DIR, { recursive: true });
const OUT = path.join(OUT_DIR, "DMAIC_White_Belt_Training_VN.pptx");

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
const FOOT = "Đào tạo DMAIC White Belt  |  Trụ cột Cải tiến Trọng tâm (FI) – TPM";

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

function bullets(s, items, o) {
  const arr = items.map((t, i) => {
    const isObj = typeof t === "object";
    return {
      text: isObj ? t.text : t,
      options: Object.assign({ bullet: isObj && t.sub ? { indent: 18 } : true, indentLevel: isObj && t.sub ? 1 : 0, breakLine: i < items.length - 1, paraSpaceAfter: 6 }, isObj && t.bold ? { bold: true } : {}),
    };
  });
  s.addText(arr, Object.assign({ fontSize: 16, color: T.dk2, valign: "top", isTextBox: true }, o));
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

// =====================================================================
// SECTION 0 – MỞ ĐẦU
// =====================================================================
section("Mở đầu");
{
  const s = newSlide("DARK_TITLE");
  s.addText("DMAIC White Belt", { placeholder: "title" });
  s.addText("Giải quyết vấn đề có hệ thống tại dây chuyền sản xuất capsule cà phê\nTrụ cột Cải tiến Trọng tâm (Focused Improvement – FI) | TPM", { placeholder: "body" });
  ["D", "M", "A", "I", "C"].forEach((k, i) => {
    s.addShape(pres.shapes.OVAL, { x: 0.8 + i * 0.85, y: 1.2, w: 0.65, h: 0.65, fill: { color: PH[k].color }, line: { color: PH[k].color } });
    s.addText(k, { x: 0.8 + i * 0.85, y: 1.2, w: 0.65, h: 0.65, align: "center", valign: "middle", fontSize: 22, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  });
  s.addNotes("Chào mừng học viên. Giới thiệu giảng viên, mục đích khóa học: trang bị năng lực dẫn dắt một dự án DMAIC cấp White Belt tại dây chuyền của chính mình. Thời lượng đề xuất: 2 ngày (lý thuyết + thực hành tình huống + đi Gemba).");
}
{
  const s = content("Mục tiêu khóa học", null, "Nhấn mạnh: khóa học KHÔNG phải lớp thống kê. Trọng tâm là áp dụng thực tế trên dự án thật của học viên. Sau khóa học, mỗi học viên (hoặc nhóm) phải khởi động một dự án WB và trình bày tại Toll gate Define trong 2–4 tuần.");
  const items = [
    ["Hiểu", "DMAIC là gì, vai trò trong TPM/trụ cột FI và khi nào dùng cấp White Belt", T.accent1],
    ["Áp dụng", "Các công cụ cơ bản của từng bước: Is/Is not, biểu đồ thời gian, Pareto, xương cá, 5 Why, 5W2H, SOP/OPL", T.accent2],
    ["Dẫn dắt", "Một dự án WB thực tế: thành lập nhóm, lập kế hoạch, qua các Toll gate", T.accent3],
    ["Duy trì", "Chuẩn hóa kết quả, đào tạo người vận hành và nhân rộng sang dây chuyền khác", T.accent5],
  ];
  items.forEach((it, i) => {
    const x = 0.6 + i * 3.05;
    card(s, x, 1.6, 2.85, 3.4, it[0], it[1], it[2], { headSize: 22, bodySize: 16 });
  });
}
{
  const s = content("Chương trình 2 ngày", null, "Điều chỉnh thời gian theo ca sản xuất của học viên. Phiên Gemba nên thực hiện tại dây chuyền đang chạy, có trưởng ca đi cùng, tuân thủ quy định an toàn và GMP (bảo hộ, khu vực vệ sinh).");
  const rows = [
    HDR(["Thời gian", "Ngày 1", "Ngày 2"]),
    ["08:00 – 09:30", "Giới thiệu, đánh giá đầu vào, tổng quan DMAIC & vai trò", "ANALYSE: điều kiện cơ bản, brainstorming, xương cá, 5 Why"],
    ["09:45 – 12:00", "DEFINE: Is/Is not, KPI, mục tiêu, lợi ích, nhóm, Project charter", "Thực hành tình huống: Task 8–9 + Go & See tại dây chuyền"],
    ["13:00 – 15:00", "MEASURE: phân tầng, độ tin cậy dữ liệu, kế hoạch thu thập, Pareto", "IMPROVE: ma trận Tác động × Nỗ lực, kế hoạch hành động 5W2H"],
    ["15:15 – 17:00", "Lưu đồ quy trình, phát biểu vấn đề trọng tâm – Thực hành Task 1–7", "CONTROL: SOP, OPL, Poka-yoke, nhân rộng, Storyboard, đánh giá cuối khóa"],
  ];
  table(s, rows, { colW: [2.1, 5.0, 5.0], y: 1.6, fontSize: 15, rowH: 0.95 });
}
{
  const s = content("Nội quy lớp học & an toàn", null, "Thống nhất nội quy ngay đầu buổi. Nhắc quy định an toàn – vệ sinh khi xuống xưởng: bảo hộ lao động, rửa tay, không mang trang sức, không chạm vào máy đang chạy, đi cùng người phụ trách khu vực.");
  const rules = [
    ["Đúng giờ", "Bắt đầu và kết thúc đúng giờ, kể cả sau giải lao"],
    ["Điện thoại im lặng", "Chỉ nghe máy khi khẩn cấp từ sản xuất"],
    ["Tôn trọng", "Không nói chuyện riêng, mọi ý kiến đều có giá trị"],
    ["Tham gia", "Đặt câu hỏi, chia sẻ ví dụ thật từ dây chuyền"],
    ["An toàn trước tiên", "Tuân thủ bảo hộ lao động và GMP khi xuống Gemba"],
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
  s.addText("DMAIC trong TPM và trụ cột Cải tiến Trọng tâm\nVai trò trong dự án\nLộ trình năng lực White → Yellow → Green → Black Belt", { placeholder: "body" });
}
{
  const s = content("DMAIC: 5 bước giải quyết vấn đề có cấu trúc", null, "DMAIC là phương pháp giải quyết vấn đề từng bước, dựa trên dữ liệu, giúp cải tiến đột phá và bền vững. Một số bước có tính lặp: ví dụ ở Improve nếu không đạt mục tiêu có thể phải quay lại Measure/Analyse. Hỏi học viên: mục đích của từng bước là gì trước khi chiếu nội dung.");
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
  const s = content("Ba kết quả chính của một dự án DMAIC", null, "Một dự án DMAIC thành công không chỉ cải thiện KPI. Nó còn phải để lại tiêu chuẩn giúp duy trì kết quả, và nâng năng lực của các thành viên trong nhóm (cập nhật Ma trận năng lực trước/sau dự án).");
  const d = [
    ["Kết quả KPI", "Đạt mục tiêu đo được: giảm phế phẩm, giảm dừng máy, tăng OEE… và lợi ích tài chính được xác nhận", T.accent1, "1"],
    ["Tiêu chuẩn bền vững", "SOP, OPL, centerline, CIL, Poka-yoke… giúp kết quả không bị mất đi sau khi dự án kết thúc", T.accent3, "2"],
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
  const s = content("Vai trò trong dự án DMAIC", null, "Nhấn mạnh: Sponsor (thường là Trưởng bộ phận/Quản đốc) phê duyệt và gỡ rào cản; Process owner sở hữu quy trình và nhận bàn giao ở Control. Kế toán/Tài chính xác nhận lợi ích tài chính khi dự án có tiết kiệm. Coach là người có cấp Belt cao hơn và hướng dẫn phương pháp.");
  const roles = [
    ["Nhà tài trợ (Sponsor)", "Chọn & phê duyệt dự án, cấp nguồn lực, chủ trì Toll gate, gỡ rào cản", T.accent1],
    ["Chủ quy trình (Process owner)", "Cung cấp thông tin quy trình, nhận bàn giao và duy trì tiêu chuẩn sau dự án", T.accent2],
    ["Trưởng nhóm dự án", "Dẫn dắt nhóm theo DMAIC, lập kế hoạch, báo cáo tiến độ, đảm bảo đúng thời hạn", T.accent3],
    ["Thành viên nhóm", "Đa chức năng: sản xuất, bảo trì, QA, kỹ thuật… thu thập dữ liệu, phân tích, thực hiện hành động", T.accent4],
    ["Coach FI", "Hướng dẫn phương pháp và công cụ, kiểm tra chất lượng đầu ra từng bước", T.accent5],
    ["Kế toán / Tài chính", "Xác nhận giá trị tổn thất ban đầu và lợi ích tài chính thực tế", T.accent6],
  ];
  roles.forEach((r, i) => {
    const col = i % 3, row = Math.floor(i / 3);
    card(s, 0.6 + col * 4.1, 1.55 + row * 2.6, 3.85, 2.35, r[0], r[1], r[2], { bodySize: 15 });
  });
}
{
  const s = content("Lộ trình năng lực DMAIC theo cấp Belt", null, "Tiêu chí dưới đây là đề xuất cho nhà máy – điều chỉnh theo chính sách đào tạo nội bộ. White Belt là bước đầu: dẫn dắt dự án có nguyên nhân tương đối đơn giản, phạm vi một máy/khu vực.");
  const rows = [
    HDR(["Tiêu chí", "White Belt", "Yellow Belt", "Green Belt", "Black Belt"]),
    ["Đối tượng", "Người vận hành, tổ trưởng, kỹ thuật viên", "Kỹ sư, trưởng ca", "Kỹ sư chính, trưởng bộ phận", "Chuyên gia cải tiến"],
    ["Phạm vi dự án", "1 máy / 1 khu vực", "1 dây chuyền", "Liên dây chuyền / liên phòng ban", "Toàn nhà máy"],
    ["Độ phức tạp nguyên nhân", "Thấp – trực quan", "Trung bình", "Cao – cần thống kê", "Rất cao – nhiều biến"],
    ["Đào tạo", "2 ngày", "+3 ngày", "+5–8 ngày", "+10 ngày"],
    ["Chứng nhận", "1 dự án đạt Toll gate + đánh giá kiến thức", "1–2 dự án", "2 dự án có lợi ích tài chính", "Dự án chiến lược + huấn luyện GB"],
  ];
  table(s, rows, { colW: [2.5, 2.4, 2.3, 2.5, 2.4], y: 1.6, fontSize: 14, rowH: 0.78 });
}
{
  const s = content("Chọn đúng công cụ theo độ phức tạp của vấn đề", null, "Không phải vấn đề nào cũng cần DMAIC. Vấn đề đơn giản, rõ nguyên nhân: xử lý nhanh bằng Kaizen/phiếu phân tích nhanh (như GSTD – Go See Think Do). Khi nguyên nhân chưa rõ và lặp lại: dùng DMAIC WB. Khi có nhiều biến tương tác: YB/GB.");
  const lv = [
    ["Kaizen nhanh / Go-See-Think-Do", "Nguyên nhân rõ, sửa trong ca. Ví dụ: kẹt cốc do cảm biến bẩn", T.accent2, 1.6],
    ["DMAIC White Belt", "Lỗi lặp lại, nguyên nhân chưa rõ, phạm vi 1 máy. Ví dụ: rò màng trên ở 1 lane", T.accent1, 2.6],
    ["DMAIC Yellow Belt", "Nhiều nguyên nhân, cần phân tích sâu hơn trên cả dây chuyền", T.accent4, 3.6],
    ["DMAIC Green / Black Belt", "Nhiều biến tương tác, cần thống kê và thiết kế thí nghiệm", T.accent5, 4.6],
  ];
  lv.forEach((l, i) => {
    const w = 4.2 + i * 1.9;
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
  "Define tập trung vào: mô tả đúng vấn đề, xác định KPI và mục tiêu, ước tính lợi ích, lập nhóm và kế hoạch. Luôn đi Gemba (hiện trường) để nhìn tận mắt vấn đề.");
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
  const s = content("Mô tả vấn đề bằng Is / Is not", "D", "Dùng nguyên tắc bao hàm – loại trừ để khoanh vùng. Cột 'Không phải' quan trọng không kém: nơi đáng lẽ có lỗi nhưng không có lỗi gợi ý cho nguyên nhân. Ví dụ minh họa với số liệu giả định.");
  const rows = [
    HDR(["Câu hỏi", "LÀ (Is)", "KHÔNG PHẢI (Is not)"], T.accent1),
    [{ text: "Cái gì?", options: { bold: true } }, "Rò màng trên (top seal) của capsule cà phê sữa", "Không phải lỗi màng đáy, không phải lỗi bột"],
    [{ text: "Ở đâu?", options: { bold: true } }, "Line 2 – đầu hàn trên, chủ yếu lane 1 và lane 3", "Không thấy ở Line 1; lane 2, 4, 5, 6 rất ít"],
    [{ text: "Khi nào?", options: { bold: true } }, "Tăng từ tháng 6; cao nhất trong 2 giờ đầu sau thay khuôn", "Không tăng khi chạy ổn định > 4 giờ"],
    [{ text: "Ai?", options: { bold: true } }, "Cả 3 ca, ca 3 cao hơn", "Không phụ thuộc nhà cung cấp màng (2 NCC như nhau)"],
    [{ text: "Bao nhiêu?", options: { bold: true } }, "Trung bình 0,85% capsule bị loại (≈ 4.200 capsule/tháng)", "Mức tốt nhất đã đạt: 0,30%"],
  ];
  table(s, rows, { colW: [1.9, 5.3, 4.9], y: 1.55, fontSize: 15, rowH: 0.82 });
}
{
  const s = content("Biểu đồ thời gian: nhìn xu hướng của KPI", "D", "Biểu đồ thời gian (Time Series Plot) thể hiện KPI theo thời gian. Cần có: tiêu đề, đơn vị, trục thời gian, đường trung bình, mục tiêu. Đọc biểu đồ: xu hướng tăng/giảm, chu kỳ, điểm bất thường, dịch chuyển mức. Số liệu minh họa.");
  const months = ["T1", "T2", "T3", "T4", "T5", "T6", "T7", "T8", "T9", "T10", "T11", "T12"];
  const vals = [0.62, 0.58, 0.65, 0.60, 0.72, 0.88, 1.02, 0.95, 1.10, 0.97, 1.05, 1.06];
  s.addChart(pres.charts.LINE, [
    { name: "Tỷ lệ rò màng trên (%)", labels: months, values: vals },
    { name: "Benchmark 0,30%", labels: months, values: months.map(() => 0.30) },
  ], {
    x: 0.6, y: 1.5, w: 8.2, h: 5.1,
    chartColors: [T.accent1, T.accent3], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7,
    showTitle: true, title: "Tỷ lệ capsule loại do rò màng trên – Line 2 (%)", titleFontSize: 14, titleColor: T.dk1, titleFontFace: "+mn-lt",
    showLegend: true, legendPos: "b", legendFontSize: 12, legendFontFace: "+mn-lt",
    catAxisLabelColor: "6B5D55", valAxisLabelColor: "6B5D55", catAxisLabelFontSize: 12, valAxisLabelFontSize: 12,
    catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
    valGridLine: { color: "E5DDD8", size: 0.5 }, catGridLine: { style: "none" }, valAxisMinVal: 0, valAxisLabelFormatCode: "0.0",
  });
  card(s, 9.1, 1.5, 3.6, 5.1, "Đọc biểu đồ", [
    "Mức dịch chuyển rõ từ tháng 6 (≈0,63% → ≈1,0%)",
    "Hỏi: tháng 6 có gì thay đổi? Khuôn, vật liệu, người, thông số?",
    "Trung bình 12 tháng: 0,85%",
    "Luôn ghi tiêu đề, đơn vị, nguồn dữ liệu",
  ], T.accent1, { bodySize: 15 });
}
{
  const s = content("Tính giá trị mục tiêu", "D", "Khoảng cách (Gap) = Hiện trạng trung bình – Benchmark. Benchmark có thể là mức tốt nhất từng đạt trên chính dây chuyền, dây chuyền khác cùng loại, hoặc nhà máy khác. Mục tiêu không nhất thiết bằng benchmark. Thời hạn phải phù hợp với độ phức tạp và kinh nghiệm của nhóm.");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 1.55, w: 12.1, h: 1.1, rectRadius: 0.08, fill: { color: T.dk1 }, line: { color: T.dk1 } });
  s.addText([
    { text: "Mục tiêu = Hiện trạng – (% giảm × Khoảng cách)", options: { bold: true, color: "FFFFFF", breakLine: true } },
    { text: "KPI càng nhỏ càng tốt dùng dấu “–”; KPI càng lớn càng tốt (OEE, năng suất) dùng dấu “+”", options: { fontSize: 14, color: "E8D9CC" } },
  ], { x: 0.85, y: 1.6, w: 11.6, h: 1.0, fontSize: 22, valign: "middle", isTextBox: true, margin: 0 });
  const stats = [["0,85%", "Hiện trạng trung bình", T.accent1], ["0,30%", "Benchmark (tốt nhất đã đạt)", T.accent3], ["0,55%", "Khoảng cách (Gap)", T.accent2], ["0,58%", "Mục tiêu (giảm 50% Gap)", T.accent4]];
  stats.forEach((st, i) => {
    const x = 0.6 + i * 3.05;
    s.addText(st[0], { x, y: 3.0, w: 2.85, h: 1.1, fontSize: 48, bold: true, color: st[2], fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
    s.addText(st[1], { x, y: 4.1, w: 2.85, h: 0.5, fontSize: 15, color: T.dk2, isTextBox: true, margin: 0 });
  });
  s.addText([
    { text: "Phát biểu mục tiêu: ", options: { bold: true, color: T.dk1 } },
    { text: "Giảm tỷ lệ capsule loại do rò màng trên tại Line 2 từ 0,85% xuống 0,58% trước 30/06." },
  ], { x: 0.6, y: 5.1, w: 12.1, h: 0.9, fontSize: 18, color: T.dk2, isTextBox: true, margin: 0 });
  s.addText("Mục tiêu = Đối tượng + Giá trị + Thời hạn", { x: 0.6, y: 6.05, w: 12.1, h: 0.45, fontSize: 15, italic: true, color: T.accent1, isTextBox: true, margin: 0 });
}
{
  const s = content("Mục tiêu phải SMART", "D", "Bài tập nhanh: cho học viên xem 4 phát biểu – chỉ phát biểu thứ 4 là mục tiêu đầy đủ. Hỏi: thiếu gì ở 3 câu còn lại? (1) thiếu giá trị và thời hạn, (2) thiếu thời hạn, (3) thiếu giá trị. Chữ A có thể hiểu thêm là 'Ambitious' – thách thức nhưng khả thi.");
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
    ["Cải thiện chất lượng hàn màng ở Line 2", "Không – thiếu giá trị và thời hạn"],
    ["Giảm 25% thời gian dừng máy nhỏ ở máy đóng hộp", "Không – thiếu thời hạn"],
    ["Tăng OEE Line 1 trước cuối quý 3", "Không – thiếu giá trị"],
    [{ text: "Giảm capsule loại do rò màng trên Line 2 từ 0,85% xuống 0,58% trước 30/06", options: { bold: true } }, { text: "Có – đủ Đối tượng + Giá trị + Thời hạn", options: { bold: true, color: T.accent3 } }],
  ];
  table(s, rows, { colW: [8.1, 4.0], y: 3.95, fontSize: 14, rowH: 0.5 });
}
{
  const s = content("Lợi ích: Tài chính – An toàn & Môi trường – Chất lượng", "D", "Ước tính lợi ích ban đầu ở Define, xác nhận lại ở Control cùng bộ phận Tài chính. Số liệu và đơn giá trong ví dụ là GIẢ ĐỊNH – thay bằng đơn giá thực tế của nhà máy (giá thành capsule, chi phí hủy, giờ công xử lý NC).");
  card(s, 0.6, 1.55, 3.85, 2.6, "Tài chính (hữu hình)", ["Capsule phế phẩm, bột & màng hao hụt", "Giờ công xử lý, kiểm tra lại, hủy hàng", "Dừng máy, phụ tùng thay thế"], T.accent1);
  card(s, 4.7, 1.55, 3.85, 2.6, "An toàn & Môi trường", ["Giảm rác thải bao bì, bột cà phê", "Giảm thao tác can thiệp máy đang chạy", "Giảm tiêu hao năng lượng/khí nén"], T.accent3);
  card(s, 8.8, 1.55, 3.9, 2.6, "Chất lượng (vô hình)", ["Giảm rủi ro khiếu nại khách hàng", "Giảm số NC / lô bị giữ", "Ổn định oxy dư, độ kín sản phẩm"], T.accent4);
  const rows = [
    HDR(["Ví dụ tính (giả định)", "Hiện trạng", "Mục tiêu", "Lợi ích/năm"], T.accent1),
    ["Capsule loại/tháng (sản lượng 500.000 capsule)", "4.250", "2.900", "16.200 capsule"],
    ["Đơn giá giả định 3.000 đ/capsule + chi phí hủy", "12,8 tr đ/tháng", "8,7 tr đ/tháng", { text: "≈ 49 triệu đồng", options: { bold: true, color: T.accent1 } }],
  ];
  table(s, rows, { colW: [5.3, 2.2, 2.2, 2.4], y: 4.45, fontSize: 14, rowH: 0.55 });
}
{
  const s = content("Thành lập nhóm & Team charter", "D", "Nhóm White Belt thường 4–6 người, đa chức năng. Team charter giúp thống nhất vai trò, lịch họp, quy tắc làm việc. Nên có ít nhất 1 người vận hành trực tiếp máy và 1 kỹ thuật viên bảo trì.");
  const team = [["Trưởng nhóm", "Tổ trưởng / kỹ sư sản xuất Line 2", T.accent1], ["Vận hành", "2 người vận hành (ca 1 và ca 3)", T.accent2], ["Bảo trì", "Kỹ thuật viên cơ khí – đầu hàn", T.accent3], ["Chất lượng", "QA/QC phụ trách test độ kín, burst", T.accent4], ["Coach", "Coach FI (Yellow/Green Belt)", T.accent5]];
  team.forEach((t, i) => {
    const y = 1.55 + i * 0.95;
    numCircle(s, 0.6, y + 0.1, i + 1, t[2], 0.6);
    s.addText(t[0], { x: 1.4, y, w: 2.2, h: 0.8, fontSize: 17, bold: true, color: T.dk1, valign: "middle", isTextBox: true, margin: 0 });
    s.addText(t[1], { x: 3.6, y, w: 3.3, h: 0.8, fontSize: 15, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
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
  const s = content("Ma trận năng lực của nhóm dự án", "D", "Mỗi thành viên tự đánh giá đầu dự án và đánh giá lại ở Control. Mức kỳ vọng khác nhau theo vai trò: trưởng nhóm cần mức 3 (áp dụng độc lập) ở hầu hết công cụ WB; thành viên cần mức 2. Dùng file Ma trận năng lực của trụ cột FI.");
  const lv = ["Biết", "Hiểu", "Áp dụng có hỗ trợ", "Áp dụng độc lập", "Hướng dẫn người khác"];
  lv.forEach((l, i) => {
    const x = 0.6 + i * 2.47;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 1.55, w: 2.35, h: 0.75, fill: { color: [T.lt2, "E5D3C4", T.accent2, T.accent1, T.dk1][i] }, line: { color: "FFFFFF" } });
    s.addText(`${i} – ${l}`, { x, y: 1.55, w: 2.35, h: 0.75, align: "center", valign: "middle", fontSize: 14, bold: true, color: i < 2 ? T.dk1 : "FFFFFF", isTextBox: true, margin: 0 });
  });
  const tools = ["Is / Is not", "Biểu đồ thời gian", "Pareto", "Xương cá", "5 Why", "5W2H", "SOP / OPL"];
  const rows = [HDR(["Thành viên", ...tools], T.dk2)];
  const data = [["Trưởng nhóm", [2, 1, 2, 2, 1, 2, 2], [3, 3, 3, 3, 3, 3, 3]], ["Vận hành ca 1", [1, 0, 1, 1, 1, 1, 2], [2, 2, 2, 2, 2, 2, 3]], ["Bảo trì", [1, 0, 1, 2, 2, 1, 1], [2, 2, 2, 3, 3, 2, 2]], ["QA", [2, 2, 2, 1, 1, 1, 2], [3, 3, 3, 2, 2, 2, 3]]];
  data.forEach((d) => rows.push([{ text: d[0], options: { bold: true } }, ...d[1].map((v, j) => ({ text: `${v} → ${d[2][j]}`, options: { align: "center" } }))]));
  table(s, rows, { colW: [2.0, ...tools.map(() => 1.4428)], y: 2.6, fontSize: 14, rowH: 0.6 });
  s.addText("Ô ghi: mức hiện tại → mức kỳ vọng cuối dự án", { x: 0.6, y: 5.85, w: 12.1, h: 0.4, fontSize: 14, italic: true, color: T.dk2, isTextBox: true, margin: 0 });
}
{
  const s = content("Kế hoạch thời gian dự án (12 tuần)", "D", "Lập kế hoạch bao gồm tất cả hoạt động của 5 bước và các mốc Toll gate. Dự án WB điển hình: 8–16 tuần. Lưu ý thời gian chờ phụ tùng, lịch dừng máy bảo trì định kỳ, và mùa cao điểm sản xuất.");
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
  const el = [["Bối cảnh kinh doanh", "Vì sao dự án quan trọng lúc này?"], ["Mô tả vấn đề", "Is/Is not, dữ liệu lịch sử"], ["Mục tiêu", "Đối tượng + Giá trị + Thời hạn"], ["Phạm vi", "Trong / ngoài phạm vi"], ["Lợi ích", "Tài chính, an toàn–môi trường, chất lượng"], ["Nhóm & kế hoạch", "Thành viên, vai trò, các mốc"]];
  el.forEach((e, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.6 + col * 3.75, y = 1.55 + row * 1.6;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.55, h: 1.4, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
    s.addText(e[0], { x: x + 0.2, y: y + 0.15, w: 3.15, h: 0.45, fontSize: 16, bold: true, color: T.accent1, isTextBox: true, margin: 0 });
    s.addText(e[1], { x: x + 0.2, y: y + 0.65, w: 3.15, h: 0.6, fontSize: 14, color: T.dk2, isTextBox: true, margin: 0 });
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
  ["Tiêu chí phân tầng", "Xác định cách chia dữ liệu: thời gian, line, lane, ca, sản phẩm, dạng lỗi", "Phân tầng"],
  ["Dữ liệu đủ & tin cậy?", "Kiểm tra tính nhất quán, chính xác, đủ chi tiết", "Kiểm tra dữ liệu"],
  ["Thu thập dữ liệu", "Nếu chưa đủ: lập kế hoạch và phiếu thu thập dữ liệu", "Kế hoạch 5W1H, phiếu"],
  ["Phân tích dữ liệu", "Xếp hạng theo tần suất / tổn thất, vẽ KPI theo thời gian", "Pareto, biểu đồ thời gian"],
  ["Lưu đồ quy trình", "Cả nhóm hiểu chung các bước của quy trình", "Lưu đồ"],
  ["Vấn đề trọng tâm", "Viết 1–2 phát biểu vấn đề trọng tâm", "5W1H"],
  ["Phê duyệt", "Xin phê duyệt để sang Analyse", "Toll gate"],
], "Lướt nhanh bản đồ của bước Measure.");
{
  const s = content("Phân tầng dữ liệu: chia nhỏ để thấy rõ", "M", "Phân tầng = chia dữ liệu thành nhóm có ý nghĩa để tìm ra nơi tập trung vấn đề. Các tiêu chí phổ biến tại dây chuyền capsule: line, lane, ca, sản phẩm/vị, module máy, dạng lỗi, thời điểm so với thay khuôn. Mỗi tầng nên kết thúc bằng một Pareto.");
  const levels = [["Tổng tổn thất", "Capsule loại toàn nhà máy"], ["Theo dây chuyền", "Line 1 / Line 2"], ["Theo dạng lỗi", "Rò màng trên, burst, độ kín, oxy…"], ["Theo vị trí", "Lane 1 … lane 6 / đầu hàn"], ["Theo thời điểm", "Ca, sau thay khuôn, sản phẩm"]];
  levels.forEach((l, i) => {
    const w = 6.2 - i * 0.9, x = 0.6 + i * 0.45, y = 1.55 + i * 0.98;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w, h: 0.85, fill: { color: PH.M.color }, line: { color: "FFFFFF" }, transparency: i * 12 });
    s.addText(l[0], { x: x + 0.2, y, w: w - 0.4, h: 0.85, fontSize: 16, bold: true, color: i < 3 ? "FFFFFF" : T.dk1, valign: "middle", isTextBox: true, margin: 0 });
    s.addText(l[1], { x: 7.3, y, w: 5.4, h: 0.85, fontSize: 15, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
  });
  s.addText("Mỗi tầng: vẽ Pareto → chọn nhóm lớn nhất → phân tầng tiếp", { x: 0.6, y: 6.5, w: 12.1, h: 0.4, fontSize: 14, italic: true, color: T.accent1, isTextBox: true, margin: 0 });
}
{
  const s = content("Dữ liệu có đủ và đáng tin cậy?", "M", "Dữ liệu sai dẫn tới kết luận sai. Kiểm tra: định nghĩa lỗi có thống nhất giữa các ca không? Thiết bị đo (máy test độ kín, burst, oxy) đã hiệu chuẩn chưa? Có ghi đủ lane, ca, sản phẩm không? Nếu không đủ, lập kế hoạch thu thập mới.");
  card(s, 0.6, 1.55, 5.9, 4.75, "Yêu cầu cơ bản của dữ liệu tốt", [
    "Định nghĩa lỗi rõ ràng, có ảnh mẫu – mọi ca hiểu giống nhau",
    "Thiết bị đo được hiệu chuẩn, phương pháp lấy mẫu thống nhất",
    "Đủ chi tiết để phân tầng: ngày, ca, line, lane, sản phẩm, dạng lỗi",
    "Ghi ngay tại chỗ, không ghi bù cuối ca",
    "Đủ dài để thấy xu hướng (thường ≥ 4–8 tuần)",
  ], T.accent2, { bodySize: 16 });
  card(s, 6.8, 1.55, 5.9, 4.75, "Khi dữ liệu chưa tin cậy", [
    "Chuẩn hóa định nghĩa lỗi bằng OPL có ảnh",
    "Đào tạo lại người ghi chép các ca",
    "Thêm cột cần thiết vào phiếu (lane, thời điểm thay khuôn)",
    "Đối chiếu số liệu phiếu với số liệu từ máy đếm loại",
    "Thu thập lại 2–4 tuần trước khi phân tích",
  ], T.accent6, { bodySize: 16 });
}
{
  const s = content("Kế hoạch thu thập dữ liệu (5W1H)", "M", "Trả lời 5W1H trước khi thu thập để tránh thu thập thừa hoặc thiếu. Ví dụ dưới đây cho dự án rò màng trên.");
  const rows = [
    HDR(["Câu hỏi", "Nội dung", "Ví dụ – dự án rò màng trên Line 2"], T.accent2),
    [{ text: "What", options: { bold: true } }, "Thu thập dữ liệu gì?", "Số capsule loại theo dạng lỗi, lane, thời điểm so với thay khuôn"],
    [{ text: "Why", options: { bold: true } }, "Để làm gì?", "Xác định lane / thời điểm tập trung lỗi"],
    [{ text: "Where", options: { bold: true } }, "Ở đâu?", "Trạm kiểm tra sau hàn màng trên – Line 2"],
    [{ text: "When", options: { bold: true } }, "Khi nào, bao lâu?", "Mỗi giờ, cả 3 ca, trong 4 tuần"],
    [{ text: "Who", options: { bold: true } }, "Ai thu thập?", "Người vận hành trạm kiểm tra, QA xác nhận cuối ca"],
    [{ text: "How", options: { bold: true } }, "Thu thập thế nào?", "Phiếu check-sheet theo lane + số đếm của bộ loại tự động"],
  ];
  table(s, rows, { colW: [1.6, 3.2, 7.3], y: 1.55, fontSize: 15, rowH: 0.68 });
}
{
  const s = content("Phiếu thu thập dữ liệu (Check-sheet)", "M", "Phiếu phải đơn giản, ghi nhanh được trong ca. Đánh dấu gạch (tally) theo lane và dạng lỗi. Số liệu minh họa.");
  const lanes = ["Lane 1", "Lane 2", "Lane 3", "Lane 4", "Lane 5", "Lane 6", "Tổng"];
  const d = [["Rò màng trên", [38, 6, 31, 5, 4, 7]], ["Không đạt burst", [12, 4, 10, 3, 3, 4]], ["Không đạt độ kín", [6, 3, 5, 2, 2, 3]], ["Đường hàn lệch", [3, 1, 2, 1, 1, 1]]];
  const rows = [HDR(["Dạng lỗi \\ Vị trí", ...lanes], T.accent2)];
  d.forEach((r) => {
    const sum = r[1].reduce((a, b) => a + b, 0);
    rows.push([{ text: r[0], options: { bold: true } }, ...r[1].map((v) => ({ text: String(v), options: { align: "center", fill: { color: v >= 10 ? "F6D9C4" : "FFFFFF" }, bold: v >= 10 } })), { text: String(sum), options: { align: "center", bold: true } }]);
  });
  const tot = [0, 1, 2, 3, 4, 5].map((j) => d.reduce((a, r) => a + r[1][j], 0));
  rows.push([{ text: "Tổng", options: { bold: true } }, ...tot.map((v) => ({ text: String(v), options: { align: "center", bold: true } })), { text: String(tot.reduce((a, b) => a + b, 0)), options: { align: "center", bold: true } }]);
  table(s, rows, { colW: [2.6, ...lanes.map(() => 1.357)], y: 1.55, fontSize: 15, rowH: 0.55 });
  s.addText("Line 2 – Sản phẩm: cà phê sữa – Tuần 1 – Ca: 1/2/3 – Người ghi: ……… – QA xác nhận: ………", { x: 0.6, y: 5.1, w: 12.1, h: 0.4, fontSize: 14, color: T.dk2, isTextBox: true, margin: 0 });
  s.addText("Lane 1 và lane 3 chiếm 107/157 = 68% tổng lỗi → vùng trọng tâm", { x: 0.6, y: 5.65, w: 12.1, h: 0.5, fontSize: 18, bold: true, color: T.accent1, isTextBox: true, margin: 0 });
}
{
  const s = content("Biểu đồ Pareto: tập trung vào số ít quan trọng", "M", "Nguyên tắc 80/20: khoảng 20% dạng lỗi gây khoảng 80% tổn thất. Sắp xếp giảm dần, thêm đường tích lũy %. Nhóm 'Khác' luôn để cuối và không nên lớn hơn cột đầu. Chọn đơn vị theo tổn thất (capsule, tiền, phút) chứ không chỉ số lần. Số liệu minh họa.");
  const labels = ["Rò màng trên", "Không đạt burst", "Không đạt độ kín", "Oxy dư cao", "Đường hàn lệch", "Khác"];
  const vals = [4200, 2600, 1500, 900, 500, 300];
  const total = vals.reduce((a, b) => a + b, 0);
  let acc = 0; const cum = vals.map((v) => Math.round(((acc += v) / total) * 100));
  s.addChart([
    { type: pres.charts.BAR, data: [{ name: "Capsule loại/tháng", labels, values: vals }], options: { chartColors: [T.accent2], barGapWidthPct: 40, showValue: true, dataLabelPosition: "outEnd", dataLabelColor: T.dk2, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt" } },
    { type: pres.charts.LINE, data: [{ name: "Tích lũy %", labels, values: cum }], options: { chartColors: [T.accent1], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7, secondaryValAxis: true, secondaryCatAxis: true, showValue: true, dataLabelPosition: "t", dataLabelColor: T.accent1, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "0\"%\"" } },
  ], {
    x: 0.6, y: 1.45, w: 8.4, h: 5.25, barDir: "col",
    showTitle: true, title: "Pareto capsule loại theo dạng lỗi – Line 2", titleFontSize: 14, titleColor: T.dk1, titleFontFace: "+mn-lt",
    showLegend: true, legendPos: "b", legendFontSize: 12, legendFontFace: "+mn-lt",
    valAxes: [
      { showValAxisTitle: false, valAxisMinVal: 0, valAxisLabelColor: "6B5D55", valAxisLabelFontSize: 11, valAxisLabelFontFace: "+mn-lt", valGridLine: { color: "E5DDD8", size: 0.5 } },
      { showValAxisTitle: false, valAxisMinVal: 0, valAxisMaxVal: 100, valAxisLabelColor: "6B5D55", valAxisLabelFontSize: 11, valAxisLabelFontFace: "+mn-lt", valGridLine: { style: "none" } },
    ],
    catAxes: [{ catAxisLabelColor: "6B5D55", catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt" }, { catAxisHidden: true }],
  });
  card(s, 9.3, 1.45, 3.4, 5.25, "Nhận xét", [
    "2 dạng lỗi đầu chiếm 68% tổn thất",
    "Rò màng trên lớn nhất → phân tầng tiếp theo lane",
    "Kiểm tra: dạng lỗi có cùng nguồn gốc (đầu hàn) không?",
    "Vẽ lại Pareto ở Improve để so sánh trước/sau",
  ], T.accent2, { bodySize: 15 });
}
{
  const s = content("Lưu đồ quy trình dây chuyền capsule", "M", "Lưu đồ giúp cả nhóm hiểu chung quy trình và khoanh vùng bước phát sinh lỗi. Vẽ tổng quát trước, sau đó chi tiết hóa bước trọng tâm. Ký hiệu: hình chữ nhật = bước, hình thoi = quyết định/kiểm tra. Điều chỉnh theo đúng dây chuyền của nhà máy.");
  const steps = ["Cấp cốc rỗng", "Chiết rót bột", "Nén & làm sạch mép", "Hàn màng trên", "Kiểm tra độ kín / oxy", "Đóng hộp & thùng"];
  const w = 1.75, gap = 0.3;
  steps.forEach((t, i) => {
    const x = 0.6 + i * (w + gap), y = 2.0;
    const isCheck = i === 4, isFocus = i === 3 || i === 2;
    s.addShape(isCheck ? pres.shapes.DIAMOND : pres.shapes.ROUNDED_RECTANGLE, Object.assign({ x, y, w, h: 1.3, fill: { color: isFocus ? T.accent1 : isCheck ? T.accent3 : T.lt2 }, line: { color: isFocus ? T.accent1 : isCheck ? T.accent3 : "D6CCC5" } }, isCheck ? {} : { rectRadius: 0.08 }));
    s.addText(t, { x: x + 0.1, y, w: w - 0.2, h: 1.3, align: "center", valign: "middle", fontSize: 14, bold: true, color: isFocus || isCheck ? "FFFFFF" : T.dk1, isTextBox: true, margin: 0 });
    if (i < steps.length - 1) s.addShape(pres.shapes.LINE, { x: x + w, y: y + 0.65, w: gap, h: 0, line: { color: T.dk2, width: 1.5, endArrowType: "triangle" } });
  });
  // reject path
  const xr = 0.6 + 4 * (w + gap) + w / 2;
  s.addShape(pres.shapes.LINE, { x: xr, y: 3.3, w: 0, h: 0.7, line: { color: T.accent6, width: 1.5, endArrowType: "triangle" } });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: xr - 0.95, y: 4.0, w: 1.9, h: 0.7, rectRadius: 0.08, fill: { color: "F6D9C4" }, line: { color: T.accent6 } });
  s.addText("Loại bỏ / NC", { x: xr - 0.95, y: 4.0, w: 1.9, h: 0.7, align: "center", valign: "middle", fontSize: 14, bold: true, color: T.accent6, isTextBox: true, margin: 0 });
  s.addText("Không đạt", { x: xr + 0.1, y: 3.35, w: 1.5, h: 0.4, fontSize: 12, color: T.accent6, isTextBox: true, margin: 0 });
  card(s, 0.6, 5.0, 7.6, 1.7, "Bước trọng tâm (màu nâu)", "Nén & làm sạch mép cốc → Hàn màng trên: nơi phát sinh rò màng. Chi tiết hóa các bước con: cấp màng, cắt màng, gia nhiệt, ép hàn, làm nguội.", T.accent1, { bodySize: 14 });
}
{
  const s = content("Phát biểu vấn đề trọng tâm (5W1H)", "M", "Cấu trúc: CÁI GÌ + BAO NHIÊU + KIỂU NÀO + KHI NÀO + Ở ĐÂU + AI. Mỗi phát biểu vấn đề trọng tâm cần một biểu đồ xương cá riêng (1 vấn đề = 1 xương cá). Tổng tác động của các vấn đề trọng tâm phải đủ để đạt mục tiêu dự án.");
  const parts = [["Cái gì", "Rò màng trên capsule"], ["Bao nhiêu", "2.000 capsule/tháng (48% tổng lỗi)"], ["Kiểu nào", "Rò tại mép, phía cạnh ngoài"], ["Khi nào", "2 giờ đầu sau thay khuôn, mọi ca"], ["Ở đâu", "Line 2, lane 1 và lane 3"], ["Ai", "Không phụ thuộc người vận hành"]];
  parts.forEach((p, i) => {
    const x = 0.6 + i * 2.03;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.55, w: 1.9, h: 2.3, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
    s.addText(p[0], { x: x + 0.12, y: 1.65, w: 1.66, h: 0.45, fontSize: 16, bold: true, color: T.accent2, isTextBox: true, margin: 0 });
    s.addText(p[1], { x: x + 0.12, y: 2.15, w: 1.66, h: 1.6, fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 4.2, w: 12.1, h: 1.6, rectRadius: 0.08, fill: { color: T.dk1 }, line: { color: T.dk1 } });
  s.addText([
    { text: "Phát biểu vấn đề trọng tâm #1", options: { bold: true, color: T.accent2, fontSize: 15, breakLine: true } },
    { text: "Tại Line 2, lane 1 và lane 3 phát sinh trung bình 2.000 capsule/tháng bị rò màng trên tại mép ngoài, tập trung trong 2 giờ đầu sau thay khuôn, xảy ra ở cả 3 ca.", options: { color: "FFFFFF", fontSize: 18 } },
  ], { x: 0.85, y: 4.3, w: 11.6, h: 1.4, valign: "middle", isTextBox: true, margin: 0 });
  s.addText("1 phát biểu vấn đề trọng tâm = 1 biểu đồ xương cá", { x: 0.6, y: 6.05, w: 12.1, h: 0.4, fontSize: 15, italic: true, color: T.accent1, isTextBox: true, margin: 0 });
}

// =====================================================================
// SECTION 4 – ANALYSE
// =====================================================================
section("4. ANALYSE");
divider("A", "Tìm ra nguyên nhân gốc và kiểm chứng bằng dữ kiện, dữ liệu.", "Giả thuyết nguyên nhân đã được kiểm tra và xác nhận tại hiện trường.",
  "Analyse: trước tiên khôi phục điều kiện cơ bản, sau đó brainstorming, xương cá, 5 Why, và kiểm chứng tại Gemba. Analyse và Improve thường lặp lại cho đến khi xác nhận được nguyên nhân gốc thực sự.");
roadmap("A", [
  ["Khôi phục điều kiện cơ bản", "Loại bỏ các bất thường hiển nhiên: bẩn, lỏng, mòn, thiếu", "Just do it, CIL"],
  ["Liệt kê nguyên nhân có thể", "Cả nhóm liệt kê mọi nguyên nhân tiềm năng", "Brainstorming"],
  ["Nhóm các nguyên nhân", "Sắp xếp nguyên nhân theo nhóm, trực quan", "Xương cá (6M)"],
  ["Tìm nguyên nhân gốc", "Đào sâu từ xương cá bằng câu hỏi Tại sao", "5 Why"],
  ["Kiểm chứng nguyên nhân", "Xác nhận bằng dữ kiện và dữ liệu", "Go & See (Gemba)"],
  ["Phê duyệt", "Xin phê duyệt để sang Improve", "Toll gate"],
], "Lướt nhanh bản đồ của bước Analyse.");
{
  const s = content("Khôi phục điều kiện cơ bản trước khi phân tích", "A", "Nhiều lỗi biến mất chỉ bằng việc đưa máy về điều kiện cơ bản: sạch, đủ dầu, chặt, không mòn, đúng thông số. Nếu bỏ qua bước này, phân tích sẽ bị nhiễu bởi các bất thường hiển nhiên. Ghi lại mọi bất thường bằng thẻ (tag) theo chuẩn Bảo trì tự quản.");
  const bc = [["Làm sạch", "Bột cà phê bám đầu hàn, mép khuôn, cảm biến", T.accent3], ["Kiểm tra", "Mòn bề mặt đầu hàn, O-ring, dao cắt màng", T.accent4], ["Bôi trơn", "Ray dẫn, cơ cấu nâng đáy cốc", T.accent2], ["Siết chặt", "Bu-lông khuôn, cữ phễu sau thay khuôn", T.accent1], ["Đúng thông số", "Nhiệt độ, áp lực, thời gian hàn theo chuẩn", T.accent5]];
  bc.forEach((b, i) => {
    const x = 0.6 + i * 2.47;
    s.addShape(pres.shapes.OVAL, { x: x + 0.55, y: 1.6, w: 1.2, h: 1.2, fill: { color: b[2] }, line: { color: b[2] } });
    s.addText(String(i + 1), { x: x + 0.55, y: 1.6, w: 1.2, h: 1.2, align: "center", valign: "middle", fontSize: 30, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
    s.addText(b[0], { x, y: 2.95, w: 2.3, h: 0.5, align: "center", fontSize: 17, bold: true, color: T.dk1, isTextBox: true, margin: 0 });
    s.addText(b[1], { x: x + 0.05, y: 3.45, w: 2.2, h: 1.2, align: "center", fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 5.0, w: 12.1, h: 1.3, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
  s.addText([
    { text: "Mẹo: ", options: { bold: true, color: T.accent3 } },
    { text: "Làm cùng người vận hành và bảo trì, chụp ảnh trước/sau, gắn thẻ bất thường và theo dõi đến khi đóng. Đo lại KPI sau khi khôi phục – phần còn lại mới là đối tượng của phân tích nguyên nhân gốc." },
  ], { x: 0.85, y: 5.05, w: 11.6, h: 1.2, fontSize: 15, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
}
{
  const s = content("Go & See và Brainstorming", "A", "Go & See (Gemba): đến tận nơi, quan sát máy chạy, cầm mẫu lỗi, hỏi người vận hành. Brainstorming: tạo nhiều ý tưởng nguyên nhân trong thời gian ngắn. Các câu 'giết ý tưởng' cần tránh: 'Cái đó thử rồi', 'Không có ngân sách', 'Máy này vốn vậy', 'Không phải việc của mình'.");
  card(s, 0.6, 1.55, 3.85, 4.8, "Go & See tại Gemba", ["Quan sát máy đang chạy, đặc biệt lúc thay khuôn", "Cầm và so sánh mẫu lỗi – mẫu tốt", "Hỏi người vận hành cả 3 ca", "Chụp ảnh, quay video, đo thực tế"], T.accent3, { bodySize: 15 });
  card(s, 4.7, 1.55, 3.85, 4.8, "Quy tắc Brainstorming", ["Mục tiêu rõ: 1 vấn đề trọng tâm", "Không phê bình, không tranh luận", "Số lượng trước, chất lượng sau", "Phát triển ý tưởng của người khác", "Có người điều phối và thư ký"], T.accent4, { bodySize: 15 });
  card(s, 8.8, 1.55, 3.9, 4.8, "Các giai đoạn", ["Chuẩn bị: mời đúng người, mang dữ liệu & mẫu lỗi", "Tạo ý tưởng: mỗi người viết giấy note", "Làm rõ: đọc to, gộp ý trùng", "Phân nhóm: đưa vào xương cá"], T.accent5, { bodySize: 15 });
}
{
  const s = content("Biểu đồ xương cá (6M) – ví dụ rò màng trên", "A", "Mỗi nhánh là một nhóm 6M: Con người, Máy móc, Phương pháp, Nguyên vật liệu, Đo lường, Môi trường. Đầu cá là phát biểu vấn đề trọng tâm. Nguyên nhân đánh dấu (★) được chọn để phân tích 5 Why sau khi kiểm chứng tại Gemba. Ví dụ minh họa.");
  // spine
  s.addShape(pres.shapes.LINE, { x: 0.8, y: 4.0, w: 9.2, h: 0, line: { color: T.dk1, width: 3, endArrowType: "triangle" } });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 10.1, y: 3.2, w: 2.6, h: 1.6, rectRadius: 0.08, fill: { color: T.accent3 }, line: { color: T.accent3 } });
  s.addText("Rò màng trên lane 1 & 3 – Line 2 (2 giờ đầu sau thay khuôn)", { x: 10.2, y: 3.2, w: 2.4, h: 1.6, align: "center", valign: "middle", fontSize: 13, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
  const top = [
    ["Con người", ["Thay khuôn theo kinh nghiệm", "Ca 3 thiếu đào tạo"]],
    ["Máy móc", ["Đầu hàn lane 1 mòn ★", "O-ring đầu hàn hỏng"]],
    ["Phương pháp", ["Không có centerline cữ phễu ★", "Không có chuẩn thay khuôn"]],
  ];
  const bot = [
    ["Nguyên vật liệu", ["Độ dày màng khác lô", "Bột bám mép cốc ★"]],
    ["Đo lường", ["Cảm biến nhiệt chưa hiệu chuẩn", "Test burst lấy mẫu thưa"]],
    ["Môi trường", ["Bụi bột trong khu vực hàn", "Độ ẩm cao mùa mưa"]],
  ];
  const xs = [1.2, 4.2, 7.2];
  top.forEach((b, i) => {
    const x = xs[i];
    s.addShape(pres.shapes.LINE, { x: x + 1.9, y: 1.95, w: 0.9, h: 2.05, line: { color: T.dk2, width: 1.5 } });
    s.addText(b[0], { x, y: 1.45, w: 2.6, h: 0.45, fontSize: 15, bold: true, color: T.accent3, isTextBox: true, margin: 0 });
    s.addText(b[1].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < b[1].length - 1, bold: t.includes("★") } })), { x: x - 0.1, y: 2.05, w: 1.85, h: 1.6, fontSize: 13, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
  bot.forEach((b, i) => {
    const x = xs[i];
    s.addShape(pres.shapes.LINE, { x: x + 1.9, y: 4.0, w: 0.9, h: 2.05, flipV: true, line: { color: T.dk2, width: 1.5 } });
    s.addText(b[0], { x, y: 6.15, w: 2.6, h: 0.45, fontSize: 15, bold: true, color: T.accent3, isTextBox: true, margin: 0 });
    s.addText(b[1].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < b[1].length - 1, bold: t.includes("★") } })), { x: x - 0.1, y: 4.35, w: 1.85, h: 1.6, fontSize: 13, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
}
{
  const s = content("5 Why – đào sâu đến nguyên nhân gốc", "A", "Với mỗi nguyên nhân (★) từ xương cá: kiểm chứng tại Gemba trước khi hỏi Tại sao. Nếu xác nhận (CÓ) → hỏi tiếp; nếu không (KHÔNG) → dừng nhánh đó. Nguyên nhân gốc thường đạt ở câu hỏi thứ 3–5. Hành động phải nhắm vào nguyên nhân gốc, không phải triệu chứng. Kiểm tra ngược: đọc từ dưới lên bằng 'vì vậy'.");
  const rows = [
    HDR(["Tại sao 1", "Tại sao 2", "Tại sao 3", "Tại sao 4", "Tại sao 5", "Hành động"], T.accent3),
    ["Bột bám mép cốc làm màng không hàn kín [CÓ]", "Bột văng ra mép khi chiết rót [CÓ]", "Khoảng cách phễu – cốc lớn hơn chuẩn [CÓ]", "Cữ phễu bị lệch sau thay khuôn [CÓ]", "Không có centerline / cữ cố định cho phễu [CÓ]", { text: "Lập centerline + cữ gá cố định + OPL thay khuôn", options: { bold: true, color: T.accent3 } }],
    ["Đầu hàn lane 1 mòn [CÓ]", "Không có tần suất kiểm tra đầu hàn [CÓ]", "Kế hoạch bảo trì chưa có hạng mục đầu hàn [CÓ]", "—", "—", { text: "Thêm hạng mục kiểm tra đầu hàn vào CIL/PM", options: { bold: true, color: T.accent3 } }],
    ["Nhiệt độ hàn thấp [KHÔNG]", { text: "Dừng – đo thực tế nằm trong chuẩn", options: { italic: true, color: "8A7B72" } }, "", "", "", ""],
  ];
  table(s, rows, { colW: [2.05, 2.0, 2.0, 1.95, 2.0, 2.1], y: 1.55, fontSize: 13, rowH: [0.5, 1.35, 1.2, 0.8] });
  s.addText("Đọc ngược để kiểm tra logic: Không có centerline → cữ lệch → khoảng cách lớn → bột văng → rò màng", { x: 0.6, y: 5.75, w: 12.1, h: 0.6, fontSize: 15, italic: true, color: T.accent1, isTextBox: true, margin: 0 });
}
{
  const s = content("Kiểm chứng nguyên nhân gốc bằng dữ liệu", "A", "Không được kết luận nguyên nhân chỉ bằng ý kiến. Mỗi nguyên nhân gốc cần một bằng chứng: đo, thử nghiệm, so sánh. Ví dụ: đo khoảng cách phễu–cốc sau mỗi lần thay khuôn ở 6 lane và so với số capsule rò.");
  const rows = [
    HDR(["Nguyên nhân giả thuyết", "Cách kiểm chứng", "Kết quả", "Kết luận"], T.accent3),
    ["Cữ phễu lệch sau thay khuôn", "Đo khoảng cách phễu – cốc ở 6 lane sau 5 lần thay khuôn", "Lane 1 & 3 lệch 1,5–2 mm; lane khác < 0,5 mm", { text: "Xác nhận", options: { bold: true, color: T.accent3 } }],
    ["Đầu hàn lane 1 mòn", "Kiểm tra bề mặt, so với đầu hàn mới", "Mòn rõ ở cạnh ngoài lane 1", { text: "Xác nhận", options: { bold: true, color: T.accent3 } }],
    ["Nhiệt độ hàn thấp", "Đo bằng nhiệt kế chuẩn trong 3 ca", "Trong giới hạn chuẩn", { text: "Loại bỏ", options: { bold: true, color: T.accent6 } }],
    ["Độ dày màng khác lô", "So sánh tỷ lệ lỗi giữa 2 lô / 2 nhà cung cấp", "Không khác biệt", { text: "Loại bỏ", options: { bold: true, color: T.accent6 } }],
  ];
  table(s, rows, { colW: [3.0, 4.0, 3.5, 1.6], y: 1.55, fontSize: 14, rowH: 0.85 });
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
  const s = content("Ma trận Tác động × Nỗ lực", "I", "Tác động = mức giải pháp giải quyết vấn đề. Nỗ lực = thời gian, chi phí, thời hạn thực hiện. Ưu tiên: (1) Tác động cao – Nỗ lực thấp; (2) Tác động cao – Nỗ lực cao; (3) Tác động thấp – Nỗ lực thấp; loại bỏ Tác động thấp – Nỗ lực cao. Mời chuyên gia bảo trì/kỹ thuật đánh giá nỗ lực.");
  const X = 1.3, Y = 1.5, W = 5.6, H = 4.8;
  const q = [
    [X, Y, "Làm ngay!", T.accent3, ["A1 Centerline cữ phễu", "A2 Cữ gá cố định khi thay khuôn", "A3 Thổi khí làm sạch mép cốc"]],
    [X + W / 2, Y, "Chiến lược – chia nhỏ", T.accent4, ["A4 Thay đầu hàn lane 1 & 3", "A5 Thêm đầu dò kiểm tra mép"]],
    [X, Y + H / 2, "Làm khi có thời gian", T.accent2, ["A6 Đào tạo lại ca 3"]],
    [X + W / 2, Y + H / 2, "Loại bỏ", "8A7B72", ["A7 Đổi nhà cung cấp màng"]],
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
  const s = content("Kế hoạch hành động 5W2H", "I", "Mỗi hành động phải có người chịu trách nhiệm cụ thể (một người, không phải 'cả nhóm') và thời hạn. Cập nhật trạng thái hằng tuần trong buổi họp nhóm. Truyền thông kế hoạch đến các ca và bộ phận liên quan.");
  const rows = [
    HDR(["What – Làm gì", "Why – Vì sao", "Who – Ai", "Where", "When", "How – Cách làm", "How much", "Trạng thái"], T.accent4),
    ["A1 Lập centerline cữ phễu", "Cữ lệch sau thay khuôn", "Kỹ sư SX", "Line 2", "Tuần 7", "Đo 6 lane, xác định giá trị chuẩn, dán nhãn", "0 đ", { text: "Xong", options: { color: T.accent3, bold: true } }],
    ["A2 Cữ gá cố định", "Thay khuôn phụ thuộc kinh nghiệm", "Bảo trì", "Xưởng cơ khí", "Tuần 8", "Gia công cữ gá cho 6 lane", "2 tr đ", { text: "Xong", options: { color: T.accent3, bold: true } }],
    ["A3 Thổi khí làm sạch mép", "Bột bám mép cốc", "Bảo trì", "Line 2", "Tuần 8", "Lắp vòi khí sau trạm nén", "3 tr đ", { text: "Đang làm", options: { color: T.accent2, bold: true } }],
    ["A4 Thay đầu hàn lane 1 & 3", "Đầu hàn mòn", "Bảo trì", "Line 2", "Tuần 10", "Đặt hàng, thay trong lần dừng PM", "Theo báo giá", { text: "Chờ hàng", options: { color: T.accent6, bold: true } }],
    ["A6 Đào tạo lại ca 3", "Thao tác thay khuôn", "Trưởng ca 3", "Line 2", "Tuần 9", "OPL + thực hành tại máy", "0 đ", { text: "Kế hoạch", options: { color: T.dk2 } }],
  ];
  table(s, rows, { colW: [2.0, 1.75, 1.15, 1.15, 0.9, 2.6, 1.25, 1.3], y: 1.5, fontSize: 12, rowH: 0.78 });
}
{
  const s = content("Đánh giá: đã đạt mục tiêu chưa?", "I", "So sánh trước/sau bằng cùng KPI, cùng cách đo và cùng đơn vị như ở Define. Cần thời gian đủ dài sau cải tiến (thường ≥ 4–8 tuần) để chắc chắn kết quả ổn định. Số liệu minh họa.");
  const labels = ["T1", "T2", "T3", "T4", "T5", "T6", "T7", "T8", "T9", "T10", "T11", "T12"];
  s.addChart(pres.charts.BAR, [
    { name: "Trước cải tiến", labels, values: [0.80, 0.88, 0.84, 0.90, 0.83, 0.85, 0, 0, 0, 0, 0, 0] },
    { name: "Sau cải tiến", labels, values: [0, 0, 0, 0, 0, 0, 0.72, 0.51, 0.44, 0.40, 0.42, 0.38] },
  ], {
    x: 0.6, y: 1.5, w: 8.2, h: 5.1, barDir: "col", barGrouping: "stacked", barGapWidthPct: 50,
    chartColors: ["B9A79A", T.accent4],
    showTitle: true, title: "Tỷ lệ rò màng trên – Line 2 (%): trước và sau", titleFontSize: 14, titleColor: T.dk1, titleFontFace: "+mn-lt",
    showLegend: true, legendPos: "b", legendFontSize: 12, legendFontFace: "+mn-lt",
    showValue: false,
    catAxisLabelColor: "6B5D55", valAxisLabelColor: "6B5D55", catAxisLabelFontSize: 12, valAxisLabelFontSize: 12,
    catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
    valGridLine: { color: "E5DDD8", size: 0.5 }, catGridLine: { style: "none" }, valAxisMinVal: 0, valAxisMaxVal: 1.2, valAxisLabelFormatCode: "0.0",
  });
  s.addText("0,85%", { x: 9.1, y: 1.5, w: 3.6, h: 0.9, fontSize: 44, bold: true, color: "8A7B72", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  s.addText("Trung bình 6 tháng trước", { x: 9.1, y: 2.4, w: 3.6, h: 0.4, fontSize: 14, color: T.dk2, isTextBox: true, margin: 0 });
  s.addText("0,41%", { x: 9.1, y: 3.1, w: 3.6, h: 0.9, fontSize: 44, bold: true, color: T.accent4, fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  s.addText("Trung bình 4 tháng cuối (ổn định)", { x: 9.1, y: 4.0, w: 3.6, h: 0.4, fontSize: 14, color: T.dk2, isTextBox: true, margin: 0 });
  s.addText("Mục tiêu 0,58% → ĐẠT", { x: 9.1, y: 4.8, w: 3.6, h: 0.5, fontSize: 18, bold: true, color: T.accent3, isTextBox: true, margin: 0 });
  s.addText("Vẽ lại Pareto sau cải tiến để thấy dạng lỗi nào còn lại", { x: 9.1, y: 5.4, w: 3.6, h: 0.9, fontSize: 14, italic: true, color: T.dk2, isTextBox: true, margin: 0 });
}
{
  const s = content("Nếu chưa đạt mục tiêu", "I", "Không đạt mục tiêu không phải thất bại – đó là dữ liệu. Thường do: nguyên nhân gốc chưa đúng, giải pháp chưa thực hiện đầy đủ, hoặc giải pháp không duy trì được. Quay lại đúng bước cần thiết, không làm lại từ đầu.");
  const q = [
    ["Hành động đã làm đủ và đúng chưa?", "Kiểm tra lại 5W2H tại hiện trường", "Hoàn thành hành động còn thiếu"],
    ["Giải pháp có được duy trì?", "Quan sát các ca, phỏng vấn người vận hành", "Chuẩn hóa sớm (OPL, centerline)"],
    ["Nguyên nhân gốc đã đúng?", "Xem lại kiểm chứng ở Analyse", "Quay lại Analyse – 5 Why mới"],
    ["Vấn đề trọng tâm đã đúng?", "Phân tầng lại dữ liệu mới", "Quay lại Measure"],
  ];
  q.forEach((r, i) => {
    const y = 1.55 + i * 1.2;
    numCircle(s, 0.6, y + 0.2, i + 1, T.accent4, 0.65);
    s.addText(r[0], { x: 1.5, y, w: 4.0, h: 1.05, fontSize: 17, bold: true, color: T.dk1, valign: "middle", isTextBox: true, margin: 0 });
    s.addText(r[1], { x: 5.6, y, w: 3.4, h: 1.05, fontSize: 15, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 9.2, y: y + 0.12, w: 3.5, h: 0.8, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
    s.addText(r[2], { x: 9.35, y: y + 0.12, w: 3.2, h: 0.8, fontSize: 14, bold: true, color: T.accent4, valign: "middle", isTextBox: true, margin: 0 });
  });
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
  ["Chia sẻ & nhân rộng", "Bài học kinh nghiệm cho máy/line khác", "SWOT, Storyboard"],
  ["Phê duyệt & ăn mừng", "Toll gate cuối, ghi nhận nhóm", "Toll gate"],
], "Lướt nhanh bản đồ của bước Control.");
{
  const s = content("Các loại tiêu chuẩn tại dây chuyền", "C", "Tiêu chuẩn = cách làm tốt nhất hiện tại, được thống nhất và ghi lại. Chọn dạng tiêu chuẩn phù hợp với nguyên nhân gốc: thông số máy → centerline; thao tác → SOP/Work instruction; kiến thức ngắn → OPL; ngăn lỗi → Poka-yoke; duy trì điều kiện → CIL.");
  const st = [
    ["SOP / Hướng dẫn công việc", "Các bước thay khuôn, cài đặt cữ phễu có hình ảnh", T.accent5],
    ["Centerline", "Giá trị chuẩn & giới hạn: khoảng cách phễu–cốc, nhiệt độ, áp lực hàn", T.accent1],
    ["CIL (Làm sạch–Kiểm tra–Bôi trơn)", "Thêm kiểm tra đầu hàn, O-ring vào lịch hằng ca", T.accent3],
    ["OPL – Bài học 1 điểm", "1 trang: cách nhận biết rò màng, cách dùng cữ gá", T.accent2],
    ["Quản lý trực quan", "Nhãn màu vùng chuẩn trên đồng hồ, bảng KPI tại line", T.accent4],
    ["Poka-yoke (chống sai lỗi)", "Cữ gá chỉ lắp được một vị trí đúng", T.accent6],
  ];
  st.forEach((r, i) => {
    const col = i % 3, row = Math.floor(i / 3);
    card(s, 0.6 + col * 4.1, 1.55 + row * 2.55, 3.85, 2.3, r[0], r[1], r[2], { bodySize: 15 });
  });
}
{
  const s = content("Ví dụ OPL: cài đặt cữ phễu sau thay khuôn", "C", "OPL (One Point Lesson) – 1 trang, 1 chủ đề, nhiều hình ảnh, ít chữ, đào tạo trong 5–10 phút tại máy. Người tạo thường là thành viên nhóm. Ký xác nhận người đào tạo và người được đào tạo. Thay khung hình bằng ảnh thực tế tại máy.");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 1.5, w: 7.4, h: 5.2, rectRadius: 0.06, fill: { color: "FFFFFF" }, line: { color: T.accent5, width: 1.5 } });
  s.addText("OPL số: FI-L2-012   |   Loại: Kiến thức cơ bản   |   Line 2 – Trạm chiết rót", { x: 0.8, y: 1.6, w: 7.0, h: 0.4, fontSize: 13, bold: true, color: T.accent5, isTextBox: true, margin: 0 });
  [["ĐÚNG", "Cữ gá áp sát, khe hở 0", T.accent3], ["SAI", "Khe hở > 0,5 mm → bột văng", T.accent6]].forEach((b, i) => {
    const x = 0.9 + i * 3.55;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 2.15, w: 3.3, h: 2.6, fill: { color: T.lt2 }, line: { color: b[2], width: 2 } });
    s.addText("[Ảnh thực tế tại máy]", { x, y: 2.15, w: 3.3, h: 2.1, align: "center", valign: "middle", fontSize: 13, italic: true, color: "8A7B72", isTextBox: true, margin: 0 });
    s.addText(`${b[0]}: ${b[1]}`, { x: x + 0.1, y: 4.25, w: 3.1, h: 0.45, fontSize: 13, bold: true, color: b[2], isTextBox: true, margin: 0 });
  });
  s.addText(["Lắp cữ gá vào vị trí chốt định vị", "Hạ phễu đến khi chạm cữ gá", "Siết bu-lông, tháo cữ gá, ghi phiếu centerline"].map((t, i) => ({ text: t, options: { bullet: { type: "number" }, breakLine: i < 2 } })), { x: 0.9, y: 4.9, w: 6.9, h: 1.2, fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  s.addText("Người đào tạo: ………   Người được đào tạo: ………   Ngày: ………", { x: 0.9, y: 6.15, w: 6.9, h: 0.4, fontSize: 12, color: T.dk2, isTextBox: true, margin: 0 });
  card(s, 8.3, 1.5, 4.4, 5.2, "Nguyên tắc OPL tốt", ["1 trang – 1 chủ đề", "Hình ảnh nhiều hơn chữ", "So sánh ĐÚNG / SAI", "Đào tạo trong 5–10 phút tại máy", "Có chữ ký xác nhận", "Lưu tại máy và trong hồ sơ đào tạo"], T.accent5, { bodySize: 16 });
}
{
  const s = content("Truyền đạt, đào tạo và kiểm tra hiệu lực tiêu chuẩn", "C", "Tiêu chuẩn chỉ có giá trị khi mọi người ở mọi ca hiểu và làm theo. Kiểm tra hiệu lực: quan sát thực hiện, hỏi người vận hành, kiểm tra hồ sơ (phiếu centerline, CIL). Nếu không tuân thủ: tìm hiểu lý do – có thể tiêu chuẩn khó làm, cần sửa tiêu chuẩn chứ không chỉ nhắc nhở.");
  const steps = [["Xác định người cần đào tạo", "Vận hành 3 ca, bảo trì, QA, trưởng ca"], ["Đào tạo tại máy", "OPL + làm mẫu + học viên tự làm"], ["Ghi nhận", "Ký hồ sơ đào tạo, cập nhật ma trận kỹ năng"], ["Kiểm tra sau 2–4 tuần", "Quan sát, hỏi đáp, kiểm tra phiếu"], ["Điều chỉnh", "Sửa tiêu chuẩn nếu khó áp dụng"]];
  steps.forEach((st, i) => {
    const x = 0.6 + i * 2.47;
    s.addShape(pres.shapes.CHEVRON, { x, y: 1.7, w: 2.4, h: 0.9, fill: { color: PH.C.color }, line: { color: PH.C.color }, transparency: i * 10 });
    s.addText(String(i + 1), { x: x + 0.4, y: 1.7, w: 1.6, h: 0.9, align: "center", valign: "middle", fontSize: 22, bold: true, color: "FFFFFF", isTextBox: true, margin: 0 });
    s.addText(st[0], { x, y: 2.8, w: 2.3, h: 0.8, fontSize: 16, bold: true, color: T.dk1, valign: "top", isTextBox: true, margin: 0 });
    s.addText(st[1], { x, y: 3.6, w: 2.3, h: 1.2, fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 5.1, w: 12.1, h: 1.2, rectRadius: 0.08, fill: { color: T.lt2 }, line: { color: T.lt2 } });
  s.addText([
    { text: "Đào tạo hiệu quả: ", options: { bold: true, color: T.accent5 } },
    { text: "giải thích VÌ SAO trước, làm mẫu, cho người học tự làm, kiểm tra lại. Người lớn học tốt nhất khi được thực hành ngay tại máy." },
  ], { x: 0.85, y: 5.15, w: 11.6, h: 1.1, fontSize: 15, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
}
{
  const s = content("Xác nhận lợi ích & bàn giao cho chủ quy trình", "C", "Lợi ích thực tế = (KPI trước – KPI sau) × sản lượng × đơn giá, trừ chi phí thực hiện. Xác nhận cùng bộ phận Tài chính. Bàn giao cho Process owner kèm kế hoạch theo dõi: KPI gì, tần suất, ai theo dõi, ngưỡng cảnh báo, hành động khi vượt ngưỡng. Số liệu minh họa.");
  const rows = [
    HDR(["Hạng mục (giả định)", "Giá trị"], T.accent5),
    ["Capsule loại giảm/tháng: (0,85% – 0,41%) × 500.000", "2.200 capsule"],
    ["Lợi ích/tháng (3.000 đ/capsule + chi phí hủy)", "≈ 6,6 triệu đồng"],
    ["Lợi ích/năm", "≈ 79 triệu đồng"],
    ["Chi phí thực hiện (cữ gá, vòi khí, đầu hàn)", "≈ 25 triệu đồng"],
    [{ text: "Lợi ích ròng năm đầu", options: { bold: true } }, { text: "≈ 54 triệu đồng", options: { bold: true, color: T.accent5 } }],
  ];
  table(s, rows, { colW: [4.6, 2.2], y: 1.55, fontSize: 14, rowH: 0.62 });
  card(s, 7.7, 1.55, 5.0, 4.75, "Kế hoạch theo dõi khi bàn giao", [
    "KPI: % rò màng trên Line 2, theo ngày",
    "Người theo dõi: trưởng ca, báo cáo tại họp đầu ca",
    "Ngưỡng cảnh báo: > 0,58% trong 2 ngày liên tiếp",
    "Hành động: kiểm tra centerline & đầu hàn theo OPL",
    "Thời gian theo dõi: 6–12 tháng",
  ], T.accent5, { bodySize: 15 });
}
{
  const s = content("Nhân rộng và rút kinh nghiệm (SWOT)", "C", "Nhân rộng: Line 1 và các máy có cơ cấu tương tự có thể áp dụng centerline cữ phễu và cữ gá. SWOT của dự án giúp nhóm tự đánh giá quá trình thực hiện để làm tốt hơn ở dự án sau. Ví dụ minh họa.");
  const sw = [
    ["Điểm mạnh", ["Nhóm đa chức năng, họp đều", "Dữ liệu theo lane rõ ràng"], T.accent3],
    ["Điểm yếu", ["Thu thập dữ liệu lại mất 3 tuần", "Ca 3 ít tham gia"], T.accent6],
    ["Cơ hội", ["Nhân rộng sang Line 1", "Áp dụng cữ gá cho thay khuôn khác"], T.accent4],
    ["Thách thức", ["Thay đổi nhân sự vận hành", "Thời gian chờ phụ tùng"], T.accent2],
  ];
  sw.forEach((r, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    card(s, 0.6 + col * 3.75, 1.55 + row * 2.45, 3.55, 2.25, r[0], r[1], r[2], { bodySize: 15 });
  });
  card(s, 8.3, 1.55, 4.4, 4.7, "Mẹo nhân rộng", ["Lập danh sách máy/line có cơ cấu tương tự", "Chia sẻ Storyboard ở họp TPM", "Chuyển giao OPL & centerline", "Theo dõi KPI nơi nhân rộng", "Ghi nhận nhóm nhân rộng"], T.accent5, { bodySize: 15 });
}
{
  const s = content("Storyboard DMAIC: kể lại câu chuyện dự án", "C", "Storyboard là bản tóm tắt dự án 1–2 trang (A3), trình bày tại Toll gate cuối và dán tại bảng hoạt động của line. Mỗi ô dùng hình ảnh/biểu đồ chính của bước đó. Dùng mẫu White Belt A4/A3 của nhà máy.");
  const boxes = [
    ["D", "Vấn đề & mục tiêu", "Is/Is not, biểu đồ thời gian, mục tiêu SMART, nhóm"],
    ["M", "Vấn đề trọng tâm", "Pareto, phân tầng theo lane, lưu đồ, 5W1H"],
    ["A", "Nguyên nhân gốc", "Điều kiện cơ bản, xương cá, 5 Why, kiểm chứng"],
    ["I", "Giải pháp & kết quả", "Ma trận ưu tiên, 5W2H, trước/sau"],
    ["C", "Duy trì & nhân rộng", "SOP, OPL, centerline, lợi ích, SWOT"],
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
  const s = content("Bài tập tình huống: dự án của chính bạn", null, "Chia nhóm 4–5 người, mỗi nhóm chọn một vấn đề thật đang có tại dây chuyền (phế phẩm, dừng máy nhỏ, thời gian thay khuôn, hao hụt nguyên liệu…). Mỗi task 15–30 phút, trình bày nhanh 3 phút/nhóm. Dùng dữ liệu thật của nhà máy nếu có; nếu không, dùng bộ dữ liệu minh họa của lớp.");
  const rows = [
    HDR(["Task", "Bước", "Nội dung", "Công cụ"]),
    ["1–2", { text: "D", options: { bold: true, color: PH.D.color } }, "Mô tả vấn đề, vẽ dữ liệu lịch sử", "Is/Is not, biểu đồ thời gian"],
    ["3–4", { text: "D", options: { bold: true, color: PH.D.color } }, "Đặt mục tiêu SMART, lập nhóm và kế hoạch", "Công thức mục tiêu, Team charter"],
    ["5–7", { text: "M", options: { bold: true, color: PH.M.color } }, "Phân tầng, Pareto, phát biểu vấn đề trọng tâm", "Pareto, 5W1H"],
    ["8–9", { text: "A", options: { bold: true, color: PH.A.color } }, "Xương cá, 5 Why, kế hoạch kiểm chứng tại Gemba", "6M, 5 Why"],
    ["10–11", { text: "I", options: { bold: true, color: PH.I.color } }, "Ưu tiên giải pháp, lập kế hoạch hành động", "Tác động × Nỗ lực, 5W2H"],
    ["12", { text: "C", options: { bold: true, color: PH.C.color } }, "Soạn 1 OPL và kế hoạch theo dõi", "OPL, kế hoạch kiểm soát"],
  ];
  table(s, rows, { colW: [1.2, 1.0, 5.6, 4.3], y: 1.55, fontSize: 15, rowH: 0.68 });
}
{
  const s = content("Kiểm tra kiến thức (trước & sau khóa học)", null, "Đáp án: 1-B (Đối tượng + Giá trị + Thời hạn); 2-C (khôi phục điều kiện cơ bản); 3-A (Tác động cao – Nỗ lực thấp); 4-B (một biểu đồ xương cá cho mỗi vấn đề trọng tâm); 5-C (chuẩn hóa và đào tạo). Cho học viên làm đầu khóa và cuối khóa để đo mức tiến bộ.");
  const qs = [
    "1. Một mục tiêu đầy đủ gồm: (A) KPI + Người phụ trách  (B) Đối tượng + Giá trị + Thời hạn  (C) Vấn đề + Nguyên nhân",
    "2. Việc đầu tiên ở bước Analyse là: (A) Vẽ xương cá  (B) Hỏi 5 Why  (C) Khôi phục điều kiện cơ bản",
    "3. Trong ma trận Tác động × Nỗ lực, ưu tiên số 1 là: (A) Cao – Thấp  (B) Cao – Cao  (C) Thấp – Thấp",
    "4. Có 2 phát biểu vấn đề trọng tâm thì cần: (A) 1 xương cá chung  (B) 2 xương cá  (C) Không cần xương cá",
    "5. Cách tốt nhất để giữ kết quả lâu dài: (A) Nhắc nhở hằng ngày  (B) Thêm người kiểm tra  (C) Chuẩn hóa & đào tạo",
  ];
  s.addText(qs.map((q, i) => ({ text: q, options: { breakLine: i < qs.length - 1, paraSpaceAfter: 14 } })), { x: 0.6, y: 1.55, w: 12.1, h: 4.9, fontSize: 17, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
}
{
  const s = newSlide("DARK_TITLE");
  s.addText("Bắt đầu dự án White Belt của bạn", { placeholder: "title" });
  s.addText("Trong 2 tuần: chọn vấn đề, gặp Sponsor, lập Project charter và đăng ký Toll gate Define.\nNói bằng dữ liệu – Kiểm chứng tại hiện trường – Chuẩn hóa để duy trì.", { placeholder: "body" });
  ["D", "M", "A", "I", "C"].forEach((k, i) => {
    s.addShape(pres.shapes.OVAL, { x: 0.8 + i * 0.85, y: 1.2, w: 0.65, h: 0.65, fill: { color: PH[k].color }, line: { color: PH[k].color } });
    s.addText(k, { x: 0.8 + i * 0.85, y: 1.2, w: 0.65, h: 0.65, align: "center", valign: "middle", fontSize: 22, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace, isTextBox: true, margin: 0 });
  });
  s.addNotes("Tổng kết: mời học viên chia sẻ 1 điều học được và 1 vấn đề sẽ chọn làm dự án. Phát chứng nhận tham dự; chứng nhận White Belt chỉ cấp sau khi dự án qua Toll gate Control.");
}

(async () => {
  await pres.writeFile({ fileName: OUT });
  try {
    const { applyTheme } = require(process.env.APPLY_THEME || "./apply_theme.js");
    await applyTheme(OUT, THEME);
  } catch (e) { console.warn("applyTheme skipped:", e.message); }
  console.log("Wrote", OUT);
})();
