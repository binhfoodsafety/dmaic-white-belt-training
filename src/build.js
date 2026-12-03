// Bài giảng DMAIC White Belt – bản trực quan (ít chữ, nhiều hình), không nhãn hiệu, không tên người/khách hàng/mã PO
// Bối cảnh: nhà máy cà phê hòa tan sấy lạnh: rang → trích ly → cô đặc → bồn dịch đặc → tạo bọt (N2)
//           → cấp đông & nghiền → sấy thăng hoa → đóng gói
// Ví dụ từ sự cố thực tế của nhà máy (ẩn danh, số liệu làm tròn/minh họa) + best practice cập nhật.
// Icon: Tabler Icons (MIT). Ảnh: Wikimedia Commons (xem assets/img/credits.json và slide "Nguồn").
// Chạy: node src/build.js  → output/DMAIC_White_Belt_Training_VN.pptx
const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");
const sharp = require("sharp");

const ROOT = path.join(__dirname, "..");
const OUT_DIR = path.join(ROOT, "output");
fs.mkdirSync(OUT_DIR, { recursive: true });
const OUT = process.argv[2] ? path.resolve(process.argv[2]) : path.join(OUT_DIR, "DMAIC_White_Belt_Training_VN.pptx");
const ICON_DIR = path.join(ROOT, "node_modules", "@tabler", "icons", "icons", "outline");
const IMG_DIR = path.join(ROOT, "assets", "img");
const CREDITS = JSON.parse(fs.readFileSync(path.join(IMG_DIR, "credits.json"), "utf8"));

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
const GREY = "8A7B72";
const FOOT = "Đào tạo DMAIC White Belt  |  Cà phê hòa tan sấy lạnh  |  Trụ cột FI – TPM";
const PH = {
  D: { name: "DEFINE", vn: "Xác định", color: T.accent1, icon: "target" },
  M: { name: "MEASURE", vn: "Đo lường", color: T.accent2, icon: "chart-bar" },
  A: { name: "ANALYSE", vn: "Phân tích", color: T.accent3, icon: "zoom-question" },
  I: { name: "IMPROVE", vn: "Cải tiến", color: T.accent4, icon: "bulb" },
  C: { name: "CONTROL", vn: "Kiểm soát", color: T.accent5, icon: "shield-check" },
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
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.2, w: 6.4, h: 1.6, fontFace: THEME.headFontFace, fontSize: 44, bold: true, color: "FFFFFF", valign: "bottom", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.95, w: 6.4, h: 2.0, fontFace: THEME.bodyFontFace, fontSize: 20, color: "E8D9CC", valign: "top" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "DIVIDER",
  background: { color: T.dk1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 4.6, y: 1.9, w: 8.1, h: 1.3, fontFace: THEME.headFontFace, fontSize: 40, bold: true, color: "FFFFFF", valign: "bottom", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 4.6, y: 3.35, w: 8.1, h: 2.6, fontFace: THEME.bodyFontFace, fontSize: 22, color: "E8D9CC", valign: "top" }, text: "" } },
    { text: { text: FOOT, options: { x: 0.6, y: 7.0, w: 9, h: 0.3, fontSize: 10, color: "B9A79A", isTextBox: true, margin: 0 } } },
  ],
  slideNumber: { x: 12.3, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: "B9A79A", align: "right" },
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: "FFFFFF" },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.35, w: 11.0, h: 0.85, fontFace: THEME.headFontFace, fontSize: 30, bold: true, color: T.dk1, valign: "middle", align: "left", margin: 0 }, text: "" } },
    { text: { text: FOOT, options: { x: 0.6, y: 7.0, w: 9, h: 0.3, fontSize: 10, color: GREY, isTextBox: true, margin: 0 } } },
  ],
  slideNumber: { x: 12.3, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: GREY, align: "right" },
});

// ---------- Helpers ----------
let currentSection = "";
function section(title) { pres.addSection({ title }); currentSection = title; }
function newSlide(master) { return pres.addSlide({ masterName: master, sectionTitle: currentSection }); }
function txt(s, text, o) { s.addText(text, Object.assign({ isTextBox: true, margin: 0, color: T.dk2, fontSize: 16 }, o)); }

const _ic = {};
async function iconData(name, color) {
  const k = name + color;
  if (!_ic[k]) {
    const svg = fs.readFileSync(path.join(ICON_DIR, name + ".svg"), "utf8")
      .replace(/currentColor/g, "#" + color).replace('width="24"', 'width="256"').replace('height="24"', 'height="256"');
    _ic[k] = "image/png;base64," + (await sharp(Buffer.from(svg)).png().toBuffer()).toString("base64");
  }
  return _ic[k];
}
async function icon(s, name, x, y, d, color) { s.addImage({ data: await iconData(name, color), x, y, w: d, h: d, altText: name }); }
async function iconCircle(s, name, x, y, d, bg, fg = "FFFFFF") {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: bg }, line: { color: bg } });
  await icon(s, name, x + d * 0.22, y + d * 0.22, d * 0.56, fg);
}
async function photo(s, key, x, y, w, h, position = "attention") {
  const f = CREDITS[key].file;
  const buf = await sharp(path.join(IMG_DIR, f)).resize(Math.round(w * 160), Math.round(h * 160), { fit: "cover", position }).jpeg({ quality: 82 }).toBuffer();
  s.addImage({ data: "image/jpeg;base64," + buf.toString("base64"), x, y, w, h, altText: CREDITS[key].title });
}

async function badge(s, key) { await iconCircle(s, PH[key].icon, 12.05, 0.4, 0.75, PH[key].color); }
async function content(title, key, notes) {
  const s = newSlide("CONTENT");
  s.addText(title, { placeholder: "title" });
  if (key) await badge(s, key);
  if (notes) s.addNotes(notes);
  return s;
}
function card(s, x, y, w, h, fill = T.lt2) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { color: fill } });
}
// Ô: icon tròn + tiêu đề + 1 dòng mô tả
async function tile(s, x, y, w, h, ic, color, head, sub, o = {}) {
  card(s, x, y, w, h, o.fill);
  await iconCircle(s, ic, x + (w - 0.9) / 2, y + 0.25, 0.9, color);
  txt(s, head, { x: x + 0.15, y: y + 1.25, w: w - 0.3, h: 0.75, fontSize: o.headSize || 17, bold: true, color: o.headColor || color, align: "center", valign: "top" });
  if (sub) txt(s, sub, { x: x + 0.15, y: y + 1.95, w: w - 0.3, h: h - 2.05, fontSize: o.subSize || 14, align: "center", valign: "top" });
}
// Hàng: icon + chữ đậm + chữ thường
async function row(s, x, y, w, ic, color, head, sub, o = {}) {
  const d = o.d || 0.7, hw = o.hw || 4.2;
  await iconCircle(s, ic, x, y, d, color);
  txt(s, head, { x: x + d + 0.25, y: y - 0.05, w: hw, h: d + 0.1, fontSize: o.headSize || 18, bold: true, color: T.dk1, valign: "middle" });
  if (sub) txt(s, sub, { x: x + d + 0.35 + hw, y: y - 0.05, w: w - hw - d - 0.35, h: d + 0.1, fontSize: o.subSize || 15, valign: "middle" });
}
async function bar(s, ic, label, color, fill, text, y = 6.05, h = 0.75) {
  card(s, 0.6, y, 12.1, h, fill);
  await icon(s, ic, 0.8, y + (h - 0.42) / 2, 0.42, color);
  s.addText([{ text: label + " ", options: { bold: true, color } }, { text }], { x: 1.4, y, w: 11.1, h, fontSize: 15, color: T.dk2, valign: "middle", isTextBox: true, margin: 0 });
}
const realCase = (s, text, y, h) => bar(s, "building-factory-2", "Tại nhà máy:", T.accent6, "FBEFEA", text, y, h);
const tip = (s, text, y, h) => bar(s, "bulb", "Best practice:", T.accent3, "E3EFEC", text, y, h);

const HDR = (cols, color) => cols.map((c) => ({ text: c, options: { bold: true, color: "FFFFFF", fill: { color: color || T.dk1 }, fontSize: 14 } }));
function table(s, rows, o) {
  s.addTable(rows, Object.assign({ x: 0.6, y: 1.5, w: 12.1, fontSize: 15, color: T.dk2, border: { type: "solid", pt: 0.75, color: "D6CCC5" }, valign: "middle", margin: 0.08 }, o));
}
async function divider(key, question, output, notes) {
  const p = PH[key];
  const s = newSlide("DIVIDER");
  s.addShape(pres.shapes.OVAL, { x: 0.9, y: 1.7, w: 3.0, h: 3.0, fill: { color: p.color }, line: { color: p.color } });
  txt(s, key, { x: 0.9, y: 1.7, w: 3.0, h: 3.0, align: "center", valign: "middle", fontSize: 110, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace });
  s.addText(`${p.name} – ${p.vn}`, { placeholder: "title" });
  s.addText([
    { text: question, options: { bold: true, color: "FFFFFF", fontSize: 26, breakLine: true } },
    { text: " ", options: { breakLine: true, fontSize: 10 } },
    { text: "Kết quả: ", options: { bold: true, color: T.accent2 } },
    { text: output },
  ], { placeholder: "body" });
  if (notes) s.addNotes(notes);
}
function bigNum(s, x, y, w, num, label, color, size = 44) {
  txt(s, num, { x, y, w, h: 0.9, fontSize: size, bold: true, color, fontFace: THEME.headFontFace });
  txt(s, label, { x, y: y + 0.9, w, h: 0.5, fontSize: 15 });
}
const AXIS = {
  catAxisLabelColor: "6B5D55", valAxisLabelColor: "6B5D55", catAxisLabelFontSize: 12, valAxisLabelFontSize: 12,
  catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
  titleFontSize: 14, titleColor: T.dk1, titleFontFace: "+mn-lt", legendFontSize: 12, legendFontFace: "+mn-lt",
};
function dmaicDots(s, x, y) {
  ["D", "M", "A", "I", "C"].forEach((k, i) => {
    s.addShape(pres.shapes.OVAL, { x: x + i * 0.85, y, w: 0.65, h: 0.65, fill: { color: PH[k].color }, line: { color: PH[k].color } });
    txt(s, k, { x: x + i * 0.85, y, w: 0.65, h: 0.65, align: "center", valign: "middle", fontSize: 22, bold: true, color: "FFFFFF", fontFace: THEME.headFontFace });
  });
}
function arrow(s, x, y, w = 0.2, h = 0.35) { s.addShape(pres.shapes.RIGHT_ARROW, { x, y, w, h, fill: { color: GREY }, line: { color: GREY } }); }

async function main() {
  // =====================================================================
  // MỞ ĐẦU
  // =====================================================================
  section("Mở đầu");
  {
    const s = newSlide("DARK_TITLE");
    await photo(s, "instant_coffee", 7.6, 0, 5.73, 7.5);
    dmaicDots(s, 0.8, 1.2);
    s.addText("DMAIC White Belt", { placeholder: "title" });
    s.addText("Để sự cố không quay lại lần thứ hai\n\nNhà máy cà phê hòa tan sấy lạnh  |  Trụ cột FI – TPM", { placeholder: "body" });
    s.addNotes("Khóa thực hành 2 ngày, có 1 buổi xuống xưởng. Mọi ví dụ lấy từ sự cố thật của nhà máy (đã ẩn tên người, khách hàng, mã lô; số liệu làm tròn). Cuối khóa mỗi nhóm chọn một sự cố lặp lại để làm dự án thật.");
  }
  {
    const s = await content("Nghe có quen không?", null, "Hỏi lớp: ai nghe những câu này trong tuần qua? Mời 2–3 người kể một sự cố 'quen mặt'. Dẫn dắt: không phải RCA kém, mà sự cố lặp lại cần cách làm có hệ thống hơn – đó là DMAIC. Số liệu: 74 hồ sơ RCA trong 12 tháng, 49 là chất lượng.");
    const qs = ["Lại out density… chắc ca đêm chỉnh N2 sai.", "Đã đào tạo lại rồi, tháng sau lỗi vẫn quay lại.", "Có kết quả QC thì hàng đã sấy xong 4 tiếng rồi."];
    for (let i = 0; i < 3; i++) {
      const y = 1.55 + i * 1.5;
      card(s, 0.6, y, 7.4, 1.25);
      await icon(s, "message-circle", 0.85, y + 0.32, 0.6, T.accent2);
      txt(s, qs[i], { x: 1.7, y, w: 6.1, h: 1.25, fontSize: 19, italic: true, color: T.dk1, valign: "middle" });
    }
    bigNum(s, 8.7, 1.45, 4, "74", "hồ sơ RCA / 12 tháng", T.accent1, 52);
    bigNum(s, 8.7, 3.0, 4, "2/3", "là sự cố chất lượng", T.accent2, 52);
    bigNum(s, 8.7, 4.55, 4, "3+", "lỗi lặp lại cùng nguyên nhân", T.accent6, 52);
    txt(s, "DMAIC: tìm vì sao lỗi quay lại – và chặn dứt điểm.", { x: 0.6, y: 6.2, w: 12.1, h: 0.5, fontSize: 19, bold: true, color: T.accent1 });
  }
  {
    const s = await content("Hành trình hạt cà phê – và nơi sự cố hay xảy ra", null, "Số trong vòng đỏ = số hồ sơ RCA chất lượng 12 tháng theo dạng lỗi (tổng 49): bao bì/nhãn/kho 10, density 8, ẩm/vón/2 màu 8, nhiễm chéo khi chuyển đổi 6, màu/hương/acidity 6, vi sinh 5, vật thể lạ 4, thiết bị khác 2. Hỏi lớp: công đoạn của anh chị nằm ở đâu trên bản đồ?");
    const st = [
      ["roasted_beans", "Rang & trích ly", "Màu, hương", 6],
      [null, "Cô đặc & dịch đặc", "Vi sinh", 5, "droplet"],
      ["n2_cylinder", "Tạo bọt (N2)", "Density", 8],
      [null, "Cấp đông & nghiền", "Vật thể lạ", 4, "snowflake"],
      ["freeze_dryer", "Sấy thăng hoa", "Ẩm, 2 màu", 8],
      ["granule_sem", "QC & đóng gói", "Bao bì, nhãn", 10],
    ];
    const w = 1.88, gap = 0.164;
    for (let i = 0; i < st.length; i++) {
      const [img, name, issue, n, ic] = st[i];
      const x = 0.6 + i * (w + gap), y = 1.55;
      if (img) await photo(s, img, x, y, w, 2.1);
      else { card(s, x, y, w, 2.1, i === 1 ? "E9DED6" : "E3E9F1"); await icon(s, ic, x + w / 2 - 0.55, y + 0.5, 1.1, i === 1 ? T.accent1 : T.accent4); }
      if (i < st.length - 1) arrow(s, x + w + 0.01, y + 0.88, 0.15, 0.34);
      txt(s, name, { x, y: 3.75, w, h: 0.6, fontSize: 15, bold: true, color: T.dk1, align: "center", valign: "top" });
      s.addShape(pres.shapes.OVAL, { x: x + w / 2 - 0.45, y: 4.45, w: 0.9, h: 0.9, fill: { color: T.accent6 }, line: { color: T.accent6 } });
      txt(s, String(n), { x: x + w / 2 - 0.45, y: 4.45, w: 0.9, h: 0.9, fontSize: 26, bold: true, color: "FFFFFF", align: "center", valign: "middle", fontFace: THEME.headFontFace });
      txt(s, issue, { x, y: 5.45, w, h: 0.45, fontSize: 15, color: T.accent6, bold: true, align: "center" });
    }
    txt(s, "Vòng đỏ = số RCA chất lượng / 12 tháng (49 hồ sơ). Nhiễm chéo khi chuyển đổi (6) xảy ra ở nhiều công đoạn.", { x: 0.6, y: 6.2, w: 12.1, h: 0.45, fontSize: 14, italic: true, color: GREY });
  }
  {
    const s = await content("Sau 2 ngày, anh chị sẽ…", null, "An toàn khi xuống xưởng: bảo hộ, GMP, không mang đồ rời (đèn pin, bút…) vào khu sản phẩm hở, cẩn thận nước nóng/hơi ở trích ly, mặc ấm và đi theo cặp trong phòng lạnh. Nội quy: đúng giờ, điện thoại im lặng, nói bằng dữ liệu.");
    const g = [["school", "Hiểu", "DMAIC khác RCA nhanh", T.accent1], ["tool", "Dùng được", "8 công cụ cơ bản", T.accent2], ["users", "Dẫn dắt", "1 dự án thật", T.accent3], ["shield-check", "Giữ được", "lỗi không quay lại", T.accent5]];
    for (let i = 0; i < 4; i++) await tile(s, 0.6 + i * 3.05, 1.5, 2.85, 2.65, g[i][0], g[i][3], g[i][1], g[i][2], { headSize: 20, subSize: 15 });
    const days = [["Ngày 1", "Sự cố nhà máy · DEFINE · MEASURE", T.accent1], ["Ngày 2", "Xuống xưởng · ANALYSE · IMPROVE · CONTROL", T.accent3]];
    for (let i = 0; i < 2; i++) {
      const y = 4.45 + i * 0.85;
      s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y, w: 1.6, h: 0.7, fill: { color: days[i][2] }, line: { color: days[i][2] } });
      txt(s, days[i][0], { x: 0.6, y, w: 1.6, h: 0.7, fontSize: 17, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
      txt(s, days[i][1], { x: 2.4, y, w: 10.3, h: 0.7, fontSize: 18, valign: "middle", color: T.dk1 });
    }
    await bar(s, "alert-triangle", "An toàn:", T.accent6, "FBEFEA", "bảo hộ & GMP · không mang đồ rời vào khu sản phẩm hở · đi theo cặp trong phòng lạnh", 6.2, 0.6);
  }

  // =====================================================================
  // 1. DMAIC LÀ GÌ
  // =====================================================================
  section("1. DMAIC là gì");
  {
    const s = await content("DMAIC = 5 câu hỏi đơn giản", null, "Nhớ 5 câu hỏi, không cần nhớ tên tiếng Anh. RCA nhanh xử lý 1 sự cố; DMAIC nhìn dữ liệu nhiều tháng để tìm nguyên nhân chung của sự cố lặp lại. Công cụ: D – Is/Is not, biểu đồ thời gian, charter; M – check-sheet, Pareto, lưu đồ; A – Gemba, xương cá, 5 Why; I – ma trận ưu tiên, 5W2H; C – SOP, OPL, poka-yoke.");
    const q = { D: "Vấn đề là gì, lớn cỡ nào?", M: "Ở đâu, khi nào nhiều nhất?", A: "Tại sao? Bằng chứng đâu?", I: "Làm gì để hết?", C: "Giữ thế nào?" };
    const keys = ["D", "M", "A", "I", "C"];
    for (let i = 0; i < 5; i++) {
      const p = PH[keys[i]], x = 0.6 + i * 2.47;
      s.addShape(pres.shapes.CHEVRON, { x, y: 1.6, w: 2.4, h: 1.0, fill: { color: p.color }, line: { color: p.color } });
      txt(s, p.name, { x: x + 0.35, y: 1.6, w: 1.75, h: 1.0, align: "center", valign: "middle", fontSize: 15, bold: true, color: "FFFFFF" });
      await iconCircle(s, p.icon, x + 0.6, 3.0, 1.1, p.color);
      txt(s, q[keys[i]], { x: x + 0.05, y: 4.3, w: 2.25, h: 1.2, fontSize: 19, bold: true, color: p.color, align: "center", valign: "top" });
    }
    await bar(s, "refresh", "Chưa đạt?", T.accent6, "FBEFEA", "quay lại Measure / Analyse – đó là bình thường.", 6.0, 0.65);
  }
  {
    const s = await content("Không phải chuyện gì cũng cần DMAIC", null, "Nguyên nhân rõ: sửa ngay. Lặp lại, nguyên nhân chưa rõ, trong 1 công đoạn: White Belt. Nhiều nguồn, nhiều công đoạn: Yellow/Green Belt. Lộ trình tham khảo: WB 2 ngày + 1 dự án; YB +3 ngày; GB +5–8 ngày, có lợi ích tài chính.");
    const lv = [
      ["hand-stop", "Sửa ngay", "Đèn pin rơi vào máy nghiền → dùng đèn đội đầu", T.accent2],
      ["target", "White Belt", "Out density sau chuyển đổi PO", T.accent1],
      ["hierarchy", "Yellow Belt", "Ẩm, vón, 2 màu sau sự cố sấy", T.accent4],
      ["brain", "Green / Black Belt", "Vi sinh dịch đặc (nhiều nguồn)", T.accent5],
    ];
    for (let i = 0; i < 4; i++) {
      const w = 4.0 + i * 1.5, y = 1.6 + i * 1.2;
      s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y, w, h: 1.0, fill: { color: lv[i][3] }, line: { color: lv[i][3] } });
      await icon(s, lv[i][0], 0.8, y + 0.2, 0.6, "FFFFFF");
      txt(s, lv[i][1], { x: 1.6, y, w: w - 1.1, h: 1.0, fontSize: 18, bold: true, color: "FFFFFF", valign: "middle" });
      txt(s, lv[i][2], { x: 0.6 + w + 0.25, y, w: 12.1 - w - 0.25, h: 1.0, fontSize: 16, valign: "middle" });
    }
    txt(s, "Nguyên nhân càng phức tạp → bậc càng cao", { x: 0.6, y: 6.45, w: 8, h: 0.4, fontSize: 14, italic: true, color: GREY });
  }
  {
    const s = await content("5 thói quen của nhà máy giải quyết sự cố giỏi", null,
      "Tổng hợp best practice cập nhật (nguồn ở slide cuối):\n" +
      "1) Gemba/Toyota Kata: xem quy trình thật trước khi đặt mục tiêu.\n" +
      "2) HOP: 'lỗi do vận hành' là triệu chứng; đào tạo lại chỉ là biện pháp tạm.\n" +
      "3) Chuyển đổi trong ngành thực phẩm: đo đến đơn vị đạt đầu tiên; tổn thất khởi động là KPI riêng; thông số chuẩn cho từng sản phẩm.\n" +
      "4) Dữ liệu/AI: tìm tương quan nhanh, nhưng tương quan chưa phải nguyên nhân.\n" +
      "5) Coaching Kata: quản lý hỏi 5 câu thay vì đưa đáp án, ~10 phút mỗi ngày.");
    const hb = [
      ["walk", "Đi xem trước, kết luận sau", T.accent3],
      ["user-question", "“Lỗi do người” chưa phải gốc", T.accent6],
      ["arrows-exchange", "Đo chuyển đổi đến pallet đạt đầu", T.accent2],
      ["device-desktop-analytics", "Máy tìm, người kiểm chứng", T.accent4],
      ["message-circle", "Hỏi thay vì bảo", T.accent5],
    ];
    for (let i = 0; i < 5; i++) {
      await tile(s, 0.6 + i * 2.47, 1.7, 2.3, 2.7, hb[i][0], hb[i][2], hb[i][1], null, { headSize: 18 });
      txt(s, String(i + 1), { x: 0.6 + i * 2.47 + 0.15, y: 1.75, w: 0.5, h: 0.5, fontSize: 18, bold: true, color: GREY });
    }
    await tip(s, "mỗi thói quen sẽ gặp lại ở bước tương ứng trong khóa học.", 4.85, 0.65);
  }

  // =====================================================================
  // 2. DEFINE
  // =====================================================================
  section("2. DEFINE");
  await divider("D", "Vấn đề là gì, lớn cỡ nào?", "Project charter 1 trang được Sponsor ký.",
    "Tình huống xuyên suốt: thành phẩm sấy lạnh out density (> 240 g/L, ngưỡng nội bộ), lặp lại nhiều lần trong năm, phần lớn sau chuyển đổi PO sang dịch có độ khô (TS) khác. Số liệu làm tròn để minh họa.");
  {
    const s = await content("Khoanh vùng: LÀ – KHÔNG PHẢI", "D", "Cột 'Không phải' quan trọng không kém: lỗi KHÔNG xảy ra khi chạy ổn định cùng PO → nghi vấn ở lúc chuyển đổi. Thêm: không phụ thuộc quy cách đóng gói; xảy ra cả 3 ca, ca đêm nhiều hơn. Làm bài này cùng vận hành, tại xưởng.");
    const rows = [
      ["Cái gì?", "Density 241–248 g/L", "Không phải ẩm, màu", "coffee"],
      ["Ở đâu?", "Khu tạo bọt", "Không phải buồng sấy", "map-pin"],
      ["Khi nào?", "2–6 giờ sau chuyển đổi PO", "Không khi chạy ổn định", "clock"],
      ["Bao nhiêu?", "6,0 tấn/tháng", "Tháng tốt nhất 1,0 tấn", "scale"],
    ];
    txt(s, "LÀ", { x: 3.2, y: 1.45, w: 4.6, h: 0.5, fontSize: 18, bold: true, color: T.accent1 });
    txt(s, "KHÔNG PHẢI", { x: 8.1, y: 1.45, w: 4.6, h: 0.5, fontSize: 18, bold: true, color: GREY });
    for (let i = 0; i < 4; i++) {
      const y = 2.0 + i * 1.0;
      await iconCircle(s, rows[i][3], 0.6, y + 0.05, 0.7, T.accent1);
      txt(s, rows[i][0], { x: 1.5, y, w: 1.6, h: 0.8, fontSize: 17, bold: true, color: T.dk1, valign: "middle" });
      card(s, 3.2, y, 4.7, 0.8, "F6E7DE");
      txt(s, rows[i][1], { x: 3.4, y, w: 4.4, h: 0.8, fontSize: 17, color: T.dk1, valign: "middle" });
      card(s, 8.1, y, 4.6, 0.8);
      txt(s, rows[i][2], { x: 8.3, y, w: 4.3, h: 0.8, fontSize: 17, color: GREY, valign: "middle" });
    }
    await tip(s, "điền bảng tại xưởng – bằng điều mình thấy, không phải điều mình nghĩ.", 6.1, 0.6);
  }
  {
    const s = await content("Vẽ ra để thấy – rồi đặt mục tiêu", "D", "Biểu đồ thời gian: có tiêu đề, đơn vị, mốc so sánh. Đỉnh tháng 4 và 12 trùng các tháng nhiều PO ngắn. Mục tiêu = Hiện trạng – (% giảm × Khoảng cách) = 6,0 – 50% × (6,0 – 1,0) = 3,5. Mục tiêu đủ: Cái gì + Bao nhiêu + Khi nào (SMART). Số liệu minh họa.");
    const months = ["T1", "T2", "T3", "T4", "T5", "T6", "T7", "T8", "T9", "T10", "T11", "T12"];
    s.addChart(pres.charts.LINE, [
      { name: "Out density (tấn)", labels: months, values: [2.1, 4.1, 6.4, 8.3, 5.2, 7.0, 4.8, 6.5, 5.9, 7.2, 6.1, 8.4] },
      { name: "Tháng tốt nhất", labels: months, values: months.map(() => 1.0) },
    ], Object.assign({}, AXIS, {
      x: 0.6, y: 1.45, w: 7.4, h: 5.2, chartColors: [T.accent1, T.accent3], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7,
      showTitle: true, title: "Out density theo tháng (tấn)", showLegend: true, legendPos: "b",
      valGridLine: { color: "E5DDD8", size: 0.5 }, catGridLine: { style: "none" }, valAxisMinVal: 0, valAxisLabelFormatCode: "0",
    }));
    bigNum(s, 8.5, 1.45, 2.0, "6,0", "hiện trạng", T.accent1);
    arrow(s, 10.35, 1.7, 0.6, 0.45);
    bigNum(s, 11.1, 1.45, 1.8, "3,5", "mục tiêu", T.accent4);
    card(s, 8.5, 3.3, 4.2, 3.35, T.dk1);
    await icon(s, "target", 8.75, 3.5, 0.6, T.accent2);
    txt(s, "Giảm out density từ 6,0 xuống 3,5 tấn/tháng trước 30/09", { x: 8.75, y: 4.2, w: 3.75, h: 1.4, fontSize: 19, bold: true, color: "FFFFFF", valign: "top" });
    txt(s, "Cái gì + Bao nhiêu + Khi nào", { x: 8.75, y: 5.9, w: 3.75, h: 0.45, fontSize: 14, italic: true, color: T.accent2 });
  }
  {
    const s = await content("Project charter 1 trang", "D", "Charter là 'hợp đồng' giữa nhóm và Sponsor. Lợi ích dùng chi phí xử lý GIẢ ĐỊNH 10.000 đ/kg: 2,5 tấn/tháng × 12 × 10.000 đ/kg ≈ 300 triệu đ/năm – thay bằng số thật cùng Tài chính. Vai trò: Sponsor chọn đề tài, cấp người, gỡ vướng, duyệt Toll gate; trưởng nhóm dẫn nhóm; coach FI hỏi đúng câu, không làm thay; chủ quy trình nhận bàn giao. Toll gate Define: có dữ liệu? mục tiêu đủ 3 phần? lợi ích có cơ sở? nhóm đủ người làm thật? lịch họp rõ?");
    const el = [
      ["alert-triangle", "Vấn đề", "6,0 t/tháng out density", T.accent1],
      ["target", "Mục tiêu", "3,5 t/tháng trước 30/09", T.accent1],
      ["map-pin", "Phạm vi", "Bồn dịch đặc → tạo bọt", T.accent2],
      ["cash", "Lợi ích (giả định)", "≈ 300 triệu đ/năm", T.accent3],
      ["users", "Nhóm 5 người", "Quy trình · leadman · cô đặc · QC · coach", T.accent4],
      ["calendar", "12 tuần", "D2 · M3 · A3 · I4 · C3", T.accent5],
    ];
    for (let i = 0; i < 6; i++) {
      const col = i % 3, r = Math.floor(i / 3), x = 0.6 + col * 4.1, y = 1.55 + r * 2.5;
      card(s, x, y, 3.85, 2.25);
      await iconCircle(s, el[i][0], x + 0.25, y + 0.3, 0.8, el[i][3]);
      txt(s, el[i][1], { x: x + 1.25, y: y + 0.3, w: 2.45, h: 0.8, fontSize: 18, bold: true, color: el[i][3], valign: "middle" });
      txt(s, el[i][2], { x: x + 0.25, y: y + 1.25, w: 3.4, h: 0.85, fontSize: 17, color: T.dk1, valign: "top" });
    }
    txt(s, "Sponsor ký → qua Toll gate Define", { x: 0.6, y: 6.5, w: 12.1, h: 0.4, fontSize: 15, italic: true, color: T.accent1 });
  }

  // =====================================================================
  // 3. MEASURE
  // =====================================================================
  section("3. MEASURE");
  await divider("M", "Lỗi xảy ra ở đâu, khi nào nhiều nhất?", "1–2 câu vấn đề trọng tâm.",
    "Measure: thu dữ liệu, chia nhỏ theo tình huống vận hành/ca/TS, vẽ Pareto, xem lưu đồ, viết vấn đề trọng tâm. Mỗi vấn đề trọng tâm có một xương cá riêng.");
  {
    const s = await content("Ghi ngay khi xảy ra: check-sheet", "M", "Phiếu ghi được trong 1 phút giữa ca. Kế hoạch 5W1H: ghi TS sau bồn melting, % valve N2, density foaming, density từng pallet; vận hành tạo bọt ghi, QC xác nhận; 6 tuần. Kiểm tra thiết bị đo trước khi tin số liệu: từng có acidity 'out' do điện cực máy chuẩn độ hỏng, và TS nhập tay sai vào SCADA làm thiếu hương. Số liệu minh họa.");
    const d = [["Chuyển đổi PO", [9, 7, 12]], ["Khởi động PO", [5, 4, 6]], ["Dry mix hàng lỗi", [6, 2, 1]], ["Chạy ổn định", [1, 2, 1]]];
    const rows = [HDR(["Pallet out – 6 tuần", "Ca 1", "Ca 2", "Ca 3", "Tổng"], T.accent2)];
    d.forEach((r) => rows.push([{ text: r[0], options: { bold: true } }, ...r[1].map((v) => ({ text: String(v), options: { align: "center", fill: { color: v >= 6 ? "F0C9A8" : v >= 4 ? "F8E6D8" : "FFFFFF" }, bold: v >= 6 } })), { text: String(r[1].reduce((a, b) => a + b, 0)), options: { align: "center", bold: true } }]));
    table(s, rows, { colW: [2.6, 1.2, 1.2, 1.2, 1.2], y: 1.6, w: 7.4, fontSize: 16, rowH: 0.62 });
    s.addChart(pres.charts.DOUGHNUT, [{ name: "Pallet", labels: ["Chuyển đổi + khởi động", "Khác"], values: [43, 13] }], {
      x: 8.3, y: 1.4, w: 4.4, h: 3.6, holeSize: 62, chartColors: [T.accent1, "E5DDD8"], showLegend: false, showValue: false, showPercent: false, showTitle: false, dataBorder: { pt: 1, color: "FFFFFF" },
    });
    txt(s, "77%", { x: 8.3, y: 2.75, w: 4.4, h: 0.9, fontSize: 40, bold: true, color: T.accent1, align: "center", fontFace: THEME.headFontFace });
    txt(s, "do chuyển đổi + khởi động PO", { x: 8.3, y: 5.0, w: 4.4, h: 0.5, fontSize: 16, bold: true, color: T.dk1, align: "center" });
    await realCase(s, "acidity báo “out” nhưng điện cực máy chuẩn độ đã hỏng → kiểm tra thiết bị đo trước khi tin số.", 6.0, 0.65);
  }
  {
    const s = await content("Pareto: dồn sức vào vài cột lớn nhất", "M", "Nguyên tắc 80/20. Sắp giảm dần, có đường tích lũy %. Dùng đơn vị tổn thất (tấn, tiền). Dry mix hàng lỗi (cột 3) xử lý song song bằng quy tắc dry mix. Chia nhỏ tiếp cột 1 theo mức thay đổi TS. Số liệu làm tròn từ hồ sơ RCA density 6 tháng.");
    const labels = ["Chuyển đổi PO", "Khởi động PO", "Dry mix lỗi", "Gián đoạn đo", "Thiết bị", "Khác"];
    const vals = [19.5, 8.0, 5.0, 1.6, 1.2, 0.7];
    const total = vals.reduce((a, b) => a + b, 0);
    let acc = 0; const cum = vals.map((v) => Math.round(((acc += v) / total) * 100));
    s.addChart([
      { type: pres.charts.BAR, data: [{ name: "Tấn out density (6 tháng)", labels, values: vals }], options: { chartColors: [T.accent2], barGapWidthPct: 40, showValue: true, dataLabelPosition: "outEnd", dataLabelColor: T.dk2, dataLabelFontSize: 12, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "0.0" } },
      { type: pres.charts.LINE, data: [{ name: "Tích lũy %", labels, values: cum }], options: { chartColors: [T.accent1], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7, secondaryValAxis: true, secondaryCatAxis: true, showValue: true, dataLabelPosition: "t", dataLabelColor: T.accent1, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "0\"%\"" } },
    ], {
      x: 0.6, y: 1.45, w: 8.6, h: 5.3, barDir: "col",
      showTitle: true, title: "Out density theo tình huống (6 tháng, tấn)", titleFontSize: 14, titleColor: T.dk1, titleFontFace: "+mn-lt",
      showLegend: true, legendPos: "b", legendFontSize: 12, legendFontFace: "+mn-lt",
      valAxes: [
        { showValAxisTitle: false, valAxisMinVal: 0, valAxisLabelColor: "6B5D55", valAxisLabelFontSize: 11, valAxisLabelFontFace: "+mn-lt", valGridLine: { color: "E5DDD8", size: 0.5 } },
        { showValAxisTitle: false, valAxisMinVal: 0, valAxisMaxVal: 100, valAxisLabelColor: "6B5D55", valAxisLabelFontSize: 11, valAxisLabelFontFace: "+mn-lt", valGridLine: { style: "none" } },
      ],
      catAxes: [{ catAxisLabelColor: "6B5D55", catAxisLabelFontSize: 12, catAxisLabelFontFace: "+mn-lt" }, { catAxisHidden: true }],
    });
    bigNum(s, 9.6, 1.8, 3.1, "76%", "nằm ở 2 cột đầu", T.accent1, 60);
    await iconCircle(s, "arrows-exchange", 9.6, 4.0, 0.9, T.accent2);
    txt(s, "Tập trung vào lúc chuyển đổi", { x: 10.7, y: 3.95, w: 2.0, h: 1.0, fontSize: 17, bold: true, color: T.dk1, valign: "middle" });
  }
  {
    const s = await content("Soi kỹ lúc chuyển đổi PO", "M", "Chi tiết hóa bước trọng tâm: 5 bước con khi chuyển đổi tại bồn dịch đặc – tạo bọt. Bước đo TS và đặt N2 hay bị bỏ qua hoặc làm theo kinh nghiệm. Độ trễ: từ tạo bọt đến khi có kết quả density thành phẩm 4–5 giờ. Best practice SMED ngành thực phẩm: tính chuyển đổi đến khi ra hàng đạt đầu tiên; tổn thất khởi động nằm ở chất lượng nên rút ngắn thời gian thôi chưa đủ. Đặc thù sấy lạnh: hệ thống phản hồi rất chậm (vài giờ từ tạo bọt đến thành phẩm) → mỗi lần chỉnh density bọt chỉ một bước nhỏ và chờ đủ thời gian xem kết quả; chỉnh liên tục theo cảm giác sẽ làm dao động thêm.");
    const st = [["bucket", "Xả bồn melting"], ["droplet", "Nhận dịch mới"], ["flask", "Đo TS"], ["adjustments", "Đặt N2"], ["gauge", "Đo density foaming"]];
    for (let i = 0; i < 5; i++) {
      const x = 0.6 + i * 2.47, hot = i === 2 || i === 3;
      await tile(s, x, 1.55, 2.25, 2.4, st[i][0], hot ? T.accent6 : T.accent2, st[i][1], null, { headSize: 17, fill: hot ? "FBEFEA" : T.lt2, headColor: T.dk1 });
      if (i < 4) arrow(s, x + 2.27, 2.55, 0.18, 0.35);
      if (hot) txt(s, "hay bị bỏ qua", { x, y: 3.45, w: 2.25, h: 0.4, fontSize: 14, bold: true, color: T.accent6, align: "center" });
    }
    s.addShape(pres.shapes.LINE, { x: 1.05, y: 4.75, w: 11.2, h: 0, line: { color: T.dk2, width: 2, endArrowType: "triangle" } });
    const tl = [[0.7, "Tạo bọt", "0 giờ", "temperature-snow"], [6.2, "Sấy thăng hoa", "", "flame"], [11.2, "QC biết kết quả", "4–5 giờ sau", "microscope"]];
    for (const [x, a, b, ic] of tl) {
      await iconCircle(s, ic, x, 4.4, 0.7, T.dk2);
      txt(s, a, { x: x - 0.6, y: 5.15, w: 1.9, h: 0.4, fontSize: 15, bold: true, color: T.dk1, align: "center" });
      if (b) txt(s, b, { x: x - 0.6, y: 5.5, w: 1.9, h: 0.4, fontSize: 14, color: T.accent6, align: "center" });
    }
    await tip(s, "tính chuyển đổi đến pallet ĐẠT đầu tiên – hàng hỏng lúc khởi động cũng là tổn thất chuyển đổi.", 6.05, 0.65);
  }
  {
    const s = await content("Vấn đề trọng tâm trong 1 câu", "M", "Cấu trúc: Cái gì + Bao nhiêu + Khi nào + Ở đâu + Ai. 3,3 tấn/tháng ≈ 54% tổng out density. Mỗi vấn đề trọng tâm = 1 xương cá. Vấn đề trọng tâm #2 có thể là dry mix hàng lỗi tỷ lệ cao.");
    const parts = [["coffee", "Cái gì", "Out density"], ["scale", "Bao nhiêu", "3,3 t/tháng"], ["clock", "Khi nào", "2–6 h sau chuyển đổi"], ["map-pin", "Ở đâu", "Khu tạo bọt"], ["users", "Ai", "Cả 3 ca"]];
    for (let i = 0; i < 5; i++) await tile(s, 0.6 + i * 2.47, 1.5, 2.3, 2.6, parts[i][0], T.accent2, parts[i][1], parts[i][2], { headSize: 16, subSize: 16, headColor: T.accent2 });
    card(s, 0.6, 4.45, 12.1, 1.5, T.dk1);
    txt(s, "Tại khu tạo bọt, trung bình 3,3 tấn/tháng thành phẩm có density 241–248 g/L, trong 2–6 giờ đầu sau chuyển đổi PO sang dịch có TS khác, ở cả 3 ca.", { x: 0.9, y: 4.45, w: 11.5, h: 1.5, fontSize: 19, color: "FFFFFF", valign: "middle" });
    txt(s, "1 vấn đề trọng tâm = 1 xương cá", { x: 0.6, y: 6.2, w: 12.1, h: 0.4, fontSize: 15, italic: true, color: T.accent1 });
  }

  // =====================================================================
  // 4. ANALYSE
  // =====================================================================
  section("4. ANALYSE");
  await divider("A", "Tại sao? Bằng chứng ở đâu?", "Nguyên nhân gốc đã kiểm chứng tại xưởng.",
    "Analyse: xuống xưởng, khôi phục điều kiện cơ bản, rồi xương cá, 5 Why, kiểm chứng. Analyse và Improve thường lặp lại vài vòng.");
  {
    const s = await content("Xuống xưởng – đưa máy về chuẩn trước", "A", "Go & See: đứng xem trọn một lần chuyển đổi, đọc trend TS/valve N2/density trên SCADA, so mẫu đạt và không đạt, hỏi cả 3 ca 'chỉnh N2 dựa vào đâu?'. Điều kiện cơ bản từ hồ sơ RCA: lọc hệ phun dầu hương; gasket bộ trao đổi nhiệt; nước vệ sinh lọt vào hộp số; nắp đường hồi bụi bồn melting không kín; xả air sau emergency cooling. Với khu sấy lạnh: khe định lượng máy rải khay bị fines bám → khay đầy/vơi không đều (nguồn của wet spot); đá/tuyết ở cửa lock khay; kiểm tra rò chân không định kỳ; nhiệt độ dịch vào tạo bọt; khay chờ lâu ngoài lock bị ấm lên (bề mặt sáng màu, có thể chảy cục bộ). Với density: hiệu chuẩn cân, kiểm tra van N2, áp N2 ≥ 5 bar, cánh khuấy. Đo lại KPI rồi mới phân tích phần còn lại.");
    await photo(s, "roastery_worker", 0.6, 1.5, 5.2, 4.3);
    txt(s, "Đứng xem trọn 1 lần chuyển đổi · hỏi cả 3 ca", { x: 0.6, y: 5.85, w: 5.2, h: 0.35, fontSize: 13, italic: true, color: GREY });
    const bc = [["vacuum-cleaner", "Làm sạch", "khe rải khay bám fines"], ["snowflake", "Kiểm tra", "đá/tuyết ở cửa lock khay"], ["shield-check", "Làm kín", "rò chân không buồng sấy"], ["temperature", "Đúng nhiệt độ", "dịch vào tạo bọt 5 ± 2 °C"], ["adjustments", "Đúng áp", "N2 ≥ 5 bar"]];
    for (let i = 0; i < 5; i++) await row(s, 6.3, 1.55 + i * 0.88, 6.4, bc[i][0], T.accent3, bc[i][1], bc[i][2], { d: 0.65, hw: 1.9, headSize: 17, subSize: 15 });
    await realCase(s, "đèn pin cầm tay rơi vào máy nghiền – xuống xưởng mới thấy thiếu đèn đội đầu.", 6.25, 0.6);
  }
  {
    const s = await content("Nhìn kỹ: cùng là “2 màu” – nhưng là 2 bệnh", "A", "Ví dụ về đi xem tận nơi và chia nhỏ dữ liệu. Phiếu RCA ghi chung 'hàng 2 màu', nhưng lấy mẫu soi kỹ thì có 2 dạng: (1) hạt sáng lẫn hạt tối – sinh ra trong buồng sấy, do giai đoạn đầu sấy quá nhanh (các vùng gia nhiệt đầu quá nóng) → hạ nhiệt độ vài vùng đầu, có thể phải giảm công suất; (2) một hạt có cả mảng sáng và tối – sinh ra ở tạo bọt/cấp đông do bọt không ổn định, thấy được ngay trên hạt đông trước khi sấy → chỉnh làm lạnh sơ bộ, áp line tạo bọt/tốc độ thiết bị trao đổi nhiệt. Gộp chung 2 dạng vào một xương cá sẽ phân tích sai chỗ.");
    const cases = [
      ["Hạt sáng lẫn hạt tối", "Sinh ra ở: buồng sấy", "Giai đoạn đầu sấy quá nhanh", "Hạ nhiệt vài vùng gia nhiệt đầu", "freeze_dryer", false],
      ["Một hạt hai màu", "Sinh ra ở: tạo bọt & cấp đông", "Bọt không ổn định – thấy trước khi sấy", "Chỉnh làm lạnh sơ bộ / áp tạo bọt", "n2_cylinder", true],
    ];
    for (let k = 0; k < 2; k++) {
      const c = cases[k], x0 = 0.6 + k * 6.2, col = k ? T.accent2 : T.accent4;
      card(s, x0, 1.5, 5.9, 4.35);
      const pos = [[0, 0], [0.75, 0.1], [1.5, -0.05], [0.35, 0.7], [1.1, 0.75], [1.85, 0.65]];
      for (let j = 0; j < 6; j++) {
        const gx = x0 + 0.35 + pos[j][0], gy = 1.8 + pos[j][1], d = 0.62;
        if (!c[5]) {
          const f = j % 2 ? "C9A27E" : "4A2A1A";
          s.addShape(pres.shapes.OVAL, { x: gx, y: gy, w: d, h: d, fill: { color: f }, line: { color: "FFFFFF", width: 1 } });
        } else {
          s.addShape(pres.shapes.OVAL, { x: gx, y: gy, w: d, h: d, fill: { color: "4A2A1A" }, line: { color: "FFFFFF", width: 1 } });
          s.addShape(pres.shapes.PIE, { x: gx, y: gy, w: d, h: d, angleRange: [200 + j * 25, 20 + j * 25], fill: { color: "C9A27E" }, line: { color: "C9A27E", width: 0 } });
        }
      }
      await photo(s, c[4], x0 + 3.35, 1.7, 2.35, 1.5);
      txt(s, c[0], { x: x0 + 0.3, y: 3.3, w: 5.4, h: 0.55, fontSize: 21, bold: true, color: col });
      await row(s, x0 + 0.3, 3.95, 5.4, "map-pin", col, c[1], null, { d: 0.5, hw: 4.6, headSize: 16 });
      await row(s, x0 + 0.3, 4.55, 5.4, "zoom-question", col, c[2], null, { d: 0.5, hw: 4.6, headSize: 15 });
      await row(s, x0 + 0.3, 5.15, 5.4, "tool", col, c[3], null, { d: 0.5, hw: 4.6, headSize: 15 });
    }
    await tip(s, "soi mẫu trước khi vẽ xương cá – cùng tên lỗi có thể khác nguyên nhân gốc.", 6.05, 0.65);
  }
  {
    const s = await content("Lỗi nào sinh ra ở công đoạn nào?", "A", "Bản đồ quan hệ chất lượng – công đoạn theo nguyên lý công nghệ sấy lạnh (đơn giản hóa để dạy): density chủ yếu do tạo bọt (TS dịch, tỷ lệ khí/dịch), áp sấy ảnh hưởng nhẹ; màu do áp chân không khi sấy, cấp đông (thời gian, độ dày lớp) và tạo bọt; ẩm/wet spot do nhiệt các vùng gia nhiệt, khay quá đầy và TS dịch thấp; fines/bụi do độ dày lớp đông, máy nghiền/sàng và lúc phá chân không ở lock; độ hòa tan do tạo bọt, tốc độ cấp đông và hạt bị ấm lên trước khi vào chân không. Hương vị chủ yếu quyết định từ rang – trích ly – cô đặc; sấy lạnh chỉ giữ lại. Dùng bản đồ này để đặt 'đầu cá' đúng chỗ trước khi brainstorm. Quy luật hay dùng (số tham khảo, kiểm lại với thông số nhà máy): TS dịch +1% → density bọt cần hạ ~15 g/L; muốn thành phẩm đổi 5 g/L thì density bọt đổi khoảng 10–12 g/L; mỗi lần chỉnh một bước nhỏ và chờ đủ thời gian phản hồi.");
    const cols = [["bubble", "Tạo bọt"], ["snowflake", "Cấp đông"], ["grain", "Nghiền & rải khay"], ["flame", "Sấy thăng hoa"]];
    const rowsQ = [
      ["Density", [2, 1, 0, 1]],
      ["Màu", [1, 2, 0, 2]],
      ["Ẩm / wet spot", [1, 0, 2, 2]],
      ["Fines / bụi", [0, 2, 2, 1]],
      ["Độ hòa tan", [2, 2, 0, 1]],
    ];
    const X0 = 3.3, CW = 2.35, Y0 = 2.45, RH = 0.66;
    for (let c = 0; c < 4; c++) {
      await iconCircle(s, cols[c][0], X0 + c * CW + (CW - 0.6) / 2, 1.4, 0.6, T.accent4);
      txt(s, cols[c][1], { x: X0 + c * CW, y: 2.0, w: CW, h: 0.4, fontSize: 15, bold: true, color: T.dk1, align: "center" });
    }
    for (let r = 0; r < rowsQ.length; r++) {
      const y = Y0 + r * RH;
      const hi = r === 0;
      card(s, 0.6, y + 0.04, 12.1, RH - 0.08, hi ? "FBEFEA" : T.lt2);
      txt(s, rowsQ[r][0], { x: 0.8, y, w: 2.4, h: RH, fontSize: 17, bold: true, color: hi ? T.accent6 : T.dk1, valign: "middle" });
      for (let c = 0; c < 4; c++) {
        const v = rowsQ[r][1][c], cx = X0 + c * CW + CW / 2;
        if (v === 2) s.addShape(pres.shapes.OVAL, { x: cx - 0.2, y: y + RH / 2 - 0.2, w: 0.4, h: 0.4, fill: { color: T.accent1 }, line: { color: T.accent1 } });
        if (v === 1) s.addShape(pres.shapes.OVAL, { x: cx - 0.13, y: y + RH / 2 - 0.13, w: 0.26, h: 0.26, fill: { color: "FFFFFF" }, line: { color: T.accent1, width: 2 } });
      }
    }
    s.addShape(pres.shapes.OVAL, { x: 0.8, y: 5.88, w: 0.3, h: 0.3, fill: { color: T.accent1 }, line: { color: T.accent1 } });
    txt(s, "ảnh hưởng chính", { x: 1.2, y: 5.83, w: 2.2, h: 0.4, fontSize: 14 });
    s.addShape(pres.shapes.OVAL, { x: 3.4, y: 5.91, w: 0.24, h: 0.24, fill: { color: "FFFFFF" }, line: { color: T.accent1, width: 2 } });
    txt(s, "ảnh hưởng phụ", { x: 3.75, y: 5.83, w: 2.2, h: 0.4, fontSize: 14 });
    await realCase(s, "out density → bắt đầu ở khu tạo bọt (TS dịch, density bọt), chưa cần mở buồng sấy.", 6.3, 0.6);
  }
  {
    const s = await content("Xương cá: gom mọi khả năng vào 6 nhánh", "A", "Brainstorming: mỗi người viết giấy note, không phê bình, số lượng trước – chất lượng sau, rồi xếp vào 6M. Tránh câu 'giết ý tưởng': 'Thử rồi', 'Máy này vốn vậy', 'Lỗi bộ phận khác'. Nguyên nhân (★) được chọn để kiểm chứng và hỏi 5 Why.");
    s.addShape(pres.shapes.LINE, { x: 0.8, y: 4.0, w: 9.2, h: 0, line: { color: T.dk1, width: 3, endArrowType: "triangle" } });
    card(s, 10.1, 3.2, 2.6, 1.6, T.accent3);
    txt(s, "Out density sau chuyển đổi PO", { x: 10.2, y: 3.2, w: 2.4, h: 1.6, align: "center", valign: "middle", fontSize: 16, bold: true, color: "FFFFFF" });
    const top = [["users", "Con người", ["Chỉnh N2 theo kinh nghiệm ★", "Người đo bị điều đi"]], ["settings", "Máy móc", ["Áp line tạo bọt dao động", "Cánh khuấy không chỉnh tốc độ"]], ["file-text", "Phương pháp", ["Không đo TS khi đổi ★", "Không có bảng N2 theo TS ★"]]];
    const bot = [["droplet", "Nguyên liệu", ["TS dịch đổi 44–47%", "Dry mix lỗi tỷ lệ cao"]], ["gauge", "Đo lường", ["Kết quả trễ 4–5 giờ", "Density bọt inline lệch"]], ["temperature-snow", "Môi trường", ["Dịch vào tạo bọt > 7 °C"]]];
    const xs = [1.0, 4.0, 7.0];
    for (let i = 0; i < 3; i++) {
      const x = xs[i];
      s.addShape(pres.shapes.LINE, { x: x + 2.0, y: 1.95, w: 0.9, h: 2.05, line: { color: T.dk2, width: 1.5 } });
      await icon(s, top[i][0], x, 1.45, 0.42, T.accent3);
      txt(s, top[i][1], { x: x + 0.5, y: 1.45, w: 2.2, h: 0.42, fontSize: 16, bold: true, color: T.accent3, valign: "middle" });
      s.addText(top[i][2].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < top[i][2].length - 1, bold: t.includes("★"), color: t.includes("★") ? T.accent6 : T.dk2 } })), { x: x - 0.1, y: 2.05, w: 2.0, h: 1.8, fontSize: 14, valign: "top", isTextBox: true, margin: 0 });
      s.addShape(pres.shapes.LINE, { x: x + 2.0, y: 4.0, w: 0.9, h: 2.05, flipV: true, line: { color: T.dk2, width: 1.5 } });
      await icon(s, bot[i][0], x, 6.15, 0.42, T.accent3);
      txt(s, bot[i][1], { x: x + 0.5, y: 6.15, w: 2.2, h: 0.42, fontSize: 16, bold: true, color: T.accent3, valign: "middle" });
      s.addText(bot[i][2].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < bot[i][2].length - 1 } })), { x: x - 0.1, y: 4.25, w: 2.0, h: 1.8, fontSize: 14, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
    }
  }
  {
    const s = await content("5 Why: hỏi đến khi chạm vào hệ thống", "A", "Kiểm chứng từng tầng trước khi hỏi tiếp. Dừng khi chạm tới thứ sửa được trong hệ thống (tiêu chuẩn, thiết bị, thông tin) – không dừng ở 'vận hành chưa cẩn thận'. Kiểm tra ngược bằng 'vì vậy'. Nhánh 2: dry mix hàng lỗi 30% → không có quy định tỷ lệ theo loại lỗi → chưa có ma trận dry mix và QA xác nhận → hành động: ma trận dry mix + QA ký trước khi mix. Nhánh cân density sai: kiểm tra chéo 2 cân đạt → dừng.");
    const ch = ["Density foaming cao sau chuyển đổi", "N2 giữ setpoint của PO cũ", "Không biết TS đã tăng 45 → 46,5%", "Không đo TS khi chuyển đổi", "SOP thiếu bước đo TS & bảng N2"];
    for (let i = 0; i < 5; i++) {
      const x = 0.6 + i * 2.47;
      const c = i === 4 ? T.accent6 : T.accent3;
      s.addShape(pres.shapes.CHEVRON, { x, y: 1.6, w: 2.4, h: 0.8, fill: { color: c }, line: { color: c } });
      txt(s, `Tại sao ${i + 1}`, { x: x + 0.3, y: 1.6, w: 1.8, h: 0.8, fontSize: 15, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
      card(s, x + 0.05, 2.6, 2.25, 1.9, i === 4 ? "FBEFEA" : T.lt2);
      txt(s, ch[i], { x: x + 0.2, y: 2.6, w: 1.95, h: 1.9, fontSize: 16, color: T.dk1, bold: i === 4, valign: "middle", align: "center" });
      await icon(s, "circle-check", x + 0.95, 4.6, 0.4, T.accent3);
    }
    card(s, 0.6, 5.3, 12.1, 1.1, T.dk1);
    await icon(s, "tool", 0.85, 5.55, 0.6, T.accent2);
    txt(s, "Hành động: thêm bước đo TS vào SOP + bảng density foaming theo TS", { x: 1.7, y: 5.3, w: 10.8, h: 1.1, fontSize: 19, bold: true, color: "FFFFFF", valign: "middle" });
  }
  {
    const s = await content("“Lỗi do vận hành” chưa phải nguyên nhân gốc", "A", "Best practice HOP (Human & Organizational Performance): lỗi con người là triệu chứng của điều kiện làm việc; đào tạo lại chỉ là biện pháp tạm. Câu hỏi đúng: 'điều gì khiến người giỏi cũng dễ sai?'. Ví dụ thật: lỗi ẩm/2 màu sau emergency cooling lặp lại 3 lần trong năm dù đã sửa SOP và đào tạo lại; chỉ khi thêm pop-up nhắc xả air trên SCADA mới chặn được.");
    card(s, 0.6, 1.5, 5.9, 2.7, "F6E3DD");
    await iconCircle(s, "circle-x", 0.85, 1.75, 0.75, T.accent6);
    txt(s, "Cách cũ", { x: 1.8, y: 1.75, w: 4.5, h: 0.75, fontSize: 20, bold: true, color: T.accent6, valign: "middle" });
    txt(s, "“Vận hành quên xả air” → đào tạo lại", { x: 0.85, y: 2.7, w: 5.5, h: 0.6, fontSize: 17, color: T.dk1 });
    txt(s, "Lỗi quay lại 3 lần/năm", { x: 0.85, y: 3.35, w: 5.5, h: 0.6, fontSize: 18, bold: true, color: T.accent6 });
    card(s, 6.8, 1.5, 5.9, 2.7, "E3EFEC");
    await iconCircle(s, "circle-check", 7.05, 1.75, 0.75, T.accent3);
    txt(s, "Cách mới", { x: 8.0, y: 1.75, w: 4.5, h: 0.75, fontSize: 20, bold: true, color: T.accent3, valign: "middle" });
    txt(s, "“Vì sao người giỏi vẫn quên?” → pop-up SCADA", { x: 7.05, y: 2.7, w: 5.5, h: 0.6, fontSize: 17, color: T.dk1 });
    txt(s, "Hết lặp lại", { x: 7.05, y: 3.35, w: 5.5, h: 0.6, fontSize: 18, bold: true, color: T.accent3 });
    txt(s, "4 câu hỏi khi thấy “lỗi do người”", { x: 0.6, y: 4.4, w: 12.1, h: 0.45, fontSize: 17, bold: true, color: T.dk1 });
    const q = [["alert-triangle", "Dễ nhầm, dễ quên?"], ["clock", "Áp lực, thiếu người?"], ["bell-ringing", "Có gì nhắc đúng lúc?"], ["bulb", "Hiểu “tại sao”?"]];
    for (let i = 0; i < 4; i++) {
      const x = 0.6 + i * 3.05;
      card(s, x, 4.95, 2.85, 1.3);
      await icon(s, q[i][0], x + 0.2, 5.3, 0.6, T.accent4);
      txt(s, q[i][1], { x: x + 0.95, y: 4.95, w: 1.8, h: 1.3, fontSize: 16, bold: true, color: T.dk1, valign: "middle" });
    }
  }
  {
    const s = await content("Có bằng chứng chưa?", "A", "Mỗi nguyên nhân cần một bằng chứng: trend SCADA, đo lại, thử nghiệm. Chi tiết: N2 – đối chiếu 10 lần chuyển đổi, 8/10 lần TS đổi ≥ 1,5% đều out, 2 lần TS gần như không đổi đều đạt; dry mix ≥ 20% → density tăng 6–10 g/L; cân: kiểm tra chéo 2 cân + mẫu chuẩn, lệch ≤ 1 g/L; áp N2 ≥ 5 bar 95% thời gian. Phân tích dữ liệu/AI giúp lọc nhanh nhưng tương quan chưa phải nguyên nhân. Số liệu minh họa.");
    await photo(s, "scada_room", 0.6, 1.5, 4.6, 4.3);
    const ev = [["N2 không chỉnh theo TS", "8/10 lần đổi TS đều out", true], ["Dry mix lỗi tỷ lệ cao", "≥ 20% → +6–10 g/L", true], ["Cân density sai", "Lệch ≤ 1 g/L", false], ["Áp N2 thấp", "≥ 5 bar 95% thời gian", false]];
    for (let i = 0; i < 4; i++) {
      const y = 1.5 + i * 1.1;
      card(s, 5.5, y, 7.2, 0.95, ev[i][2] ? "E3EFEC" : T.lt2);
      await icon(s, ev[i][2] ? "circle-check" : "circle-x", 5.7, y + 0.2, 0.55, ev[i][2] ? T.accent3 : GREY);
      txt(s, ev[i][0], { x: 6.45, y, w: 3.0, h: 0.95, fontSize: 17, bold: true, color: T.dk1, valign: "middle" });
      txt(s, ev[i][1], { x: 9.5, y, w: 3.1, h: 0.95, fontSize: 16, valign: "middle" });
    }
    await tip(s, "trend SCADA / AI tìm chỗ nghi ngờ nhanh – nhưng tương quan chưa phải nguyên nhân. Kết luận khi thấy tận mắt.", 6.05, 0.7);
  }

  // =====================================================================
  // 5. IMPROVE
  // =====================================================================
  section("5. IMPROVE");
  await divider("I", "Làm gì để hết lỗi?", "Giải pháp đã làm xong, có số liệu trước/sau.",
    "Improve: giải pháp cho từng nguyên nhân gốc, ưu tiên bằng ma trận Tác động × Nỗ lực, lập kế hoạch 5W2H, làm và đo lại. Thử nhỏ trước (1 ca, vài lần chuyển đổi).");
  {
    const s = await content("Làm gì trước? Tác động × Nỗ lực", "I", "Tác động = giải quyết được bao nhiêu. Nỗ lực = thời gian, tiền, công. Ưu tiên giải pháp chặn lỗi bằng hệ thống. Thử nhỏ trước rồi mới mở rộng. Ghi ngày và người quyết định trên ma trận.");
    const X = 1.4, Y = 1.5, W = 11.3, H = 4.8;
    const q = [
      [X, Y, "Làm ngay!", T.accent3, "circle-check", ["Đo TS khi chuyển đổi", "Bảng N2 theo TS", "Ma trận dry mix"]],
      [X + W / 2, Y, "Lên kế hoạch", T.accent4, "calendar", ["Biến tần cánh khuấy", "Cảnh báo density trên SCADA"]],
      [X, Y + H / 2, "Khi rảnh tay", T.accent2, "clock", ["Vận hành tự đo foaming"]],
      [X + W / 2, Y + H / 2, "Bỏ qua", GREY, "x", ["Đo thành phẩm mỗi 30 phút"]],
    ];
    for (const c of q) {
      s.addShape(pres.shapes.RECTANGLE, { x: c[0], y: c[1], w: W / 2, h: H / 2, fill: { color: c[3] }, line: { color: "FFFFFF", width: 3 } });
      await icon(s, c[4], c[0] + 0.25, c[1] + 0.25, 0.55, "FFFFFF");
      txt(s, c[2], { x: c[0] + 0.95, y: c[1] + 0.25, w: 4.5, h: 0.55, fontSize: 20, bold: true, color: "FFFFFF", valign: "middle" });
      s.addText(c[5].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < c[5].length - 1, paraSpaceAfter: 4 } })), { x: c[0] + 0.3, y: c[1] + 0.95, w: W / 2 - 0.6, h: H / 2 - 1.05, fontSize: 17, color: "FFFFFF", valign: "top", isTextBox: true, margin: 0 });
    }
    txt(s, "Tác động ↑", { x: 0.35, y: Y, w: 0.9, h: H, fontSize: 15, bold: true, color: T.dk1, align: "center", valign: "middle", vert: "vert270" });
    txt(s, "Nỗ lực →", { x: X, y: Y + H + 0.08, w: W, h: 0.4, fontSize: 15, bold: true, color: T.dk1, align: "center" });
  }
  {
    const s = await content("Kế hoạch hành động: ai – khi nào – xong chưa", "I", "Mỗi việc 1 người chịu trách nhiệm, 1 hạn chót (5W2H đầy đủ trong file kế hoạch: vì sao, ở đâu, cách làm, chi phí). Cập nhật trạng thái ở họp nhóm hằng tuần; báo cho các ca và bộ phận liên quan. Chi phí: A1–A4 0 đ; A5 theo báo giá.");
    const a = [["Đo TS khi chuyển đổi", "Kỹ sư quy trình", "Tuần 7", "Xong", T.accent3, "circle-check"], ["Bảng N2 theo TS", "Quy trình + QC", "Tuần 8", "Xong", T.accent3, "circle-check"], ["Ma trận dry mix", "QA", "Tuần 8", "Đang làm", T.accent2, "player-play"], ["Vận hành tự đo foaming", "Leadman sấy", "Tuần 9", "Kế hoạch", GREY, "calendar"], ["Biến tần cánh khuấy", "Bảo trì điện", "Tuần 10", "Chờ hàng", T.accent6, "clock"]];
    ["Làm gì", "Ai", "Khi nào", "Trạng thái"].forEach((h, i) => txt(s, h, { x: [1.5, 6.3, 8.9, 10.5][i], y: 1.45, w: 2.5, h: 0.4, fontSize: 14, bold: true, color: GREY }));
    for (let i = 0; i < 5; i++) {
      const y = 1.95 + i * 0.95;
      card(s, 0.6, y, 12.1, 0.8);
      txt(s, `A${i + 1}`, { x: 0.75, y, w: 0.7, h: 0.8, fontSize: 16, bold: true, color: T.accent4, valign: "middle" });
      txt(s, a[i][0], { x: 1.5, y, w: 4.7, h: 0.8, fontSize: 18, bold: true, color: T.dk1, valign: "middle" });
      txt(s, a[i][1], { x: 6.3, y, w: 2.5, h: 0.8, fontSize: 16, valign: "middle" });
      txt(s, a[i][2], { x: 8.9, y, w: 1.5, h: 0.8, fontSize: 16, valign: "middle" });
      await icon(s, a[i][5], 10.5, y + 0.18, 0.44, a[i][4]);
      txt(s, a[i][3], { x: 11.05, y, w: 1.6, h: 0.8, fontSize: 16, bold: true, color: a[i][4], valign: "middle" });
    }
  }
  {
    const s = await content("Hết lỗi thật chưa?", "I", "So cùng KPI, cùng cách đo như ở Define, theo dõi ≥ 8 tuần. Lợi ích (giả định 10.000 đ/kg): (6,0 – 2,0) × 12 = 48 tấn/năm ≈ 480 triệu đ, trừ chi phí ≈ 80 triệu → ≈ 400 triệu đ năm đầu; xác nhận cùng Tài chính. Chưa đạt? Hỏi lần lượt: đã làm đủ chưa → giữ được ở mọi ca chưa → đúng nguyên nhân gốc chưa (quay lại Analyse) → đúng vấn đề chưa (quay lại Measure). Số liệu minh họa.");
    const labels = ["T1", "T2", "T3", "T4", "T5", "T6", "T7", "T8", "T9", "T10", "T11", "T12"];
    s.addChart(pres.charts.BAR, [
      { name: "Trước", labels, values: [5.8, 6.4, 5.6, 6.3, 5.9, 6.0, 0, 0, 0, 0, 0, 0] },
      { name: "Sau cải tiến", labels, values: [0, 0, 0, 0, 0, 0, 4.6, 3.1, 2.3, 1.9, 2.0, 1.8] },
    ], Object.assign({}, AXIS, {
      x: 0.6, y: 1.45, w: 7.6, h: 5.2, barDir: "col", barGrouping: "stacked", barGapWidthPct: 50, chartColors: ["B9A79A", T.accent4],
      showTitle: true, title: "Out density (tấn/tháng)", showLegend: true, legendPos: "b", showValue: false,
      valGridLine: { color: "E5DDD8", size: 0.5 }, catGridLine: { style: "none" }, valAxisMinVal: 0, valAxisMaxVal: 7, valAxisLabelFormatCode: "0",
    }));
    bigNum(s, 8.6, 1.45, 4.1, "6,0 → 2,0 t", "mục tiêu 3,5 t → ĐẠT", T.accent4, 40);
    await iconCircle(s, "trending-down", 8.6, 3.2, 0.8, T.accent3);
    txt(s, "– 67%", { x: 9.6, y: 3.2, w: 3, h: 0.8, fontSize: 30, bold: true, color: T.accent3, valign: "middle", fontFace: THEME.headFontFace });
    await iconCircle(s, "cash", 8.6, 4.45, 0.8, T.accent2);
    txt(s, [{ text: "≈ 400 triệu đ", options: { bold: true, fontSize: 26, color: T.accent2, breakLine: true } }, { text: "lợi ích ròng năm đầu (giả định)", options: { fontSize: 14 } }], { x: 9.6, y: 4.35, w: 3.2, h: 1.1, valign: "middle" });
  }

  // =====================================================================
  // 6. CONTROL
  // =====================================================================
  section("6. CONTROL");
  await divider("C", "Làm sao giữ được?", "Tiêu chuẩn mới, mọi ca được đào tạo, chủ quy trình nhận bàn giao.",
    "Control: chuẩn hóa, đào tạo, theo dõi, xác nhận lợi ích, bàn giao, chia sẻ (Storyboard 1 trang A3 dán tại bảng hoạt động khu vực). Theo dõi 6–12 tháng. Kiểm tra hiệu lực đào tạo sau 2–4 tuần: từng có lô nhiễm chéo khi chuyển đổi vì một ca chưa được đào tạo phương pháp mới.");
  {
    const s = await content("Thang chống tái diễn: từ yếu đến mạnh", "C", "Càng lên cao càng ít phụ thuộc trí nhớ. Nhắc nhở và đào tạo lại cần có, nhưng chỉ dừng ở đó thì lỗi dễ quay lại. Ví dụ đều là tiêu chuẩn tạo ra từ hồ sơ RCA của nhà máy: pop-up nhắc xả air sau emergency cooling, interlock nước cooling bộ trao đổi nhiệt, bảng density foaming theo TS, van lấy mẫu được đánh dấu, SOP chuyển đổi có bước đo TS.");
    const lad = [
      ["speakerphone", "Nhắc nhở", "“Nhớ chỉnh N2 nhé”", "B9A79A"],
      ["school", "Đào tạo lại", "Học lại SOP", T.accent2],
      ["file-text", "SOP / OPL", "Bước đo TS trong SOP", T.accent1],
      ["chart-line", "Thông số chuẩn", "Bảng N2 theo TS", T.accent4],
      ["bell-ringing", "Alarm / interlock", "Pop-up nhắc xả air", T.accent3],
    ];
    for (let i = 0; i < 5; i++) {
      const w = 3.4 + i * 0.95, y = 5.45 - i * 0.98;
      s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y, w, h: 0.85, fill: { color: lad[i][3] }, line: { color: lad[i][3] } });
      await icon(s, lad[i][0], 0.78, y + 0.17, 0.5, "FFFFFF");
      txt(s, lad[i][1], { x: 1.45, y, w: w - 1.0, h: 0.85, fontSize: 18, bold: true, color: "FFFFFF", valign: "middle" });
      txt(s, lad[i][2], { x: 0.6 + w + 0.25, y, w: 12.1 - w - 0.25, h: 0.85, fontSize: 17, valign: "middle" });
    }
    txt(s, "MẠNH – không cần nhớ", { x: 0.6, y: 1.05, w: 5, h: 0.4, fontSize: 14, bold: true, color: T.accent3 });
    txt(s, "YẾU – dựa vào trí nhớ", { x: 0.6, y: 6.4, w: 5, h: 0.4, fontSize: 14, bold: true, color: GREY });
  }
  {
    const s = await content("Ví dụ OPL: chỉnh N2 khi chuyển đổi PO", "C", "OPL: 1 trang, 1 chủ đề, nhiều hình ít chữ, đào tạo 5–10 phút tại chỗ, có ký xác nhận, dán ở nơi làm việc. Thay khung ảnh bằng ảnh màn hình SCADA thật. Có dòng 'Vì sao?' – người làm hiểu lý do sẽ ít bỏ bước hơn.");
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 1.5, w: 8.2, h: 5.2, rectRadius: 0.06, fill: { color: "FFFFFF" }, line: { color: T.accent5, width: 1.5 } });
    txt(s, "OPL FD-CHO-001  |  Sấy lạnh – Khu tạo bọt", { x: 0.85, y: 1.6, w: 7.7, h: 0.4, fontSize: 14, bold: true, color: T.accent5 });
    const ok = [[T.accent3, "circle-check", "ĐÚNG: đo TS → tra bảng → đặt N2"], [T.accent6, "circle-x", "SAI: giữ N2 của PO cũ"]];
    for (let i = 0; i < 2; i++) {
      const x = 0.9 + i * 3.95;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 2.1, w: 3.7, h: 2.6, fill: { color: T.lt2 }, line: { color: ok[i][0], width: 2 } });
      await icon(s, "device-desktop-analytics", x + 1.35, 2.5, 1.0, "B9A79A");
      txt(s, "[ảnh màn hình SCADA]", { x, y: 3.55, w: 3.7, h: 0.4, fontSize: 12, italic: true, color: GREY, align: "center" });
      await icon(s, ok[i][1], x + 0.15, 4.12, 0.42, ok[i][0]);
      txt(s, ok[i][2], { x: x + 0.65, y: 4.05, w: 3.0, h: 0.55, fontSize: 14, bold: true, color: ok[i][0], valign: "middle" });
    }
    const st = [["flask", "Đo TS"], ["list-check", "Tra bảng"], ["adjustments", "Đặt N2"], ["gauge", "Đo 30′ × 2 h"]];
    for (let i = 0; i < 4; i++) {
      const x = 0.9 + i * 1.97;
      await iconCircle(s, st[i][0], x, 4.95, 0.6, T.accent5);
      txt(s, st[i][1], { x: x + 0.65, y: 4.95, w: 1.3, h: 0.6, fontSize: 14, bold: true, color: T.dk1, valign: "middle" });
    }
    txt(s, [{ text: "Vì sao? ", options: { bold: true, color: T.accent5 } }, { text: "TS +1% → phải hạ density bọt ~15 g/L. Giữ N2 cũ → hàng nặng hơn, 4–5 giờ sau mới biết." }], { x: 0.9, y: 5.75, w: 7.7, h: 0.45, fontSize: 14 });
    txt(s, "Người đào tạo: ………   Người được đào tạo: ………   Ngày: ………", { x: 0.9, y: 6.2, w: 7.7, h: 0.4, fontSize: 12 });
    const rules = [["file-text", "1 trang – 1 chủ đề"], ["eye", "Hình nhiều hơn chữ"], ["checklist", "ĐÚNG / SAI"], ["bulb", "Có “Vì sao?”"], ["clock", "5–10 phút tại chỗ"]];
    card(s, 9.1, 1.5, 3.6, 5.2);
    txt(s, "OPL tốt", { x: 9.3, y: 1.65, w: 3.2, h: 0.5, fontSize: 18, bold: true, color: T.accent5 });
    for (let i = 0; i < 5; i++) {
      await icon(s, rules[i][0], 9.35, 2.35 + i * 0.85, 0.45, T.accent5);
      txt(s, rules[i][1], { x: 9.95, y: 2.3 + i * 0.85, w: 2.7, h: 0.55, fontSize: 15, color: T.dk1, valign: "middle" });
    }
  }
  {
    const s = await content("Giữ thói quen: 10 phút mỗi ngày, 5 câu hỏi", "C", "Best practice Coaching Kata: quản lý không đưa đáp án mà hỏi 5 câu, ~10 phút mỗi ngày tại bảng KPI khu vực, duy trì vài tháng thành thói quen. Kế hoạch theo dõi khi bàn giao: KPI tấn out density/tháng; leadman sấy báo ở họp đầu ca; ngưỡng 2 pallet liên tiếp > 238 g/L → kiểm tra TS & N2 theo OPL; theo dõi 6–12 tháng.");
    const q = [["target", "Mục tiêu là gì?", "≤ 3,5 t/tháng"], ["chart-line", "Đang ở đâu?", "Tuần này 0,4 t"], ["alert-triangle", "Vướng gì?", "Ca 3 thiếu người đo"], ["player-play", "Bước tiếp theo?", "Leadman tự đo theo OPL"], ["calendar", "Khi nào xem lại?", "Họp đầu ca thứ Sáu"]];
    for (let i = 0; i < 5; i++) {
      const x = 0.6 + i * 2.47;
      await tile(s, x, 1.5, 2.3, 3.9, q[i][0], T.accent5, q[i][1], null, { headSize: 18 });
      card(s, x + 0.15, 3.85, 2.0, 1.35, "FFFFFF");
      txt(s, q[i][2], { x: x + 0.2, y: 3.85, w: 1.9, h: 1.35, fontSize: 15, italic: true, align: "center", valign: "middle" });
      txt(s, String(i + 1), { x: x + 0.12, y: 1.55, w: 0.5, h: 0.5, fontSize: 18, bold: true, color: GREY });
    }
    txt(s, "Quản lý hỏi – người làm tự tìm câu trả lời.", { x: 0.6, y: 5.75, w: 12.1, h: 0.5, fontSize: 18, bold: true, italic: true, color: T.accent5 });
  }

  // =====================================================================
  // 7. THỰC HÀNH & TỔNG KẾT
  // =====================================================================
  section("7. Thực hành & tổng kết");
  {
    const s = await content("Bài tập: chọn một sự cố “quen mặt”", null, "Nhóm 4–5 người, chọn một sự cố lặp lại trong danh sách RCA: ẩm/vón/2 màu sau sự cố sấy; vi sinh dịch đặc; nhiễm hương/nhiễm chéo khi chuyển đổi; vật thể lạ trong phòng lạnh; out màu; bao lớn rách khi bốc xếp. Task 1–3 D: Is/Is not, biểu đồ, mục tiêu. 4–6 M: check-sheet, Pareto, vấn đề trọng tâm. 7–9 A: xuống xưởng, xương cá, 5 Why. 10–11 I: ma trận, kế hoạch. 12 C: chọn bậc trên thang chống tái diễn, soạn 1 OPL. Mỗi task 15–30 phút; cuối khóa ghép thành Storyboard 1 trang A3, trình bày 3 phút/nhóm.");
    const t = [["D", "1–3", "Mô tả & mục tiêu"], ["M", "4–6", "Pareto & vấn đề trọng tâm"], ["A", "7–9", "Xưởng, xương cá, 5 Why"], ["I", "10–11", "Ưu tiên & kế hoạch"], ["C", "12", "Thang chống tái diễn + OPL"]];
    for (let i = 0; i < 5; i++) {
      const p = PH[t[i][0]], x = 0.6 + i * 2.47;
      await tile(s, x, 1.5, 2.3, 2.9, p.icon, p.color, `Task ${t[i][1]}`, t[i][2], { headSize: 18, subSize: 16 });
    }
    s.addShape(pres.shapes.LINE, { x: 0.6, y: 4.75, w: 12.1, h: 0, line: { color: T.dk2, width: 2, endArrowType: "triangle" } });
    await iconCircle(s, "award", 0.6, 5.05, 0.75, T.accent2);
    txt(s, "Kết quả: Storyboard 1 trang A3 – trình bày 3 phút/nhóm", { x: 1.6, y: 5.05, w: 11, h: 0.75, fontSize: 19, bold: true, color: T.dk1, valign: "middle" });
  }
  {
    const s = await content("Kiểm tra nhanh (đầu và cuối khóa)", null, "Đáp án: 1-B; 2-C (xuống xưởng, khôi phục điều kiện cơ bản); 3-A; 4-B (hỏi điều kiện khiến dễ sai – HOP); 5-C (alarm/interlock bền hơn nhắc nhở và đào tạo lại – bài học emergency cooling).");
    const qs = [
      ["Mục tiêu đủ gồm?", "A. KPI + người phụ trách", "B. Cái gì + Bao nhiêu + Khi nào", "C. Vấn đề + nguyên nhân"],
      ["Việc đầu tiên ở Analyse?", "A. Vẽ xương cá", "B. Hỏi 5 Why", "C. Xuống xưởng, đưa máy về chuẩn"],
      ["Ma trận ưu tiên: làm trước ô nào?", "A. Tác động cao – Nỗ lực thấp", "B. Cao – Cao", "C. Thấp – Thấp"],
      ["RCA ghi “lỗi do vận hành”. Hỏi tiếp?", "A. Ai làm sai?", "B. Điều gì khiến dễ sai?", "C. Phạt thế nào?"],
      ["Lỗi lặp 3 lần dù đã đào tạo. Bền nhất?", "A. Nhắc hằng ngày", "B. Đào tạo thêm", "C. Alarm / interlock"],
    ];
    for (let i = 0; i < 5; i++) {
      const y = 1.5 + i * 1.0;
      await iconCircle(s, "question-mark", 0.6, y + 0.05, 0.65, T.accent4);
      txt(s, qs[i][0], { x: 1.45, y, w: 4.3, h: 0.75, fontSize: 17, bold: true, color: T.dk1, valign: "middle" });
      for (let j = 0; j < 3; j++) {
        card(s, 5.85 + j * 2.3, y + 0.05, 2.2, 0.7);
        txt(s, qs[i][j + 1], { x: 5.95 + j * 2.3, y: y + 0.05, w: 2.05, h: 0.7, fontSize: 13, valign: "middle" });
      }
    }
  }
  {
    const s = await content("Nguồn tham khảo & hình ảnh", null, "Best practice tổng hợp từ các nguồn dưới; số liệu của nhà cung cấp phần mềm chưa kiểm chứng độc lập nên không đưa vào slide. Ảnh từ Wikimedia Commons, dùng theo giấy phép ghi bên cạnh; icon từ Tabler Icons (giấy phép MIT).");
    const refs = [
      "Gemba & Coaching Kata: M. Rother – Toyota Kata (Univ. of Michigan); NIST MEP",
      "Lỗi con người (HOP): Ease.io (2026); Harvard DASH; Fabrico",
      "Chuyển đổi ngành thực phẩm: Univ. of Groningen; MDPI Sustainability 14(14):8279; Penn State IE 450",
      "Dữ liệu & AI trong RCA: Databricks (2025); iSixSigma",
      "TPM ngành thực phẩm: Food Engineering; Kaizen Institute",
    ];
    await icon(s, "file-text", 0.6, 1.5, 0.45, T.accent1);
    txt(s, "Best practice", { x: 1.15, y: 1.5, w: 5, h: 0.45, fontSize: 17, bold: true, color: T.accent1, valign: "middle" });
    s.addText(refs.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < refs.length - 1, paraSpaceAfter: 6 } })), { x: 0.6, y: 2.05, w: 5.9, h: 4.6, fontSize: 13, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
    await icon(s, "eye", 6.9, 1.5, 0.45, T.accent3);
    txt(s, "Hình ảnh (Wikimedia Commons)", { x: 7.45, y: 1.5, w: 5, h: 0.45, fontSize: 17, bold: true, color: T.accent3, valign: "middle" });
    const cr = Object.values(CREDITS).map((c) => `${c.title.replace(/\.(jpe?g|png)$/i, "").slice(0, 48)} – ${c.author.slice(0, 32)} – ${c.license}`);
    cr.push("Icon: Tabler Icons – MIT");
    s.addText(cr.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < cr.length - 1, paraSpaceAfter: 4 } })), { x: 6.9, y: 2.05, w: 5.8, h: 4.6, fontSize: 11, color: T.dk2, valign: "top", isTextBox: true, margin: 0 });
  }
  {
    const s = newSlide("DARK_TITLE");
    await photo(s, "roasted_beans", 7.6, 0, 5.73, 7.5);
    dmaicDots(s, 0.8, 1.2);
    s.addText("Bắt đầu dự án của bạn", { placeholder: "title" });
    s.addText("2 tuần: chọn sự cố quen mặt → gặp Sponsor → charter 1 trang\n\nĐi xem tận nơi · Nói bằng dữ liệu · Chặn lỗi bằng hệ thống", { placeholder: "body" });
    s.addNotes("Mời mỗi học viên nói 1 điều mang về và 1 sự cố sẽ chọn làm dự án. Chứng nhận White Belt cấp sau khi dự án qua Toll gate Control.");
  }

  await pres.writeFile({ fileName: OUT });
  try {
    const { applyTheme } = require("./apply_theme.js");
    await applyTheme(OUT, THEME);
  } catch (e) { console.warn("applyTheme skipped:", e.message); }
  console.log("Wrote", OUT);
}
main().catch((e) => { console.error(e); process.exit(1); });
