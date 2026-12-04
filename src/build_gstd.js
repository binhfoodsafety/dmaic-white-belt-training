// Bài giảng Go See – Think – Do (GSTD) – giải quyết vấn đề cơ bản hằng ngày
// Cùng phong cách với bài DMAIC White Belt. Không nhãn hiệu, không tên người, mã sản phẩm, mã biểu mẫu, mã thiết bị.
// Ví dụ xuyên suốt: khay kẹt ở cửa lock vào buồng sấy thăng hoa (ẩn danh, số liệu minh họa).
// Icon: Tabler Icons (MIT). Ảnh: assets/img (xem credits.json).
// Chạy: node src/build_gstd.js  → output/GSTD_Training_VN.pptx
const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");
const sharp = require("sharp");

const ROOT = path.join(__dirname, "..");
const OUT_DIR = path.join(ROOT, "output");
fs.mkdirSync(OUT_DIR, { recursive: true });
const OUT = process.argv[2] ? path.resolve(process.argv[2]) : path.join(OUT_DIR, "GSTD_Training_VN.pptx");
const ICON_DIR = path.join(ROOT, "node_modules", "@tabler", "icons", "icons", "outline");
const IMG_DIR = path.join(ROOT, "assets", "img");
const CREDITS = JSON.parse(fs.readFileSync(path.join(IMG_DIR, "credits.json"), "utf8"));

// ---------- Theme (giống bài DMAIC) ----------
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
const GREEN_BG = "E3EFEC", RED_BG = "FBEFEA";
const FOOT = "Đào tạo Go See – Think – Do  |  Cà phê hòa tan sấy lạnh  |  Trụ cột FI – TPM";
const PH = {
  G: { name: "GO SEE", vn: "Đi xem", color: T.accent4, icon: "eye" },
  T: { name: "THINK", vn: "Suy nghĩ", color: T.accent3, icon: "brain" },
  D: { name: "DO", vn: "Giải quyết", color: T.accent1, icon: "tool" },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
pres.title = "Go See – Think – Do – Bài giảng";
pres.author = "FI Pillar";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };

// ---------- Layouts ----------
pres.defineSlideMaster({
  title: "DARK_TITLE",
  background: { color: T.dk1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.2, w: 6.5, h: 1.6, fontFace: THEME.headFontFace, fontSize: 44, bold: true, color: "FFFFFF", valign: "bottom", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.95, w: 6.5, h: 2.0, fontFace: THEME.bodyFontFace, fontSize: 20, color: "E8D9CC", valign: "top" }, text: "" } },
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
function card(s, x, y, w, h, fill = T.lt2, line) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: line ? { color: line, width: 1.5 } : { color: fill } });
}
async function tile(s, x, y, w, h, ic, color, head, sub, o = {}) {
  card(s, x, y, w, h, o.fill);
  await iconCircle(s, ic, x + (w - 0.9) / 2, y + 0.25, 0.9, color);
  txt(s, head, { x: x + 0.15, y: y + 1.25, w: w - 0.3, h: 0.75, fontSize: o.headSize || 17, bold: true, color: o.headColor || color, align: "center", valign: "top" });
  if (sub) txt(s, sub, { x: x + 0.15, y: y + 1.95, w: w - 0.3, h: h - 2.05, fontSize: o.subSize || 14, align: "center", valign: "top" });
}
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
const realCase = (s, text, y, h) => bar(s, "building-factory-2", "Tại nhà máy:", T.accent6, RED_BG, text, y, h);
const tip = (s, text, y, h) => bar(s, "bulb", "Mẹo:", T.accent3, GREEN_BG, text, y, h);
function arrow(s, x, y, w = 0.2, h = 0.35) { s.addShape(pres.shapes.RIGHT_ARROW, { x, y, w, h, fill: { color: GREY }, line: { color: GREY } }); }
function bigNum(s, x, y, w, num, label, color, size = 44) {
  txt(s, num, { x, y, w, h: 0.9, fontSize: size, bold: true, color, fontFace: THEME.headFontFace });
  txt(s, label, { x, y: y + 0.9, w, h: 0.5, fontSize: 15 });
}
function chip(s, x, y, w, h, text, color, fill) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.06, fill: { color: fill }, line: { color } });
  txt(s, text, { x: x + 0.08, y, w: w - 0.16, h, fontSize: 13, color, bold: true, align: "center", valign: "middle" });
}
// 3 bước GO SEE → THINK → DO dạng chevron
function steps(s, x, y, w = 2.1, h = 0.7, fs = 15) {
  ["G", "T", "D"].forEach((k, i) => {
    const p = PH[k];
    s.addShape(pres.shapes.CHEVRON, { x: x + i * (w + 0.05), y, w, h, fill: { color: p.color }, line: { color: p.color } });
    txt(s, p.name, { x: x + i * (w + 0.05) + 0.3, y, w: w - 0.6, h, fontSize: fs, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
  });
}
async function divider(key, question, output, notes) {
  const p = PH[key];
  const s = newSlide("DIVIDER");
  s.addShape(pres.shapes.OVAL, { x: 0.9, y: 1.7, w: 3.0, h: 3.0, fill: { color: p.color }, line: { color: p.color } });
  await icon(s, p.icon, 1.6, 2.4, 1.6, "FFFFFF");
  s.addText(`${p.name} – ${p.vn}`, { placeholder: "title" });
  s.addText([
    { text: question, options: { bold: true, color: "FFFFFF", fontSize: 26, breakLine: true } },
    { text: " ", options: { breakLine: true, fontSize: 10 } },
    { text: "Kết quả: ", options: { bold: true, color: T.accent2 } },
    { text: output },
  ], { placeholder: "body" });
  if (notes) s.addNotes(notes);
}
// Cổng xác nhận của coach cuối mỗi bước
async function gate(key, nextText, items, notes) {
  const p = PH[key];
  const s = await content(`Cổng ${p.name}: coach xác nhận trước khi đi tiếp`, key, notes);
  card(s, 0.6, 1.5, 3.9, 4.9, p.color);
  await iconCircle(s, "signature", 1.75, 1.85, 1.6, "FFFFFF", p.color);
  txt(s, "Đạt đủ → coach ký", { x: 0.8, y: 3.7, w: 3.5, h: 0.5, fontSize: 19, bold: true, color: "FFFFFF", align: "center" });
  txt(s, nextText, { x: 0.8, y: 4.2, w: 3.5, h: 0.9, fontSize: 16, color: "FFFFFF", align: "center", valign: "top" });
  txt(s, `Chưa đạt → làm lại ${p.name}`, { x: 0.8, y: 5.4, w: 3.5, h: 0.6, fontSize: 15, italic: true, color: "F3E3D6", align: "center" });
  const rh = Math.min(0.95, 4.9 / items.length);
  for (let i = 0; i < items.length; i++) {
    const y = 1.5 + i * rh;
    card(s, 4.8, y, 7.9, rh - 0.12);
    await icon(s, "square-check", 5.0, y + (rh - 0.12 - 0.45) / 2, 0.45, p.color);
    txt(s, items[i], { x: 5.65, y, w: 6.9, h: rh - 0.12, fontSize: 17, color: T.dk1, valign: "middle" });
  }
  return s;
}

async function main() {
  // =====================================================================
  // MỞ ĐẦU
  // =====================================================================
  section("Mở đầu");
  {
    const s = newSlide("DARK_TITLE");
    await photo(s, "fd_cabinet", 7.6, 0, 5.73, 7.5);
    steps(s, 0.8, 1.2, 2.0, 0.65, 14);
    s.addText("Go See – Think – Do", { placeholder: "title" });
    s.addText("Giải quyết vấn đề hằng ngày – đến tận gốc\n\nNhà máy cà phê hòa tan sấy lạnh  |  Trụ cột FI – TPM", { placeholder: "body" });
    s.addNotes("Bài giảng về phương pháp giải quyết vấn đề cơ bản Go See – Think – Do (viết tắt GSTD), dùng cho các vấn đề xảy ra hằng ngày ở xưởng. Ví dụ xuyên suốt: khay kẹt ở cửa lock vào buồng sấy thăng hoa (ẩn danh, số liệu minh họa).");
  }
  {
    const s = await content("Nghe có quen không?", null, "Hỏi lớp: tuần qua có sự cố nào được 'chữa cháy' rồi chạy tiếp mà không ai tìm gốc? Phần lớn vấn đề hằng ngày (khoảng 80%) giải quyết được bằng phương pháp cơ bản GSTD – nhóm nhỏ, tại xưởng, trong vài ngày.");
    const qs = ["Lại kẹt khay ở lock… gõ đá rồi chạy tiếp thôi.", "Tuần trước sửa rồi mà, sao lại bị?", "Ai cũng biết nguyên nhân, nhưng không ai ghi lại."];
    for (let i = 0; i < 3; i++) {
      const y = 1.55 + i * 1.5;
      card(s, 0.6, y, 7.4, 1.25);
      await icon(s, "message-circle", 0.85, y + 0.32, 0.6, T.accent2);
      txt(s, qs[i], { x: 1.7, y, w: 6.1, h: 1.25, fontSize: 19, italic: true, color: T.dk1, valign: "middle" });
    }
    bigNum(s, 8.7, 1.45, 4, "80%", "vấn đề hằng ngày giải được bằng GSTD", T.accent1, 52);
    bigNum(s, 8.7, 3.0, 4, "3 bước", "Đi xem – Suy nghĩ – Giải quyết", T.accent4, 52);
    bigNum(s, 8.7, 4.55, 4, "1 tờ", "phiếu GSTD cho cả nhóm", T.accent3, 52);
    txt(s, "GSTD: nhóm nhỏ, tại xưởng, tìm gốc – rồi biến bài học thành tiêu chuẩn.", { x: 0.6, y: 6.2, w: 12.1, h: 0.5, fontSize: 19, bold: true, color: T.accent1 });
  }
  {
    const s = await content("Sửa ngay, GSTD hay DMAIC?", null, "Nguyên nhân rõ: sửa ngay. Vấn đề hằng ngày, chưa rõ nguyên nhân gốc, hoặc KPI không đạt: GSTD. Chỉ dùng DMAIC khi vấn đề lặp lại thường xuyên, liên tục và GSTD không tìm ra nguyên nhân gốc. GSTD là một mảnh của hệ thống quản lý hằng ngày: đồng bộ mục tiêu → đo lường và họp đánh giá KPI → giải quyết vấn đề cơ bản và quản lý tiêu chuẩn → kết quả ổn định.");
    const lv = [
      ["hand-stop", "Sửa ngay", "Nguyên nhân rõ – ví dụ: bóng đèn khu đóng gói cháy → thay", T.accent2],
      ["eye", "GSTD", "Vấn đề hằng ngày, chưa rõ gốc – ví dụ: khay kẹt ở lock vào buồng sấy", T.accent4],
      ["hierarchy", "DMAIC", "Lặp lại liên tục, GSTD chưa tìm ra gốc – ví dụ: out density sau chuyển đổi PO", T.accent5],
    ];
    for (let i = 0; i < 3; i++) {
      const w = 3.6 + i * 1.6, y = 1.7 + i * 1.35;
      s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y, w, h: 1.1, fill: { color: lv[i][3] }, line: { color: lv[i][3] } });
      await icon(s, lv[i][0], 0.8, y + 0.25, 0.6, "FFFFFF");
      txt(s, lv[i][1], { x: 1.6, y, w: w - 1.1, h: 1.1, fontSize: 20, bold: true, color: "FFFFFF", valign: "middle" });
      txt(s, lv[i][2], { x: 0.6 + w + 0.25, y, w: 12.1 - w - 0.25, h: 1.1, fontSize: 16, valign: "middle" });
    }
    await tip(s, "mặc định là GSTD. Chỉ lên DMAIC khi vấn đề quay lại liên tục và GSTD không tìm ra gốc.", 5.95, 0.7);
  }
  {
    const s = await content("Khi nào mở một GSTD?", null, "Hai tín hiệu chính từ họp đánh giá KPI: KPI không đạt mục tiêu vì chưa rõ nguyên nhân gốc, hoặc KPI có xu hướng xấu đi. Mỗi bộ phận có thể đặt thêm quy tắc: làm GSTD mỗi khi có hỏng máy lớn, khiếu nại khách hàng, dừng máy nhỏ lặp lại, hoặc theo yêu cầu TPM như loại bỏ nguồn gây bẩn, điểm khó tiếp cận.");
    await tile(s, 0.6, 1.5, 2.95, 3.0, "target-off", T.accent6, "KPI không đạt", "chưa rõ nguyên nhân gốc", { headSize: 19, subSize: 15 });
    await tile(s, 3.75, 1.5, 2.95, 3.0, "trending-down", T.accent2, "KPI xấu dần", "xu hướng đi xuống", { headSize: 19, subSize: 15 });
    txt(s, "Từ họp đánh giá KPI", { x: 0.6, y: 4.65, w: 6.1, h: 0.4, fontSize: 15, italic: true, color: GREY, align: "center" });
    txt(s, "Quy tắc thêm của bộ phận", { x: 7.1, y: 1.45, w: 5.6, h: 0.45, fontSize: 18, bold: true, color: T.accent4 });
    const r = [["tool", "Hỏng máy lớn"], ["message-report", "Khiếu nại khách hàng"], ["player-pause", "Dừng máy nhỏ lặp lại"], ["spray", "Nguồn bẩn, điểm khó tiếp cận"]];
    for (let i = 0; i < 4; i++) await row(s, 7.1, 2.05 + i * 0.85, 5.6, r[i][0], T.accent4, r[i][1], null, { d: 0.62, hw: 4.6, headSize: 17 });
    await realCase(s, "khay kẹt ở lock vào buồng sấy, khoảng 5 lần mỗi tuần → dừng máy nhỏ lặp lại → mở GSTD.", 5.6, 0.7);
  }
  {
    const s = await content("GSTD mang lại gì?", null, "Ba đầu ra của mỗi GSTD: kết quả (nguyên nhân gốc được loại bỏ), tiêu chuẩn (thay đổi được viết thành SOP, OPL, thông số chuẩn để giữ kết quả), truyền đạt kiến thức (huấn luyện, chia sẻ cho người liên quan). GSTD làm theo nhóm: một mình gần như không thể, cả nhóm thì dễ hơn nhiều. Lợi ích lâu dài: nhân viên giỏi giải quyết vấn đề hơn, bớt thời gian chữa cháy để làm việc tạo giá trị.");
    const g = [["circle-check", "Kết quả", "nguyên nhân gốc được loại bỏ", T.accent3], ["file-text", "Tiêu chuẩn", "thay đổi thành SOP, OPL, thông số chuẩn", T.accent1], ["share", "Kiến thức", "huấn luyện, chia sẻ cho người liên quan", T.accent4]];
    for (let i = 0; i < 3; i++) await tile(s, 0.6 + i * 4.1, 1.5, 3.85, 2.9, g[i][0], g[i][3], g[i][1], g[i][2], { headSize: 21, subSize: 16 });
    card(s, 0.6, 4.7, 12.1, 1.25, T.dk1);
    await icon(s, "users", 0.9, 4.95, 0.75, T.accent2);
    txt(s, [{ text: "Làm theo nhóm. ", options: { bold: true, color: T.accent2 } }, { text: "Một mình: “không thể”. Cả nhóm: “dễ hơn nhiều”." }], { x: 1.9, y: 4.7, w: 10.6, h: 1.25, fontSize: 21, color: "FFFFFF", valign: "middle" });
    await tip(s, "bớt thời gian chữa cháy – dành thời gian cho việc tạo ra giá trị.", 6.15, 0.6);
  }
  {
    const s = await content("Quy trình GSTD trên một trang", null, "Vấn đề hoặc KPI đỏ → hành động tạm thời để giảm ảnh hưởng ngay → GO SEE: mô tả, sơ đồ, 4W1H, kiểm tra tiêu chuẩn. Nếu vấn đề do tiêu chuẩn không được tuân thủ hoặc chưa đào tạo, có thể hành động ngay. → coach xác nhận → THINK: động não, xương cá, 5 Why, kế hoạch → coach xác nhận → DO: kiểm tra thành công 3 lần, chuẩn hóa và chia sẻ → coach xác nhận và đóng GSTD.");
    card(s, 0.6, 1.6, 1.55, 3.6, RED_BG);
    await icon(s, "alert-triangle", 1.05, 1.9, 0.65, T.accent6);
    txt(s, "Vấn đề / KPI đỏ", { x: 0.65, y: 2.65, w: 1.45, h: 0.8, fontSize: 15, bold: true, color: T.accent6, align: "center" });
    await icon(s, "first-aid-kit", 1.05, 3.6, 0.55, T.accent6);
    txt(s, "Hành động tạm thời", { x: 0.65, y: 4.2, w: 1.45, h: 0.8, fontSize: 14, color: T.dk1, align: "center" });
    const boxes = [
      ["G", ["Mô tả vấn đề", "Sơ đồ quy trình", "4W1H", "Kiểm tra tiêu chuẩn"]],
      ["T", ["Động não", "Xương cá", "5 Why", "Kế hoạch hành động"]],
      ["D", ["Kiểm tra 3 lần", "Chuẩn hóa", "Chia sẻ, nhân rộng", "Theo dõi"]],
    ];
    const BW = 2.85;
    for (let i = 0; i < 3; i++) {
      const p = PH[boxes[i][0]], x = 2.45 + i * (BW + 0.6);
      arrow(s, x - 0.27, 3.2, 0.22, 0.4);
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.6, w: BW, h: 0.65, fill: { color: p.color }, line: { color: p.color } });
      await icon(s, p.icon, x + 0.15, 1.69, 0.47, "FFFFFF");
      txt(s, p.name, { x: x + 0.7, y: 1.6, w: BW - 0.8, h: 0.65, fontSize: 18, bold: true, color: "FFFFFF", valign: "middle" });
      s.addShape(pres.shapes.RECTANGLE, { x, y: 2.25, w: BW, h: 2.95, fill: { color: T.lt2 }, line: { color: p.color } });
      s.addText(boxes[i][1].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < 3, paraSpaceAfter: 8 } })), { x: x + 0.2, y: 2.4, w: BW - 0.3, h: 2.0, fontSize: 16, color: T.dk1, valign: "top", isTextBox: true, margin: 0 });
      await icon(s, "signature", x + 0.2, 4.55, 0.42, p.color);
      txt(s, "Coach xác nhận", { x: x + 0.7, y: 4.52, w: 2.0, h: 0.48, fontSize: 14, bold: true, color: p.color, valign: "middle" });
    }
    await bar(s, "refresh", "Lặp lại?", T.accent6, RED_BG, "quay lại trong 3 lần kiểm tra → làm tiếp GSTD. Lặp lại liên tục, vẫn chưa rõ gốc → chuyển DMAIC.", 5.55, 0.7);
  }
  {
    const s = await content("Phiếu GSTD: một tờ đi cùng nhóm", null, "Phiếu GSTD gồm phần thông tin (khu vực, ngày, trưởng nhóm, thành viên, số GSTD) và ba phần theo ba bước. Mỗi phần kết thúc bằng 'các điểm phải đạt' và chữ ký coach. Thêm xác nhận của quản lý trực tiếp, trưởng bộ phận, và chất lượng, an toàn nếu liên quan. Dùng phiếu giấy tại xưởng hoặc bản điện tử của nhà máy.");
    const pages = [
      [[null, "Thông tin: khu vực · ngày · nhóm", 0.45], ["G", "Mô tả vấn đề · KPI · hành động tạm thời", 0.7], ["G", "Sơ đồ quy trình", 0.85], ["G", "4W1H → vấn đề trọng điểm", 0.6], ["G", "Kiểm tra tiêu chuẩn (5 câu)", 0.6], ["T", "Xương cá (6 nhánh)", 1.05]],
      [["T", "5 Why → nguyên nhân gốc", 1.25], ["T", "Kế hoạch hành động", 1.0], ["D", "Kiểm tra thành công: lần 1 · 2 · 3", 0.7], ["D", "Chuẩn hóa & chia sẻ (4 câu)", 0.8], [null, "Xác nhận: quản lý · chất lượng · an toàn", 0.5]],
    ];
    for (let pg = 0; pg < 2; pg++) {
      const x = 0.6 + pg * 4.2;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.45, w: 4.0, h: 4.6, fill: { color: "FFFFFF" }, line: { color: "D6CCC5", width: 1 }, shadow: { type: "outer", color: "000000", opacity: 0.15, blur: 4, offset: 2, angle: 45 } });
      let y = 1.6;
      for (const [k, label, h] of pages[pg]) {
        const c = k ? PH[k].color : GREY;
        s.addShape(pres.shapes.RECTANGLE, { x: x + 0.15, y, w: 0.12, h: h - 0.08, fill: { color: c }, line: { color: c } });
        s.addShape(pres.shapes.RECTANGLE, { x: x + 0.27, y, w: 3.58, h: h - 0.08, fill: { color: k ? T.lt2 : "FFFFFF" }, line: { color: "E5DDD8", width: 0.5 } });
        txt(s, label, { x: x + 0.37, y, w: 3.45, h: Math.min(h - 0.08, 0.45), fontSize: 12, bold: true, color: k ? c : GREY, valign: "middle" });
        y += h;
      }
    }
    for (const k of ["G", "T", "D"]) {
      const i = ["G", "T", "D"].indexOf(k);
      await row(s, 9.2, 1.7 + i * 1.15, 3.5, PH[k].icon, PH[k].color, PH[k].name, null, { d: 0.7, hw: 2.4, headSize: 19 });
    }
    card(s, 9.2, 5.2, 3.5, 1.5, GREEN_BG);
    await icon(s, "signature", 9.4, 5.35, 0.5, T.accent3);
    txt(s, "Mỗi phần có “điểm phải đạt” và chữ ký coach", { x: 10.0, y: 5.3, w: 2.6, h: 1.3, fontSize: 15, bold: true, color: T.accent3, valign: "middle" });
  }

  // =====================================================================
  // GO SEE
  // =====================================================================
  section("1. GO SEE");
  await divider("G", "Vấn đề thật sự là gì, ở đâu?", "Vấn đề trọng điểm rõ ràng; tiêu chuẩn liên quan đã được kiểm tra.",
    "Go See có hai mục đích: thu hẹp từ một vấn đề rộng, không cụ thể xuống vấn đề chi tiết quan sát được; và kiểm tra xem tiêu chuẩn, điều kiện cơ bản liên quan đã có và được tuân thủ chưa để hành động phù hợp.");
  {
    const s = await content("Go See: 4 công cụ, đi từ rộng đến hẹp", "G", "Mô tả vấn đề: vấn đề gì, ảnh hưởng KPI nào, đã làm gì tạm thời → để xét mức ưu tiên. Sơ đồ quy trình: khoanh điểm bất thường để thu hẹp phạm vi. 4W1H: nêu cụ thể vấn đề cần tập trung. Kiểm tra tiêu chuẩn: vấn đề có liên quan đến tiêu chuẩn không, để hành động ngay hoặc sang THINK. Nguyên tắc 3 thực: đến tận nơi, xem tận mắt vật thật, nắm sự thật bằng số liệu.");
    const t = [["message-report", "Mô tả vấn đề", "Vấn đề + KPI + hành động tạm thời"], ["sitemap", "Sơ đồ quy trình", "Điểm bất thường"], ["list-search", "4W1H", "Vấn đề trọng điểm"], ["clipboard-check", "Kiểm tra tiêu chuẩn", "Hành động ngay hoặc sang THINK"]];
    for (let i = 0; i < 4; i++) {
      const x = 0.6 + i * 3.1, w = 2.8;
      await tile(s, x, 1.5, w, 2.35, t[i][0], T.accent4, t[i][1], null, { headSize: 18, headColor: T.dk1 });
      if (i < 3) arrow(s, x + w + 0.05, 2.45, 0.2, 0.4);
      s.addShape(pres.shapes.DOWN_ARROW, { x: x + w / 2 - 0.15, y: 3.95, w: 0.3, h: 0.35, fill: { color: GREY }, line: { color: GREY } });
      card(s, x, 4.4, w, 1.05, "E3E9F1");
      txt(s, t[i][2], { x: x + 0.1, y: 4.4, w: w - 0.2, h: 1.05, fontSize: 15, bold: true, color: T.accent4, align: "center", valign: "middle" });
    }
    await tip(s, "đến tận nơi – xem tận mắt – nắm sự thật bằng số liệu. Không mô tả vấn đề từ phòng họp.", 5.85, 0.7);
  }
  {
    const s = await content("Mô tả vấn đề – và chặn ảnh hưởng ngay", "G", "Ghi đúng điều được nhìn thấy, nghe thấy hoặc báo cáo. Chỉ số bị ảnh hưởng: KPI đang đỏ hoặc hao phí do vấn đề gây ra (chất lượng, dừng máy không kế hoạch, hiệu suất). Hành động tạm thời: đã làm gì ngay khi xảy ra, ai làm, khi nào, xong chưa. Hành động tạm thời chỉ giảm ảnh hưởng, chưa loại bỏ gốc. Ví dụ khác ở nhà máy: hương thành phẩm cao hơn chuẩn → nếm từng bao lớn, cách ly bao vượt chuẩn ngay trong ca.");
    await photo(s, "fd_cabinet_open", 0.6, 1.5, 5.0, 4.0);
    txt(s, "Buồng sấy thăng hoa: khay, tấm gia nhiệt, cửa lock", { x: 0.6, y: 5.55, w: 5.0, h: 0.35, fontSize: 13, italic: true, color: GREY });
    const r = [["message-report", "Vấn đề", "Khay kẹt ở cửa lock vào buồng sấy, phải dừng nạp khay"], ["chart-line", "KPI ảnh hưởng", "Dừng máy nhỏ · hiệu suất thiết bị"], ["first-aid-kit", "Tạm thời", "Dừng nạp, lấy khay ra theo quy trình khóa an toàn, báo trưởng ca"]];
    for (let i = 0; i < 3; i++) {
      const y = 1.5 + i * 1.15;
      card(s, 5.9, y, 6.8, 1.0);
      await iconCircle(s, r[i][0], 6.05, y + 0.17, 0.66, T.accent4);
      txt(s, r[i][1], { x: 6.85, y, w: 1.7, h: 1.0, fontSize: 16, bold: true, color: T.accent4, valign: "middle" });
      txt(s, r[i][2], { x: 8.55, y, w: 4.05, h: 1.0, fontSize: 15, color: T.dk1, valign: "middle" });
    }
    const w3 = [["Ai", "Vận hành sấy"], ["Khi nào", "Ca 3"], ["Tình trạng", "Xong"]];
    for (let i = 0; i < 3; i++) {
      const x = 5.9 + i * 2.3;
      chip(s, x, 5.0, 2.15, 0.55, `${w3[i][0]}: ${w3[i][1]}`, i === 2 ? T.accent3 : T.dk2, i === 2 ? GREEN_BG : "FFFFFF");
    }
    await realCase(s, "hương thành phẩm cao hơn chuẩn → nếm từng bao lớn, cách ly bao vượt chuẩn ngay trong ca.", 6.05, 0.65);
  }
  {
    const s = await content("Vẽ sơ đồ – khoanh điểm bất thường", "G", "Mục đích: tìm điểm bất thường gây ra vấn đề để thu hẹp phạm vi; giúp nhóm hiểu thống nhất cách thiết bị hoạt động và tương tác; thấy các yếu tố trước và sau vị trí xảy ra để đưa vào xương cá. Có hai loại: lưu đồ dạng khối (các ký hiệu cơ bản) và lưu đồ dạng ký hiệu kỹ thuật. Cách làm: đi quan sát thực tế, kết hợp bản vẽ và tài liệu kỹ thuật; đánh dấu chỗ khác với trạng thái hoạt động tốt hoặc thông số chuẩn; khoanh tròn, chú thích để đưa xuống 4W1H.");
    const blocks = [["grain", "Máy rải khay"], ["arrow-big-right-lines", "Băng tải khay"], ["door-enter", "Lock vào"], ["flame", "Buồng sấy"], ["door-exit", "Lock ra"], ["package", "Xả hạt"]];
    const w = 1.75, gap = 0.32;
    for (let i = 0; i < 6; i++) {
      const x = 0.6 + i * (w + gap), hot = i === 2;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.75, w, h: 1.3, fill: { color: hot ? RED_BG : T.lt2 }, line: { color: hot ? T.accent6 : T.dk2, width: 1.25 } });
      await icon(s, blocks[i][0], x + w / 2 - 0.28, 1.85, 0.56, hot ? T.accent6 : T.accent4);
      txt(s, blocks[i][1], { x, y: 2.45, w, h: 0.55, fontSize: 15, bold: true, color: T.dk1, align: "center", valign: "middle" });
      if (i < 5) arrow(s, x + w + 0.04, 2.25, 0.24, 0.3);
    }
    const hx = 0.6 + 2 * (w + gap);
    s.addShape(pres.shapes.OVAL, { x: hx - 0.3, y: 1.45, w: w + 0.6, h: 1.9, fill: { type: "none" }, line: { color: T.accent6, width: 3, dashType: "dash" } });
    chip(s, hx - 0.35, 3.5, w + 0.7, 0.55, "Đá bám ray · khay lệch", T.accent6, RED_BG);
    // Ký hiệu lưu đồ
    card(s, 0.6, 4.35, 5.4, 2.4);
    txt(s, "Ký hiệu lưu đồ dạng khối", { x: 0.8, y: 4.45, w: 5, h: 0.4, fontSize: 15, bold: true, color: T.dk1 });
    const sym = [[pres.shapes.OVAL, "Bắt đầu / kết thúc"], [pres.shapes.RECTANGLE, "Hành động / vị trí"], [pres.shapes.DIAMOND, "Quyết định"], [pres.shapes.OVAL, "Điểm nối", true]];
    for (let i = 0; i < 4; i++) {
      const x = 0.8 + (i % 2) * 2.6, y = 5.0 + Math.floor(i / 2) * 0.8;
      const sw = sym[i][2] ? 0.45 : 0.8;
      s.addShape(sym[i][0], { x: x + (0.8 - sw) / 2, y, w: sw, h: 0.45, fill: { color: "FFFFFF" }, line: { color: T.accent4, width: 1.5 } });
      txt(s, sym[i][1], { x: x + 0.9, y: y - 0.05, w: 1.65, h: 0.55, fontSize: 13, valign: "middle" });
    }
    const how = [["walk", "Đi xem thực tế", "kết hợp bản vẽ, tài liệu"], ["eye", "So với trạng thái tốt", "và thông số chuẩn"], ["circle-dashed", "Khoanh tròn, chú thích", "→ đưa xuống 4W1H"]];
    for (let i = 0; i < 3; i++) await row(s, 6.3, 4.4 + i * 0.8, 6.4, how[i][0], T.accent4, how[i][1], how[i][2], { d: 0.6, hw: 2.9, headSize: 16, subSize: 15 });
  }
  {
    const s = await content("4W1H: thu hẹp đến vấn đề trọng điểm", "G", "Cái gì: điểm bất thường tìm thấy trên sơ đồ, tình trạng khác chuẩn thế nào. Ở đâu: vị trí cụ thể. Khi nào: giờ, ca, ngày hoặc bước quy trình. Ai: người trực tiếp liên quan hoặc phát hiện, giúp giải thích và cung cấp thông tin – ghi vai trò, không để đổ lỗi. Bao nhiêu: mức độ của vấn đề. Ví dụ khác ở nhà máy: bụi vỏ lụa xì ra ở khe giữa cửa trống và đường ống lò rang khi xả cà phê từ phễu nạp, phủ khoảng 4 mét vuông, dày 10 mi li mét mỗi ca. Số liệu minh họa.");
    const parts = [["coffee", "Cái gì", "Khay lệch ray, kẹt giữa cửa lock"], ["map-pin", "Ở đâu", "Ray dẫn phía trong lock vào"], ["clock", "Khi nào", "Ca 3, sau 5–6 giờ chạy liên tục"], ["users", "Ai", "Vận hành sấy (người phát hiện)"], ["scale", "Bao nhiêu", "5 lần/tuần × 15 phút"]];
    for (let i = 0; i < 5; i++) await tile(s, 0.6 + i * 2.47, 1.5, 2.3, 2.75, parts[i][0], T.accent4, parts[i][1], parts[i][2], { headSize: 17, subSize: 15, headColor: T.accent4 });
    card(s, 0.6, 4.45, 12.1, 1.3, T.dk1);
    txt(s, "Tại ray dẫn phía trong lock vào buồng sấy, khay lệch ray và kẹt khoảng 5 lần mỗi tuần (≈ 75 phút dừng máy), chủ yếu ở ca 3 sau 5–6 giờ chạy liên tục.", { x: 0.9, y: 4.45, w: 11.5, h: 1.3, fontSize: 18, color: "FFFFFF", valign: "middle" });
    await realCase(s, "bụi vỏ lụa xì ra ở khe cửa trống rang khi xả cà phê từ phễu nạp – phủ ~4 m², dày 10 mm mỗi ca.", 6.0, 0.65);
  }
  {
    const s = await content("Kiểm tra tiêu chuẩn: 5 câu hỏi, đúng thứ tự", "G", "Tiêu chuẩn gồm SOP, OPL, CIL, thông số centerline, lịch bảo trì, thông số kỹ thuật của vấn đề trọng điểm. Câu gợi ý: 'tiêu chuẩn nào nếu không tuân thủ sẽ gây ra vấn đề này?'. Trả lời đúng thứ tự: 1 có → 2; 1 không → 5. 2 có → 5; 2 không → 3. 3 có → 4; 3 không → đào tạo ngay. 4 có → 5; 4 không → sửa tiêu chuẩn cho dễ hiểu (hình ảnh, đạt và không đạt, cần làm gì khi không đạt). 5 có → sang THINK; 5 không → đưa về đúng thông số (tham khảo hướng dẫn của nhà sản xuất). Nhiều vấn đề dừng ở đây mà không cần phân tích dài.");
    const H = ["", "Câu hỏi", "Có →", "Không →", "Ví dụ khay kẹt"];
    const X = [0.6, 1.3, 5.45, 7.35, 10.0], W = [0.6, 4.05, 1.8, 2.55, 2.7];
    H.forEach((h, i) => txt(s, h, { x: X[i], y: 1.35, w: W[i], h: 0.35, fontSize: 13, bold: true, color: GREY }));
    const q = [
      ["Có tiêu chuẩn cho vấn đề này?", "câu 2", "câu 5", "Có: CIL vệ sinh ray mỗi ca"],
      ["Tiêu chuẩn có được tuân thủ?", "câu 5", "câu 3", "Có: phiếu ký đủ, xem thực tế đạt"],
      ["Nhân viên đã được đào tạo?", "câu 4", "Đào tạo ngay", "–"],
      ["Tiêu chuẩn có dễ hiểu?", "câu 5", "Sửa tiêu chuẩn", "–"],
      ["Thông số thiết bị, vật liệu đúng chuẩn?", "Sang THINK", "Đưa về đúng", "Có: nhiệt độ, áp lock đạt → THINK"],
    ];
    for (let i = 0; i < 5; i++) {
      const y = 1.75 + i * 0.8, h = 0.68;
      s.addShape(pres.shapes.OVAL, { x: 0.65, y: y + 0.07, w: 0.54, h: 0.54, fill: { color: T.accent4 }, line: { color: T.accent4 } });
      txt(s, String(i + 1), { x: 0.65, y: y + 0.07, w: 0.54, h: 0.54, fontSize: 17, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
      card(s, 1.3, y, 4.05, h);
      txt(s, q[i][0], { x: 1.45, y, w: 3.85, h, fontSize: 16, bold: true, color: T.dk1, valign: "middle" });
      chip(s, 5.45, y + 0.07, 1.8, h - 0.14, q[i][1], T.accent3, GREEN_BG);
      chip(s, 7.35, y + 0.07, 2.55, h - 0.14, q[i][2], T.accent6, RED_BG);
      const done = q[i][3] !== "–";
      txt(s, q[i][3], { x: 10.0, y, w: 2.7, h, fontSize: 13, color: done ? T.accent4 : GREY, bold: done, valign: "middle", align: done ? "left" : "center" });
    }
    await tip(s, "nhiều vấn đề dừng ngay ở đây – không tuân thủ, chưa đào tạo, sai thông số: sửa luôn, không cần phân tích dài.", 5.95, 0.7);
  }
  await gate("G", "sang THINK", [
    "Vấn đề trọng điểm rõ ràng bằng 4W1H",
    "Sơ đồ khoanh đúng chỗ xảy ra Ở ĐÂU, NHƯ THẾ NÀO",
    "Tiêu chuẩn được kiểm tra: tài liệu, đào tạo, tuân thủ thực tế, dễ hiểu",
    "Tiêu chuẩn liên quan được chia sẻ ở họp KPI bị ảnh hưởng",
  ], "Cuối mỗi bước, trưởng nhóm tự đánh giá theo các điểm phải đạt; coach dùng cùng danh sách để hướng dẫn và xác nhận. Đạt thì coach ký vào ô xác nhận để nhóm sang THINK; chưa đạt thì làm lại GO SEE.");

  // =====================================================================
  // THINK
  // =====================================================================
  section("2. THINK");
  await divider("T", "Tại sao xảy ra? Gốc ở đâu?", "Nguyên nhân gốc đã kiểm chứng tại xưởng và kế hoạch hành động có người, có hạn.",
    "Think: phân tích rộng (động não và xương cá) rồi phân tích sâu (5 Why) để tìm nguyên nhân gốc, sau đó thống nhất kế hoạch hành động.");
  {
    const s = await content("Think: rộng trước, sâu sau", "T", "Động não: xem vấn đề ở nhiều góc nhìn → các nguyên nhân tiềm ẩn. Xương cá: giữ lại nguyên nhân tác động trực tiếp, kiểm chứng tại xưởng. 5 Why: phân tích sâu đến nguyên nhân gốc. Kế hoạch hành động: ai, làm gì, khi nào. Quy tắc động não: mọi người bình đẳng, không có ý kiến nào buồn cười hay ngớ ngẩn; dựa trên điều đã quan sát ở GO SEE; gom ý trùng nhau; có người đủ kiến thức và kinh nghiệm tham gia.");
    const st = [["bulb", "Động não", "Rộng: nhiều góc nhìn"], ["fish-bone", "Xương cá", "Lọc: nguyên nhân trực tiếp"], ["help-circle", "5 Why", "Sâu: đến gốc"], ["list-check", "Kế hoạch", "Ai – làm gì – khi nào"]];
    for (let i = 0; i < 4; i++) {
      const x = 0.6 + i * 3.05;
      s.addShape(pres.shapes.CHEVRON, { x, y: 1.5, w: 3.0, h: 0.75, fill: { color: T.accent3 }, line: { color: T.accent3 } });
      txt(s, st[i][1], { x: x + 0.4, y: 1.5, w: 2.2, h: 0.75, fontSize: 17, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
      await icon(s, st[i][0], x + 1.15, 2.45, 0.65, T.accent3);
      txt(s, st[i][2], { x: x + 0.1, y: 3.15, w: 2.75, h: 0.45, fontSize: 15, bold: true, color: T.dk1, align: "center" });
    }
    txt(s, "Luật động não", { x: 0.6, y: 3.85, w: 6, h: 0.45, fontSize: 18, bold: true, color: T.accent3 });
    const r = [["scale", "Mọi ý kiến bình đẳng"], ["eye", "Dựa trên điều đã thấy ở GO SEE"], ["stack-2", "Gom các ý trùng nhau"], ["school", "Có người đủ kiến thức, kinh nghiệm"]];
    for (let i = 0; i < 4; i++) {
      const x = 0.6 + (i % 2) * 6.1, y = 4.4 + Math.floor(i / 2) * 1.0;
      card(s, x, y, 5.95, 0.85);
      await icon(s, r[i][0], x + 0.2, y + 0.17, 0.5, T.accent3);
      txt(s, r[i][1], { x: x + 0.9, y, w: 4.9, h: 0.85, fontSize: 17, color: T.dk1, valign: "middle" });
    }
  }
  {
    const s = await content("Xương cá: 6 nhánh – chỉ nguyên nhân trực tiếp", "T", "Điền nguyên nhân trực tiếp vào 6 nhánh: con người (kỹ năng, huấn luyện), thiết bị (khả năng làm việc của máy), phương pháp (vận hành, bảo trì), vật liệu (nguyên liệu, năng lượng đầu vào), đo lường (hiệu chuẩn, cách tính), môi trường (nhiệt độ, độ ẩm). Nguyên nhân trực tiếp: nối với đầu cá thấy liên hệ ngay, không cần giải thích thêm. Kiểm tra ngược: mỗi nguyên nhân có tác động trực tiếp đến đầu cá không. Rồi đi Gemba kiểm chứng từng giả thuyết: khoanh tròn nếu đúng, gạch bỏ nếu sai. Ví dụ: ray đo bằng thước đạt; 20 khay kiểm tra đều phẳng; cảm biến cửa hoạt động đúng → gạch bỏ.");
    s.addShape(pres.shapes.LINE, { x: 0.8, y: 4.0, w: 9.2, h: 0, line: { color: T.dk1, width: 3, endArrowType: "triangle" } });
    card(s, 10.1, 3.2, 2.6, 1.6, T.accent3);
    txt(s, "Khay kẹt ở lock vào (ca 3)", { x: 10.2, y: 3.2, w: 2.4, h: 1.6, align: "center", valign: "middle", fontSize: 17, bold: true, color: "FFFFFF" });
    const top = [["users", "Con người", [["Đẩy khay khi cửa chưa mở hết", 0]]], ["settings", "Thiết bị", [["Ray dẫn mòn, lệch", 0], ["Khay cong vênh", 0]]], ["file-text", "Phương pháp", [["Tốc độ đẩy khay quá cao", 0]]]];
    const bot = [["grain", "Vật liệu", [["Hạt rơi, bám trên ray", 1]]], ["gauge", "Đo lường", [["Cảm biến vị trí cửa lệch", 0]]], ["snowflake", "Môi trường", [["Đá bám trên ray", 1]]]];
    const xs = [1.0, 4.0, 7.0];
    const items = (arr) => arr.map(([t, ok], j) => ({ text: (ok ? "✓ " : "✗ ") + t, options: { breakLine: j < arr.length - 1, bold: !!ok, color: ok ? T.accent3 : GREY, strike: ok ? undefined : "sngStrike", paraSpaceAfter: 4 } }));
    for (let i = 0; i < 3; i++) {
      const x = xs[i];
      s.addShape(pres.shapes.LINE, { x: x + 2.0, y: 1.95, w: 0.9, h: 2.05, line: { color: T.dk2, width: 1.5 } });
      await icon(s, top[i][0], x, 1.45, 0.42, T.accent3);
      txt(s, top[i][1], { x: x + 0.5, y: 1.45, w: 2.2, h: 0.42, fontSize: 16, bold: true, color: T.accent3, valign: "middle" });
      s.addText(items(top[i][2]), { x: x - 0.1, y: 2.05, w: 2.1, h: 1.8, fontSize: 14, valign: "top", isTextBox: true, margin: 0 });
      s.addShape(pres.shapes.LINE, { x: x + 2.0, y: 4.0, w: 0.9, h: 2.05, flipV: true, line: { color: T.dk2, width: 1.5 } });
      await icon(s, bot[i][0], x, 6.15, 0.42, T.accent3);
      txt(s, bot[i][1], { x: x + 0.5, y: 6.15, w: 2.2, h: 0.42, fontSize: 16, bold: true, color: T.accent3, valign: "middle" });
      s.addText(items(bot[i][2]), { x: x - 0.1, y: 4.25, w: 2.1, h: 1.8, fontSize: 14, valign: "top", isTextBox: true, margin: 0 });
    }
    txt(s, [{ text: "✓ đúng tại Gemba → 5 Why", options: { color: T.accent3, bold: true, breakLine: true } }, { text: "✗ sai → gạch bỏ", options: { color: GREY } }], { x: 10.1, y: 5.0, w: 2.6, h: 0.9, fontSize: 14 });
    txt(s, "Đi xem từng giả thuyết", { x: 10.1, y: 2.4, w: 2.6, h: 0.6, fontSize: 14, italic: true, color: T.accent6, align: "center" });
  }
  {
    const s = await content("5 Why: mỗi tầng là một điểm bất thường có số", "T", "Cách làm: liệt kê nguyên nhân đúng từ xương cá; với mỗi câu hỏi tại sao, liệt kê giả thuyết theo con người, thiết bị, phương pháp, vật liệu; mỗi giả thuyết là điểm khác so với tiêu chuẩn, ghi rõ, có số liệu – ví dụ 'áp suất thấp hơn chuẩn 7 bar' chứ không phải 'áp suất không phù hợp'. Đi quan sát, thử nghiệm để xác định đúng hay sai; sai thì dừng nhánh đó. Hỏi tiếp cho giả thuyết đúng đến khi tìm ra gốc; khoanh tròn và đánh số gốc để mang sang kế hoạch. Kiểm tra logic ngược từ gốc về đầu bằng 'vì vậy'; thiếu kết nối là đã nhảy bước. Số liệu minh họa.");
    const H = ["Nguyên nhân (xương cá)", "Tại sao 1", "Tại sao 2", "Tại sao 3", "Nguyên nhân gốc"];
    const X = [0.6, 2.95, 5.4, 7.85, 10.3], W = 2.3;
    H.forEach((h, i) => txt(s, h, { x: X[i], y: 1.3, w: i === 4 ? 2.4 : W, h: 0.35, fontSize: 13, bold: true, color: i === 4 ? T.accent6 : GREY, align: "center" }));
    const chains = [
      ["Đá bám trên ray", "Đá dày 3–5 mm ở ray phía trong lock", "Hơi ẩm lọt vào mỗi lần hút chân không lock", "Gioăng cửa lock ngoài rách ~10 cm", "① Gioăng không có trong CIL / lịch kiểm tra"],
      ["Hạt rơi, bám trên ray", "Khay rải đầy quá mép", "Khe định lượng máy rải bám fines, ra không đều", "Chạy dài > 4 giờ không vệ sinh khe", "② Chưa có bước vệ sinh khe khi chạy dài"],
    ];
    for (let r = 0; r < 2; r++) {
      const y = 1.7 + r * 1.35, h = 1.15;
      for (let c = 0; c < 5; c++) {
        const root = c === 4, first = c === 0;
        const x = X[c], w = root ? 2.4 : W - 0.1;
        card(s, x, y, w, h, root ? RED_BG : first ? GREEN_BG : T.lt2, root ? T.accent6 : undefined);
        txt(s, chains[r][c], { x: x + 0.1, y, w: w - 0.2, h, fontSize: 14, bold: root || first, color: root ? T.accent6 : T.dk1, align: "center", valign: "middle" });
        if (c > 0 && c < 4) chip(s, x + w - 0.42, y - 0.12, 0.38, 0.3, "Đ", T.accent3, "FFFFFF");
        if (c < 4) arrow(s, x + w + 0.0, y + h / 2 - 0.12, 0.14, 0.24);
      }
    }
    // nhánh sai
    card(s, 5.4, 4.45, 4.75, 0.7, "FFFFFF", "D6CCC5");
    txt(s, [{ text: "Cửa lock mở lâu hơn chuẩn?", options: { strike: "sngStrike" } }, { text: "  S – đo 10 lần đều trong chuẩn → dừng nhánh", options: { bold: true, color: T.accent6 } }], { x: 5.55, y: 4.45, w: 4.5, h: 0.7, fontSize: 13, color: GREY, valign: "middle" });
    await bar(s, "arrows-left-right", "Logic 2 chiều:", T.accent3, GREEN_BG, "hỏi “tại sao” xuôi, đọc ngược “vì vậy” từ gốc về đầu. Ghi “thấp hơn chuẩn 7 bar”, không ghi “áp không phù hợp”.", 5.45, 0.85);
  }
  {
    const s = await content("Kế hoạch hành động: ưu tiên giải pháp kỹ thuật", "T", "Ghi số nguyên nhân gốc ở cột đầu; cả nhóm thống nhất hành động, ưu tiên giải pháp kỹ thuật theo thứ tự: loại bỏ bằng thiết kế, chống sai lỗi (poka-yoke), tiêu chuẩn hóa và trực quan hóa, cuối cùng là checklist, biểu mẫu, SOP. Mỗi hành động phải loại bỏ trực tiếp một nguyên nhân gốc và có đủ 'ai' và 'khi nào'; hành động không tác động trực tiếp đến gốc thì không đánh số. Số liệu minh họa.");
    const lad = [["Loại bỏ bằng thiết kế", T.accent3], ["Chống sai lỗi (poka-yoke)", T.accent4], ["Tiêu chuẩn hóa, trực quan hóa", T.accent2], ["Checklist, biểu mẫu, SOP", "B9A79A"]];
    txt(s, "MẠNH", { x: 0.6, y: 1.35, w: 2, h: 0.35, fontSize: 13, bold: true, color: T.accent3 });
    for (let i = 0; i < 4; i++) {
      const w = 4.6 - i * 0.55, y = 1.75 + i * 0.95;
      s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y, w, h: 0.8, fill: { color: lad[i][1] }, line: { color: lad[i][1] } });
      txt(s, `${i + 1}. ${lad[i][0]}`, { x: 0.8, y, w: w - 0.3, h: 0.8, fontSize: 15, bold: true, color: "FFFFFF", valign: "middle" });
    }
    txt(s, "YẾU", { x: 0.6, y: 5.55, w: 2, h: 0.35, fontSize: 13, bold: true, color: GREY });
    const HD = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: T.accent3 }, fontSize: 13 } });
    const st = (t) => ({ text: t, options: { bold: true, color: t === "Xong" ? T.accent3 : T.accent2, align: "center" } });
    const rows = [[HD("Gốc"), HD("Hành động"), HD("Loại"), HD("Ai"), HD("Khi nào"), HD("Tình trạng")],
      ["①", "Thay gioăng cửa lock vào", "Khắc phục", "Bảo trì cơ", "Ngay", st("Xong")],
      ["①", "Thêm điểm kiểm tra gioăng vào CIL tuần, có ảnh đạt / không đạt", "Tiêu chuẩn", "Trưởng ca sấy", "Tuần 1", st("Xong")],
      ["②", "Lắp tấm chắn hạt ở mép ray", "Thiết kế", "Bảo trì cơ", "Tuần 3", st("Đang làm")],
      ["②", "Vạch mức rải chuẩn trên khay mẫu", "Trực quan", "Vận hành sấy", "Tuần 1", st("Xong")],
      ["②", "Vệ sinh khe định lượng mỗi 4 giờ khi chạy dài (OPL)", "SOP / OPL", "Kỹ sư quy trình", "Tuần 2", st("Xong")]];
    s.addTable(rows, { x: 5.45, y: 1.4, w: 7.25, colW: [0.55, 2.85, 1.05, 1.15, 0.75, 0.9], fontSize: 13, color: T.dk2, border: { type: "solid", pt: 0.75, color: "D6CCC5" }, valign: "middle", margin: 0.06, rowH: 0.68 });
    await tip(s, "mỗi hành động phải đánh vào một nguyên nhân gốc. Không đánh vào gốc → không đánh số.", 6.05, 0.65);
  }
  await gate("T", "sang DO", [
    "Nguyên nhân trên xương cá tác động TRỰC TIẾP đến đầu cá",
    "Mỗi tầng 5 Why là bất thường so với chuẩn, có số liệu",
    "Từng giả thuyết được xác nhận Đúng / Sai tại Gemba",
    "Logic hai chiều: “tại sao” xuôi, “vì vậy” ngược",
    "Hành động loại bỏ trực tiếp gốc, ưu tiên thiết kế, poka-yoke",
  ], "Các điểm phải đạt của bước THINK theo phiếu GSTD. Đạt thì coach ký để nhóm sang DO; chưa đạt thì làm lại THINK.");

  // =====================================================================
  // DO
  // =====================================================================
  section("3. DO");
  await divider("D", "Đã hết chưa? Giữ thế nào?", "Vấn đề không lặp lại; tiêu chuẩn mới được đào tạo và nhân rộng.",
    "Do: thực hiện kế hoạch, kiểm tra sự thành công, chuẩn hóa và chia sẻ kiến thức, kiểm soát, nhân rộng sang chỗ tương tự.");
  {
    const s = await content("Do: 5 việc trước khi đóng GSTD", "D", "Kiểm tra thành công: vấn đề được giải quyết, kiểm chứng bằng kết quả thực tế. Tiêu chuẩn: tạo mới hoặc cập nhật để thay đổi được duy trì. Truyền đạt kiến thức: OPL, SOP, huấn luyện cho người liên quan. Kiểm soát: theo dõi thay đổi và kết quả ở họp đầu ca, họp nhà máy, bằng checklist, biểu mẫu. Nhân rộng: áp dụng cho thiết bị, quy trình tương tự để ngăn vấn đề tương tự.");
    const t = [["circle-check", "Thành công", "3 lần không lặp lại"], ["file-text", "Tiêu chuẩn", "tạo mới / cập nhật"], ["school", "Truyền đạt", "OPL, huấn luyện"], ["chart-line", "Kiểm soát", "theo dõi ở họp ca"], ["copy", "Nhân rộng", "chỗ tương tự"]];
    for (let i = 0; i < 5; i++) await tile(s, 0.6 + i * 2.47, 1.5, 2.3, 2.9, t[i][0], T.accent1, t[i][1], t[i][2], { headSize: 19, subSize: 16 });
    await realCase(s, "khay kẹt: 3 ca 3 liên tiếp không kẹt → thành công. CIL mới + OPL → đào tạo 3 ca → áp dụng cho lock ra.", 4.75, 0.8);
    await tip(s, "chỉ đóng GSTD khi đủ cả 5 – thiếu tiêu chuẩn và chia sẻ thì lỗi sẽ quay lại ở ca khác, máy khác.", 5.75, 0.7);
  }
  {
    const s = await content("Thành công (3 lần) khác hiệu quả (5 lần)", "D", "Một lần là một lần lặp lại điều kiện gây ra vấn đề: lỗi lúc khởi động thì cần 3 lần khởi động; lỗi trong ca thì cần 3 ca liên tục. Vấn đề có chu kỳ dài hơn một tuần: có thể chấp nhận thành công sau một lần kiểm chứng, các lần còn lại theo dõi cùng bước kiểm tra hiệu quả. Kiểm tra hiệu quả theo dõi tại khu vực và ở họp nhà máy. Số lần theo quy định của nhà máy (một số mẫu phiếu dùng 8 lần cho hiệu quả).");
    const cols = [
      ["Kiểm tra thành công", 3, T.accent1, ["3 lần liên tiếp không lặp lại", "Đóng GSTD, bàn giao tiêu chuẩn cho chủ quy trình", "Lặp lại trong 3 lần → nhóm làm tiếp GSTD này"]],
      ["Kiểm tra hiệu quả", 5, T.accent3, ["5 lần liên tiếp sau khi đóng", "Tạo thói quen tuân thủ tiêu chuẩn mới", "Lặp lại trong 5 lần → mở GSTD mới"]],
    ];
    for (let k = 0; k < 2; k++) {
      const [head, n, c, lines] = cols[k], x = 0.6 + k * 6.2;
      card(s, x, 1.5, 5.9, 4.1);
      txt(s, head, { x: x + 0.3, y: 1.65, w: 5.3, h: 0.5, fontSize: 21, bold: true, color: c });
      for (let j = 0; j < n; j++) {
        s.addShape(pres.shapes.OVAL, { x: x + 0.3 + j * 0.75, y: 2.35, w: 0.6, h: 0.6, fill: { color: c }, line: { color: c } });
        await icon(s, "check", x + 0.42 + j * 0.75, 2.47, 0.36, "FFFFFF");
      }
      for (let j = 0; j < 3; j++) {
        await icon(s, ["calendar", "flag", "refresh"][j], x + 0.3, 3.25 + j * 0.75, 0.42, c);
        txt(s, lines[j], { x: x + 0.9, y: 3.2 + j * 0.75, w: 4.85, h: 0.55, fontSize: 16, color: T.dk1, valign: "middle", bold: j === 0 });
      }
    }
    await bar(s, "clock", "Một “lần”:", T.accent2, "F8EEDF", "một lần lặp lại điều kiện gây lỗi – lỗi lúc khởi động → 3 lần khởi động; lỗi trong ca → 3 ca liên tục.", 5.85, 0.75);
  }
  {
    const s = await content("Chuẩn hóa & chia sẻ: 4 câu hỏi", "D", "Câu 1: sau khi giải quyết, có lập mới hay cập nhật tiêu chuẩn nào không – SOP, OPL, CIL, centerline, checklist, thông số vận hành. Câu 2: OPL dùng khi cần chia sẻ kiến thức tập trung vào một điểm; OPL không phải tiêu chuẩn mà là phương tiện truyền đạt. Câu 3: thông tin thay đổi cho mọi bộ phận liên quan. Câu 4: xem có áp dụng được cho thiết bị, dây chuyền tương tự, kể cả thiết bị có nguyên lý hoạt động giống nhau.");
    const q = [["file-text", "Có tiêu chuẩn mới / cập nhật?", "CIL tuần thêm điểm kiểm tra gioăng, có ảnh đạt / không đạt"], ["bulb", "Có cần OPL?", "OPL vệ sinh khe định lượng khi chạy dài"], ["users", "Đã đào tạo, thông tin cho người liên quan?", "3 ca vận hành sấy + bảo trì cơ"], ["copy", "Áp dụng cho chỗ tương tự?", "Lock ra và các buồng sấy còn lại"]];
    for (let i = 0; i < 4; i++) {
      const y = 1.5 + i * 1.05;
      await iconCircle(s, q[i][0], 0.6, y + 0.1, 0.72, T.accent1);
      txt(s, q[i][1], { x: 1.55, y, w: 4.9, h: 0.92, fontSize: 18, bold: true, color: T.dk1, valign: "middle" });
      card(s, 6.6, y, 6.1, 0.92, "F6E7DE");
      txt(s, q[i][2], { x: 6.8, y, w: 5.8, h: 0.92, fontSize: 16, color: T.dk1, valign: "middle" });
    }
    await tip(s, "OPL là phương tiện truyền đạt, không phải tiêu chuẩn – tiêu chuẩn vẫn phải nằm trong SOP, CIL, thông số.", 5.85, 0.7);
  }
  await gate("D", "đóng GSTD, bàn giao cho chủ quy trình", [
    "Kiểm tra 3 lần không lặp lại, ghi rõ ngày",
    "Có tiêu chuẩn mới: SOP, trực quan, thông số chuẩn",
    "Mọi người liên quan được huấn luyện hoặc chia sẻ",
    "Đã xét nhân rộng cho thiết bị, quy trình tương tự",
    "Tiêu chuẩn có kế hoạch kiểm tra tuân thủ định kỳ",
  ], "Các điểm phải đạt của bước DO. Coach xác nhận để đóng GSTD; trưởng nhóm bàn giao tiêu chuẩn mới cho chủ quy trình.");
  {
    const s = await content("Bảng theo dõi GSTD và quản lý tiêu chuẩn", "D", "Bảng dùng ở các cuộc họp để theo dõi tiến độ GSTD và quản lý tiêu chuẩn tạo ra. Khi mở GSTD: ghi tên vấn đề và kế hoạch Go See (vấn đề về máy thì Go See ngay trong ca xảy ra). Đến hạn mỗi bước: trưởng nhóm chia sẻ kết quả có xác nhận của coach, tô xanh ô trạng thái và đặt kế hoạch bước sau. Trễ hạn: tô đỏ và đưa lên bảng hành động đến khi xong. Sau 3 lần kiểm tra thành công: ghi tiêu chuẩn tạo ra vào mục tiêu chuẩn, lên kế hoạch kiểm tra tuân thủ, xong thì tô xanh.");
    const G = { text: "✓", options: { fill: { color: "CFE8D8" }, color: T.accent3, bold: true, align: "center" } };
    const R = { text: "trễ", options: { fill: { color: "F4C7C3" }, color: T.accent6, bold: true, align: "center" } };
    const P = (t) => ({ text: t, options: { color: GREY, align: "center" } });
    const HD = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: T.dk1 }, fontSize: 13, align: "center" } });
    const rows = [[HD("Vấn đề"), HD("Go See"), HD("Think"), HD("Do"), HD("3 lần"), HD("Tiêu chuẩn")],
      [{ text: "Khay kẹt ở lock vào", options: { bold: true } }, G, G, G, G, G],
      [{ text: "Bụi vỏ lụa ở cửa trống rang", options: { bold: true } }, G, R, P("–"), P("–"), P("–")],
      [{ text: "Nước đọng ở phễu bột hồi lưu", options: { bold: true } }, P("KH: thứ 5"), P("–"), P("–"), P("–"), P("–")]];
    s.addTable(rows, { x: 0.6, y: 1.5, w: 8.0, colW: [2.9, 1.0, 1.0, 1.0, 1.0, 1.1], fontSize: 14, color: T.dk2, border: { type: "solid", pt: 0.75, color: "D6CCC5" }, valign: "middle", margin: 0.08, rowH: 0.75 });
    const lg = [["CFE8D8", T.accent3, "Xanh: xong đúng hạn, coach đã xác nhận"], ["F4C7C3", T.accent6, "Đỏ: trễ → đưa lên bảng hành động"], ["FFFFFF", GREY, "Kế hoạch: ngày dự kiến của bước"]];
    for (let i = 0; i < 3; i++) {
      s.addShape(pres.shapes.RECTANGLE, { x: 0.6 + i * 2.75, y: 4.75, w: 0.4, h: 0.4, fill: { color: lg[i][0] }, line: { color: lg[i][1] } });
      txt(s, lg[i][2], { x: 1.1 + i * 2.75, y: 4.65, w: 2.2, h: 0.6, fontSize: 13, valign: "middle" });
    }
    card(s, 8.95, 1.5, 3.75, 4.3);
    txt(s, "Ở mỗi buổi họp", { x: 9.15, y: 1.6, w: 3.4, h: 0.45, fontSize: 17, bold: true, color: T.accent1 });
    const r = [["presentation", "Chia sẻ kết quả bước"], ["signature", "Coach xác nhận"], ["calendar", "Đặt hạn bước sau"], ["clipboard-check", "Tiêu chuẩn → lịch kiểm tra tuân thủ"]];
    for (let i = 0; i < 4; i++) {
      await icon(s, r[i][0], 9.2, 2.2 + i * 0.88, 0.45, T.accent1);
      txt(s, r[i][1], { x: 9.8, y: 2.12 + i * 0.88, w: 2.8, h: 0.6, fontSize: 15, color: T.dk1, valign: "middle" });
    }
    await tip(s, "một GSTD “đỏ” không phải để trách – là tín hiệu cần hỗ trợ.", 6.05, 0.65);
  }

  // =====================================================================
  // THỰC HÀNH & TỔNG KẾT
  // =====================================================================
  section("4. Thực hành & tổng kết");
  {
    const s = await content("Câu hỏi thường gặp", null, "Không có tiêu chuẩn: đi thẳng câu 5 rồi sang THINK; đầu ra của DO bắt buộc có tiêu chuẩn mới. Hành động tạm thời đã hết lỗi: vẫn cần GSTD vì tạm thời chỉ giảm ảnh hưởng. Ai làm trưởng nhóm: người phụ trách khu vực có vấn đề, coach hướng dẫn phương pháp. Khi nào chuyển DMAIC: vấn đề lặp lại liên tục, GSTD làm lại vẫn không tìm ra gốc.");
    const qa = [
      ["Chưa có tiêu chuẩn thì sao?", "Sang câu 5 rồi THINK. Kết thúc DO phải có tiêu chuẩn mới."],
      ["Hành động tạm thời đã hết lỗi?", "Vẫn làm GSTD – tạm thời chỉ giảm ảnh hưởng, chưa loại bỏ gốc."],
      ["Ai làm trưởng nhóm?", "Người phụ trách khu vực có vấn đề; coach hướng dẫn phương pháp."],
      ["Khi nào chuyển sang DMAIC?", "Lặp lại liên tục, GSTD làm lại vẫn chưa tìm ra gốc."],
    ];
    for (let i = 0; i < 4; i++) {
      const x = 0.6 + (i % 2) * 6.2, y = 1.5 + Math.floor(i / 2) * 2.4;
      card(s, x, y, 5.9, 2.15);
      await iconCircle(s, "question-mark", x + 0.25, y + 0.3, 0.65, T.accent4);
      txt(s, qa[i][0], { x: x + 1.1, y: y + 0.25, w: 4.6, h: 0.75, fontSize: 19, bold: true, color: T.dk1, valign: "middle" });
      txt(s, qa[i][1], { x: x + 1.1, y: y + 1.05, w: 4.6, h: 0.95, fontSize: 16, valign: "top" });
    }
  }
  {
    const s = await content("Thực hành: mỗi nhóm một GSTD thật", null, "Nhóm 3–5 người chọn một vấn đề hằng ngày ở khu vực mình, ví dụ: bụi vỏ lụa xì ở cửa trống rang; nước đọng ở phễu bột hồi lưu dưới sàn rung; khay rải không đều; hạt vón ở máy đóng gói; rò rỉ ở bơm dịch đặc. GO SEE tại xưởng khoảng 30 phút, THINK khoảng 45 phút, DO theo dõi 3 lần sau buổi học. Trình bày phiếu GSTD 3 phút mỗi nhóm.");
    const t = [["G", "30 phút tại xưởng", "Mô tả · sơ đồ · 4W1H · 5 câu tiêu chuẩn"], ["T", "45 phút", "Động não · xương cá · kiểm chứng · 5 Why · kế hoạch"], ["D", "Sau buổi học", "Làm · kiểm tra 3 lần · tiêu chuẩn · OPL"]];
    for (let i = 0; i < 3; i++) {
      const p = PH[t[i][0]];
      await tile(s, 0.6 + i * 4.1, 1.5, 3.85, 3.1, p.icon, p.color, `${p.name} – ${t[i][1]}`, t[i][2], { headSize: 18, subSize: 16 });
    }
    s.addShape(pres.shapes.LINE, { x: 0.6, y: 4.95, w: 12.1, h: 0, line: { color: T.dk2, width: 2, endArrowType: "triangle" } });
    await iconCircle(s, "award", 0.6, 5.25, 0.75, T.accent2);
    txt(s, "Kết quả: phiếu GSTD đủ 3 phần – trình bày 3 phút/nhóm", { x: 1.6, y: 5.25, w: 11, h: 0.75, fontSize: 19, bold: true, color: T.dk1, valign: "middle" });
  }
  {
    const s = await content("Kiểm tra nhanh", null, "Đáp án: 1-B (mô tả vấn đề và hành động tạm thời); 2-A (hỏi tiếp: đã được đào tạo chưa); 3-B (bất thường có số liệu); 4-C (loại bỏ bằng thiết kế); 5-B (3 lần liên tiếp không lặp lại).");
    const qs = [
      ["Việc đầu tiên khi KPI đỏ?", "A. Vẽ xương cá", "B. Mô tả + hành động tạm thời", "C. Tìm người làm sai"],
      ["Có chuẩn nhưng không tuân thủ. Hỏi tiếp?", "A. Đã được đào tạo chưa?", "B. Thông số đúng chưa?", "C. Hỏi 5 Why"],
      ["Câu trả lời 5 Why tốt?", "A. “Áp không phù hợp”", "B. “Áp thấp hơn chuẩn 7 bar”", "C. “Do vận hành”"],
      ["Giải pháp ưu tiên cao nhất?", "A. Checklist", "B. Đào tạo lại", "C. Loại bỏ bằng thiết kế"],
      ["Đóng GSTD khi nào?", "A. Hết lỗi 1 ca", "B. 3 lần liên tiếp không lặp lại", "C. Coach đồng ý miệng"],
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
    const s = newSlide("DARK_TITLE");
    await photo(s, "roasted_beans", 7.6, 0, 5.73, 7.5);
    steps(s, 0.8, 1.2, 2.0, 0.65, 14);
    s.addText("Bắt đầu từ hôm nay", { placeholder: "title" });
    s.addText("Đi xem tận nơi · Hỏi tại sao đến tận gốc · Biến bài học thành tiêu chuẩn", { placeholder: "body" });
    txt(s, "Icon: Tabler Icons (MIT) · Ảnh hạt rang: Wikimedia Commons (CC BY-SA 4.0) · Ảnh thiết bị: tài liệu đào tạo nội bộ", { x: 0.8, y: 6.7, w: 6.6, h: 0.4, fontSize: 10, color: "B9A79A" });
    s.addNotes("Mời mỗi học viên chọn một vấn đề hằng ngày ở khu vực mình để mở GSTD trong tuần này. Nhắc lại: đi xem tận nơi, hỏi tại sao đến tận gốc, và biến bài học thành tiêu chuẩn.");
  }

  await pres.writeFile({ fileName: OUT });
  try {
    const { applyTheme } = require("./apply_theme.js");
    await applyTheme(OUT, THEME);
  } catch (e) { console.warn("applyTheme skipped:", e.message); }
  console.log("Wrote", OUT);
}
main().catch((e) => { console.error(e); process.exit(1); });
