const pptxgen = require("pptxgenjs");
const path = require("path");
const { applyTheme } = require("/Users/ringotran/.claude/skills/synced/1df9ee70-c027-439c-a05f-38f8b4d06516_201a34e5-87de-487b-b6d6-d99ffd9fac52/pptx/scripts/apply_theme.js");

// Màu & bố cục theo mẫu Beamer HUST (AppliedStatistics/applied-statistical/main.pdf)
const NAVY = "003366", RED = "CE1527";
const THEME = {
  name: "HUST Navy",
  headFontFace: "Arial",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "231F20", lt1: "FFFFFF", dk2: NAVY, lt2: "EDF0F4",
    accent1: NAVY, accent2: RED, accent3: "2E7DAF", accent4: "6B7A90",
    accent5: "C9D6EA", accent6: "D9534F", hlink: "2E7DAF", folHlink: "6B7A90",
  },
};
const HEX = THEME.colors;
const ASSET = (f) => path.join(__dirname, "assets", f);

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
pres.title = "Giải pháp kỹ thuật của hệ thống Amazon Leo";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;

// Layouts
const ftxt = (text, x, w, align) => ({ text: { text, options: { x, y: 7.05, w, h: 0.3, fontSize: 10, bold: true, color: NAVY, align, valign: "middle", margin: 0 } } });
const FOOTER = [
  { image: { x: 10.9, y: 4.55, w: 1.72, h: 1.88, path: ASSET("pattern.png") } },
  { rect: { x: 0.867, y: 6.99, w: 12.12, h: 0.02, fill: { color: RED }, line: { color: RED, width: 0 } } },
  { image: { x: 0.347, y: 6.735, w: 0.348, h: 0.523, path: ASSET("logo_footer.png") } },
  ftxt("Next Generation Network", 0.867, 4.0, "left"),
  ftxt("Giải pháp kỹ thuật Amazon Leo", 4.4, 4.5, "center"),
  ftxt("12/2026", 10.9, 1.2, "right"),
];
const SLIDENUM = { x: 12.3, y: 7.05, w: 0.69, h: 0.3, fontSize: 10, bold: true, color: NAVY, align: "right", valign: "middle" };
const titlePh = (y, h) => ({ placeholder: { options: { name: "title", type: "title", x: 0.37, y, w: 12.6, h, fontSize: 24, bold: true, color: C.background1, valign: "middle", align: "left", margin: 0 }, text: "" } });
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: HEX.lt1 },
  objects: [
    { rect: { x: 0, y: 0.435, w: 13.333, h: 0.809, fill: { color: NAVY }, line: { color: NAVY, width: 0 } } },
    { rect: { x: 0, y: 1.305, w: 13.333, h: 0.056, fill: { color: RED }, line: { color: RED, width: 0 } } },
    titlePh(0.435, 0.809),
    ...FOOTER,
  ],
  slideNumber: SLIDENUM,
});
pres.defineSlideMaster({
  title: "AGENDA",
  background: { color: HEX.lt1 },
  objects: [
    { rect: { x: 0, y: 0, w: 13.333, h: 0.811, fill: { color: NAVY }, line: { color: NAVY, width: 0 } } },
    { rect: { x: 0, y: 0.87, w: 13.333, h: 0.056, fill: { color: RED }, line: { color: RED, width: 0 } } },
    titlePh(0, 0.811),
    ...FOOTER,
  ],
  slideNumber: SLIDENUM,
});
pres.defineSlideMaster({
  title: "TITLE",
  background: { path: ASSET("title_bg.png") },
  objects: [
    { image: { x: 0.423, y: 0.362, w: 0.556, h: 0.834, path: ASSET("logo_hust.png") } },
    { text: { text: "ĐẠI HỌC BÁCH KHOA HÀ NỘI", options: { x: 1.25, y: 0.56, w: 3.2, h: 0.32, fontSize: 14, bold: true, color: HEX.dk1, fontFace: "Arial", margin: 0, valign: "middle" } } },
    { text: { text: "HANOI UNIVERSITY OF SCIENCE AND TECHNOLOGY", options: { x: 1.25, y: 0.86, w: 3.2, h: 0.2, fontSize: 7.5, color: HEX.dk1, fontFace: "Arial", margin: 0, valign: "middle" } } },
    { image: { x: 4.6, y: 0.575, w: 1.393, h: 0.35, path: ASSET("logo_soict.png") } },
    { placeholder: { options: { name: "title", type: "title", x: 0.42, y: 3.0, w: 10.8, h: 0.75, fontSize: 30, bold: true, color: C.text2, valign: "middle", align: "left", margin: 0 }, text: "" } },
  ],
});

// Thanh điều hướng 5 phần (giống mẫu): tab hiện tại tô navy
const TABS = ["Vệ tinh & triển khai", "Liên kết giữa vệ tinh", "Vệ tinh – mặt đất", "Thiết bị mặt đất", "Đánh giá & hạn chế"];
const W_TAB = 13.333 / TABS.length;
// Dời & co nội dung cũ (thiết kế cho vùng y 1,3–6,8) vào vùng dưới thanh tiêu đề mới
const remap = (s, map) => {
  for (const m of ["addText", "addShape", "addChart", "addTable", "addImage"]) {
    const orig = s[m].bind(s);
    s[m] = (...a) => { const o = a[a.length - 1]; if (o && typeof o.y === "number") map(o); return orig(...a); };
  }
  return s;
};
const K = 0.91;
// Viết theo tọa độ thật trên slide (sau remap)
const Y = (y) => 1.3 + (y - 1.5) / K, H = (h) => h / K;
const content = (sectionTitle, tab) => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle });
  TABS.forEach((t, i) => s.addText(t, { x: i * W_TAB, y: 0, w: W_TAB, h: 0.435, align: "center", valign: "middle", margin: 0, fontSize: 12, bold: i === tab,
    color: i === tab ? "FFFFFF" : HEX.dk1, fill: { color: i === tab ? NAVY : "FFFFFF" } }));
  return remap(s, (o) => {
    if (o.objectName === "source") { o.y = 6.62; o.h = 0.3; return; }
    if (o.y < 1.2) return;
    o.y = 1.5 + (o.y - 1.3) * K;
    if (o.h) o.h *= K;
    if (o.rowH) o.rowH = Array.isArray(o.rowH) ? o.rowH.map((r) => r * K) : o.rowH * K;
  });
};
const agendaSlide = (sectionTitle) => remap(pres.addSlide({ masterName: "AGENDA", sectionTitle }), (o) => {
  if (o.objectName === "source") { o.y = 6.62; o.h = 0.3; return; }
  if (o.y >= 1.0) o.y -= 0.25;
});

const SRC = (s, txt) => s.addText(txt, { x: 0.867, y: 6.95, w: 11.3, h: 0.35, fontSize: 10, italic: true, color: C.accent4, margin: 0, isTextBox: true, objectName: "source" });
const card = (s, x, y, w, h, fill = C.background2) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: fill }, line: { color: fill }, rectRadius: 0.08 });
const img = (s, f, x, y, w, h) => s.addImage({ path: ASSET("leo/" + f), x, y, w, h, sizing: { type: "crop", w, h }, line: { color: "C9D6EA", width: 1 } });
const txt = (s, t, o) => s.addText(t, { isTextBox: true, margin: 0, color: C.text1, fontSize: 15, valign: "top", ...o });
const circleNum = (s, n, x, y, d = 0.5) => {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w: d, h: d, fill: { color: NAVY }, line: { color: NAVY } });
  s.addText(String(n), { x, y, w: d, h: d, align: "center", valign: "middle", bold: true, fontSize: 16, color: C.background1, margin: 0, isTextBox: true });
};
const stat = (s, big, label, x, y, w, color = C.text2) => {
  txt(s, big, { x, y, w, h: 0.75, fontSize: 34, bold: true, color, fontFace: THEME.headFontFace, valign: "bottom" });
  txt(s, label, { x, y: y + 0.8, w, h: 0.6, fontSize: 13, color: C.accent4 });
};
const bullets = (items, size = 15) => items.map((t, i) => ({ text: t, options: { bullet: { indent: 16 }, breakLine: i < items.length - 1, paraSpaceAfter: 6, fontSize: size } }));
const tblStyle = (rows, colW, x, y, opts = {}) => ({
  x, y, w: colW.reduce((a, b) => a + b, 0), colW, fontSize: opts.fontSize || 13, fontFace: "Calibri", color: HEX.dk1,
  border: { type: "solid", pt: 0.75, color: "C9D6EA" }, valign: "middle", margin: 0.06,
  rowH: opts.rowH,
});
const head = (cells) => cells.map((t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: HEX.dk2 } } }));

// ---- 1. Title
pres.addSection({ title: "Mở đầu" });
let s = pres.addSlide({ masterName: "TITLE", sectionTitle: "Mở đầu" });
txt(s, "MẠNG THẾ HỆ SAU (IT4922)", { x: 0.42, y: 2.45, w: 10.8, h: 0.5, fontSize: 20, bold: true, color: NAVY, fontFace: THEME.headFontFace, valign: "middle" });
s.addText("GIẢI PHÁP KỸ THUẬT CỦA HỆ THỐNG AMAZON LEO", { placeholder: "title" });
txt(s, "Mạng băng rộng vệ tinh quỹ đạo thấp", { x: 0.42, y: 3.75, w: 10.8, h: 0.45, fontSize: 19, color: HEX.dk1, valign: "middle" });
txt(s, "Trần Văn Hậu – 20262405M", { x: 0.42, y: 4.35, w: 10.8, h: 0.4, fontSize: 19, bold: true, color: RED, valign: "middle" });
txt(s, "Bùi Việt Hoàng – 20262408M", { x: 0.42, y: 4.75, w: 10.8, h: 0.4, fontSize: 19, bold: true, color: RED, valign: "middle" });
txt(s, "Hà Nội, tháng 12 năm 2026", { x: 0.42, y: 5.25, w: 10.8, h: 0.36, fontSize: 15, color: "5A5758", valign: "middle" });
s.addNotes("Giới thiệu đề tài. Tên Amazon Leo được dùng từ 13/11/2025 thay cho Project Kuiper – nguồn [5] (aboutamazon.com, bài 'Everything you need to know about Amazon Leo', câu đầu bài).");

// ---- 2. Agenda
s = agendaSlide("Mở đầu");
s.addText("Nội dung trình bày", { placeholder: "title" });
const agenda = [
  ["Vệ tinh & thông số triển khai", "Chòm sao, tần số, độ cao, chuyển động, năng lượng, vận hành, tuổi thọ, mô hình triển khai"],
  ["Giao tiếp giữa vệ tinh", "Liên kết quang (laser) OISL và mạng mesh trong không gian"],
  ["Giao tiếp vệ tinh – mặt đất", "Liên kết người dùng và gateway; chuyển giao, Doppler, độ trễ, can nhiễu"],
  ["Thiết bị thu phát mặt đất", "Leo Nano, Pro, Ultra, ăng-ten hàng không; chip Prometheus; gateway"],
  ["Hạn chế & đánh giá chất lượng", "Tiến độ, mốc FCC, phổ tần, thiên văn, rác vũ trụ; mô phỏng dung lượng"],
];
agenda.forEach((a, i) => {
  const y = 1.5 + i * 1.02;
  card(s, 0.6, y, 12.1, 0.86);
  circleNum(s, i + 1, 0.85, y + 0.18);
  txt(s, a[0], { x: 1.6, y: y + 0.1, w: 4.2, h: 0.66, fontSize: 18, bold: true, color: C.text2, valign: "middle" });
  txt(s, a[1], { x: 5.9, y: y + 0.1, w: 6.6, h: 0.66, fontSize: 14, valign: "middle" });
});
s.addNotes("Bố cục theo đúng 5 yêu cầu của đề tài. Mọi số liệu trên slide đều có nguồn ở chân trang; danh mục nguồn ở slide cuối, đánh số giống báo cáo.");

// ---- 3. Overview / architecture
pres.addSection({ title: "Vệ tinh & triển khai" });
s = content("Vệ tinh & triển khai", 0);
s.addText("Kiến trúc tổng thể: ba phân đoạn tích hợp", { placeholder: "title" });
// Cột trái: kiến trúc (sơ đồ 3 phân đoạn) — cột phải: thử nghiệm thực tế đã đi qua kiến trúc đó
txt(s, "Kiến trúc: ba phân đoạn", { x: 0.6, y: 1.35, w: 7.5, h: 0.45, fontSize: 17, bold: true, color: C.text2, valign: "middle" });
card(s, 2.35, 1.95, 4.0, 1.35, C.text2);
txt(s, "Không gian", { x: 2.6, y: 2.05, w: 3.5, h: 0.45, fontSize: 18, bold: true, color: C.background1, valign: "middle" });
txt(s, "3.232 vệ tinh LEO ở độ cao 590–630 km, kết nối với nhau bằng laser thành mạng mesh", { x: 2.6, y: 2.5, w: 3.5, h: 0.7, fontSize: 13, color: C.background1 });
const seg = [
  ["Mặt đất", "Trạm gateway, trạm TT&C và mạng cáp quang toàn cầu kết nối Internet / AWS", 0.6],
  ["Người dùng", "Thiết bị Leo Nano / Pro / Ultra dùng ăng-ten mảng pha; ăng-ten cho máy bay", 4.7],
];
seg.forEach((g) => {
  card(s, g[2], 4.6, 3.4, 1.75);
  txt(s, g[0], { x: g[2] + 0.25, y: 4.72, w: 2.9, h: 0.45, fontSize: 18, bold: true, color: C.text2, valign: "middle" });
  txt(s, g[1], { x: g[2] + 0.25, y: 5.2, w: 2.9, h: 1.05, fontSize: 13 });
});
const link = { line: { color: HEX.accent3, width: 2, beginArrowType: "triangle", endArrowType: "triangle" } };
s.addShape(pres.shapes.LINE, { x: 2.3, y: 3.3, w: 0.9, h: 1.3, flipH: true, ...link });
s.addShape(pres.shapes.LINE, { x: 5.5, y: 3.3, w: 0.9, h: 1.3, ...link });
txt(s, "Liên kết gateway\n(băng Ka)", { x: 0.6, y: 3.6, w: 1.75, h: 0.6, fontSize: 12, color: C.accent3, align: "right" });
txt(s, "Liên kết người dùng\n(băng Ka)", { x: 6.4, y: 3.6, w: 1.75, h: 0.6, fontSize: 12, color: C.accent3 });
s.addShape(pres.shapes.LINE, { x: 8.45, y: 1.4, w: 0, h: 5.0, line: { color: HEX.accent5, width: 1 } });
txt(s, "Kiểm chứng: thử nghiệm đầu cuối (11/2023)", { x: 8.75, y: 1.35, w: 4.0, h: 0.7, fontSize: 16, bold: true, color: C.text2, valign: "middle" });
[["Cáp quang AWS", "Mặt đất"], ["Gateway (Texas)", "Mặt đất"], ["Vệ tinh", "Không gian"], ["Thiết bị đầu cuối", "Người dùng"]].forEach((f, i) => {
  const y = 2.2 + i * 1.08;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 8.75, y, w: 4.0, h: 0.72, fill: { color: C.background1 }, line: { color: HEX.accent3, width: 1.5 }, rectRadius: 0.08 });
  txt(s, f[0], { x: 8.95, y, w: 2.4, h: 0.72, valign: "middle", fontSize: 15, bold: true, color: C.accent3 });
  txt(s, f[1], { x: 11.3, y, w: 1.3, h: 0.72, valign: "middle", align: "right", fontSize: 11, italic: true, color: C.accent4 });
  if (i < 3) s.addShape(pres.shapes.DOWN_ARROW, { x: 10.6, y: y + 0.76, w: 0.3, h: 0.28, fill: { color: C.accent2 }, line: { color: C.accent2 } });
});
SRC(s, "Nguồn: [5] mục ba thành phần; [1] cth.7 tr.2 (liên kết khách hàng / gateway băng Ka); [7] thử nghiệm end-to-end 11/2023");
s.addNotes("Ba thành phần: nguồn [5]. Hồ sơ FCC còn liệt kê SDN, trung tâm vận hành, trạm TT&C: [1] đoạn 4 trang 2. Liên kết khách hàng và gateway đều ở băng Ka: [1] chú thích 7 trang 2. Luồng AWS → gateway Texas → vệ tinh → terminal: [7] (Protoflight, 16/11/2023); nhãn phân đoạn bên cạnh mỗi bước là đối chiếu của học viên với sơ đồ kiến trúc. Quá trình cấp phép (nếu được hỏi): FCC 20-102 (30/7/2020) → sửa đổi debris DA 23-114 (2/2023) → 3.232 vệ tinh DA 24-224 (3/2024) → thêm băng V, Gen2, Polar (2/2026) → miễn trừ mốc 50% DA 26-553 (6/2026) – nguồn [1] đ.1–4; [2] đ.1; [3] đ.1; [4] đ.1, đ.3, cth.7–8.");

// ---- 4. Constellation
s = content("Vệ tinh & triển khai", 0);
s.addText("Chòm sao Gen1: 3.232 vệ tinh trên 4 lớp quỹ đạo", { placeholder: "title" });
s.addTable([
  head(["Lớp", "Độ cao", "Độ nghiêng", "Mặt phẳng × vệ tinh", "Số vệ tinh"]),
  ["1", "590 km", "33°", "782 × 1", "782"],
  ["2", "590 km", "30°", "1 × 2", "2"],
  ["3", "610 km", "42°", "1.292 × 1", "1.292"],
  ["4", "630 km", "51,9°", "289 × 4", "1.156"],
  [{ text: "Tổng", options: { bold: true } }, "", "", "", { text: "3.232", options: { bold: true } }],
], tblStyle(null, [0.9, 1.4, 1.5, 2.0, 1.3], 0.6, 1.5, { fontSize: 15, rowH: 0.52 }));
stat(s, "56°B – 56°N", "Vùng phủ sóng liên tục; phần lớn Alaska nằm ngoài vùng phục vụ", 8.3, 1.4, 4.4);
stat(s, "578", "Số vệ tinh cần để bắt đầu cung cấp dịch vụ (triển khai theo 5 pha)", 8.3, 3.0, 4.4);
stat(s, "+4.504", "Vệ tinh Gen2 (3.212) và Polar (1.292) được FCC cấp phép tháng 2/2026", 8.3, 4.6, 4.4, C.accent3);
SRC(s, "Nguồn: [3] DA 24-224 đ.4 tr.2; [1] FCC 20-102 đ.4–5, cth.5–6 tr.2; [4] DA 26-553 cth.8 tr.2");
s.addNotes("Bảng lớp quỹ đạo: [3] đoạn 4 trang 2 ('seven hundred eighty-two satellites at 590 km altitude and 33 degrees inclination...'). 56°N–56°S: [1] đoạn 4; Alaska: [1] chú thích 5. 578 vệ tinh, 5 pha: [1] đoạn 5. Gen2/Polar: [4] chú thích 8.");

// ---- 5. Frequencies
s = content("Vệ tinh & triển khai", 0);
s.addText("Tần số: băng Ka (17,7–30 GHz), bổ sung băng V", { placeholder: "title" });
// Bảng chỉ gồm các loại liên kết băng Ka (cùng một chủ đề); băng V tách thành dải riêng bên dưới
const lbl = (a, b) => [{ text: a, options: { bold: true, color: HEX.dk2, breakLine: true } }, { text: b, options: { fontSize: 11, color: HEX.accent4 } }];
s.addTable([
  head(["Loại liên kết (băng Ka)", "Đường xuống (vệ tinh → mặt đất)", "Đường lên (mặt đất → vệ tinh)"]),
  [{ text: lbl("Liên kết người dùng", "giữa vệ tinh và ăng-ten của khách hàng (Leo Nano / Pro / Ultra)") }, "17,7–18,6*  ·  18,8–19,3\n19,7–20,2 GHz", "28,5–29,1  ·  29,5–30,0 GHz"],
  [{ text: lbl("Liên kết gateway", "giữa vệ tinh và trạm gateway nối ra Internet / AWS") }, "19,3–20,2 GHz", "27,5–28,5  ·  29,1–30,0 GHz"],
  [{ text: lbl("Điều khiển (TT&C)", "đo xa, theo dõi và điều khiển vệ tinh; không truyền dữ liệu người dùng") }, "19,25–19,4 GHz", "27,5–28,05 GHz (3 đoạn con)"],
], tblStyle(null, [3.25, 3.0, 2.85], 0.6, Y(1.65), { fontSize: 14, rowH: [0.5, 0.85, 0.75, 0.75].map(H) }));
// Dải băng V
card(s, 0.6, Y(4.75), 9.1, H(1.05), "FBF1EA");
s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: Y(4.75), w: 0.08, h: H(1.05), fill: { color: RED }, line: { color: RED } });
txt(s, [{ text: "MỞ RỘNG 2026 — BĂNG V", options: { bold: true, color: HEX.accent6, fontSize: 15 } }, { text: "   FCC cấp thêm cho hệ thống Gen1", options: { fontSize: 12, color: HEX.accent4, breakLine: true } },
  { text: "Xuống: ", options: { bold: true, color: HEX.accent3 } }, { text: "37,5–42,5* GHz        " }, { text: "Lên: ", options: { bold: true, color: HEX.accent3 } }, { text: "47,2–52,4 GHz" }],
  { x: 0.9, y: Y(4.83), w: 8.6, h: H(0.9), fontSize: 14, valign: "middle" });
txt(s, "* 17,7–17,8 GHz và 42,0–42,5 GHz chỉ dùng ngoài lãnh thổ Mỹ. Dịch vụ: vệ tinh cố định (FSS) trên toàn băng; thêm vệ tinh di động (MSS) ở 19,7–20,2 / 29,5–30,0 GHz; đường tiếp sóng cho MSS (feeder link) ở 19,4–19,6 / 29,1–29,5 GHz.", { x: 0.6, y: Y(6.1), w: 9.1, h: H(0.48), fontSize: 11, italic: true, color: C.accent4 });
card(s, 9.9, Y(1.65), 2.85, H(4.39), "FBF1EA");
txt(s, "Ràng buộc khi sử dụng", { x: 10.1, y: Y(1.8), w: 2.5, h: H(0.36), fontSize: 15, bold: true, color: C.accent6 });
s.addText(bullets([
  "Nhiều đoạn băng là \"thứ cấp\" so với vệ tinh địa tĩnh (GSO): phải nhường và không được gây nhiễu, giữ tổng nhiễu (EPFD) dưới giới hạn tại Điều 22 của ITU",
  "Đoạn 27,5–28,35 GHz là thứ cấp so với mạng 5G sóng milimet tại Mỹ (UMFUS)",
  "Băng thông khả dụng ≈ 2,5 GHz mỗi chiều (theo thông số của Amazon)",
], 12.5), { x: 10.1, y: Y(2.3), w: 2.5, h: H(3.6), color: HEX.dk1, valign: "top", margin: 0, isTextBox: true });
SRC(s, "Nguồn: [1] FCC 20-102 đ.2 tr.1, cth.7 tr.2, đ.13–17 tr.4–5; [4] DA 26-553 cth.7 tr.2; [14] Pachler et al. tr.8");
s.addNotes("Danh sách băng tần chi tiết theo loại liên kết: [1] chú thích 7 trang 2 (customer links / gateway links / TT&C). FSS và MSS: [1] đoạn 2 trang 1. Băng V: [4] chú thích 7. 2,5 GHz mỗi chiều: [14] slide 8 (bảng thông số Amazon). Bảng trên slide đã gộp các đoạn liền kề. Bảng đầy đủ ở báo cáo Bảng 2.2.");

// ---- 6. Motion, energy, ops, lifetime
s = content("Vệ tinh & triển khai", 0);
s.addText("Chuyển động, năng lượng, vận hành và tuổi thọ", { placeholder: "title" });
stat(s, "590–630 km", "Độ cao hoạt động của 4 lớp quỹ đạo", 0.6, 1.3, 3.9);
stat(s, "±9 km", "Sai lệch tối đa so với độ cao quỹ đạo được ấn định", 4.7, 1.3, 3.9);
stat(s, "7 năm", "Tuổi thọ sứ mệnh mục tiêu", 8.8, 1.3, 3.9, C.accent3);
const ops = [
  ["Năng lượng", "Tấm pin mặt trời; ắc quy được bảo vệ bằng tấm chắn Whipple. Công suất chưa được công bố"],
  ["Động lực", "Động cơ đẩy Hall, nhiên liệu đủ cho cả sứ mệnh; chủ động né va chạm"],
  ["Xử lý", "Chip Prometheus xử lý tới 1 Tbps lưu lượng trên mỗi vệ tinh"],
  ["Kiểm chứng", "2 vệ tinh nguyên mẫu (10/2023) thành công 100% trong 30 ngày thử nghiệm"],
];
ops.forEach((o, i) => {
  const x = 0.6 + (i % 2) * 6.1, y = 3.0 + Math.floor(i / 2) * 1.05;
  card(s, x, y, 5.9, 0.9);
  txt(s, o[0], { x: x + 0.2, y: y + 0.1, w: 1.4, h: 0.7, fontSize: 15, bold: true, color: C.text2, valign: "middle" });
  txt(s, o[1], { x: x + 1.65, y: y + 0.1, w: 4.1, h: 0.7, fontSize: 13, valign: "middle" });
});
txt(s, "Rời quỹ đạo:", { x: 0.6, y: 5.25, w: 2.2, h: 0.5, fontSize: 15, bold: true, color: C.text2, valign: "middle" });
["Kết thúc sứ mệnh", "Hạ cận điểm xuống ≈ 350 km", "Viễn điểm dưới 400 km (độ cao ISS), xả hết nhiên liệu", "Rơi khỏi quỹ đạo trong ≤ 355 ngày"].forEach((f, i) => {
  const x = 2.8 + i * 2.5;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 5.2, w: 2.2, h: 0.65, fill: { color: C.background1 }, line: { color: HEX.accent3, width: 1.25 }, rectRadius: 0.08 });
  txt(s, f, { x: x + 0.05, y: 5.2, w: 2.1, h: 0.65, fontSize: 12, align: "center", valign: "middle", color: C.accent3, bold: true });
  if (i < 3) s.addShape(pres.shapes.RIGHT_ARROW, { x: x + 2.22, y: 5.42, w: 0.25, h: 0.22, fill: { color: C.accent2 }, line: { color: C.accent2 } });
});
txt(s, "Đã thực hiện thực tế: đưa 2 vệ tinh nguyên mẫu rời quỹ đạo từ tháng 5/2024", { x: 0.6, y: 6.05, w: 12, h: 0.4, fontSize: 13, italic: true, color: C.accent4 });
SRC(s, "Nguồn: [3] đ.4 (độ cao); [11] (±9 km, Hall, Whipple); [7] (pin mặt trời, 100%); [8] (1 Tbps); [2] DA 23-114 đ.9, 20–21; [1] đ.31; [12]");
s.addNotes("Độ cao 590–630 km: [3] đoạn 4 trang 2. ±9 km, động cơ Hall, tấm chắn Whipple: [11]. Pin mặt trời & tỷ lệ 100%: [7]. 1 Tbps/vệ tinh: [8]. 7 năm: [2] đoạn 9 trang 3 ('targeted mission lifetime of seven years'). 350 km, 400 km ISS: [2] đoạn 21 trang 7. 355 ngày: [1] đoạn 31 trang 9. Hạ quỹ đạo nguyên mẫu: [12].");

// ---- 7. Deployment chart
s = content("Vệ tinh & triển khai", 0);
s.addText("Mô hình triển khai: 432 vệ tinh sau 15 sứ mệnh thành công", { placeholder: "title" });
const missions = ["KA-01", "KA-02", "KF-01", "KF-02", "KA-03", "KF-03", "LA-04", "LE-01", "LA-05", "LA-06", "LE-02", "LA-07", "LE-03", "LA-08", "LE-04"];
const cum = [27, 54, 78, 102, 129, 153, 180, 212, 241, 270, 302, 331, 367, 396, 432];
s.addChart(pres.charts.BAR, [{ name: "Tích lũy", labels: missions, values: cum }], {
  x: 0.6, y: 1.35, w: 8.4, h: 5.4, barDir: "col", chartColors: [HEX.accent3],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 10, dataLabelColor: HEX.dk1, dataLabelFontFace: "+mn-lt",
  catAxisLabelFontSize: 10, catAxisLabelColor: HEX.accent4, catAxisLabelFontFace: "+mn-lt", catAxisLabelRotate: -45,
  valAxisLabelFontSize: 10, valAxisLabelColor: HEX.accent4, valAxisLabelFontFace: "+mn-lt", valAxisMaxVal: 500,
  valGridLine: { color: "E3E8F0", size: 0.5 }, catGridLine: { style: "none" }, showLegend: false,
  showTitle: true, title: "Số vệ tinh phóng thành công tích lũy (04/2025 – 11/2026)", titleFontSize: 13, titleColor: HEX.dk2, titleFontFace: "+mn-lt",
});
stat(s, "1.616", "Mốc 50% bắt buộc trước 30/7/2026", 9.4, 1.4, 3.3, C.accent6);
stat(s, "3.232", "Mốc 100% trước 30/7/2029 (không thay đổi)", 9.4, 2.95, 3.3);
card(s, 9.2, Y(4.3), 3.55, H(2.22));
[
  ["Tên lửa", "Atlas V, Falcon 9, Ariane 64, Vulcan", 0.52],
  ["Danh mục", "Hơn 200 sứ mệnh phóng", 0.36],
  ["Sản xuất", "30 vệ tinh / tuần", 0.36],
  ["Sự cố", "LV-01 mất 40 vệ tinh (15/11)", 0.36],
  ["Gần nhất", "LE-04 thêm 36 vệ tinh (24/11)", 0.36],
].reduce((y, r, i) => {
  txt(s, r[0], { x: 9.4, y: Y(y), w: 0.95, h: H(r[2]), fontSize: 12, bold: true, color: C.text2, valign: "middle" });
  txt(s, r[1], { x: 10.35, y: Y(y), w: 2.3, h: H(r[2]), fontSize: 12, color: i === 3 ? C.accent6 : C.text1, valign: "middle" });
  return y + r[2] + 0.04;
}, 4.4);
SRC(s, "Nguồn: [13] cập nhật 9/12/2026, danh sách sứ mệnh (tổng 432 do học viên cộng; biểu đồ chỉ tính sứ mệnh thành công); [1] đ.67b tr.23; [4] đ.3 tr.2, cth.36 tr.5");
s.addNotes("Số vệ tinh mỗi lần phóng: [13] trang Mission updates (danh sách Previous missions). Tổng 432 là phép cộng của học viên từ 15 sứ mệnh thành công (14 sứ mệnh đầu 396 VT + LE-04 ngày 24/11/2026 thêm 36 VT), khớp câu 'more than 400 satellites' trong [13] cập nhật 9/12/2026. Sứ mệnh 15 LV-01 (15/11/2026) mất 40 VT nên không tính vào biểu đồ. Mốc 50%/100%: [1] đoạn 67b trang 23; 1.616 vệ tinh: [4] đoạn 3 trang 2. 30 vệ tinh/tuần: [4] chú thích 36 trang 5. Sự cố Vulcan: [13] Editor's note.");

// ---- 8. OISL
pres.addSection({ title: "Giao tiếp" });
s = content("Giao tiếp", 1);
s.addText("Giao tiếp giữa vệ tinh: mạng mesh laser OISL", { placeholder: "title" });
stat(s, "100 Gbps", "Tốc độ đã đạt trên quỹ đạo (11/2023)", 0.6, 1.3, 3.0, C.accent3);
stat(s, "~1.000 km", "Khoảng cách liên kết trong thử nghiệm", 3.7, 1.3, 3.0);
stat(s, "2.600 km", "Khoảng cách thiết kế tối đa", 6.8, 1.3, 3.0);
stat(s, "25.000 km/h", "Vận tốc tương đối giữa 2 vệ tinh", 9.9, 1.3, 3.0);
card(s, 0.6, 3.05, 6.0, 2.15);
txt(s, "Đặc điểm", { x: 0.85, y: 3.2, w: 5.5, h: 0.4, fontSize: 18, bold: true, color: C.text2 });
s.addText(bullets([
  "Dùng laser hồng ngoại; mỗi vệ tinh có nhiều đầu cuối quang",
  "Amazon tự thiết kế, tối ưu về tốc độ, chi phí và độ tin cậy",
  "Nhanh hơn cáp quang khoảng 30% trên cùng quãng đường (ước tính của Amazon)",
  "Phục vụ vùng biển, vùng cực và vùng xa không có gateway",
], 13), { x: 0.85, y: 3.62, w: 5.5, h: 1.5, color: HEX.dk1, margin: 0, valign: "top", isTextBox: true });
// Sơ đồ liên kết laser giữa 2 vệ tinh
[["VỆ TINH A", 0.7], ["VỆ TINH B", 4.9]].forEach((v) => s.addText(v[0], { x: v[1], y: Y(5.5), w: 1.5, h: H(0.55), shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08, fill: { color: NAVY }, line: { color: NAVY }, color: "FFFFFF", bold: true, fontSize: 13, align: "center", valign: "middle", margin: 0 }));
s.addShape(pres.shapes.LINE, { x: 2.25, y: Y(5.775), w: 2.6, h: 0, line: { color: RED, width: 3, beginArrowType: "triangle", endArrowType: "triangle" } });
txt(s, "laser hồng ngoại · 100 Gbps", { x: 2.25, y: Y(5.38), w: 2.6, h: H(0.35), fontSize: 12, bold: true, color: C.accent2, align: "center", valign: "middle" });
txt(s, "~1.000 km, tối đa 2.600 km", { x: 2.25, y: Y(5.85), w: 2.6, h: H(0.35), fontSize: 11, color: C.accent4, align: "center", valign: "middle" });
s.addChart(pres.charts.BAR, [{ name: "Thông lượng", labels: ["Không ISL", "ISL 20 Gbps"], values: [41.4, 53.4] }], {
  x: 6.9, y: 3.05, w: 5.8, h: 3.6, barDir: "bar", chartColors: [HEX.accent4, HEX.accent3], invertedColors: [HEX.accent4],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 12, dataLabelColor: HEX.dk1, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "0.0\" Tbps\"",
  catAxisLabelFontSize: 12, catAxisLabelColor: HEX.accent4, catAxisLabelFontFace: "+mn-lt",
  valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false, valAxisMaxVal: 65,
  showTitle: true, title: "Mô phỏng MIT: thông lượng chòm sao đầy đủ", titleFontSize: 13, titleColor: HEX.dk2, titleFontFace: "+mn-lt",
});
SRC(s, "Nguồn: [6] Amazon OISL 14/12/2023; [10] (vùng không có gateway); [14] Pachler et al. tr.11–12 (ISL 20 Gbps là giả định của tác giả)");
s.addNotes("Mọi số liệu OISL lấy từ [6]: '100 Gbps links over a distance of nearly 621 miles (1,000 kilometers)', 'distances of up to 1,616 miles (2,600 km)', 'speeds of up to 15,534 miles per hour (25,000 km per hour)', 'approximately 30% faster', 'multiple optical terminals to connect many satellites at a time'. Biểu đồ: [14] slide 11–12 (41,4 vs 53,4 Tbps; ISL 20 Gbps là giá trị giả định của tác giả).\n\nLIÊN HỆ BÀI GIẢNG (phần suy luận, không phải số liệu công bố): Bài giảng 04 tr.20–21 (FSO, line-of-sight): OISL là laser không gian tự do điểm–điểm. Mỗi vệ tinh xử lý điện tử bằng chip Prometheus tới 1 Tbps [8], nên có chuyển đổi quang–điện tại mỗi nút, khác lightpath trong suốt kiểu gán bước sóng RWA. Amazon không công bố bước sóng OISL trong các nguồn đã dùng.");

// ---- 9. Ground link
s = content("Giao tiếp", 2);
s.addText("Giao tiếp vệ tinh – mặt đất", { placeholder: "title" });
stat(s, "35°", "Góc ngẩng tối thiểu (Starlink/OneWeb: 25°)", 0.6, 1.3, 3.9, C.accent3);
stat(s, "> 300", "Trạm gateway đang được xây dựng trên toàn cầu", 4.7, 1.3, 3.9);
stat(s, "2", "Số liên kết gateway đồng thời của mỗi vệ tinh (Starlink, OneWeb: 1)", 8.8, 1.3, 3.9);
// Bảng: 3 loại liên kết vô tuyến
s.addTable([
  head(["Liên kết", "Thiết bị mặt đất", "Vai trò / đặc điểm"]),
  [{ text: "Người dùng", options: { bold: true, color: HEX.dk2 } }, "Ăng-ten mảng pha trên thiết bị Leo Nano / Pro / Ultra", "Chuyển tiếp dữ liệu Internet; điều khiển chùm sóng bằng điện tử để bám theo vệ tinh"],
  [{ text: "Gateway", options: { bold: true, color: HEX.dk2 } }, "Trạm gateway mặt đất", "Chuyển tiếp dữ liệu giữa vệ tinh và mạng cáp quang của Amazon"],
  [{ text: "TT&C", options: { bold: true, color: HEX.dk2 } }, "Trạm đo xa, theo dõi và điều khiển (TT&C)", "Theo dõi và điều khiển vệ tinh; không truyền dữ liệu người dùng"],
], tblStyle(null, [1.3, 2.55, 3.4], 0.6, Y(3.05), { fontSize: 14, rowH: [0.45, 0.85, 0.85, 0.85].map(H) }));
// Sơ đồ đường đi dữ liệu (tọa độ thật qua Y/H)
const fbox = (t, x, y, w, fill, fs = 11) => s.addText(t, { x, y: Y(y), w, h: H(0.42), shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.06, fill: { color: fill }, line: { color: fill }, color: "FFFFFF", bold: true, fontSize: fs, align: "center", valign: "middle", margin: 0 });
const vline = (x, y, h, dash) => s.addShape(pres.shapes.LINE, { x, y: Y(y), w: 0, h: H(h), line: { color: HEX.accent3, width: 1.75, endArrowType: "triangle", ...(dash ? { dashType: "dash" } : {}) } });
const flab = (t, x, y, w, o = {}) => txt(s, t, { x, y: Y(y), w, h: H(0.3), fontSize: 9.5, bold: true, color: C.accent3, valign: "middle", ...o });
const DX = 8.2, DW = 4.55, AX = DX + 1.1; // AX: tâm cột vệ tinh A
fbox("THIẾT BỊ NGƯỜI DÙNG", DX, 3.0, 2.2, NAVY);
vline(AX, 3.43, 0.28); flab("người dùng (Ka)", AX + 0.08, 3.42, 1.6);
fbox("VỆ TINH A", DX, 3.72, 2.2, HEX.accent3);
fbox("VỆ TINH B", DX + 3.05, 3.72, 1.5, HEX.accent3);
s.addShape(pres.shapes.LINE, { x: DX + 2.22, y: Y(3.93), w: 0.81, h: 0, line: { color: RED, width: 2, beginArrowType: "triangle", endArrowType: "triangle" } });
flab("laser", DX + 2.22, 3.96, 0.81, { color: C.accent2, align: "center" });
flab("khi không có gateway bên dưới", DX + 2.2, 3.42, 2.35, { color: C.accent2, fontSize: 9, italic: true, bold: false, align: "right" });
vline(AX, 4.15, 0.28); flab("gateway (Ka)", AX + 0.08, 4.14, 1.2);
vline(DX + 3.8, 4.15, 0.28, true);
fbox("GATEWAY", DX, 4.44, DW, NAVY);
vline(AX, 4.87, 0.28); flab("cáp quang toàn cầu", AX + 0.08, 4.86, 2.0);
fbox("AWS EDGE GẦN NHẤT", DX, 5.16, DW, NAVY);
vline(AX, 5.59, 0.28); vline(DX + 3.45, 5.59, 0.28);
fbox("Internet / đám mây", DX, 5.88, 2.2, HEX.accent4);
fbox("Hạ tầng AWS doanh nghiệp", DX + 2.35, 5.88, 2.2, HEX.accent4, 10.5);
flab("Thông thường", DX, 6.31, 2.2, { color: C.accent4, align: "center", bold: false, italic: true });
flab("Doanh nghiệp: Direct to AWS", DX + 2.35, 6.31, 2.2, { color: C.accent4, align: "center", bold: false, italic: true });
SRC(s, "Nguồn: [14] tr.5–8, 16 (35°, 2 liên kết gateway đồng thời); [10] (> 300 gateway, cáp quang → AWS edge); [6] (laser); [1] đ.4, cth.7; [9] (Direct to AWS)");
s.addNotes("Góc ngẩng 35° và 2 liên kết gateway: [14] slide 8 (bảng Amazon, 'Number of gateway antennas: 2'), slide 16 ('# of simultaneous gateway antennas': Telesat 2, OneWeb 1, SpaceX 1, Amazon 2); nguồn không nêu loại ăng-ten. Dữ liệu luôn phải xuống một gateway; khi vệ tinh không có gateway bên dưới thì chuyển qua laser tới vệ tinh khác [6], [10]. >300 gateway: [10]. Gateway nối mạng cáp quang toàn cầu tới vị trí AWS gần nhất rồi ra Internet: [10] ('each of which uses our global fiber network to reach the nearest AWS edge location'). Gateway/TT&C/mạng toàn cầu: [5]; trạm TT&C: [1] đoạn 4. Mảng pha điều khiển chùm sóng bằng điện tử: [9], [10]. Direct to AWS: [9] ('connect directly to their cloud workloads using an AWS Transit Gateway or AWS Direct Connect Gateway').");

// ---- 10. Motion issues
s = content("Giao tiếp", 2);
s.addText("Vấn đề khi vệ tinh chuyển động và cách giải quyết", { placeholder: "title" });
// 4 vấn đề (theo bản người dùng sửa trực tiếp trong pptx, commit 0984fea)
const M = (t, o = {}) => ({ text: t, options: { fontFace: "Cambria Math", italic: true, ...o } }); // ký hiệu toán
const issues = [
  ["Chuyển giao giữa các vệ tinh", [{ text: "Vệ tinh và người dùng chuyển động tương đối với nhau nên thiết bị phải liên tục chuyển kết nối sang vệ tinh khác; với vệ tinh nguyên mẫu năm 2023, mỗi lần liên lạc chỉ kéo dài 30–120 giây." }],
    "Ăng-ten mảng pha không có bộ phận chuyển động, chuyển giao liền mạch giữa các vệ tinh, kể cả trên máy bay bay ở 933 km/h."],
  ["Dịch Doppler", [{ text: "Chuyển động tương đối làm tần số sóng Ka bị lệch tới ±330–570 kHz (tự tính theo  " },
    M("f"), M("D", { subscript: true }), M(" = ("), M("v"), M("r", { subscript: true }), M(" / "), M("c"), M(") · "), M("f"), { text: ",  " }, M("v"), M("r", { subscript: true }), M(" ≤ 5,7 km/s"), { text: " ở góc ngẩng 35°)." }],
    "Quỹ đạo vệ tinh dự đoán được nên hệ thống bù trước độ lệch tần số khi thu phát; dữ liệu quỹ đạo (ephemeris) được chia sẻ theo yêu cầu của FCC."],
  ["Trễ biến thiên", [{ text: "Vệ tinh bay ngang bầu trời nên khoảng cách từ người dùng tới vệ tinh thay đổi từ ~590 km đến ~1.000 km; trễ một chiều ≈ 2,0–3,4 ms (tự tính theo góc ngẩng 35°–90°)." }],
    "Biến thiên do hình học quỹ đạo, không triệt tiêu được; Amazon chưa công bố số đo hay cách xử lý độ trễ."],
  ["Can nhiễu", [{ text: "Vệ tinh LEO có thể đi qua giữa trạm mặt đất và vệ tinh địa tĩnh (GSO), hoặc thẳng hàng (in-line event) với vệ tinh của hệ NGSO khác." }],
    "Tuân thủ giới hạn EPFD (Điều 22) và Nghị quyết 76/85 của ITU; chia phổ trong lúc thẳng hàng theo quy tắc §25.261 của FCC."],
];
issues.forEach((it, i) => {
  const x = 0.6 + (i % 2) * 6.25, y = 1.65 + Math.floor(i / 2) * 2.38;
  card(s, x, Y(y), 6.0, H(2.22));
  circleNum(s, i + 1, x + 0.25, Y(y + 0.18), 0.45);
  txt(s, it[0], { x: x + 0.85, y: Y(y + 0.18), w: 4.9, h: H(0.45), fontSize: 17, bold: true, color: C.text2, valign: "middle" });
  const prob = it[1].map((r, k) => (k === it[1].length - 1 ? { text: r.text, options: { ...(r.options || {}), breakLine: true } } : r));
  txt(s, [...prob, { text: "→  ", options: { bold: true, color: HEX.accent3 } }, { text: it[2] }],
    { x: x + 0.25, y: Y(y + 0.72), w: 5.5, h: H(1.42), fontSize: 13, paraSpaceBefore: 5 });
});
SRC(s, "Nguồn: [10] (chuyển giao, 933 km/h); [7] (30–120 s); [9]; [1] FCC 20-102 đ.13–17, 28, 60, 62, cth.87 tr.12, đ.46. Số liệu Doppler và độ trễ do học viên tự tính (hình học 590–630 km, góc ngẩng 35°–90°).");
s.addNotes("Chuyển giao: [10] 'It then seamlessly hands off that link from one satellite to another as the aircraft and satellites move relative to each other'; 'no moving parts'. Cửa sổ 30–120 giây: [7] 'Each contact window ranged from approximately 30-120 seconds'. Ultra không bộ phận chuyển động: [9]. EPFD Điều 22: [1] đoạn 13–17; Nghị quyết 85: [1] đoạn 60; Nghị quyết 76: [1] đoạn 28; in-line event: [1] chú thích 87 trang 12 và đoạn 46; ephemeris §25.146: [1] đoạn 62. Doppler: tự tính fD=(vr/c)·f; vr là thành phần vận tốc dọc hướng nhìn, lớn nhất ở góc ngẩng thấp nhất: vr = v·R·cos(35°)/(R+h) ≈ 5,6–5,7 km/s (v ≈ 7,55–7,57 km/s là vận tốc quỹ đạo ở 590–630 km). Ka xuống ±330–380 kHz, lên ±515–570 kHz; bù trước nhờ quỹ đạo dự đoán được là cơ chế chung của LEO, Amazon không công bố chi tiết thuật toán — nói rõ là suy luận cơ chế. Trễ: tự tính khoảng cách nghiêng người dùng–vệ tinh ở độ cao 590–630 km: ~590 km (góc ngẩng 90°) đến ~950–1.010 km (góc ngẩng 35°), chia cho tốc độ ánh sáng được 2,0–3,4 ms một chiều. Động cơ Hall chỉ giữ độ cao quỹ đạo (±9 km [11]), không giữ được khoảng cách tới người dùng vì vệ tinh luôn bay ngang bầu trời. Mesh laser và gateway chỉ ảnh hưởng tổng quãng đường tới Internet, không khử được chênh lệch này. Amazon chưa công bố số đo độ trễ (xem slide 12).");

// ---- 11. Terminals
pres.addSection({ title: "Thiết bị mặt đất" });
s = content("Thiết bị mặt đất", 3);
s.addText("Thiết bị thu phát mặt đất", { placeholder: "title" });
// Ảnh so sánh chính thức Nano / Pro / Ultra (tỉ lệ 1755×684) + thẻ ăng-ten hàng không
s.addImage({ path: ASSET("leo/terminals-compare.jpg"), x: 0.85, y: Y(1.62), w: 8.25, h: H(8.25 * 684 / 1755) });
txt(s, "So sánh Leo Nano / Pro / Ultra — ảnh: Amazon Leo Technology", { x: 0.6, y: Y(4.85), w: 8.75, h: H(0.22), fontSize: 9, italic: true, color: C.accent4, align: "center" });
card(s, 9.9, Y(1.65), 2.85, H(3.4));
img(s, "aviation.jpg", 10.0, Y(1.75), 2.65, H(1.4));
txt(s, "Hàng không", { x: 10.0, y: Y(3.22), w: 2.65, h: H(0.4), fontSize: 17, bold: true, color: C.text2, align: "center" });
txt(s, "Up to 1 Gbps", { x: 10.0, y: Y(3.6), w: 2.65, h: H(0.45), fontSize: 20, bold: true, color: C.accent3, align: "center", fontFace: THEME.headFontFace });
txt(s, "400 Mbps uploads\n58 × 30 × 2.6 in", { x: 10.0, y: Y(4.1), w: 2.65, h: H(0.75), fontSize: 12, color: C.accent4, align: "center" });
s.addText(bullets([
  "Ăng-ten mảng pha điều khiển chùm sóng bằng điện tử: thay đổi độ lệch pha giữa các phần tử để đổi hướng chùm sóng mà không cần xoay cơ học, nhờ đó bám theo vệ tinh và chuyển giao liền mạch",
  "Chip băng gốc Prometheus có chức năng của modem 5G, trạm gốc di động và đường truyền vi ba (backhaul); được dùng chung cho thiết bị đầu cuối, vệ tinh và trạm gateway",
  "Chi phí sản xuất mục tiêu: dưới 500 USD/thiết bị (đặt năm 2020); dưới 400 USD/thiết bị với mẫu tiêu chuẩn thiết kế năm 2023 (nay là Leo Pro)",
], 12.5), { x: 0.6, y: Y(5.1), w: 9.1, h: H(1.42), color: HEX.dk1, margin: 0, valign: "top", isTextBox: true });
img(s, "chip.jpg", 10.05, Y(5.15), 2.65, H(1.2));
txt(s, "Chip Prometheus — ảnh: Amazon", { x: 10.05, y: Y(6.37), w: 2.65, h: H(0.2), fontSize: 9, italic: true, color: C.accent4 });
SRC(s, "Nguồn: [15] (Nano/Pro/Ultra: kích thước, khối lượng, tốc độ); [8] (Prometheus, chi phí); [9] (Ultra song công); [10] (ăng-ten hàng không)");
s.addNotes("Ảnh so sánh và thông số Nano 7x7 inch/2,2 lbs/100 Mbps, Pro 11x11 inch/5,3 lbs/400 Mbps, Ultra 20x30x1,9 inch/43,0 lbs/1 Gbps xuống, 400 Mbps lên: [15] leo.amazon.com/technology (truy cập 11/12/2026). Lưu ý: bản thiết kế Ultra năm 2023 trong [8] là 19x30 inch; số 20x30x1,9 inch là thông số hiện hành trên trang sản phẩm. Prometheus: [8]. Ultra full-duplex, không bộ phận chuyển động: [9]. Ăng-ten hàng không 58x30x2,6 inch (147x76x6,6 cm), 1 Gbps xuống / 400 Mbps lên đồng thời: [10]. Chi phí: [8] 'costs less than $500 to build' (mục tiêu 2020) và mẫu standard 2023 dưới 400 USD. Cơ chế mảng pha: mặt ăng-ten gồm nhiều phần tử bức xạ nhỏ; chip điều khiển độ lệch pha cấp cho từng phần tử, giao thoa tạo chùm sóng theo hướng mong muốn; đổi pha là đổi hướng chùm ngay, không bộ phận chuyển động [9][10].");

// ---- 12. Quality
pres.addSection({ title: "Đánh giá" });
s = content("Đánh giá", 4);
s.addText("Đánh giá chất lượng qua mô phỏng dung lượng", { placeholder: "title" });
s.addChart(pres.charts.BAR, [{ name: "Tbps", labels: ["Amazon (ISL)", "Amazon (không ISL)", "SpaceX (ISL)", "OneWeb (ISL)", "Telesat (ISL)"], values: [53.4, 41.4, 27.2, 30.3, 25.4] }], {
  x: 0.6, y: 1.35, w: 7.3, h: H(4.75), barDir: "bar", chartColors: [HEX.accent4], invertedColors: [HEX.accent4],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 12, dataLabelColor: HEX.dk1, dataLabelFontFace: "+mn-lt",
  catAxisLabelFontSize: 12, catAxisLabelColor: HEX.accent4, catAxisLabelFontFace: "+mn-lt", catAxisOrientation: "maxMin",
  dataLabelFormatCode: "0.0", valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false, valAxisMaxVal: 65,
  showTitle: true, title: "Thông lượng cực đại mô phỏng (Tbps) – cấu hình cấp phép năm 2020", titleFontSize: 13, titleColor: HEX.dk2, titleFontFace: "+mn-lt",
});
stat(s, "> 4.000", "Số ăng-ten gateway Amazon cần (nhiều nhất trong 4 hệ)", 8.3, 1.4, 4.4);
stat(s, "25–33%", "Mức sử dụng dung lượng vệ tinh trung bình (không ISL – có ISL)", 8.3, 2.95, 4.4);
stat(s, "100%", "Tỷ lệ thành công của sứ mệnh nguyên mẫu (thử nghiệm thực tế 2023)", 8.3, 4.5, 4.4, C.accent3);
txt(s, "Lưu ý: MIT (2021) mô phỏng cấu hình 3.236 vệ tinh cấp phép năm 2020, chưa có bản cho 3.232 vệ tinh; chưa có số đo độ trễ chính thức hay đo kiểm độc lập.", { x: 0.867, y: Y(6.32), w: 11.3, h: H(0.26), fontSize: 10, italic: true, color: C.accent4 });
SRC(s, "Nguồn: [14] Pachler et al. tr.8, 11–13 (ISL 20 Gbps là giả định của tác giả); [7]");
s.addNotes("Biểu đồ: [14] slide 12 (bảng Final constellation). OneWeb 30,3 Tbps có ISL 20 Gbps. Hơn 4.000 ăng-ten gateway: [14] slide 13 Conclusions. Mức sử dụng 25,2% (không ISL) – 32,5% (ISL): [14] slide 12. 100% thành công: [7].");

// ---- 13. Limitations
s = content("Đánh giá", 4);
s.addText("Hạn chế và vấn đề tồn tại", { placeholder: "title" });
const lim = [
  ["Chậm tiến độ", ["Mới phóng thành công 432 / 1.616 vệ tinh theo yêu cầu", "Tháng 1/2026 xin gia hạn mốc 50% thêm 24 tháng"]],
  ["Mất ưu tiên phổ", ["FCC miễn trừ có điều kiện (6/2026)", "Vệ tinh phóng sau 30/7/2026 mất quyền ưu tiên phổ đến 3/2028, hoặc sớm hơn nếu đạt mốc 50%"]],
  ["Rủi ro phóng", ["Sự cố Vulcan LV-01 (15/11/2026) làm mất 40 vệ tinh", "Phụ thuộc vào nhiều nhà cung cấp tên lửa"]],
  ["Thiên văn", ["FCC yêu cầu phối hợp với NSF để giảm ảnh hưởng tới quan sát thiên văn", "Báo cáo kết quả hằng năm"]],
  ["Rác vũ trụ", ["Nếu 1% vệ tinh không thải bỏ được, rủi ro va chạm ≈ 1/21", "FCC yêu cầu báo cáo 6 tháng một lần"]],
  ["Vùng phủ", ["Gen1 chỉ phủ từ 56°B đến 56°N", "Phần lớn Alaska nằm ngoài vùng phục vụ", "Hệ Polar phải triển khai đủ 100% trước 2/2035"]],
];
lim.forEach((l, i) => {
  const x = 0.6 + (i % 3) * 4.1, y = Y(1.68) + Math.floor(i / 3) * 2.6;
  card(s, x, y, 3.85, 2.4);
  circleNum(s, i + 1, x + 0.2, y + 0.2, 0.45);
  txt(s, l[0], { x: x + 0.8, y: y + 0.18, w: 2.9, h: 0.5, fontSize: 18, bold: true, color: C.text2, valign: "middle" });
  s.addText(bullets(l[1], 13.5), { x: x + 0.25, y: y + 0.82, w: 3.4, h: 1.45, color: HEX.dk1, margin: 0, valign: "top", isTextBox: true });
});
SRC(s, "Nguồn: [4] DA 26-553 đ.8–10, 15, cth.8; [13]; [2] DA 23-114 đ.9–11, 27, 50, 56; [1] đ.4, cth.5");
s.addNotes("Đơn xin gia hạn 30/1/2026, 180 VT lúc nộp, dự kiến 700 VT: [4] đoạn 8 trang 4. Nguyên nhân chậm: [4] đoạn 9. Mất ưu tiên đến 30/3/2028 (hoặc 30/10/2027): [4] đoạn 15 trang 7. Vulcan: [13]. Thiên văn (phối hợp NSF, báo cáo hằng năm): [2] đoạn 27 trang 9, đoạn 56 trang 13. Rủi ro 1/42 (0,5%) và 1/21 (1%): [2] đoạn 10 trang 3–4. Vùng phủ 56°B–56°N, Alaska: [1] đoạn 4, chú thích 5. Polar 50% trước 10/2/2032, 100% trước 10/2/2035: [4] chú thích 8.");

// ---- 14. Conclusion
pres.addSection({ title: "Kết luận" });
s = agendaSlide("Kết luận");
s.addText("Kết luận", { placeholder: "title" });
const concl = [
  ["Công nghệ", "Tích hợp theo chiều dọc: vệ tinh, laser 100 Gbps, chip Prometheus, ăng-ten mảng pha song công và hạ tầng AWS"],
  ["Vận hành bền vững", "Tuổi thọ 7 năm, chủ động né va chạm, rời quỹ đạo trong vòng 1 năm (đã kiểm chứng trên vệ tinh nguyên mẫu)"],
  ["Thách thức chính", "Tốc độ triển khai: mới đạt 432 / 1.616 vệ tinh ở mốc 50%, tạm thời mất quyền ưu tiên phổ tần"],
  ["Cần theo dõi", "Hiệu năng thực tế (độ trễ, tốc độ) khi dịch vụ thương mại được mở rộng"],
];
concl.forEach((c, i) => {
  const x = 0.6 + (i % 2) * 6.15, y = 1.75 + Math.floor(i / 2) * 2.25; // layout AGENDA: y ≥ 1 bị dời lên 0,25
  card(s, x, y, 5.95, 1.95);
  s.addShape(pres.shapes.RECTANGLE, { x, y: y + 0.25, w: 0.08, h: 1.45, fill: { color: i === 2 ? RED : NAVY }, line: { color: i === 2 ? RED : NAVY } });
  txt(s, c[0], { x: x + 0.35, y: y + 0.22, w: 5.3, h: 0.5, fontSize: 20, bold: true, color: i === 2 ? C.accent6 : C.text2, valign: "middle" });
  txt(s, c[1], { x: x + 0.35, y: y + 0.8, w: 5.3, h: 1.0, fontSize: 17, color: C.text1 });
});
SRC(s, "Nguồn: tổng hợp từ [1]–[15] như các slide trước");
s.addNotes("Mỗi ý trong kết luận đã có nguồn ở các slide trước: laser [6], Prometheus [8], Ultra [9], AWS [9]; 7 năm [2] đ.9; ≤ 1 năm [11], [12]; 432 [13] cập nhật 9/12/2026, 1.616 [4] đ.3.\n\nLIÊN HỆ MÔN HỌC (phần suy luận, không phải số liệu công bố): (a) Định tuyến: mesh laser là đồ thị biến thiên theo thời gian nhưng dự đoán được theo quỹ đạo — khác giả định topo tĩnh của OSPF (LSDB, cost, Bài giảng 02 tr.40–42) và RIP (hop count ≤15, tr.67). Amazon KHÔNG công bố dùng BGP/OSPF/RIP; hồ sơ FCC chỉ nêu hệ thống có chức năng 'software-defined network' — chỉ nói ở mức tương đồng kiến trúc SDN (tách mặt phẳng điều khiển/dữ liệu, Bài giảng 05), không khẳng định OpenFlow hay controller tập trung. TT&C là đo xa/bám/điều khiển vệ tinh, không đồng nghĩa kênh southbound SDN. (b) Tầng vật lý kết hợp vô tuyến Ka/V + quang laser (Bài giảng 01 tr.11: Copper/Optical/Radio).");

// ---- 15. References
s = agendaSlide("Kết luận");
s.addText("Tài liệu tham khảo", { placeholder: "title" });
const refs = [
  "[1] (Văn bản FCC) FCC 20-102, Kuiper Order and Authorization, 30/7/2020 – docs.fcc.gov/public/attachments/FCC-20-102A1.pdf",
  "[2] (Văn bản FCC) FCC DA 23-114, Kuiper Orbital Debris Modification, 08/2/2023 – docs.fcc.gov/public/attachments/DA-23-114A1_Rcd.pdf",
  "[3] (Văn bản FCC) FCC DA 24-224, Kuiper Modification (3.232 VT), 08/3/2024 – docs.fcc.gov/public/attachments/DA-24-224A1.pdf",
  "[4] (Văn bản FCC) FCC DA 26-553, Milestone Waiver, 05/6/2026 – docs.fcc.gov/public/attachments/DA-26-553A1.pdf",
  "[5] (Amazon chính thức) Amazon, Everything you need to know about Amazon Leo, 11/2025 – aboutamazon.com/…/what-is-amazon-project-kuiper",
  "[6] (Amazon chính thức) Amazon, Optical mesh network tests, 14/12/2023 – aboutamazon.com/…/amazon-project-kuiper-oisl-space-laser-december-2023-update",
  "[7] (Amazon chính thức) Amazon, Protoflight mission 100% success, 16/11/2023 – aboutamazon.com/…/protoflight-mission-november-2023-update",
  "[8] (Amazon chính thức) Amazon, First look at low-cost customer terminals, 14/3/2023 – aboutamazon.com/…/heres-your-first-look-at-project-kuipers-low-cost-customer-terminals",
  "[9] (Amazon chính thức) Amazon, Leo Ultra antenna & enterprise preview, 24/11/2025 – aboutamazon.com/news/amazon-leo/amazon-leo-satellite-internet-ultra-pro",
  "[10] (Amazon chính thức) Amazon, Gigabit antenna for commercial aviation, 13/4/2026 – aboutamazon.com/news/amazon-leo/amazon-leo-aviation-antenna-gigabit-wifi",
  "[11] (Amazon chính thức) Amazon, Safe, sustainable operations in space, 05/5/2023 – aboutamazon.com/…/amazon-project-kuiper-space-safety",
  "[12] (Amazon chính thức) Amazon, Wrap of prototype mission (deorbit), 23/5/2024 – aboutamazon.com/…/amazon-project-kuiper-deorbit-satellites",
  "[13] (Amazon chính thức) Amazon, Amazon Leo mission updates, cập nhật 9/12/2026 – aboutamazon.com/…/project-kuiper-satellite-rocket-launch-progress-updates",
  "[14] (Bài hội nghị IEEE) Pachler et al., IEEE ICC Workshops 2021, DOI 10.1109/ICCWorkshops50388.2021.9473799; số trang theo slide NITRD 19/4/2022",
  "[15] (Trang sản phẩm chính thức của Amazon) Amazon, Amazon Leo Technology | Leo Nano, Pro & Ultra – leo.amazon.com/technology (truy cập 11/12/2026)",
];
const refUrls = [
  "https://docs.fcc.gov/public/attachments/FCC-20-102A1.pdf",
  "https://docs.fcc.gov/public/attachments/DA-23-114A1_Rcd.pdf",
  "https://docs.fcc.gov/public/attachments/DA-24-224A1.pdf",
  "https://docs.fcc.gov/public/attachments/DA-26-553A1.pdf",
  "https://www.aboutamazon.com/news/innovation-at-amazon/what-is-amazon-project-kuiper",
  "https://www.aboutamazon.com/news/innovation-at-amazon/amazon-project-kuiper-oisl-space-laser-december-2023-update",
  "https://www.aboutamazon.com/news/innovation-at-amazon/amazon-project-kuiper-protoflight-mission-november-2023-update",
  "https://www.aboutamazon.com/news/innovation-at-amazon/heres-your-first-look-at-project-kuipers-low-cost-customer-terminals",
  "https://www.aboutamazon.com/news/amazon-leo/amazon-leo-satellite-internet-ultra-pro",
  "https://www.aboutamazon.com/news/amazon-leo/amazon-leo-aviation-antenna-gigabit-wifi",
  "https://www.aboutamazon.com/news/innovation-at-amazon/amazon-project-kuiper-space-safety",
  "https://www.aboutamazon.com/news/innovation-at-amazon/amazon-project-kuiper-deorbit-satellites",
  "https://www.aboutamazon.com/news/innovation-at-amazon/project-kuiper-satellite-rocket-launch-progress-updates",
  "https://dspace.mit.edu/handle/1721.1/145323",
  "https://leo.amazon.com/technology",
];
s.addText(refs.map((r, i) => ({ text: r, options: { breakLine: i < refs.length - 1, paraSpaceAfter: 2, hyperlink: { url: refUrls[i], tooltip: refUrls[i] } } })), { x: 0.6, y: 1.35, w: 12.1, h: 5.5, fontSize: 11.5, color: HEX.dk1, margin: 0, valign: "top", isTextBox: true });
s.addNotes("Bấm trực tiếp vào từng mục [1]–[15] để mở nguồn. Đường dẫn đầy đủ cũng có trong mục Tài liệu tham khảo của báo cáo và tệp Bang_doi_chieu_nguon.md.");

(async () => {
  const out = process.argv[2];
  await pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
  console.log("wrote", out);
})();
