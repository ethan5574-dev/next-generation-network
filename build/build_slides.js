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
const content = (sectionTitle, tab) => {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle });
  TABS.forEach((t, i) => s.addText(t, { x: i * W_TAB, y: 0, w: W_TAB, h: 0.435, align: "center", valign: "middle", margin: 0, fontSize: 12, bold: i === tab,
    color: i === tab ? "FFFFFF" : HEX.dk1, fill: { color: i === tab ? NAVY : "FFFFFF" } }));
  return remap(s, (o) => {
    if (o.objectName === "source") { o.y = 6.62; o.h = 0.3; return; }
    if (o.y < 1.2) return;
    o.y = 1.5 + (o.y - 1.3) * K;
    if (o.h) o.h *= K;
    if (o.rowH) o.rowH *= K;
  });
};
const agendaSlide = (sectionTitle) => remap(pres.addSlide({ masterName: "AGENDA", sectionTitle }), (o) => {
  if (o.objectName === "source") { o.y = 6.62; o.h = 0.3; return; }
  if (o.y >= 1.0) o.y -= 0.25;
});

const SRC = (s, txt) => s.addText(txt, { x: 0.867, y: 6.95, w: 11.3, h: 0.35, fontSize: 10, italic: true, color: C.accent4, margin: 0, isTextBox: true, objectName: "source" });
const card = (s, x, y, w, h, fill = C.background2) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: fill }, line: { color: fill }, rectRadius: 0.08 });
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
txt(s, "MẠNG THẾ HỆ MỚI – NEXT GENERATION NETWORK", { x: 0.42, y: 2.45, w: 10.8, h: 0.5, fontSize: 20, bold: true, color: NAVY, fontFace: THEME.headFontFace, valign: "middle" });
s.addText("GIẢI PHÁP KỸ THUẬT CỦA HỆ THỐNG AMAZON LEO", { placeholder: "title" });
txt(s, "Mạng băng rộng vệ tinh quỹ đạo thấp (tên cũ: Project Kuiper)", { x: 0.42, y: 3.75, w: 10.8, h: 0.45, fontSize: 19, color: HEX.dk1, valign: "middle" });
txt(s, "Học viên: Trần Văn Hậu", { x: 0.42, y: 4.35, w: 10.8, h: 0.42, fontSize: 19, bold: true, color: RED, valign: "middle" });
txt(s, "Giảng viên: Trương Thị Diệu Linh   ·   Hà Nội, tháng 12 năm 2026", { x: 0.42, y: 4.8, w: 10.8, h: 0.36, fontSize: 15, color: "5A5758", valign: "middle" });
s.addNotes("Giới thiệu đề tài. Tên Amazon Leo được dùng từ 13/11/2025 thay cho Project Kuiper – nguồn [5] (aboutamazon.com, bài 'Everything you need to know about Amazon Leo', câu đầu bài).");

// ---- 2. Agenda
s = agendaSlide("Mở đầu");
s.addText("Nội dung trình bày", { placeholder: "title" });
const agenda = [
  ["Vệ tinh & thông số triển khai", "Chòm sao, tần số, độ cao, chuyển động, năng lượng, vận hành, tuổi thọ, mô hình triển khai"],
  ["Giao tiếp giữa vệ tinh", "Liên kết quang (laser) OISL và mạng mesh trong không gian"],
  ["Giao tiếp vệ tinh – mặt đất", "Liên kết người dùng/gateway; handover, Doppler, trễ, can nhiễu"],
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
txt(s, "① Kiến trúc: ba phân đoạn", { x: 0.6, y: 1.35, w: 7.5, h: 0.45, fontSize: 17, bold: true, color: C.text2, valign: "middle" });
card(s, 2.35, 1.95, 4.0, 1.35, C.text2);
txt(s, "Không gian", { x: 2.6, y: 2.05, w: 3.5, h: 0.45, fontSize: 18, bold: true, color: C.background1, valign: "middle" });
txt(s, "3.232 vệ tinh LEO 590–630 km, liên kết laser tạo mạng mesh", { x: 2.6, y: 2.5, w: 3.5, h: 0.7, fontSize: 13, color: C.background1 });
const seg = [
  ["Mặt đất", "Gateway, ăng-ten TT&C, mạng toàn cầu, kết nối Internet / AWS", 0.6],
  ["Người dùng", "Ăng-ten mảng pha Leo Nano / Pro / Ultra, ăng-ten hàng không", 4.7],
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
txt(s, "② Kiểm chứng: thử nghiệm đầu – cuối (11/2023)", { x: 8.75, y: 1.35, w: 4.0, h: 0.7, fontSize: 16, bold: true, color: C.text2, valign: "middle" });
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
  head(["Lớp", "Độ cao", "Độ nghiêng", "Mặt phẳng × VT", "Số VT"]),
  ["1", "590 km", "33°", "782 × 1", "782"],
  ["2", "590 km", "30°", "1 × 2", "2"],
  ["3", "610 km", "42°", "1.292 × 1", "1.292"],
  ["4", "630 km", "51,9°", "289 × 4", "1.156"],
  [{ text: "Tổng", options: { bold: true } }, "", "", "", { text: "3.232", options: { bold: true } }],
], tblStyle(null, [0.9, 1.4, 1.5, 2.0, 1.3], 0.6, 1.5, { fontSize: 15, rowH: 0.52 }));
stat(s, "56°B – 56°N", "Vùng phủ liên tục; phần lớn Alaska không được phục vụ", 8.3, 1.4, 4.4);
stat(s, "578", "Vệ tinh đầu tiên đủ để bắt đầu dịch vụ (5 pha)", 8.3, 3.0, 4.4);
stat(s, "+4.504", "Gen2 (3.212) + Polar (1.292) được cấp phép 2/2026", 8.3, 4.6, 4.4, C.accent3);
txt(s, "Bản 2020: 784 @590 km, 1.296 @610 km, 1.156 @630 km = 3.236 VT, 98 mặt phẳng", { x: 0.6, y: 5.0, w: 7.2, h: 0.8, fontSize: 14, color: C.accent4 });
SRC(s, "Nguồn: [3] DA 24-224 đ.4 tr.2; [1] FCC 20-102 đ.4–5, cth.3, cth.5–6 tr.2; [4] DA 26-553 cth.8 tr.2");
s.addNotes("Bảng lớp quỹ đạo: [3] đoạn 4 trang 2 ('seven hundred eighty-two satellites at 590 km altitude and 33 degrees inclination...'). Cấu hình 2020: [1] chú thích 3 trang 2. 56°N–56°S: [1] đoạn 4; Alaska: [1] chú thích 5. 578 vệ tinh, 5 pha: [1] đoạn 5. Gen2/Polar: [4] chú thích 8.");

// ---- 5. Frequencies
s = content("Vệ tinh & triển khai", 0);
s.addText("Tần số: băng Ka (17,7–30 GHz), bổ sung băng V", { placeholder: "title" });
s.addTable([
  head(["Liên kết", "Xuống (vũ trụ → Trái Đất)", "Lên (Trái Đất → vũ trụ)"]),
  ["Khách hàng", "17,7–18,6* ; 18,8–19,3 ; 19,7–20,2 GHz", "28,5–29,1 ; 29,5–30,0 GHz"],
  ["Gateway", "19,3–20,2 GHz", "27,5–28,5 ; 29,1–30,0 GHz"],
  ["TT&C", "19,25–19,4 GHz", "27,5–28,05 GHz (3 đoạn con)"],
  ["Băng V (2026)", "37,5–42,5* GHz", "47,2–52,4 GHz"],
], tblStyle(null, [2.0, 3.6, 3.2], 0.6, 1.5, { fontSize: 15, rowH: 0.62 }));
txt(s, "* 17,7–17,8 GHz và 42,0–42,5 GHz chỉ dùng ngoài lãnh thổ Mỹ", { x: 0.6, y: 4.75, w: 8.8, h: 0.35, fontSize: 12, italic: true, color: C.accent4 });
card(s, 9.8, 1.5, 2.9, 4.9);
txt(s, "Ràng buộc", { x: 10.05, y: 1.65, w: 2.5, h: 0.4, fontSize: 18, bold: true, color: C.text2 });
s.addText(bullets([
  "Thứ cấp so với GSO ở nhiều băng → tuân thủ EPFD Điều 22 ITU",
  "27,5–28,35 GHz thứ cấp so với 5G mmWave (UMFUS)",
  "Băng thông khả dụng ≈ 2,5 GHz mỗi chiều",
], 14), { x: 10.05, y: 2.15, w: 2.5, h: 4.1, color: HEX.dk1, valign: "top", margin: 0, isTextBox: true });
txt(s, "Dịch vụ: FSS trên toàn băng; thêm MSS ở 19,7–20,2 / 29,5–30,0 GHz; feeder MSS 19,4–19,6 / 29,1–29,5 GHz", { x: 0.6, y: 5.3, w: 8.8, h: 0.8, fontSize: 14, color: C.text1 });
SRC(s, "Nguồn: [1] FCC 20-102 đ.2 tr.1, cth.7 tr.2, đ.13–17 tr.4–5; [4] DA 26-553 cth.7 tr.2; [14] Pachler et al. tr.8");
s.addNotes("Danh sách băng tần chi tiết theo loại liên kết: [1] chú thích 7 trang 2 (customer links / gateway links / TT&C). FSS và MSS: [1] đoạn 2 trang 1. Băng V: [4] chú thích 7. 2,5 GHz mỗi chiều: [14] slide 8 (bảng Amazon). Bảng trên slide đã gộp các đoạn liền kề; bảng đầy đủ ở báo cáo Bảng 2.2.");

// ---- 6. Motion, energy, ops, lifetime
s = content("Vệ tinh & triển khai", 0);
s.addText("Chuyển động, năng lượng, vận hành và tuổi thọ", { placeholder: "title" });
stat(s, "96,5–97,3 phút", "Chu kỳ quỹ đạo ở 590–630 km (tự tính, Kepler III)", 0.6, 1.3, 3.9);
stat(s, "≈ 7,5 km/s", "Vận tốc quỹ đạo (tự tính); giữ độ cao ±9 km", 4.7, 1.3, 3.9);
stat(s, "7 năm", "Tuổi thọ sứ mệnh mục tiêu", 8.8, 1.3, 3.9, C.accent3);
const ops = [
  ["Năng lượng", "Pin mặt trời; ắc quy được che chắn Whipple. Công suất chưa công bố"],
  ["Động lực", "Động cơ Hall + bình nhiên liệu đủ cả sứ mệnh; tránh va chạm chủ động"],
  ["Xử lý", "Chip Prometheus: tới 1 Tbps lưu lượng xử lý trên mỗi vệ tinh"],
  ["Kiểm chứng", "2 vệ tinh nguyên mẫu (10/2023): thành công 100% trong 30 ngày"],
];
ops.forEach((o, i) => {
  const x = 0.6 + (i % 2) * 6.1, y = 3.0 + Math.floor(i / 2) * 1.05;
  card(s, x, y, 5.9, 0.9);
  txt(s, o[0], { x: x + 0.2, y: y + 0.1, w: 1.4, h: 0.7, fontSize: 15, bold: true, color: C.text2, valign: "middle" });
  txt(s, o[1], { x: x + 1.65, y: y + 0.1, w: 4.1, h: 0.7, fontSize: 13, valign: "middle" });
});
txt(s, "Thải bỏ cuối đời:", { x: 0.6, y: 5.25, w: 2.2, h: 0.5, fontSize: 15, bold: true, color: C.text2, valign: "middle" });
["Kết thúc sứ mệnh", "Hạ cận điểm ≈ 350 km", "Viễn điểm < 400 km (ISS), xả nhiên liệu", "Rơi khỏi quỹ đạo ≤ 355 ngày"].forEach((f, i) => {
  const x = 2.8 + i * 2.5;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 5.2, w: 2.2, h: 0.65, fill: { color: C.background1 }, line: { color: HEX.accent3, width: 1.25 }, rectRadius: 0.08 });
  txt(s, f, { x: x + 0.05, y: 5.2, w: 2.1, h: 0.65, fontSize: 12, align: "center", valign: "middle", color: C.accent3, bold: true });
  if (i < 3) s.addShape(pres.shapes.RIGHT_ARROW, { x: x + 2.22, y: 5.42, w: 0.25, h: 0.22, fill: { color: C.accent2 }, line: { color: C.accent2 } });
});
txt(s, "Đã thực hiện thực tế: hạ quỹ đạo 2 vệ tinh nguyên mẫu từ 5/2024", { x: 0.6, y: 6.05, w: 12, h: 0.4, fontSize: 13, italic: true, color: C.accent4 });
SRC(s, "Nguồn: [3] đ.4 (độ cao); [11] (±9 km, Hall, Whipple); [7] (pin mặt trời, 100%); [8] (1 Tbps); [2] DA 23-114 đ.9, 20–21; [1] đ.31; [12]");
s.addNotes("Chu kỳ và vận tốc là tính toán của học viên: T = 2π√(a³/μ), v = √(μ/a), μ = 398600 km³/s², R = 6378 km, h từ [3]. ±9 km, động cơ Hall, tấm chắn Whipple: [11]. Pin mặt trời & tỷ lệ 100%: [7]. 1 Tbps/vệ tinh: [8]. 7 năm: [2] đoạn 9 trang 3 ('targeted mission lifetime of seven years'). 350 km, 400 km ISS: [2] đoạn 21 trang 7. 355 ngày: [1] đoạn 31 trang 9. Hạ quỹ đạo nguyên mẫu: [12].");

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
stat(s, "3.232", "Mốc 100% trước 30/7/2029 (giữ nguyên)", 9.4, 2.95, 3.3);
txt(s, "Tên lửa: Atlas V, Falcon 9, Ariane 64, Vulcan; >200 sứ mệnh trong danh mục. Sản xuất 30 VT/tuần.\n15/11/2026: LV-01 mất 40 VT; 24/11/2026: LE-04 phóng thêm 36 VT.", { x: 9.4, y: 4.55, w: 3.3, h: 2.2, fontSize: 13 });
SRC(s, "Nguồn: [13] cập nhật 9/12/2026, danh sách sứ mệnh (tổng 432 do học viên cộng; biểu đồ chỉ tính sứ mệnh thành công); [1] đ.67b tr.23; [4] đ.3 tr.2, cth.36 tr.5");
s.addNotes("Số vệ tinh mỗi lần phóng: [13] trang Mission updates (danh sách Previous missions). Tổng 432 là phép cộng của học viên từ 15 sứ mệnh thành công (14 sứ mệnh đầu 396 VT + LE-04 ngày 24/11/2026 thêm 36 VT), khớp câu 'more than 400 satellites' trong [13] cập nhật 9/12/2026. Sứ mệnh 15 LV-01 (15/11/2026) mất 40 VT nên không tính vào biểu đồ. Mốc 50%/100%: [1] đoạn 67b trang 23; 1.616 vệ tinh: [4] đoạn 3 trang 2. 30 vệ tinh/tuần: [4] chú thích 36 trang 5. Sự cố Vulcan: [13] Editor's note.");

// ---- 8. OISL
pres.addSection({ title: "Giao tiếp" });
s = content("Giao tiếp", 1);
s.addText("Giao tiếp giữa vệ tinh: mạng mesh laser OISL", { placeholder: "title" });
stat(s, "100 Gbps", "Tốc độ đã đạt trên quỹ đạo (11/2023)", 0.6, 1.3, 3.0, C.accent3);
stat(s, "~1.000 km", "Khoảng cách duy trì liên kết khi thử", 3.7, 1.3, 3.0);
stat(s, "2.600 km", "Khoảng cách thiết kế tối đa", 6.8, 1.3, 3.0);
stat(s, "25.000 km/h", "Vận tốc tương đối giữa 2 vệ tinh", 9.9, 1.3, 3.0);
card(s, 0.6, 3.05, 6.0, 3.6);
txt(s, "Giải pháp", { x: 0.85, y: 3.2, w: 5.5, h: 0.4, fontSize: 18, bold: true, color: C.text2 });
s.addText(bullets([
  "Laser hồng ngoại; nhiều đầu cuối quang trên mỗi vệ tinh",
  "Thiết kế nội bộ, tối ưu tốc độ, chi phí, độ tin cậy",
  "Truyền nhanh hơn cáp quang ~30% cùng quãng đường (ước tính của Amazon)",
  "Phục vụ đại dương, vùng cực, vùng xa không có gateway",
], 14), { x: 0.85, y: 3.7, w: 5.5, h: 2.8, color: HEX.dk1, margin: 0, valign: "top", isTextBox: true });
s.addChart(pres.charts.BAR, [{ name: "Thông lượng", labels: ["Không ISL", "ISL 20 Gbps"], values: [41.4, 53.4] }], {
  x: 6.9, y: 3.05, w: 5.8, h: 3.6, barDir: "bar", chartColors: [HEX.accent4, HEX.accent3], invertedColors: [HEX.accent4],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 12, dataLabelColor: HEX.dk1, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "0.0\" Tbps\"",
  catAxisLabelFontSize: 12, catAxisLabelColor: HEX.accent4, catAxisLabelFontFace: "+mn-lt",
  valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false, valAxisMaxVal: 65,
  showTitle: true, title: "Mô phỏng MIT: thông lượng chòm sao đầy đủ", titleFontSize: 13, titleColor: HEX.dk2, titleFontFace: "+mn-lt",
});
SRC(s, "Nguồn: [6] Amazon OISL 14/12/2023; [10] (vùng không có gateway); [14] Pachler et al. tr.11–12 (ISL 20 Gbps là giả định của tác giả)");
s.addNotes("Mọi số liệu OISL lấy từ [6]: '100 Gbps links over a distance of nearly 621 miles (1,000 kilometers)', 'distances of up to 1,616 miles (2,600 km)', 'speeds of up to 15,534 miles per hour (25,000 km per hour)', 'approximately 30% faster'. Biểu đồ: [14] slide 11–12 (41,4 vs 53,4 Tbps).");

// ---- 9. Ground link
s = content("Giao tiếp", 2);
s.addText("Giao tiếp vệ tinh – mặt đất", { placeholder: "title" });
stat(s, "35°", "Góc ngẩng tối thiểu (Starlink/OneWeb: 25°)", 0.6, 1.3, 3.0, C.accent3);
stat(s, "> 300", "Trạm gateway đang xây dựng toàn cầu", 3.7, 1.3, 3.0);
stat(s, "≈ 2–3,4 ms", "Trễ truyền một chiều vệ tinh ↔ mặt đất (tự tính)", 6.8, 1.3, 3.0);
stat(s, "30–50 ms", "RTT truy nhập LEO theo yêu cầu 3GPP", 9.9, 1.3, 3.0);
const gl = [
  ["Liên kết khách hàng", "Băng Ka riêng cho người dùng; ăng-ten mảng pha song công"],
  ["Liên kết gateway", "Đoạn băng Ka riêng; 2 ăng-ten gateway trên mỗi vệ tinh"],
  ["TT&C", "Kênh đo xa – điều khiển riêng 19,25–19,4 / 27,5–28,05 GHz"],
  ["Mạng lõi", "Gateway → PoP → Internet / AWS (Direct Connect, Transit Gateway)"],
];
gl.forEach((g, i) => {
  const y = 3.1 + i * 0.9;
  card(s, 0.6, y, 12.1, 0.75);
  txt(s, g[0], { x: 0.85, y, w: 3.0, h: 0.75, fontSize: 15, bold: true, color: C.text2, valign: "middle" });
  txt(s, g[1], { x: 3.9, y, w: 8.6, h: 0.75, fontSize: 14, valign: "middle" });
});
SRC(s, "Nguồn: [14] tr.5–8; [10]; [15] tr.5; [1] cth.7 tr.2; [5]; [9]. Trễ: tính theo khoảng cách nghiêng ở 590–630 km, góc ngẩng 35°–90°");
s.addNotes("Góc ngẩng 35° và 2 ăng-ten gateway: [14] slide 8 (bảng Amazon). >300 gateway: [10]. RTT 30–50 ms: [15] trang 5. Trễ 2,0–3,4 ms: học viên tự tính d = √((R+h)² − R²cos²ε) − R·sinε, chia cho c. Gateway/TT&C/mạng toàn cầu: [5]. Direct to AWS: [9].");

// ---- 10. Motion issues
s = content("Giao tiếp", 2);
s.addText("Vấn đề khi vệ tinh chuyển động và cách giải quyết", { placeholder: "title" });
const issues = [
  ["Handover định kỳ", "Vệ tinh chỉ ở trên 35° khoảng 3,5 phút mỗi lượt (tự tính); nguyên mẫu: cửa sổ 30–120 s", "Ăng-ten mảng pha lái chùm điện tử, không bộ phận chuyển động; hand-off giữa vệ tinh cả khi bay 933 km/h"],
  ["Dịch Doppler", "≈ ±340–380 kHz đường xuống, ±535–565 kHz đường lên Ka (tự tính); ngưỡng bù 480 kHz", "Quỹ đạo dự đoán được + vị trí thiết bị → bù Doppler trước; chia sẻ ephemeris"],
  ["Trễ biến thiên", "Khoảng cách nghiêng thay đổi liên tục; chênh lệch trễ tâm – rìa ô", "Quỹ đạo thấp; định tuyến qua laser và gateway dày đặc"],
  ["Can nhiễu", "LEO đi ngang tia GSO; sự kiện thẳng hàng với NGSO khác (Starlink…)", "Giới hạn EPFD Điều 22 + Nghị quyết 76/85 ITU; chia phổ khi có in-line event (§25.261)"],
];
issues.forEach((it, i) => {
  const x = 0.6 + (i % 2) * 6.15, y = 1.35 + Math.floor(i / 2) * 2.75;
  card(s, x, y, 5.95, 2.55);
  circleNum(s, i + 1, x + 0.2, y + 0.2, 0.45);
  txt(s, it[0], { x: x + 0.8, y: y + 0.18, w: 4.9, h: 0.5, fontSize: 18, bold: true, color: C.text2, valign: "middle" });
  txt(s, [{ text: "Vấn đề: ", options: { bold: true, color: HEX.accent6 } }, { text: it[1] }], { x: x + 0.25, y: y + 0.8, w: 5.5, h: 0.8, fontSize: 13 });
  txt(s, [{ text: "Giải pháp: ", options: { bold: true, color: HEX.accent3 } }, { text: it[2] }], { x: x + 0.25, y: y + 1.6, w: 5.5, h: 0.85, fontSize: 13 });
});
SRC(s, "Nguồn: [15] tr.5, 8, 17; [7] (30–120 s); [9], [10] (mảng pha, 933 km/h); [1] đ.13–17, 28, 62, cth.87, đ.46. Số “tự tính”: f_D = (v_r/c)·f, góc ngẩng 35°");
s.addNotes("Handover định kỳ: suy ra từ thời gian lượt bay ~3,5 phút (học viên tự tính) và cửa sổ 30–120 s ở [7]; yêu cầu thủ tục handover (chuẩn bị, thất bại, không mất dữ liệu): [15] trang 8. Doppler phụ thuộc băng tần và vận tốc tương đối, có thể bù nhờ chuyển động dự đoán được: [15] trang 8; ngưỡng 480 kHz băng Ka: [15] bảng trang 17. Trễ biến thiên: [15] trang 5 và 8. EPFD: [1] đoạn 13–17; Res.76: [1] đoạn 28; in-line event: [1] chú thích 87 trang 12. Ăng-ten không bộ phận chuyển động: [9]; hand-off giữa vệ tinh khi bay 933 km/h: [10]. Cửa sổ 30–120 giây: [7].");

// ---- 11. Terminals
pres.addSection({ title: "Thiết bị mặt đất" });
s = content("Thiết bị mặt đất", 3);
s.addText("Thiết bị thu phát mặt đất", { placeholder: "title" });
const terms = [
  ["Leo Nano", "7 × 7 inch", "100 Mbps", "xuống", 0.5],
  ["Leo Pro", "11 × 11 inch", "400 Mbps", "xuống", 0.8],
  ["Leo Ultra", "19 × 30 inch", "1 Gbps", "xuống · 400 Mbps lên", 1.25],
  ["Hàng không", "147 × 76 × 6,6 cm", "1 Gbps", "xuống · 400 Mbps lên", 1.6],
];
terms.forEach((t, i) => {
  const x = 0.6 + i * 3.1;
  card(s, x, 1.4, 2.85, 3.6);
  const sq = t[4];
  s.addShape(pres.shapes.RECTANGLE, { x: x + (2.85 - sq) / 2, y: 1.6 + (1.6 - sq * (i >= 2 ? 0.62 : 1)) / 2, w: sq, h: sq * (i >= 2 ? 0.62 : 1), fill: { color: C.text2 }, line: { color: HEX.accent5, width: 1 } });
  txt(s, t[0], { x: x + 0.2, y: 3.3, w: 2.45, h: 0.45, fontSize: 18, bold: true, color: C.text2, align: "center" });
  txt(s, t[2], { x: x + 0.2, y: 3.75, w: 2.45, h: 0.5, fontSize: 24, bold: true, color: C.accent3, align: "center", fontFace: THEME.headFontFace });
  txt(s, t[3] + "\n" + t[1], { x: x + 0.2, y: 4.25, w: 2.45, h: 0.7, fontSize: 12, color: C.accent4, align: "center" });
});
s.addText(bullets([
  "Mảng pha băng Ka điều hướng điện tử; Ultra và ăng-ten hàng không song công, không bộ phận chuyển động",
  "Chip băng gốc Prometheus (modem 5G + trạm gốc + backhaul vi ba) dùng chung cho terminal, vệ tinh và gateway",
  "Mục tiêu chi phí: < 500 USD (2020); Pro (bản 2023) < 400 USD, < 5 pound",
], 14), { x: 0.6, y: 5.2, w: 12.1, h: 1.6, color: HEX.dk1, margin: 0, valign: "top", isTextBox: true });
SRC(s, "Nguồn: [5] (Nano/Pro/Ultra); [8] (kích thước Ultra 2023, Prometheus, chi phí); [9] (Ultra song công); [10] (ăng-ten hàng không). Hình vẽ tương đối, không theo tỷ lệ chính xác");
s.addNotes("Nano 7×7 inch 100 Mbps, Pro 11×11 inch 400 Mbps, Ultra 1 Gbps xuống / 400 Mbps lên: [5]. Kích thước 19×30 inch: [8] (bản thiết kế 2023, tên cũ 'high-bandwidth'). Prometheus: [8]. Ultra full-duplex, không bộ phận chuyển động: [9]. Ăng-ten hàng không 147×76×6,6 cm: [10].");

// ---- 12. Quality
pres.addSection({ title: "Đánh giá" });
s = content("Đánh giá", 4);
s.addText("Đánh giá chất lượng qua mô phỏng dung lượng", { placeholder: "title" });
s.addChart(pres.charts.BAR, [{ name: "Tbps", labels: ["Amazon (ISL)", "Amazon (không ISL)", "SpaceX (ISL)", "OneWeb (ISL)", "Telesat (ISL)"], values: [53.4, 41.4, 27.2, 30.3, 25.4] }], {
  x: 0.6, y: 1.35, w: 7.3, h: 5.4, barDir: "bar", chartColors: [HEX.accent4], invertedColors: [HEX.accent4],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 12, dataLabelColor: HEX.dk1, dataLabelFontFace: "+mn-lt",
  catAxisLabelFontSize: 12, catAxisLabelColor: HEX.accent4, catAxisLabelFontFace: "+mn-lt", catAxisOrientation: "maxMin",
  dataLabelFormatCode: "0.0", valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false, valAxisMaxVal: 65,
  showTitle: true, title: "Thông lượng cực đại mô phỏng – chòm sao hoàn chỉnh (Tbps)", titleFontSize: 13, titleColor: HEX.dk2, titleFontFace: "+mn-lt",
});
stat(s, "> 4.000", "Ăng-ten gateway cần cho Amazon (lớn nhất)", 8.3, 1.4, 4.4);
stat(s, "25–33%", "Mức sử dụng vệ tinh trung bình của Amazon", 8.3, 2.95, 4.4);
stat(s, "100%", "Thành công sứ mệnh nguyên mẫu (2023)", 8.3, 4.5, 4.4, C.accent3);
txt(s, "Chưa có số đo độ trễ (ms) chính thức hay đo kiểm độc lập quy mô lớn", { x: 8.3, y: 6.0, w: 4.4, h: 0.8, fontSize: 13, italic: true, color: C.accent6 });
SRC(s, "Nguồn: [14] Pachler et al. tr.11–13 (cấu hình 3.236 VT năm 2020; ISL 20 Gbps giả định); [7]");
s.addNotes("Biểu đồ: [14] slide 12 (bảng Final constellation). OneWeb 30,3 Tbps có ISL 20 Gbps. Hơn 4.000 ăng-ten gateway: [14] slide 13 Conclusions. Mức sử dụng 25,2% (không ISL) – 32,5% (ISL): [14] slide 12. 100% thành công: [7].");

// ---- 13. Limitations
s = content("Đánh giá", 4);
s.addText("Hạn chế và vấn đề tồn tại", { placeholder: "title" });
const lim = [
  ["Chậm tiến độ", "432 VT so với 1.616 VT yêu cầu; 1/2026 xin gia hạn 24 tháng"],
  ["Mất ưu tiên phổ", "FCC miễn trừ 6/2026 nhưng VT phóng sau 30/7/2026 mất ưu tiên tối đa đến 3/2028 (hoặc khi đạt 50%)"],
  ["Rủi ro phóng", "Vulcan LV-01 (15/11/2026) mất 40 VT; phụ thuộc nhiều nhà phóng"],
  ["Thiên văn", "92% VT vận hành sáng hơn giới hạn IAU; cấp sao TB 6,28"],
  ["Rác vũ trụ", "Thải bỏ hỏng 1% → rủi ro va chạm ≈ 1/21; FCC yêu cầu báo cáo bán niên"],
  ["Vùng phủ & mưa", "Chỉ 56°B–56°N đến khi có Polar; mưa băng Ka cần dự trữ 20–30 dB"],
];
lim.forEach((l, i) => {
  const x = 0.6 + (i % 3) * 4.1, y = 1.4 + Math.floor(i / 3) * 2.65;
  card(s, x, y, 3.85, 2.4);
  circleNum(s, i + 1, x + 0.2, y + 0.2, 0.45);
  txt(s, l[0], { x: x + 0.8, y: y + 0.18, w: 2.9, h: 0.5, fontSize: 18, bold: true, color: C.text2, valign: "middle" });
  txt(s, l[1], { x: x + 0.25, y: y + 0.85, w: 3.4, h: 1.4, fontSize: 14 });
});
SRC(s, "Nguồn: [4] DA 26-553 đ.8–10, 15; [13]; [16] Mallama et al. tr.1; [2] DA 23-114 đ.9–11, 50; [1] đ.4, cth.5; [15] tr.8");
s.addNotes("Đơn xin gia hạn 30/1/2026, 180 VT lúc nộp, dự kiến 700 VT: [4] đoạn 8 trang 4. Nguyên nhân chậm: [4] đoạn 9. Mất ưu tiên đến 30/3/2028 (hoặc 30/10/2027): [4] đoạn 15 trang 7. Vulcan: [13]. 92%, cấp sao 6,28, 1.938 quan sát: [16] tóm tắt trang 1 (chưa bình duyệt). Rủi ro 1/42 (0,5%) và 1/21 (1%): [2] đoạn 10 trang 3–4. Mưa 20–30 dB: [15] trang 8.");

// ---- 14. Conclusion
pres.addSection({ title: "Kết luận" });
s = agendaSlide("Kết luận");
s.addText("Kết luận", { placeholder: "title" });
const concl = [
  ["Công nghệ", "Tích hợp dọc: vệ tinh + laser 100 Gbps + chip Prometheus + mảng pha song công + AWS"],
  ["Vận hành bền vững", "Tuổi thọ 7 năm, cơ động chủ động, rời quỹ đạo ≤ 1 năm (đã kiểm chứng)"],
  ["Thách thức chính", "Tốc độ triển khai: 432 / 1.616 VT ở mốc 50%, mất ưu tiên phổ tạm thời"],
  ["Cần theo dõi", "Hiệu năng thực tế (độ trễ, tốc độ) khi dịch vụ thương mại mở rộng"],
];
concl.forEach((c, i) => {
  const y = 1.8 + i * 1.15;
  circleNum(s, i + 1, 0.8, y + 0.15, 0.5);
  txt(s, c[0], { x: 1.55, y, w: 3.3, h: 0.8, fontSize: 19, bold: true, color: C.text2, valign: "middle" });
  txt(s, c[1], { x: 4.9, y, w: 7.8, h: 0.8, fontSize: 16, color: C.text1, valign: "middle" });
});
SRC(s, "Nguồn: tổng hợp từ [1]–[16] như các slide trước");
s.addNotes("Mỗi ý trong kết luận đã có nguồn ở các slide trước: laser [6], Prometheus [8], Ultra [9], AWS [9]; 7 năm [2] đ.9; ≤ 1 năm [11], [12]; 432 [13] cập nhật 9/12/2026, 1.616 [4] đ.3.");

// ---- 15. References
s = agendaSlide("Kết luận");
s.addText("Tài liệu tham khảo", { placeholder: "title" });
const refs = [
  "[1] FCC 20-102, Kuiper Order and Authorization, 30/7/2020 – docs.fcc.gov/public/attachments/FCC-20-102A1.pdf",
  "[2] FCC DA 23-114, Kuiper Orbital Debris Modification, 08/2/2023 – docs.fcc.gov/public/attachments/DA-23-114A1_Rcd.pdf",
  "[3] FCC DA 24-224, Kuiper Modification (3.232 VT), 08/3/2024 – docs.fcc.gov/public/attachments/DA-24-224A1.pdf",
  "[4] FCC DA 26-553, Milestone Waiver, 05/6/2026 – docs.fcc.gov/public/attachments/DA-26-553A1.pdf",
  "[5] Amazon, Everything you need to know about Amazon Leo, 11/2025 – aboutamazon.com/…/what-is-amazon-project-kuiper",
  "[6] Amazon, Optical mesh network tests, 14/12/2023 – aboutamazon.com/…/amazon-project-kuiper-oisl-space-laser-december-2023-update",
  "[7] Amazon, Protoflight mission 100% success, 16/11/2023 – aboutamazon.com/…/protoflight-mission-november-2023-update",
  "[8] Amazon, First look at low-cost customer terminals, 14/3/2023 – aboutamazon.com/…/heres-your-first-look-at-project-kuipers-low-cost-customer-terminals",
  "[9] Amazon, Leo Ultra antenna & enterprise preview, 24/11/2025 – aboutamazon.com/news/amazon-leo/amazon-leo-satellite-internet-ultra-pro",
  "[10] Amazon, Gigabit antenna for commercial aviation, 13/4/2026 – aboutamazon.com/news/amazon-leo/amazon-leo-aviation-antenna-gigabit-wifi",
  "[11] Amazon, Safe, sustainable operations in space, 05/5/2023 – aboutamazon.com/…/amazon-project-kuiper-space-safety",
  "[12] Amazon, Wrap of prototype mission (deorbit), 23/5/2024 – aboutamazon.com/…/amazon-project-kuiper-deorbit-satellites",
  "[13] Amazon, Amazon Leo mission updates, cập nhật 9/12/2026 – aboutamazon.com/…/project-kuiper-satellite-rocket-launch-progress-updates",
  "[14] Pachler, del Portillo, Crawley, Cameron, IEEE ICC Workshops 2021 (MIT DSpace 1721.1/145323); slide NITRD 19/4/2022",
  "[15] Darwish et al., LEO Satellites in 5G and Beyond Networks, IEEE Access 2022 – arxiv.org/pdf/2110.08654",
  "[16] Mallama et al. (IAU CPS), Brightness of Amazon Leo Satellites, 12/1/2026 – arxiv.org/pdf/2601.07708",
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
  "https://arxiv.org/pdf/2110.08654",
  "https://arxiv.org/pdf/2601.07708",
];
s.addText(refs.map((r, i) => ({ text: r, options: { breakLine: i < refs.length - 1, paraSpaceAfter: 2, hyperlink: { url: refUrls[i], tooltip: refUrls[i] } } })), { x: 0.6, y: 1.35, w: 12.1, h: 5.5, fontSize: 12, color: HEX.dk1, margin: 0, valign: "top", isTextBox: true });
s.addNotes("Bấm trực tiếp vào từng mục [1]–[16] để mở nguồn. Đường dẫn đầy đủ cũng có trong mục Tài liệu tham khảo của báo cáo và tệp Bang_doi_chieu_nguon.md.");

(async () => {
  const out = process.argv[2];
  await pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
  console.log("wrote", out);
})();
