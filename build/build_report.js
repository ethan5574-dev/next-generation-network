const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell,
  WidthType, ShadingType, BorderStyle, LevelFormat, PageBreak, Footer, PageNumber, TableOfContents,
} = require("docx");

const FONT = "Times New Roman";
const SZ = 26; // 13pt
const TEXT_W = 9071; // A4 width 11906 - left 1701 (3cm) - right 1134 (2cm)

// ---------- helpers ----------
// Inline markup: **bold**, *italic*
function runs(text, base = {}) {
  const out = [];
  const re = /(\*\*[^*]+\*\*|\*[^*]+\*)/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
    const t = m[0];
    if (t.startsWith("**")) out.push(new TextRun({ text: t.slice(2, -2), bold: true, ...base }));
    else out.push(new TextRun({ text: t.slice(1, -1), italics: true, ...base }));
    last = m.index + t.length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
  return out;
}
const P = (t, o = {}) => new Paragraph({ children: runs(t), alignment: AlignmentType.JUSTIFIED, indent: { firstLine: 567 }, ...o });
const PC = (t, o = {}) => new Paragraph({ children: runs(t, o.run || {}), alignment: AlignmentType.CENTER, ...o });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const H3 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(t)] });
const B = (t) => new Paragraph({ children: runs(t), numbering: { reference: "bul", level: 0 }, alignment: AlignmentType.JUSTIFIED });
const CAP = (t) => new Paragraph({ children: runs(t, { italics: true, size: 24 }), alignment: AlignmentType.CENTER, spacing: { before: 60, after: 160 } });
const BR = () => new Paragraph({ children: [new PageBreak()] });

const border = { style: BorderStyle.SINGLE, size: 4, color: "808080" };
const borders = { top: border, bottom: border, left: border, right: border };
function table(headers, rows, widths) {
  const sum = widths.reduce((a, b) => a + b, 0);
  const w = widths.map((x) => Math.round((x / sum) * TEXT_W));
  w[w.length - 1] += TEXT_W - w.reduce((a, b) => a + b, 0);
  const cell = (txt, i, head) => new TableCell({
    borders, width: { size: w[i], type: WidthType.DXA },
    shading: head ? { fill: "D9E2F3", type: ShadingType.CLEAR, color: "auto" } : undefined,
    margins: { top: 50, bottom: 50, left: 90, right: 90 },
    children: String(txt).split("|").map((line) => new Paragraph({
      children: runs(line, { size: 22, bold: head || undefined }),
      alignment: head ? AlignmentType.CENTER : AlignmentType.LEFT,
      spacing: { line: 260, before: 0, after: 0 },
    })),
  });
  return new Table({
    width: { size: TEXT_W, type: WidthType.DXA }, columnWidths: w,
    rows: [
      new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, i, true)) }),
      ...rows.map((r) => new TableRow({ children: r.map((c, i) => cell(c, i, false)) })),
    ],
  });
}

// ---------- content ----------
const C = [];
const add = (...x) => C.push(...x);

// Cover
add(
  PC("**BỘ GIÁO DỤC VÀ ĐÀO TẠO**"),
  PC("**[TÊN TRƯỜNG / VIỆN]**"),
  new Paragraph({ children: [], spacing: { before: 1800 } }),
  PC("**BÁO CÁO CHUYÊN ĐỀ**", { run: { size: 32 } }),
  PC("Học phần: Mạng thế hệ mới (Next Generation Network)"),
  new Paragraph({ children: [], spacing: { before: 600 } }),
  PC("**GIẢI PHÁP KỸ THUẬT CỦA HỆ THỐNG**", { run: { size: 36 } }),
  PC("**VỆ TINH BĂNG RỘNG AMAZON LEO**", { run: { size: 36 } }),
  PC("*(tên cũ: Project Kuiper)*"),
  new Paragraph({ children: [], spacing: { before: 1600 } }),
  new Paragraph({ children: runs("Giảng viên hướng dẫn: Trương Thị Diệu Linh"), indent: { left: 2268 } }),
  new Paragraph({ children: runs("Học viên thực hiện: Trần Văn Hậu"), indent: { left: 2268 } }),
  new Paragraph({ children: runs("Mã số học viên: ............................................."), indent: { left: 2268 } }),
  new Paragraph({ children: [], spacing: { before: 2000 } }),
  PC("Hà Nội, tháng 11 năm 2026"),
  BR(),
);

// TOC
add(
  PC("**MỤC LỤC**", { run: { size: 28 } }),
  new TableOfContents("Mục lục", { hyperlink: true, headingStyleRange: "1-2" }),
  new Paragraph({ children: [], spacing: { before: 240 } }),
);

// Abbreviations + citation convention
add(
  PC("**DANH MỤC TỪ VIẾT TẮT VÀ QUY ƯỚC TRÍCH DẪN**", { run: { size: 28 } }),
  table(["Viết tắt", "Tiếng Anh", "Ý nghĩa"], [
    ["LEO", "Low Earth Orbit", "Quỹ đạo Trái Đất tầm thấp (đến 2.000 km)"],
    ["NGSO / GSO", "Non-/Geostationary Satellite Orbit", "Quỹ đạo phi địa tĩnh / địa tĩnh"],
    ["FSS / MSS", "Fixed / Mobile-Satellite Service", "Dịch vụ vệ tinh cố định / di động"],
    ["OISL", "Optical Inter-Satellite Link", "Liên kết quang (laser) giữa các vệ tinh"],
    ["TT&C", "Telemetry, Tracking and Command", "Đo xa, bám và điều khiển"],
    ["EPFD", "Equivalent Power Flux Density", "Mật độ thông lượng công suất tương đương"],
    ["FCC", "Federal Communications Commission", "Ủy ban Truyền thông Liên bang Hoa Kỳ"],
    ["ITU-R", "ITU Radiocommunication Sector", "Bộ phận Thông tin vô tuyến của ITU"],
    ["PoP", "Point of Presence", "Điểm hiện diện kết nối Internet/đám mây"],
    ["RTT", "Round-Trip Time", "Thời gian trễ khứ hồi"],
    ["UMFUS", "Upper Microwave Flexible Use Service", "Dịch vụ vi ba băng cao (5G mmWave tại Mỹ)"],
  ], [1.3, 3.2, 4.0]),
  new Paragraph({ children: [], spacing: { before: 200 } }),
  P("**Quy ước trích dẫn.** Mọi nội dung trong báo cáo đều ghi nguồn theo dạng **[số tài liệu, vị trí]**, trong đó số tài liệu tương ứng với danh mục Tài liệu tham khảo ở cuối báo cáo; vị trí là số đoạn (đ.), chú thích (cth.) và/hoặc số trang (tr.) trong văn bản gốc, hoặc tên mục trên trang web. Ví dụ [1, đ.4, tr.2] là đoạn 4, trang 2 của Quyết định FCC 20-102. Các số liệu do học viên **tự tính toán** từ số liệu gốc được đánh dấu rõ “(tính toán của học viên)” và nêu công thức sử dụng. Kèm theo báo cáo là tệp *Bang_doi_chieu_nguon.md* liệt kê nguyên văn câu trích từ nguồn cho từng nội dung để đối chiếu khi trình bày."),
  BR(),
);

// ---------- Chapter 1 ----------
add(
  H1("CHƯƠNG 1. TỔNG QUAN VỀ HỆ THỐNG AMAZON LEO"),
  H2("1.1. Giới thiệu và quá trình hình thành"),
  P("Amazon Leo là mạng Internet băng rộng vệ tinh quỹ đạo thấp (LEO) của Amazon. Dự án được phát triển dưới tên mã “Project Kuiper”; ngày 13/11/2025 Amazon chính thức bỏ tên mã này và dùng “Amazon Leo” làm tên thương hiệu cố định [5]. Pháp nhân được cấp phép là Kuiper Systems LLC, công ty con thuộc sở hữu hoàn toàn của Amazon [1, cth.2, tr.2]."),
  P("Ngày 04/7/2019, Kuiper nộp hồ sơ xin phép FCC triển khai hệ thống NGSO băng Ka (hồ sơ IBFS SAT-LOA-20190704-00057). Ngày 30/7/2020, FCC ban hành Quyết định FCC 20-102 cấp phép có điều kiện cho hệ thống cung cấp dịch vụ vệ tinh cố định (FSS) và di động (MSS) trên băng Ka [1, đ.1–2, tr.1]. Theo hồ sơ, hệ thống nhằm cung cấp băng rộng tốc độ cao, độ trễ thấp và có thể phủ sóng liên tục cho khách hàng trong khoảng vĩ độ 56°B đến 56°N [1, đ.4, tr.2]."),
  P("Giấy phép sau đó được sửa đổi nhiều lần: năm 2023 FCC phê duyệt kế hoạch giảm thiểu rác vũ trụ (DA 23-114) [2, đ.1]; năm 2024 FCC giảm tổng số vệ tinh từ 3.236 xuống 3.232 và thay đổi tham số quỹ đạo (DA 24-224) [3, đ.1, tr.1]; tháng 02/2026 FCC bổ sung băng V cho hệ thống thế hệ 1 (Gen1), đồng thời cấp phép hệ thống Gen2 gồm 3.212 vệ tinh và hệ thống quỹ đạo cực (Polar) gồm 1.292 vệ tinh [4, đ.3 và cth.7–8, tr.2]; ngày 05/6/2026 FCC miễn trừ có điều kiện mốc triển khai 50% (DA 26-553) [4, đ.1, tr.1]."),
  H2("1.2. Kiến trúc tổng thể"),
  P("Theo mô tả chính thức của Amazon, Amazon Leo gồm ba thành phần chính: hạ tầng mặt đất, vệ tinh và thiết bị đầu cuối khách hàng [5]. Hồ sơ gửi FCC mô tả chi tiết hơn: ngoài vệ tinh, hệ thống gồm trạm gateway mặt đất, thiết bị đầu cuối khách hàng, chức năng “mạng điều khiển bằng phần mềm” (software-defined network) và điều khiển vệ tinh, trung tâm vận hành vệ tinh, các trạm TT&C và các công nghệ khác [1, đ.4, tr.2]."),
  table(["Phân đoạn", "Thành phần", "Chức năng", "Nguồn"], [
    ["Không gian", "Chòm sao 3.232 vệ tinh LEO ở 590–630 km, có liên kết laser giữa các vệ tinh", "Chuyển tiếp lưu lượng giữa gateway và khách hàng; định tuyến trong không gian qua mạng lưới laser", "[3, đ.4]; [5]; [6]"],
    ["Mặt đất", "Ăng-ten gateway, ăng-ten TT&C, mạng toàn cầu, PoP", "Gửi/nhận dữ liệu khách hàng tới vệ tinh; đo xa – điều khiển; nối tới Internet, đám mây công cộng hoặc mạng riêng", "[5]"],
    ["Người dùng", "Ăng-ten Leo Nano, Leo Pro, Leo Ultra (và ăng-ten hàng không)", "Kết hợp ăng-ten và bộ xử lý trong một khối nhỏ gọn, kết nối thiết bị của khách hàng", "[5]; [10]"],
  ], [1.4, 2.8, 3.6, 1.3]),
  CAP("Bảng 1.1. Ba phân đoạn của hệ thống Amazon Leo"),
  P("Luồng dữ liệu điển hình được Amazon minh họa trong thử nghiệm năm 2023 như sau: dữ liệu đi từ mạng cáp quang AWS tới trạm gateway mặt đất ở Texas, lên vệ tinh, rồi xuống thiết bị đầu cuối khách hàng [7]. Đối với các khu vực không có gateway (đại dương, đường bay vùng cực, vùng xa xôi), lưu lượng được chuyển tiếp qua các liên kết laser giữa vệ tinh [10]."),
);

// ---------- Chapter 2 ----------
add(
  H1("CHƯƠNG 2. VỆ TINH VÀ CÁC THÔNG SỐ TRIỂN KHAI"),
  H2("2.1. Cấu hình chòm sao vệ tinh"),
  P("Theo hồ sơ năm 2019 được FCC cấp phép năm 2020, Kuiper đề xuất vận hành 3.236 vệ tinh trong 98 mặt phẳng quỹ đạo ở ba độ cao 590 km, 610 km và 630 km [1, đ.4, tr.2]. Cụ thể: 590 km gồm 28 mặt phẳng × 28 vệ tinh = 784 vệ tinh; 610 km gồm 42 mặt phẳng × 36 vệ tinh = 1.296 vệ tinh; 630 km gồm 34 mặt phẳng × 34 vệ tinh = 1.156 vệ tinh [1, cth.3, tr.2]."),
  P("Năm 2024, Quyết định DA 24-224 cho phép giảm còn 3.232 vệ tinh và tái cấu trúc phân bố vệ tinh trong các mặt phẳng; độ cao và tần số không đổi [3, đ.4, tr.2–3]. FCC đánh giá việc sửa đổi giúp Kuiper đẩy nhanh triển khai và cải thiện vùng phủ cho khách hàng [3, đ.1, tr.1]. Cấu hình sau sửa đổi được tóm tắt trong Bảng 2.1."),
  table(["Lớp (shell)", "Độ cao", "Độ nghiêng", "Mặt phẳng × vệ tinh/mặt phẳng", "Số vệ tinh"], [
    ["1", "590 km", "33°", "782 × 1", "782"],
    ["2", "590 km", "30°", "1 × 2", "2"],
    ["3", "610 km", "42°", "1.292 × 1", "1.292"],
    ["4", "630 km", "51,9°", "289 × 4", "1.156"],
    ["**Tổng**", "", "", "", "**3.232**"],
  ], [1.2, 1.3, 1.3, 3.0, 1.5]),
  CAP("Bảng 2.1. Cấu hình chòm sao Gen1 sau sửa đổi năm 2024. Nguồn: [3, đ.4, tr.2]"),
  P("Theo nguồn [3], lớp 630 km có độ nghiêng lớn nhất (51,9°) nên phủ được vĩ độ cao hơn. Các lớp thấp hơn có độ nghiêng 30–42°, tập trung dung lượng vào vùng vĩ độ trung bình và thấp. Điều này khớp với mô tả trong hồ sơ: vùng phủ “bắt đầu ở vĩ độ 56°B và 56°N rồi nhanh chóng mở rộng về phía xích đạo khi phóng thêm vệ tinh” [1, cth.6, tr.2]. Vì thiết kế này, hệ thống không thể phục vụ phần lớn bang Alaska [1, cth.5, tr.2]."),
  P("Ngoài Gen1, tháng 02/2026 FCC đã cấp phép hệ thống Gen2 (3.212 vệ tinh) và hệ thống quỹ đạo cực (1.292 vệ tinh) với lịch triển khai riêng: 50% trước 10/02/2032 và 100% trước 10/02/2035 [4, cth.8, tr.2]."),

  H2("2.2. Tần số hoạt động"),
  P("Hệ thống Gen1 được cấp phép hoạt động FSS trong các băng 17,7–17,8; 17,8–18,6; 18,8–19,3; 19,3–19,7; 19,7–20,2 GHz (chiều xuống) và 27,5–28,6; 28,6–29,1; 29,1–29,5; 29,5–30,0 GHz (chiều lên). Hệ thống được cung cấp thêm MSS trong các băng 19,7–20,2 GHz và 29,5–30,0 GHz, và được dùng đường tiếp sóng (feeder link) MSS trong các băng 19,4–19,6 GHz và 29,1–29,5 GHz [1, đ.2, tr.1]. Tổng quát, hệ thống dùng 17,7–18,6 GHz và 18,8–20,2 GHz cho chiều vũ trụ – Trái Đất, và 27,5–30,0 GHz cho chiều Trái Đất – vũ trụ [1, đ.5, tr.2]. Bảng 2.2 phân chia chi tiết theo loại liên kết."),
  table(["Loại liên kết", "Chiều xuống (vũ trụ → Trái Đất)", "Chiều lên (Trái Đất → vũ trụ)"], [
    ["Liên kết khách hàng", "17,7–17,8 GHz (ngoài Mỹ); 17,8–18,3; 18,3–18,6; 18,8–19,3; 19,7–20,2 GHz", "28,5–28,6; 28,6–29,1; 29,5–30,0 GHz"],
    ["Liên kết gateway", "19,3–19,4; 19,4–19,6; 19,6–19,7; 19,7–20,2 GHz", "27,5–28,35; 28,35–28,5; 29,1–29,25; 29,25–29,5; 29,5–30,0 GHz"],
    ["TT&C", "19,25–19,3; 19,3–19,4 GHz", "27,5–27,55; 27,95–28,0; 28,0–28,05 GHz"],
    ["Băng V bổ sung cho Gen1 (2026)", "37,5–42,0 GHz; 42,0–42,5 GHz (chỉ ngoài Mỹ)", "47,2–52,0; 50,4–51,4; 51,4–52,4 GHz"],
  ], [2.0, 3.6, 3.4]),
  CAP("Bảng 2.2. Phân bổ băng tần. Nguồn: băng Ka [1, cth.7, tr.2]; băng V [4, cth.7, tr.2]"),
  P("Việc sử dụng các băng này đi kèm nhiều điều kiện. Băng 17,8–18,3 GHz là thứ cấp so với dịch vụ cố định [1, đ.59h, tr.22]. Băng 27,5–28,35 GHz là thứ cấp so với UMFUS (5G băng milimet tại Mỹ) [1, đ.15, tr.5]. Trong nhiều băng, hệ thống NGSO là thứ cấp so với vệ tinh địa tĩnh GSO, nên phải tuân thủ giới hạn EPFD theo Điều 22 Thể lệ Vô tuyến điện ITU [1, đ.13–17, tr.4–5] (chi tiết tại Mục 4.3)."),
  P("Theo phân tích của nhóm nghiên cứu MIT dựa trên hồ sơ FCC, băng thông khả dụng của Amazon Leo là khoảng 2,5 GHz cho chiều xuống và 2,5 GHz cho chiều lên. Con số này lớn hơn của Starlink và OneWeb (1,3 GHz / 2,1 GHz) trong cùng phân tích [14, tr.6–8]."),

  H2("2.3. Độ cao và chuyển động quỹ đạo"),
  P("Vệ tinh Amazon Leo bay ở độ cao 590–630 km [5], trong khi quỹ đạo thấp được định nghĩa là tới 2.000 km [5]. Amazon cam kết mỗi vệ tinh vận hành trong phạm vi ±9 km quanh độ cao được ấn định [11]. Khi vệ tinh mới được phóng, chúng được thả ở độ cao thấp hơn rồi tự nâng quỹ đạo. Ví dụ, ở lần phóng LE-04, vệ tinh được thả ở khoảng 465 km rồi nâng lên độ cao hoạt động 630 km [13, mục Mission No. 16]. Quan trắc độc lập cho lần phóng đầu tiên cũng cho thấy các vệ tinh được đưa vào quỹ đạo nghiêng 51,9° ở 480 km và nâng dần lên 630 km trong vài tháng [16, mục 2, tr.1–2]."),
  P("Áp dụng định luật Kepler III, chu kỳ quỹ đạo tròn được tính theo công thức T = 2π·√(a³/μ), với a = R + h, R = 6.378 km và μ = 398.600 km³/s². Vận tốc quỹ đạo tính theo v = √(μ/a). Kết quả: ở 590 km, T ≈ 96,5 phút và v ≈ 7,56 km/s; ở 630 km, T ≈ 97,3 phút và v ≈ 7,54 km/s, tức khoảng 14,8–14,9 vòng/ngày (tính toán của học viên, độ cao lấy từ [3, đ.4]). Vì vệ tinh di chuyển rất nhanh so với mặt đất, các liên kết laser phải duy trì kết nối giữa các vệ tinh có vận tốc tương đối tới 25.000 km/h [6]."),

  H2("2.4. Năng lượng và hệ thống động lực"),
  P("Amazon chưa công bố công suất, diện tích pin mặt trời hay dung lượng ắc quy của vệ tinh sản xuất hàng loạt. Đây là một hạn chế về minh bạch dữ liệu, sẽ được đánh giá ở Chương 6. Các thông tin chính thức hiện có gồm:"),
  B("**Pin mặt trời:** trong sứ mệnh nguyên mẫu (Protoflight) năm 2023, máy tính bay và tấm pin mặt trời nằm trong các phân hệ được kiểm tra và cho hiệu năng “danh định hoặc tốt hơn” [7]."),
  B("**Động cơ đẩy:** mỗi vệ tinh có hệ thống đẩy chủ động gồm một động cơ hiệu ứng Hall (Hall-effect thruster) và bình nhiên liệu đủ cho toàn bộ sứ mệnh [11]. Động cơ này cho phép vệ tinh nâng quỹ đạo, tránh va chạm và chủ động rời quỹ đạo [11]; [12]."),
  B("**Bảo vệ phân hệ quan trọng:** ắc quy, máy tính bay và bình nhiên liệu được bảo vệ bằng tấm chắn Whipple chống va chạm vi thiên thạch và mảnh vỡ nhỏ [11]. FCC cũng ghi nhận Kuiper dùng thiết kế linh kiện kết hợp tấm chắn Whipple để bảo vệ đặc biệt ắc quy và bình nhiên liệu [2, đ.20, tr.7]."),
  B("**Ngân sách nhiên liệu:** FCC yêu cầu Kuiper giữ đủ nhiên liệu để tránh va chạm và hạ quỹ đạo. Nếu vệ tinh phải cơ động nhiều hơn dự kiến, Kuiper phải bắt đầu rời quỹ đạo sớm hơn [2, đ.23 và 55, tr.8, 13]."),

  H2("2.5. Khả năng vận hành"),
  P("**Năng lực xử lý trên vệ tinh.** Vệ tinh, ăng-ten gateway và thiết bị đầu cuối đều dùng chip băng gốc “Prometheus” do Amazon thiết kế. Chip này cho phép mỗi vệ tinh xử lý tới 1 Tbps lưu lượng ngay trên vệ tinh [8]. Tải hữu ích vô tuyến (RF payload) kết hợp ăng-ten parabol và ăng-ten mảng pha [7]."),
  P("**Kết quả thử nghiệm nguyên mẫu.** Ngày 06/10/2023, hai vệ tinh nguyên mẫu KuiperSat-1 và KuiperSat-2 được phóng bằng tên lửa Atlas V. Trong vòng 30 ngày, sứ mệnh đạt tỷ lệ thành công 100% [7]. Nhóm đã trình diễn chức năng mạng đầu – cuối: phát video 4K UHD và gọi video hai chiều qua Amazon Chime để kiểm tra hoạt động song công (full-duplex) [7]."),
  P("**An toàn vận hành.** Vệ tinh có thể cơ động chủ động để giữ khoảng cách với tàu vũ trụ khác và tránh mảnh vỡ. Amazon chia sẻ dữ liệu lịch thiên văn (ephemeris) qua các cổng như Space-Track [11]. FCC yêu cầu Kuiper tuân thủ quy trình chia sẻ ephemeris và phối hợp hoạt động vật lý với các nhà khai thác dùng quỹ đạo tương tự để loại bỏ rủi ro va chạm [1, đ.62–63, tr.22]. Kuiper khẳng định các vệ tinh “có thể cơ động và phối hợp như một hệ thống”, và FCC chấp nhận rằng rủi ro va chạm nội bộ hệ thống được kiểm soát vì Kuiper có thể bám và cơ động cả hai vệ tinh trong một sự kiện tiếp cận [2, đ.14, tr.5]."),

  H2("2.6. Thời gian duy trì và thải bỏ cuối vòng đời"),
  P("Kuiper khai báo với FCC **tuổi thọ sứ mệnh mục tiêu là 7 năm** [2, đ.9, tr.3]. FCC tính rằng trong 15 năm hiệu lực giấy phép, với chu kỳ thay thế giả định 5 năm, sẽ cần phóng khoảng 6.472 vệ tinh (lần đầu cộng một lần thay thế), chưa kể vệ tinh thay thế cho vệ tinh hỏng [2, đ.9, tr.3]."),
  P("Về thải bỏ, hồ sơ ban đầu đề xuất rời quỹ đạo trong tối đa 355 ngày sau khi kết thúc sứ mệnh, ngắn hơn nhiều so với chuẩn 25 năm của NASA [1, đ.31, tr.9–10]. Quy trình được mô tả như sau:"),
  B("Hạ cận điểm xuống khoảng 350 km, nơi lực cản khí quyển khiến vệ tinh rơi khỏi quỹ đạo trong vòng một năm [2, đ.21, tr.7]."),
  B("Dùng nhiên liệu còn lại để hạ viễn điểm và tiếp tục tránh va chạm cho tới khi viễn điểm thấp hơn độ cao Trạm Vũ trụ Quốc tế (khoảng 400 km), sau đó xả nhiên liệu dư [2, đ.21, tr.7]. FCC yêu cầu tính đến cả các trạm có người ở khác như Tiangong [2, đ.21]."),
  B("Kể cả khi hệ thống đẩy hỏng, độ cao thấp giúp vệ tinh không hoạt động tự phân rã trong thời gian hợp lý [11]."),
  P("Phương án này đã được kiểm chứng trên thực tế: từ tháng 5/2024, Amazon chủ động hạ quỹ đạo hai vệ tinh nguyên mẫu bằng hệ thống đẩy trên vệ tinh kết hợp lực cản khí quyển, xuống khoảng 350 km để vệ tinh tự cháy trong khí quyển [12]."),

  H2("2.7. Mô hình triển khai"),
  P("**Triển khai theo pha.** Theo hồ sơ, hệ thống được triển khai trong năm pha và bắt đầu cung cấp dịch vụ khi 578 vệ tinh đầu tiên được phóng [1, đ.5, tr.2]. Theo quy định 47 CFR §25.164(b), Kuiper phải phóng và vận hành 50% số vệ tinh trước 30/7/2026 và toàn bộ trước 30/7/2029. Nếu không đạt, giấy phép có thể bị giới hạn ở số vệ tinh đang vận hành tại thời điểm mốc, và Kuiper mất khoản bảo lãnh (surety bond) [1, đ.67b và 68, tr.23]. Với 3.232 vệ tinh, mốc 50% tương ứng 1.616 vệ tinh [4, đ.3, tr.2]."),
  P("**Sản xuất và phóng.** Nhà máy ở Kirkland (Washington) có thể sản xuất tới 5 vệ tinh mỗi ngày. Vệ tinh được tích hợp với tên lửa tại cơ sở xử lý ở Trung tâm Vũ trụ Kennedy (Florida) [5]. Trong hồ sơ năm 2026, Amazon cho biết đã nâng năng lực sản xuất lên 30 vệ tinh mỗi tuần [4, cth.36, tr.5]. Amazon đã ký hợp đồng hơn 80 lần phóng với Arianespace, Blue Origin, SpaceX và ULA [5]. Trang cập nhật sứ mệnh (cập nhật 9/12/2026) cho biết danh mục đã lên tới hơn 200 sứ mệnh [13]."),
  table(["#", "Sứ mệnh", "Ngày phóng", "Tên lửa", "Số vệ tinh"], [
    ["1", "KA-01", "28/04/2025", "Atlas V 551", "27"],
    ["2", "KA-02", "23/06/2025", "Atlas V", "27"],
    ["3", "KF-01", "16/07/2025", "Falcon 9", "24"],
    ["4", "KF-02", "11/08/2025", "Falcon 9", "24"],
    ["5", "KA-03", "25/09/2025", "Atlas V", "27"],
    ["6", "KF-03", "13/10/2025", "Falcon 9", "24"],
    ["7", "LA-04", "16/12/2025", "Atlas V", "27"],
    ["8", "LE-01", "12/02/2026", "Ariane 64", "32"],
    ["9", "LA-05", "04/04/2026", "Atlas V", "29"],
    ["10", "LA-06", "27/04/2026", "Atlas V", "29"],
    ["11", "LE-02", "30/04/2026", "Ariane 64", "32"],
    ["12", "LA-07", "29/05/2026", "Atlas V", "29"],
    ["13", "LE-03", "17/06/2026", "Ariane 64", "36"],
    ["14", "LA-08", "02/07/2026", "Atlas V", "29"],
    ["15", "LV-01", "15/11/2026", "Vulcan", "40 (mất do sự cố tên lửa)"],
    ["16", "LE-04", "24/11/2026", "Ariane 64", "36"],
  ], [0.6, 1.4, 1.8, 1.8, 2.6]),
  CAP("Bảng 2.3. Các sứ mệnh phóng vệ tinh sản xuất. Nguồn: [13, danh sách Previous missions]"),
  P("Cộng số vệ tinh của 15 sứ mệnh thành công được 432 vệ tinh (tính toán của học viên từ [13]: 396 vệ tinh sau 14 sứ mệnh đầu, cộng 36 vệ tinh của LE-04 ngày 24/11/2026). Con số này khớp với thông tin “hơn 400 vệ tinh” trên trang của Amazon (cập nhật 9/12/2026) [13]. Sứ mệnh thứ 15 (LV-01, ngày 15/11/2026) gặp sự cố tên lửa Vulcan và mất toàn bộ 40 vệ tinh nên không tính vào tổng trên [13, ghi chú biên tập]."),
  P("**Giai đoạn thương mại.** Amazon bắt đầu chương trình dùng thử cho doanh nghiệp (enterprise preview) vào tháng 11/2025, khi có hơn 150 vệ tinh trên quỹ đạo, và dự kiến mở rộng thương mại trong năm 2026 [9]; [5]."),
);

// ---------- Chapter 3 ----------
add(
  H1("CHƯƠNG 3. GIAO TIẾP GIỮA CÁC VỆ TINH"),
  H2("3.1. Công nghệ liên kết quang OISL"),
  P("Amazon Leo dùng liên kết quang giữa các vệ tinh (OISL), truyền dữ liệu bằng laser hồng ngoại khi các vệ tinh bay quanh Trái Đất [6]. Amazon trang bị **nhiều đầu cuối quang trên mỗi vệ tinh** để kết nối đồng thời với nhiều vệ tinh khác, tạo thành một mạng lưới (mesh) an toàn và có khả năng phục hồi trong không gian [6]. Hệ thống OISL được Amazon thiết kế hoàn toàn nội bộ, tối ưu cho tốc độ, chi phí và độ tin cậy [6]."),
  P("Yêu cầu kỹ thuật được Amazon nêu rõ: liên kết phải được thiết lập ở khoảng cách tới 2.600 km và duy trì giữa các tàu vũ trụ có vận tốc tương đối tới 25.000 km/h [6]. Như vậy hệ thống bám, nhắm và định hướng chùm laser phải đạt độ chính xác rất cao."),
  H2("3.2. Kết quả thử nghiệm trên quỹ đạo"),
  P("Đầu tháng 11/2023, hai vệ tinh nguyên mẫu KuiperSat-1 và KuiperSat-2 đã trao đổi dữ liệu ở tốc độ tới 100 Gbps trong suốt các cửa sổ thử nghiệm kéo dài từ một giờ trở lên. Nhiều lần trình diễn duy trì liên kết 100 Gbps ở khoảng cách gần 1.000 km [6]. Thử nghiệm mới thiết lập một liên kết hai chiều, nhưng theo Amazon dữ liệu ban đầu cho thấy thiết kế có thể duy trì liên kết chéo với nhiều vệ tinh cùng lúc [6]."),
  H2("3.3. Vai trò của mạng lưới laser trong kiến trúc hệ thống"),
  B("**Giảm trễ:** do ánh sáng truyền trong chân không nhanh hơn trong sợi thủy tinh, Amazon cho rằng mạng laser có thể truyền dữ liệu nhanh hơn khoảng 30% so với cùng quãng đường bằng cáp quang mặt đất [6]. Đây là ước tính của nhà sản xuất, chưa có đo kiểm độc lập."),
  B("**Phủ vùng không có gateway:** lưu lượng tới máy bay trên đại dương, đường bay vùng cực và vùng xa xôi được truyền qua liên kết laser giữa các vệ tinh [10]."),
  B("**Tăng dung lượng hệ thống:** mô phỏng của MIT cho thấy với ISL 20 Gbps, chòm sao đầy đủ của Amazon đạt thông lượng cực đại 53,4 Tbps. Nếu không dùng ISL, thông lượng giảm khoảng 25% xuống 41,4 Tbps [14, tr.11–13]. Nghiên cứu này thực hiện năm 2021, khi Amazon chưa xác nhận có dùng ISL; giá trị ISL 20 Gbps là giả định của nhóm tác giả [14, tr.12]. Thử nghiệm năm 2023 đạt 100 Gbps [6], cao hơn nhiều so với giả định này."),
  B("**Bảo mật và kết nối riêng:** Amazon mô tả mạng laser là mạng mesh an toàn [6]. Khách hàng doanh nghiệp có thể kết nối trực tiếp vào AWS (Direct to AWS) qua AWS Transit Gateway hoặc AWS Direct Connect Gateway [9]."),
);

// ---------- Chapter 4 ----------
add(
  H1("CHƯƠNG 4. GIAO TIẾP VỆ TINH – MẶT ĐẤT VÀ VẤN ĐỀ KHI VỆ TINH CHUYỂN ĐỘNG"),
  H2("4.1. Liên kết người dùng và liên kết gateway"),
  P("Hệ thống phân tách liên kết khách hàng và liên kết gateway trên các đoạn băng Ka khác nhau (Bảng 2.2) [1, cth.7, tr.2]. Ngoài ra còn các kênh TT&C riêng ở 19,25–19,4 GHz (xuống) và 27,5–28,05 GHz (lên) [1, cth.7]. Theo phân tích của MIT dựa trên hồ sơ FCC, góc ngẩng tối thiểu của Amazon là 35°, cao hơn so với Starlink và OneWeb (25°) và Telesat (10°) [14, tr.5–8]. Với cùng hồ sơ FCC, mỗi vệ tinh Amazon có 2 ăng-ten gateway [14, tr.8]."),
  P("Góc ngẩng cao giúp đường truyền ngắn hơn và ít bị che chắn, nhưng cần nhiều vệ tinh hơn để phủ kín. Nhóm MIT cũng chỉ ra góc ngẩng tối thiểu thấp là một trong các yếu tố giúp Telesat đạt mức sử dụng vệ tinh cao [14, tr.13]. Theo hình học quỹ đạo, ở 590 km và góc ngẩng 35°, khoảng cách nghiêng (slant range) xấp xỉ 950 km, tương ứng trễ truyền một chiều khoảng 3,2 ms; khi vệ tinh ở thiên đỉnh, trễ khoảng 2,0 ms (tính toán của học viên theo công thức hình học d = √((R+h)² − R²cos²ε) − R·sinε với ε là góc ngẩng)."),
  H2("4.2. Hạ tầng mặt đất"),
  P("Hạ tầng mặt đất của Amazon gồm ăng-ten gateway (gửi/nhận dữ liệu khách hàng tới vệ tinh) và ăng-ten TT&C. Mạng toàn cầu kết nối các gateway tới Internet, đám mây công cộng hoặc mạng riêng [5]. Amazon đang xây dựng hơn 300 trạm gateway mặt đất trên toàn thế giới [10]. Ăng-ten gateway cũng dùng chip Prometheus như vệ tinh và thiết bị đầu cuối [8]. Nghiên cứu của MIT ước tính khi hoàn thiện, Amazon cần phân đoạn mặt đất lớn nhất trong bốn hệ thống được so sánh, với hơn 4.000 ăng-ten gateway [14, tr.13]."),
  P("Tích hợp với đám mây là điểm khác biệt. Trong thử nghiệm năm 2023, dữ liệu xuất phát từ mạng cáp quang AWS, qua gateway ở Texas, lên vệ tinh và xuống thiết bị đầu cuối [7]. Dịch vụ Direct to AWS cho phép kết nối riêng vào hạ tầng AWS của khách hàng [9]."),
  H2("4.3. Các vấn đề phát sinh khi vệ tinh chuyển động"),
  H3("4.3.1. Chuyển giao (handover) định kỳ"),
  P("Trong mạng phi mặt đất, chuyển giao có thể xảy ra do di động bên trong mạng vệ tinh cũng như giữa mạng vệ tinh và mạng di động mặt đất. Quy trình chuyển giao cần hỗ trợ cả vệ tinh tái sinh (regenerative) lẫn trong suốt (bent-pipe), xử lý được giai đoạn chuẩn bị, trường hợp thất bại và hỗ trợ chuyển giao không mất dữ liệu [15, tr.8]. Với vệ tinh 590–630 km và góc ngẩng tối thiểu 35°, một vệ tinh bay qua đỉnh đầu chỉ nằm trong vùng nhìn thấy khoảng 3,5 phút (tính toán của học viên, bỏ qua chuyển động quay của Trái Đất). Vì vậy, kể cả khi người dùng đứng yên, thiết bị đầu cuối vẫn phải chuyển giao giữa các vệ tinh vài phút một lần (suy luận từ tính toán trên). Thực tế thử nghiệm năm 2023 với hai vệ tinh nguyên mẫu trên quỹ đạo elip cho cửa sổ liên lạc chỉ khoảng 30–120 giây [7]."),
  H3("4.3.2. Dịch tần Doppler"),
  P("Vệ tinh NGSO chuyển động so với Trái Đất nên gây hiệu ứng Doppler lớn hơn hệ thống GSO. Độ dịch Doppler phụ thuộc băng tần và vận tốc tương đối giữa vệ tinh và thiết bị người dùng, làm thay đổi liên tục tần số sóng mang, pha và khoảng cách sóng mang con. Tuy nhiên phần lớn độ dịch có thể bù trừ nhờ chuyển động có thể dự đoán của vệ tinh và vị trí đã biết của thiết bị [15, tr.8]. Theo tổng hợp tiêu chuẩn 3GPP, để bù được thì độ dịch Doppler phải nhỏ hơn 48 kHz ở băng S và 480 kHz ở băng Ka [15, bảng tổng hợp thách thức, tr.17]. Ước tính cho Amazon Leo: tại góc ngẩng 35°, thành phần vận tốc hướng tâm khoảng 5,6–5,7 km/s, gây độ dịch khoảng ±340–380 kHz ở đường xuống 18–20,2 GHz và khoảng ±535–565 kHz ở đường lên 28,5–30 GHz (tính toán của học viên theo f_D = (v_r / c)·f). Đường lên băng Ka vì vậy là thách thức đáng kể, đòi hỏi bù Doppler trước tại thiết bị đầu cuối."),
  H3("4.3.3. Trễ truyền biến thiên"),
  P("Trong thông tin vệ tinh, trễ truyền thay đổi theo vị trí vệ tinh và người dùng do khoảng cách nghiêng thay đổi [15, tr.5]. Với ô vệ tinh lớn và di chuyển, chênh lệch trễ giữa người dùng ở rìa và ở tâm ô là đáng kể, càng lớn khi độ cao vệ tinh càng thấp [15, tr.8]. Theo yêu cầu của 3GPP được tổng hợp trong [15], RTT của truy nhập vệ tinh LEO là 30–50 ms, so với 600–800 ms của GEO [15, tr.5]."),
  H3("4.3.4. Can nhiễu với vệ tinh địa tĩnh và các hệ thống NGSO khác"),
  P("Khi vệ tinh LEO đi qua vùng giữa trạm mặt đất GSO và vệ tinh GSO, tín hiệu có thể gây nhiễu cho hệ thống GSO. Vì vậy FCC yêu cầu Kuiper chứng minh tuân thủ giới hạn EPFD theo Điều 22 Thể lệ Vô tuyến điện ITU. Trước khi cung cấp dịch vụ, Kuiper phải nhận kết luận “thuận lợi” hoặc “thuận lợi có điều kiện” của ITU theo Nghị quyết 85 [1, đ.13–17 và 60, tr.4–5, 22]. Kuiper cũng phải phối hợp với các nhà khai thác NGSO khác để tổng EPFD không vượt giới hạn theo Nghị quyết 76 [1, đ.28 và 59f, tr.9, 21]."),
  P("Đối với các hệ thống NGSO khác (như Starlink), quy định 47 CFR §25.261 áp dụng cơ chế “tránh sự kiện thẳng hàng” (in-line event): khi trạm mặt đất và vệ tinh của các hệ thống khác nhau thẳng hàng gây nhiễu, phổ tần được chia trong suốt thời gian sự kiện [1, cth.87, tr.12; đ.46, tr.17]. Do vệ tinh liên tục chuyển động, các sự kiện này lặp đi lặp lại và cần phối hợp động giữa các nhà khai thác."),
  H2("4.4. Giải pháp kỹ thuật của Amazon Leo cho các vấn đề trên"),
  B("**Ăng-ten mảng pha điều hướng điện tử:** ăng-ten Leo Ultra và ăng-ten hàng không không có bộ phận chuyển động [9]; [10]. Tải hữu ích của vệ tinh kết hợp ăng-ten parabol và ăng-ten mảng pha [7]. Chùm sóng được lái bằng điện tử, cho phép bám vệ tinh và chuyển giao giữa các vệ tinh, kể cả trên máy bay bay ở 933 km/h [10]."),
  B("**Song công hoàn toàn (full-duplex):** ăng-ten Ultra gửi và nhận đồng thời nhằm tối đa thông lượng và giảm trễ [9]. Tính năng này đã được kiểm tra qua cuộc gọi video hai chiều năm 2023 [7]."),
  B("**Định tuyến qua mạng laser và gateway dày đặc:** hơn 300 gateway [10] kết hợp mạng mesh OISL [6] giúp giảm số bước nhảy vệ tinh – mặt đất và duy trì kết nối khi không có gateway trong tầm nhìn."),
  B("**Dự đoán quỹ đạo và chia sẻ ephemeris:** quỹ đạo vệ tinh có thể dự đoán chính xác, là cơ sở để bù Doppler và lập lịch chuyển giao [15, tr.8]. Kuiper bắt buộc chia sẻ dữ liệu ephemeris theo §25.146 [1, đ.62, tr.22]."),
  B("**Tuân thủ EPFD:** FCC cho phép Kuiper hoạt động tới mức PFD/EPFD quy định thay vì mức trong các trình diễn ban đầu, kèm điều kiện vượt qua đánh giá EPFD của ITU [1, đ.29, tr.9]."),
);

// ---------- Chapter 5 ----------
add(
  H1("CHƯƠNG 5. THIẾT BỊ THU PHÁT MẶT ĐẤT"),
  H2("5.1. Thiết bị đầu cuối khách hàng"),
  P("Ba dòng ăng-ten khách hàng Leo Nano, Leo Pro và Leo Ultra đều kết hợp ăng-ten và bộ xử lý trong một hệ thống nhỏ gọn [5]. Ngay từ năm 2020, Amazon đặt mục tiêu chế tạo thiết bị đầu cuối với chi phí dưới 500 USD [8]."),
  table(["Thiết bị", "Kích thước", "Tốc độ", "Đặc điểm", "Nguồn"], [
    ["Leo Nano", "7 × 7 inch (~18 × 18 cm)", "Xuống tới 100 Mbps", "Siêu nhỏ gọn; nặng khoảng 1 pound (~0,45 kg) theo thiết kế công bố năm 2023", "[5]; [8]"],
    ["Leo Pro", "11 × 11 inch (~28 × 28 cm)", "Xuống tới 400 Mbps", "Dày dưới 1 inch, nặng dưới 5 pound (~2,3 kg) không kể giá đỡ; chi phí sản xuất mục tiêu dưới 400 USD (thiết kế 2023, khi đó có tên “Standard”)", "[5]; [8]"],
    ["Leo Ultra", "19 × 30 inch (~48 × 76 cm) theo thiết kế 2023", "Xuống tới 1 Gbps, lên tới 400 Mbps", "Mảng pha song công, không bộ phận chuyển động, chip silicon riêng của Amazon Leo; dành cho doanh nghiệp", "[5]; [8]; [9]"],
    ["Ăng-ten hàng không", "147 × 76 × 6,6 cm", "Xuống tới 1 Gbps, lên 400 Mbps", "Mảng pha song công điều hướng điện tử, modem tích hợp, lắp trong 1 ngày; dùng chung công nghệ lõi với Leo Ultra", "[10]"],
  ], [1.3, 1.9, 1.6, 3.4, 0.9]),
  CAP("Bảng 5.1. Các dòng thiết bị đầu cuối của Amazon Leo"),
  P("*Lưu ý về tên gọi:* các con số năm 2023 trong [8] được công bố cho các mẫu có tên gọi cũ (ultra-compact, standard, high-bandwidth). Khi đổi thương hiệu năm 2025, Amazon công bố lại thông số theo tên mới Nano/Pro/Ultra [5]. Báo cáo ưu tiên số liệu của [5] và [9] khi có khác biệt."),
  H2("5.2. Chip băng gốc Prometheus"),
  P("Thiết bị đầu cuối dùng chip băng gốc do Amazon thiết kế, tên mã “Prometheus”. Chip kết hợp năng lực xử lý của modem 5G, trạm gốc di động và ăng-ten vi ba backhaul trong một chip [8]. Cùng chip này được dùng trên vệ tinh và ăng-ten gateway, giúp toàn hệ thống dùng chung một nền tảng xử lý tín hiệu [8]."),
  H2("5.3. Trạm gateway và TT&C"),
  P("Các trạm gateway nhận và gửi dữ liệu khách hàng tới vệ tinh. Ăng-ten TT&C phục vụ đo xa, bám và điều khiển vệ tinh [5]. Gateway dùng các đoạn băng Ka riêng (Bảng 2.2) [1, cth.7]. Để thiết bị đầu cuối của người dùng hoạt động trên lãnh thổ Mỹ, các đài mặt đất băng 27,5–28,35 GHz phải tuân thủ quy định bố trí trạm của §25.136 vì hoạt động thứ cấp so với UMFUS [1, đ.15, tr.5]. Thông số chi tiết về kích thước ăng-ten gateway chưa được Amazon công bố trong các tài liệu chính thức đã khảo sát."),
);

// ---------- Chapter 6 ----------
add(
  H1("CHƯƠNG 6. HẠN CHẾ, VẤN ĐỀ TỒN TẠI VÀ ĐÁNH GIÁ CHẤT LƯỢNG"),
  H2("6.1. Đánh giá chất lượng hệ thống"),
  P("**Kết quả kiểm chứng thực tế:** sứ mệnh nguyên mẫu đạt tỷ lệ thành công 100% [7]; liên kết laser 100 Gbps ở khoảng cách gần 1.000 km [6]; các hãng hàng không như JetBlue và Delta đã ký thỏa thuận dùng dịch vụ [9]; [10]. Phương án rời quỹ đạo chủ động đã được thực hiện trên hai vệ tinh nguyên mẫu [12]."),
  P("**Đánh giá dung lượng theo mô hình độc lập:** nghiên cứu của MIT (IEEE 2021) mô phỏng thông lượng của bốn chòm sao lớn với cùng phương pháp gồm ước lượng nhu cầu, tối ưu phân đoạn mặt đất, mô hình đường truyền theo ITU [14, tr.9]. Kết quả được tóm tắt trong Bảng 6.1."),
  table(["Chỉ tiêu (chòm sao hoàn chỉnh)", "Amazon (không ISL)", "Amazon (ISL 20 Gbps)", "SpaceX (ISL 20 Gbps)", "Telesat (ISL 20 Gbps)"], [
    ["Số vệ tinh", "3.236", "3.236", "4.408", "1.671"],
    ["Thông lượng cực đại hệ thống", "41,4 Tbps", "53,4 Tbps", "27,2 Tbps", "25,4 Tbps"],
    ["Tốc độ trung bình/vệ tinh", "12,8 Gbps", "16,5 Gbps", "6,16 Gbps", "15,2 Gbps"],
    ["Mức sử dụng vệ tinh", "25,2%", "32,5%", "31,3%", "44,3%"],
  ], [3.0, 1.6, 1.6, 1.6, 1.6]),
  CAP("Bảng 6.1. So sánh thông lượng mô phỏng. Nguồn: [14, tr.12]"),
  P("Theo [14], Amazon đạt thông lượng cao nhất trong bốn hệ thống nhưng cần phân đoạn mặt đất lớn nhất (hơn 4.000 ăng-ten gateway). Với 578 vệ tinh giai đoạn đầu, thông lượng chỉ đạt 8,97 Tbps khi không có ISL và 12,5 Tbps khi có ISL [14, tr.10, 13]. Mức sử dụng vệ tinh của Amazon chỉ khoảng 25–33% [14, tr.12]. Lưu ý rằng nghiên cứu dùng cấu hình 3.236 vệ tinh năm 2020, trước khi FCC sửa đổi năm 2024."),
  P("**Chất lượng dịch vụ người dùng:** tốc độ tối đa công bố là 100 Mbps (Nano), 400 Mbps (Pro) và 1 Gbps xuống / 400 Mbps lên (Ultra) [5]; [9]. Đây là tốc độ đỉnh do nhà sản xuất công bố. Amazon chưa công bố số liệu độ trễ dạng mili-giây và chưa có đo kiểm độc lập quy mô lớn trong các nguồn chính thống đã khảo sát. Về lý thuyết, RTT của truy nhập LEO là 30–50 ms theo 3GPP [15, tr.5]."),

  H2("6.2. Hạn chế và vấn đề tồn tại"),
  H3("6.2.1. Chậm tiến độ triển khai và không đạt mốc FCC"),
  P("Ngày 30/01/2026 Amazon xin FCC gia hạn 24 tháng mốc 50%, hoặc miễn trừ mốc này. Khi đó Amazon mới phóng 180 vệ tinh và ước tính đạt khoảng 700 vệ tinh vào 30/7/2026, tức khoảng 21% tổng số được cấp phép [4, đ.8 và cth.28, tr.4]. Nguyên nhân Amazon nêu ra là nhà cung cấp phóng chậm trễ, thiếu suất phóng, thời tiết, sự cố kỹ thuật, ưu tiên phóng cho chính phủ, và việc trì hoãn phóng vệ tinh nguyên mẫu làm chậm khâu thiết kế trước khi sản xuất hàng loạt [4, đ.9, tr.4–5]."),
  P("Ngày 05/6/2026 FCC không gia hạn mà miễn trừ có điều kiện. Các vệ tinh triển khai sau 30/7/2026 **tạm mất quyền ưu tiên** của vòng xét duyệt 2020 (băng Ku/Ka) và 2021 (băng V) cho đến 30/3/2028 (20 tháng) hoặc đến khi đạt 50%. Thời hạn này rút xuống 15 tháng (30/10/2027) nếu Amazon chứng minh đã chế tạo đủ vệ tinh và mua đủ suất phóng [4, đ.15, tr.7]. SpaceX phản đối và đề xuất chuyển phần chưa triển khai sang vòng xét duyệt mới [4, đ.10, tr.5]. Mốc 100% (3.232 vệ tinh trước 30/7/2029) không thay đổi [4, đ.3 và 8]."),
  H3("6.2.2. Rủi ro phóng và phụ thuộc nhà cung cấp"),
  P("Sự cố tên lửa Vulcan ngày 15/11/2026 làm mất 40 vệ tinh. Amazon thừa nhận rủi ro luôn tồn tại, đặc biệt với các sứ mệnh đầu tiên như LV-01 [13]. Hệ thống phụ thuộc vào nhiều loại tên lửa (Atlas V, Falcon 9, Ariane 6, Vulcan, New Glenn) [13], trong đó một nhà cung cấp lại là đối thủ cạnh tranh trực tiếp (SpaceX)."),
  H3("6.2.3. Can nhiễu và ràng buộc phổ tần"),
  P("Trong nhiều băng tần, hệ thống là thứ cấp so với GSO, dịch vụ cố định hoặc UMFUS [1, đ.13–17, 59h, 59k]. Kuiper nộp hồ sơ sau các vòng xét duyệt 2016–2017 nên không được ngang hàng với các hệ thống của vòng trước (như Starlink, OneWeb). Kuiper phải hoàn tất thỏa thuận phối hợp hoặc chứng minh không gây nhiễu có hại cho các hệ thống đó [1, đ.59a, tr.21]. Việc mất quyền ưu tiên năm 2026 càng làm vị thế phổ tần yếu đi [4, đ.15]."),
  H3("6.2.4. Ảnh hưởng tới thiên văn học"),
  P("Nghiên cứu của Trung tâm Bảo vệ Bầu trời Tối và Yên tĩnh thuộc IAU (01/2026) phân tích 1.938 quan sát. Kết quả: cấp sao biểu kiến trung bình của vệ tinh Amazon Leo là 6,28; 92% vệ tinh ở chế độ vận hành sáng hơn giới hạn IAU khuyến nghị cho nghiên cứu, và 25% ảnh hưởng tới việc chiêm ngưỡng bầu trời đêm. Đặc tính phản xạ tương tự Starlink phiên bản 1 [16, tóm tắt, tr.1]. Bài báo chưa qua bình duyệt. FCC đã yêu cầu Kuiper phối hợp với NSF và báo cáo hằng năm các biện pháp giảm độ sáng như làm tối bề mặt, hướng ánh sáng khỏi Trái Đất, điều chỉnh tư thế và cung cấp dữ liệu quỹ đạo cho các nhà thiên văn [2, đ.27 và 56, tr.9, 13]."),
  H3("6.2.5. Rủi ro rác vũ trụ"),
  P("FCC tính toán minh họa: với rủi ro va chạm vật thể lớn cho một vệ tinh hỏng khoảng 0,0007212 và tổng 6.472 vệ tinh, tỷ lệ thải bỏ thất bại 0,5% tương ứng rủi ro va chạm cộng dồn khoảng 1/42; tỷ lệ 1% (khoảng 65 vệ tinh hỏng) tương ứng khoảng 1/21 [2, đ.9–10, tr.3–4]. Vì vậy FCC yêu cầu báo cáo bán niên về độ tin cậy thải bỏ và đặt ngưỡng tương ứng tỷ lệ hỏng 0,5% để xem xét áp thêm điều kiện, có thể tới mức hạn chế phóng thêm [2, đ.11 và 50, tr.4, 12]; [3, đ.3, tr.2]."),
  H3("6.2.6. Giới hạn vùng phủ và ảnh hưởng thời tiết"),
  P("Thiết kế quỹ đạo nghiêng tối đa 51,9° chỉ phủ liên tục khoảng 56°B–56°N; phần lớn Alaska không được phục vụ [1, đ.4 và cth.5, tr.2]. Hệ thống Polar 1.292 vệ tinh được cấp phép năm 2026 sẽ khắc phục hạn chế này [4, cth.8], nhưng phải tới 2032–2035 mới hoàn thành. Ngoài ra, băng Ka chịu suy hao do mưa rất lớn. Để đạt độ khả dụng 99,95%, độ dự trữ fading thường phải 20–30 dB [15, tr.8]."),
  H3("6.2.7. Hạn chế về minh bạch thông số kỹ thuật"),
  P("Nhiều thông số quan trọng của vệ tinh sản xuất hàng loạt như khối lượng, công suất, số chùm tia, sơ đồ điều chế/mã hóa và độ trễ đo thực tế chưa được công bố trong các tài liệu chính thống đã khảo sát (các trang chính thức của Amazon và các quyết định FCC [1]–[13]). Do đó, một số đánh giá về chất lượng trong báo cáo phải dựa trên mô hình học thuật [14] hoặc tính toán lý thuyết."),
);

// ---------- Conclusion ----------
add(
  H1("KẾT LUẬN"),
  P("Amazon Leo là hệ thống băng rộng LEO thế hệ mới với giải pháp kỹ thuật tích hợp theo chiều dọc. Thành phần chính gồm: chòm sao Gen1 3.232 vệ tinh ở 590–630 km trên bốn lớp quỹ đạo [3]; băng Ka với 2,5 GHz băng thông mỗi chiều [1]; [14], bổ sung băng V từ 2026 [4]; mạng mesh laser 100 Gbps [6]; chip Prometheus dùng chung cho vệ tinh, gateway và thiết bị đầu cuối với năng lực xử lý 1 Tbps trên mỗi vệ tinh [8]; ăng-ten mảng pha song công không bộ phận chuyển động tới 1 Gbps [9]; và hạ tầng mặt đất hơn 300 gateway tích hợp sâu với AWS [10]; [9]. Về bền vững, hệ thống có tuổi thọ thiết kế 7 năm và cam kết rời quỹ đạo trong vòng một năm [2]; [11]."),
  P("Hạn chế lớn nhất hiện nay không nằm ở công nghệ mà ở tốc độ triển khai. Đến 9/12/2026, Amazon mới phóng thành công tích lũy 432 vệ tinh [13], so với yêu cầu 1.616 vệ tinh cho mốc 50% [4]. Hệ quả là Amazon bị tạm hạ quyền ưu tiên phổ tần và chịu áp lực cạnh tranh. Các thách thức kỹ thuật vốn có của LEO, gồm chuyển giao định kỳ, Doppler lớn ở băng Ka, trễ biến thiên và can nhiễu GSO/NGSO, được giải quyết bằng ăng-ten mảng pha điều hướng điện tử, quỹ đạo dự đoán được và mạng laser. Tuy vậy, hiệu năng thực tế ở quy mô lớn vẫn cần được kiểm chứng độc lập khi dịch vụ thương mại mở rộng."),
);

// ---------- References ----------
const refs = [
  "FCC, *Kuiper Systems LLC – Order and Authorization*, FCC 20-102, IBFS File No. SAT-LOA-20190704-00057, thông qua 29/7/2020, ban hành 30/7/2020. https://docs.fcc.gov/public/attachments/FCC-20-102A1.pdf",
  "FCC Space Bureau, *Kuiper Systems LLC – Request for Modification (Orbital Debris) – Order and Authorization*, DA 23-114, 08/02/2023. https://docs.fcc.gov/public/attachments/DA-23-114A1_Rcd.pdf",
  "FCC Space Bureau, *Kuiper Systems LLC – Request for Modification of the Authorization for the Kuiper NGSO Satellite System – Order and Authorization*, DA 24-224, ICFS SAT-MOD-20230228-00043, 08/3/2024. https://docs.fcc.gov/public/attachments/DA-24-224A1.pdf",
  "FCC Space Bureau, *Kuiper Systems LLC – Application for Extension or Waiver of the Milestone Deadline – Order*, DA 26-553, ICFS SAT-MOD-20260129-00065, 05/6/2026. https://docs.fcc.gov/public/attachments/DA-26-553A1.pdf",
  "Amazon, “Everything you need to know about Amazon Leo, Amazon’s satellite broadband network”, đăng 04/11/2025, cập nhật 13/11/2025. https://www.aboutamazon.com/news/innovation-at-amazon/what-is-amazon-project-kuiper",
  "Amazon, “Amazon’s Project Kuiper completes successful tests of optical mesh network in low Earth orbit”, 14/12/2023. https://www.aboutamazon.com/news/innovation-at-amazon/amazon-project-kuiper-oisl-space-laser-december-2023-update",
  "Amazon, “All systems go: Amazon confirms 100% success rate for Project Kuiper Protoflight mission”, 16/11/2023. https://www.aboutamazon.com/news/innovation-at-amazon/amazon-project-kuiper-protoflight-mission-november-2023-update",
  "Amazon, “Here’s your first look at Project Kuiper’s low-cost customer terminals”, 14/3/2023. https://www.aboutamazon.com/news/innovation-at-amazon/heres-your-first-look-at-project-kuipers-low-cost-customer-terminals",
  "Amazon, “Amazon Leo debuts new gigabit-speed ‘Ultra’ antenna, begins enterprise preview”, 24/11/2025. https://www.aboutamazon.com/news/amazon-leo/amazon-leo-satellite-internet-ultra-pro",
  "Amazon, “Amazon Leo introduces gigabit-speed antenna for commercial aviation”, 13/4/2026. https://www.aboutamazon.com/news/amazon-leo/amazon-leo-aviation-antenna-gigabit-wifi",
  "Amazon, “How Amazon designed Project Kuiper to promote safe, sustainable operations in space”, 05/5/2023. https://www.aboutamazon.com/news/innovation-at-amazon/amazon-project-kuiper-space-safety",
  "Amazon, “Amazon prepares to wrap successful Project Kuiper prototype mission”, 23/5/2024. https://www.aboutamazon.com/news/innovation-at-amazon/amazon-project-kuiper-deorbit-satellites",
  "Amazon, “Amazon Leo mission updates”, đăng 10/6/2025, cập nhật 9/12/2026 (truy cập 11/12/2026). https://www.aboutamazon.com/news/innovation-at-amazon/project-kuiper-satellite-rocket-launch-progress-updates",
  "N. Pachler, I. del Portillo, E. F. Crawley, B. G. Cameron, “An Updated Comparison of Four Low Earth Orbit Satellite Constellation Systems to Provide Global Broadband”, IEEE International Conference on Communications Workshops, 2021 (bản lưu MIT DSpace: https://dspace.mit.edu/handle/1721.1/145323); số trang trích dẫn theo bài trình bày của tác giả: N. Pachler, “A brief comparison of the next generation of Satellite Communications”, NITRD, 19/4/2022. https://www.nitrd.gov/nitrdgroups/images/2022/JET-Nils-Pachler-04192022.pdf",
  "T. Darwish, G. K. Kurt, H. Yanikomeroglu, M. Bellemare, G. Lamontagne, “LEO Satellites in 5G and Beyond Networks: A Review from a Standardization Perspective”, IEEE Access, vol. 10, 2022; arXiv:2110.08654 (số trang theo bản PDF arXiv). https://arxiv.org/pdf/2110.08654",
  "A. Mallama, R. E. Cole, H. Zhi, B. Young, J. Respler, O. Zamora, M. Dadighat (IAU CPS), “Brightness Characterization and Modeling for Amazon Leo Satellites”, arXiv:2601.07708, 12/01/2026. https://arxiv.org/pdf/2601.07708",
];
add(H1("TÀI LIỆU THAM KHẢO"));
refs.forEach((r, i) => add(new Paragraph({
  children: runs(`[${i + 1}] ` + r, { size: 24 }),
  alignment: AlignmentType.LEFT, indent: { left: 567, hanging: 567 }, spacing: { after: 100, line: 300 },
})));

// ---------- document ----------
const doc = new Document({
  creator: "Học viên",
  title: "Giải pháp kỹ thuật của hệ thống Amazon Leo",
  features: { updateFields: true },
  
  styles: {
    default: { document: { run: { font: FONT, size: SZ }, paragraph: { spacing: { line: 312, before: 0, after: 120 } } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 30, bold: true, color: "1F3864" },
        paragraph: { spacing: { before: 360, after: 200 }, keepNext: true, outlineLevel: 0, pageBreakBefore: false } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 27, bold: true },
        paragraph: { spacing: { before: 240, after: 120 }, keepNext: true, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 26, bold: true, italics: true },
        paragraph: { spacing: { before: 180, after: 80 }, keepNext: true, outlineLevel: 2 } },
    ],
  },
  numbering: { config: [{ reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "–", alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 851, hanging: 284 } } } }] }] },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1701, right: 1134 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER,
      children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 24 })] })] }) },
    children: C,
  }],
});

const out = process.argv[2];
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(out, b); console.log("wrote", out, b.length); });
