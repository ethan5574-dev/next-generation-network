// Chuyển nội dung build_report.js sang LaTeX bằng cách thay module "docx" bằng bản giả lập,
// ghi lại cấu trúc tài liệu rồi xuất ra BaoCao_AmazonLeo.tex.
// Dùng một lần để tạo file .tex; sau đó chỉnh sửa trực tiếp file .tex.
const Module = require("module");
const fs = require("fs");
const path = require("path");

let captured = null;
class Node { constructor(o) { this.o = o === undefined ? {} : o; } }
const consts = new Proxy({}, { get: (_, k) => String(k) });
const mock = {
  Document: class extends Node { constructor(o) { super(o); captured = [...o.sections[0].children, "SECTION2", ...o.sections[1].children]; } },
  Packer: { toBuffer: () => new Promise(() => {}) },
  Paragraph: class Paragraph extends Node {}, TextRun: class TextRun extends Node {},
  Table: class Table extends Node {}, TableRow: class TableRow extends Node {}, TableCell: class TableCell extends Node {},
  TableOfContents: class TableOfContents extends Node {}, PageBreak: class PageBreak extends Node {},
  Footer: class Footer extends Node {},
  Tab: class Tab extends Node {}, TabStopType: consts,
  PageNumber: consts, HeadingLevel: consts, AlignmentType: consts, WidthType: consts, ShadingType: consts,
  BorderStyle: consts, LevelFormat: consts,
};
const origLoad = Module._load;
Module._load = function (req, ...rest) { return req === "docx" ? mock : origLoad.call(this, req, ...rest); };
process.argv[2] = "/dev/null";
require(path.join(__dirname, "build_report.js"));

// ---------- LaTeX helpers ----------
const esc = (t) => t
  .replace(/\\/g, "\\textbackslash{}")
  .replace(/([&%$#_{}])/g, "\\$1")
  .replace(/~/g, "\\textasciitilde{}")
  .replace(/\^/g, "\\textasciicircum{}");
function textOf(par) {
  return (par.o.children || []).map((r) => {
    if (r.constructor.name === "PageBreak") return "";
    const ro = typeof r.o === "string" ? { text: r.o } : r.o;
    let t = ro.text || "";
    const urls = [];
    t = t.replace(/https?:\/\/\S+/g, (u) => { urls.push(u); return `\u0000${urls.length - 1}\u0000`; });
    t = esc(t).replace(/\u0000(\d+)\u0000/g, (_, i) => `\\url{${urls[+i]}}`);
    if (ro.bold) t = `\\textbf{${t}}`;
    if (ro.italics) t = `\\textit{${t}}`;
    return t;
  }).join("");
}
const kind = (n) => n.constructor.name;

const out = [];
let inList = false;
const closeList = () => { if (inList) { out.push("\\end{itemize}"); inList = false; } };
let started = false;

for (const n of captured) {
  if (n === "SECTION2") { closeList(); out.push("\\newpage", "\\pagenumbering{arabic}"); continue; }
  if (!started) { if (kind(n) === "TableOfContents") { started = true; out.push("\\tableofcontents"); } continue; }
  if (kind(n) === "Table") {
    closeList();
    const rows = n.o.rows;
    const widths = n.o.columnWidths;
    const tot = widths.reduce((a, b) => a + b, 0);
    const spec = widths.map((w) => `>{\\raggedright\\arraybackslash}p{\\dimexpr${(w / tot).toFixed(3)}\\linewidth-2\\tabcolsep-0.6pt\\relax}`).join("|");
    out.push("", "\\begingroup\\small\\setstretch{1.05}", `\\begin{longtable}{|${spec}|}`, "\\hline");
    rows.forEach((row, ri) => {
      const cells = row.o.children.map((c) => c.o.children.map(textOf).join(" \\newline "));
      if (ri === 0) {
        out.push("\\rowcolor{headblue} " + cells.map((c) => `\\textbf{${c.replace(/^\\textbf\{(.*)\}$/, "$1")}}`).join(" & ") + " \\\\ \\hline");
        out.push("\\endhead");
      } else out.push(cells.join(" & ") + " \\\\ \\hline");
    });
    out.push("\\end{longtable}", "\\endgroup");
    continue;
  }
  if (kind(n) !== "Paragraph") continue;
  const o = n.o;
  const hasBreak = (o.children || []).some((c) => kind(c) === "PageBreak");
  if (hasBreak) { closeList(); out.push("\\newpage"); continue; }
  const t = textOf(n);
  if (o.heading) {
    closeList();
    const cmd = { HEADING_1: "section", HEADING_2: "subsection", HEADING_3: "subsubsection" }[o.heading];
    const plain = t.replace(/\\text(bf|it)\{([^}]*)\}/g, "$2");
    out.push("", `\\${cmd}*{${t}}`, `\\addcontentsline{toc}{${cmd}}{${plain}}`);
    continue;
  }
  if (o.numbering) {
    if (!inList) { out.push("\\begin{itemize}"); inList = true; }
    out.push(`  \\item ${t}`);
    continue;
  }
  closeList();
  if (!t.trim()) { out.push("\\medskip"); continue; }
  if (o.alignment === "CENTER") {
    const isCaption = (o.children || []).every((r) => typeof r.o === "object" && r.o.italics);
    if (isCaption) out.push(`\\begin{center}\\small ${t}\\end{center}`);
    else out.push("", `\\begin{center}\\large ${t}\\end{center}`);
    continue;
  }
  if (o.indent && o.indent.hanging) { out.push(`\\noindent\\hangindent=1cm\\hangafter=1 {\\small ${t}}\\par`); continue; }
  out.push("", t);
}
closeList();

const preamble = String.raw`% =====================================================================
%  BÁO CÁO: GIẢI PHÁP KỸ THUẬT CỦA HỆ THỐNG AMAZON LEO
%  Biên dịch bằng XeLaTeX (hoặc LuaLaTeX):  xelatex BaoCao_AmazonLeo.tex  (chạy 2 lần để có mục lục)
%  Overleaf: Menu → Compiler → XeLaTeX.
%  Phông: Times New Roman nếu máy có; nếu không (vd. Overleaf) tự dùng TeX Gyre Termes (tương đương Times).
%  Quy ước trích dẫn: [số tài liệu, vị trí] – xem mục Tài liệu tham khảo và Bang_doi_chieu_nguon.md
% =====================================================================
\documentclass[a4paper]{article}
\usepackage[fontsize=13pt]{scrextend}
\usepackage{fontspec}
\IfFontExistsTF{Times New Roman}{\setmainfont{Times New Roman}}{\setmainfont{TeX Gyre Termes}}
\usepackage[top=2cm,bottom=2cm,left=3cm,right=2cm]{geometry}
\usepackage{setspace}
\setstretch{1.25}
\usepackage{newunicodechar}
\newunicodechar{→}{\ensuremath{\rightarrow}}
\newunicodechar{↔}{\ensuremath{\leftrightarrow}}
\newunicodechar{≈}{\ensuremath{\approx}}
\newunicodechar{≤}{\ensuremath{\le}}
\newunicodechar{√}{\ensuremath{\surd}}
\newunicodechar{ε}{\ensuremath{\varepsilon}}
\newunicodechar{π}{\ensuremath{\pi}}
\newunicodechar{μ}{\ensuremath{\mu}}
\usepackage[table]{xcolor}
\definecolor{headblue}{HTML}{D9E2F3}
\definecolor{navy}{HTML}{1F3864}
\usepackage{array,longtable}
\setlength{\LTpre}{6pt}\setlength{\LTpost}{0pt}
\usepackage{enumitem}
\setlist[itemize]{label=--,leftmargin=1.5cm,itemsep=2pt,topsep=4pt}
\usepackage{titlesec}
\titleformat*{\section}{\fontsize{15}{19}\selectfont\bfseries\color{navy}}
\titleformat*{\subsection}{\fontsize{13.5}{17}\selectfont\bfseries}
\titleformat*{\subsubsection}{\normalsize\bfseries\itshape}
\titlespacing*{\section}{0pt}{14pt}{8pt}
\titlespacing*{\subsection}{0pt}{10pt}{5pt}
\titlespacing*{\subsubsection}{0pt}{8pt}{3pt}
\usepackage{xurl}
\usepackage[hidelinks]{hyperref}
\setlength{\parindent}{1cm}
\setlength{\parskip}{4pt}
\renewcommand{\contentsname}{\centering MỤC LỤC}
\setcounter{tocdepth}{2}
\sloppy

\begin{document}

% ---------------- TRANG BÌA ----------------
\begin{titlepage}
\centering
{\bfseries ĐẠI HỌC BÁCH KHOA HÀ NỘI\par}
\vspace{4.2cm}
{\fontsize{22}{28}\selectfont\bfseries BÁO CÁO ĐỀ TÀI\par}
\vspace{0.6cm}
{\fontsize{15}{20}\selectfont\bfseries Giải pháp kỹ thuật của hệ thống vệ tinh băng rộng Amazon Leo\par}
\vspace{0.9cm}
\vspace{1.4cm}
{\raggedright\leftskip=7.62cm\bfseries TRẦN VĂN HẬU – 20262405M\par
\vspace{2pt}BÙI VIỆT HOÀNG – 20262408M\par}
\vspace{3cm}
\begin{tabular}{@{}p{5cm}l@{}}
\textbf{Giảng viên:} & Trương Thị Diệu Linh\\[10pt]
\textbf{Học phần:} & Mạng thế hệ sau (IT4922)\\[10pt]
\textbf{Trường:} & Công nghệ Thông tin và Truyền thông
\end{tabular}
\vfill
{\bfseries HÀ NỘI, 12/2026\par}
\end{titlepage}
\pagenumbering{gobble}
`;

const tex = preamble + "\n" + out.join("\n") + "\n\n\\end{document}\n";
const dest = process.argv[3] || path.join(__dirname, "..", "BaoCao_AmazonLeo.tex");
fs.writeFileSync(dest, tex);
console.log("wrote", dest);
process.exit(0);
