# Next Generation Network – Giải pháp kỹ thuật của hệ thống Amazon Leo

Báo cáo và slide học phần *Mạng thế hệ mới*: trình bày giải pháp kỹ thuật của hệ thống vệ tinh băng rộng Amazon Leo (tên cũ: Project Kuiper).

| Tệp | Nội dung |
|---|---|
| `BaoCao_AmazonLeo.tex` | Báo cáo (bản gốc để chỉnh sửa), Times New Roman 13 |
| `BaoCao_AmazonLeo.docx` | Báo cáo bản Word |
| `Slide_AmazonLeo.pptx` | Slide thuyết trình (15 trang, có ghi chú người nói) |
| `Bang_doi_chieu_nguon.md` | Đối chiếu từng nội dung với nguồn, vị trí và câu nguyên văn |
| `REQUEST.md` | Đề bài |
| `build/` | Script đã dùng để tạo `.docx`, `.pptx` và bản `.tex` ban đầu |

## Biên dịch LaTeX

Dùng XeLaTeX (hoặc Tectonic), chạy hai lần để có mục lục:

```bash
xelatex BaoCao_AmazonLeo.tex && xelatex BaoCao_AmazonLeo.tex
# hoặc
tectonic BaoCao_AmazonLeo.tex
```

Trên Overleaf: Menu → Compiler → XeLaTeX. Nếu máy không có Times New Roman, file tự chuyển sang TeX Gyre Termes.
