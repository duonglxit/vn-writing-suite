---
name: md-to-pdf
description: Convert Markdown files to high-quality A4 PDF documents for students and colleagues. Features Pygments code syntax highlighting, KaTeX math rendering, page break controls, and clean typography. Activates when user asks to export or print markdown to PDF.
---

# Skill: md-to-pdf

Sử dụng skill này khi người dùng muốn xuất file Markdown (`.md`) thành tài liệu PDF chuẩn A4 chất lượng cao để gửi cho học sinh, đồng nghiệp hoặc in ấn.

## Công Cụ Thực Thi

Script thực thi chính:
`python "%USERPROFILE%\.gemini\config\plugins\vn-writing-suite\skills\md-to-pdf\scripts\md2pdf.py"`

## Hướng Dẫn Sử Dụng

### 1. Xuất file PDF tiêu chuẩn
Mặc định lưu file `.pdf` cùng thư mục với file `.md`:
```powershell
python "%USERPROFILE%\.gemini\config\plugins\vn-writing-suite\skills\md-to-pdf\scripts\md2pdf.py" "d:\path\to\document.md"
```

### 2. Chỉ định tên file PDF đầu ra
```powershell
python "%USERPROFILE%\.gemini\config\plugins\vn-writing-suite\skills\md-to-pdf\scripts\md2pdf.py" "d:\path\to\document.md" -o "d:\path\to\bai_giang_tuan_1.pdf"
```

### 3. Tự động mở file sau khi xuất
```powershell
python "%USERPROFILE%\.gemini\config\plugins\vn-writing-suite\skills\md-to-pdf\scripts\md2pdf.py" "d:\path\to\document.md" --open
```

### 4. Xuất khổ giấy ngang (Landscape)
Phù hợp cho tài liệu có nhiều bảng biểu nhiều cột hoặc khối code dài:
```powershell
python "%USERPROFILE%\.gemini\config\plugins\vn-writing-suite\skills\md-to-pdf\scripts\md2pdf.py" "d:\path\to\document.md" --landscape
```

### 4. Xuất hàng loạt các file trong thư mục
Xuất tất cả file .md trong một thư mục:
```powershell
python "%USERPROFILE%\.gemini\config\plugins\vn-writing-suite\skills\md-to-pdf\scripts\md2pdf.py" "d:\path\to\folder"
```

Quét đệ quy tất cả các thư mục con:
```powershell
python "%USERPROFILE%\.gemini\config\plugins\vn-writing-suite\skills\md-to-pdf\scripts\md2pdf.py" "d:\path\to\folder" --recursive
```

## Các Tính Năng Đặc Biệt Trong File Markdown
- **Highlight cú pháp:** Hỗ trợ mọi ngôn ngữ lập trình với khối code 3 dấu backticks ` ```python ... ``` `
- **Công thức Toán (KaTeX):** Dùng `$công thức$` cho inline hoặc `$$công thức$$` cho khối công thức riêng biệt.
- **Ngắt trang chủ động:** Chèn thẻ `<!-- pagebreak -->` tại bất kỳ dòng nào muốn nội dung tiếp theo nhảy sang trang A4 mới.
- **Bảng biểu:** Bảng Markdown chuẩn tự động được kẻ viền và đổ màu xen kẽ đẹp mắt.
