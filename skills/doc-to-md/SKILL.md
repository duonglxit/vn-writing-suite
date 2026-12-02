---
name: doc-to-md
description: Chuyển đổi tài liệu PDF, Word (.docx), Excel (.xlsx), PowerPoint (.pptx), HTML, TXT, CSV sang Markdown chuẩn UTF-8 bằng Microsoft MarkItDown. Convert documents or batch-convert folders to clean Markdown.
---

# Skill: doc-to-md (Microsoft MarkItDown)

Sử dụng skill này khi người dùng muốn trích xuất nội dung hoặc chuyển đổi tài liệu (Word `.docx`, PDF, Excel `.xlsx`, PowerPoint `.pptx`, HTML, Text) sang định dạng Markdown chuẩn UTF-8.

## Công Cụ Thực Thi

Script thực thi chính:
`python "$env:USERPROFILE\.gemini\config\plugins\vn-writing-suite\skills\doc-to-md\scripts\batch_doc2md.py"`

## Hướng Dẫn Sử Dụng

### 1. Chuyển đổi 1 file đơn lẻ
Mặc định sinh ra file `.md` cùng thư mục với file gốc:
```powershell
python "$env:USERPROFILE\.gemini\config\plugins\vn-writing-suite\skills\doc-to-md\scripts\batch_doc2md.py" "d:\path\to\document.docx"
```

Chỉ định file kết quả:
```powershell
python "$env:USERPROFILE\.gemini\config\plugins\vn-writing-suite\skills\doc-to-md\scripts\batch_doc2md.py" "d:\path\to\document.pdf" -o "d:\path\to\custom_name.md"
```

### 2. Chuyển đổi hàng loạt trong thư mục
Chuyển đổi các file trong thư mục:
```powershell
python "$env:USERPROFILE\.gemini\config\plugins\vn-writing-suite\skills\doc-to-md\scripts\batch_doc2md.py" "d:\path\to\folder"
```

Quét đệ quy cả các thư mục con:
```powershell
python "$env:USERPROFILE\.gemini\config\plugins\vn-writing-suite\skills\doc-to-md\scripts\batch_doc2md.py" "d:\path\to\folder" --recursive
```

## Các Định Dạng Được Hỗ Trợ
- Văn bản & Tài liệu: `.docx`, `.pdf`, `.txt`, `.html`, `.htm`
- Bảng tính: `.xlsx`, `.csv`
- Trình chiếu: `.pptx`
- Dữ liệu có cấu trúc: `.json`, `.xml`
