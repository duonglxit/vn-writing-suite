# vn-writing-suite (Antigravity Plugin)

Bộ công cụ đóng gói 4 skill phục vụ soạn thảo, biên tập và chuyển đổi tài liệu tiếng Việt:

- **`humanizer-vi`**: Biên tập văn bản tiếng Việt tự nhiên, loại bỏ dấu hiệu văn phong AI (dùng cho tài liệu kỹ thuật, README, báo cáo nghiên cứu, bài viết, email).
- **`evn-van-ban`**: Soạn thảo, kiểm tra lỗi thể thức chuẩn NĐ 30/2020/NĐ-CP & QĐ 9779/QĐ-EVNCPC và xuất `.docx`.
- **`doc-to-md`**: Chuyển đổi PDF, DOCX, PPTX, XLSX sang Markdown bằng Microsoft MarkItDown.
- **`md-to-pdf`**: Xuất Markdown sang PDF A4 (hỗ trợ Pygments, KaTeX, ngắt trang `<!-- pagebreak -->` qua Headless Edge).

## Cài đặt & Cập nhật từ GitHub

### Cách nhanh nhất (PowerShell)
1. Trên máy mới, chạy:
   ```powershell
   git clone https://github.com/duonglxit/vn-writing-suite.git "$env:USERPROFILE\.gemini\config\plugins\vn-writing-suite"
   python -m pip install -r "$env:USERPROFILE\.gemini\config\plugins\vn-writing-suite\requirements.txt"
   ```
2. Khi có bản cập nhật mới trên GitHub, chạy:
   ```powershell
   git -C "$env:USERPROFILE\.gemini\config\plugins\vn-writing-suite" pull
   ```
   *(Hoặc chạy lại `.\install.ps1` trong thư mục plugin. Lưu ý: nếu `requirements.txt` có thay đổi, bắt buộc chạy lại `.\install.ps1` hoặc `python -m pip install -r "$env:USERPROFILE\.gemini\config\plugins\vn-writing-suite\requirements.txt"` để cập nhật thư viện Python.)*

### Kiểm tra nhanh sau khi cài
Mở lại Antigravity (hoặc kiểm tra trong Plugins Manager để chắc chắn `Vietnamese Writing Suite` đang bật) và thử 1 trong các câu sau:
- `"Biên tập lại đoạn văn bản tiếng Việt này cho tự nhiên, bỏ giọng AI"`
- `"Kiểm tra thể thức file .docx này theo NĐ 30/2020 & QĐ 9779/QĐ-EVNCPC"`
- `"Chuyển đổi file PDF/DOCX này sang Markdown"`
- `"Xuất file Markdown này sang PDF A4"`

### Lưu ý
- *(Dành riêng cho `md-to-pdf` trên Windows)*: Yêu cầu có sẵn Microsoft Edge (`msedge.exe`).
