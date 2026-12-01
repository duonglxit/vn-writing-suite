#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Engine chuyển đổi file Markdown sang PDF chuẩn in ấn A4 bằng Headless Edge.
Hỗ trợ syntax highlight Pygments, công thức KaTeX, ngắt trang <!-- pagebreak -->.
"""

import os
import sys
import argparse
import subprocess
import tempfile
import re
from pathlib import Path

# Đảm bảo UTF-8 cho stdout/stderr trên Windows
if sys.platform == "win32":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8")

from markdown_it import MarkdownIt
from pygments import highlight
from pygments.lexers import get_lexer_by_name, guess_lexer
from pygments.formatters import HtmlFormatter

EDGE_EXE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
RESOURCES_DIR = Path(__file__).parent.parent / "resources"

def highlight_code(code, lang, _attrs):
    try:
        if lang:
            lexer = get_lexer_by_name(lang, stripall=True)
        else:
            lexer = guess_lexer(code)
    except Exception:
        lexer = get_lexer_by_name("text")
    formatter = HtmlFormatter(nowrap=True)
    highlighted = highlight(code, lexer, formatter)
    return f'<pre><code class="highlight language-{lang}">{highlighted}</code></pre>'

def convert_md_to_html(md_content: str, title: str, landscape: bool = False) -> str:
    # 1. Thay thế thẻ <!-- pagebreak -->
    processed_md = re.sub(r'<!--\s*pagebreak\s*-->', '<div class="pagebreak"></div>', md_content, flags=re.IGNORECASE)
    
    # 2. Khởi tạo parser markdown-it
    md = MarkdownIt("commonmark", options_update={"html": True, "highlight": highlight_code}).enable('table')
    html_content = md.render(processed_md)
    
    # 3. Lấy CSS
    css_path = RESOURCES_DIR / "document.css"
    base_css = css_path.read_text(encoding="utf-8") if css_path.exists() else ""
    if landscape:
        base_css += "\n@page { size: A4 landscape; }\n"
    pygments_css = HtmlFormatter().get_style_defs('.highlight')
    
    template_path = RESOURCES_DIR / "template.html"
    template = template_path.read_text(encoding="utf-8") if template_path.exists() else "<html><body>{{CONTENT}}</body></html>"
    
    final_html = template.replace("{{TITLE}}", title)
    final_html = final_html.replace("{{BASE_CSS}}", base_css)
    final_html = final_html.replace("{{PYGMENTS_CSS}}", pygments_css)
    final_html = final_html.replace("{{CONTENT}}", html_content)
    
    return final_html

def print_html_to_pdf(html_path: Path, output_pdf: Path) -> bool:
    if not os.path.exists(EDGE_EXE):
        print(f"[-] Không tìm thấy Microsoft Edge tại: {EDGE_EXE}", file=sys.stderr)
        return False
        
    file_uri = html_path.as_uri()
    cmd = [
        EDGE_EXE,
        "--headless=new",
        "--disable-gpu",
        "--no-pdf-header-footer",
        "--run-all-compositor-stages-before-draw",
        f"--print-to-pdf={str(output_pdf)}",
        file_uri
    ]
    
    try:
        proc = subprocess.run(cmd, capture_output=True, timeout=30)
        return output_pdf.exists() and output_pdf.stat().st_size > 0
    except Exception as e:
        print(f"[-] Lỗi khi gọi Edge print-to-pdf: {e}", file=sys.stderr)
        return False

def convert_file(input_file: Path, output_file: Path = None, open_after: bool = False, landscape: bool = False) -> bool:
    if not input_file.exists():
        print(f"[-] File không tồn tại: {input_file}", file=sys.stderr)
        return False
        
    if output_file is None:
        output_file = input_file.with_suffix(".pdf")
        
    print(f"[*] Đang chuyển đổi: {input_file.name} -> {output_file.name}")
    md_text = input_file.read_text(encoding="utf-8")
    title = input_file.stem
    
    html_rendered = convert_md_to_html(md_text, title, landscape=landscape)
    
    # Ghi tạm ra file html
    with tempfile.NamedTemporaryFile("w", suffix=".html", delete=False, encoding="utf-8") as tmp:
        tmp.write(html_rendered)
        tmp_path = Path(tmp.name)
        
    try:
        success = print_html_to_pdf(tmp_path, output_file)
        if success:
            print(f"[+] Xuất PDF thành công: {output_file}")
            if open_after:
                os.startfile(str(output_file))
            return True
        else:
            print(f"[-] Không thể tạo file PDF", file=sys.stderr)
            return False
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except Exception:
                pass

def process_path(target_path: Path, output_path: Path = None, recursive: bool = False, open_after: bool = False, landscape: bool = False):
    if not target_path.exists():
        print(f"[-] Đường dẫn không tồn tại: {target_path}", file=sys.stderr)
        sys.exit(1)
        
    if target_path.is_file():
        if not convert_file(target_path, output_path, open_after=open_after, landscape=landscape):
            sys.exit(1)
        return

    if target_path.is_dir():
        pattern = "**/*.md" if recursive else "*.md"
        matched_files = sorted([f for f in target_path.glob(pattern) if f.is_file()])
        
        if not matched_files:
            print(f"[!] Không tìm thấy file .md nào trong {target_path}")
            return
            
        print(f"[*] Tìm thấy {len(matched_files)} file Markdown cần xuất PDF...")
        success_count = 0
        for f in matched_files:
            if convert_file(f, landscape=landscape):
                success_count += 1
        print(f"[+] Hoàn tất: {success_count}/{len(matched_files)} file PDF đã được xuất thành công.")

def main():
    parser = argparse.ArgumentParser(description="Chuyển đổi Markdown sang PDF chuẩn in ấn A4 bằng Headless Edge")
    parser.add_argument("input", help="Đường dẫn file .md hoặc thư mục chứa các file .md")
    parser.add_argument("-o", "--output", help="Đường dẫn file .pdf đầu ra (chỉ áp dụng khi chuyển đổi 1 file)", default=None)
    parser.add_argument("-r", "--recursive", action="store_true", help="Quét đệ quy tất cả thư mục con nếu đầu vào là thư mục")
    parser.add_argument("--open", action="store_true", help="Tự động mở file PDF sau khi tạo xong (chỉ áp dụng khi chuyển đổi 1 file)")
    parser.add_argument("--landscape", action="store_true", help="Xuất PDF theo khổ giấy A4 ngang (phù hợp khi có nhiều bảng rộng hoặc code dài)")
    
    args = parser.parse_args()
    in_path = Path(args.input).resolve()
    out_path = Path(args.output).resolve() if args.output else None
    
    process_path(in_path, output_path=out_path, recursive=args.recursive, open_after=args.open, landscape=args.landscape)

if __name__ == "__main__":
    main()
