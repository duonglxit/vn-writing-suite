#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script chuyển đổi tài liệu đơn lẻ hoặc thư mục sang Markdown bằng Microsoft MarkItDown.
"""

import os
import sys
import argparse
from pathlib import Path

# Đảm bảo UTF-8 cho stdout/stderr trên Windows
if sys.platform == "win32":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8")

from markitdown import MarkItDown

SUPPORTED_EXTENSIONS = {
    ".pdf", ".docx", ".pptx", ".xlsx", ".html", ".htm",
    ".csv", ".json", ".xml", ".txt"
}

def convert_file(input_file: Path, output_file: Path = None, md_converter: MarkItDown = None) -> bool:
    if md_converter is None:
        md_converter = MarkItDown()
    
    if output_file is None:
        output_file = input_file.with_suffix(".md")
    
    try:
        print(f"[*] Đang chuyển đổi: {input_file.name} -> {output_file.name}")
        result = md_converter.convert(str(input_file))
        output_file.write_text(result.text_content, encoding="utf-8")
        print(f"[+] Thành công: {output_file}")
        return True
    except Exception as e:
        print(f"[-] Lỗi khi chuyển đổi {input_file}: {e}", file=sys.stderr)
        return False

def process_path(target_path: Path, recursive: bool = False, output_path: Path = None):
    md_converter = MarkItDown()
    
    if target_path.is_file():
        success = convert_file(target_path, output_path, md_converter)
        if not success:
            sys.exit(1)
        return

    if target_path.is_dir():
        pattern = "**/*" if recursive else "*"
        matched_files = [
            f for f in target_path.glob(pattern)
            if f.is_file() and f.suffix.lower() in SUPPORTED_EXTENSIONS and f.suffix.lower() != ".md"
        ]
        
        if not matched_files:
            print(f"[!] Không tìm thấy tài liệu nào phù hợp trong {target_path}")
            return
            
        print(f"[*] Tìm thấy {len(matched_files)} tài liệu cần chuyển đổi...")
        success_count = 0
        for f in matched_files:
            if convert_file(f, md_converter=md_converter):
                success_count += 1
        print(f"[+] Hoàn tất: {success_count}/{len(matched_files)} file chuyển đổi thành công.")
    else:
        print(f"[-] Đường dẫn không tồn tại: {target_path}", file=sys.stderr)
        sys.exit(1)

def main():
    parser = argparse.ArgumentParser(description="Chuyển đổi tài liệu sang Markdown bằng Microsoft MarkItDown")
    parser.add_argument("input", help="Đường dẫn tới file hoặc thư mục cần chuyển đổi")
    parser.add_argument("-o", "--output", help="Đường dẫn file kết quả (chỉ áp dụng khi chuyển đổi 1 file)", default=None)
    parser.add_argument("-r", "--recursive", action="store_true", help="Quét đệ quy tất cả thư mục con nếu đầu vào là thư mục")
    
    args = parser.parse_args()
    input_path = Path(args.input).resolve()
    out_path = Path(args.output).resolve() if args.output else None
    
    process_path(input_path, recursive=args.recursive, output_path=out_path)

if __name__ == "__main__":
    main()
