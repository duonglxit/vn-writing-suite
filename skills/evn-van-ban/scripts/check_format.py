"""Kiểm tra thể thức và lỗi thường gặp cho file .docx theo QĐ 9779/QĐ-EVNCPC & NĐ 30/2020/NĐ-CP."""

import re
import sys
from pathlib import Path
import docx

BAD_ABBRS = {
    "VT&CNTT": "VTCNTT",
    "KH&VT": "KHVT",
    "TC&NS": "TCNS",
    "TTBV&PC": "TTBVPC",
    "TC&KT": "TCKT",
    "KT&GS": "KTGS",
    "PCKH": "KHPC",
    "KHOPC": "KHoPC",
}


def mm(emu_val) -> float:
    """Chuyển EMU sang mm."""
    return round(emu_val / 36000, 1) if emu_val else 0.0


def check_docx(path: Path) -> list[str]:
    """Trả về danh sách cảnh báo/lỗi thể thức tìm thấy trong file .docx."""
    doc = docx.Document(str(path))
    issues: list[str] = []

    # 1. Kiểm tra lề trang & ẩn số trang đầu
    for idx, sec in enumerate(doc.sections, 1):
        margins = {
            "Trái": (mm(sec.left_margin), 30.0),
            "Phải": (mm(sec.right_margin), 20.0),
            "Trên": (mm(sec.top_margin), 20.0),
            "Dưới": (mm(sec.bottom_margin), 20.0),
        }
        for name, (actual, expected) in margins.items():
            if abs(actual - expected) > 1.5:
                issues.append(f"[Lề trang Section {idx}] Lề {name} = {actual}mm (quy định: {expected}mm).")
        if not sec.different_first_page_header_footer:
            issues.append(f"[Số trang Section {idx}] Chưa bật 'Different First Page' để ẩn số trang thứ nhất.")

    # 2. Thu thập tất cả đoạn văn (body + tables)
    all_paras = list(doc.paragraphs)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                all_paras.extend(cell.paragraphs)

    non_tnr = 0
    no_spacing = 0
    for i, p in enumerate(doc.paragraphs, 1):
        txt = p.text.strip()
        if not txt:
            continue
        for run in p.runs:
            if run.font.name and run.font.name.lower() != "times new roman":
                non_tnr += 1
        pf = p.paragraph_format
        sb = pf.space_before.pt if pf.space_before else 0
        sa = pf.space_after.pt if pf.space_after else 0
        if len(txt) > 40 and sb < 6 and sa < 6:
            no_spacing += 1

    if non_tnr:
        issues.append(f"[Font chữ] Phát hiện {non_tnr} đoạn/cụm chữ không dùng font Times New Roman.")
    if no_spacing:
        issues.append(f"[Giãn đoạn] Có {no_spacing} đoạn văn bản dài đặt Space Before/After < 6pt.")

    # 3. Kiểm tra nội dung văn bản & lỗi hành văn/viết tắt
    full_text = "\n".join(p.text for p in all_paras if p.text.strip())

    for bad, good in BAD_ABBRS.items():
        if bad in full_text:
            issues.append(f"[Viết tắt] Dùng '{bad}' sai chuẩn QĐ 9779 -> sửa thành '{good}'.")

    if "PHỤ LỤC" in full_text:
        issues.append("[Phụ lục] Phát hiện viết in hoa 'PHỤ LỤC' -> quy định viết thường 'Phụ lục'.")

    if re.search(r"(?m)^\s*\d+\.\d+\.\s+", full_text):
        issues.append("[Đánh mục] Phát hiện mục dạng '1.1.' -> điểm trong khoản phải dùng 'a)', 'b)', 'c)'...")

    vv_match = re.search(r"V/v\s+([A-ZÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠƯẠ-Ỹ])", full_text)
    if vv_match:
        issues.append(f"[Trích yếu CV] Chữ đầu sau 'V/v' không viết hoa (gặp '{vv_match.group(0)}').")

    if "Lưu:" in full_text and not re.search(r"Lưu:\s*VT", full_text):
        issues.append("[Nơi nhận] Mục 'Lưu:' thiếu 'VT' (chuẩn: 'Lưu: VT, <Đơn vị>.').")

    if re.search(r"[^\S\r\n](?:[,;:]|\.(?!\.\.))", full_text):
        issues.append("[Đánh máy] Có khoảng trắng thừa trước dấu câu (`,` `.` `;` `:`).")

    if re.search(r"[^\S\r\n]{2,}", "\n".join(p.text.strip() for p in doc.paragraphs if p.text.strip())):
        issues.append("[Đánh máy] Có từ 2 khoảng trắng liên tiếp trở lên trong nội dung.")

    return issues


def main() -> int:
    if len(sys.argv) < 2:
        print("Cách dùng: python check_format.py <duong_dan_file.docx>")
        return 1
    sys.stdout.reconfigure(encoding="utf-8")
    target = Path(sys.argv[1])
    if not target.exists():
        print(f"Không tìm thấy file: {target}")
        return 1

    issues = check_docx(target)
    print(f"=== KẾT QUẢ KIỂM TRA: {target.name} ===")
    if not issues:
        print("OK: Không phát hiện lỗi thể thức cơ bản.")
        return 0
    for idx, item in enumerate(issues, 1):
        print(f"{idx}. {item}")
    print(f"Tổng cộng: {len(issues)} cảnh báo/lỗi.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
