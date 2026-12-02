"""Kiểm tra thể thức, yêu cầu D-Office và lỗi thường gặp cho file .docx theo QĐ 9779/QĐ-EVNCPC & NĐ 30/2020/NĐ-CP."""

import re
import sys
from pathlib import Path
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH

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

MARGIN_RANGES = {
    "Trái": (30.0, 35.0),
    "Phải": (15.0, 20.0),
    "Trên": (20.0, 25.0),
    "Dưới": (20.0, 25.0),
}

PROPER_STARTERS = {"Đắk", "Phú", "Khánh", "Gia", "Quảng", "Huế", "Đà", "Việt", "Miền", "Tây", "Nam", "Bắc"}
NO_KINH_GUI_TITLES = {"QUYẾT ĐỊNH", "NGHỊ QUYẾT", "THÔNG BÁO", "THÔNG BÁO MỜI HỌP", "GIẤY MỜI", "BIÊN BẢN", "PHIẾU GIAO NHIỆM VỤ"}


def mm(emu_val) -> float:
    """Chuyển EMU sang mm."""
    return round(emu_val / 36000, 1) if emu_val else 0.0


def _resolve_spacing_pt(p) -> tuple[float, float]:
    """Lấy Space Before/After hiệu lực (kể cả kế thừa từ Style)."""
    pf = p.paragraph_format
    sb = pf.space_before.pt if pf.space_before is not None else None
    sa = pf.space_after.pt if pf.space_after is not None else None
    if sb is None and p.style and p.style.paragraph_format.space_before is not None:
        sb = p.style.paragraph_format.space_before.pt
    if sa is None and p.style and p.style.paragraph_format.space_after is not None:
        sa = p.style.paragraph_format.space_after.pt
    return (sb or 0.0, sa or 0.0)


def _resolve_default_font(doc) -> str:
    """Xác định font mặc định của Style Normal."""
    try:
        normal_font = doc.styles["Normal"].font.name
        if normal_font:
            return normal_font
    except KeyError:
        pass
    return ""


def _estimate_signature_gap_pt(tbl) -> float | None:
    """Ước lượng khoảng trống vùng ký số ở cột phải bảng chữ ký (đơn vị pt)."""
    if len(tbl.columns) < 2:
        return None
    right_cell = tbl.rows[0].cells[-1]
    paras = [p for p in right_cell.paragraphs]
    if len(paras) < 2:
        return None
    non_empty_indices = [i for i, p in enumerate(paras) if p.text.strip()]
    if len(non_empty_indices) < 2:
        return None
    role_idx = non_empty_indices[-2]
    name_idx = non_empty_indices[-1]
    gap = 0.0
    for i in range(role_idx, name_idx + 1):
        sb, sa = _resolve_spacing_pt(paras[i])
        if i > role_idx:
            gap += sb
        if i < name_idx:
            gap += sa
        if role_idx < i < name_idx and not paras[i].text.strip():
            sizes = [r.font.size.pt for r in paras[i].runs if r.font.size]
            line_pt = sizes[0] if sizes else 13.0
            gap += max(line_pt, 12.0)
    return gap


def _check_kinh_gui(doc, full_text: str, issues: list[str]):
    """Kiểm tra quy định mục 'Kính gửi:' theo QĐ 9779 Mục II.10."""
    first_lines = {p.text.strip().upper() for p in doc.paragraphs[:12] if p.text.strip()}
    forbidden_hit = next((t for t in NO_KINH_GUI_TITLES if t in first_lines), None)

    for idx, p in enumerate(doc.paragraphs):
        txt = p.text.strip()
        if not txt.startswith("Kính gửi:"):
            continue
        if forbidden_hit:
            issues.append(f"[Kính gửi] Loại văn bản '{forbidden_hit}' không có mục 'Kính gửi:' (QĐ 9779 điểm 10.c).")
            break

        # Kiểm tra Kính gửi nhiều dòng
        if txt == "Kính gửi:":
            li = mm(p.paragraph_format.left_indent)
            if li < 10.0 and p.alignment != WD_ALIGN_PARAGRAPH.CENTER and not p.text.startswith(" "):
                issues.append("[Kính gửi] Khi gửi từ 2 nơi trở lên, 'Kính gửi:' không đặt sát lề trái 0mm (cần thụt cân đối vào giữa ~25–30mm).")

            rec_paras = []
            for j in range(idx + 1, min(idx + 15, len(doc.paragraphs))):
                nt = doc.paragraphs[j].text.strip()
                if not nt:
                    continue
                if nt.startswith("-"):
                    rec_paras.append(doc.paragraphs[j])
                else:
                    break
            if rec_paras:
                first_dash_mm = round(mm(rec_paras[0].paragraph_format.left_indent) + mm(rec_paras[0].paragraph_format.first_line_indent), 1)
                if li >= 10.0 and first_dash_mm < li + 10.0:
                    issues.append("[Kính gửi] Gạch đầu dòng '-' phải thẳng hàng dưới dấu ':' của 'Kính gửi:'.")
                for r_i, rp in enumerate(rec_paras):
                    rt = rp.text.strip()
                    expected_sep = "." if r_i == len(rec_paras) - 1 else ";"
                    if not rt.endswith(expected_sep):
                        issues.append(f"[Kính gửi] Dòng '{rt}' phải kết thúc bằng dấu '{expected_sep}'.")
                        break
        if "Nơi nhận:" in full_text and "GIẤY ĐỀ XUẤT" not in first_lines and "Như trên" not in full_text:
            issues.append("[Nơi nhận] Văn bản có 'Kính gửi:' (CV/TTr/BC) bắt buộc có '- Như trên;' dưới mục 'Nơi nhận:'.")
        break


def check_docx(path: Path) -> list[str]:
    """Trả về danh sách cảnh báo/lỗi thể thức tìm thấy trong file .docx."""
    doc = docx.Document(str(path))
    issues: list[str] = []

    # 1. Kiểm tra lề trang theo khoảng QĐ 9779 & ẩn số trang đầu
    for idx, sec in enumerate(doc.sections, 1):
        actuals = {
            "Trái": mm(sec.left_margin),
            "Phải": mm(sec.right_margin),
            "Trên": mm(sec.top_margin),
            "Dưới": mm(sec.bottom_margin),
        }
        for name, actual in actuals.items():
            lo, hi = MARGIN_RANGES[name]
            if actual < lo - 0.5 or actual > hi + 0.5:
                issues.append(f"[Lề trang Section {idx}] Lề {name} = {actual}mm (quy định: {lo:g}–{hi:g}mm).")
        if not sec.different_first_page_header_footer:
            issues.append(f"[Số trang Section {idx}] Chưa bật 'Different First Page' để ẩn số trang thứ nhất.")

    # 2. Thu thập tất cả đoạn văn (body + tables)
    all_paras = list(doc.paragraphs)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                all_paras.extend(cell.paragraphs)

    default_font = _resolve_default_font(doc)
    non_tnr = 0
    for p in all_paras:
        if not p.text.strip():
            continue
        style_font = p.style.font.name if p.style and p.style.font.name else default_font
        for run in p.runs:
            if not run.text.strip():
                continue
            effective_font = run.font.name or style_font
            if effective_font and effective_font.lower() != "times new roman":
                non_tnr += 1

    no_spacing = 0
    for p in doc.paragraphs:
        txt = p.text.strip()
        if len(txt) > 40 and p.alignment != WD_ALIGN_PARAGRAPH.CENTER:
            sb, sa = _resolve_spacing_pt(p)
            if sb < 6 and sa < 6:
                no_spacing += 1

    if non_tnr:
        issues.append(f"[Font chữ] Phát hiện {non_tnr} cụm chữ không dùng font Times New Roman.")
    if no_spacing:
        issues.append(f"[Giãn đoạn] Có {no_spacing} đoạn văn bản dài đặt Space Before/After < 6pt.")

    # 3. Kiểm tra nội dung, viết tắt & yêu cầu D-Office
    full_text = "\n".join(p.text for p in all_paras if p.text.strip())
    header_text = "\n".join(
        p.text for row in doc.tables[0].rows for cell in row.cells for p in cell.paragraphs if p.text.strip()
    ) if doc.tables else "\n".join(p.text for p in doc.paragraphs[:15] if p.text.strip())

    # Không bắt lỗi "PHÒNG VT&CNTT" ở tiêu đề cơ quan ban hành nếu là tên riêng, chỉ bắt khi dùng như mã viết tắt
    body_and_footer_text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
    for bad, good in BAD_ABBRS.items():
        if bad in body_and_footer_text or (doc.tables and len(doc.tables) >= 2 and any(bad in p.text for r in doc.tables[-1].rows for c in r.cells for p in c.paragraphs)):
            issues.append(f"[Viết tắt] Dùng '{bad}' sai chuẩn QĐ 9779 -> sửa thành '{good}'.")

    if re.search(r"\bDLPC\b", full_text):
        issues.append("[Viết tắt] Dùng 'DLPC' chưa đúng Điều 59 QĐ 9779 -> chuẩn là 'ĐLPC'.")

    if "Số:" not in header_text:
        issues.append("[D-Office] Phần đầu thiếu chữ 'Số:' để hệ thống nhận dạng cấp số tự động.")
    elif re.search(r"Số:\s*[1-9]/", header_text):
        issues.append("[Số, ký hiệu] Số văn bản nhỏ hơn 10 phải thêm số 0 phía trước (ví dụ: 05/...).")

    if "ngày" not in header_text:
        issues.append("[D-Office] Phần địa danh, thời gian thiếu chữ 'ngày' để hệ thống nhận dạng.")
    else:
        if re.search(r"ngày\s+[1-9]\s+tháng", header_text):
            issues.append("[Ngày tháng] Ngày nhỏ hơn 10 phải thêm số 0 phía trước (ví dụ: ngày 05).")
        if re.search(r"tháng\s+[12]\s+năm", header_text):
            issues.append("[Ngày tháng] Tháng 1 và 2 phải thêm số 0 phía trước (ví dụ: tháng 02).")

    if "./." not in full_text:
        issues.append("[D-Office] Thiếu ký hiệu kết thúc './.' ở cuối nội dung để hệ thống chèn chữ ký nháy.")

    # Tìm bảng chữ ký (bảng 2+ cột cuối cùng chứa vùng ký, bỏ qua bảng phụ lục dữ liệu nhiều dòng)
    sig_tables = [t for t in doc.tables[1:] if len(t.rows) <= 2 and len(t.columns) >= 2]
    if sig_tables:
        sig_gap = _estimate_signature_gap_pt(sig_tables[-1])
        if sig_gap is not None and sig_gap < 85.0:
            issues.append(
                f"[D-Office] Khoảng trống vùng chữ ký (~{sig_gap:.0f}pt) nhỏ hơn mức tối thiểu 07–11 dòng đơn (~90–110pt)."
            )

    _check_kinh_gui(doc, full_text, issues)

    if "PHỤ LỤC" in full_text:
        issues.append("[Phụ lục] Phát hiện viết in hoa 'PHỤ LỤC' -> quy định viết thường 'Phụ lục'.")

    if re.search(r"(?m)^\s*\d+\.\d+\.\s+", full_text):
        issues.append("[Đánh mục] Phát hiện mục dạng '1.1.' -> điểm trong khoản phải dùng 'a)', 'b)', 'c)'...")

    for m in re.finditer(r"V/v\s+([^\s,.;:]+)", full_text):
        first_word = m.group(1)
        is_all_caps = len(first_word) >= 2 and first_word.isupper()
        if first_word[0].isupper() and not is_all_caps and first_word not in PROPER_STARTERS:
            issues.append(f"[Trích yếu CV] Chữ đầu sau 'V/v' không viết hoa (gặp 'V/v {first_word}').")

    has_vt_number = bool(re.search(r"ĐLPC|EVNCPC", header_text))
    if "Lưu:" in full_text and has_vt_number and not re.search(r"Lưu:\s*VT\b", full_text):
        issues.append("[Nơi nhận] Văn bản lấy số cơ quan nhưng mục 'Lưu:' thiếu 'VT' (chuẩn: 'Lưu: VT, <Đơn vị>.').")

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
