"""Tạo file .docx chuẩn thể thức NĐ 30/2020/NĐ-CP & QĐ 9779/QĐ-EVNCPC (PC Đắk Lắk)."""

import argparse
import json
from pathlib import Path
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt

TYPE_CODE_MAP = {
    "CV": "CV",
    "QD": "QĐ",
    "QĐ": "QĐ",
    "TTR": "TTr",
    "BC": "BC",
    "TB": "TB",
    "PA": "PA",
    "KH": "KH",
    "HD": "HD",
    "BB": "BB",
    "GM": "GM",
    "GGT": "GGT",
    "NQ": "NQ",
}


def set_run_font(run, size=14, bold=False, italic=False):
    """Áp dụng font Times New Roman chuẩn."""
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic


def remove_table_borders(table):
    """Xóa toàn bộ đường viền bảng."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/>'
        '<w:bottom w:val="none"/><w:right w:val="none"/>'
        '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def set_table_col_widths(table, widths_mm: list[float]):
    """Cố định bề rộng cột cho cả table và từng cell để Word/LibreOffice hiển thị chuẩn."""
    table.autofit = False
    tblPr = table._tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    for row in table.rows:
        for idx, w in enumerate(widths_mm):
            table.columns[idx].width = Mm(w)
            row.cells[idx].width = Mm(w)


def add_page_number_header(section):
    """Đánh số trang canh giữa lề trên, cỡ 13 TNR, ẩn trang 1."""
    section.different_first_page_header_footer = True
    header = section.header
    p = header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    set_run_font(run, size=13)
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_bottom_rule(container, container_width_mm: float, rule_width_mm: float, space_after_pt: float = 6):
    """Thêm đường kẻ ngang nét liền căn giữa có độ dài xác định bằng border đoạn."""
    side_indent = max(0.0, (container_width_mm - rule_width_mm) / 2.0)
    p = container.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.left_indent = Mm(side_indent)
    p.paragraph_format.right_indent = Mm(side_indent)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(space_after_pt)
    p.paragraph_format.line_spacing = Pt(2)
    pPr = p._p.get_or_add_pPr()
    pPr.append(
        parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            "</w:pBdr>"
        )
    )
    r = p.add_run("")
    set_run_font(r, size=2)


def _format_list_punctuation(items: list[str]) -> list[str]:
    """Chuẩn hóa dấu `;` cho các dòng đầu và `.` cho dòng cuối."""
    cleaned = [x.strip() for x in items if x.strip()]
    out = []
    for i, item in enumerate(cleaned):
        base = item.rstrip(";.")
        sep = "." if i == len(cleaned) - 1 else ";"
        out.append(f"{base}{sep}")
    return out


def _append_end_marker(paragraph):
    """Đảm bảo đoạn cuối nội dung kết thúc bằng `./.` cho D-Office chèn chữ ký nháy."""
    txt = paragraph.text.rstrip()
    if not txt or txt.endswith("./."):
        return
    if paragraph.runs:
        last_run = paragraph.runs[-1]
        if last_run.text.endswith("."):
            last_run.text = last_run.text[:-1] + "./."
        else:
            last_run.text = last_run.text + "./."
    else:
        set_run_font(paragraph.add_run("./."), size=14)


def build_document(data: dict, output_path: Path):
    """Sinh file .docx từ dữ liệu JSON."""
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.left_margin = Mm(30)
    sec.right_margin = Mm(20)
    sec.top_margin = Mm(20)
    sec.bottom_margin = Mm(20)
    add_page_number_header(sec)

    raw_type = data.get("type", "CV").strip().upper()
    doc_code = TYPE_CODE_MAP.get(raw_type, raw_type)
    unit_code = data.get("unit_code", "VTCNTT").strip()

    # 1. Bảng Header 2 cột (tổng bề rộng vùng in = 160 mm)
    hdr_tbl = doc.add_table(rows=1, cols=2)
    remove_table_borders(hdr_tbl)
    set_table_col_widths(hdr_tbl, [75.0, 85.0])
    c_left, c_right = hdr_tbl.rows[0].cells

    p1 = c_left.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_after = Pt(0)
    set_run_font(p1.add_run(data.get("parent_org", "TỔNG CÔNG TY ĐIỆN LỰC MIỀN TRUNG")), size=12)

    org_text = data.get("org", "CÔNG TY ĐIỆN LỰC ĐẮK LẮK")
    p2 = c_left.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_after = Pt(0)
    set_run_font(p2.add_run(org_text), size=12, bold=True)
    # Đường kẻ ngang dài 1/3 - 1/2 độ dài tên cơ quan
    org_rule_mm = min(35.0, max(20.0, len(org_text) * 0.95))
    add_bottom_rule(c_left, 75.0, org_rule_mm, space_after_pt=4)

    p_so = c_left.add_paragraph()
    p_so.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_so.paragraph_format.space_after = Pt(6)
    default_num = f"Số:       /ĐLPC-{unit_code}" if raw_type == "CV" else f"Số:       /{doc_code}-ĐLPC"
    set_run_font(p_so.add_run(data.get("number", default_num)), size=13)

    if raw_type == "CV":
        p_vv = c_left.add_paragraph()
        p_vv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_vv.paragraph_format.space_before = Pt(6)
        p_vv.paragraph_format.space_after = Pt(6)
        set_run_font(p_vv.add_run(data.get("abstract", "V/v ...")), size=12)

    pr1 = c_right.paragraphs[0]
    pr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr1.paragraph_format.space_after = Pt(0)
    set_run_font(pr1.add_run("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"), size=12, bold=True)

    pr2 = c_right.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr2.paragraph_format.space_after = Pt(0)
    set_run_font(pr2.add_run("Độc lập - Tự do - Hạnh phúc"), size=13, bold=True)
    # Đường kẻ ngang dài bằng dòng Tiêu ngữ (~56 mm ở TNR 13pt bold)
    add_bottom_rule(c_right, 85.0, 56.0, space_after_pt=4)

    pr_date = c_right.add_paragraph()
    pr_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_date.paragraph_format.space_before = Pt(4)
    set_run_font(pr_date.add_run(data.get("date_line", "Đắk Lắk, ngày    tháng    năm 2026")), size=13, italic=True)

    # 2. Tên loại & Trích yếu (văn bản có tên loại)
    if raw_type != "CV" and data.get("title"):
        pt = doc.add_paragraph()
        pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pt.paragraph_format.space_before = Pt(12)
        pt.paragraph_format.space_after = Pt(2)
        set_run_font(pt.add_run(data["title"].upper()), size=14, bold=True)

        abstract_text = data.get("abstract", "")
        if abstract_text:
            pa = doc.add_paragraph()
            pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pa.paragraph_format.space_after = Pt(6 if raw_type == "BB" else 2)
            set_run_font(pa.add_run(abstract_text), size=14, bold=True)
            if raw_type != "BB":
                est_line_mm = min(145.0, max(50.0, len(abstract_text) * 2.1))
                add_bottom_rule(doc, 160.0, round(est_line_mm * 0.42, 1), space_after_pt=6)
        elif raw_type != "BB":
            add_bottom_rule(doc, 160.0, 35.0, space_after_pt=6)

    # 2b. Phần Thẩm quyền & Căn cứ (dành riêng cho Quyết định / Nghị quyết)
    if raw_type in {"QD", "QĐ", "NQ"}:
        authority = data.get("authority", "GIÁM ĐỐC CÔNG TY ĐIỆN LỰC ĐẮK LẮK")
        p_auth = doc.add_paragraph()
        p_auth.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_auth.paragraph_format.space_before = Pt(6)
        p_auth.paragraph_format.space_after = Pt(6)
        set_run_font(p_auth.add_run(authority.upper()), size=14, bold=True)

        for cc in _format_list_punctuation(data.get("cancu", [])):
            p_cc = doc.add_paragraph()
            p_cc.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p_cc.paragraph_format.first_line_indent = Mm(10)
            p_cc.paragraph_format.space_before = Pt(0)
            p_cc.paragraph_format.space_after = Pt(6)
            p_cc.paragraph_format.line_spacing = 1.15
            set_run_font(p_cc.add_run(cc), size=14, italic=True)

        enact = data.get("enact_verb", "QUYẾT NGHỊ:" if raw_type == "NQ" else "QUYẾT ĐỊNH:")
        p_ev = doc.add_paragraph()
        p_ev.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ev.paragraph_format.space_before = Pt(6)
        p_ev.paragraph_format.space_after = Pt(6)
        set_run_font(p_ev.add_run(enact.upper()), size=14, bold=True)

    # 3. Kính gửi (Tờ trình, Báo cáo, Công văn)
    recipients_to = [r.strip() for r in data.get("kinh_gui", []) if r.strip()]
    if recipients_to:
        pkg = doc.add_paragraph()
        pkg.paragraph_format.space_before = Pt(6)
        pkg.paragraph_format.space_after = Pt(6)
        if len(recipients_to) == 1:
            pkg.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_run_font(pkg.add_run(f"Kính gửi: {recipients_to[0]}"), size=14)
        else:
            pkg.alignment = WD_ALIGN_PARAGRAPH.LEFT
            set_run_font(pkg.add_run("Kính gửi:"), size=14)
            for item in _format_list_punctuation(recipients_to):
                pr = doc.add_paragraph()
                # Thụt lề để dấu '-' thẳng hàng dưới dấu ':' của "Kính gửi:" cỡ 14 (~18 mm)
                pr.paragraph_format.left_indent = Mm(22)
                pr.paragraph_format.first_line_indent = Mm(-4)
                pr.paragraph_format.space_after = Pt(3)
                set_run_font(pr.add_run(f"- {item}"), size=14)

    # 4. Nội dung chính
    body_paras = []
    blocks = data.get("blocks")
    if blocks:
        for blk in blocks:
            btype = blk.get("kind", "para")
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.15
            if btype == "heading":
                p.paragraph_format.first_line_indent = Mm(10)
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(6)
                set_run_font(p.add_run(blk["text"]), size=14, bold=True)
            elif btype == "sub":
                p.paragraph_format.first_line_indent = Mm(10)
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(6)
                if blk.get("lead"):
                    set_run_font(p.add_run(blk["lead"]), size=14, bold=True)
                set_run_font(p.add_run(blk["text"]), size=14)
            elif btype == "bullet":
                p.paragraph_format.left_indent = Mm(12)
                p.paragraph_format.first_line_indent = Mm(-4)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(6)
                if blk.get("lead"):
                    set_run_font(p.add_run(blk["lead"]), size=14, bold=True)
                set_run_font(p.add_run(blk["text"]), size=14)
            else:
                p.paragraph_format.first_line_indent = Mm(10)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(6)
                if blk.get("lead"):
                    set_run_font(p.add_run(blk["lead"]), size=14, bold=True)
                set_run_font(p.add_run(blk["text"]), size=14, italic=blk.get("italic", False))
            body_paras.append(p)
    else:
        for para in data.get("paragraphs", []):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.first_line_indent = Mm(10)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.15
            set_run_font(p.add_run(para), size=14)
            body_paras.append(p)

    if body_paras and data.get("ensure_end_marker", True):
        _append_end_marker(body_paras[-1])

    # 5. Bảng Nơi nhận & Chữ ký (khoảng ký 07-11 dòng đơn cho D-Office)
    ftr_tbl = doc.add_table(rows=1, cols=2)
    remove_table_borders(ftr_tbl)
    set_table_col_widths(ftr_tbl, [80.0, 80.0])
    fl, fr = ftr_tbl.rows[0].cells

    if raw_type == "BB":
        # Mẫu 1.9 Biên bản: THƯ KÝ (trái) | CHỦ TỌA (phải)
        pfl = fl.paragraphs[0]
        pfl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pfl.paragraph_format.space_before = Pt(12)
        pfl.paragraph_format.space_after = Pt(0)
        set_run_font(pfl.add_run(data.get("left_signer_role", "THƯ KÝ")), size=13, bold=True)
        p_lspace = fl.add_paragraph()
        p_lspace.paragraph_format.space_before = Pt(98)
        p_lname = fl.add_paragraph()
        p_lname.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_run_font(p_lname.add_run(data.get("left_signer_name", "")), size=13, bold=True)

        pfr1 = fr.paragraphs[0]
        pfr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pfr1.paragraph_format.space_before = Pt(12)
        pfr1.paragraph_format.space_after = Pt(0)
        set_run_font(pfr1.add_run(data.get("signer_role_top", "CHỦ TỌA")), size=13, bold=True)
        if data.get("signer_role_sub"):
            pfr2 = fr.add_paragraph()
            pfr2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pfr2.paragraph_format.space_after = Pt(0)
            set_run_font(pfr2.add_run(data["signer_role_sub"]), size=13, bold=True)
        p_rspace = fr.add_paragraph()
        p_rspace.paragraph_format.space_before = Pt(98)
        p_rname = fr.add_paragraph()
        p_rname.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_run_font(p_rname.add_run(data.get("signer_name", "")), size=13, bold=True)

        pnl = doc.add_paragraph()
        pnl.paragraph_format.space_before = Pt(12)
        pnl.paragraph_format.space_after = Pt(2)
        set_run_font(pnl.add_run("Nơi nhận:"), size=12, bold=True, italic=True)
        noi_nhan = data.get("noi_nhan", ["Thành phần tham dự;", "Lưu: VT, Hồ sơ."])
        for item in noi_nhan:
            pi = doc.add_paragraph()
            pi.paragraph_format.space_after = Pt(1)
            set_run_font(pi.add_run(f"- {item}"), size=11)
    else:
        pnl = fl.paragraphs[0]
        pnl.paragraph_format.space_before = Pt(12)
        pnl.paragraph_format.space_after = Pt(2)
        set_run_font(pnl.add_run("Nơi nhận:"), size=12, bold=True, italic=True)

        default_nn = ["Như trên;", "Ban GĐ Công ty (báo cáo);", f"Lưu: VT, {unit_code}."]
        noi_nhan = data.get("noi_nhan", default_nn)
        for item in noi_nhan:
            pi = fl.add_paragraph()
            pi.paragraph_format.space_after = Pt(1)
            set_run_font(pi.add_run(f"- {item}"), size=11)

        if data.get("drafter_code"):
            p_draft = fl.add_paragraph()
            p_draft.paragraph_format.space_before = Pt(4)
            set_run_font(p_draft.add_run(data["drafter_code"]), size=11)

        pfr1 = fr.paragraphs[0]
        pfr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pfr1.paragraph_format.space_before = Pt(12)
        pfr1.paragraph_format.space_after = Pt(0)
        set_run_font(pfr1.add_run(data.get("signer_role_top", "KT. GIÁM ĐỐC")), size=13, bold=True)

        if data.get("signer_role_sub"):
            pfr2 = fr.add_paragraph()
            pfr2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pfr2.paragraph_format.space_after = Pt(0)
            set_run_font(pfr2.add_run(data["signer_role_sub"]), size=13, bold=True)

        # Khoảng trống tối thiểu 07-11 dòng đơn (~98pt) để D-Office chèn chữ ký số và dấu đỏ
        p_space = fr.add_paragraph()
        p_space.paragraph_format.space_before = Pt(98)
        p_space.paragraph_format.space_after = Pt(0)
        p_space.paragraph_format.line_spacing = Pt(1)
        set_run_font(p_space.add_run(""), size=1)

        p_name = fr.add_paragraph()
        p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_run_font(p_name.add_run(data.get("signer_name", "")), size=13, bold=True)

    # 6. Chân trang địa chỉ cơ quan trang 1 (ô 13 - nếu có)
    if data.get("footer_address"):
        fp = sec.first_page_footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.paragraph_format.space_before = Pt(4)
        fp._p.get_or_add_pPr().append(
            parse_xml(
                f'<w:pBdr {nsdecls("w")}>'
                '<w:top w:val="single" w:sz="6" w:space="2" w:color="000000"/>'
                "</w:pBdr>"
            )
        )
        set_run_font(fp.add_run(data["footer_address"]), size=11)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))


def main() -> int:
    parser = argparse.ArgumentParser(description="Tạo văn bản .docx chuẩn QĐ 9779/QĐ-EVNCPC")
    parser.add_argument("--input", help="Đường dẫn file JSON nội dung")
    parser.add_argument("--output", required=True, help="Đường dẫn file .docx đầu ra")
    parser.add_argument("--demo", action="store_true", help="Tạo file Công văn mẫu để kiểm thử")
    args = parser.parse_args()

    if args.demo:
        data = {
            "type": "CV",
            "unit_code": "VTCNTT",
            "abstract": "V/v triển khai kế hoạch kiểm tra an toàn thông tin năm 2026",
            "kinh_gui": ["Các phòng chức năng Công ty;", "Các đơn vị trực thuộc Công ty."],
            "paragraphs": [
                "Căn cứ Quy định về công tác Văn phòng trong Tổng công ty Điện lực miền Trung ban hành kèm theo Quyết định số 9779/QĐ-EVNCPC ngày 31/12/2025.",
                "Phòng Viễn thông và Công nghệ thông tin đề nghị các đơn vị phối hợp thực hiện rà soát các nội dung theo quy định./.",
            ],
            "signer_role_top": "KT. GIÁM ĐỐC",
            "signer_role_sub": "PHÓ GIÁM ĐỐC",
            "signer_name": "Nguyễn Văn A",
        }
    else:
        data = json.loads(Path(args.input).read_text(encoding="utf-8"))

    build_document(data, Path(args.output))
    print(f"Đã tạo file chuẩn thể thức: {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
