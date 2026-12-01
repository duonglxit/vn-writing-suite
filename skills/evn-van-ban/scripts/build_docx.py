"""Tạo file .docx chuẩn thể thức NĐ 30/2020/NĐ-CP & QĐ 9779/QĐ-EVNCPC (PC Đắk Lắk)."""

import argparse
import json
from pathlib import Path
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt


def set_run_font(run, size=13, bold=False, italic=False):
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


def add_bottom_rule(paragraph, width_chars=18):
    """Thêm đường kẻ ngang ngắn căn giữa dưới đoạn."""
    p = paragraph._parent.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run("_" * width_chars)
    set_run_font(r, size=10, bold=True)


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

    doc_type = data.get("type", "CV").upper()  # CV, TTR, BC, TB, PA, QD
    unit_code = data.get("unit_code", "VTCNTT")

    # 1. Bảng Header 2 cột
    hdr_tbl = doc.add_table(rows=1, cols=2)
    remove_table_borders(hdr_tbl)
    hdr_tbl.autofit = False
    hdr_tbl.columns[0].width = Mm(75)
    hdr_tbl.columns[1].width = Mm(85)

    c_left, c_right = hdr_tbl.rows[0].cells

    p1 = c_left.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_after = Pt(0)
    set_run_font(p1.add_run(data.get("parent_org", "TỔNG CÔNG TY ĐIỆN LỰC MIỀN TRUNG")), size=12)

    p2 = c_left.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_after = Pt(0)
    set_run_font(p2.add_run(data.get("org", "CÔNG TY ĐIỆN LỰC ĐẮK LẮK")), size=12, bold=True)
    add_bottom_rule(p2, 18)

    p_so = c_left.add_paragraph()
    p_so.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_so.paragraph_format.space_after = Pt(6)
    so_text = data.get("number", f"Số:       /ĐLPC-{unit_code}" if doc_type == "CV" else f"Số:       /{doc_type}-ĐLPC")
    set_run_font(p_so.add_run(so_text), size=13)

    if doc_type == "CV":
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
    add_bottom_rule(pr2, 24)

    pr_date = c_right.add_paragraph()
    pr_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_date.paragraph_format.space_before = Pt(6)
    set_run_font(pr_date.add_run(data.get("date_line", "Đắk Lắk, ngày    tháng    năm 2026")), size=13, italic=True)

    # 2. Tên loại & Trích yếu (nếu là văn bản có tên loại)
    if doc_type != "CV" and data.get("title"):
        pt = doc.add_paragraph()
        pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pt.paragraph_format.space_before = Pt(12)
        pt.paragraph_format.space_after = Pt(2)
        set_run_font(pt.add_run(data["title"].upper()), size=14, bold=True)

        pa = doc.add_paragraph()
        pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pa.paragraph_format.space_after = Pt(0)
        set_run_font(pa.add_run(data.get("abstract", "Về việc ...")), size=13, bold=True)
        add_bottom_rule(pa, 22)

    # 3. Kính gửi (nếu có)
    recipients_to = data.get("kinh_gui", [])
    if recipients_to:
        pkg = doc.add_paragraph()
        pkg.alignment = WD_ALIGN_PARAGRAPH.CENTER if len(recipients_to) == 1 else WD_ALIGN_PARAGRAPH.LEFT
        pkg.paragraph_format.space_before = Pt(6)
        pkg.paragraph_format.space_after = Pt(6)
        if len(recipients_to) == 1:
            set_run_font(pkg.add_run(f"Kính gửi: {recipients_to[0]}"), size=14)
        else:
            set_run_font(pkg.add_run("Kính gửi:"), size=14)
            for r in recipients_to:
                pr = doc.add_paragraph()
                pr.paragraph_format.left_indent = Mm(25)
                pr.paragraph_format.space_after = Pt(3)
                set_run_font(pr.add_run(f"- {r}"), size=14)

    # 4. Nội dung chính (hỗ trợ cả 'blocks' có cấu trúc và 'paragraphs' đơn giản)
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
    else:
        for para in data.get("paragraphs", []):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.first_line_indent = Mm(10)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.15
            set_run_font(p.add_run(para), size=14)

    # 5. Bảng Nơi nhận & Chữ ký
    ftr_tbl = doc.add_table(rows=1, cols=2)
    remove_table_borders(ftr_tbl)
    ftr_tbl.autofit = False
    ftr_tbl.columns[0].width = Mm(80)
    ftr_tbl.columns[1].width = Mm(80)

    fl, fr = ftr_tbl.rows[0].cells
    pnl = fl.paragraphs[0]
    pnl.paragraph_format.space_before = Pt(12)
    pnl.paragraph_format.space_after = Pt(2)
    set_run_font(pnl.add_run("Nơi nhận:"), size=12, bold=True, italic=True)

    noi_nhan = data.get("noi_nhan", ["Như trên;", "Ban GĐ Công ty (báo cáo);", f"Lưu: VT, {unit_code}."])
    for item in noi_nhan:
        pi = fl.add_paragraph()
        pi.paragraph_format.space_after = Pt(1)
        set_run_font(pi.add_run(f"- {item}"), size=11)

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

    p_space = fr.add_paragraph()
    p_space.paragraph_format.space_before = Pt(36)
    p_name = fr.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p_name.add_run(data.get("signer_name", "")), size=13, bold=True)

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
