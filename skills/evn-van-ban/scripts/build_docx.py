"""Tạo file .docx chuẩn thể thức NĐ 30/2020/NĐ-CP & QĐ 9779/QĐ-EVNCPC (PC Đắk Lắk)."""

import argparse
import json
import re
from pathlib import Path
import docx
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt, RGBColor

try:
    from PIL import ImageFont
except ImportError:
    ImageFont = None

_SHAPE_SEQ = 1025
_FONT_CACHE: dict[tuple[float, bool], object] = {}

TYPE_CODE_MAP = {
    "CV": "CV",
    "QD": "QĐ",
    "QĐ": "QĐ",
    "TTR": "TTr",
    "DX": "DX",
    "BC": "BC",
    "TB": "TB",
    "PA": "PA",
    "KH": "KH",
    "HD": "HD",
    "BB": "BB",
    "GM": "GM",
    "GGT": "GGT",
    "NQ": "NQ",
    "GNV": "GNV",
    "PLL": "PLL",
}

KINH_GUI_TYPES = {"CV", "TTR", "BC", "DX", "PLL"}
INTERNAL_TYPES = {"DX", "GNV", "PLL"}
ROMAN_NUMERALS = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X"]


def set_run_font(run, size=14, bold=False, italic=False):
    """Áp dụng font Times New Roman chuẩn."""
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic


_RICH_LINK_RE = re.compile(r"\[([^\]]+)\]\((https?://[^\s)]+)\)|(https?://[^\s<>\]\[()]+)")


def _add_hyperlink(paragraph, url: str, text: str, size=14, bold=False, italic=False):
    """Chèn hyperlink native (<w:hyperlink>) màu xanh gạch chân chuẩn Times New Roman."""
    r_id = paragraph.part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    hyperlink.set(qn("w:history"), "1")

    run_el = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:eastAsia"), "Times New Roman")
    rPr.append(rFonts)

    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(round(size * 2))))
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(round(size * 2))))
    rPr.append(sz)
    rPr.append(szCs)

    if bold:
        rPr.append(OxmlElement("w:b"))
    if italic:
        rPr.append(OxmlElement("w:i"))

    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)

    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)

    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text

    run_el.append(rPr)
    run_el.append(t)
    hyperlink.append(run_el)
    paragraph._p.append(hyperlink)


def _add_rich_text(paragraph, text: str, size=14, bold=False, italic=False):
    """Thêm văn bản có hỗ trợ link Markdown [nhãn](url) và URL trần https://..."""
    pos = 0
    for m in _RICH_LINK_RE.finditer(text):
        if m.start() > pos:
            set_run_font(paragraph.add_run(text[pos : m.start()]), size=size, bold=bold, italic=italic)
        if m.group(1) and m.group(2):
            _add_hyperlink(paragraph, m.group(2), m.group(1), size=size, bold=bold, italic=italic)
            pos = m.end()
        else:
            raw_url = m.group(3)
            stripped = raw_url.rstrip(".,;:!?")
            trail = raw_url[len(stripped) :]
            _add_hyperlink(paragraph, stripped, stripped, size=size, bold=bold, italic=italic)
            if trail:
                set_run_font(paragraph.add_run(trail), size=size, bold=bold, italic=italic)
            pos = m.end()
    if pos < len(text):
        set_run_font(paragraph.add_run(text[pos:]), size=size, bold=bold, italic=italic)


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


def add_page_number_header(section, restart_at_one: bool = False):
    """Đánh số trang canh giữa lề trên, cỡ 13 TNR, ẩn trang đầu của section."""
    section.different_first_page_header_footer = True
    header = section.header
    first_hdr = section.first_page_header
    header.is_linked_to_previous = False
    first_hdr.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    section.first_page_footer.is_linked_to_previous = False

    if restart_at_one:
        sectPr = section._sectPr
        for old in sectPr.findall(qn("w:pgNumType")):
            sectPr.remove(old)
        sectPr.append(parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="1"/>'))

    p = header.paragraphs[0]
    p.text = ""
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


def measure_text_mm(text: str, size_pt: float = 12, bold: bool = False) -> float:
    """Đo bề rộng thực tế của chuỗi ký tự Times New Roman (mm), có fallback nếu thiếu Pillow."""
    if not text:
        return 0.0
    if ImageFont is not None:
        key = (float(size_pt), bool(bold))
        font = _FONT_CACHE.get(key)
        if font is None:
            font_file = Path(r"C:\Windows\Fonts\timesbd.ttf" if bold else r"C:\Windows\Fonts\times.ttf")
            if font_file.exists():
                font = ImageFont.truetype(str(font_file), int(round(size_pt * 10)))
                _FONT_CACHE[key] = font
        if font is not None:
            w_pt = font.getlength(text) / 10.0
            return w_pt * 25.4 / 72.0
    factor = 0.215 if bold else 0.198
    return len(text) * size_pt * factor


def set_header_table_layout(table, widths_mm: list[float], tbl_ind_mm: float = 0.0):
    """Cố định bề rộng, xóa padding dư và thụt lề đối xứng cho bảng tiêu đề."""
    table.autofit = False
    tblPr = table._tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    if abs(tbl_ind_mm) > 0.05:
        ind_dxa = int(round(tbl_ind_mm * 56.6929))
        tblPr.append(parse_xml(f'<w:tblInd {nsdecls("w")} w:w="{ind_dxa}" w:type="dxa"/>'))
    tblPr.append(
        parse_xml(
            f'<w:tblCellMar {nsdecls("w")}>'
            '<w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>'
            '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>'
            "</w:tblCellMar>"
        )
    )
    for row in table.rows:
        for idx, w in enumerate(widths_mm):
            table.columns[idx].width = Mm(w)
            row.cells[idx].width = Mm(w)


def add_vml_rule(paragraph, rule_width_mm: float, top_pt: float, stroke_pt: float = 0.75):
    """Vẽ đường kẻ ngang VML neo sát dưới đoạn chữ, căn giữa cột và khóa cứng độ dài."""
    global _SHAPE_SEQ
    _SHAPE_SEQ += 1
    width_pt = round(rule_width_mm * 72.0 / 25.4, 2)
    run = paragraph.add_run()
    pict = parse_xml(
        f'<w:pict {nsdecls("w")} xmlns:v="urn:schemas-microsoft-com:vml">'
        f'<v:line id="_x0000_s{_SHAPE_SEQ}" '
        f'style="position:absolute;left:0;text-align:left;margin-left:0;'
        f'margin-top:{top_pt:.2f}pt;width:{width_pt}pt;height:0;z-index:251658240;'
        f'mso-position-horizontal:center;mso-position-horizontal-relative:margin;'
        f'mso-position-vertical:absolute;mso-position-vertical-relative:line" '
        f'from="0,0" to="{width_pt}pt,0" strokecolor="#000000" strokeweight="{stroke_pt}pt"/>'
        f"</w:pict>"
    )
    run._r.append(pict)


def add_bottom_rule(container, container_width_mm: float, rule_width_mm: float, space_after_pt: float = 6):
    """Thêm đường kẻ ngang nét liền căn giữa (dùng khi tiêu đề/trích yếu xuống nhiều dòng)."""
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


def _add_grid_table(doc, table_data: dict, usable_w: float, default_font_size: int = 12, dense: bool = False):
    """Tạo bảng dữ liệu chuẩn ĐLPC (Table Grid, lặp header khi sang trang, không cắt ngang hàng)."""
    headers = table_data.get("headers", [])
    rows = table_data.get("rows", [])
    if not headers and not rows:
        return
    is_dense = bool(table_data.get("dense", dense))
    num_cols = len(headers) if headers else len(rows[0])
    total_rows = (1 if headers else 0) + len(rows)
    tbl = doc.add_table(rows=total_rows, cols=num_cols)
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    raw_widths = table_data.get("col_widths_mm")
    if raw_widths and len(raw_widths) == num_cols:
        widths = [float(w) for w in raw_widths]
    else:
        widths = [round(usable_w / num_cols, 1) for _ in range(num_cols)]
    set_table_col_widths(tbl, widths)

    cell_pad_tb = "25" if is_dense else "50"
    tblPr = tbl._tbl.tblPr
    tblPr.append(
        parse_xml(
            f'<w:tblCellMar {nsdecls("w")}>'
            f'<w:top w:w="{cell_pad_tb}" w:type="dxa"/><w:left w:w="80" w:type="dxa"/>'
            f'<w:bottom w:w="{cell_pad_tb}" w:type="dxa"/><w:right w:w="80" w:type="dxa"/>'
            "</w:tblCellMar>"
        )
    )

    fsize = int(table_data.get("font_size", default_font_size))
    r_idx = 0
    if headers:
        hdr_row = tbl.rows[0]
        hdr_trPr = hdr_row._tr.get_or_add_trPr()
        hdr_trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
        hdr_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for c_idx, val in enumerate(headers):
            cell = hdr_row.cells[c_idx]
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0 if is_dense else 2)
            p.paragraph_format.space_after = Pt(0 if is_dense else 2)
            set_run_font(p.add_run(str(val)), size=fsize, bold=True)
        r_idx = 1

    for row_vals in rows:
        row = tbl.rows[r_idx]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for c_idx in range(num_cols):
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            cell = row.cells[c_idx]
            p = cell.paragraphs[0]
            # Canh giữa các cột ngắn (STT, năm, số hiệu cột đầu), các cột văn bản canh trái
            is_short_first = c_idx == 0 and len(str(val)) <= 6
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if is_short_first else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0 if is_dense else 2)
            p.paragraph_format.space_after = Pt(0 if is_dense else 2)
            p.paragraph_format.line_spacing = 1.0 if is_dense else 1.1
            set_run_font(p.add_run(str(val)), size=fsize)
        r_idx += 1

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    sp.paragraph_format.line_spacing = Pt(2)
    set_run_font(sp.add_run(""), size=2)


def _add_kinh_gui(doc, recipients_to: list[str], usable_w: float):
    """Trình bày mục 'Kính gửi:' chuẩn QĐ 9779 (1 nơi canh giữa; >=2 nơi thụt cân đối, '-' thẳng dưới ':')."""
    if not recipients_to:
        return
    pkg = doc.add_paragraph()
    pkg.paragraph_format.space_before = Pt(6)
    if len(recipients_to) == 1:
        pkg.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pkg.paragraph_format.space_after = Pt(6)
        set_run_font(pkg.add_run(f"Kính gửi: {recipients_to[0]}"), size=14)
        return

    formatted = _format_list_punctuation(recipients_to)
    kg_word_mm = measure_text_mm("Kính gửi", 14, False)
    colon_offset_mm = kg_word_mm + 0.4
    dash_adv_mm = measure_text_mm("- ", 14, False)
    max_item_w = max(measure_text_mm(f"- {item}", 14, False) for item in formatted)

    # Đặt "Kính gửi:" cân đối vùng giữa trái-phải (~30mm theo Mẫu 1.5 QĐ 9779), co nhẹ nếu tên đơn vị quá dài
    kg_indent_mm = 30.0
    if kg_indent_mm + colon_offset_mm + max_item_w > usable_w - 2.0:
        kg_indent_mm = max(12.0, usable_w - 2.0 - colon_offset_mm - max_item_w)

    dash_x_mm = kg_indent_mm + colon_offset_mm
    text_indent_mm = dash_x_mm + dash_adv_mm

    pkg.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pkg.paragraph_format.left_indent = Mm(round(kg_indent_mm, 1))
    pkg.paragraph_format.space_after = Pt(3)
    set_run_font(pkg.add_run("Kính gửi:"), size=14)

    for idx, item in enumerate(formatted):
        pr = doc.add_paragraph()
        pr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pr.paragraph_format.left_indent = Mm(round(text_indent_mm, 1))
        pr.paragraph_format.first_line_indent = Mm(-round(dash_adv_mm, 1))
        pr.paragraph_format.space_before = Pt(0)
        pr.paragraph_format.space_after = Pt(6 if idx == len(formatted) - 1 else 3)
        set_run_font(pr.add_run(f"- {item}"), size=14)


def _add_blocks_or_paragraphs(doc, data: dict, body_line_spacing: float, usable_w: float) -> list:
    """Dựng khối nội dung chính (heading, sub, bullet, para, table)."""
    body_paras = []
    blocks = data.get("blocks")
    if blocks:
        for blk in blocks:
            btype = blk.get("kind", "para")
            if btype == "table":
                _add_grid_table(doc, blk, usable_w)
                continue
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = body_line_spacing
            if btype == "heading":
                p.paragraph_format.first_line_indent = Mm(10)
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(6)
                set_run_font(p.add_run(blk["text"]), size=14, bold=True)
            elif btype == "sub":
                p.paragraph_format.first_line_indent = Mm(10)
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(6)
                if blk.get("lead"):
                    set_run_font(p.add_run(blk["lead"]), size=14, bold=True)
                    _add_rich_text(p, blk["text"], size=14)
                else:
                    set_run_font(p.add_run(blk["text"]), size=14, bold=blk.get("bold", True))
            elif btype == "bullet":
                bullet_style = data.get("bullet_style", "dlpc")
                if bullet_style == "hanging":
                    p.paragraph_format.left_indent = Mm(12)
                    p.paragraph_format.first_line_indent = Mm(-4)
                else:
                    p.paragraph_format.left_indent = Mm(0)
                    p.paragraph_format.first_line_indent = Mm(12.7)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(6)
                txt_val = blk["text"]
                if blk.get("lead"):
                    set_run_font(p.add_run(blk["lead"]), size=14, bold=True)
                    _add_rich_text(p, txt_val, size=14)
                else:
                    if not txt_val.lstrip().startswith(("-", "•", "+")):
                        txt_val = f"- {txt_val}"
                    _add_rich_text(p, txt_val, size=14)
            else:
                p.paragraph_format.first_line_indent = Mm(10)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(6)
                if blk.get("lead"):
                    set_run_font(p.add_run(blk["lead"]), size=14, bold=True)
                _add_rich_text(p, blk["text"], size=14, italic=blk.get("italic", False))
            body_paras.append(p)
    else:
        for para in data.get("paragraphs", []):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.first_line_indent = Mm(10)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = body_line_spacing
            _add_rich_text(p, para, size=14)
            body_paras.append(p)
    return body_paras


def _add_meeting_content(doc, raw_type: str, data: dict, org_text: str, body_line_spacing: float) -> list:
    """Sinh nội dung Mời họp ưu tiên mẫu Thông báo mời họp ĐLPC (TB) hoặc Giấy mời Mẫu 1.7 (GM)."""
    info = data.get("meeting_info", {})
    paras = []

    def add_line(lead: str, text: str = "", indent_mm: float = 12.7, hang_mm: float = 0.0):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = body_line_spacing
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(6)
        if hang_mm:
            p.paragraph_format.left_indent = Mm(indent_mm)
            p.paragraph_format.first_line_indent = Mm(-hang_mm)
        else:
            p.paragraph_format.first_line_indent = Mm(indent_mm)
        if lead:
            set_run_font(p.add_run(lead), size=14, bold=(raw_type == "TB" and lead[0].isdigit()))
        if text:
            set_run_font(p.add_run(text), size=14)
        paras.append(p)

    if raw_type == "GM":
        inviter = info.get("org_invite", org_text)
        invited = info.get("invited", "")
        if isinstance(invited, list):
            invited = "; ".join(invited)
        add_line("", f"{inviter} trân trọng kính mời: {invited}")
        if info.get("topic"):
            add_line("", f"Tới dự {info['topic']}")
        if info.get("chair"):
            add_line("", f"Chủ trì: {info['chair']}")
        if info.get("time"):
            add_line("", f"Thời gian: {info['time']}")
        locs = info.get("locations") or ([info["location"]] if info.get("location") else [])
        for idx, loc in enumerate(locs):
            prefix = "Địa điểm: " if idx == 0 else "- "
            add_line("", f"{prefix}{loc}")
        if info.get("notes"):
            add_line("", info["notes"])
    else:
        lead_intro = info.get("lead_text", "ĐLPC kính mời các đơn vị tham dự họp như sau:")
        add_line("", lead_intro)
        sec_num = 1
        if info.get("topic"):
            add_line(f"{sec_num}. Nội dung: ", info["topic"])
            sec_num += 1
        if info.get("chair"):
            add_line(f"{sec_num}. Chủ trì: ", info["chair"])
            sec_num += 1
        if info.get("time"):
            add_line(f"{sec_num}. Thời gian: ", info["time"])
            sec_num += 1
        if info.get("mode"):
            add_line(f"{sec_num}. Hình thức: ", info["mode"])
            sec_num += 1
        locs = info.get("locations") or ([info["location"]] if info.get("location") else [])
        if len(locs) == 1:
            add_line(f"{sec_num}. Địa điểm: ", locs[0])
            sec_num += 1
        elif len(locs) > 1:
            add_line(f"{sec_num}. Địa điểm:", "")
            for loc in locs:
                add_line("", loc if loc.startswith("-") else f"- {loc}", indent_mm=16.0, hang_mm=3.5)
            sec_num += 1
        parts = info.get("participants", [])
        if isinstance(parts, str):
            parts = [parts]
        if len(parts) == 1:
            add_line(f"{sec_num}. Thành phần: ", parts[0])
            sec_num += 1
        elif len(parts) > 1:
            add_line(f"{sec_num}. Thành phần:", "")
            for pt_item in parts:
                add_line("", pt_item if pt_item.startswith("-") else f"- {pt_item}", indent_mm=16.0, hang_mm=3.5)
            sec_num += 1
        preps = info.get("preparations", [])
        if preps:
            add_line(f"{sec_num}. Công tác chuẩn bị:", "")
            for pr_item in preps:
                add_line("", pr_item if pr_item.startswith("-") else f"- {pr_item}", indent_mm=16.0, hang_mm=3.5)
    return paras


def _add_noi_nhan_list(container, noi_nhan: list[str], drafter_code: str | None = None, is_cell: bool = True):
    """Ghi khối 'Nơi nhận:' và danh sách nơi nhận (cỡ 12 nghiêng đậm / 11 đứng, giãn dòng Single)."""
    pnl = container.paragraphs[0] if is_cell else container.add_paragraph()
    pnl.paragraph_format.space_before = Pt(12)
    pnl.paragraph_format.space_after = Pt(1)
    pnl.paragraph_format.line_spacing = 1.0
    set_run_font(pnl.add_run("Nơi nhận:"), size=12, bold=True, italic=True)
    for item in noi_nhan:
        pi = container.add_paragraph()
        pi.paragraph_format.space_before = Pt(0)
        pi.paragraph_format.space_after = Pt(0)
        pi.paragraph_format.line_spacing = 1.0
        clean = item.lstrip("- ").strip()
        set_run_font(pi.add_run(f"- {clean}"), size=11)
    if drafter_code:
        pd = container.add_paragraph()
        pd.paragraph_format.space_before = Pt(4)
        pd.paragraph_format.space_after = Pt(0)
        pd.paragraph_format.line_spacing = 1.0
        set_run_font(pd.add_run(drafter_code), size=11)


def _add_signature_cell(cell, role_top: str, role_sub: str | None, signer_name: str, gap_pt: float = 98):
    """Dựng 1 cột chữ ký chuẩn D-Office với khoảng trống ký số 07–11 dòng đơn (cỡ 14pt đồng bộ nội dung)."""
    p1 = cell.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(12)
    p1.paragraph_format.space_after = Pt(0)
    set_run_font(p1.add_run(role_top), size=14, bold=True)

    if role_sub:
        p2 = cell.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_after = Pt(0)
        set_run_font(p2.add_run(role_sub), size=14, bold=True)

    p_space = cell.add_paragraph()
    p_space.paragraph_format.space_before = Pt(gap_pt)
    p_space.paragraph_format.space_after = Pt(0)
    p_space.paragraph_format.line_spacing = Pt(1)
    set_run_font(p_space.add_run(""), size=1)

    p_name = cell.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(p_name.add_run(signer_name), size=14, bold=True)


def _add_appendix(doc, idx: int, total: int, app_data: dict, default_org: str, year_str: str, compact: bool):
    """Ghép thêm Phụ lục vào cùng tệp .docx (đánh số trang riêng từ 1, ẩn trang đầu theo QĐ 9779)."""
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    left_margin_mm = 30.0
    right_margin_mm = 15.0 if compact else 20.0
    orientation = str(app_data.get("orientation", "portrait")).strip().lower()
    if orientation == "landscape":
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width = Mm(297)
        sec.page_height = Mm(210)
        usable_w = 297.0 - left_margin_mm - right_margin_mm
    else:
        sec.page_width = Mm(210)
        sec.page_height = Mm(297)
        usable_w = 210.0 - left_margin_mm - right_margin_mm
    sec.left_margin = Mm(left_margin_mm)
    sec.right_margin = Mm(right_margin_mm)
    sec.top_margin = Mm(20)
    sec.bottom_margin = Mm(20)
    add_page_number_header(sec, restart_at_one=True)

    title_size = int(app_data.get("title_size", 13))
    default_label = "Phụ lục" if total == 1 else f"Phụ lục {ROMAN_NUMERALS[idx] if idx < len(ROMAN_NUMERALS) else idx + 1}"
    label = app_data.get("label", default_label)
    p_lbl = doc.add_paragraph()
    p_lbl.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_lbl.paragraph_format.space_before = Pt(0)
    p_lbl.paragraph_format.space_after = Pt(0)
    p_lbl.paragraph_format.line_spacing = 1.05
    set_run_font(p_lbl.add_run(label), size=title_size, bold=True)

    if app_data.get("title"):
        p_t = doc.add_paragraph()
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t.paragraph_format.space_before = Pt(0)
        p_t.paragraph_format.space_after = Pt(0)
        p_t.paragraph_format.line_spacing = 1.05
        set_run_font(p_t.add_run(app_data["title"].upper()), size=title_size, bold=True)

    ref_default = f"(Kèm theo văn bản số: ..... ngày .... tháng .... năm {year_str} của {default_org})"
    ref_text = app_data.get("reference", ref_default)
    if ref_text:
        p_ref = doc.add_paragraph()
        p_ref.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ref.paragraph_format.space_after = Pt(10)
        set_run_font(p_ref.add_run(ref_text), size=13, italic=True)
        if app_data.get("underline", True):
            ref_w = min(usable_w * 0.45, max(35.0, measure_text_mm(ref_text, 13, False) * 0.42))
            add_vml_rule(p_ref, round(ref_w, 1), top_pt=16.5)

    _add_blocks_or_paragraphs(doc, app_data, 1.05 if compact else 1.15, usable_w)
    if app_data.get("table"):
        _add_grid_table(doc, app_data["table"], usable_w, dense=bool(app_data.get("dense", False)))


def build_document(data: dict, output_path: Path):
    """Sinh file .docx từ dữ liệu JSON."""
    doc = docx.Document()
    compact = bool(data.get("compact", False))
    left_margin_mm = 30.0
    right_margin_mm = 15.0 if compact else 20.0
    usable_w = 210.0 - left_margin_mm - right_margin_mm
    body_line_spacing = 1.05 if compact else 1.15

    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    sec.left_margin = Mm(left_margin_mm)
    sec.right_margin = Mm(right_margin_mm)
    sec.top_margin = Mm(20)
    sec.bottom_margin = Mm(20)
    add_page_number_header(sec)

    raw_type = data.get("type", "CV").strip().upper()
    doc_code = TYPE_CODE_MAP.get(raw_type, raw_type)
    unit_code = data.get("unit_code", "VTCNTT").strip()
    is_internal = bool(data.get("internal_level", raw_type in INTERNAL_TYPES))

    default_parent = "CÔNG TY ĐIỆN LỰC ĐẮK LẮK" if is_internal else "TỔNG CÔNG TY ĐIỆN LỰC MIỀN TRUNG"
    default_org = f"PHÒNG {unit_code}" if is_internal else "CÔNG TY ĐIỆN LỰC ĐẮK LẮK"
    parent_org = data.get("parent_org", default_parent)
    if parent_org == "TỔNG CÔNG TY ĐIỆN LỰC MIỀN TRUNG" and not is_internal:
        parent_org = "TỔNG CÔNG TY\nĐIỆN LỰC MIỀN TRUNG"
    org_text = data.get("org", default_org)

    if raw_type == "CV":
        default_num = f"Số:       /ĐLPC-{unit_code}"
    elif is_internal:
        default_num = "Số:       "
    else:
        default_num = f"Số:       /{doc_code}-ĐLPC"
    raw_num_text = data.get("number", default_num)
    num_text = raw_num_text
    quoc_hieu = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"
    tieu_ngu = "Độc lập - Tự do - Hạnh phúc"
    raw_date_text = data.get("date_line", "Đắk Lắk, ngày    tháng    năm 2026")
    date_text = raw_date_text
    if data.get("d_office"):
        num_text = "Số:"
        locality = raw_date_text.split(",")[0].strip() if "," in raw_date_text else "Đắk Lắk"
        date_text = f"{locality}, ngày"

    # Tự động tính bề rộng bảng Header vừa khít nội dung chữ, chỉ nới bảng khi chữ vượt vùng in
    parent_need = max((measure_text_mm(ln, 12, False) for ln in parent_org.splitlines() if ln.strip()), default=0.0)
    left_need = max(
        parent_need,
        measure_text_mm(org_text, 12, True),
        measure_text_mm(raw_num_text, 13, False),
    ) + 3.0
    right_need = max(
        measure_text_mm(quoc_hieu, 12, True),
        measure_text_mm(tieu_ngu, 13, True),
        measure_text_mm(raw_date_text, 13, True),
    ) + 3.0
    if left_need + right_need <= usable_w:
        extra = usable_w - (left_need + right_need)
        left_w = round(left_need + extra * 0.45, 1)
        right_w = round(usable_w - left_w, 1)
        tbl_ind_mm = 0.0
    else:
        left_w = round(left_need, 1)
        right_w = round(right_need, 1)
        overflow = (left_w + right_w) - usable_w
        tbl_ind_mm = max(-10.0, -round(overflow / 2.0, 2))

    # 1. Bảng Header 2 cột (tách hàng Số/Ngày tháng ngang hàng tuyệt đối)
    hdr_rows = 3 if raw_type == "CV" else 2
    hdr_tbl = doc.add_table(rows=hdr_rows, cols=2)
    remove_table_borders(hdr_tbl)
    set_header_table_layout(hdr_tbl, [left_w, right_w], tbl_ind_mm=tbl_ind_mm)
    c_left, c_right = hdr_tbl.rows[0].cells

    p1 = c_left.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_after = Pt(0)
    set_run_font(p1.add_run(parent_org), size=12)

    p2 = c_left.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_after = Pt(4)
    set_run_font(p2.add_run(org_text), size=12, bold=True)
    org_rule_mm = round(min(36.0, max(20.0, measure_text_mm(org_text, 12, True) * 0.43)), 1)
    add_vml_rule(p2, org_rule_mm, top_pt=14.5)

    pr1 = c_right.paragraphs[0]
    pr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr1.paragraph_format.space_after = Pt(0)
    set_run_font(pr1.add_run(quoc_hieu), size=12, bold=True)

    pr2 = c_right.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr2.paragraph_format.space_after = Pt(4)
    set_run_font(pr2.add_run(tieu_ngu), size=13, bold=True)
    tn_rule_mm = round(measure_text_mm(tieu_ngu, 13, True) - 0.5, 1)
    add_vml_rule(pr2, tn_rule_mm, top_pt=16.0)

    c_so, c_date = hdr_tbl.rows[1].cells
    p_so = c_so.paragraphs[0]
    if data.get("d_office"):
        p_so.alignment = WD_ALIGN_PARAGRAPH.LEFT
        so_ind = max(0.0, (left_w - measure_text_mm(raw_num_text, 13, False)) / 2.0)
        p_so.paragraph_format.left_indent = Mm(round(so_ind, 1))
    else:
        p_so.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_so.paragraph_format.space_before = Pt(3)
    p_so.paragraph_format.space_after = Pt(3)
    set_run_font(p_so.add_run(num_text), size=13)

    pr_date = c_date.paragraphs[0]
    if data.get("d_office"):
        pr_date.alignment = WD_ALIGN_PARAGRAPH.LEFT
        date_ind = max(0.0, (right_w - measure_text_mm(raw_date_text, 13, False)) / 2.0)
        pr_date.paragraph_format.left_indent = Mm(round(date_ind, 1))
    else:
        pr_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_date.paragraph_format.space_before = Pt(3)
    pr_date.paragraph_format.space_after = Pt(3)
    set_run_font(pr_date.add_run(date_text), size=13, italic=True)

    if raw_type == "CV":
        p_vv = hdr_tbl.rows[2].cells[0].paragraphs[0]
        p_vv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_vv.paragraph_format.space_before = Pt(2)
        p_vv.paragraph_format.space_after = Pt(4)
        set_run_font(p_vv.add_run(data.get("abstract", "V/v ...")), size=12)

    # 2. Tên loại & Trích yếu (văn bản có tên loại)
    default_titles = {
        "DX": "GIẤY ĐỀ XUẤT",
        "TTR": "TỜ TRÌNH",
        "BC": "BÁO CÁO",
        "TB": "THÔNG BÁO MỜI HỌP" if data.get("meeting_info") else "THÔNG BÁO",
        "GM": "GIẤY MỜI",
        "GNV": "PHIẾU GIAO NHIỆM VỤ",
        "PLL": "PHIẾU LIÊN LẠC",
        "BB": "BIÊN BẢN",
        "QD": "QUYẾT ĐỊNH",
        "QĐ": "QUYẾT ĐỊNH",
        "NQ": "NGHỊ QUYẾT",
        "PA": "PHƯƠNG ÁN",
    }
    title_text = data.get("title") or (default_titles.get(raw_type, "") if raw_type != "CV" else "")
    if raw_type != "CV" and title_text:
        pt = doc.add_paragraph()
        pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pt.paragraph_format.space_before = Pt(12)
        pt.paragraph_format.space_after = Pt(2)
        set_run_font(pt.add_run(title_text.upper()), size=14, bold=True)

        abstract_text = data.get("abstract", "")
        if abstract_text:
            pa = doc.add_paragraph()
            pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
            abs_w_mm = measure_text_mm(abstract_text, 14, True)
            if raw_type == "BB":
                pa.paragraph_format.space_after = Pt(6)
                set_run_font(pa.add_run(abstract_text), size=14, bold=True)
            elif abs_w_mm <= usable_w:
                pa.paragraph_format.space_after = Pt(8)
                set_run_font(pa.add_run(abstract_text), size=14, bold=True)
                add_vml_rule(pa, round(max(30.0, abs_w_mm * 0.42), 1), top_pt=17.5)
            else:
                pa.paragraph_format.space_after = Pt(2)
                set_run_font(pa.add_run(abstract_text), size=14, bold=True)
                add_bottom_rule(doc, usable_w, 55.0, space_after_pt=6)
        elif raw_type != "BB":
            add_bottom_rule(doc, usable_w, 35.0, space_after_pt=6)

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
            p_cc.paragraph_format.line_spacing = body_line_spacing
            set_run_font(p_cc.add_run(cc), size=14, italic=True)

        enact = data.get("enact_verb", "QUYẾT NGHỊ:" if raw_type == "NQ" else "QUYẾT ĐỊNH:")
        p_ev = doc.add_paragraph()
        p_ev.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ev.paragraph_format.space_before = Pt(6)
        p_ev.paragraph_format.space_after = Pt(6)
        set_run_font(p_ev.add_run(enact.upper()), size=14, bold=True)

    # 3. Kính gửi (chỉ áp dụng cho Công văn, Tờ trình/Giấy đề xuất, Báo cáo, Phiếu liên lạc)
    recipients_to = [r.strip() for r in data.get("kinh_gui", []) if r.strip()]
    if recipients_to and raw_type in KINH_GUI_TYPES:
        _add_kinh_gui(doc, recipients_to, usable_w)

    # 4. Nội dung chính (Hỗ trợ Mời họp, Giao nhiệm vụ có bảng và nội dung chuẩn)
    body_paras = []
    if raw_type in {"TB", "GM"} and data.get("meeting_info"):
        body_paras.extend(_add_meeting_content(doc, raw_type, data, org_text, body_line_spacing))
    body_paras.extend(_add_blocks_or_paragraphs(doc, data, body_line_spacing, usable_w))
    if data.get("assignments"):
        _add_grid_table(doc, data["assignments"], usable_w)

    if body_paras and data.get("ensure_end_marker", True):
        _append_end_marker(body_paras[-1])

    # 5. Bảng Nơi nhận, Chữ ký & Ý kiến phê duyệt D-Office
    default_nn = (
        ["Như mục 5;", f"Lưu: VT, {unit_code}."]
        if raw_type == "TB" and data.get("meeting_info")
        else (
            ["Thành phần tham dự;", "Lưu: VT, Hồ sơ."]
            if raw_type == "BB"
            else (
                [f"Lưu: {unit_code}."]
                if is_internal
                else ["Như trên;", "Ban GĐ Công ty (báo cáo);", f"Lưu: VT, {unit_code}."]
            )
        )
    )
    noi_nhan = data.get("noi_nhan", default_nn)
    co_signers = data.get("co_signers", [])
    approval_blocks = data.get("approval_blocks", [])

    if raw_type == "BB":
        ftr_tbl = doc.add_table(rows=1, cols=2)
        remove_table_borders(ftr_tbl)
        set_table_col_widths(ftr_tbl, [usable_w / 2.0, usable_w / 2.0])
        ftr_tbl.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        fl, fr = ftr_tbl.rows[0].cells
        _add_signature_cell(fl, data.get("left_signer_role", "THƯ KÝ"), None, data.get("left_signer_name", ""))
        _add_signature_cell(
            fr,
            data.get("signer_role_top", "CHỦ TỌA"),
            data.get("signer_role_sub"),
            data.get("signer_name", ""),
        )
        _add_noi_nhan_list(doc, noi_nhan, is_cell=False)
    elif co_signers:
        cs_tbl = doc.add_table(rows=1, cols=len(co_signers))
        remove_table_borders(cs_tbl)
        col_w = round(usable_w / len(co_signers), 1)
        set_table_col_widths(cs_tbl, [col_w] * len(co_signers))
        for idx, cs in enumerate(co_signers):
            _add_signature_cell(
                cs_tbl.rows[0].cells[idx],
                cs.get("role", ""),
                cs.get("role_sub"),
                cs.get("name", ""),
            )
    else:
        ftr_tbl = doc.add_table(rows=1, cols=2)
        remove_table_borders(ftr_tbl)
        set_table_col_widths(ftr_tbl, [usable_w / 2.0, usable_w / 2.0])
        ftr_tbl.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        fl, fr = ftr_tbl.rows[0].cells
        _add_noi_nhan_list(fl, noi_nhan, data.get("drafter_code"), is_cell=True)
        default_role = f"TRƯỞNG PHÒNG {unit_code}" if is_internal else "KT. GIÁM ĐỐC"
        _add_signature_cell(
            fr,
            data.get("signer_role_top", default_role),
            data.get("signer_role_sub"),
            data.get("signer_name", ""),
        )

    approval_layout = data.get("approval_layout", "auto").strip().lower()
    if approval_layout == "auto" and len(approval_blocks) >= 2:
        # Khác cấp (vd: Phó Giám đốc và Giám đốc) -> xếp dọc; cùng cấp -> xếp ngang
        labels_norm = [ab.get("label", "").lower() for ab in approval_blocks]
        has_pgd = any("phó giám đốc" in lb for lb in labels_norm)
        has_gd = any("giám đốc" in lb and "phó giám đốc" not in lb for lb in labels_norm)
        approval_layout = "vertical" if (has_pgd and has_gd) else "horizontal"

    if approval_layout == "horizontal" and len(approval_blocks) >= 2:
        p_ab_sp = doc.add_paragraph()
        p_ab_sp.paragraph_format.space_before = Pt(8)
        p_ab_sp.paragraph_format.space_after = Pt(0)
        ab_tbl = doc.add_table(rows=1, cols=len(approval_blocks))
        remove_table_borders(ab_tbl)
        ab_col_w = round(usable_w / len(approval_blocks), 1)
        set_table_col_widths(ab_tbl, [ab_col_w] * len(approval_blocks))
        ab_tbl.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for idx, ab in enumerate(approval_blocks):
            _add_signature_cell(
                ab_tbl.rows[0].cells[idx],
                ab.get("label", "Ý KIẾN PHÊ DUYỆT CỦA GIÁM ĐỐC").upper(),
                None,
                ab.get("name", ""),
            )
    else:
        for ab in approval_blocks:
            p_lbl = doc.add_paragraph()
            p_lbl.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_lbl.paragraph_format.space_before = Pt(14)
            p_lbl.paragraph_format.space_after = Pt(0)
            p_lbl.paragraph_format.keep_with_next = True
            set_run_font(p_lbl.add_run(ab.get("label", "Ý kiến phê duyệt của Giám đốc")), size=13, bold=True)
            if ab.get("name"):
                p_sp = doc.add_paragraph()
                p_sp.paragraph_format.space_before = Pt(85)
                p_sp.paragraph_format.space_after = Pt(0)
                p_sp.paragraph_format.line_spacing = Pt(1)
                p_sp.paragraph_format.keep_with_next = True
                set_run_font(p_sp.add_run(""), size=1)
                p_nm = doc.add_paragraph()
                p_nm.alignment = WD_ALIGN_PARAGRAPH.CENTER
                set_run_font(p_nm.add_run(ab["name"]), size=13, bold=True)

    if co_signers:
        _add_noi_nhan_list(doc, noi_nhan, data.get("drafter_code"), is_cell=False)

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

    # 7. Phụ lục ghép chung tệp trình ký (đánh số trang riêng theo từng Phụ lục)
    appendices = data.get("appendices", [])
    year_str = str(data.get("year", "2026"))
    for part in raw_date_text.split():
        if part.isdigit() and len(part) == 4:
            year_str = part
    app_org = data.get("appendix_org", "Công ty Điện lực Đắk Lắk")
    for idx, app_data in enumerate(appendices):
        _add_appendix(doc, idx, len(appendices), app_data, app_org, year_str, compact)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))


def main() -> int:
    parser = argparse.ArgumentParser(description="Tạo văn bản .docx chuẩn QĐ 9779/QĐ-EVNCPC")
    parser.add_argument("--input", help="Đường dẫn file JSON nội dung")
    parser.add_argument("--output", required=True, help="Đường dẫn file .docx đầu ra")
    parser.add_argument("--demo", action="store_true", help="Tạo file Công văn mẫu để kiểm thử")
    parser.add_argument(
        "--d-office",
        action="store_true",
        help="Xuất bản trình ký D-Office: để trống sau 'Số:' và '<Địa danh>, ngày' để hệ thống tự điền",
    )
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

    if args.d_office:
        data["d_office"] = True

    build_document(data, Path(args.output))
    print(f"Đã tạo file chuẩn thể thức: {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
