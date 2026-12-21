"""
Hệ hàm định dạng tài liệu Word (.docx) chuẩn học thuật A4 phong cách báo cáo mẫu Nhóm 19:
  - Khổ giấy A4 (21.0 x 29.7 cm), font Times New Roman toàn cục, màu đen thuần (#000000).
  - Phân cấp chuẩn: Heading 1 (20pt Bold), Heading 2 (16pt Bold), Heading 3 (13.5pt Bold), Normal (12pt Justify).
  - Công thức toán học chuẩn Word OMML (<m:oMathPara> / <m:oMath>, font Cambria Math).
  - Bộ phân tích inline Markdown thống nhất (`code`, **bold**, *italic*) cho đoạn văn, danh sách, ô bảng & chú thích
    nhằm đảm bảo 0% tồn dư ký tự Markdown (`**` hoặc `` ` ``).
  - Bảng viền đen mảnh nền trắng, lặp lại dòng tiêu đề khi ngắt trang (`w:tblHeader`), chống cắt dòng (`w:cantSplit`).
  - Hỗ trợ trường Mục lục tự động (`TOC \\o "1-2" \\h \\z \\u`) kèm `<w:updateFields w:val="true"/>` và đồng bộ số trang thực.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Sequence
from xml.sax.saxutils import escape as xml_escape

import docx
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor
from PIL import Image

FONT_ACADEMIC = "Times New Roman"
FONT_CODE = "Consolas"
FONT_MATH = "Cambria Math"

COLOR_BLACK = RGBColor(0x00, 0x00, 0x00)
COLOR_MUTED = RGBColor(0x22, 0x22, 0x22)

# Khổ A4: 21.0 cm - (2.5 cm trái + 2.2 cm phải) = 16.3 cm ≈ 9242 dxa
CONTENT_WIDTH_DXA = 9242

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# Token inline hỗ trợ: `code`, **bold**, *italic* (không ăn vào dấu * đơn đứng rời như "a * b")
_INLINE_TOKEN_RE = re.compile(
    r"`([^`]+)`|\*\*([^*]+)\*\*|(?<!\*)\*([^*\s][^*]*?[^*\s]|[^*\s])\*(?!\*)"
)


# ==============================================================================
# 1. CẤU HÌNH FONT, LỀ A4, HEADING, SỐ TRANG & CỜ CẬP NHẬT TRƯỜNG (TOC)
# ==============================================================================


def set_run_font(
    run,
    font_name: str = FONT_ACADEMIC,
    size_pt: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color_rgb: RGBColor | None = COLOR_BLACK,
) -> None:
    run.font.name = font_name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), font_name)
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color_rgb is not None:
        run.font.color.rgb = color_rgb


def _append_fld_char(
    p,
    fld_type: str,
    *,
    dirty: bool = False,
    font_name: str = FONT_ACADEMIC,
    size_pt: float | None = None,
) -> None:
    """Chèn một `<w:fldChar>` nằm trong `<w:r>` riêng biệt đúng chuẩn ECMA-376 §17.16.18."""
    run = p.add_run()
    if size_pt is not None:
        set_run_font(run, font_name=font_name, size_pt=size_pt, color_rgb=COLOR_BLACK)
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), fld_type)
    if dirty:
        fld.set(qn("w:dirty"), "true")
    run._r.append(fld)


def _append_instr_text(
    p,
    instr_text: str,
    *,
    font_name: str = FONT_ACADEMIC,
    size_pt: float | None = None,
) -> None:
    """Chèn `<w:instrText>` nằm trong `<w:r>` riêng biệt đúng chuẩn OOXML complex field."""
    run = p.add_run()
    if size_pt is not None:
        set_run_font(run, font_name=font_name, size_pt=size_pt, color_rgb=COLOR_BLACK)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instr_text
    run._r.append(instr)


def configure_academic_docx_styles(doc: docx.Document) -> None:
    """Thiết lập chuẩn A4 đen–trắng Times New Roman giống phong cách báo cáo mẫu Nhóm 19."""
    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.4)
    section.bottom_margin = Cm(2.4)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.2)
    section.different_first_page_header_footer = True

    # Tự động hỏi/cập nhật Mục lục & số trang khi mở trên Microsoft Word
    settings_el = doc.settings.element
    if settings_el.find(qn("w:updateFields")) is None:
        settings_el.append(parse_xml(f'<w:updateFields {nsdecls("w")} w:val="true"/>'))

    normal = doc.styles["Normal"]
    normal.font.name = FONT_ACADEMIC
    normal.font.size = Pt(12.0)
    normal.font.color.rgb = COLOR_BLACK
    normal_rpr = normal.element.get_or_add_rPr()
    for old_rf in normal_rpr.findall(qn("w:rFonts")):
        normal_rpr.remove(old_rf)
    rfonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), FONT_ACADEMIC)
    normal_rpr.insert(0, rfonts)
    normal.paragraph_format.line_spacing = 1.2
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    heading_specs = [
        ("Heading 1", 19.0, 14, 6),
        ("Heading 2", 15.5, 11, 4),
        ("Heading 3", 13.5, 8, 3),
    ]
    for st_name, sz, sp_before, sp_after in heading_specs:
        st = doc.styles[st_name]
        st.font.name = FONT_ACADEMIC
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.color.rgb = COLOR_BLACK
        st.paragraph_format.space_before = Pt(sp_before)
        st.paragraph_format.space_after = Pt(sp_after)
        st.paragraph_format.keep_with_next = True
        st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        st_rpr = st.element.get_or_add_rPr()
        for old_rf in st_rpr.findall(qn("w:rFonts")):
            st_rpr.remove(old_rf)
        hf = OxmlElement("w:rFonts")
        for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            hf.set(qn(attr), FONT_ACADEMIC)
        st_rpr.insert(0, hf)

    # Header trống tối giản giống bài mẫu; Footer chỉ có số trang màu đen căn giữa
    hdr_p = section.header.paragraphs[0]
    hdr_p.text = ""

    ftr_p = section.footer.paragraphs[0]
    ftr_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ftr_p.paragraph_format.space_before = Pt(0)
    ftr_p.paragraph_format.space_after = Pt(0)
    _append_fld_char(ftr_p, "begin", size_pt=11.0)
    _append_instr_text(ftr_p, " PAGE ", size_pt=11.0)
    _append_fld_char(ftr_p, "separate", size_pt=11.0)
    run_pg = ftr_p.add_run("")
    set_run_font(run_pg, font_name=FONT_ACADEMIC, size_pt=11.0, color_rgb=COLOR_BLACK)
    _append_fld_char(ftr_p, "end", size_pt=11.0)


# ==============================================================================
# 2. PHÂN TÍCH INLINE MARKDOWN THỐNG NHẤT (0% TỒN DƯ ** HOẶC `)
# ==============================================================================


def strip_markdown_syntax(text: str) -> str:
    """Loại bỏ an toàn mọi dấu Markdown inline (`...`, **...**, *...*) để lấy văn bản thuần."""
    def _repl(m: re.Match[str]) -> str:
        return m.group(1) or m.group(2) or m.group(3) or ""

    out = _INLINE_TOKEN_RE.sub(_repl, text)
    return out.replace("**", "").replace("`", "")


def append_rich_text(
    p,
    text: str,
    *,
    size_pt: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    color_rgb: RGBColor = COLOR_BLACK,
) -> None:
    """Phân tích đồng bộ `code`, **bold**, *italic* sang các Word runs sạch 100% không rò rỉ ký tự Markdown."""
    if not text:
        return

    pos = 0
    for m in _INLINE_TOKEN_RE.finditer(text):
        if m.start() > pos:
            plain = text[pos : m.start()].replace("**", "").replace("`", "")
            if plain:
                r = p.add_run(plain)
                set_run_font(r, FONT_ACADEMIC, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb)

        code_txt, bold_txt, italic_txt = m.group(1), m.group(2), m.group(3)
        if code_txt is not None:
            clean_code = code_txt.replace("**", "").replace("`", "")
            r = p.add_run(clean_code)
            set_run_font(
                r,
                FONT_CODE,
                size_pt=max(size_pt - 1.5, 8.5),
                bold=bold,
                italic=False,
                color_rgb=color_rgb,
            )
        elif bold_txt is not None:
            # Cho phép lồng `code` bên trong **bold**
            append_rich_text(p, bold_txt, size_pt=size_pt, bold=True, italic=italic, color_rgb=color_rgb)
        elif italic_txt is not None:
            append_rich_text(p, italic_txt, size_pt=size_pt, bold=bold, italic=True, color_rgb=color_rgb)

        pos = m.end()

    if pos < len(text):
        tail = text[pos:].replace("**", "").replace("`", "")
        if tail:
            r = p.add_run(tail)
            set_run_font(r, FONT_ACADEMIC, size_pt=size_pt, bold=bold, italic=italic, color_rgb=color_rgb)


def add_heading_h1(doc: docx.Document, text: str, *, center: bool = False, page_break_before: bool = False):
    h = doc.add_heading(strip_markdown_syntax(text), level=1)
    if page_break_before:
        h.paragraph_format.page_break_before = True
    if center:
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in h.runs:
        set_run_font(r, FONT_ACADEMIC, size_pt=19.0, bold=True, color_rgb=COLOR_BLACK)
    return h


def add_heading_h2(doc: docx.Document, text: str):
    h = doc.add_heading(strip_markdown_syntax(text), level=2)
    for r in h.runs:
        set_run_font(r, FONT_ACADEMIC, size_pt=15.5, bold=True, color_rgb=COLOR_BLACK)
    return h


def add_heading_h3(doc: docx.Document, text: str):
    h = doc.add_heading(strip_markdown_syntax(text), level=3)
    for r in h.runs:
        set_run_font(r, FONT_ACADEMIC, size_pt=13.5, bold=True, color_rgb=COLOR_BLACK)
    return h


def add_sublabel(doc: docx.Document, text: str):
    """Tiêu đề mục cấp 4 dạng '1. ...' hoặc 'a. ...' in đậm (không đưa vào TOC giống bài mẫu)."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    append_rich_text(p, text, size_pt=12.0, bold=True)
    return p


def add_p(
    doc: docx.Document,
    text: str = "",
    *,
    bold_prefix: str = "",
    space_after: float = 6.0,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    size_pt: float = 12.0,
    left_indent_cm: float = 0.0,
):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.2
    if left_indent_cm > 0:
        p.paragraph_format.left_indent = Cm(left_indent_cm)
    if bold_prefix:
        append_rich_text(p, bold_prefix, size_pt=size_pt, bold=True)
    if text:
        append_rich_text(p, text, size_pt=size_pt)
    return p


def add_dash_item(
    doc: docx.Document,
    bold_prefix: str,
    text: str,
    *,
    prefix_symbol: str = "- ",
    indent_cm: float = 0.0,
    space_after: float = 4.5,
):
    """Gạch đầu dòng phong cách bài mẫu Nhóm 19 (`- ...` hoặc `+ ...`, căn đều)."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.2
    if indent_cm > 0:
        p.paragraph_format.left_indent = Cm(indent_cm)
    r_sym = p.add_run(prefix_symbol)
    set_run_font(r_sym, FONT_ACADEMIC, size_pt=12.0, bold=bool(bold_prefix))
    if bold_prefix:
        append_rich_text(p, bold_prefix, size_pt=12.0, bold=True)
    append_rich_text(p, text, size_pt=12.0)
    return p


def add_metric_pair(doc: docx.Document, so_lieu: str, nhan_xet: str) -> None:
    """Cặp đánh giá chuẩn mực '- Số liệu:' và '- Nhận xét:' đặc trưng Chương 5 bài mẫu."""
    add_dash_item(doc, "Số liệu: ", so_lieu, space_after=4.5)
    add_dash_item(doc, "Nhận xét: ", nhan_xet, space_after=7.0)


def add_code_block(doc: docx.Document, code_lines: str) -> None:
    """Khối mã nguồn monospace tối giản thụt lề giống trang 32, 34, 37 bài mẫu."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(0.6)
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.12
    lines = code_lines.strip("\n").splitlines()
    if len(lines) <= 20:
        p.paragraph_format.keep_together = True
    for idx, ln in enumerate(lines):
        if idx > 0:
            p.add_run("\n")
        r = p.add_run(ln)
        set_run_font(r, FONT_CODE, size_pt=9.8, bold=False, color_rgb=COLOR_BLACK)


# ==============================================================================
# 3. CÔNG THỨC TOÁN HỌC WORD OMML (<m:oMathPara> / <m:oMath>, CAMBRIA MATH)
# ==============================================================================


def om_r(text: str, *, style: str = "i") -> str:
    """Tạo một math run OMML (`style`: 'p' plain/upright, 'i' italic, 'b' bold, 'bi' bold-italic)."""
    sty_xml = f'<m:rPr><m:sty m:val="{style}"/></m:rPr>'
    w_rpr = (
        f'<w:rPr><w:rFonts w:ascii="{FONT_MATH}" w:hAnsi="{FONT_MATH}" w:cs="{FONT_MATH}"/>'
        f'<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>'
    )
    return f'<m:r>{sty_xml}{w_rpr}<m:t xml:space="preserve">{xml_escape(text)}</m:t></m:r>'


def om_t(text: str) -> str:
    """Math run upright (dùng cho toán tử, số, tên hàm, văn bản trong công thức)."""
    return om_r(text, style="p")


def om_f(num_xml: str, den_xml: str) -> str:
    """Phân số OMML."""
    return f"<m:f><m:num>{num_xml}</m:num><m:den>{den_xml}</m:den></m:f>"


def om_sub(base_xml: str, sub_xml: str) -> str:
    """Chỉ số dưới (subscript)."""
    return f"<m:sSub><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub></m:sSub>"


def om_sup(base_xml: str, sup_xml: str) -> str:
    """Chỉ số trên (superscript)."""
    return f"<m:sSup><m:e>{base_xml}</m:e><m:sup>{sup_xml}</m:sup></m:sSup>"


def om_subsup(base_xml: str, sub_xml: str, sup_xml: str) -> str:
    """Chỉ số dưới và trên đồng thời."""
    return f"<m:sSubSup><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub><m:sup>{sup_xml}</m:sup></m:sSubSup>"


def om_rad(expr_xml: str) -> str:
    """Căn bậc hai."""
    return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{expr_xml}</m:e></m:rad>'


def om_nary(symbol: str, sub_xml: str, sup_xml: str, expr_xml: str) -> str:
    """Toán tử tổng / tích (∑, ∏) có cận dưới và trên."""
    return (
        f'<m:nary><m:naryPr><m:chr m:val="{xml_escape(symbol)}"/><m:limLoc m:val="undOvr"/>'
        f'<m:subHide m:val="{"0" if sub_xml else "1"}"/>'
        f'<m:supHide m:val="{"0" if sup_xml else "1"}"/></m:naryPr>'
        f"<m:sub>{sub_xml}</m:sub><m:sup>{sup_xml}</m:sup><m:e>{expr_xml}</m:e></m:nary>"
    )


def om_d(inner_xml: str, beg: str = "(", end: str = ")") -> str:
    """Cặp ngoặc tự co giãn ((), [], {}, ||)."""
    return (
        f'<m:d><m:dPr><m:begChr m:val="{xml_escape(beg)}"/><m:endChr m:val="{xml_escape(end)}"/></m:dPr>'
        f"<m:e>{inner_xml}</m:e></m:d>"
    )


def om_limlow(base_xml: str, lim_xml: str) -> str:
    """Toán tử giới hạn dưới (argmax, min, lim)."""
    return f"<m:limLow><m:e>{base_xml}</m:e><m:lim>{lim_xml}</m:lim></m:limLow>"


def om_cases(rows: Sequence[tuple[str, str]]) -> str:
    """Hàm định nghĩa theo nhánh dạng dấu ngoặc nhọn trái."""
    mr_parts = []
    for expr_xml, cond_xml in rows:
        mr_parts.append(f"<m:mr><m:e>{expr_xml}</m:e><m:e>{cond_xml}</m:e></m:mr>")
    matrix_xml = (
        '<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="2"/>'
        '<m:mcJc m:val="left"/></m:mcPr></m:mc></m:mcs></m:mPr>'
        + "".join(mr_parts)
        + "</m:m>"
    )
    return om_d(matrix_xml, beg="{", end="")


def add_omml_equation(doc: docx.Document, omml_inner_xml: str, note: str = "") -> None:
    """Chèn công thức toán học căn giữa chuẩn Word OMML (<m:oMathPara>) kèm dòng chú giải tùy chọn."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(4 if note else 6)
    p.paragraph_format.keep_with_next = bool(note)

    omath_para = parse_xml(
        f'<m:oMathPara xmlns:m="{M_NS}" xmlns:w="{W_NS}">'
        f"<m:oMath>{omml_inner_xml}</m:oMath>"
        f"</m:oMathPara>"
    )
    p._p.append(omath_para)

    if note:
        pn = doc.add_paragraph()
        pn.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pn.paragraph_format.space_before = Pt(0)
        pn.paragraph_format.space_after = Pt(6)
        pn.paragraph_format.line_spacing = 1.18
        append_rich_text(pn, note, size_pt=11.0, italic=True)


# ==============================================================================
# 4. BẢNG HỌC THUẬT VIỀN ĐEN MẢNH & HÌNH ẢNH CĂN GIỮA
# ==============================================================================


def _compute_col_dxa(
    headers: Sequence[str],
    rows: Sequence[Sequence[Any]],
    col_fractions: Sequence[float] | None,
    total_dxa: int = CONTENT_WIDTH_DXA,
) -> list[int]:
    n_cols = len(headers)
    if col_fractions is not None and len(col_fractions) == n_cols:
        weights = [max(float(f), 0.1) for f in col_fractions]
    else:
        weights = []
        for c_idx in range(n_cols):
            sample_lens = [len(strip_markdown_syntax(str(headers[c_idx])))]
            for r in rows[:25]:
                if c_idx < len(r):
                    lines = strip_markdown_syntax(str(r[c_idx])).splitlines() or [""]
                    sample_lens.append(max(len(ln) for ln in lines))
            max_chars = max(sample_lens)
            weights.append(max(min(float(max_chars) ** 0.65, 16.0), 3.0))

    w_sum = sum(weights)
    col_dxa = [int(round(total_dxa * w / w_sum)) for w in weights]
    if col_dxa:
        col_dxa[-1] += total_dxa - sum(col_dxa)
    return col_dxa


def add_academic_table(
    doc: docx.Document,
    headers: Sequence[str],
    rows: Sequence[Sequence[Any]],
    *,
    caption: str = "",
    highlight_row_idx: int | None = None,
    right_align_cols: set[int] | None = None,
    center_align_cols: set[int] | None = None,
    col_fractions: Sequence[float] | None = None,
    font_pt: float = 10.0,
    compact: bool = False,
) -> None:
    """Bảng học thuật cổ điển viền đen mảnh nền trắng (Times New Roman), giống báo cáo mẫu Nhóm 19."""
    if caption:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(3)
        cp.paragraph_format.keep_with_next = True
        append_rich_text(cp, caption, size_pt=11.0, bold=True)

    total_dxa = CONTENT_WIDTH_DXA
    col_dxa = _compute_col_dxa(headers, rows, col_fractions, total_dxa=total_dxa)

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl_pr = tbl._tbl.tblPr
    tbl_pr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>'))
    tbl_pr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    tbl_pr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            "</w:tblBorders>"
        )
    )

    old_grid = tbl._tbl.find(qn("w:tblGrid"))
    if old_grid is not None:
        tbl._tbl.remove(old_grid)
    new_grid = OxmlElement("w:tblGrid")
    for w_dxa in col_dxa:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w_dxa))
        new_grid.append(gc)
    tbl_pr.addnext(new_grid)

    right_cols = right_align_cols or set()
    center_cols = center_align_cols or set()
    pad_v = 48 if compact else 64
    pad_h = 62 if compact else 78

    hdr_tr = tbl.rows[0]._tr
    hdr_tr_pr = hdr_tr.get_or_add_trPr()
    hdr_tr_pr.append(OxmlElement("w:tblHeader"))
    hdr_tr_pr.append(OxmlElement("w:cantSplit"))

    for c_idx, h_text in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        tc_pr = cell._tc.get_or_add_tcPr()
        for old_tcw in tc_pr.findall(qn("w:tcW")):
            tc_pr.remove(old_tcw)
        tc_pr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{col_dxa[c_idx]}" w:type="dxa"/>'))
        tc_pr.append(
            parse_xml(
                f'<w:tcMar {nsdecls("w")}>'
                f'<w:top w:w="{pad_v}" w:type="dxa"/><w:left w:w="{pad_h}" w:type="dxa"/>'
                f'<w:bottom w:w="{pad_v}" w:type="dxa"/><w:right w:w="{pad_h}" w:type="dxa"/>'
                "</w:tcMar>"
            )
        )
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.08
        append_rich_text(p, str(h_text), size_pt=font_pt, bold=True)

    for r_idx, row_vals in enumerate(rows):
        tr = tbl.rows[r_idx + 1]._tr
        tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_hl = highlight_row_idx is not None and r_idx == highlight_row_idx

        for c_idx, val in enumerate(row_vals):
            cell = tbl.cell(r_idx + 1, c_idx)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            tc_pr = cell._tc.get_or_add_tcPr()
            for old_tcw in tc_pr.findall(qn("w:tcW")):
                tc_pr.remove(old_tcw)
            tc_pr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{col_dxa[c_idx]}" w:type="dxa"/>'))
            tc_pr.append(
                parse_xml(
                    f'<w:tcMar {nsdecls("w")}>'
                    f'<w:top w:w="{pad_v}" w:type="dxa"/><w:left w:w="{pad_h}" w:type="dxa"/>'
                    f'<w:bottom w:w="{pad_v}" w:type="dxa"/><w:right w:w="{pad_h}" w:type="dxa"/>'
                    "</w:tcMar>"
                )
            )
            p = cell.paragraphs[0]
            if c_idx in center_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif c_idx in right_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.08 if compact else 1.12
            append_rich_text(p, str(val), size_pt=font_pt, bold=is_hl)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_docx_figure(
    doc: docx.Document,
    fig_path: Path,
    caption: str,
    *,
    max_width_in: float = 6.1,
    max_height_in: float = 5.4,
) -> None:
    """Chèn hình ảnh căn giữa kèm chú thích căn giữa Times New Roman 11pt giống bài mẫu."""
    with Image.open(fig_path) as img:
        px_w, px_h = img.size
    aspect = px_w / max(px_h, 1)
    width_in = min(max_width_in, max_height_in * aspect)

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(fig_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(8)
    append_rich_text(p_cap, caption, size_pt=11.0, italic=True)


# ==============================================================================
# 5. MỤC LỤC TỰ ĐỘNG (TOC \o "1-2" + CACHED ENTRIES VỚI DOT LEADER)
# ==============================================================================


def add_toc_section(
    doc: docx.Document,
    toc_entries: Sequence[tuple[int, str, str]] | None = None,
    *,
    page_break_before: bool = False,
) -> None:
    """
    Chèn trang MỤC LỤC chứa trường TOC tự động (`TOC \\o "1-2" \\h \\z \\u`) của Microsoft Word.
    Nếu truyền `toc_entries` dạng `(level, title, page_str)`, chèn sẵn nội dung hiển thị có dot-leader
    nằm giữa `separate` và `end` để cả LibreOffice PDF lẫn MS Word đều hiển thị Mục lục hoàn hảo.
    """
    p_hdr = doc.add_paragraph()
    if page_break_before:
        p_hdr.paragraph_format.page_break_before = True
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_hdr.paragraph_format.space_before = Pt(0)
    p_hdr.paragraph_format.space_after = Pt(10)
    rh = p_hdr.add_run("MỤC LỤC")
    set_run_font(rh, FONT_ACADEMIC, size_pt=18.0, bold=True, color_rgb=COLOR_BLACK)

    if not toc_entries:
        p = doc.add_paragraph()
        _append_fld_char(p, "begin", dirty=True)
        _append_instr_text(p, ' TOC \\o "1-2" \\h \\z \\u ')
        _append_fld_char(p, "separate")
        _append_fld_char(p, "end")
        return

    # Chèn trường TOC thật trải dài qua danh sách mục đã đồng bộ số trang (chuẩn ECMA-376: mỗi fldChar/instrText 1 run riêng)
    for idx, (lvl, title, page_str) in enumerate(toc_entries):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(2.5 if lvl == 1 else 1.0)
        p.paragraph_format.space_after = Pt(2.5 if lvl == 1 else 1.5)
        p.paragraph_format.line_spacing = 1.15
        if lvl >= 2:
            p.paragraph_format.left_indent = Cm(0.75)

        # Thêm right-aligned dot-leader tab tại mép phải vùng nội dung (CONTENT_WIDTH_DXA)
        ppr = p._p.get_or_add_pPr()
        ppr.append(
            parse_xml(
                f'<w:tabs {nsdecls("w")}>'
                f'<w:tab w:val="right" w:leader="dot" w:pos="{CONTENT_WIDTH_DXA}"/>'
                f"</w:tabs>"
            )
        )

        if idx == 0:
            _append_fld_char(p, "begin", dirty=True)
            _append_instr_text(p, ' TOC \\o "1-2" \\h \\z \\u ')
            _append_fld_char(p, "separate")

        is_bold = lvl == 1
        r_title = p.add_run(title)
        set_run_font(r_title, FONT_ACADEMIC, size_pt=12.0, bold=is_bold, color_rgb=COLOR_BLACK)
        r_tab = p.add_run("\t")
        set_run_font(r_tab, FONT_ACADEMIC, size_pt=12.0, bold=is_bold, color_rgb=COLOR_BLACK)
        r_pg = p.add_run(str(page_str))
        set_run_font(r_pg, FONT_ACADEMIC, size_pt=12.0, bold=is_bold, color_rgb=COLOR_BLACK)

        if idx == len(toc_entries) - 1:
            _append_fld_char(p, "end")
