from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path(r"C:\Users\Administrator\Desktop\毕设")
SOURCE = ROOT / "开题报告_精简版.md"
OUTPUT = ROOT / "基于大语言模型的机动车年检报告智能解读系统开题报告.docx"

CN_BODY = "宋体"
CN_HEAD = "黑体"
LATIN = "Times New Roman"
BLACK = RGBColor(0, 0, 0)
GRAY = RGBColor(89, 89, 89)
BLUE = "1F4E79"
PALE_BLUE = "EDF4F8"
BORDER = "D9D9D9"


def set_run_font(run, cn_font=CN_BODY, size=12, bold=None, color=BLACK):
    run.font.name = LATIN
    run.font.size = Pt(size)
    run.font.color.rgb = color
    if bold is not None:
        run.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), LATIN)
    rfonts.set(qn("w:hAnsi"), LATIN)
    rfonts.set(qn("w:eastAsia"), cn_font)


def add_inline_text(paragraph, text, size=12, cn_font=CN_BODY, color=BLACK):
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if not part:
            continue
        bold = part.startswith("**") and part.endswith("**")
        value = part[2:-2] if bold else part
        run = paragraph.add_run(value)
        set_run_font(run, cn_font=cn_font, size=size, bold=bold, color=color)


def add_body(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Pt(24)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    add_inline_text(p, text)
    return p


def add_list_item(doc, text, numbered):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Pt(24)
    p.paragraph_format.first_line_indent = Pt(-24)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    display_text = text if numbered else "• " + text
    add_inline_text(p, display_text)
    return p


def add_quote(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Pt(28)
    p.paragraph_format.right_indent = Pt(28)
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.line_spacing = 1.35
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(6)
    add_inline_text(p, text, color=RGBColor(38, 56, 72))
    return p


def set_cell_margins(cell, top=80, start=100, bottom=80, end=100):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_table_borders(table):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        el = borders.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            borders.append(el)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), BORDER)


def set_repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    tr_pr.append(header)


def set_row_keep(row):
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def table_widths(count):
    if count == 2:
        return [4.2, 11.4]
    if count == 3:
        return [3.5, 6.0, 6.1]
    if count == 4:
        return [2.8, 4.3, 4.3, 4.2]
    return [15.6 / count] * count


def add_table(doc, rows):
    ncols = max(len(row) for row in rows)
    rows = [row + [""] * (ncols - len(row)) for row in rows]
    table = doc.add_table(rows=len(rows), cols=ncols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    widths = table_widths(ncols)
    for r_idx, values in enumerate(rows):
        row = table.rows[r_idx]
        set_row_keep(row)
        if r_idx == 0:
            set_repeat_header(row)
        for c_idx, value in enumerate(values):
            cell = row.cells[c_idx]
            cell.width = Cm(widths[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)
            if r_idx == 0:
                shade_cell(cell, BLUE)
            elif r_idx % 2 == 0:
                shade_cell(cell, PALE_BLUE)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx == 0 or len(value) <= 16 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            add_inline_text(
                p,
                value,
                size=9.5,
                cn_font=CN_HEAD if r_idx == 0 else CN_BODY,
                color=RGBColor(255, 255, 255) if r_idx == 0 else BLACK,
            )
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(2)
    spacer.paragraph_format.line_spacing = 1
    set_run_font(spacer.add_run(""), size=3)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run("第 ")
    set_run_font(run, size=9, color=GRAY)
    field_run = paragraph.add_run()
    set_run_font(field_run, size=9, color=GRAY)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t")
    txt.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    field_run._r.extend([begin, instr, sep, txt, end])
    run2 = paragraph.add_run(" 页")
    set_run_font(run2, size=9, color=GRAY)


def set_update_fields(doc):
    settings = doc.settings.element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = OxmlElement("w:updateFields")
        settings.append(update)
    update.set(qn("w:val"), "true")


def set_page_number_start(section, value):
    sect_pr = section._sectPr
    pg_num = sect_pr.find(qn("w:pgNumType"))
    if pg_num is None:
        pg_num = OxmlElement("w:pgNumType")
        sect_pr.append(pg_num)
    pg_num.set(qn("w:start"), str(value))


def parse_table(lines):
    rows = []
    for line in lines:
        if re.match(r"^\|\s*-+", line):
            continue
        if not line.strip().startswith("|"):
            continue
        cells = [cell.strip() for cell in line.strip().strip("|").split("|")]
        rows.append(cells)
    return rows


def setup_styles(doc):
    normal = doc.styles["Normal"]
    normal.font.name = LATIN
    normal.font.size = Pt(12)
    normal.font.color.rgb = BLACK
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), CN_BODY)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(4)

    title_style = doc.styles["Title"]
    title_style.font.name = LATIN
    title_style.font.size = Pt(22)
    title_style.font.bold = True
    title_style.font.color.rgb = BLACK
    title_style._element.rPr.rFonts.set(qn("w:eastAsia"), CN_HEAD)
    title_p_pr = title_style._element.get_or_add_pPr()
    title_border = title_p_pr.find(qn("w:pBdr"))
    if title_border is not None:
        title_p_pr.remove(title_border)

    for name, size, before, after in (
        ("Heading 1", 16, 12, 6),
        ("Heading 2", 14, 9, 4),
        ("Heading 3", 12, 7, 3),
    ):
        style = doc.styles[name]
        style.font.name = LATIN
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = BLACK
        style._element.rPr.rFonts.set(qn("w:eastAsia"), CN_HEAD)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True


def build_document():
    text = SOURCE.read_text(encoding="utf-8")
    lines = text.splitlines()

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.4)
    section.left_margin = Cm(2.6)
    section.right_margin = Cm(2.6)
    section.header_distance = Cm(1.25)
    section.footer_distance = Cm(1.25)
    section.different_first_page_header_footer = True
    set_page_number_start(section, 0)
    setup_styles(doc)

    header_p = section.header.paragraphs[0]
    header_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = header_p.add_run("毕业设计（论文）开题报告")
    set_run_font(hr, CN_BODY, 8.5, color=GRAY)
    add_page_number(section.footer.paragraphs[0])

    title_text = next(line[2:].strip() for line in lines if line.startswith("# "))
    title = doc.add_paragraph(style="Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(80)
    title.paragraph_format.space_after = Pt(24)
    title.paragraph_format.line_spacing = 1.25
    tr = title.add_run(title_text)
    set_run_font(tr, CN_HEAD, 22, bold=True)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.paragraph_format.space_after = Pt(55)
    sr = subtitle.add_run("毕业设计（论文）开题报告")
    set_run_font(sr, CN_HEAD, 16, bold=True)

    info_rows = [
        ("学院", "", "专业", "计算机专业"),
        ("学生姓名", "", "学号", ""),
        ("指导教师", "", "职称", ""),
        ("完成日期", "2026 年 10 月", "", ""),
    ]
    info = doc.add_table(rows=4, cols=4)
    info.alignment = WD_TABLE_ALIGNMENT.CENTER
    info.autofit = False
    for r_idx, values in enumerate(info_rows):
        for c_idx, value in enumerate(values):
            cell = info.rows[r_idx].cells[c_idx]
            cell.width = Cm(3.1 if c_idx % 2 == 0 else 5.0)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=140, bottom=140, start=80, end=80)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx % 2 == 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(0)
            add_inline_text(
                p,
                value,
                size=11,
                cn_font=CN_HEAD if c_idx % 2 == 0 else CN_BODY,
            )
    # Remove visual borders but preserve the information grid.
    tbl_pr = info._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:val"), "nil")
        borders.append(node)
    tbl_pr.append(borders)

    doc.add_page_break()

    start = next(i for i, line in enumerate(lines) if line.startswith("## "))
    i = start
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip():
            i += 1
            continue
        if line.startswith("![") and "](" in line and line.endswith(")"):
            rel = line.split("](", 1)[1][:-1]
            image_path = ROOT / rel
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(5)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            p.add_run().add_picture(str(image_path), width=Cm(15.2))
            i += 1
            continue
        if line.startswith("#### "):
            p = doc.add_heading(level=3)
            p.paragraph_format.keep_with_next = True
            add_inline_text(p, line[5:].strip(), size=12, cn_font=CN_HEAD)
            i += 1
            continue
        if line.startswith("### "):
            p = doc.add_heading(level=2)
            p.paragraph_format.keep_with_next = True
            add_inline_text(p, line[4:].strip(), size=14, cn_font=CN_HEAD)
            i += 1
            continue
        if line.startswith("## "):
            p = doc.add_heading(level=1)
            p.paragraph_format.keep_with_next = True
            add_inline_text(p, line[3:].strip(), size=16, cn_font=CN_HEAD)
            i += 1
            continue
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].lstrip().startswith("|"):
            block = []
            while i < len(lines) and lines[i].lstrip().startswith("|"):
                block.append(lines[i])
                i += 1
            add_table(doc, parse_table(block))
            continue
        if line.startswith(">"):
            add_quote(doc, line.lstrip("> ").strip())
            i += 1
            continue
        if re.match(r"^\*\*(图|表)\s*\d+", line):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(5)
            add_inline_text(p, line.replace("**", ""), size=10.5)
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_list_item(doc, line, numbered=True)
            i += 1
            continue
        if line.startswith("- "):
            add_list_item(doc, line[2:].strip(), numbered=False)
            i += 1
            continue

        add_body(doc, line.strip())
        i += 1

    set_update_fields(doc)
    props = doc.core_properties
    props.title = title_text
    props.subject = "毕业设计（论文）开题报告"
    props.keywords = "机动车年检；大语言模型；文档理解；规则判定；检索增强生成"
    props.author = ""
    props.last_modified_by = ""
    doc.save(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    build_document()
