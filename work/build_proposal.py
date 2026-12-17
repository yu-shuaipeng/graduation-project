from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont


ROOT = Path(r"C:\Users\Administrator\Desktop\毕设")
WORK = ROOT / "work"
OUTPUT = ROOT / "基于大语言模型的机动车年检报告智能解读系统开题报告.docx"
FIGURE = WORK / "technical_route.png"

FONT_BODY_CN = "宋体"
FONT_HEAD_CN = "黑体"
FONT_LATIN = "Times New Roman"
BLACK = RGBColor(0, 0, 0)
HEADER_FILL = "1F4E79"
ALT_FILL = "EAF1F8"
BORDER = "D9D9D9"


def set_run_font(run, cn_font=FONT_BODY_CN, size=12, bold=None, color=BLACK):
    run.font.name = FONT_LATIN
    run.font.size = Pt(size)
    run.font.color.rgb = color
    if bold is not None:
        run.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), FONT_LATIN)
    rfonts.set(qn("w:hAnsi"), FONT_LATIN)
    rfonts.set(qn("w:eastAsia"), cn_font)


def set_para_spacing(paragraph, before=0, after=0, line=1.5, first_indent=True):
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = line
    if first_indent:
        fmt.first_line_indent = Pt(24)
    fmt.keep_together = True


def add_body(doc, text, first_indent=True, after=4):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_para_spacing(paragraph, before=0, after=after, line=1.5, first_indent=first_indent)
    run = paragraph.add_run(text)
    set_run_font(run, FONT_BODY_CN, 12)
    return paragraph


def add_bullet(doc, text):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt = paragraph.paragraph_format
    fmt.left_indent = Pt(24)
    fmt.first_line_indent = Pt(-12)
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(2)
    fmt.line_spacing = 1.5
    run = paragraph.add_run(text)
    set_run_font(run, FONT_BODY_CN, 12)
    return paragraph


def add_heading(doc, text, level=1):
    paragraph = doc.add_heading(level=level)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(12 if level == 1 else 8)
    fmt.space_after = Pt(6 if level == 1 else 4)
    fmt.line_spacing = 1.2
    fmt.keep_with_next = True
    run = paragraph.add_run(text)
    set_run_font(run, FONT_HEAD_CN, 16 if level == 1 else 14, bold=True)
    return paragraph


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=90, start=110, bottom=90, end=110):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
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


def set_table_borders(table, color=BORDER, size="4"):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def set_row_cant_split(row):
    tr_pr = row._tr.get_or_add_trPr()
    cant_split = OxmlElement("w:cantSplit")
    tr_pr.append(cant_split)


def add_table(doc, headers, rows, widths, caption=None, font_size=10.5):
    if caption:
        cap = doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap.paragraph_format.space_before = Pt(6)
        cap.paragraph_format.space_after = Pt(4)
        cap.paragraph_format.keep_with_next = True
        run = cap.add_run(caption)
        set_run_font(run, FONT_BODY_CN, 10.5, bold=False)

    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)

    for idx, text in enumerate(headers):
        cell = table.rows[0].cells[idx]
        cell.width = Cm(widths[idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cell)
        shade_cell(cell, HEADER_FILL)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.15
        r = p.add_run(text)
        set_run_font(r, FONT_HEAD_CN, font_size, bold=True, color=RGBColor(255, 255, 255))
    set_repeat_table_header(table.rows[0])

    for row_index, values in enumerate(rows):
        row = table.add_row()
        set_row_cant_split(row)
        for idx, text in enumerate(values):
            cell = row.cells[idx]
            cell.width = Cm(widths[idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)
            if row_index % 2 == 1:
                shade_cell(cell, ALT_FILL)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if idx < 2 and len(str(text)) <= 18 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            r = p.add_run(str(text))
            set_run_font(r, FONT_BODY_CN, font_size)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(2)
    spacer.paragraph_format.line_spacing = 1
    r = spacer.add_run("")
    set_run_font(r, FONT_BODY_CN, 4)
    return table


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    set_run_font(run, FONT_BODY_CN, 9, color=RGBColor(89, 89, 89))
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t")
    txt.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, txt, fld_end])


def set_update_fields(doc):
    settings = doc.settings.element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = OxmlElement("w:updateFields")
        settings.append(update)
    update.set(qn("w:val"), "true")


def build_figure():
    width, height = 2600, 1250
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)
    font_path = Path(r"C:\Windows\Fonts\msyh.ttc")
    if not font_path.exists():
        font_path = Path(r"C:\Windows\Fonts\simhei.ttf")
    title_font = ImageFont.truetype(str(font_path), 42)
    body_font = ImageFont.truetype(str(font_path), 31)
    small_font = ImageFont.truetype(str(font_path), 27)

    blue = "#355C7D"
    light = "#EAF1F8"
    pale = "#F5F8FB"

    def center_text(lines, box, font, fill="black", gap=8):
        top = box[1] + box[3] / 2 - (len(lines) * (font.size + gap)) / 2
        for i, line in enumerate(lines):
            bbox = draw.textbbox((0, 0), line, font=font)
            tw = bbox[2] - bbox[0]
            th = bbox[3] - bbox[1]
            draw.text((box[0] + box[2] / 2 - tw / 2, top + i * (font.size + gap)), line, font=font, fill=fill)

    boxes = [
        (80, 155, 430, 230, ["报告输入", "PDF / 扫描图像"]),
        (590, 155, 430, 230, ["文档解析", "OCR · 版面 · 表格"]),
        (1100, 155, 430, 230, ["结构化抽取", "Schema · 置信度"]),
        (1610, 155, 430, 230, ["规则核验", "限值 · 依赖 · 完整性"]),
        (2120, 155, 400, 230, ["可信解读", "RAG · 证据 · 事实校验"]),
    ]
    for x, y, w, h, lines in boxes:
        draw.rounded_rectangle((x, y, x + w, y + h), radius=22, fill=light, outline=blue, width=5)
        center_text([lines[0]], (x, y + 55, w, 45), title_font, fill=blue)
        center_text([lines[1]], (x, y + 120, w, 45), body_font)

    for x1, x2 in ((510, 590), (1020, 1100), (1530, 1610), (2040, 2120)):
        y = 270
        draw.line((x1, y, x2 - 18, y), fill=blue, width=6)
        draw.polygon([(x2, y), (x2 - 24, y - 15), (x2 - 24, y + 15)], fill=blue)

    supports = [
        (630, 675, 410, 180, ["模板与字段库", "统一模板、字段映射、标注规范"]),
        (1100, 675, 400, 180, ["年检规则库", "限值、项目依赖、标准版本"]),
        (1570, 675, 440, 180, ["标准条款知识库", "条款切分、混合检索、引用定位"]),
    ]
    for x, y, w, h, lines in supports:
        draw.rounded_rectangle((x, y, x + w, y + h), radius=20, fill=pale, outline=blue, width=4)
        center_text([lines[0]], (x, y + 34, w, 45), body_font, fill=blue)
        center_text([lines[1]], (x, y + 95, w, 45), small_font)

    for x in (835, 1320, 1790):
        draw.line((x, 675, x, 430), fill=blue, width=4)
        draw.polygon([(x, 410), (x - 13, 438), (x + 13, 438)], fill=blue)

    draw.line((130, 1010, 2470, 1010), fill=blue, width=4)
    draw.polygon([(2470, 1010), (2438, 993), (2438, 1027)], fill=blue)
    evidence = "证据链：页码 / 原文 / 坐标 / rule_id / clause_id / 校验结果"
    bbox = draw.textbbox((0, 0), evidence, font=small_font)
    draw.text(((width - (bbox[2] - bbox[0])) / 2, 1050), evidence, font=small_font, fill=blue)
    image.save(FIGURE, dpi=(300, 300))


def build_document():
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.7)
    section.right_margin = Cm(2.7)
    section.header_distance = Cm(1.3)
    section.footer_distance = Cm(1.3)

    normal = doc.styles["Normal"]
    normal.font.name = FONT_LATIN
    normal.font.size = Pt(12)
    normal.font.color.rgb = BLACK
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_BODY_CN)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(4)

    for name, size, before, after in (("Heading 1", 16, 12, 6), ("Heading 2", 14, 8, 4)):
        style = doc.styles[name]
        style.font.name = FONT_LATIN
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = BLACK
        style._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_HEAD_CN)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True

    section.footer.is_linked_to_previous = False
    footer_p = section.footer.paragraphs[0]
    add_page_number(footer_p)

    cover = doc.add_paragraph()
    cover.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cover.paragraph_format.space_before = Pt(54)
    cover.paragraph_format.space_after = Pt(20)
    run = cover.add_run("毕业设计（论文）开题报告")
    set_run_font(run, FONT_HEAD_CN, 18, bold=True)

    title = doc.add_paragraph(style="Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(30)
    title.paragraph_format.space_after = Pt(40)
    title.paragraph_format.line_spacing = 1.25
    run = title.add_run("基于大语言模型的机动车年检报告智能解读系统设计与实现")
    set_run_font(run, FONT_HEAD_CN, 22, bold=True)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.paragraph_format.space_after = Pt(70)
    run = subtitle.add_run("开题报告")
    set_run_font(run, FONT_HEAD_CN, 20, bold=True)

    info = doc.add_table(rows=4, cols=4)
    info.alignment = WD_TABLE_ALIGNMENT.CENTER
    info.autofit = False
    set_table_borders(info, color="FFFFFF", size="0")
    info_values = [
        ("学    院", "", "专    业", "计算机专业"),
        ("学生姓名", "", "学    号", ""),
        ("指导教师", "", "职    称", ""),
        ("完成日期", "2026 年 10 月", "", ""),
    ]
    for row_idx, values in enumerate(info_values):
        for col_idx, text in enumerate(values):
            cell = info.rows[row_idx].cells[col_idx]
            cell.width = Cm(3.2 if col_idx % 2 == 0 else 6.0)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=150, bottom=150, start=80, end=80)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if col_idx % 2 == 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(text)
            set_run_font(r, FONT_HEAD_CN if col_idx % 2 == 0 else FONT_BODY_CN, 11.5,
                         bold=(col_idx % 2 == 0))
    merged = info.rows[3].cells[1].merge(info.rows[3].cells[2]).merge(info.rows[3].cells[3])
    merged.text = ""
    p = merged.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("2026 年 10 月")
    set_run_font(r, FONT_BODY_CN, 11.5)

    doc.add_page_break()

    intro = (
        "本课题面向非营运小型、微型载客汽车年检报告，研究复杂表格的结构化抽取、检验规则核验和"
        "证据约束的自然语言解释方法，并实现可供车主或检测机构工作人员使用的 Web 解读系统。"
        "系统以规则引擎完成确定性的合格性判断，以检索增强的大语言模型生成通俗说明和复检建议，"
        "再通过页码、原文、标准条款和规则编号建立可追溯证据链。"
    )
    add_body(doc, intro)
    add_body(
        doc,
        "开题阶段的主要任务是明确研究问题、数据范围和可验证的技术路线。本文所提实验指标与功能"
        "均作为后续毕业设计工作计划，最终实现范围将根据数据获取情况、导师意见和学院时间安排调整。",
    )

    add_heading(doc, "一、课题背景与研究意义")
    add_heading(doc, "1.1 课题背景", level=2)
    add_body(
        doc,
        "机动车年检是车辆合法上路和运行安全管理的重要环节。GB 38900—2020《机动车安全技术检验项目和方法》"
        "规定了机动车安全技术检验的项目、方法和要求[1]；汽油车和柴油车排放检验分别执行 GB 18285—2018"
        "和 GB 3847—2018 等标准[2-3]。面向新能源汽车，GB/T 44500—2024《新能源汽车运行安全性能检验规程》"
        "已经实施，并给出了动力蓄电池、驱动电机、电控系统和电气安全等项目的检验要求及报告式样[4]。"
        "检测机构据此形成包含车辆基本信息、检验项目、实测值、限值、单项结论和总体结论的报告。",
    )
    add_body(
        doc,
        "年检报告并非简单的纯文本材料。正文通常由多级表头、合并单元格、单位、边界条件、人工检验描述和"
        "签章区域共同组成。不同地区、机构和业务系统使用的模板并不完全一致，纸质照片与扫描 PDF 还可能"
        "存在倾斜、模糊、缺页和表格线断裂。通用 OCR 即使能读出文字，也容易破坏“检验项目—实测值—单位—"
        "限值—判定”的对应关系。",
    )
    add_body(
        doc,
        "对普通车主而言，阅读报告的困难主要不在文字识读，而在理解判定规则。用户通常想知道哪些项目"
        "不合格、实测值与限值相差多少、结论依据来自报告哪一行、下次复检应关注什么，以及仅凭报告还有"
        "哪些问题无法判断。检测机构工作人员也需要一种方式，将专业结论转换为通俗说明，同时保留原始"
        "数据依据，降低口头解释造成的信息遗漏。",
    )
    add_body(
        doc,
        "大语言模型具备术语解释、内容概括和多轮问答能力，适合承担报告理解后的表达工作。然而，年检结论"
        "涉及数值阈值和法定标准，直接让模型自由生成存在读错限值、混淆标准版本、漏掉不合格项和编造条款"
        "等风险。因此，本课题需要把确定性判定与生成式解释分开处理，并让模型只在结构化事实和已检索条款"
        "范围内组织语言。",
    )

    add_heading(doc, "1.2 研究意义", level=2)
    add_body(
        doc,
        "应用层面，系统可帮助用户快速定位不合格项目和复检事项，减少专业术语造成的理解障碍。每条解释"
        "可以返回原报告位置和相应规则，既便于用户核对，也便于工作人员复核。系统输出保持“报告解读”"
        "边界，不根据有限字段推断具体故障部件，也不替代检测机构作出行政或技术判定。",
    )
    add_body(
        doc,
        "方法层面，本课题把文档信息抽取、规则推理、检索增强生成和事实校验组合到一个真实业务文档场景，"
        "研究如何降低生成式模型在数值和结论上的错误。与通用文档问答相比，年检报告解读要求项目级证据、"
        "标准条款版本和全部不合格项覆盖，这为领域可信生成提供了一组约束明确的问题。",
    )
    add_body(
        doc,
        "工程层面，课题覆盖报告解析、数据建模、后端服务、前端交互和系统测试，能够形成一套可运行的完整"
        "软件系统。通过对照实验分析各模块作用，可使毕业设计不止停留在界面展示或模型 API 调用。",
    )

    add_heading(doc, "1.3 研究目标与研究问题", level=2)
    add_body(
        doc,
        "本课题的总体目标是：给定一份版式不完全固定、可能为文本 PDF 或扫描图像的年检报告，系统能够恢复"
        "关键字段和项目记录，检验报告中的判定与规则计算结果是否一致，生成有证据支撑的通俗解释和复检"
        "提示，并对无法验证的内容明确拒答。围绕该目标，拟研究三个问题。",
    )
    add_bullet(doc, "（1）在版式不统一、扫描质量不稳定的条件下，如何设计领域 Schema 与抽取流程，提高关键字段以及“项目—数值—判定”对应关系的准确率？")
    add_bullet(doc, "（2）规则引擎、标准检索和证据校验能否降低大模型在年检解读中的数值错误、结论错误和无依据建议？")
    add_bullet(doc, "（3）与直接阅读原始报告相比，智能解读能否提高用户对不合格项和复检事项的理解正确率，并保持可接受的处理时延？")
    add_body(
        doc,
        "对应四个待验证假设：结构化抽取能提高项目与数值的配对准确率；规则约束能降低不合格结论错误率；"
        "检索与事实校验能降低无依据陈述和引用错误；低置信度人工确认能减少错误向下游传播。上述假设将在"
        "真实测试集和用户实验中验证，开题阶段不预设结论。",
    )

    add_heading(doc, "二、国内外研究现状")
    add_heading(doc, "2.1 文档理解与关键信息抽取", level=2)
    add_body(
        doc,
        "复杂报告理解通常包含文字识别、版面分析、表格重建、实体识别和关系抽取。LayoutLMv3 将文本、图像"
        "与版面位置统一建模，在表单理解、票据理解、文档视觉问答和版面分析等任务中验证了版面信息的"
        "作用[8]。LMDX 把文档信息抽取表达为大模型可执行任务，强调实体抽取结果与原文位置的对应[9]。"
        "这些工作说明，仅提取字符序列不足以处理表格密集的报告，字段位置和关系应作为一等数据保存。",
    )
    add_body(
        doc,
        "生成式信息抽取为少样本和跨模板处理提供了新路径。相关综述指出，大模型在通用信息抽取中仍受"
        "提示设计、结构约束和领域差异影响[10]。LLM-TKIE 针对非标准表格采用文字检测、OCR、语义推理和"
        "JSON 输出的组合路线，在无需任务专项微调的条件下验证了可行性[11]。其不足是主要评价抽取结果，"
        "没有覆盖年检的限值判定和复检解释。",
    )
    add_body(
        doc,
        "对本课题的直接启示有三点。首先，系统应为文本 PDF 保留文本坐标，为扫描件补充 OCR 坐标。"
        "其次，模型输出必须经过统一 Schema 和类型校验，单位、小数位和“符合/不符合”等字段要归一化。"
        "最后，低置信度字段不能继续用于自动生成确定性结论，而应进入用户确认或人工复核。",
    )

    add_heading(doc, "2.2 检索增强生成与幻觉控制", level=2)
    add_body(
        doc,
        "检索增强生成由 Lewis 等人系统提出，通过外部非参数记忆补充模型参数知识，使生成结果更具体、"
        "事实性更强，并改善知识更新和来源追踪[5]。后续综述从检索、生成和增强三个环节归纳了 RAG 的主要"
        "范式[6]。Self-RAG 进一步引入按需检索和自反思，使模型判断是否需要检索、证据是否相关以及生成"
        "是否有支持[7]。这说明可靠 RAG 不应只是固定召回若干段文本后拼接提示词。",
    )
    add_body(
        doc,
        "大模型幻觉研究从数据、模型和任务等角度讨论无依据内容的形成与评价[12]。HaluEval 通过问答、"
        "对话和摘要任务评测模型识别与生成幻觉的能力[13]。RAGAS 从上下文相关性、忠实性和答案相关性等"
        "维度评价 RAG 系统[14]。这些指标可用于早期筛选，但不能替代领域专家，因为“把不合格解释成合格”"
        "或“读错限值”属于高后果错误，普通语义相似度无法充分识别。",
    )
    add_body(
        doc,
        "本课题因此把报告结构化事实作为独立事实源，把标准条款作为解释依据，不把整份报告直接当作普通"
        "知识文本检索。检索时先按项目代码、标准版本和问题类型过滤，再做关键词与向量混合召回；生成后"
        "检查数字来源、条款引用和项目覆盖情况，无法通过校验时重试或拒答。",
    )

    add_heading(doc, "2.3 检验报告与汽车检测应用", level=2)
    add_body(
        doc,
        "检验报告本身已经成为信息抽取对象。工程建设现场检查报告研究使用图结构文本挖掘建立检查项与"
        "文本之间的关系[15]，说明将检验记录转为结构化数据后，可以支持统计、查询和规则分析。该工作"
        "与年检报告在表格结构上相似，但行业术语、判定规则和用户解释任务不同。",
    )
    add_body(
        doc,
        "汽车检测方向已有 CarAI 等工作，通过车辆照片识别属性、开展防欺诈检查并评估损伤[16]。其重点"
        "是视觉检测，输入不是行政或技术检验报告。工业紧固件检测研究则把视觉检测、知识检索和报告生成"
        "结合，通过两阶段检索增强生成提高报告与检测结果的对应关系[17]，说明“检测结果—知识检索—报告"
        "生成”的路线具有应用价值。",
    )
    add_body(
        doc,
        "在本次调研范围内，尚未发现专门面向中文机动车年检报告、同时处理表格抽取、法定规则核验和证据"
        "约束解释的成熟公开研究或数据集。该判断只适用于已检索资料，不能据此认为国内外绝对没有相近"
        "工作。现有方法分散在文档理解、检索增强、检验报告挖掘和汽车视觉检测等方向，为本课题提供了"
        "方法基础，但年检领域的数据规范、判定链路和评价方式仍需自行设计。",
    )

    add_heading(doc, "2.4 研究现状评述", level=2)
    add_table(
        doc,
        ["研究方向", "代表工作", "可借鉴内容", "与本课题的距离"],
        [
            ("文档理解", "LayoutLMv3、LMDX", "多模态版面建模、实体定位", "通常只输出字段，不处理年检判定"),
            ("信息抽取", "生成式 IE 综述、LLM-TKIE", "结构化 JSON、少样本跨模板", "缺少年检领域 Schema 与单位规则"),
            ("检索增强生成", "RAG、Self-RAG", "外部知识、来源追踪、自反思", "通用方法未约束法定限值和结论"),
            ("可信评测", "HaluEval、RAGAS", "忠实性、相关性和事实性指标", "需增加关键漏检和判定一致性"),
            ("行业应用", "检查报告挖掘、CarAI、紧固件报告", "检测结果结构化、知识检索、报告生成", "行业和输入类型不同"),
        ],
        widths=[2.7, 5.0, 5.4, 5.7],
        caption="表 1  相关研究与年检报告解读任务的差异",
        font_size=9.8,
    )
    add_body(
        doc,
        "综合来看，现有研究能够解决报告解析或自然语言生成中的部分问题，但尚未形成面向年检场景的完整"
        "可信链路。主要缺口包括：缺少中文年检报告字段与证据规范；抽取结果没有进一步参与限值判定；"
        "通用模型可能产生数值和标准版本幻觉；评价偏重文字相似性，缺少对关键错误和用户理解效果的衡量。",
    )

    add_heading(doc, "三、研究内容与拟解决的关键问题")
    add_heading(doc, "3.1 研究范围与对象", level=2)
    add_body(
        doc,
        "主实验对象为非营运小型、微型载客汽车的年检报告。第一阶段以 GB 38900—2020 安全技术检验报告"
        "为主要模板，排放检验报告作为可选模板纳入同一 Schema。GB/T 44500—2024 的新能源汽车运行安全"
        "性能检验报告用于验证规则可配置性和模块扩展能力。首版不追求覆盖所有车型和全部地区模板，而是"
        "在有限范围内把“抽取—判定—解释—追溯”链路做完整。",
    )
    add_body(
        doc,
        "系统面向两类使用角色。普通用户上传本人或经授权的报告，查看不合格项、通俗解释和复检提示；"
        "管理人员维护报告模板、项目字典、规则和标准知识库，检查低置信度识别与失败日志。系统不提供"
        "维修操作指导，不以报告内容替代现场拆检或故障诊断。",
    )

    add_heading(doc, "3.2 主要研究内容", level=2)
    add_body(
        doc,
        "（1）年检报告领域 Schema 与证据标注规范。统一车辆信息、报告信息、检验项目、实测值、单位、限值、"
        "报告判定、规则判定、页码、坐标、原文和置信度等字段。明确数值型、枚举型、文本型项目的表示方法，"
        "并区分已检验、不适用、缺项和无法识别四种状态。",
    )
    add_body(
        doc,
        "（2）面向多模板报告的表格抽取与字段对齐。对于文本 PDF，优先使用文本层和坐标；对于扫描件，联合"
        "OCR、表格结构恢复和规则约束抽取关键字段。以字段置信度和关键字段完整性触发用户确认，避免低质量"
        "识别结果直接进入规则引擎。",
    )
    add_body(
        doc,
        "（3）可配置的检验规则与冲突核验。按照项目建立上限、下限、区间、枚举、适用条件和项目依赖规则，"
        "以标准版本和地区配置区分不同规则集。系统分别保存报告判定和规则判定，两者不一致时标记“疑似冲突”，"
        "不自行修改原始报告结论。",
    )
    add_body(
        doc,
        "（4）证据约束的检索增强解释方法。将标准条款按项目与适用条件切分并标注版本，采用结构化过滤、"
        "关键词检索和向量检索的混合召回。大模型只接收已确认的结构化事实和检索片段，输出面向用户的分项"
        "解释、总体概述和复检清单。",
    )
    add_body(
        doc,
        "（5）解释结果的自动校验与人机协同。检查输出中的每个数值是否来自输入，每个条款引用是否存在，"
        "全部不合格项是否被覆盖，单位与标准版本是否一致。校验失败时重新生成；仍失败则降低表述确定性并"
        "提示人工复核。",
    )
    add_body(
        doc,
        "（6）系统实现与实验评价。完成报告上传、解析、确认、解读、问答和管理的 Web 系统，在脱敏数据上"
        "比较不同技术组合的抽取与解释效果，并通过用户任务测试理解正确率和完成时间。",
    )

    add_heading(doc, "3.3 关键问题与解决思路", level=2)
    add_body(
        doc,
        "第一，表格版式变化导致字段错配。拟采用模板识别与通用 Schema 相结合的方式：已知模板使用预定义"
        "区域和字段映射，未知模板先恢复行列结构，再由模型完成语义对齐；关键字段必须保留原文坐标并用"
        "确定性校验检查数值类型和单位。",
    )
    add_body(
        doc,
        "第二，大模型不能独立决定合格性。拟将数值比较、适用条件筛选和总体结论核对交给规则引擎。模型"
        "看到的输入是已经判定的结构化记录，只负责解释“为什么”和“下一步关注什么”，从职责边界上减少"
        "数值推理错误。",
    )
    add_body(
        doc,
        "第三，解释内容可能流畅但没有依据。拟使用受约束输出和生成后校验。输出采用固定结构，每个结论"
        "附带事实字段和条款编号；程序检查数值、引用与覆盖范围，必要时拒答。对于报告没有提供的信息，"
        "系统明确写“无法从本报告判断”。",
    )
    add_body(
        doc,
        "第四，真实报告难获取且涉及隐私。拟通过学院、合作检测站或校友单位取得书面授权，先完成不可逆"
        "脱敏再进入标注和实验。数据不足时，使用领域人员按真实模板构造的样例完成开发测试，但合成数据"
        "与真实测试集分开报告，不用合成结果替代真实场景结论。",
    )

    add_heading(doc, "3.4 拟形成的方法特色", level=2)
    add_body(
        doc,
        "本课题不以训练新的大模型为主要目标，而以领域约束和系统可靠性为重点。拟形成三点方法特色。"
        "一是将规则结论与报告结论并列保存，通过冲突提示保留原始事实；二是把页码、原文片段、项目代码、"
        "规则编号和标准条款组成项目级证据链；三是把字段置信度用于人机协同分流，研究其对关键错误传播"
        "和人工工作量的影响。这些内容需要通过消融实验和错误分析检验，不能仅凭系统可运行就宣称有效。",
    )

    add_heading(doc, "四、拟采用的技术路线与开发工具")
    add_heading(doc, "4.1 总体技术路线", level=2)
    add_body(
        doc,
        "系统采用“解析与结构化—规则判定—知识与生成—证据校验”的分层路线。报告进入系统后先完成页面"
        "标准化和版面解析，形成带坐标的文本块和表格；随后在领域 Schema 约束下抽取车辆信息与项目记录，"
        "低置信度字段进入人工确认；规则引擎根据标准版本和车辆条件完成判定；最后从知识库检索相应条款，"
        "由大模型生成受结构化事实约束的解释，并对输出进行事实与引用校验。",
    )
    build_figure()
    fig_para = doc.add_paragraph()
    fig_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fig_para.paragraph_format.space_before = Pt(4)
    fig_para.paragraph_format.space_after = Pt(4)
    fig_para.paragraph_format.keep_with_next = True
    fig_para.add_run().add_picture(str(FIGURE), width=Inches(6.25))
    caption = doc.add_paragraph()
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption.paragraph_format.space_after = Pt(5)
    run = caption.add_run("图 1  年检报告智能解读系统总体技术路线")
    set_run_font(run, FONT_BODY_CN, 10.5)

    add_heading(doc, "4.2 关键技术实现", level=2)
    add_body(
        doc,
        "报告解析层使用 PyMuPDF 读取文本 PDF 的文字、页码和坐标；对扫描页先做旋转校正、去噪和尺寸归一化，"
        "再调用 PaddleOCR 识别文字与表格。模板匹配模块根据标题、表头和页眉等稳定特征判断模板类别，若"
        "无法匹配则进入通用解析流程。解析结果统一保存为页面、文本块、表格单元格和图片区域四类对象。",
    )
    add_body(
        doc,
        "结构化抽取层先进行规则化候选定位，再使用支持中文和结构化输出的开源大模型补全字段映射。输出"
        "通过 Pydantic 数据模型校验类型、取值范围、单位和必填关系，不合格时附带错误信息重试一次。"
        "模型只生成字段候选，最终写入数据库前还要经过关键字段核对和置信度分流。",
    )
    add_body(
        doc,
        "规则层采用 Python 实现的轻量规则引擎，规则表使用 YAML 或数据库配置，包含项目代码、适用车型、"
        "检验方法、比较方向、限值、单位、标准版本和优先级。执行时先判断项目是否适用，再完成数值或枚举"
        "比较，最后根据全部项目结论生成系统总体结论。规则变更保留版本和生效日期，保证历史报告可复算。",
    )
    add_body(
        doc,
        "知识层将标准条款按“标准号—版本—项目代码—适用条件—条款正文”切分，生成关键词索引与向量索引。"
        "检索时先按项目和标准版本过滤，再采用 BM25 与向量相似度融合排序，返回条款编号、正文片段和来源。"
        "如果项目没有可检索条款，生成模块只能解释报告事实，不得补写标准要求。",
    )
    add_body(
        doc,
        "生成层采用结构化提示和固定 JSON 结果，内容包括不合格项、简要原因、依据编号、复检关注点和"
        "不确定性说明。校验器检查数值集合、引用编号、项目覆盖和禁用表述，再将 JSON 渲染为网页摘要。"
        "用户追问时只允许查询当前报告和已检索条款，超出证据范围的问题返回拒答模板。",
    )

    add_heading(doc, "4.3 核心数据结构", level=2)
    add_body(
        doc,
        "核心数据以“报告—项目记录—证据片段”三级组织。每条项目记录至少保存报告判定和系统判定两个字段，"
        "并保留识别置信度。表 2 给出主要字段，完整字段字典将在标注规范中维护。",
    )
    add_table(
        doc,
        ["字段组", "主要字段", "用途"],
        [
            ("报告信息", "report_id、模板类型、检验日期、标准版本", "分组、规则选择与追溯"),
            ("车辆信息", "车辆类型、能源类型、使用性质、里程、脱敏标识", "判断适用项目和实验分组"),
            ("项目记录", "项目代码、项目名称、实测值、单位、限值、报告判定、系统判定", "构成结构化事实"),
            ("证据信息", "页码、坐标、原文片段、rule_id、clause_id、置信度", "支持定位、复核与引用"),
            ("质量信息", "识别状态、校验状态、冲突原因、模型与规则版本", "错误分析和结果复现"),
        ],
        widths=[2.8, 8.1, 5.6],
        caption="表 2  年检报告核心数据字段",
        font_size=9.8,
    )

    add_heading(doc, "4.4 开发工具与运行环境", level=2)
    add_table(
        doc,
        ["层次", "拟采用工具", "用途"],
        [
            ("文档处理", "PyMuPDF、OpenCV、PaddleOCR", "文本与坐标读取、图像预处理、OCR 和表格识别"),
            ("模型服务", "中文开源大模型、Transformers、OpenAI 兼容接口", "结构化抽取、解释生成，支持本地部署和接口对照"),
            ("检索与规则", "BM25、中文向量模型、PostgreSQL + pgvector、PyYAML", "混合检索、向量存储和规则版本管理"),
            ("后端", "Python 3.11、FastAPI、SQLAlchemy、Pydantic", "接口、数据校验、任务调度和业务逻辑"),
            ("前端", "Vue 3、Vite、Element Plus、ECharts", "上传、确认、证据定位、解读展示和管理页面"),
            ("测试与部署", "pytest、Playwright、Docker Compose、Git", "单元测试、端到端测试、复现实验和部署"),
        ],
        widths=[2.5, 7.1, 6.9],
        caption="表 3  拟采用的开发工具与运行环境",
        font_size=9.8,
    )
    add_body(
        doc,
        "选择上述工具的原因是本科阶段可维护、组件之间接口清晰，并且能在普通教学计算机或单台实验服务器"
        "上完成原型。大模型优先本地部署，云端接口只用于对照实验；若使用云端服务，仅发送脱敏后的结构化"
        "片段，并在日志中记录模型版本和调用参数。",
    )

    add_heading(doc, "4.5 数据与实验方案", level=2)
    add_body(
        doc,
        "计划收集 100—300 份经授权的脱敏报告，保底完成 60—100 份，覆盖至少 3 种模板以及正常、超限、"
        "边界值、缺字段、倾斜和模糊等情况。至少 20% 的样本由两名标注者独立标注，分歧经第三方复核。"
        "数据按报告模板或检测机构分组划分训练、验证和测试，避免同一版式同时出现在训练集和测试集造成"
        "结果虚高。合成样例用于鲁棒性检查，与真实测试结果分开报告。",
    )
    add_table(
        doc,
        ["编号", "实验方案", "验证目的"],
        [
            ("B0", "多模态大模型直接读取报告并解释", "建立通用模型基线"),
            ("B1", "OCR + 文本大模型", "观察无结构化约束时的效果"),
            ("B2", "OCR + 结构化抽取 + 规则引擎", "验证确定性判定的作用"),
            ("B3", "B2 + 标准检索 + 证据约束生成 + 事实校验", "验证本课题完整方法"),
        ],
        widths=[1.8, 8.6, 6.1],
        caption="表 4  拟比较的基线方法",
        font_size=9.8,
    )
    add_body(
        doc,
        "抽取与判定采用字段精确匹配、Precision、Recall、F1、单元格准确率、项目—数值对应准确率、单项判定"
        "一致率、总体结论一致率和关键漏检率评价。生成质量采用陈述支持率、引用准确率、数值幻觉率和不合格"
        "项覆盖率评价。系统性能记录平均时延、P95 时延和资源占用；鲁棒性按模糊、倾斜、缺页、缺字段和边界值"
        "分组统计。",
    )
    add_body(
        doc,
        "用户实验拟设置“直接阅读原报告”和“阅读系统解读”两组任务，使用相同的报告与问题，比较不合格项"
        "识别正确率、复检事项回答正确率和完成时间，并记录理解难点。若条件允许，增加 15—20 名非专业用户，"
        "以配对样本方式分析结果；题目和材料需进行预测试，避免问题本身诱导答案。",
    )

    add_heading(doc, "五、系统拟实现的功能模块")
    add_body(
        doc,
        "系统以报告处理主线组织页面和接口。普通用户完成上传、校对、解读和问答，管理人员维护模板、规则、"
        "知识库和日志。表 5 给出首版模块及输出，开发中可根据数据情况压缩或扩展单个模块，但报告事实、"
        "规则判定和证据解释三条链路需要保持完整。",
    )
    add_table(
        doc,
        ["模块", "主要功能", "关键输出"],
        [
            ("账户与权限", "登录、角色区分、报告归属、访问日志", "用户权限和审计记录"),
            ("报告上传与预处理", "PDF/图片上传、格式检查、页面旋转、清晰度提示", "标准化页面和任务状态"),
            ("模板与结构化抽取", "模板识别、OCR、表格重建、字段映射、Schema 校验", "带坐标和置信度的 JSON"),
            ("低置信度确认", "标注可疑字段、原文联动定位、人工修正、重新校验", "确认后的结构化报告"),
            ("规则核验与证据链", "限值比较、适用条件、结论冲突、条款与原文绑定", "项目判定、总体判定和冲突提示"),
            ("智能解读与问答", "不合格项摘要、通俗原因、复检清单、限定范围追问", "有引用和拒答边界的说明"),
            ("规则与知识管理", "模板维护、项目字典、规则版本、标准条款导入和索引", "可配置的领域知识"),
            ("实验与日志管理", "标注结果、模型参数、错误统计、导出测试记录", "实验数据和错误分析材料"),
        ],
        widths=[3.1, 8.6, 4.8],
        caption="表 5  系统主要功能模块",
        font_size=9.6,
    )
    add_body(
        doc,
        "隐私与安全方面，进入系统前即删除姓名、身份证号、电话和住址；车牌号和车架号使用不可逆脱敏或"
        "本地 Token 映射；原图、识别结果、模型日志和实验数据分级存储。优先本地部署模型，云端调用只"
        "发送最小必要字段。页面不向未授权用户展示原始报告，下载、修改和删除操作写入审计日志。",
    )

    add_heading(doc, "六、可行性分析与风险控制")
    add_heading(doc, "6.1 技术可行性", level=2)
    add_body(
        doc,
        "本课题所需技术均有成熟组件。OCR、文档解析、规则匹配、向量检索和 Web 开发均可采用开源工具，"
        "大语言模型负责的是受约束的任务，不需要从零训练基础模型。系统采用分层结构，可先完成文本 PDF"
        "和单一模板的最小可运行版本，再逐步加入扫描件、未知模板和问答功能。",
    )
    add_body(
        doc,
        "研究工作量主要集中在领域数据整理、表格关系恢复、规则抽取和评价设计上。将范围限定为小型载客"
        "汽车和有限模板后，本科阶段的开发、实验和论文工作量处于可控范围。每层模块均可单独测试，能够"
        "在系统尚未完全集成时发现并修正问题。",
    )

    add_heading(doc, "6.2 数据与进度可行性", level=2)
    add_body(
        doc,
        "数据是本课题最主要的不确定因素。开题后优先联系学院合作单位、检测站和校友单位，准备数据用途"
        "说明、授权书和脱敏流程。若无法在第一个月取得足量真实报告，将先用公开报告式样和领域人员构造"
        "的样例完成系统原型，同时继续扩大真实数据来源。论文中会分别报告真实集和合成集，避免用合成"
        "样例掩盖领域泛化问题。",
    )
    add_body(
        doc,
        "进度按阶段成果管理。每周记录代码、数据和实验变化，每两周与导师确认一次范围与问题。若某一模块"
        "延期，优先保证结构化抽取、规则判定、证据解释和基线实验，界面美化与扩展车型放到后续迭代。",
    )

    add_heading(doc, "6.3 主要风险与应对", level=2)
    add_table(
        doc,
        ["风险", "影响", "应对措施"],
        [
            ("真实报告不足", "无法完成有代表性的领域实验", "提前联系合作单位；准备授权与脱敏模板；真实集与合成集分开报告"),
            ("OCR 表格错位", "数值与项目错配并影响判定", "保留坐标；模板约束；关键字段置信度分流；交叉核对单位和行号"),
            ("标准版本或地区规则变化", "解释依据与当地执行要求不一致", "规则、条款和模板均记录版本与生效日期；提供管理员更新流程"),
            ("模型幻觉", "错误解释、虚假条款或建议", "规则独立判定；只输入已确认事实；引用校验、覆盖检查和拒答"),
            ("隐私与数据泄漏", "产生合规风险", "先行脱敏；本地模型优先；最小化传输；分级权限和审计日志"),
            ("范围过大", "各车型和模板都做不深", "首版限定车型与模板；先完成一条端到端链路，再按数据扩展"),
        ],
        widths=[3.4, 5.8, 7.3],
        caption="表 6  主要风险与控制措施",
        font_size=9.6,
    )

    add_heading(doc, "七、进度安排")
    add_body(
        doc,
        "按 2026 年 11 月至 2027 年 5 月安排阶段工作，最终节点以学院和指导教师通知为准。计划以每两周"
        "可检查的产出推动开发，避免到最后阶段集中补实验和论文。",
    )
    add_table(
        doc,
        ["阶段", "时间", "主要任务", "阶段成果"],
        [
            ("开题与数据准备", "2026.11", "确认范围、联系数据、整理标准与模板、定义 Schema", "开题修订稿、字段字典、数据授权和脱敏方案"),
            ("报告解析原型", "2026.12", "文本 PDF/图像解析、OCR、表格恢复、模板匹配", "1—2 种模板的结构化抽取原型"),
            ("规则与知识库", "2027.01", "项目规则、标准条款切分、证据链、冲突核验", "可复算的规则模块和知识库初版"),
            ("解释与系统集成", "2027.02—03 上", "混合检索、受约束生成、事实校验、Web 界面", "可完成上传到解读的 MVP"),
            ("评价与迭代", "2027.03 下—04 上", "基线对照、消融、用户实验、错误分析", "实验数据、统计结果和问题修正记录"),
            ("论文撰写", "2027.04", "整理方法、系统、实验和案例，完成论文初稿", "毕业论文初稿"),
            ("修改与答辩准备", "2027.05", "导师反馈、复现实验、格式检查、答辩材料", "论文定稿、系统演示和答辩 PPT"),
        ],
        widths=[3.3, 3.2, 7.0, 6.3],
        caption="表 7  毕业设计进度安排",
        font_size=9.4,
    )

    add_heading(doc, "八、预期成果")
    add_body(
        doc,
        "预期形成一套可运行的机动车年检报告智能解读 Web 系统，支持报告上传、结构化抽取、人工确认、规则"
        "核验、证据化解释和范围受限问答。系统输出每个不合格项的原因、依据和复检关注点，并能显示报告原文"
        "和标准条款来源。",
    )
    add_body(
        doc,
        "研究材料方面，预期形成年检报告字段字典与标注规范、脱敏样例集、规则配置说明、基线对照和消融实验"
        "结果、错误分析报告以及毕业论文。论文重点讨论结构化抽取、规则核验和证据校验分别对关键错误率与"
        "用户理解效果的影响，不以界面展示代替实验结论。",
    )
    add_body(
        doc,
        "系统边界将是“帮助理解报告、定位事实和提示复检方向”，不替代检测机构判定，不从报告推断具体故障，"
        "也不提供影响车辆安全的维修操作。对于报告中缺少、无法识别或规则冲突的内容，系统明确标注不确定"
        "性并建议人工复核。",
    )

    add_heading(doc, "参考文献")
    references = [
        "[1] 国家市场监督管理总局, 国家标准化管理委员会. GB 38900—2020 机动车安全技术检验项目和方法[S]. 北京: 中国标准出版社, 2020.",
        "[2] 生态环境部, 国家市场监督管理总局. GB 18285—2018 汽油车污染物排放限值及测量方法（双怠速法及简易工况法）[S]. 北京: 中国环境出版社, 2018.",
        "[3] 生态环境部, 国家市场监督管理总局. GB 3847—2018 柴油车污染物排放限值及测量方法（自由加速法及加载减速法）[S]. 北京: 中国环境出版社, 2018.",
        "[4] 国家市场监督管理总局, 国家标准化管理委员会. GB/T 44500—2024 新能源汽车运行安全性能检验规程[S]. 北京: 中国标准出版社, 2024.",
        "[5] LEWIS P, PEREZ E, PIKTUS A, et al. Retrieval-augmented generation for knowledge-intensive NLP tasks[C]//Advances in Neural Information Processing Systems 33. 2020: 9459-9474.",
        "[6] GAO Y, XIONG Y, GAO X, et al. Retrieval-augmented generation for large language models: A survey[EB/OL]. arXiv:2312.10997, 2023.",
        "[7] ASAI A, WU Z, WANG Y, et al. Self-RAG: Learning to retrieve, generate, and critique through self-reflection[EB/OL]. arXiv:2310.11511, 2023.",
        "[8] HUANG Y, LV T, CUI L, et al. LayoutLMv3: Pre-training for document AI with unified text and image masking[C]//Proceedings of the 30th ACM International Conference on Multimedia. 2022: 4083-4091.",
        "[9] PEROT V, KANG K, LUISIER F, et al. LMDX: Language model-based document information extraction and localization[C]//Findings of the Association for Computational Linguistics: ACL 2024. 2024.",
        "[10] XU D, CHEN W, PENG W, et al. Large language models for generative information extraction: A survey[J]. Frontiers of Computer Science, 2024, 18: 186357.",
        "[11] HU R, YANG Y, LIU S, et al. Large language model driven transferable key information extraction mechanism for nonstandardized tables[J]. Scientific Reports, 2025.",
        "[12] JI Z, LEE N, FRIESKE R, et al. Survey of hallucination in natural language generation[J]. ACM Computing Surveys, 2023, 55(12): 1-38.",
        "[13] LI J, CHENG X, ZHAO X, et al. HaluEval: A large-scale hallucination evaluation benchmark for large language models[C]//Proceedings of EMNLP 2023. 2023.",
        "[14] ES S, JAMES J, ESPINOSA-ANKE L, et al. RAGAS: Automated evaluation of retrieval augmented generation[EB/OL]. arXiv:2309.15217, 2023.",
        "[15] LIU M, LUO X, WANG G, et al. Intelligent information extraction from government on-site inspection reports of construction projects: A graph-based text mining approach[J]. Advanced Engineering Informatics, 2023, 58: 102172.",
        "[16] CHETPRAYOON P, TASANANGAM S, TIRUMALASETTY G, et al. CarAI: Car inspection with artificial intelligence[C]//Proceedings of the 2024 International Conference on Multimedia Retrieval. 2024.",
        "[17] HUNG K J, LAI P W, WU B F, et al. Knowledge-grounded nut inspection and report generation via two-stage retrieval-augmented language models[J]. IEEE Access, 2026.",
    ]
    for ref in references:
        paragraph = doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        fmt = paragraph.paragraph_format
        fmt.left_indent = Pt(24)
        fmt.first_line_indent = Pt(-24)
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(3)
        fmt.line_spacing = 1.25
        run = paragraph.add_run(ref)
        set_run_font(run, FONT_BODY_CN, 10.5)

    note = doc.add_paragraph()
    note.paragraph_format.space_before = Pt(10)
    note.paragraph_format.space_after = Pt(0)
    note.paragraph_format.line_spacing = 1.25
    run = note.add_run("说明：标准与论文资料状态核对于 2026 年 10 月。正式提交前应根据学院模板复核参考文献格式，并向指导教师和检测机构确认当地实际执行的年检项目、标准版本及报告模板。")
    set_run_font(run, FONT_BODY_CN, 9.5, color=RGBColor(64, 64, 64))

    props = doc.core_properties
    props.title = "基于大语言模型的机动车年检报告智能解读系统设计与实现开题报告"
    props.subject = "毕业设计（论文）开题报告"
    props.keywords = "机动车年检；大语言模型；检索增强生成；文档信息抽取；规则引擎"
    props.author = ""
    props.last_modified_by = ""

    set_update_fields(doc)
    doc.save(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    build_document()
