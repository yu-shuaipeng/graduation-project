from __future__ import annotations

import shutil
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path(r"C:\Users\Administrator\Desktop\毕设")
SOURCE = ROOT / "修改_第4至7章修订版.docx"
OUTPUT = ROOT / "修改_第4至7章技术路线简化版.docx"
FIGURE = ROOT / "通用技术路线示意图.png"

REG = r"C:\Windows\Fonts\msyh.ttc"
BOLD = r"C:\Windows\Fonts\msyhbd.ttc"
INK = "#1F2937"
GRAY = "#657480"
LINE = "#D6DEE6"
BLUE = "#315F82"
PALE_BLUE = "#EEF4F8"
ORANGE = "#B66B2A"
PALE_ORANGE = "#FBF2E9"
GREEN = "#2D7658"
PALE_GREEN = "#ECF5F0"
RED = "#B7443A"
PALE_RED = "#FBEDEC"


def make_figure():
    width, height = 3200, 760
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)

    def font(size, bold=False):
        return ImageFont.truetype(BOLD if bold else REG, size)

    def center_text(box, text, text_font, fill=INK, spacing=8):
        x, y, w, h = box
        draw.multiline_text(
            (x + w / 2, y + h / 2),
            text,
            font=text_font,
            fill=fill,
            anchor="mm",
            align="center",
            spacing=spacing,
        )

    def rounded(box, fill, outline, width_px=3, radius=18):
        x, y, w, h = box
        draw.rounded_rectangle(
            (x, y, x + w, y + h),
            radius=radius,
            fill=fill,
            outline=outline,
            width=width_px,
        )

    def arrow(x1, y1, x2, y2, color=BLUE):
        draw.line((x1, y1, x2, y2), fill=color, width=4)
        draw.polygon([(x2, y2), (x2 - 16, y2 - 9), (x2 - 16, y2 + 9)], fill=color)

    draw.text((110, 55), "年检报告智能解读系统总体技术路线", font=font(58, True), fill=INK)
    draw.line((110, 165, 3090, 165), fill=LINE, width=2)

    steps = [
        ("报告输入", "PDF、扫描图片", BLUE, PALE_BLUE),
        ("文档解析", "识别版面、表格和工作量", BLUE, "white"),
        ("信息抽取", "提取项目、数值、限值和证据", BLUE, "white"),
        ("结构校验", "统一 Schema 并处理低置信度", ORANGE, PALE_ORANGE),
        ("判定与依据", "规则判定、标准条款检索", ORANGE, PALE_ORANGE),
        ("解释与校验", "生成解释并核对证据", GREEN, PALE_GREEN),
    ]
    x_start, y, box_w, box_h, gap = 110, 255, 445, 230, 42
    for i, (title, detail, accent, fill) in enumerate(steps):
        x = x_start + i * (box_w + gap)
        rounded((x, y, box_w, box_h), fill, accent)
        draw.ellipse((x + 22, y + 22, x + 64, y + 64), outline=accent, width=3)
        center_text((x + 22, y + 22, 42, 42), str(i + 1), font(23, True), accent, 0)
        draw.text((x + 80, y + 25), title, font=font(31, True), fill=accent)
        center_text((x + 20, y + 105, box_w - 40, 95), detail, font(23), GRAY)
        if i < len(steps) - 1:
            arrow(x + box_w + 5, y + box_h / 2, x + box_w + gap - 8, y + box_h / 2)

    center_text(
        (110, 590, 2980, 80),
        "具体模型、接口和检索方案将结合样例测试与开发进度确定",
        font(24),
        GRAY,
        0,
    )
    image.save(FIGURE, quality=96)


def set_run_font(run, size=12, bold=False, color=RGBColor(0, 0, 0), cn="宋体"):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:eastAsia"), cn)


def replace_paragraph_text(p, text, size=12, bold=False, cn="宋体"):
    for run in list(p.runs):
        run._r.getparent().remove(run._r)
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, cn=cn)


def replace_cell_text(cell, text):
    p = cell.paragraphs[0]
    for run in list(p.runs):
        run._r.getparent().remove(run._r)
    run = p.add_run(text)
    set_run_font(run, size=9.5)


def replace_figure(doc):
    paras = list(doc.paragraphs)
    caption_index = next(i for i, p in enumerate(paras) if p.text.strip().startswith("图 3"))
    image_index = None
    for i in range(caption_index - 1, -1, -1):
        if paras[i]._p.xpath(".//a:blip"):
            image_index = i
            break
    if image_index is None:
        raise ValueError("未找到图 3 图片段落")

    old_image_p = paras[image_index]
    caption_p = paras[caption_index]
    new_image_p = doc.add_paragraph()
    new_image_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    new_image_p.paragraph_format.space_before = Pt(4)
    new_image_p.paragraph_format.space_after = Pt(4)
    new_image_p.paragraph_format.keep_with_next = True
    new_image_p.add_run().add_picture(str(FIGURE), width=Cm(15.2))
    caption_p._p.addprevious(new_image_p._p)
    old_image_p._p.getparent().remove(old_image_p._p)


def main():
    make_figure()
    shutil.copy2(SOURCE, OUTPUT)
    doc = Document(OUTPUT)

    for p in doc.paragraphs:
        text = p.text.strip()
        if text == "毕业设计（论文）调研报告":
            replace_paragraph_text(p, "毕业设计（论文）开题报告", size=16, bold=True, cn="黑体")
        elif text.startswith("四、拟采用的技术路线与开发工具"):
            replace_paragraph_text(p, "四、拟采用的技术路线与开发工具", size=16, bold=True, cn="黑体")
        elif "具体选型和对比见 4.1 节" in text:
            replace_paragraph_text(
                p,
                text.replace("具体选型和对比见 4.1 节", "具体识别方式将结合样例测试后确定"),
            )
        elif "LangChain/LangGraph" in text:
            new_text = text.replace("由 LangChain/LangGraph 编排的解读 Agent", "在受约束的解读流程中")
            new_text = new_text.replace("由 LangChain/LangGraph 编排、结合 RAG 检索的解读 Agent", "结合受控检索的解读流程")
            new_text = new_text.replace("解读流程中 生成", "解读流程中生成")
            replace_paragraph_text(p, new_text)

    # Remove residual orchestration wording in the research overview.
    for p in doc.paragraphs:
        if "LangChain" in p.text or "LangGraph" in p.text:
            text = p.text.replace("本课题用 LangChain 统一封装大模型与工具调用，用 LangGraph 把", "本课题拟通过流程编排把")
            text = text.replace("编排成可执行的解读 Agent", "组织为受控的解读流程")
            replace_paragraph_text(p, text)

    replace_figure(doc)

    # Make the development-tool section intentionally provisional.
    for p in doc.paragraphs:
        if p.text.strip() == "4.3 开发工具":
            replace_paragraph_text(p, "4.3 候选开发工具", size=14, bold=True, cn="黑体")
        elif p.text.strip() == "开发工具按处理层次划分，具体用途如表 3 所示。":
            replace_paragraph_text(
                p,
                "下表列出候选工具及其用途，具体模型和接口将在样例测试后确定。",
            )
        elif p.text.strip().startswith("表 3"):
            replace_paragraph_text(p, "表 3  候选开发工具与运行环境", size=10.5)
        elif p.text.strip() == "系统围绕“上传—确认—判定—解释—追溯”处理主线设置功能模块，具体如表 5 所示。":
            replace_paragraph_text(
                p,
                "系统围绕“上传—确认—判定—解释—追溯”处理主线设置功能模块，具体如表 4 所示。",
            )
        elif p.text.strip() == "表 5  系统主要功能模块":
            replace_paragraph_text(p, "表 4  系统主要功能模块", size=10.5)
        elif p.text.strip() == "课题实施中的主要风险及应对措施如表 6 所示。":
            replace_paragraph_text(p, "课题实施中的主要风险及应对措施如表 5 所示。")
        elif p.text.strip() == "表 6  主要风险与应对措施":
            replace_paragraph_text(p, "表 5  主要风险与应对措施", size=10.5)
        elif p.text.strip() == "五、系统功能模块":
            p.paragraph_format.page_break_before = False

    for table in doc.tables:
        header = [c.text.strip() for c in table.rows[0].cells]
        if header[:3] == ["层次", "主要工具", "用途"]:
            replace_cell_text(table.rows[1].cells[1], "PDF 解析、OCR、表格结构识别工具（待样例测试后确定）")
            replace_cell_text(table.rows[2].cells[1], "Python、Pydantic、JSON Schema")
            replace_cell_text(table.rows[3].cells[1], "关系数据库、关键词检索、向量检索")
            replace_cell_text(table.rows[4].cells[1], "中文大语言模型、流程编排框架（按需采用）")
            replace_cell_text(table.rows[5].cells[1], "FastAPI、SQLAlchemy、Vue 3、Element Plus")
            replace_cell_text(table.rows[6].cells[1], "pytest、Playwright、Docker Compose、Git")

    # Add a qualification sentence to 4.1 so the report does not overcommit.
    paras = list(doc.paragraphs)
    anchor_index = None
    for i, p in enumerate(paras):
        if p.text.strip() == "5. 检查数值来源、引用有效性、不合格项覆盖和单位一致性；失败时重试，仍失败则拒答或转人工复核。":
            anchor_index = i
            break
    if anchor_index is None:
        raise ValueError("未找到 4.1 技术路线末项")
    note = doc.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    note.paragraph_format.first_line_indent = Pt(24)
    note.paragraph_format.line_spacing = 1.5
    note.paragraph_format.space_after = Pt(4)
    set_run_font(
        note.add_run("上述内容描述阶段性技术路线。具体识别模型、检索方式和模型调用方案暂不固定，将在样例试跑和导师确认后进一步明确。"),
        size=12,
    )
    paras[anchor_index]._p.addnext(note._p)

    set_update_fields(doc)
    doc.save(OUTPUT)
    print(OUTPUT)


def set_update_fields(doc):
    settings = doc.settings.element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = OxmlElement("w:updateFields")
        settings.append(update)
    update.set(qn("w:val"), "true")


if __name__ == "__main__":
    main()
