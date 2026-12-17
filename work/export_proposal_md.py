from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph


ROOT = Path(r"C:\Users\Administrator\Desktop\毕设")
SOURCE = ROOT / "基于大语言模型的机动车年检报告智能解读系统开题报告.docx"
OUTPUT = ROOT / "开题报告.md"


def escape_cell(value: str) -> str:
    return value.replace("|", r"\|").replace("\n", "<br>").strip()


def table_to_markdown(table: Table) -> str:
    rows = []
    for row in table.rows:
        values = []
        previous = None
        for cell in row.cells:
            text = cell.text.strip()
            if cell._tc is previous:
                continue
            previous = cell._tc
            values.append(escape_cell(text))
        if values:
            rows.append(values)
    if not rows:
        return ""
    width = max(len(row) for row in rows)
    rows = [row + [""] * (width - len(row)) for row in rows]
    header = rows[0]
    body = rows[1:]
    lines = [
        "| " + " | ".join(header) + " |",
        "| " + " | ".join(["---"] * width) + " |",
    ]
    lines.extend("| " + " | ".join(row) + " |" for row in body)
    return "\n".join(lines)


doc = Document(SOURCE)
blocks = []
table_index = 0

for child in doc.element.body.iterchildren():
    if child.tag == qn("w:p"):
        paragraph = Paragraph(child, doc)
        text = paragraph.text.strip()
        if text == "毕业设计（论文）开题报告" or text == "开题报告":
            continue
        if paragraph.style.name == "Title":
            blocks.append(f"# {text}")
            blocks.append("> 毕业设计（论文）开题报告")
            continue
        if paragraph.style.name == "Heading 1":
            blocks.append(f"## {text}")
            continue
        if paragraph.style.name == "Heading 2":
            blocks.append(f"### {text}")
            continue
        has_image = bool(child.xpath(".//a:blip"))
        if has_image:
            blocks.append("![图 1 年检报告智能解读系统总体技术路线](work/technical_route.png)")
            continue
        if text:
            if text.startswith("说明："):
                blocks.append(f"> {text}")
            else:
                blocks.append(text)
    elif child.tag == qn("w:tbl"):
        table = Table(child, doc)
        if table_index == 0:
            blocks.append(
                "\n".join(
                    [
                        "**基本信息**",
                        "",
                        "- 学院：____________",
                        "- 专业：计算机专业",
                        "- 学生姓名：____________",
                        "- 学号：____________",
                        "- 指导教师：____________",
                        "- 职称：____________",
                        "- 完成日期：2026 年 10 月",
                    ]
                )
            )
        else:
            blocks.append(table_to_markdown(table))
        table_index += 1

clean_blocks = []
for block in blocks:
    block = block.strip()
    if block and (not clean_blocks or clean_blocks[-1] != block):
        clean_blocks.append(block)

OUTPUT.write_text("\n\n".join(clean_blocks) + "\n", encoding="utf-8")
print(OUTPUT)
