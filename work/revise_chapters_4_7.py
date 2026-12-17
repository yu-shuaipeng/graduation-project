from __future__ import annotations

import shutil
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path(r"C:\Users\Administrator\Desktop\毕设")
SOURCE = ROOT / "修改.docx"
OUTPUT = ROOT / "修改_第4至7章修订版.docx"
FIGURE3 = ROOT / "智能解读系统流程图.png"

CN_BODY = "宋体"
CN_HEAD = "黑体"
LATIN = "Times New Roman"
BLACK = RGBColor(0, 0, 0)
GRAY = RGBColor(89, 89, 89)
BLUE = "1F4E79"
PALE_BLUE = "EDF4F8"
BORDER = "D9D9D9"


def set_run_font(run, cn_font=CN_BODY, size=12, bold=False, color=BLACK):
    run.font.name = LATIN
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), LATIN)
    rfonts.set(qn("w:hAnsi"), LATIN)
    rfonts.set(qn("w:eastAsia"), cn_font)


def body(doc, text, after=4):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Pt(24)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(after)
    set_run_font(p.add_run(text), size=12)
    return p


def heading(doc, text, level):
    p = doc.add_heading(level=level)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(12 if level == 1 else 9 if level == 2 else 7)
    p.paragraph_format.space_after = Pt(6 if level == 1 else 4 if level == 2 else 3)
    size = 16 if level == 1 else 14 if level == 2 else 12
    set_run_font(p.add_run(text), cn_font=CN_HEAD, size=size, bold=True)
    return p


def list_item(doc, text, marker):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Pt(24)
    p.paragraph_format.first_line_indent = Pt(-24)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    set_run_font(p.add_run(f"{marker} {text}"), size=12)
    return p


def caption(doc, text, keep_with_next=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = keep_with_next
    set_run_font(p.add_run(text), size=10.5)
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
    node = OxmlElement("w:tblHeader")
    node.set(qn("w:val"), "true")
    tr_pr.append(node)


def set_row_no_split(row):
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def add_table(doc, headers, rows, widths, keep_together=True):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    set_repeat_header(table.rows[0])
    for i, (header, width) in enumerate(zip(headers, widths)):
        cell = table.rows[0].cells[i]
        cell.width = Cm(width)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cell)
        shade_cell(cell, BLUE)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.keep_with_next = keep_together
        set_run_font(p.add_run(header), cn_font=CN_HEAD, size=9.5, bold=True, color=RGBColor(255, 255, 255))
    for r_idx, values in enumerate(rows, start=1):
        row = table.add_row()
        set_row_no_split(row)
        for c_idx, (value, width) in enumerate(zip(values, widths)):
            cell = row.cells[c_idx]
            cell.width = Cm(width)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)
            if r_idx % 2 == 0:
                shade_cell(cell, PALE_BLUE)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx == 0 or len(value) <= 16 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.keep_with_next = keep_together and r_idx < len(rows)
            set_run_font(p.add_run(value), size=9.5)
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(2)
    set_run_font(spacer.add_run(""), size=3)
    return table


def delete_from_heading(doc, prefix):
    body_element = doc.element.body
    children = list(body_element.iterchildren())
    start_index = None
    for idx, child in enumerate(children):
        if child.tag == qn("w:p"):
            texts = child.xpath(".//w:t/text()")
            text = "".join(texts)
            if text.startswith(prefix):
                start_index = idx
                break
    if start_index is None:
        raise ValueError(f"未找到章节：{prefix}")
    for child in children[start_index:]:
        if child.tag == qn("w:sectPr"):
            continue
        body_element.remove(child)


def fix_existing_text(doc):
    for p in doc.paragraphs:
        if p.text.strip() == "毕业设计（论文）调研报告":
            for run in p.runs:
                run.text = ""
            p.add_run("毕业设计（论文）开题报告")
            for run in p.runs:
                set_run_font(run, cn_font=CN_HEAD, size=16, bold=True)
        if "字段和数值对错位" in p.text:
            for run in p.runs:
                run.text = run.text.replace("字段和数值对错位", "字段和数值错位")


def build():
    shutil.copy2(SOURCE, OUTPUT)
    doc = Document(OUTPUT)
    fix_existing_text(doc)
    delete_from_heading(doc, "四、拟采用的技术路线与开发工具")

    heading(doc, "四、拟采用的技术路线与开发工具", 1)
    body(
        doc,
        "前文已经说明，系统需要把复杂报告转成可靠数据，再由规则完成合格性判断，最后由大模型依据报告事实和标准条款生成解释。为保证各环节职责清楚，本课题不采用“大模型直接读取报告并给出全部结论”的方式，而是采用受约束的流水线。",
    )

    heading(doc, "4.1 总体技术路线", 2)
    body(
        doc,
        "系统分为感知层、结构化层和认知层。感知层负责读取报告版面、表格和文字；结构化层负责把单元格对齐为统一 Schema，并对低置信度字段进行确认；认知层负责规则判定、标准条款检索、解释生成和证据校验。总体流程如图 3 所示。",
    )
    pic = doc.add_paragraph()
    pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic.paragraph_format.space_before = Pt(4)
    pic.paragraph_format.space_after = Pt(4)
    pic.paragraph_format.keep_with_next = True
    pic.add_run().add_picture(str(FIGURE3), width=Cm(15.2))
    caption(doc, "图 3  年检报告智能解读系统流程图")
    body(doc, "各层的主要任务如下：")
    list_item(doc, "文本 PDF 使用 PyMuPDF 读取文字层与坐标；扫描件先进行旋转、透视和清晰度校正，再调用表格识别模型获取单元格文本、坐标与置信度。", "1.")
    list_item(doc, "通过模板特征和字段映射把识别结果转换为统一 Schema，并校验字段类型、单位、取值范围和必填关系。", "2.")
    list_item(doc, "规则判定模块按照车型、燃料类型、标准版本和适用条件选择项目及限值，分别保存报告判定与系统判定。", "3.")
    list_item(doc, "按项目与标准版本检索条款，大模型只使用已确认的结构化事实和检索片段生成解释。", "4.")
    list_item(doc, "检查数值来源、引用有效性、不合格项覆盖和单位一致性；失败时重试，仍失败则拒答或转人工复核。", "5.")

    heading(doc, "4.1.1 表格识别方案", 3)
    body(
        doc,
        "首选 PaddleOCR 的 PP-Structure 或 PaddleOCR-VL 作为感知层基线。前者能够完成版面分析和表格结构恢复，后者更适合倾斜、拍照、反光和扫描畸变等输入。系统通过统一适配接口调用识别服务，以便替换模型或接口而不影响后续 Schema。",
    )
    body(
        doc,
        "TATR + OCR 作为对比方案。TATR 负责表格结构和单元格边界，OCR 负责文字识别，需要额外完成坐标对齐。该方案用于比较复杂表头、合并单元格和低质量扫描件上的识别效果，同时必须设置单元格重叠、文字位置和置信度校验，以控制两个模型串联产生的误差。",
    )
    body(
        doc,
        "多模态大模型不作为主要识别通道。只有当专用识别结果置信度较低或已知模板持续错位时，才用于局部二次识别；同时将其作为端到端基线，用真实样本判断专用模型与大模型直接读取的差异。非必要情况下不从零训练检测器。",
    )

    heading(doc, "4.1.2 大模型与流程编排", 3)
    body(
        doc,
        "规则判定与语言生成必须分离。限值比较、适用条件筛选和总体结论由规则判定模块完成，大模型只负责解释已确认的判定结果。检索和生成阶段使用 BM25 与向量检索召回标准条款，再依据固定 JSON 结构输出不合格项、原因、复检关注方向和引用编号。",
    )
    body(
        doc,
        "LangChain 用于封装模型、检索和校验工具，LangGraph 用于编排处理步骤、失败重试和人工确认分支。若固定顺序足以完成任务，也可以使用普通服务流程实现，不把 Agent 本身作为创新点。无论采用哪种编排方式，模型都不能修改原始报告、限值或规则判定结果。",
    )

    heading(doc, "4.2 核心数据结构", 2)
    body(
        doc,
        "系统按“报告—项目记录—证据片段”三级组织数据，主要字段如表 2 所示。报告原文、规则结论和模型解释分别保存，保证任一环节出现问题时仍可回到原始证据。",
    )
    caption(doc, "表 2  年检报告核心数据字段", keep_with_next=True)
    add_table(
        doc,
        ["字段组", "主要内容", "用途"],
        [
            ("报告信息", "报告编号、模板类型、检验日期、标准版本", "模板适配、规则选择和追溯"),
            ("车辆信息", "车辆类型、能源类型、使用性质、里程", "判断适用项目和实验分组"),
            ("项目记录", "项目代码、实测值、单位、限值、报告判定、系统判定", "构成结构化事实和规则输入"),
            ("证据信息", "页码、坐标、原文片段、规则编号、条款编号、置信度", "支持定位、复核和引用"),
            ("质量信息", "识别状态、校验状态、冲突原因、模型与规则版本", "错误分析和结果复现"),
        ],
        [3.5, 6.0, 6.1],
    )

    heading(doc, "4.3 开发工具", 2)
    body(doc, "开发工具按处理层次划分，具体用途如表 3 所示。", after=3)
    caption(doc, "表 3  开发工具与运行环境", keep_with_next=True)
    add_table(
        doc,
        ["层次", "主要工具", "用途"],
        [
            ("报告感知", "PyMuPDF、OpenCV、PaddleOCR PP-Structure/PaddleOCR-VL、TATR", "读取文本、校正图像、识别表格结构与单元格"),
            ("结构化处理", "Python、Pydantic、JSON Schema", "字段映射、类型校验和异常值检查"),
            ("规则与检索", "规则表、BM25、中文向量模型、PostgreSQL/pgvector", "合格性判定、标准条款检索和证据存储"),
            ("模型与编排", "中文开源大模型、Transformers、LangChain、LangGraph", "受约束生成、工具调用和流程状态管理"),
            ("系统实现", "FastAPI、SQLAlchemy、Vue 3、Element Plus", "后端接口、业务数据管理和 Web 界面"),
            ("测试部署", "pytest、Playwright、Docker Compose、Git", "单元测试、端到端测试、部署和版本管理"),
        ],
        [3.0, 7.1, 5.5],
    )
    body(
        doc,
        "模型优先本地部署，外部模型或识别 API 只用于对照实验和低置信度复核。调用外部服务时仅上传脱敏数据，并记录模型版本、调用时间和处理结果。",
    )

    heading(doc, "4.4 数据与实验", 2)
    body(
        doc,
        "计划收集 100—300 份经授权的脱敏报告，保底完成 60—100 份，覆盖至少 3 种模板以及正常、超限、边界值、缺字段和模糊样本。至少 20% 的样本由两名标注者独立标注，数据按模板或检测机构分组划分，真实集与构造集分开报告。",
    )
    body(doc, "实验设置识别方案比较和系统整体对照，具体基线如表 4 所示。", after=3)
    caption(doc, "表 4  实验基线方法", keep_with_next=True)
    add_table(
        doc,
        ["编号", "方法", "验证目的"],
        [
            ("B0", "多模态大模型直接读取并解释", "建立端到端模型基线"),
            ("B1", "PaddleOCR + 文本大模型", "检验成熟识别方案与语义抽取效果"),
            ("B1T", "TATR + OCR + 文本大模型", "比较不同表格结构识别方案"),
            ("B2", "PaddleOCR + 结构化抽取 + 规则判定", "验证确定性规则的作用"),
            ("B3", "B2 + 标准检索 + 证据约束生成 + 事实校验", "验证本课题完整方法"),
        ],
        [3.5, 6.0, 6.1],
    )
    body(
        doc,
        "识别与抽取采用单元格准确率、行结构准确率、字段 F1 和项目—数值对应准确率评价；规则判定采用判定一致率和关键漏检率评价；生成质量采用引用准确率、陈述支持率和数值幻觉率评价。系统记录平均时延、P95 时延和资源占用。",
    )
    body(
        doc,
        "用户实验拟招募 15—20 名非专业用户，设置直接阅读报告和阅读系统解读两组任务，比较不合格项识别、复检事项回答的正确率与完成时间，并记录主要理解困难。题目和材料需预先测试，避免问题本身诱导答案。",
    )

    chapter5_heading = heading(doc, "五、系统功能模块", 1)
    chapter5_heading.paragraph_format.page_break_before = True
    heading(doc, "5.1 功能设计", 2)
    body(doc, "系统围绕“上传—确认—判定—解释—追溯”处理主线设置功能模块，具体如表 5 所示。", after=3)
    caption(doc, "表 5  系统主要功能模块", keep_with_next=True)
    add_table(
        doc,
        ["模块", "主要功能", "关键输出"],
        [
            ("账户与权限", "登录、角色区分、报告归属和访问日志", "权限与审计记录"),
            ("报告上传与预处理", "PDF/图片上传、格式检查、旋转校正和清晰度提示", "标准化页面与任务状态"),
            ("模板与结构化抽取", "模板识别、表格识别、字段映射和 Schema 校验", "带坐标与置信度的结构化报告"),
            ("低置信度确认", "标记可疑字段、联动原文、人工修正和重新校验", "经确认的字段与证据"),
            ("规则核验与证据链", "限值比较、适用条件、结论冲突和条款绑定", "项目判定、总体判定与冲突提示"),
            ("智能解读与问答", "条款检索、受限生成、不合格项摘要和复检提示", "带引用和拒答边界的说明"),
            ("规则与知识管理", "模板、项目字典、规则版本和标准条款管理", "可配置的领域规则与知识"),
            ("实验与日志管理", "标注结果、模型参数、错误统计和测试记录导出", "实验数据与错误分析材料"),
        ],
        [3.5, 6.0, 6.1],
    )

    heading(doc, "5.2 隐私与输出边界", 2)
    body(
        doc,
        "姓名、身份证号、电话和住址在进入系统前删除，车牌号和车架号进行不可逆脱敏或本地 Token 映射。外部 API 只接收脱敏页面；原始报告、识别结果、模型日志和实验数据分级存储，并对下载、修改和删除操作记录审计日志。",
    )
    body(
        doc,
        "系统输出只用于帮助理解报告。所有解释需区分报告原文、规则结论和模型表述；对于无法识别、证据不足或判定冲突的内容，系统不作确定性推断，并提示人工复核。",
    )

    heading(doc, "六、可行性与进度安排", 1)
    heading(doc, "6.1 可行性", 2)
    body(
        doc,
        "报告解析、表格识别、规则判定、向量检索和 Web 开发均有成熟组件，大模型承担的是受约束的解释任务，不需要从零训练基础模型。系统采用分层结构，可先完成文本 PDF 和单一模板的最小闭环，再扩展扫描件、未知模板和问答功能。",
    )
    body(
        doc,
        "数据是项目的主要外部条件。开题后优先联系学院合作单位、检测站和校友单位，准备数据用途说明、授权书与脱敏流程。若首月无法取得足量真实报告，将使用公开报告式样和领域人员构造的样例完成原型，同时继续扩展真实数据。",
    )
    body(
        doc,
        "真实集与合成集分别报告，不用合成结果替代真实场景结论。开发按双周检查推进，若模块延期，优先保证结构化抽取、规则判定、证据解释和基线实验。",
    )

    heading(doc, "6.2 主要风险", 2)
    body(doc, "课题实施中的主要风险及应对措施如表 6 所示。", after=3)
    caption(doc, "表 6  主要风险与应对措施", keep_with_next=True)
    add_table(
        doc,
        ["风险", "应对措施"],
        [
            ("真实报告不足", "提前联系合作检测站；准备授权与脱敏方案；真实集和合成集分开报告"),
            ("表格结构识别错位", "保留坐标；模板约束；置信度分流；核对单位和行号"),
            ("TATR 与 OCR 坐标对齐失败", "校验单元格重叠和文字位置；低置信度结果交给多模态模型复核"),
            ("标准或地区规则变化", "规则、模板和条款记录版本及生效日期"),
            ("模型幻觉", "规则独立判定；受约束输入；校验引用、数值和项目覆盖；必要时拒答"),
            ("隐私或数据泄漏", "先行脱敏；优先本地处理；最小化传输；分级权限与审计日志"),
            ("研究范围过大", "研究面向机动车，首版实验限定车型和模板，完成闭环后再扩展"),
        ],
        [4.2, 11.4],
    )

    progress_heading = heading(doc, "6.3 进度安排", 2)
    progress_heading.paragraph_format.page_break_before = True
    body(doc, "毕业设计进度如表 7 所示，最终节点以学院和指导教师通知为准。", after=3)
    caption(doc, "表 7  毕业设计进度安排", keep_with_next=True)
    add_table(
        doc,
        ["时间", "主要任务", "阶段成果"],
        [
            ("2026.11", "确认范围、联系数据、定义 Schema", "字段字典、授权与脱敏方案"),
            ("2026.12", "PaddleOCR 试点、TATR 对比、模板匹配", "1—2 种模板的识别与抽取原型"),
            ("2027.01", "规则判定、标准知识库、证据链", "可复算的判定模块"),
            ("2027.02—03 上", "混合检索、受约束生成、Web 集成", "可完整演示的最小系统"),
            ("2027.03 下—04 上", "基线对照、消融、用户实验和错误分析", "实验数据与统计结果"),
            ("2027.04", "整理系统与实验，完成论文初稿", "毕业论文初稿"),
            ("2027.05", "修改论文、复现实验、准备答辩", "论文定稿、系统和答辩材料"),
        ],
        [3.5, 6.0, 6.1],
    )

    heading(doc, "七、预期成果", 1)
    body(
        doc,
        "预期完成一套可运行的机动车年检报告智能解读系统，能够展示不合格项目、实测值与限值、判定依据、原文位置和复检关注点，并对无法验证的内容给出不确定性提示。",
    )
    list_item(doc, "可运行的机动车年检报告智能解读 Web 系统。", "•")
    list_item(doc, "年检报告字段字典、标注规范和脱敏样例集。", "•")
    list_item(doc, "规则配置、基线对照、消融实验和错误分析材料。", "•")
    list_item(doc, "毕业论文及系统演示材料。", "•")

    set_update_fields(doc)
    props = doc.core_properties
    props.title = "基于大语言模型的机动车年检报告智能解读系统设计与实现"
    props.subject = "毕业设计（论文）开题报告"
    props.author = ""
    props.last_modified_by = ""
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
    build()
