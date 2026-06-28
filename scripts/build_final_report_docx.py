# -*- coding: utf-8 -*-
"""生成课程最终 Word 报告，关联本项目的数据图、网页截图和本地 HTML 成果。"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


# 路径配置集中放在这里，便于后续替换文件名。
ROOT = Path(__file__).resolve().parent
OUTPUT_DOCX = ROOT / "AI开发者调查可视化分析_最终报告_线上链接版.docx"

REPORT_TITLE = "当 AI 敲响每个程序员的门"
REPORT_SUBTITLE = "基于 2025 Stack Overflow 开发者调查的可视化分析"
COURSE_NAME = "信息分析与可视化课程作业"

BLUE = RGBColor(46, 116, 181)
DARK_BLUE = RGBColor(31, 77, 120)
NAVY = RGBColor(11, 37, 69)
GRAY = RGBColor(95, 101, 112)
LIGHT_FILL = "F4F6F9"
TABLE_FILL = "F4F6F9"

FIGURES = [
    (
        "report_webpage_cover.png",
        "图 1  最终网页展示首页截图。网页采用长页面叙事结构，把数据背景、AI 使用、信任、职业焦虑和总结洞察串联起来。",
    ),
    (
        "01_ai_use_bar.png",
        "图 2  AI 工具使用频率分布。该图用于说明 AI 已经进入职业开发者的日常工作场景。",
    ),
    (
        "08_age_daily_ai_line.png",
        "图 3  不同年龄组每日使用 AI 工具的比例。该图用于观察 AI 采用率的年龄差异。",
    ),
    (
        "09_devtype_daily_ai_dot.png",
        "图 4  不同开发岗位每日使用 AI 工具的比例。该图用于比较不同职业角色的采用情况。",
    ),
    (
        "04_ai_trust_bar.png",
        "图 5  开发者对 AI 输出准确性的信任程度分布。该图用于说明“使用”并不等于“完全信任”。",
    ),
    (
        "06_ai_use_trust_heatmap.png",
        "图 6  AI 使用频率与信任程度热力图。颜色越深代表该组合人数越多。",
    ),
    (
        "05_ai_threat_bar.png",
        "图 7  开发者对 AI 是否构成职业威胁的态度分布。",
    ),
    (
        "26_age_trust_threat_bubble.png",
        "图 8  年龄组在“信任程度—职业威胁感”空间中的分布，气泡大小代表样本量。",
    ),
    (
        "27_salary_aiuse_violin.png",
        "图 9  不同 AI 使用频率群体的薪资分布。该图用于观察 AI 使用与收入分布之间的关系。",
    ),
    (
        "22_agent_impact_likert.png",
        "图 10  开发者对 AI Agent 正向影响的态度分布。",
    ),
    (
        "23_agent_challenges_likert.png",
        "图 11  开发者对 AI Agent 当前挑战的态度分布。",
    ),
]

HTML_LINKS = [
    ("最终网页展示", "https://1844278557.github.io/ai-developer-survey-visualization/", "完整长网页成果，适合课堂展示或答辩演示。"),
    ("GitHub 仓库", "https://github.com/1844278557/ai-developer-survey-visualization", "网页源码与发布位置。"),
]


def set_run_font(run, name: str = "Calibri", east_asia: str = "Microsoft YaHei", size: float | None = None,
                 color: RGBColor | None = None, bold: bool | None = None, italic: bool | None = None) -> None:
    """统一设置中英文字体、字号和颜色。"""
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:ascii"), name)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), name)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia)
    if size is not None:
        run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = color
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def set_paragraph_spacing(paragraph, before: float = 0, after: float = 8, line: float = 1.333) -> None:
    """统一设置段落间距和行距。"""
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = line


def set_cell_shading(cell, fill: str) -> None:
    """设置表格单元格底色。"""
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top: int = 80, bottom: int = 80, start: int = 120, end: int = 120) -> None:
    """设置表格单元格内边距，避免文字贴边。"""
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in {"top": top, "bottom": bottom, "start": start, "end": end}.items():
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_table_widths(table, widths: list[int]) -> None:
    """设置表格固定宽度，保证 Word 渲染稳定。"""
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(sum(widths)))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "120")
    tbl_ind.set(qn("w:type"), "dxa")

    grid = table._tbl.tblGrid
    if grid is None:
        grid = OxmlElement("w:tblGrid")
        table._tbl.insert(0, grid)
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)

    for row in table.rows:
        for idx, width in enumerate(widths):
            cell = row.cells[idx]
            cell.width = width
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(width))
            tc_w.set(qn("w:type"), "dxa")
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)


def add_hyperlink(paragraph, text: str, target: Path | str) -> None:
    """在段落中加入可点击的网页链接。"""
    uri = target.resolve().as_uri() if isinstance(target, Path) else target
    rel_id = paragraph.part.relate_to(
        uri,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), rel_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(underline)
    new_run.append(r_pr)
    text_node = OxmlElement("w:t")
    text_node.text = text
    new_run.append(text_node)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_body_paragraph(doc: Document, text: str, bold_prefix: str | None = None) -> None:
    """添加普通正文段落，可选加粗开头短语。"""
    p = doc.add_paragraph()
    set_paragraph_spacing(p)
    if bold_prefix and text.startswith(bold_prefix):
        first = p.add_run(bold_prefix)
        set_run_font(first, bold=True)
        rest = p.add_run(text[len(bold_prefix):])
        set_run_font(rest)
    else:
        run = p.add_run(text)
        set_run_font(run)


def add_caption(doc: Document, text: str) -> None:
    """添加图片说明文字。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=2, after=10, line=1.167)
    run = p.add_run(text)
    set_run_font(run, size=9.5, color=GRAY, italic=True)


def add_figure(doc: Document, filename: str, caption: str, width: float = 6.15) -> None:
    """插入项目图片并添加说明。"""
    path = ROOT / filename
    if not path.exists():
        add_body_paragraph(doc, f"【图片预留位置】{filename}")
        add_caption(doc, caption)
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before=4, after=2, line=1.0)
    run = p.add_run()
    run.add_picture(str(path), width=Inches(width))
    add_caption(doc, caption)


def add_heading(doc: Document, text: str, level: int = 1) -> None:
    """添加带统一样式的标题。"""
    p = doc.add_paragraph(style=f"Heading {level}")
    p.text = text
    if level == 1:
        p.paragraph_format.page_break_before = False
    for run in p.runs:
        set_run_font(run, size=16 if level == 1 else 13 if level == 2 else 12,
                     color=BLUE if level in (1, 2) else DARK_BLUE, bold=True)


def add_callout(doc: Document, title: str, text: str) -> None:
    """添加浅色提示框，突出核心结论或说明。"""
    table = doc.add_table(rows=1, cols=1)
    set_table_widths(table, [9360])
    cell = table.cell(0, 0)
    set_cell_shading(cell, LIGHT_FILL)
    p = cell.paragraphs[0]
    set_paragraph_spacing(p, before=3, after=3, line=1.25)
    r1 = p.add_run(title)
    set_run_font(r1, size=11, color=NAVY, bold=True)
    r2 = p.add_run(f" {text}")
    set_run_font(r2, size=11, color=NAVY)
    doc.add_paragraph()


def configure_document(doc: Document) -> None:
    """设置页面、正文样式、标题样式和页脚。"""
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    normal.font.size = Pt(11)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.line_spacing = 1.333

    for style_name, size, color, before, after in [
        ("Heading 1", 16, BLUE, 18, 10),
        ("Heading 2", 13, BLUE, 12, 6),
        ("Heading 3", 12, DARK_BLUE, 8, 4),
    ]:
        style = doc.styles[style_name]
        style.font.name = "Calibri"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        style.font.size = Pt(size)
        style.font.color.rgb = color
        style.font.bold = True
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.line_spacing = 1.208

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer.add_run("信息分析与可视化课程作业 | 2025 Stack Overflow Developer Survey 可视化分析")
    set_run_font(run, size=9, color=GRAY)


def add_cover(doc: Document) -> None:
    """生成报告封面。"""
    for _ in range(5):
        doc.add_paragraph()

    kicker = doc.add_paragraph()
    kicker.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(kicker, after=14, line=1.0)
    r = kicker.add_run(COURSE_NAME)
    set_run_font(r, size=12, color=BLUE, bold=True)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(title, after=8, line=1.15)
    r = title.add_run(REPORT_TITLE)
    set_run_font(r, size=28, color=NAVY, bold=True)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(subtitle, after=22, line=1.15)
    r = subtitle.add_run(REPORT_SUBTITLE)
    set_run_font(r, size=15, color=GRAY)

    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(meta, after=5, line=1.2)
    r = meta.add_run("姓名：__________    学号：__________    日期：__________")
    set_run_font(r, size=11, color=GRAY)

    source = doc.add_paragraph()
    source.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(source, after=34, line=1.2)
    r = source.add_run("数据来源：Stack Overflow Developer Survey 2025")
    set_run_font(r, size=10.5, color=GRAY, italic=True)

    add_callout(
        doc,
        "报告定位：",
        "本报告用于说明项目的选题背景、数据处理、可视化设计和主要发现；完整交互效果通过配套 HTML 网页展示。",
    )
    doc.add_page_break()


def add_project_table(doc: Document) -> None:
    """添加项目基本信息表。"""
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    set_table_widths(table, [2400, 6960])
    headers = table.rows[0].cells
    headers[0].text = "项目要素"
    headers[1].text = "说明"
    for cell in headers:
        set_cell_shading(cell, TABLE_FILL)
        for p in cell.paragraphs:
            set_paragraph_spacing(p, after=2, line=1.167)
            for run in p.runs:
                set_run_font(run, bold=True, color=NAVY)

    rows = [
        ("研究对象", "职业开发者对 AI 工具、AI Agent、信任程度和职业影响的态度。"),
        ("样本规模", "报告网页中使用 23,542+ 名受访开发者样本，覆盖 170+ 个国家和地区。"),
        ("数据处理", "从原始问卷中筛选职业开发者，处理缺失值和异常值，并整理 AI 使用、信任、威胁感等关键字段。"),
        ("成果形式", "Jupyter Notebook、静态图片、交互式 HTML 图表和最终长网页展示。"),
    ]
    for label, value in rows:
        cells = table.add_row().cells
        cells[0].text = label
        cells[1].text = value
        for cell in cells:
            for p in cell.paragraphs:
                set_paragraph_spacing(p, after=2, line=1.167)
                for run in p.runs:
                    set_run_font(run, size=10.5)
    doc.add_paragraph()


def add_links_table(doc: Document) -> None:
    """添加线上成果链接表。"""
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    set_table_widths(table, [2100, 3000, 4260])
    headers = table.rows[0].cells
    for idx, text in enumerate(["成果名称", "线上链接", "用途说明"]):
        headers[idx].text = text
        set_cell_shading(headers[idx], TABLE_FILL)
    for cell in headers:
        for p in cell.paragraphs:
            set_paragraph_spacing(p, after=2, line=1.167)
            for run in p.runs:
                set_run_font(run, bold=True, color=NAVY)

    for name, path, desc in HTML_LINKS:
        cells = table.add_row().cells
        cells[0].text = name
        cells[2].text = desc
        link_para = cells[1].paragraphs[0]
        add_hyperlink(link_para, "打开链接", path)
        for cell in cells:
            for p in cell.paragraphs:
                set_paragraph_spacing(p, after=2, line=1.167)
                for run in p.runs:
                    set_run_font(run, size=9.5)
    doc.add_paragraph()


def build_report() -> None:
    """按课程报告结构生成完整 Word 文档。"""
    doc = Document()
    configure_document(doc)
    doc.core_properties.title = f"{REPORT_TITLE}：{REPORT_SUBTITLE}"
    doc.core_properties.subject = "信息分析与可视化课程最终报告"
    doc.core_properties.author = ""
    doc.core_properties.comments = "由项目数据、图片和网页成果自动整理生成。"
    doc.core_properties.created = datetime.now()

    add_cover(doc)

    add_heading(doc, "一、摘要", 1)
    add_body_paragraph(
        doc,
        "本项目基于 2025 Stack Overflow Developer Survey 公开数据，围绕职业开发者如何使用 AI、如何信任 AI、是否担忧 AI 带来的职业影响展开可视化分析。项目从原始问卷数据中筛选职业开发者样本，清洗并整理与 AI 相关的核心字段，最终形成 23 个可视化图表和一个可交互的长网页展示。"
    )
    add_body_paragraph(
        doc,
        "报告的核心观点是：AI 工具已经进入开发者的日常工作，但开发者对 AI 的态度并不是单纯的接受或拒绝，而是在使用频率、信任程度、职业焦虑和人类判断力之间形成了明显分化。"
    )

    add_heading(doc, "二、选题背景与研究目标", 1)
    add_body_paragraph(
        doc,
        "随着生成式 AI 和 AI Agent 进入软件开发流程，开发者的工作方式正在发生变化。代码生成、调试、测试、文档撰写等任务都开始受到 AI 影响。因此，本项目选择“AI 与开发者”作为分析主题，希望通过大规模问卷数据观察行业变化，而不是只依赖个别案例或主观感受。"
    )
    add_body_paragraph(doc, "本项目主要回答四个问题：")
    for item in [
        "开发者目前使用 AI 工具的程度如何？",
        "高频使用 AI 是否意味着更高的信任？",
        "开发者是否认为 AI 会成为职业威胁？",
        "在 AI 时代，人类开发者的优势主要体现在哪里？",
    ]:
        p = doc.add_paragraph(item, style="List Bullet")
        set_paragraph_spacing(p, after=4, line=1.208)
        for run in p.runs:
            set_run_font(run)

    add_heading(doc, "三、数据来源与处理", 1)
    add_project_table(doc)
    add_body_paragraph(
        doc,
        "数据处理主要包括五步：读取原始调查数据，筛选职业开发者样本，统一缺失值和弱信息值，删除关键字段缺失或明显异常的记录，最后根据分析需要生成“每日使用 AI 比例”“信任程度分组”“职业威胁感比例”等衍生指标。这样处理后，图表之间可以围绕同一条主线展开，结果也更容易解释。"
    )

    add_heading(doc, "四、最终网页与可视化设计", 1)
    add_body_paragraph(
        doc,
        "最终网页采用故事型长页面结构，而不是简单罗列图表。页面按照“数据背景—AI 使用—AI 信任—职业焦虑—未来能力—总结洞察”的顺序组织，让读者能够顺着问题一步步理解数据。"
    )
    add_figure(doc, "report_webpage_cover.png", FIGURES[0][1], width=6.2)
    add_body_paragraph(
        doc,
        "静态图主要用于报告阅读，例如柱状图、折线图、点图、热力图、箱线图、气泡图和 Likert 图；交互图主要用于网页展示，例如国家地图、桑基图和旭日图。网页已发布为线上链接，提交报告时不再依赖本地 HTML 文件。"
    )
    add_links_table(doc)

    add_heading(doc, "五、主要发现", 1)
    add_heading(doc, "5.1 AI 工具已经进入开发者日常工作", 2)
    add_body_paragraph(
        doc,
        "从整体使用频率看，AI 工具已经不再是少数人的尝试，而是许多职业开发者日常工作的一部分。网页中的总体统计显示，超过半数职业开发者已将 AI 工具纳入工作流程。"
    )
    add_figure(doc, FIGURES[1][0], FIGURES[1][1])
    add_body_paragraph(
        doc,
        "进一步看年龄和岗位差异，年轻开发者的日常使用率更高，但不同年龄段之间的差距并不是绝对的。岗位方面，AI/ML 工程师、前端开发者等角色的日常使用比例更突出，说明 AI 采纳程度与具体工作内容密切相关。"
    )
    add_figure(doc, FIGURES[2][0], FIGURES[2][1])
    add_figure(doc, FIGURES[3][0], FIGURES[3][1])

    add_heading(doc, "5.2 使用 AI 不等于完全信任 AI", 2)
    add_body_paragraph(
        doc,
        "开发者虽然大量使用 AI，但并不代表他们完全信任 AI 输出。多数人的态度更接近“部分信任”：在常规任务中愿意使用，但在关键决策或复杂问题上仍然需要人工判断。"
    )
    add_figure(doc, FIGURES[4][0], FIGURES[4][1])
    add_body_paragraph(
        doc,
        "热力图显示，使用频率和信任程度之间存在明显联系。高频使用者的信任分布更偏向高分侧，说明使用经验可能会提升信任，也可能是本来更信任 AI 的人更愿意高频使用。这里不能简单判断因果关系，但可以说明二者存在稳定关联。"
    )
    add_figure(doc, FIGURES[5][0], FIGURES[5][1])

    add_heading(doc, "5.3 职业焦虑存在，但不是主流态度", 2)
    add_body_paragraph(
        doc,
        "关于“AI 是否会成为职业威胁”，数据并没有呈现出普遍恐慌。最终网页中的统计显示，仅 14.8% 的开发者认为 AI 构成职业威胁，超过六成受访者明确表示不认同。"
    )
    add_figure(doc, FIGURES[6][0], FIGURES[6][1])
    add_body_paragraph(
        doc,
        "不过，职业焦虑并不是平均分布的。年龄、经验和使用程度都会影响开发者对 AI 的感受。气泡图显示，不同年龄组在“信任程度—威胁感”空间中呈现不同位置，说明开发者面对 AI 时的心态与个人职业阶段有关。"
    )
    add_figure(doc, FIGURES[7][0], FIGURES[7][1])
    add_body_paragraph(
        doc,
        "薪资分布图则提示，AI 使用并不只发生在某一个收入群体中。高频 AI 用户的薪资中位数并不低，但分布更分散，说明 AI 工具已经渗透到不同层次的开发者群体。"
    )
    add_figure(doc, FIGURES[8][0], FIGURES[8][1])

    add_heading(doc, "5.4 AI Agent 的价值被认可，但挑战也很清晰", 2)
    add_body_paragraph(
        doc,
        "相比通用 AI 工具，AI Agent 的深度采用仍处在早期阶段。开发者认可它在自动化流程、提升效率和辅助任务执行方面的潜力，但也对安全性、可靠性、幻觉问题和可控性保持谨慎。"
    )
    add_figure(doc, FIGURES[9][0], FIGURES[9][1])
    add_figure(doc, FIGURES[10][0], FIGURES[10][1])

    add_heading(doc, "六、结论", 1)
    add_callout(
        doc,
        "核心结论：",
        "AI 工具的普及已经成为事实，但真正值得关注的是开发者群体内部的分化：谁在高频使用，谁更信任，谁更焦虑，以及哪些任务仍然更依赖人类判断。",
    )
    add_body_paragraph(
        doc,
        "从可视化结果看，AI 对开发者工作的影响不是单一方向的。它一方面提高了部分任务的效率，另一方面也促使开发者重新理解自己的能力边界。对开发者来说，关键问题不只是“AI 会不会替代人”，而是如何理解 AI 的能力、限制和适用场景。"
    )
    add_body_paragraph(
        doc,
        "本项目的价值在于把大规模问卷数据转化为更容易阅读和展示的图表故事。通过 Word 报告和 HTML 网页两种形式，读者既可以快速了解分析结论，也可以在交互网页中进一步查看具体图表。"
    )
    add_body_paragraph(
        doc,
        "需要说明的是，本项目数据来自问卷调查，反映的是受访者自我报告的使用情况和态度，因此结论更适合描述开发者群体的整体趋势，不宜直接等同于所有开发者的真实行为。"
    )

    doc.save(OUTPUT_DOCX)


if __name__ == "__main__":
    build_report()
