from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUTPUT_DIR = Path("docs")
OUTPUT_PATH = OUTPUT_DIR / "仓管智能体使用说明书.docx"

FONT_LATIN = "Calibri"
FONT_EAST_ASIA = "Microsoft YaHei"

BLUE = RGBColor(46, 116, 181)
DARK_BLUE = RGBColor(31, 77, 120)
INK = RGBColor(38, 50, 47)
MUTED = RGBColor(91, 104, 99)
LIGHT_BLUE = "E8EEF5"
LIGHT_GRAY = "F2F4F7"
GREEN_FILL = "DFF0E8"
AMBER_FILL = "F6EAD8"
ROSE_FILL = "F6DFDD"
WHITE = "FFFFFF"
BORDER = "DADCE0"

DXA_PER_INCH = 1440
CONTENT_WIDTH_DXA = 9360
TABLE_INDENT_DXA = 120


def set_run_font(run, size=None, bold=None, color=None, italic=None):
    run.font.name = FONT_LATIN
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), FONT_LATIN)
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), FONT_LATIN)
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT_EAST_ASIA)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color is not None:
        run.font.color.rgb = color


def set_style_font(style, size=None, color=None, bold=None):
    font = style.font
    font.name = FONT_LATIN
    font.element.rPr.rFonts.set(qn("w:ascii"), FONT_LATIN)
    font.element.rPr.rFonts.set(qn("w:hAnsi"), FONT_LATIN)
    font.element.rPr.rFonts.set(qn("w:eastAsia"), FONT_EAST_ASIA)
    if size is not None:
        font.size = Pt(size)
    if color is not None:
        font.color.rgb = color
    if bold is not None:
        font.bold = bold


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.find(qn("w:tcMar"))
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for edge, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        tag = qn(f"w:{edge}")
        node = tc_mar.find(tag)
        if node is None:
            node = OxmlElement(f"w:{edge}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_cell_text(cell, text, bold=False, color=INK, size=10.5, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.15
    if align is not None:
        p.alignment = align
    run = p.add_run(str(text))
    set_run_font(run, size=size, bold=bold, color=color)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    set_cell_margins(cell)


def set_table_borders(table, color=BORDER, size="6"):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = borders.find(qn(f"w:{edge}"))
        if node is None:
            node = OxmlElement(f"w:{edge}")
            borders.append(node)
        node.set(qn("w:val"), "single")
        node.set(qn("w:sz"), size)
        node.set(qn("w:space"), "0")
        node.set(qn("w:color"), color)


def set_table_geometry(table, widths_dxa, indent_dxa=TABLE_INDENT_DXA):
    table.autofit = False
    tbl = table._tbl
    tbl_pr = tbl.tblPr

    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:type"), "dxa")
    tbl_w.set(qn("w:w"), str(sum(widths_dxa)))

    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:type"), "dxa")
    tbl_ind.set(qn("w:w"), str(indent_dxa))

    grid = tbl.tblGrid
    if grid is None:
        grid = OxmlElement("w:tblGrid")
        tbl.insert(0, grid)
    for child in list(grid):
        grid.remove(child)
    for width in widths_dxa:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)

    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            width = widths_dxa[min(idx, len(widths_dxa) - 1)]
            cell.width = Inches(width / DXA_PER_INCH)
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:type"), "dxa")
            tc_w.set(qn("w:w"), str(width))
            set_cell_margins(cell)


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragraph.add_run("第 ")
    set_run_font(run, size=9, color=MUTED)
    field_begin = OxmlElement("w:fldChar")
    field_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    field_end = OxmlElement("w:fldChar")
    field_end.set(qn("w:fldCharType"), "end")
    run = paragraph.add_run()
    run._r.append(field_begin)
    run._r.append(instr)
    run._r.append(field_end)
    run = paragraph.add_run(" 页")
    set_run_font(run, size=9, color=MUTED)


def configure_document(doc):
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    styles = doc.styles
    normal = styles["Normal"]
    set_style_font(normal, size=11, color=INK)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.25

    for style_name, size, color, before, after in (
        ("Heading 1", 16, BLUE, 18, 10),
        ("Heading 2", 13, BLUE, 14, 7),
        ("Heading 3", 12, DARK_BLUE, 10, 5),
    ):
        style = styles[style_name]
        set_style_font(style, size=size, color=color, bold=True)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True
        style.paragraph_format.line_spacing = 1.25

    for style_name in ("List Bullet", "List Number"):
        style = styles[style_name]
        set_style_font(style, size=11, color=INK)
        style.paragraph_format.left_indent = Inches(0.375)
        style.paragraph_format.first_line_indent = Inches(-0.188)
        style.paragraph_format.space_after = Pt(4)
        style.paragraph_format.line_spacing = 1.25


def add_para(doc, text="", style=None, size=None, bold=None, color=INK, align=None, after=None):
    p = doc.add_paragraph(style=style)
    if text:
        run = p.add_run(text)
        set_run_font(run, size=size, bold=bold, color=color)
    if align is not None:
        p.alignment = align
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    return p


def add_heading(doc, text, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    run = p.add_run(text)
    if level == 1:
        set_run_font(run, size=16, bold=True, color=BLUE)
    elif level == 2:
        set_run_font(run, size=13, bold=True, color=BLUE)
    else:
        set_run_font(run, size=12, bold=True, color=DARK_BLUE)
    return p


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    run = p.add_run(text)
    set_run_font(run, size=11, color=INK)
    return p


def add_number(doc, text):
    p = doc.add_paragraph(style="List Number")
    run = p.add_run(text)
    set_run_font(run, size=11, color=INK)
    return p


def add_note_box(doc, title, body, fill=LIGHT_GRAY):
    table = doc.add_table(rows=1, cols=1)
    set_table_geometry(table, [CONTENT_WIDTH_DXA])
    set_table_borders(table, color="E1E5EA", size="4")
    set_repeat_table_header(table.rows[0])
    cell = table.cell(0, 0)
    set_cell_shading(cell, fill)
    set_cell_margins(cell, top=120, bottom=120, start=160, end=160)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(title)
    set_run_font(r, size=10.5, bold=True, color=DARK_BLUE)
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.line_spacing = 1.2
    r2 = p2.add_run(body)
    set_run_font(r2, size=10.5, color=INK)
    add_para(doc, "", after=3)


def add_kv_table(doc, rows, widths=(2400, 6960), header=None):
    total_rows = len(rows) + (1 if header else 0)
    table = doc.add_table(rows=total_rows, cols=2)
    set_table_geometry(table, list(widths))
    set_table_borders(table)
    set_repeat_table_header(table.rows[0])
    row_offset = 0
    if header:
        merged = table.rows[0].cells[0].merge(table.rows[0].cells[1])
        set_cell_shading(merged, LIGHT_BLUE)
        set_cell_text(merged, header, bold=True, color=DARK_BLUE, size=10.5)
        row_offset = 1
    for i, (label, value) in enumerate(rows, start=row_offset):
        set_cell_shading(table.cell(i, 0), LIGHT_GRAY)
        set_cell_text(table.cell(i, 0), label, bold=True, color=DARK_BLUE, size=10)
        set_cell_text(table.cell(i, 1), value, color=INK, size=10)
    add_para(doc, "", after=4)
    return table


def add_matrix_table(doc, headers, rows, widths, header_fill=LIGHT_BLUE):
    table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    set_table_geometry(table, widths)
    set_table_borders(table)
    set_repeat_table_header(table.rows[0])
    for idx, header in enumerate(headers):
        cell = table.cell(0, idx)
        set_cell_shading(cell, header_fill)
        set_cell_text(cell, header, bold=True, color=DARK_BLUE, size=10, align=WD_ALIGN_PARAGRAPH.CENTER)
    for r_idx, row in enumerate(rows, start=1):
        for c_idx, value in enumerate(row):
            cell = table.cell(r_idx, c_idx)
            set_cell_shading(cell, WHITE)
            align = WD_ALIGN_PARAGRAPH.CENTER if c_idx == 0 or len(str(value)) <= 6 else WD_ALIGN_PARAGRAPH.LEFT
            set_cell_text(cell, value, color=INK, size=10, align=align)
    add_para(doc, "", after=4)
    return table


def add_cover(doc):
    add_para(doc, "部门硬件资产管理", size=12, bold=True, color=BLUE, align=WD_ALIGN_PARAGRAPH.CENTER, after=14)
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(6)
    run = title.add_run("仓管智能体使用说明书")
    set_run_font(run, size=28, bold=True, color=INK)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.paragraph_format.space_after = Pt(26)
    run = subtitle.add_run("设备状态看板 / 借用归还登记 / 本地数据留痕")
    set_run_font(run, size=13.5, color=MUTED)

    add_kv_table(
        doc,
        [
            ("文档版本", "V1.0"),
            ("适用对象", "资产管理员、仓管人员、测试工程师、设备借用人员"),
            ("数据来源", "data/(四、部门硬件资产管理).xlsx"),
            ("生成日期", "2026年6月15日"),
            ("系统形态", "本地静态网页，使用浏览器本地存储保存页面内状态"),
        ],
        widths=(2600, 6760),
        header="文档信息",
    )

    add_matrix_table(
        doc,
        ["指标", "数量", "说明"],
        [
            ("设备总数", "77", "当前内置设备清单数量"),
            ("在库", "61", "可安排借用的设备"),
            ("借出", "14", "已登记借出的设备"),
            ("维护", "2", "暂不参与借用的设备"),
        ],
        [2200, 1600, 5560],
    )

    add_note_box(
        doc,
        "阅读建议",
        "首次使用建议先阅读“主界面说明”和“标准操作流程”；维护人员可重点查看“数据口径与本地存储”和“维护与扩展建议”。",
        fill=GREEN_FILL,
    )

    doc.add_page_break()


def add_static_contents(doc):
    add_heading(doc, "阅读导航", 1)
    rows = [
        ("1", "文档目的与适用范围", "说明系统定位、适用角色和当前边界。"),
        ("2", "系统与数据概览", "说明系统组成、设备分类、状态统计和数据来源。"),
        ("3", "主界面说明", "解释页面各区域的含义和使用方式。"),
        ("4", "标准操作流程", "给出借用、归还、查询、重置的标准步骤。"),
        ("5", "字段说明", "列出借用和归还窗口中的必填字段及填写要求。"),
        ("6", "数据口径与本地存储", "说明状态保存、照片记录和本地数据限制。"),
        ("7", "维护与扩展建议", "提供设备清单维护、后端化和智能体对接方向。"),
        ("8", "常见问题", "整理日常使用中的高频问题和处理方式。"),
        ("9", "附录：项目文件", "说明项目文件结构和每个文件的作用。"),
    ]
    add_matrix_table(doc, ["序号", "章节", "阅读重点"], rows, [900, 3000, 5460])


def add_body(doc):
    add_heading(doc, "1 文档目的与适用范围", 1)
    add_para(
        doc,
        "本文档用于说明仓管智能体的功能、界面、操作流程和维护方式，帮助使用人员快速掌握部门硬件资产的状态查看、借用登记、归还登记和记录追踪。",
    )
    add_bullet(doc, "适用角色：资产管理员、仓管人员、测试工程师、项目借用人员。")
    add_bullet(doc, "适用场景：查看设备状态、登记设备借出、登记设备归还、追踪近期借还记录。")
    add_bullet(doc, "当前边界：系统为本地静态网页，未接入后端数据库，归还照片不会上传服务器，仅记录文件名。")

    add_heading(doc, "2 系统与数据概览", 1)
    add_para(
        doc,
        "仓管智能体由一个静态网页页面组成，核心文件包括页面结构、样式、交互逻辑和原始 Excel 数据。页面打开后会读取内置设备清单，并优先加载浏览器本地保存的设备状态和借还记录。",
    )
    add_kv_table(
        doc,
        [
            ("页面结构", "index.html，负责页面布局、统计卡片、设备列表和借还弹窗。"),
            ("页面样式", "styles.css，负责桌面端和移动端的视觉样式、卡片、表单和响应式布局。"),
            ("业务逻辑", "app.js，负责设备清单、筛选搜索、借还登记、状态更新、本地存储和提示消息。"),
            ("原始数据", "data/(四、部门硬件资产管理).xlsx，作为设备名称、分类和初始状态来源。"),
        ],
        header="系统组成",
    )

    add_heading(doc, "设备分类口径", 2)
    add_matrix_table(
        doc,
        ["分类", "数量", "典型设备"],
        [
            ("一体式系统+无人机组", "23", "显微镜高光谱系统、M300/M350/M400、电池组、采集系统等"),
            ("高光谱相机+环境光", "12", "HY 系列、HX 系列、环境光等"),
            ("反射板+镜头", "30", "反射板、反射布、可见镜头、红外镜头等"),
            ("标定监测仪器+工具", "12", "三脚架、糖度计、照度计、风速计、采集卡、卤素灯等"),
        ],
        [3000, 1200, 5160],
    )

    add_heading(doc, "状态定义", 2)
    add_matrix_table(
        doc,
        ["状态", "含义", "页面行为"],
        [
            ("在库", "设备当前可用，可安排借用。", "设备卡片显示“借”按钮，借用窗口可选择该设备。"),
            ("借出", "设备已被登记借出，需要关注归还。", "设备卡片显示“还”按钮，归还窗口可选择该设备。"),
            ("维护", "设备处于维护或不可借用状态。", "设备卡片显示“修”，不可直接借用或归还。"),
        ],
        [1400, 3100, 4860],
    )

    add_heading(doc, "3 主界面说明", 1)
    add_heading(doc, "顶部统计区", 2)
    add_para(doc, "顶部统计区用于快速判断当前资产整体状态，包括设备总数、在库、借出和维护四个指标。所有数字会在借用、归还或重置后自动刷新。")
    add_heading(doc, "左侧分类导航", 2)
    add_para(doc, "左侧导航按照设备资产类型进行筛选。选择某一分类后，主区域只展示该分类下的设备，并在设备状态标题下方显示当前分类及数量。")
    add_heading(doc, "设备状态区", 2)
    add_para(doc, "设备状态区以卡片方式展示设备名称、所属分类、当前状态和快捷操作。状态不同，对应的快捷操作也不同。")
    add_matrix_table(
        doc,
        ["设备状态", "快捷按钮", "动作结果"],
        [
            ("在库", "借", "打开借用登记窗口，确认后状态变为借出。"),
            ("借出", "还", "打开归还登记窗口，确认后状态变为在库。"),
            ("维护", "修", "按钮不可用，仅提示设备维护中。"),
        ],
        [1700, 1500, 6160],
    )
    add_heading(doc, "筛选与搜索", 2)
    add_para(doc, "状态标签可按全部、在库、借出、维护筛选设备；搜索框可根据设备名称、分类或状态进行关键词检索。分类筛选、状态筛选和关键词搜索可以叠加使用。")
    add_heading(doc, "右侧信息区", 2)
    add_para(doc, "右侧信息区包含近期流转和状态分布。近期流转展示页面内最近的借用、归还记录；状态分布以环形图展示当前在库、借出、维护的比例。")

    add_heading(doc, "4 标准操作流程", 1)
    add_heading(doc, "设备查询流程", 2)
    for step in (
        "打开 index.html 进入设备状态看板。",
        "根据需要选择左侧分类，例如系统与无人机、相机与环境光、反射板与镜头或仪器与工具。",
        "使用状态标签筛选全部、在库、借出或维护设备。",
        "在搜索框输入设备名称、分类或状态关键词，进一步缩小结果范围。",
        "查看设备卡片上的状态标签和快捷按钮，确认后续操作。",
    ):
        add_number(doc, step)

    add_heading(doc, "借用登记流程", 2)
    for step in (
        "点击顶部“借用登记”，或在某个在库设备卡片上点击“借”。",
        "填写借用人、借用客户、借用时间和具体用途。",
        "在借用设备下拉框中选择需要借出的设备；列表只显示当前在库设备。",
        "点击“确认借用”。",
        "系统将设备状态更新为借出，刷新统计数字和状态分布，并在近期流转中新增借用记录。",
    ):
        add_number(doc, step)

    add_heading(doc, "归还登记流程", 2)
    for step in (
        "点击顶部“归还登记”，或在某个借出设备卡片上点击“还”。",
        "选择归还设备；列表只显示当前借出设备。",
        "填写归还人，并上传归还照片。",
        "点击“确认归还”。",
        "系统将设备状态更新为在库，刷新统计数字和状态分布，并在近期流转中新增归还记录。",
    ):
        add_number(doc, step)

    add_heading(doc, "状态重置流程", 2)
    add_para(doc, "当需要恢复 Excel 初始状态时，点击顶部“重置状态”。系统会恢复内置设备状态，并清空本页面保存的近期流转记录。")
    add_note_box(
        doc,
        "注意",
        "重置会覆盖浏览器本地保存的设备状态和借还记录。执行前建议确认当前记录是否仍需保留。",
        fill=AMBER_FILL,
    )

    add_heading(doc, "5 字段说明", 1)
    add_heading(doc, "借用登记字段", 2)
    add_matrix_table(
        doc,
        ["字段", "填写要求", "说明"],
        [
            ("借用人", "必填", "实际领用或经办人员姓名。"),
            ("借用客户", "必填", "本次设备借用对应的客户、项目或外部对象。"),
            ("借用时间", "必填", "默认填入当前本地时间，可按实际情况调整。"),
            ("借用设备", "必选", "仅显示当前状态为在库的设备。"),
            ("具体用途", "必填", "填写项目、测试、演示、外出等用途说明。"),
        ],
        [1800, 1600, 5960],
    )
    add_heading(doc, "归还登记字段", 2)
    add_matrix_table(
        doc,
        ["字段", "填写要求", "说明"],
        [
            ("归还设备", "必选", "仅显示当前状态为借出的设备。"),
            ("归还人", "必填", "实际归还或经办人员姓名。"),
            ("归还照片", "必填", "上传归还现场或设备状态照片；当前版本只记录照片文件名。"),
        ],
        [1800, 1600, 5960],
    )

    add_heading(doc, "6 数据口径与本地存储", 1)
    add_para(doc, "系统启动时会从 app.js 中的 SOURCE_DEVICES 初始化设备数据。若浏览器本地已有保存记录，则优先使用本地记录，以便刷新页面后保留当前设备状态。")
    add_matrix_table(
        doc,
        ["本地存储键名", "保存内容", "影响范围"],
        [
            ("warehouse-agent-devices", "当前设备状态列表", "影响设备状态、统计数字、筛选结果和可借还设备列表。"),
            ("warehouse-agent-activity", "最近借用、归还记录", "最多保存 20 条，页面展示最近 8 条。"),
        ],
        [2700, 2600, 4060],
    )
    add_bullet(doc, "清除浏览器站点数据会清空本地保存的状态。")
    add_bullet(doc, "不同电脑、不同浏览器之间不会自动同步数据。")
    add_bullet(doc, "归还照片不会上传服务器，当前只在近期流转中记录照片文件名。")
    add_bullet(doc, "若要与 Excel 完全同步，需要重新维护 app.js 中的 SOURCE_DEVICES 或增加自动导入能力。")

    add_heading(doc, "7 维护与扩展建议", 1)
    add_heading(doc, "设备清单维护", 2)
    add_para(doc, "当前设备清单已从 Excel 整理到 app.js。后续新增、删除或调整设备时，建议先维护 Excel 作为源数据，再同步更新 SOURCE_DEVICES，保持分类、设备名称和初始状态一致。")
    add_heading(doc, "后端化改造", 2)
    add_bullet(doc, "增加后端接口和数据库，用于集中保存设备状态、借用记录和归还记录。")
    add_bullet(doc, "增加照片上传能力，将归还照片保存到文件服务或对象存储。")
    add_bullet(doc, "增加用户登录和操作权限，区分管理员、借用人和只读查看者。")
    add_bullet(doc, "增加导出功能，支持按时间、设备、借用人导出流转记录。")
    add_heading(doc, "LangChain 智能体对接", 2)
    add_para(doc, "如需继续建设仓管智能体，可将设备查询、借用登记、归还登记、状态统计封装为工具函数，由 LangChain 智能体根据自然语言指令调用。")
    add_kv_table(
        doc,
        [
            ("设备查询工具", "按名称、分类、状态检索设备，并返回可借用或需归还的设备列表。"),
            ("借用登记工具", "校验设备是否在库，写入借用记录，并更新设备状态。"),
            ("归还登记工具", "校验设备是否借出，写入归还记录，并更新设备状态。"),
            ("统计分析工具", "输出在库、借出、维护数量，以及高频借用设备和逾期风险。"),
        ],
        header="可封装的智能体工具",
    )

    add_heading(doc, "8 常见问题", 1)
    add_kv_table(
        doc,
        [
            ("找不到设备怎么办？", "先清空搜索框，再切换到“全部设备”和“全部”状态；若仍不存在，检查设备是否尚未同步到 app.js。"),
            ("借用窗口没有可选设备？", "说明当前筛选口径下没有在库设备，或所有设备都处于借出/维护状态。"),
            ("归还窗口没有可选设备？", "说明当前没有借出设备，或本地状态已被重置。"),
            ("为什么刷新后状态还在？", "页面使用 localStorage 保存状态，刷新不会清空本地数据。"),
            ("为什么其他电脑看不到我的登记？", "当前版本没有后端同步，不同设备上的浏览器数据彼此独立。"),
            ("误点重置怎么办？", "当前版本没有撤销功能，需要重新登记状态；正式使用前建议增加后端记录或导出功能。"),
        ],
        widths=(2600, 6760),
    )

    add_heading(doc, "9 附录：项目文件", 1)
    add_matrix_table(
        doc,
        ["文件/目录", "作用"],
        [
            ("index.html", "页面结构，包含导航、统计卡片、设备列表、借用弹窗和归还弹窗。"),
            ("styles.css", "页面视觉样式，包含布局、卡片、表单、状态颜色和响应式适配。"),
            ("app.js", "核心交互逻辑，包含设备数据、筛选、搜索、借还登记、本地存储和重置。"),
            ("data/(四、部门硬件资产管理).xlsx", "原始设备资产表，作为设备清单和初始状态的数据来源。"),
            ("README.md", "项目说明文档，面向开发、维护和快速使用。"),
            ("提示词.txt", "初始需求描述。"),
        ],
        [3300, 6060],
    )


def add_headers_and_footers(doc):
    for section in doc.sections:
        header_p = section.header.paragraphs[0]
        header_p.text = ""
        header_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = header_p.add_run("仓管智能体使用说明书")
        set_run_font(run, size=9, color=MUTED)

        footer_p = section.footer.paragraphs[0]
        footer_p.text = ""
        add_page_number(footer_p)


def main():
    OUTPUT_DIR.mkdir(exist_ok=True)
    doc = Document()
    configure_document(doc)
    add_headers_and_footers(doc)
    add_cover(doc)
    add_static_contents(doc)
    add_body(doc)
    doc.core_properties.title = "仓管智能体使用说明书"
    doc.core_properties.subject = "部门硬件资产状态中心说明书"
    doc.core_properties.author = "Codex"
    doc.core_properties.comments = "Generated from project source and README."
    doc.save(OUTPUT_PATH)
    print(OUTPUT_PATH)


if __name__ == "__main__":
    main()
