from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    HRFlowable,
    PageBreak,
    PageTemplate,
    Paragraph,
    Spacer,
)


ROOT = Path(r"D:\Java学习计划")
OUT_DIR = ROOT / "output" / "resume"
DOCX_PATH = OUT_DIR / "姚佳怡-产品经理简历.docx"
PDF_PATH = OUT_DIR / "姚佳怡-产品经理简历.pdf"

NAVY = "264B63"
ACCENT = "2F708A"
TEXT = "2B2F33"
MUTED = "606A73"
LIGHT = "D6E2E8"

SECTION_LABELS = {
    "个人概况": "01  PROFILE / 个人概况",
    "核心优势": "02  STRENGTHS / 核心优势",
    "教育背景": "03  EDUCATION / 教育背景",
    "实习经历": "04  EXPERIENCE / 实习经历",
    "项目经历": "05  PROJECTS / 项目经历",
}


SECTIONS = [
    (
        "个人概况",
        [
            (
                "body",
                "2026届软件工程本科毕业生，具备软件开发、项目协作与系统交付经历。"
                "希望将技术理解、需求拆解和数据意识用于产品经理工作，重点关注业务流程、功能设计与产品落地。",
            )
        ],
    ),
    (
        "核心优势",
        [
            (
                "bullet",
                "需求分析：能够围绕业务目标梳理需求，结合用户角色、业务流程与异常场景拆解功能，明确需求范围、功能规则和验收要点。",
            ),
            (
                "bullet",
                "产品设计：能够使用Axure、流程图和需求文档整理产品方案，描述页面交互、功能逻辑与基础业务流程；可输出PRD思路和测试验收清单。",
            ),
            (
                "bullet",
                "项目推进：具有软件开发实习和项目交付经历，可配合开发、测试推进需求落地，跟进接口联调、功能测试、问题定位与修复。",
            ),
            (
                "bullet",
                "数据与技术：熟练掌握基础SQL，可使用Excel完成数据整理和基础分析；具备Java、Python开发基础，理解接口、权限、认证和文件上传等常见业务逻辑。",
            ),
            (
                "bullet",
                "工具与AI协作：会使用Axure、飞书文档、Excel、功能流程图等工具，并使用AI辅助需求拆解、资料整理、文档编写、代码理解和原型验证，对输出结果进行人工检查。",
            ),
        ],
    ),
    (
        "教育背景",
        [
            (
                "entry",
                ("2022.09 - 2026.07", "太原理工大学", "软件工程｜本科"),
            )
        ],
    ),
    (
        "实习经历",
        [
            (
                "entry",
                ("2026.03 - 至今", "都学网络科技（北京）有限公司", "软件开发实习生"),
            ),
            (
                "bullet",
                "参与清华大学经济管理学院AAS教务系统迭代，基于Vue 3、TypeScript、Element Plus与Spring Boot参与前后端开发，覆盖管理端和学生端业务。",
            ),
            (
                "bullet",
                "落地统一身份认证、主数据同步、助教评价、学生画像、新闻管理及课程与活动总结等功能；参与Excel、Word、PDF批量导出，修复权限过滤、路由跳转、数据查询与导出异常。",
            ),
            (
                "bullet",
                "持续优化学生端移动适配及课程、日程、作业、请假、考勤等页面体验，完善加载、空状态、返回路径和页面状态记忆，并配合接口联调与问题定位。",
            ),
            (
                "bullet",
                "参与北京大学数学资料管理系统建设，负责资源管理、角色权限、图片与文档上传等页面交互，并配合完成登录认证、资源授权、文件上传及异常处理联调。",
            ),
            (
                "bullet",
                "参与多智能体自动运营网站开发，围绕CrewAI与LangGraph内容生产流程，完成选题、内容审校、SEO优化、质量评分与低分内容重写等前端功能。",
            ),
        ],
    ),
    (
        "项目经历",
        [
            (
                "project",
                "清华大学经济管理学院AAS教务系统｜实习项目",
            ),
            (
                "body",
                "面向EMBA教务管理场景，参与管理端、学生端及Java后端持续迭代，覆盖身份认证、教务数据、评价分析、内容管理与业务导出。",
            ),
            (
                "bullet",
                "基于Vue 3、TypeScript、Element Plus、Spring Boot、MyBatis-Plus与MySQL参与前后端开发，梳理页面交互、接口数据与角色权限规则。",
            ),
            (
                "bullet",
                "参与清华统一身份认证及主数据订阅同步，完成身份校验、参数校验、组织机构数据同步、同步日志记录与查询等功能。",
            ),
            (
                "bullet",
                "参与助教评价、学生画像、新闻管理、组长记录及课程与活动总结功能建设，支持Excel、Word、PDF查询结果与汇总数据导出。",
            ),
            (
                "bullet",
                "优化学生端课程日程、作业、请假、考勤等移动端体验，完善加载与空状态、返回路径和页面状态记忆，并修复权限过滤、路由和数据查询问题。",
            ),
            (
                "project",
                "基于Spark的社区团购配送时效与满意度分析系统｜个人项目",
            ),
            (
                "body",
                "独立开发前后端分离的数据分析系统，覆盖订单、配送和评价数据的导入、清洗、统计分析、可视化与异常预警。",
            ),
            (
                "bullet",
                "使用Excel与MySQL设计商品、订单、配送、社区和评价等数据结构及标准化录入模板，完成多源数据整合与校验。",
            ),
            (
                "bullet",
                "基于Spark SQL与DataFrame API实现多表关联、分组汇总、配送时延分桶及配送时长与满意度相关性分析。",
            ),
            (
                "bullet",
                "使用Vue 3、Element Plus和ECharts开发趋势分析、预警中心及业务管理页面，并通过路由守卫控制访问权限。",
            ),
            (
                "bullet",
                "使用Postman、Navicat等工具进行接口联调、场景测试、数据校验及问题定位。",
            ),
            (
                "project",
                "北京大学数学资料管理系统｜实习项目",
            ),
            (
                "body",
                "面向学术资源管理场景，提供图片、年度文档的生命周期管理及角色权限控制。",
            ),
            (
                "bullet",
                "参与资源管理、角色权限和文件上传模块开发，配合完成用户认证、角色分配、资源授权等流程联调。",
            ),
            (
                "bullet",
                "参与上传失败、异常中断回滚等文件可靠性处理，并完成接口、权限逻辑及文件操作相关测试。",
            ),
            (
                "bullet",
                "结合MySQL进行业务数据管理，参与页面性能、检索效率、表单校验和后台操作体验优化。",
            ),
        ],
    ),
]


def set_run_font(run, size=10.5, bold=False, color=TEXT, font="Microsoft YaHei"):
    run.font.name = font
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), font)
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), "Calibri")
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), "Calibri")
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)


def set_cell_margins(cell, top=60, start=80, bottom=60, end=80):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def add_section_heading(doc, text):
    p = doc.add_paragraph(style="Heading 1")
    if text == "项目经历":
        p.paragraph_format.page_break_before = True
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1
    r = p.add_run(SECTION_LABELS.get(text, text))
    set_run_font(r, size=12.5, bold=True, color=NAVY)
    p_pr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), ACCENT)
    borders.append(bottom)
    p_pr.append(borders)


def add_body(doc, text, after=3):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.12
    r = p.add_run(text)
    set_run_font(r)
    return p


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent = Cm(0.48)
    p.paragraph_format.first_line_indent = Cm(-0.24)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.line_spacing = 1.1
    r = p.add_run(text)
    set_run_font(r, size=10.2)
    return p


def add_entry(doc, fields):
    table = doc.add_table(rows=1, cols=3)
    table.autofit = False
    widths = [Cm(3.6), Cm(9.0), Cm(4.0)]
    for idx, (cell, value, width) in enumerate(zip(table.rows[0].cells, fields, widths)):
        cell.width = width
        set_cell_margins(cell, top=0, bottom=0, start=0, end=0)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(1)
        p.alignment = (
            WD_ALIGN_PARAGRAPH.LEFT
            if idx == 0
            else WD_ALIGN_PARAGRAPH.CENTER
            if idx == 1
            else WD_ALIGN_PARAGRAPH.RIGHT
        )
        r = p.add_run(value)
        set_run_font(r, size=10.5, bold=idx in (1, 2))
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:val"), "nil")
        borders.append(node)
    tbl_pr.append(borders)
    return table


def add_project(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(title)
    set_run_font(r, size=10.7, bold=True, color=NAVY)
    p_pr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "18")
    left.set(qn("w:space"), "8")
    left.set(qn("w:color"), ACCENT)
    borders.append(left)
    p_pr.append(borders)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragraph.add_run("第 ")
    set_run_font(run, size=8.5, color=MUTED)
    fld_char1 = OxmlElement("w:fldChar")
    fld_char1.set(qn("w:fldCharType"), "begin")
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = "PAGE"
    fld_char2 = OxmlElement("w:fldChar")
    fld_char2.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_char1, instr_text, fld_char2])
    end = paragraph.add_run(" 页")
    set_run_font(end, size=8.5, color=MUTED)


def build_docx():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.25)
    sec.bottom_margin = Cm(1.25)
    sec.left_margin = Cm(1.55)
    sec.right_margin = Cm(1.55)
    sec.header_distance = Cm(0.65)
    sec.footer_distance = Cm(0.65)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor.from_string(TEXT)
    normal.paragraph_format.space_after = Pt(3)
    normal.paragraph_format.line_spacing = 1.12

    h1 = doc.styles["Heading 1"]
    h1.font.name = "Calibri"
    h1._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    h1.font.size = Pt(12.5)
    h1.font.bold = True
    h1.font.color.rgb = RGBColor.from_string(NAVY)

    bullet = doc.styles["List Bullet"]
    bullet.font.name = "Calibri"
    bullet._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    bullet.font.size = Pt(10.2)

    header = sec.header
    hp = header.paragraphs[0]
    hp.text = "YAO JIAYI · PRODUCT MANAGER CANDIDATE · 2026"
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_run_font(hp.runs[0], size=8.5, color=MUTED)
    add_page_number(sec.footer.paragraphs[0])

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(5)
    r = p.add_run("RESUME / 2026 — SOFTWARE ENGINEERING × PRODUCT DESIGN")
    set_run_font(r, size=8.5, bold=True, color=ACCENT)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(1)
    r = p.add_run("姚佳怡")
    set_run_font(r, size=23, bold=True, color=NAVY)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run("求职意向：产品经理｜策略产品")
    set_run_font(r, size=11.5, bold=True, color=ACCENT)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(7)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("22岁｜女｜15635993113｜2723421508@qq.com")
    set_run_font(r, size=9.8, color=MUTED)

    project_index = 0
    for title, items in SECTIONS:
        add_section_heading(doc, title)
        for kind, data in items:
            if kind == "body":
                add_body(doc, data)
            elif kind == "bullet":
                add_bullet(doc, data)
            elif kind == "entry":
                add_entry(doc, data)
            elif kind == "project":
                project_index += 1
                add_project(doc, f"P / {project_index:02d}　{data}")

    props = doc.core_properties
    props.title = "姚佳怡 - 产品经理简历"
    props.subject = "产品经理、策略产品求职简历"
    props.author = "姚佳怡"
    props.keywords = "产品经理, 策略产品, 需求分析, 产品设计, 软件工程"

    doc.save(DOCX_PATH)


def build_pdf():
    pdfmetrics.registerFont(TTFont("ResumeSans", r"C:\Windows\Fonts\msyh.ttc"))
    pdfmetrics.registerFont(TTFont("ResumeSans-Bold", r"C:\Windows\Fonts\msyhbd.ttc"))
    pdfmetrics.registerFontFamily(
        "ResumeSans",
        normal="ResumeSans",
        bold="ResumeSans-Bold",
        italic="ResumeSans",
        boldItalic="ResumeSans-Bold",
    )

    class ResumeDoc(BaseDocTemplate):
        def __init__(self, filename):
            super().__init__(
                filename,
                pagesize=A4,
                leftMargin=15.5 * mm,
                rightMargin=15.5 * mm,
                topMargin=12.5 * mm,
                bottomMargin=13 * mm,
                title="姚佳怡 - 产品经理简历",
                author="姚佳怡",
            )
            frame = Frame(
                self.leftMargin,
                self.bottomMargin,
                self.width,
                self.height,
                id="normal",
            )
            self.addPageTemplates(PageTemplate(id="resume", frames=frame, onPage=self.decorate))

        def decorate(self, canvas, doc):
            canvas.saveState()
            canvas.setFont("ResumeSans", 8)
            canvas.setFillColor(colors.HexColor(f"#{MUTED}"))
            canvas.drawRightString(A4[0] - 15.5 * mm, A4[1] - 7 * mm, "姚佳怡｜产品经理求职简历")
            canvas.drawRightString(A4[0] - 15.5 * mm, 7 * mm, f"第 {doc.page} 页")
            canvas.restoreState()

    styles = getSampleStyleSheet()
    title = ParagraphStyle(
        "ResumeTitle",
        parent=styles["Normal"],
        fontName="ResumeSans",
        fontSize=23,
        leading=26,
        textColor=colors.HexColor(f"#{NAVY}"),
        spaceAfter=1.5 * mm,
    )
    intent = ParagraphStyle(
        "Intent",
        parent=styles["Normal"],
        fontName="ResumeSans",
        fontSize=11.5,
        leading=14,
        textColor=colors.HexColor(f"#{ACCENT}"),
        spaceAfter=2 * mm,
    )
    contact = ParagraphStyle(
        "Contact",
        parent=styles["Normal"],
        fontName="ResumeSans",
        fontSize=9.2,
        leading=11,
        textColor=colors.HexColor(f"#{MUTED}"),
        spaceAfter=2.8 * mm,
    )
    heading = ParagraphStyle(
        "SectionHeading",
        parent=styles["Normal"],
        fontName="ResumeSans",
        fontSize=12.3,
        leading=14,
        textColor=colors.HexColor(f"#{NAVY}"),
        spaceBefore=3.2 * mm,
        spaceAfter=1.2 * mm,
        keepWithNext=True,
    )
    body = ParagraphStyle(
        "Body",
        parent=styles["Normal"],
        fontName="ResumeSans",
        fontSize=9.5,
        leading=13.1,
        textColor=colors.HexColor(f"#{TEXT}"),
        spaceAfter=1.2 * mm,
    )
    bullet = ParagraphStyle(
        "Bullet",
        parent=body,
        leftIndent=4.5 * mm,
        firstLineIndent=-2.7 * mm,
        bulletIndent=1.2 * mm,
        spaceAfter=0.8 * mm,
    )
    project = ParagraphStyle(
        "Project",
        parent=body,
        fontSize=10.1,
        leading=13.4,
        textColor=colors.HexColor(f"#{NAVY}"),
        spaceBefore=1.6 * mm,
        spaceAfter=0.7 * mm,
        keepWithNext=True,
    )
    entry = ParagraphStyle(
        "Entry",
        parent=body,
        fontSize=9.8,
        leading=12.5,
        spaceAfter=0.7 * mm,
        keepWithNext=True,
    )

    story = [
        Paragraph("<b>姚佳怡</b>", title),
        Paragraph("<b>求职意向：产品经理｜策略产品</b>", intent),
        Paragraph("22岁｜女｜15635993113｜2723421508@qq.com", contact),
    ]

    for sec_title, items in SECTIONS:
        if sec_title == "项目经历":
            story.append(PageBreak())
        story.append(Paragraph(f"<b>{sec_title}</b>", heading))
        story.append(HRFlowable(width="100%", thickness=0.8, color=colors.HexColor(f"#{ACCENT}"), spaceAfter=1.2 * mm))
        for kind, data in items:
            if kind == "body":
                story.append(Paragraph(data, body))
            elif kind == "bullet":
                story.append(Paragraph(data, bullet, bulletText="•"))
            elif kind == "entry":
                left, middle, right = data
                story.append(
                    Paragraph(
                        f"{left}　　<b>{middle}</b>　　<b>{right}</b>",
                        entry,
                    )
                )
            elif kind == "project":
                story.append(Paragraph(f"<b>{data}</b>", project))

    ResumeDoc(str(PDF_PATH)).build(story)


if __name__ == "__main__":
    build_docx()
    build_pdf()
    print(DOCX_PATH)
    print(PDF_PATH)
