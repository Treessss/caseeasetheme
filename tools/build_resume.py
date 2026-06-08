from __future__ import annotations

import html
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    HRFlowable,
    KeepTogether,
    ListFlowable,
    ListItem,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
)


OUT_DIR = Path("output/resume")
DOCX_PATH = OUT_DIR / "李泽树_技术简历_优化版.docx"
PDF_PATH = OUT_DIR / "李泽树_技术简历_优化版.pdf"

FONT_REGULAR = "/System/Library/Fonts/STHeiti Light.ttc"
FONT_BOLD = "/System/Library/Fonts/STHeiti Medium.ttc"
DOC_FONT = "STHeiti"


PROFILE = {
    "name": "李泽树",
    "role": "Python 后端 / 全栈开发 / AI 自动化应用工程师",
    "contact": "19927457834 | 912248666@qq.com | 广州",
    "summary": [
        "具备云管理平台、监控告警、CRM/SaaS、跨境电商自动化与 AI 图像处理项目经验，能够从需求拆解、数据库建模、接口开发到前端交互完成端到端落地。",
        "熟悉微服务、API 网关、异步任务、缓存/搜索、时序数据、数据同步与高并发 I/O 优化，长期使用 Python 进行业务系统、爬虫服务和自动化工具开发。",
        "能将生成式 AI、视觉模型、浏览器自动化、图像处理及第三方平台 API 能力沉淀为可复用、可运维的生产工具。",
    ],
    "skills": [
        ("后端 / API", "Python, FastAPI, Flask, Django, Golang, RESTful API, GraphQL, JWT, Pydantic, SQLAlchemy"),
        ("前端", "React 19, TypeScript, Ant Design Pro, Vue, Jinja2, WebSocket"),
        ("数据 / 中间件", "PostgreSQL(JSONB), MySQL, MongoDB, Redis, Elasticsearch, VictoriaMetrics, Kafka, Pandas"),
        ("AI / 自动化", "OpenAI API, Google Gemini Vision, Playwright, OpenCV, Pillow, Photoshop JSX, SMTP/IMAP"),
        ("工程化 / 监控", "Docker, Celery, Nginx, Prometheus, Grafana, 多线程/并发, 指数退避重试"),
    ],
    "education": {
        "school": "广东工业大学",
        "major": "信息与计算科学（数据科学与计算方向） | 本科",
        "date": "2018.09 - 2022.07 | 广州",
        "details": "GPA 3.50/5.00，排名 18/72；获校三等奖学金、优秀学生干部奖学金、校数学建模大赛三等奖、校数学竞赛三等奖、“创新创业创意”大赛校赛三等奖。",
    },
}


WORK_EXPERIENCE = [
    {
        "company": "深信服科技股份有限公司",
        "title": "研发工程师 | 云管理平台产品研发部",
        "date": "2022.02 - 2024.09 | 深圳",
        "stack": "告警管理、微服务架构、API 网关、Python、Golang、MySQL、MongoDB、Elasticsearch、Prometheus、VictoriaMetrics、Grafana",
        "bullets": [
            "参与云管理平台核心模块建设，覆盖 CMDB、监控、告警、工单、告警屏蔽与缓存同步等链路，支撑资产采集、指标存储、告警生命周期管理和租户影响分析。",
            "开发配置管理平台 CMDB，对接自研云平台与交付系统，采集服务器、云主机、机房、机架等资产数据，并通过 Agent 补齐硬件配置。",
            "建设监控平台与告警管理平台：Agent 采集服务器/云主机指标，VictoriaMetrics 存储时序数据，结合 CMDB 资产关系分析告警影响范围。",
            "开发告警屏蔽平台，支持资产、级别、时间范围、租户、业务标签等多维规则配置，覆盖周期性屏蔽与临时屏蔽策略。",
            "开发工单平台，通过前端反渲染实现自定义工单页面与处理流程，打通租户提单、告警转工单及处理状态流转。",
            "搭建缓存数据同步通道，聚合 MySQL/MongoDB 数据后通过 Kafka 增量同步至 Elasticsearch，提升复杂查询页面响应速度。",
        ],
    }
]


PROJECTS = [
    {
        "name": "CreatorScan：红人营销 CRM 与自动化联络平台",
        "tag": "全栈开发",
        "stack": "Python(FastAPI), React 19, TypeScript, PostgreSQL(JSONB), Pandas, SMTP/IMAP",
        "bullets": [
            "基于 PostgreSQL JSONB 存储 TikTok/Instagram/YouTube 异构平台元数据，在 Schema 稳定的前提下支持粉丝画像、互动率等动态属性扩展。",
            "实现多 SMTP 配置轮询发送与 IMAP 红人回复同步，自动更新 CRM 线索状态；用 Pandas 构建多语言列名识别与字段映射能力，降低用户导入清洗成本。",
        ],
    },
    {
        "name": "工业级生成式 AI 印花提取与重构系统",
        "tag": "AI 应用落地",
        "stack": "Python 3, Google Gemini 3 Pro(Vision), Pillow, OpenCV, CSV Processing",
        "bullets": [
            "深度集成 Gemini 视觉模型，从实拍样机图中逆向还原高清平面原图，自动处理透视纠正、遮挡修补、光影去除等图像逆向工程任务。",
            "建立 300 DPI 修复管线，结合 AI In-painting、自动重采样和批处理错误恢复，输出符合工业印刷标准的 1240x2067 px 图像。",
        ],
    },
    {
        "name": "Typedream 自动化发布与 SaaS 管理后台",
        "tag": "SaaS / 逆向工程",
        "stack": "Python(FastAPI), SQLAlchemy, Pydantic, JWT, Jinja2, Docker, Threading",
        "bullets": [
            "通过逆向工程梳理平台认证机制，封装 TypedreamClient Python SDK，实现批量建站、页面管理、资源迁移等官方未公开能力。",
            "构建 SaaS 管理后台，引入线程池处理 I/O 密集型任务，并结合指数退避重试策略提升高并发任务稳定性。",
        ],
    },
    {
        "name": "跨境电商全链路自动化系统",
        "tag": "图像处理与上架",
        "stack": "Python, OpenAI API, Shopify GraphQL, Photoshop Scripting(JSX), Pandas, Concurrency",
        "bullets": [
            "调用 Photoshop JSX 完成产品自动套版、背景移除、自动裁剪与 WebP 转换，形成海量商品图标准化生产流水线。",
            "集成 GPT-4 Vision 根据图片生成英文 SEO 标题与描述，并通过多线程 + Shopify GraphQL 并发上传商品图至 CDN，解决大批量 SKU 上架瓶颈。",
        ],
    },
    {
        "name": "CaseLedger：跨境电商 ERP 系统",
        "tag": "财务 / 管理",
        "stack": "React, TypeScript, Ant Design Pro, Python(Flask), MySQL, Celery",
        "bullets": [
            "主导数据库建模、后端接口与前端交互实现，利用 Ant Design Charts 展示营收趋势、成本结构与业务经营报表。",
            "引入 Celery 处理订单同步任务，并实现多源容灾汇率缓存服务，保障财务数据实时性与一致性。",
        ],
    },
    {
        "name": "Google Maps 商家数据提取与结构化微服务",
        "tag": "爬虫 / 架构",
        "stack": "Python(FastAPI), Playwright, Redis, Docker, Auth0, WebSocket",
        "bullets": [
            "基于 Playwright 构建异步爬虫核心，设计浏览器实例池与预热机制，将页面渲染冷启动时间降低 40% 以上。",
            "基于 Redis 令牌桶控制并发，并实现智能缓存层，将平均 API 响应时间降低至 200ms 以内；通过 WebSocket 推送任务进度。",
        ],
    },
    {
        "name": "Kontext 账号自动化注册系统",
        "tag": "自动化 / 反爬",
        "stack": "Python(Flask), Playwright, Chrome Extension, Pandas, Threading",
        "bullets": [
            "设计“浏览器插件 + 本地服务器”混合自动化架构，处理复杂网页交互、验证码流程与临时邮箱验证闭环。",
            "模拟真实用户行为并进行指纹混淆，自动完成注册验证到 API Key 获取的全流程。",
        ],
    },
    {
        "name": "全球化多租户落地页管理系统",
        "tag": "风控 / 全栈",
        "stack": "PHP 7, Python, SQLite, JavaScript, Nginx, Telegram Bot API",
        "bullets": [
            "实现轻量渲染引擎，支持 30+ 国家营销模板实时切换、静态资源路径动态重写与无侵入统计脚本注入。",
            "构建基于 GeoIP 与设备指纹的三层流量清洗体系，拦截爬虫和恶意点击，并通过 Telegram Bot 秒级推送异常注册数和流量激增预警。",
        ],
    },
]


def set_cell_spacing(paragraph, before=0, after=0, line=1.08):
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = line


def set_run_font(run, size=None, bold=None, color=None):
    run.font.name = DOC_FONT
    run._element.rPr.rFonts.set(qn("w:eastAsia"), DOC_FONT)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)


def add_bottom_border(paragraph, color="2F6F73", size="8"):
    p = paragraph._p
    p_pr = p.get_or_add_pPr()
    borders = p_pr.find(qn("w:pBdr"))
    if borders is None:
        borders = OxmlElement("w:pBdr")
        p_pr.append(borders)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), size)
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color)
    borders.append(bottom)


def add_docx_section(doc, title):
    p = doc.add_paragraph()
    set_cell_spacing(p, before=2, after=1, line=1.0)
    r = p.add_run(title)
    set_run_font(r, size=9.5, bold=True, color="1F4E5F")
    add_bottom_border(p, color="9AB7B9", size="6")
    return p


def add_docx_bullets(doc, bullets, level=0):
    for bullet in bullets:
        p = doc.add_paragraph(style="List Bullet")
        set_cell_spacing(p, before=0, after=0, line=0.95)
        p.paragraph_format.left_indent = Inches(0.22 + level * 0.12)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        r = p.add_run(bullet)
        set_run_font(r, size=7.55, color="222222")


def create_docx():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    doc = Document()
    section = doc.sections[0]
    section.start_type = WD_SECTION.NEW_PAGE
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(0.75)
    section.bottom_margin = Cm(0.65)
    section.left_margin = Cm(1.05)
    section.right_margin = Cm(1.05)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = DOC_FONT
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), DOC_FONT)
    normal.font.size = Pt(7.6)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 0.95

    title = doc.add_paragraph()
    set_cell_spacing(title, before=0, after=1, line=1.0)
    r = title.add_run(PROFILE["name"])
    set_run_font(r, size=18, bold=True, color="173B45")
    r2 = title.add_run("  " + PROFILE["role"])
    set_run_font(r2, size=8.2, bold=False, color="4A4A4A")

    contact = doc.add_paragraph()
    set_cell_spacing(contact, before=0, after=2, line=1.0)
    r = contact.add_run(PROFILE["contact"])
    set_run_font(r, size=7.5, color="555555")

    add_docx_section(doc, "个人总结")
    add_docx_bullets(doc, PROFILE["summary"])

    add_docx_section(doc, "技术栈")
    for label, value in PROFILE["skills"]:
        p = doc.add_paragraph()
        set_cell_spacing(p, before=0, after=0, line=0.95)
        r = p.add_run(label + "：")
        set_run_font(r, size=7.65, bold=True, color="173B45")
        r = p.add_run(value)
        set_run_font(r, size=7.65, color="222222")

    add_docx_section(doc, "工作经历")
    for job in WORK_EXPERIENCE:
        p = doc.add_paragraph()
        set_cell_spacing(p, before=1, after=0, line=1.0)
        r = p.add_run(f"{job['company']} | {job['title']}")
        set_run_font(r, size=8.25, bold=True, color="111111")
        r = p.add_run(f"    {job['date']}")
        set_run_font(r, size=7.4, color="555555")
        p = doc.add_paragraph()
        set_cell_spacing(p, before=0, after=0, line=0.95)
        r = p.add_run("技术栈：")
        set_run_font(r, size=7.25, bold=True, color="555555")
        r = p.add_run(job["stack"])
        set_run_font(r, size=7.25, color="555555")
        add_docx_bullets(doc, job["bullets"])

    add_docx_section(doc, "项目经历")
    for project in PROJECTS:
        p = doc.add_paragraph()
        set_cell_spacing(p, before=1, after=0, line=0.95)
        r = p.add_run(f"{project['name']} | {project['tag']}")
        set_run_font(r, size=8.1, bold=True, color="111111")
        p = doc.add_paragraph()
        set_cell_spacing(p, before=0, after=0, line=0.95)
        r = p.add_run("技术栈：")
        set_run_font(r, size=7.15, bold=True, color="555555")
        r = p.add_run(project["stack"])
        set_run_font(r, size=7.15, color="555555")
        add_docx_bullets(doc, project["bullets"])

    add_docx_section(doc, "教育经历")
    edu = PROFILE["education"]
    p = doc.add_paragraph()
    set_cell_spacing(p, before=1, after=0, line=1.0)
    r = p.add_run(f"{edu['school']} | {edu['major']}")
    set_run_font(r, size=8.1, bold=True, color="111111")
    r = p.add_run(f"    {edu['date']}")
    set_run_font(r, size=7.4, color="555555")
    p = doc.add_paragraph()
    set_cell_spacing(p, before=0, after=0, line=1.05)
    r = p.add_run(edu["details"])
    set_run_font(r, size=7.5, color="222222")

    doc.save(DOCX_PATH)


def register_pdf_fonts():
    pdfmetrics.registerFont(TTFont("ResumeRegular", FONT_REGULAR))
    pdfmetrics.registerFont(TTFont("ResumeBold", FONT_BOLD))


def pdf_styles():
    styles = getSampleStyleSheet()
    return {
        "name": ParagraphStyle(
            "ResumeName",
            parent=styles["Normal"],
            fontName="ResumeBold",
            fontSize=21,
            leading=24,
            textColor=colors.HexColor("#173B45"),
            spaceAfter=0,
            wordWrap="CJK",
        ),
        "role": ParagraphStyle(
            "ResumeRole",
            parent=styles["Normal"],
            fontName="ResumeRegular",
            fontSize=8.5,
            leading=10,
            textColor=colors.HexColor("#555555"),
            spaceAfter=4,
            wordWrap="CJK",
        ),
        "section": ParagraphStyle(
            "ResumeSection",
            parent=styles["Normal"],
            fontName="ResumeBold",
            fontSize=10.2,
            leading=12,
            textColor=colors.HexColor("#1F4E5F"),
            spaceBefore=6,
            spaceAfter=2,
            wordWrap="CJK",
        ),
        "entry": ParagraphStyle(
            "ResumeEntry",
            parent=styles["Normal"],
            fontName="ResumeBold",
            fontSize=8.7,
            leading=10.2,
            textColor=colors.HexColor("#111111"),
            spaceBefore=2,
            spaceAfter=0,
            wordWrap="CJK",
        ),
        "stack": ParagraphStyle(
            "ResumeStack",
            parent=styles["Normal"],
            fontName="ResumeRegular",
            fontSize=7.5,
            leading=8.6,
            textColor=colors.HexColor("#555555"),
            spaceBefore=0,
            spaceAfter=1,
            wordWrap="CJK",
        ),
        "body": ParagraphStyle(
            "ResumeBody",
            parent=styles["Normal"],
            alignment=TA_LEFT,
            fontName="ResumeRegular",
            fontSize=7.9,
            leading=9.5,
            textColor=colors.HexColor("#222222"),
            spaceBefore=0,
            spaceAfter=1.5,
            wordWrap="CJK",
        ),
        "skill": ParagraphStyle(
            "ResumeSkill",
            parent=styles["Normal"],
            fontName="ResumeRegular",
            fontSize=7.8,
            leading=9.2,
            textColor=colors.HexColor("#222222"),
            spaceBefore=0,
            spaceAfter=1.5,
            wordWrap="CJK",
        ),
        "bullet": ParagraphStyle(
            "ResumeBullet",
            parent=styles["Normal"],
            fontName="ResumeRegular",
            fontSize=7.75,
            leading=9.2,
            leftIndent=11,
            firstLineIndent=-7,
            bulletIndent=0,
            textColor=colors.HexColor("#222222"),
            spaceBefore=0,
            spaceAfter=1.2,
            wordWrap="CJK",
        ),
    }


def p(text, style, **kwargs):
    return Paragraph(html.escape(text), style, **kwargs)


def raw_p(text, style):
    return Paragraph(text, style)


def section_flow(title, styles):
    return [
        Paragraph(html.escape(title), styles["section"]),
        HRFlowable(
            width="100%",
            thickness=0.45,
            color=colors.HexColor("#9AB7B9"),
            spaceBefore=0,
            spaceAfter=3,
        ),
    ]


def bullet_list(items, styles):
    return ListFlowable(
        [ListItem(p(item, styles["body"]), leftIndent=0) for item in items],
        bulletType="bullet",
        start="circle",
        leftIndent=12,
        bulletFontName="ResumeRegular",
        bulletFontSize=5.5,
        bulletColor=colors.HexColor("#2F6F73"),
    )


def create_pdf():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    register_pdf_fonts()
    styles = pdf_styles()
    doc = SimpleDocTemplate(
        str(PDF_PATH),
        pagesize=A4,
        rightMargin=1.15 * cm,
        leftMargin=1.15 * cm,
        topMargin=0.95 * cm,
        bottomMargin=0.95 * cm,
        title="李泽树 技术简历 优化版",
        author="李泽树",
    )

    story = []
    story.append(raw_p(f"{html.escape(PROFILE['name'])}", styles["name"]))
    story.append(raw_p(f"{html.escape(PROFILE['role'])}　|　{html.escape(PROFILE['contact'])}", styles["role"]))

    story.extend(section_flow("个人总结", styles))
    story.append(bullet_list(PROFILE["summary"], styles))

    story.extend(section_flow("技术栈", styles))
    for label, value in PROFILE["skills"]:
        story.append(raw_p(f"<b>{html.escape(label)}：</b>{html.escape(value)}", styles["skill"]))

    story.extend(section_flow("工作经历", styles))
    for job in WORK_EXPERIENCE:
        story.append(raw_p(f"<b>{html.escape(job['company'])} | {html.escape(job['title'])}</b>　　<font color='#555555'>{html.escape(job['date'])}</font>", styles["entry"]))
        story.append(raw_p(f"<b>技术栈：</b>{html.escape(job['stack'])}", styles["stack"]))
        story.append(bullet_list(job["bullets"], styles))

    story.extend(section_flow("项目经历", styles))
    for project in PROJECTS:
        block = [
            raw_p(f"<b>{html.escape(project['name'])} | {html.escape(project['tag'])}</b>", styles["entry"]),
            raw_p(f"<b>技术栈：</b>{html.escape(project['stack'])}", styles["stack"]),
            bullet_list(project["bullets"], styles),
            Spacer(1, 1.5),
        ]
        story.append(KeepTogether(block))

    story.extend(section_flow("教育经历", styles))
    edu = PROFILE["education"]
    story.append(raw_p(f"<b>{html.escape(edu['school'])} | {html.escape(edu['major'])}</b>　　<font color='#555555'>{html.escape(edu['date'])}</font>", styles["entry"]))
    story.append(p(edu["details"], styles["body"]))

    doc.build(story)


def main():
    create_docx()
    create_pdf()
    print(DOCX_PATH.resolve())
    print(PDF_PATH.resolve())


if __name__ == "__main__":
    main()
