from pathlib import Path
from typing import Iterable, List, Sequence

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


OUT_DIR = Path("/workspace/deliverables")


class Theme:
    bg = RGBColor(251, 247, 246)
    white = RGBColor(255, 255, 255)
    primary = RGBColor(183, 28, 28)
    primary_dark = RGBColor(123, 15, 15)
    primary_light = RGBColor(252, 228, 226)
    rose = RGBColor(239, 83, 80)
    text = RGBColor(51, 51, 51)
    muted = RGBColor(107, 114, 128)
    border = RGBColor(234, 213, 213)
    soft = RGBColor(255, 243, 243)
    soft_alt = RGBColor(255, 250, 250)
    success = RGBColor(214, 48, 49)


FONT_FAMILY = "Microsoft YaHei"
FONT_FAMILY_EN = "Arial"


def set_background(slide, color: RGBColor = Theme.bg):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color


def add_textbox(
    slide,
    x,
    y,
    w,
    h,
    text="",
    font_size=18,
    color: RGBColor = Theme.text,
    bold=False,
    font_name=FONT_FAMILY,
    align=PP_ALIGN.LEFT,
    linespacing=1.2,
    margin=0.08,
):
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin)
    tf.margin_bottom = Inches(margin)
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    font = run.font
    font.size = Pt(font_size)
    font.bold = bold
    font.name = font_name
    font.color.rgb = color
    p.alignment = align
    p.line_spacing = linespacing
    tf.vertical_anchor = MSO_ANCHOR.TOP
    return box


def add_bullets(
    slide,
    x,
    y,
    w,
    h,
    bullets: Sequence[str],
    font_size=20,
    color: RGBColor = Theme.text,
    level0_prefix="• ",
):
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.1)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.08)
    tf.margin_bottom = Inches(0.08)
    tf.clear()
    for idx, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        run = p.add_run()
        run.text = f"{level0_prefix}{bullet}"
        font = run.font
        font.size = Pt(font_size)
        font.name = FONT_FAMILY
        font.color.rgb = color
        p.line_spacing = 1.2
    return box


def add_title(slide, title: str, subtitle: str | None = None, page_num: int | None = None):
    add_shape_rect(slide, Inches(0.35), Inches(0.25), Inches(12.6), Inches(0.1), Theme.primary)
    add_textbox(
        slide,
        Inches(0.55),
        Inches(0.32),
        Inches(7.5),
        Inches(0.55),
        title,
        font_size=28,
        color=Theme.primary_dark,
        bold=True,
    )
    if subtitle:
        add_textbox(
            slide,
            Inches(0.58),
            Inches(0.82),
            Inches(8.6),
            Inches(0.38),
            subtitle,
            font_size=11,
            color=Theme.muted,
        )
    if page_num is not None:
        add_textbox(
            slide,
            Inches(12.0),
            Inches(0.32),
            Inches(0.45),
            Inches(0.35),
            str(page_num),
            font_size=11,
            color=Theme.primary,
            bold=True,
            align=PP_ALIGN.RIGHT,
        )


def add_shape_rect(slide, x, y, w, h, fill_color, line_color=None, radius=False):
    shape_type = MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE if radius else MSO_AUTO_SHAPE_TYPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, x, y, w, h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.color.rgb = line_color or fill_color
    return shape


def add_section_tag(slide, text, x=Inches(0.58), y=Inches(1.18), w=Inches(2.0), h=Inches(0.32)):
    add_shape_rect(slide, x, y, w, h, Theme.primary_light, Theme.primary_light, radius=True)
    add_textbox(
        slide,
        x + Inches(0.03),
        y + Inches(0.01),
        w - Inches(0.06),
        h - Inches(0.02),
        text,
        font_size=10,
        color=Theme.primary_dark,
        bold=True,
        align=PP_ALIGN.CENTER,
    )


def add_card(slide, x, y, w, h, title, lines: Sequence[str], fill=Theme.white, accent=Theme.primary, title_size=16, body_size=13):
    add_shape_rect(slide, x, y, w, h, fill, Theme.border, radius=True)
    add_shape_rect(slide, x, y, Inches(0.10), h, accent, accent)
    add_textbox(slide, x + Inches(0.18), y + Inches(0.08), w - Inches(0.28), Inches(0.35), title, font_size=title_size, color=Theme.primary_dark, bold=True)
    add_bullets(slide, x + Inches(0.18), y + Inches(0.43), w - Inches(0.28), h - Inches(0.52), list(lines), font_size=body_size, color=Theme.text)


def add_number_card(slide, x, y, w, h, number: str, title: str, lines: Sequence[str]):
    add_shape_rect(slide, x, y, w, h, Theme.white, Theme.border, radius=True)
    circle = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, x + Inches(0.12), y + Inches(0.12), Inches(0.45), Inches(0.45))
    circle.fill.solid()
    circle.fill.fore_color.rgb = Theme.primary
    circle.line.color.rgb = Theme.primary
    add_textbox(slide, x + Inches(0.12), y + Inches(0.13), Inches(0.45), Inches(0.38), number, font_size=16, color=Theme.white, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(slide, x + Inches(0.68), y + Inches(0.12), w - Inches(0.8), Inches(0.32), title, font_size=15, color=Theme.primary_dark, bold=True)
    add_bullets(slide, x + Inches(0.16), y + Inches(0.52), w - Inches(0.24), h - Inches(0.62), list(lines), font_size=12, color=Theme.text)


def cover_slide(prs: Presentation, title: str, subtitle: str, deck_label: str, audience: str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, Theme.bg)
    add_shape_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(1.0), Theme.primary)
    add_shape_rect(slide, Inches(8.6), Inches(0), Inches(4.733), Inches(7.5), Theme.primary_light)
    add_shape_rect(slide, Inches(8.95), Inches(0.55), Inches(3.95), Inches(6.3), Theme.white, Theme.border, radius=True)
    add_textbox(slide, Inches(0.75), Inches(1.25), Inches(7.2), Inches(1.2), title, font_size=28, color=Theme.primary_dark, bold=True)
    add_textbox(slide, Inches(0.78), Inches(2.30), Inches(6.5), Inches(0.8), subtitle, font_size=16, color=Theme.text)
    add_section_tag(slide, deck_label, x=Inches(0.78), y=Inches(3.15), w=Inches(2.45), h=Inches(0.42))
    add_card(
        slide,
        Inches(0.78),
        Inches(3.75),
        Inches(6.55),
        Inches(1.85),
        "适用汇报对象",
        [audience, "红白浅色风格，适合正式商务汇报与项目宣讲。"],
        fill=Theme.white,
    )
    add_textbox(slide, Inches(0.78), Inches(6.45), Inches(4.2), Inches(0.3), "输出形式：可编辑 PPTX 文件", font_size=10, color=Theme.muted)
    add_textbox(slide, Inches(9.2), Inches(1.0), Inches(3.25), Inches(0.45), "汇报关键词", font_size=17, color=Theme.primary_dark, bold=True, align=PP_ALIGN.CENTER)
    keywords = [
        "五算全周期审计",
        "三超智能识别",
        "穿透式疑点核查",
        "风险评估与根因分析",
        "底稿与报告自动生成",
    ]
    top = 1.65
    for word in keywords:
        add_shape_rect(slide, Inches(9.2), Inches(top), Inches(3.25), Inches(0.55), Theme.soft, Theme.border, radius=True)
        add_textbox(slide, Inches(9.35), Inches(top + 0.08), Inches(2.95), Inches(0.3), word, font_size=12, color=Theme.text, align=PP_ALIGN.CENTER)
        top += 0.72
    add_textbox(slide, Inches(9.25), Inches(6.15), Inches(3.0), Inches(0.45), "Engineering Cost Audit Agent", font_size=12, color=Theme.primary, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_FAMILY_EN)
    return slide


def toc_slide(prs: Presentation, title: str, items: Sequence[str], page_num: int):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_title(slide, title, "以章节方式组织内容，适合快速导航演示。", page_num)
    add_section_tag(slide, "CONTENTS")
    col_x = [Inches(0.75), Inches(6.85)]
    positions = [(0, 4), (4, len(items))]
    for col, (start, end) in enumerate(positions):
        y = 1.7
        for idx in range(start, end):
            item = items[idx]
            add_number_card(
                slide,
                col_x[col],
                Inches(y),
                Inches(5.55),
                Inches(1.0),
                f"{idx + 1:02d}",
                item,
                ["本章聚焦关键内容，不堆叠细碎信息。"],
            )
            y += 1.15
    return slide


def two_column_slide(
    prs: Presentation,
    title: str,
    subtitle: str,
    left_title: str,
    left_lines: Sequence[str],
    right_title: str,
    right_lines: Sequence[str],
    page_num: int,
    tag: str,
):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_title(slide, title, subtitle, page_num)
    add_section_tag(slide, tag)
    add_card(slide, Inches(0.72), Inches(1.65), Inches(5.95), Inches(5.2), left_title, left_lines, fill=Theme.white)
    add_card(slide, Inches(6.95), Inches(1.65), Inches(5.65), Inches(5.2), right_title, right_lines, fill=Theme.soft_alt, accent=Theme.rose)
    return slide


def grid_slide(
    prs: Presentation,
    title: str,
    subtitle: str,
    cards: Sequence[tuple[str, Sequence[str]]],
    page_num: int,
    tag: str,
    columns: int = 2,
):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_title(slide, title, subtitle, page_num)
    add_section_tag(slide, tag)
    left = 0.72
    top = 1.7
    gap_x = 0.3
    gap_y = 0.28
    width = 5.95 if columns == 2 else 4.0
    height = 1.95 if columns == 2 else 1.7
    for idx, (card_title, lines) in enumerate(cards):
        row = idx // columns
        col = idx % columns
        x = Inches(left + col * (width + gap_x))
        y = Inches(top + row * (height + gap_y))
        add_card(slide, x, y, Inches(width), Inches(height), card_title, lines, fill=Theme.white if idx % 2 == 0 else Theme.soft_alt, accent=Theme.primary if idx % 2 == 0 else Theme.rose)
    return slide


def process_slide(
    prs: Presentation,
    title: str,
    subtitle: str,
    steps: Sequence[tuple[str, str]],
    page_num: int,
    tag: str,
):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_title(slide, title, subtitle, page_num)
    add_section_tag(slide, tag)
    box_w = 2.2
    gap = 0.22
    start_x = 0.72
    y = 2.35
    for idx, (step_title, step_text) in enumerate(steps):
        x = Inches(start_x + idx * (box_w + gap))
        add_shape_rect(slide, x, Inches(y), Inches(box_w), Inches(2.15), Theme.white, Theme.border, radius=True)
        add_shape_rect(slide, x, Inches(y), Inches(box_w), Inches(0.38), Theme.primary if idx % 2 == 0 else Theme.rose, Theme.primary if idx % 2 == 0 else Theme.rose, radius=True)
        add_textbox(slide, x + Inches(0.08), Inches(y + 0.05), Inches(box_w - 0.16), Inches(0.22), f"{idx + 1:02d} {step_title}", font_size=13, color=Theme.white, bold=True, align=PP_ALIGN.CENTER)
        add_textbox(slide, x + Inches(0.12), Inches(y + 0.56), Inches(box_w - 0.24), Inches(1.4), step_text, font_size=13, color=Theme.text)
        if idx < len(steps) - 1:
            add_shape_rect(slide, x + Inches(box_w), Inches(y + 0.95), Inches(gap), Inches(0.12), Theme.primary_light, Theme.primary_light)
    add_textbox(slide, Inches(0.75), Inches(5.3), Inches(11.7), Inches(0.65), "通过“输入理解—知识支撑—分析推理—成果输出—运维保障”的闭环，形成可持续迭代的工程审计智能能力。", font_size=16, color=Theme.primary_dark, bold=True, align=PP_ALIGN.CENTER)
    return slide


def comparison_slide(prs: Presentation, title: str, subtitle: str, left_points: Sequence[str], right_points: Sequence[str], page_num: int, tag: str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_title(slide, title, subtitle, page_num)
    add_section_tag(slide, tag)
    add_shape_rect(slide, Inches(0.85), Inches(1.8), Inches(5.65), Inches(4.7), Theme.white, Theme.border, radius=True)
    add_shape_rect(slide, Inches(6.85), Inches(1.8), Inches(5.65), Inches(4.7), Theme.soft_alt, Theme.border, radius=True)
    add_textbox(slide, Inches(1.1), Inches(2.0), Inches(5.1), Inches(0.35), "传统模式", font_size=20, color=Theme.primary_dark, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(slide, Inches(7.08), Inches(2.0), Inches(5.1), Inches(0.35), "智能体模式", font_size=20, color=Theme.primary_dark, bold=True, align=PP_ALIGN.CENTER)
    add_bullets(slide, Inches(1.0), Inches(2.55), Inches(5.25), Inches(3.5), list(left_points), font_size=17)
    add_bullets(slide, Inches(7.0), Inches(2.55), Inches(5.25), Inches(3.5), list(right_points), font_size=17)
    return slide


def table_slide(prs: Presentation, title: str, subtitle: str, headers: Sequence[str], rows: Sequence[Sequence[str]], page_num: int, tag: str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_title(slide, title, subtitle, page_num)
    add_section_tag(slide, tag)
    left = Inches(0.72)
    top = Inches(1.8)
    width = Inches(12.0)
    row_h = 0.6
    col_widths = [1.8, 2.6, 1.4, 3.4, 2.0]
    current_x = left
    for idx, header in enumerate(headers):
        w = Inches(col_widths[idx])
        add_shape_rect(slide, current_x, top, w, Inches(row_h), Theme.primary, Theme.primary)
        add_textbox(slide, current_x + Inches(0.05), top + Inches(0.12), w - Inches(0.1), Inches(0.25), header, font_size=12, color=Theme.white, bold=True, align=PP_ALIGN.CENTER)
        current_x += w
    current_y = top + Inches(row_h)
    for row_idx, row in enumerate(rows):
        current_x = left
        fill = Theme.white if row_idx % 2 == 0 else Theme.soft_alt
        for col_idx, cell in enumerate(row):
            w = Inches(col_widths[col_idx])
            add_shape_rect(slide, current_x, current_y, w, Inches(row_h), fill, Theme.border)
            add_textbox(slide, current_x + Inches(0.05), current_y + Inches(0.09), w - Inches(0.1), Inches(0.35), cell, font_size=11, color=Theme.text, align=PP_ALIGN.CENTER)
            current_x += w
        current_y += Inches(row_h)
    return slide


def quadrant_slide(prs: Presentation, title: str, subtitle: str, items: Sequence[tuple[str, Sequence[str]]], page_num: int, tag: str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_title(slide, title, subtitle, page_num)
    add_section_tag(slide, tag)
    positions = [
        (Inches(0.8), Inches(1.75)),
        (Inches(6.75), Inches(1.75)),
        (Inches(0.8), Inches(4.2)),
        (Inches(6.75), Inches(4.2)),
    ]
    for idx, ((card_title, lines), (x, y)) in enumerate(zip(items, positions)):
        add_card(slide, x, y, Inches(5.75), Inches(2.1), card_title, lines, fill=Theme.white if idx % 2 == 0 else Theme.soft_alt, accent=Theme.primary if idx < 2 else Theme.rose, title_size=17, body_size=13)
    center = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, Inches(5.75), Inches(3.05), Inches(1.8), Inches(1.1))
    center.fill.solid()
    center.fill.fore_color.rgb = Theme.primary
    center.line.color.rgb = Theme.primary
    add_textbox(slide, Inches(5.78), Inches(3.28), Inches(1.74), Inches(0.36), "AI数智审计", font_size=15, color=Theme.white, bold=True, align=PP_ALIGN.CENTER)
    return slide


def timeline_slide(prs: Presentation, title: str, subtitle: str, phases: Sequence[tuple[str, str]], page_num: int, tag: str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_title(slide, title, subtitle, page_num)
    add_section_tag(slide, tag)
    add_shape_rect(slide, Inches(1.0), Inches(3.45), Inches(11.3), Inches(0.08), Theme.primary_light, Theme.primary_light)
    for idx, (phase, desc) in enumerate(phases):
        x = 1.1 + idx * 2.9
        circle = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, Inches(x), Inches(3.1), Inches(0.55), Inches(0.55))
        circle.fill.solid()
        circle.fill.fore_color.rgb = Theme.primary if idx < 2 else Theme.rose
        circle.line.color.rgb = circle.fill.fore_color.rgb
        add_textbox(slide, Inches(x - 0.2), Inches(2.1), Inches(1.0), Inches(0.4), phase, font_size=15, color=Theme.primary_dark, bold=True, align=PP_ALIGN.CENTER)
        add_shape_rect(slide, Inches(x - 0.65), Inches(3.85), Inches(1.9), Inches(1.35), Theme.white if idx % 2 == 0 else Theme.soft_alt, Theme.border, radius=True)
        add_textbox(slide, Inches(x - 0.55), Inches(4.0), Inches(1.7), Inches(0.95), desc, font_size=12, color=Theme.text, align=PP_ALIGN.CENTER)
    return slide


def ending_slide(prs: Presentation, title: str, subtitle: str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, Theme.primary)
    add_shape_rect(slide, Inches(0.65), Inches(0.75), Inches(12.0), Inches(6.0), Theme.primary_dark, Theme.primary_dark, radius=True)
    add_textbox(slide, Inches(1.2), Inches(2.0), Inches(10.8), Inches(0.8), title, font_size=30, color=Theme.white, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(slide, Inches(1.6), Inches(3.1), Inches(10.0), Inches(0.8), subtitle, font_size=16, color=Theme.primary_light, align=PP_ALIGN.CENTER)
    add_textbox(slide, Inches(4.45), Inches(5.45), Inches(4.4), Inches(0.35), "Thanks for your attention", font_size=13, color=Theme.white, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_FAMILY_EN)
    return slide


def build_intro_deck():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    cover_slide(
        prs,
        "工程两算智能体产品介绍",
        "面向能源电力行业内部审计的 AI 工程投资审计产品",
        "产品介绍版 · 16页",
        "管理层 / 审计负责人 / 风控负责人 / 业务部门负责人",
    )
    toc_slide(
        prs,
        "目录",
        [
            "行业背景与审计挑战",
            "产品定位与目标用户",
            "核心业务场景",
            "产品能力全景",
            "价值成果与建设意义",
            "结语",
        ],
        2,
    )
    two_column_slide(
        prs,
        "能源电力工程审计进入智能化升级阶段",
        "行业复杂度提升、监管要求趋严、审计数字化转型提速，正在推动工程两算审计能力升级。",
        "外部趋势",
        [
            "新能源与电网工程项目数量快速增长，投资规模大、建设周期长。",
            "造价、合同、进度、付款等信息分散在多个业务系统中，审计跨系统协同压力持续上升。",
            "国家与行业对数据安全、审计留痕、合规复核提出更高要求。",
        ],
        "建设窗口",
        [
            "大模型、RAG、知识图谱与规则引擎技术日趋成熟。",
            "企业内部数据基础逐步完善，具备建设行业智能体的落地条件。",
            "内部审计从事后核查向事前事中预警转型，亟需可复制的智能工具。",
        ],
        3,
        "BACKGROUND",
    )
    grid_slide(
        prs,
        "传统工程两算审计面临四大痛点",
        "当前模式高度依赖人工经验与跨系统核对，效率、覆盖率和可追溯性均存在瓶颈。",
        [
            ("数据分散", ["PMS、合同、财务、造价、物资系统割裂，人工汇总口径难统一。"]),
            ("计算繁琐", ["五算逐层比对、三超判定、分项差异拆解需要大量手工处理。"]),
            ("疑点定位慢", ["发现异常后难以快速追溯到合同、签证、付款和审批环节。"]),
            ("成果输出重", ["底稿、疑点清单和审计报告依赖人工整理，复用率低、周期长。"]),
        ],
        4,
        "PAIN POINTS",
    )
    two_column_slide(
        prs,
        "产品定位：AI驱动的工程投资审计专用智能体",
        "不是通用聊天工具，而是围绕能源电力工程审计流程打造的行业化、规则化、成果化产品。",
        "产品定义",
        [
            "聚焦风电、光伏、输电、配电等工程场景。",
            "覆盖估算、概算、预算、结算、决算“五算”全周期。",
            "围绕三超识别、疑点核查、风险评估、成果生成构建能力闭环。",
        ],
        "核心能力标签",
        [
            "全周期：五算逐层分析",
            "全口径：多系统数据融合",
            "穿透式：疑点到原始数据追溯",
            "标准化：底稿、报告自动生成",
        ],
        5,
        "POSITIONING",
    )
    grid_slide(
        prs,
        "覆盖审计、管理、运维三类核心用户",
        "不同用户角色共享同一平台，但关注点与使用深度各不相同。",
        [
            ("核心用户", ["内部审计人员、造价审计人员、大数据审计岗。", "关注单项目审计、专项核查、疑点取证与底稿编制。"]),
            ("管理用户", ["审计负责人、风控负责人、投资管理负责人。", "关注风险态势、审计成果审核、整改督办与决策支撑。"]),
            ("运维用户", ["系统管理员、模型管理员、数据管理员。", "关注权限配置、模型规则维护、数据接入与系统监控。"]),
        ],
        6,
        "USERS",
        columns=3,
    )
    grid_slide(
        prs,
        "聚焦六大内审业务场景",
        "从单项目竣工决算到集团级专项治理，形成审计工作常见场景全覆盖。",
        [
            ("工程竣工决算审计", ["自动比对五算数据，识别三超现象，形成标准化审计结论。"]),
            ("三超专项治理", ["批量筛查超估算、超概算、超预算项目，输出问题清单与整改建议。"]),
            ("变更签证核查", ["识别无审批、无依据、超范围、超单价等不合规签证。"]),
            ("大额费用核查", ["对主设备、建安费、补偿费等重点费用开展穿透式分析。"]),
            ("投资风险预警", ["对在建项目造价执行情况进行实时监测和风险提醒。"]),
            ("成果自动生成", ["输出疑点清单、底稿、报告，支撑归档与上会汇报。"]),
        ],
        7,
        "SCENARIOS",
        columns=3,
    )
    process_slide(
        prs,
        "从输入到成果，形成完整审计闭环",
        "产品能力不是单点功能堆叠，而是围绕真实内审流程进行串联设计。",
        [
            ("输入解析", "支持自然语言、项目编号/名称、Excel/CSV 文件导入，自动识别项目与分析目标。"),
            ("知识与数据", "接入企业多系统数据，并由知识图谱、RAG 知识库提供专业支撑。"),
            ("分析推理", "实现五算比对、三超识别、疑点挖掘、风险评估和根因分析。"),
            ("成果输出", "生成结构化数据、可视化图表、疑点清单、底稿与审计报告。"),
            ("运行保障", "通过权限、日志、规则配置与监控告警确保安全稳定运行。"),
        ],
        8,
        "END-TO-END",
    )
    two_column_slide(
        prs,
        "自然语言驱动，降低审计使用门槛",
        "产品能够把口语化提问转换为标准化审计指令，让复杂分析以更自然的方式触发。",
        "输入示例",
        [
            "“查一下 XX 输电项目算得对不对”",
            "“把近一年超预算的光伏项目筛出来”",
            "“这个项目超支的主要原因是什么”",
        ],
        "系统能力",
        [
            "自动提取项目名称、工程类型、核算阶段、时间范围、分析目标。",
            "用户要素不完整时发起多轮澄清，补齐关键信息。",
            "保留会话上下文，支持连续追问与下钻分析。",
        ],
        9,
        "INTENT",
    )
    two_column_slide(
        prs,
        "知识图谱与 RAG 知识库支撑专业审计",
        "把制度、定额、案例与业务数据一起组织起来，提升分析的专业深度与结论可解释性。",
        "数据支撑",
        [
            "对接 PMS、合同、财务、造价、物资等系统，形成多源数据统一口径。",
            "自动完成含税/不含税转换、计量单位统一、版本校验和无效数据剔除。",
            "支持从异常金额反向追溯到原始系统、库表、合同、签证和付款记录。",
        ],
        "知识支撑",
        [
            "整合行业造价定额、审计规范、企业制度、历史案例和违规手法库。",
            "知识图谱刻画项目实体、核算节点、规则关系和业务流程。",
            "RAG 检索为模型生成提供依据，降低“会说不会证”的风险。",
        ],
        10,
        "KNOWLEDGE",
    )
    two_column_slide(
        prs,
        "自动比对、自动识别、自动定位",
        "基于五算链条和行业规则，实现工程两算审计中最核心的识别能力。",
        "三超识别",
        [
            "自动完成估算→概算→预算→结算→决算逐层金额比对。",
            "按工程类型执行差异化阈值，自动判定超估算、超概算、超预算。",
            "按建筑、安装、设备、其他费用等分项拆解，定位超支核心模块。",
        ],
        "疑点挖掘",
        [
            "识别数据异常、逻辑异常、流程异常与重复计价等通用疑点。",
            "识别设备采购价异常、青苗补偿费超概算、吊装费无台班记录等行业特色疑点。",
            "输出标准化疑点编号、描述、涉及金额、来源依据与核实建议。",
        ],
        11,
        "ANALYTICS",
    )
    two_column_slide(
        prs,
        "不仅发现问题，更能解释问题",
        "产品将风险等级判定与根因分析结合起来，帮助审计人员快速形成判断与建议。",
        "风险评估",
        [
            "从成本、合规、进度三个维度量化项目风险。",
            "按超支金额、超支率和影响程度划分重大、较大、一般、轻微风险。",
            "自动生成风险提示、潜在后果和初步处置建议。",
        ],
        "根因分析",
        [
            "结合知识图谱定位概算漏项、设计变更频繁、签证不规范等根因。",
            "补充输电地形复杂、新能源设备价格波动等行业特征成因。",
            "计算根因贡献占比，为整改建议和责任分析提供支撑。",
        ],
        12,
        "RISK & RCA",
    )
    grid_slide(
        prs,
        "让审计成果从“人工整理”变为“智能产出”",
        "产品输出不是单一结果页面，而是可直接用于工作流转和归档的标准成果包。",
        [
            ("审计疑点清单", ["输出疑点编号、类型、金额、数据来源、核实建议，可直接用于取证。"]),
            ("审计工作底稿", ["自动汇总数据、结论、依据和过程记录，降低底稿编制工作量。"]),
            ("审计报告", ["支持精简版与详细版，适用于领导汇报、审计归档与整改下发。"]),
            ("多格式导出", ["支持 Word、PDF、Excel、JSON 等格式，便于归档与系统对接。"]),
        ],
        13,
        "OUTPUTS",
    )
    quadrant_slide(
        prs,
        "四大核心价值，驱动内审模式升级",
        "智能体的价值不仅在于“更快”，更在于构建稳定、可复制、可追溯的审计能力。",
        [
            ("效率提升", ["单项目审计由天级缩短到分钟级，批量审计效率显著提升。"]),
            ("精准提升", ["三超识别、疑点覆盖、风险发现能力优于纯人工模式。"]),
            ("合规保障", ["全流程留痕、依据可查、结论可复核，满足审计合规要求。"]),
            ("决策支撑", ["风险分布、重点问题和整改方向可视化呈现，支撑管理决策。"]),
        ],
        14,
        "VALUE",
    )
    comparison_slide(
        prs,
        "推动工程审计从“人海战术”走向“AI数智审计”",
        "产品建设的意义，在于把分散经验沉淀为平台能力，推动企业内审体系升级。",
        [
            "依赖人工跨系统核对，经验难复制。",
            "发现问题后追溯链路长，响应较慢。",
            "成果格式不统一，底稿复用率低。",
            "审计更多停留在事后核查。",
        ],
        [
            "统一入口触发审计流程，规则与知识沉淀为组织资产。",
            "从疑点直接追溯合同、签证、付款和审批链路。",
            "底稿、报告与结构化数据同步生成，成果标准化。",
            "支持事前事中预警，提升投资风险管控主动性。",
        ],
        15,
        "MEANING",
    )
    ending_slide(
        prs,
        "感谢聆听",
        "工程两算智能体，助力能源电力企业实现更高效、更精准、更可信的工程投资审计。",
    )
    return prs


def build_solution_deck():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    cover_slide(
        prs,
        "工程两算智能体产品解决方案",
        "能源电力行业工程投资审计智能化建设方案",
        "解决方案版 · 24页",
        "信息化部门 / 数字化中心 / 技术评审组 / 项目实施团队",
    )
    toc_slide(
        prs,
        "目录",
        [
            "建设背景与目标",
            "总体架构设计",
            "业务能力方案",
            "数据与接口方案",
            "安全与部署方案",
            "运维与交付方案",
        ],
        2,
    )
    two_column_slide(
        prs,
        "项目建设背景",
        "工程两算审计已经从“数据能否拿到”转向“数据如何统一、分析如何自动化、结果如何闭环”。",
        "现状特征",
        [
            "工程项目数量多、投资规模大、建设周期长，审计对象持续扩展。",
            "造价、合同、财务、物资、进度等信息分散在多个业务系统中。",
            "内部审计既要提高覆盖率，也要满足合规、追溯和留痕要求。",
        ],
        "建设动因",
        [
            "人工对账和逐条排查效率不足，难以支撑批量项目审计。",
            "数据口径不一致导致判断标准不统一，影响结论稳定性。",
            "大模型与知识工程融合，已经具备打造行业审计智能体的条件。",
        ],
        3,
        "BACKGROUND",
    )
    grid_slide(
        prs,
        "建设目标与设计原则",
        "方案既要解决业务问题，也要满足企业级系统建设对安全、标准、可扩展的要求。",
        [
            ("建设目标1", ["建立统一的工程两算审计智能分析平台。"]),
            ("建设目标2", ["实现五算比对、三超识别、疑点挖掘和成果输出自动化。"]),
            ("建设目标3", ["打通企业现有系统，形成统一数据口径与追溯链路。"]),
            ("建设目标4", ["满足安全合规、可运维、可扩展、可验收的落地要求。"]),
            ("设计原则", ["标准化、安全性、高可用、可扩展、可追溯。"]),
        ],
        4,
        "TARGETS",
        columns=3,
    )
    process_slide(
        prs,
        "总体解决方案蓝图",
        "采用分层架构设计，自上而下形成用户交互、业务智能、数据服务和基础资源的清晰边界。",
        [
            ("用户交互层", "Web 工作台、对话式窗口、RESTful API，承载审计任务发起与成果查看。"),
            ("意图解析层", "NLU、要素提取、多轮澄清、上下文记忆与权限前置校验。"),
            ("核心分析层", "RAG、知识图谱、规则引擎与大模型推理协同完成审计分析。"),
            ("数据服务层", "接入多业务系统并执行清洗、标准化、血缘追溯和存储管理。"),
            ("基础设施层", "算力、数据库、安全、日志、部署环境共同支撑稳定运行。"),
        ],
        5,
        "ARCHITECTURE",
    )
    grid_slide(
        prs,
        "多入口统一接入方案",
        "面向不同用户群体提供统一的任务入口，减少学习成本，便于能力复用。",
        [
            ("Web端审计工作台", ["适合日常审计、批量任务发起、结果浏览与成果导出。"]),
            ("对话式交互窗口", ["适合自然语言提问、连续追问、下钻分析和快速核查。"]),
            ("RESTful API", ["适合与 OA、BI、审计系统及第三方平台进行能力集成。"]),
        ],
        6,
        "ENTRY",
        columns=3,
    )
    two_column_slide(
        prs,
        "输入解析与审计指令标准化方案",
        "通过意图识别与实体抽取，把口语化需求转换为系统可执行的标准审计任务。",
        "输入侧能力",
        [
            "支持自然语言文本、项目名称/编码、Excel/CSV 三种输入方式。",
            "自动识别项目、工程类型、核算阶段、分析目标与时间范围。",
            "信息缺失时自动发起多轮澄清，减少用户误操作。",
        ],
        "输出侧结果",
        [
            "生成标准化审计指令，驱动后续数据拉取和分析流程。",
            "基于用户角色与项目编码进行细粒度权限校验。",
            "保留会话上下文，支持连续追问与任务延续。",
        ],
        7,
        "INTENT",
    )
    quadrant_slide(
        prs,
        "分析引擎：规则、知识与模型协同工作",
        "方案强调“确定性规则 + 专业知识 + 关系网络 + 语义推理”的组合，而非单纯依赖大模型。",
        [
            ("RAG 检索", ["检索造价定额、审计规范、企业制度与历史案例，支撑专业问答与结论引用。"]),
            ("知识图谱", ["组织项目实体、核算节点、规则关系与业务血缘，支撑穿透分析。"]),
            ("规则引擎", ["承担三超阈值、风险等级、疑点识别等确定性计算与判断。"]),
            ("大模型推理", ["负责意图理解、根因归纳、结论组织与成果文本生成。"]),
        ],
        8,
        "ENGINE",
    )
    two_column_slide(
        prs,
        "五算逐层比对与三超识别逻辑",
        "五算比对是方案核心业务能力之一，要求计算逻辑确定、阈值规则可配置、结果可复核。",
        "比对逻辑",
        [
            "按估算→概算→预算→结算→决算逐层比较金额变化。",
            "自动计算差异金额与差异率，差异率=(后一阶段-前一阶段)/前一阶段×100%。",
            "形成全流程比对链，支持逐阶段下钻和版本对比。",
        ],
        "阈值判定",
        [
            "风电/光伏：超概算>5%，超预算>3%，超估算>10%。",
            "输电工程：超概算>8%，超预算>3%，超估算>10%。",
            "阈值支持可视化配置，适配企业管理要求变化。",
        ],
        9,
        "THRESHOLDS",
    )
    two_column_slide(
        prs,
        "分项费用差异拆解与超支定位",
        "将总额差异拆分为分项费用差异，帮助审计人员快速定位重点风险环节。",
        "拆解范围",
        [
            "建筑工程费",
            "安装工程费",
            "设备购置费",
            "其他费用",
            "预备费",
        ],
        "输出结果",
        [
            "分项差异金额与差异占比。",
            "超支主因项与关键贡献项排序。",
            "支撑后续疑点核查与根因分析的聚焦范围。",
        ],
        10,
        "BREAKDOWN",
    )
    two_column_slide(
        prs,
        "通用疑点与行业特色疑点双引擎识别",
        "疑点识别采用“通用规则 + 行业场景”组合策略，既保障通用覆盖，也突出电力行业专业性。",
        "通用疑点",
        [
            "同一阶段多版本冲突、金额异常变动、篡改痕迹。",
            "工程量与金额不匹配、材料单价明显异常、重复计价。",
            "审批缺失、流程跳转异常、签证缺少依据等流程问题。",
        ],
        "行业疑点",
        [
            "主设备采购价与概算价差过大，设备造价占比异常。",
            "输电线路青苗补偿费超概算，风电吊装费缺少台班记录。",
            "光伏征地费用归集错误、政策补贴或碳成本调整未入账。",
        ],
        11,
        "ISSUES",
    )
    two_column_slide(
        prs,
        "成本、合规、进度三维风险评估",
        "风险评估不是简单打标签，而是让审计结论具备优先级排序与管理决策价值。",
        "风险维度",
        [
            "成本风险：超支规模及其对度电成本、IRR、投资收益的影响。",
            "合规风险：是否违反法规、制度，是否触发整改或问责。",
            "进度风险：是否影响并网、投产、付款与履约节奏。",
        ],
        "风险分级",
        [
            "重大：超支金额>500万/超支率>15%，或触发法规级风险。",
            "较大：超支金额100-500万/超支率8-15%，存在明显流程缺失。",
            "一般与轻微：重点区分数据口径问题与低影响偏差。",
        ],
        12,
        "RISK",
    )
    two_column_slide(
        prs,
        "从异常结果到业务根因的穿透式分析",
        "根因分析能力用于把“发现问题”转化为“解释问题、支撑整改”的闭环能力。",
        "根因类型",
        [
            "概算编制漏项、设计变更频繁、现场签证不规范。",
            "材料/设备价格波动、计量错误、审批流程缺失。",
            "输电地形复杂、新能源设备价格波动等行业特有因素。",
        ],
        "分析结果",
        [
            "定位核心业务环节与关联责任链路。",
            "量化根因贡献占比，明确主因和次因。",
            "为整改建议与后续复核提供明确抓手。",
        ],
        13,
        "ROOT CAUSE",
    )
    grid_slide(
        prs,
        "标准化成果输出与多格式导出",
        "方案将分析结果统一沉淀为结构化与文档化成果，支持后续流程衔接与系统集成。",
        [
            ("结构化 JSON", ["输出项目基础信息、比对结果、疑点、风险、根因与整改建议。"]),
            ("可视化图表", ["生成五算对比图、分项占比图、热力图、分布图等。"]),
            ("审计工作成果", ["自动生成疑点清单、工作底稿、审计报告精简版和详细版。"]),
            ("多格式导出", ["支持 Word、PDF、Excel 等文件导出，便于归档和流转。"]),
        ],
        14,
        "OUTPUTS",
    )
    grid_slide(
        prs,
        "多源数据接入全景图",
        "数据方案的重点是打通审计全业务链路，而不是只接入单一造价系统。",
        [
            ("PMS 系统", ["工程基础信息、工程量、工程进度等核心业务数据。"]),
            ("合同管理系统", ["合同基础信息、变更签证、履约进度。"]),
            ("财务核算系统", ["付款记录、决算数据、费用归集明细。"]),
            ("造价管理系统", ["五算数据、造价定额、调整记录。"]),
            ("物资管理系统", ["设备与材料采购数据、供应商信息。"]),
            ("外部数据源", ["行业规范、定额、市场价格、OA/档案系统接口。"]),
        ],
        15,
        "DATA SOURCES",
        columns=3,
    )
    two_column_slide(
        prs,
        "数据清洗、标准化与质量校验机制",
        "方案通过统一口径和质量控制，确保跨系统数据进入分析前已经达到可审计状态。",
        "标准化机制",
        [
            "统一编码、日期、金额、计量单位和含税/不含税口径。",
            "剔除草稿、作废、重复和无效版本数据。",
            "补全缺失字段并记录版本号、生效时间、更新人信息。",
        ],
        "质量指标",
        [
            "完整性：关键字段非空率≥99%。",
            "准确性：跨系统比对与逻辑校验后达到≥99.5%。",
            "一致性与及时性：差异为0，增量同步 T+1，核心数据准实时。",
        ],
        16,
        "DATA QUALITY",
    )
    two_column_slide(
        prs,
        "支撑审计可复核的数据血缘追溯体系",
        "从疑点结果反向追溯到原始数据链路，是本方案区别于普通分析平台的重要能力。",
        "血缘展示",
        [
            "可视化展示数据来源系统、库表、接口、加工节点和目标对象。",
            "支持按层级展开查看从决算到合同、签证、付款、审批的完整链路。",
            "追溯链可导出，便于审计留档与复核。",
        ],
        "业务价值",
        [
            "让异常结论具备依据来源，提升结果可信度。",
            "减少人工追根溯源的时间成本。",
            "满足内部审计、巡视巡察与外部审计的可追溯要求。",
        ],
        17,
        "LINEAGE",
    )
    two_column_slide(
        prs,
        "标准化接口设计方案",
        "接口设计遵循统一规范，以确保系统对接成本可控、版本演进可管理。",
        "设计原则",
        [
            "统一采用 RESTful API + JSON + UTF-8 编码。",
            "接口命名规范、参数结构统一、返回格式一致。",
            "支持身份认证、权限校验、日志记录、容错重试与版本管理。",
        ],
        "运维要求",
        [
            "全量记录调用时间、调用方、参数、结果、错误信息。",
            "支持监控告警、失败重试和旧版本兼容过渡。",
            "满足高可用与可审计要求，便于后续扩展新系统。",
        ],
        18,
        "INTERFACES",
    )
    table_slide(
        prs,
        "关键接口清单与能力映射",
        "核心接口围绕工程基础、合同、财务、造价、物资等主题展开，覆盖关键审计数据。",
        ["对接系统", "接口名称", "类型", "核心用途", "响应要求"],
        [
            ["PMS", "工程基础信息查询", "GET", "获取项目编码、名称、类型、周期、状态", "≤1秒"],
            ["PMS", "工程量信息查询", "GET", "获取分项工程量及计量信息", "≤2秒"],
            ["合同", "工程变更签证查询", "GET", "获取签证原因、金额、审批流程", "≤2秒"],
            ["财务", "工程付款记录查询", "GET", "获取付款金额、时间、合同映射", "≤2秒"],
            ["造价", "五算数据查询", "GET", "获取五算金额与分项费用", "≤3秒"],
            ["物资", "设备采购数据查询", "GET", "获取设备规格、单价、金额、供应商", "≤2秒"],
        ],
        19,
        "KEY APIS",
    )
    quadrant_slide(
        prs,
        "数据、权限、模型、操作四位一体安全体系",
        "安全方案覆盖数据链路、访问控制、模型输出与管理操作四个维度，满足企业级合规要求。",
        [
            ("数据安全", ["HTTPS 加密传输、敏感信息脱敏展示、备份恢复、分级管控。"]),
            ("权限安全", ["RBAC、项目级授权、密码复杂度、登录超时和异常告警。"]),
            ("模型安全", ["提示词注入防护、敏感数据拦截、推理日志可追溯。"]),
            ("操作安全", ["重要操作二次确认、全程留痕、异常导出与越权行为告警。"]),
        ],
        20,
        "SECURITY",
    )
    two_column_slide(
        prs,
        "私有化与混合云双部署模式",
        "方案充分考虑能源电力企业的数据安全要求，同时为不同单位提供差异化部署路径。",
        "私有化部署",
        [
            "全部能力部署在企业内网或私有云环境中，数据不出域。",
            "适用于对数据安全、等保和内网隔离要求较高的单位。",
            "更便于与内部身份体系、数据库和日志审计平台深度集成。",
        ],
        "混合云部署",
        [
            "核心数据位于私有云，非敏感推理与展示能力可部署在云侧。",
            "在保障核心数据安全的前提下兼顾部署效率和弹性扩展。",
            "适用于希望快速上线并逐步增强能力的组织。",
        ],
        21,
        "DEPLOYMENT",
    )
    grid_slide(
        prs,
        "系统管理、规则配置与运维监控方案",
        "运维体系既支撑日常运行，也支撑规则演进和持续优化。",
        [
            ("用户与权限管理", ["支持用户、角色、项目级权限、权限申请与审批流程。"]),
            ("模型与规则管理", ["支持提示词模板、三超阈值、风险分级、疑点规则可视化配置。"]),
            ("数据管理", ["支持数据源配置、缓存策略、更新日志查询与异常告警。"]),
            ("日志审计", ["记录用户操作、系统运行、接口调用、模型推理过程与异常信息。"]),
            ("系统监控", ["实时监控 CPU、内存、磁盘、数据接入和模型状态。"]),
            ("告警处置", ["对接邮件和系统提示，快速定位数据接入失败、推理异常等问题。"]),
        ],
        22,
        "OPERATIONS",
        columns=3,
    )
    timeline_slide(
        prs,
        "交付内容、验收标准与实施路径",
        "通过阶段化交付与量化验收，保障方案可评估、可上线、可扩展。",
        [
            ("基础版", "打通数据接入、三超识别、基础疑点与成果导出。"),
            ("增强版", "支持批量审计、根因分析、风险分级、完整底稿报告。"),
            ("预警版", "支持在建项目监测、跨项目对比、风险看板与整改跟踪。"),
            ("协同版", "打通 OA、内控、巡视巡察等生态系统，形成闭环协同。"),
        ],
        23,
        "DELIVERY",
    )
    ending_slide(
        prs,
        "结语：构建可落地、可扩展、可持续演进的工程审计智能平台",
        "以工程两算审计为切入点，沉淀行业规则、数据能力和审计知识，形成能源电力内审数字化新底座。",
    )
    return prs


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    intro = build_intro_deck()
    solution = build_solution_deck()
    intro_path = OUT_DIR / "engineering-cost-agent-product-introduction.pptx"
    solution_path = OUT_DIR / "engineering-cost-agent-solution.pptx"
    intro.save(intro_path)
    solution.save(solution_path)
    print(intro_path)
    print(solution_path)


if __name__ == "__main__":
    main()
