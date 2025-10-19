#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Generate a 10-slide PPTX: "临时用地的制度设计与实践治理研究"
- Path: docs/临时用地治理研究_10页.pptx
- Unified layout (Title + bullets), slide numbers, blue theme, Chinese sans fonts (Microsoft YaHei / 思源黑体)
- Each content slide has 4-6 concise bullet points
- Includes a simple flow chevron diagram on the lifecycle slide

Requires: python-pptx
    pip install python-pptx
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_PARAGRAPH_ALIGNMENT
from pptx.enum.shapes import MSO_SHAPE
import os

OUTPUT_PATH = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "docs", "临时用地治理研究_10页.pptx"))

# Colors and sizing
BLUE = RGBColor(22, 82, 240)  # blue theme color
DARK = RGBColor(32, 32, 32)
MUTED = RGBColor(90, 90, 90)
ACCENT = RGBColor(0, 122, 204)

TITLE_FONT = "Microsoft YaHei"
FALLBACK_FONT = "Source Han Sans CN"  # 思源黑体中文名在不同系统不一致，使用英文化名提升兼容性
CONTENT_FONT = TITLE_FONT


def set_title_style(title_shape, text):
    title_shape.text = text
    tf = title_shape.text_frame
    tf.clear()  # ensure fresh runs
    p = tf.paragraphs[0]
    p.alignment = PP_PARAGRAPH_ALIGNMENT.LEFT
    run = p.add_run()
    run.text = text
    font = run.font
    font.name = TITLE_FONT
    font.size = Pt(36)
    font.bold = True
    font.color.rgb = BLUE


def apply_bullet_points(content_shape, bullets):
    tf = content_shape.text_frame
    tf.clear()
    tf.margin_left = 0
    tf.word_wrap = True

    for i, line in enumerate(bullets):
        p = tf.add_paragraph() if i > 0 else tf.paragraphs[0]
        p.text = line
        p.level = 0
        p.space_after = Pt(2)
        p.space_before = Pt(0)
        p.line_spacing = 1.15
        p.font.name = CONTENT_FONT
        p.font.size = Pt(22)
        p.font.color.rgb = DARK



def add_footer_page_number(slide, index, total):
    left = Inches(9.0)
    top = Inches(6.8)
    width = Inches(0.8)
    height = Inches(0.3)
    textbox = slide.shapes.add_textbox(left, top, width, height)
    tf = textbox.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_PARAGRAPH_ALIGNMENT.RIGHT
    run = p.add_run()
    run.text = f"{index}/{total}"
    font = run.font
    font.name = CONTENT_FONT
    font.size = Pt(12)
    font.color.rgb = MUTED



def add_title_underline(slide):
    # A thin blue line under the title region to reinforce theme
    left = Inches(0.5)
    top = Inches(1.4)
    width = Inches(9.0)
    height = Inches(0.05)
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    line.fill.solid()
    line.fill.fore_color.rgb = BLUE
    line.line.fill.background()  # no border



def add_lifecycle_chevrons(slide, labels):
    # simple horizontal chevron flow
    start_left = Inches(0.5)
    top = Inches(3.9)
    chevron_width = Inches(1.6)
    chevron_height = Inches(0.8)
    gap = Inches(0.1)

    for i, label in enumerate(labels):
        left = start_left + i * (chevron_width + gap)
        shp = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, left, top, chevron_width, chevron_height)
        shp.fill.solid()
        shp.fill.fore_color.rgb = ACCENT if i % 2 == 0 else BLUE
        shp.line.color.rgb = MUTED
        # label text
        tf = shp.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.alignment = PP_PARAGRAPH_ALIGNMENT.CENTER
        run = p.add_run()
        run.text = label
        font = run.font
        font.name = CONTENT_FONT
        font.size = Pt(14)
        font.color.rgb = RGBColor(255, 255, 255)



def make_cover_slide(prs, title, subtitle=None):
    layout = prs.slide_layouts[0]  # Title Slide
    slide = prs.slides.add_slide(layout)
    # Title
    title_shape = slide.shapes.title
    set_title_style(title_shape, title)
    # Subtitle
    if subtitle:
        sub = slide.placeholders[1]
        sub.text = subtitle
        tf = sub.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = subtitle
        font = run.font
        font.name = CONTENT_FONT
        font.size = Pt(20)
        font.color.rgb = MUTED
    add_title_underline(slide)
    return slide



def make_content_slide(prs, title, bullets, index, total, extra_draw_fn=None):
    layout = prs.slide_layouts[1]  # Title and Content
    slide = prs.slides.add_slide(layout)

    # Title style
    title_shape = slide.shapes.title
    set_title_style(title_shape, title)

    # Content bullets
    body = slide.placeholders[1]
    apply_bullet_points(body, bullets)

    # Decoration and page number
    add_title_underline(slide)
    add_footer_page_number(slide, index, total)

    # Optional extra drawing (e.g., chevrons)
    if extra_draw_fn:
        extra_draw_fn(slide)

    return slide



def build_presentation():
    prs = Presentation()

    slides_data = [
        {
            "type": "cover",
            "title": "临时用地的制度设计与实践治理研究",
            "subtitle": "10页精要版｜制度框架·全周期治理·实施建议",
        },
        {
            "title": "摘要与关键词",
            "bullets": [
                "目标：规范临时用地全周期治理，平衡发展与生态保护",
                "方法：制度梳理+案例对比+治理框架建模",
                "发现：审批分散、权责不清、复垦恢复滞后",
                "贡献：提出以结果为导向（OOR）的治理闭环",
                "关键词：临时用地｜全生命周期｜复垦｜ESG｜数字监管",
            ],
        },
        {
            "title": "背景与痛点",
            "bullets": [
                "项目推进快、用地需求临时化与不确定性高",
                "占补平衡压力与生态红线约束趋严",
                "审批与监管多头，标准不一、信息孤岛",
                "用地期限管理弱，到期退出与复垦落实难",
                "补偿测算口径不一，纠纷与成本超支",
            ],
        },
        {
            "title": "概念与分类",
            "bullets": [
                "定义：在限定期限内为特定工程临时占用土地",
                "期限：一般不超过2-3年，可依法续期",
                "分类：工程建设临时用地、堆放与施工便道等",
                "权属：不改变土地所有权与用途管制性质",
                "退出：期限届满或工程完成后及时恢复",
            ],
        },
        {
            "title": "法律与政策框架",
            "bullets": [
                "上位法：土地管理法、环境保护法、矿产资源法等",
                "部门规章：自然资源、生态环境、水利、交通等配套",
                "地方细则：期限、面积、补偿、复垦标准差异",
                "核心要求：依法审批、用途管制、占补平衡、生态修复",
                "合规要点：期限管理、台账、信息公开与社会监督",
            ],
        },
        {
            "title": "全生命周期治理总览",
            "bullets": [
                "六阶段：立项—审批—实施—监测—退出—复垦",
                "对象：主体、要素、流程、数据、责任、成效",
                "抓手：合同约束+过程监管+绩效评价",
                "数据：一图统管（空间）+一库共享（要素）",
                "闭环：目标设定—过程控制—结果评估—持续改进",
            ],
            "draw": lambda s: add_lifecycle_chevrons(s, ["立项", "审批", "实施", "监测", "退出", "复垦"]),
        },
        {
            "title": "审批与合同要点",
            "bullets": [
                "审批：范围、期限、面积、用途、生态约束",
                "阈值：红线敏感区、永久基本农田严格审查",
                "合同：权责边界、恢复标准、保证金与违约责任",
                "配套：施工组织、环境影响与水土保持措施",
                "台账：一地一档，动态更新与公开",
            ],
        },
        {
            "title": "补偿与成本测算",
            "bullets": [
                "构成：占地补偿、青苗及地上物、停产停业损失",
                "口径：市场化评估与政策基准相结合",
                "保证金：与复垦绩效挂钩，分阶段释放",
                "预算：工程期、面积、敏感性与恢复难度因子",
                "纠纷：证据链、第三方评估与调解机制",
            ],
        },
        {
            "title": "ESG与数字化监管",
            "bullets": [
                "E：减扰动、控排放、恢复度量（NDVI/生境质量）",
                "S：社区沟通、信息披露、申诉与回访",
                "G：职责闭环、稽核与问责、外部审计",
                "数字孪生：遥感+无人机+IoT时空监管",
                "指标：合规率、恢复达标率、投诉率、碳足迹",
            ],
        },
        {
            "title": "典型场景与治理建议（结论）",
            "bullets": [
                "场景：市政管廊、风光项目、矿山治理、隧道施工",
                "建议1：以许可合规为底线，严控敏感区",
                "建议2：合同嵌入结果导向与绩效支付",
                "建议3：保证金+保险兜底，分级分类复垦",
                "结论：以全生命周期治理提升合规与韧性",
            ],
        },
    ]

    total = len(slides_data)

    # Build slides
    for idx, item in enumerate(slides_data, start=1):
        if item.get("type") == "cover":
            slide = make_cover_slide(prs, item["title"], item.get("subtitle"))
            add_footer_page_number(slide, idx, total)
        else:
            draw_fn = item.get("draw")
            if draw_fn is not None:
                make_content_slide(prs, item["title"], item["bullets"], idx, total, draw_fn)
            else:
                make_content_slide(prs, item["title"], item["bullets"], idx, total)

    return prs


if __name__ == "__main__":
    os.makedirs(os.path.dirname(OUTPUT_PATH), exist_ok=True)
    prs = build_presentation()
    prs.save(OUTPUT_PATH)
    print(f"Generated: {OUTPUT_PATH}")
