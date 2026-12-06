from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from docx.oxml.ns import qn as docx_qn
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from src.utils import FIG_DIR, METRIC_DIR, ROOT

REPORT_DIR = ROOT / "report"
REPORT_DIR.mkdir(exist_ok=True)
ASSET_DIR = FIG_DIR / "ppt"
ASSET_DIR.mkdir(exist_ok=True)

NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2F, 0x6F, 0x9F)
GOLD = RGBColor(0xD9, 0xA4, 0x41)
RED = RGBColor(0xB5, 0x4A, 0x4A)
GRAY = RGBColor(0x59, 0x59, 0x59)
LIGHT = RGBColor(0xF2, 0xF5, 0xF9)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK = RGBColor(0x20, 0x20, 0x20)
GREEN = RGBColor(0x5B, 0x8C, 0x5A)

FONT = "微软雅黑"


def set_font(run, size=18, bold=False, color=DARK, name=FONT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = name
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = rpr.makeelement(qn("a:ea"), {})
        rpr.append(ea)
    ea.set("typeface", name)


def add_textbox(
    slide,
    left,
    top,
    width,
    height,
    text="",
    size=18,
    bold=False,
    color=DARK,
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    margin=0.05,
):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    lines = str(text).split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = line
        set_font(run, size=size, bold=bold, color=color)
    return box


def add_bullets(slide, left, top, width, height, items, size=17, color=DARK, spacing=8):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(spacing)
        p.line_spacing = 1.15
        if isinstance(item, tuple):
            text, bold, col = item
        else:
            text, bold, col = item, False, color
        run = p.add_run()
        run.text = "• " + text
        set_font(run, size=size, bold=bold, color=col)
    return box


def add_title_bar(slide, title, number=None):
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.92)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()
    tb = slide.shapes.add_textbox(Inches(0.45), Inches(0.14), Inches(11.8), Inches(0.65))
    tf = tb.text_frame
    tf.margin_left = 0
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = title
    set_font(run, size=25 if len(title) <= 20 else 21, bold=True, color=WHITE)
    if number is not None:
        num = slide.shapes.add_textbox(Inches(12.35), Inches(0.2), Inches(0.7), Inches(0.5))
        p = num.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        run = p.add_run()
        run.text = str(number)
        set_font(run, size=14, bold=True, color=RGBColor(0xBF, 0xCB, 0xDC))


def add_footer(slide, text="自然语言处理 · 课堂展示"):
    tb = slide.shapes.add_textbox(Inches(0.45), Inches(7.12), Inches(9.0), Inches(0.3))
    p = tb.text_frame.paragraphs[0]
    run = p.add_run()
    run.text = text
    set_font(run, size=10, color=GRAY)
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.45), Inches(7.05), Inches(12.45), Inches(0.012)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(0xD0, 0xD7, 0xE2)
    line.line.fill.background()


def add_card(slide, left, top, width, height, title, body, color=BLUE, title_size=17, body_size=13):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = WHITE
    shape.line.color.rgb = color
    shape.line.width = Pt(1.2)
    shape.adjustments[0] = 0.06
    tb = slide.shapes.add_textbox(
        Inches(left + 0.15), Inches(top + 0.1), Inches(width - 0.3), Inches(height - 0.2)
    )
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = title
    set_font(run, size=title_size, bold=True, color=color)
    first = True
    for line in str(body).split("\n"):
        p2 = tf.add_paragraph()
        if first:
            p2.space_before = Pt(6)
        first = False
        r2 = p2.add_run()
        r2.text = line
        set_font(r2, size=body_size, color=DARK)
    return shape


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def make_formula_image():
    fig = plt.figure(figsize=(8.6, 3.2), dpi=220)
    fig.patch.set_facecolor("white")
    fig.text(
        0.5,
        0.70,
        r"$\hat{y}=\arg\max_{c}\ \mathrm{softmax}(W h + b)_{c}$",
        ha="center",
        va="center",
        fontsize=26,
        color="#1F3864",
    )
    fig.text(
        0.5,
        0.28,
        r"$\mathrm{Macro\text{-}F1}=\frac{1}{C}\sum_{c=1}^{C}\frac{2P_cR_c}{P_c+R_c}$",
        ha="center",
        va="center",
        fontsize=26,
        color="#1F3864",
    )
    path = ASSET_DIR / "formulas.png"
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


def make_results_chart():
    models = [
        "ZS ChatGPT",
        "FS Llama-70b",
        "CoT evasion",
        "DeBERTa-base",
        "RoBERTa-base",
        "Llama-13b (direct)",
        "Llama-13b (evasion)",
        "Our TF-IDF",
        "Our MiniLM",
    ]
    f1 = [0.413, 0.333, 0.510, 0.441, 0.530, 0.680, 0.682, 0.434, 0.424]
    colors = ["#9DB4D0", "#9DB4D0", "#9DB4D0", "#2F6F9F", "#2F6F9F", "#1F3864", "#1F3864", "#D9A441", "#D9A441"]
    fig, ax = plt.subplots(figsize=(7.6, 3.7), dpi=220)
    bars = ax.barh(range(len(models)), f1, color=colors)
    ax.set_yticks(range(len(models)))
    ax.set_yticklabels(models, fontsize=8)
    ax.invert_yaxis()
    ax.set_xlim(0, 0.8)
    ax.set_xlabel("Macro-F1", fontsize=9)
    ax.set_title("QEvasion test set: paper baselines vs. our reproduction", fontsize=9)
    for bar, value in zip(bars, f1):
        ax.text(value + 0.008, bar.get_y() + bar.get_height() / 2, f"{value:.3f}", va="center", fontsize=7)
    ax.grid(axis="x", alpha=0.25, linestyle="--")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout()
    path = ASSET_DIR / "results_bar.png"
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)
    return path


def main() -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    formula_img = make_formula_image()
    results_img = make_results_chart()

    # ---------------- Slide 1 ----------------
    s = prs.slides.add_slide(blank)
    bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = NAVY
    bg.line.fill.background()

    accent = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.9), Inches(1.55), Inches(0.12), Inches(2.6))
    accent.fill.solid()
    accent.fill.fore_color.rgb = GOLD
    accent.line.fill.background()

    add_textbox(s, 1.25, 1.35, 11.0, 0.5, "论文介绍", size=18, bold=True, color=GOLD)
    add_textbox(
        s,
        1.25,
        1.85,
        11.2,
        1.45,
        "“I Never Said That”:\nA Dataset, Taxonomy and Baselines on\nResponse Clarity Classification",
        size=31,
        bold=True,
        color=WHITE,
    )
    add_textbox(
        s,
        1.25,
        3.65,
        11.0,
        0.45,
        "Konstantinos Thomas, Giorgos Filandrianos, Maria Lymperaiou,\nChrysoula Zerva, Giorgos Stamou",
        size=15,
        color=RGBColor(0xD9, 0xE2, 0xF3),
    )
    add_textbox(
        s,
        1.25,
        4.55,
        11.0,
        0.4,
        "Findings of EMNLP 2024  ·  ACL Anthology 2024.findings-emnlp.300",
        size=14,
        bold=True,
        color=GOLD,
    )
    add_textbox(s, 1.25, 5.75, 6.0, 0.4, "汇报人：____________", size=14, color=WHITE)
    add_textbox(s, 1.25, 6.15, 6.0, 0.4, "2026 年 12 月", size=13, color=RGBColor(0xBF, 0xCB, 0xDC))
    add_textbox(
        s,
        8.6,
        6.15,
        3.9,
        0.4,
        "自然语言处理 · 课堂展示",
        size=11,
        color=RGBColor(0xBF, 0xCB, 0xDC),
        align=PP_ALIGN.RIGHT,
    )
    add_notes(
        s,
        "开场：这篇论文是 QEvasion 数据集和回答清晰度分类体系的来源，也是我期末实验的起点。"
        "论文题目是“我从没说过那句话”，研究政治访谈中回答者如何回避问题。"
        "汇报分三部分：问题与贡献、方法与实验、以及我的大作业计划。",
    )

    # ---------------- Slide 2 ----------------
    s = prs.slides.add_slide(blank)
    add_title_bar(s, "研究背景：回答并不总是“回答问题”", 2)
    add_bullets(
        s,
        0.55,
        1.25,
        6.55,
        5.3,
        [
            ("政治访谈中，回答者经常“参与对话但不提供信息”。", True, NAVY),
            "有的回答明确、完整；有的含糊、转移话题；有的直接拒绝。",
            "这类现象在政治学中叫 equivocation / evasion，已有几十年研究。",
            "应用：新闻问责、客服质量审核、大模型安全与诚实性评估。",
            ("核心困难：判断“回答是否覆盖了问题的信息需求”，不是简单的关键词极性。", True, RED),
        ],
        size=16,
        spacing=14,
    )
    quote = s.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.35), Inches(1.55), Inches(5.35), Inches(3.9)
    )
    quote.fill.solid()
    quote.fill.fore_color.rgb = LIGHT
    quote.line.color.rgb = RGBColor(0xD0, 0xD7, 0xE2)
    quote.adjustments[0] = 0.05
    add_textbox(
        s,
        7.6,
        1.75,
        4.85,
        0.4,
        "一个真实例子",
        size=14,
        bold=True,
        color=BLUE,
    )
    add_textbox(
        s,
        7.6,
        2.2,
        4.85,
        2.9,
        "Q: 如果欧盟下周前得不到伊朗的明确答复，\n你是否把 G8 峰会视为提交安理会的跳板？\n\n"
        "A: “我说过不回答假设性问题；现在你又想让我回答假设性问题。”\n\n"
        "—— 明确拒答，但后面还谈了大量政策背景",
        size=13,
        color=DARK,
    )
    add_textbox(
        s,
        7.35,
        5.65,
        5.35,
        0.8,
        "问题：模型会不会被后面的“大量政策内容”骗到，\n把拒答判成明确回答？",
        size=14,
        bold=True,
        color=RED,
    )
    add_footer(s)
    add_notes(
        s,
        "先讲背景。回答清晰度不是情感分类，它要看问题和回答的关系。"
        "右边这个例子很典型：开头明确说“不回答假设性问题”，但后面谈了很多政策，模型很容易误判。"
        "这也是我实验中遇到的真实错误样本。",
    )

    # ---------------- Slide 3 ----------------
    s = prs.slides.add_slide(blank)
    add_title_bar(s, "相关工作：从理论到数据集，再到方法", 3)
    add_card(
        s,
        0.45,
        1.25,
        4.05,
        3.55,
        "理论与语用研究",
        "Bull & Mayer (1993)、Clayman (2001)\n\n"
        "• 归纳忽略、部分回答、转移话题、承认不知道等策略\n"
        "• 强调“回避≠沉默”，回答者会用相关话语履行对话义务\n\n"
        "不足：样本小、人工分析，难大规模自动检测",
        color=BLUE,
        body_size=11.5,
    )
    add_card(
        s,
        4.65,
        1.25,
        4.05,
        3.55,
        "数据集与基准",
        "QEvasion (Thomas et al., 2024)\n"
        "PolERo (EMNLP 2026)\n"
        "SemEval-2026 Task 6 CLARITY\n\n"
        "• 两级 taxonomy：3 粗类 + 9 细类\n"
        "• 英语政治访谈，3,448 条训练数据\n\n"
        "不足：英语为主、长文本、类别不均衡、数据效率未研究",
        color=GOLD,
        body_size=11.5,
    )
    add_card(
        s,
        8.85,
        1.25,
        4.05,
        3.55,
        "建模方法",
        "TF-IDF + 线性分类器\n"
        "BERT / RoBERTa 微调\n"
        "Sentence-BERT / SimCSE 句向量\n"
        "LLM zero/few-shot、CoT\n\n"
        "• 传统特征快、可解释\n"
        "• 预训练语义强，但受输入长度和算力限制",
        color=GREEN,
        body_size=11.5,
    )
    take = s.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.45), Inches(5.15), Inches(12.45), Inches(1.25)
    )
    take.fill.solid()
    take.fill.fore_color.rgb = RGBColor(0xEA, 0xF0, 0xF7)
    take.line.fill.background()
    add_textbox(
        s,
        0.75,
        5.35,
        11.9,
        0.9,
        "研究空白：长回答的语用分类、类别不均衡下的可靠评估、跨场景/跨语言迁移、以及“需要多少标注数据”。",
        size=16,
        bold=True,
        color=NAVY,
    )
    add_footer(s)
    add_notes(
        s,
        "相关工作分三块：理论、数据、方法。理论告诉我们回避有哪些类型；QEvasion 把它变成了可计算的任务；"
        "方法从 TF-IDF 到 BERT 到 LLM。空白是长文本、类别不均衡、迁移和数据效率。"
        "我的大作业就选数据效率这一块。",
    )

    # ---------------- Slide 4 ----------------
    s = prs.slides.add_slide(blank)
    add_title_bar(s, "主要贡献： Taxonomy + Dataset + Baselines", 4)
    add_card(
        s,
        0.5,
        1.25,
        6.05,
        2.3,
        "贡献 1  两级分类体系",
        "粗粒度 3 类：Clear Reply / Ambivalent Reply / Clear Non-Reply\n"
        "细粒度 9 类：Explicit、Implicit、Dodging、General、Deflection、\n"
        "Partial/half-answer、Declining to answer、Claims ignorance、Clarification\n\n"
        "细类可以向上聚合为粗类，支持层级分析。",
        color=BLUE,
        body_size=11.5,
    )
    add_card(
        s,
        6.75,
        1.25,
        6.05,
        2.3,
        "贡献 2  QEvasion 数据集",
        "来自美国总统政治访谈的 question–answer 对\n"
        "训练 3,448 条 / 测试 308 条（HuggingFace 发布版）\n"
        "人工标注 + ChatGPT 辅助分解与校验\n\n"
        "覆盖多位总统、多个采访主题，标签含粗类和细类。",
        color=GOLD,
        body_size=11.5,
    )
    add_card(
        s,
        0.5,
        3.8,
        6.05,
        2.3,
        "贡献 3  多层基线",
        "TF-IDF + 逻辑回归\n"
        "DeBERTa / RoBERTa / XLNet 微调\n"
        "Llama / Falcon / ChatGPT 的 zero-shot、few-shot、CoT\n\n"
        "首次系统比较“直接清晰度分类”和“先细类再聚合”两条路线。",
        color=GREEN,
        body_size=11.5,
    )
    add_card(
        s,
        6.75,
        3.8,
        6.05,
        2.3,
        "贡献 4  错误与标注分析",
        "• Ambivalent 与 Clear Reply 最难区分\n"
        "• 标注者之间在“部分回答/隐式回答”上分歧最大\n"
        "• 多子问题、长回答会显著增加难度\n\n"
        "为后续层级分类和数据效率研究留下空间。",
        color=RED,
        body_size=11.5,
    )
    add_footer(s)
    add_notes(
        s,
        "论文的贡献可以记成三件事：一套标签体系、一个数据集、一组基线。"
        "第四张卡片是分析结论，尤其要记住：Ambivalent 最难，标注分歧也最大。"
        "这解释了为什么我实验里 Clear Reply 的 F1 最低。",
    )

    # ---------------- Slide 5 ----------------
    s = prs.slides.add_slide(blank)
    add_title_bar(s, "方法概述：从访谈转录到清晰度分类", 5)
    steps = [
        ("① 访谈转录", "收集总统访谈\n问题 + 完整回答"),
        ("② 子问题分解", "ChatGPT 把多子问题\n拆成单个 question"),
        ("③ 人工标注", "3 粗类 + 9 细类\n多标注者 + 专家仲裁"),
        ("④ 分类建模", "TF-IDF / 编码器 / LLM\n预测清晰度"),
    ]
    colors = [BLUE, GOLD, GREEN, RED]
    for i, ((title, body), color) in enumerate(zip(steps, colors)):
        left = 0.55 + i * 3.2
        shape = s.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(1.55), Inches(2.75), Inches(1.75)
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = WHITE
        shape.line.color.rgb = color
        shape.line.width = Pt(1.5)
        add_textbox(s, left + 0.12, 1.68, 2.5, 0.4, title, size=15, bold=True, color=color)
        add_textbox(s, left + 0.12, 2.15, 2.5, 1.0, body, size=12.5, color=DARK)
        if i < 3:
            arrow = s.shapes.add_shape(
                MSO_SHAPE.RIGHT_ARROW, Inches(left + 2.82), Inches(2.25), Inches(0.3), Inches(0.35)
            )
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = RGBColor(0xB0, 0xBC, 0xCC)
            arrow.line.fill.background()

    add_textbox(s, 0.55, 3.65, 12.2, 0.4, "两种分类路线", size=16, bold=True, color=NAVY)
    add_card(
        s,
        0.55,
        4.05,
        5.95,
        2.25,
        "路线 A：直接清晰度分类",
        "输入 question + answer，直接预测 3 个粗类。\n\n"
        "优点：简单、端到端。\n"
        "缺点：细类信息没有被显式利用。",
        color=BLUE,
        body_size=12,
    )
    add_card(
        s,
        6.85,
        4.05,
        5.95,
        2.25,
        "路线 B：先细类，再向上聚合",
        "先预测 9 个 evasion 细类，再按 taxonomy 映射到 3 个粗类。\n\n"
        "优点：利用层级结构，可解释。\n"
        "缺点：细类错误会向上传播。",
        color=GOLD,
        body_size=12,
    )
    add_footer(s)
    add_notes(
        s,
        "方法不复杂：先把访谈拆成单个问题，再人工标注，最后训练分类器。"
        "论文比较了两条路线：直接分三类，或者先分九类再聚合。"
        "这个层级思想也可以用到我的大作业里，但我选的是数据效率。",
    )

    # ---------------- Slide 6 ----------------
    s = prs.slides.add_slide(blank)
    add_title_bar(s, "关键公式：分类目标与 Macro-F1", 6)
    s.shapes.add_picture(str(formula_img), Inches(0.7), Inches(1.35), width=Inches(8.2))
    add_card(
        s,
        9.15,
        1.55,
        3.7,
        2.1,
        "公式直觉",
        "softmax 把模型输出变成三类概率；\n交叉熵让正确类别的概率变大。",
        color=BLUE,
        body_size=12,
    )
    add_card(
        s,
        9.15,
        3.95,
        3.7,
        2.1,
        "为什么用 Macro-F1",
        "三类等权平均，避免多数类“绑架”指标；\n少数类漏检会被放大。",
        color=RED,
        body_size=12,
    )
    add_textbox(
        s,
        0.7,
        5.25,
        8.1,
        1.3,
        "P_c、R_c 分别是第 c 类的精确率和召回率；C 是类别数。\n"
        "当类别不均衡时，Macro-F1 比 Accuracy 更能反映真实能力。",
        size=14,
        color=GRAY,
    )
    add_footer(s)
    add_notes(
        s,
        "这页只讲两个公式。上面是分类器常用的 softmax 和交叉熵；下面是 Macro-F1。"
        "重点解释 Macro-F1：它把三个类别的 F1 等权平均，所以多数类不能靠数量刷分。"
        "我的实验里多数类基线准确率 66.9%，但 Macro-F1 只有 0.267，就是这个原因。",
    )

    # ---------------- Slide 7 ----------------
    s = prs.slides.add_slide(blank)
    add_title_bar(s, "实验设置：数据、指标与模型", 7)
    add_textbox(s, 0.55, 1.2, 6.2, 0.4, "数据集（HuggingFace 发布版）", size=16, bold=True, color=NAVY)
    rows = [
        ["划分", "样本数", "Clear Reply", "Ambivalent", "Clear Non-Reply"],
        ["train", "3,448", "1,052", "2,040", "356"],
        ["test", "308", "79", "206", "23"],
    ]
    tbl_shape = s.shapes.add_table(3, 5, Inches(0.55), Inches(1.65), Inches(6.2), Inches(1.35))
    table = tbl_shape.table
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = table.cell(i, j)
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run = p.add_run()
            run.text = val
            set_font(run, size=10.5, bold=(i == 0), color=WHITE if i == 0 else DARK)
            cell.fill.solid()
            cell.fill.fore_color.rgb = NAVY if i == 0 else (LIGHT if i % 2 == 0 else WHITE)
    add_textbox(
        s,
        0.55,
        3.2,
        6.2,
        1.0,
        "平均回答长度 1,663 字符；类别比例 59.2% / 30.5% / 10.3%。\n"
        "长文本 + 类别不均衡是任务的两个关键难点。",
        size=12.5,
        color=GRAY,
    )
    add_textbox(s, 0.55, 4.35, 6.2, 0.4, "评估指标", size=16, bold=True, color=NAVY)
    add_bullets(
        s,
        0.55,
        4.75,
        6.2,
        1.9,
        [
            "主指标：Macro-F1",
            "辅助：Accuracy、Macro-P/R、每类 P/R/F1、混淆矩阵",
            "必须报告类别级结果，避免多数类掩盖少数类",
        ],
        size=13,
        spacing=6,
    )
    add_textbox(s, 7.05, 1.2, 5.7, 0.4, "模型与训练", size=16, bold=True, color=NAVY)
    add_bullets(
        s,
        7.05,
        1.65,
        5.75,
        4.9,
        [
            ("TF-IDF + 逻辑回归", True, BLUE),
            "词袋 + n-gram，class_weight=balanced",
            ("DeBERTa / RoBERTa / XLNet 微调", True, BLUE),
            "编码器句对分类，取 [CLS] 表示",
            ("LLM 提示", True, BLUE),
            "zero-shot、few-shot、CoT；也做 LoRA 指令微调",
            ("评价", True, BLUE),
            "同一数据划分、同一指标；报告 Accuracy 和 Macro-F1",
        ],
        size=12.5,
        spacing=5,
    )
    add_textbox(
        s,
        7.05,
        5.65,
        5.7,
        0.4,
        "工具：PyTorch · scikit-learn · HuggingFace datasets / transformers",
        size=11,
        color=GRAY,
    )
    add_footer(s)
    add_notes(
        s,
        "实验设置：数据是 3,448 条训练、308 条测试，Ambivalent 占近六成。"
        "指标以 Macro-F1 为主。模型从 TF-IDF 到编码器到 LLM，论文都跑了。"
        "注意回答平均 1,663 字符，这为后面的长文本问题埋下伏笔。",
    )

    # ---------------- Slide 8 ----------------
    s = prs.slides.add_slide(blank)
    add_title_bar(s, "实验结果：LLM 微调最强，编码器仍有竞争力", 8)
    s.shapes.add_picture(str(results_img), Inches(0.35), Inches(1.15), width=Inches(7.55))
    add_textbox(s, 8.15, 1.2, 4.7, 0.4, "关键结论", size=16, bold=True, color=NAVY)
    add_bullets(
        s,
        8.15,
        1.65,
        4.75,
        4.7,
        [
            ("微调 LLM 最强：Llama-13b 达到 0.68 F1，但成本最高。", True, NAVY),
            "编码器（RoBERTa 0.530）明显优于零样本提示，说明任务需要目标域标注。",
            "CoT 对“先细类再聚合”更有效（0.510），对直接分类帮助有限。",
            ("Ambivalent 仍是最难类别，错误集中在“部分回答/隐式回答”。", True, RED),
            ("我们的轻量复现：TF-IDF 0.434、MiniLM 0.424，受长文本截断和模型规模限制。", True, GOLD),
        ],
        size=12,
        spacing=8,
    )
    add_footer(s)
    add_notes(
        s,
        "结果先看柱状图。最好的是微调后的 Llama-13b，0.68；RoBERTa 0.53，说明编码器仍然能打；"
        "零样本提示普遍较弱。黄色是我们自己的复现，TF-IDF 0.434、MiniLM 0.424，"
        "低一些是因为我们只用了轻量模型，而且 MiniLM 只能看 256 个 token。",
    )

    # ---------------- Slide 9 ----------------
    s = prs.slides.add_slide(blank)
    add_title_bar(s, "讨论与大作业计划：从“能不能迁”到“需要多少数据”", 9)
    add_textbox(s, 0.55, 1.15, 6.1, 0.4, "论文的启示与挑战", size=15, bold=True, color=NAVY)
    add_bullets(
        s,
        0.55,
        1.55,
        6.0,
        2.6,
        [
            "层级 taxonomy 有用，但细类错误会向上传播。",
            "长回答 + 类别不均衡，使 Accuracy 不可靠，必须看 Macro-F1。",
            "标注主观性强，Ambivalent 的边界需要更细的标注指南。",
            "官方测试集缺少来源元数据，来源泄漏难以完全排除。",
            "潜在改进：分块编码、层级多任务、少样本迁移。",
        ],
        size=11.5,
        spacing=5,
    )
    add_textbox(s, 0.55, 4.55, 6.1, 0.4, "我的大作业：QNLI 迁移 + 数据效率", size=15, bold=True, color=NAVY)
    add_bullets(
        s,
        0.55,
        4.95,
        6.0,
        1.9,
        [
            "RQ1：QEvasion 上三个基线谁更强、难在哪类？",
            "RQ2：直接迁移 vs 适配后训练，差距多大？",
            "RQ3：10% / 30% / 100% 标注数据，哪种模型更“吃数据”？",
        ],
        size=11.5,
        spacing=5,
    )
    add_card(
        s,
        6.85,
        1.2,
        5.95,
        2.3,
        "已经完成",
        "• QEvasion + QNLI 数据管线\n"
        "• 多数类 / TF-IDF / MiniLM 三个基线\n"
        "• 直接迁移与适配后训练\n"
        "• 10% / 30% / 100% 数据效率实验",
        color=GREEN,
        body_size=11.5,
    )
    add_card(
        s,
        6.85,
        3.7,
        5.95,
        2.45,
        "时间安排",
        "12/06–12/12  环境、数据、EDA、基线\n"
        "12/13–12/19  迁移实验、错误分析、实验报告\n"
        "12/20–12/26  数据效率扩展、大作业写作\n"
        "12/27–12/30  复现、PPT、提交",
        color=GOLD,
        body_size=11.5,
    )
    add_textbox(
        s,
        6.85,
        6.35,
        5.95,
        0.45,
        "谢谢，欢迎提问。",
        size=14,
        bold=True,
        color=RED,
        align=PP_ALIGN.RIGHT,
    )
    add_footer(s)
    add_notes(
        s,
        "最后一页把论文和我的大作业连起来。论文告诉我：任务难在 Ambivalent、长文本和标注边界；"
        "我的大作业选 QNLI 迁移，再加 10%/30%/100% 数据效率，回答“迁移需要多少标注数据”。"
        "目前基线、迁移和数据效率都已经跑完，接下来是写报告和复现。谢谢。",
    )

    out = REPORT_DIR / "课堂展示_QEvasion论文介绍.pptx"
    prs.save(out)
    print(f"saved {out}")


if __name__ == "__main__":
    main()
