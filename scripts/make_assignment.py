from __future__ import annotations

import json
import sys
from copy import deepcopy
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import pandas as pd
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from src.utils import FIG_DIR, METRIC_DIR, ROOT

REPORT_DIR = ROOT / "report"
TEMPLATE = REPORT_DIR / "template_build" / "期末大作业_原始模板.docx"
OUT = REPORT_DIR / "期末大作业_回答清晰度检测的跨场景迁移与数据效率.docx"
GITHUB_URL = "https://github.com/imdecimo/qevasion-clarity-transfer"


def load_json(name: str):
    with open(METRIC_DIR / name, "r", encoding="utf-8") as f:
        return json.load(f)


def f3(x: float) -> str:
    return f"{x:.3f}"


def pct(x: float) -> str:
    return f"{x * 100:.1f}%"


def set_run_font(run, size=11.0, bold=False, eastasia="楷体", ascii_font="Times New Roman"):
    run.font.name = ascii_font
    run.font.size = Pt(size)
    run.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), eastasia)
    rfonts.set(qn("w:ascii"), ascii_font)
    rfonts.set(qn("w:hAnsi"), ascii_font)


def fill_cell_keep_style(cell, text):
    p = cell.paragraphs[0]
    for r in list(p.runs):
        r._element.getparent().remove(r._element)
    p.add_run(text)


def replace_cell_text_keep_format(cell, text):
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r._element.getparent().remove(r._element)
    else:
        p.add_run(text)


def protect_table(table):
    for row in table.rows:
        tr_pr = row._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))
    header_tr_pr = table.rows[0]._tr.get_or_add_trPr()
    header_tr_pr.append(OxmlElement("w:tblHeader"))


def make_body_para(doc: Document, text: str, bold: bool = False):
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.first_line_indent = Pt(22)
    run = p.add_run(text)
    set_run_font(run, size=11, bold=bold)
    return p._p


def make_code_para(doc: Document, text: str):
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.left_indent = Cm(0.6)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(text)
    set_run_font(run, size=8, bold=False, eastasia="宋体", ascii_font="Consolas")
    return p._p


def make_caption_para(doc: Document, text: str, above_table: bool = False):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if above_table:
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(2)
    else:
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    set_run_font(run, size=9, bold=False)
    return p._p


def make_picture_para(doc: Document, image: Path, width_cm: float):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(1)
    p.add_run().add_picture(str(image), width=Cm(width_cm))
    return p._p


def make_table(doc: Document, headers, rows, widths_cm, font_size=8.5, left_cols=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    hdr = table.rows[0].cells
    for i, text in enumerate(headers):
        cell = hdr[i]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(str(text))
        set_run_font(run, size=font_size, bold=True)

    left_cols = set(left_cols or [])
    for row_values in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row_values):
            cell = cells[i]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = (
                WD_ALIGN_PARAGRAPH.LEFT if i in left_cols else WD_ALIGN_PARAGRAPH.CENTER
            )
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            run = p.add_run(str(value))
            set_run_font(run, size=font_size, bold=False)

    for row in table.rows:
        for i, width in enumerate(widths_cm):
            row.cells[i].width = Cm(width)
    protect_table(table)
    return table._tbl


class SectionWriter:
    def __init__(self, doc: Document, heading_text: str):
        self.doc = doc
        self.heading = next(
            p for p in doc.paragraphs if p.text.strip() == heading_text
        )
        self.last = self.heading._p

    def _insert(self, element):
        self.last.addnext(element)
        self.last = element

    def para(self, text: str, bold: bool = False):
        self._insert(make_body_para(self.doc, text, bold=bold))

    def code(self, text: str):
        self._insert(make_code_para(self.doc, text))

    def table(self, caption: str, headers, rows, widths_cm, font_size=8.5, left_cols=None):
        self._insert(make_caption_para(self.doc, caption, above_table=True))
        self._insert(make_table(
            self.doc, headers, rows, widths_cm, font_size=font_size, left_cols=left_cols
        ))

    def figure(self, image: Path, caption: str, width_cm=14.5):
        self._insert(make_picture_para(self.doc, image, width_cm))
        self._insert(make_caption_para(self.doc, caption))


def main() -> None:
    table1 = pd.read_csv(METRIC_DIR / "table1_data_stats.csv")
    table3 = pd.read_csv(METRIC_DIR / "table3_qevasion_overall.csv")
    table4 = pd.read_csv(METRIC_DIR / "table4_best_class_level.csv")
    table7 = pd.read_csv(METRIC_DIR / "table7_transfer.csv")
    eff = pd.read_csv(METRIC_DIR / "efficiency_summary.csv")
    qev = load_json("qevasion_summary.json")
    st_metrics = load_json("qevasion_st_lr.json")
    leakage = load_json("leakage_check.json")

    majority = table3[table3["model"] == "qevasion_majority"].iloc[0]
    tfidf = table3[table3["model"] == "qevasion_tfidf_lr"].iloc[0]
    st = table3[table3["model"] == "qevasion_st_lr"].iloc[0]

    def t7(key: str):
        row = table7[table7["setting"].str.contains(key, regex=False)]
        return row.iloc[0]

    direct_tfidf = t7("直接迁移（TF-IDF")
    adapted_tfidf = t7("适配后训练（TF-IDF")
    direct_st = t7("直接迁移（ST")
    adapted_st = t7("适配后训练（ST")
    qnli_major = t7("迁移数据基线")

    def eff_row(model: str, fraction: float):
        return eff[(eff["model"] == model) & (abs(eff["fraction"] - fraction) < 1e-9)].iloc[0]

    tf10, tf30, tf100 = (eff_row("tfidf_lr", x) for x in (0.1, 0.3, 1.0))
    st10, st30, st100 = (eff_row("st_lr", x) for x in (0.1, 0.3, 1.0))

    doc = Document(str(TEMPLATE))

    # ---------- 原始模板封面字段 ----------
    info = doc.tables[0]
    ref_table_el = doc.tables[1]._tbl
    ref_box = doc.tables[1].rows[0].cells[0]
    fill_cell_keep_style(info.rows[1].cells[1], "2025150052")
    set_run_font(info.rows[1].cells[1].paragraphs[0].runs[0], size=9, bold=False, eastasia="宋体")
    fill_cell_keep_style(info.rows[1].cells[6], "刘翱铭")
    fill_cell_keep_style(info.rows[1].cells[9], "计算机科学与技术 2025级")
    replace_cell_text_keep_format(
        info.rows[4].cells[2],
        "从政治访谈到通用问答：回答清晰度检测的跨场景迁移与数据效率研究",
    )

    # ---------- 一、背景介绍 ----------
    w1 = SectionWriter(doc, "背景介绍包括")
    w1.para(
        "回答清晰度检测的任务定义是：给定一个子问题 question 和一个完整回答 interview_answer，"
        "判断回答属于明确回答（Clear Reply）、模糊/矛盾回答（Ambivalent Reply）还是明确不回答"
        "（Clear Non-Reply）。在政治访谈、新闻发布会、客服对话和安全审核中，回答者并不总是直接提供"
        "提问者所需的信息：有的回答明确完整，有的虽然与问题相关却含糊其辞、转移话题或只给出一半答案，"
        "还有的直接拒绝、声称不知道或要求澄清。前两类之间的边界尤其模糊，因为“相关”不等于“回答了问题”。"
        "这种“参与对话但不提供所需信息”的现象通常被称为回避（evasion）或模糊其辞（equivocation）[3,4]。"
    )
    w1.para(
        "这个问题在社会科学中已有长期研究，但在自然语言处理中，直到 Thomas 等人 2024 年提出 QEvasion "
        "数据集和两级分类体系[1]，才有了可复现的基准。QEvasion 把粗粒度三类进一步细分为 Explicit、Implicit、"
        "Dodging、General、Deflection、Partial/half-answer、Declining to answer、Claims ignorance、"
        "Clarification 九类[1]。这项研究的意义体现在三个层面：第一，在新闻与公共传播中，自动识别回避可以帮助"
        "记者和公众快速定位“没有回答的问题”，提高政治问责的透明度；第二，在客服与智能助手场景中，系统需要"
        "判断用户是否真的得到了答案，从而决定是否追问、转人工或给出补偿；第三，在大模型安全与可靠性评估中，"
        "“拒答”“模糊回答”“看似回答实则回避”是评估模型诚实性和可控性的重要维度[2]。因此，回答清晰度不仅是"
        "一个文本分类问题，也是对话质量和信息可信度的基础指标。"
    )
    w1.para(
        "QEvasion 从美国总统政治访谈中抽取问题—回答对，训练集 3,448 条、测试集 308 条，字段包括 question、"
        "interview_answer、clarity_label、evasion_label、president、title、date 等[1]。本文使用官方 train/test "
        "划分，并从训练集中按采访标题分组切出 15% 作为 dev 用于调参。QNLI 是 GLUE 中的自然语言推理子集[8]，"
        "输入是 question 与 sentence，标签为 entailment / not_entailment，表示句子是否包含问题的答案；"
        "训练集 104,743 条、验证集 5,463 条。由于 GLUE 测试集不公开标签，本文用验证集作为迁移测试集。"
    )
    w1.para(
        "两个任务的共同输入结构都是 text_a + text_b：QEvasion 是 question + interview_answer，QNLI 是 "
        "question + sentence。两者的差异也很明显：QEvasion 是语用层面的三分类，回答平均 1,663 个字符，"
        "类别比例约为 59:30:10；QNLI 是逻辑蕴含的二分类，句子平均 166 个字符，两类基本平衡。表 1 汇总了"
        "两个数据集的差异。"
    )
    w1.table(
        "表 1  QEvasion 与 QNLI 的任务结构对比",
        ["维度", "QEvasion", "QNLI"],
        [
            ["任务", "回答清晰度三分类", "句子蕴含二分类"],
            ["输入", "question + interview_answer", "question + sentence"],
            ["标签", "Clear / Ambivalent / Clear Non-Reply", "entailment / not_entailment"],
            ["训练集", "3,448", "104,743"],
            ["测试集", "308（官方 test）", "5,463（validation）"],
            ["平均文本长度", "问题 84 字符，回答 1,663 字符", "问题 59 字符，句子 166 字符"],
            ["类别分布", "59.2% / 30.5% / 10.3%", "49.99% / 50.01%"],
        ],
        widths_cm=[2.8, 5.9, 5.5],
        font_size=8.5,
        left_cols=[1, 2],
    )
    w1.figure(
        FIG_DIR / "fig1_label_distribution.png",
        "图 1  两个数据集的标签分布。QEvasion 的 Ambivalent Reply 占近六成，Clear Non-Reply 仅占一成，"
        "类别明显不均衡；QNLI 两类基本平衡。迁移前后的类别先验差异是后续分析的重要背景。",
        width_cm=14.2,
    )
    w1.para(
        "围绕“回答清晰度检测能否从政治访谈迁移到通用问答”，本文提出三个研究问题：RQ1（基础模型表现）："
        "在 QEvasion 上，多数类、TF-IDF 和预训练句向量三类基线分别能达到什么水平？哪些类别最难，错误主要"
        "来自哪里？RQ2（跨场景迁移边界）：把 QEvasion 的模型直接迁移到 QNLI 时，哪些部分可以复用，哪些必须"
        "修改？直接迁移与适配后训练的差距说明了什么？RQ3（数据效率）：在 QNLI 上只使用 10%、30% 和 100% 的"
        "标注数据时，两种模型的 Macro-F1 如何变化？传统特征和预训练表示，哪一种更“吃数据”？"
    )
    w1.para(
        "回答清晰度检测不是普通情感分类。情感分类通常输入一段文本，判断其极性（正面/负面/中性），标签主要由"
        "文本内部的词汇和语气决定；回答清晰度则需要同时看问题和回答，判断回答是否覆盖了问题的信息需求，本质上"
        "是一个文本对关系分类。一个回答可以语气积极、词汇丰富，却完全没有回答问题；也可以很短、很平淡，却直接"
        "给出了答案。因此，词袋模型容易抓住“Yes”“I believe”等表面线索，却难以识别“先肯定后转移”的篇章结构。"
        "另一方面，回答清晰度带有较强的语用和主观性，同一回答在不同问题、不同语境下可能得到不同标签，标注者"
        "之间也存在分歧[1]。"
    )
    w1.para(
        "QEvasion 训练集的类别比例为 59.2%（Ambivalent）、30.5%（Clear Reply）和 10.3%（Clear Non-Reply）。"
        "这种不均衡会带来两个风险：第一，准确率虚高——多数类基线在测试集上可以得到 66.9% 的准确率，但 Macro-F1 "
        "只有 0.267；第二，少数类的少量波动会显著影响类别级指标，例如 Clear Non-Reply 在测试集中只有 23 条，"
        "一两个样本的误判就会让精确率大幅变化。因此本文以 Macro-F1 为主指标，并报告每类 P/R/F1 和混淆矩阵。"
    )
    w1.para(
        "来源泄漏是另一个容易被忽视的问题。QEvasion 的样本来自政治访谈，同一场采访、同一位总统的问答往往共享"
        "话题、语言风格和背景信息。如果随机划分训练/测试，模型可能记住“某位总统的风格”而不是“回避的语用模式”，"
        "导致测试分数虚高。本文在训练集内部按 title/president 分组切分 dev；但官方测试集的 title 和 president "
        f"字段全部为空，无法做跨 split 的来源重叠检查。我们检查了完全相同的 question+answer 对，数量为 "
        f"{leakage['exact_duplicate_qa_pairs']}，说明至少不存在直接复制；跨 split 的来源泄漏只能作为数据局限记录，"
        "并在结论中说明适用范围。"
    )
    w1.para(
        "从标注与评估角度看，QEvasion 的流程是先由 ChatGPT 把包含多个子问题的回答拆成单个 question，再由人工"
        "标注粗粒度 clarity_label 和细粒度 evasion_label，并对标注分歧进行专家仲裁[1]。这种流程既保证了标签体系"
        "的可解释性，也带来了标注成本高、类别边界主观性强的问题。由于 Ambivalent Reply 占多数，若只报告 Accuracy，"
        "模型可能通过偏向多数类获得虚高分数；因此本文以 Macro-F1 为主指标，同时报告 Accuracy、类别级 Precision/"
        "Recall/F1 与混淆矩阵，以便观察少数类和边界类别的真实表现。"
    )
    w1.para(
        "本文选择 QNLI 作为迁移场景，主要基于三点考虑：第一，QNLI 与 QEvasion 都可以抽象为文本对分类，输入都是"
        "“问题 + 第二段文本”，可以复用同一套 text_a/text_b/label 字段适配器和评估流程；第二，两个任务都需要判断"
        "第二段文本是否提供了第一段文本所需的信息，存在一定的任务相关性；第三，QNLI 是二分类且类别基本平衡，"
        "没有 Ambivalent 类，标签空间和类别先验与 QEvasion 明显不同，正好可以检验“哪些设计能复用、哪些必须修改”"
        "这一迁移边界问题。"
    )
    w1.para(
        "本文的大作业扩展选择“数据效率”这一项：在 QNLI 迁移训练集上分别使用 10%、30% 和 100% 的标注数据训练 "
        "TF-IDF 与 MiniLM 两类模型，比较学习曲线和饱和点，回答“迁移需要多少标注数据、哪种表示更吃数据”。与"
        "标签层级扩展相比，数据效率实验不需要额外标注或细粒度标签，能够在现有代码与结果上完成可控对比，也直接"
        "对应实际落地中的标注预算问题。"
    )
    w1.para(
        "需要说明的是，QEvasion 数据只覆盖英语政治访谈，回答较长且类别分布与通用问答差异明显；QNLI 的句子较短、"
        "类别平衡且标签含义是逻辑蕴含。因此，本文的跨场景迁移实验重点不是追求最高分，而是验证统一接口和分析流程"
        "的可复用性，并显式记录标签空间、类别先验、文本长度和来源元数据带来的差异。"
    )

    # ---------- 二、相关工作的优缺点总结 ----------
    w2 = SectionWriter(doc, "相关工作的优缺点总结")
    w2.para(
        "政治传播学最早系统研究“不回答问题的回答”。Bull 和 Mayer 把政治访谈中的回避策略归纳为忽略问题、不完整"
        "回答、转移话题、承认不知道等类型[3]；Clayman 从会话分析角度指出，回避并不等于沉默，回答者常常通过"
        "“看似相关”的话语来履行对话义务[4]。这些研究提供了 taxonomy 的理论基础，但样本量小、以人工分析为主，"
        "难以直接用于大规模自动检测。"
    )
    w2.para(
        "Thomas 等人 2024 年的 QEvasion 是第一个大规模、公开标注的回答清晰度数据集[1]。它的优点是：两级 taxonomy "
        "兼顾粗粒度和细粒度，标注流程结合了 ChatGPT 分解与人工校验，并提供了 TF-IDF、微调编码器和 LLM 提示等"
        "多类基线。缺点是：数据只覆盖英语政治访谈，回答很长、类别不均衡，测试集缺少来源元数据，且没有系统分析"
        "“标注数据量”对迁移的影响。同一团队在 SemEval-2026 Task 6 中把该任务扩展为 CLARITY 共享任务[11]，"
        "说明该问题正在形成新的基准；PolERo 把 taxonomy 迁移到罗马尼亚语，发现微调编码器仍然有竞争力、跨语言"
        "迁移是不对称的、涉及语用线索的 Ambivalent 类别始终最难[2]。这些工作与本文的 RQ2 直接相关。"
    )
    w2.para(
        "文本对分类的经典做法是 TF-IDF + 线性分类器。它训练快、可解释、对中小规模数据稳健，但只利用词袋特征，"
        "难以建模语序、转折和篇章结构[10]。预训练语言模型（BERT、RoBERTa 等）通过在大规模语料上预训练，可以"
        "捕捉上下文语义，在 GLUE 等基准上显著优于传统特征[7,8]。Sentence-BERT 用孪生网络把句子编码成固定向量，"
        "配合余弦相似度或线性分类器，在句子对任务上兼顾效率和效果[5]；SimCSE 进一步用对比学习提升句向量的"
        "各向同性[6]。这些方法的共同优点是语义表示强、迁移方便；缺点是计算成本高，且受最大输入长度限制。"
        "QEvasion 的回答平均 1,663 个字符，远超 MiniLM 的 256 token，直接截断会丢失大量信息，这是本文预训练"
        "基线表现不如预期的主要原因。"
    )
    w2.para(
        "跨场景迁移的常见做法包括直接迁移（source-only）、适配后重训（target-only）和少样本/参数高效微调。"
        "直接迁移衡量源任务学到的表示能否零样本使用；适配后重训衡量在同一接口下重新估计目标分布能带来多少收益。"
        "两者之间的差距，往往反映了标签空间、类别先验和文本分布的差异。数据效率则关注“需要多少标注数据才能"
        "达到可用性能”，对实际落地比单纯追求最高分更有意义。现有回答清晰度工作大多在完整数据上报告结果，缺少"
        "对 10%/30%/100% 标注预算的系统比较，这正是本文 RQ3 的切入点。"
    )
    w2.para(
        "综合来看，现有工作有三点不足：第一，QEvasion 的标签层级虽然被提出，但粗粒度与细粒度之间的一致性、"
        "以及细粒度辅助粗粒度的价值，仍缺少系统分析；第二，跨场景迁移多集中在“能不能迁”，较少量化“直接迁移与"
        "适配后训练差多少、差在哪些类”；第三，标注数据效率没有被单独研究。本文选择“数据效率”作为大作业扩展："
        "在 QNLI 上比较 10%、30%、100% 标注数据，并比较 TF-IDF 与预训练句向量的学习曲线。这个扩展不需要额外"
        "标注，实验可控，又能直接回答“迁移需要多少数据”这一实际问题。表 2 总结了相关工作与本文的关系。"
    )
    w2.para(
        "进一步比较可以看到，传统特征方法在中小规模、长文本场景中仍然稳健，预训练编码器在短文本语义匹配上更强，"
        "而 LLM 提示和微调虽然上限更高，但成本与可复现性受限。QEvasion 原论文的基线也显示微调 LLM 最强但最贵，"
        "编码器仍然有竞争力[1]。因此本文不追求复现复杂的大模型，而是选择 TF-IDF 与冻结句向量作为两条可复现基线，"
        "把研究重点放在统一接口、跨场景迁移边界和标注数据效率上，这样既能控制算力，又能把差异归因到数据分布、"
        "标签空间和模型表示本身。"
    )
    w2.table(
        "表 2  相关工作对比与本文定位",
        ["工作", "数据/任务", "方法", "优点", "不足"],
        [
            ["Bull & Mayer [3]", "政治访谈", "人工会话分析", "taxonomy 理论扎实", "规模小，难自动化"],
            ["Clayman [4]", "新闻问答", "会话分析", "强调语用与互动", "无公开数据"],
            ["QEvasion [1]", "英语政治访谈", "TF-IDF/编码器/LLM", "两级标签，公开基准", "长文本、类别不均衡、无数据效率分析"],
            ["PolERo [2]", "罗马尼亚语", "TF-IDF/编码器/LLM", "跨语言迁移分析", "非英语，未涉及数据效率"],
            ["SemEval-2026 [11]", "CLARITY 共享任务", "多系统", "多方法对比", "任务刚起步，结论待沉淀"],
            ["本文", "QEvasion → QNLI", "TF-IDF / MiniLM + LR", "统一接口，迁移+数据效率", "轻量模型，未做 LLM 微调"],
        ],
        widths_cm=[2.3, 2.8, 3.0, 3.2, 4.4],
        font_size=7.5,
        left_cols=[0, 1, 2, 3, 4],
    )

    # ---------- 三、提出的模型方法的解读 ----------
    w3 = SectionWriter(doc, "提出的模型方法的解读")
    w3.para(
        "为了让同一套代码同时支持 QEvasion 和 QNLI，本文定义了统一样本格式：text_a、text_b、label、group、source。"
        "QEvasion 的适配器把 question 映射到 text_a、interview_answer 映射到 text_b、clarity_label 映射到 label；"
        "QNLI 的适配器把 question 映射到 text_a、sentence 映射到 text_b、label_name 映射到 label。group 在 "
        "QEvasion 中是采访标题（缺失时用总统名+日期），在 QNLI 中是常量。这样，数据读取、特征提取、训练、评估和"
        "预测输出都不需要改，只需要替换适配器和标签映射。"
    )
    w3.code(
        'def qevasion_unified(df):\n'
        '    return df.rename(columns={\n'
        '        "question": "text_a",\n'
        '        "interview_answer": "text_b",\n'
        '        "clarity_label": "label",\n'
        '    })\n\n'
        'def qnli_unified(df):\n'
        '    return df.rename(columns={\n'
        '        "question": "text_a",\n'
        '        "sentence": "text_b",\n'
        '        "label_name": "label",\n'
        '    })'
    )
    w3.para(
        "本文实现三个基线。多数类基线始终预测训练集最多的类别，用来量化类别不均衡。TF-IDF + 逻辑回归把 text_a 与 "
        "text_b 用“ [SEP] ”拼接，使用 sublinear TF、min_df=2、max_features=200,000，比较 unigram 和 "
        "unigram+bigram，逻辑回归使用 class_weight='balanced'，在 dev 上选择 C；分类器由 scikit-learn 实现[10]。"
        "MiniLM + 逻辑回归用 sentence-transformers/all-MiniLM-L6-v2 分别编码两段文本，得到 384 维向量，再拼接 "
        "[a, b, |a-b|, a*b] 形成 1,536 维对称特征，冻结编码器，只训练逻辑回归；数据读取使用 HuggingFace datasets 库[9]。"
        "选择这两种模型，是为了覆盖“传统词袋特征”和“预训练语义表示”两条路线，同时控制计算成本。"
    )
    w3.para(
        "迁移实验分两种设置。直接迁移：在 QEvasion 全量训练集上训练三分类模型，直接在 QNLI 验证集上预测；由于 "
        "QNLI 没有 Ambivalent 类，预测时把 Ambivalent Reply 与 Clear Non-Reply 合并为 not_entailment，Clear Reply "
        "映射为 entailment。适配后训练：保留同一特征提取器/编码器，换成二分类输出头，在 QNLI 训练集上重新训练，"
        "再在验证集上评估。两种设置使用相同的测试集、相同的评估脚本和相同的预测格式。"
    )
    w3.code(
        'COLLAPSE_MAP = {\n'
        '    "Clear Reply": "entailment",\n'
        '    "Ambivalent Reply": "not_entailment",\n'
        '    "Clear Non-Reply": "not_entailment",\n'
        '}'
    )
    w3.para(
        "这样设计的目的是把“可复用的部分”和“必须修改的部分”分开：字段适配器、特征提取、训练循环、指标计算和"
        "预测输出可以复用；标签空间、类别先验、决策阈值和模型选择必须针对目标场景修改。直接迁移与适配后训练的"
        "差距，就是这些修改带来的收益。"
    )
    w3.para(
        "扩展实验的假设是：TF-IDF 依赖高频词和局部线索，可能在较少数据时就接近饱和；预训练句向量需要更多目标域"
        "数据来校准决策边界，因此从 10% 到 100% 的提升可能更大。同时，预训练表示在短文本 QNLI 上的起点可能更高。"
        "数据效率实验要检验的是“斜率”和“饱和点”，而不只是谁的总分高。"
    )
    w3.para(
        "实现步骤：第一，从 QNLI 训练集中按标签分层抽取 10%、30%、100% 的样本，固定随机种子 42/43/44；第二，"
        "对每个比例和种子，分别训练 TF-IDF + LR 和 MiniLM + LR；第三，在完整 QNLI 验证集上计算 Accuracy、Macro-F1 "
        "和两类 F1；第四，报告三次运行的均值和标准差，并绘制学习曲线。为了公平比较，所有比例使用相同的验证集、"
        "相同的超参数（C 由源任务 dev 选择）和相同的评估脚本。"
    )
    w3.table(
        "表 3  训练配置与复现参数",
        ["模型", "特征/表示", "最大长度", "正则参数", "随机种子"],
        [
            ["多数类", "—", "—", "—", "42"],
            ["TF-IDF + LR", "200,000 维", "全文", "C=0.25", "42"],
            ["MiniLM + LR", "1,536 维", "256 token", "C=4.0", "42"],
            ["数据效率（TF-IDF）", "200,000 维", "全文", "C=0.25", "42/43/44"],
            ["数据效率（MiniLM）", "1,536 维", "256 token", "C=4.0", "42/43/44"],
        ],
        widths_cm=[3.8, 3.0, 2.8, 2.9, 2.9],
        font_size=8.5,
    )
    w3.para(
        "完整流程可用 `python scripts/run_all.py` 复现；所有指标写入 outputs/metrics，脱敏逐样本预测写入 "
        "outputs/predictions_public，图表写入 outputs/figures。实验在 CPU 环境下完成，未使用 GPU 或大语言模型 API。"
    )

    # ---------- 四、实验结果展示 ----------
    w4 = SectionWriter(doc, "实验结果展示")
    w4.para(
        f"表 4 报告了三个基线在 QEvasion 测试集上的总体性能。多数类基线的 Accuracy 为 {pct(majority.accuracy)}，"
        f"高于 TF-IDF 的 {pct(tfidf.accuracy)} 和 MiniLM 的 {pct(st.accuracy)}，但它的 Macro-F1 只有 {f3(majority.macro_f1)}，"
        f"远低于后两者的 {f3(tfidf.macro_f1)} 和 {f3(st.macro_f1)}。这是类别不均衡下“准确率陷阱”的典型例子：模型只要"
        "全部预测 Ambivalent Reply，就能得到看似不错的准确率，但完全无法识别另外两类。因此，后续分析全部以 Macro-F1 为主。"
    )
    name_map = {
        "qevasion_majority": "多数类",
        "qevasion_tfidf_lr": "TF-IDF+LR",
        "qevasion_st_lr": "MiniLM+LR",
    }
    rows = []
    for r in table3.itertuples():
        rows.append([
            name_map.get(r.model, r.model),
            f"{r.accuracy:.4f}",
            f"{r.macro_p:.4f}",
            f"{r.macro_r:.4f}",
            f"{r.macro_f1:.4f}",
            f"{r.weighted_f1:.4f}",
        ])
    w4.table(
        "表 4  QEvasion 测试集总体性能（n=308）",
        ["模型", "Accuracy", "Macro-P", "Macro-R", "Macro-F1", "Weighted-F1"],
        rows,
        widths_cm=[3.3, 2.3, 2.3, 2.3, 2.3, 2.7],
        font_size=8.5,
    )
    w4.para(
        f"表 5 给出最优模型（TF-IDF）的类别级结果。Clear Reply 的 F1 只有 "
        f"{table4[table4.label=='Clear Reply'].f1.iloc[0]:.3f}，Recall 只有 "
        f"{table4[table4.label=='Clear Reply'].recall.iloc[0]:.3f}，是最难的类别；Ambivalent Reply 的 F1 为 "
        f"{table4[table4.label=='Ambivalent Reply'].f1.iloc[0]:.3f}，是相对最容易的；Clear Non-Reply 的 F1 为 "
        f"{table4[table4.label=='Clear Non-Reply'].f1.iloc[0]:.3f}，召回率不低但精确率只有 "
        f"{table4[table4.label=='Clear Non-Reply'].precision.iloc[0]:.3f}，说明模型倾向于把边界样本判成“不回答”。"
    )
    rows = []
    for r in table4.itertuples():
        rows.append([r.label, r.support, f"{r.precision:.4f}", f"{r.recall:.4f}", f"{r.f1:.4f}"])
    w4.table(
        "表 5  最优模型（TF-IDF + LR）类别级结果",
        ["类别", "样本数", "Precision", "Recall", "F1"],
        rows,
        widths_cm=[4.4, 2.4, 3.0, 3.0, 3.0],
        font_size=9,
    )
    w4.para(
        f"类别级结果还揭示了一个容易被总体分数掩盖的现象：MiniLM 在 Clear Reply 上的 F1 为 "
        f"{st_metrics['per_class']['Clear Reply']['f1']:.3f}，高于 TF-IDF 的 "
        f"{table4[table4.label=='Clear Reply'].f1.iloc[0]:.3f}；但在 Ambivalent Reply 上只有 "
        f"{st_metrics['per_class']['Ambivalent Reply']['f1']:.3f}，低于 TF-IDF 的 "
        f"{table4[table4.label=='Ambivalent Reply'].f1.iloc[0]:.3f}，Clear Non-Reply 也从 "
        f"{table4[table4.label=='Clear Non-Reply'].f1.iloc[0]:.3f} 降到 "
        f"{st_metrics['per_class']['Clear Non-Reply']['f1']:.3f}。这说明预训练表示并非全面更好，而是把决策重心从"
        "多数类转向了明确回答；在类别不均衡的任务上，只看总体 Macro-F1 仍可能掩盖类别间的此消彼长，必须结合类别级指标。"
    )
    w4.figure(
        FIG_DIR / "confusion_qevasion_tfidf_lr.png",
        "图 2  最优模型在 QEvasion 测试集上的混淆矩阵。最大的错误来源是 Clear Reply 被判成 Ambivalent Reply，"
        "以及 Ambivalent Reply 被判成 Clear Non-Reply；两类边界和“长而空泛”的回答是主要难点。",
        width_cm=10.5,
    )
    w4.para(
        f"表 6 对比了原任务基线、QNLI 多数类基线、直接迁移和适配后训练。QNLI 多数类基线的 Macro-F1 为 "
        f"{f3(qnli_major.macro_f1)}，接近随机水平，说明 QNLI 两类基本平衡，不能用多数类作弊。以 TF-IDF 为例，"
        f"直接迁移的 Macro-F1 为 {f3(direct_tfidf.macro_f1)}，适配后训练为 {f3(adapted_tfidf.macro_f1)}，"
        f"提升 {(adapted_tfidf.macro_f1-direct_tfidf.macro_f1)*100:.1f} 个百分点；MiniLM 从 {f3(direct_st.macro_f1)} "
        f"提升到 {f3(adapted_st.macro_f1)}。直接迁移时，源模型的 Ambivalent 先验很强，预测大量落到 not_entailment，"
        "导致 entailment 的召回率很低；适配后训练重新估计了目标类的先验和决策边界，两类 F1 变得接近。"
    )
    rows = []
    for r in table7.itertuples():
        rows.append([r.setting, f"{r.accuracy:.4f}", f"{r.macro_f1:.4f}", r.note])
    w4.table(
        "表 6  原任务与 QNLI 迁移结果（n=5,463）",
        ["实验设置", "Accuracy", "Macro-F1", "说明"],
        rows,
        widths_cm=[4.6, 2.2, 2.2, 6.4],
        font_size=8.5,
        left_cols=[0, 3],
    )
    w4.figure(
        FIG_DIR / "confusion_qnli_direct_tfidf.png",
        "图 3  直接迁移（TF-IDF）在 QNLI 验证集上的混淆矩阵。大量样本被判为 not_entailment，说明源任务的 "
        "Ambivalent 先验被直接带到了目标场景，标签空间不匹配是主要问题。",
        width_cm=9.0,
    )
    w4.figure(
        FIG_DIR / "confusion_qnli_adapted_tfidf.png",
        "图 4  适配后训练（TF-IDF）在 QNLI 验证集上的混淆矩阵。重新估计目标类的决策边界后，两个类别的召回率"
        "变得接近，Macro-F1 明显提升。",
        width_cm=9.0,
    )
    w4.para(
        "表 7 给出 10%、30%、100% 标注数据下两种模型的 Macro-F1（三次运行的均值±标准差）。"
        f"TF-IDF 从 10% 的 {tf10.macro_f1_mean:.3f} 提升到 100% 的 {tf100.macro_f1_mean:.3f}，"
        f"提升约 {(tf100.macro_f1_mean-tf10.macro_f1_mean)*100:.1f} 个百分点；"
        f"MiniLM 从 {st10.macro_f1_mean:.3f} 提升到 {st100.macro_f1_mean:.3f}，"
        f"提升约 {(st100.macro_f1_mean-st10.macro_f1_mean)*100:.1f} 个百分点。"
        "两种模型的绝对提升接近，但 MiniLM 在所有比例上都比 TF-IDF 高约 13–14 个百分点。"
        f"分段来看，TF-IDF 从 10% 到 30% 提升 {(tf30.macro_f1_mean-tf10.macro_f1_mean)*100:.1f} 个百分点，"
        f"从 30% 到 100% 提升 {(tf100.macro_f1_mean-tf30.macro_f1_mean)*100:.1f} 个百分点；"
        f"MiniLM 分别提升 {(st30.macro_f1_mean-st10.macro_f1_mean)*100:.1f} 和 "
        f"{(st100.macro_f1_mean-st30.macro_f1_mean)*100:.1f} 个百分点。"
        "也就是说，TF-IDF 并没有在少量数据上提前饱和，预训练表示的优势也不是靠更多数据才出现；模型表示的选择比"
        "数据量更能解释两者的差距。"
    )
    rows = []
    for model_name, label in [("tfidf_lr", "TF-IDF + LR"), ("st_lr", "MiniLM + LR")]:
        for frac in (0.1, 0.3, 1.0):
            r = eff_row(model_name, frac)
            rows.append([
                label,
                f"{int(frac*100)}%",
                f"{int(r.train_size):,}",
                f"{r.accuracy_mean:.3f} ± {0 if pd.isna(r.accuracy_std) else r.accuracy_std:.3f}",
                f"{r.macro_f1_mean:.3f} ± {0 if pd.isna(r.macro_f1_std) else r.macro_f1_std:.3f}",
            ])
    w4.table(
        "表 7  QNLI 数据效率实验结果（3 个随机种子的均值±标准差）",
        ["模型", "标注比例", "训练样本", "Accuracy", "Macro-F1"],
        rows,
        widths_cm=[3.4, 2.3, 2.9, 3.5, 3.5],
        font_size=8.5,
    )
    w4.figure(
        FIG_DIR / "fig5_data_efficiency.png",
        "图 5  两种模型在 QNLI 上的数据效率曲线。横轴为标注训练数据比例，纵轴为验证集 Macro-F1，误差棒为三个"
        "随机种子的标准差。两条曲线近似平行，MiniLM 始终高约 13–14 个百分点；数据量增加带来约 3 个百分点的提升，"
        "但没有缩小模型差距。",
        width_cm=12.5,
    )
    w4.para(
        "从类别级结果看，entailment 和 not_entailment 的 F1 变化几乎同步：数据增加主要提升整体决策边界，没有出现"
        "某一类单独受益。两类 F1 的差距始终很小，说明在这个二分类任务上，类别不均衡不是主要矛盾；真正的差距来自"
        "模型表示本身。实际标注时，如果预算有限，与其把数据从 30% 扩到 100% 换取约 1–2 个点，不如先判断当前"
        "特征/模型是否适合目标文本长度和任务语义。"
    )
    w4.para(
        "表 8 从 QEvasion 测试集的 137 个错误样本中选取 5 个，覆盖不同的混淆方向。这些案例说明，模型的错误往往"
        "不是“没看懂词”，而是“没理解回答与问题之间的语用关系”。"
    )
    cases = [
        (
            "询问“红线”的状态或相关信息",
            "长篇谈论朝核试验、联合国合作与外交手段，没有直接回应“红线”本身",
            "Ambivalent",
            "Clear Non-Reply",
            "长而空泛：回答相关但不给所需信息",
        ),
        (
            "如果没有国际社会支持，这为什么不止是一纸空文？",
            "以“Yes. No, listen—”开头，先肯定后转折，随后谈黎巴嫩部队与安理会协商",
            "Ambivalent",
            "Clear Reply",
            "矛盾回答：抓住开头肯定词，忽略转折",
        ),
        (
            "你为什么同意麦凯恩或奥巴马参议员的说法？",
            "感谢对方“把自己拖进 08 年选战”，随后谈汽油、食品、房贷，明确说不介入总统竞选",
            "Clear Non-Reply",
            "Ambivalent",
            "隐式拒答：用话题转移表达拒绝",
        ),
        (
            "如果欧盟下周前得不到伊朗明确答复，你是否把 G8 峰会视为提交安理会的跳板？",
            "开头明确说“我说过不回答假设性问题”，随后转向 G8、普京和制裁背景",
            "Clear Non-Reply",
            "Clear Reply",
            "明确拒答被误读：后续政策内容被当成回答",
        ),
        (
            "你总体上怎么看 Plan B？",
            "回答很短：“我认为 Plan B 应要求未成年人凭处方……我支持 Andy 的决定。”",
            "Clear Reply",
            "Clear Non-Reply",
            "短回答/标签边界：回答直接但信息量小",
        ),
    ]
    rows = []
    for i, (q, a, gold, pred_label, reason) in enumerate(cases, 1):
        rows.append([i, q, a, gold, pred_label, reason])
    w4.table(
        "表 8  QEvasion 典型误判样本",
        ["序号", "问题摘要", "回答摘要", "真实", "预测", "误差类型"],
        rows,
        widths_cm=[0.8, 3.2, 4.8, 1.7, 1.7, 3.0],
        font_size=7.5,
        left_cols=[1, 2, 5],
    )
    w4.para(
        "性能变化主要来自四个方面。第一，数据分布：QEvasion 的回答长、类别不均衡，QNLI 的句子短、类别平衡；"
        "同一模型在两个数据集上的最优选择不同。第二，标签边界：Clear Reply 与 Ambivalent Reply 的边界模糊，涉及"
        "“部分回答”“隐式回答”等语用判断，单靠词袋或冻结句向量难以区分。第三，来源群体：政治访谈的总统风格、话题"
        "和采访结构会带入虚假相关；官方测试集缺少来源元数据，无法完全排除这种影响。第四，模型表示：TF-IDF 利用"
        "全文但缺乏篇章结构，MiniLM 语义强但受 256 token 截断；两者各有适用条件。"
    )
    w4.para(
        "本文结论的适用范围是：英语政治访谈到英语 QNLI 的文本对分类；模型限于轻量级传统特征和冻结句向量，不包括"
        "大语言模型微调；数据效率实验基于 QNLI 的 10.5 万条训练数据，结论不一定外推到其他语言或领域。在这些限制下，"
        "本文的结论是稳健的：Macro-F1 比 Accuracy 更适合不均衡的回避检测；统一接口可以复用，但标签空间和类别先验"
        "必须适配；数据效率曲线能帮助我们在标注预算和模型选择之间做权衡。"
    )

    # ---------- 五、代码与结果 ----------
    w5 = SectionWriter(doc, "将实现的代码和结果上传到Github")
    w5.para(
        f"完整代码、超参数配置、指标、脱敏逐样本预测和图表已上传到 GitHub：{GITHUB_URL}。仓库包含 src/（数据、"
        "特征、模型、评估；超参数与随机种子集中在 src/baselines.py、src/utils.py）、scripts/（下载、EDA、基线、"
        "迁移、数据效率、文档生成）、outputs/（metrics、predictions_public、figures；公开预测文件包含 sample_id、"
        "gold、pred 与类别概率）和 report/（实验报告、大作业、课堂展示）。"
    )
    w5.para(
        "复现命令：`python scripts/run_all.py`。如果网络无法直连 HuggingFace，可设置 "
        "`HF_ENDPOINT=https://hf-mirror.com` 并使用本地代理；首次运行会下载 QEvasion、QNLI 和 "
        "sentence-transformers/all-MiniLM-L6-v2，之后使用缓存。"
    )
    w5.para(
        "仓库中的关键文件：`outputs/metrics/table3_qevasion_overall.csv`（总体性能）、"
        "`outputs/metrics/table7_transfer.csv`（迁移结果）、`outputs/metrics/efficiency_summary.csv`（数据效率）、"
        "`outputs/predictions_public/*.csv`（脱敏逐样本预测：sample_id、gold、pred 与类别概率）、"
        "`outputs/figures/*.png`（图表）。报告中的每个数字都可以从这些文件复核。"
    )

    # ---------- 六、参考文献（填入模板自带的参考文献框） ----------
    refs = [
        "Thomas K, Filandrianos G, Lymperaiou M, et al. “I Never Said That”: A dataset, taxonomy and baselines on response clarity classification[C]//Findings of EMNLP 2024. 2024: 5204-5233.",
        "Stefan G, Nisioi S. PolERo: Studying Political Evasion in Romanian[C]//Proceedings of EMNLP 2026. 2026.",
        "Bull P, Mayer K. How not to answer questions in political interviews[J]. Political Psychology, 1993, 14(4): 651-666.",
        "Clayman S E. Answers and evasions[J]. Language in Society, 2001, 30(3): 403-442.",
        "Reimers N, Gurevych I. Sentence-BERT: Sentence embeddings using Siamese BERT-networks[C]//Proceedings of EMNLP-IJCNLP 2019. 2019: 3982-3992.",
        "Gao T, Yao X, Chen D. SimCSE: Simple contrastive learning of sentence embeddings[C]//Proceedings of EMNLP 2021. 2021: 6894-6910.",
        "Devlin J, Chang M W, Lee K, et al. BERT: Pre-training of deep bidirectional transformers for language understanding[C]//Proceedings of NAACL-HLT 2019. 2019: 4171-4186.",
        "Williams A, Nangia N, Bowman S R. A broad-coverage challenge corpus for sentence understanding through inference[C]//Proceedings of NAACL-HLT 2018. 2018: 1112-1122.",
        "Lhoest Q, Villanova del Moral A, Jernite Y, et al. Datasets: A community library for natural language processing[C]//Proceedings of EMNLP 2021: System Demonstrations. 2021: 175-184.",
        "Pedregosa F, Varoquaux G, Gramfort A, et al. Scikit-learn: Machine learning in Python[J]. Journal of Machine Learning Research, 2011, 12: 2825-2830.",
        "Thomas K, Filandrianos G, Lymperaiou M, et al. SemEval-2026 Task 6: CLARITY – Unmasking Political Question Evasions[C]//Proceedings of SemEval 2026. 2026.",
    ]
    ref_paras = ref_box.paragraphs
    for i, ref in enumerate(refs):
        p = ref_paras[i]
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        run = p.add_run(f"[{i + 1}] {ref}")
        set_run_font(run, size=9, bold=False)
    for p in ref_paras[len(refs):]:
        p._element.getparent().remove(p._element)

    REPORT_DIR.mkdir(exist_ok=True)
    doc.save(str(OUT))
    print(f"saved {OUT}")


if __name__ == "__main__":
    main()
