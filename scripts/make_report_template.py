from __future__ import annotations

import json
import sys
from copy import deepcopy
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import pandas as pd
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph

from src.utils import FIG_DIR, METRIC_DIR, ROOT

TEMPLATE = ROOT / "report" / "template_build" / "实验报告_原始模板.docx"
OUT = ROOT / "report" / "实验报告_对话问答回避检测与跨场景迁移分析.docx"
EA = "Noto Sans CJK SC"


def set_run_font(run, size=10.5, bold=False, name="Times New Roman", ea=EA):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), ea)


def set_par_text(p, text, size=14, bold=True, ea="宋体", align=None):
    for r in list(p.runs):
        r._element.getparent().remove(r._element)
    if align is not None:
        p.alignment = align
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, ea=ea)


def replace_par_text_keep_format(p, text):
    """Replace paragraph text while keeping the template's existing run format."""
    runs = p.runs
    if not runs:
        p.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r._element.getparent().remove(r._element)


def set_cell(cell, text, size=9, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(str(text))
    set_run_font(run, size=size, bold=bold)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def iter_tables(container, seen=None):
    if seen is None:
        seen = set()
    for tbl in container.tables:
        key = id(tbl._tbl)
        if key in seen:
            continue
        seen.add(key)
        yield tbl
        for row in tbl.rows:
            for cell in row.cells:
                yield from iter_tables(cell, seen)


def find_table(doc, first_header: str, second_header: str | None = None):
    for tbl in iter_tables(doc):
        headers = [c.text.strip() for c in tbl.rows[0].cells]
        if not headers or first_header not in headers[0]:
            continue
        if second_header is None or second_header in " ".join(headers):
            return tbl
    raise KeyError(f"table not found: {first_header} / {second_header}")


def add_para(cell, text, size=10.5, bold=False, indent=True, before=0, after=0, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (bold and not indent) else align
    p.paragraph_format.first_line_indent = Cm(0.74) if indent else Cm(0)
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.25
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold)
    return p


def add_code(cell, text):
    p = cell.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.6)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.font.name = "Consolas"
    run.font.size = Pt(8)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), "宋体")


def protect_table(tbl):
    """Keep rows on one page and repeat the header row."""
    for row in tbl.rows:
        tr_pr = row._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))
    header_tr_pr = tbl.rows[0]._tr.get_or_add_trPr()
    header_tr_pr.append(OxmlElement("w:tblHeader"))


def fill_table(tbl, rows, start_row=1, cols=None, size=9):
    for i, values in enumerate(rows):
        cells = tbl.rows[start_row + i].cells
        for j, value in enumerate(values):
            if cols is not None:
                j = cols[j]
            set_cell(cells[j], value, size=size)


def page_break_before(p):
    p.paragraph_format.page_break_before = True


def replace_figure(cell, prefix: str, image: Path, caption: str):
    for p in cell.paragraphs:
        if p.text.strip().startswith(prefix):
            pic_p = p.insert_paragraph_before()
            pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pic_p.paragraph_format.space_before = Pt(4)
            pic_p.add_run().add_picture(str(image), width=Cm(12.2))
            replace_par_text_keep_format(p, caption)
            p.paragraph_format.space_after = Pt(6)
            return p
    raise KeyError(f"figure placeholder not found: {prefix}")


def insert_figure_after(cell, anchor, image: Path, caption: str, width_cm=12.2):
    """Insert a picture and caption after ``anchor`` using the template's caption format."""
    pic_p = cell.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(4)
    pic_p.add_run().add_picture(str(image), width=Cm(width_cm))

    cap_el = deepcopy(anchor._p)
    runs = cap_el.findall(qn("w:r"))
    if runs:
        for r in runs[1:]:
            cap_el.remove(r)
        first = runs[0]
        for child in list(first):
            if child.tag in (qn("w:t"), qn("w:tab"), qn("w:br")):
                first.remove(child)
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = caption
        first.append(t)
    else:
        raise RuntimeError("anchor caption paragraph has no run to copy formatting from")

    anchor._p.addnext(cap_el)
    anchor._p.addnext(pic_p._p)
    return Paragraph(cap_el, anchor._parent)


def main() -> None:
    qev = json.load(open(METRIC_DIR / "qevasion_summary.json", encoding="utf-8"))
    st = json.load(open(METRIC_DIR / "qevasion_st_lr.json", encoding="utf-8"))
    transfer = json.load(open(METRIC_DIR / "transfer_summary.json", encoding="utf-8"))
    table1 = pd.read_csv(METRIC_DIR / "table1_data_stats.csv")
    table3 = pd.read_csv(METRIC_DIR / "table3_qevasion_overall.csv")
    table4 = pd.read_csv(METRIC_DIR / "table4_best_class_level.csv")
    table7 = pd.read_csv(METRIC_DIR / "table7_transfer.csv")
    qnli_st = json.load(open(METRIC_DIR / "qnli_adapted_st_lr.json", encoding="utf-8"))
    meta = json.load(open(METRIC_DIR / "run_meta.json", encoding="utf-8"))

    doc = Document(str(TEMPLATE))

    # ---------- cover ----------
    # Keep the template's underlined blank runs; only replace the blank text.
    p9 = doc.paragraphs[9]
    p9.runs[2].text = "计算机与软件学院" + " " * 4
    p11 = doc.paragraphs[11]
    p11.runs[3].text = "计算机科学与技术" + " " * 11
    p15 = doc.paragraphs[15]
    p15.runs[3].text = "刘翱铭 "
    for i in (4, 5, 6):
        p15.runs[i].text = ""
    p15.runs[9].text = "2025150052 "
    for i in (10, 11, 12):
        p15.runs[i].text = ""
    p15.runs[14].text = "01"
    for i in (15, 16, 17):
        p15.runs[i].text = ""

    for p in doc.paragraphs:
        if "实验报告提交时间" in p.text:
            for run in p.runs:
                if run.text == "30":
                    run.text = "15"
            break

    # ---------- section cells ----------
    top = doc.tables[0]
    cell_goal = top.rows[0].cells[0]
    cell_task = top.rows[1].cells[0]
    cell_process = top.rows[2].cells[0]
    cell_analysis = top.rows[3].cells[0]
    cell_transfer = top.rows[4].cells[0]
    cell_conclusion = doc.tables[1].rows[0].cells[0]

    # ---------- 表1 ----------
    t1 = find_table(doc, "数据划分")
    rows = []
    for r in table1.itertuples():
        rows.append(
            [
                r.split,
                f"{r.n:,}",
                r.missing_question,
                f"{r.avg_question_len:.1f}",
                f"{r.avg_answer_len:.1f}",
            ]
        )
    for i, vals in enumerate(rows):
        cells = t1.rows[i + 1].cells
        for j, value in zip([2, 3, 4, 5], vals[1:]):
            set_cell(cells[j], value, size=8.5)
    protect_table(t1)

    # ---------- 表2 ----------
    for p in cell_task.paragraphs:
        if p.text.strip().startswith("表2"):
            page_break_before(p)
            break
    t2 = find_table(doc, "模型", "文本表示向量长度")
    fill_table(
        t2,
        [
            ["TF-IDF + LR", "200,000", "全文", "C=0.25", "—", "42"],
            ["预训练模型（MiniLM）", "1,536", "256 token", "C=4.0", "—", "42"],
            ["迁移模型（QNLI 适配）", "1,536", "256 token", "C=4.0", "—", "42"],
        ],
    )
    protect_table(t2)

    # ---------- 表3 ----------
    for p in cell_process.paragraphs:
        if p.text.strip().startswith("表3"):
            page_break_before(p)
            break
    t3 = find_table(doc, "模型", "Accuracy")
    name_map = {
        "qevasion_majority": "多数类基线",
        "qevasion_tfidf_lr": "TF-IDF + LR",
        "qevasion_st_lr": "预训练表示（MiniLM）",
    }
    notes = {
        "qevasion_majority": "始终预测 Ambivalent",
        "qevasion_tfidf_lr": "C=0.25，unigram",
        "qevasion_st_lr": "256 token 截断",
    }
    rows = []
    for r in table3.itertuples():
        rows.append(
            [
                name_map.get(r.model, r.model),
                f"{r.accuracy:.4f}",
                f"{r.macro_p:.4f}",
                f"{r.macro_r:.4f}",
                f"{r.macro_f1:.4f}",
                notes.get(r.model, ""),
            ]
        )
    rows.append(["预训练模型+改进", "—", "—", "—", "—", "未做 BERT 微调"])
    rows.append(
        [
            "迁移数据模型（QNLI）",
            f"{qnli_st['accuracy']:.4f}",
            f"{qnli_st['macro_precision']:.4f}",
            f"{qnli_st['macro_recall']:.4f}",
            f"{qnli_st['macro_f1']:.4f}",
            "MiniLM 适配后，二分类",
        ]
    )
    fill_table(t3, rows, size=8)
    protect_table(t3)

    # ---------- 表4 ----------
    t4 = find_table(doc, "类别", "样本数")
    rows = []
    for r in table4.itertuples():
        rows.append([r.label, r.support, f"{r.precision:.4f}", f"{r.recall:.4f}", f"{r.f1:.4f}"])
    rows.append(
        [
            "Macro Average",
            len(pd.read_csv(ROOT / "outputs" / "predictions_public" / "qevasion_tfidf_lr_predictions.csv")),
            f"{table4.precision.mean():.4f}",
            f"{table4.recall.mean():.4f}",
            f"{table4.f1.mean():.4f}",
        ]
    )
    fill_table(t4, rows)
    protect_table(t4)

    # ---------- 表5 ----------
    t5 = find_table(doc, "序号")
    cases = [
        (
            "询问“红线”的状态或相关信息",
            "长篇谈朝核、联合国合作与外交手段，没有直接回应“红线”本身",
            "Ambivalent Reply",
            "Clear Non-Reply",
            "长而空泛：回答相关但不给所需信息",
        ),
        (
            "如果没有国际社会支持，这为什么不止是一纸空文？",
            "以“Yes. No, listen—”开头，先肯定后转折，随后谈黎巴嫩与安理会",
            "Ambivalent Reply",
            "Clear Reply",
            "矛盾回答：抓住开头肯定词，忽略转折",
        ),
        (
            "你为什么同意麦凯恩或奥巴马参议员的说法？",
            "感谢对方“把自己拖进 08 年选战”，随后谈民生议题，明确不介入竞选",
            "Clear Non-Reply",
            "Ambivalent Reply",
            "隐式拒答：用话题转移表达拒绝",
        ),
        (
            "如果欧盟得不到伊朗明确答复，你是否把 G8 视为提交安理会的跳板？",
            "开头说“我说过不回答假设性问题”，随后转向 G8、普京和制裁背景",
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
    for i, (q, a, gold, pred, reason) in enumerate(cases):
        cells = t5.rows[i + 1].cells
        set_cell(cells[0], i + 1, size=8)
        for j, value in [(1, q), (2, a), (5, reason)]:
            set_cell(cells[j], value, size=7.5, align=WD_ALIGN_PARAGRAPH.LEFT)
        for j, value in [(3, gold), (4, pred)]:
            set_cell(cells[j], value, size=7.5)
    protect_table(t5)

    # ---------- 表7 ----------
    t7 = find_table(doc, "实验设置")
    rows = []
    for r in table7.iloc[:4].itertuples():
        rows.append([r.setting, f"{r.accuracy:.4f}", f"{r.macro_f1:.4f}", r.note])
    fill_table(t7, rows)
    protect_table(t7)

    # ---------- figures ----------
    for p in cell_process.paragraphs:
        if p.text.strip().startswith("请在此插入"):
            replace_par_text_keep_format(
                p,
                "以下图1–图6 依次为标签分布、长度分布、细粒度回避标签分布、总统来源分布、混淆矩阵与关键运行结果汇总。"
                "每张图下方给出编号、标题和不少于50字的解释。",
            )
            break
    replace_figure(
        cell_process,
        "图1",
        FIG_DIR / "fig1_label_distribution.png",
        "图1  QEvasion 训练集三类清晰度标签与 QNLI 训练集二分类标签分布。Ambivalent 占 59.2%，"
        "Clear Non-Reply 仅占 10.3%，类别明显不均衡；QNLI 两类基本平衡。",
    )
    replace_figure(
        cell_process,
        "图2",
        FIG_DIR / "fig2_length_by_clarity.png",
        "图2  按清晰度标签分组的回答长度与问题长度箱线图（已隐藏离群点）。Ambivalent 回答中位数最长，"
        "Clear Non-Reply 最短；长度既可能是详细回答，也可能是回避，不能作为充分判别特征。",
    )
    fig3 = replace_figure(
        cell_process,
        "图3",
        FIG_DIR / "fig4_evasion_distribution.png",
        "图3  QEvasion 训练集九类细粒度 evasion_label 分布。Explicit、Dodging、Implicit 三类占多数，"
        "Partial/half-answer、Clarification 等边界类别样本较少，说明细粒度标签存在明显长尾和不均衡。",
    )
    fig4 = insert_figure_after(
        cell_process,
        fig3,
        FIG_DIR / "fig3_president_distribution.png",
        "图4  QEvasion 训练集各总统的样本量分布。样本主要集中在 Trump、Obama 与 George W. Bush，Biden 较少，"
        "来源群体明显不均衡；训练集内部按采访标题分组切分 dev，官方测试集缺少 title/president 元数据，无法完全排除跨 split 来源泄漏。",
    )
    fig5 = insert_figure_after(
        cell_process,
        fig4,
        FIG_DIR / "confusion_qevasion_tfidf_lr.png",
        "图5  最佳模型（TF-IDF + 逻辑回归）在 QEvasion 测试集上的混淆矩阵。最大错误来源是 "
        "Clear Reply 被判成 Ambivalent Reply，以及 Ambivalent Reply 被判成 Clear Non-Reply，反映两类语用边界模糊。",
    )
    insert_figure_after(
        cell_process,
        fig5,
        FIG_DIR / "fig6_run_summary.png",
        "图6  关键运行结果汇总：QEvasion 测试集上多数类、TF-IDF+LR 与 MiniLM+LR 三个基线的 Accuracy、Macro-P、"
        "Macro-R 和 Macro-F1。表中数值与 outputs/metrics/table3_qevasion_overall.csv 一致，用于复现核对。",
        width_cm=12.5,
    )

    # ---------- 实验目的 ----------
    add_para(cell_goal, "【本实验实际完成情况】", bold=True, size=12, indent=False, before=6)
    add_para(
        cell_goal,
        "本实验使用 QEvasion 官方 train/test 划分（3,448/308），完成数据清洗、标签映射、分组 dev 划分、"
        "探索性数据分析、三个基线（多数类、TF-IDF+逻辑回归、MiniLM 句向量+逻辑回归）、混淆矩阵与错误分析，"
        "并通过统一字段适配器迁移到 QNLI。主指标为 Macro-F1。主要结果：多数类 Accuracy 为 0.669，"
        "但 Macro-F1 仅 0.267；TF-IDF 的 Macro-F1 为 0.434；MiniLM 为 0.424；QNLI 适配后训练中，"
        "TF-IDF 达到 0.617，MiniLM 达到 0.752。完整代码、指标和预测文件见 GitHub 仓库。",
    )

    # ---------- 任务定义 ----------
    add_para(cell_task, "【本实验的标签映射与数据划分】", bold=True, size=12, indent=False, before=6)
    add_para(
        cell_task,
        "QEvasion 的 clarity_label 直接作为三分类标签，evasion_label 保留用于细粒度分析。粗类与细类的对应关系为："
        "Clear Reply 对应 Explicit；Ambivalent Reply 对应 Dodging、Implicit、General、Deflection、"
        "Partial/half-answer；Clear Non-Reply 对应 Declining to answer、Claims ignorance、Clarification。"
        "官方测试集的 title 和 president 字段全部为空，训练集包含 175 个不同的采访标题；本文从训练集按 group "
        "切出 15% 作为 dev（3,228/220 条，148/27 个采访组），所有超参数只在 dev 上选择。"
        "QNLI 的 entailment 映射为 Clear Reply，not_entailment 映射为 Clear Non-Reply；"
        "直接迁移时，由于 QNLI 没有 Ambivalent 类，把 Ambivalent Reply 合并进 not_entailment。",
    )

    # ---------- 实验过程 ----------
    add_para(cell_process, "【数据读取与标签映射】", bold=True, size=12, indent=False, before=6)
    add_code(
        cell_process,
        'from datasets import load_dataset\n'
        'dataset = load_dataset("ailsntua/QEvasion")\n'
        'train, test = dataset["train"], dataset["test"]\n'
        '# unified: text_a=question, text_b=interview_answer, label=clarity_label',
    )
    add_para(
        cell_process,
        "读取后终端打印的标签分布为：Ambivalent Reply 2,040 条、Clear Reply 1,052 条、Clear Non-Reply 356 条；"
        "空问题和空回答均为 0。数据清洗只去掉首尾空白，没有删除任何样本。",
        indent=False,
    )
    add_para(
        cell_process,
        f"数据版本与日期：本次实验于 {meta['time']} 通过 datasets {meta.get('datasets', '5.x')} 读取 HuggingFace 上的 "
        f"QEvasion 与 QNLI；运行环境为 Python {meta.get('python', '3.13.0')}、scikit-learn {meta.get('sklearn', '1.x')}、"
        f"NumPy {meta.get('numpy', '2.x')}，完整环境记录见 outputs/metrics/run_meta.json。",
    )
    add_para(cell_process, "【数据分布与长度分析】", bold=True, size=12, indent=False, before=6)
    add_para(
        cell_process,
        "图1 显示 QEvasion 的类别明显不均衡，Ambivalent 占 59.2%，Clear Non-Reply 仅占 10.3%；"
        "QNLI 两类基本平衡。图2 显示 Ambivalent 的回答中位数最长，Clear Non-Reply 最短，"
        "说明回答长度既可能是详细回答，也可能是回避，只能作为辅助特征。图3 显示九类细粒度 evasion_label "
        "中 Explicit、Dodging、Implicit 占多数，而 Partial/half-answer、Clarification 等边界类别样本很少。"
        "图4 显示训练集样本主要来自 Trump、Obama 与 George W. Bush，Biden 较少，总统来源极不均衡；训练集共 175 个采访标题，"
        "本文按采访标题分组切出 15% 作为 dev（3,228/220 条，148/27 个采访组），以避免同一采访跨集合泄漏。",
    )
    add_para(cell_process, "【模型训练与结果】", bold=True, size=12, indent=False, before=6)
    add_para(
        cell_process,
        "TF-IDF 基线在 dev 上比较了 unigram 与 unigram+bigram、C={0.25,1,4}，最终选择 C=0.25、unigram，"
        "dev Macro-F1 为 0.434；MiniLM 基线使用 384 维句向量，拼接 [a,b,|a-b|,a*b] 形成 1,536 维特征，"
        "dev 上选择 C=4，dev Macro-F1 为 0.516。两条基线的逻辑回归均使用 class_weight='balanced'，"
        "TF-IDF 的 max_iter=3000、MiniLM 的 max_iter=5000；表2 中学习率/训练轮数填“—”是因为逻辑回归采用 "
        "lbfgs 求解，不涉及学习率和 epoch。所有模型使用相同的训练/测试划分、标签顺序和预测文件格式。",
    )
    add_para(
        cell_process,
        "在 CPU 环境下，TF-IDF 的 6 组超参数搜索和最终训练约 40 秒；MiniLM 编码 QEvasion 训练集和测试集"
        "约 45 秒；完整基线脚本约 80 秒。训练过程中没有出现数值不稳定或内存不足。",
    )
    add_para(
        cell_process,
        f"关键训练日志摘录（outputs/logs/baselines.log）：TF-IDF best: C={qev['best_tfidf']['C']}, "
        f"ngram={tuple(qev['best_tfidf']['ngram_range'])}, dev macro-F1={qev['best_tfidf']['dev_macro_f1']:.4f}；"
        f"ST+LR best: C={qev['best_st_lr']['C']}, dev macro-F1={qev['best_st_lr']['dev_macro_f1']:.4f}；"
        f"best model: qevasion_tfidf_lr (macro-F1={qev['results'][1]['macro_f1']:.4f})。",
    )
    add_para(cell_process, "【复现验证】", bold=True, size=12, indent=False, before=6)
    add_para(
        cell_process,
        "完整流程可用 `python scripts/run_all.py` 从头运行。本文在相同环境下重新运行了一次完整流程，"
        "表3、表4、表7 和数据效率实验的所有指标与第一次完全一致；指标、脱敏逐样本预测和图表分别写入 "
        "outputs/metrics、outputs/predictions_public 和 outputs/figures，含原文的完整预测保存在本地 "
        "outputs/predictions/（不提交仓库）。",
        indent=False,
    )

    # ---------- 数据处理分析 ----------
    add_para(cell_analysis, "【总体结果分析】", bold=True, size=12, indent=False, before=6)
    add_para(
        cell_analysis,
        f"从表3 可以看到一个非常典型的现象：多数类基线的 Accuracy 为 66.9%，高于 TF-IDF 的 55.5% 和 "
        f"MiniLM 的 51.3%，但它的 Macro-F1 只有 0.267，远低于后两者的 0.434 和 0.424。原因是测试集中 "
        f"Ambivalent Reply 占 66.9%，模型只要全部预测这一类别就能获得高准确率，但 Clear Reply 和 "
        f"Clear Non-Reply 的 F1 都为 0。这个对比说明为什么本任务必须以 Macro-F1 为主指标。",
    )
    add_para(
        cell_analysis,
        f"哪个类别最难？从表4 看，Clear Reply 的 F1 只有 0.253，Recall 只有 0.241，是最难的类别；"
        f"Ambivalent Reply 的 F1 为 0.707，是相对最容易的；Clear Non-Reply 的 F1 为 0.343，"
        f"召回率不低但精确率只有 0.255，说明模型倾向于把边界样本判成“不回答”。混淆矩阵进一步显示，"
        f"Clear Reply 大量流向 Ambivalent Reply，因为两者都可能是“相关且提供部分信息”的回答；"
        f"Clear Non-Reply 只有 23 个测试样本，任何一点偏差都会造成精确率剧烈波动。",
    )
    add_para(
        cell_analysis,
        "TF-IDF 基线可能依赖哪些表面词汇或回答长度特征？从错误样本看，模型会抓住“Yes”“I said”"
        "“I believe”等开头词，以及“I'm not going to”“hypothetical”等拒答短语；但长回答中同时出现多个线索时，"
        "词袋模型无法建模转折和篇章结构，容易把“先肯定后转移”判成明确回答。回答长度也是重要特征："
        "Clear Non-Reply 的中位长度明显更短，但 Ambivalent Reply 中也有大量短回答，因此长度只能作为辅助证据。",
    )
    add_para(
        cell_analysis,
        f"预训练模型相对传统基线是否提升？在本实验中，MiniLM + LR 的 Macro-F1 为 0.424，略低于 TF-IDF 的 0.434。"
        f"这不是“预训练没用”，而是因为 MiniLM 的最大输入长度只有 256 token，而 QEvasion 回答平均 1,663 个字符、"
        f"95 分位超过 5,000 个字符，大量回答被截断；TF-IDF 使用全文，反而保留了更多拒答/回避线索。"
        f"从类别级看，MiniLM 把 Clear Reply 的 F1 从 0.253 提升到 {st['per_class']['Clear Reply']['f1']:.3f}，"
        f"但 Ambivalent Reply 从 0.707 降到 {st['per_class']['Ambivalent Reply']['f1']:.3f}，"
        f"Clear Non-Reply 从 0.343 降到 {st['per_class']['Clear Non-Reply']['f1']:.3f}；"
        f"这说明预训练表示并非全面更好，而是把决策重心从多数类转向了明确回答。",
    )
    add_para(
        cell_analysis,
        "模型是否在特定 president、采访主题或长回答上表现明显不同？由于官方测试集的 president 和 title "
        "字段为空，本文无法在测试集上做可靠的分组比较；训练集内部不同总统的样本量和标签分布差异很大，"
        "这提示我们：如果未来要做公平性分析，必须保留来源元数据，并按总统/采访分组划分，"
        "否则很容易把“记住某位总统的风格”误当成“学会了回避检测”。",
    )
    add_para(cell_analysis, "【错误类型与改进方向】", bold=True, size=12, indent=False, before=6)
    add_para(
        cell_analysis,
        "五类典型错误可以归纳为：长而空泛、矛盾回答、隐式拒答、明确拒答被误读、短回答/标签边界。"
        "前两类是 Ambivalent Reply 的内部难点，第三、四类涉及“拒答”的语用表达，第五类反映标签本身的边界模糊。"
        "可能的改进方向包括：（1）把回答分块编码后再聚合，缓解 256 token 截断；（2）引入问题—回答的词级对齐，"
        "显式建模“回答是否覆盖了问题的关键命题”；（3）利用 evasion_label 做多任务学习或层级分类；"
        "（4）对少数类做重采样、阈值校准或代价敏感学习；（5）在标注层面细化“部分回答/隐式回答”的边界指南。",
    )

    # ---------- 跨场景迁移 ----------
    add_para(cell_transfer, "【迁移结果分析】", bold=True, size=12, indent=False, before=6)
    add_para(
        cell_transfer,
        "迁移数据选择 QNLI。QNLI 的输入是 question + sentence，标签是 entailment/not_entailment；"
        "它与 QEvasion 的共同点是都需要判断“第二段文本是否提供了第一段所需的信息”，"
        "不同点是 QNLI 判断逻辑蕴含，QEvasion 判断语用层面的回答清晰度。QNLI 没有 Ambivalent 类别，"
        "因此直接迁移时把源模型的 Ambivalent Reply 与 Clear Non-Reply 合并为 not_entailment，"
        "Clear Reply 映射为 entailment；适配后训练则保留同一特征，换成二分类输出头在 QNLI 训练集上重训。",
    )
    add_para(
        cell_transfer,
        f"以 TF-IDF 为例，直接迁移的 Macro-F1 为 0.442，适配后训练为 0.617，提升约 17.5 个百分点；"
        f"MiniLM 从 0.567 提升到 0.752。直接迁移时，源模型的 Ambivalent 先验很强，预测大量落到 not_entailment，"
        f"导致 entailment 的召回率很低；适配后训练重新估计了目标类的先验和决策边界，两个类别的 F1 变得接近。"
        f"这说明统一接口、特征提取、评估脚本和预测格式确实可以复用，但标签映射、类别先验和决策阈值必须针对"
        f"目标场景修改；“直接迁移”更适合作为诊断工具，而不是最终方案。",
    )
    add_para(
        cell_transfer,
        "从迁移结果还能看到一个重要边界：源任务的最优模型不一定在目标任务上最优。TF-IDF 在 QEvasion 上略好于 "
        "MiniLM，但在 QNLI 这种短文本、语义匹配任务上，MiniLM 适配后达到 0.752，明显高于 TF-IDF 的 0.617。"
        "具体排序取决于文本长度、标签语义和训练数据规模，因此跨场景迁移不能只看源任务分数，必须在目标场景上"
        "重新做模型选择和误差分析。",
    )

    # ---------- 实验结论 ----------
    add_para(cell_conclusion, "【实验结论】", bold=True, size=12, indent=False, before=4)
    add_para(
        cell_conclusion,
        "本次实验围绕“回答清晰度检测”构建了一个完整的文本对分类流程：从 QEvasion 数据读取、标签映射、"
        "分组划分、EDA，到多数类、TF-IDF 和预训练句向量三个层次的基线，再到 QNLI 的跨场景迁移。"
        "实验最重要的发现是：问答回避检测与普通情感分类不同，它不是简单的关键词极性判断，而是需要判断"
        "“回答是否覆盖了问题的信息需求”，涉及语用、篇章和世界知识。三类标签高度不均衡，Ambivalent Reply "
        "占近六成，导致准确率虚高；只有用 Macro-F1 和类别级指标，才能看到模型对 Clear Reply 和 "
        "Clear Non-Reply 的真实能力。",
    )
    add_para(
        cell_conclusion,
        "传统基线与预训练基线的差异也有启发性。TF-IDF 使用全文，能抓住拒答短语和词汇重叠，Macro-F1 达到 0.434；"
        "MiniLM 冻结句向量受 256 token 截断影响，只有 0.424。虽然 MiniLM 在 Clear Reply 上更高，"
        "但在 Ambivalent 和 Clear Non-Reply 上更低，说明“预训练”并不自动等于“全面更好”，输入长度、"
        "池化方式和任务适配都会影响结果。最典型的错误是长而空泛的回答、先肯定后转折的矛盾回答、"
        "以及用话题转移实现的隐式拒答；这些错误很难靠词袋特征修复，需要分块编码、问题—回答对齐或层级多任务学习。",
    )
    add_para(
        cell_conclusion,
        "迁移实验验证了统一接口的可复用性：同一套 text_a/text_b/label 字段、同一套评估脚本和预测格式可以直接"
        "用于 QNLI；但标签空间、类别先验和决策边界必须重新适配，直接迁移与适配后训练之间有明显差距。"
        "工程上遇到的主要困难是 HuggingFace 直连不稳定、CPU 环境下长文本编码较慢，以及官方测试集缺少来源元数据；"
        "对应的解决办法是使用镜像、缓存句向量、按 group 划分 dev，并把数据局限写进报告。"
        "这些经验为后续大作业的“数据效率”扩展和课堂展示的论文精读提供了基础。",
    )

    OUT.parent.mkdir(exist_ok=True)
    doc.save(str(OUT))
    print(f"saved {OUT}")


if __name__ == "__main__":
    main()
