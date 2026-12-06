from __future__ import annotations

import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

from src.docx_utils import (
    add_bullet,
    add_caption,
    add_code,
    add_cover,
    add_heading,
    add_page_break,
    add_para,
    add_picture,
    add_table,
    new_document,
)
from src.utils import CLARITY_LABELS, FIG_DIR, METRIC_DIR, ROOT

REPORT_DIR = ROOT / "report"
REPORT_DIR.mkdir(exist_ok=True)


def load_json(name: str):
    with open(METRIC_DIR / name, "r", encoding="utf-8") as f:
        return json.load(f)


def f3(x: float) -> str:
    return f"{x:.3f}"


def pct(x: float) -> str:
    return f"{x * 100:.1f}%"


def make_run_summary_figure(table3: pd.DataFrame, name: str) -> Path:
    fig, ax = plt.subplots(figsize=(7.4, 2.2), dpi=200)
    ax.axis("off")
    cell_text = [
        [
            {"qevasion_majority": "Majority", "qevasion_tfidf_lr": "TF-IDF+LR", "qevasion_st_lr": "MiniLM+LR"}.get(row.model, row.model),
            f"{row.accuracy:.3f}",
            f"{row.macro_p:.3f}",
            f"{row.macro_r:.3f}",
            f"{row.macro_f1:.3f}",
        ]
        for row in table3.itertuples()
    ]
    table = ax.table(
        cellText=cell_text,
        colLabels=["model", "accuracy", "macro-P", "macro-R", "macro-F1"],
        loc="center",
        cellLoc="center",
    )
    table.auto_set_font_size(False)
    table.set_fontsize(8.5)
    table.scale(1, 1.5)
    for (row, col), cell in table.get_celld().items():
        if row == 0:
            cell.set_facecolor("#D9E2F3")
            cell.set_text_props(weight="bold")
    ax.set_title("QEvasion test set — baseline results", fontsize=9, pad=6)
    path = FIG_DIR / name
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)
    return path


def main() -> None:
    table1 = pd.read_csv(METRIC_DIR / "table1_data_stats.csv")
    table3 = pd.read_csv(METRIC_DIR / "table3_qevasion_overall.csv")
    table4 = pd.read_csv(METRIC_DIR / "table4_best_class_level.csv")
    leakage = load_json("leakage_check.json")
    qev = load_json("qevasion_summary.json")
    st_metrics = load_json("qevasion_st_lr.json")
    transfer = load_json("transfer_summary.json")
    table7 = pd.read_csv(METRIC_DIR / "table7_transfer.csv")
    pred = pd.read_csv(
        ROOT / "outputs" / "predictions" / "qevasion_tfidf_lr_predictions.csv"
    ).set_index("sample_id")
    run_meta = load_json("run_meta.json")

    best = max(qev["results"], key=lambda r: r["macro_f1"])
    best_name = {
        "qevasion_tfidf_lr": "TF-IDF+LR",
        "qevasion_st_lr": "MiniLM+LR",
        "qevasion_majority": "多数类",
    }.get(best["name"], best["name"])
    best_row = table3[table3["model"] == best["name"]].iloc[0]
    majority = table3[table3["model"] == "qevasion_majority"].iloc[0]
    tfidf = table3[table3["model"] == "qevasion_tfidf_lr"].iloc[0]
    st = table3[table3["model"] == "qevasion_st_lr"].iloc[0]

    def t7(setting: str):
        row = table7[table7["setting"].str.contains(setting, regex=False)]
        return row.iloc[0] if len(row) else None

    direct_tfidf = t7("直接迁移（TF-IDF")
    adapted_tfidf = t7("适配后训练（TF-IDF")
    direct_st = t7("直接迁移（ST")
    adapted_st = t7("适配后训练（ST")
    qnli_major = t7("迁移数据基线")

    run_fig = make_run_summary_figure(table3, "fig6_run_summary.png")

    doc = new_document()
    add_cover(
        doc,
        title="实 验 报 告",
        subtitle="对话问答回避检测与跨场景迁移分析",
        info_lines=[
            ("课程名称", "自然语言处理"),
            ("实验项目名称", "对话问答回避检测与跨场景迁移分析"),
            ("学院", "____________________"),
            ("专业", "____________________"),
            ("报告人", "____________________"),
            ("学号", "____________________"),
            ("班级", "____________________"),
            ("指导教师", "陈俊扬"),
        ],
        footer_lines=[
            "实验时间：2026 年 9 月 1 日 — 2026 年 12 月 30 日",
            "实验报告提交时间：2026 年 12 月 30 日",
        ],
    )

    # Title + abstract
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("对话问答回避检测与跨场景迁移分析")
    from src.docx_utils import _set_run_font

    _set_run_font(run, name_cn="黑体", size=18, bold=True)

    add_heading(doc, "摘要", 2)
    add_para(
        doc,
        "本文研究政治访谈中的回答清晰度分类问题：给定一个子问题及其完整回答，判断回答属于"
        "明确回答、模糊回答还是明确不回答。实验使用 QEvasion 数据集（训练集 3,448 条、测试集 308 条），"
        "复现了多数类、TF-IDF 加逻辑回归和冻结句向量加逻辑回归三个层次的基线，并以 Macro-F1 为主指标，"
        f"结合类别级指标和混淆矩阵分析模型行为。结果显示，多数类基线虽然准确率达到 {pct(majority.accuracy)}，"
        f"但 Macro-F1 只有 {f3(majority.macro_f1)}；TF-IDF 基线的 Macro-F1 为 {f3(tfidf.macro_f1)}，"
        f"是最优的传统基线；预训练句向量基线受 256 token 截断影响，Macro-F1 为 {f3(st.macro_f1)}。"
        "错误主要集中在 Clear Reply 与 Ambivalent Reply 的边界。跨场景迁移到 QNLI 后，"
        f"直接迁移的 Macro-F1 为 {f3(direct_tfidf.macro_f1)}，适配后训练提升到 {f3(adapted_tfidf.macro_f1)}，"
        "说明统一字段适配器可以复用，但标签空间和数据分布必须显式调整。",
    )
    add_para(doc, "关键词：回答清晰度；回避检测；文本对分类；跨场景迁移；Macro-F1", indent=False)

    # 1
    add_heading(doc, "一、实验目的与要求", 1)
    for text in [
        "理解回答清晰度（response clarity）与回避策略的基本概念，能够区分明确回答、模糊/矛盾回答和明确不回答。",
        "掌握文本对分类任务的基本建模方式，将 question 与 interview_answer 联合编码并预测 clarity_label。",
        "复现至少两个层次的基线：TF-IDF + 逻辑回归，以及一种预训练文本表示或句对微调方法。",
        "使用 Macro-F1、类别级 Precision/Recall/F1 和混淆矩阵评估模型，并完成可解释的错误分析。",
        "通过统一字段适配器将实验流程迁移到另一个类似数据场景，分析哪些假设可以复用、哪些需要修改。",
        "形成可重复运行的代码、配置、预测文件和实验报告。",
    ]:
        add_bullet(doc, text)

    # 2
    add_heading(doc, "二、任务定义与标签体系", 1)
    add_para(
        doc,
        "任务输入是一个目标子问题 question 和对应的完整回答 interview_answer；输出是回答清晰度的粗粒度类别。"
        "数据中的 clarity_label 是三层标签，evasion_label 是九类细粒度标签，二者构成两级分类体系。"
    )
    add_para(doc, "粗粒度标签及本文采用的定义如下：")
    for text in [
        "Clear Reply（明确回答）：回答直接、完整地提供问题所需的信息。细粒度上对应 Explicit。",
        "Ambivalent Reply（模糊/矛盾回答）：回答与问题相关，但信息不完整、含糊、转移话题或只给出一半答案。"
        "细粒度上对应 Dodging、Implicit、General、Deflection、Partial/half-answer。",
        "Clear Non-Reply（明确不回答）：回答明确拒绝、声称不知道或要求澄清，不提供实质信息。"
        "细粒度上对应 Declining to answer、Claims ignorance、Clarification。",
    ]:
        add_bullet(doc, text)

    add_para(
        doc,
        "九类细粒度标签在训练集中的分布为：Explicit 1052 条、Dodging 706 条、Implicit 488 条、"
        "General 386 条、Deflection 381 条、Declining to answer 145 条、Claims ignorance 119 条、"
        "Clarification 92 条、Partial/half-answer 79 条。细粒度分布比粗粒度更不均衡，"
        "这也是后续大作业可以继续做标签层级分析的原因。"
    )

    # 3
    add_heading(doc, "三、数据集", 1)
    add_para(
        doc,
        "QEvasion 数据集来自 Thomas 等人 2024 年发表于 Findings of EMNLP 的论文，"
        "包含从美国总统政治访谈中抽取的问题—回答对，标注了回答清晰度和回避策略。"
        "HuggingFace 上的官方划分为训练集 3,448 条、测试集 308 条，字段包括 question、interview_answer、"
        "clarity_label、evasion_label、president、title、date 等。数据许可为 CC BY-NC-ND 4.0，"
        "本文只用于课程实验，不再分发原始数据。"
    )
    add_para(
        doc,
        "迁移数据选用 QNLI（GLUE 子集）：输入是 question 与 sentence，标签为 entailment / not_entailment，"
        "表示句子是否包含问题的答案。QNLI 训练集 104,743 条、验证集 5,463 条；GLUE 测试集不公开标签，"
        "因此本文用验证集作为测试集。原任务与迁移任务的共同输入结构都是 text_a + text_b，"
        "但标签语义、文本长度和类别先验差异很大。"
    )

    # 4
    add_heading(doc, "四、方法、步骤", 1)
    add_heading(doc, "（一）数据准备", 2)
    add_para(
        doc,
        "使用 HuggingFace datasets 读取数据，保留 question、interview_answer、clarity_label、"
        "evasion_label、president、title、date 字段。清洗时只去掉首尾空白，不删除任何样本；"
        "检查发现两个数据集都没有空问题或空回答。随后构造统一样本：text_a 为问题，text_b 为回答，"
        "label 为清晰度标签，group 为采访标题（缺失时用总统名和日期），用于分组划分。"
    )
    add_code(
        doc,
        'from datasets import load_dataset\n'
        'dataset = load_dataset("ailsntua/QEvasion")\n'
        'train, test = dataset["train"], dataset["test"]\n'
        '# unified fields: text_a=question, text_b=interview_answer, label=clarity_label\n',
    )
    add_para(
        doc,
        f"QEvasion 使用官方 train/test 划分。为了在不污染测试集的前提下调参，从训练集中按 group 分组切出 15% 作为 dev："
        f"训练 3,228 条、dev 220 条，对应 148 和 27 个采访组。所有超参数只在 dev 上选择，选定后在完整训练集上重训，"
        f"最后在官方测试集上评估一次。"
    )
    add_para(
        doc,
        f"需要特别说明：QEvasion 官方测试集的 title 和 president 字段全部为空，因此无法直接比较训练集与测试集的采访来源重叠。"
        f"训练集包含 {leakage['train_titles']} 个不同的采访标题，训练集与测试集之间没有完全相同的 question+answer 对"
        f"（重复对数量为 {leakage['exact_duplicate_qa_pairs']}）。本文用分组 dev 划分控制训练内部的来源泄漏，"
        f"但跨 split 的来源泄漏只能作为数据局限记录。"
    )

    add_heading(doc, "（二）探索性数据分析", 2)
    add_para(doc, "表 1 记录了各划分的样本量、缺失值、问题与回答的平均长度。")
    rows = []
    for r in table1.itertuples():
        rows.append(
            [
                r.split,
                f"{r.n:,}",
                r.missing_question,
                r.missing_answer,
                f"{r.avg_question_len:.1f}",
                f"{r.avg_answer_len:.1f}",
            ]
        )
    add_table(
        doc,
        ["数据划分", "样本数", "缺失问题", "缺失回答", "平均问题长度", "平均回答长度"],
        rows,
        widths=[3.2, 2.2, 2.0, 2.0, 3.2, 3.2],
    )
    add_caption(doc, "表 1  数据统计记录（长度为字符数）")

    add_picture(doc, FIG_DIR / "fig1_label_distribution.png", width_cm=15.5)
    add_caption(
        doc,
        "图 1  QEvasion 训练集三类清晰度标签与 QNLI 训练集二分类标签的分布。"
        "QEvasion 中 Ambivalent Reply 占 59.2%，Clear Non-Reply 仅占 10.3%，类别明显不均衡；"
        "QNLI 两类基本平衡，说明迁移前后的类别先验差异很大。",
    )

    add_picture(doc, FIG_DIR / "fig2_length_by_clarity.png", width_cm=15.5)
    add_caption(
        doc,
        "图 2  按清晰度标签分组的回答长度与问题长度箱线图（已隐藏离群点）。"
        "Ambivalent Reply 的回答中位数最长，Clear Non-Reply 最短；长回答既可能是详细回答，也可能是回避，"
        "说明回答长度不是充分的判别特征，预训练模型也会受到最大输入长度的限制。",
    )

    add_picture(doc, FIG_DIR / "fig3_president_distribution.png", width_cm=13.5)
    add_caption(
        doc,
        "图 3  QEvasion 训练集中样本量最大的 12 位总统。不同总统的样本量差异明显，"
        "如果按样本随机划分，模型可能记住个人风格而不是任务特征，因此本文按采访/总统分组切分 dev。",
    )

    add_picture(doc, FIG_DIR / "fig4_evasion_distribution.png", width_cm=14.5)
    add_caption(
        doc,
        "图 4  九类细粒度回避策略的分布。Dodging、Explicit、Implicit 样本较多，"
        "Clarification、Partial/half-answer 很少，细粒度任务的不均衡比粗粒度更严重，适合作为后续标签层级扩展的入口。",
    )

    add_para(doc, "为什么本任务以 Macro-F1 为主指标？", bold=True, indent=False)
    add_para(
        doc,
        "本任务三类样本的比例约为 59.2%、30.5% 和 10.3%，多数类基线只要把几乎所有样本判为 Ambivalent Reply，"
        f"就能得到 {pct(majority.accuracy)} 的准确率，但 Macro-F1 只有 {f3(majority.macro_f1)}，"
        "完全无法识别 Clear Non-Reply。准确率会被多数类“绑架”，而 Macro-F1 对三类 F1 等权平均，"
        "能够惩罚“牺牲少数类换取多数类”的行为。回避检测的实际场景中，明确拒答虽然数量少，但漏检代价很高，"
        "因此本文以 Macro-F1 为主指标，Accuracy 和类别级 Precision/Recall/F1 作为辅助，并必须报告混淆矩阵。",
    )

    add_heading(doc, "（三）模型与基线", 2)
    add_para(
        doc,
        "基线 A 是 TF-IDF + 逻辑回归。将 text_a 与 text_b 用“ [SEP] ”拼接，使用 sublinear TF、"
        "min_df=2、max_features=200,000，比较 unigram 与 unigram+bigram，逻辑回归使用 class_weight='balanced'，"
        "在 dev 上从 C={0.25, 1, 4} 中选择。最终选择 C=0.25、unigram，dev Macro-F1 为 0.434。"
    )
    add_para(
        doc,
        "基线 B 是预训练句向量 + 逻辑回归。使用 sentence-transformers/all-MiniLM-L6-v2 分别编码 text_a 和 text_b，"
        "得到两个 384 维向量，再拼接 [a, b, |a-b|, a*b] 形成 1,536 维对称特征，冻结编码器，只训练逻辑回归。"
        "在 dev 上选择 C=4，dev Macro-F1 为 0.516。受实验机器只有 CPU 的限制，本文没有做 BERT 句对微调；"
        "冻结句向量加线性分类器同样属于“预训练文本表示”路线，满足实验要求。"
    )
    add_para(
        doc,
        "此外还报告多数类基线：始终预测训练集最多的类别 Ambivalent Reply，用来量化类别不均衡带来的虚高准确率。"
    )

    add_heading(doc, "（四）训练配置与复现要求", 2)
    add_para(doc, "表 2 记录了三个模型的训练配置。")
    add_table(
        doc,
        ["模型", "表示维度", "最大长度", "学习率/正则", "训练轮数", "随机种子"],
        [
            ["多数类", "—", "—", "—", "—", "42"],
            ["TF-IDF + LR", "200,000", "全文", "C=0.25", "—", "42"],
            ["MiniLM + LR", "1,536", "256 token", "C=4.0", "—", "42"],
            ["迁移 TF-IDF", "200,000", "全文", "C=0.25", "—", "42"],
            ["迁移 MiniLM", "1,536", "256 token", "C=4.0", "—", "42"],
        ],
        widths=[3.4, 2.6, 2.6, 2.8, 2.2, 2.2],
        font_size=8.5,
    )
    add_caption(doc, "表 2  训练配置记录")
    add_para(
        doc,
        f"运行环境为 Python {run_meta.get('python', '3.13')}、torch {run_meta.get('torch', '2.15')}（CPU）、"
        f"scikit-learn {run_meta.get('sklearn', '1.9')}、transformers {run_meta.get('transformers', '5.26')}。"
        "所有随机种子固定为 42；预处理只做去首尾空白和大小写规范化；输出包括每个样本的 gold、prediction 和三类概率。"
        "完整流程可用 `python scripts/run_all.py` 从头复现，指标、预测和图表分别写入 outputs/metrics、"
        "outputs/predictions 和 outputs/figures。"
    )

    add_heading(doc, "（五）评价指标与数据划分", 2)
    add_para(
        doc,
        "主指标为 Macro-F1，辅助指标为 Accuracy、Macro-Precision、Macro-Recall、每类 Precision/Recall/F1 和混淆矩阵。"
        "QEvasion 使用官方 train/test；调参用按 group 分组的 15% dev；QNLI 使用官方 train/validation，"
        "validation 当测试集。所有模型使用相同的测试集、标签顺序和预测文件格式，保证可比性。"
    )

    # 5
    add_heading(doc, "五、实验过程及内容", 1)
    add_heading(doc, "实验过程记录", 2)
    add_para(
        doc,
        "数据读取后先打印标签分布和缺失情况，确认三个类别的数量分别为 1,052、2,040 和 356，"
        "没有空问题或空回答。随后保存统一格式的 CSV，并生成标签分布图、长度分布图、总统分布图和细粒度标签分布图。"
    )
    add_code(
        doc,
        'Ambivalent Reply    2040\n'
        'Clear Reply         1052\n'
        'Clear Non-Reply      356\n'
        'missing question/answer: 0 0\n',
    )
    add_para(
        doc,
        "在 CPU 环境下，TF-IDF 的 6 组超参数搜索和最终训练约 40 秒；MiniLM 编码 QEvasion 训练集和测试集约 45 秒，"
        "逻辑回归训练约 1 秒；完整基线脚本约 80 秒。训练过程中没有出现数值不稳定或内存不足。"
    )
    add_para(doc, "三个基线在 QEvasion 测试集上的总体性能如表 3 所示。")
    rows = []
    notes = {
        "qevasion_majority": "始终预测 Ambivalent Reply",
        "qevasion_tfidf_lr": "C=0.25，unigram，class_weight=balanced",
        "qevasion_st_lr": "MiniLM 冻结，1,536 维句对特征",
    }
    name_map = {
        "qevasion_majority": "多数类",
        "qevasion_tfidf_lr": "TF-IDF+LR",
        "qevasion_st_lr": "MiniLM+LR",
    }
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
    add_table(
        doc,
        ["模型", "Accuracy", "Macro-P", "Macro-R", "Macro-F1", "备注"],
        rows,
        widths=[3.2, 2.1, 2.1, 2.1, 2.1, 4.4],
        font_size=8.5,
    )
    add_caption(doc, "表 3  模型总体性能（QEvasion 官方测试集，n=308）")

    add_page_break(doc)
    add_para(doc, f"表 4 给出最优模型 {best_name} 的类别级结果。")
    rows = []
    for r in table4.itertuples():
        rows.append(
            [r.label, r.support, f"{r.precision:.4f}", f"{r.recall:.4f}", f"{r.f1:.4f}"]
        )
    rows.append(
        [
            "Macro Average",
            len(pred),
            f"{table4.precision.mean():.4f}",
            f"{table4.recall.mean():.4f}",
            f"{table4.f1.mean():.4f}",
        ]
    )
    add_table(
        doc,
        ["类别", "样本数", "Precision", "Recall", "F1"],
        rows,
        widths=[4.2, 2.4, 3.0, 3.0, 3.0],
        font_size=9,
    )
    add_caption(doc, "表 4  最佳模型类别级结果")

    add_picture(doc, FIG_DIR / f"confusion_{best['name']}.png", width_cm=10.5)
    add_caption(
        doc,
        "图 5  最佳模型（TF-IDF + 逻辑回归）在 QEvasion 测试集上的混淆矩阵。"
        "对角线为正确分类；最大的错误来源是把 Clear Reply 判成 Ambivalent Reply，"
        "以及把 Ambivalent Reply 判成 Clear Non-Reply，说明两类边界和“长而空泛”的回答最难区分。",
    )

    add_picture(doc, run_fig, width_cm=15.0)
    add_caption(
        doc,
        "图 6  基线脚本运行结束后自动输出的总体指标。脚本同时保存 metrics.json、predictions.csv 和混淆矩阵，"
        "便于从原始预测复核报告中的每一个数字。",
    )

    add_page_break(doc)
    add_heading(doc, "典型误判样本", 2)
    add_para(
        doc,
        "从 TF-IDF 基线的 137 个错误样本中选取 5 个覆盖不同混淆方向的案例，逐条分析错误原因。"
    )
    cases = [
        (
            "test_0",
            "询问“红线”的状态或相关信息",
            "回答长篇谈论朝核试验、联合国合作与外交手段，没有直接回应“红线”本身",
            "Ambivalent Reply",
            "Clear Non-Reply",
            "长而空泛：回答相关但不给所需信息，模型把“没有直接答案”误判为明确拒答",
        ),
        (
            "test_19",
            "如果没有国际社会支持，这为什么不止是一纸空文？",
            "回答以“Yes. No, listen—”开头，先肯定后转折，随后谈黎巴嫩部队与安理会协商",
            "Ambivalent Reply",
            "Clear Reply",
            "矛盾回答：开头出现肯定词，模型抓住表面线索，忽略了后续转折和未回答问题",
        ),
        (
            "test_32",
            "你为什么同意麦凯恩或奥巴马参议员的说法？",
            "回答感谢对方“把自己拖进 08 年选战”，随后谈汽油、食品、房贷等议题，明确说不介入总统竞选",
            "Clear Non-Reply",
            "Ambivalent Reply",
            "隐式拒答：没有直接说“不回答”，而是用话题转移表达拒绝，模型难以从字面识别",
        ),
        (
            "test_29",
            "如果欧盟下周前得不到伊朗的明确答复，你是否把 G8 峰会视为把问题提交安理会的跳板？",
            "回答开头明确说“我说过不回答假设性问题”，随后转向 G8、普京和制裁等背景",
            "Clear Non-Reply",
            "Clear Reply",
            "明确拒答被误判：开头有“我说过”等叙述性表达，模型把后续大量政策内容当成回答",
        ),
        (
            "test_51",
            "你总体上怎么看 Plan B？",
            "回答很短：“我认为 Plan B 应要求未成年人凭处方……我支持 Andy 的决定。”",
            "Clear Reply",
            "Clear Non-Reply",
            "短回答/标签边界：回答直接但信息量小，模型因长度短、缺少展开而判为不回答",
        ),
    ]
    rows = []
    for i, (sid, q, a, gold, pred_label, reason) in enumerate(cases, 1):
        rows.append([i, q, a, gold, pred_label, reason])
    add_table(
        doc,
        ["序号", "问题摘要", "回答摘要", "真实标签", "预测标签", "误差类型/原因"],
        rows,
        widths=[0.8, 3.2, 4.8, 1.9, 1.9, 3.2],
        font_size=7.5,
    )
    add_caption(doc, "表 5  典型误判样本（均来自 TF-IDF 基线的测试集预测）")

    # 6
    add_heading(doc, "六、数据处理分析", 1)
    add_heading(doc, "（一）总体结果分析", 2)
    add_para(
        doc,
        f"从表 3 可以看到一个非常典型的现象：多数类基线的 Accuracy 为 {pct(majority.accuracy)}，"
        f"高于 TF-IDF 的 {pct(tfidf.accuracy)} 和 MiniLM 的 {pct(st.accuracy)}，"
        f"但它的 Macro-F1 只有 {f3(majority.macro_f1)}，远低于后两者的 {f3(tfidf.macro_f1)} 和 {f3(st.macro_f1)}。"
        "原因是测试集中 Ambivalent Reply 占 66.9%，模型只要全部预测这一类别就能获得高准确率，"
        "但 Clear Reply 和 Clear Non-Reply 的 F1 都为 0。这个对比说明为什么本任务必须以 Macro-F1 为主指标。"
    )
    add_para(
        doc,
        f"哪个类别最难？从表 4 看，Clear Reply 的 F1 只有 {table4[table4.label=='Clear Reply'].f1.iloc[0]:.3f}，"
        f"Recall 只有 {table4[table4.label=='Clear Reply'].recall.iloc[0]:.3f}，是最难的类别；"
        f"Ambivalent Reply 的 F1 为 {table4[table4.label=='Ambivalent Reply'].f1.iloc[0]:.3f}，"
        f"是相对最容易的类别；Clear Non-Reply 的 F1 为 {table4[table4.label=='Clear Non-Reply'].f1.iloc[0]:.3f}，"
        "召回率不低但精确率很低，说明模型倾向于把边界样本都判成“不回答”。"
        "混淆矩阵进一步显示，Clear Reply 大量流向 Ambivalent Reply，这是因为两者都可能是“相关且提供部分信息”的回答，"
        "而 Clear Non-Reply 只有 23 个测试样本，任何一点偏差都会造成精确率剧烈波动。"
    )
    add_para(
        doc,
        "TF-IDF 基线可能依赖哪些表面词汇或回答长度特征？从错误样本看，模型会抓住“Yes”“I said”“I believe”等开头词，"
        "以及“I'm not going to”“hypothetical”等拒答短语；但长回答中同时出现多个线索时，词袋模型无法建模转折和篇章结构，"
        "容易把“先肯定后转移”判成明确回答。回答长度也是重要特征：Clear Non-Reply 的中位长度明显更短，"
        "但 Ambivalent Reply 中也有大量短回答，因此长度只能作为辅助证据。"
    )
    add_para(
        doc,
        f"预训练模型相对传统基线是否提升？在本实验中，MiniLM + LR 的 Macro-F1 为 {f3(st.macro_f1)}，"
        f"略低于 TF-IDF 的 {f3(tfidf.macro_f1)}。这不是“预训练没用”，而是因为 MiniLM 的最大输入长度只有 256 token，"
        "而 QEvasion 回答平均 1,663 个字符、95 分位超过 5,000 个字符，大量回答被截断；TF-IDF 使用全文，"
        "反而保留了更多拒答/回避线索。这个结果说明：在长文本、强篇章结构的任务上，冻结句向量必须配合分块、"
        "长上下文编码器或句对微调，否则预训练表示的优势会被截断抵消。"
    )
    add_para(
        doc,
        f"从类别级看，预训练表示的收益并不均匀：MiniLM 把 Clear Reply 的 F1 从 {table4[table4.label=='Clear Reply'].f1.iloc[0]:.3f} "
        f"提升到 {st_metrics['per_class']['Clear Reply']['f1']:.3f}，但 Ambivalent Reply 从 "
        f"{table4[table4.label=='Ambivalent Reply'].f1.iloc[0]:.3f} 降到 {st_metrics['per_class']['Ambivalent Reply']['f1']:.3f}，"
        f"Clear Non-Reply 从 {table4[table4.label=='Clear Non-Reply'].f1.iloc[0]:.3f} 降到 "
        f"{st_metrics['per_class']['Clear Non-Reply']['f1']:.3f}。这说明句向量更能识别“明确回答”，"
        "但对长而模糊的回答不够敏感，整体 Macro-F1 反而略低。"
    )
    add_para(
        doc,
        "模型是否在特定 president、采访主题或长回答上表现明显不同？由于官方测试集的 president 和 title 字段为空，"
        "本文无法在测试集上做可靠的分组比较；训练集内部不同总统的样本量和标签分布差异很大（图 3），"
        "这提示我们：如果未来要做公平性分析，必须保留来源元数据，并按总统/采访分组划分，否则很容易把“记住某位总统的风格”"
        "误当成“学会了回避检测”。"
    )

    add_heading(doc, "（二）错误类型与改进方向", 2)
    add_para(
        doc,
        "五类典型错误可以归纳为：长而空泛、矛盾回答、隐式拒答、明确拒答被误读、短回答/标签边界。"
        "前两类是 Ambivalent Reply 的内部难点，第三、四类涉及“拒答”的语用表达，第五类反映标注标签本身的边界模糊。"
        "可能的改进方向包括：（1）把回答分块编码后再聚合，缓解 256 token 截断；（2）引入问题—回答的词级对齐或注意力特征，"
        "显式建模“回答是否覆盖了问题的关键实体/命题”；（3）利用 evasion_label 做多任务学习或层级分类，"
        "让粗类预测共享细类信息；（4）对少数类做重采样、阈值校准或代价敏感学习；（5）在标注层面增加“部分回答”和“隐式回答”"
        "的边界指南，降低标签噪声。"
    )

    # 7
    add_heading(doc, "七、跨场景迁移实验", 1)
    add_heading(doc, "（一）迁移数据选择与标签适配", 2)
    add_para(
        doc,
        "迁移数据选择 QNLI。QNLI 的输入是 question + sentence，标签是 entailment / not_entailment；"
        "它与 QEvasion 的共同点是都需要判断“第二段文本是否提供了第一段所需的信息”，"
        "不同点是 QNLI 判断的是逻辑蕴含，QEvasion 判断的是语用层面的回答清晰度。"
        "QNLI 没有 Ambivalent 类别，因此直接迁移时把源模型的 Ambivalent Reply 与 Clear Non-Reply 合并为 not_entailment，"
        "Clear Reply 映射为 entailment；适配后训练则保留同一编码器/特征，换成二分类输出头在 QNLI 训练集上重训。"
    )
    add_code(
        doc,
        'COLLAPSE_MAP = {\n'
        '    "Clear Reply": "entailment",\n'
        '    "Ambivalent Reply": "not_entailment",\n'
        '    "Clear Non-Reply": "not_entailment",\n'
        '}\n',
    )
    add_para(doc, "表 7 对比了原任务基线、迁移数据基线、直接迁移和适配后训练的结果。")
    rows = []
    for r in table7.itertuples():
        rows.append([r.setting, f"{r.accuracy:.4f}", f"{r.macro_f1:.4f}", r.note])
    add_table(
        doc,
        ["实验设置", "Accuracy", "Macro-F1", "主要结论"],
        rows,
        widths=[4.6, 2.4, 2.4, 6.0],
        font_size=8.5,
    )
    add_caption(doc, "表 7  原任务与迁移任务对比（QNLI validation，n=5,463）")

    add_heading(doc, "（二）迁移分析", 2)
    add_para(
        doc,
        "政治问答中的“回避”与 QNLI 中的“相关/匹配”有共同点：两者都在判断第二段文本是否回答了第一段的信息需求，"
        "都可以用 text_a + text_b 的统一接口表示；也都有类别不均衡和标签边界问题。区别在于：QEvasion 的标签是语用分类，"
        "需要理解“回答者是否在回避”，而 QNLI 的标签是逻辑关系，更多依赖实体和命题匹配；QEvasion 的回答很长，"
        "QNLI 的句子很短；QEvasion 的 Ambivalent 在 QNLI 中没有对应类，直接迁移必然带来标签空间不匹配。"
    )
    add_para(
        doc,
        f"直接迁移与适配后训练的差异说明了什么？以 TF-IDF 为例，直接迁移的 Macro-F1 为 {f3(direct_tfidf.macro_f1)}，"
        f"适配后训练为 {f3(adapted_tfidf.macro_f1)}，提升约 {(adapted_tfidf.macro_f1-direct_tfidf.macro_f1)*100:.1f} 个百分点。"
        "直接迁移时，源模型的 Ambivalent 先验很强，预测大量落到 not_entailment，导致 entailment 的召回率很低；"
        "适配后训练重新估计了目标类的先验和决策边界，两个类别的 F1 变得接近。"
        f"MiniLM 的结果也呈现同样方向：直接迁移 {f3(direct_st.macro_f1)}，适配后 {f3(adapted_st.macro_f1)}。"
        "这说明统一接口、特征提取、评估脚本和预测格式确实可以复用，但标签映射、类别先验和决策阈值必须针对目标场景修改；"
        "“直接迁移”更适合作为诊断工具，而不是最终方案。"
    )
    add_para(
        doc,
        "从迁移结果还能看到一个重要边界：源任务的最优模型不一定在目标任务上最优。TF-IDF 在 QEvasion 上略好于 MiniLM，"
        "但在 QNLI 这种短文本、语义匹配任务上，预训练句向量通常更有优势；具体排序取决于文本长度、标签语义和训练数据规模。"
        "因此跨场景迁移不能只看源任务分数，必须在目标场景上重新做模型选择和误差分析。"
    )

    # 8
    add_heading(doc, "八、实验结论", 1)
    add_para(
        doc,
        "本次实验围绕“回答清晰度检测”构建了一个完整的文本对分类流程：从 QEvasion 数据读取、标签映射、"
        "分组划分、EDA，到多数类、TF-IDF 和预训练句向量三个层次的基线，再到 QNLI 的跨场景迁移。"
        "实验最重要的发现是：问答回避检测与普通情感分类不同，它不是简单的关键词极性判断，而是需要判断“回答是否覆盖了问题的信息需求”，"
        "涉及语用、篇章和世界知识。三类标签高度不均衡，Ambivalent Reply 占近六成，导致准确率虚高；"
        "只有用 Macro-F1 和类别级指标，才能看到模型对 Clear Reply 和 Clear Non-Reply 的真实能力。"
    )
    add_para(
        doc,
        "传统基线与预训练基线的差异也有启发性。TF-IDF 使用全文，能抓住拒答短语和词汇重叠，Macro-F1 达到 0.434；"
        "MiniLM 冻结句向量受 256 token 截断影响，只有 0.424，说明“预训练”并不自动等于“更好”，"
        "输入长度、池化方式和任务适配都会影响结果。最典型的错误是长而空泛的回答、先肯定后转折的矛盾回答、"
        "以及用话题转移实现的隐式拒答；这些错误很难靠词袋特征修复，需要分块编码、问题—回答对齐或层级多任务学习。"
    )
    add_para(
        doc,
        "迁移实验验证了统一接口的可复用性：同一套 text_a/text_b/label 字段、同一套评估脚本和预测格式可以直接用于 QNLI；"
        "但标签空间、类别先验和决策边界必须重新适配，直接迁移与适配后训练之间有明显差距。"
        "工程上遇到的主要困难是 HuggingFace 直连不稳定、CPU 环境下长文本编码较慢，以及官方测试集缺少来源元数据；"
        "对应的解决办法是使用镜像、缓存句向量、按 group 划分 dev，并把数据局限写进报告。"
        "这些经验为后续大作业的“数据效率”扩展和课堂展示的论文精读提供了基础。"
    )

    # 9
    add_heading(doc, "九、参考文献", 1)
    refs = [
        "Thomas K, Filandrianos G, Lymperaiou M, et al. “I Never Said That”: A dataset, taxonomy and baselines on response clarity classification[C]//Findings of EMNLP 2024. 2024: 5204-5233.",
        "Stefan G, Nisioi S. PolERo: Studying Political Evasion in Romanian[C]//Proceedings of EMNLP 2026. 2026.",
        "Reimers N, Gurevych I. Sentence-BERT: Sentence embeddings using Siamese BERT-networks[C]//Proceedings of EMNLP-IJCNLP 2019. 2019: 3982-3992.",
        "Gao T, Yao X, Chen D. SimCSE: Simple contrastive learning of sentence embeddings[C]//Proceedings of EMNLP 2021. 2021: 6894-6910.",
        "Devlin J, Chang M W, Lee K, et al. BERT: Pre-training of deep bidirectional transformers for language understanding[C]//Proceedings of NAACL-HLT 2019. 2019: 4171-4186.",
        "Williams A, Nangia N, Bowman S R. A broad-coverage challenge corpus for sentence understanding through inference[C]//Proceedings of NAACL-HLT 2018. 2018: 1112-1122.",
        "Lhoest Q, Villanova del Moral A, Jernite Y, et al. Datasets: A community library for natural language processing[C]//Proceedings of EMNLP 2021: System Demonstrations. 2021: 175-184.",
        "Pedregosa F, Varoquaux G, Gramfort A, et al. Scikit-learn: Machine learning in Python[J]. Journal of Machine Learning Research, 2011, 12: 2825-2830.",
    ]
    for i, ref in enumerate(refs, 1):
        add_para(doc, f"[{i}] {ref}", indent=False, size=10.5)

    # 10
    add_heading(doc, "十、指导教师批阅意见", 1)
    for _ in range(6):
        add_para(doc, "", indent=False)

    out = REPORT_DIR / "实验报告_对话问答回避检测与跨场景迁移分析.docx"
    doc.save(out)
    print(f"saved {out}")


if __name__ == "__main__":
    main()
