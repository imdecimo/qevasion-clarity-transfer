# QEvasion: 对话问答回避检测与跨场景迁移分析

GitHub: <https://github.com/imdecimo/qevasion-clarity-transfer>

自然语言处理课程实验 / 期末大作业 / 课堂展示的完整代码与结果。

## 任务

1. **主任务**：给定政治访谈中的子问题 `question` 和完整回答 `interview_answer`，预测回答清晰度
   - `Clear Reply`（明确回答）
   - `Ambivalent Reply`（模糊/矛盾回答）
   - `Clear Non-Reply`（明确不回答）
2. **跨场景迁移**：把同一套 `text_a / text_b / label` 接口迁移到 QNLI（问题 + 句子是否包含答案），
   比较“直接迁移”和“适配后重训”。
3. **扩展实验**：在 QNLI 上比较 10% / 30% / 100% 标注数据的效率。

## 数据

- QEvasion: <https://huggingface.co/datasets/ailsntua/QEvasion>（train 3,448 / test 308）
- QNLI: GLUE 子集（train 104,743 / validation 5,463，validation 当测试集）

## 快速开始

```bash
# 1. 创建环境（Python 3.13）
uv venv --python 3.13 .venv
source .venv/Scripts/activate

# 2. 安装依赖（CUDA 版 torch 按显卡选择）
uv pip install torch torchvision torchaudio --index-url https://download.pytorch.org/whl/cu128
uv pip install -r requirements.txt

# 3. 国内网络建议使用镜像和代理
export HF_ENDPOINT=https://hf-mirror.com
export HTTP_PROXY=http://127.0.0.1:7897
export HTTPS_PROXY=http://127.0.0.1:7897

# 4. 一键运行
python scripts/run_all.py
```

单独运行：

```bash
python scripts/download_data.py
python scripts/run_eda.py
python scripts/run_baselines.py
python scripts/run_transfer.py
python scripts/run_efficiency.py
```

## 目录

```
src/                数据、特征、模型、评估（超参数与随机种子见 src/baselines.py、src/utils.py）
scripts/            可执行入口
data/               原始数据与缓存（不提交）
outputs/
  metrics/          指标 JSON / CSV
  predictions_public/  脱敏逐样本预测（sample_id、gold、pred、类别概率）
  figures/          图表
report/             实验报告、大作业、课堂展示
```

## 复现说明

- 随机种子：42（数据效率实验另用 42/43/44）
- QEvasion 使用官方 train/test；调参时从 train 按 `group`（title，缺失时用 president）分组切 15% dev
- QNLI 使用官方 train/validation；validation 当测试集（GLUE test 无标签）
- 主指标 Macro-F1，同时报告 Accuracy、类别级 P/R/F1 和混淆矩阵
- 指标、预测、图表均由脚本生成，报告中的数字直接读取 `outputs/metrics/`
- 含原文的完整预测写入本地 `outputs/predictions/`（不提交仓库）；仓库只提交 `outputs/predictions_public/` 中的脱敏预测

## 结果

### QEvasion 测试集（n=308）

| 模型 | Accuracy | Macro-F1 |
|---|---|---|
| 多数类 | 0.669 | 0.267 |
| TF-IDF + LR | 0.555 | 0.434 |
| MiniLM + LR | 0.513 | 0.424 |

### QNLI 迁移（n=5,463）

| 设置 | Macro-F1 |
|---|---|
| 直接迁移（TF-IDF） | 0.442 |
| 适配后训练（TF-IDF） | 0.617 |
| 直接迁移（MiniLM） | 0.567 |
| 适配后训练（MiniLM） | 0.752 |

### 数据效率（Macro-F1）

| 模型 | 10% | 30% | 100% |
|---|---|---|---|
| TF-IDF | 0.587 | 0.599 | 0.617 |
| MiniLM | 0.724 | 0.741 | 0.752 |

## 交付物

- `report/实验报告_对话问答回避检测与跨场景迁移分析.docx`
- `report/期末大作业_回答清晰度检测的跨场景迁移与数据效率.docx`
- `report/课堂展示_QEvasion论文介绍.pptx`（备注含逐字稿）
- `report/课堂展示_逐字稿.docx`
- `report/课堂展示_讲稿.md`
- `学习指南.md`

## 环境说明

实验在 CPU 环境下完成（torch 2.15 CPU 版），未使用 GPU 或 LLM API。首次运行需要下载
QEvasion、QNLI 和 `sentence-transformers/all-MiniLM-L6-v2`；国内网络建议设置
`HF_ENDPOINT=https://hf-mirror.com`，缓存完成后可设置 `HF_HUB_OFFLINE=1` 避免联网卡住。
