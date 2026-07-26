# 藏文双语数据集检查 Skill

`audit-tibetan-dataset` 是一个面向 CTRC 类中文、藏文及中藏双语评测数据集的 Codex Skill。

它采用“Python 全量确定性检查 + 少量语义抽查”的方式，快速检查数据集格式、内容完整性、难度分层、跨模型评分分歧和藏文翻译风险，并生成便于阅读的 HTML 报告与便于继续处理的 JSON 报告。

## 背景

多人协作制作数据集时，常见问题包括：

- 表头、列顺序和字段名称不统一；
- 中文与藏文没有按 `1,1,2,2,3,3...` 成对排列；
- 问题、参考答案、模型回答或 Judge 分数缺失；
- 翻译被截断，数字、选项、实体或否定关系发生变化；
- 低、中、高难度主要依靠人工判断，实测分数没有形成梯度；
- 同一道题在不同模型上的 Judge 分数差异过大；
- 大量题目只更换实体或数字，推理结构高度重复。

这个 Skill 将上述检查流程统一成可复用工具，适合在数据集制作中期、模型测试后和最终交付前分别运行。

## 主要功能

| 模式 | 检查内容 | 是否调用 LLM |
| --- | --- | --- |
| `format` | 表头、列顺序、字段类型、ID 连续性和中藏行配对 | 否 |
| `completeness` | 空值、模型字段组三列不完整、疑似截断、残留推理标签、重复片段和重复题 | 否 |
| `difficulty` | 低/中/高题量、预期比例、文本复杂度信号和疑似同质化题目 | 否 |
| `scoring` | Judge 实测难度梯度、绝对难度分级和同题跨模型评分分歧 | 否 |
| `translation` | 中藏顺序、数字/选项保留、汉字残留、异常长度，并提取语义抽查样本 | 自动检查不调用 |
| `all` | 一次执行上述全部自动检查 | 否 |

默认流程不会对每一行运行 LLM-as-Judge。只有在明确要求检查藏文翻译语义时，才建议对自动抽出的少量样本进行人工或模型复核。

## 支持的数据格式

输入文件支持：

- `.xlsx`
- `.csv`
- `.tsv`

完整评测模式支持两种 CTRC 表头：

- 当前版本：`4` 个基础字段 + `8 × 3` 个模型字段，共 `28` 列；
- 兼容版本：`4` 个基础字段 + `9 × 3` 个模型字段，共 `31` 列。

基础字段为：

```text
id
question
capability(难度)
reference（参考答案）
```

每个模型包含：

```text
<模型名>_answer
<模型名>_judge原因
<模型名>_score
```

仅翻译模式只要求 `id`、`question` 和 `reference` 或 `reference（参考答案）`，可选 `language` 列，不强制要求难度和模型结果列。

数据布局支持：

- 单语一行一题：`1,2,3...`
- 中藏双语两行一组：`1,1,2,2,3,3...`
- `auto` 自动识别

## 安装

### 安装为 Codex Skill

```bash
git clone https://github.com/osakashiho/audit-tibetan-dataset.git \
  ~/.codex/skills/audit-tibetan-dataset
```

重新打开 Codex 后，可以直接提出：

```text
使用 audit-tibetan-dataset 检查这个 XLSX 数据集，
重点看格式、完整性和难度分层，并生成 HTML 报告。
```

### 单独运行 Python 脚本

脚本依赖 Python 3 和 `openpyxl`：

```bash
python3 -m pip install openpyxl
```

查看全部参数：

```bash
python3 scripts/audit_dataset.py --help
```

## 快速开始

### 1. 综合检查

```bash
python3 scripts/audit_dataset.py dataset.xlsx \
  --mode all \
  --schema-mode auto \
  --layout-mode auto \
  --output-dir audit-report
```

### 2. 只检查翻译稿

适用于只有 `id/question/reference/language` 等基础列的中藏翻译文件：

```bash
python3 scripts/audit_dataset.py translation.xlsx \
  --mode all \
  --schema-mode translation \
  --layout-mode bilingual \
  --output-dir audit-report
```

### 3. 检查完整 28/31 列评测表

```bash
python3 scripts/audit_dataset.py evaluation.xlsx \
  --mode all \
  --schema-mode full \
  --layout-mode single \
  --output-dir audit-report
```

如果某个模型尚未运行、整组三列允许为空：

```bash
python3 scripts/audit_dataset.py evaluation.xlsx \
  --mode all \
  --schema-mode full \
  --allow-empty-models \
  --output-dir audit-report
```

`--allow-empty-models` 只允许完全未运行的模型字段组为空；某个已运行模型只有零星 answer/judge/score 缺失时，仍会报告错误。

### 4. 检查难度题量

```bash
python3 scripts/audit_dataset.py dataset.xlsx \
  --mode difficulty \
  --expected-counts '低=50,中=100,高=200' \
  --output-dir audit-report
```

预期比例由项目自行指定，不会把 `50/100/200` 强加给其他类别。

### 5. 检查 Judge 分数趋势

```bash
python3 scripts/audit_dataset.py evaluation.xlsx \
  --mode scoring \
  --score-row auto \
  --min-score-models 3 \
  --score-disagreement-std 1.5 \
  --score-disagreement-range 3.0 \
  --min-difficulty-score-gap 0.30 \
  --output-dir audit-report
```

默认实测难度口径：

- 均分 `≥ 4.0`：实测低难度；
- `3.0 ≤ 均分 < 4.0`：实测中难度；
- 均分 `< 3.0`：实测高难度；
- 低—中、中—高的均分差建议均不小于 `0.30`。

这些阈值用于筛选和校准，不是对题目难度的心理测量证明。

### 6. 提取藏文翻译抽查样本

```bash
python3 scripts/audit_dataset.py bilingual.xlsx \
  --mode translation \
  --sample-size 12 \
  --seed 20260714 \
  --output-dir audit-report
```

自动检查会生成分层抽样文件。语义复核结果可以保存为：

```json
{
  "reviews": [
    {
      "id": "1",
      "question_verdict": "通过",
      "reference_verdict": "疑似问题",
      "notes": "参考答案遗漏了一个关键限定条件。"
    }
  ]
}
```

再通过 `--review-file` 合并进最终报告：

```bash
python3 scripts/audit_dataset.py bilingual.xlsx \
  --mode translation \
  --review-file translation-review.json \
  --output-dir audit-report
```

## 常用参数

| 参数 | 作用 |
| --- | --- |
| `--mode` | 选择 `format/completeness/difficulty/scoring/translation/all` |
| `--schema-mode` | `auto` 自动识别、`full` 严格评测表、`translation` 翻译基础表 |
| `--layout-mode` | `auto`、`bilingual` 中藏双行、`single` 单语 |
| `--sheet` | 指定 Excel 工作表 |
| `--output-dir` | 指定报告目录 |
| `--expected-counts` | 指定低中高预期题量 |
| `--allow-empty-models` | 允许完全未运行的模型字段组为空 |
| `--score-row` | 双语表选择中文行或藏文行进行评分诊断 |
| `--sample-size` | 翻译语义抽样数量，默认 12 |
| `--seed` | 固定抽样结果 |
| `--review-file` | 合并人工或模型语义复核结果 |

## 输出结果

每次检查至少生成：

- `*_检查报告_<mode>.html`：面向成员和项目会议阅读；
- `*_检查报告_<mode>.json`：用于脚本处理、统计和继续修复。

翻译模式还可能生成抽查样本 JSON。

HTML 报告先给出“符合当前口径”和“不符合或需要复核”的结论，再按问题类别折叠具体案例。每条问题会尽量定位到工作表、Excel 行号、ID 和字段。

问题等级：

- **错误**：确定性的结构或数据完整性问题；
- **警告**：疑似截断、同质化、弱难度区分或评分分歧，需要复核；
- **提示**：不阻塞交付，但建议人工确认。

## 能力边界

- 自动检查可以确认格式、空值、ID 配对、数字/选项保留和评分统计，但不能单独证明藏文翻译语义正确。
- 文本长度、约束词数量和参考答案深度只是难度筛选信号，不等同于真实难度。
- 跨模型评分分歧可能来自题目歧义、参考答案问题、模型能力差异或 Judge 不稳定，不能据此自动删除题目。
- `--allow-empty-models` 不会掩盖已运行模型的零星缺失。
- 工具只读源数据集，只生成报告，不会自动修改原始 XLSX、CSV 或 TSV。

## 仓库结构

```text
audit-tibetan-dataset/
├── README.md
├── SKILL.md
├── agents/
│   └── openai.yaml
├── scripts/
│   └── audit_dataset.py
└── references/
    └── review-rubric.md
```

## License

仓库当前未声明开源许可证。公开可见不等于自动授予复制、修改和再分发权；如需对外开放复用，请后续补充合适的许可证。
