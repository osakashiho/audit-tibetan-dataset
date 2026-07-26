---
name: audit-tibetan-dataset
description: Audit Chinese-Tibetan evaluation datasets in XLSX, CSV, or TSV format. Use when checking the supported 28-column or 31-column CTRC schema, Chinese-then-Tibetan row pairs, missing or truncated content, labeled and Judge-observed difficulty differentiation, cross-model score disagreement on the same question, or sampled Tibetan translation quality. Produce human-readable HTML and machine-readable JSON reports without modifying the source dataset.
---

# Audit Tibetan Dataset

Audit bilingual evaluation datasets with a Python-first fast path and a small, separate semantic review step.

## Fast Path

Use this specialized workflow for read-only dataset audits. Do not load a generic spreadsheet authoring workflow unless the user asks to edit or create an XLSX file.

1. Run `scripts/audit_dataset.py` once over the full file. This Python pass checks every row and does not call an LLM.
2. Read only the generated summary and grouped issues from JSON. Do not load the complete workbook into model context.
3. Treat deterministic findings such as missing headers, broken id pairs, blanks, invalid scores, mismatched numbers, and missing options as final programmatic results. Treat score disagreement and weak difficulty separation as review candidates, not proven question errors.
4. Use LLM review only when the user requests semantic difficulty or Tibetan translation checking. Review at most 12 extracted pairs by default, prioritizing programmatically flagged rows and then sampling across low/medium/high difficulty.
5. Never run LLM-as-judge over every row unless the user explicitly requests a full semantic audit and accepts the added time and cost.

## Execution Guardrails

Keep every audit bounded and observable.

1. The first deterministic scan is the delivery milestone. As soon as it finishes, report its duration, summary counts, and report path before doing any optional investigation.
2. Allow at most 3 tool stages by default: scan, grouped-summary read, and optional sampled semantic review. Do not silently expand the audit into an open-ended investigation.
3. Give a progress update at least every 20 seconds while work is active. If no process is running, do not appear busy: summarize the current result immediately.
4. Apply a 30-second timeout to the deterministic scan when the execution tool supports it. On timeout or non-zero exit, retry once only. After the second failure, stop and report the blocker plus the last error.
5. Never retry unchanged input more than once. Make a concrete adjustment before a retry.
6. Limit semantic review to 12 pairs and one pass. A larger review requires explicit user confirmation.
7. Treat new heuristics discovered after the first report as a separate improvement step. Do not delay delivery of the completed first report while refining the checker.

## Select The Mode

Use the mode explicitly requested by the user. If the request only says to check the dataset, use `all`. If the user asks to choose interactively, run the script without `--mode` and let it display this menu:

1. `format`: Check the exact supported 28-column or 31-column header, field order, score types, and consecutive Chinese/Tibetan row pairs such as `1,1,2,2`.
2. `completeness`: Check blanks, incomplete model triples, likely truncation, leftover reasoning tags, repetition, and exact duplicate questions.
3. `difficulty`: Count low/medium/high items, optionally compare expected counts, summarize complexity signals, and flag weak differentiation or highly similar questions for review.
4. `translation`: Check script order, numbers/options preservation, suspicious untranslated fragments, and extract a stratified sample for semantic review.
5. `all`: Run all five modes.
6. `scoring`: Use existing `*_score` columns to check whether low/medium/high questions form an empirical score gradient and flag questions with unusually large cross-model score disagreement.

Choose the schema separately with `--schema-mode`:

- `auto` (default): Use full 28/31-column validation when difficulty/model columns are present; otherwise treat the file as translation-only.
- `translation`: Require only `id`, `question`, and either `reference` or `reference（参考答案）`. The optional `language` column is allowed. Missing difficulty and model-result columns are not errors.
- `full`: Require a supported complete evaluation schema: the current 28-column/8-model profile or the legacy 31-column/9-model profile. Both approved reference header spellings are accepted.

Difficulty checking is optional. When `capability(难度)` is absent, show an informational note and skip distribution/differentiation checks instead of producing row-level errors.

Score diagnostics are also optional and never call an LLM. With bilingual rows, `--score-row auto` checks the Chinese row by default; use `--score-row bo` later to diagnose Tibetan model scores separately. The default high-signal disagreement rule requires at least 3 scored models, score standard deviation at least 1.5, and score range at least 3.0.

Difficulty diagnostics use two complementary rules on the 0–5 Judge scale:

- **Absolute empirical tier**: mean score `≥4.0` is low difficulty, `3.0–<4.0` is medium difficulty, and `<3.0` is high difficulty. Compare each labeled tier with this empirical tier.
- **Relative gradient**: labeled low/medium/high groups should satisfy `低≥中≥高`, with both adjacent mean-score gaps at least `0.30` by default.

These are project-level screening thresholds calibrated to the first-stage CTRC-E aggregate pattern, not psychometric proof that an individual item has a fixed difficulty.

Use `--layout-mode auto` by default. It treats datasets where most ids occur twice as Chinese-Tibetan pairs, and datasets where ids occur once as monolingual. Monolingual files skip bilingual pairing and translation-alignment checks instead of producing false errors.

Read [review-rubric.md](references/review-rubric.md) before performing semantic difficulty or translation review.

## Run The Deterministic Audit

Use the bundled Python runtime from `codex_app__load_workspace_dependencies` because it includes `openpyxl`.

```bash
<bundled-python> scripts/audit_dataset.py <dataset.xlsx> \
  --mode all \
  --schema-mode auto \
  --output-dir <workspace-output-directory>
```

Useful options:

- `--sheet 整理版`: Select a worksheet. Otherwise select the sheet that best matches the required header.
- `--expected-counts 低=50,中=100,高=200`: Enforce project-specific item counts. Omit it when the current dataset has a different distribution.
- `--sample-size 12 --seed 20260714`: Control the small translation sample reproducibly.
- `--allow-empty-models`: Permit empty model answer/judge/score cells for a pre-evaluation dataset.
- `--review-file <json>`: Merge semantic translation verdicts into the final report.
- `--score-row auto|zh|bo`: Choose which bilingual row receives score diagnostics. `auto` and `zh` use Chinese; monolingual files ignore this option.
- `--min-score-models 3`: Require this many valid model scores before comparing one question.
- `--score-disagreement-std 1.5 --score-disagreement-range 3.0`: Tune high-disagreement thresholds. Lower the standard-deviation threshold to 1.2 for a broader candidate list.
- `--min-difficulty-score-gap 0.30`: Tune the required adjacent low/medium/high empirical score gap.
- `--empirical-low-score-min 4.0 --empirical-high-score-max 3.0`: Tune the absolute empirical difficulty bands.

Always keep the source workbook read-only. Report locations by worksheet, Excel row, id, and field.

## Interpret Score Diagnostics

Use score signals to prioritize inspection, not to delete questions automatically.

- A weak or inverted difficulty gradient can reflect mislabeled difficulty, homogeneous templates, an overly easy hard set, an overly difficult easy set, or model/Judge bias.
- A dataset can have the correct relative ordering but still fail absolute tiering; for example, `4.5/4.2/4.0` decreases monotonically but all three groups remain empirically low difficulty.
- High same-question disagreement can reflect multiple valid answers, ambiguous wording, incomplete references, unstable scoring criteria, or genuine model capability differences.
- Open the grouped HTML cases and inspect the question, reference, model answers, and Judge reasons before deciding whether the dataset item is defective.
- Running only a representative subset of models is acceptable for anomaly screening when at least `--min-score-models` valid scores exist per item.

## Review Tibetan Translation Semantics

Only when the user explicitly requests semantic translation checking:

1. Open only the generated `*_translation_samples.json`; do not reread the full workbook.
2. Compare the Chinese and Tibetan `question` and `reference` fields semantically, not by length alone.
3. Create a JSON file with this shape:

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

4. Rerun the script with `--review-file` so the HTML contains both automated checks and semantic verdicts.
5. Use `通过`, `疑似问题`, `不通过`, or `无法判断`. Never claim a translation is correct solely because scripts, numbers, options, or lengths align.
6. Stop after the selected sample. Report the sample size and do not imply that the unreviewed rows received semantic judgment.

## Deliver The Result

Return the HTML report as the primary artifact and summarize only high-signal findings. Put a plain-language conclusion section first, split into “符合当前口径” and “不符合或需要复核”. Below it, group issue categories and translation samples in collapsed native `<details>` sections so the reader opens only the cases they need. Also mention the JSON report when the user needs further processing. Explain that warnings are review candidates rather than proven errors, especially for difficulty and translation heuristics.
