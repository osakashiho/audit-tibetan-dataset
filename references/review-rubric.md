# Dataset Audit Rubric

## Required Schema

The workbook must contain these columns in this exact order:

1. `id`
2. `question`
3. `capability(难度)`
4. `reference（参考答案）`
5. Model groups use one of the supported profiles: the current 28-column profile has eight groups (DeepSeek V3.2, DeepSeek V4 Pro, Doubao, Kimi, Hunyuan Hy3 Preview, Qwen, Gemini, GPT); the legacy 31-column profile adds Local vLLM and uses the legacy Hunyuan name. Each group contains `_answer`, `_judge原因`, and `_score`.

The complete canonical header is embedded in `scripts/audit_dataset.py`.

In bilingual layout, each logical item occupies two consecutive rows: Chinese first and Tibetan second, with repeated ids such as `1,1,2,2,3,3...`. In monolingual layout, each id appears once and numeric ids increase as `1,2,3...`.

## Completeness Decisions

- Treat empty core fields as errors.
- Unless `--allow-empty-models` is set, treat an incomplete answer/judge/score triple as an error.
- Treat unmatched brackets, an unfinished connective or colon at the end, an empty `<think>` result, a one-character non-choice answer, and obvious repeated fragments as truncation warnings.
- Do not treat a short multiple-choice label such as `A`, `B`, `C`, or `D` as truncated.
- Exact and near duplicates are data-diversity warnings, not automatically invalid questions.

## Difficulty Decisions

Use the dataset's stated difficulty counts when provided. Do not silently impose `50/100/200` on unrelated categories.

Evaluate difficulty using the reasoning burden, number of constraints, evidence structure, depth of the reference answer, and domain knowledge required. Text length and option count are only screening signals. Mark heuristic outliers as `需要人工复核`, not as proven mislabels.

For logical reasoning datasets, expected differentiation usually progresses from direct rule application to multi-constraint reasoning and then to multi-step proof or argument analysis. For factual/domain datasets, knowledge rarity and evidence requirements may matter more than text length.

## Tibetan Translation Decisions

Review the `question` and `reference` separately.

- `通过`: Meaning, entities, numbers, polarity, conditions, options, and answer conclusion are preserved; natural phrasing differences are acceptable.
- `疑似问题`: The main meaning is present but a qualifier, entity, option, or explanatory step may be weakened, added, or mistranslated.
- `不通过`: The main question, polarity, factual conclusion, answer choice, or key condition changes; content is materially omitted or invented.
- `无法判断`: Specialized terminology or source knowledge prevents a reliable judgment.

Check for omitted negation, changed dates/numbers, mismatched option labels, entity substitutions, answer/reference contradictions, untranslated Chinese fragments, and abrupt endings. Automated script and length checks only locate candidates; semantic judgment is required for correctness.
