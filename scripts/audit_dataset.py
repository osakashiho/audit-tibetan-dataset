#!/usr/bin/env python3
"""Read-only quality audit for paired Chinese-Tibetan evaluation datasets."""

from __future__ import annotations

import argparse
import csv
import html
import json
import math
import random
import re
import statistics
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

try:
    from openpyxl import load_workbook
except ImportError as exc:  # pragma: no cover - environment guard
    raise SystemExit("缺少 openpyxl。请使用 Codex bundled Python 运行本脚本。") from exc


LEGACY_MODEL_NAMES = [
    "DeepSeek-V3.2",
    "DeepSeek-V4-Pro",
    "Doubao-Seed-2.0-Pro",
    "Kimi-k2.5",
    "Hunyuan-2.0",
    "Qwen3.5-397B-A17B",
    "Gemini3.1Pro(OpenRouter)",
    "GPT(OpenRouter)",
    "Local_vLLM",
]

CURRENT_MODEL_NAMES = [
    "DeepSeek-V3.2",
    "DeepSeek-V4-Pro",
    "Doubao-Seed-2.0-Pro",
    "Kimi-k2.5",
    "Hunyuan-Hy3-Preview",
    "Qwen3.5-397B-A17B",
    "Gemini3.1Pro(OpenRouter)",
    "GPT(OpenRouter)",
]

ALL_MODEL_NAMES = list(dict.fromkeys(LEGACY_MODEL_NAMES + CURRENT_MODEL_NAMES))

CORE_HEADERS = ["id", "question", "capability(难度)", "reference（参考答案）"]
def canonical_headers(model_names: list[str]) -> list[str]:
    return CORE_HEADERS + [
        f"{model}_{suffix}"
        for model in model_names
        for suffix in ("answer", "judge原因", "score")
    ]


LEGACY_CANONICAL_HEADERS = canonical_headers(LEGACY_MODEL_NAMES)
CURRENT_CANONICAL_HEADERS = canonical_headers(CURRENT_MODEL_NAMES)
ALL_KNOWN_HEADERS = set(LEGACY_CANONICAL_HEADERS) | set(CURRENT_CANONICAL_HEADERS)

MODE_LABELS = {
    "format": "格式与中藏配对",
    "completeness": "内容完整性与截断",
    "difficulty": "难度分布与区分度",
    "scoring": "模型评分异常与实测难度",
    "translation": "藏文翻译抽查",
    "all": "综合检查",
}

SCHEMA_LABELS = {
    "auto": "自动识别",
    "full": "完整评测",
    "translation": "仅翻译（基础列）",
}

LAYOUT_LABELS = {
    "auto": "自动识别",
    "bilingual": "中藏双语配对",
    "single": "单语数据",
}

SCORE_ROW_LABELS = {
    "auto": "自动选择（双语表默认中文行）",
    "zh": "中文行",
    "bo": "藏文行",
}

SEVERITY_ORDER = {"错误": 0, "警告": 1, "提示": 2}
TIBETAN_DIGITS = str.maketrans("༠༡༢༣༤༥༦༧༨༩", "0123456789")
TIBETAN_RE = re.compile(r"[\u0F00-\u0FFF]")
CHINESE_RE = re.compile(r"[\u3400-\u4DBF\u4E00-\u9FFF]")
OPTION_RE = re.compile(r"(?<![A-Za-z])([A-HＡ-Ｈ])\s*[.．、:：]", re.I)


def as_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def is_blank(value: Any) -> bool:
    return as_text(value) == ""


def clip(value: Any, limit: int = 180) -> str:
    text = re.sub(r"\s+", " ", as_text(value))
    return text if len(text) <= limit else text[: limit - 1] + "…"


def script_counts(value: Any) -> tuple[int, int]:
    text = as_text(value)
    return len(CHINESE_RE.findall(text)), len(TIBETAN_RE.findall(text))


def dominant_language(value: Any) -> str:
    zh, bo = script_counts(value)
    if zh == 0 and bo == 0:
        return "neutral"
    if zh >= max(2, bo * 1.4):
        return "zh"
    if bo >= max(2, zh * 1.4):
        return "bo"
    return "mixed"


def normalize_id(value: Any) -> str:
    text = as_text(value)
    if re.fullmatch(r"\d+\.0", text):
        return text[:-2]
    return text


def parse_integer_id(value: Any) -> int | None:
    text = normalize_id(value)
    return int(text) if re.fullmatch(r"\d+", text) else None


def extract_difficulty(value: Any) -> str:
    match = re.search(r"[（(]\s*(低|中|高)\s*[）)]", as_text(value))
    return match.group(1) if match else "未识别"


def add_issue(
    issues: list[dict[str, Any]],
    severity: str,
    category: str,
    message: str,
    *,
    sheet: str,
    excel_row: int | str | None = None,
    item_id: Any = "",
    field: str = "",
    excerpt: Any = "",
) -> None:
    issues.append(
        {
            "severity": severity,
            "category": category,
            "sheet": sheet,
            "excel_row": "" if excel_row is None else str(excel_row),
            "id": normalize_id(item_id),
            "field": field,
            "message": message,
            "excerpt": clip(excerpt),
        }
    )


def read_tabular(path: Path, requested_sheet: str | None) -> tuple[str, list[str], list[dict[str, Any]]]:
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        workbook = load_workbook(path, read_only=True, data_only=False)
        if requested_sheet:
            if requested_sheet not in workbook.sheetnames:
                raise ValueError(f"找不到工作表：{requested_sheet}")
            worksheet = workbook[requested_sheet]
        else:
            best_name = workbook.sheetnames[0]
            best_overlap = -1
            for name in workbook.sheetnames:
                candidate = workbook[name]
                first = next(candidate.iter_rows(min_row=1, max_row=1, values_only=True), ())
                overlap = len(set(map(as_text, first)) & ALL_KNOWN_HEADERS)
                if overlap > best_overlap:
                    best_name, best_overlap = name, overlap
            worksheet = workbook[best_name]
        raw_rows = [list(row) for row in worksheet.iter_rows(values_only=True)]
        sheet_name = worksheet.title
    elif suffix in {".csv", ".tsv"}:
        delimiter = "\t" if suffix == ".tsv" else ","
        with path.open("r", encoding="utf-8-sig", newline="") as handle:
            raw_rows = [list(row) for row in csv.reader(handle, delimiter=delimiter)]
        sheet_name = path.stem
    else:
        raise ValueError("仅支持 .xlsx、.csv 和 .tsv 文件。")

    while raw_rows and all(is_blank(value) for value in raw_rows[-1]):
        raw_rows.pop()
    if not raw_rows:
        raise ValueError("文件中没有可读取的数据。")

    headers = [as_text(value).lstrip("\ufeff") for value in raw_rows[0]]
    width = max(len(headers), max((len(row) for row in raw_rows[1:]), default=0))
    records = []
    for offset, row in enumerate(raw_rows[1:], start=2):
        padded = list(row) + [None] * (width - len(row))
        records.append({"excel_row": offset, "values": padded, "raw_width": len(row)})
    return sheet_name, headers, records


def first_index(headers: list[str]) -> dict[str, int]:
    result: dict[str, int] = {}
    for index, header in enumerate(headers):
        result.setdefault(header, index)
    return result


def get_value(record: dict[str, Any], header_map: dict[str, int], header: str) -> Any:
    index = header_map.get(header)
    if index is None or index >= len(record["values"]):
        return None
    return record["values"][index]


def reference_header_for_audit(header_map: dict[str, int]) -> str | None:
    """Accept both project-approved reference column names."""
    if "reference（参考答案）" in header_map:
        return "reference（参考答案）"
    if "reference" in header_map:
        return "reference"
    return None


def normalize_header_name(header: str) -> str:
    return "reference（参考答案）" if header == "reference" else header


def resolve_schema_mode(headers: list[str], requested: str) -> str:
    if requested != "auto":
        return requested
    normalized = {normalize_header_name(header) for header in headers}
    has_full_signal = "capability(难度)" in normalized or any(
        any(header.startswith(f"{model}_") for model in ALL_MODEL_NAMES) for header in headers
    )
    return "full" if has_full_signal else "translation"


def resolve_model_profile(headers: list[str]) -> tuple[list[str], list[str]]:
    normalized_headers = [normalize_header_name(header) for header in headers]
    if normalized_headers == CURRENT_CANONICAL_HEADERS or any(
        header.startswith("Hunyuan-Hy3-Preview_") for header in normalized_headers
    ):
        return CURRENT_MODEL_NAMES, CURRENT_CANONICAL_HEADERS
    return LEGACY_MODEL_NAMES, LEGACY_CANONICAL_HEADERS


def resolve_layout_mode(records: list[dict[str, Any]], header_map: dict[str, int], requested: str) -> str:
    if requested != "auto":
        return requested
    counts = Counter(normalize_id(get_value(record, header_map, "id")) for record in records)
    counts.pop("", None)
    if counts and sum(value == 2 for value in counts.values()) / len(counts) >= 0.8:
        return "bilingual"
    return "single"


def build_pairs(
    records: list[dict[str, Any]], header_map: dict[str, int]
) -> tuple[list[dict[str, Any]], dict[str, list[dict[str, Any]]]]:
    by_id: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for record in records:
        by_id[normalize_id(get_value(record, header_map, "id"))].append(record)
    pairs = []
    for item_id, grouped in by_id.items():
        if item_id and len(grouped) == 2:
            grouped = sorted(grouped, key=lambda row: row["excel_row"])
            pairs.append({"id": item_id, "zh": grouped[0], "bo": grouped[1]})
    pairs.sort(key=lambda pair: pair["zh"]["excel_row"])
    return pairs, by_id


def audit_format(
    sheet: str,
    headers: list[str],
    records: list[dict[str, Any]],
    header_map: dict[str, int],
    issues: list[dict[str, Any]],
    schema_mode: str,
    layout_mode: str,
    model_names: list[str],
    expected_headers: list[str],
) -> tuple[list[dict[str, Any]], dict[str, list[dict[str, Any]]]]:
    duplicate_headers = [name for name, count in Counter(headers).items() if name and count > 1]
    if duplicate_headers:
        add_issue(issues, "错误", "表头", f"存在重复列名：{', '.join(duplicate_headers)}", sheet=sheet, excel_row=1)

    normalized_headers = [normalize_header_name(header) for header in headers]
    reference_header = reference_header_for_audit(header_map)
    if schema_mode == "full" and normalized_headers != expected_headers:
        missing = [name for name in expected_headers if name not in normalized_headers]
        extras = [name for name in headers if normalize_header_name(name) not in expected_headers]
        if missing:
            add_issue(issues, "错误", "表头", f"缺少 {len(missing)} 列：{', '.join(missing)}", sheet=sheet, excel_row=1)
        if extras:
            add_issue(issues, "错误", "表头", f"出现非标准列：{', '.join(extras)}", sheet=sheet, excel_row=1)
        if not missing and not extras:
            add_issue(issues, "错误", "表头", "列名齐全，但列顺序与标准不一致。", sheet=sheet, excel_row=1)
    elif schema_mode == "translation":
        missing = [name for name in ("id", "question") if name not in header_map]
        if reference_header is None:
            missing.append("reference 或 reference（参考答案）")
        if missing:
            add_issue(issues, "错误", "表头", f"仅翻译模式缺少基础列：{', '.join(missing)}", sheet=sheet, excel_row=1)

    required_core = ["id", "question"] + (["capability(难度)"] if schema_mode == "full" else [])
    if reference_header:
        required_core.append(reference_header)
    for record in records:
        for header in required_core:
            if header in header_map and is_blank(get_value(record, header_map, header)):
                add_issue(
                    issues,
                    "错误",
                    "必填字段",
                    "核心字段为空。",
                    sheet=sheet,
                    excel_row=record["excel_row"],
                    item_id=get_value(record, header_map, "id"),
                    field=header,
                )

    if layout_mode == "single":
        by_id: dict[str, list[dict[str, Any]]] = defaultdict(list)
        for record in records:
            by_id[normalize_id(get_value(record, header_map, "id"))].append(record)
        for item_id, grouped in by_id.items():
            if item_id and len(grouped) != 1:
                rows = ", ".join(str(row["excel_row"]) for row in grouped)
                add_issue(issues, "错误", "id 唯一性", f"单语数据中该 id 出现 {len(grouped)} 次，应只出现 1 次。", sheet=sheet, excel_row=rows, item_id=item_id)
        numeric = [parse_integer_id(get_value(record, header_map, "id")) for record in records]
        if numeric and all(item_id is not None for item_id in numeric):
            ordered = [int(item_id) for item_id in numeric if item_id is not None]
            missing = sorted(set(range(1, max(ordered) + 1)) - set(ordered))
            for missing_id in missing[:50]:
                add_issue(issues, "错误", "id 顺序", f"缺少连续 id：{missing_id}。", sheet=sheet, item_id=missing_id)
            if ordered != sorted(ordered):
                add_issue(issues, "错误", "id 顺序", "单语数据的 id 不是严格递增。", sheet=sheet)
        for record in records:
            question = get_value(record, header_map, "question")
            if dominant_language(question) not in {"zh", "mixed"}:
                add_issue(issues, "警告", "语言特征", "单语中文题目的语言特征异常。", sheet=sheet, excel_row=record["excel_row"], item_id=get_value(record, header_map, "id"), field="question", excerpt=question)
        return [], by_id

    pairs, by_id = build_pairs(records, header_map)
    if len(records) % 2:
        add_issue(issues, "错误", "中藏配对", "数据行数为奇数，无法全部两两配对。", sheet=sheet)

    for item_id, grouped in by_id.items():
        if not item_id:
            continue
        if len(grouped) != 2:
            rows = ", ".join(str(row["excel_row"]) for row in grouped)
            add_issue(
                issues,
                "错误",
                "中藏配对",
                f"该 id 出现 {len(grouped)} 次，应恰好出现 2 次。",
                sheet=sheet,
                excel_row=rows,
                item_id=item_id,
            )

    numeric_sequence = all(parse_integer_id(get_value(row, header_map, "id")) is not None for row in records)
    pair_ids: list[tuple[int, int]] = []
    for pair_index in range(0, len(records), 2):
        first = records[pair_index]
        second = records[pair_index + 1] if pair_index + 1 < len(records) else None
        first_id = normalize_id(get_value(first, header_map, "id"))
        second_id = normalize_id(get_value(second, header_map, "id")) if second else ""
        row_label = f"{first['excel_row']}-{second['excel_row']}" if second else first["excel_row"]
        if second and first_id != second_id:
            add_issue(
                issues,
                "错误",
                "中藏配对",
                f"相邻两行 id 不一致：{first_id!r} / {second_id!r}。",
                sheet=sheet,
                excel_row=row_label,
                item_id=first_id,
            )
        if numeric_sequence and second and first_id == second_id:
            pair_ids.append((int(first_id), first["excel_row"]))

    if pair_ids:
        ordered_ids = [item_id for item_id, _ in pair_ids]
        row_by_id = {item_id: row for item_id, row in pair_ids}
        missing_ids = sorted(set(range(1, max(ordered_ids) + 1)) - set(ordered_ids))
        if len(missing_ids) <= 50:
            for missing_id in missing_ids:
                next_row = next((row for item_id, row in pair_ids if item_id > missing_id), "")
                add_issue(issues, "错误", "id 顺序", f"缺少连续 id：{missing_id}。", sheet=sheet, excel_row=next_row, item_id=missing_id)
        elif missing_ids:
            preview = ", ".join(map(str, missing_ids[:20]))
            add_issue(issues, "错误", "id 顺序", f"共缺少 {len(missing_ids)} 个连续 id，前 20 个：{preview}", sheet=sheet)
        if ordered_ids != sorted(ordered_ids):
            first_bad = next((item_id for index, item_id in enumerate(ordered_ids) if index and item_id <= ordered_ids[index - 1]), ordered_ids[0])
            add_issue(issues, "错误", "id 顺序", "id 配对顺序不是严格递增。", sheet=sheet, excel_row=row_by_id.get(first_bad, ""), item_id=first_bad)

    for pair in pairs:
        zh, bo, item_id = pair["zh"], pair["bo"], pair["id"]
        zh_question = get_value(zh, header_map, "question")
        bo_question = get_value(bo, header_map, "question")
        if dominant_language(zh_question) not in {"zh", "mixed"}:
            add_issue(issues, "错误", "语言顺序", "配对首行题目不像中文。", sheet=sheet, excel_row=zh["excel_row"], item_id=item_id, field="question", excerpt=zh_question)
        if dominant_language(bo_question) not in {"bo", "mixed"}:
            add_issue(issues, "错误", "语言顺序", "配对次行题目不像藏文。", sheet=sheet, excel_row=bo["excel_row"], item_id=item_id, field="question", excerpt=bo_question)
        zh_cap = as_text(get_value(zh, header_map, "capability(难度)"))
        bo_cap = as_text(get_value(bo, header_map, "capability(难度)"))
        if zh_cap != bo_cap:
            add_issue(issues, "错误", "中藏配对", "同一 id 的中藏能力/难度标签不一致。", sheet=sheet, excel_row=f"{zh['excel_row']}-{bo['excel_row']}", item_id=item_id, field="capability(难度)", excerpt=f"{zh_cap} / {bo_cap}")

    for record in records:
        item_id = get_value(record, header_map, "id")
        for model in model_names:
            score_header = f"{model}_score"
            if score_header not in header_map:
                continue
            value = get_value(record, header_map, score_header)
            if is_blank(value):
                continue
            try:
                score = float(value)
            except (TypeError, ValueError):
                add_issue(issues, "错误", "分数字段", "score 不是数值。", sheet=sheet, excel_row=record["excel_row"], item_id=item_id, field=score_header, excerpt=value)
                continue
            if not 0 <= score <= 5:
                add_issue(issues, "错误", "分数字段", "score 超出 0–5 范围。", sheet=sheet, excel_row=record["excel_row"], item_id=item_id, field=score_header, excerpt=value)
    return pairs, by_id


def is_multiple_choice(question: Any) -> bool:
    text = as_text(question)
    options = {match.group(1).upper() for match in OPTION_RE.finditer(text)}
    return len(options) >= 2


def truncation_signals(value: Any, field: str, question: Any, reference: Any) -> list[str]:
    text = as_text(value)
    if not text:
        return []
    reasons = []
    lower = text.lower()
    if "<think>" in lower or "</think>" in lower:
        cleaned = re.sub(r"</?think>", "", text, flags=re.I).strip()
        reasons.append("包含未清理的 <think> 推理标签" if cleaned else "推理标签之外没有有效答案")
    if field.endswith("_answer") and len(text) == 1:
        accepted_short = set("ABCDEFGH0123456789") | set("༠༡༢༣༤༥༦༧༨༩") | {"是", "否", "对", "错", "真", "假", "ཀ", "ཁ", "ག", "ང"}
        chinese_atomic_answer = bool(CHINESE_RE.fullmatch(text)) and text in as_text(reference)
        if text.upper() not in accepted_short and not chinese_atomic_answer and len(as_text(question)) >= 12:
            reasons.append("答案过短且不是可识别的选择题选项")
    if text.endswith(("：", ":", "，", ",", "；", ";", "、", "—", "-", "…", "...")):
        reasons.append("结尾像未完成的句子或列表")
    tibetan_sentence_end = ("།", "༎", "༔", "?", "？", "!", "！", ".", "。", "”", '"', "」", "】", ")", "）", ":", "：")
    if (
        len(text) >= 30
        and len(text) <= 140
        and dominant_language(text) in {"bo", "mixed"}
        and not text.rstrip().endswith(tibetan_sentence_end)
    ):
        reasons.append("藏文短文本缺少句末标点，疑似在词句中间被截断")
    if re.search(r"(?:包括|例如|分别是|如下|以及|或者|并且|because|including|such as|and|or)\s*$", text, re.I):
        reasons.append("以连接词或引导词结束")
    for left, right in (("(", ")"), ("[", "]"), ("{", "}"), ("（", "）"), ("【", "】")):
        if text.count(left) != text.count(right):
            reasons.append(f"{left}{right} 数量不匹配")
            break
    if text.count("```") % 2:
        reasons.append("代码块标记未闭合")
    if len(text) >= 30 and re.search(r"(.{4,28})\1\1", text, re.S):
        reasons.append("存在明显的连续重复片段")
    return list(dict.fromkeys(reasons))


def normalize_exact_question(value: Any) -> str:
    text = unicodedata.normalize("NFKC", as_text(value)).lower()
    return re.sub(r"[\W_]+", "", text, flags=re.UNICODE)


def audit_completeness(
    sheet: str,
    headers: list[str],
    records: list[dict[str, Any]],
    header_map: dict[str, int],
    issues: list[dict[str, Any]],
    allow_empty_models: bool,
    schema_mode: str,
    model_names: list[str],
    expected_headers: list[str],
) -> None:
    reference_header = reference_header_for_audit(header_map)
    if schema_mode == "translation":
        required = ["id", "question"] + ([reference_header] if reference_header else [])
    else:
        required = CORE_HEADERS if allow_empty_models else expected_headers
    systemic_signals: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    for record in records:
        item_id = get_value(record, header_map, "id")
        question = get_value(record, header_map, "question")
        reference = get_value(record, header_map, reference_header) if reference_header else None
        for header in required:
            actual_header = reference_header if header == "reference（参考答案）" else header
            if actual_header in header_map and is_blank(get_value(record, header_map, actual_header)):
                add_issue(issues, "错误", "内容缺失", "字段为空。", sheet=sheet, excel_row=record["excel_row"], item_id=item_id, field=actual_header)

        for model in model_names:
            group_headers = [f"{model}_answer", f"{model}_judge原因", f"{model}_score"]
            if not all(header in header_map for header in group_headers):
                continue
            filled = [not is_blank(get_value(record, header_map, header)) for header in group_headers]
            if any(filled) and not all(filled):
                missing = [header for header, present in zip(group_headers, filled) if not present]
                add_issue(issues, "错误", "模型字段组", f"answer/judge/score 未成套填写，缺少：{', '.join(missing)}", sheet=sheet, excel_row=record["excel_row"], item_id=item_id, field=model)

        text_headers = ["question"] + ([reference_header] if reference_header else []) + [
            name for name in headers if name.endswith("_answer") or name.endswith("_judge原因")
        ]
        for header in text_headers:
            if header not in header_map:
                continue
            value = get_value(record, header_map, header)
            for reason in truncation_signals(value, header, question, reference):
                if reason == "包含未清理的 <think> 推理标签":
                    systemic_signals[(header, reason)].append(record)
                    continue
                add_issue(issues, "警告", "疑似截断/异常", reason, sheet=sheet, excel_row=record["excel_row"], item_id=item_id, field=header, excerpt=value)

    for (header, reason), grouped in systemic_signals.items():
        sample_rows = ", ".join(str(row["excel_row"]) for row in grouped[:12])
        add_issue(
            issues,
            "警告",
            "疑似截断/异常",
            f"{reason}；共影响 {len(grouped)} 行，示例行：{sample_rows}。",
            sheet=sheet,
            excel_row=sample_rows,
            item_id=get_value(grouped[0], header_map, "id"),
            field=header,
            excerpt=get_value(grouped[0], header_map, header),
        )

    duplicates: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    for record in records:
        question = get_value(record, header_map, "question")
        normalized = normalize_exact_question(question)
        if normalized:
            duplicates[(dominant_language(question), normalized)].append(record)
    for (_, _), grouped in duplicates.items():
        ids = {normalize_id(get_value(row, header_map, "id")) for row in grouped}
        if len(ids) > 1:
            rows = ", ".join(str(row["excel_row"]) for row in grouped[:12])
            add_issue(issues, "警告", "重复题目", f"完全相同的题目出现在多个 id：{', '.join(sorted(ids)[:12])}", sheet=sheet, excel_row=rows, field="question", excerpt=get_value(grouped[0], header_map, "question"))


def parse_expected_counts(value: str | None) -> dict[str, int]:
    if not value:
        return {}
    result: dict[str, int] = {}
    aliases = {"低": "低", "low": "低", "中": "中", "medium": "中", "高": "高", "high": "高"}
    for part in re.split(r"[,，]", value):
        if not part.strip():
            continue
        match = re.fullmatch(r"\s*([^=：:]+)\s*[=：:]\s*(\d+)\s*", part)
        if not match or match.group(1).strip().lower() not in aliases:
            raise ValueError(f"无法解析 expected-counts 片段：{part}")
        result[aliases[match.group(1).strip().lower()]] = int(match.group(2))
    return result


def complexity_features(question: Any, reference: Any) -> dict[str, float | int]:
    q = as_text(question)
    r = as_text(reference)
    marker_count = len(re.findall(r"如果|若|则|且|并且|只有|至少|至多|分别|根据|证据|推断|证明|分析|比较|前提|约束|来源|步骤", q))
    option_count = len({match.group(1).upper() for match in OPTION_RE.finditer(q)})
    separator_count = len(re.findall(r"[；;：:]", q))
    score = min(10.0, len(q) / 90 + len(r) / 180 + marker_count * 0.42 + max(0, option_count - 1) * 0.18 + separator_count * 0.12)
    return {
        "question_chars": len(q),
        "reference_chars": len(r),
        "logic_markers": marker_count,
        "options": option_count,
        "screening_score": round(score, 2),
    }


def percentile(values: list[float], fraction: float) -> float:
    if not values:
        return 0.0
    ordered = sorted(values)
    position = (len(ordered) - 1) * fraction
    lower = int(position)
    upper = min(lower + 1, len(ordered) - 1)
    weight = position - lower
    return ordered[lower] * (1 - weight) + ordered[upper] * weight


def template_normalize(value: Any) -> str:
    text = unicodedata.normalize("NFKC", as_text(value)).lower()
    text = re.sub(r"[“\"'][^”\"']{1,40}[”\"']", "<内容>", text)
    text = re.sub(r"\d+(?:\.\d+)?", "<数字>", text)
    text = re.sub(r"[a-z]+", "<字母>", text)
    return re.sub(r"[\W_]+", "", text, flags=re.UNICODE)


def audit_difficulty(
    sheet: str,
    pairs: list[dict[str, Any]],
    header_map: dict[str, int],
    issues: list[dict[str, Any]],
    expected_counts: dict[str, int],
) -> dict[str, Any]:
    if "capability(难度)" not in header_map:
        return {
            "counts": {},
            "expected_counts": expected_counts,
            "stats": {},
            "screening_note": "缺少 capability(难度) 列，已跳过逐题难度检查，避免产生级联误报。",
        }
    items = []
    for pair in pairs:
        zh, bo = pair["zh"], pair["bo"]
        difficulty = extract_difficulty(get_value(zh, header_map, "capability(难度)"))
        features = complexity_features(get_value(zh, header_map, "question"), get_value(zh, header_map, "reference（参考答案）"))
        items.append({"id": pair["id"], "difficulty": difficulty, "zh_row": zh["excel_row"], "bo_row": bo["excel_row"], "question": as_text(get_value(zh, header_map, "question")), **features})
        bo_difficulty = extract_difficulty(get_value(bo, header_map, "capability(难度)"))
        if difficulty == "未识别":
            add_issue(issues, "错误", "难度标签", "无法从 capability(难度) 识别低/中/高。", sheet=sheet, excel_row=zh["excel_row"], item_id=pair["id"], field="capability(难度)", excerpt=get_value(zh, header_map, "capability(难度)"))
        if difficulty != bo_difficulty:
            add_issue(issues, "错误", "难度标签", "同一 id 的中藏难度不一致。", sheet=sheet, excel_row=f"{zh['excel_row']}-{bo['excel_row']}", item_id=pair["id"])

    counts = Counter(item["difficulty"] for item in items)
    for difficulty, expected in expected_counts.items():
        actual = counts.get(difficulty, 0)
        if actual != expected:
            add_issue(issues, "错误", "难度题量", f"{difficulty}难度实际 {actual} 题，要求 {expected} 题。", sheet=sheet, field="capability(难度)")

    stats = {}
    for difficulty in ("低", "中", "高", "未识别"):
        group = [item for item in items if item["difficulty"] == difficulty]
        if not group:
            continue
        stats[difficulty] = {
            "count": len(group),
            "median_question_chars": round(statistics.median(item["question_chars"] for item in group), 1),
            "median_reference_chars": round(statistics.median(item["reference_chars"] for item in group), 1),
            "median_screening_score": round(statistics.median(item["screening_score"] for item in group), 2),
        }

    if all(level in stats for level in ("低", "中", "高")):
        medians = [stats[level]["median_screening_score"] for level in ("低", "中", "高")]
        if not (medians[0] <= medians[1] <= medians[2]):
            add_issue(issues, "警告", "难度区分", f"文本复杂度筛查中位数未呈低≤中≤高：{medians}。这只是筛查信号，需结合知识与推理负担人工判断。", sheet=sheet)

    scores = [float(item["screening_score"]) for item in items]
    low_cut = percentile(scores, 0.15)
    high_cut = percentile(scores, 0.85)
    outliers = 0
    for item in items:
        suspicious = (item["difficulty"] == "高" and item["screening_score"] <= low_cut) or (item["difficulty"] == "低" and item["screening_score"] >= high_cut)
        if suspicious and outliers < 60:
            add_issue(issues, "提示", "难度复核", f"该题的文本/约束筛查信号与“{item['difficulty']}”标签差异较大，请人工复核；不能仅凭长度改标签。", sheet=sheet, excel_row=item["zh_row"], item_id=item["id"], field="capability(难度)", excerpt=item["question"])
            outliers += 1

    comparable = [(item, template_normalize(item["question"])) for item in items]
    similar_count = 0
    if len(comparable) <= 1500:
        for left_index, (left, left_text) in enumerate(comparable):
            if len(left_text) < 18:
                continue
            for right, right_text in comparable[left_index + 1 :]:
                if len(right_text) < 18:
                    continue
                length_ratio = min(len(left_text), len(right_text)) / max(len(left_text), len(right_text))
                if length_ratio < 0.78:
                    continue
                similarity = SequenceMatcher(None, left_text, right_text, autojunk=False).ratio()
                if similarity >= 0.92:
                    add_issue(issues, "警告", "题目同质化", f"与 id {right['id']} 的模板相似度为 {similarity:.0%}，可能只是替换名称或数字。", sheet=sheet, excel_row=left["zh_row"], item_id=left["id"], field="question", excerpt=left["question"])
                    similar_count += 1
                    if similar_count >= 80:
                        break
            if similar_count >= 80:
                break

    return {"counts": dict(counts), "expected_counts": expected_counts, "stats": stats, "screening_note": "复杂度分数只用于定位人工复核候选，不等同于真实难度。"}


def numeric_score(value: Any) -> float | None:
    if is_blank(value):
        return None
    try:
        score = float(value)
    except (TypeError, ValueError):
        return None
    if not math.isfinite(score) or not 0 <= score <= 5:
        return None
    return score


def score_models_from_headers(headers: list[str]) -> list[str]:
    header_set = set(headers)
    return list(
        dict.fromkeys(
            header[: -len("_score")]
            for header in headers
            if header.endswith("_score")
            and header[: -len("_score")]
            and f"{header[: -len('_score')]}_answer" in header_set
        )
    )


def select_score_records(
    records: list[dict[str, Any]],
    pairs: list[dict[str, Any]],
    layout_mode: str,
    requested: str,
) -> tuple[list[dict[str, Any]], str]:
    if layout_mode == "single":
        return records, "单语行"
    if requested == "bo":
        return [pair["bo"] for pair in pairs], "藏文行"
    return [pair["zh"] for pair in pairs], "中文行"


def empirical_difficulty_level(
    mean_score: float,
    *,
    low_score_minimum: float,
    high_score_maximum: float,
) -> str:
    if mean_score >= low_score_minimum:
        return "低"
    if mean_score < high_score_maximum:
        return "高"
    return "中"


def audit_scoring(
    sheet: str,
    headers: list[str],
    records: list[dict[str, Any]],
    header_map: dict[str, int],
    issues: list[dict[str, Any]],
    *,
    scope_label: str,
    minimum_models: int,
    disagreement_std: float,
    disagreement_range: float,
    minimum_difficulty_gap: float,
    empirical_low_score_minimum: float,
    empirical_high_score_maximum: float,
    max_disagreement_cases: int,
) -> dict[str, Any]:
    models = score_models_from_headers(headers)
    if not models:
        return {
            "available": False,
            "scope": scope_label,
            "models": [],
            "model_count": 0,
            "scored_items": 0,
            "disagreement_count": 0,
            "disagreements": [],
            "difficulty": {},
            "note": "未发现 *_score 列，已跳过 Judge 评分异常检查。",
        }

    active_models: set[str] = set()
    items: list[dict[str, Any]] = []
    by_model_difficulty: dict[str, dict[str, list[float]]] = {
        model: defaultdict(list) for model in models
    }
    for record in records:
        model_scores: dict[str, float] = {}
        for model in models:
            score = numeric_score(get_value(record, header_map, f"{model}_score"))
            if score is None:
                continue
            model_scores[model] = score
            active_models.add(model)
        if not model_scores:
            continue
        difficulty = extract_difficulty(get_value(record, header_map, "capability(难度)"))
        for model, score in model_scores.items():
            if difficulty in {"低", "中", "高"}:
                by_model_difficulty[model][difficulty].append(score)
        values = list(model_scores.values())
        items.append(
            {
                "id": normalize_id(get_value(record, header_map, "id")),
                "excel_row": record["excel_row"],
                "difficulty": difficulty,
                "question": as_text(get_value(record, header_map, "question")),
                "model_scores": model_scores,
                "model_count": len(values),
                "mean": statistics.fmean(values),
                "median": statistics.median(values),
                "variance": statistics.pvariance(values) if len(values) > 1 else 0.0,
                "std": statistics.pstdev(values) if len(values) > 1 else 0.0,
                "range": max(values) - min(values),
            }
        )

    active_order = [model for model in models if model in active_models]
    if not items:
        return {
            "available": False,
            "scope": scope_label,
            "models": active_order,
            "model_count": len(active_order),
            "scored_items": 0,
            "disagreement_count": 0,
            "disagreements": [],
            "difficulty": {},
            "note": "score 列存在，但所选行没有可用的 0–5 分数，已跳过评分诊断。",
        }

    candidates = [
        item
        for item in items
        if item["model_count"] >= minimum_models
        and item["std"] >= disagreement_std
        and item["range"] >= disagreement_range
    ]
    candidates.sort(key=lambda item: (-item["std"], -item["range"], item["excel_row"]))
    disagreements = []
    for item in candidates[:max_disagreement_cases]:
        sorted_scores = sorted(item["model_scores"].items(), key=lambda pair: (pair[1], pair[0]))
        low = [f"{model}={score:g}" for model, score in sorted_scores if score <= 2]
        high = [f"{model}={score:g}" for model, score in sorted_scores if score >= 4]
        score_text = "；".join(f"{model}={score:g}" for model, score in sorted_scores)
        message = (
            f"{scope_label}同题 {item['model_count']} 个模型评分分歧较大："
            f"方差 {item['variance']:.2f}，标准差 {item['std']:.2f}，极差 {item['range']:.2f}，均值 {item['mean']:.2f}。"
        )
        if low and high:
            message += f"低分（≤2）：{', '.join(low)}；高分（≥4）：{', '.join(high)}。"
        message += "可能来自题目多解、题意含糊、参考答案不完整、评分口径不稳或模型能力差异，需人工复核，不能仅凭分歧直接判定题目错误。"
        add_issue(
            issues,
            "警告",
            "跨模型评分分歧",
            message,
            sheet=sheet,
            excel_row=item["excel_row"],
            item_id=item["id"],
            field="模型 score",
            excerpt=item["question"],
        )
        disagreements.append(
            {
                "id": item["id"],
                "excel_row": item["excel_row"],
                "difficulty": item["difficulty"],
                "model_count": item["model_count"],
                "mean": round(item["mean"], 3),
                "median": round(item["median"], 3),
                "variance": round(item["variance"], 3),
                "std": round(item["std"], 3),
                "range": round(item["range"], 3),
                "model_scores": item["model_scores"],
                "score_summary": score_text,
                "question": clip(item["question"], 260),
            }
        )

    eligible = [item for item in items if item["model_count"] >= minimum_models]
    difficulty_stats: dict[str, dict[str, Any]] = {}
    for level in ("低", "中", "高"):
        group = [item for item in eligible if item["difficulty"] == level]
        if not group:
            continue
        consensus = [item["mean"] for item in group]
        mean_score = statistics.fmean(consensus)
        empirical_level = empirical_difficulty_level(
            mean_score,
            low_score_minimum=empirical_low_score_minimum,
            high_score_maximum=empirical_high_score_maximum,
        )
        difficulty_stats[level] = {
            "count": len(group),
            "mean_score": round(mean_score, 3),
            "median_score": round(statistics.median(consensus), 3),
            "average_models": round(statistics.fmean(item["model_count"] for item in group), 2),
            "empirical_level": empirical_level,
            "matches_label": empirical_level == level,
        }

    model_difficulty_stats: dict[str, dict[str, Any]] = {}
    for model in active_order:
        model_difficulty_stats[model] = {}
        for level in ("低", "中", "高"):
            values = by_model_difficulty[model].get(level, [])
            model_difficulty_stats[model][level] = {
                "count": len(values),
                "mean_score": None if not values else round(statistics.fmean(values), 3),
            }

    absolute_mismatches = [
        {
            "labeled_level": level,
            "mean_score": stats["mean_score"],
            "empirical_level": stats["empirical_level"],
        }
        for level, stats in difficulty_stats.items()
        if not stats["matches_label"]
    ]
    absolute_status = "无法判断"
    if difficulty_stats:
        absolute_status = "分级匹配" if not absolute_mismatches else "部分不匹配"
    if absolute_mismatches:
        mismatch_text = "；".join(
            f"标注{item['labeled_level']}（均分 {item['mean_score']:.3f}）实测为{item['empirical_level']}"
            for item in absolute_mismatches
        )
        add_issue(
            issues,
            "警告",
            "实测难度分级",
            f"按当前经验分层（均分≥{empirical_low_score_minimum:.2f}=低，"
            f"{empirical_high_score_maximum:.2f}≤均分<{empirical_low_score_minimum:.2f}=中，"
            f"均分<{empirical_high_score_maximum:.2f}=高），标签与 Judge 实测分级不一致：{mismatch_text}。",
            sheet=sheet,
            field="capability(难度) / 模型 score",
        )

    difficulty_status = "无法判断"
    gaps: dict[str, float] = {}
    if all(level in difficulty_stats for level in ("低", "中", "高")):
        low_mean = difficulty_stats["低"]["mean_score"]
        middle_mean = difficulty_stats["中"]["mean_score"]
        high_mean = difficulty_stats["高"]["mean_score"]
        low_middle_gap = low_mean - middle_mean
        middle_high_gap = middle_mean - high_mean
        gaps = {
            "低-中": round(low_middle_gap, 3),
            "中-高": round(middle_high_gap, 3),
            "低-高": round(low_mean - high_mean, 3),
        }
        score_sequence = f"低 {low_mean:.3f}、中 {middle_mean:.3f}、高 {high_mean:.3f}"
        if low_middle_gap < 0 or middle_high_gap < 0:
            difficulty_status = "出现倒挂"
            add_issue(
                issues,
                "警告",
                "实测难度区分",
                f"Judge 实测均分未呈现低≥中≥高（{score_sequence}）。高难题得分反而高于较低难度题，题目难度标签或题型设计需要复核。",
                sheet=sheet,
                field="capability(难度) / 模型 score",
            )
        elif low_middle_gap < minimum_difficulty_gap or middle_high_gap < minimum_difficulty_gap:
            difficulty_status = "区分偏弱"
            add_issue(
                issues,
                "警告",
                "实测难度区分",
                f"Judge 实测均分虽呈低≥中≥高，但相邻难度差不足 {minimum_difficulty_gap:.2f} 分（{score_sequence}；低-中 {low_middle_gap:.3f}，中-高 {middle_high_gap:.3f}）。难度区分可能偏弱。",
                sheet=sheet,
                field="capability(难度) / 模型 score",
            )
        else:
            difficulty_status = "形成梯度"

    return {
        "available": True,
        "scope": scope_label,
        "models": active_order,
        "model_count": len(active_order),
        "scored_items": len(items),
        "eligible_items": len(eligible),
        "minimum_models_per_item": minimum_models,
        "thresholds": {
            "disagreement_std": disagreement_std,
            "disagreement_range": disagreement_range,
            "minimum_adjacent_difficulty_gap": minimum_difficulty_gap,
            "empirical_low_score_minimum": empirical_low_score_minimum,
            "empirical_high_score_maximum": empirical_high_score_maximum,
            "max_disagreement_cases": max_disagreement_cases,
        },
        "disagreement_count": len(candidates),
        "displayed_disagreement_count": len(disagreements),
        "disagreements": disagreements,
        "difficulty": {
            "status": difficulty_status,
            "absolute_status": absolute_status,
            "absolute_mismatches": absolute_mismatches,
            "levels": difficulty_stats,
            "gaps": gaps,
            "model_levels": model_difficulty_stats,
        },
        "note": "评分诊断只用于筛选人工复核候选。模型分歧可能来自题目、参考答案、评分器或模型能力，不能单独作为删题依据。",
    }


def normalize_numbers(value: Any) -> list[str]:
    text = as_text(value).translate(TIBETAN_DIGITS)
    return re.findall(r"\d+(?:[./-]\d+)*", text)


def extract_options(value: Any) -> list[str]:
    return sorted({match.group(1).translate(str.maketrans("ＡＢＣＤＥＦＧＨ", "ABCDEFGH")).upper() for match in OPTION_RE.finditer(as_text(value))})


def visible_length(value: Any) -> int:
    return sum(1 for char in as_text(value) if not char.isspace() and unicodedata.category(char) != "Mn")


def translation_flags(zh_value: Any, bo_value: Any, field: str) -> list[str]:
    zh = as_text(zh_value)
    bo = as_text(bo_value)
    if re.fullmatch(r"[A-H]", zh, re.I) and re.fullmatch(r"[A-H]", bo, re.I):
        return []
    flags = []
    if dominant_language(zh) not in {"zh", "mixed"}:
        flags.append(f"中文行的 {field} 语言特征异常")
    if dominant_language(bo) not in {"bo", "mixed"}:
        flags.append(f"藏文行的 {field} 语言特征异常")
    zh_numbers, bo_numbers = normalize_numbers(zh), normalize_numbers(bo)
    if Counter(zh_numbers) != Counter(bo_numbers):
        flags.append(f"{field} 中的数字/日期未一一保留：{zh_numbers} / {bo_numbers}")
    zh_options, bo_options = extract_options(zh), extract_options(bo)
    if (zh_options or bo_options) and zh_options != bo_options:
        flags.append(f"{field} 的选项标记不一致：{zh_options} / {bo_options}")
    residue = re.findall(r"[\u3400-\u4DBF\u4E00-\u9FFF]{2,}", bo)
    if residue:
        flags.append(f"藏文 {field} 中残留连续中文：{'、'.join(residue[:4])}")
    zh_len, bo_len = visible_length(zh), visible_length(bo)
    if zh_len and bo_len:
        ratio = bo_len / zh_len
        if ratio < 0.6 or ratio > 8.0:
            flags.append(f"{field} 中藏可见字符比例异常：{ratio:.2f}")
    return flags


def load_reviews(path: Path | None) -> dict[str, dict[str, Any]]:
    if not path:
        return {}
    payload = json.loads(path.read_text(encoding="utf-8"))
    reviews = payload.get("reviews", payload if isinstance(payload, list) else [])
    return {normalize_id(item.get("id")): item for item in reviews if isinstance(item, dict) and item.get("id") is not None}


def select_translation_samples(candidates: list[dict[str, Any]], size: int, seed: int) -> list[dict[str, Any]]:
    if size <= 0 or not candidates:
        return []
    rng = random.Random(seed)
    buckets: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for candidate in candidates:
        buckets[candidate["difficulty"]].append(candidate)
    for bucket in buckets.values():
        rng.shuffle(bucket)
        bucket.sort(key=lambda item: bool(item["automated_flags"]), reverse=True)
    order = [level for level in ("低", "中", "高", "未识别") if buckets[level]]
    selected = []
    while len(selected) < min(size, len(candidates)) and order:
        remaining = []
        for level in order:
            if buckets[level] and len(selected) < size:
                selected.append(buckets[level].pop(0))
            if buckets[level]:
                remaining.append(level)
        order = remaining
    return selected


def audit_translation(
    sheet: str,
    pairs: list[dict[str, Any]],
    header_map: dict[str, int],
    issues: list[dict[str, Any]],
    sample_size: int,
    seed: int,
    reviews: dict[str, dict[str, Any]],
) -> list[dict[str, Any]]:
    candidates = []
    has_question = "question" in header_map
    reference_header = reference_header_for_audit(header_map)
    has_reference = reference_header is not None
    for pair in pairs:
        zh, bo, item_id = pair["zh"], pair["bo"], pair["id"]
        zh_q, bo_q = get_value(zh, header_map, "question"), get_value(bo, header_map, "question")
        zh_r = get_value(zh, header_map, reference_header) if reference_header else None
        bo_r = get_value(bo, header_map, reference_header) if reference_header else None
        flags = []
        if has_question:
            flags.extend(translation_flags(zh_q, bo_q, "question"))
        if has_reference:
            flags.extend(translation_flags(zh_r, bo_r, "reference"))
        for flag in flags:
            add_issue(issues, "警告", "翻译对齐", flag, sheet=sheet, excel_row=f"{zh['excel_row']}-{bo['excel_row']}", item_id=item_id)
        review = reviews.get(item_id, {})
        candidates.append(
            {
                "id": item_id,
                "difficulty": extract_difficulty(get_value(zh, header_map, "capability(难度)")),
                "zh_excel_row": zh["excel_row"],
                "bo_excel_row": bo["excel_row"],
                "zh_question": as_text(zh_q),
                "bo_question": as_text(bo_q),
                "zh_reference": as_text(zh_r),
                "bo_reference": as_text(bo_r),
                "automated_flags": flags,
                "question_verdict": review.get("question_verdict", "待语义复核"),
                "reference_verdict": review.get("reference_verdict", "待语义复核" if has_reference else "不可检查（缺少标准列）"),
                "notes": review.get("notes", ""),
            }
        )
    return select_translation_samples(candidates, sample_size, seed)


def e(value: Any) -> str:
    return html.escape(as_text(value), quote=True)


def format_multiline(value: Any) -> str:
    return e(value).replace("\n", "<br>")


def render_report(report: dict[str, Any]) -> str:
    summary = report["summary"]
    status_class = "bad" if summary["errors"] else "warn" if summary["warnings"] else "good"
    status_text = "发现错误" if summary["errors"] else "需要复核" if summary["warnings"] else "检查通过"
    grouped_issues: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for issue in report["issues"][:800]:
        grouped_issues[issue["category"]].append(issue)
    issue_groups = []
    for category, cases in grouped_issues.items():
        severity_counts = Counter(case["severity"] for case in cases)
        severity_summary = " ".join(
            f"<span class='badge {e(level)}'>{e(level)} {severity_counts[level]}</span>"
            for level in ("错误", "警告", "提示") if severity_counts[level]
        )
        rows = []
        for issue in cases:
            rows.append(
                "<tr>"
                f"<td><span class='badge {e(issue['severity'])}'>{e(issue['severity'])}</span></td>"
                f"<td>{e(issue['sheet'])}</td><td>{e(issue['excel_row'])}</td><td>{e(issue['id'])}</td>"
                f"<td>{e(issue['field'])}</td><td>{e(issue['message'])}</td><td>{e(issue['excerpt'])}</td>"
                "</tr>"
            )
        issue_groups.append(
            f"<details class='issue-group'><summary><span class='chevron'>›</span><strong>{e(category)}</strong>"
            f"<span class='case-count'>{len(cases)} 个 case</span><span class='severity-summary'>{severity_summary}</span></summary>"
            f"<div class='issue-body'><div class='table-wrap'><table><thead><tr><th>级别</th><th>工作表</th><th>Excel 行</th><th>id</th><th>字段</th><th>说明</th><th>内容片段</th></tr></thead>"
            f"<tbody>{''.join(rows)}</tbody></table></div></div></details>"
        )
    if not issue_groups:
        issue_groups.append("<div class='empty'>本次所选检查未发现问题。</div>")

    issue_categories = set(grouped_issues)
    passed_items = [f"已采用“{report['schema_label']}”口径检查。"]
    if "表头" not in issue_categories:
        passed_items.append("表头符合当前数据口径；reference 与 reference（参考答案）均被接受。")
    if report.get("layout_mode") == "single":
        if not ({"id 唯一性", "语言特征"} & issue_categories):
            passed_items.append(f"{summary['unique_ids']} 条单语数据的 id 唯一，题目语言特征正常。")
    elif not ({"中藏配对", "语言顺序"} & issue_categories):
        passed_items.append(f"{summary['valid_pairs']} 组中藏数据均完成相邻配对，中文在前、藏文在后。")
    if not ({"必填字段", "内容缺失"} & issue_categories):
        passed_items.append("当前口径要求的基础字段未发现空值。")
    if report.get("schema_mode") == "translation":
        passed_items.append("31 列评测表头、难度列和模型结果列均按可选项处理。")
    score_diagnostics = report.get("score_diagnostics")
    if score_diagnostics and score_diagnostics.get("available"):
        score_difficulty = score_diagnostics.get("difficulty", {})
        difficulty_status = score_difficulty.get("status")
        absolute_status = score_difficulty.get("absolute_status")
        if difficulty_status == "形成梯度":
            passed_items.append("Judge 实测均分呈低≥中≥高，且相邻档位达到当前区分阈值。")
        if absolute_status == "分级匹配":
            passed_items.append("各难度档位均分落入当前约定的绝对分数区间。")
        if score_diagnostics.get("disagreement_count") == 0:
            passed_items.append("未发现达到当前阈值的跨模型同题评分分歧。")
    passed_html = "".join(f"<li>{e(item)}</li>" for item in passed_items)

    review_items = []
    for category, cases in grouped_issues.items():
        counts = Counter(case["severity"] for case in cases)
        labels = []
        if counts["错误"]:
            labels.append(f"{counts['错误']} 个错误")
        if counts["警告"]:
            labels.append(f"{counts['警告']} 个复核提醒")
        if counts["提示"]:
            labels.append(f"{counts['提示']} 个提示")
        review_items.append(f"{category}：{'，'.join(labels)}。具体 case 见下方折叠项。")
    if not review_items:
        review_items.append("未发现不符合项或复核提醒。")
    review_html = "".join(f"<li>{e(item)}</li>" for item in review_items)
    optional_note = ""
    difficulty = report.get("difficulty")
    if difficulty and not difficulty.get("stats"):
        optional_note = f"<p class='optional-note'><b>可选检查：</b>{e(difficulty.get('screening_note', ''))}</p>"
    if score_diagnostics and not score_diagnostics.get("available"):
        optional_note += f"<p class='optional-note'><b>评分检查：</b>{e(score_diagnostics.get('note', ''))}</p>"
    overview_html = f"""<section><h2>检查结论</h2><div class="result-grid">
    <div class="result-column pass"><h3>符合当前口径</h3><ul>{passed_html}</ul></div>
    <div class="result-column review"><h3>不符合或需要复核</h3><ul>{review_html}</ul></div>
    </div>{optional_note}</section>"""

    difficulty_html = ""
    if difficulty:
        rows = []
        for level in ("低", "中", "高", "未识别"):
            stats = difficulty.get("stats", {}).get(level)
            if not stats:
                continue
            expected = difficulty.get("expected_counts", {}).get(level, "未设置")
            rows.append(f"<tr><td>{e(level)}</td><td>{stats['count']}</td><td>{e(expected)}</td><td>{stats['median_question_chars']}</td><td>{stats['median_reference_chars']}</td><td>{stats['median_screening_score']}</td></tr>")
        difficulty_html = f"""
        <section>
          <h2>难度分布与筛查信号</h2>
          <p class="note">{e(difficulty['screening_note'])}</p>
          <div class="table-wrap"><table><thead><tr><th>难度</th><th>题量（按 id）</th><th>期望题量</th><th>题目字符中位数</th><th>答案字符中位数</th><th>复杂度筛查中位数</th></tr></thead><tbody>{''.join(rows)}</tbody></table></div>
        </section>"""

    scoring_html = ""
    if score_diagnostics:
        if not score_diagnostics.get("available"):
            scoring_html = f"""
            <section><h2>Judge 评分异常诊断</h2>
              <p class="note">{e(score_diagnostics.get('note', ''))}</p>
            </section>"""
        else:
            level_rows = []
            for level in ("低", "中", "高"):
                stats = score_diagnostics.get("difficulty", {}).get("levels", {}).get(level)
                if not stats:
                    continue
                level_rows.append(
                    f"<tr><td>{e(level)}</td><td>{stats['count']}</td><td>{stats['mean_score']:.3f}</td>"
                    f"<td>{stats['median_score']:.3f}</td><td>{e(stats.get('empirical_level', '—'))}</td>"
                    f"<td>{'是' if stats.get('matches_label') else '否'}</td><td>{stats['average_models']:.2f}</td></tr>"
                )
            model_rows = []
            for model in score_diagnostics.get("models", []):
                cells = []
                for level in ("低", "中", "高"):
                    model_stats = score_diagnostics.get("difficulty", {}).get("model_levels", {}).get(model, {}).get(level, {})
                    mean_score = model_stats.get("mean_score")
                    count = model_stats.get("count", 0)
                    value = "—" if mean_score is None else f"{mean_score:.3f}"
                    cells.append(f"<td><b>{value}</b><small>{count} 题</small></td>")
                model_rows.append(f"<tr><td>{e(model)}</td>{''.join(cells)}</tr>")
            gaps = score_diagnostics.get("difficulty", {}).get("gaps", {})
            gap_text = "；".join(f"{key} {value:+.3f}" for key, value in gaps.items()) or "难度标签或有效分数不足，无法计算"
            status = score_diagnostics.get("difficulty", {}).get("status", "无法判断")
            absolute_status = score_diagnostics.get("difficulty", {}).get("absolute_status", "无法判断")
            thresholds = score_diagnostics.get("thresholds", {})
            low_minimum = thresholds.get("empirical_low_score_minimum", 4.0)
            high_maximum = thresholds.get("empirical_high_score_maximum", 3.0)
            scoring_html = f"""
            <section><h2>Judge 评分异常诊断</h2>
              <p class="note warning-note">{e(score_diagnostics.get('note', ''))}</p>
              <div class="score-kpis">
                <div><b>{score_diagnostics.get('model_count', 0)}</b><span>有分模型</span></div>
                <div><b>{score_diagnostics.get('scored_items', 0)}</b><span>有分题目</span></div>
                <div><b>{score_diagnostics.get('eligible_items', 0)}</b><span>满足最少模型数</span></div>
                <div><b>{score_diagnostics.get('disagreement_count', 0)}</b><span>高分歧候选</span></div>
              </div>
              <h3 class="score-heading">相对难度梯度：{e(status)}；绝对难度分级：{e(absolute_status)}</h3>
              <p class="note">统计范围：{e(score_diagnostics.get('scope', ''))}；分差为前一档均分减后一档均分，正数表示难度增加后得分下降。{e(gap_text)}</p>
              <p class="note">绝对分层口径：均分 ≥ {low_minimum:.2f} 为低难度，{high_maximum:.2f} ≤ 均分 &lt; {low_minimum:.2f} 为中难度，均分 &lt; {high_maximum:.2f} 为高难度。</p>
              <div class="table-wrap"><table><thead><tr><th>标注难度</th><th>有效题数</th><th>题目级模型均分</th><th>中位数</th><th>实测分级</th><th>匹配标签</th><th>每题平均有分模型数</th></tr></thead><tbody>{''.join(level_rows)}</tbody></table></div>
              <details class="issue-group"><summary><span class="chevron">›</span><strong>查看各模型的低 / 中 / 高难度均分</strong></summary>
                <div class="issue-body"><div class="table-wrap"><table><thead><tr><th>模型</th><th>低</th><th>中</th><th>高</th></tr></thead><tbody>{''.join(model_rows)}</tbody></table></div></div>
              </details>
              <p class="note">高分歧阈值：同题至少 {score_diagnostics.get('minimum_models_per_item', 0)} 个有效模型，标准差 ≥ {thresholds.get('disagreement_std', 0):.2f} 且极差 ≥ {thresholds.get('disagreement_range', 0):.2f}。具体题目已归入下方“跨模型评分分歧”折叠项。</p>
            </section>"""

    samples_html = ""
    samples = report.get("translation_samples", [])
    if samples:
        blocks = []
        for sample in samples:
            flags = "；".join(sample["automated_flags"]) if sample["automated_flags"] else "自动对齐检查未发现异常"
            flag_count = len(sample["automated_flags"])
            flag_label = f"{flag_count} 条自动提醒" if flag_count else "自动检查无异常"
            blocks.append(
                f"""<details class="issue-group sample-group"><summary><span class="chevron">›</span><strong>id {e(sample['id'])}</strong>
                <span class="case-count">中文行 {sample['zh_excel_row']} / 藏文行 {sample['bo_excel_row']}</span><span class="sample-status">{e(flag_label)}</span></summary>
                <div class="sample-body">
                <div class="pair-grid"><div><h3>中文题目</h3><p>{format_multiline(sample['zh_question'])}</p></div><div><h3>藏文题目</h3><p>{format_multiline(sample['bo_question'])}</p></div><div><h3>中文参考答案</h3><p>{format_multiline(sample['zh_reference'])}</p></div><div><h3>藏文参考答案</h3><p>{format_multiline(sample['bo_reference'])}</p></div></div>
                <p><b>自动检查：</b>{e(flags)}</p><p><b>语义复核：</b>题目 {e(sample['question_verdict'])}；参考答案 {e(sample['reference_verdict'])}</p>
                <p><b>备注：</b>{e(sample['notes']) or '—'}</p>
                </div></details>"""
            )
        samples_html = f"""<section><h2>藏文翻译抽查样本</h2><p class="note warning-note">样本默认收起。点击 id 查看中藏题目、参考答案和自动检查结果；翻译是否正确仍需语义复核。</p>{''.join(blocks)}</section>"""

    truncated_note = "" if len(report["issues"]) <= 800 else f"<p class='note'>HTML 仅展示前 800 条问题；完整 {len(report['issues'])} 条请查看 JSON 报告。</p>"
    item_kpi_value = summary["unique_ids"] if report.get("layout_mode") == "single" else summary["valid_pairs"]
    item_kpi_label = "单语题目" if report.get("layout_mode") == "single" else "有效中藏对"
    return f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>藏文双语数据集检查报告</title>
<style>
:root{{--ink:#172033;--muted:#5f6b7a;--line:#dce3ec;--blue:#2463eb;--green:#16865c;--orange:#c36a09;--red:#c3362b;--soft:#f5f7fb}}
*{{box-sizing:border-box}}body{{margin:0;background:var(--soft);color:var(--ink);font:15px/1.65 -apple-system,BlinkMacSystemFont,"Segoe UI","Noto Sans CJK SC","Microsoft YaHei",sans-serif;letter-spacing:0}}
header{{background:#fff;border-bottom:1px solid var(--line);padding:34px max(28px,calc((100vw - 1380px)/2)) 28px}}h1{{margin:0 0 8px;font-size:30px}}header p{{margin:4px 0;color:var(--muted);word-break:break-all}}
main{{max-width:1380px;margin:24px auto 60px;padding:0 28px}}section{{background:#fff;border:1px solid var(--line);border-radius:6px;padding:24px;margin:18px 0}}h2{{font-size:21px;margin:0 0 16px;border-left:4px solid var(--blue);padding-left:10px}}h3{{font-size:14px;margin:0 0 6px;color:var(--muted)}}
.kpis{{display:grid;grid-template-columns:repeat(6,minmax(120px,1fr));gap:12px;margin:18px 0}}.kpi{{background:#fff;border:1px solid var(--line);border-radius:6px;padding:16px}}.kpi b{{display:block;font-size:25px}}.kpi span{{color:var(--muted)}}.kpi.good{{border-top:4px solid var(--green)}}.kpi.warn{{border-top:4px solid var(--orange)}}.kpi.bad{{border-top:4px solid var(--red)}}
.table-wrap{{overflow:auto;border:1px solid var(--line)}}table{{border-collapse:collapse;width:100%;min-width:900px}}th,td{{padding:10px 12px;border-bottom:1px solid var(--line);vertical-align:top;text-align:left}}th{{background:#edf3ff;position:sticky;top:0}}td{{max-width:360px;word-break:break-word}}.empty{{text-align:center;color:var(--muted);padding:28px}}
.badge{{display:inline-block;padding:2px 8px;border-radius:999px;font-weight:700;white-space:nowrap}}.badge.错误{{background:#fde8e6;color:var(--red)}}.badge.警告{{background:#fff1dc;color:var(--orange)}}.badge.提示{{background:#e7f0ff;color:#2457a6}}
.note{{color:var(--muted)}}.warning-note{{border-left:4px solid var(--orange);background:#fff8e8;padding:12px 14px;color:#7a4307}}.sample{{border-top:1px solid var(--line);padding:20px 0}}.sample:first-of-type{{border-top:0}}.sample-head{{display:flex;gap:16px;flex-wrap:wrap;margin-bottom:14px}}.sample-head span{{color:var(--muted)}}.pair-grid{{display:grid;grid-template-columns:1fr 1fr;gap:1px;background:var(--line);border:1px solid var(--line)}}.pair-grid>div{{background:#fff;padding:14px}}.pair-grid p{{margin:0;white-space:normal;word-break:break-word}}
.issue-group{{border:1px solid var(--line);border-radius:6px;background:#fff;margin:10px 0;overflow:hidden}}.issue-group summary{{display:flex;align-items:center;gap:10px;padding:14px 16px;cursor:pointer;list-style:none;user-select:none}}.issue-group summary::-webkit-details-marker{{display:none}}.issue-group summary:hover{{background:#f8faff}}.issue-group .chevron{{font-size:24px;line-height:1;color:var(--muted);transition:transform .16s}}.issue-group[open] .chevron{{transform:rotate(90deg)}}.case-count{{color:var(--muted)}}.severity-summary{{margin-left:auto;display:flex;gap:6px;flex-wrap:wrap}}.issue-body{{border-top:1px solid var(--line);padding:12px}}.issue-body table{{min-width:820px}}
.result-grid{{display:grid;grid-template-columns:1fr 1fr;gap:22px}}.result-column{{padding-left:16px;border-left:4px solid var(--line)}}.result-column.pass{{border-color:var(--green)}}.result-column.review{{border-color:var(--orange)}}.result-column h3{{font-size:17px;color:var(--ink)}}.result-column ul{{margin:8px 0 0;padding-left:20px}}.result-column li{{margin:7px 0}}.optional-note{{margin:18px 0 0;padding:10px 14px;background:#f5f7fb;color:var(--muted)}}.sample-status{{margin-left:auto;color:var(--orange);font-weight:700}}.sample-body{{border-top:1px solid var(--line);padding:14px}}.sample-body>p:last-child{{margin-bottom:0}}
.score-kpis{{display:grid;grid-template-columns:repeat(4,minmax(120px,1fr));gap:10px;margin:14px 0 20px}}.score-kpis>div{{border:1px solid var(--line);border-top:3px solid var(--blue);border-radius:5px;padding:12px}}.score-kpis b{{display:block;font-size:22px}}.score-kpis span,td small{{display:block;color:var(--muted)}}.score-heading{{font-size:17px;color:var(--ink);margin-top:18px}}
@media(max-width:900px){{.kpis,.score-kpis{{grid-template-columns:repeat(2,1fr)}}.pair-grid,.result-grid{{grid-template-columns:1fr}}main{{padding:0 14px}}header{{padding:24px 18px}}.severity-summary,.sample-status{{margin-left:0}}}}
</style></head><body>
<header><h1>藏文数据集检查报告</h1><p><b>检查内容：</b>{e(report['mode_label'])}　<b>数据口径：</b>{e(report['schema_label'])}　<b>数据布局：</b>{e(report['layout_label'])}　<b>状态：</b>{status_text}</p><p><b>源文件：</b>{e(report['source'])}</p><p><b>工作表：</b>{e(report['sheet'])}　<b>生成时间：</b>{e(report['generated_at'])}</p></header>
<main><div class="kpis"><div class="kpi"><b>{summary['data_rows']}</b><span>数据行</span></div><div class="kpi"><b>{summary['unique_ids']}</b><span>唯一 id</span></div><div class="kpi"><b>{item_kpi_value}</b><span>{item_kpi_label}</span></div><div class="kpi {status_class}"><b>{summary['errors']}</b><span>错误</span></div><div class="kpi warn"><b>{summary['warnings']}</b><span>警告</span></div><div class="kpi"><b>{summary['notices']}</b><span>提示</span></div></div>
{overview_html}{difficulty_html}{scoring_html}{samples_html}
<section><h2>问题明细</h2><p class="note">问题已按类别收起。点击任意类别即可查看或隐藏具体 case。</p>{truncated_note}{''.join(issue_groups)}</section>
</main></body></html>"""


def choose_mode(mode: str | None) -> str:
    if mode:
        return mode
    print("请选择检查模式：")
    print("1. 格式与中藏配对")
    print("2. 内容完整性与翻译/回答截断")
    print("3. 难度分布与区分度")
    print("4. 藏文翻译抽查")
    print("5. 综合检查")
    print("6. 模型评分异常与实测难度")
    choice = input("输入 1-6（默认 5）：").strip() or "5"
    mapping = {"1": "format", "2": "completeness", "3": "difficulty", "4": "translation", "5": "all", "6": "scoring"}
    if choice not in mapping:
        raise ValueError("检查模式必须是 1-6。")
    return mapping[choice]


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="检查中藏双语评测数据集，并生成 HTML/JSON 报告。")
    parser.add_argument("input", nargs="?", help="待检查的 .xlsx/.csv/.tsv 文件")
    parser.add_argument("--mode", choices=MODE_LABELS, help="检查模式；不填时显示选择菜单")
    parser.add_argument("--schema-mode", choices=SCHEMA_LABELS, default="auto", help="数据口径：auto 自动识别、full 严格 28/31 列、translation 仅翻译基础列")
    parser.add_argument("--layout-mode", choices=LAYOUT_LABELS, default="auto", help="数据布局：auto 自动识别、bilingual 中藏两行一组、single 单语一行一题")
    parser.add_argument("--sheet", help="指定 Excel 工作表")
    parser.add_argument("--output-dir", help="报告输出目录")
    parser.add_argument("--expected-counts", help="可选，例如：低=50,中=100,高=200")
    parser.add_argument("--sample-size", type=int, default=12, help="翻译抽查样本数，默认 12")
    parser.add_argument("--seed", type=int, default=20260714, help="抽样随机种子")
    parser.add_argument("--review-file", help="语义翻译复核 JSON，用于合并人工/模型判断")
    parser.add_argument("--allow-empty-models", action="store_true", help="允许模型 answer/judge/score 为空")
    parser.add_argument("--score-row", choices=SCORE_ROW_LABELS, default="auto", help="双语表的评分诊断行：auto/zh 使用中文行，bo 使用藏文行；单语表忽略此参数")
    parser.add_argument("--min-score-models", type=int, default=3, help="同题评分诊断所需的最少有效模型数，默认 3")
    parser.add_argument("--score-disagreement-std", type=float, default=1.5, help="同题跨模型分数标准差阈值，默认 1.5")
    parser.add_argument("--score-disagreement-range", type=float, default=3.0, help="同题跨模型分数极差阈值，默认 3.0")
    parser.add_argument("--min-difficulty-score-gap", type=float, default=0.30, help="低-中、中-高实测均分的最小相邻差，默认 0.30")
    parser.add_argument("--empirical-low-score-min", type=float, default=4.0, help="实测低难度的最低 Judge 均分，默认 4.0")
    parser.add_argument("--empirical-high-score-max", type=float, default=3.0, help="实测高难度的 Judge 均分上界（不含），默认 3.0")
    parser.add_argument("--max-score-disagreement-cases", type=int, default=80, help="HTML/JSON 最多列出的高分歧题数，默认 80")
    return parser


def main() -> int:
    args = build_parser().parse_args()
    source_text = args.input or input("请输入数据集路径：").strip()
    source = Path(source_text).expanduser().resolve()
    if not source.exists():
        raise FileNotFoundError(f"文件不存在：{source}")
    mode = choose_mode(args.mode)
    sheet, headers, records = read_tabular(source, args.sheet)
    header_map = first_index(headers)
    schema_mode = resolve_schema_mode(headers, args.schema_mode)
    model_names, expected_headers = resolve_model_profile(headers)
    layout_mode = resolve_layout_mode(records, header_map, args.layout_mode)
    issues: list[dict[str, Any]] = []

    pairs, by_id = build_pairs(records, header_map)
    if mode in {"format", "all"}:
        pairs, by_id = audit_format(sheet, headers, records, header_map, issues, schema_mode, layout_mode, model_names, expected_headers)
    if mode in {"completeness", "all"}:
        audit_completeness(sheet, headers, records, header_map, issues, args.allow_empty_models, schema_mode, model_names, expected_headers)

    difficulty = None
    if mode in {"difficulty", "all"}:
        difficulty_items = pairs
        if layout_mode == "single":
            difficulty_items = [
                {
                    "id": normalize_id(get_value(record, header_map, "id")),
                    "zh": record,
                    "bo": record,
                }
                for record in records
            ]
        difficulty = audit_difficulty(sheet, difficulty_items, header_map, issues, parse_expected_counts(args.expected_counts))

    score_diagnostics = None
    if mode in {"scoring", "difficulty", "all"}:
        if args.min_score_models < 2:
            raise ValueError("min-score-models 至少为 2。")
        if min(args.score_disagreement_std, args.score_disagreement_range, args.min_difficulty_score_gap) < 0:
            raise ValueError("评分诊断阈值不能为负数。")
        if not 0 <= args.empirical_high_score_max < args.empirical_low_score_min <= 5:
            raise ValueError("实测难度分层需满足 0≤高难度上界<低难度下界≤5。")
        if args.max_score_disagreement_cases < 1:
            raise ValueError("max-score-disagreement-cases 至少为 1。")
        selected_records, score_scope = select_score_records(records, pairs, layout_mode, args.score_row)
        score_diagnostics = audit_scoring(
            sheet,
            headers,
            selected_records,
            header_map,
            issues,
            scope_label=score_scope,
            minimum_models=args.min_score_models,
            disagreement_std=args.score_disagreement_std,
            disagreement_range=args.score_disagreement_range,
            minimum_difficulty_gap=args.min_difficulty_score_gap,
            empirical_low_score_minimum=args.empirical_low_score_min,
            empirical_high_score_maximum=args.empirical_high_score_max,
            max_disagreement_cases=args.max_score_disagreement_cases,
        )

    translation_samples: list[dict[str, Any]] = []
    if mode in {"translation", "all"} and layout_mode == "bilingual":
        reviews = load_reviews(Path(args.review_file).expanduser().resolve() if args.review_file else None)
        translation_samples = audit_translation(sheet, pairs, header_map, issues, args.sample_size, args.seed, reviews)

    issues.sort(key=lambda item: (SEVERITY_ORDER.get(item["severity"], 9), item["category"], item["excel_row"], item["field"]))
    severity_counts = Counter(issue["severity"] for issue in issues)
    unique_ids = {normalize_id(get_value(record, header_map, "id")) for record in records if normalize_id(get_value(record, header_map, "id"))}
    report = {
        "source": str(source),
        "sheet": sheet,
        "mode": mode,
        "mode_label": MODE_LABELS[mode],
        "schema_mode": schema_mode,
        "schema_requested": args.schema_mode,
        "schema_label": (
            f"完整评测（{len(expected_headers)} 列，{len(model_names)} 模型）"
            if schema_mode == "full"
            else SCHEMA_LABELS[schema_mode]
        ) + ("（自动识别）" if args.schema_mode == "auto" else ""),
        "layout_mode": layout_mode,
        "layout_requested": args.layout_mode,
        "layout_label": LAYOUT_LABELS[layout_mode] + ("（自动识别）" if args.layout_mode == "auto" else ""),
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "canonical_headers": expected_headers,
        "actual_headers": headers,
        "summary": {
            "data_rows": len(records),
            "unique_ids": len(unique_ids),
            "valid_pairs": len(pairs),
            "errors": severity_counts.get("错误", 0),
            "warnings": severity_counts.get("警告", 0),
            "notices": severity_counts.get("提示", 0),
        },
        "difficulty": difficulty,
        "score_diagnostics": score_diagnostics,
        "translation_samples": translation_samples,
        "issues": issues,
    }

    output_dir = Path(args.output_dir).expanduser().resolve() if args.output_dir else Path.cwd() / "dataset_audit_reports" / source.stem
    output_dir.mkdir(parents=True, exist_ok=True)
    stem = f"{source.stem}_检查报告_{mode}"
    json_path = output_dir / f"{stem}.json"
    html_path = output_dir / f"{stem}.html"
    json_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    html_path.write_text(render_report(report), encoding="utf-8")

    sample_path = None
    if translation_samples:
        sample_path = output_dir / f"{source.stem}_translation_samples.json"
        sample_path.write_text(json.dumps({"source": str(source), "sheet": sheet, "seed": args.seed, "samples": translation_samples}, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"检查完成：{MODE_LABELS[mode]}")
    print(f"HTML：{html_path}")
    print(f"JSON：{json_path}")
    if sample_path:
        print(f"翻译抽样：{sample_path}")
    print(f"错误 {report['summary']['errors']}，警告 {report['summary']['warnings']}，提示 {report['summary']['notices']}")
    return 2 if report["summary"]["errors"] else 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (FileNotFoundError, ValueError, json.JSONDecodeError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        raise SystemExit(2)
