#!/usr/bin/env python3
from __future__ import annotations

import argparse
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))


DEFAULT_DETAIL = Path("/Users/qinzhengyang/Documents/姓名抽取测试/outputs/round3_full_name_extraction/完整文件_模块输出明细.xlsx")
DEFAULT_OUTPUT_DIR = Path("/Users/qinzhengyang/Documents/姓名抽取测试/outputs/review_batches")
DEFAULT_MASTER = Path("/Users/qinzhengyang/Documents/姓名抽取测试/review_cases/姓名抽取人工标注案例.xlsx")

REVIEW_COLUMNS = [
    "case_id",
    "批次",
    "来源文件",
    "原始行号",
    "标题",
    "标准化标题",
    "当前提取姓名",
    "当前姓名字数",
    "模块A结果",
    "模块B结果",
    "模块C结果",
    "模块D结果",
    "当前风险类型",
    "当前置信度",
    "冲突类型",
    "建议核查原因",
    "抽样类别",
    "人工判断姓名",
    "人工判断字数",
    "人工结论",
    "错误类型",
    "备注",
    "规则版本",
    "创建时间",
]


def risk_score(row: pd.Series) -> int:
    risk = str(row.get("风险类型", "") or "")
    title = str(row.get("标题", "") or "")
    final_name = str(row.get("最终融合结果", "") or "")
    score = 0
    weights = {
        "module_conflict_unresolved": 100,
        "module_conflict_resolved_by_superset": 92,
        "multiple_candidates": 90,
        "single_low_reliability_module": 85,
        "single_module_hit": 80,
        "final_contains_org_word": 78,
        "final_contains_position_word": 78,
        "invalid_surname": 75,
        "five_or_more_char_name": 70,
        "four_char_name": 65,
        "english_name": 62,
        "middle_dot_name": 60,
        "contains_deng": 58,
        "contains_multi_separator": 55,
        "empty_but_suspicious": 54,
        "org_name_concatenated": 35,
        "position_name_concatenated": 30,
    }
    for key, weight in weights.items():
        if key in risk:
            score += weight
    if "、" in final_name:
        score += 35
    if "等" in title:
        score += 20
    if any(token in title for token in ["和", "及", "与", "、"]):
        score += 15
    if final_name in {"", "标题不含姓名", "nan"}:
        score += 12
    return score


def category(row: pd.Series) -> str:
    risk = str(row.get("风险类型", "") or "")
    title = str(row.get("标题", "") or "")
    final_name = str(row.get("最终融合结果", "") or "")
    if "module_conflict" in risk or "multiple_candidates" in risk:
        return "模块冲突/多候选"
    if "english_name" in risk:
        return "英文名"
    if "five_or_more_char_name" in risk or "middle_dot_name" in risk:
        return "长姓名/少数民族"
    if "four_char_name" in risk or "invalid_surname" in risk:
        return "四字/罕见姓"
    if "等" in title or "contains_deng" in risk:
        return "等字"
    if any(token in title for token in ["和", "及", "与", "、"]) or "、" in final_name:
        return "多人/连接词"
    if final_name in {"", "标题不含姓名", "nan"}:
        return "空值/不含姓名"
    return "机构姓名连写/其他"


def next_batch_id(output_dir: Path) -> str:
    output_dir.mkdir(parents=True, exist_ok=True)
    existing = sorted(output_dir.glob("review_batch_*.xlsx"))
    if not existing:
        return "001"
    nums = []
    for path in existing:
        stem = path.stem.replace("review_batch_", "")
        if stem.isdigit():
            nums.append(int(stem))
    return f"{(max(nums) if nums else 0) + 1:03d}"


def build_review_batch(detail_path: Path, output_dir: Path, master_path: Path, batch_size: int, source_name: str, rule_version: str) -> Path:
    df = pd.read_excel(detail_path)
    df["_score"] = df.apply(risk_score, axis=1)
    df["_category"] = df.apply(category, axis=1)

    if master_path.exists():
        master = pd.read_excel(master_path)
        seen = set(master["标题"].dropna().astype(str)) if "标题" in master.columns else set()
        df = df[~df["标题"].astype(str).isin(seen)].copy()

    categories = [
        ("模块冲突/多候选", 18),
        ("英文名", 6),
        ("长姓名/少数民族", 6),
        ("四字/罕见姓", 6),
        ("多人/连接词", 5),
        ("等字", 4),
        ("空值/不含姓名", 3),
        ("机构姓名连写/其他", 2),
    ]
    selected_parts: list[pd.DataFrame] = []
    selected_indexes: set[int] = set()
    for cat, quota in categories:
        subset = df[df["_category"] == cat].sort_values(["_score", "原始行号"], ascending=[False, True])
        subset = subset[~subset.index.isin(selected_indexes)].head(quota)
        selected_parts.append(subset)
        selected_indexes.update(subset.index.tolist())

    selected = pd.concat(selected_parts, ignore_index=False) if selected_parts else pd.DataFrame()
    if len(selected) < batch_size:
        remainder = df[~df.index.isin(selected_indexes)].sort_values(["_score", "原始行号"], ascending=[False, True])
        selected = pd.concat([selected, remainder.head(batch_size - len(selected))], ignore_index=False)
    selected = selected.sort_values(["_score", "原始行号"], ascending=[False, True]).head(batch_size).copy()

    batch_id = next_batch_id(output_dir)
    created_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    output = pd.DataFrame(
        {
            "case_id": [f"B{batch_id}-{i + 1:03d}" for i in range(len(selected))],
            "批次": f"review_batch_{batch_id}",
            "来源文件": source_name,
            "原始行号": selected["原始行号"],
            "标题": selected["标题"],
            "标准化标题": selected["标准化标题"],
            "当前提取姓名": selected["最终融合结果"],
            "当前姓名字数": selected["姓名字数"],
            "模块A结果": selected["模块A提取结果"],
            "模块B结果": selected["模块B提取结果"],
            "模块C结果": selected["模块C提取结果"],
            "模块D结果": selected["模块D提取结果"],
            "当前风险类型": selected["风险类型"],
            "当前置信度": selected["最终置信度"],
            "冲突类型": selected["冲突类型"],
            "建议核查原因": selected["建议人工核查重点"],
            "抽样类别": selected["_category"],
            "人工判断姓名": "",
            "人工判断字数": "",
            "人工结论": "",
            "错误类型": "",
            "备注": "",
            "规则版本": rule_version,
            "创建时间": created_at,
        }
    )
    output = output[REVIEW_COLUMNS]

    output_path = output_dir / f"review_batch_{batch_id}.xlsx"
    output.to_excel(output_path, index=False)

    if master_path.exists():
        master = pd.read_excel(master_path)
        merged = pd.concat([master, output], ignore_index=True)
    else:
        master_path.parent.mkdir(parents=True, exist_ok=True)
        merged = output.copy()
    merged.to_excel(master_path, index=False)
    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Sample high-value review cases from module detail output.")
    parser.add_argument("--detail", type=Path, default=DEFAULT_DETAIL)
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT_DIR)
    parser.add_argument("--master", type=Path, default=DEFAULT_MASTER)
    parser.add_argument("--batch-size", type=int, default=50)
    parser.add_argument("--source-name", default="完整文件_模块输出明细.xlsx")
    parser.add_argument("--rule-version", default="round3_v8_subject_block_core")
    args = parser.parse_args()
    path = build_review_batch(args.detail, args.output_dir, args.master, args.batch_size, args.source_name, args.rule_version)
    print(path)


if __name__ == "__main__":
    main()
