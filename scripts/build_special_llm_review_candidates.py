#!/usr/bin/env python3
from __future__ import annotations

import argparse
import re
from pathlib import Path

import pandas as pd


FOREIGN_ORG_MARKERS = [
    "澳大利亚", "澳洲", "美国", "英国", "法国", "德国", "日本", "韩国", "新加坡",
    "瑞士", "台湾", "星展", "渣打", "汇丰", "东亚", "恒生", "瑞穗", "三菱",
    "三井", "住友", "摩根", "富邦", "华一", "南洋", "韩亚", "友利", "道富",
    "花旗", "大华", "德意志", "法国外贸", "法国兴业", "巴黎银行",
]

ORG_EVENT_MARKERS = [
    "开业并核准", "开业及核准", "开业暨核准", "开业并", "筹建", "开业",
]

RESIDUAL_MARKERS = [
    "公众", "东北", "黑龙", "齐鲁", "华贵", "利宝", "国富", "长江", "富登",
    "平安健康", "南山人寿", "金汇信托", "营业室", "中支", "大连分公司",
]

REVIEW_COLUMNS = [
    "原始行号", "专项类别", "专项原因", "标题", "脚本提取姓名", "脚本姓名字数",
    "最终置信度", "风险类型", "冲突类型", "模块A提取结果", "模块B提取结果",
    "模块C提取结果", "模块D提取结果", "Codex判断姓名", "Codex判断字数",
    "Codex判断", "Codex理由", "Codex是否覆盖脚本",
]


def clean(value: object) -> str:
    if pd.isna(value):
        return ""
    text = str(value).strip()
    if text.lower() == "nan":
        return ""
    return text


def classify(row: pd.Series) -> tuple[str, str]:
    title = clean(row.get("标题"))
    name = clean(row.get("提取姓名") or row.get("最终融合结果"))
    risk = clean(row.get("风险类型"))
    reasons: list[str] = []
    cats: list[str] = []

    if any(word in title for word in FOREIGN_ORG_MARKERS) and "任职" in title:
        cats.append("外资/外国机构任职")
        reasons.append("标题含外资或外国机构词，容易出现姓名和机构首字粘连")
    if any(word in title for word in ORG_EVENT_MARKERS) and "核准" in title and "任职" in title:
        cats.append("机构事项并核准任职")
        reasons.append("同一标题同时包含机构事项和自然人任职")
    if name and any(word in name for word in RESIDUAL_MARKERS):
        cats.append("姓名疑似机构地名残片")
        reasons.append("脚本姓名命中已知机构/地名残片")
    if any(word in title for word in RESIDUAL_MARKERS) and ("任职" in title or "核准" in title):
        cats.append("标题含高风险机构地名残片")
        reasons.append("标题包含历史误提高频词块")
    if "module_conflict" in risk or "multiple_candidates" in risk:
        cats.append("模块冲突/多候选")
        reasons.append("脚本模块结果不一致或候选竞争")
    if re.search(r"关于核准[\u4e00-\u9fff]{2,4}(法国|德国|美国|日本|韩国|澳大利亚|台湾|东亚|星展|摩根|富邦|渣打|瑞穗)", title):
        cats.append("核准后姓名接外国机构")
        reasons.append("姓名后紧接外国机构名，常见误多取机构首字")

    return "、".join(dict.fromkeys(cats)), "；".join(dict.fromkeys(reasons))


def build_candidates(result_path: Path, detail_path: Path | None, output_path: Path) -> Path:
    result_df = pd.read_excel(result_path)
    if "原始行号" not in result_df.columns:
        result_df.insert(0, "原始行号", range(2, len(result_df) + 2))

    df = result_df.copy()
    if detail_path and detail_path.exists():
        detail_df = pd.read_excel(detail_path)
        keep_cols = [
            "原始行号", "最终置信度", "风险类型", "冲突类型",
            "模块A提取结果", "模块B提取结果", "模块C提取结果", "模块D提取结果",
        ]
        keep_cols = [col for col in keep_cols if col in detail_df.columns]
        df = df.merge(detail_df[keep_cols], on="原始行号", how="left", suffixes=("", "_模块明细"))

    classified = df.apply(classify, axis=1, result_type="expand")
    df["专项类别"] = classified[0]
    df["专项原因"] = classified[1]
    out = df[df["专项类别"].astype(str).str.len() > 0].copy()

    if "提取姓名" not in out.columns and "最终融合结果" in out.columns:
        out["提取姓名"] = out["最终融合结果"]
    if "姓名字数" not in out.columns:
        out["姓名字数"] = ""

    rename = {"提取姓名": "脚本提取姓名", "姓名字数": "脚本姓名字数"}
    out = out.rename(columns=rename)
    for col in REVIEW_COLUMNS:
        if col not in out.columns:
            out[col] = ""
    out = out[REVIEW_COLUMNS].sort_values(["专项类别", "原始行号"])
    output_path.parent.mkdir(parents=True, exist_ok=True)
    out.to_excel(output_path, index=False)
    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Build special LLM review candidates for foreign/institution residue risks.")
    parser.add_argument("--result", type=Path, required=True)
    parser.add_argument("--detail", type=Path)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    path = build_candidates(args.result, args.detail, args.output)
    print(path)


if __name__ == "__main__":
    main()
