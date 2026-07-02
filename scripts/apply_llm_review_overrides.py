#!/usr/bin/env python3
from __future__ import annotations

import argparse
import shutil
import sys
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parents[0]
for path in (SCRIPT_DIR, PROJECT_ROOT):
    if str(path) not in sys.path:
        sys.path.insert(0, str(path))

import round3_multimodule_name_extractor as extractor


DEFAULT_RESULT = Path("/Users/qinzhengyang/Documents/姓名抽取测试/outputs/round3_full_name_extraction_v10/完整文件_v10_姓名提取结果.xlsx")
DEFAULT_REVIEW = Path("/Users/qinzhengyang/Documents/姓名抽取测试/outputs/round3_full_name_extraction_v10/完整文件_v10_Codex待复核清单.xlsx")
DEFAULT_OUTPUT = Path("/Users/qinzhengyang/Documents/姓名抽取测试/outputs/round3_full_name_extraction_v10/完整文件_v10_Codex覆盖后_姓名提取结果.xlsx")
DEFAULT_DETAIL = Path("/Users/qinzhengyang/Documents/姓名抽取测试/outputs/round3_full_name_extraction_v10/完整文件_v10_Codex覆盖明细.xlsx")


def clean_cell(value: Any) -> str:
    if pd.isna(value):
        return ""
    text = str(value).strip()
    if text.lower() == "nan" or text in {"0", "0.0", "标题不含姓名"}:
        return ""
    return text.replace("，", "、").replace(",", "、")


def should_override(row: pd.Series) -> bool:
    flag = clean_cell(row.get("Codex是否覆盖脚本"))
    decision = clean_cell(row.get("Codex判断"))
    name = clean_cell(row.get("Codex判断姓名"))
    if flag in {"是", "yes", "YES", "true", "True", "1", "覆盖"}:
        return True
    if name:
        return True
    if decision in {"无姓名", "无", "没有姓名", "不含姓名"}:
        return True
    return False


def apply_overrides(result_path: Path, review_path: Path, output_path: Path, detail_path: Path) -> tuple[Path, Path, int]:
    review_df = pd.read_excel(review_path)
    required = {"原始行号", "Codex判断姓名"}
    missing = required - set(review_df.columns)
    if missing:
        raise ValueError(f"Codex复核表缺少必要列: {sorted(missing)}")

    overrides = review_df[review_df.apply(should_override, axis=1)].copy()
    if overrides.empty:
        raise ValueError("Codex复核表中没有可覆盖的行；请先填写 Codex判断姓名 或 Codex是否覆盖脚本。")
    overrides["原始行号"] = overrides["原始行号"].astype(int)
    overrides["覆盖姓名"] = overrides["Codex判断姓名"].apply(clean_cell)
    overrides["覆盖字数"] = overrides["覆盖姓名"].apply(
        lambda value: extractor.calculate_name_lengths(value.split("、") if value else [])
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(result_path, output_path)
    wb = load_workbook(output_path)
    ws = wb.worksheets[0]

    headers = {str(cell.value): idx for idx, cell in enumerate(ws[1], start=1)}
    name_col = headers.get(extractor.EXTRACTED_NAME_COL)
    length_col = headers.get(extractor.NAME_LENGTH_COL)
    if not name_col or not length_col:
        raise ValueError("结果文件缺少“提取姓名”或“姓名字数”列。")

    max_row = ws.max_row
    applied = 0
    detail_rows: list[dict[str, Any]] = []
    for _, row in overrides.iterrows():
        excel_row = int(row["原始行号"])
        if excel_row < 2 or excel_row > max_row:
            raise ValueError(f"原始行号越界: {excel_row}")
        old_name = ws.cell(row=excel_row, column=name_col).value
        old_length = ws.cell(row=excel_row, column=length_col).value
        new_name = row["覆盖姓名"]
        new_length = row["覆盖字数"]
        ws.cell(row=excel_row, column=name_col, value=new_name)
        ws.cell(row=excel_row, column=length_col, value=new_length)
        applied += 1
        detail_rows.append(
            {
                "原始行号": excel_row,
                "标题": row.get("标题", ""),
                "脚本姓名": old_name,
                "脚本字数": old_length,
                "Codex覆盖姓名": new_name,
                "Codex覆盖字数": new_length,
                "Codex判断": row.get("Codex判断", ""),
                "Codex理由": row.get("Codex理由", ""),
            }
        )

    wb.save(output_path)
    pd.DataFrame(detail_rows).to_excel(detail_path, index=False)
    return output_path, detail_path, applied


def main() -> None:
    parser = argparse.ArgumentParser(description="Apply filled Codex review decisions to extraction result workbook.")
    parser.add_argument("--result", type=Path, default=DEFAULT_RESULT)
    parser.add_argument("--review", type=Path, default=DEFAULT_REVIEW)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--detail", type=Path, default=DEFAULT_DETAIL)
    args = parser.parse_args()
    output, detail, applied = apply_overrides(args.result, args.review, args.output, args.detail)
    print(output)
    print(detail)
    print(f"applied={applied}")


if __name__ == "__main__":
    main()
