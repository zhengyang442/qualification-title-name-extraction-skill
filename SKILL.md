---
name: qualification-title-name-extraction
description: Extract natural-person names from Chinese qualification-approval or appointment-approval Excel title fields using a multi-module Python pipeline plus Codex/LLM semantic review. Use when the user has Excel files with a 标题 column and wants to append 提取姓名 and 姓名字数, generate risk/review workbooks, apply LLM overrides for none/low/medium and foreign-institution risks, or sample high-risk rows for human audit. This skill is for test-question, research, and rule-validation datasets only; do not use it for commercial, official regulatory, or production decision workflows.
---

# Qualification Title Name Extraction

## Use Boundary

Use this skill only for test questions, research, rule validation, and non-commercial evaluation. Do not use it for commercial services, official financial/regulatory processing, personnel decisions, or production data pipelines.

Only extract from the `标题` column. Do not infer or supplement names from content, licensee/object fields, issuing agency, source URL, document number, province/city columns, or any non-title field.

## Required Inputs

- Excel workbook with a `标题` column.
- Optional external dictionaries in `assets/data/`: administrative regions, institution brands, and position/department terms.
- Optional previous human review or Codex review workbook for override application.

## Core Workflow

1. **Run script extraction**
   - Use `scripts/round3_multimodule_name_extractor.py`.
   - Always pass explicit paths:

```bash
python3 scripts/round3_multimodule_name_extractor.py \
  --input /path/to/input.xlsx \
  --output-dir /path/to/outputs \
  --output-prefix 完整文件_v1
```

2. **Check generated outputs**
   - Result workbook: `{prefix}_姓名提取结果.xlsx`
   - Risk workbook: `{prefix}_高风险人工核查清单.xlsx`
   - Module detail workbook: `{prefix}_模块输出明细.xlsx`
   - Codex review workbook: `{prefix}_Codex待复核清单.xlsx`
   - Quality report: `{prefix}_姓名提取质量报告.md`

3. **Perform Codex/LLM semantic review**
   - Review every `none`, `low`, and `medium` confidence row.
   - Do not review or overwrite `high` rows unless the user explicitly requests a special audit.
   - Review foreign/foreign-funded institution rows and known institution/region residue risks even if the script confidence is high or medium-high.
   - Codex must judge from the title meaning directly; do not use another script to decide the correct name.
   - See `references/llm-review-rules.md`.

4. **Apply filled Codex review overrides**

```bash
python3 scripts/apply_llm_review_overrides.py \
  --result /path/to/{prefix}_姓名提取结果.xlsx \
  --review /path/to/filled_codex_review.xlsx \
  --output /path/to/{prefix}_LLM覆盖后_姓名提取结果.xlsx \
  --detail /path/to/{prefix}_LLM覆盖明细.xlsx
```

5. **Build special LLM review candidates**
   - Use this after the first LLM coverage to catch foreign institutions, mixed institution-event/personnel titles, and known institution/region residue patterns:

```bash
python3 scripts/build_special_llm_review_candidates.py \
  --result /path/to/current_result.xlsx \
  --detail /path/to/{prefix}_模块输出明细.xlsx \
  --output /path/to/{prefix}_外资机构专项LLM复核清单.xlsx
```

   - Fill that workbook by semantic judgment, then apply it with `apply_llm_review_overrides.py`.

6. **Sample for human audit**

```bash
python3 scripts/sample_review_cases.py \
  --detail /path/to/{prefix}_模块输出明细.xlsx \
  --output-dir /path/to/review_batches \
  --master /path/to/review_cases.xlsx \
  --batch-size 50 \
  --source-name "{prefix}_模块输出明细.xlsx" \
  --rule-version "your_rule_version"
```

For large quality checks, make ad hoc 500/1000-row samples from the latest result and include high-risk strata from `references/output-and-qa.md`.

## Extraction Model

The script uses multi-module extraction and fusion:

- Module A: strict title templates.
- Module B: key-interval surname scan.
- Module C: institution/position block stripping.
- Module D: multi-person, `等`, and `同志` handling.
- Fusion: compare module agreement, confidence, conflicts, and risk flags.

Read `references/extraction-rules.md` before editing extraction logic or interpreting module output.

## LLM Review Duties

When doing Codex review:

- Read only the title and existing script/module diagnostics.
- Decide whether the title contains a natural-person name.
- Output blank when it is a company/institution matter with no natural person.
- Preserve English names, Chinese names in parentheses, and mixed English/Chinese forms when the title itself presents them as names.
- For foreign institution titles, distinguish the person before the institution from the institution name, e.g. `颜延 + 法国巴黎银行`, `濮洁 + 星展银行`, `徐道静 + 澳大利亚澳洲联邦银行公众股份有限公司`.
- Never use a script as a substitute for LLM semantic judgment.

## Validation Rules

Before reporting completion:

- Confirm input and output row counts match.
- Confirm the original row order is unchanged.
- Confirm the result workbook only appends `提取姓名` and `姓名字数` to the original table.
- Confirm blank means blank; do not write `标题不含姓名` in `提取姓名`.
- Confirm override details preserve old and new names.
- Confirm quality report and sampling/review files are present when requested.

## References

- Detailed extraction and module rules: `references/extraction-rules.md`
- Codex/LLM judgment rules: `references/llm-review-rules.md`
- Output, QA, and sampling rules: `references/output-and-qa.md`
- Known error patterns and fixes: `references/error-patterns.md`
- Human-facing reuse guide: `README.md`
- Agent-facing execution checklist: `AGENTS.md`
