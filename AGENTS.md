# Agent Instructions

This skill is only for test-question, research, and rule-validation datasets. Commercial, official regulatory, personnel, or production use is prohibited.

## Required Behavior

- Use only the `标题` field for name extraction and LLM judgment.
- Preserve original rows, order, columns, and values.
- Append only `提取姓名` and `姓名字数` to the final result table.
- Keep final no-name cells blank.
- Produce traceable side files: risk list, module detail, Codex review list, override detail, special review list, QA report, and samples when requested.

## Execution Order

1. Read `SKILL.md`.
2. Read `references/extraction-rules.md` before modifying or explaining script rules.
3. Run `scripts/round3_multimodule_name_extractor.py` with explicit paths.
4. Read `references/llm-review-rules.md` before filling any Codex review workbook.
5. Fill every `none`, `low`, and `medium` row by semantic judgment.
6. Apply filled decisions with `scripts/apply_llm_review_overrides.py`.
7. Generate special candidates with `scripts/build_special_llm_review_candidates.py`.
8. Semantically review foreign/institution special candidates and apply those overrides.
9. Read `references/output-and-qa.md` before reporting final status.
10. Sample risky rows for human audit when requested.

## LLM Review Prohibition

Do not use scripts to decide the final name during Codex review. Scripts may prepare rows and apply already-filled decisions, but the decision must come from reading and understanding each title.

## Common Special Cases

- `开业并核准杜振亮任职资格` -> `杜振亮`.
- `徐道静澳大利亚澳洲联邦银行公众股份有限公司` -> `徐道静`.
- `颜延法国巴黎银行` -> `颜延`.
- `濮洁星展银行` -> `濮洁`.
- `陈萍东亚银行` -> `陈萍`.
- `关于黄岩任职资格的批复` -> `黄岩`.

If a reviewed row conflicts with script output, fill the Codex review columns and set `Codex是否覆盖脚本` to `是`.
