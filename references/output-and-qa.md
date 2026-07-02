# Output And QA

## Non-commercial Boundary

This workflow is only for test-question, research, and rule-validation datasets. It is prohibited for commercial, official regulatory, personnel, or production decision use.

## Result Workbook Requirements

The final result workbook must:

- Preserve original row count.
- Preserve original row order.
- Preserve all original columns and values.
- Append only `提取姓名` and `姓名字数` to the original table.
- Not split rows.
- Not add unrelated sheets.
- Use blank final name when no title name is identified. Do not write `标题不含姓名`.

## Required Side Outputs

For a full run, provide:

- Script result workbook.
- High-risk/manual-review workbook.
- Module output detail workbook.
- Codex review workbook for `none/low/medium`.
- Codex override detail workbook.
- Foreign/institution special review workbook.
- Foreign/institution override detail workbook.
- Quality report.
- Random and stratified review samples when the user wants audit.

## Quality Checks

Before final reporting:

- Input rows equal output rows.
- Title column exists.
- `提取姓名` and `姓名字数` exist.
- Only those two columns were appended in the final result.
- Empty-name count and non-empty-name count are known.
- Confidence distribution is known.
- High-risk and module-conflict counts are known.
- LLM override count is known.
- Foreign/institution special override count is known.
- Length calculation has no obvious mismatch.
- Extracted names do not contain known institution, region, department, or position fragments.

## Review Sampling

Use two kinds of samples:

1. Random samples, to estimate general quality.
2. Stratified high-risk samples, to expose likely failures.

High-risk strata:

- Foreign/foreign-funded institution titles.
- Person immediately followed by foreign institution.
- Institution event plus personnel approval.
- Extracted 2-character name followed by institution block.
- 4-character or longer names.
- Middle-dot names.
- English names or parentheses names.
- Multiple names, `等`, `同志`.
- Blank name but title contains `任职`, `任职资格`, `任职资`, or `核准`.
- Extracted name overlaps known institution/region/position terms.
- Module conflicts or multiple candidates.

For large datasets, generate at least:

- 500 random rows for broad inspection.
- 500 stratified rows for risk inspection.
- Additional 1000 focused rows after every major rule or LLM-coverage upgrade.

## Human Review Columns

Use these columns in review workbooks:

- `人工判断姓名`
- `人工判断字数`
- `是否正确` or `人工结论`
- `错误类型`
- `人工备注`

Useful error types:

- `机构残留`
- `地名残留`
- `职位残留`
- `部门残留`
- `漏提姓名`
- `误提姓名`
- `姓名机构粘连`
- `外国机构粘连`
- `机构事项误判`
- `多人错误`
- `等字错误`
- `英文/括号姓名错误`
- `简单人名被地名过滤`
- `无姓名标题误提`

## Regression

When the user supplies reviewed cases:

- Treat them as the strongest local truth source, but still sanity-check obvious spreadsheet entry mistakes.
- Add corrected cases to a regression set.
- Run the extraction script against the regression cases.
- Do not accept a rule patch if it fixes new examples but breaks previous reviewed cases.

## Reporting

Final response should state:

- Which result file is current.
- Which LLM coverage files were applied.
- How many rows were overridden.
- Whether row count and appended-column constraints passed.
- What sample/review file was produced for the user.
