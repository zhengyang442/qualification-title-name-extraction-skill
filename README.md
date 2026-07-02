# 任职资格批复标题姓名抽取 Skill

此 skill 仅用于测试题、规则验证、教学或研究用途，禁止商用。不得用于正式监管、金融、任职资格审批、人事决策或任何生产业务场景。

## 用途

从 Excel 的 `标题` 字段中抽取自然人姓名，并在原表末尾新增：

- `提取姓名`
- `姓名字数`

流程包括：

- 多模块 Python 脚本抽取。
- 风险和模块明细输出。
- Codex/LLM 对 `none/low/medium` 的逐条语义复核。
- 外资/外国机构、机构事项并核准任职、机构/地名残片专项复核。
- 覆盖脚本结果。
- 抽样人工核查。

## 快速流程

1. 运行 `scripts/round3_multimodule_name_extractor.py`。
2. 检查结果、风险清单、模块明细、质量报告。
3. 对 `none/low/medium` 全量做 Codex 语义复核。
4. 用 `scripts/apply_llm_review_overrides.py` 覆盖结果。
5. 用 `scripts/build_special_llm_review_candidates.py` 生成外资机构专项清单。
6. 再次逐条复核并覆盖。
7. 生成随机和重点抽样清单，让人工复查。

## 重要原则

- 只能使用 `标题` 字段判断姓名。
- 最终空值保持空白，不写 `标题不含姓名`。
- Codex 覆盖必须逐条理解标题，不能用脚本替代判断。
- 外资机构标题必须重点复核，例如 `颜延法国巴黎银行` 应为 `颜延`。
- 地名、机构名、职位名不能拆入姓名，但简单模板如 `关于黄岩任职资格的批复` 应提取 `黄岩`。

详细规则见：

- `SKILL.md`
- `references/extraction-rules.md`
- `references/llm-review-rules.md`
- `references/output-and-qa.md`
- `references/error-patterns.md`
