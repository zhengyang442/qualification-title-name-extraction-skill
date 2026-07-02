# Codex / LLM Review Rules

## Non-commercial Boundary

This review workflow is only for test-question, research, and rule-validation datasets. It is prohibited for commercial, official regulatory, personnel, or production decision use.

## Core Principle

Codex review means semantic judgment by the language model. Do not write a script that pretends to be the LLM reviewer. Scripts may filter rows, prepare workbooks, apply already-filled overrides, and validate output. The name decision itself must be made by reading each title.

## Rows To Review

Review all rows with final confidence:

- `none`
- `low`
- `medium`

Do not review `high` rows by default. Review `high` only when the user asks for a special audit or when a separate special-candidate script flags a known high-risk family.

Always review these special families:

- Foreign/foreign-funded institution titles.
- Titles where a person name is immediately followed by a foreign institution name.
- Institution event plus personnel approval in one title, such as `开业并核准X任职资格`.
- Known institution/region residue patterns.
- Titles where extracted name looks like an institution, place, branch, department, or position fragment.

## Review Inputs

Use:

- `原始行号`
- `标题`
- current script name and length
- module outputs and risk flags, only as diagnostic hints

Do not use non-title columns to infer the name.

## Review Output Columns

Fill:

- `Codex判断姓名`: final name, using `、` for multiple explicitly listed names, blank if no name.
- `Codex判断字数`: length for each name; use `、` for multiple names.
- `Codex判断`: `有人名`, `无姓名`, `不确定`, `多人`, or a concise equivalent.
- `Codex理由`: short reason based on title structure.
- `Codex是否覆盖脚本`: `是` when this row should overwrite script output.

Blank name must stay blank. Do not write `标题不含姓名` into the final `提取姓名` column.

## How To Judge

1. Identify the title subject:
   - If it is a natural-person appointment/qualification approval, look for the person.
   - If it is a company/institution matter, allow no name.
2. Identify blocks:
   - person
   - institution/brand
   - administrative region
   - branch/sub-branch
   - department
   - position
   - event/action
3. Prefer one listed person unless the title clearly lists multiple people.
4. Do not split fixed institution or region blocks.
5. If a short person is followed by a complete institution name, stop at the person.

## Foreign Institution Special Rules

Foreign institution names are a recurring failure source. The token immediately after a Chinese person can be the first character of an institution, not part of the name.

Correct examples:

- `关于核准徐道静澳大利亚澳洲联邦银行公众股份有限公司北京分行合规负责人任职资格的批复` -> `徐道静`
- `关于核准颜延法国巴黎银行（中国）有限公司独立董事任职资格的批复` -> `颜延`
- `关于李晋法国巴黎银行（中国）有限公司北京分行行长任职资格的批复` -> `李晋`
- `关于核准濮洁星展银行（中国）有限公司北京分行行长任职资格的批复` -> `濮洁`
- `关于陈萍东亚银行（中国）有限公司青岛分行副行长任职资格的批复` -> `陈萍`
- `关于核准李婕法国兴业银行（中国）有限公司北京分行行长任职资格的批复` -> `李婕`
- `关于管溪德意志银行（中国）有限公司天津分行合规官任职资格的批复` -> `管溪`
- `关于核准李理美国道富银行有限公司北京分行合规负责人任职资格的批复` -> `李理`
- `关于核准印岩开泰银行（中国）有限公司北京分行副行长任职资格的批复` -> `印岩`
- `关于核准王菱星展银行（中国）有限公司北京分行合规负责人任职资格的批复` -> `王菱`
- `关于核准刁然东亚银行（中国）有限公司天津分行副行长任职资格的批复` -> `刁然`
- `关于核准张茜富邦华一银行有限公司成都分行合规负责人任职资格的批复` -> `张茜`
- `关于核准寇宏美国北美信托银行有限公司北京分行合规负责人任职资格的批复` -> `寇宏`
- `关于核准高欢美国富国银行有限公司北京分行行长任职资格的批复` -> `高欢`
- `关于核准姚瀚摩根大通银行（中国）有限公司北京分行副行长任职资格的批复` -> `姚瀚`
- `关于核准杨力西门子财务服务有限责任公司总经理任职资格的批复` -> `杨力`

Foreign institution words that often begin after the person:

- `法国`, `德国`, `美国`, `日本`, `韩国`, `澳大利亚`, `台湾`
- `星展`, `东亚`, `渣打`, `瑞穗`, `三菱`, `三井`, `摩根`, `富邦`, `南洋`, `韩亚`, `友利`, `恒生`, `大华`, `德意志`

## Institution Event Plus Personnel

When a title contains an institution event and `核准X任职资格`, extract X:

- `关于中国民生银行股份有限公司信用卡中心东北分中心开业并核准杜振亮任职资格的批复` -> `杜振亮`

Do not extract event/location fragments such as `东北`.

## Simple Personnel Titles

For simple title templates, accept names even if the token is also a place word:

- `关于黄岩任职资格的批复` -> `黄岩`
- `关于慈晨任职资格的批复` -> `慈晨`
- `关于核准路达的批复` -> `路达`
- `关于王创成任职资的批复` -> `王创成`
- `关于褚晔中信银行扬州分行副行长任职的批复` -> `褚晔`

## English and Parentheses

Treat these as names when title context is personnel approval:

- Plain English name.
- `English（中文）`.
- `中文（English）`.
- `GohYihYee（吴子宇）`.

Calculate length by the project rule in the current script/report. For Chinese names, count Chinese characters; for middle-dot names, ignore `·`.

## Review Discipline

- If uncertain, mark `不确定` and explain the competing interpretations.
- Do not increase nonblank rate at the expense of false positives.
- Do not erase a clear simple-person title solely because the token appears in a region dictionary.
- Do not include positions, institutions, departments, or region fragments in the final name.
