# Extraction Rules

## Non-commercial Boundary

This workflow is only for test-question, research, and rule-validation datasets. It is prohibited for commercial, official regulatory, personnel, or production decision use.

## Field Boundary

Use only `标题`. Other columns may remain in output but must not participate in name extraction or Codex judgment.

## Title Normalization

Normalize internally only:

- Convert null to empty string.
- Convert to string and trim whitespace.
- Normalize full-width/half-width punctuation and parentheses.
- Normalize comma/semicolon separators while preserving Chinese enumeration comma `、`.
- Remove redundant spaces.
- Do not modify the original title column in Excel.

## Modules

### Module A: Strict Template

Use for clear high-precision patterns:

- `关于核准X任职资格`
- `关于X任职资格`
- `关于不予核准X任职资格`
- `关于撤销X任职资格`
- `关于取消X任职资格`
- `关于X任职`
- `关于X任职资`
- `关于核准X的批复`

Important rule: in a simple title like `关于黄岩任职资格的批复`, treat `黄岩` as the name even if the token is also a place name. Mark low/medium risk if ambiguous, but do not remove it solely because it is a region word.

### Module B: Surname Scan

Scan the key interval around:

- after `关于`, before `任职资格` or `任职`
- after `核准`, before `任职资格` or `任职`
- after `不予核准` / `撤销` / `取消`, before the personnel marker

Generate 2, 3, 4-character candidates, middle-dot names, and occasional longer ethnic/foreign names. Prefer:

1. Explicit compound surname or middle-dot.
2. 3-character name.
3. 2-character name.
4. 4-character name.
5. Longer name only with strong evidence.

When multiple candidates compete, keep risk flags instead of silently choosing.

### Module C: Institution/Position Block Stripping

Parse the core interval into blocks:

- Person block.
- Institution/brand block.
- Administrative region block.
- Branch/sub-branch block.
- Department block.
- Position block.
- Event/approval matter block.

Common structures:

- `机构 + 姓名 + 任职资格`: `中国邮政储蓄银行...支行范厚红任职资格` -> `范厚红`
- `姓名 + 机构 + 职位 + 任职资格`: `熊伟恒丰银行...副行长任职资格` -> `熊伟`
- `姓名 + 公司 + 主要负责人 + 任职资格`: `黄莎莎保通保险代理...主要负责人任职资格` -> `黄莎莎`
- `机构事项 + 并核准 + 姓名 + 任职资格`: `信用卡中心东北分中心开业并核准杜振亮任职资格` -> `杜振亮`

Do not split institution or region blocks into names. Examples:

- `黑龙江` cannot become `黑龙`.
- `咸阳渭城` cannot split out `咸阳`.
- `成都XX支行`, `XX中支`, `大连分公司`, `营业室` are institution/location blocks.
- `华贵人寿`, `利宝保险`, `国富人寿`, `长江财产保险`, `齐鲁银行`, `星展银行`, `法国巴黎银行` are institution blocks unless the whole simple-title template clearly makes the token the person.

### Module D: Multi-person, 等, 同志

Handle:

- `张三、李四任职资格`
- `张三，李四任职资格`
- `张三和李四任职资格`
- `张三及李四任职资格`
- `张三与李四任职资格`
- `张三等4人任职资格`
- `张三、李四等3人任职资格`
- `张三同志任职资格`
- `张三等同志任职资格`

Rules:

- Remove `同志` and `等` from names.
- If `等X人` lists fewer names than X, mark possible unlisted persons.
- Multi-person titles are uncommon; require clear separators or explicit names.
- Do not treat `和` as a separator inside institution names such as `鼎和保险`.

## Fusion Rules

- Two or more modules exactly agree: output that result, usually high confidence.
- Module A alone with a valid simple 2/3-character name: output, medium-high unless ambiguous.
- Only Module B or C hits: output candidate but mark for review.
- Only Module D hits: output if structure is clear, but review if `等` or unclear boundaries exist.
- Conflicting modules: prefer the majority or clear block parse; otherwise leave blank or choose highest-evidence candidate with `module_conflict`.
- All modules empty:
  - If title is an institution/company matter, leave blank.
  - If title is a personnel-style title, mark `empty_but_suspicious`.

## Name Validity

Accept:

- 2-4 Chinese characters with legal surname/compound surname or strong simple-title evidence.
- Middle-dot names; count characters excluding `·`.
- English names or English + parentheses when the title presents them as names.
- `英文名（中文名）`, `中文名（英文名）`, and plain English name if title context is personnel approval.

Reject:

- Institution words.
- Position words.
- Department words.
- Functional words: `核准`, `批复`, `任职资格`, `同志`, `等`, `许可`, `请示`.
- Region fragments split from a longer fixed administrative region.
- Known institution/brand fragments: `公众`, `东北`, `华贵`, `利宝`, `国富`, `长江`, `南山人寿`, `平安健康`, `金汇信托`, `富登村镇`, `营业室`, `中支`.

## One-person Prior

Most personnel approval titles contain exactly one listed natural person. Use this prior to resolve boundary choices:

- Prefer `徐铁` over `徐铁交银`.
- Prefer `陈萍` over `陈萍东亚银行`.
- Prefer `濮洁` over `濮洁星展银行`.
- Prefer `颜延` over `颜延法国巴黎银行`.

Do not overuse this prior when the title has explicit `、`, `等X人`, or multiple clear names.

## No-name Title Types

Allow blank when the subject is clearly institution/company/action rather than a named person:

- `开业的批复` without named person.
- `升格的批复`.
- `终止审查通知书`.
- `终止营业的批复`.
- `章程的批复`.
- `行政许可决定书`.
- `设立XX的批复`.
- `变更机构名称的批复`.
- `营业场所的批复`.
- `更名的批复`.
- `征求意见的通知`.

But if such a title also contains `并核准X任职资格`, extract X.
