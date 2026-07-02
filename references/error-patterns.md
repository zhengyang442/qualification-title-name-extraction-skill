# Known Error Patterns

## Non-commercial Boundary

This workflow is only for test-question, research, and rule-validation datasets. It is prohibited for commercial, official regulatory, personnel, or production decision use.

## Institution Prefix Mistaken As Name

Wrong:

- `华贵人寿保险股份有限公司向静任职资格` -> `华贵`
- `利宝保险有限公司白滨任职资格` -> `利宝`
- `国富人寿保险股份有限公司防城港分公司李华任职资格` -> `国富`
- `长江财产保险...孔庆虎任职资格` -> `长江`

Correct:

- `向静`
- `白滨`
- `李华`
- `孔庆虎`

Rule: if a token is the leading brand of a full institution block, do not treat it as a person. Look for the person after the institution block or before the position block.

## Foreign Institution First Character Appended To Person

Wrong:

- `颜延法` from `颜延法国巴黎银行`
- `李晋法` from `李晋法国巴黎银行`
- `濮洁星` from `濮洁星展银行`
- `陈萍东` from `陈萍东亚银行`
- `李婕法` from `李婕法国兴业银行`
- `管溪德` from `管溪德意志银行`
- `李理美` from `李理美国道富银行`
- `印岩开` from `印岩开泰银行`
- `王菱星` from `王菱星展银行`
- `张茜富` from `张茜富邦华一银行`
- `高欢美` from `高欢美国富国银行`
- `姚瀚摩` from `姚瀚摩根大通银行`

Correct:

- Stop before the foreign/institution block: `颜延`, `李晋`, `濮洁`, `陈萍`, `李婕`, `管溪`, `李理`, `印岩`, `王菱`, `张茜`, `高欢`, `姚瀚`.

Rule: foreign/institution special candidates must go through Codex semantic review.

## Institution Event Fragment Mistaken As Name

Wrong:

- `东北` from `信用卡中心东北分中心开业并核准杜振亮任职资格`.

Correct:

- `杜振亮`.

Rule: `开业并核准X任职资格` means the person is after `核准`, not the event/location block.

## Region Block Split Into Name

Wrong:

- `黑龙` from `黑龙江`.
- `咸阳` from `咸阳渭城`.
- `齐鲁` from `齐鲁银行`.
- `防城港`, `那曲`, `秦皇岛`, `威海蓝海` fragments as names.

Correct:

- Treat full administrative/institution blocks as fixed blocks. Extract the person elsewhere or leave blank.

Exception:

- In simple personnel templates such as `关于黄岩任职资格的批复`, `黄岩` is the person even if it can be a place word.

## Institution Name Contains Connector

Wrong:

- `刘东鼎` from a title containing `刘东鼎和...`.

Correct:

- `刘东` when `鼎和` starts the institution name.

Rule: `和/及/与` is not a global split marker inside institution names. Use block parsing first.

## Person Followed By Domestic Institution

Correct examples:

- `关于核准熊伟恒丰银行股份有限公司成都分行副行长任职资格的批复` -> `熊伟`
- `关于中国邮政储蓄银行股份有限公司七星关区支行范厚红任职资格的批复` -> `范厚红`
- `关于招商银行六盘水分行许平任职资格的批复` -> `许平`
- `关于云南会泽农村商业银行念科敏同志财务会计部总经理任职资格的批复` -> `念科敏`
- `关于褚晔中信银行扬州分行副行长任职的批复` -> `褚晔`

Rule: person usually appears at the person/institution boundary; departments and positions after the institution are not part of the name.

## No-name Institution Matter

Likely blank:

- Institution opening approval without `核准X任职资格`.
- Branch relocation or business premises approval.
- Articles of association approval.
- Institution name change approval.
- Termination of business or termination review notices.
- Public comment notices.
- Administrative licensing decision without listed natural person.

Rule: company/institution matters may have no name; do not force a name from institution text.

## Simple Title Under-extraction

Correct:

- `关于黄岩任职资格的批复` -> `黄岩`
- `关于慈晨任职资格的批复` -> `慈晨`
- `关于王创成任职资的批复` -> `王创成`
- `关于核准路达的批复` -> `路达`

Rule: simple personnel titles have a strong person prior. Do not over-filter with region or rare-surname dictionaries.
