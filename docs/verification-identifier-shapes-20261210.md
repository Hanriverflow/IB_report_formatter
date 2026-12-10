# 주민등록번호 꼴 나열 검증 (2026-12-10)

이 문서는 hangeul-gosu 검토([hangeul-gosu-review-20261208.md](hangeul-gosu-review-20261208.md))의 H11 "식별번호 꼴을 나열한다"를 구현하고 검증한 기록이다. 산출 문서는 바뀌지 않는다.

## 요약

**목표.** 문서에 주민등록번호가 들어간 채로 나가는 것을 작성자가 알게 한다. 실행기 결과의 `identifier_shapes`가 문서에 보이는 주민등록번호와 외국인등록번호를 나열한다. `ok`와 문서는 바꾸지 않는다(소유자 결정 HD3).

**소유자 결정(HD7, 2026-12-10).** (가) 주민등록번호 꼴만 본다. 전화번호, 전자우편, 계좌번호, 주소는 보지 않는다. 공문과 텀싯에 정당하게 들어가는 것들이라 알림이 늘 나오게 되기 때문이다.

**결정이 정하지 않아 이 작업에서 정한 것.**

| 무엇 | 정한 것 | 까닭 |
|---|---|---|
| 외국인등록번호 | 함께 본다 | 꼴이 같고 같은 종류의 번호다. `kind`로 구분한다 |
| 법인등록번호 | 검증 숫자로 가려 뺀다. 두 검증을 다 통과하면 `also_corporate`를 붙여 나열한다 | `법인등록번호`라는 글자로 가리지 않는다. 글자로 추측하지 않는다는 원칙이다 |
| 검증 숫자가 틀린 번호 | 나열하지 않는다 | 지어낸 번호나 다른 숫자다. 다만 오타가 난 실제 번호도 빠진다(한계) |
| 2020년 10월 이후 출생의 번호 | 검증 없이 나열한다(`check: none`) | 그때부터 뒷자리가 임의 숫자라 검증 숫자가 없다 |
| 결과에 번호를 적는 법 | 앞 두 자리만 남기고 가린다(`90****-*******`). 앞뒤 글에서도 가린다. 문서의 글을 싣는 다른 목록에서도 가린다(6절) | 결과 파일과 로그가 번호를 다시 퍼뜨리면 안 된다 |
| 읽는 글 | 본문, 각주, 머리글, 바닥글. 코드도 읽는다 | 문장 점검과 달리 개인정보는 코드 안에 있어도 나간다 |

**바꾼 것.**

| 파일 | 무엇을 |
|---|---|
| `content_checks.py` | `identifier_shapes`, `_registration_kind`, `_masked` |
| `scripts/agent_render.py` | 결과의 `identifier_shapes` |
| 두 `SKILL.md` | 항목마다 사용자에게 묻고, 스스로 지우거나 가리지 않으며, 번호 전체를 메시지에 되풀이하지 않는다 |
| `tests/test_identifier_shapes.py` | 새 테스트 35개 |
| 문서 | `README.md`, `README.ko.md`, `CHANGELOG.md`, `AGENTS.md`, 검토 문서(HD7, H11 진행, 10.6절), 이 문서 |

## 1. 판정

여섯 자리와 일곱 자리가 붙임표(또는 줄표), 빈칸으로 이어지거나 그냥 붙어 있고, 앞뒤에 다른 숫자나 붙임표가 없는 것을 본다. 전각 숫자도 읽는다.

| 차례 | 조건 | 아니면 |
|---|---|---|
| 1 | 일곱째 숫자가 1~8이다(1·2·5·6은 1900년대, 3·4·7·8은 2000년대) | 나열하지 않는다 |
| 2 | 앞 여섯 자리가 그 세기의 날짜다(윤년 포함) | 나열하지 않는다 |
| 3 | 끝 숫자가 검증 숫자다. 일곱째가 1~4면 주민등록번호의 식, 5~8이면 외국인등록번호의 식(주민등록번호의 값에 2를 더한다) | 4로 간다 |
| 4 | 날짜가 2020년 10월 이후이고 법인등록번호의 검증도 통과하지 않는다 | 나열하지 않는다 |

3을 통과한 번호가 법인등록번호의 검증도 통과하면 `also_corporate: true`다. 법인등록번호는 등기소 번호와 법인 종류가 앞 여섯 자리인데, 서울중앙지방법원 등기국의 주식회사는 `110111`로 시작해 2011년 1월 11일로 읽힌다. 그래서 날짜만으로는 가릴 수 없다. 법인등록번호의 검증식은 공개된 상장사 번호 하나로 맞는지 확인했다.

결과 한 건의 꼴이다.

```json
{"kind": "resident_registration", "masked": "90****-*******", "check": "valid", "also_corporate": false,
 "part": "body", "heading": "1. 당사자", "context": "대표이사 홍길동(주민등록번호 90****-*******)이 서명한다."}
```

## 2. 재현과 결과

| 넣은 것 | 결과 |
|---|---|
| 검증 숫자가 맞는 주민등록번호 꼴(테스트가 실행 중에 만든 것) | 1건. 번호는 가려져 나오고 결과 전체에 번호가 없다 |
| 검토 때의 `900101-1234567` | 0건. 끝 숫자가 검증 숫자가 아니다 |
| `110111`로 시작하는 법인등록번호 꼴 30여 개 | 0건 |
| 계좌번호, 전화번호, 사업자등록번호, 금액, 날짜 | 0건 |
| 저장소 샘플 20건 | 0건 |

## 3. 테스트

`tests/test_identifier_shapes.py`. 검증을 통과하는 번호는 파일에 적지 않았다. 공개 저장소에 그런 번호가 있으면 실제 사람의 번호일 수 있기 때문이다. 테스트가 돌 때 지어낸 날짜와 일련번호에 검증 숫자를 붙여 만든다. 파일에 글자로 적힌 번호는 모두 검증을 통과하지 않는 것이다.

| 테스트 | 단정 |
|---|---|
| `test_a_resident_number_is_listed_masked_with_its_place` | 항목 전체(종류, 가린 번호, 부분, 제목, 가린 앞뒤 글)가 맞고, 결과 어디에도 번호가 없다 |
| `test_each_kind_is_read_by_its_seventh_digit_and_check`(6건) | 일곱째 숫자 1·2·3·4는 주민등록번호, 5·8은 외국인등록번호로 읽는다. 2000년 2월 29일을 읽는다 |
| `test_the_two_halves_may_be_joined_in_several_ways`(6건) | 붙임표, 빈칸 낀 붙임표, 붙여 쓰기, 빈칸, 줄표, 줄 바꿈 없는 붙임표 |
| `test_full_width_digits_are_read` | 전각 숫자 |
| `test_every_part_and_code_are_read` | 표의 칸, 글 안의 코드, 코드 패널, 각주 |
| `test_a_birth_from_october_2020_is_listed_without_a_check_digit` | 2021년 출생은 끝 숫자가 틀려도 `check: none`으로 나오고, 2020년 9월 출생은 나오지 않는다 |
| `test_a_corporate_registration_number_is_not_listed` | `110111`로 시작하는 법인등록번호 꼴 30개 이상이 한 건도 나오지 않는다 |
| `test_a_number_that_passes_both_checks_is_listed_as_also_corporate` | 두 검증을 다 통과하는 번호는 `also_corporate: true`로 나온다 |
| `test_other_numbers_are_not_listed`(12건) | 검증 숫자가 틀린 번호, 13월, 2월 30일, 윤년이 아닌 해의 2월 29일, 일곱째 숫자 9와 0, 계좌번호 둘, 전화번호, 사업자등록번호, 금액, 날짜 |
| `test_a_number_inside_a_longer_number_is_not_listed` | 더 긴 숫자나 붙임표로 이어진 번호의 일부는 읽지 않는다 |
| `test_the_list_never_changes_ok_or_the_document` | 목록이 있어도 `ok`, `status`, 진단이 그대로이고 문서에는 번호가 쓴 그대로 있다 |
| `test_a_header_number_is_listed_once` | 두 구역이 되풀이하는 머리글의 번호는 한 번 나온다 |
| `test_no_repository_sample_is_listed` | 저장소 샘플 20건이 모두 0건이다 |
| `test_a_long_document_is_read_in_linear_time` | 문단 2만 개와 40만 자짜리 숫자 문단을 60초 안에 읽는다 |

## 4. 결과

| 검사 | 결과 |
|---|---|
| `uv run pytest tests/` | 5,467 통과(새 35), 6 건너뜀, 3 예상 실패, 스냅숏 433 그대로. 변경 전(`1742572`)은 5,432 통과 |
| `uv run ruff check .`, `ruff format --check .` | 통과 |
| `uv run mypy content_checks.py scripts/agent_render.py` | 문제 없음 |

## 5. 한계

- **오타가 난 실제 번호는 나오지 않는다.** 검증 숫자가 맞는 것만 본다(2020년 10월 이후 출생 제외).
- **2020년 10월 이후에 다시 받은 번호는 나오지 않을 수 있다.** 번호를 바꾼 사람의 새 번호는 출생일이 그 전이어도 검증 숫자가 없다.
- **법인등록번호 가운데 일부는 나온다.** 일곱째 숫자가 1~8이고 주민등록번호(또는 외국인등록번호)의 검증도 우연히 통과하는 것이다. `also_corporate: true`로 표시된다. `110111`로 시작하는 법인등록번호 꼴 100만 개를 모두 세어 보니 80,008개(8.0%, 열둘에 하나쯤)가 그랬다. 법인등록번호가 많은 문서에서는 이 표시가 붙은 항목이 나올 수 있다. 반대로 이런 번호를 나열하지 않으면 실제 주민등록번호 열에 하나쯤을 놓치게 되므로 나열하는 쪽을 골랐다.
- **보이는 글만 본다.** 숨긴 글, 그림 속 글자, 문서 속성, 대체 텍스트는 보지 않는다.
- **글자가 끊긴 번호는 보지 않는다.** 앞 여섯 자리와 뒤 일곱 자리가 서로 다른 문단이나 칸에 있으면 읽지 않는다.
- **지우거나 가리지 않는다.** 문서는 쓴 그대로 나간다. 나열만 한다.
- **저장소 검사는 하지 않았다.** 같은 판정을 CI에서 저장소의 샘플·테스트·문서에 돌리는 것은 따로 정할 일이다.
- **다른 식별번호는 보지 않는다.** 여권번호, 운전면허번호, 사업자등록번호, 계좌번호, 전화번호는 HD7의 범위 밖이다.

## 6. 다른 목록의 번호 가리기 (같은 날 고침)

**결함.** 처음 구현은 `identifier_shapes` 항목 안에서만 번호를 가렸다. 문서의 글을 싣는 다른 목록에는 번호가 그대로 실렸다. [improvement-plan-20261210.md](improvement-plan-20261210.md)의 P2로 찾았다.

| 문서 | 번호가 그대로 실렸던 곳 |
|---|---|
| 번호가 든 문단에 `[확인 필요: …]` 표시가 있다 | `unresolved_markers`의 `context` |
| 번호가 든 문단을 고치고 `--previous-docx`로 견준다 | `text_changes`의 `before`, `after`. 번호 자체를 고치면 `changed_from`, `changed_to`에 바뀐 숫자 |

**고친 것.** 실행기가 결과를 쓰고 돌려주기 직전에, 문서의 글을 싣는 목록 아홉 개(`unresolved_markers`, `office_notation`, `abbreviation_reuse`, `table_totals`, `prose_style`, `text_changes`, `locked_text`, `term_variants`, `required_items`)의 모든 글에서 `identifier_shapes`가 나열하는 번호를 같은 꼴로 가린다(`content_checks.mask_identifiers`). 견주기는 가리기 전의 글로 한다. `changed_from`, `changed_to`는 가린 문단에서 다시 구한다. 번호 안에서만 바뀐 경우 둘 다 빈 글이 되고, 항목은 남는다.

**가리지 않는 것.** 경로, 해시, 진단, 렌더 경고는 그대로다. 파일과 설정을 이르는 글이지 문서의 글이 아니다. 검증을 통과하지 않아 나열되지 않는 번호도 그대로 실린다. 가리기가 실패하면 `content_check_errors`에 `identifier_masking`으로 적고 목록은 그대로 둔다.

| 테스트 | 단정 |
|---|---|
| `test_a_marker_beside_a_number_does_not_repeat_it` | 표시의 앞뒤 글에 가린 꼴이 있고 결과 전체에 번호가 없다 |
| `test_a_changed_paragraph_does_not_repeat_its_number` | 전·후 글이 가려지고, 바뀐 부분은 그대로 나오며, 앞선 파일의 경로는 가려지지 않는다 |
| `test_a_change_inside_a_number_is_still_found` | 번호만 바뀐 문단이 `changed`로 나오고, 두 번호 어느 쪽도 결과에 없다 |
| `test_every_quoting_list_masks_the_number` | 줄임말 재사용, 문장 규칙, 용어 묶음, 확정 문구(적은 줄과 가장 가까운 문단), 표 합계의 다섯 목록에 가린 꼴이 있고 번호가 없다 |
| `test_a_number_that_is_not_listed_is_quoted_as_written` | 검증 숫자가 틀린 번호는 표시의 앞뒤 글에 그대로 나온다 |
| `test_masking_that_fails_is_recorded_and_changes_nothing_else` | 가리기가 실패해도 `ok`와 목록이 그대로이고 오류가 적힌다 |

모든 테스트는 실행기가 돌려준 결과와 `result.json`에 쓴 결과가 같은지도 본다.

고친 뒤의 전체 테스트: 5,490 통과, 6 건너뜀, 3 예상 실패, 스냅숏 433 그대로(Windows 11, Python 3.12, 2026-12-10). 고치기 전(`34b108e`)은 5,467 통과였다.
