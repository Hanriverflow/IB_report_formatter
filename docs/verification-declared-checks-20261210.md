# 선언한 용어 묶음과 필수 항목 점검 검증 (2026-12-10)

이 문서는 hangeul-gosu 검토([hangeul-gosu-review-20261208.md](hangeul-gosu-review-20261208.md))의 H12 "선언한 용어 묶음의 흔들림"과 H13 "꼭 있어야 할 항목"을 구현하고 검증한 기록이다. 산출 문서는 바뀌지 않는다.

## 요약

**목표.** 같은 것을 가리키는 말이 한 문서에서 여러 꼴로 쓰이는 것(`대출약정`과 `대출 약정`)과, 있어야 할 항목이 빠진 것을 알린다. 둘 다 작성자가 선언한 것만 본다. 글에서 추측하지 않는다(`checks:`, `total_rows`와 같은 원칙이다).

**쓰는 법.** 실행기에 JSON 파일을 준다.

```sh
uv run python scripts/agent_render.py draft.md --output-dir render-01 --document-checks document-checks.json
```

```json
{
  "term_groups": {"대출약정": ["대출약정", "대출 약정", "여신약정"]},
  "required": ["담보", {"name": "기한이익 상실", "any": ["기한이익 상실", "기한의 이익 상실"]}]
}
```

| 키 | 결과 항목 | 알리는 것 |
|---|---|---|
| `term_groups` | `term_variants` | 묶음의 표현 가운데 둘 이상이 문서에 보이는 묶음. 표현마다 횟수와 처음 나온 곳 |
| `required` | `required_items` | 표현 가운데 어느 것도 문서에 보이지 않는 항목 |

둘 다 `ok`와 문서를 바꾸지 않고 실행기 결과에만 나온다(소유자 결정 HD3).

**이 작업에서 정한 것.**

| 무엇 | 정한 것 | 까닭 |
|---|---|---|
| 선언하는 곳 | 실행기 옵션으로 주는 JSON 파일 | 문서의 frontmatter에 넣으면 파서와 프로파일 검증이 바뀐다. 점검은 실행기 결과에만 둔다는 결정과도 맞다 |
| 읽는 글 | 본문, 각주, 머리글, 바닥글의 보이는 글. 코드는 뺀다 | 코드는 문장이 아니다(다른 문장 점검과 같다) |
| 묶음의 표현을 찾는 법 | 글자가 보이는 곳이면 어디든 센다. 긴 낱말 안도 센다. 빈칸 여럿은 하나로 본다 | 한국어는 조사가 붙으므로 낱말 경계를 따질 수 없다 |
| 한 묶음의 표현이 겹칠 때 | 같은 자리에서 시작하면 긴 것을 읽고, 읽은 곳은 다시 읽지 않는다 | `대출약정서`를 `대출약정`으로도 세지 않는다 |
| 필수 항목이 있는지 | 보이는 문단 하나가 표현을 담고 있으면 있다. 빈칸은 보지 않는다 | 확정 문구 점검(H6)과 같은 규칙이다 |
| 선언이 틀렸을 때 | 그 항목만 `status: failed`가 되고 `content_check_errors`에 남는다. `ok`는 그대로다 | 알 수 없는 키, 두 번 쓴 키도 같다 |
| 한도 | 묶음 200개, 묶음마다 표현 2~20개, 표현 60자, 필수 항목 500개 | 읽는 시간을 막는다 |

**바꾼 것.**

| 파일 | 무엇을 |
|---|---|
| `content_checks.py` | `term_variants`, `required_items`, `_wording_parts`(코드를 뺀 보이는 문단), `_expressions`(선언 검사) |
| `scripts/agent_render.py`, `scripts/plugin_runtime.py` | `--document-checks`, 결과의 `term_variants`, `required_items` |
| `tests/test_declared_checks.py` | 새 테스트 33개 |
| 두 `SKILL.md` | "Declared checks" 절 |
| 문서 | `README.md`, `README.ko.md`, `CHANGELOG.md`, `AGENTS.md`, 검토 문서(H12·H13 진행), 이 문서 |

## 1. 결과의 꼴

```json
"term_variants": {"status": "checked", "path": "…", "sha256": "…", "checked": 2, "findings": [
  {"group": "대출약정", "used": [
    {"text": "대출약정", "count": 3, "part": "body", "heading": "1. 개요", "context": "…"},
    {"text": "대출 약정", "count": 1, "part": "body", "heading": "1. 개요", "context": "…"}]}]},
"required_items": {"status": "checked", "path": "…", "sha256": "…", "checked": 8, "findings": [
  {"name": "준거법", "any": ["준거법"]}]}
```

`status`는 `not_requested`(옵션 없음), `not_declared`(파일에 그 키가 없음), `checked`, `failed` 가운데 하나다. `checked`는 읽은 묶음이나 항목의 수다.

## 2. 테스트

`tests/test_declared_checks.py`. 모든 문서는 실제 실행기로 렌더한다. 이름과 조건은 지어낸 것이다.

| 테스트 | 단정 |
|---|---|
| `test_a_group_shown_in_several_forms_is_listed_with_each_form` | 세 꼴이 쓰인 묶음이 표현마다 횟수·부분·제목·앞뒤 글과 함께 나온다. 한 꼴만 쓰인 묶음은 나오지 않는다. 코드(글 안의 코드와 코드 패널)의 표현은 세지 않는다 |
| `test_the_longer_expression_is_read_where_two_start_together` | `대출약정서` 둘과 `대출약정` 하나로 센다 |
| `test_one_form_or_none_lists_nothing` | 한 꼴만 쓰였거나 하나도 쓰이지 않은 묶음은 나오지 않는다 |
| `test_headers_and_notes_are_read` | 머리글의 표현을 읽는다 |
| `test_spacing_in_the_text_and_the_declaration_is_one_space` | 묶음 빈칸과 빈칸 여럿을 빈칸 하나로 읽는다 |
| `test_a_declaration_of_the_wrong_shape_fails_the_check_only`(8건) | 틀린 선언마다 그 점검만 `failed`이고, 다른 선언은 읽는다 |
| `test_each_item_not_shown_is_listed` | 여덟 항목 가운데 없는 넷이 하나씩 나온다. 빈칸이 다른 것, 여러 표현 가운데 하나가 있는 것, 각주의 것은 있는 것으로 읽는다. 코드로만 보이는 것과 두 문단에 걸친 것은 없는 것이다 |
| `test_all_items_shown_lists_nothing` | 다 있으면 0건이다 |
| `test_required_of_the_wrong_shape_fails_the_check_only`(7건) | 틀린 선언마다 `failed`다 |
| `test_without_the_option_nothing_is_read` | 옵션이 없으면 `not_requested`다 |
| `test_a_file_that_cannot_be_used_fails_both_entries`(5건), `test_a_missing_file_fails_both_entries` | 객체가 아닌 JSON, 모르는 키, 두 번 쓴 키, 깨진 JSON, 없는 파일에서 두 항목이 `failed`이고 `ok`는 그대로다 |
| `test_the_lists_never_change_ok_or_the_document` | 목록이 있어도 `ok`, `status`, 진단, DOCX가 옵션 없는 렌더와 같다 |
| `test_the_command_line_takes_the_option` | 명령줄 결과가 같다 |
| `test_the_checks_file_may_not_lie_in_the_output_directory` | 출력 폴더 안의 파일은 거부한다 |
| `test_many_groups_and_items_are_read_in_time` | 문단 2만 개 문서에 묶음 200개와 필수 항목 500개를 60초 안에 읽는다 |

## 3. 결과

| 검사 | 결과 |
|---|---|
| `uv run pytest tests/` | 5,426 통과, 6 건너뜀, 3 예상 실패, 스냅숏 433 그대로. H12·H13(새 33)과 H5(새 32)를 함께 넣은 상태에서 돌렸다. 변경 전(`c60a272`)은 5,361 통과 |
| `uv run ruff check .`, `ruff format --check .` | 통과 |
| `uv run mypy content_checks.py scripts/agent_render.py` | 문제 없음 |

## 4. 한계

- **선언한 것만 본다.** 선언하지 않은 흔들림은 나오지 않는다. 어떤 말을 한 묶음으로 볼지는 작성자가 정한다.
- **뜻을 가려 쓴 말을 묶음에 넣으면 잘못 알린다.** `대주`와 `대리은행`처럼 일부러 구분한 말은 넣지 않는다.
- **긴 낱말 안도 센다.** 묶음에 `약정`을 넣으면 `대출약정`의 `약정`도 센다(같은 묶음에 `대출약정`이 있으면 긴 쪽만 센다).
- **필수 항목은 낱말이 보이는지만 본다.** 조항이 맞는지, 다 갖추었는지는 보지 않는다. 낱말이 다른 뜻으로 한 번 쓰여도 있는 것으로 본다.
- **읽는 시간은 (묶음 수 × 문서 길이), (항목 수 × 문서 길이)에 비례한다.** 한도가 그 곱을 막는다.
- **원인을 고쳐 주지 않는다.** 어느 꼴로 통일할지는 알리지 않는다. 횟수와 처음 나온 곳만 준다.
