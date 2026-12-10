# 고친 곳 목록과 확정 문구 점검 검증 (2026-12-10)

이 문서는 hangeul-gosu 검토([hangeul-gosu-review-20261208.md](hangeul-gosu-review-20261208.md))의 H6 "고친 곳 전후 목록과 확정 문구 점검"을 구현하고 검증한 기록이다. 산출 문서는 바뀌지 않으므로 Word로 열어 보는 검증은 하지 않았다.

## 요약

**목표.** 문서의 일부만 고쳐 달라는 요청에서는 고칠 곳 밖을 건드리지 않았음을 보여야 한다. 지금까지는 `known-terms.json`으로 한 줄짜리 값만 견주었다. 이제 실행기가 두 가지를 더 한다.

| 옵션 | 결과 항목 | 하는 일 |
|---|---|---|
| `--previous-docx 앞선.docx` | `text_changes` | 앞선 문서와 새 문서의 보이는 글을 견주어 다른 곳을 나열한다 |
| `--locked-text 확정.txt` | `locked_text` | 글 파일에 적은 문단 가운데 새 문서에 그대로 보이지 않는 것을 나열한다 |

둘 다 `ok`와 문서를 바꾸지 않고 실행기 결과에만 나온다(소유자 결정 HD3).

**이 작업에서 정한 것.** H6은 착수할 때 요구사항을 정하기로 한 항목이다.

| 무엇 | 정한 것 | 까닭 |
|---|---|---|
| 견주는 단위 | 부분(본문, 각주, 미주, 머리글, 바닥글)마다 문단 | 표의 칸도 문단이다. 서식은 견주지 않는다 |
| 문단 안의 빈칸 | 견준다 | 띄어쓰기를 고친 것도 고친 것이다 |
| 확정 문구의 빈칸 | 보지 않는다 | 확정 문구 파일과 문서는 줄 바꿈이 다를 수 있다 |
| 코드 | 견준다(코드 패널과 글 안의 코드 모두) | 코드 한 줄이 바뀐 것도 읽는 사람에게 보인다 |
| 목차 | 견주지 않는다 | 제목을 되풀이할 뿐이다 |
| 옮긴 문단 | 한 곳에서 없어지고 다른 곳에 생긴 것으로 적는다 | 옮김을 따로 판정하지 않는다 |
| 파일을 읽지 못할 때 | 그 항목의 `status`가 `failed`가 되고 `content_check_errors`에 남는다. `ok`는 그대로다 | 빈 목록을 "다른 곳 없음"으로 읽지 않게 한다 |
| 문단 맞추기 | `difflib`을 쓰지 않고 직접 쓴다 | `difflib`은 문단 수의 제곱에 가까운 시간이 든다(3절) |

**바꾼 것.**

| 파일 | 무엇을 |
|---|---|
| `content_checks.py` | `text_changes`, `locked_text`와 그 도움 함수(`_shown_parts`, `_differences`, `_anchors`, `_differing_middle`). `_visible_paragraphs`와 `_body_paragraphs`에 코드 패널도 읽는 인자를 더했다(기본값은 종전대로 읽지 않는다) |
| `scripts/agent_render.py` | `--previous-docx`, `--locked-text`, 결과의 `text_changes`, `locked_text` |
| `scripts/plugin_runtime.py` | 두 옵션을 실행기에 그대로 넘긴다 |
| `tests/test_revision_checks.py` | 새 테스트 35개 |
| `tests/test_plugin_runtime.py` | 옵션 전달 테스트 1개 |
| 문서 | `README.md`, `README.ko.md`, `CHANGELOG.md`, `AGENTS.md`, 검토 문서(H6 진행), 이 문서 |

작성 스킬(`SKILL.md`)의 "있는 초안 고치기" 절차는 다음 순서인 H14에서 함께 쓴다.

## 환경

Windows 11(10.0.26300), Python 3.12.12, pytest 9.0.2, python-docx 1.2.0. 시작점은 H10을 넣은 상태다.

## 1. 설계

### 1.1 읽는 글

이미 있는 `content_checks`의 판독(`_visible_paragraphs`)을 쓴다. Word가 보여 주는 대로 읽는다. 필드 명령, 목차의 결과, 숨긴 글, 지운 글, 그림 속 글은 읽지 않는다. 각주 표시와 그림 자리(U+FFFC), Word가 아무것도 그리지 않는 글자는 뺀다. 문단의 앞뒤 빈칸은 떼고, 빈 문단은 건너뛴다. 머리글과 바닥글은 구역마다 되풀이되므로 같은 글은 한 번만 둔다.

### 1.2 고친 곳 목록(`text_changes`)

부분마다 두 문서의 문단 목록을 견준다.

1. 앞과 뒤에서 같은 문단을 떼어 낸다.
2. 남은 것 가운데 두 목록에 딱 한 번씩 나오는 문단을 찾아, 순서가 같은 것을 가장 길게 골라 기준점으로 삼는다.
3. 기준점 사이의 구간마다 1과 2를 되풀이한다. 여덟 번까지 한다.
4. 기준점이 없는 구간이 다른 곳 하나다.

다른 곳 하나는 이렇게 적는다.

| 항목 | 뜻 |
|---|---|
| `kind` | `changed`(양쪽에 문단이 있다), `added`(새 문서에만), `removed`(앞선 문서에만) |
| `part` | `body`, `footnotes`, `endnotes`, `header`, `footer` |
| `heading` | 본문에서 그곳까지의 마지막 제목. 새 문서의 것이고, 없어진 곳은 앞선 문서의 것이다 |
| `before`, `after` | 두 문서의 문단들 |
| `changed_from`, `changed_to` | 문단 하나가 문단 하나로 바뀐 곳에서, 두 글이 함께 가진 앞머리와 끝을 뺀 나머지 |

여러 문단을 함께 고쳐 쓴 곳은 문단끼리 짝을 짓지 않고 한 덩어리로 적는다. 어느 문단이 어느 문단으로 바뀌었는지는 추측이기 때문이다.

### 1.3 확정 문구 점검(`locked_text`)

글 파일(UTF-8)에 확정 문단을 한 줄에 하나씩 적는다. Word에 보이는 글로 적는다(Markdown 기호 없이). 빈 줄은 건너뛴다.

- 문서의 보이는 문단 하나가 그 글을 담고 있으면 있는 것이다. 빈칸(줄 바꿈, 탭, 묶음 빈칸 포함)은 보지 않는다. 글자는 보이는 대로 견준다(대소문자와 숫자를 접지 않는다).
- 두 문단에 걸친 글은 없는 것으로 본다.
- 빈칸을 뺀 길이가 8자보다 짧은 줄은 견주지 않고 `too_short`로 적는다. 어느 문서에나 있을 글이기 때문이다.
- 없는 문단(`missing`)에는 가장 가까운 문단(`nearest`)을 붙인다. 앞 8자나 끝 8자가 같은 문단 가운데 함께 가진 앞머리와 끝이 가장 긴 것이다. `locked_part`와 `shown_part`는 두 글이 함께 갖지 않은 부분이다(빈칸을 뺀 글). 그런 문단이 없으면 `nearest`는 `null`이다.
- 확정 문단은 2,000개까지 받는다. 넘으면 점검하지 않고 오류로 적는다.

### 1.4 실행기 결과

```json
"text_changes": {"status": "compared", "path": "…/render-01/document.docx", "sha256": "…", "changes": []},
"locked_text": {"status": "checked", "path": "…/locked.txt", "sha256": "…", "checked": 5, "findings": []}
```

옵션을 주지 않으면 `status`는 `not_requested`다. 앞선 DOCX는 열기 전에 `docx-audit`의 XML 안전 검사를 거친다. 두 파일은 새 출력 폴더 안에 있을 수 없다(다른 입력 파일과 같은 규칙).

## 2. 재현과 결과

가상의 초안 두 판을 실행기로 렌더했다. 둘째 판은 금액(100억원 → 120억원), 표의 금리(연 4.50% → 연 4.75%), 각주(수수료는 없다 → 수수료는 1%이다)를 고치고 3장을 더한 것이다.

| 항목 | 결과 |
|---|---|
| `text_changes.changes` | 4건: 1장의 문단(`changed`), 2장 표의 칸(`changed`), 3장(`added`, 문단 둘), 각주(`changed`). 그 밖에는 없다 |
| 같은 초안을 두 번 렌더 | 0건 |
| 굵게·기울임만 더한 초안 | 0건 |
| `locked_text`(확정 문단 5줄과 `끝.`) | 고친 각주 한 줄이 `missing`으로, 가장 가까운 문단과 `없` → `1%이`가 함께 나온다. `끝.`은 `too_short`다 |
| `ok`, `status`, 저장된 DOCX | 옵션 없이 렌더한 것과 같다 |

## 3. 시간

문단 맞추기를 `difflib.SequenceMatcher`와 같은 자료로 쟀다. 셋에 하나는 같은 글(`해당 없음`)이고 100~1,000개마다 하나를 고친 목록이다.

| 문단 수 | 이 구현 | `difflib` |
|---|---|---|
| 4,000 | - | 2.3초 |
| 16,000 | - | 142.7초 |
| 50,000 | 0.05초 | - |
| 100,000 | 0.09초 | - |
| 200,000 | 0.20초 | - |
| 400,000 | 0.47초 | - |

확정 문단 2,000개(있는 것 1,000, 없는 것 1,000)를 문단 5,000 / 10,000 / 20,000개짜리 문서에 견주는 데 0.11 / 0.24 / 0.43초가 들었다. 없는 문단마다 문서 전체를 한 번 찾으므로, 시간은 (없는 문단 수 × 문서 길이)에 비례한다. 문단 수를 2,000개로 막은 까닭이다.

## 4. 테스트

`tests/test_revision_checks.py`. 모든 문서는 실제 실행기로 파싱하고 렌더한다. 이름과 조건은 지어낸 것이다.

| 테스트 | 단정 |
|---|---|
| `test_every_seeded_edit_is_listed_and_nothing_else` | 심어 둔 네 곳이 하나씩 다 있고, 목록 전체가 그 넷과 같다 |
| `test_the_entry_names_the_earlier_file` | 결과에 앞선 파일의 경로와 해시가 있다 |
| `test_the_same_text_lists_nothing`, `test_formatting_alone_is_not_a_change` | 같은 글, 서식만 다른 글은 0건이다 |
| `test_spacing_inside_a_paragraph_is_a_change` | 띄어쓰기를 고치면 나온다 |
| `test_a_removed_paragraph_is_listed_under_its_earlier_heading` | 없어진 문단은 앞선 문서의 제목 아래에 나온다 |
| `test_a_moved_paragraph_is_removed_in_one_place_and_added_in_the_other` | 옮긴 문단은 두 건이다 |
| `test_several_paragraphs_rewritten_together_are_one_change` | 함께 고쳐 쓴 문단은 한 덩어리이고 `changed_from`이 없다 |
| `test_one_changed_cell_among_repeated_cells_is_one_change` | 같은 글이 40번씩 되풀이되는 표에서 칸 하나를 고치면 그 한 건만 나온다 |
| `test_a_header_change_is_listed_once` | 두 구역이 되풀이하는 머리글의 변경은 한 번 나온다 |
| `test_code_is_compared_and_the_table_of_contents_is_not` | 코드 패널의 변경이 나오고, 제목 변경은 목차에서 다시 나오지 않는다 |
| `test_the_differences_turn_the_earlier_list_into_the_later` | Hypothesis 400건: 나온 구간을 바꿔 끼우면 앞선 목록이 새 목록이 된다. 구간은 순서대로이고 겹치지 않으며 구간 밖은 같다 |
| `test_single_edits_among_unique_paragraphs_are_found_exactly` | Hypothesis 200건: 서로 다른 문단들 가운데 몇 개를 고치면 고친 문단만 나온다 |
| `test_the_middle_two_texts_do_not_share` | 앞머리·끝 빼기의 여섯 경우 |
| `test_a_long_document_is_compared_in_near_linear_time` | 문단 30만 개(고친 곳 300, 지운 곳 49)와 기준점이 없는 20만 개짜리 둘을 각각 20초 안에 견준다 |
| `test_wording_the_document_shows_lists_nothing` | 빈칸이 다른 문단, 각주 표시가 붙은 문단, 각주, 표의 칸, 문단의 일부가 모두 있는 것으로 읽힌다 |
| `test_changed_wording_is_listed_with_the_nearest_paragraph` | 고친 문서에서 두 줄이 `missing`(하나는 가까운 문단과 함께, 하나는 `nearest: null`), `끝.`이 `too_short`다 |
| `test_wording_across_two_paragraphs_is_missing` | 두 문단에 걸친 글은 없는 것이다 |
| `test_wording_is_compared_as_shown` | 보이는 글은 있고, Markdown 기호를 넣은 글과 대소문자가 다른 글은 없다 |
| `test_a_byte_order_mark_and_blank_lines_are_not_wording` | BOM과 빈 줄은 문단이 아니다 |
| `test_house_text_and_headers_are_read` | 머리글의 글도 읽는다 |
| `test_too_many_locked_paragraphs_are_an_error_of_the_check` | 2,001줄이면 `status: failed`, `content_check_errors` 1건, `ok: true`다 |
| `test_many_locked_paragraphs_are_checked_in_time` | 문단 2만 개 문서에 확정 문단 2,000개를 30초 안에 견준다 |
| `test_without_the_options_nothing_is_compared` | 옵션이 없으면 `not_requested`다 |
| `test_the_lists_never_change_ok_or_the_document` | 목록이 있어도 `ok`, `status`, 진단, DOCX의 부분들이 옵션 없는 렌더와 같고, 앞선 문서의 해시가 그대로다 |
| `test_a_file_that_cannot_be_read_fails_the_check_only`(4건) | 없는 파일, DOCX가 아닌 파일, UTF-8이 아닌 글 파일에서 그 점검만 `failed`다 |
| `test_an_unsafe_earlier_package_is_not_opened` | DTD를 넣은 앞선 DOCX는 열지 않고 오류로 적는다 |
| `test_a_given_file_inside_the_output_directory_is_refused`(2건) | 출력 폴더 안의 파일은 거부한다 |
| `test_the_command_line_takes_both_options` | 명령줄과 `result.json`에 같은 결과가 나온다 |
| `test_a_check_that_raises_is_recorded_and_the_other_still_runs` | 한 점검이 예외를 내도 다른 점검은 돈다 |
| `test_the_functions_read_documents_without_changing_them` | 두 함수는 문서를 바꾸지 않는다 |

## 5. 결과

| 검사 | 결과 |
|---|---|
| `uv run pytest tests/` | 5,361 통과, 6 건너뜀, 3 예상 실패, 스냅숏 433 그대로. H6(새 36)과 H14(새 9)를 함께 넣은 상태에서 돌렸다. 변경 전(`146d013`)은 5,316 통과 |
| `uv run ruff check .`, `ruff format --check .` | 통과 |
| `uv run mypy content_checks.py scripts/agent_render.py` | 문제 없음 |

## 6. 한계

- **글만 본다.** 서식, 표의 모양, 쪽 나눔, 그림이 바뀐 것은 나오지 않는다. 그림을 바꿔 끼워도 나오지 않는다.
- **옮긴 문단을 옮김으로 적지 않는다.** 없어진 곳과 생긴 곳 두 건으로 나온다.
- **함께 고친 문단은 한 덩어리다.** 문단끼리 짝을 짓지 않는다.
- **되풀이되는 문단만 있는 구간은 거칠게 나온다.** 한 번만 나오는 문단이 없으면 구간 전체가 한 건이 된다. 틀린 것은 아니고 덜 잘게 나뉠 뿐이다.
- **표의 구조는 모른다.** 칸은 문단으로만 읽는다. 행을 하나 더하면 그 행의 칸들이 `added`로 나온다.
- **확정 문구는 한 문단 안에서만 찾는다.** 여러 문단에 걸친 조항은 문단마다 한 줄씩 적어야 한다.
- **확정 문구는 보이는 글로 적어야 한다.** Markdown 원문을 붙여 넣으면 굵게 표시(`**`) 때문에 없는 것으로 나온다. 가장 가까운 문단이 함께 나오므로 까닭은 알 수 있다.
- **확정 문구가 문서에 있는지만 본다.** 있어야 할 자리에 있는지, 두 번 나오는지는 보지 않는다.
- **앞선 DOCX의 크기는 따로 막지 않는다.** 실행기를 부르는 쪽이 고른 파일이다.
- **`changed_from`, `changed_to`는 글자 단위다.** `100억원 → 120억원`은 `0 → 2`로 나온다. 전체 글은 `before`, `after`에 있다.
