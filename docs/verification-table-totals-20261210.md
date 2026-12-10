# 표 합계 검산 검증 (2026-12-10)

이 문서는 hangeul-gosu 검토([hangeul-gosu-review-20261208.md](hangeul-gosu-review-20261208.md))의 소유자 결정 HD2 "표 사양의 `total_rows`에 적은 행만 검산한다"를 구현하고 검증한 기록이다. 산출 문서는 바뀌지 않으므로 Word 쪽 검사는 하지 않았다.

## 요약

**목표.** 검토 3절의 표는 금액이 3,500 + 4,000 + 2,500 = 10,000인데 합계 칸이 10,500이다. IB는 이 문서를 `ok: true`, 진단 0으로 통과시켰고, gosu의 점검기도 합계 줄에 빈 칸이 있어 놓쳤다. 이제 실행기(`scripts/agent_render.py`)가 `result.json`에 두 가지를 더 싣는다. `table_totals`는 표 사양의 `total_rows`에 적은 행 가운데 위 행들의 합과 다른 곳, 더할 수 없는 칸, 합계가 될 수 없는 행을 나열한다. `table_totals_checked`는 견준 합계 칸의 수다. `ok`, 상태, strict 판정, 문서는 바뀌지 않는다.

**소유자 결정(HD2, 2026-12-09)과 이 작업에서 정한 것.** 결정은 다섯 가지다. 왼쪽이 결정이고 오른쪽이 이 작업에서 그 결정을 읽은 방식이다.

| 결정 | 이 작업에서 정한 것 |
|---|---|
| `total_rows`에 적은 행만 검산한다 | 다른 행은 읽지 않는다. `합계` 같은 글자로 행을 찾지 않는다. `subtotal_rows`의 행도 검산하지 않는다 |
| 소계 행은 더하지 않고 범위 안 상세 행의 합과 비교한다 | 합계 행의 범위는 '바로 앞 합계 행 다음부터 이 행 앞까지'의 본문 행이다. 앞 합계 행이 없으면 첫 본문 행부터다 |
| 상세 행에 금액이 없으면 소계의 합과 비교한다 | 열마다 따로 본다. 범위의 상세 행 가운데 그 열에 금액을 적은 행이 하나도 없을 때만 소계 행을 더한다 |
| 허용 폭은 합계 한 칸에 더한 숫자마다 한 칸 | '한 칸'을 표시 단위 하나로 읽었다. 허용 폭 = 더한 숫자의 개수 × 표시 단위. 표시 단위는 합계 칸과 더한 칸 가운데 가장 굵은 것이다(`6.9`는 0.1, `7`은 1, `10억원`은 1억 원) |
| 합계가 될 수 없는 행은 `not_a_sum`으로 알린다 | 세 가지 경우다. 행에 금액이 없다, 범위에 행이 없다(첫 본문 행이거나 바로 앞이 합계 행이다), 금액을 적은 열마다 위에 금액이 없다 |
| 결과는 실행기 결과 JSON에만 낸다 | `table_totals`, `table_totals_checked`. `docx-audit`, 모델 경고, strict 판정에는 넣지 않는다 |

'허용 폭'의 읽기가 소유자의 뜻과 다르면 `numeric_checks._compare_total`의 `tolerance` 한 줄과 `test_the_sum_may_differ_by_one_step_for_each_number_added`를 고치면 된다.

**바꾼 것.**

| 파일 | 무엇을 |
|---|---|
| `numeric_checks.py` | `check_total_rows(rows, total_rows, subtotal_rows, roles)`: 본문 행의 칸 글을 받아 항목과 견준 칸 수를 준다 |
| `document_profiles.py` | `table_totals(model)`: 파싱한 모델의 표를 읽어 위 함수를 부르고, 항목마다 표 번호·캡션·단위·앞 제목·행 이름·열 머리를 붙인다 |
| `scripts/agent_render.py` | `result.json`에 `table_totals`, `table_totals_checked`를 싣는다. 점검이 예외를 내면 `content_check_errors`에 `check: table_totals`로 남긴다 |
| `tests/test_table_totals.py` | 새 테스트 70개(저장소 샘플 20건 포함) |
| 문서 | `AGENTS.md`, `CHANGELOG.md`, `README.md`, `README.ko.md`, 두 `SKILL.md`, 검토 문서(HD2 진행, 10.1절), 이 문서 |

새 모듈은 없다. 배포 목록(`pyproject.toml`)은 바뀌지 않는다.

## 환경

Windows 11(10.0.26300), Python 3.12.12, pytest 9.0.2, python-docx 1.2.0. 시작점은 `main`의 `e22d70e`(PR #40 머지) 위 재검토 기록 커밋 `419971e`다.

## 1. 설계

**모델을 읽는다.** 다른 내용 점검(`content_checks.py`)은 저장한 DOCX를 읽지만, 이 점검은 파싱한 모델의 표 칸을 읽는다. 까닭은 둘이다. DOCX에는 어느 행이 `total_rows`에 적혔는지 남지 않는다(굵은 글씨와 선뿐이다). 그리고 검토 3절이 적은 대로, 글을 다시 잘라 칸을 찾으면 빈 칸이 있는 줄을 잘못 읽는다. 실행기는 렌더에 쓴 모델을 그대로 넘긴다. 용어 값(`{{key}}`)은 이미 넣어진 뒤라 보이는 대로 읽는다.

**칸을 읽는 법.** 금액은 `numeric_checks.read_quantity`로 읽는다. `schedule`과 `checks:`가 쓰는 것과 같은 함수다.

| 칸 | 읽는 값 |
|---|---|
| `1,000`, `(200)`, `△300`, `-100`, `약 1,000`, `[200]` | 금액(괄호와 `△`, `-`는 음수) |
| `10억원`, `5,000만원` | 원으로 바꾼 금액. 단위가 달라도 더한다 |
| 빈 칸, `-`, `해당 없음`처럼 숫자가 없는 글, 병합된 칸(`<<`, `^^`) | 아무것도 적지 않은 것 |
| `1,200(E)`, `1,2`, `1,000<sup>1</sup>` | 읽을 수 없음(`unreadable`, 이유 `not one number`) |
| 합계가 그냥 숫자인데 `12개월`, `10억원` | 단위가 다름(`unreadable`, 이유 `not in the unit of the total`) |

위첨자·아래첨자가 든 금액은 `schedule`과 같이 태그를 붙인 채 읽으므로 읽을 수 없는 칸이 된다. `10<sup>2</sup>`를 102로 읽지 않기 위해서다.

**더하지 않는 열과 칸.** 비율은 더하는 값이 아니다. 표 사양의 열 역할이 `percent`, `bps`, `multiple`인 열과, 역할이 없어도 `8.3%`·`25bp`처럼 비율로 적은 합계 칸은 건너뛴다. 역할이 `text`, `code`, `date`인 열도 건너뛴다. 저장소 샘플 `samples/qa/ib-table-rules.md`의 손익계산서가 이 규칙이 필요한 예다. 마지막 열이 증감률(`percent`)이라 더하면 16.0이 아니라 21.7이 된다. 합계 행의 칸이 숫자가 든 글이지만 금액이 아니면(`합계 (2건)`) 그 칸은 이름으로 보고 건너뛴다.

**읽을 수 없는 칸이 있으면 견주지 않는다.** 더할 칸 하나를 읽지 못하면 합을 알 수 없다. 그 합계 칸은 `mismatch`로도, 견준 것으로도 세지 않고 `unreadable` 항목 하나만 낸다.

**항목의 모양.**

```json
{"table": 1, "caption": "항목별 예산", "unit": "천원", "heading": "예산",
 "label": "합계", "header": "금액", "kind": "mismatch", "row": 4, "column": 3,
 "stated": "10,500", "sum": "10,000", "difference": "500", "tolerance": "3",
 "rows": [1, 2, 3], "subtotals": false}
```

`table`은 표 사양이 세는 표 번호다(`Table 2 schedule: …` 경고와 같은 번호). `row`와 `rows`는 머리 행을 뺀 본문 행 번호이고 `column`은 1부터 센다. `stated`, `sum`, `difference`, `tolerance`는 표에 적힌 단위의 값이다. 돈에 단위를 붙여 쓴 칸(`10억원`)은 원으로 적는다. `subtotals`가 `true`면 소계 행을 더한 것이다. `unreadable`은 `at_row`, `text`, `reason`을, `not_a_sum`은 `reason`을 준다(`column`과 `header`는 `null`).

**`table_totals_checked`.** 견준 합계 칸의 수다. 목록이 비었을 때 '모두 맞았다'와 '아무것도 보지 않았다'를 가를 수 있다.

**없는 행.** `total_rows`의 값은 사양을 읽을 때 본문 행 범위로 검증된다. 손으로 만든 모델이 표에 없는 행을 적으면 그 행은 건너뛰고 범위도 옮기지 않는다.

**속도.** 합계 행마다 제 범위만 읽고, 범위는 서로 겹치지 않는다. 행 200,000개에 합계 행 100,000개인 표를 1.0초에, 행 400,000개를 한 합계 행이 더하는 표를 1.8초에 읽었다(이 PC, 전체 테스트가 함께 도는 중에 잰 값. `test_a_long_table_is_read_in_linear_time`).

## 2. 테스트

`tests/test_table_totals.py`. 심어 둔 오류마다 따로 단정하고, 건수만 보지 않는다. 실행기를 거치지 않는 테스트도 실제 파서가 읽은 모델로 한다(마지막 세 가지는 함수를 바로 부른다).

| 테스트 | 단정 |
|---|---|
| `test_the_seeded_total_is_listed_and_the_document_stays_ok` | 검토의 표에서 항목 하나가 사전 전체로 나온다. 비율 열(100%)은 세지 않아 견준 칸은 1이다. `ok: true`, 진단·구조 이슈·`content_check_errors`는 비어 있다 |
| `test_the_cli_prints_the_list` | 명령행 JSON과 `result.json`에 같은 목록이 있다 |
| `test_the_sample_with_totals_rows_lists_nothing` | 저장소 샘플은 0건이고 견준 칸은 7이다(손익계산서의 돈 열 넷, 둘째 표의 셋) |
| `test_a_document_without_total_rows_is_not_checked` | `total_rows`를 지우면 `합계` 행이 있어도 0건, 견준 칸 0 |
| `test_a_rejected_document_lists_nothing` | 거부된 문서는 DOCX가 없고 목록이 비었다 |
| `test_a_check_that_fails_never_changes_ok` | 예외를 내는 점검은 `content_check_errors`에 남고 `ok`·상태는 그대로다 |
| `test_a_term_value_is_read_as_displayed` | 합계 칸을 `{{total}}`로 써도 같은 항목이 나온다 |
| `test_subtotal_rows_are_not_added` | 소계를 빼고 더한 350은 0건. 소계까지 더한 700은 1건이고 더한 행은 1, 2, 4다 |
| `test_subtotals_are_added_when_no_other_row_states_an_amount` | 상세 행에 금액이 없으면 소계 둘을 더한다(`subtotals: true`) |
| `test_each_totals_row_adds_the_rows_after_the_one_before_it` | 둘째 합계 행은 첫 합계 행 다음부터 더한다. `total_rows`를 거꾸로 적어도 같다 |
| `test_the_table_number_counts_every_table` | `total_rows`가 없는 표도 번호에 든다. 캡션이 없으면 `null`, 앞 제목은 그 표 앞의 것 |
| `test_the_header_of_a_merged_header_cell_is_the_cell_above` | 머리 행 둘에서 열 머리를 읽는다 |
| `test_amounts_are_read_as_displayed`(10건) | 음수 세 꼴, 틀린 합계, 줄표·빈 칸·글, `약`과 대괄호, 단위가 다른 돈 |
| `test_a_money_mismatch_gives_every_figure_in_won` | 적힌 값·차이·허용 폭이 원으로 나온다 |
| `test_the_sum_may_differ_by_one_step_for_each_number_added`(8건) | 1.2 + 2.3 + 3.4 = 6.9. 7.2와 6.6은 통과, 7.3과 6.5는 항목. 정수로 적은 합계는 9까지 통과, 10은 항목 |
| `test_ratios_labels_and_dates_are_not_added`(4건) | 역할이 `percent`인 열, `%`·`bp`로 적은 칸, `code`·`date` 열은 세지 않고 `number` 열은 센다 |
| `test_merged_cells_state_nothing` | 위 칸에 병합된 칸은 금액을 두 번 세지 않는다 |
| `test_a_cell_that_cannot_be_added_is_listed_and_the_total_is_not_compared`(5건) | 읽을 수 없는 칸 셋, 단위가 다른 칸 둘. 견준 칸은 0 |
| `test_a_row_that_cannot_be_a_sum_is_listed`(5건) | 첫 본문 행, 합계 행 바로 뒤, 금액 없는 행 둘, 위에 금액이 없는 행 |
| `test_a_hand_built_model_is_read_without_the_parser` | 길이가 다른 행, 표에 없는 행 번호, `content`만 있는 칸 |
| `test_a_listed_row_the_table_does_not_have_moves_no_range` | 없는 행 번호(-3)가 범위를 옮기지 않는다. 고치기 전에는 표 끝의 행을 더했다 |
| `test_any_cells_are_read_without_an_error` | Hypothesis 200건: 어떤 칸 글·행 번호·역할에서도 예외 없이 세 가지 종류만 나오고 JSON으로 쓸 수 있다 |
| `test_a_long_table_is_read_in_linear_time` | 행 200,000개를 10초 안에 |
| `test_repository_samples_list_nothing`(20건) | 저장소 샘플 전부에서 0건 |

## 3. 결과

- 검토 3절의 표: `mismatch` 1건(적힌 값 10,500, 더한 값 10,000, 차이 500, 허용 폭 3). `ok: true`.
- 저장소 샘플 20건: 0건. `total_rows`를 쓰는 샘플은 `samples/qa/ib-table-rules.md` 하나이고 합계 칸 7개가 모두 맞는다.
- 렌더러와 파서의 출력 경로를 건드리지 않았으므로 스냅숏은 그대로다.

| 검사 | 결과 |
|---|---|
| `uv run pytest tests/` | 5,171 통과(새 70), 6 건너뜀, 3 예상 실패, 스냅숏 433 그대로. 변경 전은 5,101 통과 |
| `uv run ruff check .`, `ruff format --check .` | 통과 |
| `uv run mypy document_profiles.py numeric_checks.py scripts/agent_render.py` | 문제 없음 |

로컬의 `uv run mypy .`는 git이 무시하는 `dist/`와 `output/` 폴더의 파일 때문에 멈춘다. CI에는 그 폴더가 없다.

## 4. 한계

- **그대로 더한 값이 아닌 합계 행은 `mismatch`로 나온다.** 비용을 양수로 적은 손익계산서의 이익(매출액 1,000, 매출원가 700, 매출총이익 300)이나 비율 단위 없이 적은 평균이 그렇다. 행의 뜻을 글자로 추측하지 않는다는 원칙 때문에 가리지 않는다. 항목은 판단할 거리다.
- **비율은 검산하지 않는다.** 구성비의 합이 100%인지는 보지 않는다. 필요하면 `checks:`로 선언한다.
- **허용 폭이 넓다.** 정수로 적은 금액 여섯 개의 합계는 6까지 다를 수 있다. 숫자 하나를 한두 단위 잘못 옮긴 것은 잡지 못한다.
- **`subtotal_rows`의 행은 검산하지 않는다.** 소계가 제 상세 행의 합과 같은지는 보지 않는다(결정이 `total_rows`만이다).
- **범위가 빈 합계 행은 `not_a_sum`이다.** 부문 합계 뒤의 총합계를 모두 `total_rows`에 적으면 총합계는 더할 행이 없다. 부문 합계를 `subtotal_rows`에 적으면 총합계가 상세 행의 합과 견주어진다.
- 표 사양이 세는 표만 읽는다. 콜아웃(`>`) 안에 쓴 표 모양의 글은 표 요소가 아니므로 대상이 아니다.
- 실제 IB 문서 묶음에서의 오탐률은 재지 않았다.

## 5. 각주 표시가 붙은 금액 (같은 날 고침)

**결함.** 금액 뒤나 앞에 각주 표시가 있으면 그 번호가 금액에 붙어 읽혔다. 칸의 글을 런마다 이어 붙였는데, 각주 표시의 런이 각주 번호를 글로 갖고 있기 때문이다. [improvement-plan-20261210.md](improvement-plan-20261210.md)의 P1로 찾았다. 기존 `schedule` 검사도 같은 함수(`document_profiles._schedule_cell_text`)로 칸을 읽어 같은 결함이 있었다.

| 표(`total_rows: [3]`) | 고치기 전 | 고친 뒤 |
|---|---|---|
| `1,000`, `200[^1]`, 합계 `1,200` | `mismatch`(합 3,001) | 0건 |
| `1,000`, `200[^1]`, 합계 `3,001` | 0건, 검산한 것으로 셈 | `mismatch`(합 1,200) |
| `1,000[^1]`, `200`, 합계 `1,200` | `unreadable`(`1,0001`) | 0건 |
| `1,000`, `200`, 합계 `1,200[^1]` | `not_a_sum` | 0건 |
| 맞는 상환표의 상환액 하나를 `75[^1]`로 | 경고 넷, strict 거부 | 각주 없는 상환표와 같다 |

**고친 것.** 각주 표시의 런(`footnote_id`가 있는 런)은 금액을 읽을 때 뺀다. 문서는 바뀌지 않는다. 다른 글 옆에 `^…^`나 `~…~`로 올리거나 내린 글(`400^2^`)은 HTML `<sup>` 쌍처럼 태그를 붙여 읽지 못하는 것으로 알린다. 전에는 4002로 읽었다. 칸 전체가 올린 글 하나뿐이면 전처럼 읽는다.

**남은 한계.** IB 프로파일에서 옛 방식 각주 표시(`400^1^`)를 금액 옆에 쓰면 금액으로 읽지 않고 `unreadable`로 알린다. 그 표시가 각주인지 제곱인지는 모델에서 알 수 없다. `[^1]`로 쓰면 읽는다.

| 테스트 | 단정 |
|---|---|
| `test_a_footnote_mark_is_no_part_of_the_amount`(7건) | 표시가 뒤, 앞, 빈칸 뒤, 합계 칸, 괄호 음수 뒤, 굵은 금액 뒤에 있어도 0건이고 검산한 칸이 1이다 |
| `test_a_wrong_total_beside_a_footnote_mark_is_listed` | 전에 지나가던 `3,001`이 `mismatch`(합 1,200)로 나온다 |
| `test_a_raised_digit_beside_an_amount_is_not_read_into_it`(2건) | `400^2^`, `400~2~`가 `unreadable`이다 |
| `test_a_wholly_raised_amount_is_read_as_before` | `^200^`만 든 칸은 200으로 읽는다 |
| `test_a_footnote_mark_in_a_schedule_cell_is_no_part_of_the_amount`(5건, `tests/test_numeric_checks.py`) | 상환액, 잔액, 회차, 줄표 칸의 각주 표시가 상환표의 경고를 바꾸지 않는다 |
| `test_a_wrong_schedule_amount_beside_a_footnote_mark_is_still_reported` | 틀린 상환액은 각주가 붙어도 그 값으로 알린다 |

고친 뒤의 전체 테스트: 5,490 통과, 6 건너뜀, 3 예상 실패, 스냅숏 433 그대로(Windows 11, Python 3.12, 2026-12-10). 고치기 전(`34b108e`)은 5,467 통과였다.
