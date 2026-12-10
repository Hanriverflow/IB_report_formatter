# 쓰인 글꼴 목록 검증 (2026-12-10)

이 문서는 hangeul-gosu 검토([hangeul-gosu-review-20261208.md](hangeul-gosu-review-20261208.md))의 H15 "쓰인 글꼴 목록"을 구현하고 검증한 기록이다. 산출 문서는 바뀌지 않는다.

## 요약

**목표.** 받는 쪽 PC에 없는 글꼴은 다른 글꼴로 바뀌어 그려지고, 그러면 줄과 쪽이 달라진다. 테마가 글꼴을 바꿀 수 있는데 지금까지는 문서가 어떤 글꼴을 쓰는지 알려 주는 곳이 없었다. 이제 실행기 결과의 `fonts_used`가 문서가 이름 붙인 글꼴을 나열한다.

**이 작업에서 정한 것.**

| 무엇 | 정한 것 | 까닭 |
|---|---|---|
| 두는 곳 | 실행기 결과(`content_checks.fonts_used`) | `docx-audit`의 JSON은 샘플마다 고정되어 있다. 목록은 판정이 아니라 알림이다 |
| 허용 목록 | 두지 않는다. 나열만 한다 | gosu는 허용 목록 밖의 글꼴을 알린다. IB는 받는 쪽에 무엇이 있는지 모른다 |
| 세는 것 | `runs`(보이는 부분의 런이 직접 이름 붙인 수), `definitions`(문서 기본값, 쓰인 스타일, 번호 매기기 수준이 이름 붙인 수) | 런이 0이고 정의만 있는 글꼴은 기본값이나 글머리 기호의 글꼴이다 |
| 쓰이지 않는 스타일 | 세지 않는다 | python-docx의 기본 양식에는 쓰이지 않는 스타일이 70개쯤 있고 모두 테마 글꼴을 가리킨다. 다 세면 쓰지도 않는 글꼴이 맨 위에 온다(처음 구현에서 `Calibri` 66건) |
| 테마 글꼴 | 테마가 준 이름으로 읽는다. 이름이 없으면 뺀다 | `minorHAnsi`는 글꼴 이름이 아니다 |

**바꾼 것.**

| 파일 | 무엇을 |
|---|---|
| `content_checks.py` | `fonts_used` |
| `scripts/agent_render.py` | 결과의 `fonts_used` |
| `tests/test_fonts_used.py` | 새 테스트 6개 |
| 문서 | `README.md`, `README.ko.md`, `CHANGELOG.md`, `AGENTS.md`, 검토 문서(H15 진행), 이 문서 |

## 1. 결과의 꼴

`business-report` 문서 하나를 렌더한 결과다.

```json
"fonts_used": [
  {"name": "Malgun Gothic", "runs": 17, "definitions": 3},
  {"name": "Symbol", "runs": 0, "definitions": 4},
  {"name": "Calibri", "runs": 0, "definitions": 2},
  {"name": "Cambria", "runs": 0, "definitions": 1}
]
```

`Symbol`은 글머리 기호의 글꼴이고, `Calibri`와 `Cambria`는 문서 기본값과 테마의 글꼴이다. 본문은 모두 맑은 고딕으로 그려진다.

## 2. 테스트

`tests/test_fonts_used.py`.

| 테스트 | 단정 |
|---|---|
| `test_the_runner_lists_the_fonts_of_the_render` | 실행기 결과에 본문 글꼴(런과 정의 모두)과 코드 패널의 글꼴(런)이 있고, 많이 쓰인 순서이며, 저장된 DOCX를 직접 읽은 것과 같다 |
| `test_a_run_font_is_counted_for_every_script_it_names` | 런의 라틴 글꼴과 동아시아 글꼴을 따로 센다 |
| `test_only_styles_in_use_are_counted` | 쓰인 스타일과 그 바탕 스타일의 글꼴은 세고, 쓰이지 않는 스타일의 글꼴은 나오지 않는다 |
| `test_a_theme_font_is_read_by_the_name_the_theme_gives` | 테마 글꼴은 테마가 준 이름으로 나오고, 이름이 없는 것은 빠진다 |
| `test_headers_notes_and_numbering_are_read` | 머리글의 런이 이름 붙인 글꼴이 나오고 다른 수는 그대로다 |
| `test_a_document_without_fonts_lists_only_its_defaults` | 런이 글꼴을 이름 붙이지 않으면 `runs`는 모두 0이다 |

## 3. 결과

| 검사 | 결과 |
|---|---|
| `uv run pytest tests/` | 5,432 통과(새 6), 6 건너뜀, 3 예상 실패, 스냅숏 433 그대로. 변경 전(`81fe132`)은 5,426 통과 |
| `uv run ruff check .`, `ruff format --check .` | 통과 |
| `uv run mypy content_checks.py scripts/agent_render.py` | 문제 없음 |

## 4. 한계

- **받는 쪽에 그 글꼴이 있는지는 모른다.** 이름만 나열한다.
- **실제로 그려지는 글꼴과 다를 수 있다.** Word는 글자의 문자 체계에 따라 라틴·동아시아 글꼴 가운데 하나를 고른다. 한글만 있는 런에 붙은 라틴 글꼴도 센다.
- **스타일이 쓰였는지는 이름으로만 본다.** 문단·런·표가 이름 붙인 스타일, 기본 스타일, 그 바탕과 연결 스타일을 쓰인 것으로 본다. 번호 매기기 수준은 쓰였는지 가리지 않고 센다.
- **그림 속 글자의 글꼴은 보지 않는다.** 차트와 수식은 그림이다.
- **글꼴을 문서에 묻지 않는다.** 묻는 것은 출력이 바뀌는 다른 일이다.
