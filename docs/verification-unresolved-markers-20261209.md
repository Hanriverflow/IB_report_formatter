# 남은 미확인 표시 목록 검증 (2026-12-09)

이 문서는 hangeul-gosu 검토([hangeul-gosu-review-20261208.md](hangeul-gosu-review-20261208.md))의 H1 "남은 미확인 표시를 결과 JSON에 나열한다"를 구현하고 검증한 기록이다. 산출 문서는 바뀌지 않으므로 Word 쪽 검사는 하지 않았다.

> 후속(같은 날): HD3이 '실행기 결과 JSON만'으로 정해져, H3·H4를 더하면서 `unresolved_markers`와 보이는 글 읽기를 새 모듈 `content_checks.py`로 옮겼다. 동작은 같지만 하나가 바뀌었다. 같은 각주를 두 번째부터 가리킨 곳(`NOTEREF` 필드)의 번호를 첫 참조처럼 각주 표시(U+FFFC)로 읽는다. 그래서 `marker`와 `context`에 그 번호가 나오지 않는다(`tests/test_unresolved_markers.py`의 `test_a_footnote_referenced_again_reads_as_a_note_mark`). 아래 '새 모듈은 만들지 않았다'는 이 커밋 때의 기록이다. 기록: [verification-content-checks-20261209.md](verification-content-checks-20261209.md).

> 후속(2026-12-10, PR 검토): 머리글·바닥글의 표시마다 그때까지 나열한 표시 전체와 비교해, 서로 다른 표시가 많은 머리글에서 시간이 표시 수의 제곱으로 늘었다. `company:` 값에 `○○ 0 ○○ 1 …`을 넣어 렌더한 문서에서 표시 4,000개에 0.38초, 16,000개에 8.41초, 32,000개(395 KB)에 31.06초였다. 이제 이미 나열한 머리글·바닥글 표시를 부분·표시·앞뒤 글의 집합으로 기억한다. 같은 문서에서 0.02초, 0.06초, 0.11초이고 128,000개(1,641 KB)에 0.40초다. 나열하는 항목과 차례는 같다. `test_a_header_of_many_markers_is_read_in_linear_time`은 수정 전 코드로 96초가 걸려 실패한다.

## 요약

**목표.** 작성 스킬은 모르는 조건을 `[확인 필요: 항목]`으로 남기게 하지만, 남은 표시를 세는 도구가 없었다. 검토의 재현 문서는 `ok: true`, 진단·구조 이슈·경고 0으로 통과했다. 이제 실행기(`scripts/agent_render.py`)가 렌더한 문서에서 읽은 표시를 `result.json`의 `unresolved_markers`에 나열한다. `ok`, 상태, 문서는 바뀌지 않는다.

**소유자 결정(2026-12-09).** "보이는 글 기준"이다. 파싱한 뒤에는 `\[확인 필요: …\]`와 `[확인 필요: …]`가 같은 글이 되고 Word에도 똑같이 보이므로, 이스케이프한 표시도 센다. 검토 문서 H1의 완료 기준을 이에 맞춰 고쳤다.

**바꾼 것.**

| 파일 | 무엇을 |
|---|---|
| `docx_audit.py` | `unresolved_markers(doc)`: 저장된 DOCX에서 읽는 사람이 보는 글을 문단마다 모아 표시를 찾는다. `inspect_document`와 `docx-audit` 보고는 그대로다(HD3 전까지) |
| `scripts/agent_render.py` | `result.json`에 `unresolved_markers`를 싣는다. 실패해 DOCX가 없으면 빈 목록이다 |
| `tests/test_unresolved_markers.py` | 새 테스트 45개(저장소 샘플 20건 포함) |
| 문서 | `skills/ib-document/SKILL.md`, `.agents/skills/ib-document/SKILL.md`, `README.md`, `README.ko.md`, `AGENTS.md`, `CHANGELOG.md`, 검토 문서 H1, 이 문서 |

새 모듈은 만들지 않았다. 표시 찾기는 `docx_audit.py`에 두어 같은 파일의 글 해독기(`_run_content_text`), 삭제·이동 판정(`_is_removed`), `mc:AlternateContent` 판정(`_unread_branch`), 안전한 XML 읽기(`_parse_xml_part`), 스타일 조회(`_StyleLookup`)를 그대로 쓴다. 배포 목록(`pyproject.toml`)은 바뀌지 않는다.

## 환경

Windows 11(10.0.26300), Python 3.12.12, pytest 9.0.2, python-docx 1.2.0, lxml 6.0.2. 시작점은 `main`의 `c551aca`(PR #39 머지) 위 검토 문서 커밋 `f0e4eb0`이다.

## 1. 설계

**왜 DOCX를 읽나.** 보이는 글 기준이면 읽을 곳은 Word가 보여 주는 글이다. 모델에는 표지, 머리글, 면책 쪽, 용어 값, 하우스 글이 다른 경로로 조립되기 전의 모양으로 들어 있어, 모델을 읽으면 조립 규칙을 따로 흉내 내야 한다. DOCX에는 그것이 모두 조립된 채 있다. 이렇게 두면 HD3에서 `docx-audit`에 넣기로 정해도 함수를 그대로 부를 수 있다.

**표시.** 정규식 하나(`_UNRESOLVED_MARKER_RE`)로 찾는다.

| 형식 | 예 | 나열 |
|---|---|---|
| `확인 필요`가 든 대괄호 | `[확인 필요]`, `[확인필요: 금리]`, `[금리 확인 필요]` | 함 |
| `확인`으로 끝나는 대괄호 | `[발행처 확인]`, `[확인]`, `[미확인]` | 함 |
| `○` 두 개 이상 | `○○`, `○○○` | 함 |
| `확인`이 끝에 오지 않는 대괄호, 대괄호 밖의 말 | `[확인서]`, `[확인 요청서]`, `확인 필요`, `[금리] 확인` | 안 함 |
| `○` 하나 | `○ 하나` | 안 함 |

빈 괄호(gosu가 모으는 것)는 코드 이름(`render()`)과 섞여 넣지 않았다.

**읽는 글과 읽지 않는 글.** 본문, 각주·미주, 머리글, 바닥글의 글을 문단마다 이어 읽는다. 굵게·기울임으로 나뉜 표시, 하이퍼링크 글, 용어 값(content control), 필드 결과는 읽는다(다시 가리킨 각주의 `NOTEREF` 결과는 각주 표시로 읽는다, 위 후속 메모). 다음은 읽지 않는다.

- 코드 패널: 렌더러가 모든 코드 패널 첫 문단에 넣는 숨은 책갈피(`_ibrep_CODE_BLOCK_…`)가 든 표. 글꼴로 판정하지 않는다. 차트를 끈 차트 울타리와 문구가 없는 확인 울타리도 코드 패널이다.
- 인라인 코드: 코드 글꼴로 쓴 실행(run). 코드 글꼴은 첫 코드 패널의 글꼴이고, 코드 패널이 없으면 기본 스타일의 `CODE_FONT`(Consolas)다. 테마가 `CODE_FONT`를 바꿀 수 있어서다. 문서의 스타일 하나라도 그 글꼴을 쓰면(테마가 본문 글꼴을 Consolas로 한 경우 등) 코드가 글과 달라 보이지 않으므로 모든 실행을 글로 읽는다. 표시의 첫 글자나 끝 글자가 코드이면 나열하지 않는다. `[확인 필요: `조건`]`처럼 괄호가 글이면 `[확인 필요: 조건]`으로 나열한다.
- 필드 명령(`w:instrText`, `w:fldSimple/@w:instr`), 목차 필드의 결과(목차 미리보기는 제목을 되풀이한다), 숨김 실행(`w:vanish`), 삭제·이동한 글, `mc:AlternateContent`에서 읽지 않는 갈래, 대체 텍스트, 그림 속 글.

**위치.** 항목마다 `marker`(보이는 표시), `part`(`body`, `footnotes`, `endnotes`, `header`, `footer`), `heading`(본문에서 그 앞의 마지막 제목, 스타일 이름이 `Heading `으로 시작하는 문단; `docx-audit`의 제목 수와 같은 규칙), `context`(표시 앞뒤 30자, 넘치면 `…`)를 준다. 머리글과 바닥글은 구역마다 되풀이되므로 같은 항목은 한 번만 나열한다. 본문은 보이는 곳마다 나열한다(표지에 회사명이 두 번 보이면 두 번).

```json
{"marker": "[확인 필요: 상환 순위]", "part": "body", "heading": null,
 "context": "조건 하나는 [확인 필요: 상환 순위]로 남아 있다."}
```

## 2. 테스트

`tests/test_unresolved_markers.py`. 검토가 정한 대로 심어 둔 표시마다 따로 단정하고, 건수만 보지 않는다.

| 테스트 | 단정 |
|---|---|
| `test_the_review_reproduction_lists_each_marker_and_stays_ok` | 검토 재현 문서의 `○○`, `[발행처 확인]`, `[확인 필요: 상환 순위]`가 위치·앞뒤 글과 함께 하나씩 나오고, `ok`·상태·진단·렌더 경고·audit 경고가 바뀌지 않는다 |
| `test_the_cli_prints_the_list` | 명령행 JSON과 `result.json`에 같은 목록이 있다 |
| `test_a_document_without_markers_lists_none` | `[확인서]`, `확인 결과`만 있으면 빈 목록 |
| `test_a_rejected_document_lists_no_markers` | strict 거부(풀리지 않는 참조) 때 DOCX가 없고 목록이 비었다 |
| `test_code_is_not_read` | 인라인 코드, 코드 울타리, 차트를 끈 차트 울타리, `~~~` 울타리의 표시를 세지 않고 코드 패널이 3개 있다 |
| `test_escaped_and_emphasised_markers_are_listed_as_they_read` | 이스케이프, 굵게, 기울임, 코드를 품은 표시가 보이는 글로 나온다 |
| `test_markers_are_listed_wherever_a_reader_sees_them` | `ib-report` 표지(회사명·제목), 목차를 켠 문서의 제목(한 번), 용어 값, 표 칸, 목록, 콜아웃, 면책 쪽, 각주, 머리글의 표시가 차례와 제목과 함께 나온다 |
| `test_link_text_is_read_and_its_address_is_not` | 링크 글의 표시는 나오고 주소의 `○○`는 나오지 않는다 |
| `test_a_theme_code_font_is_read_from_the_code_panel` | 테마 `CODE_FONT: Courier New`에서 인라인 코드를 세지 않는다 |
| `test_code_in_the_body_font_reads_as_text` | 테마 `body_font: Consolas`에서 인라인 코드도 글로 읽고, 코드 패널은 여전히 세지 않는다 |
| `test_the_code_panel_mark_is_the_renderers` | 책갈피 앞부분이 렌더러의 상수와 같다 |
| `test_marker_forms` (8건) | 1절 표의 형식 |
| `test_field_instructions_are_not_read_and_results_are` | 필드 명령은 세지 않고 결과(복합·단순 필드)는 센다 |
| `test_a_table_of_contents_is_not_read` | 여러 문단에 걸친 목차 결과와 단순 목차 필드를 세지 않는다 |
| `test_hidden_deleted_and_moved_away_text_is_not_read` | 숨김·삭제·이동은 세지 않고, `w:vanish w:val="0"`과 삽입은 센다 |
| `test_only_the_read_branch_of_alternate_content_is_read` | 첫 `mc:Choice`만 읽는다 |
| `test_headers_and_footers_are_listed_once_for_the_same_text` | 두 구역의 같은 머리글은 한 번, 글이 다른 바닥글은 두 번 |
| `test_a_header_of_many_markers_is_read_in_linear_time` (2026-12-10) | 서로 다른 표시 40,000개가 든 머리글을 두 구역이 되풀이해도 10초 안에 읽고, 표시는 한 번씩 40,000건이 차례대로 나온다 |
| `test_reading_changes_nothing` | 읽은 뒤 XML과 파일 바이트가 같다 |
| `test_repository_samples_hold_no_unresolved_marker` (20건) | 저장소 샘플 전부에서 빈 목록(오탐 0) |

손으로 만든 DOCX를 쓰는 테스트는 엔진이 만들지 않는 Word 구조(필드 명령, 숨김·삭제, 대체 갈래, 여러 구역 머리글)를 확인한다. 나머지는 실제 파서·렌더러·실행기를 거친다.

## 3. 결과

- 새 테스트 45개 통과. 전체 결과는 아래 표와 같다. README를 고친 뒤 문서를 읽는 테스트 파일 6개(559 통과)를 다시 돌렸다.
- 렌더러를 건드리지 않았으므로 스냅숏은 그대로다.
- 저장소 `samples/profiles/term-sheet.md`와 `office-letter.md`의 문단 끝에 표시를 붙여 실행기로 렌더했다. 텀싯은 장 제목(`2. 구조도`)이 `heading`으로 나오고, 제목이 없는 공문은 `null`이다. 시험 파일은 저장소 밖 임시 폴더에 두었다.

| 검사 | 변경 전(`f0e4eb0`) | 변경 후 |
|---|---|---|
| `uv run pytest tests/` | 4,733 통과, 6 건너뜀, 1 예상 실패, 스냅숏 433 | 4,778 통과(새 45), 6 건너뜀, 1 예상 실패, 스냅숏 433 그대로 |
| `uv run ruff check .`, `ruff format --check .` | 통과 | 통과 |
| `uv run mypy .`(로컬 `dist/` 제외) | 44개 파일 문제 없음 | 44개 파일 문제 없음 |

로컬 `mypy .`는 저장소 밖으로 빠진(`.gitignore`) `dist/portable-release-20261008` 빌드 결과물 때문에 멈춘다. CI에는 그 폴더가 없다. 위 결과는 `--exclude '^dist/'`를 더한 것이다.

## 4. 한계

- 그림 속 글(차트 범주 이름, 도식 상자)과 대체 텍스트는 읽지 않는다. 차트 제목·부제·주석·출처는 Word 문단이라 읽는다.
- 코드 패널이 없고 테마가 `CODE_FONT`를 바꾼 문서에서는 인라인 코드 안 표시도 나열된다(많이 알리는 쪽).
- 한 표시가 줄바꿈(`<br>`)이나 문단을 넘으면 찾지 않는다.
- `[확인 요망]`, `[●]`, `TBD`처럼 다른 관례는 넣지 않았다. 텀싯 초안에서 흔한 `[●]`를 더할지는 따로 정할 일이다.
- 머리글·바닥글은 표시와 앞뒤 30자가 같을 때만 한 번으로 친다.
- 실제 IB 문서 묶음에서의 오탐률은 재지 않았다(검토 9절과 같음).
- `docx-audit` 보고에는 넣지 않았다(HD3). 빨간 글씨 표시는 하지 않았다(HD4).
