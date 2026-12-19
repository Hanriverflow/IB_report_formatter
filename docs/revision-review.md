# 버전별 수정 검토

한 문서의 **작성 결과 두 개**를 비교한다. 원본은 수정하지 않는다. 검토 이력에는 수치와 이전 문구가 포함되므로 결과 폴더는 내부에만 보관한다. `ok: true`는 검토 명령이 끝났다는 뜻이며 결재나 시각 검토 완료가 아니다.

## 1. 데이터 메모 비교

두 폴더는 [원자료 기반 작성 명령](data-report.md)으로 각각 생성한 폴더다. 예시는 PowerShell에서 저장소 루트를 기준으로 실행한다.

```powershell
uv run python scripts/review_revision.py D:/작업/최초 --document-id company-bond --version 1 --output-dir D:/작업/검토
uv run python scripts/review_revision.py D:/작업/수정 --previous D:/작업/최초 --document-id company-bond --version 2 --output-dir D:/작업/검토
```

`최초`와 `수정` 안에 각각 `draft.md`, `source-ledger.json`, `render/result.json`, `render/document.docx`가 있어야 한다. 출처 값·단위·위치, 비교값, 자료 해시, 표시값과 산식을 대조한다. `affected`는 산식을 따라 재확인할 지표이며 표시 결과가 실제로 달라진 `changed_display`와 다르다. `paragraph:1`은 원고 첫 일반 문단, `table:1:2:2`는 첫 표의 머리행 포함 2행 2열, `chart:1:1`은 첫 차트의 첫 항목이다. 통합문서 해시만 다르면 지정한 셀이 바뀌었다고 단정하지 않는다. 예전 근거에 원고 해시가 없을 때는 `legacy_unbound`로 구분한다. Excel은 다시 열지 않는다.

## 2. 일반 원고와 Word 문서 비교

`agent_render.py`로 만든 두 결과 폴더와 **각각 렌더링할 때 사용한 원고**를 지정한다. 이전 경로의 파일을 고쳐 쓰지 말고 버전별로 보존한다. 1번부터 두 버전을 바로 비교해도 된다.

```powershell
uv run python scripts/review_revision.py D:/작업/render-02 --draft D:/작업/02.md --previous D:/작업/render-01 --previous-draft D:/작업/01.md --document-id credit --version 1 --output-dir D:/작업/검토 --policy D:/작업/수정규칙.json
```

플러그인은 같은 인수로 `uv run --no-project --python 3.12 python "C:/도구/플러그인/scripts/plugin_runtime.py" review` 뒤에 현재 결과 폴더부터 붙인다. `--cache-dir`은 설치 폴더 밖으로 지정한다. 검토 결과도 플러그인 밖에 둔다.

- Word·원고는 `result.json`의 SHA-256과 일치해야 한다. JSON 내부의 경로를 따라가서 다른 파일을 열지 않는다. 원고가 없거나 Word에서 직접 고쳤으면 두 `.docx` 경로만 지정할 수 있다. 이때는 원고 옵션을 주지 않는다.
- 차트는 양쪽 원고가 있을 때 `fig-…` ID로 연결한다. ID가 없으면 차트 순서로, 계열과 항목은 표시 순서로 비교한다. 종류·라벨·축·강조 등 구성 변경과 그림 변경은 수치 변경과 분리한다. `range`의 양 끝과 참조선도 비교한다. 그림의 막대 높이로 데이터를 추정하지 않는다. 원고가 한쪽이라도 없으면 `pictures_only`다. 엔진 차트 표식이 남은 그림만 해시로 비교하며 임의의 Word 차트·사진은 수치 검토 대상이 아니다.
- 표는 본문에 나타난 Word 표 순서대로, 첫 열과 첫 행을 기준으로 행과 열을 맞춘다. 번호는 머리행을 포함해 1부터 시작한다. `previous_row`·`previous_column`은 이전 위치, `row`·`column`은 현재 위치다. 중복·개명·재배열은 원래 항목을 보증하지 않으며 위치별 변경 또는 삭제·추가로 보일 수 있다. 병합 너비와 세로 병합 상태를 비교한다. 레이아웃용 표도 센다. 서식·너비·중첩표·임의 Word 개체까지 완전히 비교하지 않는다.

## 3. 확정 문구와 수정 허용 구역

필요한 경우만 `--policy`로 UTF-8 JSON을 지정한다. 명시한 제목은 Word에서 보이는 정확한 제목이며 다음 제목 직전까지만 허용한다. 하위 제목도 별도로 써야 한다.

```json
{
  "editable_headings": ["만기 구조"],
  "locked": [
    {"heading": "확정 조건", "text": "최종 약정은 별도 서면으로 체결합니다."}
  ]
}
```

`editable_headings`가 빈 목록이면 수정 허용 구역이 없다. 키 자체를 생략하면 확정 문구만 검사한다. 허용 규칙이 있으면 제목의 추가·삭제·순서 변경, 제목 전 문구, 허용 밖 본문·표·그림, 각주와 머리글·바닥글 등의 문구 변경은 보류 사유다. `locked` 문단은 양쪽 문서의 지정 구역에 그대로 있어야 하며 허용 구역이라도 예외가 아니다. 한 문단 전체를 대상으로 양끝 공백을 빼고 대조한다. 문구 일부를 공백 없이 확인하는 기존 `--locked-text`와는 다르다. 문서 잠금 기능이 아니라 **사후 점검**이다.

## 4. Word 페이지 자동 점검

신뢰하는 자체 생성 문서를 별도 폴더에 모아 Windows와 Microsoft Word에서 실행한다. 원고만 보고 쪽수를 추측하지 않는다.

```powershell
powershell.exe -NoProfile -NonInteractive -File scripts/word_visual_qa.ps1 -InputDirectory D:/작업/render-02 -OutputDirectory D:/작업/qa-02 -ExpectedPages 3
```

검토 명령에 `--pages D:/작업/qa-02/manifest.json` 및 필요하면 `--previous-pages D:/작업/qa-01/manifest.json`을 붙인다. 예상 쪽수 불일치로 Word 명령이 실패한 경우에도 저장된 완전한 기록은 검토할 수 있다. 문서 해시와 같은 폴더의 쪽별 PNG 해시를 확인한다.

- `checked`: 본문이 빈 쪽, 끝에 남은 제목, 표가 이어지는 쪽, 표 바로 다음 쪽의 출처, 마지막 쪽을 제외한 짧은 본문(공백 제외 40자 미만, 표·인라인 그림 없음)을 확인한다. 예상 쪽수 차이와 직전보다 25% 이상이면서 2쪽 이상 늘어난 경우도 표시한다.
- `count_only`: 예전 기록이라 쪽별 신호가 없다. `not_requested`: 페이지를 검사하지 않았다. 자동 결과가 깨끗해도 잘림·겹침·본문 밖 도형·금액 줄바꿈과 의도된 분할은 직접 확인한다.

## 5. 이력 읽기

`검토/company-bond/v000002/review.txt`에는 원문 없는 요약, `revision.json`에는 상세 변경과 파일 해시가 있다. 문서 ID는 영문 소문자로 시작해 소문자·숫자·`_`·`-` 64자 이내다. 2번부터는 같은 ID의 직전 검토에 사용한 현재 문서·원고·근거가 다음 검토의 이전 자료와 일치해야 한다. 기존 번호를 덮어쓰지 않는다. 검토 순번은 Word의 `Version` 속성이 아니며 기록 시각은 UTC다. 해시는 같은 자료를 재확인하기 위한 것이며 전자서명이 아니다.

기존 작성 단계가 보류이거나 수정 규칙 위반·빈 본문·마지막 제목·출처 분리·예상 쪽수 차이가 있으면 `hold`, 아니라면 `review_required`다. 표가 다음 쪽에 이어지거나 글이 적거나 이전보다 쪽수가 늘어난 사실만으로는 보류하지 않는다. 미요청·미비교 항목과 실제 변경을 함께 확인한다. `failed`는 자료 확인 또는 이력 저장 실패이므로 차이가 없다는 뜻이 아니다. 외부용 사본과 검토 자료를 함께 보내지 않는다.
