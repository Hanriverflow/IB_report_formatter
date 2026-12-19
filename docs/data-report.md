# 원자료에서 IB 검토 메모 만들기

[기관 디자인과 검토·배포 절차](practical-report.md)에서 PF·유동화·인수금융의 입력 키와 계산 범위, 검토용 HTML, 실습 사례를 확인할 수 있다.

금액을 한 번 지정하면 본문·표·차트가 같은 수치로 작성된다. 자유 형식의 Excel을 해석하거나 투자 의견을 생성하지 않는다. 작성의 기준은 JSON 명세와 선택한 통합문서다. **숫자를 바꿀 때는 Word가 아닌 원자료를 고쳐 새 폴더에 다시 실행한다.** 기존 Markdown 변환기는 이 명세를 자동으로 읽지 않는다.

## 가상 예시부터 실행하기

프로젝트 루트에서 실행한다. 실제 작업은 예시를 저장소 밖에 복사해서 시작한다. 결과 폴더는 매번 새 이름을 쓴다.

```powershell
uv run python scripts/data_report.py samples/data/dcm.json --output-dir "$env:LOCALAPPDATA/IBReportFormatter/demo-01"
uv run python scripts/data_report.py samples/data/credit.json --output-dir "$env:LOCALAPPDATA/IBReportFormatter/demo-02"
uv run python scripts/data_report.py samples/data/performance.json --output-dir "$env:LOCALAPPDATA/IBReportFormatter/demo-03"
```

플러그인에서는 설치 폴더를 수정하지 않는다. `setup`과 같은 외부 캐시를 쓴다. 보고서와 데이터는 플러그인 밖에 둔다.

```powershell
uv run --no-project --python 3.12 python "C:/도구/ib-report-formatter/scripts/plugin_runtime.py" data-report "D:/작업/명세.json" --workbook "D:/작업/모델.xlsx" --output-dir "D:/작업/검토01"
```

## 업무별 입력과 검산

| 예시 | 필수 입력 키 | 계산 결과 |
|---|---|---|
| [회사채 차환](../samples/data/dcm.json) | `bonds` 공모, `private_debt` 사모·CP, `loans` 은행 | `total` 세 금액의 합, `public_share` 공모 ÷ 합계 × 100 |
| [차입 부담](../samples/data/credit.json) | `debt` 총차입금, `cash` 현금성자산, `ebitda` EBITDA | `net_debt` 총차입금 − 현금성자산, `leverage` 순차입금 ÷ EBITDA |
| [영업 실적](../samples/data/performance.json) | `prior_revenue` 전기 매출, `revenue` 당기 매출, `operating_profit` 당기 영업이익 | `growth` (당기 − 전기) ÷ 전기 × 100, `margin` 영업이익 ÷ 당기 매출 × 100 |

- `subject`는 보고 대상이다. `as_of`는 **자료 기준일**(YYYY-MM-DD)이다. `sources`에는 각 출처의 공개 명칭 `name`과 기준일 `as_of`를 쓴다. 전기 수치도 같은 기준일의 비교 자료에서 얻은 경우에만 함께 쓴다. 회사명과 입력 출처명은 문서에 표시되므로 내부 경로나 비공개 명칭을 쓰지 않는다.
- `inputs`에 위 세 입력을 빠짐없이 지정한다. `compare`는 독립적으로 확인한 기준값이 있을 때만 쓴다. 입력과 계산 결과 모두 대조할 수 있다. 없는 대조값을 자체 산출값으로 채우지 않는다. `compare`가 없으면 근거 대조 미요청으로 남고 산식 검증은 계속한다.
- 각 항목에는 `source`(출처 키), `unit`과 `location`·`value` 또는 `sheet`·`cell` 한 쌍이 필요하다. 직접 입력한 금액은 `"3100"`처럼 천 단위 쉼표 없는 **문자열**이다. `location`에는 원자료에서 찾을 수 있는 쪽·항목을 쓴다. 이 위치의 문서를 프로그램이 직접 읽었다는 뜻은 아니다.
- `unit`은 보고서 표시 단위와 항목별 원단위를 각각 명시한다. 원·천원·만원·백만원·억원·조원은 단위만 환산하며 USD는 USD끼리만 쓴다. 금액은 정확히 대조하고, 환산 후 소수 여섯 자리를 넘으면 거부한다. `배`는 소수 둘째 자리, `%`는 첫째 자리로 반올림하여 대조한다. `fraction`은 **0.08 = 8%**를 뜻한다. 음의 영업이익과 순현금은 표시할 수 있지만 0 이하 분모는 거부한다.

## Excel 예시

새 `.xlsx`의 `만기` 시트 B2:B4에 숫자 3100, 700, 900을 입력하고 B5에 `=SUM(B2:B4)`, B6에 `=B2/B5`를 입력한다. 계산 후 저장한다. [연결 명세](../samples/data/dcm-excel.json)를 복사해 시트와 셀 주소를 바꿀 수 있다.

```powershell
uv run python scripts/data_report.py samples/data/dcm-excel.json --workbook "D:/작업/만기.xlsx" --output-dir "D:/작업/검토02" --external
```

통합문서 한 개만 실행 시 지정하며, 명세로 파일을 열지 않는다. 일반 Excel `.xlsx`의 대문자 A1 주소와 숫자 셀만 읽는다. 날짜나 백분율 등 셀 서식은 해석하지 않으므로 원단위와 저장 숫자를 확인한다. 수식은 **대조 셀의 저장된 숫자**만 허용한다. 수식 실행·외부 링크 갱신·재계산은 하지 않는다. 저장된 결과가 없거나 직접 산출한 값과 다르면 생성을 중단한다. 같은 파일의 저장값끼리 일치해도 자료가 최신이라는 보장은 없다.

입력 한도는 명세 256 KiB, 통합문서 16 MiB, 압축 해제 합계 64 MiB, 구성 파일 4,096개, 읽는 XML당 16 MiB다. 입력 오류·기준일 충돌·다른 통화·대조 실패 시 원자료 위치와 단위를 먼저 확인한다. 실패를 피하려고 검사를 지우거나 값을 임의로 바꾸지 않는다.

## 결과 읽기

- `draft.md`는 편집 가능한 원고다. `terms`가 본문과 표, `checks`가 표시 산식, `chart`가 같은 실행에서 계산한 그림 데이터다. 차트는 정적인 그림이다. Word 또는 Markdown에서 수치를 직접 바꾸면 차트까지 갱신되지 않는다.
- `source-ledger.json`은 명세·워크북 해시, 항목별 원단위·값·위치, 표기값, 대조·산식·차트 키를 담은 **내부 자료**다. `summary.txt`에는 근거 수치로 구성한 요약과 설명 두 문단이 있다. Word 저장 후 문단별 포함 여부를 공백 차이를 제외하고 검사한다. 임의로 작성한 다른 문장의 사실 여부는 검증하지 않는다.
- `review.txt`에서 명세 대조·산식·Word 문단 검사 건수와 Excel 저장 수식값 사용 여부를 먼저 확인한다. `compare`를 지정하면 그 근거만 표시 단위로 바꿔 `known-terms.json`에 기록한다. 이 파일로 변환기가 원고의 `terms`를 다시 대조한다. **같은 대조값을 두 번 검사**한 것이지 별도 출처가 추가된 것은 아니다. `compare`가 없으면 기준값 파일도 만들지 않는다.
- `render/document.docx`가 검토 문서다. `render/review.txt`와 `render/result.json`은 기존 엄격 변환기의 결과다. `locked_text`는 요약 문단 대조, `expected_terms`는 기준값 대조다. `ok`는 제출 승인이 아니다.
- `--external`은 DOCX에서 조건 태그와 내부 계산 속성을 제외한다. 본문·표·차트의 숫자와 출처는 그대로 보인다. 생성에 실패한 문서나 `hold` 문서는 전달하지 않는다. 원자료와 페이지, 수신자 검토 후 **외부용 DOCX만** 전달한다. 폴더 전체는 보내지 않는다.
