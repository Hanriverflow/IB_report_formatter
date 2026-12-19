# 실무 보고서 작성에서 검토 사본까지

**외부용 생성과 배포는 다르다.** 외부용 생성은 내부 조건 태그와 계산 속성을 뺀다. 원문·사진·출처에서 공개하면 안 되는 내용은 직접 선별한다. 검토용 폴더와 HTML·JSON은 외부에 보내지 않는다.

## Windows에서 시작

ZIP을 모두 풀고 `문서변환기.exe`를 실행한다. 먼저 저장 위치와 내부 검토본/외부용 사본을 고른다.

1. **Word로 변환**: 기존 Markdown을 엄격 모드로 변환한다. 원고 옆의 이미지·기관 파일 경로를 유지한다. **검토 결과 보기**에서 오프라인 HTML을 연다.
2. **원자료로 메모 작성**: 원자료 명세와 필요한 통합문서, 구성 JSON, 기관 YAML, 필수항목 JSON을 선택한다. Excel만 넣어 셀의 뜻을 추정하지 않는다. 메뉴의 문서 유형은 일반 Markdown 변환에만 적용한다.
3. **버전 비교**: 두 데이터 작업 폴더 또는 두 일반 작성기 결과 폴더를 고른다. 일반 작성기는 원본 MD도 함께 지정해야 그림 외에 차트 숫자가 비교된다. 검토 ID와 순번은 [버전 검토 안내](revision-review.md)를 따른다.

## 가상 자료로 실행

소스 프로젝트 루트에서 PowerShell로 실행한다. 출력은 매번 새 폴더를 사용한다.

```powershell
$work = Join-Path $env:LOCALAPPDATA "IBReportFormatter\training-01"
uv run python scripts/practice_cases.py --output-dir "$work\cases"
$case = "$work\cases\05-pf"
uv run python scripts/data_report.py "$case\최초.json" --workbook "$case\원자료\재무제표.xlsx" --presentation "$case\구성.json" --institution samples/design/blue.yaml --document-checks "$case\검증기준\필수항목.json" --output-dir "$work\first"
uv run python scripts/data_report.py "$case\수정.json" --workbook "$case\원자료\수정.xlsx" --presentation "$case\구성.json" --institution samples/design/blue.yaml --document-checks "$case\검증기준\필수항목.json" --output-dir "$work\second"
uv run python scripts/review_revision.py "$work\second" --previous "$work\first" --document-id example --version 1 --output-dir "$work\history"
```

거래 10건은 모두 가상이다. 각 건의 최초·수정 명세와 통합문서는 한 쌍이다. 최초 통합문서에 `오류.json`을 쓰면 대조 불일치로 저장 전 중단해야 한다. 각 메모에는 아직 회신받지 않은 조건이 있다. `render/review.html`에서 **제출 보류**가 정상이다. 이를 없애려고 확인 표시를 삭제하지 않는다. 직접 작성한 문구와 조건표의 근거는 작성자 책임이다. `검증기준/확정문구.txt`는 이후 원고 비교에 사용할 별도 기준으로 제공하며 자동으로 읽지 않는다.

## 입력과 산식

[명세 설명](data-report.md)의 기존 `dcm`, `credit`, `performance`와 같은 방식으로 금액 셀을 지정한다. 금액 입력은 한 통화로 통일한다. 인식하는 수치는 다음 다섯 개씩이다.

| template | 입력 금액 3개 | 파생 지표 2개 |
|---|---|---|
| `pf` | `sales` 예상 분양수입, `cost` 총사업비, `facility` 금융한도 | `surplus` 수입−사업비, `ltc` 한도÷사업비×100 |
| `securitization` | `pool` 기초자산, `senior` 선순위 발행액, `reserve` 별도 예치금 | `excess` 자산−선순위, `buffer` (차액+예치금)÷선순위×100 |
| `acquisition` | `price` 인수가격, `equity` 출자금, `ebitda` 대상회사 EBITDA | `funding` 가격−출자금, `multiple` 조달액÷EBITDA |

사업수지 차액은 가용 현금이 아니다. 유동화는 예치금이 자산에 포함되지 않은 경우만 적용하고 약정상 보강률을 단정하지 않는다. 인수는 수수료·기존 차입금 상환액을 포함하지 않은 조달액이다. 이 전제가 다르면 이 산식을 적용하지 않는다.

## 기관과 구성

`--institution`에 [남색](../samples/design/blue.yaml) 또는 [녹색](../samples/design/green.yaml) 형식의 기관 파일을 지정한다. 일반 IB 원고에서는 같은 폴더의 `house: institution.yaml`을 쓴다. `institution`은 실제 작성 기관이고 대상회사가 아니다. `company`와 충돌하면 중단한다. 기존 `disclaimer`는 필수이며 `cover_notice`, `approval`, `confidentiality`, `copyright`는 선택이다. `design`은 서체·포인트·기본색·여백·표·차트 표시를 제한된 키로 설정한다. 기존 `theme`을 지정하면 기관 디자인보다 우선한다. 메모에는 고지 페이지가 기본으로 없으므로 고지가 필요하면 `layout.disclaimer: true` 또는 제안서 구성을 선택한다.

[구성 예시](../samples/design/decision.json)는 `dcm`용이다. **명시한 구성에만** 다음 추천을 적용한다. 자동 추천은 실제 쪽수 보증이 아니다.

- `purpose`: 산식과 같은 이름 또는 `executive`, `proposal`, `investment`, `company`. 1~2쪽은 결정 중심 메모, 3~5쪽은 본문 중심 메모, 6쪽부터 표지와 목차가 있는 보고서, 16쪽부터 근거 부록을 별도 쪽에 둔다. `proposal`은 기관 파일·표지·고지를 요구한다.
- `pages`는 예상 쪽수 1~500, `basis`는 연결·별도·거래 기준·미확정 중 하나다. 미확정은 확인 표시로 남긴다. `request`는 결정 요청 문구, `metrics`는 같은 계산에서 고른 지표 키 3~5개다.
- 선택: `conclusion` 핵심 판단, `conditions` 거래조건, `risks` 위험·영향·대응, `checklist` 승인 조건·상태·근거, `scenarios` 기준·낙관·비관, `changes` 변경 전후, `appendix` 근거 목록. 각 표에는 최대 20행의 일반 텍스트를 넣는다. 이 표들의 수치는 자동 산식에 연결되지 않는다. 연결된 지표는 요약·재무표·차트에서 사용한다.
- `paired: true`는 재무표와 그림을 좌우로 배치한다. 일반 IB Markdown도 `charts: true`와 `paired_table: 1`로 첫 표를 지정할 수 있다. 바로 다음 블록이 차트이고 표가 병합 없는 2~3열, 머리행 포함 2~7행이어야 한다. 좁은 칸에 긴 라벨을 넣었다면 Word에서 확인하고 필요하면 나란히 배치하지 않는다.

## 검토를 마친 외부용 두 파일만 복사

이 단계는 소스판 또는 플러그인에서 실행한다. Windows에서 Microsoft Word가 필요하다. 외부용 결과를 다시 저장하거나 이름을 변경하지 않는다. 아래 예시는 보류 조건 없는 별도 가상 자료다.

```powershell
uv run python scripts/data_report.py samples/data/dcm.json --external --institution samples/design/green.yaml --output-dir "$work\external"
powershell.exe -NoProfile -NonInteractive -File scripts/word_visual_qa.ps1 -InputDirectory "$work\external\render" -OutputDirectory "$work\qa" -ExpectedPages 1 -ExportPdf
Get-FileHash "$work\qa\manifest.json" -Algorithm SHA256
```

`render/review.html`에서 미검사 항목도 확인한다. 검토자는 Word 원본과 출력된 `qa/document.pdf`의 **모든 쪽**을 열어 근거·문구·기밀·배치를 확인하고 그때의 manifest SHA-256을 별도 기록한다. `pending`은 자동으로 승인으로 바뀌지 않는다. 파일이 달라졌으면 다시 검토한다. 아래 자리표시자는 **확인한 당시**의 값으로 교체한다.

```powershell
uv run python scripts/reviewed_copy.py "$work\external\render" --pages "$work\qa\manifest.json" --reviewed-manifest "검토한-64자리-SHA256" --output-dir "$work\delivery"
```

수정 검토가 있다면 같은 외부본과 QA로 생성한 `--revision 경로/revision.json`을 함께 지정한다. 자동으로 다른 폴더를 검색하지 않는다. 내부본·초안·보류·검토 자료 변경·예상 쪽수 누락·페이지 이상을 거부한다. `document.docx`, `document.pdf` 두 파일만 새 폴더에 바이트 그대로 복사한다. 검토자가 확인한 해시는 추적용이고 전자서명이나 자동 승인 장치가 아니다. 발송하지 않는다.

플러그인은 설치 경로의 `scripts/plugin_runtime.py`에서 `data-report`, `review`, `reviewed-copy` 명령을 사용한다. `--cache-dir`과 작업·결과 경로는 플러그인 밖에 둔다. Word QA는 플러그인 안의 같은 PowerShell 스크립트를 호출한다. 패키지 설치와 원자료 보관 방법은 [설치 안내](plugin-guide.md)를 따른다.
