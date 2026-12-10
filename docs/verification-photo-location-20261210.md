# 사진 위치 정보 경고 검증 (2026-12-10)

이 문서는 hangeul-gosu 검토([hangeul-gosu-review-20261208.md](hangeul-gosu-review-20261208.md))의 H10 "사진의 위치 정보(EXIF)가 DOCX에 그대로 남는다"를 구현하고 검증한 기록이다. 산출 문서는 바뀌지 않으므로 Word로 열어 보는 검증은 하지 않았다.

## 요약

**목표.** 휴대전화로 찍은 사진에는 찍은 곳(EXIF의 GPS 위도·경도)이 들어 있다. Word 화면에는 보이지 않는다. 그런데 DOCX는 그림 파일을 그대로 담으므로, 문서를 받은 사람은 찍은 곳을 읽을 수 있다. 이제 그런 사진을 넣으면 그림마다 경고를 한 번 낸다.

**소유자 결정(HD6, 2026-12-10).** 경고를 먼저 넣는다. 넣을 때 지우는 것은 출력이 바뀌므로 따로 정한다. 그래서 이 작업은 그림 파일을 건드리지 않는다.

**결정이 정하지 않아 이 작업에서 정한 것.**

| 무엇 | 정한 것 | 까닭 |
|---|---|---|
| 경고가 가는 곳 | 대체 텍스트 경고와 같은 길: `IBDocumentRenderer.warnings`, 로그, 실행기 결과의 `render_warnings` | 실행기 없이 `md-to-word`만 쓰는 사람도 보아야 한다 |
| 위치 정보로 보는 것 | EXIF의 GPS 묶음에 위도(2번)나 경도(4번)가 있는 것 | 판 번호, 반구 글자(N/E), 고도만으로는 곳을 알 수 없다 |
| 경고에 적는 것 | 파일의 마지막 이름(또는 `embedded image`)과 Word의 그림 이름 | 좌표, 기기 이름, 폴더 경로는 적지 않는다. 경고와 로그가 정보를 다시 퍼뜨리면 안 된다 |
| 읽는 법 | 파일의 구조만 직접 읽는다. Pillow를 엔진의 의존성으로 더하지 않는다 | 화소를 풀지 않고, 깨진 파일에서 예외가 나지 않으며, 읽는 시간이 파일 길이에 비례한다 |

**바꾼 것.**

| 파일 | 무엇을 |
|---|---|
| `ib_render_media.py` | `holds_photo_location`(그림 파일에 위도나 경도가 있는지), `ImageRenderer.warn_photo_location`(경고), `_source_name`(두 경고가 함께 쓰는 이름 짓기) |
| `ib_render_text.py` | 문단·목록·표 칸 안의 그림도 같은 함수를 부른다 |
| `tests/test_photo_location.py` | 새 테스트 49개 |
| 문서 | `README.md`, `README.ko.md`, `CHANGELOG.md`, `AGENTS.md`, 검토 문서(H10 진행), 이 문서 |

## 환경

Windows 11(10.0.26300), Python 3.12.12, pytest 9.0.2, python-docx 1.2.0, Pillow 12.1.0(테스트에서만 쓴다). 시작 커밋은 H2를 넣은 `1eaabd2`이다.

## 1. 설계

**읽는 것.** python-docx가 문서에 담은 바이트를 그대로 읽는다(넣은 그림의 `a:blip`이 가리키는 부분). 그래서 판정한 파일이 DOCX에 든 파일과 같다.

| 형식 | 읽는 곳 |
|---|---|
| JPEG | 그림 자료(SOS) 앞에 있는 APP1 조각 가운데 `Exif`로 시작하는 것 |
| PNG | `eXIf` 덩이. 그림 자료의 앞이든 뒤든 읽는다 |
| TIFF | 파일 자체의 첫 목록(IFD0) |
| GIF, BMP, 그 밖 | 읽지 않는다. EXIF를 담지 않는다 |

EXIF 묶음(TIFF 구조)에서는 첫 목록의 GPS 포인터(0x8825)를 따라가 그 목록의 항목 번호만 본다. 값은 읽지 않는다. 두 바이트 순서(`II`, `MM`)를 모두 읽는다. 목록이 묶음 밖을 가리키면 없는 것으로 본다.

**경고.**

```text
Image with location data (EXIF GPS): 'site.jpg', Word name 'Picture 1'. The DOCX keeps where the photo was taken; remove it from the image file if the place is not to be shared.
```

그림마다 한 번이다. 같은 파일을 두 번 넣으면 두 번 나온다(대체 텍스트 경고와 같다). 설명도 없는 사진이면 두 경고가 다 나온다.

**부르는 곳.** 대체 텍스트 경고를 부르는 두 곳이다. 문단으로 선 그림(`ImageRenderer._insert_image`: 파일, Base64)과 글 안의 그림(`TextRenderer._render_inline_image`: 문단, 목록, 표 칸, `data:`).

## 2. 재현과 결과

검토 때의 재현(위치와 기기 이름을 넣은 640×480 JPEG, `business-report`)을 같은 스크립트로 다시 돌렸다.

| 항목 | 변경 전(검토 때) | 변경 후 |
|---|---|---|
| 실행기 `ok` | `true` | `true` |
| `diagnostics` | 0 | 0 |
| `render_warnings` | 0 | 1(위 경고) |
| `md-to-word --strict` | 저장, 경고 없음 | 저장, `[WARNING] Image with location data …` 한 줄 |
| DOCX의 `word/media/image1.jpg` | 좌표와 기기 이름이 있다 | 그대로 있다(결정대로 지우지 않는다) |

## 3. 테스트

`tests/test_photo_location.py`. 시험 그림은 테스트가 바이트로 직접 만든다(`exif_block`, `jpeg`, `png`). 엔진의 판독과 따로 만든 것이고, 만든 파일이 정말 그런 파일인지는 Pillow의 EXIF 판독으로 확인한다(`pillow_reads_a_place`). 좌표는 지어낸 값이다.

| 테스트 | 단정 |
|---|---|
| `test_a_located_photo_adds_one_warning`(8건) | 문단 그림, `<img>` 한 줄, Base64, 문단 안, `data:`, 목록, 파이프 표 칸, HTML 표 칸에서 경고 문장 전체가 한 번 나오고 로그에도 한 번 나온다. `errors`는 비어 있다 |
| `test_the_warning_holds_no_coordinates_and_no_folder` | 경고에 좌표의 숫자, 기기 이름, 폴더 이름이 없다 |
| `test_the_document_and_the_stored_photo_are_unchanged` | 경고를 끈 렌더와 `word/`의 모든 부분이 같다. 담긴 그림은 원본 바이트 그대로이고 위치가 남아 있다 |
| `test_every_located_picture_is_named` | 그림 넷 가운데 위치가 있는 셋만, 각자의 Word 이름으로 나온다 |
| `test_a_located_photo_without_a_description_adds_both_warnings` | 설명 없는 사진은 두 경고가 차례로 나온다 |
| `test_warnings_are_reset_on_every_render` | 다음 렌더에 경고가 남지 않는다 |
| `test_the_warning_never_rejects`(2건) | strict든 아니든 저장되고, 저장된 그림에 위치가 남아 있다 |
| `test_the_runner_lists_the_warning_and_stays_ok` | 실행기 결과가 `ok: true`, 진단 0, `render_warnings` 1건이다 |
| `test_a_file_with_a_latitude_or_longitude_holds_a_place`(8건) | JPEG(두 바이트 순서, 위도만, 경도만, 다른 조각 뒤), PNG(자료 앞, 뒤, 큰 끝 순서) |
| `test_a_file_without_them_holds_none`(12건) | EXIF 없는 JPEG·PNG, 기기 이름만, 빈 GPS 묶음, 판 번호만, 반구 글자만, 고도만, GIF, BMP, 빈 바이트, 글 |
| `test_a_tiff_file_is_read_as_its_own_exif_block` | TIFF 구조 자체를 읽는다 |
| `test_a_photo_saved_by_pillow_is_read` | Pillow가 저장한 JPEG·PNG의 위치를 읽는다 |
| `test_a_clean_copy_adds_no_warning`(2건) | 경고가 권하는 대로 EXIF 없이 다시 저장한 그림은 경고가 없다 |
| `test_a_file_cut_anywhere_never_raises`(4건) | 파일을 앞 400바이트의 어느 길이로 잘라도 예외가 없다 |
| `test_arbitrary_bytes_never_raise`, `test_a_photo_with_one_byte_changed_never_raises` | Hypothesis: 임의 바이트 300건, 한 바이트를 바꾼 사진 200건에서 예외가 없다 |
| `test_offsets_outside_the_block_hold_none` | GPS 포인터나 첫 목록의 위치가 묶음 밖이면 없는 것으로 본다 |
| `test_a_file_of_many_pieces_is_read_in_linear_time` | 조각 100만 개짜리 JPEG 둘과 덩이 100만 개짜리 PNG를 10초 안에 읽는다 |
| `test_no_picture_in_the_repository_holds_a_place` | 저장소의 그림 파일 가운데 위치가 든 것이 없다 |

**읽는 시간.** 빈 조각만 이어 붙인 파일로 쟀다.

| 조각 수 | JPEG | PNG |
|---|---|---|
| 250,000 | 0.07초 | 0.05초 |
| 500,000 | 0.13초 | 0.09초 |
| 1,000,000 | 0.27초 | 0.19초 |
| 2,000,000 | 0.55초 | 0.36초 |

조각 수에 비례한다. 그림 하나는 20 MiB(`max_image_bytes`)를 넘지 못한다.

## 4. 결과

| 검사 | 결과 |
|---|---|
| `uv run pytest tests/` | 5,316 통과(새 49, 차트 테스트 수정에서 1), 6 건너뜀, 3 예상 실패, 스냅숏 433 그대로. 변경 전(`1eaabd2`)은 5,266 통과 |
| `uv run ruff check .`, `ruff format --check .` | 통과 |
| `uv run mypy ib_render_media.py ib_render_text.py` | 문제 없음 |

**전체 테스트에서 드러난 것.** 이 변경을 넣은 첫 전체 실행에서 `tests/test_chart_value_labels.py`의 속성 테스트 하나가 실패했다. 엔진의 결함이 아니고 테스트의 결함이며, `origin/main`(`e22d70e`)에서도 같은 사례가 실패한다. 엔진은 값을 그림에 온전히 적었는데, 긴 계열 이름을 줄 바꿈한 글을 테스트가 알아보지 못했다. 시드가 고정인데도 이제 드러난 까닭은 Hypothesis가 프로젝트 소스에서 모은 상수도 표본에 쓰기 때문이다. 소스가 바뀌면 표본이 달라진다. 테스트만 고쳐 이 변경 앞에 따로 커밋했다(`3a65f3f`).

## 5. 한계

- **지우지 않는다.** 경고만 낸다. 좌표는 DOCX에 그대로 남는다. 지우는 것은 HD6의 남은 결정이다.
- **XMP로만 적힌 위치는 알리지 않는다.** 사진 편집기가 XMP에만 위치를 남기는 일은 드물지만 있다.
- **PNG의 옛 방식 EXIF(글 덩이의 `Raw profile type exif`)는 읽지 않는다.**
- **위치 밖의 사진 정보(기기 이름, 찍은 때)는 알리지 않는다.**
- **위도나 경도 항목이 있기만 하면 알린다.** 값이 0이거나 비어 있어도 알린다.
- **텀싯의 하우스 로고는 보지 않는다.** 로고는 하우스 파일이 정하는 그림이고 사진인 일이 드물다.
- **엔진이 그린 그림(수식, 도식, 차트)은 보지 않는다.** EXIF가 없다.
- **`docx-audit`은 보지 않는다.** Word에서 나중에 넣은 사진은 알리지 않는다.
- **그림 속에 보이는 것은 알 수 없다.** 얼굴, 이름표, 간판은 사람이 보아야 한다.
