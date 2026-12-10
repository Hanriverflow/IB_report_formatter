"""A warning for a photo that says where it was taken (hangeul-gosu H10).

A photo's EXIF GPS block is shown nowhere in Word, but the DOCX stores the
file as given, so everyone who receives the document can read the place. An
author image (file or embedded, block or inline) whose file holds a latitude
or a longitude adds one rendering warning. The warning never rejects, strict
or not, writes nothing to the document and never holds the coordinates
(owner decision HD6, 2026-12-10: warn first). Every picture here is made in
the test; the place is the made-up 12° 34′ 56″ N, 98° 45′ 32″ E.
"""

import base64
import io
import logging
import struct
import time
import zipfile
import zlib
from pathlib import Path

import pytest
from hypothesis import given, settings
from hypothesis import strategies as st
from PIL import Image

from document_profiles import RenderOptions
from ib_render_media import ImageRenderer, holds_photo_location
from ib_renderer import IBDocumentRenderer
from md_parser import parse_markdown_file
from md_to_word import IBReportConverter
from scripts.agent_render import render_document
from scripts.sample_corpus import PROJECT_ROOT

WARNING = "Image with location data (EXIF GPS)"
ALT_WARNING = "Image without a description (alt text)"
FRONT = "---\nprofile: business-report\ntitle: 현장 점검 보고\n---\n\n# 현장\n\n"

# ═══════════════════════════════════════════════════════════════════════════════
# PICTURES MADE BY HAND (independent of the engine's reader)
# ═══════════════════════════════════════════════════════════════════════════════

LATITUDE = ((12, 1), (34, 1), (56, 1))
LONGITUDE = ((98, 1), (45, 1), (32, 1))
PLACE = {1: b"N\x00", 2: LATITUDE, 3: b"E\x00", 4: LONGITUDE}


def exif_block(gps: dict | None, order: str = "<", model: bytes = b"Phone 1\x00") -> bytes:
    """A TIFF structure: IFD0 with a device model and, with `gps`, a GPS directory.

    Args:
        gps: GPS tags to values (bytes for ASCII or BYTE, a tuple of
            numerator/denominator pairs for RATIONAL), or None for no GPS pointer.
        order: `<` little-endian (`II`) or `>` big-endian (`MM`).
        model: The device model text of IFD0.
    """
    entries = 1 + (gps is not None)
    ifd0_end = 8 + 2 + 12 * entries + 4
    data = bytearray()

    def stored(value: bytes, base: int) -> bytes:
        """The four value bytes of an entry: the value, or the offset of its data."""
        if len(value) <= 4:
            return value.ljust(4, b"\x00")
        offset = base + len(data)
        data.extend(value)
        return struct.pack(order + "I", offset)

    gps_entries = b""
    gps_count = len(gps) if gps is not None else 0
    gps_offset = ifd0_end
    data_base = gps_offset + (2 + 12 * gps_count + 4 if gps is not None else 0)
    model_field = stored(model, data_base)
    for tag, value in sorted((gps or {}).items()):
        if isinstance(value, bytes):
            kind, count, raw = (2 if tag in (1, 3) else 1), len(value), value
        else:
            kind, count = 5, len(value)
            raw = b"".join(struct.pack(order + "II", *pair) for pair in value)
        gps_entries += struct.pack(order + "HHI", tag, kind, count) + stored(raw, data_base)
    block = (b"II" if order == "<" else b"MM") + struct.pack(order + "HI", 42, 8)
    block += struct.pack(order + "H", entries)
    block += struct.pack(order + "HHI", 0x0110, 2, len(model)) + model_field
    if gps is not None:
        block += struct.pack(order + "HHII", 0x8825, 4, 1, gps_offset)
    block += struct.pack(order + "I", 0)
    if gps is not None:
        block += struct.pack(order + "H", gps_count) + gps_entries + struct.pack(order + "I", 0)
    return block + bytes(data)


def plain(kind: str) -> bytes:
    stream = io.BytesIO()
    Image.new("RGB", (64, 48), (120, 140, 160)).save(stream, kind)
    return stream.getvalue()


def jpeg(block: bytes | None, before: bytes = b"") -> bytes:
    """A JPEG file with `block` as its EXIF segment (after any `before` segments)."""
    blob = plain("JPEG")
    if block is None:
        return blob
    body = b"Exif\x00\x00" + block
    return blob[:2] + before + b"\xff\xe1" + struct.pack(">H", len(body) + 2) + body + blob[2:]


def png(block: bytes | None, after_data: bool = False) -> bytes:
    """A PNG file with `block` in an `eXIf` chunk, before or after the picture data."""
    blob = plain("PNG")
    if block is None:
        return blob
    chunk = struct.pack(">I", len(block)) + b"eXIf" + block
    chunk += struct.pack(">I", zlib.crc32(b"eXIf" + block))
    place = blob.index(b"IEND") - 4 if after_data else blob.index(b"IDAT") - 4
    return blob[:place] + chunk + blob[place:]


def pillow_reads_a_place(blob: bytes) -> bool:
    """The independent measure: Pillow's own EXIF reader finds a latitude or longitude."""
    gps = Image.open(io.BytesIO(blob)).getexif().get_ifd(0x8825)
    return bool(gps) and (2 in gps or 4 in gps)


PHOTO = jpeg(exif_block(PLACE))
B64 = base64.b64encode(PHOTO).decode()


def render(tmp_path: Path, body: str, strict: bool = True, files: dict | None = None):
    tmp_path.mkdir(parents=True, exist_ok=True)
    for name, blob in (files or {"site.jpg": PHOTO}).items():
        (tmp_path / name).write_bytes(blob)
    source = tmp_path / "draft.md"
    source.write_text(FRONT + body + "\n", encoding="utf-8")
    renderer = IBDocumentRenderer(options=RenderOptions(strict=strict))
    document = renderer.render(parse_markdown_file(str(source)))
    return document, renderer


def located(renderer: IBDocumentRenderer) -> list[str]:
    return [warning for warning in renderer.warnings if warning.startswith(WARNING)]


# ═══════════════════════════════════════════════════════════════════════════════
# THE WARNING
# ═══════════════════════════════════════════════════════════════════════════════

# Author images whose file holds a place: (case, body, name shown, Word name).
LOCATED = [
    ("block", "![현장 사진](site.jpg)", "'site.jpg'", "Picture 1"),
    ("html-line", '<img src="site.jpg" alt="현장 사진">', "'site.jpg'", "Picture 1"),
    ("block-base64", f"![현장 사진](data:image/jpeg;base64,{B64})", "embedded image", "Picture 1"),
    ("paragraph", "앞 ![현장 사진](site.jpg) 뒤", "'site.jpg'", "Picture 1"),
    (
        "paragraph-data-uri",
        f"앞 ![현장](data:image/jpeg;base64,{B64}) 뒤",
        "embedded image",
        "Picture 1",
    ),
    ("list-item", "- 항목 ![현장 사진](site.jpg)", "'site.jpg'", "Picture 1"),
    ("pipe-cell", "| 구분 |\n|---|\n| ![현장 사진](site.jpg) |", "'site.jpg'", "Picture 1"),
    (
        "html-cell",
        '<table><tr><td><img src="site.jpg" alt="현장 사진"></td></tr></table>',
        "'site.jpg'",
        "Picture 1",
    ),
]


@pytest.mark.parametrize(
    ("body", "shown", "word_name"), [case[1:] for case in LOCATED], ids=[c[0] for c in LOCATED]
)
def test_a_located_photo_adds_one_warning(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, body: str, shown: str, word_name: str
) -> None:
    with caplog.at_level(logging.WARNING, logger="ib_renderer"):
        _, renderer = render(tmp_path, body)
    expected = (
        f"{WARNING}: {shown}, Word name '{word_name}'. The DOCX keeps where the photo was "
        "taken; remove it from the image file if the place is not to be shared."
    )
    assert renderer.warnings == [expected]
    assert [record.getMessage() for record in caplog.records if WARNING in record.getMessage()] == [
        expected
    ]
    assert renderer.errors == []


def test_the_warning_holds_no_coordinates_and_no_folder(tmp_path: Path) -> None:
    folder = tmp_path / "비공개 폴더"
    _, renderer = render(folder, "![현장 사진](site.jpg)")
    (warning,) = located(renderer)
    for secret in ("12", "34", "56", "98", "45", "32", "비공개", "Phone", str(tmp_path)):
        assert secret not in warning


def test_the_document_and_the_stored_photo_are_unchanged(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def saved(folder: Path) -> dict[str, bytes]:
        document, _ = render(folder, "![현장 사진](site.jpg)\n\n앞 ![현장 사진](site.jpg) 뒤")
        stream = io.BytesIO()
        document.save(stream)
        with zipfile.ZipFile(stream) as package:
            return {
                name: package.read(name)
                for name in package.namelist()
                if name.startswith("word/") and name != "word/settings.xml"
            }

    now = saved(tmp_path / "now")
    monkeypatch.setattr(ImageRenderer, "warn_photo_location", lambda *args: None)
    before = saved(tmp_path / "before")
    assert now == before
    # The picture is stored as given: the place is still in the DOCX.
    (media,) = [blob for name, blob in now.items() if name.startswith("word/media/")]
    assert media == PHOTO and pillow_reads_a_place(media)


def test_every_located_picture_is_named(tmp_path: Path) -> None:
    body = "![현장 사진](site.jpg)\n\n![깨끗한 사진](clean.jpg)\n\n앞 ![다른 현장](other.png) 뒤\n\n![현장 사진](site.jpg)"
    files = {"site.jpg": PHOTO, "clean.jpg": jpeg(None), "other.png": png(exif_block(PLACE))}
    _, renderer = render(tmp_path, body, files=files)
    assert [warning.split(". ")[0] for warning in renderer.warnings] == [
        f"{WARNING}: 'site.jpg', Word name 'Picture 1'",
        f"{WARNING}: 'other.png', Word name 'Picture 3'",
        f"{WARNING}: 'site.jpg', Word name 'Picture 4'",
    ]


def test_a_located_photo_without_a_description_adds_both_warnings(tmp_path: Path) -> None:
    _, renderer = render(tmp_path, "![](site.jpg)")
    assert [warning.split(":")[0] for warning in renderer.warnings] == [ALT_WARNING, WARNING]


def test_warnings_are_reset_on_every_render(tmp_path: Path) -> None:
    _, renderer = render(tmp_path, "![현장 사진](site.jpg)")
    (tmp_path / "clean.md").write_text(FRONT + "글만 있다.\n", encoding="utf-8")
    renderer.render(parse_markdown_file(str(tmp_path / "clean.md")))
    assert renderer.warnings == []


@pytest.mark.parametrize("strict", [True, False])
def test_the_warning_never_rejects(tmp_path: Path, strict: bool) -> None:
    (tmp_path / "site.jpg").write_bytes(PHOTO)
    source = tmp_path / "draft.md"
    source.write_text(FRONT + "![현장 사진](site.jpg)\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    converter = IBReportConverter(str(source), str(output), RenderOptions(strict=strict))
    assert converter.convert() and output.exists()
    with zipfile.ZipFile(output) as package:
        assert pillow_reads_a_place(package.read("word/media/image1.jpg"))


def test_the_runner_lists_the_warning_and_stays_ok(tmp_path: Path) -> None:
    (tmp_path / "site.jpg").write_bytes(PHOTO)
    source = tmp_path / "draft.md"
    source.write_text(FRONT + "![현장 사진](site.jpg)\n", encoding="utf-8")
    result = render_document(str(source), str(tmp_path / "render-01"))
    assert result["ok"] is True and result["diagnostics"] == []
    assert [warning.split(". ")[0] for warning in result["render_warnings"]] == [
        f"{WARNING}: 'site.jpg', Word name 'Picture 1'"
    ]


# ═══════════════════════════════════════════════════════════════════════════════
# WHICH FILES HOLD A PLACE
# ═══════════════════════════════════════════════════════════════════════════════

HOLDS = [
    ("jpeg-little-endian", jpeg(exif_block(PLACE))),
    ("jpeg-big-endian", jpeg(exif_block(PLACE, order=">"))),
    ("jpeg-latitude-only", jpeg(exif_block({2: LATITUDE}))),
    ("jpeg-longitude-only", jpeg(exif_block({4: LONGITUDE}))),
    ("jpeg-after-other-segments", jpeg(exif_block(PLACE), before=b"\xff\xfe\x00\x05abc\xff\xff")),
    ("png-before-data", png(exif_block(PLACE))),
    ("png-after-data", png(exif_block(PLACE), after_data=True)),
    ("png-big-endian", png(exif_block(PLACE, order=">"))),
]

HOLDS_NONE = [
    ("jpeg-plain", jpeg(None)),
    ("jpeg-device-only", jpeg(exif_block(None))),
    ("jpeg-empty-gps", jpeg(exif_block({}))),
    ("jpeg-version-only", jpeg(exif_block({0: b"\x02\x03\x00\x00"}))),
    ("jpeg-hemispheres-only", jpeg(exif_block({1: b"N\x00", 3: b"E\x00"}))),
    ("jpeg-altitude-only", jpeg(exif_block({6: ((120, 1),)}))),
    ("png-plain", png(None)),
    ("png-device-only", png(exif_block(None))),
    ("gif", plain("GIF")),
    ("bmp", plain("BMP")),
    ("empty", b""),
    ("text", "사진이 아니다".encode()),
]


@pytest.mark.parametrize("blob", [case[1] for case in HOLDS], ids=[case[0] for case in HOLDS])
def test_a_file_with_a_latitude_or_longitude_holds_a_place(blob: bytes) -> None:
    assert pillow_reads_a_place(blob)  # the hand-made file is what it claims
    assert holds_photo_location(blob)


@pytest.mark.parametrize(
    "blob", [case[1] for case in HOLDS_NONE], ids=[case[0] for case in HOLDS_NONE]
)
def test_a_file_without_them_holds_none(blob: bytes) -> None:
    assert not holds_photo_location(blob)


def test_a_tiff_file_is_read_as_its_own_exif_block() -> None:
    assert holds_photo_location(exif_block(PLACE))
    assert holds_photo_location(exif_block(PLACE, order=">"))
    assert not holds_photo_location(exif_block(None))


def test_a_photo_saved_by_pillow_is_read() -> None:
    exif = Image.Exif()
    exif[0x0110] = "Phone 1"
    exif[0x8825] = {1: "N", 2: (12.0, 34.0, 56.0), 3: "E", 4: (98.0, 45.0, 32.0)}
    for kind in ("JPEG", "PNG"):
        stream = io.BytesIO()
        Image.new("RGB", (64, 48)).save(stream, kind, exif=exif)
        assert pillow_reads_a_place(stream.getvalue())
        assert holds_photo_location(stream.getvalue())


@pytest.mark.parametrize(("name", "blob"), [("site.jpg", PHOTO), ("site.png", HOLDS[5][1])])
def test_a_clean_copy_adds_no_warning(tmp_path: Path, name: str, blob: bytes) -> None:
    # What the warning asks for: the same picture saved without its EXIF block.
    stream = io.BytesIO()
    Image.open(io.BytesIO(blob)).save(stream, "JPEG" if name.endswith("jpg") else "PNG")
    _, renderer = render(tmp_path, f"![현장 사진]({name})", files={name: stream.getvalue()})
    assert renderer.warnings == []


# ═══════════════════════════════════════════════════════════════════════════════
# FILES THAT ARE NOT LAID OUT AS THEIR FORMAT SAYS
# ═══════════════════════════════════════════════════════════════════════════════


@pytest.mark.parametrize("blob", [PHOTO, HOLDS[5][1], exif_block(PLACE), exif_block(PLACE, ">")])
def test_a_file_cut_anywhere_never_raises(blob: bytes) -> None:
    for end in range(len(blob) if len(blob) < 400 else 400):
        assert holds_photo_location(blob[:end]) in (True, False)


@settings(max_examples=300, deadline=None)
@given(
    st.sampled_from([b"\xff\xd8", b"\x89PNG\r\n\x1a\n", b"II*\x00", b"MM\x00*", b""]),
    st.binary(max_size=200),
)
def test_arbitrary_bytes_never_raise(start: bytes, rest: bytes) -> None:
    assert holds_photo_location(start + rest) in (True, False)


@settings(max_examples=200, deadline=None)
@given(st.integers(0, len(PHOTO) - 1), st.integers(0, 255))
def test_a_photo_with_one_byte_changed_never_raises(index: int, value: int) -> None:
    changed = bytearray(PHOTO)
    changed[index] = value
    assert holds_photo_location(bytes(changed)) in (True, False)


def test_offsets_outside_the_block_hold_none() -> None:
    block = bytearray(exif_block(PLACE))
    pointer = block.index(struct.pack("<HHI", 0x8825, 4, 1)) + 8
    block[pointer : pointer + 4] = struct.pack("<I", 0xFFFFFFF0)
    assert not holds_photo_location(jpeg(bytes(block)))
    first = bytearray(exif_block(PLACE))
    first[4:8] = struct.pack("<I", 0xFFFFFFF0)
    assert not holds_photo_location(jpeg(bytes(first)))


def test_a_file_of_many_pieces_is_read_in_linear_time() -> None:
    segments = b"\xff\xfe\x00\x02" * 1_000_000
    chunks = (struct.pack(">I", 0) + b"tEXt" + b"\x00" * 4) * 1_000_000
    started = time.perf_counter()
    assert holds_photo_location(jpeg(exif_block(PLACE), before=segments))
    assert not holds_photo_location(b"\xff\xd8" + segments)
    assert not holds_photo_location(b"\x89PNG\r\n\x1a\n" + chunks)
    assert time.perf_counter() - started < 10


# ═══════════════════════════════════════════════════════════════════════════════
# THE REPOSITORY'S OWN PICTURES
# ═══════════════════════════════════════════════════════════════════════════════


def test_no_picture_in_the_repository_holds_a_place() -> None:
    pictures = [
        path
        for folder in ("samples", "docs", "tests", "skills", ".agents")
        for path in (PROJECT_ROOT / folder).rglob("*")
        if path.suffix.lower() in (".jpg", ".jpeg", ".png", ".tif", ".tiff")
    ]
    assert pictures
    assert [path.name for path in pictures if holds_photo_location(path.read_bytes())] == []
