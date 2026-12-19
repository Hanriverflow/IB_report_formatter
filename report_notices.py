"""Plain, per-render wording for IB report covers and notice pages."""

from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Final

import yaml

from input_safety import (
    AssetOutsideRootError,
    InputLimits,
    RejectionCode,
    coded_issue,
    document_validation,
    load_yaml,
    local_asset_path,
    read_input_file,
    validate_xml_strings,
)

DEFAULT_COVER: Final = "기재된 수치와 조건은 원자료 및 기준일을 함께 확인해 주십시오."
DEFAULT_SECTIONS: Final = (
    (
        "자료 이용 시 유의사항",
        "자료의 기준일과 출처를 확인하고, 거래 조건은 최종 계약서와 대조해 주십시오.",
    ),
)


class NoticeError(ValueError):
    """A report house cannot be applied without changing or guessing its wording."""


@dataclass(frozen=True, slots=True)
class ReportNotices:
    cover: str
    sections: tuple[tuple[str, str], ...]
    copyright_line: str
    institution: str = ""
    design: tuple[tuple[str, str | int | float | bool], ...] = ()

    def shown_texts(self, cover: bool) -> tuple[str, ...]:
        texts = [self.cover] if cover and self.cover else []
        texts.extend(content for _, content in self.sections)
        if self.copyright_line:
            texts.append(self.copyright_line)
        return tuple(texts)


def read_report_house(
    name: str, limits: InputLimits, *, allowed_roots: Sequence[Path] | None
) -> ReportNotices:
    """Only an operator-selected file (roots=None) may be outside the job."""
    with document_validation(allowed_roots is not None, errors=(ValueError, OSError)):
        path = Path(name)
        if allowed_roots is not None:
            try:
                allowed = local_asset_path(name, asset_roots=allowed_roots)
            except AssetOutsideRootError as exc:
                raise NoticeError(
                    coded_issue(
                        RejectionCode.ASSET_OUTSIDE_ROOT, "Report house outside allowed folders"
                    )
                ) from exc
            if allowed is None:
                raise NoticeError("Report house file not found")
            path = allowed
        try:
            data = load_yaml(read_input_file(path, limits).decode("utf-8-sig"))
        except yaml.YAMLError as exc:
            raise NoticeError(f"Invalid report house YAML: {exc}") from exc
        validate_xml_strings(data)
        if not isinstance(data, dict):
            raise NoticeError("Report house must be a YAML mapping")
        keys = {"cover_notice", "disclaimer", "approval", "confidentiality", "copyright"}
        unknown = set(data) - keys - {"institution", "design"}
        if unknown:
            raise NoticeError(
                "Unknown report house settings: " + ", ".join(sorted(map(str, unknown)))
            )
        if "disclaimer" not in data:
            raise NoticeError("Report house requires disclaimer")
        design = data.get("design", {})
        design_keys = {
            "body_font",
            "heading_font",
            "korean_font",
            "body_size",
            "primary_color",
            "margin_mm",
            "TABLE_ZEBRA",
            "HEADING_BORDER",
            "CHART_SOURCE_LABEL",
            "CHART_NOTE_LABEL",
            "TABLE_HEADER_COLOR",
            "ACCENT_BLUE",
        }
        if not isinstance(design, dict) or set(design) - design_keys:
            raise NoticeError("Unknown report house design setting")
        if "design" in data and (not design or "institution" not in data):
            raise NoticeError("Report house design requires an institution and design settings")
        if not all(isinstance(v, (str, int, float)) for v in design.values()):
            raise NoticeError("Report house design settings must be scalar values")
        for key, value in data.items():
            if key == "design":
                continue
            if not isinstance(value, str) or not value.strip():
                raise NoticeError(f"Report house {key} must be non-empty text")
        institution = data.get("institution", "")
        if len(institution) > 100 or "\n" in institution or "\r" in institution:
            raise NoticeError("Report house institution must be a short single line")
        sections = tuple(
            (label, data[key])
            for key, label in (
                ("disclaimer", "자료 이용 시 유의사항"),
                ("confidentiality", "비밀유지"),
                ("approval", "승인 조건"),
            )
            if key in data
        )
        return ReportNotices(
            data.get("cover_notice", ""),
            sections,
            data.get("copyright", ""),
            institution,
            tuple(design.items()),
        )
