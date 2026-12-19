"""Protect Word sections and exact wording, independently of the ordinary text diff."""

from collections import Counter
from dataclasses import dataclass, field
from hashlib import sha256
from typing import TypedDict

from docx.document import Document as DocxDocument
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from content_checks import _plain_text, _shown_parts, _visible_paragraphs
from data_spec import Json
from docx_audit import _StyleLookup
from revision_sources import EvidenceError, mapping, strings
from revision_tables import Grid, grid


@dataclass(frozen=True, slots=True)
class Section:
    """Accumulate visible blocks in order, so a move across a boundary cannot disappear."""

    title: str | None = None
    level: str = ""
    blocks: list[str | Grid] = field(default_factory=list)
    paragraphs: list[str] = field(default_factory=list)
    charts: list[int] = field(default_factory=list)


@dataclass(frozen=True, slots=True)
class Body:
    sections: list[Section]
    tables: list[Grid]
    other_parts: dict[str, list[tuple[str, str | None]]]


def body(document: DocxDocument) -> Body:
    """The title block and other parts are not editable heading sections."""
    root = document.element.body
    styles = _StyleLookup(document)
    visible = {p: _plain_text(t) for p, t, _ in _visible_paragraphs(root, None, True)}
    sections = [Section()]
    tables: list[Grid] = []
    chart = 0
    images: dict[str, str] = {}
    for node in root:
        if node.tag == qn("w:tbl"):
            rows = grid(node)
            tables.append(rows)
            sections[-1].blocks.append(rows)
            sections[-1].paragraphs.extend(
                text for row in rows for cell in row for text in cell.text.splitlines() if text
            )
        if node.tag == qn("w:p"):
            text = visible.get(node, "")
            style = styles.paragraph_style(Paragraph(node, document))
            if text and style is not None and style.name.startswith("Heading "):
                sections.append(Section(" ".join(text.split()), style.name))
            if text:
                sections[-1].paragraphs.append(text)
                sections[-1].blocks.append("p:" + text)
        # Every shown paragraph under the block, so that text the readers above skip
        # (a nested table, a text box, a block content control) is still protected.
        inner = [visible[p] for p in node.iter(qn("w:p")) if p is not node and visible.get(p)]
        if inner:
            sections[-1].blocks.append("inner:" + "\n".join(inner))
            sections[-1].paragraphs.extend(inner)
        for mark in node.iter(qn("w:bookmarkStart")):
            if mark.get(qn("w:name"), "").startswith("_ibrep_CHART_"):
                chart += 1
                sections[-1].charts.append(chart)
        for blip in node.iter(qn("a:blip")):
            key = blip.get(qn("r:embed"))
            if key and key in document.part.related_parts:
                if key not in images:
                    images[key] = sha256(document.part.related_parts[key].blob).hexdigest()
                sections[-1].blocks.append("image:" + images[key])
    other = _shown_parts(document)
    other.pop("body", None)
    return Body(sections, tables, other)


class Violation(TypedDict, total=False):
    kind: str
    section: int
    rule: int
    part: str


def _titles(doc: Body) -> list[tuple[str | None, str]]:
    return [(s.title, s.level) for s in doc.sections]


def _outside(old: Body, new: Body, editable: list[str]) -> list[Violation]:
    counts = Counter(s.title for s in new.sections)
    if len(set(editable)) != len(editable) or any(counts[name] != 1 for name in editable):
        raise EvidenceError("수정 허용 제목은 중복 없이 본문에 한 번만 있어야 합니다.")
    issues: list[Violation] = []
    if _titles(old) != _titles(new):
        issues.append({"kind": "heading_structure"})
    else:
        for n, (a, b) in enumerate(zip(old.sections, new.sections, strict=True)):
            if a.title not in editable and a.blocks != b.blocks:
                issues.append({"kind": "outside_section", "section": n})
    for part in sorted(old.other_parts.keys() | new.other_parts.keys()):
        if old.other_parts.get(part) != new.other_parts.get(part):
            issues.append({"kind": "outside_part", "part": part})
    return issues


def violations(
    documents: tuple[Body, Body],
    policy: dict[str, Json],
    changed_charts: set[int],
) -> list[Violation]:
    """Locks are whole paragraphs in a unique named section, even inside an editable one."""
    old, new = documents
    if not policy or policy.keys() - {"editable_headings", "locked"}:
        raise EvidenceError("수정 규칙에는 editable_headings 또는 locked만 지정하세요.")
    issues: list[Violation] = []
    if "editable_headings" in policy:
        editable = strings(policy["editable_headings"])
        issues.extend(_outside(old, new, editable))
        for n, section in enumerate(new.sections):
            if section.title not in editable and changed_charts.intersection(section.charts):
                if {"kind": "outside_section", "section": n} not in issues:
                    issues.append({"kind": "outside_chart", "section": n})
    locked = policy.get("locked", [])
    if not isinstance(locked, list) or len(locked) > 200 or ("locked" in policy and not locked):
        raise EvidenceError("locked에는 확정 문구를 1~200개 지정하세요.")
    for n, rule in enumerate(locked, 1):
        entry = mapping(rule)
        if set(entry) != {"heading", "text"}:
            raise EvidenceError("확정 문구에는 heading과 text가 필요합니다.")
        heading, text = strings([entry["heading"], entry["text"]])
        for doc in (old, new):
            located = [s for s in doc.sections if s.title == heading]
            if len(located) != 1 or text not in located[0].paragraphs:
                issues.append({"kind": "locked_paragraph", "rule": n})
                break
    return issues
